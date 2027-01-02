import unittest
from pathlib import Path

from scrapers.timetables import (
    TIMETABLE_PAGE_URL,
    find_duplicate_pdf_urls,
    parse_timetable_index,
    validate_pdf_signature,
    warn_if_link_count_changed,
)


FIXTURE_PATH = Path(__file__).parent / "fixtures" / "timetable_s1_2026_2027.html"
L2_TITLES = [
    "L2 MATH+ALG",
    "L2 MATH-APP Sect A",
    "L2 MATH-APP Sect B",
    "L2 SD Sect A",
    "L2 SD Sect B",
]


class TimetableParserTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.fixture_html = FIXTURE_PATH.read_bytes()

    def test_saved_listing_has_29_links_and_five_l2_titles(self):
        records = parse_timetable_index(
            self.fixture_html,
            retrieved_at="2027-01-02T00:00:00+00:00",
        )

        self.assertEqual(len(records), 29)
        l2_records = [record for record in records if record["level"] == "Licence 2"]
        self.assertEqual([record["raw_title"] for record in l2_records], L2_TITLES)
        self.assertEqual(l2_records[0]["title"], "L2 MATH+ALG")
        self.assertEqual(l2_records[0]["specialty"], "MATH+ALG")
        self.assertIsNone(l2_records[0]["section"])
        self.assertEqual(l2_records[1]["specialty"], "MATH-APP")
        self.assertEqual(l2_records[1]["section"], "A")

        first_record = records[0]
        self.assertEqual(first_record["academic_year"], "2026-2027")
        self.assertEqual(first_record["semester"], "S1")
        self.assertEqual(first_record["specialty"], "Data Science")
        self.assertEqual(first_record["section"], "A")
        self.assertEqual(first_record["source_url"], TIMETABLE_PAGE_URL)
        self.assertEqual(
            first_record["retrieved_at"], "2027-01-02T00:00:00+00:00"
        )

    def test_live_count_change_warns_without_rejecting_new_links(self):
        changed_html = self.fixture_html.replace(
            b"</ul>",
            b'<li><a href="../storage/disk/new.pdf">New track</a></li></ul>',
            1,
        )
        records = parse_timetable_index(changed_html)

        self.assertEqual(len(records), 30)
        with self.assertLogs("scrapers.timetables", level="WARNING"):
            warn_if_link_count_changed(len(records))

    def test_duplicate_pdf_urls_are_reported(self):
        records = parse_timetable_index(self.fixture_html)
        duplicate = dict(records[0], raw_title="Another label")

        self.assertEqual(
            find_duplicate_pdf_urls(records + [duplicate]),
            [{"pdf_url": records[0]["pdf_url"], "link_count": 2}],
        )


class PdfRangeValidationTests(unittest.TestCase):
    class FakeResponse:
        def __init__(self, status_code, chunks):
            self.status_code = status_code
            self.chunks = chunks
            self.closed = False
            self.read_size = None
            self.extra_chunk_requested = False

        def raise_for_status(self):
            return None

        def iter_content(self, chunk_size):
            self.read_size = chunk_size
            for index, chunk in enumerate(self.chunks):
                if index:
                    self.extra_chunk_requested = True
                yield chunk

        def close(self):
            self.closed = True

    class FakeSession:
        def __init__(self, response):
            self.response = response
            self.request = None

        def get(self, url, **kwargs):
            self.request = (url, kwargs)
            return self.response

    def test_ignored_range_reads_only_signature_and_closes_response(self):
        response = self.FakeResponse(200, [b"%PDF-", b"remaining file bytes"])
        session = self.FakeSession(response)

        range_honored = validate_pdf_signature(
            session, "https://fmath.usthb.dz/storage/disk/example.pdf"
        )

        self.assertFalse(range_honored)
        self.assertEqual(response.read_size, 5)
        self.assertFalse(response.extra_chunk_requested)
        self.assertTrue(response.closed)
        self.assertEqual(session.request[1]["headers"]["Range"], "bytes=0-4")
        self.assertTrue(session.request[1]["stream"])

    def test_non_pdf_signature_is_rejected(self):
        response = self.FakeResponse(206, [b"<html"])
        session = self.FakeSession(response)

        with self.assertRaisesRegex(ValueError, "PDF signature"):
            validate_pdf_signature(
                session, "https://fmath.usthb.dz/storage/disk/not-a-pdf.pdf"
            )

        self.assertTrue(response.closed)


if __name__ == "__main__":
    unittest.main()
