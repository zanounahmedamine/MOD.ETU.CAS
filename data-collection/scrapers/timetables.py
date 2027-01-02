import logging
import re
from collections import Counter, defaultdict
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple, Union
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup, Tag


TIMETABLE_PAGE_URL = (
    "https://fmath.usthb.dz/pages/emplois-du-temps-s1-2026-2027"
)
EXPECTED_PDF_LINK_COUNT = 29
REQUEST_TIMEOUT_SECONDS = 20
PDF_REQUEST_DELAY_SECONDS = 0.5
PDF_SIGNATURE = b"%PDF-"
logger = logging.getLogger(__name__)


class TimetableScraper:
    def __init__(self, session: requests.Session) -> None:
        self.session = session

    def fetch_index(self) -> bytes:
        response = self.session.get(
            TIMETABLE_PAGE_URL,
            timeout=REQUEST_TIMEOUT_SECONDS,
        )
        response.raise_for_status()
        return response.content


def parse_timetable_index(
    html: Union[bytes, str],
    source_url: str = TIMETABLE_PAGE_URL,
    retrieved_at: Optional[str] = None,
) -> List[Dict[str, Any]]:
    soup = BeautifulSoup(html, "html.parser")
    main = soup.find("main")
    if not isinstance(main, Tag):
        raise ValueError("Timetable page is missing its main content")

    content = main.find("div", class_="entry-content")
    if not isinstance(content, Tag):
        raise ValueError("Timetable page is missing its entry content")

    page_title = soup.title.get_text(" ", strip=True) if soup.title else ""
    academic_year = _extract_academic_year(page_title, source_url)
    semester = _extract_semester(content)
    timestamp = retrieved_at or datetime.now(timezone.utc).isoformat()

    records = []
    current_level = None
    for element in content.find_all(["h3", "a"]):
        if element.name == "h3":
            heading = _clean_text(element.get_text(" ", strip=True))
            if heading:
                current_level = heading
            continue

        href = element.get("href", "")
        if not urlparse(href).path.casefold().endswith(".pdf"):
            continue

        raw_title = _clean_text(element.get_text(" ", strip=True))
        specialty, section = _extract_specialty_and_section(raw_title)
        records.append(
            {
                "title": raw_title or None,
                "raw_title": raw_title or None,
                "academic_year": academic_year,
                "semester": semester,
                "level": current_level,
                "specialty": specialty,
                "section": section,
                "pdf_url": urljoin(source_url, href),
                "source_url": source_url,
                "retrieved_at": timestamp,
            }
        )

    if not records:
        raise ValueError("Timetable page contains no PDF links")
    return records


def validate_pdf_signature(session: requests.Session, pdf_url: str) -> bool:
    response = session.get(
        pdf_url,
        headers={
            "Range": "bytes=0-4",
            "Accept-Encoding": "identity",
        },
        timeout=REQUEST_TIMEOUT_SECONDS,
        stream=True,
    )
    try:
        response.raise_for_status()
        first_bytes = bytearray()
        for chunk in response.iter_content(chunk_size=len(PDF_SIGNATURE)):
            if chunk:
                first_bytes.extend(chunk[: len(PDF_SIGNATURE) - len(first_bytes)])
            if len(first_bytes) >= len(PDF_SIGNATURE):
                break

        if bytes(first_bytes) != PDF_SIGNATURE:
            raise ValueError("Response does not start with the PDF signature")

        return response.status_code == 206
    finally:
        response.close()


def warn_if_link_count_changed(link_count: int) -> None:
    if link_count != EXPECTED_PDF_LINK_COUNT:
        logger.warning(
            "Expected %d timetable PDF links from the saved snapshot; "
            "the live page currently has %d.",
            EXPECTED_PDF_LINK_COUNT,
            link_count,
        )


def find_duplicate_pdf_urls(
    records: List[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    counts = Counter(record["pdf_url"] for record in records)
    return [
        {"pdf_url": pdf_url, "link_count": count}
        for pdf_url, count in counts.items()
        if count > 1
    ]


def merge_timetable_records(
    previous: List[Dict[str, Any]], current: List[Dict[str, Any]]
) -> List[Dict[str, Any]]:
    merged = list(previous)
    positions = {
        _record_identity(record): index for index, record in enumerate(merged)
    }

    for record in current:
        identity = _record_identity(record)
        if identity in positions:
            merged[positions[identity]] = record
        else:
            positions[identity] = len(merged)
            merged.append(record)

    return merged


def compare_listing_metadata(
    previous: List[Dict[str, Any]], current: List[Dict[str, Any]]
) -> Dict[str, List[str]]:
    previous_by_url = _metadata_by_pdf_url(previous)
    current_by_url = _metadata_by_pdf_url(current)
    previous_urls = set(previous_by_url)
    current_urls = set(current_by_url)

    return {
        "new_pdf_urls": sorted(current_urls - previous_urls),
        "removed_pdf_urls": sorted(previous_urls - current_urls),
        "metadata_changed_pdf_urls": sorted(
            pdf_url
            for pdf_url in previous_urls & current_urls
            if previous_by_url[pdf_url] != current_by_url[pdf_url]
        ),
    }


def _metadata_by_pdf_url(
    records: List[Dict[str, Any]],
) -> Dict[str, List[Tuple[Any, ...]]]:
    metadata = defaultdict(list)
    compared_fields = (
        "title",
        "raw_title",
        "academic_year",
        "semester",
        "level",
        "specialty",
        "section",
    )
    for record in records:
        metadata[record["pdf_url"]].append(
            tuple(record.get(field) for field in compared_fields)
        )
    return {
        pdf_url: sorted(items, key=repr) for pdf_url, items in metadata.items()
    }


def _extract_academic_year(page_title: str, source_url: str) -> Optional[str]:
    match = re.search(r"(20\d{2})[-/](20\d{2})", "{} {}".format(page_title, source_url))
    if not match:
        return None
    return "{}-{}".format(match.group(1), match.group(2))


def _extract_semester(content: Tag) -> Optional[str]:
    for heading in content.find_all("h2"):
        match = re.search(
            r"semestre\s*(\d+)", heading.get_text(" ", strip=True), re.IGNORECASE
        )
        if match:
            return "S{}".format(match.group(1))
    return None


def _extract_specialty_and_section(raw_title: str) -> Tuple[Optional[str], Optional[str]]:
    section_match = re.search(
        r"\bSect(?:ion)?\s+([A-Za-z0-9]+)\b", raw_title, re.IGNORECASE
    )
    section = section_match.group(1) if section_match else None

    specialty = re.sub(r"^\s*(?:L[1-3]|M[1-2])\s+", "", raw_title, flags=re.IGNORECASE)
    specialty = re.sub(
        r"\s+\bSect(?:ion)?\s+[A-Za-z0-9]+\s*$",
        "",
        specialty,
        flags=re.IGNORECASE,
    )
    specialty = specialty.strip(" \t-–")
    return specialty or None, section


def _clean_text(value: str) -> str:
    return " ".join(value.split())


def _record_identity(record: Dict[str, Any]) -> Tuple[Any, ...]:
    return (
        record.get("pdf_url"),
        record.get("raw_title"),
        record.get("level"),
        record.get("section"),
    )
