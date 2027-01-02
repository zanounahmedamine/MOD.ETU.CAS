import json
import logging
import os
import tempfile
import time
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

import requests

from scrapers.timetables import (
    PDF_REQUEST_DELAY_SECONDS,
    TIMETABLE_PAGE_URL,
    TimetableScraper,
    compare_listing_metadata,
    find_duplicate_pdf_urls,
    merge_timetable_records,
    parse_timetable_index,
    validate_pdf_signature,
    warn_if_link_count_changed,
)


OUTPUT_PATH = Path(__file__).resolve().parent / "exports" / "timetables_s1_2026_2027.json"
logger = logging.getLogger(__name__)


def _load_existing_output(path: Path) -> Dict[str, Any]:
    if not path.exists():
        return {}

    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("Existing timetable output must be a JSON object")
    records = data.get("timetables", [])
    if not isinstance(records, list) or any(not isinstance(item, dict) for item in records):
        raise ValueError("Existing timetable output has an invalid timetables list")
    return data


def _write_json_atomically(path: Path, data: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            dir=str(path.parent),
            prefix=path.stem + ".",
            suffix=".tmp",
            delete=False,
        ) as temporary_file:
            temporary_path = Path(temporary_file.name)
            json.dump(data, temporary_file, ensure_ascii=False, indent=2)
            temporary_file.write("\n")
            temporary_file.flush()
            os.fsync(temporary_file.fileno())
        os.replace(str(temporary_path), str(path))
    finally:
        if temporary_path is not None and temporary_path.exists():
            temporary_path.unlink()


def run() -> int:
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s: %(message)s")
    previous_output = _load_existing_output(OUTPUT_PATH)
    previous_records = previous_output.get("timetables", [])
    failures: List[Dict[str, str]] = []
    parsed_records = []
    verified_records = []
    page_retrieved_at: Optional[str] = None
    range_honored_by_url: Dict[str, bool] = {}

    with requests.Session() as session:
        scraper = TimetableScraper(session)
        try:
            html = scraper.fetch_index()
            page_retrieved_at = datetime.now(timezone.utc).isoformat()
            parsed_records = parse_timetable_index(
                html,
                source_url=TIMETABLE_PAGE_URL,
                retrieved_at=page_retrieved_at,
            )
            warn_if_link_count_changed(len(parsed_records))
        except (requests.RequestException, ValueError) as error:
            message = _error_message(error)
            failures.append(
                {
                    "type": "page",
                    "source_url": TIMETABLE_PAGE_URL,
                    "error": message,
                }
            )
            logger.warning("Could not read timetable index: %s", message)

        unique_pdf_urls = list(dict.fromkeys(record["pdf_url"] for record in parsed_records))
        for index, pdf_url in enumerate(unique_pdf_urls):
            try:
                range_honored_by_url[pdf_url] = validate_pdf_signature(session, pdf_url)
            except (requests.RequestException, ValueError) as error:
                message = _error_message(error)
                failures.append(
                    {
                        "type": "pdf",
                        "source_url": TIMETABLE_PAGE_URL,
                        "pdf_url": pdf_url,
                        "error": message,
                    }
                )
                logger.warning("Could not validate PDF %s: %s", pdf_url, message)

            if index < len(unique_pdf_urls) - 1:
                time.sleep(PDF_REQUEST_DELAY_SECONDS)

    for record in parsed_records:
        range_honored = range_honored_by_url.get(record["pdf_url"])
        if range_honored is None:
            continue
        verified_record = dict(record)
        verified_record["pdf_signature_valid"] = True
        verified_record["range_honored"] = range_honored
        verified_records.append(verified_record)

    if parsed_records:
        listing_changes = compare_listing_metadata(previous_records, parsed_records)
        run_summary: Dict[str, Any] = {
            "links_found": len(parsed_records),
            "unique_pdf_urls": len(set(record["pdf_url"] for record in parsed_records)),
            "signature_validated_urls": len(range_honored_by_url),
            "range_requests_honored": sum(range_honored_by_url.values()),
            "levels": dict(
                sorted(
                    Counter(record["level"] or "unknown" for record in parsed_records).items()
                )
            ),
            "duplicate_urls": find_duplicate_pdf_urls(parsed_records),
            "listing_changes_since_last_run": listing_changes,
        }
    else:
        run_summary = {
            "links_found": None,
            "unique_pdf_urls": None,
            "signature_validated_urls": len(range_honored_by_url),
            "range_requests_honored": sum(range_honored_by_url.values()),
            "levels": {},
            "duplicate_urls": [],
            "listing_changes_since_last_run": None,
        }

    output = {
        "source_url": TIMETABLE_PAGE_URL,
        "last_run_at": datetime.now(timezone.utc).isoformat(),
        "content_change_detection": (
            "Not available in Range-only mode; no full PDF downloads or SHA-256 hashes."
        ),
        "run_summary": run_summary,
        "timetables": merge_timetable_records(previous_records, verified_records),
        "failures": failures,
    }
    _write_json_atomically(OUTPUT_PATH, output)

    print("Timetable page: {}".format(TIMETABLE_PAGE_URL))
    print("PDF links found: {}".format(run_summary["links_found"]))
    print("Unique PDF URLs: {}".format(run_summary["unique_pdf_urls"]))
    print("PDF signatures validated: {}".format(run_summary["signature_validated_urls"]))
    print(
        "Range requests honored: {}/{}".format(
            run_summary["range_requests_honored"],
            run_summary["signature_validated_urls"],
        )
    )
    print("Duplicate URLs: {}".format(len(run_summary["duplicate_urls"])))
    print("Levels: {}".format(run_summary["levels"]))
    print("Failures: {}".format(len(failures)))
    if parsed_records:
        print("Licence 2 titles:")
        for record in parsed_records:
            if record["level"] == "Licence 2":
                print("  {}".format(record["raw_title"]))
    print("Output: {}".format(OUTPUT_PATH))
    return 1 if failures else 0


def _error_message(error: Exception) -> str:
    if isinstance(error, requests.HTTPError) and error.response is not None:
        return "HTTP {}".format(error.response.status_code)
    return "{}: {}".format(type(error).__name__, error)


if __name__ == "__main__":
    raise SystemExit(run())
