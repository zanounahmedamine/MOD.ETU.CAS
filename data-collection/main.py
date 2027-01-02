import json
import logging
from pathlib import Path
from typing import Any, Dict

import requests

from scrapers.departments import DEPARTMENT_URLS, DepartmentScraper


def main() -> int:
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s: %(message)s")
    output_path = Path(__file__).resolve().parent / "exports" / "departments.json"
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with requests.Session() as session:
        scraper = DepartmentScraper(session)
        departments, failures = scraper.scrape_all()

    output: Dict[str, Any] = {
        "departments": departments,
        "failed_pages": failures,
    }
    output_path.write_text(
        json.dumps(output, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    successful_pages = len(DEPARTMENT_URLS) - len(failures)
    print(
        "Successfully fetched {} of {} pages; extracted {} departments.".format(
            successful_pages,
            len(DEPARTMENT_URLS),
            len(departments),
        )
    )
    print("Output: {}".format(output_path))
    if failures:
        print("Failed pages:")
        for failure in failures:
            print("  {} — {}".format(failure["source_url"], failure["error"]))
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
