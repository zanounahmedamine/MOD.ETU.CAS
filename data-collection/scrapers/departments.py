import logging
import time
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import urldefrag, urljoin, urlparse

import requests
from bs4 import BeautifulSoup, Tag


DEPARTMENT_URLS = [
    "https://fmath.usthb.dz/pages/Alg%C3%A8bre-et-Th%C3%A9orie-des-Nombres",
    "https://fmath.usthb.dz/pages/Analyse",
    "https://fmath.usthb.dz/pages/Probabilit%C3%A9s-et-statistiques",
    "https://fmath.usthb.dz/pages/Recherche-op%C3%A9rationnelle",
]
REQUEST_TIMEOUT_SECONDS = 20
REQUEST_DELAY_SECONDS = 1
logger = logging.getLogger(__name__)


class DepartmentScraper:
    def __init__(self, session: requests.Session) -> None:
        self.session = session

    def scrape_all(
        self, urls: Optional[List[str]] = None
    ) -> Tuple[List[Dict[str, Any]], List[Dict[str, str]]]:
        if urls is None:
            urls = DEPARTMENT_URLS

        departments = []
        failures = []

        for index, source_url in enumerate(urls):
            try:
                departments.append(self.scrape_page(source_url))
            except requests.RequestException as error:
                if isinstance(error, requests.HTTPError) and error.response is not None:
                    message = "HTTP {}".format(error.response.status_code)
                else:
                    message = "{}: {}".format(type(error).__name__, error)
                failures.append({"source_url": source_url, "error": message})
                logger.warning("Could not scrape %s: %s", source_url, message)
            except ValueError as error:
                message = str(error)
                failures.append({"source_url": source_url, "error": message})
                logger.warning("Could not extract %s: %s", source_url, message)

            if index < len(urls) - 1:
                time.sleep(REQUEST_DELAY_SECONDS)

        return departments, failures

    def scrape_page(self, source_url: str) -> Dict[str, Any]:
        response = self.session.get(
            source_url,
            timeout=REQUEST_TIMEOUT_SECONDS,
        )
        response.raise_for_status()

        soup = BeautifulSoup(response.content, "html.parser")
        main = soup.find("main")
        if not isinstance(main, Tag):
            raise ValueError("Page is missing its main content")

        title = soup.title.get_text(" ", strip=True) if soup.title else ""
        if not title:
            raise ValueError("Page is missing its title")

        name = title.strip()
        if name.startswith("USTHB "):
            name = name[len("USTHB ") :]
        name = " ".join(name.replace("-", " ").split())
        if not name:
            raise ValueError("Page title does not contain a department name")

        description = self._extract_description(main)
        if not description:
            raise ValueError("Page is missing descriptive content")

        return {
            "name": name,
            "description": description,
            "links": self._extract_internal_links(main, response.url),
            "source_url": source_url,
            "retrieved_at": datetime.now(timezone.utc).isoformat(),
        }

    @staticmethod
    def _extract_description(main: Tag) -> str:
        content = []
        social_labels = {"facebook", "twitter", "messenger", "whatsapp", "linkedin", "telegram"}

        for element in main.find_all(["h2", "h3", "h4", "p", "li", "td", "th"]):
            breadcrumb = element.find_parent("ol")
            if breadcrumb and "inline-flex" in breadcrumb.get("class", []):
                continue
            if element.find_parent("nav") or element.find_parent("footer"):
                continue

            text = " ".join(element.get_text(" ", strip=True).split())
            if not text:
                continue
            normalized = text.casefold()
            if (
                "annuaire des enseignants" in normalized
                or "page personnelle" in normalized
                or normalized in social_labels
            ):
                continue

            content.append(text)

        return "\n\n".join(content)

    @staticmethod
    def _extract_internal_links(main: Tag, page_url: str) -> List[Dict[str, str]]:
        links = []
        seen_urls = set()
        page_host = urlparse(page_url).hostname

        for anchor in main.find_all("a", href=True):
            breadcrumb = anchor.find_parent("ol")
            if breadcrumb and "inline-flex" in breadcrumb.get("class", []):
                continue
            if anchor.find_parent("nav") or anchor.find_parent("footer"):
                continue

            label = " ".join(anchor.get_text(" ", strip=True).split())
            if not label:
                continue

            target_url = urljoin(page_url, anchor["href"])
            target_url, _ = urldefrag(target_url)
            parsed_target = urlparse(target_url)
            if parsed_target.hostname != page_host or target_url == page_url:
                continue
            if target_url in seen_urls:
                continue

            seen_urls.add(target_url)
            links.append({"text": label, "url": target_url})

        return links
