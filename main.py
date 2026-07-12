#!/usr/bin/env python3
"""
Thai-speaking worker job alert monitor for Taiwan.

Searches public job pages or parses imported files, scores postings for fit,
validates open direct job URLs, and exports CSV + Excel workbooks.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import email
import email.utils
import html
import imaplib
import mailbox
import os
import re
import smtplib
import sys
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from email.message import EmailMessage, Message
from email.policy import default
from html.parser import HTMLParser
from pathlib import Path
from typing import Iterable, Iterator
from urllib.parse import quote, quote_plus, urljoin, urlparse, urlsplit, urlunsplit

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover - handled at runtime
    Workbook = None


OUTPUT_COLUMNS = [
    "Date Found",
    "Platform",
    "Job Title",
    "Company",
    "Location",
    "Salary",
    "Job URL",
    "Required Languages",
    "Industry",
    "Work Permit Mentioned",
    "Match Score",
    "Risk Level",
    "Notes",
]

RISK_ORDER = {"Low": 0, "Medium": 1, "High": 2}

IMBA_ROLE_PATTERNS = [
    r"\bmanager\b",
    r"\bsenior\b",
    r"\blead\b",
    r"\bstrategy\b",
    r"\bstrategic\b",
    r"\bbusiness development\b",
    r"\bpartnerships?\b",
    r"\bproduct manager\b",
    r"\bproduct marketing\b",
    r"\bmarket operations\b",
    r"\bmarketing operations\b",
    r"\bmarketing specialist\b",
    r"\bgrowth\b",
    r"\bgo[- ]?to[- ]?market\b",
    r"\binternational sales\b",
    r"\bexport sales\b",
    r"\baccount manager\b",
    r"\bcountry manager\b",
    r"\bregional\b",
    r"\bmarket expansion\b",
    r"\bcross[- ]?border\b",
    r"\be[- ]?commerce operations\b",
    r"\bcustomer success manager\b",
    r"\bproject manager\b",
]

ENTRY_LEVEL_PATTERNS = [
    r"\bintern(?:ship)?\b",
    r"\bassistant(?!\s+manager)\b",
    r"\bclerk\b",
    r"\btrainee\b",
    r"\bpart[- ]?time\b",
    r"\bhourly\b",
    r"\bper\s+hour\b",
    r"/\s*hour\b",
    r"\bstudent\b",
]

NON_IMBA_TITLE_PATTERNS = [
    r"\bcustomer support\b",
    r"\bcustomer service\b",
    r"\bteammate\b",
    r"\btranslator\b",
    r"\btranslation\b",
    r"\bcontent editor\b",
    r"\bcounter\b",
    r"\bcashier\b",
    r"\brestaurant\b",
]

TAIWAN_LOCATION_PATTERNS = [
    r"\btaiwan\b",
    r"\btaipei\b",
    r"\bnew taipei\b",
    r"\btaoyuan\b",
    r"\bhsinchu\b",
    r"\btaichung\b",
    r"\btainan\b",
    r"\bkaohsiung\b",
]

TAIWAN_PHYSICAL_LOCATION_PATTERNS = [
    r"\btaiwan\b",
    r"\btaipei\b",
    r"\bnew taipei\b",
    r"\btaoyuan\b",
    r"\bhsinchu\b",
    r"\btaichung\b",
    r"\btainan\b",
    r"\bkaohsiung\b",
]

GENERIC_JOB_URL_PATTERNS = [
    r"/badges/",
    r"/jobs/search",
    r"/companies\?",
    r"/careers/?$",
    r"/jobs/?$",
    r"/search/?",
]

DEFAULT_PUBLIC_QUERIES = [
    "Thai business development Taiwan",
    "Thai Thailand market Taiwan",
    "Southeast Asia growth Taiwan",
    "Thailand marketing operations Taiwan",
    "Thai e-commerce operations Taiwan",
    "Thailand partnership Taiwan",
    "Thai international sales Taiwan",
]

PUBLIC_SEARCH_SOURCES = [
    ("LinkedIn", "https://www.linkedin.com/jobs/search/?keywords={query}&location=Taiwan"),
    ("104", "https://www.104.com.tw/jobs/search/?keyword={query}&area=6001001000"),
    ("Cake", "https://www.cake.me/jobs/open?locale=en"),
    ("Yourator", "https://www.yourator.co/jobs?query={query}"),
    ("Indeed", "https://tw.indeed.com/jobs?q={query}&l=Taiwan"),
    ("Public Web Index", "https://www.bing.com/search?format=rss&q={query}+Taiwan+jobs"),
]

CLOSED_ROLE_PATTERNS = [
    r"\bthis role is now closed\b",
    r"\bthis job is now closed\b",
    r"\bthis position is now closed\b",
    r"\bthis job is no longer accepting applicants\b",
    r"\bthis job is no longer accepting applicants?\b",
    r"\bjob is closed\b",
    r"\brole is closed\b",
    r"\bposition is closed\b",
    r"\bno longer accepting applications\b",
    r"\bno longer accepting applicants\b",
    r"\bnot accepting applications\b",
    r"\bcurrently not accepting applications\b",
    r"\bapplications for this position are currently unavailable\b",
    r"\bopportunity is not open\b",
    r"\bunavailable\b",
    r"\bapplications? closed\b",
    r"\b404 page not found\b",
    r"\bpage not found\b",
    r"\bjob was removed\b",
    r"\bjob has been removed\b",
    r"\bposting has expired\b",
    r"\bthis job has expired\b",
    r"\bthis position has been filled\b",
    "\u5229\u7528\u4e0d\u53ef",
    "\u73fe\u5728\u3001\u3053\u306e\u8077\u7a2e\u3078\u306e\u5fdc\u52df\u306f\u53d7\u3051\u4ed8\u3051\u3066\u3044\u307e\u305b\u3093",
    "\u8077\u7f3a\u5df2\u95dc\u9589",
    "\u4f60\u8981\u627e\u7684\u8077\u7f3a\u5df2\u95dc\u9589",
    "\u9019\u500b\u5de5\u4f5c\u6a5f\u6703\u5df2\u505c\u6b62\u63a5\u53d7\u61c9\u5fb5",
    "\u5df2\u505c\u6b62\u63a5\u53d7\u61c9\u5fb5",
    "\u5df2\u505c\u6b62\u62db\u52df",
    "\u8077\u7f3a\u5df2\u984d\u6eff",
    "\u505c\u6b62\u61c9\u5fb5",
    "\u4e0d\u518d\u53d7\u7406\u61c9\u5fb5",
    r"職缺已關閉",
    r"已停止招募",
    r"職缺已額滿",
    r"停止應徵",
    r"不再受理應徵",
]

TARGET_ROLE_KEYWORDS = [
    "thai",
    "thailand",
    "thai market",
    "sea",
    "southeast asia",
    "e-commerce operations",
    "ecommerce operations",
    "customer success",
    "customer support",
    "localization",
    "thai translator",
    "international sales",
    "export sales",
    "marketing specialist",
    "import export coordinator",
]

POSITIVE_SIGNALS = {
    "thai_market": (
        25,
        [
            r"\bthai\b",
            r"\bthailand\b",
            r"thai\s+market",
            r"泰文",
            r"泰語",
            r"泰国",
            r"泰國",
        ],
        "Thai/Thailand signal",
    ),
    "sea": (
        14,
        [r"\bsea\b", r"southeast\s+asia", r"south[- ]?east\s+asia", r"東南亞", r"东南亚"],
        "SEA/Southeast Asia signal",
    ),
    "target_role": (
        12,
        [
            r"e[- ]?commerce operations",
            r"customer success",
            r"customer support",
            r"locali[sz]ation",
            r"translator",
            r"translation",
            r"international sales",
            r"export sales",
            r"marketing specialist",
            r"import export coordinator",
            r"market operations",
        ],
        "target role signal",
    ),
    "growth_industry": (
        10,
        [
            r"e[- ]?commerce",
            r"\bsaas\b",
            r"\bapp\b",
            r"\bmobile\b",
            r"\bgame\b",
            r"\bgaming\b",
            r"\btravel\b",
            r"\bexport\b",
            r"\bimport\b",
            r"logistics",
        ],
        "preferred industry signal",
    ),
    "thai_language_required": (
        22,
        [
            r"thai\s+(?:language|speaker|required|native|fluent|proficient)",
            r"(?:native|fluent|proficient)\s+thai",
            r"泰文.{0,12}(?:必|精通|流利|母語)",
            r"泰語.{0,12}(?:必|精通|流利|母語)",
        ],
        "Thai language requirement",
    ),
    "visa_support": (
        14,
        [
            r"visa\s+sponsor",
            r"visa\s+support",
            r"work\s+permit\s+(?:support|sponsor|provided|assistance)",
            r"arc\s+(?:support|sponsor|assistance)",
            r"協助.{0,8}(?:工作證|居留證)",
            r"(?:工作證|居留證).{0,8}協助",
        ],
        "visa/work permit support",
    ),
    "good_location": (
        8,
        [
            r"\btaipei\b",
            r"new\s+taipei",
            r"\bremote\b",
            r"hybrid",
            r"台北",
            r"臺北",
            r"新北",
            r"遠端",
        ],
        "Taipei/New Taipei/remote",
    ),
    "imba_business_scope": (
        18,
        IMBA_ROLE_PATTERNS,
        "IMBA-level business scope",
    ),
    "regional_market_scope": (
        12,
        [
            r"\bapac\b",
            r"\bglobal\b",
            r"\binternational\b",
            r"\bcross[- ]?border\b",
            r"\boverseas?\b",
            r"\bnew markets?\b",
            r"\bmarket expansion\b",
            r"\bgo[- ]?to[- ]?market\b",
            r"\bgtm\b",
        ],
        "regional/global market scope",
    ),
    "enterprise_commercial_scope": (
        8,
        [
            r"\benterprise\b",
            r"\bbanks?\b",
            r"\bfinancial institutions?\b",
            r"\bfull sales cycle\b",
            r"\bstrategic partners?\b",
            r"\bc[- ]?level\b",
            r"\bexecutive stakeholders?\b",
            r"\bconsultative sales\b",
            r"\bsolution sales\b",
            r"\bpartnership growth\b",
        ],
        "enterprise/commercial scope",
    ),
    "senior_experience_scope": (
        16,
        [
            r"\b[3-9]\+?\s+years\b",
            r"\b[1-9][0-9]\+?\s+years\b",
            r"\bsenior executives?\b",
            r"\benterprise-level clients?\b",
            r"\brevenue growth\b",
            r"\bsales strategy\b",
            r"\bstrategic planning\b",
            r"\bsolution strategy\b",
            r"\bmarket analysis\b",
            r"\bstakeholder management\b",
        ],
        "senior experience/commercial maturity",
    ),
}

NEGATIVE_SIGNALS = {
    "part_time": (
        -16,
        [r"part[- ]?time", r"兼職", r"工讀"],
        "part-time signal",
    ),
    "hourly": (
        -14,
        [r"hourly", r"per\s+hour", r"/\s*hour", r"時薪", r"每小時"],
        "hourly wage signal",
    ),
    "restaurant_counter": (
        -22,
        [
            r"restaurant",
            r"cafe",
            r"waiter",
            r"waitress",
            r"kitchen",
            r"counter\s+service",
            r"cashier",
            r"餐廳",
            r"咖啡",
            r"外場",
            r"內場",
            r"櫃台",
            r"收銀",
        ],
        "restaurant/counter service risk",
    ),
    "unclear_description": (
        -8,
        [r"details\s+tbd", r"job\s+details\s+not\s+provided", r"職務內容.{0,8}未提供"],
        "unclear job description",
    ),
}

LANGUAGE_PATTERNS = {
    "Thai": [r"\bthai\b", r"泰文", r"泰語", r"泰国", r"泰國"],
    "English": [r"\benglish\b", r"英文", r"英語"],
    "Mandarin Chinese": [r"\bmandarin\b", r"\bchinese\b", r"中文", r"國語", r"普通話"],
    "Japanese": [r"\bjapanese\b", r"日文", r"日語"],
    "Vietnamese": [r"\bvietnamese\b", r"越南文", r"越南語"],
    "Indonesian": [r"\bindonesian\b", r"印尼文", r"印尼語"],
}

INDUSTRY_PATTERNS = [
    ("E-commerce", [r"e[- ]?commerce", r"marketplace", r"shopify", r"蝦皮", r"電商"]),
    ("SaaS", [r"\bsaas\b", r"software as a service"]),
    ("App / Mobile", [r"\bapp\b", r"mobile", r"ios", r"android"]),
    ("Gaming", [r"\bgame\b", r"gaming", r"遊戲"]),
    ("Travel", [r"travel", r"tourism", r"旅遊"]),
    ("Import / Export", [r"\bimport\b", r"\bexport\b", r"logistics", r"貿易", r"進出口"]),
    ("Customer Support", [r"customer support", r"customer service", r"客服"]),
    ("Marketing", [r"marketing", r"行銷"]),
]

FIELD_ALIASES = {
    "date found": "Date Found",
    "date": "Date Found",
    "found": "Date Found",
    "platform": "Platform",
    "source": "Platform",
    "job title": "Job Title",
    "title": "Job Title",
    "position": "Job Title",
    "role": "Job Title",
    "company": "Company",
    "employer": "Company",
    "location": "Location",
    "salary": "Salary",
    "compensation": "Salary",
    "pay": "Salary",
    "job url": "Job URL",
    "url": "Job URL",
    "link": "Job URL",
    "required languages": "Required Languages",
    "languages": "Required Languages",
    "language": "Required Languages",
    "industry": "Industry",
    "work permit mentioned": "Work Permit Mentioned",
    "work permit": "Work Permit Mentioned",
    "visa": "Work Permit Mentioned",
    "description": "Notes",
    "notes": "Notes",
}


@dataclass
class SourceDocument:
    platform: str
    text: str
    date_found: str = ""
    source_path: str = ""


@dataclass
class Posting:
    date_found: str = ""
    platform: str = ""
    job_title: str = ""
    company: str = ""
    location: str = ""
    salary: str = ""
    job_url: str = ""
    required_languages: str = ""
    industry: str = ""
    work_permit_mentioned: str = "Unclear"
    match_score: int = 0
    risk_level: str = "Medium"
    notes: list[str] = field(default_factory=list)
    raw_text: str = ""

    def to_row(self) -> dict[str, str | int]:
        return {
            "Date Found": self.date_found,
            "Platform": self.platform,
            "Job Title": self.job_title,
            "Company": self.company,
            "Location": self.location,
            "Salary": self.salary,
            "Job URL": self.job_url,
            "Required Languages": self.required_languages,
            "Industry": self.industry,
            "Work Permit Mentioned": self.work_permit_mentioned,
            "Match Score": self.match_score,
            "Risk Level": self.risk_level,
            "Notes": "; ".join(dict.fromkeys(n for n in self.notes if n)),
        }


class TextExtractor(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in {"br", "p", "div", "li", "tr", "h1", "h2", "h3"}:
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        self.parts.append(data)

    def get_text(self) -> str:
        return normalize_text(" ".join(self.parts))


def html_to_text(raw_html: str) -> str:
    parser = TextExtractor()
    parser.feed(raw_html)
    return html.unescape(parser.get_text())


def normalize_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n[ \t]+", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def today() -> str:
    return dt.date.today().isoformat()


def read_text_file(path: Path) -> str:
    for encoding in ("utf-8-sig", "utf-8", "big5", "cp950", "latin-1"):
        try:
            return path.read_text(encoding=encoding)
        except UnicodeDecodeError:
            continue
    return path.read_text(errors="replace")


def message_body(msg: Message | EmailMessage) -> str:
    plain_parts: list[str] = []
    html_parts: list[str] = []

    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            disposition = part.get_content_disposition()
            if disposition == "attachment":
                continue
            payload = part.get_payload(decode=True)
            if payload is None:
                continue
            charset = part.get_content_charset() or "utf-8"
            text = payload.decode(charset, errors="replace")
            if content_type == "text/plain":
                plain_parts.append(text)
            elif content_type == "text/html":
                html_parts.append(html_to_text(text))
    else:
        payload = msg.get_payload(decode=True)
        if payload is None:
            raw = str(msg.get_payload())
        else:
            raw = payload.decode(msg.get_content_charset() or "utf-8", errors="replace")
        if msg.get_content_type() == "text/html":
            html_parts.append(html_to_text(raw))
        else:
            plain_parts.append(raw)

    return normalize_text("\n\n".join(plain_parts or html_parts))


def parsed_email_date(msg: Message | EmailMessage) -> str:
    raw_date = msg.get("Date")
    if not raw_date:
        return today()
    try:
        parsed = email.utils.parsedate_to_datetime(raw_date)
        return parsed.date().isoformat()
    except (TypeError, ValueError):
        return today()


def iter_input_files(inputs: list[str]) -> Iterator[Path]:
    for item in inputs:
        path = Path(item)
        if path.is_dir():
            for child in sorted(path.rglob("*")):
                if child.is_file() and child.suffix.lower() in {
                    ".txt",
                    ".html",
                    ".htm",
                    ".eml",
                    ".mbox",
                    ".csv",
                }:
                    yield child
        elif path.is_file():
            yield path
        else:
            print(f"Warning: input path not found: {path}", file=sys.stderr)


def read_imported_documents(inputs: list[str]) -> list[SourceDocument]:
    docs: list[SourceDocument] = []
    for path in iter_input_files(inputs):
        suffix = path.suffix.lower()
        platform = path.stem
        if suffix in {".html", ".htm"}:
            docs.append(SourceDocument(platform, html_to_text(read_text_file(path)), today(), str(path)))
        elif suffix == ".eml":
            msg = email.message_from_bytes(path.read_bytes(), policy=default)
            docs.append(SourceDocument(platform, message_body(msg), parsed_email_date(msg), str(path)))
        elif suffix == ".mbox":
            for idx, msg in enumerate(mailbox.mbox(path), start=1):
                body = message_body(msg)
                subject = msg.get("Subject", f"message {idx}")
                docs.append(SourceDocument(f"{platform}: {subject}", body, parsed_email_date(msg), str(path)))
        elif suffix == ".csv":
            docs.extend(read_csv_documents(path))
        else:
            docs.append(SourceDocument(platform, normalize_text(read_text_file(path)), today(), str(path)))
    return docs


def read_csv_documents(path: Path) -> list[SourceDocument]:
    docs: list[SourceDocument] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            return docs
        for row_number, row in enumerate(reader, start=2):
            normalized = {normalize_key(k): v for k, v in row.items() if k}
            mapped: dict[str, str] = {}
            for key, value in normalized.items():
                canonical = FIELD_ALIASES.get(key, key.title())
                mapped[canonical] = (value or "").strip()
            text = "\n".join(f"{key}: {value}" for key, value in mapped.items() if value)
            platform = mapped.get("Platform") or path.stem
            date_found = mapped.get("Date Found") or today()
            docs.append(SourceDocument(platform, text, date_found, f"{path}:{row_number}"))
    return docs


def fetch_gmail_documents(
    user: str,
    app_password: str,
    folder: str = "INBOX",
    query: str = "ALL",
    limit: int = 50,
) -> list[SourceDocument]:
    docs: list[SourceDocument] = []
    with imaplib.IMAP4_SSL("imap.gmail.com") as client:
        client.login(user, app_password)
        client.select(folder)
        status, data = client.search(None, query)
        if status != "OK":
            raise RuntimeError(f"Gmail IMAP search failed: {status}")
        ids = data[0].split()[-limit:]
        for msg_id in ids:
            status, payload = client.fetch(msg_id, "(RFC822)")
            if status != "OK":
                continue
            raw = payload[0][1]
            msg = email.message_from_bytes(raw, policy=default)
            subject = msg.get("Subject", "Gmail message")
            docs.append(SourceDocument(f"Gmail: {subject}", message_body(msg), parsed_email_date(msg), "gmail"))
    return docs


def fetch_public_web_documents(
    queries: list[str],
    *,
    max_pages: int = 40,
    max_links_per_search: int = 6,
    timeout: int = 20,
) -> list[SourceDocument]:
    docs: list[SourceDocument] = []
    seen_urls: set[str] = set()

    for platform, template in PUBLIC_SEARCH_SOURCES:
        for query in queries:
            if len(docs) >= max_pages:
                return docs
            search_url = template.replace("{query}", quote_plus(query))
            try:
                search_html = fetch_url(search_url, timeout=timeout)
            except RuntimeError as exc:
                print(f"Warning: public search failed for {platform} ({query}): {exc}", file=sys.stderr)
                continue

            links = extract_public_job_links(search_html, search_url, platform)
            for job_url in links[:max_links_per_search]:
                if len(docs) >= max_pages:
                    return docs
                normalized = normalize_url_for_blocklist(job_url)
                if normalized in seen_urls:
                    continue
                seen_urls.add(normalized)
                try:
                    job_html = fetch_url(job_url, timeout=timeout)
                except RuntimeError as exc:
                    docs.append(
                        SourceDocument(
                            platform,
                            f"Platform: {platform}\nJob URL: {job_url}\nNotes: Public page fetch failed: {exc}",
                            today(),
                            job_url,
                        )
                    )
                    continue
                page_text = html_to_text(job_html)
                title = extract_html_title(job_html)
                docs.append(
                    SourceDocument(
                        platform,
                        normalize_text(
                            "\n".join(
                                [
                                    f"Platform: {platform}",
                                    f"Job URL: {job_url}",
                                    f"Job Title: {title}" if title else "",
                                    page_text,
                                ]
                            )
                        ),
                        today(),
                        job_url,
                    )
                )
    return docs


def prepare_url_for_request(url: str) -> str:
    parts = urlsplit(url.strip())
    netloc = parts.netloc
    if parts.hostname and any(ord(char) > 127 for char in parts.hostname):
        ascii_hostname = parts.hostname.encode("idna").decode("ascii")
        netloc = netloc.replace(parts.hostname, ascii_hostname)
    path = quote(parts.path, safe="/%:@!$&'()*+,;=-._~")
    query = quote(parts.query, safe="=&%/:;+?,@!$'()*-._~[]")
    fragment = quote(parts.fragment, safe="=&%/:;+?,@!$'()*-._~[]")
    return urlunsplit((parts.scheme, netloc, path, query, fragment))


def fetch_url(url: str, *, timeout: int) -> str:
    request_url = prepare_url_for_request(url)
    request = urllib.request.Request(
        request_url,
        headers={
            "User-Agent": "Mozilla/5.0 job-alert-public-search",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        },
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            status = getattr(response, "status", 200)
            if not 200 <= status < 400:
                raise RuntimeError(f"HTTP {status}")
            return response.read(2_000_000).decode("utf-8", errors="ignore")
    except urllib.error.HTTPError as exc:
        raise RuntimeError(f"HTTP {exc.code}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(str(exc.reason)) from exc
    except TimeoutError as exc:
        raise RuntimeError("timeout") from exc


def extract_public_job_links(raw_html: str, source_url: str, platform: str) -> list[str]:
    links: list[str] = []
    seen: set[str] = set()

    def add_candidate(href: str) -> None:
        href = html.unescape(href).strip()
        if not href or href.startswith(("#", "mailto:", "tel:", "javascript:")):
            return
        url = urljoin(source_url, href)
        if not is_probable_direct_job_url(url, platform):
            return
        normalized = normalize_url_for_blocklist(url)
        if normalized in seen:
            return
        seen.add(normalized)
        links.append(url)

    for match in re.finditer(r"""href\s*=\s*["']([^"']+)["']""", raw_html, flags=re.I):
        add_candidate(match.group(1))

    for match in re.finditer(r"<link>(.*?)</link>", raw_html, flags=re.I | re.S):
        add_candidate(match.group(1))

    searchable_html = html.unescape(raw_html).replace(r"\u002F", "/").replace(r"\/", "/")
    direct_patterns = [
        r"https?://(?:www\.)?linkedin\.com/jobs/view/[0-9A-Za-z_-]+[^\"'<>\s]*",
        r"https?://(?:www\.)?104\.com\.tw/job/[0-9A-Za-z]+[^\"'<>\s]*",
        r"https?://(?:www\.)?cake\.me/companies/[^\"'<>\s]+/jobs/[^\"'<>\s]+",
        r"https?://(?:www\.)?yourator\.co/companies/[^\"'<>\s]+/jobs/[^\"'<>\s]+",
        r"https?://(?:tw\.)?indeed\.com/viewjob\?[^\"'<>\s]*\bjk=[^\"'<>\s]+",
        r"/companies/[^\"'<>\s]+/jobs/[^\"'<>\s]+",
        r"/job/[0-9A-Za-z]+[^\"'<>\s]*",
        r"/jobs/view/[0-9A-Za-z_-]+[^\"'<>\s]*",
        r"/viewjob\?[^\"'<>\s]*\bjk=[^\"'<>\s]+",
    ]
    for pattern in direct_patterns:
        for match in re.finditer(pattern, searchable_html, flags=re.I):
            add_candidate(match.group(0))

    return links


def is_probable_direct_job_url(url: str, platform: str) -> bool:
    parsed = urlparse(url)
    host = parsed.netloc.lower().replace("www.", "")
    path = parsed.path.lower()
    query = parsed.query.lower()
    if not parsed.scheme.startswith("http") or not host:
        return False
    if has_any(url, GENERIC_JOB_URL_PATTERNS):
        return False
    if "linkedin.com" in host:
        return "/jobs/view/" in path
    if "104.com.tw" in host:
        return re.search(r"/job/[0-9a-z]+", path) is not None
    if "cake.me" in host or "cakeresume.com" in host:
        return re.search(r"/companies/[^/]+/jobs/", path) is not None
    if "yourator.co" in host:
        return "/companies/" in path and "/jobs/" in path
    if "indeed." in host:
        return "/viewjob" in path or "jk=" in query
    return "/job" in path or "/jobs/" in path or platform.lower() in host


def extract_html_title(raw_html: str) -> str:
    match = re.search(r"<title[^>]*>(.*?)</title>", raw_html, flags=re.I | re.S)
    if not match:
        return ""
    title = html_to_text(match.group(1))
    return re.sub(r"\s*[-|]\s*(LinkedIn|104|Cake|Yourator|Indeed).*$", "", title, flags=re.I).strip()


def normalize_key(key: str) -> str:
    return re.sub(r"\s+", " ", key.strip().lower())


def normalize_url_for_blocklist(url: str) -> str:
    parsed = urlparse(url.strip())
    if not parsed.scheme or not parsed.netloc:
        return url.strip().rstrip("/").lower()
    path = parsed.path.rstrip("/")
    return f"{parsed.scheme.lower()}://{parsed.netloc.lower()}{path}".lower()


def load_url_list(path: str) -> set[str]:
    if not path:
        return set()
    file_path = Path(path)
    if not file_path.exists():
        return set()
    excluded: set[str] = set()
    for line in read_text_file(file_path).splitlines():
        clean = line.strip()
        if not clean or clean.startswith("#"):
            continue
        excluded.add(normalize_url_for_blocklist(clean))
    return excluded


def load_excluded_urls(path: str) -> set[str]:
    return load_url_list(path)


def parse_key_value_block(block: str) -> dict[str, str]:
    fields: dict[str, str] = {}
    current_key = ""
    for raw_line in block.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        match = re.match(r"^([A-Za-z][A-Za-z /_-]{1,40})\s*:\s*(.+)$", line)
        if match:
            key = FIELD_ALIASES.get(normalize_key(match.group(1)), match.group(1).strip())
            fields[key] = match.group(2).strip()
            current_key = key
        elif current_key and current_key in {"Notes", "Description"}:
            fields[current_key] = f"{fields[current_key]} {line}"
    return fields


def split_candidate_blocks(text: str) -> list[str]:
    text = normalize_text(text)
    if not text:
        return []

    divider_blocks = [
        b.strip()
        for b in re.split(r"(?m)^\s*(?:-{3,}|={3,}|\*{3,})\s*$", text)
        if b.strip()
    ]
    if len(divider_blocks) > 1:
        return divider_blocks

    title_blocks = [b.strip() for b in re.split(r"(?=^Job Title\s*:)", text, flags=re.I | re.M) if b.strip()]
    if len(title_blocks) > 1:
        return title_blocks

    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    jobish = [p for p in paragraphs if looks_like_job_posting(p)]
    return jobish or [text]


def looks_like_job_posting(text: str) -> bool:
    low = text.lower()
    has_target = any(keyword in low for keyword in TARGET_ROLE_KEYWORDS)
    has_job_terms = bool(re.search(r"\b(job|role|position|hiring|career|vacancy|職缺|徵才|職位)\b", low))
    has_link = bool(extract_url(text))
    return has_target or (has_job_terms and has_link)


def extract_postings(docs: Iterable[SourceDocument], salary_threshold: int) -> list[Posting]:
    postings: list[Posting] = []
    seen: set[tuple[str, str, str]] = set()
    for doc in docs:
        if doc.source_path.lower().startswith(("http://", "https://")):
            blocks = [doc.text]
        else:
            blocks = split_candidate_blocks(doc.text)
        for block in blocks:
            posting = build_posting(block, doc, salary_threshold)
            if not looks_like_job_posting(posting.raw_text):
                continue
            key = (
                posting.job_title.lower(),
                posting.company.lower(),
                posting.job_url.lower(),
            )
            if key in seen:
                continue
            seen.add(key)
            postings.append(posting)
    postings.sort(key=lambda p: (p.match_score, p.date_found), reverse=True)
    return postings


def build_posting(block: str, doc: SourceDocument, salary_threshold: int) -> Posting:
    fields = parse_key_value_block(block)
    combined = "\n".join([block, fields.get("Notes", "")])
    posting = Posting(
        date_found=fields.get("Date Found") or doc.date_found or today(),
        platform=fields.get("Platform") or infer_platform(doc.platform, fields.get("Job URL", "")),
        job_title=fields.get("Job Title") or infer_title(block),
        company=fields.get("Company") or infer_company(block),
        location=fields.get("Location") or infer_labeled_value(block, "location"),
        salary=fields.get("Salary") or infer_salary(block),
        job_url=fields.get("Job URL") or extract_url(block),
        required_languages=fields.get("Required Languages") or infer_languages(combined),
        industry=fields.get("Industry") or infer_industry(combined),
        work_permit_mentioned=fields.get("Work Permit Mentioned") or infer_work_permit(combined),
        raw_text=combined,
    )
    score_posting(posting, salary_threshold)
    return posting


def infer_platform(source_label: str, url: str) -> str:
    if url:
        host = urlparse(url).netloc.replace("www.", "")
        if host:
            return host
    return source_label or "Imported Email/Text"


def infer_title(text: str) -> str:
    labeled = infer_labeled_value(text, "job title|title|position|role")
    if labeled:
        return labeled
    for line in text.splitlines():
        clean = line.strip(" -|\t")
        if 5 <= len(clean) <= 90 and re.search(
            r"thai|market|customer|support|success|sales|marketing|translator|locali[sz]ation|operations|coordinator",
            clean,
            re.I,
        ):
            return clean
    return "Unknown"


def infer_company(text: str) -> str:
    return infer_labeled_value(text, "company|employer") or "Unknown"


def infer_labeled_value(text: str, label_pattern: str) -> str:
    match = re.search(rf"(?im)^\s*(?:{label_pattern})\s*[:\-]\s*(.+?)\s*$", text)
    if not match:
        return ""
    return match.group(1).strip()


def infer_salary(text: str) -> str:
    labeled = infer_labeled_value(text, "salary|compensation|pay")
    if labeled:
        return labeled
    match = re.search(
        r"(?:NT\$|NTD|TWD|新臺幣|新台幣)\s*[\d,]+(?:\s*[~-]\s*(?:NT\$|NTD|TWD)?\s*[\d,]+)?(?:\s*/?\s*(?:month|monthly|月|year|annual|hour|hr|小時))?",
        text,
        re.I,
    )
    return match.group(0).strip() if match else ""


def extract_url(text: str) -> str:
    match = re.search(r"https?://[^\s<>)\"']+", text)
    return match.group(0).rstrip(".,;") if match else ""


def infer_languages(text: str) -> str:
    found: list[str] = []
    for language, patterns in LANGUAGE_PATTERNS.items():
        if any(re.search(pattern, text, re.I) for pattern in patterns):
            found.append(language)
    return ", ".join(found) if found else "Unclear"


def infer_industry(text: str) -> str:
    found: list[str] = []
    for industry, patterns in INDUSTRY_PATTERNS:
        if any(re.search(pattern, text, re.I) for pattern in patterns):
            found.append(industry)
    return ", ".join(found) if found else "Unclear"


def infer_work_permit(text: str) -> str:
    if re.search(r"visa\s+sponsor|visa\s+support|work\s+permit\s+(?:support|sponsor|provided|assistance)|arc\s+(?:support|assistance)|協助.{0,8}(?:工作證|居留證)", text, re.I):
        return "Yes"
    if re.search(r"no\s+visa|no\s+work\s+permit|must\s+already\s+have\s+(?:arc|work rights)|不協助.{0,8}(?:工作證|居留證)", text, re.I):
        return "No"
    if re.search(r"work\s+permit|visa|arc|工作證|居留證", text, re.I):
        return "Mentioned, unclear"
    return "Unclear"


def has_any(text: str, patterns: list[str]) -> bool:
    return any(re.search(pattern, text, re.I) for pattern in patterns)


def posting_search_text(posting: Posting) -> str:
    return "\n".join(
        [
            posting.raw_text,
            posting.job_title,
            posting.company,
            posting.location,
            posting.salary,
            posting.required_languages,
            posting.industry,
            posting.work_permit_mentioned,
        ]
    )


def score_posting(posting: Posting, salary_threshold: int) -> None:
    text = posting_search_text(posting)
    score = 0
    notes: list[str] = []

    for points, patterns, label in POSITIVE_SIGNALS.values():
        if has_any(text, patterns):
            score += points
            notes.append(f"+{points} {label}")

    for points, patterns, label in NEGATIVE_SIGNALS.values():
        if has_any(text, patterns):
            score += points
            notes.append(f"{points} {label}")

    salary_info = parse_salary_amounts(posting.salary or posting.raw_text)
    if salary_info["monthly_max"] and salary_info["monthly_max"] >= salary_threshold:
        score += 16
        notes.append(f"+16 salary appears >= NT${salary_threshold:,}/month")
    elif salary_info["hourly"]:
        score -= 12
        notes.append("-12 salary appears hourly")
    elif not posting.salary or posting.salary.lower() in {"unclear", "negotiable", "面議"}:
        score -= 10
        notes.append("-10 unclear salary")

    if posting.job_title == "Unknown":
        score -= 8
        notes.append("-8 title not detected")
    if posting.company == "Unknown":
        score -= 4
        notes.append("-4 company not detected")
    if posting.job_url and "linkedin.com" in posting.job_url.lower():
        notes.append("Public LinkedIn job URL will be kept only if it opens and does not show closed-role wording")

    posting.match_score = max(0, min(score, 100))
    posting.risk_level = risk_level(posting, salary_info)
    posting.notes.extend(notes)


def filter_postings(
    postings: list[Posting],
    *,
    profile: str,
    min_score: int | None,
    max_risk: str,
    salary_threshold: int,
    exclude_entry_level: bool,
    require_imba_signal: bool,
    exclude_below_threshold_salary: bool,
    taiwan_only: bool,
    exclude_taiwan_manager_roles: bool,
    excluded_urls: set[str] | None = None,
    closed_role_urls: set[str] | None = None,
) -> tuple[list[Posting], list[Posting]]:
    if profile == "imba":
        min_score = 40 if min_score is None else min_score
        exclude_entry_level = True
        require_imba_signal = True
        exclude_below_threshold_salary = True
        taiwan_only = True

    risk_limit = RISK_ORDER[max_risk]
    included: list[Posting] = []
    excluded: list[Posting] = []

    for posting in postings:
        reasons = imba_filter_reasons(
            posting,
            min_score=min_score,
            risk_limit=risk_limit,
            salary_threshold=salary_threshold,
            exclude_entry_level=exclude_entry_level,
            require_imba_signal=require_imba_signal,
            exclude_below_threshold_salary=exclude_below_threshold_salary,
            taiwan_only=taiwan_only,
            exclude_taiwan_manager_roles=exclude_taiwan_manager_roles,
            excluded_urls=excluded_urls or set(),
            closed_role_urls=closed_role_urls or set(),
        )
        if reasons:
            posting.notes.append("Filtered out: " + ", ".join(reasons))
            excluded.append(posting)
        else:
            included.append(posting)

    included.sort(key=lambda p: (p.match_score, p.date_found), reverse=True)
    excluded.sort(key=lambda p: (p.match_score, p.date_found), reverse=True)
    return included, excluded


def validate_posting_links(postings: list[Posting], timeout: int = 15) -> tuple[list[Posting], list[Posting]]:
    kept: list[Posting] = []
    rejected: list[Posting] = []
    for posting in postings:
        valid, reason = validate_url(posting.job_url, timeout)
        if valid:
            posting.notes.append("Link validated before sending; no closed-role wording detected")
            kept.append(posting)
        else:
            posting.notes.append(f"Filtered out: invalid or unstable job URL ({reason})")
            rejected.append(posting)
    return kept, rejected


def validate_url(url: str, timeout: int) -> tuple[bool, str]:
    if not url:
        return False, "missing URL"
    if has_any(url, GENERIC_JOB_URL_PATTERNS):
        return False, "generic search/category/careers page, not a direct job page"
    request = urllib.request.Request(
        prepare_url_for_request(url),
        headers={
            "User-Agent": "Mozilla/5.0 job-alert-link-checker",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        },
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            status = getattr(response, "status", 200)
            final_url = response.geturl()
            if 200 <= status < 400:
                if has_any(final_url, GENERIC_JOB_URL_PATTERNS):
                    return False, f"redirected to generic page: {final_url}"
                page_text = response.read(2_000_000).decode("utf-8", errors="ignore")
                if has_any(page_text, CLOSED_ROLE_PATTERNS):
                    return False, "page says the role is closed or no longer accepting applications"
                return True, f"HTTP {status}"
            return False, f"HTTP {status}"
    except urllib.error.HTTPError as exc:
        return False, f"HTTP {exc.code}"
    except urllib.error.URLError as exc:
        return False, str(exc.reason)
    except TimeoutError:
        return False, "timeout"


def imba_filter_reasons(
    posting: Posting,
    *,
    min_score: int | None,
    risk_limit: int,
    salary_threshold: int,
    exclude_entry_level: bool,
    require_imba_signal: bool,
    exclude_below_threshold_salary: bool,
    taiwan_only: bool,
    exclude_taiwan_manager_roles: bool,
    excluded_urls: set[str],
    closed_role_urls: set[str],
) -> list[str]:
    text = posting_search_text(posting)
    title = posting.job_title
    reasons: list[str] = []

    if normalize_url_for_blocklist(posting.job_url) in excluded_urls:
        reasons.append("URL is on the user exclusion list")
    if normalize_url_for_blocklist(posting.job_url) in closed_role_urls:
        reasons.append("closed role: page shows closed/no longer accepting applications")

    if min_score is not None and posting.match_score < min_score:
        reasons.append(f"score below {min_score}")

    if RISK_ORDER.get(posting.risk_level, 2) > risk_limit:
        reasons.append(f"risk above {risk_name(risk_limit)}")

    has_imba_signal = has_any(text, IMBA_ROLE_PATTERNS)
    if require_imba_signal and not has_imba_signal:
        reasons.append("no IMBA-level strategy, management, growth, sales, or market signal")

    if exclude_entry_level and has_any(text, ENTRY_LEVEL_PATTERNS):
        reasons.append("entry-level, assistant, internship, part-time, or hourly signal")

    if exclude_entry_level and has_any(title, NON_IMBA_TITLE_PATTERNS) and not has_imba_signal:
        reasons.append("support, translator, editor, counter, or service title without senior/business scope")

    salary_info = parse_salary_amounts(posting.salary)
    if exclude_below_threshold_salary and salary_info["monthly_max"] and salary_info["monthly_max"] < salary_threshold:
        reasons.append(f"clear salary below NT${salary_threshold:,}/month")

    if taiwan_only and not has_any(posting.location, TAIWAN_LOCATION_PATTERNS):
        reasons.append("not Taiwan, remote, or hybrid focused")

    if exclude_taiwan_manager_roles and re.search(r"\bmanager\b", title, re.IGNORECASE) and has_any(
        posting.location,
        TAIWAN_PHYSICAL_LOCATION_PATTERNS,
    ):
        reasons.append("manager-title role located in Taiwan")

    return reasons


def risk_name(value: int) -> str:
    for name, rank in RISK_ORDER.items():
        if rank == value:
            return name
    return "High"


def parse_salary(text: str) -> dict[str, int | bool | None]:
    low = text.lower()
    hourly = bool(re.search(r"hour|hr|時薪|每小時|/\s*h", low))
    annual = bool(re.search(r"annual|year|yr|per annum|年薪", low))
    numbers: list[int] = []

    for match in re.finditer(r"(\d+(?:,\d{3})+|\d+(?:\.\d+)?)\s*([kK萬]?)", text):
        raw_number, suffix = match.groups()
        number = float(raw_number.replace(",", ""))
        if suffix.lower() == "k":
            number *= 1000
        elif suffix == "萬":
            number *= 10000
        if number >= 100:
            numbers.append(int(number))

    if not numbers:
        return {"monthly_max": None, "hourly": hourly}

    monthly_values = []
    for number in numbers:
        if annual and number > 120000:
            monthly_values.append(int(number / 12))
        else:
            monthly_values.append(number)

    return {"monthly_max": max(monthly_values), "hourly": hourly}


def parse_salary_amounts(text: str) -> dict[str, int | bool | None]:
    low = text.lower()
    hourly = bool(re.search(r"hour|hr|/\s*h|per\s+hour", low))
    annual = bool(re.search(r"annual|year|yr|per annum", low))
    numbers: list[int] = []

    for match in re.finditer(r"(\d+(?:,\d{3})+|\d+(?:\.\d+)?)\s*([kKmM]?)", text):
        raw_number, suffix = match.groups()
        number = float(raw_number.replace(",", ""))
        if suffix.lower() == "k":
            number *= 1000
        elif suffix.lower() == "m":
            number *= 1000000
        if number >= 100:
            numbers.append(int(number))

    if not numbers:
        return {"monthly_max": None, "hourly": hourly}

    monthly_values = []
    for number in numbers:
        if annual and number > 120000:
            monthly_values.append(int(number / 12))
        else:
            monthly_values.append(number)

    return {"monthly_max": max(monthly_values), "hourly": hourly}


def risk_level(posting: Posting, salary_info: dict[str, int | bool | None]) -> str:
    text = posting.raw_text.lower()
    high_risk = [
        salary_info["hourly"],
        re.search(r"part[- ]?time|兼職|工讀", text, re.I),
        re.search(r"restaurant|counter service|cashier|餐廳|櫃台|收銀", text, re.I),
        posting.salary == "",
    ]
    if any(high_risk) or posting.match_score < 35:
        return "High"
    if posting.work_permit_mentioned in {"No", "Unclear"} or posting.match_score < 65:
        return "Medium"
    return "Low"


def write_csv(postings: list[Posting], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=OUTPUT_COLUMNS)
        writer.writeheader()
        for posting in postings:
            writer.writerow(posting.to_row())


def write_xlsx(postings: list[Posting], path: Path) -> None:
    if Workbook is None:
        raise RuntimeError("openpyxl is required for Excel output. Install with: pip install -r requirements.txt")

    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Ranked Jobs"
    ws.append(OUTPUT_COLUMNS)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    risk_fills = {
        "Low": PatternFill("solid", fgColor="D9EAD3"),
        "Medium": PatternFill("solid", fgColor="FFF2CC"),
        "High": PatternFill("solid", fgColor="F4CCCC"),
    }

    for posting in postings:
        row = posting.to_row()
        ws.append([row[col] for col in OUTPUT_COLUMNS])
        risk_cell = ws.cell(row=ws.max_row, column=OUTPUT_COLUMNS.index("Risk Level") + 1)
        risk_cell.fill = risk_fills.get(str(row["Risk Level"]), PatternFill())

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for column_index, column_name in enumerate(OUTPUT_COLUMNS, start=1):
        max_len = len(column_name)
        for cell in ws[get_column_letter(column_index)]:
            value = "" if cell.value is None else str(cell.value)
            max_len = min(max(max_len, len(value)), 70)
        ws.column_dimensions[get_column_letter(column_index)].width = max_len + 2

    wb.save(path)


def format_email_alert(postings: list[Posting], excluded: list[Posting], args: argparse.Namespace) -> str:
    lines = [
        f"Thai Taiwan job alert - {today()}",
        "",
    ]
    if args.profile == "imba":
        lines.extend(
            [
                "Profile: IMBA graduate roles only",
                "Criteria: business/strategy/growth scope, no entry-level or hourly roles, no clear below-threshold salaries, Taiwan/remote focus.",
                "",
            ]
        )
    if getattr(args, "exclude_taiwan_manager_roles", False):
        lines.extend(
            [
                "Additional exclusion: manager-title positions located in Taiwan are excluded.",
                "",
            ]
        )

    if not postings:
        lines.append("No suitable IMBA-level non-manager roles with validated open links found.")
    else:
        lines.append(f"{len(postings)} role(s) passed the current filter:")
        lines.append("")
        for index, posting in enumerate(postings[: args.max_email_rows], start=1):
            row = posting.to_row()
            lines.extend(
                [
                    f"{index}. {row['Job Title']}",
                    f"   Platform: {row['Platform']}",
                    f"   Company: {row['Company']}",
                    f"   Location: {row['Location']}",
                    f"   Salary: {row['Salary']}",
                    f"   Score/Risk: {row['Match Score']} / {row['Risk Level']}",
                    f"   URL: {row['Job URL']}",
                    f"   Notes: {row['Notes']}",
                    "",
                ]
            )

    if excluded:
        lines.append(f"{len(excluded)} role(s) were excluded by the stricter filters.")

    lines.extend(
        [
            "",
            "This is an automated ranking assistant, not legal advice. Verify salary, work permit eligibility, and job details before applying.",
        ]
    )
    return "\n".join(lines)


def send_email_alert(
    *,
    subject: str,
    body: str,
    to_addr: str,
    cc_addrs: str | None,
    from_addr: str,
    smtp_host: str,
    smtp_port: int,
    smtp_user: str,
    smtp_password: str,
    use_tls: bool,
    attachment_paths: list[Path],
) -> None:
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = from_addr
    msg["To"] = to_addr
    if cc_addrs:
        msg["Cc"] = cc_addrs
    msg.set_content(body)

    for path in attachment_paths:
        if not path.exists():
            continue
        msg.add_attachment(
            path.read_bytes(),
            maintype="application",
            subtype="octet-stream",
            filename=path.name,
        )

    try:
        with smtplib.SMTP(smtp_host, smtp_port) as client:
            if use_tls:
                client.starttls()
            if smtp_user:
                client.login(smtp_user, smtp_password)
            client.send_message(msg)
    except smtplib.SMTPAuthenticationError as exc:
        raise RuntimeError(
            "SMTP authentication failed. Replace the Gmail app password in the local "
            "password secret and in the GitHub Actions SMTP_PASSWORD secret."
        ) from exc


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Parse and rank Taiwan job alerts for Thai-speaking roles.")
    parser.add_argument("--input", "-i", nargs="*", default=[], help="Input files or folders: txt, html, eml, mbox, csv.")
    parser.add_argument("--output-dir", "-o", default="output", help="Folder for ranked_jobs.csv and ranked_jobs.xlsx.")
    parser.add_argument("--salary-threshold", type=int, default=47971, help="Monthly NTD threshold for salary scoring.")
    parser.add_argument("--profile", choices=["default", "imba"], default="default", help="Use stricter IMBA graduate filters.")
    parser.add_argument("--min-score", type=int, default=None, help="Drop postings below this match score.")
    parser.add_argument("--max-risk", choices=["Low", "Medium", "High"], default="High", help="Drop postings above this risk level.")
    parser.add_argument("--exclude-entry-level", action="store_true", help="Drop internships, assistant, part-time, and hourly roles.")
    parser.add_argument("--require-imba-signal", action="store_true", help="Require strategy, management, growth, sales, or market ownership signals.")
    parser.add_argument("--exclude-below-threshold-salary", action="store_true", help="Drop postings with clear salary below --salary-threshold.")
    parser.add_argument("--taiwan-only", action="store_true", help="Drop postings that are not Taiwan, remote, or hybrid focused.")
    parser.add_argument("--exclude-taiwan-manager-roles", action="store_true", help="Drop manager-title roles located in Taiwan.")
    parser.add_argument("--write-excluded", action="store_true", help="Also write excluded_jobs.csv for audit/debugging filtered alerts.")
    parser.add_argument("--excluded-urls", default="excluded_urls.txt", help="File containing URLs that should never be included in alerts.")
    parser.add_argument("--closed-role-urls", default="closed_role_urls.txt", help="File containing URLs manually confirmed as closed/no longer accepting applications.")
    parser.add_argument("--validate-links", action="store_true", help="Drop postings whose Job URL is missing, generic, or not reachable.")
    parser.add_argument("--skip-email-link-validation", action="store_true", help="Allow email sending without validating Job URLs first.")
    parser.add_argument("--gmail", action="store_true", help="Disabled for privacy; use --public-web instead.")
    parser.add_argument("--gmail-user", default=os.getenv("GMAIL_USER"), help="Gmail address. Can also use GMAIL_USER.")
    parser.add_argument(
        "--gmail-app-password",
        default=os.getenv("GMAIL_APP_PASSWORD"),
        help="Gmail app password. Can also use GMAIL_APP_PASSWORD.",
    )
    parser.add_argument("--gmail-folder", default="INBOX", help="Gmail IMAP folder/label to read.")
    parser.add_argument("--gmail-query", default="ALL", help='IMAP search query, for example: SINCE "01-May-2026"')
    parser.add_argument("--gmail-limit", type=int, default=50, help="Maximum Gmail messages to fetch.")
    parser.add_argument("--public-web", action="store_true", help="Search public web job sources instead of private inbox content.")
    parser.add_argument("--public-query", action="append", default=[], help="Public job search query. Can be repeated. Defaults to IMBA Thai/Taiwan queries.")
    parser.add_argument("--public-max-pages", type=int, default=40, help="Maximum public job detail pages to fetch.")
    parser.add_argument("--public-links-per-search", type=int, default=6, help="Maximum candidate job links to inspect per source/query search page.")
    parser.add_argument("--public-timeout", type=int, default=20, help="HTTP timeout in seconds for public search and job page fetches.")
    parser.add_argument("--send-email", action="store_true", help="Send the alert over SMTP after writing files. Job URLs are validated unless --skip-email-link-validation is set.")
    parser.add_argument("--email-to", default=os.getenv("JOB_ALERT_EMAIL_TO"), help="Recipient email address. Can also use JOB_ALERT_EMAIL_TO.")
    parser.add_argument("--email-cc", default=os.getenv("JOB_ALERT_EMAIL_CC"), help="CC email address(es). Can also use JOB_ALERT_EMAIL_CC. Use comma-separated for multiple.")
    parser.add_argument("--email-from", default=os.getenv("JOB_ALERT_EMAIL_FROM"), help="Sender email address. Defaults to SMTP user.")
    parser.add_argument("--email-subject", default=None, help="Email subject. Defaults to a dated job alert subject.")
    parser.add_argument("--max-email-rows", type=int, default=10, help="Maximum postings to include in the email body.")
    parser.add_argument("--email-attach-outputs", action="store_true", help="Attach ranked CSV and Excel files to the email.")
    parser.add_argument("--smtp-host", default=os.getenv("SMTP_HOST"), help="SMTP host. Example: smtp.gmail.com")
    parser.add_argument("--smtp-port", type=int, default=int(os.getenv("SMTP_PORT", "587")), help="SMTP port.")
    parser.add_argument("--smtp-user", default=os.getenv("SMTP_USER"), help="SMTP username.")
    parser.add_argument("--smtp-password", default=os.getenv("SMTP_PASSWORD"), help="SMTP password or app password.")
    parser.add_argument("--smtp-no-tls", action="store_true", help="Disable SMTP STARTTLS.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    docs: list[SourceDocument] = []

    if args.input:
        docs.extend(read_imported_documents(args.input))

    if args.gmail:
        print("Gmail inbox sourcing is disabled. Use --public-web for public job searches.", file=sys.stderr)
        return 2

    if args.public_web:
        docs.extend(
            fetch_public_web_documents(
                args.public_query or DEFAULT_PUBLIC_QUERIES,
                max_pages=args.public_max_pages,
                max_links_per_search=args.public_links_per_search,
                timeout=args.public_timeout,
            )
        )

    postings: list[Posting] = []
    excluded: list[Posting] = []
    extracted_count = 0
    if not docs:
        if not args.send_email:
            print("No input documents found. Try --input samples/sample_job_alerts.txt", file=sys.stderr)
            return 2
        print("No input documents found; sending an empty alert notice.", file=sys.stderr)
    else:
        postings = extract_postings(docs, args.salary_threshold)
        extracted_count = len(postings)
        postings, excluded = filter_postings(
            postings,
            profile=args.profile,
            min_score=args.min_score,
            max_risk=args.max_risk,
            salary_threshold=args.salary_threshold,
            exclude_entry_level=args.exclude_entry_level,
            require_imba_signal=args.require_imba_signal,
            exclude_below_threshold_salary=args.exclude_below_threshold_salary,
            taiwan_only=args.taiwan_only,
            exclude_taiwan_manager_roles=args.exclude_taiwan_manager_roles,
            excluded_urls=load_excluded_urls(args.excluded_urls),
            closed_role_urls=load_url_list(args.closed_role_urls),
        )
        if args.validate_links or (args.send_email and not args.skip_email_link_validation):
            postings, link_excluded = validate_posting_links(postings)
            excluded.extend(link_excluded)
            excluded.sort(key=lambda p: (p.match_score, p.date_found), reverse=True)
    output_dir = Path(args.output_dir)
    csv_path = output_dir / "ranked_jobs.csv"
    xlsx_path = output_dir / "ranked_jobs.xlsx"
    write_csv(postings, csv_path)
    write_xlsx(postings, xlsx_path)
    if args.write_excluded:
        write_csv(excluded, output_dir / "excluded_jobs.csv")

    if args.send_email:
        missing = []
        if not args.email_to:
            missing.append("--email-to or JOB_ALERT_EMAIL_TO")
        if not args.smtp_host:
            missing.append("--smtp-host or SMTP_HOST")
        if not args.smtp_user:
            missing.append("--smtp-user or SMTP_USER")
        if not args.smtp_password:
            missing.append("--smtp-password or SMTP_PASSWORD")
        if missing:
            print("Email mode missing: " + ", ".join(missing), file=sys.stderr)
            return 2

        subject = args.email_subject or f"Thai Taiwan IMBA job alert - {today()}"
        attachments = []
        if args.email_attach_outputs:
            attachments = [csv_path, xlsx_path]
            if args.write_excluded:
                attachments.append(output_dir / "excluded_jobs.csv")
                excluded_xlsx_path = output_dir / "excluded_jobs.xlsx"
                write_xlsx(excluded, excluded_xlsx_path)
                attachments.append(excluded_xlsx_path)
        send_email_alert(
            subject=subject,
            body=format_email_alert(postings, excluded, args),
            to_addr=args.email_to,
            cc_addrs=args.email_cc,
            from_addr=args.email_from or args.smtp_user,
            smtp_host=args.smtp_host,
            smtp_port=args.smtp_port,
            smtp_user=args.smtp_user,
            smtp_password=args.smtp_password,
            use_tls=not args.smtp_no_tls,
            attachment_paths=attachments,
        )

    print(f"Processed {len(docs)} document(s), extracted {extracted_count} posting(s), kept {len(postings)}.")
    if excluded:
        print(f"Excluded by filters: {len(excluded)} posting(s).")
    print(f"CSV:   {csv_path}")
    print(f"Excel: {xlsx_path}")
    if args.send_email:
        print(f"Email alert sent to: {args.email_to}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
