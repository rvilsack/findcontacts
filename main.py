# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "pandas>=2.2.0",
#   "pydantic>=2.6.0",
#   "beautifulsoup4>=4.12.0",
#   "playwright>=1.46.0",
#   "requests>=2.31.0",
#   "openpyxl>=3.1.2",
# ]
# ///
"""
Org Contact Finder
- Reads an Excel with columns: "Organization Name", "Organization URL"
- Visits up to 3 internal pages per domain (homepage, /contact, /about)
- Extracts a US physical address, a generic email, and a phone number
- Skips PDFs, social media, and career pages
- US addresses only
- Writes output Excel preserving original columns + new columns
- Optional: limit processing to first N rows with --limit
"""

from __future__ import annotations
import argparse
import dataclasses
import logging
import re
import sys
import time
import subprocess
from typing import Iterable, Optional, Tuple
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeoutError

# ----------------------------
# Auto-install Playwright browsers if missing
# ----------------------------
def ensure_playwright_browsers():
    try:
        subprocess.run(
            ["playwright", "install", "--with-deps"],
            check=True,
            capture_output=True
        )
    except Exception as e:
        logging.warning("Could not auto-install Playwright browsers: %s", e)

# ----------------------------
# Config
# ----------------------------
PAGE_TIMEOUT_SEC = 20
MAX_PAGES_PER_DOMAIN = 3
USER_AGENT = "OrgContactFinder/1.0 (+https://example.com; contact=you@example.com)"

SKIP_PATTERNS = (
    "facebook.com", "linkedin.com", "twitter.com", "x.com", "instagram.com",
    "tiktok.com", "youtube.com", "pinterest.com", "careers", "jobs",
    "join-our-team", "work-with-us", "employment", ".pdf", "mailto:", "tel:",
)

GENERIC_EMAIL_PREFIXES = (
    "info", "contact", "hello", "support", "admin", "sales", "service", "office",
)

US_STATE_ABBR = r"(?:AL|AK|AZ|AR|CA|CO|CT|DE|DC|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|NC|ND|OH|OK|OR|PA|RI|SC|SD|TN|TX|UT|VT|VA|WA|WV|WI|WY)"

PHONE_RE = re.compile(r"""
    (?<!\w)
    (?:\+?1[\s\-.]?)?
    (?:\(?\d{3}\)?[\s\-.]?)
    \d{3}[\s\-.]?\d{4}
    (?!\w)
""", re.VERBOSE)

EMAIL_RE = re.compile(r"([a-zA-Z0-9_.+-]+)@([a-zA-Z0-9-]+\.[a-zA-Z0-9\-.]+)")

CITY_STATE_ZIP_RE = re.compile(
    rf"""
    (?P<city>[A-Za-z\.\-\'\s]{{2,}})\s*,?\s*
    (?P<state>{US_STATE_ABBR})
    \s+
    (?P<zip>\d{{5}}(?:-\d{{4}})?)
    """,
    re.VERBOSE,
)

STREET_LINE_RE = re.compile(r"""
    (?P<street>
        \d{1,6}
        (?:\s+[A-Za-z0-9\.\-\'#]+){1,8}
    )
""", re.VERBOSE)

def is_us_address_chunk(text: str) -> Optional[Tuple[str, str, str, str]]:
    if not text:
        return None
    t = " ".join(text.split())
    m_city = CITY_STATE_ZIP_RE.search(t)
    if not m_city:
        return None
    city = m_city.group("city").strip(" ,")
    state = m_city.group("state")
    zipc = m_city.group("zip")
    prior = t[: m_city.start()]
    window = prior[-200:]
    m_street = STREET_LINE_RE.search(window)
    if not m_street:
        return None
    street = m_street.group("street").strip(" ,")
    if re.match(r"^\d{1,6}\b", street):
        return (street, city, state, zipc)
    return None

def choose_generic_email(emails: Iterable[str]) -> Optional[str]:
    best = None
    for e in emails:
        e = e.strip()
        m = EMAIL_RE.fullmatch(e)
        if not m:
            continue
        local = m.group(1).lower()
        if any(local == p or local.startswith(p + "+") for p in GENERIC_EMAIL_PREFIXES):
            return e
        if best is None:
            best = e
    return best

def clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()

def should_skip_link(href: str) -> bool:
    if not href:
        return True
    lower = href.lower()
    return any(p in lower for p in SKIP_PATTERNS)

def normalize_base(url: str) -> Optional[str]:
    try:
        parsed = urlparse(url.strip())
        if not parsed.scheme:
            parsed = urlparse("https://" + url.strip())
        if parsed.scheme not in ("http", "https") or not parsed.netloc:
            return None
        return f"{parsed.scheme}://{parsed.netloc}"
    except Exception:
        return None

def candidate_pages_for_domain(base_url: str) -> list[str]:
    pages = [base_url, urljoin(base_url + "/", "contact"), urljoin(base_url + "/", "about")]
    seen, uniq = set(), []
    for p in pages:
        if p not in seen:
            uniq.append(p)
            seen.add(p)
    return uniq[:MAX_PAGES_PER_DOMAIN]

def extract_from_html(url: str, html: str):
    soup = BeautifulSoup(html, "html.parser")
    address_texts = [tag.get_text(separator=" ", strip=True) for tag in soup.find_all(["address"])]
    possible_blocks = []
    for sel in ["footer", "[id*=footer]", "[class*=footer]", "[id*=contact]", "[class*=contact]"]:
        for el in soup.select(sel):
            possible_blocks.append(el.get_text(separator=" ", strip=True))
    page_text = soup.get_text(separator=" ", strip=True)
    if page_text:
        possible_blocks.append(" ".join(page_text.split())[:20000])

    normalized_emails = {m.group(0).lower() for m in EMAIL_RE.finditer(page_text or "")}
    phones = set(p.strip() for p in PHONE_RE.findall(page_text or "") or [])

    found_parsed = found_raw = None
    for txt in address_texts:
        parsed = is_us_address_chunk(txt)
        if parsed:
            found_parsed, found_raw = parsed, clean_text(txt)
            break
    if not found_parsed:
        for block in possible_blocks:
            parsed = is_us_address_chunk(block)
            if parsed:
                found_parsed, found_raw = parsed, block
                break
    if not found_parsed and page_text:
        for m in CITY_STATE_ZIP_RE.finditer(page_text):
            start = max(0, m.start() - 200)
            end = min(len(page_text), m.end() + 50)
            window = page_text[start:end]
            parsed = is_us_address_chunk(window)
            if parsed:
                found_parsed, found_raw = parsed, window
                break
    return found_raw, found_parsed, sorted(normalized_emails), sorted(phones)

@dataclasses.dataclass
class ExtractResult:
    address_raw: Optional[str] = None
    street: Optional[str] = None
    city: Optional[str] = None
    state: Optional[str] = None
    zip: Optional[str] = None
    email: Optional[str] = None
    phone: Optional[str] = None

def fetch_with_playwright(pw, url: str) -> Optional[str]:
    try:
        browser = pw.chromium.launch(headless=True)
        context = browser.new_context(user_agent=USER_AGENT)
        page = context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT_SEC * 1000)
        page.goto(url, wait_until="domcontentloaded")
        page.wait_for_timeout(1000)
        html = page.content()
        context.close()
        browser.close()
        return html
    except PWTimeoutError:
        logging.warning("Timeout loading %s", url)
        return None
    except Exception as e:
        logging.debug("Playwright error on %s: %s", url, e)
        return None

def fetch_with_requests(url: str) -> Optional[str]:
    try:
        headers = {"User-Agent": USER_AGENT}
        resp = requests.get(url, headers=headers, timeout=PAGE_TIMEOUT_SEC)
        if resp.status_code >= 400:
            return None
        ctype = resp.headers.get("Content-Type", "").lower()
        if "pdf" in ctype or "octet-stream" in ctype:
            return None
        return resp.text
    except requests.RequestException:
        return None

def scrape_domain(pw, base_url: str) -> ExtractResult:
    pages = candidate_pages_for_domain(base_url)
    result = ExtractResult()
    visited = 0
    for page_url in pages:
        if visited >= MAX_PAGES_PER_DOMAIN:
            break
        if should_skip_link(page_url):
            continue
        html = fetch_with_playwright(pw, page_url) or fetch_with_requests(page_url)
        if html is None:
            logging.info("Skipping unreachable page: %s", page_url)
            continue
        visited += 1
        addr_raw, addr_parsed, emails, phones = extract_from_html(page_url, html)
        if not result.address_raw and (addr_raw or addr_parsed):
            result.address_raw = clean_text(addr_raw or " ".join(addr_parsed or ()))
            if addr_parsed:
                result.street, result.city, result.state, result.zip = addr_parsed
        if not result.email and emails:
            chosen = choose_generic_email(emails)
            if chosen:
                result.email = chosen
        if not result.phone and phones:
            result.phone = next(iter(phones))
        if result.address_raw and result.email and result.phone:
            break
    return result

def main():
    parser = argparse.ArgumentParser(description="Find US address, generic email, and phone for organizations.")
    parser.add_argument("--input", "-i", default="Professional Associations not in Registry.xlsx")
    parser.add_argument("--output", "-o", default="org_contacts_output.xlsx")
    parser.add_argument("--sheet", default=None, help="Worksheet name; if omitted, first sheet is used")
    parser.add_argument("--limit", type=int, default=None, help="Limit number of rows processed (for testing)")
    parser.add_argument("--verbose", action="store_true")
    args = parser.parse_args()

    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO, format="%(levelname)s: %(message)s")

    ensure_playwright_browsers()

    try:
        # FIX: if --sheet not provided, read the FIRST sheet (sheet_name=0)
        sheet_to_read = 0 if args.sheet is None else args.sheet
        df = pd.read_excel(args.input, sheet_name=sheet_to_read)
        if args.limit:
            df = df.head(args.limit)
    except Exception as e:
        logging.error("Failed to read input Excel: %s", e)
        sys.exit(1)

    required_cols = ["Organization Name", "Organization URL"]
    for col in required_cols:
        if col not in df.columns:
            logging.error("Missing required column: %s", col)
            sys.exit(1)

    out_df = df.copy()
    for col in ["found_address_raw", "street", "city", "state", "zip", "email", "phone"]:
        if col not in out_df.columns:
            out_df[col] = None

    with sync_playwright() as pw:
        for idx, row in out_df.iterrows():
            org = str(row["Organization Name"]).strip() if pd.notna(row["Organization Name"]) else ""
            url = str(row["Organization URL"]).strip() if pd.notna(row["Organization URL"]) else ""
            if not url:
                logging.info("Row %s: missing URL; skipping", idx)
                continue
            base = normalize_base(url)
            if not base:
                logging.info("Row %s: invalid URL '%s'; skipping", idx, url)
                continue
            logging.info("Processing: %s (%s)", org or "Unknown org", base)
            start = time.time()
            try:
                result = scrape_domain(pw, base)
            except Exception as e:
                logging.warning("Row %s: error while scraping %s: %s", idx, base, e)
                continue
            elapsed = time.time() - start
            logging.info("Done in %.1fs — address:%s email:%s phone:%s",
                         elapsed,
                         "Y" if result.address_raw else "N",
                         "Y" if result.email else "N",
                         "Y" if result.phone else "N")
            out_df.at[idx, "found_address_raw"] = result.address_raw
            out_df.at[idx, "street"] = result.street
            out_df.at[idx, "city"] = result.city
            out_df.at[idx, "state"] = result.state
            out_df.at[idx, "zip"] = result.zip
            out_df.at[idx, "email"] = result.email
            out_df.at[idx, "phone"] = result.phone

    try:
        out_df.to_excel(args.output, index=False)
        logging.info("Wrote: %s", args.output)
    except Exception as e:
        logging.error("Failed to write output Excel: %s", e)
        sys.exit(1)

if __name__ == "__main__":
    main()
