#!/usr/bin/env python3
"""Find public CESTAT New Delhi roster notices assigning Anti-Dumping matters.

The daily cause-list search requires a CAPTCHA. This tool does not bypass it;
it scans public notice/roster pages and reports only document-backed matches.
"""
from __future__ import annotations
import argparse, csv, logging, re, sys
from dataclasses import asdict, dataclass
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse
import fitz
import requests
from bs4 import BeautifulSoup
from dateutil.relativedelta import relativedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = "https://cestat.gov.in"
INDEX_URLS = [BASE + "/noticestatus", BASE + "/report"]
OUT, DOCS = Path("output"), Path("output/source_documents")
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; CESTAT-AntiDumpingBenchTracker/1.0)"}
TIMEOUT, MAX_PAGES, MAX_DOCS = 35, 12, 500

@dataclass
class Record:
    order_date: str
    effective_date_or_period: str
    location: str
    bench_type: str
    coram: str
    order_number: str
    official_source: str
    downloaded_file: str
    verification_note: str

def get_session():
    s = requests.Session()
    s.headers.update(HEADERS)
    return s

def fetch(s, url):
    try:
        r = s.get(url, timeout=TIMEOUT)
        r.raise_for_status()
        return r
    except requests.RequestException as e:
        logging.warning("Fetch failed %s: %s", url, e)
        return None

def allowed_url(href, page):
    if not href or href.startswith(("javascript:", "mailto:", "#")):
        return None
    u = urljoin(page, href)
    p = urlparse(u)
    return u if p.scheme in ("http", "https") and p.netloc.endswith("cestat.gov.in") else None

def discover_documents(s):
    queue, seen, docs = list(INDEX_URLS), set(), []
    while queue and len(seen) < MAX_PAGES and len(docs) < MAX_DOCS:
        url = queue.pop(0)
        if url in seen:
            continue
        seen.add(url)
        r = fetch(s, url)
        if not r:
            continue
        soup = BeautifulSoup(r.text, "html.parser")
        for a in soup.find_all("a", href=True):
            u = allowed_url(a["href"], r.url)
            if not u:
                continue
            path = urlparse(u).path.lower()
            label = a.get_text(" ", strip=True).lower()
            if "/openfile/" in path or path.endswith((".pdf", ".doc", ".docx")):
                if u not in docs:
                    docs.append(u)
            elif any(x in path for x in ("noticestatus", "report")) or label in ("next", "older", "1", "2"):
                if u not in seen and u not in queue:
                    queue.append(u)
    logging.info("Found %d document links on %d listing pages", len(docs), len(seen))
    return docs[:MAX_DOCS]

def get_text_and_save(r, url):
    raw, ctype = r.content, r.headers.get("Content-Type", "").lower()
    if "pdf" in ctype or raw.startswith(b"%PDF"):
        DOCS.mkdir(parents=True, exist_ok=True)
        name = Path(urlparse(url).path).name or "cestat_notice.pdf"
        if not name.lower().endswith(".pdf"):
            name += ".pdf"
        target = DOCS / name
        if target.exists():
            target = DOCS / (target.stem + "_" + str(abs(hash(url)) % 100000) + ".pdf")
        target.write_bytes(raw)
        try:
            doc = fitz.open(stream=raw, filetype="pdf")
            return "\n".join(p.get_text("text") for p in doc), str(target)
        except Exception as e:
            logging.warning("Could not extract PDF %s: %s", url, e)
            return "", str(target)
    soup = BeautifulSoup(r.text, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    text = soup.get_text("\n", strip=True)
    return text, ""

def first_date(text):
    m = re.search(r"(?:Dated|Date)\s*[:\-]?\s*(\d{1,2}[./-]\d{1,2}[./-]\d{4})", text, re.I)
    if not m:
        m = re.search(r"(\d{1,2}[./-]\d{1,2}[./-]\d{4})", text)
    return m.group(1) if m else ""

def effective_line(text):
    lines = [re.sub(r"\s+", " ", x).strip() for x in text.splitlines() if x.strip()]
    for i, line in enumerate(lines):
        if re.search(r"anti[\s-]*dumping", line, re.I) and re.search(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}", line):
            return line[:700]
        if re.search(r"anti[\s-]*dumping", line, re.I):
            return " | ".join(lines[max(0, i-3):min(len(lines), i+2)])[:700]
    return ""

def coram(text):
    lines = [re.sub(r"\s+", " ", x).strip() for x in text.splitlines() if x.strip()]
    result = []
    for i, line in enumerate(lines):
        if re.search(r"anti[\s-]*dumping", line, re.I):
            result.extend(lines[max(0, i-3):min(len(lines), i+2)])
    return " | ".join(dict.fromkeys(result))[:1600]

def relevant(text):
    return bool(re.search(r"anti[\s-]*dumping", text, re.I)
                and re.search(r"New\s+Delhi|CESTAT[, ]+Delhi", text, re.I)
                and re.search(r"works?\s+assigned|matters?|roster|coram|bench", text, re.I))

def within_period(text, start, end):
    vals = re.findall(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}", text)
    if not vals:
        return True
    for raw in vals:
        for fmt in ("%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                d = datetime.strptime(raw, fmt).date()
                if start <= d <= end:
                    return True
                break
            except ValueError:
                pass
    return False

def scan(months):
    today, start = date.today(), date.today() - relativedelta(months=months)
    s, records = get_session(), []
    urls = discover_documents(s)
    for i, url in enumerate(urls, 1):
        logging.info("Inspecting %d/%d: %s", i, len(urls), url)
        r = fetch(s, url)
        if not r:
            continue
        text, saved = get_text_and_save(r, url)
        if not text or not relevant(text):
            continue
        od, eff = first_date(text), effective_line(text)
        if not within_period(" ".join((od, eff)), start, today):
            continue
        m = re.search(r"ORDER\s+NO\.?\s*([A-Z0-9./-]+)", text, re.I)
        records.append(Record(od, eff or "Not parsed — inspect source", "CESTAT New Delhi",
            "Anti Dumping", coram(text) or "Not parsed — inspect source",
            m.group(1) if m else "", url, saved,
            "Candidate identified from official document text; verify original order."))
    return sorted(records, key=lambda x: (x.order_date, x.effective_date_or_period, x.order_number))

def write_reports(rows, months):
    OUT.mkdir(parents=True, exist_ok=True)
    fields = list(Record.__dataclass_fields__)
    with (OUT / "anti_dumping_bench_dates.csv").open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(asdict(x) for x in rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Anti-Dumping Bench Dates"
    ws.append(["Order date", "Effective date / period", "Location", "Bench type", "Coram / extract", "Order number", "Official source", "Downloaded file", "Verification note"])
    for x in rows:
        ws.append(list(asdict(x).values()))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="5B2C83")
    for i, width in enumerate([16, 55, 22, 18, 65, 18, 55, 45, 55], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    info = wb.create_sheet("Notes")
    info.append(["Look-back period", f"Last {months} calendar months through {date.today().isoformat()}"])
    info.append(["Source limitation", "The daily CESTAT cause-list form is CAPTCHA-protected. This script does not bypass CAPTCHA; it scans public notice/roster documents."])
    info.append(["Interpretation", "The order date is distinct from the effective hearing date/period stated in the roster."])
    info.append(["Verification", "Open the official source document before relying on any extracted date or Coram."])
    wb.save(OUT / "anti_dumping_bench_dates.xlsx")

def main():
    p = argparse.ArgumentParser()
    p.add_argument("--months", type=int, default=6)
    p.add_argument("--verbose", action="store_true")
    a = p.parse_args()
    if not 1 <= a.months <= 36:
        p.error("--months must be between 1 and 36")
    logging.basicConfig(level=logging.INFO if a.verbose else logging.WARNING, format="%(levelname)s: %(message)s")
    rows = scan(a.months)
    write_reports(rows, a.months)
    if rows:
        print(f"Found {len(rows)} candidate notice(s). See output/anti_dumping_bench_dates.xlsx.")
    else:
        print("No matching public roster notices found. This does NOT prove that no Anti-Dumping Bench was constituted; the daily cause-list portal requires CAPTCHA.")
    return 0

if __name__ == "__main__":
    sys.exit(main())
