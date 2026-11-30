#!/usr/bin/env python3
"""Search the official CESTAT Cause List form date-by-date for Delhi / Anti Dumping.

This uses a real browser because the public page is rendered dynamically. It
submits the form without entering a CAPTCHA. If the site actually requires a
CAPTCHA or blocks automated access, the run records that limitation rather
than inventing an empty result.
"""
from __future__ import annotations
import argparse, csv, logging, re, sys, time
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo
from urllib.parse import urljoin
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

URL = "https://cestat.gov.in/viewcauselist"
OUT = Path("output")
IST = ZoneInfo("Asia/Kolkata")

@dataclass
class Match:
    cause_list_date: str
    bench_selected: str
    bench_type: str
    serial_no: str
    uploaded_date_time: str
    pdf_url: str

def six_month_start(end: date, months: int) -> date:
    # Scan complete calendar months, including the current month.
    # For a six-month scan ending 30-11-2026 this starts on 01-06-2026.
    total_month = end.year * 12 + (end.month - 1) - (months - 1)
    year, month0 = divmod(total_month, 12)
    return date(year, month0 + 1, 1)

def normalize_bench_type(value: str) -> str:
    # Case-insensitive and separator-insensitive: "ANTI DUMPING",
    # "anti-dumping", "Anti/Dumping", "anti\\dumping", etc.
    return re.sub(r"[^a-z0-9]", "", clean(value).casefold())

def is_anti_dumping_bench_type(value: str) -> bool:
    # Accept all common case/separator permutations, with an optional
    # trailing "Bench" label. Do not depend on one exact display spelling.
    normalized = normalize_bench_type(value)
    return normalized in {"antidumping", "antidumpingbench"}

def clean(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()

def find_bench_select(page):
    selects = page.locator("select")
    candidates = []
    for i in range(selects.count()):
        sel = selects.nth(i)
        options = sel.locator("option")
        labels = [clean(options.nth(j).inner_text()) for j in range(options.count())]
        delhi = [x for x in labels if "delhi" in x.lower()]
        if delhi:
            candidates.append((sel, labels, delhi))
    if not candidates:
        raise RuntimeError("Could not find a Bench dropdown containing a Delhi option.")
    # First dropdown with a Delhi option is the bench selector on the official form.
    return candidates[0]

def choose_delhi(sel, labels, delhi_labels):
    # Prefer exact Delhi/New Delhi/Principal Bench wording; exclude other cities.
    preferred = next((x for x in delhi_labels if re.fullmatch(r"(principal bench\s*[-:]?\s*)?(new\s+)?delhi", x, re.I)), None)
    target = preferred or delhi_labels[0]
    sel.select_option(label=target)
    return target

def date_input(page):
    locators = [
        page.locator('input[placeholder*="DD-MM-YYYY" i]'),
        page.locator('input[placeholder*="dd-mm-yyyy" i]'),
        page.locator('input[type="date"]'),
    ]
    for loc in locators:
        if loc.count():
            return loc.first
    # Fallback: visible text inputs, excluding captcha-like fields.
    inputs = page.locator('input:visible')
    for i in range(inputs.count()):
        el = inputs.nth(i)
        typ = (el.get_attribute("type") or "").lower()
        name = (el.get_attribute("name") or "").lower()
        placeholder = (el.get_attribute("placeholder") or "").lower()
        if typ in ("text", "") and "captcha" not in name + placeholder:
            return el
    raise RuntimeError("Could not identify the Cause List Date input.")

def captcha_inputs(page):
    found = []
    inputs = page.locator("input:visible")
    for i in range(inputs.count()):
        el = inputs.nth(i)
        desc = " ".join([(el.get_attribute("name") or ""), (el.get_attribute("id") or ""), (el.get_attribute("placeholder") or "")]).lower()
        if "captcha" in desc:
            found.append(el)
    return found

def click_search(page):
    btn = page.get_by_role("button", name=re.compile("search", re.I))
    if btn.count():
        btn.first.click()
    else:
        page.get_by_text(re.compile(r"^\s*search\s*$", re.I)).first.click()

def extract_matches(page, selected_bench: str, d: date) -> list[Match]:
    tables = page.locator("table")
    matches = []
    for ti in range(tables.count()):
        table = tables.nth(ti)
        headers = [clean(x).lower() for x in table.locator("thead th").all_inner_texts()]
        if not headers:
            first = table.locator("tr").first
            headers = [clean(x).lower() for x in first.locator("th,td").all_inner_texts()]
        if not any("bench type" in h for h in headers):
            continue
        rows = table.locator("tbody tr")
        for ri in range(rows.count()):
            row = rows.nth(ri)
            cells = row.locator("td")
            values = [clean(x) for x in cells.all_inner_texts()]
            if not values:
                continue
            bench_idx = next((i for i, h in enumerate(headers) if "bench type" in h), 1)
            bench_type = values[bench_idx] if bench_idx < len(values) else ""
            if not is_anti_dumping_bench_type(bench_type):
                continue
            serial = values[0] if values else ""
            uploaded = values[2] if len(values) > 2 else ""
            links = row.locator("a[href]")
            pdf = ""
            for ai in range(links.count()):
                href = links.nth(ai).get_attribute("href") or ""
                if href and not href.startswith("javascript:"):
                    pdf = urljoin(URL, href)
                    break
            if not pdf:
                # Some versions render an onclick action rather than a normal anchor.
                buttons = row.locator("button")
                if buttons.count():
                    pdf = "PDF action present; URL not exposed in row HTML"
            if pdf:
                matches.append(Match(d.strftime("%d-%m-%Y"), selected_bench, "Anti Dumping", serial, uploaded, pdf))
    return matches

def run_scan(months: int) -> list[Match]:
    end = datetime.now(IST).date()
    start = six_month_start(end, months)
    logging.info("Scanning %s through %s", start, end)
    results: list[Match] = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()
        page.set_default_timeout(20000)
        page.goto(URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)
        sel, labels, delhi_labels = find_bench_select(page)
        selected = choose_delhi(sel, labels, delhi_labels)
        logging.info("Selected official Bench option: %s", selected)
        dinput = date_input(page)
        captcha = captcha_inputs(page)
        if captcha:
            logging.warning("A CAPTCHA input is present on the page. Will try the search without filling it, as requested.")
        current = start
        while current <= end:
            date_value = current.strftime("%d-%m-%Y")
            try:
                dinput.fill(date_value)
                click_search(page)
                # The form can refresh its results asynchronously. Allow the
                # request/render cycle to finish before reading table rows.
                try:
                    page.wait_for_load_state("networkidle", timeout=7000)
                except PlaywrightTimeout:
                    pass
                page.wait_for_timeout(1200)
                body = clean(page.locator("body").inner_text()).casefold()
                if any(term in body for term in ("invalid captcha", "captcha is required", "please enter captcha", "enter captcha code")):
                    raise RuntimeError("CESTAT is requesting CAPTCHA validation; this date cannot be verified automatically.")
                tables = page.locator("table")
                if not tables.count():
                    raise RuntimeError("No results table was rendered after submitting the date.")
                found = extract_matches(page, selected, current)
                logging.info("%s: %d Anti-Dumping row(s) found", date_value, len(found))
                results.extend(found)
            except PlaywrightTimeout:
                logging.warning("%s: page timed out; date not verified", date_value)
            except Exception as exc:
                logging.warning("%s: search failed / date not verified: %s", date_value, exc)
            current += timedelta(days=1)
            time.sleep(0.15)
        browser.close()
    # De-duplicate by date and PDF URL.
    unique = {}
    for r in results:
        unique[(r.cause_list_date, r.pdf_url)] = r
    return sorted(unique.values(), key=lambda x: (datetime.strptime(x.cause_list_date, "%d-%m-%Y"), x.serial_no))

def write_output(rows: list[Match], months: int):
    OUT.mkdir(exist_ok=True)
    fields = list(Match.__dataclass_fields__)
    with (OUT / "anti_dumping_bench_dates.csv").open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(asdict(x) for x in rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Delhi Anti Dumping"
    ws.append(["Cause List Date", "Bench", "Bench Type", "Sr. No.", "Uploaded Date Time", "Official PDF Link"])
    for r in rows:
        ws.append([r.cause_list_date, r.bench_selected, r.bench_type, r.serial_no, r.uploaded_date_time, r.pdf_url])
        cell = ws.cell(ws.max_row, 6)
        if r.pdf_url.startswith("http"):
            cell.hyperlink = r.pdf_url
            cell.style = "Hyperlink"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="5B2C83")
    for i, width in enumerate([18, 22, 20, 12, 25, 75], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    notes = wb.create_sheet("Notes")
    notes.append(["Look-back", f"{months} complete calendar months through {datetime.now(IST).date()}"])
    notes.append(["Date range", f"{six_month_start(datetime.now(IST).date(), months)} to {datetime.now(IST).date()}"])
    notes.append(["Exact filter", "Bench dropdown = Delhi / New Delhi; Bench Type normalized to Anti Dumping / Anti-Dumping."])
    notes.append(["Source", URL])
    notes.append(["Important", "Check monitor.log. A failed/unverified date is not a confirmed no-match date."])

    # User-supplied known listings are retained as an explicit audit checklist.
    # They are NOT inserted into the results unless the official cause-list
    # search actually extracts a matching row for that date.
    expected_dates = ["10-08-2026", "23-09-2026", "25-11-2026"]
    verification = wb.create_sheet("Expected-date check")
    verification.append(["Expected cause-list date", "Rows extracted", "Check"])
    counts = {}
    for row in rows:
        counts[row.cause_list_date] = counts.get(row.cause_list_date, 0) + 1
    for expected in expected_dates:
        count = counts.get(expected, 0)
        verification.append([expected, count, "FOUND" if count else "NOT FOUND - inspect monitor.log and official PDF"])
    verification.freeze_panes = "A2"
    verification.column_dimensions["A"].width = 25
    verification.column_dimensions["B"].width = 18
    verification.column_dimensions["C"].width = 58
    wb.save(OUT / "anti_dumping_bench_dates.xlsx")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--months", type=int, default=6)
    ap.add_argument("--verbose", action="store_true")
    args = ap.parse_args()
    if not 1 <= args.months <= 36:
        ap.error("--months must be 1..36")
    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING, format="%(levelname)s: %(message)s")
    rows = run_scan(args.months)
    write_output(rows, args.months)
    found_dates = {row.cause_list_date for row in rows}
    for expected in ("10-08-2026", "23-09-2026", "25-11-2026"):
        logging.info("Expected listing %s: %s", expected, "FOUND" if expected in found_dates else "NOT FOUND IN EXTRACTED ROWS")
    print(f"Completed official cause-list scan. Delhi / Anti-Dumping matches: {len(rows)}.")
    print("Check the log for dates marked 'search failed / date not verified'; those dates are not confirmed negative results.")
    print("Reports: output/anti_dumping_bench_dates.xlsx and output/anti_dumping_bench_dates.csv")
    return 0

if __name__ == "__main__":
    sys.exit(main())
