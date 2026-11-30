#!/usr/bin/env python3
"""Search the official CESTAT Cause List form date-by-date for Delhi / Anti Dumping.

This uses a real browser because the public page is rendered dynamically. It
submits the form without entering a CAPTCHA. If the site actually requires a
CAPTCHA or blocks automated access, the run records that limitation rather
than inventing an empty result.
"""
from __future__ import annotations
import argparse, csv, logging, re, sys, time
from urllib.parse import urljoin
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# PDF downloads are retained alongside the generated tracker reports.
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
    pdf_link: str

def year_start(end: date) -> date:
    # Scan from 1 January of the current year through the current date.
    return date(end.year, 1, 1)

def normalize_bench_type(value: str) -> str:
    # Case-insensitive and separator-insensitive: "ANTI DUMPING",
    # "anti-dumping", "Anti/Dumping", "anti\\dumping", etc.
    return re.sub(r"[^a-z0-9]", "", clean(value).casefold())

def is_anti_dumping_bench_type(value: str) -> bool:
    # Match the phrase anywhere in the displayed Bench Type, not as an
    # exact whole-cell value. CESTAT displays "ANTI DUMPING (AD)".
    # Normalisation removes case, spaces, hyphens, slashes, brackets,
    # backslashes and other separators, so all common permutations match.
    normalized = normalize_bench_type(value)
    return "antidumping" in normalized

def clean(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()

def validate_bench_matcher():
    # Guard against regressions: CESTAT's actual label includes "(AD)".
    positives = [
        "ANTI DUMPING (AD)",
        "anti dumping",
        "Anti-Dumping",
        "ANTI/DUMPING",
        r"anti\dumping",
        "Anti Dumping Bench",
    ]
    negatives = ["CUSTOM (DB)", "SERVICE TAX (DB)", "EXCISE (DB)", "SINGLE MEMBER (SM)"]
    assert all(is_anti_dumping_bench_type(x) for x in positives), "Anti-Dumping matcher self-test failed"
    assert not any(is_anti_dumping_bench_type(x) for x in negatives), "Bench matcher false-positive self-test failed"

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

def log_form_diagnostics(page, label: str):
    logging.info('FORM DIAGNOSTIC [%s] url=%s title=%s', label, page.url, clean(page.title()))
    try:
        forms = page.locator('form')
        for i in range(forms.count()):
            form = forms.nth(i)
            logging.info('FORM %d action=%s method=%s', i, form.get_attribute('action'), form.get_attribute('method'))
        inputs = page.locator('input')
        for i in range(inputs.count()):
            el = inputs.nth(i)
            info = el.evaluate("e => ({type:e.type,name:e.name,id:e.id,placeholder:e.placeholder,valueLength:(e.value||'').length,visible:!!(e.offsetWidth||e.offsetHeight||e.getClientRects().length),disabled:e.disabled,readOnly:e.readOnly,outer:e.outerHTML.slice(0,350)})")
            logging.info('INPUT %d %s', i, info)
        selects = page.locator('select')
        for i in range(selects.count()):
            el = selects.nth(i)
            logging.info('SELECT %d %s', i, el.evaluate("e => ({name:e.name,id:e.id,visible:!!(e.offsetWidth||e.offsetHeight||e.getClientRects().length),disabled:e.disabled,options:[...e.options].map(o=>({text:o.text,value:o.value}))})"))
        buttons = page.locator('button, input[type=submit], input[type=button]')
        for i in range(buttons.count()):
            el = buttons.nth(i)
            logging.info('BUTTON %d %s', i, el.evaluate("e => ({tag:e.tagName,text:(e.innerText||e.value||'').trim(),type:e.type,visible:!!(e.offsetWidth||e.offsetHeight||e.getClientRects().length),disabled:e.disabled,outer:e.outerHTML.slice(0,350)})"))
        OUT.mkdir(exist_ok=True)
        page.screenshot(path=str(OUT / 'form_diagnostic.png'), full_page=True)
    except Exception as exc:
        logging.warning('Form diagnostic collection failed: %s', exc)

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
    # IMPORTANT: the page has TWO submit buttons named Search:
    # the global site search in form 0 and the Cause List SEARCH in form 1.
    # Scope the click to the form that contains #from, otherwise the script
    # submits the global site search and never runs the cause-list query.
    cause_form = page.locator("form").filter(has=page.locator("#from"))
    if cause_form.count() != 1:
        raise RuntimeError(
            f"Expected exactly one Cause List form containing #from; found {cause_form.count()}."
        )
    candidates = [
        cause_form.locator('button[type="submit"]').filter(
            has_text=re.compile(r"^\s*SEARCH\s*$", re.I)
        ),
        cause_form.locator('input[type="submit"][value="SEARCH" i]'),
    ]
    for candidate in candidates:
        for i in range(candidate.count()):
            item = candidate.nth(i)
            if item.is_visible() and item.is_enabled():
                logging.info(
                    "Submitting Cause List form via its SEARCH control: %s",
                    item.evaluate("e => e.outerHTML")
                )
                item.click(timeout=10000, no_wait_after=True)
                return
    raise RuntimeError("Could not find the SEARCH submit control inside the Cause List form.")

def wait_for_requested_date(page, date_value: str):
    # Do not read an old/stale table. The page itself must show the heading
    # for the date just submitted, e.g. CAUSELIST FOR DATE:10-08-2026.
    expected = re.compile(
        rf"CAUSE\s*LIST\s*FOR\s*DATE\s*:\s*{re.escape(date_value)}",
        re.I,
    )
    deadline = time.monotonic() + 12
    while time.monotonic() < deadline:
        body = clean(page.locator("body").inner_text())
        if expected.search(body):
            return
        page.wait_for_timeout(300)
    raise RuntimeError(
        f"CESTAT did not display the cause-list heading for {date_value}; "
        "this date is unverified, not a confirmed no-match."
    )


def download_cause_list_pdf(page, row, d: date) -> str:
    """Download the official PDF linked from a matching cause-list row."""
    OUT.mkdir(exist_ok=True)
    pdf_dir = OUT / "pdfs"
    pdf_dir.mkdir(exist_ok=True)
    filename = f"cestat-delhi-cause-list-{d.isoformat()}.pdf"
    target = pdf_dir / filename
    if target.exists() and target.stat().st_size > 100:
        return f"pdfs/{filename}"

    anchors = row.locator("a")
    candidates = []
    for ai in range(anchors.count()):
        anchor = anchors.nth(ai)
        href = clean(anchor.get_attribute("href") or "")
        label = clean(anchor.inner_text())
        onclick = clean(anchor.get_attribute("onclick") or "")
        if href and href not in ("#", "javascript:void(0)"):
            candidates.append((href, label, onclick))
    candidates.sort(key=lambda x: 0 if ("pdf" in (x[0] + " " + x[1] + " " + x[2]).lower() or "download" in (x[1] + " " + x[2]).lower()) else 1)
    for href, label, onclick in candidates:
        absolute = urljoin(page.url, href)
        try:
            response = page.request.get(absolute, timeout=30000)
            if not response.ok:
                logging.warning("PDF download failed for %s: HTTP %s", absolute, response.status)
                continue
            body = response.body()
            if not body.startswith(b"%PDF-"):
                logging.warning("Linked cause-list document is not a PDF: %s", absolute)
                continue
            target.write_bytes(body)
            logging.info("Downloaded official cause-list PDF for %s: %s (%d bytes)", d, absolute, len(body))
            return f"pdfs/{filename}"
        except Exception as exc:
            logging.warning("Could not download linked PDF %s: %s", absolute, exc)
    logging.warning("No downloadable PDF link was exposed in the matching row for %s", d)
    return ""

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
            # Download the original official PDF linked from this matching row.
            pdf_link = download_cause_list_pdf(page, row, d)
            matches.append(Match(
                d.strftime("%d-%m-%Y"),
                selected_bench,
                bench_type,
                serial,
                uploaded,
                pdf_link,
            ))
    return matches

def run_scan() -> list[Match]:
    end = datetime.now(IST).date()
    start = year_start(end)
    logging.info("Scanning %s through %s", start, end)
    results: list[Match] = []
    consecutive_failures = 0
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context()
        page = context.new_page()
        page.set_default_timeout(10000)
        current = start
        while current <= end:
            date_value = current.strftime("%d-%m-%Y")
            stage = "open official form"
            try:
                # Start each date from a clean form. CESTAT may replace the
                # form DOM after SEARCH; never retain locators across dates.
                page.goto(URL, wait_until="domcontentloaded", timeout=45000)
                page.wait_for_timeout(1200)
                if current == start:
                    log_form_diagnostics(page, "initial official CESTAT form")
                stage = "select Delhi bench"
                sel, labels, delhi_labels = find_bench_select(page)
                selected = choose_delhi(sel, labels, delhi_labels)
                stage = "locate date input"
                dinput = date_input(page)
                logging.info("DATE INPUT chosen: %s", dinput.evaluate("e => ({type:e.type,name:e.name,id:e.id,placeholder:e.placeholder,visible:!!(e.offsetWidth||e.offsetHeight||e.getClientRects().length),disabled:e.disabled,readOnly:e.readOnly,outer:e.outerHTML.slice(0,500)})"))
                if not dinput.is_visible() or not dinput.is_enabled():
                    raise RuntimeError("Date-field candidate exists but is not visible/enabled; inspect INPUT diagnostics above.")
                stage = "fill date"
                dinput.fill(date_value, timeout=8000)
                dinput.press("Tab", timeout=5000)
                stage = "click SEARCH"
                click_search(page)
                stage = "verify result heading"
                wait_for_requested_date(page, date_value)
                body = clean(page.locator("body").inner_text()).casefold()
                if any(term in body for term in ("invalid captcha", "captcha is required", "please enter captcha", "enter captcha code")):
                    raise RuntimeError("CESTAT is requesting CAPTCHA validation; this date cannot be verified automatically.")
                stage = "inspect visible result table"
                tables = page.locator("table")
                if not tables.count():
                    raise RuntimeError("No cause-list table was rendered for the requested date.")
                found = extract_matches(page, selected, current)
                logging.info("%s: VERIFIED; %d Anti-Dumping row(s) found", date_value, len(found))
                results.extend(found)
                consecutive_failures = 0
            except PlaywrightTimeout as exc:
                consecutive_failures += 1
                logging.warning("%s: timeout during %s; date NOT VERIFIED: %s", date_value, stage, exc)
            except Exception as exc:
                consecutive_failures += 1
                logging.warning("%s: failure during %s; date NOT VERIFIED: %s", date_value, stage, exc)
            if consecutive_failures >= 3:
                logging.error("Stopping after 3 consecutive unverified dates. Remaining dates were NOT scanned.")
                break
            current += timedelta(days=1)
            time.sleep(0.2)
        browser.close()
    unique = {}
    for r in results:
        unique[(r.cause_list_date, r.bench_selected, r.bench_type, r.serial_no)] = r
    return sorted(
        unique.values(),
        key=lambda x: (datetime.strptime(x.cause_list_date, "%d-%m-%Y"), x.serial_no),
    )

def write_output(rows: list[Match]):
    OUT.mkdir(exist_ok=True)
    fields = list(Match.__dataclass_fields__)
    with (OUT / "anti_dumping_bench_dates.csv").open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(asdict(x) for x in rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Delhi Anti Dumping"
    ws.append(["Cause List Date", "Bench", "Bench Type", "Sr. No.", "Uploaded Date Time", "Official PDF"])
    for r in rows:
        ws.append([r.cause_list_date, r.bench_selected, r.bench_type, r.serial_no, r.uploaded_date_time, r.pdf_link or "PDF not available"])
        if r.pdf_link:
            cell = ws.cell(ws.max_row, 6)
            cell.hyperlink = r.pdf_link
            cell.style = "Hyperlink"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="5B2C83")
    for i, width in enumerate([18, 22, 24, 12, 25, 48], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    notes = wb.create_sheet("Notes")
    notes.append(["Period", "Year to date"])
    notes.append(["Date range", f"{year_start(datetime.now(IST).date())} to {datetime.now(IST).date()}"])
    notes.append(["Exact filter", "Delhi Bench; Bench Type contains Anti-Dumping after case- and separator-insensitive normalisation, including suffixes such as (AD)."])
    notes.append(["Source", URL])
    notes.append(["PDF handling", "For each matching Anti-Dumping row, the workflow downloads the official PDF linked from that cause-list row when available. The PDF is published in results/pdfs and linked from the CSV, Excel, and dashboard."])
    notes.append(["Important", "Check monitor.log. A failed/unverified date is not a confirmed no-match date."])

    # User-supplied known listings are retained as an explicit audit checklist.
    # They are NOT inserted into the results unless the official cause-list
    # search actually extracts a matching row for that date.
    expected_dates = [
        value for value in ("10-08-2026", "23-09-2026", "25-11-2026")
        if year_start(datetime.now(IST).date())
        <= datetime.strptime(value, "%d-%m-%Y").date()
        <= datetime.now(IST).date()
    ]
    verification = wb.create_sheet("Expected-date check")
    verification.append(["Expected cause-list date", "Rows extracted", "Check"])
    counts = {}
    for row in rows:
        counts[row.cause_list_date] = counts.get(row.cause_list_date, 0) + 1
    for expected in expected_dates:
        count = counts.get(expected, 0)
        verification.append([expected, count, "FOUND" if count else "NOT FOUND IN EXTRACTED ROWS - check monitor.log"])
    verification.freeze_panes = "A2"
    verification.column_dimensions["A"].width = 25
    verification.column_dimensions["B"].width = 18
    verification.column_dimensions["C"].width = 58
    wb.save(OUT / "anti_dumping_bench_dates.xlsx")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--verbose", action="store_true")
    args = ap.parse_args()
    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING, format="%(levelname)s: %(message)s")
    validate_bench_matcher()
    logging.info("Bench Type matching self-test passed.")
    rows = run_scan()
    write_output(rows)
    found_dates = {row.cause_list_date for row in rows}
    for expected in ("10-08-2026", "23-09-2026", "25-11-2026"):
        logging.info("Expected listing %s: %s", expected, "FOUND" if expected in found_dates else "NOT FOUND IN EXTRACTED ROWS")
    print(f"Completed official cause-list scan. Delhi / Anti-Dumping matches: {len(rows)}.")
    print("Check the log for dates marked 'search failed / date not verified'; those dates are not confirmed negative results.")
    pdf_count = len(list((OUT / "pdfs").glob("*.pdf"))) if (OUT / "pdfs").exists() else 0
    print(f"Official cause-list PDFs downloaded: {pdf_count}.")
    print("Rows without an available PDF link are marked with a blank PDF link in the report.")
    print("Reports: output/anti_dumping_bench_dates.xlsx and output/anti_dumping_bench_dates.csv")
    return 0

if __name__ == "__main__":
    sys.exit(main())
