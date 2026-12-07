# CESTAT Delhi — Anti-Dumping Bench Tracker

A Python project that searches the official CESTAT daily cause-list form date-by-date for the Delhi / New Delhi Bench and identifies rows whose Bench Type is Anti Dumping / Anti-Dumping. The configured historical scan period is **1 January 2025 through 30 December 2025 (both dates inclusive)**. It records the cause-list date, selected Bench, Bench Type, serial number and upload date/time.

## Source and verification

The tracker uses the official [daily cause-list search](https://cestat.gov.in/viewcauselist), selects Delhi and submits each date individually. It does not bypass CAPTCHA. If CESTAT returns a CAPTCHA/validation error or the results page cannot be verified, the log marks that date as unverified; an empty output is not proof that no Anti-Dumping Bench sat.

## PDF downloads and report

For every matching Anti-Dumping cause-list row, the scanner attempts to download the original PDF linked from that exact official result row. Successfully downloaded PDFs are saved as `output/pdfs/cestat-delhi-cause-list-YYYY-MM-DD.pdf` and published under `results/pdfs/`.

The dashboard displays a **Download PDF** link immediately beside the matching cause-list date. The CSV stores the relative PDF path in its `pdf_link` column, and the Excel report makes the PDF path clickable. If CESTAT does not expose a downloadable PDF link for a row, the report marks the PDF as unavailable rather than fabricating a link.

Each run creates:
- `output/anti_dumping_bench_dates.csv`
- `output/anti_dumping_bench_dates.xlsx`
- `output/pdfs/` (original cause-list PDFs successfully retrieved)

The scan workflow publishes the CSV, Excel file, and PDFs to the repository and deploys the GitHub Pages dashboard. The scan is available under **Actions → Scan CESTAT Anti-Dumping Bench**. Its default start and end dates are `2025-01-01` and `2025-12-30`; both can be changed when manually dispatching the workflow. The Python script also accepts `--start-date` and `--end-date` in `YYYY-MM-DD` format. Review the workflow log for dates marked failed or unverified; those are not confirmed no-match dates.

## Live dashboard

https://ashutoshchauhan212-pixel.github.io/CESTAT-Delhi-Anti-Dumping-Tracker/

