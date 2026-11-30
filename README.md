# CESTAT Delhi — Anti-Dumping Bench Tracker

A Python project that scans publicly accessible CESTAT notice/roster pages and identifies official documents expressly assigning Anti-Dumping matters to a Bench at New Delhi. It records order dates, effective dates/periods, Coram, order number and source URL.

## Important limitation

The official [daily cause-list search](https://cestat.gov.in/viewcauselist) asks for a selected Bench, date and CAPTCHA. GitHub Actions cannot legitimately bypass that CAPTCHA. This project scans public notice/roster documents; it does not claim to have exhaustively searched CAPTCHA-protected daily cause lists.

Sources: [CESTAT notices/reports](https://cestat.gov.in/noticestatus), [cause list](https://cestat.gov.in/viewcauselist), [CESTAT website](https://cestat.gov.in/).

## Output

Each run creates `output/anti_dumping_bench_dates.csv`, `output/anti_dumping_bench_dates.xlsx`, and `output/source_documents/` containing downloaded source PDFs where publicly linked. The report keeps the order date separate from the effective date/period stated in the roster.

## Run locally

```bash
python -m pip install -r requirements.txt
python tracker.py --months 6 --verbose
```

## GitHub Actions

The workflow runs daily at 09:00 IST and can also be started manually under **Actions → Scan CESTAT Anti-Dumping Bench**. Download the report from the workflow run's **Artifacts** section.

## Verification

Matches are candidates based on official document text. Open each linked original order before relying on the extracted date or Coram. A missing match is not proof that no Anti-Dumping Bench sat, particularly because the daily cause-list search is CAPTCHA-protected.
