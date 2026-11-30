# CESTAT Delhi — Anti-Dumping Bench Tracker

A Python project that searches the official CESTAT daily cause-list form date-by-date for the Delhi / New Delhi Bench and identifies rows whose Bench Type is Anti Dumping / Anti-Dumping. It records the cause-list date, selected Bench, serial number, upload date/time and linked PDF URL.

## Important limitation

The tracker uses the official [daily cause-list search](https://cestat.gov.in/viewcauselist), selecting Delhi and submitting each date individually. It does not bypass CAPTCHA. If CESTAT returns a CAPTCHA/validation error or the results page cannot be verified, the log marks that date as unverified; an empty output is not proof that no Anti-Dumping Bench sat.

Sources: [CESTAT notices/reports](https://cestat.gov.in/noticestatus), [cause list](https://cestat.gov.in/viewcauselist), [CESTAT website](https://cestat.gov.in/).

## Output

Each run creates `output/anti_dumping_bench_dates.csv`, `output/anti_dumping_bench_dates.xlsx`, and `output/source_documents/` containing downloaded source PDFs where publicly linked. The six-month scan covers complete calendar months (for a run ending 30 November 2026: 1 June–30 November 2026).

## Run locally

```bash
python -m pip install -r requirements.txt
python tracker.py --months 6 --verbose
```

## GitHub Actions

The workflow runs daily at 09:00 IST and can also be started manually under **Actions → Scan CESTAT Anti-Dumping Bench**. Download the report from the workflow run's **Artifacts** section.

## Verification

Matches are extracted from official daily cause-list rows. Open each linked original PDF to verify the listing. Review `monitor.log` in the artifact: dates reported as failed or unverified must not be treated as confirmed no-match dates.
