# OpenEdu Toolkit

Open-source spreadsheet reconciliation and reporting for educational institutions and youth organizations.

**OpenEdu Toolkit** is an initial, local-first prototype. [Русская инструкция](README.ru.md). Its aim is to reduce repetitive administrative work without sending spreadsheets to a cloud service.

## Features

- Compare two XLSX workbooks by a unique record identifier. Identify added, removed, changed and unchanged records, and inspect individual cell differences.
- Group records by district, school type or another column. Count records and optionally sum a numeric field such as staff full-time equivalents (FTE).
- Download formatted Excel reports, including source snapshots for reconciliation, detailed differences, grouped results and totals.
- Use fictional school records to explore the workflow before using your own data.
- Run automated tests with Python's standard library.

## Quick start

Requires Python 3.10 or later. Open a terminal:

```sh
git clone https://github.com/korzandr2001-svg/openedu-toolkit.git
cd openedu-toolkit
python -m venv .venv
```

Activate the environment:

- macOS/Linux: `source .venv/bin/activate`
- Windows PowerShell: `.venv\Scripts\Activate.ps1`

Then run:

```sh
python -m pip install -r requirements.txt
python -m openedu
```

Open **http://127.0.0.1:8765** in your browser. Select English or Русский in the header (or open http://127.0.0.1:8765/?lang=ru). The interface and common validation messages are bilingual; input headers, data, and exported workbook labels remain as in the original English report format. Press Ctrl+C in the terminal to stop the service. To use another port, run `python -m openedu --port 8766`.

## Example workflow

1. Download the two synthetic workbooks from the home page.
2. Upload them into Compare workbooks, using `School ID` as the key. Use the first worksheet or specify `Schools`.
3. Preview the changes: 2 unchanged, 1 changed, 1 added and 1 removed.
4. The preview opens in a new tab; return to the original form tab and choose Export report without reselecting files. The built-in sample comparison also offers a direct report download.
5. Under Group statistics, upload the second workbook. Enter `District` as the group and `Staff FTE` as the numeric column. The grand total should be 4 records and 3.0 FTE.

All demo IDs, districts and values are fictional; no personal records are included.

## Input and comparison rules

- XLSX only (not XLS, XLSM or CSV). First row contains unique nonempty text headers; data starts on row 2.
- A key must be nonempty and unique in each file. Keys are matched as trimmed, case-sensitive strings. Store identifiers with leading zeros as text.
- Shared non-key columns are compared by exact cell value and type, with an absolute tolerance of 1e-9 for numeric values. Columns exclusive to one source are reported separately, not compared.
- Formula values rely on the cached results saved by Excel. Recalculate and save a workbook in Excel before importing it; OpenEdu does not evaluate formulas.
- Group labels use the displayed text conversion of cell values; blank cells use the label "(blank)". Avoid mixing types or using that literal label in a group column. Blank numeric values are excluded from sums; other nonnumeric values are rejected.
- Maximum per workbook: 8 MB compressed, 48 MB expanded, 10,000 data rows and 60 columns. The preview shows up to 100 rows per table; exports are complete.

## Privacy and limitations

The service binds only to loopback (127.0.0.1). Spreadsheet data is processed in memory and is not intentionally saved on the server or transmitted elsewhere. Reports are downloaded to the browser. The service has no sign-in, database, telemetry or external API calls. Do not expose it to a public network or treat it as a production multi-user server. Only open workbooks from trusted sources, and follow your institution's data policy.

Version 0.1.0 does not include user accounts, event management, fuzzy matching, formula recalculation or automatic synchronization. It has not been validated on real institutional records. Review outputs before using them for official reporting.

## Development

```sh
python -m unittest discover -s tests -v
```

- `openedu/core.py`: spreadsheet I/O, comparison, aggregation and report generation
- `openedu/web.py`: local HTTP interface
- `tests/`: core and HTTP integration tests
- `CHANGELOG.md`: changes by version

Contributions and reproducible bug reports are welcome. Use anonymized or synthetic sample workbooks in issues and pull requests. Never post personal data, credentials or institutional records.

## License

MIT. See [LICENSE](LICENSE).
