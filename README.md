# Bordro Bridge

[Türkçe kullanım kılavuzu](README.tr.md)

A local, open-source utility that converts Excel/CSV payroll exports into a
common workbook with explicit column mapping and row-level error reporting.
Built for developers and payroll teams who repeatedly clean different tabular
exports before importing them into their own applications.

**Status: initial release.** No vendor-specific compatibility, external adoption,
production deployment or official SGK certification is claimed. The initial
implementation was prepared with AI assistance and needs real-world feedback.

## What it does

- Reads `.xlsx` or `.csv`, including UTF-8 and explicitly selected CP1254 CSV.
- Recognizes common Turkish headers, or uses your own JSON column mapping.
- Normalizes payroll periods and explicitly selected Turkish/English money formats.
- Preserves string employee identifiers, including leading zeroes.
- Excludes invalid rows, rejects every duplicate employee-period row, and reports
  source row numbers and reasons without repeating sensitive raw values.
- Writes `Bordro`, `Hatalar` and `Ozet` worksheets. Missing amounts stay blank;
  real zeroes remain zeroes. Accepted amounts are numeric Excel cells.
- Runs locally through a CLI, Python API or an optional Tkinter desktop interface.

This is a **data normalization tool**. It does not calculate tax, insurance,
incentives or gross-to-net payroll, and does not produce an official SGK submission.
It does not convert PDFs or scanned payslips. No network requests are made by the
application. Dependency installation requires access to a package registry.

## Install from a downloaded repository

Requires Python 3.10+. This project has not been published to PyPI. From its folder:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m pip install --no-deps -e .
```

On macOS/Linux use `.venv/bin/python` instead of `.\.venv\Scripts\python.exe`.

## Desktop interface

```powershell
.\.venv\Scripts\python.exe -m bordro_bridge.gui
```

On Windows, `BASLAT.cmd` also starts the installed desktop interface. Tkinter is
part of standard Windows Python installations; Linux distributions may need
their `python3-tk` package. The GUI defaults to UTF-8 CSV and the first worksheet.
Choose a new output filename; it does not overwrite existing files. The CLI
supports additional encodings and explicit CSV delimiters.

## CLI examples

```powershell
.\.venv\Scripts\python.exe -m bordro_bridge examples/ornek-bordro.csv converted.xlsx
.\.venv\Scripts\python.exe -m bordro_bridge examples/hatalari-goster.csv review.xlsx
.\.venv\Scripts\python.exe -m bordro_bridge examples/ozel-basliklar.csv custom.xlsx --mapping examples/mapping.json --money-locale en
```

The second example intentionally exits with **2** because rows need review.
Exit codes: **0** all nonblank data rows accepted, **1** input/options/output error,
**2** workbook created but some data rows rejected. Zero accepted rows can still
produce an error report. Check the counts before importing the result elsewhere.

Additional options:

```text
--sheet "Export"         select the Excel worksheet (default: first)
--header-row 3           1-based header row, between 1 and 100
--period 2026-12         fill missing periods; existing periods are retained
--money-locale tr        text 1.234,56 (default); use en for 1,234.56
--encoding cp1254        for legacy Turkish CSV exports
--delimiter ";"          comma, semicolon or tab; default: detect
--overwrite              explicitly allow replacing an existing output
```

## Common schema

| Field | Meaning | Required |
| --- | --- | --- |
| `employee_id` | String employee identifier, not a national ID | Yes |
| `full_name` | Employee's full name | Yes |
| `period` | Payroll month, normalized to `YYYY-MM` | Column or `--period` |
| `gross_pay` | Existing gross amount, not recalculated | At least gross or net |
| `net_pay` | Existing net amount, not recalculated | At least gross or net |
| `paid_days` | Integer between 0 and 31 for this generic schema | No |

The day range is a file-schema check, not a statement of SGK rules. Negative
amounts are retained to permit correction exports; no accounting policy is
inferred. Maximum absolute amount is 9,999,999,999.99. More than two nonzero
decimal places are rejected rather than rounded. Numeric Excel cells are read
as numbers; `--money-locale` controls only textual amounts. Text `1.234` is
1,234.00 with `tr`, whereas `en` rejects it for having three decimal places.

Numeric employee identifiers are rejected because leading zeroes may already
have been lost. Export the identifier column as actual text. A numeric cell's
display format does not restore lost zeroes. Unknown columns are omitted from
the output. Review your mapping before converting.

## Custom headers

`examples/mapping.json` maps standard field names to exact source header names.
Header comparison ignores case, Turkish diacritics, spaces and punctuation.
An explicit mapping overrides automatic aliases for that field. Ambiguous
headers, missing explicitly mapped columns and one source column assigned to
multiple fields cause a structural error instead of guessing.

## Python API

```python
from bordro_bridge import convert

result = convert("input.xlsx", "output.xlsx", sheet="Export", period="2026-12")
print(result.valid_rows, result.rejected_rows)
```

## File handling

Input limit: 10 MiB, 50,000 nonblank data rows, 100 columns. XLSX expanded limit:
80 MiB and 2,000 ZIP entries. `.xls`, `.xlsm`, PDF and password-protected files
are unsupported. Source workbooks are not modified. Formulas in mapped fields
are rejected; values in unmapped fields are omitted, not evaluated. Export
calculated source values before conversion. Output text is written as literal
Excel text. Error reports exclude names, employee IDs and raw cell contents,
but accepted rows still contain payroll data. Protect input and output files.

## Development

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Tests exercise Turkish/English amounts, identifiers, duplicates, rejected rows,
CSV encodings, XLSX input, mapping, formulas and CLI behavior. GitHub Actions
configuration is included; its remote status must be checked after publishing.
Only synthetic fixtures are included. See [CONTRIBUTING](CONTRIBUTING.md) and
[SECURITY](SECURITY.md).

## Roadmap

- Collect synthetic export fixtures from different payroll applications.
- Add documented, tested adapters for specific target import schemas.
- Add redacted JSON diagnostics and configurable schema validation.

These items are planned, not existing features. No support for Logo, Luca,
Mikro, ETA or an official SGK upload format is implied.

## License

MIT. Dependency licenses remain those of their respective authors. This project
is independent and is not affiliated with SGK or a payroll software vendor.
