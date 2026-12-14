# File Profiling Utilities

Create local JSON specifications for CSV files and Excel workbooks. Reports
describe observed column types, missing values, text lengths, whitespace, and
leading-zero text integers without including data rows or sample values.

Headers and worksheet names are replaced with numbered names by default. Both
tools run locally; they do not upload files or require Excel to be installed.

## Setup

Use Python 3.10 or newer. Run these commands from the repository root:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Use `.\.venv\Scripts\python.exe` in place of `python` in the examples below,
or activate your virtual environment first. If you use Anaconda, activate your
chosen environment and run `python -m pip install -r requirements.txt` instead.
The CSV profiler uses only the Python standard library; Excel requires
`openpyxl`.

## Profile Excel

```powershell
python -m scripts.profile_excel "C:\local\source.xlsx" --output "C:\local\excel_spec.json"
```

Supported formats: `.xlsx`, `.xlsm`, `.xltx`, and `.xltm`. Legacy `.xls`, binary
`.xlsb`, and password-encrypted workbooks are not supported. Macros and formulas
are never executed. The input workbook is opened for reading and never saved.

| Option | Behavior |
| --- | --- |
| `--output PATH` | Write a new JSON file. Without this option, print JSON to standard output. |
| `--sheet N` | Select a worksheet by its one-based position; repeat for several worksheets. |
| `--header-row N` | Start at row N, skipping earlier rows. Default: 1. |
| `--no-header` | Treat the first selected row as data. |
| `--include-headers` | Include original column headers after reviewing them locally. |
| `--include-sheet-names` | Include original worksheet names after reviewing them locally. |

For example, profile worksheets 1 and 3 with headers on row 4:

```powershell
python -m scripts.profile_excel "C:\local\source.xlsx" --sheet 1 --sheet 3 --header-row 4 --output "C:\local\excel_spec.json"
```

By default, all worksheets are profiled, including hidden worksheets. Chart
sheets are excluded from worksheet positions. Repeated selections are reported
once, in selection order. Empty worksheets produce zero-row, zero-column
summaries. Each worksheet has its own `columns` array and row count.

Excel-specific behavior:

- Native numbers, booleans, dates/datetimes, times, and durations retain their
  decoded types. Text uses the same classification rules as the CSV profiler.
- Formula and Excel error cells are counted as `formula` and `error`. Formula
  expressions and cached results are omitted. Formula headers remain anonymous
  even with `--include-headers`.
- Empty and whitespace-only cells are missing. Entirely blank data rows are
  skipped and counted separately. `NA` and `NULL` remain literal text.
- Column width follows populated cells across the selected rows, including
  columns beyond the header. Trailing cells with no value are ignored. Merged
  cells have a value only in their top-left cell; other positions are missing.
- Text lengths count original characters in nonmissing text cells, before
  trimming. Native cells, formulas, and errors do not contribute text lengths.
- Display formats are not analyzed. An integer displayed as `00012` is still
  numeric; a text value `00012` receives a string storage recommendation.

Worksheets are read in streaming mode and rows are not retained by the profiler.
`openpyxl` may still load workbook metadata and shared strings into memory, so
memory use depends on workbook structure as well as column count.

## Profile CSV

```powershell
python -m scripts.profile_csv "C:\local\source.csv" --output "C:\local\csv_spec.json"
python -m scripts.profile_csv "C:\local\source.csv" --delimiter ";" --encoding "utf-8-sig" --no-header
```

The defaults are UTF-8 with optional BOM, comma delimiter, and a header in the
first record. Use `--include-headers` to include reviewed original headers.
Empty CSV records are skipped and counted; records with a different number of
fields from the first record are rejected. Empty files and files starting with
a blank record are rejected.

The original command still works, and Excel has a matching convenience command:

```powershell
python profile_csv.py "C:\local\source.csv"
python profile_excel.py "C:\local\source.xlsx"
```

## Reports and interpretation

Each column reports its position, anonymous name, missing/nonmissing counts,
observed type counts, inferred type, suggested storage type, observed nullability,
length bounds, surrounding whitespace count, leading-zero integer count, and
text date format counts. Excel reports place these columns under `sheets`;
CSV reports have one top-level `columns` array.

Mixed integers and numbers infer `number`; other combinations infer `mixed`.
Leading-zero text integers, mixed/text/unknown columns, and Excel formulas and
errors receive a `string` storage recommendation. All-missing columns infer
`unknown`. Dates in text recognize `YYYY-MM-DD`, `MM/DD/YYYY`, and `DD/MM/YYYY`;
ambiguous dates can count toward both slash-separated formats.

These are observations, not guaranteed constraints. Neither tool infers keys,
uniqueness, relationships, categories, business meanings, or required fields.

Reports omit source paths, data samples, and formula expressions. Explicitly
included headers and sheet names may contain sensitive text, and aggregate
counts can also be sensitive. Review reports locally before sharing them.
`--no-header` and `--include-headers` cannot be combined. Existing output files
are never overwritten; parent directories must already exist. Commands exit
with 0 on success, 1 for profiling failures, or 2 for invalid command syntax.
Profiling failures print a generic message without source exception details.
The Excel command identifies missing input files, missing output directories,
existing outputs, invalid options, missing dependencies, permission failures,
and unreadable workbook archives using fixed messages that omit source paths
and values. Create the output directory before running the command.

## Project layout

```text
Utilities/
|-- scripts/
|   |-- __init__.py
|   |-- profile_csv.py        # CSV implementation
|   `-- profile_excel.py      # Excel implementation
|-- tests/
|   |-- test_profile_csv.py
|   `-- test_profile_excel.py # Synthetic fixtures generated during tests
|-- .github/workflows/tests.yml
|-- .gitignore
|-- AGENTS.md                # Local agent instructions and privacy policy
|-- profile_csv.py           # Original command compatibility
|-- profile_excel.py         # Matching convenience command
|-- pytest.ini
|-- requirements.txt
|-- requirements-dev.txt
`-- README.md
```

Keep operational inputs and generated reports outside the repository. The
`.gitignore` also excludes spreadsheet/CSV inputs, JSON reports, local settings,
credentials, environments, and test artifacts.

## Development

```powershell
python -m pip install -r requirements-dev.txt
python -m pytest -q
```

Tests create only synthetic files under `tests/.pytest_tmp/`, as configured in
`pytest.ini`. GitHub Actions runs these tests on Windows and Linux with Python
3.10 and 3.13.

## Publish to GitHub

From this directory, initialize Git if needed and stage the project files
explicitly:

```powershell
git init -b main
git add README.md .gitignore requirements.txt requirements-dev.txt pytest.ini
git add profile_csv.py profile_excel.py scripts/__init__.py scripts/profile_csv.py scripts/profile_excel.py
git add tests/test_profile_csv.py tests/test_profile_excel.py .github/workflows/tests.yml
git diff --cached --stat -- README.md .gitignore requirements.txt requirements-dev.txt pytest.ini profile_csv.py profile_excel.py scripts/__init__.py scripts/profile_csv.py scripts/profile_excel.py tests/test_profile_csv.py tests/test_profile_excel.py .github/workflows/tests.yml
git diff --cached -- README.md .gitignore requirements.txt requirements-dev.txt pytest.ini profile_csv.py profile_excel.py scripts/__init__.py scripts/profile_csv.py scripts/profile_excel.py tests/test_profile_csv.py tests/test_profile_excel.py .github/workflows/tests.yml
git commit -m "Add CSV and Excel profiling utilities"
```

Review the staged files before committing. Create an empty GitHub repository,
then use its URL in the following commands:

```powershell
git remote add origin https://github.com/YOUR_USERNAME/Utilities.git
git push -u origin main
```

If this directory already has a Git repository or remote, use its existing
configuration instead of initializing it or replacing its remote. `AGENTS.md`
is retained locally and omitted from the staging commands so you can decide
whether to publish your environment-specific agent instructions separately.
