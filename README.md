# Customer List Cleaner

![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)
![License: MIT](https://img.shields.io/badge/license-MIT-green)
![Version 0.1.0](https://img.shields.io/badge/version-0.1.0-informational)

A small Python automation tool that turns a messy customer CSV export into a
clean, formatted Excel workbook. This is a **portfolio sample project** built
with fictional data to demonstrate CSV data-cleaning and Excel reporting with
pandas and openpyxl.

## The problem it solves

Customer lists exported from CRMs, web forms, and spreadsheets usually arrive
with inconsistent casing, stray whitespace, phone numbers in five different
formats, duplicate rows, and missing fields. Cleaning that by hand is slow and
error-prone. This script does it in one run and, importantly, **flags** problem
rows for human review instead of silently deleting data.

## What it does

- Trims whitespace, collapses repeated spaces; normalizes name/company/city
  casing and state codes (`or` → `OR`)
- Lowercases emails and flags missing or invalid ones
- Treats placeholder values (`N/A`, `unknown`, `-`, ...) as missing data
- Normalizes phone numbers to a consistent `+1-XXX-XXX-XXXX` format,
  including numbers with extensions (`+1 (743) 200-6310 ext. 214`)
- Removes duplicates (same email, or same name + phone) and blank rows,
  counting everything it removes
- Adds a `Data Issues` column explaining what is wrong with each flagged row,
  and highlights those rows in yellow
- Writes a formatted Excel file with filters, frozen headers, and auto-sized
  columns

## Input / output

- **Input:** a CSV with columns `name, email, phone, company, city, state`
  (common header aliases such as `Email Address` or `Phone Number` are also
  accepted). See `sample_data/customers_raw.csv` — all data is fictional, and
  it deliberately contains the dirty shapes listed above: mixed casing,
  padded fields, five phone formats, an exact duplicate row, placeholder
  `N/A` values, a blank line, and a blank `,,,,,` spreadsheet row.
- **Output:** `output/customers_cleaned.xlsx` with two sheets:
  - `Cleaned Customers` — the cleaned, deduplicated list
  - `Cleaning Report` — counts of rows in/out, blank rows dropped,
    duplicates removed, rows flagged

### Example run (bundled sample data)

Actual output of running the script on the bundled sample:

```console
$ python clean_customers.py sample_data/customers_raw.csv output/customers_cleaned.xlsx
Input : sample_data/customers_raw.csv (77 rows)
Output: output/customers_cleaned.xlsx (64 rows)
Duplicates removed: 12
Blank rows dropped: 1
Rows flagged for review: 8
```

## Run it with Python

```bash
pip install -r requirements.txt
python clean_customers.py                            # uses the sample data
python clean_customers.py my_customers.csv out.xlsx  # your own files
python clean_customers.py --version
```

### Parameters

| Argument | Default | Meaning |
| --- | --- | --- |
| `input` (positional, optional) | `sample_data/customers_raw.csv` next to the script/.exe, else the bundled sample | CSV file to clean |
| `output` (positional, optional) | `output/customers_cleaned.xlsx` | Excel workbook to write (parent folders are created) |
| `--version` | — | Print the version and exit |

There is no config file; the column names, placeholder list, and duplicate
rules are constants at the top of `clean_customers.py`
(`REQUIRED_COLUMNS`, `COLUMN_ALIASES`, `PLACEHOLDERS`) if you need to adapt
them to a different export format.

## Run it as a Windows .exe (no Python needed)

If a prebuilt `CustomerListCleaner.exe` is provided (for example from the
GitHub Actions artifact or a release download), just double-click it:

- With no setup, it runs on the bundled sample data and writes
  `output/customers_cleaned.xlsx` next to the .exe.
- To clean your own list, create a `sample_data` folder next to the .exe and
  put your file in it as `customers_raw.csv`, then double-click again. A file
  next to the .exe always takes priority over the bundled sample.
- You can also run it from a terminal: `CustomerListCleaner.exe in.csv out.xlsx`
- The console window stays open when double-clicked so you can read the result
  or any error message.

## Build the .exe yourself (developers, Windows)

PyInstaller cannot cross-compile, so the .exe must be built on Windows:

- **Easiest:** double-click `build_exe.bat` (requires Python 3.10+). It
  installs dependencies and produces `dist\CustomerListCleaner.exe`.
- **Manually:**
  ```bat
  pip install -r requirements.txt pyinstaller
  pyinstaller --clean --noconfirm clean_customers.spec
  ```
- **GitHub Actions:** `.github/workflows/build-exe.yml` builds the .exe on a
  `windows-latest` runner and uploads it as a downloadable artifact. Note the
  workflow file must sit at the repository root, i.e. this project folder
  should be the root of its GitHub repository.

## Project structure

```
customer-list-cleaner/
├── clean_customers.py        # the tool (single file)
├── sample_data/
│   └── customers_raw.csv     # fictional dirty sample input
├── tests/
│   ├── conftest.py
│   └── test_clean_customers.py
├── output/                   # generated workbook (git-ignored)
├── requirements.txt          # pandas, openpyxl
├── requirements-dev.txt      # + pytest, for running the tests
├── clean_customers.spec      # PyInstaller config
├── build_exe.bat             # one-click Windows .exe build
├── .github/workflows/build-exe.yml
├── CHANGELOG.md
└── LICENSE                   # MIT
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest -q
```

The suite covers phone-format variants (including extensions), casing /
whitespace / placeholder normalization, both duplicate rules, blank-row
handling, header aliases, missing-column errors, empty input, and an
end-to-end run that checks the generated workbook. Tests write only to
temporary directories and never touch `sample_data/`.

## FAQ / limitations

- **Which phone numbers are supported?** US-style 10-digit numbers (with an
  optional leading `1` and an optional extension, which is dropped).
  International numbers are flagged as `missing/invalid phone` rather than
  guessed at.
- **Why is a flagged row still in the output?** By design: the tool removes
  only blank rows and duplicates. Anything questionable is kept, explained in
  `Data Issues`, and highlighted so a human decides.
- **Two different people share an email / phone — what happens?** The first
  row wins and the later one counts as a duplicate. Shared inboxes
  (`info@company.com`) will collapse to one row; check the Cleaning Report
  counts if that matters for your list.
- **Name casing looks wrong for `McDonald` / `van der Berg`.** Casing uses
  simple title-casing, so `MCDONALD` becomes `Mcdonald`. Company suffix
  `LLC` is restored, but other name particles are not special-cased.
- **State must be a 2-letter code.** `Texas` is uppercased to `TEXAS`, not
  converted to `TX`.
- **Input must be CSV.** `.xlsx` input is not supported yet (see roadmap);
  export to CSV first. UTF-8 encoding is assumed.

## Roadmap

Not yet implemented — listed honestly rather than implied:

- [ ] Accept `.xlsx` input as well as CSV
- [ ] International phone formats (via a real phone-parsing library)
- [ ] Fuzzy duplicate detection (typos in names/emails), not just exact keys
- [ ] Optional config file for column mapping instead of editing constants
- [ ] Keep phone extensions in a separate output column

## Tech

Python 3.10+, pandas, openpyxl. Single-file .exe packaging via PyInstaller
(`clean_customers.spec`). MIT licensed — see `LICENSE`.
