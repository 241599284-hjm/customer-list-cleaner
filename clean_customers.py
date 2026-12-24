"""Clean a messy customer CSV export into a formatted Excel workbook.

What it does
------------
- Trims whitespace, collapses repeated spaces, normalizes name casing
- Lowercases emails and flags invalid/missing ones
- Treats placeholder values ("N/A", "-", "unknown", ...) as missing
- Normalizes phone numbers to a consistent +1-XXX-XXX-XXXX format
  (extensions such as "ext. 214" are stripped)
- Removes exact and near duplicates (same email, or same name + phone)
- Flags rows with missing fields instead of silently dropping them
- Writes a formatted .xlsx with a "Cleaned Customers" sheet and a
  "Cleaning Report" sheet summarizing every change

Usage
-----
    python clean_customers.py [input.csv] [output.xlsx]
    python clean_customers.py --version

Defaults: sample_data/customers_raw.csv -> output/customers_cleaned.xlsx
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

__version__ = "0.1.0"

logger = logging.getLogger(__name__)


def _app_dir() -> Path:
    """Folder the program lives in (the .exe folder when frozen)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_dir() -> Path:
    """Folder holding bundled files (PyInstaller one-file extraction dir)."""
    return Path(getattr(sys, "_MEIPASS", _app_dir()))


BASE_DIR = _app_dir()
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
REQUIRED_COLUMNS = ["name", "email", "phone", "company", "city", "state"]
# Header spellings seen in real CRM / spreadsheet exports.
COLUMN_ALIASES = {
    "full name": "name",
    "customer name": "name",
    "e-mail": "email",
    "email address": "email",
    "phone number": "phone",
    "telephone": "phone",
    "company name": "company",
    "organization": "company",
    "organisation": "company",
}
# Placeholder spellings that mean "no value" rather than real data.
PLACEHOLDERS = {"n/a", "na", "none", "null", "unknown", "-", "--"}
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
FLAG_FILL = PatternFill("solid", fgColor="FFF2CC")


def default_input() -> Path:
    """Find the default CSV: next to the program first, then bundled sample.

    If neither exists (e.g. the .exe was moved on its own), ask the user
    to type or paste a path instead of crashing.
    """
    for candidate in (BASE_DIR / "sample_data" / "customers_raw.csv",
                      _resource_dir() / "sample_data" / "customers_raw.csv"):
        if candidate.exists():
            return candidate
    entered = input("Input CSV not found. Enter the path to your "
                    "customers CSV file: ").strip().strip('"')
    return Path(entered)


def pause_if_double_clicked() -> None:
    """Keep the console open when run by double-clicking the .exe."""
    if getattr(sys, "frozen", False) and len(sys.argv) == 1:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass


def normalize_phone(raw: object) -> str:
    """Return +1-XXX-XXX-XXXX for US-style numbers, '' if unusable.

    Accepts punctuation variants such as ``(415) 898-5088``,
    ``+1 415.898.5088`` and numbers with an extension
    (``415-898-5088 ext. 214``); the extension is dropped because the
    cleaned list keeps one main number per contact.
    """
    if raw is None or (not isinstance(raw, str) and pd.isna(raw)):
        return ""
    text = re.split(r"(?i)\b(?:ext\.?|extension)\b", str(raw))[0]
    digits = re.sub(r"\D", "", text)
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    if len(digits) != 10:
        return ""
    return f"+1-{digits[0:3]}-{digits[3:6]}-{digits[6:10]}"


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Lowercase/strip headers, apply aliases, verify required columns."""
    df = df.copy()
    df.columns = [COLUMN_ALIASES.get(str(c).strip().lower(),
                                     str(c).strip().lower())
                  for c in df.columns]
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            "Input CSV is missing required column(s): "
            + ", ".join(missing)
            + ". Expected columns: " + ", ".join(REQUIRED_COLUMNS))
    extra = [c for c in df.columns if c not in REQUIRED_COLUMNS]
    if extra:
        logger.warning("Ignoring unexpected column(s): %s", ", ".join(extra))
    return df[REQUIRED_COLUMNS]


def clean(df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, int]]:
    """Clean a raw customer DataFrame.

    Returns ``(cleaned, report)`` where *report* counts rows in/out,
    blank rows dropped, duplicates removed (by email, then by
    name + phone) and rows flagged with data issues. Rows with
    problems are kept and described in the ``data_issues`` column;
    only blank rows and duplicates are removed.
    """
    df = _normalize_columns(df)
    report: dict[str, int] = {"rows_in": len(df)}

    for col in REQUIRED_COLUMNS:
        df[col] = (df[col].astype("string").str.strip()
                   .str.replace(r"\s+", " ", regex=True).fillna(""))
    for col in ["name", "email", "company", "city", "state"]:
        df.loc[df[col].str.lower().isin(PLACEHOLDERS), col] = ""

    # Fully blank rows (e.g. ",,,,," left by a spreadsheet export) carry
    # no information at all, so drop and count them.
    blank = df.eq("").all(axis=1)
    report["blank_rows_dropped"] = int(blank.sum())
    df = df[~blank].copy()

    df["name"] = df["name"].str.title()
    df["company"] = (df["company"].str.title()
                     .str.replace(r"\bLlc\b", "LLC", regex=True))
    df["city"] = df["city"].str.title()
    df["state"] = df["state"].str.upper()
    df["email"] = df["email"].str.lower()
    df["phone"] = df["phone"].map(normalize_phone)

    # Flag problems per row instead of dropping data silently.
    def issues(row: pd.Series) -> str:
        found: list[str] = []
        if not row["name"]:
            found.append("missing name")
        if not row["email"]:
            found.append("missing email")
        elif not EMAIL_RE.match(row["email"]):
            found.append("invalid email")
        if not row["phone"]:
            found.append("missing/invalid phone")
        if not row["company"]:
            found.append("missing company")
        return "; ".join(found)

    df["data_issues"] = df.apply(issues, axis=1) if len(df) else ""
    report["rows_flagged"] = int((df["data_issues"] != "").sum())

    # Deduplicate: same email wins; otherwise same name + phone.
    # Rows with a missing email are never treated as duplicates of each other.
    before = len(df)
    with_email = df[df["email"] != ""].drop_duplicates(subset=["email"], keep="first")
    df = pd.concat([with_email, df[df["email"] == ""]], ignore_index=True)
    report["duplicates_by_email"] = before - len(df)

    before = len(df)
    named = df[df["phone"] != ""]
    unnamed = df[df["phone"] == ""]
    named = named.drop_duplicates(subset=["name", "phone"], keep="first")
    df = pd.concat([named, unnamed], ignore_index=True)
    report["duplicates_by_name_phone"] = before - len(df)

    df = df.sort_values(["company", "name"], na_position="last").reset_index(drop=True)
    report["rows_out"] = len(df)
    return df, report


def write_workbook(df: pd.DataFrame, report: dict[str, int],
                   out_path: Path) -> None:
    """Write the cleaned list and cleaning report as a formatted .xlsx."""
    columns = ["name", "email", "phone", "company", "city", "state", "data_issues"]
    headers = ["Name", "Email", "Phone", "Company", "City", "State", "Data Issues"]

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df[columns].to_excel(writer, sheet_name="Cleaned Customers",
                             index=False, header=headers)
        report_df = pd.DataFrame(
            [
                ("Rows in raw file", report["rows_in"]),
                ("Blank rows dropped", report["blank_rows_dropped"]),
                ("Duplicates removed (same email)", report["duplicates_by_email"]),
                ("Duplicates removed (same name + phone)",
                 report["duplicates_by_name_phone"]),
                ("Rows flagged with data issues", report["rows_flagged"]),
                ("Rows in cleaned output", report["rows_out"]),
            ],
            columns=["Metric", "Count"],
        )
        report_df.to_excel(writer, sheet_name="Cleaning Report", index=False)

        wb = writer.book
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT
                cell.alignment = Alignment(horizontal="center")
            for col_idx, col_cells in enumerate(ws.columns, start=1):
                width = max(len(str(c.value or "")) for c in col_cells) + 2
                ws.column_dimensions[get_column_letter(col_idx)].width = min(width, 45)

        # Highlight flagged rows so a human can review them quickly.
        ws = wb["Cleaned Customers"]
        issues_col = len(columns)
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=issues_col).value:
                for col in range(1, issues_col + 1):
                    ws.cell(row=row, column=col).fill = FLAG_FILL


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments (both paths optional)."""
    parser = argparse.ArgumentParser(
        description="Clean a messy customer CSV into a formatted Excel workbook.")
    parser.add_argument("input", nargs="?", type=Path,
                        help="input CSV (default: sample_data/customers_raw.csv)")
    parser.add_argument("output", nargs="?", type=Path,
                        help="output .xlsx (default: output/customers_cleaned.xlsx)")
    parser.add_argument("--version", action="version",
                        version=f"%(prog)s {__version__}")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    logging.basicConfig(level=logging.WARNING,
                        format="%(levelname)s: %(message)s")
    args = parse_args(argv)
    in_path = args.input if args.input is not None else default_input()
    out_path = args.output if args.output is not None else \
        BASE_DIR / "output" / "customers_cleaned.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    raw = pd.read_csv(in_path, dtype=str, keep_default_na=False)
    raw = raw.replace("", pd.NA)
    cleaned, report = clean(raw)
    write_workbook(cleaned, report, out_path)

    print(f"Input : {in_path} ({report['rows_in']} rows)")
    print(f"Output: {out_path} ({report['rows_out']} rows)")
    print(f"Duplicates removed: "
          f"{report['duplicates_by_email'] + report['duplicates_by_name_phone']}")
    print(f"Blank rows dropped: {report['blank_rows_dropped']}")
    print(f"Rows flagged for review: {report['rows_flagged']}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:  # keep the error visible on double-click
        print(f"\nError: {exc}")
        pause_if_double_clicked()
        raise SystemExit(1)
    pause_if_double_clicked()
