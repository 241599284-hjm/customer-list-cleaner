"""Tests for clean_customers. No network; all files go to tmp_path."""

import pandas as pd
import pytest
from openpyxl import load_workbook

import clean_customers as cc


def make_df(rows):
    return pd.DataFrame(rows, columns=cc.REQUIRED_COLUMNS)


@pytest.mark.parametrize("raw,expected", [
    ("(415) 898-5088", "+1-415-898-5088"),
    ("+1 415.898.5088", "+1-415-898-5088"),
    ("4158985088", "+1-415-898-5088"),
    ("1-415-898-5088", "+1-415-898-5088"),
    ("+1 (415) 898-5088 ext. 214", "+1-415-898-5088"),
    ("415-898-5088 extension 9", "+1-415-898-5088"),
])
def test_normalize_phone_formats(raw, expected):
    assert cc.normalize_phone(raw) == expected


@pytest.mark.parametrize("raw", ["", None, "call me", "555-0142", "N/A"])
def test_normalize_phone_unusable(raw):
    assert cc.normalize_phone(raw) == ""


def test_clean_normalizes_casing_whitespace_and_placeholders():
    df = make_df([
        ["  mary   ann  O'BRIEN ", "MARY.ANN@EXAMPLE.COM",
         "+1 (743) 200-6310 ext. 214", "Brightpath Tutoring LLC",
         " portland ", "or"],
        ["Henry Park", "N/A", "(206) 555-0147", "N/A", "Seattle", "WA"],
    ])
    cleaned, report = cc.clean(df)
    mary = cleaned[cleaned["name"] == "Mary Ann O'Brien"].iloc[0]
    assert mary["email"] == "mary.ann@example.com"
    assert mary["phone"] == "+1-743-200-6310"
    assert mary["company"] == "Brightpath Tutoring LLC"
    assert mary["city"] == "Portland"
    assert mary["state"] == "OR"
    assert mary["data_issues"] == ""
    henry = cleaned[cleaned["name"] == "Henry Park"].iloc[0]
    assert henry["email"] == "" and henry["company"] == ""
    assert henry["data_issues"] == "missing email; missing company"
    assert report["rows_in"] == 2 and report["rows_out"] == 2
    assert report["rows_flagged"] == 1


def test_clean_deduplicates_by_email_then_name_phone():
    df = make_df([
        ["Ann Lee", "ann@example.com", "415-555-0101", "Acme", "Austin", "TX"],
        ["Ann Lee", "ANN@example.com", "415-555-9999", "Acme", "Austin", "TX"],
        ["Bob Ray", "bob@example.com", "(415) 555-0102", "Acme", "Austin", "TX"],
        ["Bob Ray", "robert@example.com", "4155550102", "Acme", "Austin", "TX"],
        # Missing-email rows must not be treated as duplicates of each other.
        ["Cat Kim", "", "415-555-0103", "Acme", "Austin", "TX"],
        ["Dan Fox", "", "415-555-0104", "Acme", "Austin", "TX"],
    ])
    cleaned, report = cc.clean(df)
    assert report["duplicates_by_email"] == 1
    assert report["duplicates_by_name_phone"] == 1
    assert report["rows_out"] == 4
    assert set(cleaned["name"]) == {"Ann Lee", "Bob Ray", "Cat Kim", "Dan Fox"}


def test_clean_drops_blank_rows_and_flags_bad_data():
    df = make_df([
        ["", "", "", "", "", ""],
        ["Tom Baker", "tom.baker(at)example.com", "call me",
         "Summit", "Denver", "CO"],
    ])
    cleaned, report = cc.clean(df)
    assert report["blank_rows_dropped"] == 1
    assert report["rows_out"] == 1
    assert cleaned.iloc[0]["data_issues"] == \
        "invalid email; missing/invalid phone"


def test_clean_accepts_header_aliases():
    df = pd.DataFrame(
        [["Ann Lee", "ann@example.com", "415-555-0101", "Acme", "Austin", "TX"]],
        columns=["Full Name", "Email Address", "Phone Number",
                 "Company Name", "City", "State"])
    cleaned, _ = cc.clean(df)
    assert cleaned.iloc[0]["name"] == "Ann Lee"


def test_clean_missing_column_raises_clear_error():
    df = pd.DataFrame([["Ann Lee"]], columns=["name"])
    with pytest.raises(ValueError, match="missing required column"):
        cc.clean(df)


def test_clean_empty_input():
    cleaned, report = cc.clean(make_df([]))
    assert cleaned.empty
    assert report["rows_in"] == 0 and report["rows_out"] == 0


def test_write_workbook_and_main_end_to_end(tmp_path):
    src = tmp_path / "in.csv"
    src.write_text(
        "name,email,phone,company,city,state\n"
        "ANN LEE,ANN@EXAMPLE.COM,(415) 555-0101,Acme,Austin,tx\n"
        "Ann Lee,ann@example.com,415-555-0101,Acme,Austin,TX\n")
    out = tmp_path / "out.xlsx"
    cc.main([str(src), str(out)])
    wb = load_workbook(out)
    assert wb.sheetnames == ["Cleaned Customers", "Cleaning Report"]
    ws = wb["Cleaned Customers"]
    assert ws.max_row == 2  # header + 1 deduplicated row
    assert ws.cell(row=2, column=1).value == "Ann Lee"
    assert ws.cell(row=2, column=3).value == "+1-415-555-0101"
