import pandas as pd
import pytest
from openpyxl import load_workbook

from report import build_workbook, clean, load_folder, standardize_columns, summarize


def raw_frame():
    return pd.DataFrame({
        "Order Date": ["2026-01-05", "2026-01-05", "bad", "2026-02-10", "2026-02-11"],
        "Zone": [" north", " north", "south", "SOUTH ", "east"],
        "Item": ["mouse", "mouse", "laptop", "Laptop", "keyboard"],
        "Qty": [2, 2, 1, 1, -3],
        "Rate": ["₹700", "₹700", "55,000", "55,000", "1500"],
    })


def test_standardize_columns_maps_aliases():
    df = standardize_columns(raw_frame())
    assert list(df.columns) == ["date", "region", "product", "quantity", "unit_price"]


def test_standardize_columns_missing():
    with pytest.raises(ValueError):
        standardize_columns(pd.DataFrame({"foo": [1]}))


def test_clean_removes_bad_and_duplicate_rows():
    df, dropped = clean(standardize_columns(raw_frame()))
    # duplicate, bad date, negative qty removed
    assert dropped == 3
    assert set(df["region"]) == {"North", "South"}
    assert df["revenue"].sum() == pytest.approx(1400 + 55000)


def test_summarize():
    df, _ = clean(standardize_columns(raw_frame()))
    s = summarize(df)
    assert s["By Product"].iloc[0]["product"] == "Laptop"
    assert list(s["By Month"]["month"]) == ["2026-01", "2026-02"]


def test_end_to_end(tmp_path):
    src = tmp_path / "in"
    src.mkdir()
    raw_frame().to_csv(src / "a.csv", index=False)
    pd.DataFrame({"x": [1]}).to_csv(src / "junk.csv", index=False)  # skipped
    df, dropped = clean(load_folder(src))
    out = build_workbook(df, dropped, tmp_path / "out.xlsx")
    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "By Region", "By Product", "By Month", "Clean Data"]
    assert len(wb["By Region"]._charts) == 1
    assert wb["Summary"]["B3"].value == pytest.approx(56400)
