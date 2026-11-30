"""Excel report automation: merge messy sales exports into one formatted Excel report.

Reads every .csv / .xlsx file in a folder, cleans and standardizes the data,
and writes a client-ready workbook with summary sheets and native Excel charts.

Usage:
    python report.py --input sample_data --output sales_report.xlsx
"""
from __future__ import annotations

import argparse
import logging
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

log = logging.getLogger("report")

# Map the many column names seen in real exports onto one standard schema.
COLUMN_ALIASES = {
    "date": ["date", "order date", "order_date", "invoice date", "txn date"],
    "region": ["region", "area", "zone", "territory"],
    "product": ["product", "item", "product name", "sku name"],
    "quantity": ["quantity", "qty", "units", "units sold"],
    "unit_price": ["unit price", "unit_price", "price", "rate"],
}
REQUIRED = list(COLUMN_ALIASES)

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'


# ---------------------------------------------------------------- loading & cleaning

def standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
    lookup = {alias: std for std, aliases in COLUMN_ALIASES.items() for alias in aliases}
    renamed = {c: lookup.get(str(c).strip().lower(), str(c).strip().lower()) for c in df.columns}
    df = df.rename(columns=renamed)
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"Missing columns: {missing}")
    return df[REQUIRED]


def read_file(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path)
    df = standardize_columns(df)
    df["source_file"] = path.name
    return df


def clean(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Return cleaned data and the number of rows dropped."""
    before = len(df)
    df = df.copy()
    df["date"] = pd.to_datetime(df["date"], errors="coerce", dayfirst=False, format="mixed")
    for col in ("region", "product"):
        df[col] = df[col].astype(str).str.strip().str.title()
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(
        df["unit_price"].astype(str).str.replace(r"[^\d.\-]", "", regex=True), errors="coerce"
    )
    df = df.dropna(subset=["date", "quantity", "unit_price"])
    df = df[(df["quantity"] > 0) & (df["unit_price"] >= 0)]
    df = df.drop_duplicates(subset=REQUIRED)
    df["revenue"] = (df["quantity"] * df["unit_price"]).round(2)
    df["month"] = df["date"].dt.to_period("M").astype(str)
    return df.sort_values("date").reset_index(drop=True), before - len(df)


def load_folder(folder: Path) -> pd.DataFrame:
    files = sorted(p for p in folder.iterdir() if p.suffix.lower() in {".csv", ".xlsx", ".xls"})
    if not files:
        raise FileNotFoundError(f"No .csv/.xlsx files in {folder}")
    frames = []
    for f in files:
        try:
            frames.append(read_file(f))
            log.info("Loaded %s", f.name)
        except ValueError as exc:
            log.warning("Skipped %s: %s", f.name, exc)
    if not frames:
        raise ValueError("No usable files found")
    return pd.concat(frames, ignore_index=True)


# ---------------------------------------------------------------- summaries

def summarize(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    by_region = (df.groupby("region", as_index=False)
                   .agg(orders=("revenue", "size"), units=("quantity", "sum"), revenue=("revenue", "sum"))
                   .sort_values("revenue", ascending=False))
    by_product = (df.groupby("product", as_index=False)
                    .agg(units=("quantity", "sum"), revenue=("revenue", "sum"))
                    .sort_values("revenue", ascending=False))
    by_month = df.groupby("month", as_index=False).agg(revenue=("revenue", "sum"))
    return {"By Region": by_region, "By Product": by_product, "By Month": by_month}


# ---------------------------------------------------------------- Excel output

def write_table(ws, df: pd.DataFrame, start_row: int = 1) -> None:
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=start_row):
        for c_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.border = BORDER
            if r_idx == start_row:
                cell.fill, cell.font = HEADER_FILL, HEADER_FONT
                cell.alignment = Alignment(horizontal="center")
    for c_idx, col in enumerate(df.columns, start=1):
        letter = get_column_letter(c_idx)
        if col in ("revenue", "unit_price"):
            for cell in ws[letter][start_row:]:
                cell.number_format = MONEY
        if col == "date":
            for cell in ws[letter][start_row:]:
                cell.number_format = "yyyy-mm-dd"
        width = max(len(str(col)), *(len(str(v)) for v in df[col].head(500))) if len(df) else len(str(col))
        ws.column_dimensions[letter].width = min(width + 3, 45)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    ws.auto_filter.ref = ws.dimensions
    set_print_layout(ws)


def set_print_layout(ws) -> None:
    """Landscape, fit to one page wide, so the sheet prints/exports to PDF cleanly."""
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def add_bar_chart(ws, title: str, n_rows: int, value_col: int, anchor: str) -> None:
    chart = BarChart()
    chart.title, chart.style, chart.height, chart.width = title, 10, 8, 16
    chart.add_data(Reference(ws, min_col=value_col, min_row=1, max_row=n_rows + 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n_rows + 1))
    chart.legend = None
    ws.add_chart(chart, anchor)


def build_workbook(df: pd.DataFrame, dropped: int, output: Path) -> Path:
    summaries = summarize(df)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Sales Report"
    ws["A1"].font = Font(size=18, bold=True, color="1F4E78")
    kpis = [
        ("Total revenue", df["revenue"].sum(), MONEY),
        ("Orders", len(df), "#,##0"),
        ("Units sold", df["quantity"].sum(), "#,##0"),
        ("Average order value", df["revenue"].mean() if len(df) else 0, MONEY),
        ("Period", f"{df['date'].min():%d %b %Y} – {df['date'].max():%d %b %Y}" if len(df) else "-", None),
        ("Source files", df["source_file"].nunique(), "#,##0"),
        ("Bad rows removed", dropped, "#,##0"),
    ]
    for i, (label, value, fmt) in enumerate(kpis, start=3):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=value)
        if fmt:
            c.number_format = fmt
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 28
    set_print_layout(ws)

    for name, table in summaries.items():
        sheet = wb.create_sheet(name)
        write_table(sheet, table)
        rev_col = list(table.columns).index("revenue") + 1
        if name == "By Month":
            chart = LineChart()
            chart.title, chart.height, chart.width = "Revenue by month", 8, 16
            chart.add_data(Reference(sheet, min_col=rev_col, min_row=1, max_row=len(table) + 1), titles_from_data=True)
            chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=len(table) + 1))
            chart.series[0].smooth = False
            chart.legend = None
            sheet.add_chart(chart, "E2")
        else:
            add_bar_chart(sheet, f"Revenue {name.lower()}", len(table), rev_col, "F2")

    data_ws = wb.create_sheet("Clean Data")
    out_df = df.drop(columns=["month"]).copy()
    out_df["date"] = out_df["date"].dt.date
    write_table(data_ws, out_df)

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    return output


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--input", "-i", default="sample_data", type=Path, help="folder with .csv/.xlsx files")
    p.add_argument("--output", "-o", default="sales_report.xlsx", type=Path)
    args = p.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    raw = load_folder(args.input)
    df, dropped = clean(raw)
    out = build_workbook(df, dropped, args.output)
    log.info("Wrote %s (%d rows, %d removed)", out, len(df), dropped)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
