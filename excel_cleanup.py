"""
Excel Cleanup — turn a messy sales export into a polished report.

A small CLI tool that:
  1. Reads a raw Excel/CSV file (sales_raw.xlsx by default).
  2. Cleans it up: strips whitespace, normalises dates, fixes the
     country column casing, drops duplicates and obviously bad rows.
  3. Computes monthly revenue, top products and top countries.
  4. Writes report.xlsx with:
        - "Clean data" sheet (the tidied rows)
        - "Summary"    sheet (totals, with a revenue chart by month)
        - "Top items"  sheet (best-selling products and countries)

This is the kind of work that constantly comes in on Upwork and Fiverr:
"I have this spreadsheet, please clean it up and send me a summary".

Usage:
    python excel_cleanup.py                     # uses sales_raw.xlsx
    python excel_cleanup.py path/to/file.xlsx   # any input file (.xlsx or .csv)
"""

from __future__ import annotations

import re
import sys
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).parent
DEFAULT_INPUT = ROOT / "sales_raw.xlsx"
REPORT_FILE = ROOT / "report.xlsx"


@dataclass
class CleanResult:
    df: pd.DataFrame
    dropped_rows: int
    duplicate_rows: int
    fixed_dates: int


# ---------------------------------------------------------------------------
# Loading
# ---------------------------------------------------------------------------

def load_input(path: Path) -> pd.DataFrame:
    if not path.exists():
        sys.exit(f"Input not found: {path}")
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path)
    return pd.read_excel(path)


# ---------------------------------------------------------------------------
# Cleaning
# ---------------------------------------------------------------------------

EXPECTED_COLUMNS = ["order_id", "date", "product", "country", "quantity", "price"]


def normalise_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Lower-case, trim and snake_case the column names."""
    rename = {}
    for col in df.columns:
        key = re.sub(r"\s+", "_", str(col).strip().lower())
        rename[col] = key
    return df.rename(columns=rename)


def parse_dates(series: pd.Series) -> tuple[pd.Series, int]:
    """Coerce mixed date formats into real datetimes. Returns (parsed, count_fixed)."""
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        parsed = pd.to_datetime(series, errors="coerce", dayfirst=False)
        # second pass with day-first for the rows we couldn't parse
        mask = parsed.isna() & series.notna()
        if mask.any():
            retry = pd.to_datetime(series[mask], errors="coerce", dayfirst=True)
            parsed.loc[mask] = retry
    fixed = int((parsed.notna() & (parsed.astype(str) != series.astype(str))).sum())
    return parsed, fixed


def clean(df: pd.DataFrame) -> CleanResult:
    df = normalise_columns(df)
    missing = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    if missing:
        sys.exit(
            f"Input is missing required columns: {missing}\n"
            f"Expected: {EXPECTED_COLUMNS}\nGot:      {list(df.columns)}"
        )
    df = df[EXPECTED_COLUMNS].copy()

    # Strip whitespace from string columns
    for col in ("product", "country"):
        df[col] = df[col].astype(str).str.strip()

    # Title-case the country column ("usa", "USA", "Usa" -> "Usa")
    df["country"] = df["country"].str.title().replace({"Usa": "USA", "Uk": "UK"})

    # Trim & title-case product names too
    df["product"] = df["product"].str.replace(r"\s+", " ", regex=True)

    # Coerce numerics
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["price"] = pd.to_numeric(df["price"], errors="coerce")

    # Parse dates
    df["date"], fixed = parse_dates(df["date"])

    before = len(df)
    # Drop rows with critical missing data
    df = df.dropna(subset=["order_id", "date", "product", "quantity", "price"])
    df = df[(df["quantity"] > 0) & (df["price"] > 0)]

    # Drop duplicate order IDs (keep first)
    dup_mask = df.duplicated(subset=["order_id"], keep="first")
    duplicate_rows = int(dup_mask.sum())
    df = df[~dup_mask]

    dropped_rows = before - len(df) - duplicate_rows

    # Final derived column
    df["revenue"] = (df["quantity"] * df["price"]).round(2)
    df = df.sort_values("date").reset_index(drop=True)
    return CleanResult(df=df, dropped_rows=max(dropped_rows, 0),
                       duplicate_rows=duplicate_rows, fixed_dates=fixed)


# ---------------------------------------------------------------------------
# Aggregations
# ---------------------------------------------------------------------------

def monthly_revenue(df: pd.DataFrame) -> pd.DataFrame:
    monthly = (
        df.assign(month=df["date"].dt.to_period("M").astype(str))
        .groupby("month", as_index=False)["revenue"].sum()
        .rename(columns={"revenue": "monthly_revenue"})
    )
    monthly["monthly_revenue"] = monthly["monthly_revenue"].round(2)
    return monthly


def top_n(df: pd.DataFrame, column: str, n: int = 5) -> pd.DataFrame:
    top = (
        df.groupby(column, as_index=False)["revenue"].sum()
        .sort_values("revenue", ascending=False).head(n)
    )
    top["revenue"] = top["revenue"].round(2)
    return top


# ---------------------------------------------------------------------------
# Report writing
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="1F2937")
HEADER_FONT = Font(bold=True, color="FFFFFF")
NOTE_FONT = Font(italic=True, color="6B7280")


def style_header(row) -> None:
    for cell in row:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="left", vertical="center")


def autosize(ws, columns: int, base: int = 14) -> None:
    for c in range(1, columns + 1):
        ws.column_dimensions[get_column_letter(c)].width = base


def write_report(clean_df: pd.DataFrame, result: CleanResult) -> None:
    wb = Workbook()

    # ----- Summary sheet -----
    summary = wb.active
    summary.title = "Summary"

    summary["A1"] = "Sales Report"
    summary["A1"].font = Font(bold=True, size=18)
    summary["A2"] = f"Generated from {len(clean_df)} clean rows"
    summary["A2"].font = NOTE_FONT

    total_revenue = float(clean_df["revenue"].sum())
    total_orders = len(clean_df)
    unique_products = clean_df["product"].nunique()
    unique_countries = clean_df["country"].nunique()
    avg_order = total_revenue / total_orders if total_orders else 0

    metrics = [
        ("Total revenue", f"${total_revenue:,.2f}"),
        ("Total orders", total_orders),
        ("Average order value", f"${avg_order:,.2f}"),
        ("Unique products", unique_products),
        ("Unique countries", unique_countries),
        ("Rows dropped (bad data)", result.dropped_rows),
        ("Duplicate orders removed", result.duplicate_rows),
        ("Dates reformatted", result.fixed_dates),
    ]
    for i, (label, value) in enumerate(metrics, start=4):
        summary.cell(row=i, column=1, value=label).font = Font(bold=True)
        summary.cell(row=i, column=2, value=value)

    # Monthly revenue table + chart
    monthly = monthly_revenue(clean_df)
    start_row = 4 + len(metrics) + 2
    summary.cell(row=start_row, column=1, value="Month").font = Font(bold=True)
    summary.cell(row=start_row, column=2, value="Revenue").font = Font(bold=True)
    for offset, (_, row) in enumerate(monthly.iterrows(), start=1):
        summary.cell(row=start_row + offset, column=1, value=row["month"])
        summary.cell(row=start_row + offset, column=2, value=row["monthly_revenue"])

    chart = BarChart()
    chart.type = "col"
    chart.title = "Revenue by month"
    chart.y_axis.title = "Revenue ($)"
    chart.x_axis.title = "Month"
    data = Reference(summary, min_col=2, min_row=start_row, max_row=start_row + len(monthly))
    cats = Reference(summary, min_col=1, min_row=start_row + 1, max_row=start_row + len(monthly))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 9
    chart.width = 18
    summary.add_chart(chart, f"D{start_row}")

    autosize(summary, 2, base=24)

    # ----- Top items sheet -----
    top_sheet = wb.create_sheet("Top items")
    top_sheet["A1"] = "Top 5 products"
    top_sheet["A1"].font = Font(bold=True, size=14)
    top_sheet.append(["Product", "Revenue"])
    style_header(top_sheet[2])
    for _, row in top_n(clean_df, "product").iterrows():
        top_sheet.append([row["product"], row["revenue"]])

    base_row = top_sheet.max_row + 3
    top_sheet.cell(row=base_row, column=1, value="Top 5 countries").font = Font(bold=True, size=14)
    top_sheet.cell(row=base_row + 1, column=1, value="Country").font = HEADER_FONT
    top_sheet.cell(row=base_row + 1, column=2, value="Revenue").font = HEADER_FONT
    top_sheet.cell(row=base_row + 1, column=1).fill = HEADER_FILL
    top_sheet.cell(row=base_row + 1, column=2).fill = HEADER_FILL
    for offset, (_, row) in enumerate(top_n(clean_df, "country").iterrows(), start=2):
        top_sheet.cell(row=base_row + offset, column=1, value=row["country"])
        top_sheet.cell(row=base_row + offset, column=2, value=row["revenue"])
    autosize(top_sheet, 2, base=22)

    # ----- Clean data sheet -----
    data_sheet = wb.create_sheet("Clean data")
    data_sheet.append(list(clean_df.columns))
    style_header(data_sheet[1])
    for _, row in clean_df.iterrows():
        data_sheet.append([
            row["order_id"],
            row["date"].strftime("%Y-%m-%d") if pd.notna(row["date"]) else "",
            row["product"], row["country"],
            int(row["quantity"]), float(row["price"]), float(row["revenue"]),
        ])
    data_sheet.freeze_panes = "A2"
    autosize(data_sheet, len(clean_df.columns), base=16)

    wb.save(REPORT_FILE)


# ---------------------------------------------------------------------------
# Sample data generator (so the demo runs out of the box)
# ---------------------------------------------------------------------------

def generate_sample_input(path: Path) -> None:
    """Create a deliberately messy sales_raw.xlsx for the demo."""
    import random
    from datetime import date, timedelta

    random.seed(42)
    products = ["Wireless Mouse", "Mechanical Keyboard", "USB-C Hub",
                "Laptop Stand", "Webcam HD", "Desk Lamp", "Monitor Arm"]
    countries_messy = ["usa", "USA", "Usa", "germany", "Germany", "GERMANY",
                       "UK", "uk", "france", "France", "spain", "Spain"]

    rows = []
    start = date(2026, 1, 1)
    for i in range(1, 121):
        d = start + timedelta(days=random.randint(0, 130))
        rows.append({
            "Order ID": 1000 + i,
            "Date": d.strftime(random.choice(["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"])),
            "Product": random.choice(products) + ("  " if i % 7 == 0 else ""),
            "Country": random.choice(countries_messy),
            "Quantity": random.choice([1, 1, 2, 2, 3, 5]),
            "Price": round(random.uniform(15, 250), 2),
        })

    # Sprinkle in some bad rows so the cleaner has something to fix
    rows.append({"Order ID": 1005, "Date": "2026-01-08", "Product": "Wireless Mouse",
                 "Country": "USA", "Quantity": 2, "Price": 29.99})  # duplicate order_id
    rows.append({"Order ID": 9999, "Date": "not-a-date", "Product": "Laptop Stand",
                 "Country": "USA", "Quantity": 1, "Price": 49.99})  # bad date
    rows.append({"Order ID": 9998, "Date": "2026-02-15", "Product": "Desk Lamp",
                 "Country": "UK", "Quantity": 0, "Price": 25})       # zero qty
    rows.append({"Order ID": 9997, "Date": "2026-03-22", "Product": "",
                 "Country": "France", "Quantity": 1, "Price": 80})   # missing product

    pd.DataFrame(rows).to_excel(path, index=False)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    input_path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_INPUT
    if not input_path.exists():
        print(f"No input found at {input_path} — generating a sample for the demo...")
        generate_sample_input(input_path)
        print(f"Created {input_path.name} with deliberately messy rows.")

    print(f"Reading {input_path.name}...")
    raw = load_input(input_path)
    print(f"  {len(raw)} raw rows, columns: {list(raw.columns)}")

    result = clean(raw)
    print()
    print("Cleaning summary:")
    print(f"  - dropped rows (bad data):  {result.dropped_rows}")
    print(f"  - duplicate orders removed: {result.duplicate_rows}")
    print(f"  - dates reformatted:        {result.fixed_dates}")
    print(f"  - clean rows out:           {len(result.df)}")

    write_report(result.df, result)
    print()
    print(f"Report written: {REPORT_FILE.name}")


if __name__ == "__main__":
    main()
