"""Turn a folder of messy Excel/CSV exports into one formatted report.

What it does
------------
1. Reads every .xlsx / .csv file in the input folder.
2. Normalises column names and text values (trim + title case).
3. Parses money stored as text ("€1,234.50") into numbers.
4. Removes duplicate orders and rows with unusable values, counting
   everything it fixes or drops.
5. Merges all months and builds a professionally formatted Excel
   workbook with openpyxl: styled headers, banded rows, currency
   formats, filters, frozen panes, summary tables and bar charts.

Usage:
    python make_sample_data.py     # create messy samples in input/
    python automate_report.py      # build output/sales_report.xlsx
"""

import argparse
import re
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="1F4E79", size=16)
BAND_FILL = PatternFill("solid", fgColor="DDEBF7")
EUR_FMT = '#,##0.00 €'


def parse_money(value) -> float:
    """Parse a money value stored as a number or as text.

    Handles both Anglo format ("€1,234.50") and European format
    ("1.234,50 €", "1 234,50"), accounting negatives ("(1,234.50)")
    and a trailing minus sign. A lone comma followed by exactly three
    digits ("1,234") is read as a thousands separator, matching how
    these exports have always been interpreted; a lone comma with any
    other number of digits after it ("1234,50", "12,5") is a decimal
    comma. Unparseable values return NaN so the caller can drop them.
    """
    if isinstance(value, bool) or pd.isna(value):
        return float("nan")
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip().replace("\u00a0", " ")
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1]
    # Drop currency symbols/codes and grouping spaces, keep digits,
    # separators and signs.
    text = re.sub(r"[^0-9.,\-+]", "", text.replace(" ", ""))
    if text.endswith("-"):
        negative = True
        text = text[:-1]
    if text.startswith(("-", "+")):
        negative = negative or text[0] == "-"
        text = text[1:]
    if not text or not any(ch.isdigit() for ch in text):
        return float("nan")

    if "," in text and "." in text:
        # Whichever separator comes last is the decimal separator.
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        head, _, tail = text.rpartition(",")
        if "," in head or len(tail) == 3:
            text = text.replace(",", "")  # thousands separators
        else:
            text = text.replace(",", ".")  # decimal comma
    elif text.count(".") > 1:
        text = text.replace(".", "")  # thousands separators, no decimals

    try:
        amount = float(text)
    except ValueError:
        return float("nan")
    return -amount if negative else amount


def load_and_clean(input_dir: Path) -> tuple[pd.DataFrame, dict]:
    stats = {"files": 0, "rows_read": 0, "duplicates_removed": 0,
             "rows_dropped": 0}
    frames = []
    for path in sorted(input_dir.iterdir()):
        if path.suffix.lower() == ".xlsx":
            frame = pd.read_excel(path)
        elif path.suffix.lower() == ".csv":
            frame = pd.read_csv(path)
        else:
            continue
        stats["files"] += 1
        stats["rows_read"] += len(frame)
        frame.columns = [c.strip().lower().replace(" ", "_")
                         for c in frame.columns]
        frames.append(frame)

    if not frames:
        raise SystemExit(f"No .xlsx/.csv files found in {input_dir}/")

    df = pd.concat(frames, ignore_index=True)

    for col in ("region", "product", "sales_rep"):
        df[col] = df[col].astype(str).str.strip().str.title()
        df.loc[df[col].isin(["Nan", "None", ""]), col] = pd.NA
    df["sales_rep"] = df["sales_rep"].fillna("Unassigned")
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    df["revenue"] = df["revenue"].map(parse_money)
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(df["unit_price"], errors="coerce")

    before = len(df)
    df = df.drop_duplicates(subset="order_id", keep="first")
    stats["duplicates_removed"] = before - len(df)

    before = len(df)
    df = df.dropna(subset=["date", "revenue", "quantity", "region",
                           "product"])
    df = df[df["revenue"] > 0]
    stats["rows_dropped"] = before - len(df)

    df = df.sort_values("date").reset_index(drop=True)
    df["month"] = df["date"].dt.strftime("%Y-%m")
    stats["rows_clean"] = len(df)
    return df, stats


def style_header(ws, row: int, cols: int) -> None:
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def write_table(ws, frame: pd.DataFrame, start_row: int,
                money_cols: set[str]) -> None:
    for j, col in enumerate(frame.columns, start=1):
        ws.cell(row=start_row, column=j, value=str(col).replace("_", " ").title())
    style_header(ws, start_row, len(frame.columns))
    for i, (_, record) in enumerate(frame.iterrows(), start=start_row + 1):
        for j, col in enumerate(frame.columns, start=1):
            value = record[col]
            if isinstance(value, pd.Timestamp):
                value = value.date()
            cell = ws.cell(row=i, column=j, value=value)
            if col in money_cols:
                cell.number_format = EUR_FMT
            if i % 2 == 0:
                cell.fill = BAND_FILL


def build_workbook(df: pd.DataFrame, stats: dict, out_path: Path) -> None:
    wb = Workbook()

    # --- Summary sheet -----------------------------------------------------
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Sales Report — automated"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = (f"{stats['files']} source files · {stats['rows_read']:,} rows read · "
                f"{stats['duplicates_removed']} duplicates removed · "
                f"{stats['rows_dropped']} invalid rows dropped · "
                f"{stats['rows_clean']:,} clean orders")
    ws["A3"] = f"Total revenue: {df['revenue'].sum():,.2f} €"
    ws["A3"].font = Font(name="Calibri", bold=True, size=12)

    monthly = (df.groupby("month")
                 .agg(orders=("order_id", "count"),
                      revenue=("revenue", "sum"))
                 .reset_index())
    by_region = (df.groupby("region")
                   .agg(orders=("order_id", "count"),
                        revenue=("revenue", "sum"))
                   .reset_index().sort_values("revenue", ascending=False))
    by_product = (df.groupby("product")
                    .agg(units=("quantity", "sum"),
                         revenue=("revenue", "sum"))
                    .reset_index().sort_values("revenue", ascending=False))

    write_table(ws, monthly, start_row=5, money_cols={"revenue"})
    chart = BarChart()
    chart.title = "Revenue by month"
    chart.y_axis.numFmt = '#,##0 €'
    data = Reference(ws, min_col=3, min_row=5, max_row=5 + len(monthly))
    cats = Reference(ws, min_col=1, min_row=6, max_row=5 + len(monthly))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, "E5")

    region_row = 8 + len(monthly)
    ws.cell(row=region_row - 1, column=1, value="By region").font = TITLE_FONT
    write_table(ws, by_region, start_row=region_row, money_cols={"revenue"})

    product_row = region_row + 3 + len(by_region)
    ws.cell(row=product_row - 1, column=1, value="By product").font = TITLE_FONT
    write_table(ws, by_product, start_row=product_row, money_cols={"revenue"})

    for col, width in zip("ABCDEFGH", [18, 14, 18, 4, 18, 18, 18, 18]):
        ws.column_dimensions[col].width = width

    # --- Clean data sheet --------------------------------------------------
    ws2 = wb.create_sheet("Clean data")
    export = df.drop(columns=["month"]).copy()
    write_table(ws2, export, start_row=1,
                money_cols={"unit_price", "revenue"})
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = (f"A1:{get_column_letter(len(export.columns))}"
                           f"{len(export) + 1}")
    widths = {"order_id": 14, "date": 12, "region": 12, "product": 18,
              "sales_rep": 16, "quantity": 10, "unit_price": 12,
              "revenue": 14}
    for j, col in enumerate(export.columns, start=1):
        ws2.column_dimensions[get_column_letter(j)].width = widths.get(col, 14)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default="input")
    parser.add_argument("--out", default="output/sales_report.xlsx")
    args = parser.parse_args()

    df, stats = load_and_clean(Path(args.input))
    build_workbook(df, stats, Path(args.out))
    print(f"Files processed : {stats['files']}")
    print(f"Rows read       : {stats['rows_read']:,}")
    print(f"Duplicates cut  : {stats['duplicates_removed']}")
    print(f"Invalid dropped : {stats['rows_dropped']}")
    print(f"Clean orders    : {stats['rows_clean']:,}")
    print(f"Total revenue   : {df['revenue'].sum():,.2f} EUR")
    print(f"Report written  : {args.out}")


if __name__ == "__main__":
    main()
