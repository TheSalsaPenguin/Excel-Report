"""Merge messy sales exports into one clean, formatted Excel report.

Usage:  python merge_report.py [input_folder] [output.xlsx]
"""
import sys
from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# Map every header spelling we have seen to one standard name.
COLUMN_ALIASES = {
    "date": "date", "order date": "date", "dato": "date",
    "product": "product", "item": "product", "product name": "product", "vare": "product",
    "qty": "quantity", "quantity": "quantity", "amount": "quantity", "antal": "quantity",
    "unit price": "unit_price", "price": "unit_price", "price (dkk)": "unit_price", "pris": "unit_price",
}
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y/%m/%d"]


def parse_date(value):
    for fmt in DATE_FORMATS:
        parsed = pd.to_datetime(value, format=fmt, errors="coerce")
        if pd.notna(parsed):
            return parsed
    return pd.NaT


def load_file(path):
    with open(path, encoding="utf-8") as f:
        sep = ";" if ";" in f.readline() else ","
    df = pd.read_csv(path, sep=sep, dtype=str)
    df.columns = [COLUMN_ALIASES.get(c.strip().lower(), c.strip().lower()) for c in df.columns]
    df["source"] = path.stem
    return df


def clean(df):
    df = df.dropna(how="all", subset=["date", "product", "quantity", "unit_price"]).copy()
    df["date"] = df["date"].map(parse_date)
    df["product"] = df["product"].str.strip().str.capitalize()
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(df["unit_price"].str.replace(",", "."), errors="coerce")
    df = df.dropna(subset=["date", "quantity", "unit_price"])
    df = df.drop_duplicates()
    df["total"] = df["quantity"] * df["unit_price"]
    return df.sort_values("date")


def style_sheet(ws, money_cols=()):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    for col in ws.columns:
        width = max(len(str(c.value or "")) for c in col) + 2
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(width, 40)
    for col_idx in money_cols:
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
            row[0].number_format = "#,##0.00"
    ws.freeze_panes = "A2"


def main():
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "input"
    output = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(__file__).parent / "sales_report.xlsx"

    files = sorted(folder.glob("*.csv"))
    if not files:
        sys.exit(f"No CSV files found in {folder}")
    raw = pd.concat([load_file(f) for f in files], ignore_index=True)
    sales = clean(raw)

    by_product = (sales.groupby("product", as_index=False)
                  .agg(units=("quantity", "sum"), revenue=("total", "sum"))
                  .sort_values("revenue", ascending=False))
    by_source = sales.groupby("source", as_index=False).agg(revenue=("total", "sum"))
    by_week = (sales.assign(week=sales["date"].dt.strftime("%G-W%V"))
               .groupby("week", as_index=False).agg(revenue=("total", "sum")))

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        by_product.to_excel(writer, sheet_name="Summary", index=False)
        by_source.to_excel(writer, sheet_name="By source", index=False)
        by_week.to_excel(writer, sheet_name="By week", index=False)
        sales.assign(date=sales["date"].dt.date).to_excel(writer, sheet_name="All sales", index=False)

        style_sheet(writer.sheets["Summary"], money_cols=(3,))
        style_sheet(writer.sheets["By source"], money_cols=(2,))
        style_sheet(writer.sheets["By week"], money_cols=(2,))
        style_sheet(writer.sheets["All sales"], money_cols=(4, 6))

        ws = writer.sheets["Summary"]
        chart = BarChart()
        chart.title = "Revenue by product"
        chart.add_data(Reference(ws, min_col=3, min_row=1, max_row=len(by_product) + 1), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(by_product) + 1))
        chart.width, chart.height = 18, 9
        ws.add_chart(chart, "E2")

    print(f"Read {len(raw)} rows from {len(files)} files -> {len(sales)} clean rows "
          f"({len(raw) - len(sales)} blanks/duplicates removed)")
    print(f"Total revenue: {sales['total'].sum():,.2f}")
    print(f"Report saved to {output}")


if __name__ == "__main__":
    main()
