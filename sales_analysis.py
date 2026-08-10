import argparse
from pathlib import Path
import sys

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def load_sales_data(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    try:
        df = pd.read_csv(path)
    except Exception as exc:
        raise ValueError(f"Unable to read CSV file: {path}") from exc

    required_columns = {"order_id", "date", "product", "quantity", "unit_price"}
    missing_columns = required_columns - set(df.columns)
    if missing_columns:
        raise ValueError(
            f"CSV file is missing required columns: {', '.join(sorted(missing_columns))}"
        )

    return df


def validate_sales_data(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        raise ValueError("Sales CSV contains no rows.")

    try:
        df["quantity"] = pd.to_numeric(df["quantity"], errors="raise")
        df["unit_price"] = pd.to_numeric(df["unit_price"], errors="raise")
        df["date"] = pd.to_datetime(df["date"], errors="raise")
    except Exception as exc:
        raise ValueError("Sales CSV contains invalid numeric or date values.") from exc

    return df


def build_sales_report(df: pd.DataFrame) -> dict:
    df = df.copy()
    df["sales"] = df["quantity"] * df["unit_price"]
    df["month"] = df["date"].dt.to_period("M").astype(str)

    total_sales = df["sales"].sum()
    order_totals = df.groupby("order_id")["sales"].sum()
    average_order_value = order_totals.mean()

    product_quantities = df.groupby("product")["quantity"].sum()
    best_selling_product = product_quantities.idxmax()
    best_selling_quantity = int(product_quantities.max())

    monthly_sales = df.groupby("month")["sales"].sum().reset_index()

    return {
        "summary": {
            "Total Sales": total_sales,
            "Average Order Value": average_order_value,
            "Best-Selling Product": best_selling_product,
            "Best-Selling Product Quantity": best_selling_quantity,
        },
        "monthly_sales": monthly_sales,
        "transactions": df,
    }


def style_worksheet(sheet):
    header_fill = PatternFill("solid", fgColor="FFDDDDDD")
    border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row in sheet.iter_rows(min_row=2, values_only=False):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = sheet[1][0].coordinate

    for column_cells in sheet.columns:
        length = max(
            len(str(cell.value)) if cell.value is not None else 0
            for cell in column_cells
        )
        sheet.column_dimensions[column_cells[0].column_letter].width = min(max(length + 2, 12), 30)


def write_sales_report(output_path: Path, report: dict):
    summary_data = report["summary"]
    monthly_sales = report["monthly_sales"]
    transactions = report["transactions"]

    summary_df = pd.DataFrame(
        [
            ["Total Sales", summary_data["Total Sales"]],
            ["Average Order Value", summary_data["Average Order Value"]],
            ["Best-Selling Product", summary_data["Best-Selling Product"]],
            ["Best-Selling Product Quantity", summary_data["Best-Selling Product Quantity"]],
        ],
        columns=["Metric", "Value"],
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        monthly_sales.to_excel(writer, sheet_name="Monthly Sales", index=False)
        transactions.to_excel(writer, sheet_name="Transactions", index=False)

        summary_sheet = writer.sheets["Summary"]
        monthly_sheet = writer.sheets["Monthly Sales"]
        transactions_sheet = writer.sheets["Transactions"]

        style_worksheet(summary_sheet)
        style_worksheet(monthly_sheet)
        style_worksheet(transactions_sheet)

        currency_format = "€#,##0.00"
        for row in summary_sheet.iter_rows(min_row=2, max_row=3, min_col=2, max_col=2):
            for cell in row:
                cell.number_format = currency_format

        for row in monthly_sheet.iter_rows(min_row=2, min_col=2, max_col=2):
            for cell in row:
                cell.number_format = currency_format

        for row in transactions_sheet.iter_rows(min_row=2, min_col=5, max_col=5):
            for cell in row:
                cell.number_format = currency_format


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate a professional sales report from a sales CSV file."
    )
    parser.add_argument(
        "-i",
        "--input",
        default="sales.csv",
        help="Input sales CSV file path (default: sales.csv)",
    )
    parser.add_argument(
        "-o",
        "--output",
        default="sales_report.xlsx",
        help="Output Excel report file path (default: sales_report.xlsx)",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    input_path = Path(args.input)
    output_path = Path(args.output)

    try:
        df = load_sales_data(input_path)
        df = validate_sales_data(df)
        report = build_sales_report(df)
        write_sales_report(output_path, report)
        print(f"Sales report generated: {output_path}")
        return 0
    except FileNotFoundError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
    except ValueError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
    except Exception as exc:
        print(f"Unexpected error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
