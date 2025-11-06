"""
excel_price_corrector.py

A small CLI tool to:
1) Load an Excel workbook (.xlsx).
2) Apply a discount to the Price column (column C).
3) Write corrected prices to column D.
4) Insert a bar chart for the corrected prices.
5) Save to an output file (or overwrite if requested).

Usage:
    python src/excel_price_corrector.py --file data/transactions.xlsx --sheet Sheet1 --discount 10 --out data/transactions_out.xlsx
"""

import argparse
import logging
from pathlib import Path

import openpyxl as xl
from openpyxl.chart import BarChart, Reference


def process_workbook(
    filename: str,
    sheet_name: str = "Sheet1",
    discount_percent: float = 10.0,
    overwrite: bool = False,
    out_path: str | None = None,
) -> Path:
    """
    Process an Excel file and apply a discount to the price column.

    Args:
        filename: Path to the input .xlsx file.
        sheet_name: Worksheet name to process.
        discount_percent: Discount percentage (e.g., 10.0 == 10%).
        overwrite: If True, saves back to the same file.
        out_path: If provided, save output here; otherwise auto-generate if not overwriting.

    Returns:
        Path to the saved workbook.
    """
    in_path = Path(filename)
    if not in_path.exists():
        raise FileNotFoundError(f"File not found: {in_path}")

    try:
        wb = xl.load_workbook(in_path)
    except Exception as e:
        raise RuntimeError(f"Failed to load workbook: {e}") from e

    if sheet_name not in wb.sheetnames:
        raise KeyError(f"Sheet '{sheet_name}' does not exist. Found: {wb.sheetnames}")

    sheet = wb[sheet_name]

    # Validate there are at least headers + one row
    if sheet.max_row < 2:
        logging.warning("Worksheet has no data rows (only headers). Nothing to do.")

    # Discount math
    discount = discount_percent / 100.0
    corrected_col_index = 4  # Column D

    # Add header in D1
    sheet.cell(row=1, column=corrected_col_index).value = "Corrected Price"

    # Process rows
    updated_rows = 0
    for row in range(2, sheet.max_row + 1):
        price_cell = sheet.cell(row=row, column=3)  # Column C
        value = price_cell.value

        # Only process numeric values
        if isinstance(value, (int, float)):
            corrected = round(value * (1 - discount), 2)
            sheet.cell(row=row, column=corrected_col_index).value = corrected
            updated_rows += 1
        else:
            # skip non-numeric entries silently; could also log as info
            continue

    logging.info("Rows updated with corrected price: %s", updated_rows)

    # Build a bar chart of corrected prices if there is data
    if updated_rows > 0:
        values = Reference(
            sheet,
            min_row=2,
            max_row=sheet.max_row,
            min_col=corrected_col_index,
            max_col=corrected_col_index,
        )
        chart = BarChart()
        chart.title = "Corrected Prices"
        chart.y_axis.title = "Price"
        chart.x_axis.title = "Row"

        chart.add_data(values, titles_from_data=False)
        # Place chart near the data (E2 works well)
        sheet.add_chart(chart, "E2")
    else:
        logging.warning("No numeric price rows found; chart not created.")

    # Decide output path
    if overwrite:
        out_file = in_path
    else:
        if out_path:
            out_file = Path(out_path)
        else:
            out_file = in_path.with_stem(in_path.stem + "_out")

    wb.save(out_file)
    logging.info("Workbook saved to: %s", out_file)
    return out_file


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Apply a percentage discount to an Excel sheet and chart the results."
    )
    parser.add_argument("--file", required=True, help="Path to .xlsx file")
    parser.add_argument("--sheet", default="Sheet1", help="Worksheet name (default: Sheet1)")
    parser.add_argument(
        "--discount",
        type=float,
        default=10.0,
        help="Discount percent, e.g., 10 for 10%% (default: 10.0)",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Overwrite the input file instead of writing a new one.",
    )
    parser.add_argument(
        "--out",
        default=None,
        help="Optional output path (.xlsx). Ignored if --overwrite is provided.",
    )
    parser.add_argument(
        "--log",
        default="INFO",
        choices=["DEBUG", "INFO", "WARNING", "ERROR"],
        help="Logging level (default: INFO)",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    logging.basicConfig(level=args.log, format="%(levelname)s: %(message)s")
    process_workbook(
        filename=args.file,
        sheet_name=args.sheet,
        discount_percent=args.discount,
        overwrite=args.overwrite,
        out_path=args.out,
    )


if __name__ == "__main__":
    main()
