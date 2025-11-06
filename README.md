# Excel Price Corrector

A lightweight Python CLI that processes an Excel workbook, applies a configurable discount to the **Price** column, writes the **Corrected Price**, and inserts a **bar chart** of the corrected values.

## Features
- Command-line interface (no manual clicks)
- Validates sheet and handles non-numeric entries
- Safe by default (writes to a new file unless `--overwrite`)
- Generates a bar chart of corrected prices
- Small, dependency-light (openpyxl only)

## Quickstart

```bash
pip install -r requirements.txt
python src/excel_price_corrector.py --file data/transactions.xlsx --sheet Sheet1 --discount 10 --out data/transactions_out.xlsx

Input Format

Worksheet name: default Sheet1

Columns:

A: Transaction#

B: Item

C: Price (numeric)

D: Corrected Price (output)

Example

Input data/transactions.xlsx:

A              B        C
Transaction#   Item     Price
1              Pen      100
2              Pencil   50
3              Notebook 200


Run:

python src/excel_price_corrector.py --file data/transactions.xlsx --discount 10 --out data/transactions_out.xlsx


Output:

Column D filled with 10% discounted prices

Bar chart inserted at E2

Arguments

--file (required): Path to .xlsx

--sheet: Worksheet name (default: Sheet1)

--discount: Percent (e.g., 10 for 10%)

--out: Output path (ignored if --overwrite)

--overwrite: Save back to the input file

--log: DEBUG|INFO|WARNING|ERROR (default: INFO)

Tech

Python 3.10+

openpyxl 3.1+