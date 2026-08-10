# Practice-Exl

A polished sales reporting project that reads transaction data from `sales.csv`, computes business metrics, and exports a professional Excel workbook named `sales_report.xlsx`.

## What this project includes

- `sales_analysis.py` — reads the sales CSV, validates data, computes totals, average order value, best-selling product, and monthly revenue.
- `sales.csv` — sample sales transactions for testing.
- `.gitignore` — ignores generated files and Python artifacts.
- `requirements.txt` — project dependencies.

## Setup

Install dependencies:

```bash
pip install -r requirements.txt
```

## Usage

Generate the report with:

```bash
python sales_analysis.py
```

By default, the script reads `sales.csv` and writes `sales_report.xlsx`.

### Custom file paths

```bash
python sales_analysis.py --input sales.csv --output sales_report.xlsx
```

## What the script produces

- Total sales
- Average order value
- Best-selling product and quantity sold
- Monthly revenue grouped by month
- Styled Excel output with summary, monthly sales, and raw transaction sheets

## Error handling

The script validates:

- required CSV columns
- numeric values for `quantity` and `unit_price`
- valid dates in the `date` column

If validation fails, the script prints a clear error message.
