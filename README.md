# Excel Cleanup

Turn a messy sales export into a polished, multi-sheet report — the kind
of one-off Excel job that constantly comes in on Upwork and Fiverr.

![Excel Cleanup report](screenshots/report.png)

> **Portfolio demo** — runs out of the box. On first launch it generates
> a deliberately messy `sales_raw.xlsx` so you can see the script tidy
> it up without supplying your own data.

## What it does

1. Reads any Excel or CSV file (default: `sales_raw.xlsx`).
2. Cleans the data:
   - normalises column names
   - strips whitespace from text columns
   - fixes country casing (`usa` / `USA` / `Usa` → `USA`)
   - parses mixed date formats (`2026-01-08`, `08/01/2026`, `01/08/2026`)
   - coerces numeric columns, drops rows with critical missing values
   - removes duplicate `order_id`s
3. Computes monthly revenue, top products and top countries.
4. Writes `report.xlsx` with three sheets:
   - **Summary** — totals, cleaning stats, monthly revenue chart
   - **Top items** — best-selling products and countries
   - **Clean data** — the tidied rows ready for further use

## Quick start

```bash
pip install -r requirements.txt
python excel_cleanup.py
```

The script will print a cleaning summary and produce `report.xlsx`.

## Using your own file

```bash
python excel_cleanup.py path/to/your-file.xlsx
```

Expected columns (case-insensitive, spaces allowed):
`order_id`, `date`, `product`, `country`, `quantity`, `price`.

To adapt this to another schema (invoices, leads, signups…) just edit
the `EXPECTED_COLUMNS` list and the aggregations in `excel_cleanup.py`.

## Project layout

```text
excel-cleanup/
├── excel_cleanup.py     # main script
├── requirements.txt     # pandas + openpyxl
├── sales_raw.xlsx       # generated on first run
└── report.xlsx          # generated on every run
```
