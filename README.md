# excel-clean

A small, reproducible Excel cleaning demo for **fictional 2026 sales in USD**.
The customers, order IDs, prices and transactions are invented. No customer
files, external services or real business results were used.

Open **clean_sales.xlsx** in Excel to start on the **Summary** sheet. The included
**messy_sales.xlsx** is the original export. For example, source row 30 contains
`03/04/2026`. Both 3 April and 4 March are possible. Filter **Issues** by
source row 30 to see why that order was excluded.

## Run locally

Use Python 3.12 with openpyxl. The only direct third-party dependency is
openpyxl (tested with 3.1.5). The scripts and tests use no network access.
Run these PowerShell commands from this directory.

```powershell
$py = 'python'
& $py -c "import openpyxl; print(openpyxl.__version__)"
```

If openpyxl is missing, use uv to install it in a local environment.
On another machine, set `$py` to the path of your Python 3.12 interpreter first.

```powershell
uv venv --system-certs --python $py .venv
$py = '.\.venv\Scripts\python.exe'
uv pip install --system-certs --python $py openpyxl==3.1.5
```

With an existing local environment, use `$py = '.\.venv\Scripts\python.exe'`.
To process the included export and run the tests, use a fresh output name.

```powershell
& $py clean.py messy_sales.xlsx my_report.xlsx
& $py -m unittest -v
```

To reproduce both workbooks from source in a directory containing just the
Python files, run the following commands. The generator uses a fixed random seed.

```powershell
& $py generate.py
& $py clean.py
```

The default names are `messy_sales.xlsx` and `clean_sales.xlsx`. Both scripts
refuse to overwrite existing files. The cleaner opens its source read-only.
Tests use a temporary directory inside the current directory.

## What to check

| Sheet | What it contains |
| --- | --- |
| Clean | Filterable Sales table, frozen header, Excel dates, numeric quantities and prices, line revenue formulas and original row numbers. |
| Summary | Monthly revenue across four regions, monthly and annual totals, and a native Excel column chart linked to monthly totals. |
| Issues | Source row, status, field, original value, new value and reason. Each accepted field change is logged. Excluded orders have a reason and an (excluded) marker. |

For the supplied sample, the final console line is

```text
Input rows: 600 = clean: 513 + duplicates: 30 + rejected: 57
```

The 1,233 issue entries include 1,146 field changes, 30 duplicate orders and
57 rejection reasons. An order can have multiple entries, so count distinct
source rows by status when reconciling. Source row numbers include the header
at row 1. There are 19 ambiguous dates.

After recalculation, January North (B6) should show **19,025.94**, January
total (F6) **53,395.37**, and full-year revenue (F18) **623,078.48**. These
check figures were calculated independently in Python from the accepted
quantities and unit prices. Edit a quantity in a copy of Clean to see the
line amount, monthly and annual totals, and chart update in Excel.

## Rules and limits

- The active source sheet must have the six columns in the same order as
  the sample. Every row after the header counts, including a blank row.
  This is a fixed-format demo for 2026 with a small fictional customer list
  and four known regions. Customer matching normalizes case and whitespace.
  Regions also accept N, S, E and W.
- Dates may be Excel dates, ISO YYYY-MM-DD or slash dates. A slash date is
  accepted only if it resolves to one calendar date. Times, invalid dates
  and dates outside 2026 are rejected.
- Prices must be positive. Quantities must be positive whole numbers.
  Both comma and dot decimal marks are supported with up to two fractional
  digits. Grouping separators, mixed separators, returns, missing fields,
  formulas and Excel errors are rejected. Values must be below 10 billion.
- Validation comes first. The first valid row for an order ID wins. An
  identical normalized repeat is a duplicate. A conflicting repeat is
  rejected and points to the first valid row. Rejected rows never reserve IDs.
- Excel calculates the formulas. openpyxl only writes them, so previews without
  a calculation engine may show blank numbers or an empty chart. The report
  uses SUMIFS over the Sales table and rounds each line to cents. The import
  counts and audit log are snapshots of the cleaning run.
