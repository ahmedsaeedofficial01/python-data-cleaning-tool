# Python Data Cleaning Tool

[![Tests](https://github.com/ahmedsaeedofficial01/python-data-cleaning-tool/actions/workflows/tests.yml/badge.svg)](https://github.com/ahmedsaeedofficial01/python-data-cleaning-tool/actions/workflows/tests.yml)

A beginner-friendly command-line tool that cleans messy CSV and Excel (`.xlsx`) datasets: it standardises column names, trims extra spaces, converts currency strings and inconsistent dates into clean formats, reports missing values, removes duplicate rows, and exports the cleaned data with a clear report.

## Overview

Business data often arrives messy — inconsistent capitalisation, dates written five different ways, prices stored as text like `Rs 1,250`, duplicate rows, and missing values hidden as `N/A` or `-`. This tool cleans those common problems automatically and explains exactly what it changed.

It is built with the Python standard library plus `openpyxl` for Excel files, so it is easy to run and easy to read. Every function is commented in plain English.

## Problem it solves

Before data can be analysed in Excel, Python, or a dashboard, it must be consistent. Cleaning by hand is slow and error-prone. This tool does the repetitive first pass — names, spaces, formats, duplicates, missing-value reporting — in seconds, while leaving the original file untouched.

## Features

- Reads **CSV** and **Excel (`.xlsx`)** files
- Standardises column names: `"Unit Price (PKR)"` → `unit_price_pkr`
- Trims unnecessary spaces and collapses repeated inner spaces
- Converts numeric strings to real numbers: `"Rs 1,250"` → `1250`, `"450.00"` → `450`
- Preserves codes with leading zeros (for example `00123` stays text)
- Converts common date formats to ISO format: `26/12/2026`, `20 Dec 2026` → `2026-12-26`
- Detects missing values (`""`, `N/A`, `null`, `-`, …) and reports them per column
- Removes duplicate rows, even when the duplicates were formatted differently
- Optional `--capitalize` flag for consistent capitalisation (`LAHORE` / `lahore` → `Lahore`), without breaking emails or acronyms like `USB-C`
- Exports cleaned data as CSV and/or Excel (Excel output has a bold, frozen header row and auto-fitted column widths)
- Prints a clear cleaning report and friendly error messages

## Technologies used

- Python 3 (standard library: `argparse`, `csv`, `re`, `datetime`, `pathlib`)
- openpyxl (only for reading/writing Excel files)
- `unittest` for tests

No pandas or other heavy libraries are required.

## Example run

Using the fictional sample data included in this repository:

```bash
python src/clean_data.py data/messy-sample-data.csv --output data/cleaned-sample-data.csv --capitalize
```

Real output:

```text
=======================================================
DATA CLEANING REPORT
=======================================================
Input file:         data/messy-sample-data.csv
Rows before:        16
Rows after:         14
Duplicates removed: 2

Missing values found (before cleaning):
  - city: 1
  - quantity: 1
  - sales_rep_email: 1
  - notes: 8

Columns renamed:
  - 'Order ID' -> 'order_id'
  - 'Customer Name' -> 'customer_name'
  - 'City' -> 'city'
  - 'Order Date' -> 'order_date'
  - 'Product' -> 'product'
  - 'Quantity' -> 'quantity'
  - 'Unit Price (PKR)' -> 'unit_price_pkr'
  - 'Sales Rep Email' -> 'sales_rep_email'
  - 'Notes' -> 'notes'

Cleaned data written to:
  - data/cleaned-sample-data.csv
=======================================================
```

Before (messy):

```csv
 Order ID ,Customer Name,City,Order Date,Product,Quantity,Unit Price (PKR),...
1001,  Ali Khan  ,LAHORE,26/12/2026,Wireless Mouse, 2 ,"Rs 1,250",...
```

After (cleaned):

```csv
order_id,customer_name,city,order_date,product,quantity,unit_price_pkr,...
1001,Ali Khan,Lahore,2026-12-26,Wireless Mouse,2,1250,...
```

The full cleaned sample output is saved in `data/cleaned-sample-data.csv`.

## Before and after

Actual rows from the fictional sample files in `data/` (messy input → cleaned output):

| Field | Before (messy) | After (cleaned) |
| --- | --- | --- |
| Customer name | `  Ali Khan  ` | `Ali Khan` |
| City | `LAHORE` | `Lahore` |
| Order date | `26/12/2026` | `2026-12-26` |
| Quantity | ` 2 ` (text with spaces) | `2` (number) |
| Unit price | `Rs 1,250` | `1250` |
| Order date (row 1003) | `20 Dec 2026` | `2026-12-20` |
| Unit price (row 1003) | `PKR 3,999` | `3999` |
| Notes (row 1003) | `N/A` | *(empty, reported as missing)* |
| Duplicate order 1002 | Appears twice in different formats | Kept once; 2 duplicates removed overall (16 → 14 rows) |

## Invalid input handling

The tool fails with a clear message instead of a traceback or silent bad output when the input file does not exist, is not a supported CSV/Excel file, or cannot be read; these error cases are covered by the unit tests. Values it cannot confidently convert (for example an unrecognised date format) are left unchanged and visible in the output rather than guessed, and missing values are reported per column and left empty.

## Installation or setup

1. Make sure Python 3 is installed:

   ```bash
   python --version
   ```

2. Install the only dependency (needed for Excel files):

   ```bash
   pip install -r requirements.txt
   ```

## How to use

Clean a CSV file:

```bash
python src/clean_data.py data/messy-sample-data.csv --output data/cleaned-sample-data.csv
```

Clean with consistent capitalisation:

```bash
python src/clean_data.py data/messy-sample-data.csv --output data/cleaned-sample-data.csv --capitalize
```

Clean an Excel file and export to Excel:

```bash
python src/clean_data.py sales.xlsx --output sales-cleaned.xlsx
```

Export both CSV and Excel at the same time:

```bash
python src/clean_data.py data/messy-sample-data.csv --output cleaned.csv --excel-output cleaned.xlsx
```

If `--output` is omitted, the tool writes `<input-name>-cleaned.csv` next to the input file. The original file is never modified.

Run the tests:

```bash
python -m unittest discover -s tests -v
```

## Tests

The tool is covered by 19 `unittest` tests (column names, value cleaning, dataset cleaning, CSV/Excel round-trips, and friendly error handling). Run them with:

```bash
python -m unittest discover -s tests -v
```

Actual test output (26 December 2026, Python 3.12):

```text
Ran 19 tests in 0.394s

OK
```

The same suite runs automatically on every push via GitHub Actions.

## Project structure

```text
python-data-cleaning-tool/
├── README.md
├── LICENSE
├── requirements.txt
├── .github/workflows/tests.yml  # CI: runs the unittest suite
├── .gitignore
├── src/
│   └── clean_data.py            # Main tool: reading, cleaning, writing, CLI
├── data/
│   ├── messy-sample-data.csv    # Fictional messy sample data
│   └── cleaned-sample-data.csv  # Actual output from running the tool
└── tests/
    └── test_clean_data.py       # Unit tests (unittest)
```

## Sample data

`data/messy-sample-data.csv` contains 16 fictional sales orders with deliberate problems: extra spaces, inconsistent city capitalisation, five different date formats, prices as currency text, missing values, and 2 duplicate orders. All names, emails (`@example.com`), and orders are fictional demonstration data — no real business or personal data is used.

## What I learned

- Reading and writing CSV files with Python's `csv` module
- Using regular expressions to clean column names and numbers
- Parsing several date formats and standardising them to ISO format
- Removing duplicates while keeping the first occurrence, using a `set`
- Building a command-line interface with `argparse`
- Reading and writing Excel files with openpyxl
- Writing unit tests with `unittest` and testing error cases
- Why data should be cleaned carefully: for example, preserving leading-zero codes instead of converting them to numbers

## Limitations and future improvements

- Dates are interpreted day-first (`26/12/2026` = 26 December), matching Pakistani convention; month-first dates like `12/26/2026` are not recognised.
- Only the first sheet of an Excel file is cleaned.
- Missing values are reported and left empty; the tool does not guess or fill them.
- Duplicate detection is exact after cleaning; near-duplicates with typos are not merged.
- Future ideas: clean all Excel sheets, fill missing values with a chosen strategy, detect outliers, support more date formats, and add a simple summary of numeric columns.

## AI assistance disclosure

Developed with AI assistance. Ahmed defined the requirements and learning goals, and the implementation was reviewed and tested against the sample data, including unit tests and Excel round-trip checks. The code is commented in plain English so each step can be explained and modified.

## License

This project is licensed under the MIT License. See the [LICENSE](LICENSE) file for details.
