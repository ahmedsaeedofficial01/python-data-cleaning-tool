"""
Python Data Cleaning Tool
=========================

A beginner-friendly command-line tool that cleans messy CSV and Excel
(.xlsx) datasets.

What it does:
    1. Reads a CSV or Excel file.
    2. Standardizes column names (lowercase, underscores, no spaces).
    3. Trims unnecessary spaces from text values.
    4. Converts numeric strings such as "Rs 1,250" into real numbers.
    5. Converts dates in common formats into ISO format (YYYY-MM-DD).
    6. Detects and reports missing values.
    7. Removes duplicate rows.
    8. Exports the cleaned data as CSV and/or Excel.
    9. Prints a clear cleaning report.

Only the Python standard library and openpyxl (for Excel files) are used,
so the tool is easy to run and easy to understand.

Example:
    python src/clean_data.py data/messy-sample-data.csv --output data/cleaned-sample-data.csv
"""

# argparse reads command-line options such as --output.
import argparse

# csv is Python's built-in module for reading and writing CSV files.
import csv

# re (regular expressions) helps us clean column names and numbers.
import re

# sys lets us exit with an error code when something goes wrong.
import sys

# datetime helps us recognize and reformat dates.
from datetime import datetime, date

# Path makes file paths easier and safer to handle.
from pathlib import Path


# Values that should be treated as "missing" (empty) in a dataset.
MISSING_TOKENS = {"", "na", "n/a", "null", "none", "-", "--", "?"}

# Date formats we know how to read. Day-first formats come before
# month-first ones because dates in Pakistan are usually day/month/year.
DATE_FORMATS = [
    "%Y-%m-%d",   # 2026-12-26
    "%Y/%m/%d",   # 2026/12/26
    "%d/%m/%Y",   # 26/12/2026
    "%d-%m-%Y",   # 26-12-2026
    "%d.%m.%Y",   # 26.12.2026
    "%d %b %Y",   # 26 Dec 2026
    "%d %B %Y",   # 26 December 2026
    "%B %d, %Y",  # December 26, 2026
    "%b %d, %Y",  # Dec 26, 2026
]


def standardize_column_name(name):
    """
    Turn a messy column name into a clean one.

    Examples:
        " Order ID "       -> "order_id"
        "Unit Price (PKR)" -> "unit_price_pkr"
        "Customer-Name"    -> "customer_name"
    """
    # Convert to text, remove outer spaces, and make everything lowercase.
    cleaned = str(name).strip().lower()

    # Replace every character that is not a letter or number with "_".
    cleaned = re.sub(r"[^a-z0-9]+", "_", cleaned)

    # Remove underscores from the start and end, e.g. "_order_id_" -> "order_id".
    cleaned = cleaned.strip("_")

    # If the name becomes empty, give it a safe default name.
    return cleaned or "column"


def is_missing(value):
    """Return True if a value should be treated as missing/empty."""
    if value is None:
        return True
    if isinstance(value, str) and value.strip().lower() in MISSING_TOKENS:
        return True
    return False


def parse_number(text):
    """
    Try to convert a numeric-looking string into an int or float.

    Examples:
        "1,250"     -> 1250
        "Rs 1,250"  -> 1250
        "PKR 999.50" -> 999.5
        "$45"       -> 45

    Returns None if the text is not a number.
    """
    cleaned = text.strip()

    # Remove common currency labels and symbols.
    cleaned = re.sub(r"(?i)\b(rs|pkr|usd)\b\.?", "", cleaned)
    cleaned = cleaned.replace("$", "").replace("€", "").replace("£", "")

    # Remove thousand separators and spaces: "1, 250" -> "1250".
    cleaned = cleaned.replace(",", "").replace(" ", "")

    # A trailing percent sign: keep the number itself, e.g. "12%" -> 12.
    if cleaned.endswith("%"):
        cleaned = cleaned[:-1]

    # Only continue if what remains really looks like a number.
    if not re.fullmatch(r"-?\d+(\.\d+)?", cleaned):
        return None

    # Preserve codes with leading zeros (e.g. "001", phone numbers):
    # converting them to numbers would destroy information.
    if re.fullmatch(r"0\d+", cleaned):
        return None

    # Return an int when there is no decimal part, otherwise a float.
    if "." in cleaned:
        number = float(cleaned)
        # "1250.00" is cleaner as the integer 1250.
        return int(number) if number.is_integer() else number
    return int(cleaned)


def parse_date(text):
    """
    Try to convert a date string into ISO format (YYYY-MM-DD).

    Examples:
        "26/12/2026"     -> "2026-12-26"
        "26 Dec 2026"    -> "2026-12-26"
        "2026-12-26"     -> "2026-12-26" (already ISO)

    Returns None if the text is not a recognized date.
    """
    cleaned = text.strip()

    # Quick check: dates contain a separator or a month name.
    # This stops plain words or numbers being tested as dates.
    if not re.search(r"[/.\-]", cleaned) and not re.search(
        r"(?i)jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec", cleaned
    ):
        return None

    for date_format in DATE_FORMATS:
        try:
            parsed = datetime.strptime(cleaned, date_format)
            return parsed.strftime("%Y-%m-%d")
        except ValueError:
            # This format did not match; try the next one.
            continue

    return None


def clean_value(value, capitalize=False):
    """
    Clean one single cell value.

    - Missing values become "" (empty).
    - Excel dates become ISO date strings.
    - Text is trimmed and extra inner spaces are removed.
    - Numeric strings become real numbers.
    - Date strings become ISO dates.
    - With capitalize=True, text is Title Cased (emails are left alone).
    """
    if is_missing(value):
        return ""

    # Excel files may give us real date/datetime objects.
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()

    # Numbers from Excel are already clean.
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value

    # Everything else is treated as text.
    text = str(value).strip()
    # Collapse repeated inner spaces: "Ali   Khan" -> "Ali Khan".
    text = re.sub(r"\s+", " ", text)

    # Try number first, then date, then keep as text.
    number = parse_number(text)
    if number is not None:
        return number

    iso_date = parse_date(text)
    if iso_date is not None:
        return iso_date

    # Optional consistent capitalization. Emails and links are skipped
    # because Title Case would break them.
    if capitalize and "@" not in text and "://" not in text:
        text = smart_title(text)

    return text


def smart_title(text):
    """
    Title Case text while keeping short acronyms unchanged.

    Examples:
        "LAHORE"     -> "Lahore"
        "USB-C Cable" -> "USB-C Cable"  (USB stays uppercase)
    """
    words = []
    for word in text.split(" "):
        # Handle hyphenated words part by part, e.g. "USB-C".
        parts = []
        for part in word.split("-"):
            if part.isupper() and len(part) <= 4:
                # Short all-caps part: probably an acronym, keep it.
                parts.append(part)
            else:
                parts.append(part.title())
        words.append("-".join(parts))
    return " ".join(words)


def clean_dataset(headers, rows, capitalize=False):
    """
    Clean a whole dataset.

    Parameters:
        headers: list of original column names.
        rows: list of rows, where each row is a list of values.
        capitalize: Title Case text values when True.

    Returns:
        (new_headers, cleaned_rows, report)
        report is a dictionary describing what was changed.
    """
    # Step 1: standardize the column names.
    new_headers = [standardize_column_name(header) for header in headers]

    # Remember which columns were renamed, for the report.
    renamed = {}
    for old, new in zip(headers, new_headers):
        if str(old).strip() != new:
            renamed[str(old).strip()] = new

    # Step 2: count missing values per column BEFORE cleaning,
    # so the report shows the original data quality.
    missing_before = {header: 0 for header in new_headers}
    for row in rows:
        for index, header in enumerate(new_headers):
            value = row[index] if index < len(row) else None
            if is_missing(value):
                missing_before[header] += 1

    # Step 3: clean every cell, row by row.
    cleaned_rows = []
    for row in rows:
        cleaned_row = []
        for index in range(len(new_headers)):
            value = row[index] if index < len(row) else None
            cleaned_row.append(clean_value(value, capitalize=capitalize))
        cleaned_rows.append(cleaned_row)

    # Step 4: remove duplicate rows, keeping the first copy.
    # A set remembers rows we have already seen. Each row is turned
    # into a tuple because lists cannot be stored in a set.
    seen = set()
    unique_rows = []
    duplicates_removed = 0
    for row in cleaned_rows:
        key = tuple(row)
        if key in seen:
            duplicates_removed += 1
        else:
            seen.add(key)
            unique_rows.append(row)

    report = {
        "rows_before": len(rows),
        "rows_after": len(unique_rows),
        "duplicates_removed": duplicates_removed,
        "missing_before": missing_before,
        "renamed_columns": renamed,
    }
    return new_headers, unique_rows, report


def read_csv_file(path):
    """Read a CSV file and return (headers, rows)."""
    # utf-8-sig also handles the BOM that Excel sometimes adds.
    with open(path, newline="", encoding="utf-8-sig") as file:
        reader = csv.reader(file)
        all_rows = list(reader)

    if not all_rows:
        raise ValueError("The CSV file is empty.")

    headers = all_rows[0]
    rows = all_rows[1:]
    return headers, rows


def read_excel_file(path):
    """Read the first sheet of an Excel (.xlsx) file and return (headers, rows)."""
    # Imported here so CSV-only users do not need openpyxl installed.
    from openpyxl import load_workbook

    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.active

    all_rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    workbook.close()

    # Remove completely empty rows at the end of the sheet.
    while all_rows and all(value is None for value in all_rows[-1]):
        all_rows.pop()

    if not all_rows:
        raise ValueError("The Excel file is empty.")

    headers = all_rows[0]
    rows = all_rows[1:]
    return headers, rows


def write_csv_file(path, headers, rows):
    """Write headers and rows to a CSV file."""
    with open(path, "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(headers)
        writer.writerows(rows)


def write_excel_file(path, headers, rows):
    """Write headers and rows to an Excel (.xlsx) file with a bold header row."""
    from openpyxl import Workbook
    from openpyxl.styles import Font

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Cleaned Data"

    sheet.append(headers)
    for row in rows:
        sheet.append(row)

    # Make the header row bold and freeze it so it stays visible.
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"

    # Auto-fit column widths approximately, based on the longest value.
    for column_index, header in enumerate(headers, start=1):
        longest = len(str(header))
        for row in rows:
            longest = max(longest, len(str(row[column_index - 1])))
        sheet.column_dimensions[sheet.cell(row=1, column=column_index).column_letter].width = min(longest + 2, 40)

    workbook.save(path)


def print_report(report, input_path, output_paths):
    """Print a friendly summary of what the cleaning changed."""
    print("=" * 55)
    print("DATA CLEANING REPORT")
    print("=" * 55)
    print(f"Input file:         {input_path}")
    print(f"Rows before:        {report['rows_before']}")
    print(f"Rows after:         {report['rows_after']}")
    print(f"Duplicates removed: {report['duplicates_removed']}")

    print("\nMissing values found (before cleaning):")
    any_missing = False
    for column, count in report["missing_before"].items():
        if count > 0:
            print(f"  - {column}: {count}")
            any_missing = True
    if not any_missing:
        print("  - None")

    print("\nColumns renamed:")
    if report["renamed_columns"]:
        for old, new in report["renamed_columns"].items():
            print(f"  - {old!r} -> {new!r}")
    else:
        print("  - None")

    print("\nCleaned data written to:")
    for output_path in output_paths:
        print(f"  - {output_path}")
    print("=" * 55)


def main(argv=None):
    """Command-line entry point. Returns an exit code (0 = success)."""
    parser = argparse.ArgumentParser(
        description="Clean a messy CSV or Excel dataset."
    )
    parser.add_argument("input", help="Input file (.csv or .xlsx)")
    parser.add_argument(
        "--output",
        help="Output file (.csv or .xlsx). "
        "Default: <input-name>-cleaned.csv next to the input file.",
    )
    parser.add_argument(
        "--excel-output",
        help="Also write the cleaned data to this Excel (.xlsx) file.",
    )
    parser.add_argument(
        "--capitalize",
        action="store_true",
        help="Title Case text values for consistent capitalization "
        "(for example 'LAHORE' and 'lahore' both become 'Lahore').",
    )
    args = parser.parse_args(argv)

    input_path = Path(args.input)

    # Friendly error: the input file does not exist.
    if not input_path.exists():
        print(f"Error: file not found: {input_path}")
        print("Please check the file path and try again.")
        return 1

    # Decide how to read the file based on its extension.
    suffix = input_path.suffix.lower()
    try:
        if suffix == ".csv":
            headers, rows = read_csv_file(input_path)
        elif suffix == ".xlsx":
            headers, rows = read_excel_file(input_path)
        else:
            print(f"Error: unsupported file type: {suffix or '(no extension)'}")
            print("Please provide a .csv or .xlsx file.")
            return 1
    except ValueError as error:
        print(f"Error: {error}")
        return 1

    # Clean the dataset.
    new_headers, cleaned_rows, report = clean_dataset(
        headers, rows, capitalize=args.capitalize
    )

    # Work out the output path(s).
    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.with_name(input_path.stem + "-cleaned.csv")

    output_paths = []

    # Write the main output; format depends on its extension.
    try:
        if output_path.suffix.lower() == ".xlsx":
            write_excel_file(output_path, new_headers, cleaned_rows)
        elif output_path.suffix.lower() == ".csv":
            write_csv_file(output_path, new_headers, cleaned_rows)
        else:
            print(f"Error: unsupported output type: {output_path.suffix}")
            print("Please use a .csv or .xlsx output file.")
            return 1
        output_paths.append(output_path)

        # Optionally write an extra Excel copy.
        if args.excel_output:
            excel_path = Path(args.excel_output)
            write_excel_file(excel_path, new_headers, cleaned_rows)
            output_paths.append(excel_path)
    except OSError as error:
        print(f"Error: could not write output file: {error}")
        return 1

    print_report(report, input_path, output_paths)
    return 0


# This block runs only when the file is executed directly,
# not when it is imported by the tests.
if __name__ == "__main__":
    sys.exit(main())
