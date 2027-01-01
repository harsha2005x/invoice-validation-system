"""
Compare another program's invoice extraction results with the master answer key.

Usage:
    python compare_answers.py --input extracted_answers.csv
Optional:
    python compare_answers.py --input extracted_answers.csv --expected correct_answers.xlsx

Expected CSV columns are the same as the "Answer Key" sheet in correct_answers.xlsx.
One row should represent one invoice.
"""
import argparse
import csv
from datetime import datetime, date
from collections import Counter
from decimal import Decimal, InvalidOperation
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill

NUMERIC_FIELDS = {
    "quantity", "unit_price_inr", "subtotal_inr",
    "tax_rate_percent", "tax_amount_inr", "total_inr"
}

DATE_FIELDS = {"invoice_date", "due_date"}
STATUSES = ["CORRECT", "WRONG", "MISSING", "TO CHECK", "MISSING INVOICE", "EXTRA INVOICE", "DUPLICATE INVOICE"]

def clean(value):
    if value is None:
        return ""
    return str(value).strip()

def normalize_date(value):

    if isinstance(value, date):
        return value.strftime("%d-%m-%Y"), "VALID"
    original = clean(value)

    if not original:
        return "", "MISSING"

    # Supported date formats
    formats = [
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%d-%m-%Y",
        "%m-%d-%Y",
        "%d/%m/%Y",
        "%m/%d/%Y",
        "%d-%b-%Y",
        "%d-%B-%Y",
    ]

    possible_dates = set()

    for fmt in formats:
        try:
            parsed_date = datetime.strptime(original, fmt)

            normalized = parsed_date.strftime("%d-%m-%Y")

            possible_dates.add(normalized)

        except ValueError:
            continue

    # No valid date found
    if len(possible_dates) == 0:
        return "", "TO CHECK"

    # More than one possible interpretation
    if len(possible_dates) > 1:
        return "", "TO CHECK"

    # Only one valid interpretation
    return next(iter(possible_dates)), "VALID"

def compare_dates(expected, actual):

    expected_date, expected_status = normalize_date(expected)
    actual_date, actual_status = normalize_date(actual)

    # Check for missing extracted date
    if actual_status == "MISSING":
        status = "MISSING"

    # Check for ambiguous or invalid dates
    elif expected_status != "VALID" or actual_status != "VALID":
        status = "TO CHECK"

    # Compare normalized dates
    elif expected_date == actual_date:
        status = "CORRECT"

    else:
        status = "WRONG"

    return expected_date, actual_date, status

def same_value(field, expected, actual):

    # Compare dates
    if field in DATE_FIELDS:
        return compare_dates(expected, actual)[2] == "CORRECT"

    # Compare numerical values
    if field in NUMERIC_FIELDS:
        try:
            return (
                Decimal(str(expected).strip()).quantize(Decimal("0.01"))
                ==
                Decimal(str(actual).strip()).quantize(Decimal("0.01"))
            )
        except (InvalidOperation, ValueError):
            return False

    # Compare text values
    return clean(expected).casefold() == clean(actual).casefold()


def load_expected(path):
    workbook = load_workbook(path, data_only=True)
    sheet = workbook["Answer Key"]
    headers = [cell.value for cell in sheet[1]]
    data = {}
    for values in sheet.iter_rows(min_row=2, values_only=True):
        row = dict(zip(headers, values))
        data[clean(row["invoice_number"])] = row
    return headers, data

def load_actual(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            raise ValueError("The input CSV has no header row.")
        data = {}
        duplicate_ids = []
        for row in reader:
            invoice_id = clean(row.get("invoice_number", ""))
            if invoice_id in data:
                duplicate_ids.append(invoice_id)
            data[invoice_id] = row
    return data, duplicate_ids

def main():
    parser = argparse.ArgumentParser(description="Validate extracted invoice answers.")
    parser.add_argument("--input", required=True, help="CSV file produced by the other program")
    parser.add_argument("--expected", default="correct_answers.xlsx", help="Master Excel answer key")
    parser.add_argument("--output", default="comparison_report.xlsx", help="Report file to create")
    args = parser.parse_args()

    headers, expected = load_expected(args.expected)
    actual, duplicates = load_actual(args.input)

    report = Workbook()
    detail = report.active
    detail.title = "Field Results"
    detail.append(["invoice_number", "field", "expected", "actual",
                   "normalized_expected_date", "normalized_actual_date", "status"])

    counts = Counter()
    missing_invoices = sorted(set(expected) - set(actual))
    extra_invoices = sorted(set(actual) - set(expected))

    def add_result(invoice_id, field, expected_value, actual_value,
                   normalized_expected, normalized_actual, status):
        # Preserve original date strings exactly; prevent Excel formula interpretation.
        if field in DATE_FIELDS:
            expected_value = "" if expected_value is None else str(expected_value)
            actual_value = "" if actual_value is None else str(actual_value)
        detail.append([invoice_id, field, expected_value, actual_value,
                       normalized_expected, normalized_actual, status])
        for cell in detail[detail.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
        counts[status] += 1

    for invoice_id, expected_row in expected.items():
        if invoice_id not in actual:
            for field in headers:
                if field == "invoice_number":
                    continue
                expected_value = expected_row.get(field, "")
                normalized_expected = normalize_date(expected_value)[0] if field in DATE_FIELDS else ""
                add_result(invoice_id, field, expected_value, "", normalized_expected, "", "MISSING INVOICE")
            continue

        actual_row = actual[invoice_id]
        for field in headers:
            if field == "invoice_number":
                continue
            expected_value = expected_row.get(field, "")
            actual_value = actual_row.get(field, "")
            normalized_expected = ""
            normalized_actual = ""
            if field in DATE_FIELDS:
                normalized_expected, normalized_actual, status = compare_dates(expected_value, actual_value)
            elif clean(actual_value) == "":
                status = "MISSING"
            elif same_value(field, expected_value, actual_value):
                status = "CORRECT"
            else:
                status = "WRONG"
            add_result(invoice_id, field, expected_value, actual_value,
                       normalized_expected, normalized_actual, status)

    for invoice_id in extra_invoices:
        add_result(invoice_id, "invoice_number", "Not in answer key", invoice_id, "", "", "EXTRA INVOICE")

    for invoice_id in duplicates:
        add_result(invoice_id, "invoice_number", "One record only", "Duplicate record found", "", "", "DUPLICATE INVOICE")

    for cell in detail[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="183153")
    detail.freeze_panes = "A2"
    detail.auto_filter.ref = detail.dimensions
    widths = [20, 24, 32, 32, 30, 30, 23]
    colors = {"CORRECT": "E2F0D9", "WRONG": "FCE8E6", "MISSING": "FFF2CC",
              "TO CHECK": "FCE4D6", "MISSING INVOICE": "FFF2CC",
              "EXTRA INVOICE": "E7E6E6", "DUPLICATE INVOICE": "E7E6E6"}
    for row in detail.iter_rows(min_row=2, min_col=7, max_col=7):
        cell = row[0]
        cell.fill = PatternFill("solid", fgColor=colors[cell.value])
    for i, width in enumerate(widths, 1):
        detail.column_dimensions[chr(64+i)].width = width

    summary = report.create_sheet("Summary")
    summary.append(["Result", "Count"])
    for status in STATUSES:
        summary.append([status, counts[status]])
    summary.append(["Expected invoices", len(expected)])
    summary.append(["Submitted invoices", len(actual)])
    summary.append(["Missing invoice IDs", ", ".join(missing_invoices) or "None"])
    summary.append(["Extra invoice IDs", ", ".join(extra_invoices) or "None"])
    summary.append(["Duplicate invoice IDs", ", ".join(duplicates) or "None"])
    for cell in summary[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="183153")
    summary.column_dimensions["A"].width = 25
    summary.column_dimensions["B"].width = 75
    report.save(args.output)

    print("\nVALIDATION COMPLETE")
    for status in STATUSES:
        print(f"{status:18} : {counts[status]}")
    print(f"Report saved to: {args.output}")

if __name__ == "__main__":
    main()
