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
from datetime import datetime
from collections import Counter
from decimal import Decimal, InvalidOperation
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

NUMERIC_FIELDS = {
    "quantity", "unit_price_inr", "subtotal_inr",
    "tax_rate_percent", "tax_amount_inr", "total_inr"
}

def clean(value):
    if value is None:
        return ""
    return str(value).strip()
def normalize_date(value):
    value = str(value).strip()

    formats = [
        "%Y-%m-%d",
        "%d-%m-%Y",
        "%d/%m/%Y",
        "%Y/%m/%d",
        "%d-%b-%Y",
        "%d-%m-%y",
        "%d/%m/%y"
    ]

    for fmt in formats:
        try:
            return datetime.strptime(
                value, fmt
            ).strftime("%Y-%m-%d")
        except ValueError:
            continue

    return value

def same_value(field, expected, actual):

    # Compare dates
    if field in ["invoice_date", "due_date"]:
        return normalize_date(expected) == normalize_date(actual)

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
    detail.append(["invoice_number", "field", "expected", "actual", "status"])

    counts = Counter()
    missing_invoices = sorted(set(expected) - set(actual))
    extra_invoices = sorted(set(actual) - set(expected))

    for invoice_id, expected_row in expected.items():
        if invoice_id not in actual:
            for field in headers:
                if field == "invoice_number":
                    continue
                detail.append([invoice_id, field, expected_row.get(field, ""), "", "MISSING INVOICE"])
                counts["MISSING INVOICE"] += 1
            continue

        actual_row = actual[invoice_id]
        for field in headers:
            if field == "invoice_number":
                continue
            expected_value = expected_row.get(field, "")
            actual_value = actual_row.get(field, "")
            if clean(actual_value) == "":
                status = "MISSING"
            elif same_value(field, expected_value, actual_value):
                status = "CORRECT"
            else:
                status = "WRONG"
            detail.append([invoice_id, field, expected_value, actual_value, status])
            counts[status] += 1

    for invoice_id in extra_invoices:
        detail.append([invoice_id, "invoice_number", "Not in answer key", invoice_id, "EXTRA INVOICE"])
        counts["EXTRA INVOICE"] += 1

    for invoice_id in duplicates:
        detail.append([invoice_id, "invoice_number", "One record only", "Duplicate record found", "DUPLICATE INVOICE"])
        counts["DUPLICATE INVOICE"] += 1

    for cell in detail[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="183153")
    detail.freeze_panes = "A2"
    detail.auto_filter.ref = detail.dimensions
    widths = [20, 24, 24, 24, 20]
    for i, width in enumerate(widths, 1):
        detail.column_dimensions[chr(64+i)].width = width

    summary = report.create_sheet("Summary")
    summary.append(["Result", "Count"])
    for status in ["CORRECT", "WRONG", "MISSING", "MISSING INVOICE", "EXTRA INVOICE", "DUPLICATE INVOICE"]:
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
    for status in ["CORRECT", "WRONG", "MISSING", "MISSING INVOICE", "EXTRA INVOICE", "DUPLICATE INVOICE"]:
        print(f"{status:18} : {counts[status]}")
    print(f"Report saved to: {args.output}")

if __name__ == "__main__":
    main()
