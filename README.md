# Invoice Validation System

A Python-based system for evaluating automated invoice data extraction against a master answer key. It includes 30 synthetic invoices with fictional company details and generates structured Excel validation reports.

## Key Features

- PDF invoice data extraction using `pdfplumber`.
- Field-level comparison against a master answer key.
- Date normalization to `DD-MM-YYYY` before comparison.
- Preservation of original date values in separate report columns.
- Ambiguous, invalid and unsupported dates flagged as `TO CHECK` without guessing.
- Detection of incorrect or missing fields and missing, extra or duplicate invoices.
- Colour-coded Excel reports and summary statistics.

## Technologies

Python, pdfplumber, openpyxl, CSV, Microsoft Excel, Git and GitHub.

## Project Files

| File | Description |
| --- | --- |
| `sample_invoices_30.pdf` | Collection of 30 synthetic invoices |
| `correct_answers.xlsx` | Master answer key |
| `extract_invoices.py` | PDF invoice extraction program |
| `compare_answers.py` | Invoice validation program |
| `extracted_answers.csv` | Extracted invoice data |
| `example_extracted_answers.csv` | Sample data containing intentional errors |
| `comparison_report.xlsx` | Baseline validation report |
| `requirements.txt` | Python dependencies |
| `.gitattributes` | Git file handling configuration |
| `.gitignore` | Excludes local temporary and backup files |
| `tests/date_test.csv` | Dataset containing an intentionally ambiguous date |
| `tests/date_test_report.xlsx` | Verified ambiguous date test report |

## Installation

Ensure Python is installed. From the project directory, install the dependencies:

```bash
python -m pip install -r requirements.txt
```

## Usage

### Step 1: Extract invoice data

```bash
python extract_invoices.py
```

This generates `extracted_answers.csv`.

### Step 2: Validate extracted data

```bash
python compare_answers.py --input extracted_answers.csv
```

This generates `comparison_report.xlsx`.

### Step 3: Validate alternative input

```bash
python compare_answers.py --input example_extracted_answers.csv --output error_test_report.xlsx
```

Close any open output workbook before regenerating it.

## Date Normalization and Validation

Recognized, unambiguous dates are converted to `DD-MM-YYYY` before comparison. Original date values are retained separately for traceability. Dates with multiple possible interpretations are flagged as `TO CHECK` rather than assigning an assumed date.

| Original date | Normalized date | Date parsing result |
| --- | --- | --- |
| `2026-01-25` | `25-01-2026` | VALID |
| `25/01/2026` | `25-01-2026` | VALID |
| `01/25/2026` | `25-01-2026` | VALID |
| `05/01/2026` | Not assigned | TO CHECK |
| `31/02/2026` | Not assigned | TO CHECK |
| Empty value | Not assigned | MISSING |

## Validation Statuses

| Status | Description |
| --- | --- |
| CORRECT | Extracted value matches the expected value |
| WRONG | Extracted value differs from the expected value |
| MISSING | Required extracted field is empty |
| TO CHECK | Date requires manual verification |
| MISSING INVOICE | Expected invoice is absent from the extracted data |
| EXTRA INVOICE | Extracted invoice is not present in the answer key |
| DUPLICATE INVOICE | Multiple records contain the same invoice number |

## Excel Report Structure

The generated report contains two worksheets.

### Field Results

| Column | Description |
| --- | --- |
| `invoice_number` | Invoice identifier |
| `field` | Field being evaluated |
| `expected` | Original expected value |
| `actual` | Original extracted value |
| `normalized_expected_date` | Standardized expected date |
| `normalized_actual_date` | Standardized extracted date |
| `status` | Validation result |

### Summary

Counts for all seven validation statuses, expected and submitted invoice counts, and missing, extra and duplicate invoice identifiers.

## Testing and Results

The system was tested using 30 invoices containing 390 evaluated fields.

| Validation status | Original dataset | Ambiguous date test |
| --- | ---: | ---: |
| CORRECT | 390 | 389 |
| WRONG | 0 | 0 |
| MISSING | 0 | 0 |
| TO CHECK | 0 | 1 |
| MISSING INVOICE | 0 | 0 |
| EXTRA INVOICE | 0 | 0 |
| DUPLICATE INVOICE | 0 | 0 |

The original dataset achieved 100% field-level accuracy. The ambiguous date test correctly flagged the modified date for manual verification without affecting the remaining fields. These results apply to the supplied test datasets, not all possible invoice formats.

## Reproducing the Ambiguous Date Test

The `tests/` directory contains the modified dataset and its verified report. Run the following command from the project directory:

```bash
python compare_answers.py --input tests/date_test.csv --output tests/date_test_report.xlsx
```

Expected results: 389 correct fields, one `TO CHECK` field and zero counts for all other statuses.

## Limitations

- Invoice extraction is designed for the supplied sample invoice layout.
- Unsupported or ambiguous date formats require manual verification.
- Validation accuracy depends on the correctness of the master answer key.

## Future Enhancements

- Support for multiple invoice layouts.
- OCR integration for scanned invoices.
- Automated unit testing.
- Additional date format support.
- Interactive validation dashboard.

## Conclusion

The system provides a structured approach to evaluating invoice extraction accuracy. Date normalization, original value preservation and ambiguity detection improve the consistency and traceability of validation results.
