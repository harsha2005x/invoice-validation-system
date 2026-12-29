INVOICE DATA EXTRACTION AND ANSWER VALIDATION PROJECT
===================================================

FILES
-----
1. sample_invoices_30.pdf
   Contains 30 fictional sample invoices (one invoice per page).

2. correct_answers.xlsx
   Master answer key. The "Answer Key" sheet has one row per invoice.

3. compare_answers.py
   Python program that compares a CSV exported by another program against
   the master answer key. It marks each field CORRECT, WRONG, or MISSING.
   It also detects missing invoice records, extra invoice records and duplicates.

4. example_extracted_answers.csv
   Example input file with a few intentional mistakes, for testing.

REQUIREMENTS
------------
Install Python 3.10+ and these packages:
    pip install openpyxl

HOW TO RUN
----------
1. Put compare_answers.py, correct_answers.xlsx and your extracted CSV in one folder.
2. Open a terminal/command prompt in that folder.
3. Run:
    python compare_answers.py --input example_extracted_answers.csv

To use your own CSV:
    python compare_answers.py --input my_program_output.csv

The report will be saved as comparison_report.xlsx.

CSV FORMAT
----------
Use the same column names as the first row of the "Answer Key" sheet.
Use one row per invoice. The invoice_number column is used to match records.

NOTE
----
These are fictional training documents. They are not valid tax invoices and
must not be used for accounting, tax filing, or real transactions.
