
import pdfplumber
import re
import csv

pdf_file = "sample_invoices_30.pdf"
output_file = "extracted_answers.csv"

# Extract information using regular expressions
def extract_field(pattern, text):
    match = re.search(pattern, text)

    if match:
        return match.group(1).strip()

    return ""


# Store all extracted invoices
invoices = []

# Open the PDF
with pdfplumber.open(pdf_file) as pdf:

    # Process every page
    for page in pdf.pages:

        text = page.extract_text() or ""
        lines = text.splitlines()

        # Extract tables
        tables = page.extract_tables()

        description = ""
        category = ""
        quantity = ""
        unit_price = ""

        # Find the invoice item table
        for table in tables:
            if len(table) >= 2:
                if table[0][0] == "Description":

                    item = table[1]

                    description = item[0] or ""
                    category = item[1] or ""
                    quantity = item[2] or ""
                    unit_price = (item[3] or "").replace(",", "")

                    break

        # Extract invoice information
        invoice = {
            "invoice_number": extract_field(
                r"Invoice Number (\S+)", text),

            "invoice_date": extract_field(
                r"Invoice Date (\S+)", text),

            "due_date": extract_field(
                r"Due Date (\S+)", text),

            "seller": lines[1].strip() if len(lines) > 1 else "",

            "buyer": extract_field(
                r"Bill To ([^\n]+)", text),

            "description": description,

            "category": category,

            "quantity": quantity,

            "unit_price_inr": unit_price,

            "subtotal_inr": extract_field(
                r"Subtotal INR ([\d,.]+)", text).replace(",", ""),

            "tax_rate_percent": extract_field(
                r"Tax \(([\d.]+)%\)", text),

            "tax_amount_inr": extract_field(
                r"Tax \([\d.]+%\) INR ([\d,.]+)", text).replace(",", ""),

            "total_inr": extract_field(
                r"TOTAL INR ([\d,.]+)", text).replace(",", ""),

            "currency": extract_field(
                r"Currency (\S+)", text)
        }

        # Add invoice to the list
        invoices.append(invoice)

        print("Extracted:", invoice["invoice_number"])


# Save extracted information into CSV
if invoices:

    with open(output_file, "w", newline="", encoding="utf-8") as file:

        writer = csv.DictWriter(
            file,
            fieldnames=invoices[0].keys()
        )

        writer.writeheader()
        writer.writerows(invoices)

    print("\nEXTRACTION COMPLETE")
    print("Total invoices extracted:", len(invoices))
    print("Output saved to:", output_file)

else:
    print("No invoices extracted.")
