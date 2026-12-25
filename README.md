# Invoice automation

[![CI](https://github.com/Karma-tic/invoicing-automation/actions/workflows/ci.yml/badge.svg)](https://github.com/Karma-tic/invoicing-automation/actions/workflows/ci.yml)

Turn an Excel order sheet into one PDF invoice per row and a single workbook for tracking amounts and due dates. The Python script uses pandas for spreadsheet processing and ReportLab for PDF generation.

[Sample orders](orders.xlsx) · [Example invoice](invoices/INV-1001.pdf) · [Summary workbook](invoice_summary.xlsx) · [Python source](invoice_automation.py)

## From one row to one invoice

![Sample PDF invoice generated from orders.xlsx](docs/previews/sample-invoice.png)

The first sample order bills one unit of website maintenance at ₹5,000. With the sample tax rate of 18%, the invoice total is ₹5,900. The script writes the PDF to `invoices/INV-1001.pdf` and adds the invoice number, client, total, due date and file path to the summary.

| Input | Output |
| --- | --- |
| One row in `orders.xlsx` | A PDF named after the invoice number |
| All rows in the workbook | One `invoice_summary.xlsx` covering the batch |
| Optional SMTP configuration | An email to each client with their invoice attached |

## Run the sample

From a local copy of this repository, use a Python virtual environment and run

```sh
python -m pip install -r requirements.txt
python invoice_automation.py
```

Open the PDFs in `invoices/` and compare them with the summary. Email delivery is disabled by default. Running the script again replaces the summary and any PDFs with matching invoice numbers.

## Use your own data

1. Work in a private copy. Replace the sample business details and currency settings in `invoice_automation.py`.
2. Keep the column headings from the template and use a unique invoice number for every row. Each row describes one item and one invoice.
3. Check the totals and PDF layout with sample data before processing customer records. If you enable email, test with your own address first.

Keep client spreadsheets, generated invoices and SMTP credentials out of public commits.
