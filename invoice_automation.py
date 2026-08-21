"""
invoice_automation.py
======================
A freelance-ready automation tool: reads client/order data from an Excel
sheet and generates a professional branded PDF invoice for every row,
plus a summary report workbook. Optionally emails each invoice to the
client automatically.

WHY THIS IS A SELLABLE SERVICE
-------------------------------
Small businesses (freelancers, shop owners, consultants) often spend
hours every week manually typing invoices in Word/Excel. This script
turns "100 rows in a spreadsheet" into "100 ready-to-send PDF invoices"
in seconds. This is exactly the kind of task people pay Upwork/Fiverr
freelancers ₹3,000-₹15,000+ (one-time) or a monthly retainer for.

HOW TO USE
----------
1. Fill in `orders.xlsx` with one row per invoice (a template is
   auto-generated the first time you run this script if the file
   doesn't exist yet).
2. Run:  python invoice_automation.py
3. Find PDFs in the `invoices/` folder and a summary in
   `invoice_summary.xlsx`.
4. (Optional) Fill in SMTP settings below and set SEND_EMAILS = True
   to auto-email each invoice to the client.

REQUIREMENTS
------------
pip install reportlab openpyxl pandas
"""

import os
import smtplib
import ssl
from email.message import EmailMessage
from datetime import datetime

import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

# ----------------------------------------------------------------------
# CONFIG — edit these for your business / your client's business
# ----------------------------------------------------------------------
BUSINESS_NAME = "Your Business Name"
BUSINESS_ADDRESS = "Your Address, City, State, PIN"
BUSINESS_PHONE = "+91 90000 00000"
BUSINESS_EMAIL = "you@yourbusiness.com"
BUSINESS_GSTIN = "GSTIN: 23AAAAA0000A1Z5"   # remove/edit if not applicable
CURRENCY_SYMBOL = "Rs."                      # avoids font issues in PDF

ORDERS_FILE = "orders.xlsx"
OUTPUT_DIR = "invoices"
SUMMARY_FILE = "invoice_summary.xlsx"

SEND_EMAILS = False           # set True once SMTP settings below are filled in
SMTP_HOST = "smtp.gmail.com"
SMTP_PORT = 465
SMTP_USER = "you@gmail.com"
SMTP_PASSWORD = "your-app-password"   # use a Gmail App Password, not your real password


# ----------------------------------------------------------------------
# STEP 1 — create a starter template if no orders file exists yet
# ----------------------------------------------------------------------
def ensure_template_exists():
    if os.path.exists(ORDERS_FILE):
        return
    sample = pd.DataFrame([
        {
            "invoice_no": "INV-1001",
            "client_name": "Ramesh Traders",
            "client_email": "ramesh@example.com",
            "client_address": "12 MG Road, Bhopal",
            "item_description": "Website maintenance - August",
            "quantity": 1,
            "unit_price": 5000,
            "tax_percent": 18,
            "due_date": "2026-08-15",
        },
        {
            "invoice_no": "INV-1002",
            "client_name": "Priya Boutique",
            "client_email": "priya@example.com",
            "client_address": "45 New Market, Bhopal",
            "item_description": "Instagram automation setup",
            "quantity": 1,
            "unit_price": 8000,
            "tax_percent": 18,
            "due_date": "2026-08-20",
        },
    ])
    sample.to_excel(ORDERS_FILE, index=False)
    print(f"No {ORDERS_FILE} found — created a template with sample rows.")
    print(f"Fill it in with your real orders, then re-run this script.")


# ----------------------------------------------------------------------
# STEP 2 — generate a single PDF invoice
# ----------------------------------------------------------------------
def generate_pdf_invoice(row, output_path):
    doc = SimpleDocTemplate(output_path, pagesize=A4,
                             topMargin=24*mm, bottomMargin=24*mm,
                             leftMargin=20*mm, rightMargin=20*mm)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("title", parent=styles["Heading1"],
                                  fontSize=22, textColor=colors.HexColor("#241512"))
    small = ParagraphStyle("small", parent=styles["Normal"], fontSize=9,
                            textColor=colors.HexColor("#555555"))
    normal = styles["Normal"]

    elements = []

    # header: business + invoice meta
    header_data = [
        [Paragraph(f"<b>{BUSINESS_NAME}</b>", title_style), Paragraph(f"<b>INVOICE</b>", title_style)],
        [Paragraph(f"{BUSINESS_ADDRESS}<br/>{BUSINESS_PHONE}<br/>{BUSINESS_EMAIL}<br/>{BUSINESS_GSTIN}", small),
         Paragraph(f"Invoice #: {row['invoice_no']}<br/>Date: {datetime.now().strftime('%d %b %Y')}<br/>Due: {row['due_date']}", small)],
    ]
    header_table = Table(header_data, colWidths=[95*mm, 75*mm])
    header_table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ALIGN", (1, 0), (1, -1), "RIGHT"),
    ]))
    elements.append(header_table)
    elements.append(Spacer(1, 14*mm))

    # bill to
    elements.append(Paragraph("<b>Bill To</b>", normal))
    elements.append(Paragraph(f"{row['client_name']}<br/>{row['client_address']}", normal))
    elements.append(Spacer(1, 10*mm))

    # line items table
    quantity = float(row["quantity"])
    unit_price = float(row["unit_price"])
    tax_percent = float(row["tax_percent"])
    subtotal = quantity * unit_price
    tax_amount = subtotal * tax_percent / 100
    total = subtotal + tax_amount

    items_data = [
        ["Description", "Qty", "Unit Price", "Amount"],
        [row["item_description"], str(int(quantity)),
         f"{CURRENCY_SYMBOL} {unit_price:,.2f}", f"{CURRENCY_SYMBOL} {subtotal:,.2f}"],
    ]
    items_table = Table(items_data, colWidths=[80*mm, 20*mm, 35*mm, 35*mm])
    items_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#241512")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#dddddd")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#faf5ec")]),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    elements.append(items_table)
    elements.append(Spacer(1, 8*mm))

    totals_data = [
        ["Subtotal", f"{CURRENCY_SYMBOL} {subtotal:,.2f}"],
        [f"Tax ({tax_percent:.0f}%)", f"{CURRENCY_SYMBOL} {tax_amount:,.2f}"],
        ["Total Due", f"{CURRENCY_SYMBOL} {total:,.2f}"],
    ]
    totals_table = Table(totals_data, colWidths=[135*mm, 35*mm])
    totals_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, -1), (-1, -1), 12),
        ("LINEABOVE", (0, -1), (-1, -1), 0.75, colors.HexColor("#241512")),
        ("TOPPADDING", (0, -1), (-1, -1), 8),
    ]))
    elements.append(totals_table)
    elements.append(Spacer(1, 16*mm))
    elements.append(Paragraph("Thank you for your business. Payment due by the date above.", small))

    doc.build(elements)
    return total


# ----------------------------------------------------------------------
# STEP 3 — optional: email the invoice to the client
# ----------------------------------------------------------------------
def email_invoice(client_email, client_name, invoice_no, pdf_path):
    msg = EmailMessage()
    msg["Subject"] = f"Invoice {invoice_no} from {BUSINESS_NAME}"
    msg["From"] = SMTP_USER
    msg["To"] = client_email
    msg.set_content(
        f"Hi {client_name},\n\nPlease find attached invoice {invoice_no}.\n\n"
        f"Thank you,\n{BUSINESS_NAME}"
    )
    with open(pdf_path, "rb") as f:
        msg.add_attachment(f.read(), maintype="application", subtype="pdf",
                            filename=os.path.basename(pdf_path))

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, context=context) as server:
        server.login(SMTP_USER, SMTP_PASSWORD)
        server.send_message(msg)


# ----------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------
def main():
    ensure_template_exists()
    df = pd.read_excel(ORDERS_FILE)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    summary_rows = []
    for _, row in df.iterrows():
        pdf_name = f"{row['invoice_no']}.pdf"
        pdf_path = os.path.join(OUTPUT_DIR, pdf_name)
        total = generate_pdf_invoice(row, pdf_path)
        print(f"Generated {pdf_path}  (Total: {CURRENCY_SYMBOL} {total:,.2f})")

        if SEND_EMAILS:
            try:
                email_invoice(row["client_email"], row["client_name"], row["invoice_no"], pdf_path)
                print(f"  -> emailed to {row['client_email']}")
            except Exception as e:
                print(f"  -> EMAIL FAILED for {row['client_email']}: {e}")

        summary_rows.append({
            "invoice_no": row["invoice_no"],
            "client_name": row["client_name"],
            "total_amount": round(total, 2),
            "due_date": row["due_date"],
            "pdf_file": pdf_path,
        })

    summary_df = pd.DataFrame(summary_rows)
    summary_df.to_excel(SUMMARY_FILE, index=False)
    print(f"\nDone. {len(summary_rows)} invoices generated in '{OUTPUT_DIR}/'.")
    print(f"Summary report saved to '{SUMMARY_FILE}'.")


if __name__ == "__main__":
    main()
