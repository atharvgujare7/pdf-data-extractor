"""Create 3 sample invoice PDFs with different layouts (all data is fictional)."""
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

OUT = Path(__file__).parent / "sample_pdfs"
ss = getSampleStyleSheet()

INVOICES = [
    {
        "file": "acme_supplies_INV-1042.pdf",
        "header": ["ACME Office Supplies Pvt Ltd", "GSTIN: 27AABCA1234F1Z5", "Pune, Maharashtra"],
        "meta": [("Invoice No:", "INV-1042"), ("Invoice Date:", "14/11/2026"), ("Due Date:", "14/12/2026")],
        "bill_to": "Bill To: Sharma Traders, Mumbai",
        "items": [("A4 Paper Ream (500 sheets)", 20, 260.00), ("Ball Pens (box of 50)", 5, 350.00),
                  ("Stapler Heavy Duty", 2, 899.00)],
        "tax_label": "GST 18%", "tax_rate": 0.18,
    },
    {
        "file": "brightcloud_BC-2026-311.pdf",
        "header": ["BrightCloud Hosting LLP", "GSTIN: 29AAKFB5678K1Z2", "Bengaluru, Karnataka"],
        "meta": [("Invoice #", "BC-2026-311"), ("Date", "2026-11-01"), ("Payment Terms", "Net 15")],
        "bill_to": "Billed to: Patel Design Studio, Ahmedabad",
        "items": [("VPS 4GB - November", 1, 1499.00), ("Managed Backups", 1, 399.00),
                  ("Domain renewal .in", 2, 649.00), ("SSL Certificate", 1, 1200.00)],
        "tax_label": "IGST @ 18%", "tax_rate": 0.18,
    },
    {
        "file": "green_leaf_GL-77.pdf",
        "header": ["Green Leaf Catering", "Jaipur, Rajasthan"],
        "meta": [("Bill Number:", "GL-77"), ("Bill Date:", "28 Nov 2026")],
        "bill_to": "Customer: Verma & Sons Events",
        "items": [("Veg Thali", 120, 180.00), ("Masala Chai", 150, 20.00), ("Gulab Jamun (2 pcs)", 120, 40.00)],
        "tax_label": "GST 5%", "tax_rate": 0.05,
    },
    {   # deliberately wrong: total typed by hand and doesn't match, to show "Needs review"
        "file": "quickfix_repairs_QR-509.pdf",
        "header": ["QuickFix Repairs", "GSTIN: 07AAQFQ4321M1Z9", "New Delhi"],
        "meta": [("Invoice No:", "QR-509"), ("Invoice Date:", "02.12.2026")],
        "bill_to": "Bill To: Singh Electronics, Lucknow",
        "items": [("AC service visit", 3, 499.00), ("Gas refill R32", 1, 2500.00)],
        "tax_label": "GST 18%", "tax_rate": 0.18, "total_override": 4950.00,
    },
]


def money(x: float) -> str:
    return f"{x:,.2f}"


def build(inv: dict) -> None:
    doc = SimpleDocTemplate(str(OUT / inv["file"]), pagesize=A4, topMargin=40)
    story = [Paragraph(f"<b>{inv['header'][0]}</b>", ss["Title"])]
    story += [Paragraph(line, ss["Normal"]) for line in inv["header"][1:]]
    story += [Spacer(1, 14), Paragraph("<b>TAX INVOICE</b>", ss["Heading2"])]
    story += [Paragraph(f"{k} {v}", ss["Normal"]) for k, v in inv["meta"]]
    story += [Spacer(1, 8), Paragraph(inv["bill_to"], ss["Normal"]), Spacer(1, 14)]

    rows = [["Description", "Qty", "Rate", "Amount"]]
    subtotal = 0.0
    for desc, qty, rate in inv["items"]:
        amt = qty * rate
        subtotal += amt
        rows.append([desc, str(qty), money(rate), money(amt)])
    tax = round(subtotal * inv["tax_rate"], 2)
    t = Table(rows, colWidths=[250, 50, 90, 100])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f4e79")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
    ]))
    story += [t, Spacer(1, 12)]
    for label, val in (("Subtotal:", subtotal), (f"{inv['tax_label']}:", tax), ("Grand Total:", inv.get("total_override", subtotal + tax))):
        story.append(Paragraph(f"<para align='right'>{label} Rs. {money(val)}</para>", ss["Normal"]))
    story += [Spacer(1, 20), Paragraph("Thank you for your business.", ss["Italic"])]
    doc.build(story)


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    for inv in INVOICES:
        build(inv)
        print("created", OUT / inv["file"])
