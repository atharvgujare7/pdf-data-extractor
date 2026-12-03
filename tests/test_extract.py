from decimal import Decimal
from pathlib import Path

import pandas as pd
import pytest

from extract import extract_pdf, parse_fields, parse_items, to_excel, to_iso_date

SAMPLES = Path(__file__).parent.parent / "sample_pdfs"


@pytest.mark.parametrize("raw, iso", [
    ("14/11/2026", "2026-11-14"),
    ("2026-11-01", "2026-11-01"),
    ("28 Nov 2026", "2026-11-28"),
    ("02.12.2026", "2026-12-02"),
    ("someday", None),
])
def test_to_iso_date(raw, iso):
    assert to_iso_date(raw) == iso


def test_parse_fields_different_labels():
    text = """Some Vendor Ltd
GSTIN: 27AABCA1234F1Z5
TAX INVOICE
Invoice # AB-12/26
Date 2026-01-31
Billed to: Client Co
Subtotal: Rs. 1,000.00
CGST 9% + SGST 9%: Rs. 180.00
Total Amount: ₹ 1,180.00"""
    f = parse_fields(text)
    assert f["vendor"] == "Some Vendor Ltd"
    assert f["gstin"] == "27AABCA1234F1Z5"
    assert f["invoice_number"] == "AB-12/26"
    assert f["invoice_date"] == "2026-01-31"
    assert f["bill_to"] == "Client Co"
    assert f["subtotal"] == Decimal("1000.00")
    assert f["tax"] == Decimal("180.00")          # not confused with the GSTIN line
    assert f["total"] == Decimal("1180.00")


def test_parse_items_text_fallback():
    text = "Description Qty Rate Amount\nWidget large 3 100.00 300.00\nService fee 1 1,250.00 1,250.00"
    items = parse_items([], text)
    assert [i["description"] for i in items] == ["Widget large", "Service fee"]
    assert items[1]["amount"] == Decimal("1250.00")


@pytest.mark.parametrize("name, number, total, n_items", [
    ("acme_supplies_INV-1042.pdf", "INV-1042", "10322.64", 3),
    ("brightcloud_BC-2026-311.pdf", "BC-2026-311", "5187.28", 4),
    ("green_leaf_GL-77.pdf", "GL-77", "30870.00", 3),
])
def test_sample_pdfs_extract_cleanly(name, number, total, n_items):
    inv = extract_pdf(SAMPLES / name)
    assert inv.problems == []
    assert inv.fields["invoice_number"] == number
    assert inv.fields["total"] == Decimal(total)
    assert len(inv.items) == n_items


def test_wrong_total_is_flagged():
    inv = extract_pdf(SAMPLES / "quickfix_repairs_QR-509.pdf")
    assert inv.fields["invoice_date"] == "2026-12-02"
    assert any("but total says 4950.00" in p for p in inv.problems)


def test_unreadable_file_is_reported(tmp_path):
    bad = tmp_path / "broken.pdf"
    bad.write_bytes(b"not a pdf")
    inv = extract_pdf(bad)
    assert inv.problems and "could not open" in inv.problems[0]


def test_excel_output(tmp_path):
    invoices = [extract_pdf(p) for p in sorted(SAMPLES.glob("*.pdf"))]
    out = to_excel(invoices, tmp_path / "out.xlsx")
    xl = pd.ExcelFile(out)
    assert xl.sheet_names == ["Invoices", "Line items", "Needs review"]
    head = pd.read_excel(out, sheet_name="Invoices")
    assert list(head["status"]) == ["OK", "OK", "OK", "CHECK"]
    assert len(pd.read_excel(out, sheet_name="Line items")) == 12
