"""Extract invoice fields and line items from PDFs into one Excel file.

Usage:
    python extract.py sample_pdfs/
    python extract.py invoices/ --out output/invoices.xlsx
"""
from __future__ import annotations

import argparse
import re
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd
import pdfplumber

# Several label spellings per field, because every vendor words their invoice differently.
# Add patterns here to support a new layout.
PATTERNS: dict[str, list[str]] = {
    "invoice_number": [
        r"(?:invoice|bill|inv)\s*(?:no\.?|number|#)\s*:?\s*([A-Z0-9][A-Z0-9\-/]+)",
    ],
    "invoice_date": [
        r"(?:invoice|bill)\s*date\s*:?\s*([0-9]{1,4}[\-/. ][0-9A-Za-z]{1,9}[\-/. ][0-9]{2,4})",
        r"^date\s*:?\s*([0-9]{1,4}[\-/. ][0-9A-Za-z]{1,9}[\-/. ][0-9]{2,4})",
    ],
    "due_date": [r"due\s*date\s*:?\s*([0-9]{1,4}[\-/. ][0-9A-Za-z]{1,9}[\-/. ][0-9]{2,4})"],
    "gstin": [r"GSTIN\s*:?\s*([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][0-9A-Z]Z[0-9A-Z])"],
    "bill_to": [r"(?:bill(?:ed)?\s*to|customer)\s*:?\s*(.+)"],
    "subtotal": [r"sub\s*-?\s*total\s*:?\s*(?:rs\.?|inr|₹)?\s*([\d,]+\.?\d*)"],
    "tax": [r"((?:[CSI]?GST(?!IN)|VAT|tax)[^:\n]*?):\s*(?:rs\.?|inr|₹)?\s*([\d,]+\.?\d*)"],
    "total": [
        r"(?:grand\s*total|total\s*amount|amount\s*due|total\s*payable)\s*:?\s*(?:rs\.?|inr|₹)?\s*([\d,]+\.?\d*)",
    ],
}
REQUIRED = ["invoice_number", "invoice_date", "total"]
MONEY_FIELDS = ["subtotal", "tax", "total"]


def to_decimal(s: str | None) -> Decimal | None:
    if s is None:
        return None
    try:
        return Decimal(str(s).replace(",", "").strip())
    except InvalidOperation:
        return None


def to_iso_date(s: str | None) -> str | None:
    if not s:
        return None
    s = s.strip()
    ts = pd.to_datetime(s, errors="coerce", dayfirst=not re.match(r"^\d{4}", s))
    return None if pd.isna(ts) else ts.strftime("%Y-%m-%d")


@dataclass
class Invoice:
    file: str
    fields: dict = field(default_factory=dict)
    items: list[dict] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)


def parse_fields(text: str) -> dict:
    out: dict = {"vendor": next((ln.strip() for ln in text.splitlines() if ln.strip()), None)}
    for name, pats in PATTERNS.items():
        for pat in pats:
            m = re.search(pat, text, re.IGNORECASE | re.MULTILINE)
            if not m:
                continue
            if name == "tax":
                out["tax_label"] = m.group(1).strip()
                out["tax"] = m.group(2)
            else:
                out[name] = m.group(1).strip()
            break
    for f in MONEY_FIELDS:
        out[f] = to_decimal(out.get(f))
    for f in ("invoice_date", "due_date"):
        if out.get(f):
            out[f] = to_iso_date(out[f]) or out[f]
    return out


ITEM_LINE = re.compile(r"^(?P<desc>.+?)\s+(?P<qty>\d+(?:\.\d+)?)\s+(?P<rate>[\d,]+\.\d{2})\s+(?P<amount>[\d,]+\.\d{2})$")


def parse_items(page_tables: list, text: str) -> list[dict]:
    """Prefer real PDF tables; fall back to 'desc qty rate amount' text lines."""
    items = []
    for table in page_tables:
        if not table or len(table[0]) < 3:
            continue
        header = [str(h or "").strip().lower() for h in table[0]]
        if not any("desc" in h or "item" in h for h in header):
            continue
        idx = {k: next((i for i, h in enumerate(header) if any(w in h for w in words)), None)
               for k, words in {"description": ("desc", "item"), "qty": ("qty", "quantity"),
                                "rate": ("rate", "price", "unit"), "amount": ("amount", "total")}.items()}
        for row in table[1:]:
            get = lambda k: row[idx[k]] if idx[k] is not None and idx[k] < len(row) else None  # noqa: E731
            if not get("description"):
                continue
            items.append({"description": get("description").strip(), "qty": to_decimal(get("qty")),
                          "rate": to_decimal(get("rate")), "amount": to_decimal(get("amount"))})
    if items:
        return items
    for line in text.splitlines():
        m = ITEM_LINE.match(line.strip())
        if m:
            items.append({"description": m["desc"], "qty": to_decimal(m["qty"]),
                          "rate": to_decimal(m["rate"]), "amount": to_decimal(m["amount"])})
    return items


def validate(inv: Invoice) -> None:
    f = inv.fields
    for name in REQUIRED:
        if not f.get(name):
            inv.problems.append(f"missing {name}")
    if f.get("invoice_date") and not re.match(r"^\d{4}-\d{2}-\d{2}$", str(f["invoice_date"])):
        inv.problems.append(f"unreadable date '{f['invoice_date']}'")
    if inv.items and f.get("subtotal") is not None:
        items_sum = sum((i["amount"] or 0) for i in inv.items)
        if items_sum != f["subtotal"]:
            inv.problems.append(f"line items add up to {items_sum}, but subtotal says {f['subtotal']}")
    for i in inv.items:
        if None not in (i["qty"], i["rate"], i["amount"]) and i["qty"] * i["rate"] != i["amount"]:
            inv.problems.append(f"'{i['description']}': {i['qty']} × {i['rate']} ≠ {i['amount']}")
    if None not in (f.get("subtotal"), f.get("tax"), f.get("total")):
        if f["subtotal"] + f["tax"] != f["total"]:
            inv.problems.append(f"subtotal + tax = {f['subtotal'] + f['tax']}, but total says {f['total']}")
    if not inv.items:
        inv.problems.append("no line items found")


def extract_pdf(path: Path) -> Invoice:
    inv = Invoice(file=path.name)
    try:
        with pdfplumber.open(path) as pdf:
            text = "\n".join(p.extract_text() or "" for p in pdf.pages)
            tables = [t for p in pdf.pages for t in p.extract_tables()]
    except Exception as e:
        inv.problems.append(f"could not open PDF ({e.__class__.__name__})")
        return inv
    if not text.strip():
        inv.problems.append("no text layer: scanned PDF, needs OCR")
        return inv
    inv.fields = parse_fields(text)
    inv.items = parse_items(tables, text)
    validate(inv)
    return inv


def to_excel(invoices: list[Invoice], out: Path) -> Path:
    cols = ["file", "vendor", "gstin", "invoice_number", "invoice_date", "due_date", "bill_to",
            "subtotal", "tax_label", "tax", "total", "line_items", "status"]
    head = pd.DataFrame([{**inv.fields, "file": inv.file, "line_items": len(inv.items),
                          "status": "OK" if not inv.problems else "CHECK"} for inv in invoices],
                        columns=cols)
    items = pd.DataFrame([{"file": inv.file, "invoice_number": inv.fields.get("invoice_number"), **it}
                          for inv in invoices for it in inv.items],
                         columns=["file", "invoice_number", "description", "qty", "rate", "amount"])
    review = pd.DataFrame([{"file": inv.file, "problem": p} for inv in invoices for p in inv.problems],
                          columns=["file", "problem"])
    for df in (head, items):  # Decimal -> float for Excel
        for c in ("subtotal", "tax", "total", "qty", "rate", "amount"):
            if c in df:
                df[c] = pd.to_numeric(df[c].astype(object), errors="coerce")
    out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        head.to_excel(xw, sheet_name="Invoices", index=False)
        items.to_excel(xw, sheet_name="Line items", index=False)
        review.to_excel(xw, sheet_name="Needs review", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 45)
                if ws.cell(1, col[0].column).value in ("subtotal", "tax", "total", "rate", "amount"):
                    for c in col[1:]:
                        c.number_format = "#,##0.00"
    return out


def main(argv=None) -> None:
    ap = argparse.ArgumentParser(description="Extract invoice data from PDFs into Excel.")
    ap.add_argument("input", type=Path, help="a PDF file or a folder of PDFs")
    ap.add_argument("--out", type=Path, default=Path("output/invoices.xlsx"))
    a = ap.parse_args(argv)
    pdfs = sorted(a.input.glob("*.pdf")) if a.input.is_dir() else [a.input]
    if not pdfs:
        raise SystemExit(f"No PDFs found in {a.input}")
    invoices = [extract_pdf(p) for p in pdfs]
    for inv in invoices:
        f = inv.fields
        status = "OK   " if not inv.problems else "CHECK"
        print(f"{status} {inv.file:<34} {str(f.get('invoice_number') or '-'):<13} "
              f"{str(f.get('invoice_date') or '-'):<11} {str(f.get('total') or '-'):>10}")
        for p in inv.problems:
            print(f"      ↳ {p}")
    print(f"\nSaved {to_excel(invoices, a.out)}")


if __name__ == "__main__":
    main()
