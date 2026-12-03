# PDF Invoice Data Extractor: PDFs → Excel, with Totals Checked

![tests](https://github.com/atharvgujare7/pdf-data-extractor/actions/workflows/tests.yml/badge.svg)
![python](https://img.shields.io/badge/python-3.10%2B-blue)
![license](https://img.shields.io/badge/license-MIT-green)

Point this tool at a folder of PDF invoices or bills. You get **one Excel file** with the header fields of every invoice, all the line items, and a list of invoices whose numbers **don't add up**.

> **Business use case:** accounts teams retype dozens of supplier invoices into Excel or Tally every month, and typing mistakes slip through. This tool reads them in seconds and checks the maths, so a person only looks at the invoices marked **CHECK**.

| Input: a PDF invoice | Output: one Excel workbook |
|---|---|
| ![Sample invoice](docs/sample-invoice.png) | ![Excel output](docs/excel-output.png) |

## What it extracts
- **Header fields:** vendor, GSTIN, invoice number, invoice date, due date, bill-to, subtotal, tax (with its label, such as `GST 18%` or `IGST @ 18%`) and grand total
- **Line items:** description, qty, rate and amount, read from the PDF table, or from text lines when there is no table
- **Different layouts:** `Invoice No:`, `Invoice #`, `Bill Number:`, and dates like `14/11/2026`, `2026-11-01`, `28 Nov 2026` and `02.12.2026` are all handled. Dates are saved in ISO format.

## What it checks
Money is handled with `Decimal`, so there are no rounding errors. An invoice gets the status **CHECK** when:
- the line items don't add up to the subtotal
- a line's qty × rate is not equal to its amount
- subtotal + tax is not equal to the grand total
- the invoice number, date or total is missing
- the PDF is a scanned image with no text layer, or can't be opened

## Quick start
```bash
git clone https://github.com/atharvgujare7/pdf-data-extractor.git
cd pdf-data-extractor
pip install -r requirements.txt
python extract.py sample_pdfs/
```
Output:
```
OK    acme_supplies_INV-1042.pdf         INV-1042      2026-11-14    10322.64
OK    brightcloud_BC-2026-311.pdf        BC-2026-311   2026-11-01     5187.28
OK    green_leaf_GL-77.pdf               GL-77         2026-11-28    30870.00
CHECK quickfix_repairs_QR-509.pdf        QR-509        2026-12-02     4950.00
      ↳ subtotal + tax = 4716.46, but total says 4950.00

Saved output/invoices.xlsx
```
The 4 sample PDFs are fictional and were made with `make_sample_pdfs.py`. One of them has a deliberately wrong total, to show the check working.

To use it on your own files: `python extract.py path/to/invoices/ --out output/november.xlsx`

## Excel workbook
| Sheet | Contents |
|---|---|
| **Invoices** | One row per PDF with every header field and an OK/CHECK status |
| **Line items** | Every line from every invoice, linked by file and invoice number, ready for a pivot table |
| **Needs review** | Exactly what is wrong with each CHECK invoice |

## Adding a new invoice layout
All field rules are in the `PATTERNS` dictionary at the top of `extract.py`. If a vendor writes `Ref No.` instead of `Invoice No`, add one regex to the list and add a test.

## Tests
```bash
pytest -q
```
13 tests cover date formats, label variants, the text fallback for line items, every sample PDF, the wrong-total case, broken files and the Excel output. They run on every push with GitHub Actions.

## Need this for your documents?
I build extractors for invoices, bank statements, purchase orders, payslips and forms. I can add OCR for scanned PDFs and send the output to Excel, Google Sheets, a database or Tally-ready CSV. [Get in touch via my GitHub profile](https://github.com/atharvgujare7).

## License
MIT
