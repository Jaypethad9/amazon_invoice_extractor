import re
from datetime import datetime
from decimal import Decimal
from io import BytesIO
from threading import Lock

import fitz
from PIL import Image

# PyMuPDF document access must not overlap across Django request threads.
pdf_lock = Lock()
MAX_PAGES = 100
MAX_PREVIEW_EDGE = 2200
INVOICE_NUMBER = r"Invoice Number\s*:\s*([\w/-]+)"
MONEY = r"₹\s*([\d,]+\.\d{2})"


def amount(value):
    return Decimal(value.replace(",", ""))


def find_invoice_page(doc, data):
    # A manually corrected invoice number may no longer match the original PDF.
    fallback = 1
    for candidate in doc:
        text = candidate.get_text()
        match = re.search(INVOICE_NUMBER, text, re.IGNORECASE)
        if not match:
            continue
        if match[1].casefold() == data["number"].casefold():
            return candidate.number + 1
        if data.get("order") and data["order"] in text:
            fallback = candidate.number + 1
    return fallback


def render_page(file, data, requested, *, webp=False, width=None):
    with pdf_lock, fitz.open(stream=file.read(), filetype="pdf") as doc:
        page = find_invoice_page(doc, data) if requested is None else int(requested)
        if not 1 <= page <= len(doc):
            raise ValueError
        source = doc[page - 1]
        scale = MAX_PREVIEW_EDGE / max(source.rect.width, source.rect.height, 1)
        if width is not None:
            scale = min(scale, max(800, min(int(width), 1600)) / max(1, source.rect.width))
        pixels = source.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        if not webp:
            return pixels.tobytes("png"), page, len(doc)
        image = Image.frombytes("RGB", (pixels.width, pixels.height), pixels.samples)
        count = len(doc)
    output = BytesIO()
    image.save(output, format="WEBP", lossless=True, method=0)
    return output.getvalue(), page, count


def extract(file):
    with pdf_lock, fitz.open(stream=file.read(), filetype="pdf") as doc:
        if doc.needs_pass or len(doc) > MAX_PAGES:
            raise ValueError
        pages = [page.get_text() for page in doc]
    rows = []
    for text in pages:
        invoice = parse_invoice_page(text)
        if invoice is not None:
            rows.append(invoice)
    if not rows:
        raise ValueError("No invoices found")
    return rows


def parse_invoice_page(text):
    """Return one invoice, skipping non-invoice pages in combined PDFs."""

    def field(pattern):
        match = re.search(pattern, text, re.IGNORECASE)
        return " ".join(match[1].split()) if match else ""

    number = field(INVOICE_NUMBER)
    if not number:
        if "Invoice Number" in text or "TOTAL:" in text or not text.strip():
            raise ValueError("Incomplete invoice page")
        return None
    date = field(r"Order Date\s*:\s*([\d.]+)")
    month = datetime.strptime(date, "%d.%m.%Y").strftime("%B")
    totals = re.search(r"TOTAL:\s*" + MONEY + r"\s*" + MONEY, text)
    if not totals:
        raise ValueError("Missing invoice totals")
    tax, total = map(amount, totals.groups())
    parts = dict.fromkeys(["IGST", "CGST", "SGST"], Decimal("0.00"))
    rates = []
    for rate, kind, value in re.findall(r"([\d.]+%)\s*([ICS]GST)\s*" + MONEY, text):
        parts[kind] += amount(value)
        rates.append(rate + " " + kind)
    if sum(parts.values()) != tax:
        raise ValueError("GST components do not match the printed tax")
    billing = field(
        r"Billing Address\s*:\s*([\s\S]+?)(?=GST Registration|State/UT|Shipping Address)"
    )
    return dict(
        number=number,
        month=month,
        date=date,
        issued=field(r"Invoice Date\s*:\s*([\d.]+)"),
        order=field(r"Order Number\s*:\s*([\d-]+)"),
        seller=field(r"Sold By\s*:\s*([^\n]+)"),
        gst=field(r"GST Registration No\s*:\s*(\w{15})"),
        buyer=field(r"Billing Address[\s\S]*?GST Registration No\s*:\s*(\w{15})"),
        billing=billing,
        description=field(r"Total\s*Amount\s*1\s*([\s\S]*?)(?=\||HSN:|₹)"),
        rates=", ".join(dict.fromkeys(rates)),
        net=str(total - tax),
        tax=str(tax),
        **{k: str(v) for k, v in parts.items()},
        total=str(total),
    )
