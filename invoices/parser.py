import re
from pathlib import Path

from datetime import datetime
from decimal import Decimal
from io import BytesIO
from threading import Lock

from PIL import Image

from .ocr import (
    FORMATS,
    OCR_EDGE,
    RecognitionError,
    camera_page,
    check_zero_tax_total,
    document_area,
    normalize,
    registration,
    product_text,
    image_pages,
    MAX_PAGES,
    read_columns,
    recognize,
    recover_tax_row,
    read_grid,
)

# PyMuPDF document access must not overlap across Django request threads.
pdf_lock = Lock()
MAX_PREVIEW_EDGE = 2200
INVOICE_NUMBER = r"\bInvoice\s*(?:Number\b|No\b\.?|#)\s*[:#-]?\s*([\w/-]+)"
MONEY = r"(?:\u20b9|INR|Rs\.?)\s*([\d,]+\.\d{2})"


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
    suffix = Path(getattr(file, "name", "")).suffix.lower()
    if suffix in FORMATS:
        page = 1 if requested is None else int(requested)
        image, page, count = next(image_pages(file.read(), suffix, page))
        edge = min(1600, max(800, int(width))) if width is not None else MAX_PREVIEW_EDGE
        image.thumbnail((edge, edge))
        output = BytesIO()
        image.save(output, format="WEBP" if webp else "PNG", lossless=True)
        return output.getvalue(), page, count
    import pymupdf as fitz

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


def is_invoice_footer(page, text):
    """Recognize Amazon continuation pages with only small decorative images."""
    import pymupdf as fitz

    if not re.search(r"\bPage\s+(?:[2-9]|\d{2,})\s+of\s+\d+\b", text, re.I):
        return False
    if "this invoice is not a demand for payment" not in text.lower():
        return False
    if re.search(r"invoice\s*(?:number|no\b|#)|order\s+number|total\b|billing address|\ufffd", text, re.I):
        return False
    # A scanned invoice can share the same footer, including multiple image tiles.
    area = sum(fitz.Rect(info["bbox"]).get_area() for info in page.get_image_info())
    return area < page.rect.get_area() * 0.1


def finish(steps):
    """Run a progress generator synchronously and return its final result."""
    while True:
        try:
            next(steps)
        except StopIteration as done:
            return done.value


def extract(file, lookup=None):
    return finish(extraction_steps(file, lookup))


class BrowserPages(Exception):
    """Defer a PDF until the browser has attempted its image-only pages."""


def extraction_steps(file, lookup=None, *, defer_ocr=False, browser_pages=None):
    suffix = Path(getattr(file, "name", "")).suffix.lower()
    content = file.read()
    with pdf_lock:
        if suffix in FORMATS:
            if lookup and (cached := lookup(content)):
                return cached
            if browser_pages and FORMATS[suffix] != "TIFF":
                candidate = browser_row(browser_pages, 1)
                if candidate:
                    for _ in image_pages(content, suffix, validate_only=True):
                        pass
                    return [candidate]
            return [
                browser_row(browser_pages, page, image) or read_scan(image, page)
                for image, page, _ in image_pages(content, suffix)
            ]
        import pymupdf as fitz

        try:
            doc = fitz.open(stream=content, filetype="pdf")
        except fitz.mupdf.FzErrorBase as exc:
            raise ValueError("Unreadable PDF") from exc
    try:
        with pdf_lock:
            count = len(doc)
            if not doc.is_pdf or doc.needs_pass or count > MAX_PAGES:
                raise ValueError("Unsupported PDF")
        rows = []
        pending = []
        for index in range(count):
            # Never hold the PyMuPDF lock while waiting for a network write.
            yield index, count
            with pdf_lock:
                page = doc[index]
                text = page.get_text()
                try:
                    invoice = parse_invoice_page(text)
                except ValueError:
                    invoice = None
                if invoice is not None:
                    rows.append(invoice)
                    continue
                if (rows or pending) and is_invoice_footer(page, text):
                    continue
                # Text-only packing slips are common in multi-invoice PDFs.
                if (
                    text.strip()
                    and not re.search(r"invoice\s*(?:number|no\b|#)|total\s*:|\ufffd", text, re.I)
                    and not page.get_image_info()
                ):
                    continue
                if lookup:
                    cached = lookup(content)
                    if cached:
                        return cached
                    lookup = None
                if defer_ocr:
                    pending.append(index + 1)
                    continue
                candidate = browser_row(browser_pages, index + 1)
                if candidate:
                    rows.append(candidate)
                    continue
                scale = min(220 / 72, OCR_EDGE / max(page.rect.width, page.rect.height, 1))
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csGRAY)
                image = Image.frombytes("L", (pix.width, pix.height), pix.samples)
                row = browser_row(browser_pages, index + 1, image) or read_scan(
                    image, page.number + 1, allow_insert=True
                )
                if row:
                    rows.append(row)
    finally:
        with pdf_lock:
            doc.close()
    if pending:
        raise BrowserPages(pending)
    if not rows:
        raise ValueError("No invoices found")
    yield count, count
    return rows


def browser_row(pages, page, image=None):
    """Accept OCR text only after the same invoice and tax checks as server OCR."""
    if not isinstance(pages, dict):
        return None
    raw = pages.get(str(page))
    anchors = {}
    if isinstance(raw, dict):
        positions = raw.get("positions")
        if image is not None and isinstance(positions, dict):
            for key in ("sold", "shipping", "order"):
                value = positions.get(key)
                if type(value) in (int, float) and 0 < value < 1:
                    anchors[key] = round(value * image.height)
        raw = raw.get("text")
    if not isinstance(raw, str) or not 0 < len(raw) <= 12000:
        return None
    if any(ord(c) < 32 and c not in "\n\r\t" for c in raw):
        return None
    try:
        try:
            row = parse_invoice_page(normalize(raw))
        except ValueError:
            if "order" not in anchors:
                return None
            # Keep the browser header and retry just the monetary cells.
            row = parse_invoice_page(read_grid(image, anchors, raw))
        if not row or not row["date"]:
            return None
        if not re.fullmatch(r"\d{3}-\d{7}-\d{7}", row["order"]):
            return None
        if len(row["number"]) > 64 or len(row["seller"]) > 200:
            return None
        validate_scan(row, raw, page)
        seller, _, billing = re.split(r"(?i)(billing\s+address)", raw, maxsplit=1)
        row["gst"] = registration(seller)
        billing = re.split(r"(?i)shipping\s+address|order\s+number", billing)[0]
        row["buyer"] = registration(billing)
        product = re.search(r"(?m)^First product: (.{3,500})$", raw)
        if product:
            row["description"] = product[1]
        def missing_header():
            return (not all(row[k] for k in ("issued", "billing", "seller", "gst"))
                    or ("GST" in billing.upper() and not row["buyer"]))

        if missing_header() and "sold" in anchors and "order" in anchors:
            row.update(read_columns(image, anchors, known=row))
        elif not row["description"] and "HSN" in raw.upper() and "order" in anchors:
            row["description"] = product_text(image, anchors["order"])
        if missing_header() or (not row["description"] and "HSN" in raw.upper()):
            return None
        if row["gst"] == row["buyer"] or Decimal(row["total"]) <= 0:
            return None
        return row
    except (ValueError, ArithmeticError, OverflowError):
        return None


def read_scan(image, page, allow_insert=False):
    photo = camera_page(image) if image is not None else None
    if photo is not None:
        image = photo
    elif image is not None:
        image = document_area(image)
    # Downsampling a photographed screen reduces pixel patterns. Keep the
    # full-resolution page for small product text and as a fallback.
    def reduced():
        size = tuple(max(1, round(side * 0.82)) for side in image.size)
        return image.resize(size, Image.Resampling.LANCZOS)

    try:
        return parse_scan(reduced() if photo is not None else image, page, allow_insert, photo)
    except RecognitionError:
        raise
    except ValueError:
        return parse_scan(image if photo is not None else reduced(), page, allow_insert, photo)


def parse_scan(image, page, allow_insert, photo=None):
    anchors = {}
    raw = re.sub(r"(?i)\bOrider Number", "Order Number", recognize(image, anchors))
    try:
        text = normalize(recover_tax_row(image, anchors, raw))
        row = parse_invoice_page(text)
    except ValueError:
        row = parse_invoice_page(read_grid(image, anchors, raw))
    if row is None:
        if allow_insert and re.search(r"packing slip|delivery note", text, re.I):
            return None
        raise ValueError("No readable invoice")
    validate_scan(row, raw, page)
    row.update(read_columns(image, anchors, photo))
    if row["gst"] and row["gst"] == row["buyer"]:
        row["gst"] = ""
    return row


def validate_scan(row, raw, page):
    check_zero_tax_total(row, raw)
    if not row["rates"] and Decimal(row["tax"]) == 0:
        # The currency symbol can obscure a zero amount beside a legible rate.
        kinds = re.findall(r"(?<![\d.])0(?:\.0+)?\s*%\s*([ICS]GST)\b", raw.upper())
        row["rates"] = ", ".join(f"0% {kind}" for kind in dict.fromkeys(kinds))
    # A repeated OCR mistake can make the components agree with an impossible tax.
    rate = sum(Decimal(rate) for rate in re.findall(r"([\d.]+)%", row["rates"]))
    net = Decimal(row["net"])
    tax = Decimal(row["tax"])
    if net < 0 or tax > net * min(rate, Decimal(100)) / 100 + Decimal("0.10"):
        raise ValueError("Tax exceeds the printed rates")
    row["_ocr_page"] = page
    return row


def invoice_date(value):
    if not value:
        return ""
    value = re.sub(r"[-/]", ".", value)
    for fmt in ("%d.%m.%Y", "%Y.%m.%d", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.strptime(value, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    raise ValueError("Unrecognized invoice date")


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
    date_value = r"\s*:?\s*(\d{1,4}[./-]\d{1,2}[./-]\d{1,4}|\d{1,2}\s+[a-z]+\s+\d{4})"
    date = invoice_date(field(r"Order\s+Date" + date_value))
    month = datetime.strptime(date, "%d.%m.%Y").strftime("%B")
    totals = re.search(r"\bTOTAL\s*:\s*" + MONEY + r"\s*" + MONEY, text, re.I)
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
        r"Billing Address\s*:\s*([\s\S]+?)(?=GST Registration|GSTIN|State/UT|Shipping Address)"
    )
    return dict(
        number=number,
        month=month,
        date=date,
        issued=invoice_date(field(r"(?:Invoice\s+Date|Date of Issue|Issued On)" + date_value)),
        order=field(r"Order\s*(?:Number|No\.?|ID|#)\s*[:#]?\s*([\d-]+)"),
        seller=field(r"(?:Sold By|Supplier|Seller Name)\s*:\s*([^\n]+)"),
        gst=field(r"(?:GST Registration No\.?|GSTIN)\s*:\s*(\w{15})"),
        buyer=field(r"Billing Address[\s\S]*?(?:GST Registration No\.?|GSTIN)\s*:\s*(\w{15})"),
        billing=billing,
        description=field(r"Total\s*Amount\s*1\s*([\s\S]*?)(?=\||HSN:|₹)"),
        rates=", ".join(dict.fromkeys(rates)),
        net=str(total - tax),
        tax=str(tax),
        **{k: str(v) for k, v in parts.items()},
        total=str(total),
    )
