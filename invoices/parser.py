import re
from io import BytesIO
from PIL import Image
from datetime import datetime
from decimal import Decimal
from threading import Lock

import fitz

pdf_lock = Lock()
money = r"₹\s*([\d,]+\.\d{2})"


def amount(value):
    return Decimal(value.replace(",", ""))


def render_page(file, data, requested, *, webp=False, width=None):
    with pdf_lock, fitz.open(stream=file.read(), filetype="pdf") as doc:
        if requested is None:
            page = 1
            for candidate in doc:
                text = candidate.get_text()
                match = re.search(r"Invoice Number\s*:\s*([\w/-]+)", text, re.I)
                if match and match[1].casefold() == data["number"].casefold():
                    page = candidate.number + 1
                    break
                if data.get("order") and data["order"] in text and match:
                    page = candidate.number + 1
        else:
            page = int(requested)
        if not 1 <= page <= len(doc):
            raise ValueError
        source = doc[page - 1]
        scale = 2200 / max(source.rect.width, source.rect.height, 1)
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
        if doc.needs_pass or len(doc) > 100:
            raise ValueError
        pages = [page.get_text() for page in doc]
    rows = []
    for text in pages:
        def field(pattern):
            match = re.search(pattern, text, re.I)
            return " ".join(match[1].split()) if match else ""

        number = field(r"Invoice Number\s*:\s*([\w/-]+)")
        if not number:
            if "Invoice Number" in text or "TOTAL:" in text or not text.strip():
                raise ValueError
            continue
        date = field(r"Order Date\s*:\s*([\d.]+)")
        month = datetime.strptime(date, "%d.%m.%Y").strftime("%B")
        totals = re.search(r"TOTAL:\s*" + money + r"\s*" + money, text)
        if not totals:
            raise ValueError
        tax, total = map(amount, totals.groups())
        parts = dict.fromkeys(["IGST", "CGST", "SGST"], Decimal("0.00"))
        rates = []
        for rate, kind, value in re.findall(r"([\d.]+%)\s*([ICS]GST)\s*" + money, text):
            parts[kind] += amount(value)
            rates.append(rate + " " + kind)
        if sum(parts.values()) != tax:
            raise ValueError
        billing = field(r"Billing Address\s*:\s*([\s\S]+?)(?=GST Registration|State/UT|Shipping Address)")
        rows.append(dict(number=number, month=month, date=date,
                         issued=field(r"Invoice Date\s*:\s*([\d.]+)"),
                         order=field(r"Order Number\s*:\s*([\d-]+)"),
                         seller=field(r"Sold By\s*:\s*([^\n]+)"),
                         gst=field(r"GST Registration No\s*:\s*(\w{15})"),
                         buyer=field(r"Billing Address[\s\S]*?GST Registration No\s*:\s*(\w{15})"),
                         billing=billing,
                         description=field(r"Total\s*Amount\s*1\s*([\s\S]*?)(?=\||HSN:|₹)"),
                         rates=", ".join(dict.fromkeys(rates)), net=str(total-tax),
                         tax=str(tax), **{k:str(v) for k,v in parts.items()}, total=str(total)))
    if not rows:
        raise ValueError
    return rows
