"""Offline Tesseract OCR using the engine shipped with PyMuPDF."""

import os
import re
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from statistics import median

from PIL import Image, ImageChops, ImageFilter, ImageOps

FORMATS = {
    ".png": "PNG",
    ".jfif": "JPEG",
    ".jpe": "JPEG",
    ".gif": "GIF",
    ".avif": "AVIF",
    ".heic": "HEIF",
    ".heif": "HEIF",
    ".jp2": "JPEG2000",
    ".j2k": "JPEG2000",
    ".apng": "PNG",
    ".ppm": "PPM",
    ".pgm": "PPM",
    ".pbm": "PPM",
    ".jpg": "JPEG",
    ".jpeg": "JPEG",
    ".webp": "WEBP",
    ".tif": "TIFF",
    ".tiff": "TIFF",
    ".bmp": "BMP",
}
MAX_PAGES = 100
MAX_PIXELS = 25_000_000
OCR_EDGE = 2600


class RecognitionError(ValueError):
    pass


def image_pages(content, extension, requested=None, *, validate_only=False):
    """Decode one frame at a time. Only TIFF treats frames as document pages."""
    fmt = FORMATS[extension]
    if fmt == "HEIF":
        from pillow_heif import register_heif_opener

        register_heif_opener(thumbnails=False, decode_threads=1)
    try:
        with Image.open(BytesIO(content), formats=[fmt]) as source:
            if fmt == "TIFF":
                count = source.n_frames
            elif getattr(source, "is_animated", False):
                raise RecognitionError("Upload a still image instead of an animation.")
            else:
                count = 1
            if count > MAX_PAGES:
                raise RecognitionError(f"Use up to {MAX_PAGES} TIFF pages per file.")
            if requested is not None and not 1 <= requested <= count:
                raise ValueError("Page unavailable")
            pages = [requested] if requested is not None else range(1, count + 1)
            for page in pages:
                source.seek(page - 1)
                if source.width * source.height > MAX_PIXELS:
                    raise RecognitionError("Use images up to 25 megapixels per page.")
                if fmt == "JPEG":
                    source.draft("RGB", (OCR_EDGE, OCR_EDGE))
                if validate_only:
                    # Decode even when browser text is complete to reject corrupt files.
                    source.load()
                    yield None, page, count
                    continue
                image = source.copy() if count > 1 else source
                image.thumbnail((OCR_EDGE, OCR_EDGE))
                image = ImageOps.exif_transpose(image)
                if image.has_transparency_data:
                    rgba = image.convert("RGBA")
                    image = Image.new("RGB", image.size, "white")
                    image.paste(rgba, mask=rgba.getchannel("A"))
                elif image.mode != "RGB":
                    image = image.convert("RGB")
                yield image, page, count
    except (OSError, Image.DecompressionBombError, SyntaxError, EOFError, RuntimeError) as exc:
        raise RecognitionError("Cannot read this image. Check its format and resolution.") from exc


def camera_page(image):
    """Rectify a bright, tilted page surrounded by a dark screen or desk."""
    gray = image if image.mode == "L" else image.convert("L")
    width, height = gray.size
    if min(gray.size) < 200:
        return None
    corners = ((0, 0), (width-1, 0), (0, height-1), (width-1, height-1))
    if sum(gray.getpixel(point) < 100 for point in corners) < 3:
        return None

    mask = gray.point(lambda p: 255 if p > 145 else 0)

    def borders(mask):
        # Sample the middle of each edge. Median slopes reject isolated
        # bright objects such as the cursor and the photo viewer's toolbar.
        width, height = mask.size
        samples = []
        run = bytes([255]) * max(4, width // 100)
        for i in range(20, 81, 2):
            y = i * height // 100
            line = mask.crop((0, y, width, y + 1)).tobytes()
            start, end = line.find(run), line.rfind(run) + len(run)
            if start >= 0 and end - start > width * .45:
                samples.append((y, start, end))
        if len(samples) < 18:
            return None

        def fit(k):
            slopes = [(v[k] - u[k]) / (v[0] - u[0]) for u in samples for v in samples
                      if v[0] - u[0] > height * .2]
            slope = median(slopes)
            offset = median(p[k] - slope * p[0] for p in samples)
            return slope, offset

        return fit(1), fit(2)

    sides = borders(mask)
    ends = borders(mask.transpose(Image.Transpose.TRANSPOSE))
    if not sides or not ends:
        return None
    tilt = max(abs(m) for m, _ in (*sides, *ends))
    if not .005 < tilt < .35:
        return None

    def corner(side, end):
        m, c = side
        n, d = end
        x = (m * d + c) / (1 - m * n)
        return x, n * x + d

    left, right = sides
    top, bottom = ends
    quad = (corner(left, top) + corner(left, bottom)
            + corner(right, bottom) + corner(right, top))
    if any(not 0 <= value <= gray.size[i % 2] for i, value in enumerate(quad)):
        return None
    x1, y1, x2, y2, x3, y3, x4, y4 = quad
    size = round((x3 + x4 - x1 - x2) / 2), round((y2 + y3 - y1 - y4) / 2)
    if size[0] < width * .4 or size[1] < height * .5:
        return None
    page = gray.transform(size, Image.Transform.QUAD, quad, Image.Resampling.BICUBIC)
    # Remove uneven illumination without blurring the text itself.
    background = page.filter(ImageFilter.BoxBlur(max(5, round(size[0] / 62))))
    return ImageChops.subtract(page, background, scale=.65, offset=250)


def document_area(image):
    """Exclude dark viewer margins without changing the saved original."""
    if image.width < 100 or image.height < 100:
        return image
    mask = image.convert("L").point(lambda value: 255 if value > 220 else 0)
    box = mask.getbbox()
    if box:
        left, top, right, bottom = box
        if (
            left + image.width - right > image.width * 0.05
            and right - left >= image.width * 0.4
            and bottom - top >= image.height * 0.5
        ):
            return image.crop(box)
    return image


def clear_table_lines(gray):
    """Remove long continuous dark rules without filtering short text strokes."""
    rule = re.compile(rb"[\x00-\xb0]{100,}")
    for _ in range(2):
        pixels = gray.tobytes()
        for y in range(gray.height):
            if rule.search(pixels, y * gray.width, (y + 1) * gray.width):
                gray.paste(255, (0, y, gray.width, y + 1))
        del pixels
        gray = gray.transpose(Image.Transpose.TRANSPOSE)
    return gray


def recognize(image, anchors=None, words=None):
    import pymupdf as fitz

    folder = Path(os.getenv("TESSDATA_PREFIX") or Path(__file__).resolve().parents[1] / ".tessdata")
    if not (folder / "eng.traineddata").is_file():
        raise RecognitionError("OCR is unavailable. The server needs the English Tesseract model.")
    gray = ImageOps.autocontrast(image.convert("L"))
    if max(gray.size) < 1600:
        gray = gray.resize((gray.width * 2, gray.height * 2), Image.Resampling.LANCZOS)
    gray = clear_table_lines(gray)
    # MuPDF's Tesseract bridge needs RGB samples on some platforms.
    pix = fitz.Pixmap(fitz.csRGB, gray.width, gray.height, gray.convert("RGB").tobytes(), False)
    pix.set_dpi(220, 220)
    searchable = pix.pdfocr_tobytes(language="eng", tessdata=str(folder.resolve()))
    with fitz.open(stream=searchable, filetype="pdf") as result:
        page = result[0]
        if words is not None:
            sx, sy = image.width / page.rect.width, image.height / page.rect.height
            for x, y, right, bottom, word, *_ in page.get_text("words"):
                words.append((word, (round(x * sx), round(y * sy), round(right * sx), round(bottom * sy))))
        if anchors is not None:
            for x, y, _, _, word, *_ in page.get_text("words"):
                word = word.lower().rstrip(":")
                if word == "orider":
                    word = "order"
                if word in {"sold", "order", "shipping", "total"}:
                    anchors.setdefault(word, round(y * image.height / page.rect.height))
        return page.get_text()


def amounts(value):
    """Tesseract sometimes attaches a digit-shaped currency glyph to a price."""
    raw = value.replace(",", "")
    choices = {Decimal(raw)}
    if len(raw.split(".")[0]) > 1:
        choices.add(Decimal(raw[1:]))
    return choices


def rupee_words(value):
    """Spell a whole-rupee candidate for comparison with the printed total."""
    small = (
        "zero one two three four five six seven eight nine ten eleven twelve "
        "thirteen fourteen fifteen sixteen seventeen eighteen nineteen"
    ).split()
    tens = "zero ten twenty thirty forty fifty sixty seventy eighty ninety".split()
    if value < 20:
        return small[value]
    for unit, name in (
        (10000000, "crore"),
        (100000, "lakh"),
        (1000, "thousand"),
        (100, "hundred"),
        (10, ""),
    ):
        if value >= unit:
            count, remainder = divmod(value, unit)
            prefix = rupee_words(count) + " " + name if name else tens[count]
            return prefix + (" " + rupee_words(remainder) if remainder else "")


def check_zero_tax_total(row, raw):
    """Zero GST cannot disambiguate a currency mark read as an extra digit."""
    if Decimal(row["tax"]) != 0:
        return
    total = Decimal(row["total"])
    if total != int(total):
        return
    match = re.search(r"(?i)amount in words\s*:\s*([a-z\s-]{1,150}?)\s+only\b", raw)
    if not match:
        return
    tokens = re.findall(r"[a-z]+", match[1].lower())
    words = " ".join(t for t in tokens if t not in {"and", "rupees", "rupee"})
    if words == rupee_words(int(total)):
        return
    for candidate in amounts(row["total"]):
        if words != rupee_words(int(candidate)):
            continue
        # Require the printed net and line total to independently confirm the value.
        items = re.split(r"(?i)\bTOTAL\s*:", raw)[0]
        prices = re.findall(r"(?<![\d,])\d[\d,]*\.\d{2}(?!\d)", items)
        if sum(Decimal(p.replace(",", "")) == candidate for p in prices) >= 2:
            row["net"] = row["total"] = f"{candidate:.2f}"
            return
    raise ValueError("Printed amount in words disagrees with the zero-tax total")


def reconcile_table(text):
    # Single-item tables print the same amounts twice. Only accept a unique
    # interpretation supported by the rate, components, net and both totals.
    price = r"(?<![\d.])(\d[\d,]{0,13}\.\d{2})(?![\d.])"
    rates = list(
        re.finditer(r"(\d{1,2}(?:\.\d+)?)\s*%\s*[|[]?\s*([ICS]GST)[^\d]{0,10}" + price, text)
    )
    if [m[2] for m in rates] not in (["IGST"], ["CGST", "SGST"], ["SGST", "CGST"]):
        return text
    before = re.findall(price, text[: rates[0].start()])
    tail = text[rates[0].end() :].rsplit("TOTAL:", 1)
    if not before or len(tail) != 2:
        return text
    line = re.findall(price, tail[0])
    totals = re.findall(price, tail[1])
    if len(line) < len(rates) or len(totals) < 2:
        return text
    candidates = []
    for net in amounts(before[-1]):
        components = []
        for match in rates:
            expected = net * Decimal(match[1]) / 100
            valid = [v for v in amounts(match[3]) if abs(v - expected) <= Decimal("0.01")]
            if len(valid) != 1:
                break
            components.append(valid[0])
        if len(components) != len(rates):
            continue
        tax = sum(components)
        total = net + tax
        if tax in amounts(totals[0]) and total in amounts(totals[1]) and total in amounts(line[0]):
            candidates.append((tax, total, components))
    if len(candidates) != 1:
        raise ValueError("Inconsistent scanned amounts")
    tax, total, components = candidates[0]
    header = text[: rates[0].start()]
    parts = [f"{m[1]}% {m[2]} \u20b9 {v:.2f}" for m, v in zip(rates, components)]
    return header + "\n" + "\n".join(parts) + f"\nTOTAL: \u20b9 {tax:.2f} \u20b9 {total:.2f}"


def paid_shipping(text):
    """Cross-check charged shipping using both line totals and amount in words."""
    lines = re.split(r"shipping\s+charges", text, flags=re.I)
    if len(lines) != 2 or "TOTAL:" not in lines[1]:
        return text
    shipping, footer = lines[1].rsplit("TOTAL:", 1)
    if "-" in shipping or not re.search(r"\d+%\s*[ICS]GST", shipping):
        return text
    money = r"(\d[\d,]*\.\d{2})"
    values = []
    for block in (lines[0], shipping):
        match = re.search(
            money + r"\s+[\d.]+%\s*[ICS]GST\D{0,8}" + money + r"\D{0,8}" + money, block
        )
        if not match:
            return text
        net, _, total = (Decimal(v.replace(",", "")) for v in match.groups())
        values.append((net, total))
    tax = sum(t - n for n, t in values)
    total = sum(t for n, t in values)
    printed = re.findall(money, footer)
    words = re.search(r"(?i)amount in words\s*:\s*([a-z\s-]+?)\s+only", footer)
    if (
        len(printed) >= 2
        and tax in amounts(printed[0])
        and total in amounts(printed[1])
        and total == int(total)
        and words
        and rupee_words(int(total)) == " ".join(re.findall("[a-z]+", words[1].lower()))
    ):
        return text.rsplit("TOTAL:", 1)[0] + f"TOTAL: \u20b9 {tax:.2f} \u20b9 {total:.2f}"
    return text


def normalize(text):
    text = re.sub(r"(?i)\b([ICS])\s*GST\b", lambda m: m[1].upper() + "GST", text)
    text = re.sub(r"(?im)^\s*TOTAL\s*:?", "TOTAL:", text)
    text = re.sub(r"(?i)Invoice Dates?\s*:", "Invoice Date:", text)
    text = re.sub(
        r"(?i)((?:Order|Invoice)\s+Date\s*:?\s*)(\d{1,2})[/-](\d{1,2})[/-](\d{4})",
        r"\1\2.\3.\4",
        text,
    )
    text = re.sub(r"(?<!\d)(\d{1,3})\.(\d{3})\.(\d{2})(?!\d)", r"\1,\2.\3", text)
    text = reconcile_table(paid_shipping(text))
    money = r"(?:[^\w\d]|Rs\.?|INR|[FfZz]){0,12}(\d[\d,]*\.\d{2})"
    text = re.sub(r"TOTAL:" + money + money, "TOTAL: \u20b9 " + r"\1" + " \u20b9 " + r"\2", text)
    return re.sub(
        r"([\d.]+)\s*%\s*[|[]?\s*([ICS]GST)" + money, r"\1% \2 " + "\u20b9 " + r"\3", text
    )


GSTIN = re.compile(r"\b\d{2}[A-Z]{5}\d{4}[A-Z][A-Z0-9]Z[A-Z0-9]\b")


def registration(text):
    # Tesseract sometimes puts the final three GSTIN characters on a new line.
    text = re.sub(r"\b([0-9O]{2}[A-Z]{5}[0-9O]{4}[A-Z])\s+([A-Z0-9]Z[A-Z0-9])\b", r"\1\2", text)
    # Letters O in the state code or PAN digit positions are OCR substitutions.
    match = re.search(r"\b([0-9O]{2})([A-Z]{5})([0-9O]{4})([A-Z][A-Z0-9]Z[A-Z0-9])\b", text)
    if match:
        return match[1].replace("O", "0") + match[2] + match[3].replace("O", "0") + match[4]
    return ""


def first_item(image, order):
    """Find the widest cell of the first item row below the order details."""
    width, height = image.size
    gray = image.convert("L")
    rule = re.compile(rb"[\x00-\xb0]{%d,}" % int(width * 0.68))
    borders = []
    for y in range(order, height):
        if rule.search(gray.crop((0, y, width, y + 1)).tobytes()):
            if borders and y - borders[-1] < 3:
                borders[-1] = y
            else:
                borders.append(y)
    for index, (top, bottom) in enumerate(zip(borders, borders[1:])):
        if bottom - top < width * 0.023 or (
            bottom - top < width * 0.055 and (not index or top - borders[index - 1] > width * 0.05)
        ):
            continue
        row = gray.crop((0, top + 1, width, bottom))
        vertical = row.transpose(Image.Transpose.TRANSPOSE)
        lines = [
            x
            for x in range(width)
            if vertical.crop((0, x, row.height, x + 1)).getextrema()[1] < 180
        ]
        if len(lines) < 5:
            continue
        left, right = max(zip(lines, lines[1:]), key=lambda pair: pair[1] - pair[0])
        if right - left < width * 0.20 or left > width * 0.18:
            continue
        if bottom - top < width * 0.055 and (
            len(lines) < 8 or gray.getpixel((left + 2, top + 2)) < 220
        ):
            continue
        return (
            row,
            lines,
            left,
            right,
            top,
            bottom,
            borders[index + 2] if index + 2 < len(borders) else None,
        )


def model_characters(cell, word, box):
    """Check ambiguous glyphs in mixed letter/digit part numbers."""
    if not re.fullmatch(r"[A-Z0-9-]{5,}", word) or not re.search(r"\d", word):
        return word
    crop = cell.crop(box).convert("L").point(lambda v: 255 if v < 150 else 0)
    bounds = crop.getbbox()
    if not bounds:
        return word
    height = bounds[3] - bounds[1]
    if height < 8:
        return word
    chars = list(word)
    # In proportional type a zero is narrower than a capital O. Measure
    # across the open middle, where adjacent strokes are least likely to touch.
    y = (bounds[1] + bounds[3]) // 2
    middle = crop.crop((0, y, crop.width, y + 1))
    strokes = list(re.finditer(rb"\xff+", middle.tobytes()))
    for match in re.finditer(r"(?<=[A-Z])O(?=\d|XX)", word):
        index = match.start()
        center = (index + .5) * crop.width / len(word)
        for left, right_stroke in zip(strokes, strokes[1:]):
            if left.end() <= center <= right_stroke.start() + 1:
                if .45 <= (right_stroke.end() - left.start()) / height <= .73:
                    chars[index] = "0"
    if word.endswith("11") and "-" in word:
        columns = crop.getprojection()[0]
        final = re.search(rb"\x01+\x00*$", bytes(columns))
        if final and sum(columns[final.start():]) <= height * .24:
            chars[-1] = "I"
    return "".join(chars)


def product_text(image, order, photographed=False):
    item = first_item(image, order)
    if photographed and max(image.size) <= 1200:
        # Thicken faint rules for detection only. Read from the unfiltered cell.
        grid = first_item(image.filter(ImageFilter.MinFilter(7)), order)
        if grid:
            _, lines, left, right, top, bottom, _ = grid
            row = image.crop((0, top + 1, image.width, bottom - 6))
            item = row, lines, left, right
    if not item:
        return ""
    row, _, left, right, *_ = item
    cell = ImageOps.expand(row.crop((left + 1, 0, right, row.height)), 5, 255)
    factor = 1 if photographed else max(1, min(1.5, 1200 / max(cell.size)))
    words = []
    scaled = cell.resize(tuple(round(v * factor) for v in cell.size), Image.Resampling.LANCZOS)
    text = recognize(scaled, words=words)
    # Retry only a small crop when the initial letter may be clipped, an
    # acronym ends in punctuation, or a memory capacity looks misread.
    if max(cell.size) < 600 and re.search(r"^[a-z]{3}|[A-Z]{2}!|\b\d+[13579]GB\b", text):
        larger = cell.resize(tuple(v * 2 for v in cell.size), Image.Resampling.LANCZOS)
        alternate = recognize(larger)
        if alternate and (not text[:1].islower() or alternate[1:6] == text[:5]):
            text = alternate
            words = []
    for word, box in words:
        if "O" in word or word.endswith("11"):
            fixed = model_characters(cell, word, tuple(round(v / factor) for v in box))
            if fixed != word:
                text = re.sub(r"\b" + re.escape(word) + r"\b", fixed, text)
    text = re.split(r"(?i)\bHSN\s*:|\|\s*B(?:[A-Z0-9]{9}\b|[0O][A-Z0-9]{9,10}(?=\s*\())", text)[0]
    text = " ".join(text.replace("]", "|").split())
    text = re.sub(r"(\d)m!(?=\s|$)", r"\1ml", text)
    text = re.sub(r"(\b[A-Z]{3,})\| ", r"\1 | ", text)
    return re.sub(r"\bAl (Voice|Assistant)\b", r"AI \1", text)


def recover_tax_row(image, anchors, text):
    """Recover a missing tax row only if both the grid and printed totals exist."""
    if "order" not in anchors or "TOTAL:" not in text or re.search(r"\b[ICS]GST\b", text):
        return text
    item = first_item(image, anchors["order"])
    if not item:
        return text
    row, lines, _, right, *_ = item
    # Net, rate, type, tax and total are the five rightmost columns.
    edges = [x for x, next_x in zip(lines, lines[1:]) if next_x - x > 2] + [lines[-1]]
    if len(edges) < 8 or edges[-6] <= right:
        return text
    for x in lines:
        row.paste(255, (x, 0, x + 1, row.height))
    crop = ImageOps.expand(row.crop((edges[-6] + 1, 0, edges[-1], row.height)), 5, 255)
    if crop.width < 400:
        crop = crop.resize((2 * crop.width, 2 * crop.height), Image.Resampling.LANCZOS)
    numbers = recognize(crop)
    header, totals = text.rsplit("TOTAL:", 1)
    return header + "\n" + numbers + "\nTOTAL:" + totals


def invoice_heading(image, order):
    width = image.width
    crop = image.crop(
        (
            width // 2,
            order - round(width * 0.008),
            width,
            min(image.height, order + round(width * 0.1)),
        )
    )
    factor = max(1, min(1.5, 1450 / max(crop.size)))
    return recognize(
        crop.resize(tuple(round(n * factor) for n in crop.size), Image.Resampling.LANCZOS)
    )


def restore_accents(word, patch):
    """Recover small diagonal accents above letters in a billing line."""
    letters = list(word)
    pitch = patch.width / len(word)
    if pitch < 6 or patch.height < 12:
        return word
    for i, letter in enumerate(word):
        if letter not in "Aa":
            continue
        center = round((i + .5) * pitch)
        radius = round(.35 * pitch)
        rows = []
        for y in range(patch.height // 2):
            ink = [x for x in range(center - radius, center + radius + 1) if patch.getpixel((x, y)) < 110]
            if letter == "A" and y >= patch.height // 6:
                break
            if ink:
                rows.append(ink)
            elif rows:
                break
        if 2 <= len(rows) <= 4 and max(map(len, rows)) <= 3 and len(rows) < y + 1:
            shift = sum(rows[-1]) / len(rows[-1]) - sum(rows[0]) / len(rows[0])
            if abs(shift) >= .5:
                accent = "\u00e0" if shift > 0 else "\u00e1"
                letters[i] = accent.upper() if letter.isupper() else accent
    return "".join(letters)


def read_columns(image, anchors, photo=None, *, known=None):
    """Read Amazon's two-column header separately from the item table."""
    sold, order = anchors.get("sold"), anchors.get("order")
    width = image.width
    if sold is None or order is None or order - sold < width * 0.2:
        return {}
    mid = width // 2
    top = max(0, sold - round(width * 0.015))

    def region(box, scale, words=None):
        crop = image.crop(box)
        factor = max(1, min(scale, 1450 / max(crop.size)))
        return recognize(
            crop.resize(tuple(round(n * factor) for n in crop.size), Image.Resampling.LANCZOS), words=words
        )

    fields = {}
    known = known or {}
    if not (known.get("seller") and known.get("gst")):
        seller = region((0, top, mid, order), 1.5)
        name = re.search(r"(?i)si?old\s+by\s*:\s*([^\n]+)", seller)
        if name:
            fields["seller"] = name[1].strip()
        gst = registration(seller)
        for scale in (1, 1.25):
            if gst:
                break
            gst = registration(region((0, top, mid, order), scale))
        if gst:
            fields["gst"] = gst

    if not (known.get("billing") and known.get("buyer")):
        shipping = anchors.get("shipping", order)
        end = shipping if sold + width * 0.05 < shipping < order else order
        box = (mid, top, width, end - round(width * 0.01))
        words = []
        billing = region(box, 2, words)
        buyer = GSTIN.search(billing)
        if width < 620:
            crop = image.crop(box).convert("L")
            sharp = crop.resize((2 * crop.width, 2 * crop.height), Image.Resampling.LANCZOS)
            clean = recognize(sharp.point(lambda v: 255 if v > 160 else 0))
            if "GST Registration" in clean and "Billing Address" in clean:
                billing = clean
        address = re.search(
            r"(?is)billing\s+address\s*:\s*(.+?)(?=\bGST\b|State/UT|Shipping Address)", billing
        )
        if address:
            value = " ".join(address[1].split())
            if max(width - mid, box[3] - top) <= 725:
                for word, bounds in words:
                    if word.startswith("A") and word.istitle() and word.isalpha():
                        x, y, r, b = (round(v / 2) for v in bounds)
                        patch = image.crop((mid + x, top + y, mid + r, top + b)).convert("L")
                        fixed = restore_accents(word, patch)
                        if fixed[0] != word[0]:
                            value = re.sub(r"\b" + word + r"\b", fixed, value, count=1)
            fields["billing"] = value
        if not buyer:
            buyer = GSTIN.search(region(box, 1.25))
        if address:
            fields["buyer"] = buyer[0] if buyer else ""

    if not (known.get("issued") and known.get("number")):
        dates = invoice_heading(image, order)
        number = re.search(r"(?i)Invoice\s+Number\s*:\s*([\w/-]+-\d+)\b", dates)
        if number:
            fields["number"] = number[1]
        issued = re.search(r"(?i)Invoice\s+Date\s*:\s*(\d{2}\.\d{2}\.\d{4})", dates)
        if issued:
            fields["issued"] = issued[1]
    if not known.get("description"):
        if photo is not None:
            description = product_text(photo, round(order * photo.height / image.height), True)
        else:
            description = product_text(image, order)
        if description:
            fields["description"] = description
    return fields


def read_grid(image, anchors, raw):
    """Retry a single-item invoice with column spacing and a separate totals crop."""
    order = anchors.get("order")
    if not order:
        raise ValueError("Missing order heading")
    item = first_item(image, order)
    if not item:
        raise ValueError("Missing invoice table")
    _, lines, _, _, top, bottom, end = item
    edges = [x for x, n in zip(lines, lines[1:]) if n - x > 2] + lines[-1:]
    if not end or len(edges) < 8 or end - bottom < 5:
        raise ValueError("Missing totals row")
    gray = image.convert("L")
    cells = [gray.crop((x + 1, top + 2, y, bottom - 1)) for x, y in zip(edges[-6:], edges[-5:])]
    strip = Image.new("L", (sum(c.width + 10 for c in cells), cells[0].height), 255)
    offset = 0
    for cell in cells:
        strip.paste(cell, (offset, 0))
        offset += cell.width + 10
    footer = gray.crop((edges[-3] + 1, bottom + 2, edges[-1], end - 1))

    def zoom(crop, factor):
        scaled = crop.resize(tuple(round(n * factor) for n in crop.size), Image.Resampling.LANCZOS)
        return recognize(ImageOps.expand(scaled, 10, 255))

    totals = zoom(footer, 2)
    if re.search(r"\d[.,]\d{3}-\d\d", totals):
        totals = zoom(footer, 1)
    heading = invoice_heading(image, order)
    # Keep the left-hand order details but use the isolated invoice number.
    order_date = re.search(r"Order Date\s*:\s*\d{1,2}\.\d{1,2}\.\d{4}", raw, re.I)
    if not order_date:
        raise ValueError("Missing order date")
    header = raw[: order_date.end()]
    # The unit price and net price often repeat in an undiscounted item.
    # Use that independent reading if the narrow net cell dropped a digit.
    item_text = re.split(r"shipping\s+charges|TOTAL:", raw[order_date.end() :], flags=re.I)[0]
    prices = re.findall(r"(?<![\d.])\d[\d,]*\.\d{2}(?![\d.])", item_text)
    repeated = {v for v in prices if prices.count(v) > 1 and Decimal(v.replace(",", "")) > 0}
    for scale in (2, 1.75, 2.25, 1.5):
        body = zoom(strip, scale)
        if re.search(r"shipping\s+charges", raw, re.I):
            shipping = re.split(r"shipping\s+charges", raw, flags=re.I)[-1].split("TOTAL:")[0]
            pair = re.search(r"(\d+\.\d{2})\s*\|?\s*-(?:\d%)?\D{0,3}\1\b", shipping)
            if not pair or not re.search(r"\b0\.00\b", shipping[pair.end() :]):
                raise ValueError("Cannot verify shipping discount")
            body = re.split(r"(?i)(?<!\d)[0o]\.[0o]{2}", body)[0]
        # A zero-value final line can survive even when its label was unreadable.
        body = re.sub(r"(?is)\s+%?0\.00\s+[\d.]+%\s*[ICS]GST\s*%?0\.00\s*%?0\.00\s*$", "", body)
        # Some labels vanish under OCR. A matching charge and discount
        # plus a printed zero line total still identify a waived charge.
        if re.search(r"(\d+\.\d{2})\s+-[^\d]{0,3}\1\b", item_text):
            body = re.sub(
                r"(?is)\s+%?\d?0\.00\s+[\d.]+%\s*[ICS]GST\s*%?\d?0\.00\s*%?0\.00\s*$", "", body
            )
        options = [body]
        if len(repeated) == 1:
            options.append(re.sub(r"\d[\d,]*\.\d{2}", next(iter(repeated)), body, count=1))
        for candidate in options:
            try:
                text = normalize(heading + "\n" + header + "\n" + candidate + "\nTOTAL: " + totals)
            except ValueError:
                continue
            # A recognized currency symbol alone does not establish that a
            # reading is correct. Retry the crop if its tax sum disagrees.
            price = r"\s*\u20b9\s*([\d,]+\.\d{2})(?!\d)"
            printed = re.search(r"TOTAL:" + price + price, text)
            components = re.findall(r"[ICS]GST" + price, text)
            if printed and components:
                total_tax = sum(Decimal(v.replace(",", "")) for v in components)
                if total_tax == Decimal(printed[1].replace(",", "")):
                    return text
    raise ValueError("Unverified table")
