from hashlib import sha256
from decimal import InvalidOperation
from pathlib import Path
from uuid import uuid4

from django.db import transaction

from .models import Invoice, Upload
from .ocr import FORMATS, RecognitionError
from .parser import BrowserPages, extract, extraction_steps, finish

MAX_FILE_BYTES = 10 * 1024 * 1024


def invoice_identity(owner, row):
    seller = row["gst"] or row["seller"] or row["order"]
    issued = row["issued"] or row["date"]
    return "|".join((owner, seller, row["number"].upper(), issued))


def scan_source(owner, file):
    return finish(source_steps(owner, file, False))


def source_steps(owner, file, stream, **options):
    """Reuse original invoice rows without storing a second copy of extracted data."""
    suffix = Path(file.name).suffix.lower()
    digest = ""

    def lookup(content):
        nonlocal digest
        # Include format so a renamed file cannot bypass image validation.
        key = sha256(b"ocr-v2:" + FORMATS.get(suffix, "PDF").encode())
        key.update(content)
        digest = key.hexdigest()
        # Read the count and rows in one query so an edit cannot race the lookup.
        source = Upload.objects.filter(owner=owner, ocr_digest=digest).order_by("pk")
        rows = list(
            Invoice.objects.filter(
                upload_id=source.values("pk")[:1], upload__ocr_digest=digest, upload__owner=owner
            )
            .order_by("pk")
            .values_list("data", "upload__ocr_count")
        )
        if rows and len(rows) == rows[0][1]:
            return [data for data, _ in rows]
        return None

    if stream:
        rows = yield from extraction_steps(file, lookup, **options)
    else:
        rows = extract(file, lookup=lookup)
    return rows, digest


def save_upload(owner, file):
    return finish(upload_steps(owner, file, False))


def upload_steps(owner, file, stream, **options):
    suffix = Path(file.name).suffix.lower()
    if file.size > MAX_FILE_BYTES or suffix not in {".pdf", *FORMATS}:
        raise ValueError
    rows, digest = yield from source_steps(owner, file, stream, **options)
    file.seek(0)
    with transaction.atomic():
        upload = Upload.objects.create(owner=owner, name=file.name)
        for row in rows:
            identity = invoice_identity(owner, row)
            _, created = Invoice.objects.get_or_create(
                identity=identity, defaults={"upload": upload, "data": row}
            )
            if not created:
                upload.repeated += 1
        if digest and not upload.repeated:
            upload.ocr_digest = digest
            upload.ocr_count = len(rows)
        # Mixed PDFs stay with the scanned files if they added any new invoices.
        folder = "duplicate" if upload.repeated == len(rows) else "Scaned_pdfs"
        upload.pdf.save(f"{folder}/{owner}/{uuid4().hex}{suffix}", file)
    return len(rows) - upload.repeated, upload.repeated


def scan_files(owner, files):
    return finish(scan_steps(owner, files, stream=False))


def scan_steps(owner, files, stream=True, *, defer_ocr=False, browser_pages=None):
    """Commit each upload independently so one bad file cannot undo a batch."""
    errors = [] if files else ["Choose at least one PDF or image to scan."]
    added = skipped = 0
    for index, file in enumerate(files):
        yield {"finished": index, "name": file.name}
        try:
            options = {}
            if defer_ocr or browser_pages:
                options = dict(defer_ocr=defer_ocr, browser_pages=(browser_pages or {}).get(str(index)))
            new, duplicates = yield from upload_steps(owner, file, stream, **options)
            added += new
            skipped += duplicates
        except BrowserPages as pending:
            yield {"deferred": index, "ocrPages": pending.args[0]}
            continue
        except RecognitionError as error:
            errors.append(f"{file.name}: {error}")
        except OSError:
            errors.append(f"Could not store {file.name}. Try again.")
        except (ValueError, RuntimeError, OverflowError, InvalidOperation):
            errors.append(
                f"{file.name} — Cannot verify the invoice. Check file size, image clarity and tax totals."
            )
        yield {"finished": index + 1, "failed": len(errors)}
    return added, skipped, errors
