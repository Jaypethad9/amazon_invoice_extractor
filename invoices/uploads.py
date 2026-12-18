from uuid import uuid4

from django.db import transaction

from .models import Invoice, Upload
from .parser import extract

MAX_PDF_BYTES = 10 * 1024 * 1024


def invoice_identity(owner, row):
    seller = row["gst"] or row["seller"] or row["order"]
    issued = row["issued"] or row["date"]
    return "|".join((owner, seller, row["number"].upper(), issued))


def save_upload(owner, file):
    if file.size > MAX_PDF_BYTES or not file.name.lower().endswith(".pdf"):
        raise ValueError
    rows = extract(file)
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
        # Mixed PDFs stay with the scanned files if they added any new invoices.
        folder = "duplicate" if upload.repeated == len(rows) else "Scaned_pdfs"
        upload.pdf.save(f"{folder}/{owner}/{uuid4().hex}.pdf", file)
    return len(rows) - upload.repeated, upload.repeated


def scan_files(owner, files):
    """Commit each PDF independently so one bad file cannot undo a batch."""
    errors = [] if files else ["Choose at least one PDF to scan."]
    added = skipped = 0
    for file in files:
        try:
            new, duplicates = save_upload(owner, file)
            added += new
            skipped += duplicates
        except OSError:
            errors.append(f"Could not store {file.name}. Try again.")
        except (ValueError, RuntimeError, OverflowError):
            errors.append(
                f"{file.name} — Unable to verify this PDF. Check its size, text and tax totals."
            )
    return added, skipped, errors
