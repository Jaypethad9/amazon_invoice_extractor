"""Read-only guest workspace for a fixed sample PDF."""

import json
from functools import lru_cache

from django.conf import settings
from django.contrib.auth.decorators import login_not_required
from django.http import FileResponse, Http404, HttpResponse
from django.shortcuts import render
from django.utils import timezone
from django.views.decorators.http import require_safe

from .exports import COLUMNS, invoice_workbook
from .models import Invoice, Upload
from .parser import extract, render_page

SAMPLES = {key: settings.BASE_DIR / "examples" / f"{key}.pdf" for key in ("invoice", "batch")}


def demo_pdf(request, sample="batch"):
    filename = "AMD2-585523.pdf" if sample == "invoice" else "all_invoice.pdf"
    local_pdf = settings.BASE_DIR / "examples" / filename
    if settings.DEBUG and request.META.get("REMOTE_ADDR") in ("127.0.0.1", "::1") and local_pdf.is_file():
        return local_pdf
    return SAMPLES[sample]


@lru_cache(maxsize=2)
def batch(path):
    assets = getattr(settings, "RENDER_ASSETS", None)
    if assets and path == SAMPLES["batch"] and (assets / "batch.json").is_file():
        return tuple(json.loads((assets / "batch.json").read_text(encoding="utf-8")))
    with path.open("rb") as source:
        return tuple(extract(source))


def record(items, index):
    if not 1 <= index <= len(items):
        raise Http404
    return items[index - 1]


@login_not_required
@require_safe
def dashboard(request):
    try:
        index = int(request.GET.get("invoice", "1"))
    except ValueError:
        raise Http404
    path = demo_pdf(request)
    items = batch(path)
    row = Invoice(data=record(items, index))
    return render(request, "demo.html", {
        "row": row, "index": index, "items": items, "filename": path.name,
    })


@login_not_required
@require_safe
def sample_pdf(request, sample):
    if sample == "invoice":
        return FileResponse(demo_pdf(request, "invoice").open("rb"), content_type="application/pdf")
    if sample == "all":
        return FileResponse(demo_pdf(request).open("rb"), as_attachment=True)
    if sample not in SAMPLES:
        raise Http404
    return FileResponse(SAMPLES[sample].open("rb"), as_attachment=True)


@lru_cache(maxsize=12)
def page_image(path, index):
    data = record(batch(path), index)
    assets = getattr(settings, "RENDER_ASSETS", None)
    if assets and path == SAMPLES["batch"]:
        cached = assets / f"preview-{index}.png"
        if cached.is_file():
            return cached.read_bytes()
    with path.open("rb") as source:
        image, _, _ = render_page(source, data, data.get("_ocr_page"), width=960)
    return image


@login_not_required
@require_safe
def preview(request, index):
    return HttpResponse(page_image(demo_pdf(request), index), content_type="image/png")


@login_not_required
@require_safe
def excel(request):
    # Unsaved objects let the demo share the real workbook formatting.
    path = demo_pdf(request)
    source = Upload(name=path.name, created=timezone.now())
    rows = (Invoice(upload=source, data=data) for data in batch(path))
    workbook = invoice_workbook(rows, COLUMNS[:-1])  # No upload timestamp for samples.
    return FileResponse(workbook, as_attachment=True, filename="Folio-samples.xlsx")
