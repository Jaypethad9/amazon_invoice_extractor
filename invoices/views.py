import json
import re
from time import perf_counter
from decimal import Decimal, InvalidOperation
from tempfile import SpooledTemporaryFile
from zipfile import ZipFile

from django.contrib import messages
from django.contrib.auth.decorators import login_not_required
from django.contrib.auth.views import redirect_to_login
from django.db import IntegrityError, connection, transaction
from django.http import FileResponse, Http404, HttpResponse, JsonResponse, StreamingHttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.cache import never_cache
from django.views.decorators.http import require_POST

from .exports import COLUMNS, HEADINGS, invoice_workbook
from .forms import InvoiceForm
from .models import Invoice, Upload, Workspace
from .ocr import FORMATS
from .parser import render_page
from .uploads import invoice_identity, scan_files, scan_source, scan_steps


def wants_json(request):
    return request.headers.get("Accept") == "application/json"


def success_response(request, message, title):
    messages.success(request, message)
    if wants_json(request):
        return JsonResponse({"title": title, "message": message})
    return redirect("/")


@never_cache
def edit_invoice(request, pk):
    owner = Workspace.for_user(request.user).key
    invoice = get_object_or_404(Invoice, pk=pk, upload__owner=owner)
    form = InvoiceForm(request.POST if request.method == "POST" else None, initial=invoice.data)
    if form.is_valid():
        data = form.invoice_data()
        if invoice.scanned_page:
            data["_ocr_page"] = invoice.scanned_page
        identity = invoice_identity(owner, data)
        try:
            with transaction.atomic():
                if invoice.upload.ocr_digest:
                    Upload.objects.filter(pk=invoice.upload_id, owner=owner).update(
                        ocr_digest="", ocr_count=0
                    )
                updated = Invoice.objects.filter(pk=pk, upload__owner=owner).update(
                    data=data, identity=identity
                )
        except IntegrityError:
            form.add_error(None, "An invoice with this seller, number and date already exists.")
        else:
            if not updated:
                raise Http404
            return success_response(
                request,
                f"Invoice {data['number']} updated. Your next Excel export will include the corrections.",
                "Invoice updated",
            )
    if wants_json(request) and form.is_bound:
        errors = []
        for field, issues in form.errors.items():
            label = form[field].label if field in form.fields else "Invoice"
            errors.append(f"{label}: {' '.join(issues)}")
        return JsonResponse({"error": " ".join(errors)}, status=422)
    return render(request, "edit.html", {"form": form, "invoice": invoice})


def enable_secure_delete():
    if connection.vendor == "sqlite":
        with connection.cursor() as cursor:
            cursor.execute("PRAGMA secure_delete = ON")


@require_POST
def delete_scan(request, pk, whole_file=False):
    if request.POST.get("confirm") != "delete":
        return redirect("/")
    enable_secure_delete()
    try:
        with transaction.atomic():
            uploads = Upload.objects.select_for_update().filter(
                owner=Workspace.for_user(request.user).key
            )
            if whole_file:
                upload = get_object_or_404(uploads, pk=pk)
            else:
                upload = get_object_or_404(uploads, rows__pk=pk)
                upload.rows.get(pk=pk).delete()
                if upload.rows.exists():
                    return success_response(
                        request,
                        "Invoice deleted. The shared PDF remains available for its other invoices.",
                        "Invoice deleted",
                    )
            upload.delete()
            upload.pdf.delete(save=False)
    except OSError:
        if wants_json(request):
            return JsonResponse({"error": "Close the file and try deleting it again."}, status=409)
        messages.error(request, "Could not delete the file. Close it and try again.")
    else:
        return success_response(request, "Stored file and its records deleted.", "File deleted")
    return redirect("/")


@require_POST
def reset_scans(request):
    if request.POST.get("confirm") != "delete":
        return redirect("/")
    uploads = Upload.objects.filter(owner=Workspace.for_user(request.user).key)
    enable_secure_delete()
    try:
        with transaction.atomic():
            files = [upload.pdf for upload in uploads]
            uploads.filter(pk__in=[file.instance.pk for file in files]).delete()
            for file in files:
                file.delete(save=False)
    except OSError:
        if wants_json(request):
            return JsonResponse(
                {
                    "error": "Reset incomplete. Some files may already be removed. Close open files and retry."
                },
                status=409,
            )
        messages.error(
            request,
            "Reset incomplete. Close any open files and retry. Some files may already be removed.",
        )
    else:
        return success_response(request, "Scan history and stored files cleared.", "Scans cleared")
    return redirect("/")


def scan_events(owner, files, **options):
    started = perf_counter()
    steps = scan_steps(owner, files, **options)
    while True:
        try:
            event = next(steps)
        except StopIteration as done:
            added, skipped, errors = done.value
            break
        if isinstance(event, tuple):
            event = {"pages": event[0], "count": event[1]}
        yield json.dumps(event) + "\n"
    result = {"message": f"Invoices added: {added}. Duplicates skipped: {skipped}."}
    if options:
        result.update(added=added, skipped=skipped, processingMs=round((perf_counter() - started) * 1000))
    if added or skipped:
        result["title"] = "Review needed" if errors else "Scan complete"
    if errors:
        result["error"] = " ".join(errors)
    yield json.dumps({"result": result}) + "\n"


@login_not_required
@never_cache
def home(request):
    if not request.user.is_authenticated:
        if request.method not in ("GET", "HEAD"):
            return redirect_to_login("/")
        return render(request, "landing.html")
    owner = Workspace.for_user(request.user).key
    if request.method == "POST":
        files = request.FILES.getlist("files")
        if request.headers.get("Accept") == "application/x-ndjson":
            options = {}
            if request.POST.get("browser_ocr") in ("detect", "complete"):
                try:
                    pages = json.loads(request.POST.get("ocr_pages", "{}"))
                except (ValueError, RecursionError):
                    pages = {}
                options = dict(
                    defer_ocr=request.POST["browser_ocr"] == "detect",
                    browser_pages=pages if isinstance(pages, dict) else {},
                )
            return StreamingHttpResponse(
                scan_events(owner, files, **options),
                content_type="application/x-ndjson",
                headers={"X-Accel-Buffering": "no"},
            )
        added, skipped, errors = scan_files(owner, files)
        if errors and not (added or skipped) and wants_json(request):
            return JsonResponse({"error": " ".join(errors)}, status=422)
        for error in errors:
            messages.error(request, error)
        if added or skipped:
            summary = f"Scan complete. Invoices added: {added}. Duplicates skipped: {skipped}."
            if errors:
                summary += f" Files needing review: {len(errors)}."
            return success_response(
                request, summary, "Review needed" if errors else "Scan complete"
            )
        return redirect("/")
    uploads = Upload.objects.filter(owner=owner).order_by("-id").prefetch_related("rows")
    rows = [row for upload in uploads for row in upload.rows.all()]
    return render(
        request,
        "home.html",
        {
            "uploads": uploads,
            "accept_files": ",".join((".pdf", *FORMATS)),
            "columns": [(key, HEADINGS[key]) for key in COLUMNS],
            "rows": rows,
            "duplicates": sum(u.repeated for u in uploads),
            "total": sum(Decimal(r.data["total"]) for r in rows),
        },
    )


@never_cache
def preview(request, pk):
    invoice = get_object_or_404(
        Invoice.objects.select_related("upload"),
        pk=pk,
        upload__owner=Workspace.for_user(request.user).key,
    )
    webp = request.get_preferred_type(["image/png", "image/webp"]) == "image/webp"
    try:
        with invoice.upload.pdf.open("rb") as source:
            image, page, count = render_page(
                source,
                invoice.data,
                request.GET.get("page", invoice.scanned_page),
                webp=webp,
                width=request.GET.get("width"),
            )
    except (ValueError, RuntimeError, OSError) as error:
        raise Http404("Page unavailable") from error
    response = HttpResponse(image, content_type="image/webp" if webp else "image/png")
    response["Vary"] = "Accept"
    response["X-Page"] = page
    response["X-Page-Count"] = count
    return response


def pdf(request, pk):
    upload = get_object_or_404(Upload, owner=Workspace.for_user(request.user).key, pk=pk)
    try:
        return FileResponse(upload.pdf.open(), as_attachment=True, filename=upload.name)
    except OSError as error:
        raise Http404("File unavailable") from error


@never_cache
def excel(request):
    owner = Workspace.for_user(request.user).key
    records = Invoice.objects.filter(upload__owner=owner).select_related("upload").order_by("id")
    return FileResponse(
        invoice_workbook(records.iterator()), as_attachment=True, filename="Invoices.xlsx"
    )


def archive(records):
    output = SpooledTemporaryFile(max_size=8 * 1024**2)  # noqa: SIM115 - FileResponse closes the stream
    seen = set()
    try:
        with ZipFile(output, "w") as bundle:
            for record in records:
                upload = record.upload
                if upload.pk in seen:
                    continue
                seen.add(upload.pk)
                name = re.sub(r"[^\w. -]", "_", upload.name)
                with upload.pdf.open("rb") as source:
                    bundle.writestr(f"{upload.pk}-{name}", source.read())
    except OSError:
        output.close()
        return JsonResponse({"error": "A file is unavailable. Refresh and retry."}, status=409)
    output.seek(0)
    return FileResponse(output, as_attachment=True, filename="Invoices.zip")


def remove_selected(owner, ids):
    enable_secure_delete()
    with transaction.atomic():
        uploads = list(
            Upload.objects.select_for_update()
            .filter(owner=owner, pk__in=Invoice.objects.filter(pk__in=ids).values("upload_id"))
            .order_by("pk")
        )
        rows = Invoice.objects.filter(upload__in=uploads, pk__in=ids)
        if rows.count() != len(ids):
            raise Http404
        failed = 0
        for upload in uploads:
            if upload.rows.exclude(pk__in=ids).exists():
                upload.rows.filter(pk__in=ids).delete()
                continue
            try:
                upload.pdf.delete(save=False)
            except OSError:
                # Keep the file and its records in history so the user can retry.
                failed += 1
            else:
                upload.delete()
    return failed


@require_POST
@never_cache
def bulk(request):
    owner = Workspace.for_user(request.user).key
    action = request.POST.get("action") or request.POST.get("bulk_action")
    selection = request.POST.get("ids", "")
    if not re.fullmatch(r"[1-9][0-9]{0,17}(?:,[1-9][0-9]{0,17})*", selection):
        return JsonResponse({"error": "Select at least one invoice."}, status=400)
    ids = set(map(int, selection.split(",")))
    if action == "delete" and request.POST.get("confirm") == "delete":
        failed = remove_selected(owner, ids)
        if failed:
            warning = f"Could not delete {failed} file(s). Their records were kept. Close the files and retry."
            messages.error(request, warning)
            return JsonResponse({"title": "Review needed", "message": warning})
        return success_response(
            request,
            f"Deleted {len(ids)} invoice(s). Shared PDFs still in use were kept.",
            "Deleted",
        )

    records = list(
        Invoice.objects.filter(upload__owner=owner, pk__in=ids)
        .select_related("upload")
        .order_by("pk")
    )
    if len(records) != len(ids):
        raise Http404
    if action == "zip":
        return archive(records)
    if action != "excel":
        return JsonResponse({"error": "Check the requested action."}, status=400)
    columns = tuple(k for k in COLUMNS if k in request.POST.getlist("columns"))
    if not columns:
        return JsonResponse({"error": "Choose at least one column."}, status=400)
    return FileResponse(
        invoice_workbook(records, columns), as_attachment=True, filename="Invoices.xlsx"
    )


@never_cache
def compare(request, pk):
    owner = Workspace.for_user(request.user).key
    upload = get_object_or_404(Upload, owner=owner, pk=pk, repeated__gt=0)
    try:
        with upload.pdf.open("rb") as source:
            incoming, _ = scan_source(owner, source)
    except (OSError, ValueError, RuntimeError, OverflowError, InvalidOperation):
        messages.error(request, "Could not read the duplicate file for comparison.")
        return redirect("/#history")
    originals = {
        r.identity: r
        for r in Invoice.objects.filter(
            upload__owner=owner,
            upload_id__lte=pk,
            identity__in=[invoice_identity(owner, row) for row in incoming],
        ).select_related("upload")
    }
    seen = set()
    comparisons = []
    for row in incoming:
        identity = invoice_identity(owner, row)
        original = originals.get(identity)
        if not original:
            continue
        # A mixed PDF can introduce an invoice and repeat it on subsequent pages.
        if original.upload_id == pk and identity not in seen:
            seen.add(identity)
            continue
        fields = [(HEADINGS[k], original.data.get(k, ""), row[k]) for k in row if k in HEADINGS]
        comparisons.append(
            {"original": original, "fields": fields, "changes": sum(a != b for _, a, b in fields)}
        )
    return render(
        request,
        "compare.html",
        {
            "upload": upload,
            "comparisons": comparisons,
            "missing": max(0, upload.repeated - len(comparisons)),
        },
    )
