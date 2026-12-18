from decimal import Decimal
from io import BytesIO
from uuid import uuid4

from django.contrib import messages
from django.db import connection, transaction, IntegrityError
from django.views.decorators.http import require_POST
from django.views.decorators.cache import never_cache
from django.http import FileResponse, Http404, HttpResponse, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils.timezone import localtime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .forms import InvoiceForm
from .models import Invoice, Upload, Workspace
from .parser import extract, render_page


def workspace(request):
    account, _ = Workspace.objects.get_or_create(
        user=request.user, defaults={"key": uuid4().hex})
    return account.key


def invoice_identity(owner, row):
    return "|".join([owner, row["gst"] or row["seller"] or row["order"],
                     row["number"].upper(), row["issued"] or row["date"]])


def interactive(request):
    return request.headers.get("Accept") == "application/json"


def completed(request, message, title):
    messages.success(request, message)
    if interactive(request):
        return JsonResponse({"title": title, "message": message})
    return redirect("/")


@never_cache
def edit_invoice(request, pk):
    owner = workspace(request)
    invoice = get_object_or_404(Invoice, pk=pk, upload__owner=owner)
    form = InvoiceForm(request.POST if request.method == "POST" else None, initial=invoice.data)
    if form.is_valid():
        data = form.invoice_data()
        identity = invoice_identity(owner, data)
        try:
            with transaction.atomic():
                updated = Invoice.objects.filter(pk=pk, upload__owner=owner).update(
                    data=data, identity=identity)
        except IntegrityError:
            form.add_error(None, "An invoice with this seller, number and date already exists.")
        else:
            if not updated:
                raise Http404
            return completed(request, f"Invoice {data['number']} updated. Your next Excel export will include the corrections.",
                             "Invoice updated")
    if interactive(request) and form.is_bound:
        errors = []
        for field, issues in form.errors.items():
            label = form[field].label if field in form.fields else "Invoice"
            errors.append(f"{label}: {' '.join(issues)}")
        return JsonResponse({"error": " ".join(errors)}, status=422)
    return render(request, "edit.html", {"form": form, "invoice": invoice})


def save_upload(owner, file):
    if file.size > 10 * 1024**2 or not file.name.lower().endswith(".pdf"):
        raise ValueError
    rows = extract(file)
    file.seek(0)
    with transaction.atomic():
        upload = Upload.objects.create(owner=owner, name=file.name)
        for row in rows:
            identity = invoice_identity(owner, row)
            _, created = Invoice.objects.get_or_create(
                identity=identity, defaults=dict(upload=upload, data=row))
            upload.repeated += int(not created)
        folder = "duplicate" if upload.repeated == len(rows) else "Scaned_pdfs"
        upload.pdf.save(f"{folder}/{owner}/{uuid4().hex}.pdf", file)
    return len(rows) - upload.repeated, upload.repeated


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
            uploads = Upload.objects.select_for_update().filter(owner=workspace(request))
            if whole_file:
                upload = get_object_or_404(uploads, pk=pk)
            else:
                upload = get_object_or_404(uploads, rows__pk=pk)
                upload.rows.get(pk=pk).delete()
                if upload.rows.exists():
                    return completed(request, "Invoice deleted. The shared PDF remains available for its other invoices.",
                                     "Invoice deleted")
            upload.delete()
            upload.pdf.delete(save=False)
    except OSError:
        if interactive(request):
            return JsonResponse({"error": "Close the PDF and try deleting it again."}, status=409)
        messages.error(request, "Could not delete the PDF. Close it and try again.")
    else:
        return completed(request, "Stored PDF and its records deleted.", "File deleted")
    return redirect("/")


@require_POST
def reset_scans(request):
    if request.POST.get("confirm") != "delete":
        return redirect("/")
    uploads = Upload.objects.filter(owner=workspace(request))
    enable_secure_delete()
    try:
        with transaction.atomic():
            files = [upload.pdf for upload in uploads]
            uploads.filter(pk__in=[file.instance.pk for file in files]).delete()
            for file in files:
                file.delete(save=False)
    except OSError:
        if interactive(request):
            return JsonResponse({"error": "Reset incomplete. Some files may already be removed. Close open PDFs and retry."}, status=409)
        messages.error(request, "Reset incomplete. Close any open PDFs and retry. Some files may already be removed.")
    else:
        return completed(request, "Scan history and stored PDFs cleared.", "Scans cleared")
    return redirect("/")


@never_cache
def home(request):
    owner = workspace(request)
    if request.method == "POST":
        files = request.FILES.getlist("files")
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
                errors.append(f"{file.name} — Unable to verify this PDF. Check its size, text and tax totals.")
        if errors and not (added or skipped) and interactive(request):
            return JsonResponse({"error": " ".join(errors)}, status=422)
        for error in errors:
            messages.error(request, error)
        if added or skipped:
            summary = f"Scan complete. Invoices added: {added}. Duplicates skipped: {skipped}."
            if errors:
                summary += f" Files needing review: {len(errors)}."
            return completed(request, summary, "Review needed" if errors else "Scan complete")
        return redirect("/")
    uploads = Upload.objects.filter(owner=owner).order_by("-id").prefetch_related("rows")
    rows = [row for upload in uploads for row in upload.rows.all()]
    return render(request, "home.html", dict(uploads=uploads, rows=rows,
                  duplicates=sum(u.repeated for u in uploads),
                  total=sum(Decimal(r.data["total"]) for r in rows)))


@never_cache
def preview(request, pk):
    invoice = get_object_or_404(Invoice.objects.select_related("upload"),
                                pk=pk, upload__owner=workspace(request))
    webp = request.get_preferred_type(["image/png", "image/webp"]) == "image/webp"
    try:
        with invoice.upload.pdf.open("rb") as source:
            image, page, count = render_page(source, invoice.data, request.GET.get("page"),
                                             webp=webp, width=request.GET.get("width"))
    except (ValueError, RuntimeError, OSError) as error:
        raise Http404("Page unavailable") from error
    response = HttpResponse(image, content_type="image/webp" if webp else "image/png")
    response["Vary"] = "Accept"
    response["X-Page"] = page
    response["X-Page-Count"] = count
    return response


def pdf(request, pk):
    upload = get_object_or_404(Upload, owner=workspace(request), pk=pk)
    try:
        return FileResponse(upload.pdf.open(), as_attachment=True, filename=upload.name)
    except OSError as error:
        raise Http404("PDF unavailable") from error


@never_cache
def excel(request):
    book = Workbook()
    sheet = book.active
    sheet.title = "Invoices"
    sheet.append(["No.", "Invoice number", "Month", "Order date", "Invoice issued",
                  "Order ID", "Seller name", "Seller's GST", "Buyer's GST", "Billing address",
                  "First product", "Tax rates", "Net amount", "Tax amount", "IGST amount", "CGST amount", "SGST amount",
                  "Total amount", "File", "Uploaded (IST)"])
    keys = "number month date issued order seller gst buyer billing description rates".split()
    records = Invoice.objects.filter(upload__owner=workspace(request)).select_related("upload").order_by("id")
    for i, record in enumerate(records.iterator(), 1):
        data = record.data
        sheet.append([i, *[data[k] for k in keys],
                      *[Decimal(data[k]) for k in "net tax IGST CGST SGST total".split()],
                      record.upload.name, localtime(record.upload.created).replace(tzinfo=None)])
        for cell in sheet[i+1]:
            if cell.data_type == "f":
                cell.data_type = "s"
            if 13 <= cell.column <= 18:
                cell.number_format = '#,##0.00'
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="174B43")
        sheet.column_dimensions[get_column_letter(cell.column)].width = 42 if cell.column in (7,10,11,19) else 22
    sheet.freeze_panes = "C2"
    sheet.auto_filter.ref = sheet.dimensions
    output = BytesIO()
    book.save(output)
    output.seek(0)
    return FileResponse(output, as_attachment=True, filename="Invoices.xlsx")
