from decimal import Decimal
from io import BytesIO
from uuid import uuid4

from django.contrib import messages
from django.db import transaction
from django.http import FileResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils.timezone import localtime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import Invoice, Upload
from .parser import extract


def workspace(request):
    return request.session.setdefault("workspace", uuid4().hex)


def save_upload(owner, file):
    if file.size > 10 * 1024**2 or not file.name.lower().endswith(".pdf"):
        raise ValueError
    rows = extract(file)
    file.seek(0)
    with transaction.atomic():
        upload = Upload.objects.create(owner=owner, name=file.name)
        for row in rows:
            identity = "|".join([owner, row["gst"] or row["seller"] or row["order"],
                                 row["number"].upper(), row["issued"] or row["date"]])
            _, created = Invoice.objects.get_or_create(
                identity=identity, defaults=dict(upload=upload, data=row))
            upload.repeated += int(not created)
        folder = "duplicate" if upload.repeated == len(rows) else "Scaned_pdfs"
        upload.pdf.save(f"{folder}/{owner}/{uuid4().hex}.pdf", file)


def home(request):
    owner = workspace(request)
    if request.method == "POST":
        for file in request.FILES.getlist("files"):
            try:
                save_upload(owner, file)
            except (ValueError, RuntimeError, OverflowError):
                messages.error(request, f"{file.name} — Unable to verify this PDF. Check its size, text and tax totals.")
        return redirect("/")
    uploads = Upload.objects.filter(owner=owner).order_by("-id").prefetch_related("rows")
    rows = [row for upload in uploads for row in upload.rows.all()]
    return render(request, "home.html", dict(uploads=uploads, rows=rows,
                  duplicates=sum(u.repeated for u in uploads),
                  total=sum(Decimal(r.data["total"]) for r in rows)))


def pdf(request, pk):
    upload = get_object_or_404(Upload, owner=workspace(request), pk=pk)
    return FileResponse(upload.pdf.open(), as_attachment=True, filename=upload.name)


def excel(request):
    book = Workbook()
    sheet = book.active
    sheet.title = "Invoices"
    sheet.append(["No.", "Invoice number", "Month", "Order date", "Invoice date",
                  "Order number", "Seller", "Seller GSTIN", "Buyer GSTIN", "Billing address",
                  "First product", "Tax rates", "Net", "Tax", "IGST", "CGST", "SGST",
                  "Total", "File", "Uploaded (IST)"])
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
