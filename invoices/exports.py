from decimal import Decimal
from io import BytesIO

from django.utils.timezone import localtime

from .models import FIELD_LABELS

TEXT_FIELDS = (
    "number",
    "month",
    "date",
    "issued",
    "order",
    "seller",
    "gst",
    "buyer",
    "billing",
    "description",
    "rates",
)
AMOUNT_FIELDS = ("net", "tax", "IGST", "CGST", "SGST", "total")
COLUMNS = ("serial", *TEXT_FIELDS, *AMOUNT_FIELDS, "file", "uploaded")
HEADINGS = {
    **FIELD_LABELS,
    "serial": "No.",
    "month": "Month",
    "description": "First product",
    "file": "File",
    "uploaded": "Uploaded (IST)",
}
WIDE_COLUMNS = {"seller", "billing", "description", "file"}


def invoice_workbook(records, columns=COLUMNS):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    book = Workbook()
    sheet = book.active
    sheet.title = "Invoices"
    sheet.append([HEADINGS[key] for key in columns])
    for key, cell in zip(columns, sheet[1]):
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="174B43")
        sheet.column_dimensions[cell.column_letter].width = 42 if key in WIDE_COLUMNS else 22

    for index, record in enumerate(records, 1):
        data = record.data
        uploaded = localtime(record.upload.created).replace(tzinfo=None)
        values = {**data, "serial": index, "file": record.upload.name, "uploaded": uploaded}
        sheet.append([Decimal(values[k]) if k in AMOUNT_FIELDS else values[k] for k in columns])
        for key, cell in zip(columns, sheet[index + 1]):
            # Invoice text and filenames beginning with "=" must stay literal in Excel.
            if cell.data_type == "f":
                cell.data_type = "s"
            if key in AMOUNT_FIELDS:
                cell.number_format = "#,##0.00"

    sheet.freeze_panes = "C2" if columns == COLUMNS else "A2"
    sheet.auto_filter.ref = sheet.dimensions
    output = BytesIO()
    book.save(output)
    output.seek(0)
    return output
