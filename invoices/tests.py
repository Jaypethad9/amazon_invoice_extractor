from io import BytesIO
from tempfile import TemporaryDirectory
from django.test import TestCase, Client
from django.conf import settings
from openpyxl import load_workbook
from .models import Invoice, Upload


class Workflow(TestCase):
    def test_batch(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            for path in ["all_format_pdf/AMD2-585523.pdf", "all_invoice.pdf", "all_invoice.pdf"]:
                with (settings.BASE_DIR / path).open("rb") as file:
                    self.client.post("/", {"files": file})
            self.assertEqual(Invoice.objects.count(), 12)
            self.assertEqual(Upload.objects.last().repeated, 12)
            self.assertTrue(Upload.objects.last().pdf.name.startswith("duplicate/"))
            self.assertContains(self.client.get("/"), "AMD2-585523")
            self.assertEqual(Client().get("/pdf/1/").status_code, 404)
            excel = self.client.get("/excel/")
            sheet = load_workbook(BytesIO(b"".join(excel.streaming_content))).active
            self.assertEqual(sheet.max_row, 13)
            self.assertEqual(sheet["R2"].value, 1099)
            self.assertEqual(sheet["P2"].value, 83.82)

