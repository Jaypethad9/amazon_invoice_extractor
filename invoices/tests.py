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

    def test_reset(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            other = Client()
            for client in (self.client, self.client, other):
                with (settings.BASE_DIR / "all_format_pdf/AMD2-585523.pdf").open("rb") as pdf:
                    client.post("/", {"files": pdf})
            files = [u.pdf for u in Upload.objects.order_by("id")]
            self.assertEqual(self.client.get("/reset/").status_code, 405)
            self.client.post("/reset/")
            self.assertEqual(Upload.objects.count(), 3)
            response = self.client.post("/reset/", {"confirm": "delete"}, follow=True)
            self.assertNotContains(response, "AMD2-585523")
            self.assertEqual(Upload.objects.count(), 1)
            self.assertEqual(Invoice.objects.count(), 1)
            self.assertEqual([f.storage.exists(f.name) for f in files], [False, False, True])
            self.assertContains(other.get("/"), "AMD2-585523")
            with (settings.BASE_DIR / "all_format_pdf/AMD2-585523.pdf").open("rb") as pdf:
                self.client.post("/", {"files": pdf})
            self.assertEqual(Invoice.objects.count(), 2)

    def test_individual_deletion(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            for path in ["all_format_pdf/AMD2-585523.pdf", "all_invoice.pdf"]:
                with (settings.BASE_DIR / path).open("rb") as pdf:
                    self.client.post("/", {"files": pdf})
            single, batch = Upload.objects.order_by("id")
            url = f"/invoice/{single.rows.get().pk}/delete/"
            self.assertContains(self.client.get("/"), url)
            self.assertEqual(self.client.get(url).status_code, 405)
            confirm = {"confirm": "delete"}
            self.assertEqual(Client().post(url, confirm).status_code, 404)
            self.client.post(url)
            self.assertTrue(single.rows.exists())
            self.client.post(url, confirm)
            self.assertFalse(single.pdf.storage.exists(single.pdf.name))
            self.assertFalse(Upload.objects.filter(pk=single.pk).exists())
            self.assertEqual(batch.rows.count(), 11)
            row = batch.rows.first()
            self.client.post(f"/invoice/{row.pk}/delete/", confirm)
            self.assertFalse(Invoice.objects.filter(pk=row.pk).exists())
            self.assertEqual(batch.rows.count(), 10)
            self.assertTrue(batch.pdf.storage.exists(batch.pdf.name))
            url = f"/upload/{batch.pk}/delete/"
            self.assertEqual(Client().post(url, confirm).status_code, 404)
            self.client.post(url, confirm)
            self.assertFalse(batch.pdf.storage.exists(batch.pdf.name))
            self.assertFalse(Invoice.objects.exists())
            self.assertFalse(Upload.objects.exists())

    def test_edit_invoice(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            with (settings.BASE_DIR / "all_invoice.pdf").open("rb") as pdf:
                self.client.post("/", {"files": pdf})
            invoice, other = Invoice.objects.order_by("id")[:2]
            url = f"/invoice/{invoice.pk}/edit/"
            self.assertContains(self.client.get("/"), url)
            self.assertContains(self.client.get(url), invoice.data["number"])
            self.assertEqual(Client().post(url, invoice.data).status_code, 404)
            self.assertContains(self.client.post(url, other.data), "already exists")
            invalid = dict(invoice.data, net="-10")
            self.assertContains(self.client.post(url, invalid), "errorlist")
            original = invoice.data
            invoice.refresh_from_db()
            self.assertEqual(invoice.data, original)
            data = dict(original, number="FIX-100", date="01.02.2025", net="100.50",
                        IGST="0", CGST="9", SGST="9", seller="Corrected seller")
            response = self.client.post(url, data, follow=True)
            self.assertContains(response, "FIX-100")
            invoice.refresh_from_db()
            self.assertIn("FIX-100", invoice.identity)
            self.assertEqual(invoice.data["total"], "118.50")
            self.assertEqual(Invoice.objects.get(pk=other.pk).data, other.data)
            excel = self.client.get("/excel/")
            sheet = load_workbook(BytesIO(b"".join(excel.streaming_content))).active
            self.assertEqual(sheet["B2"].value, "FIX-100")
            self.assertEqual(sheet["C2"].value, "February")
            self.assertEqual(sheet["G2"].value, "Corrected seller")
            self.assertEqual(sheet["N2"].value, 18)
            self.assertEqual(sheet["R2"].value, 118.5)

    def test_preview(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            with (settings.BASE_DIR / "all_invoice.pdf").open("rb") as pdf:
                self.client.post("/", {"files": pdf})
            invoice = Invoice.objects.get(data__number="IN-118")
            url = f"/invoice/{invoice.pk}/preview/"
            self.assertContains(self.client.get("/"), url)
            edit = self.client.get(f"/invoice/{invoice.pk}/edit/")
            self.assertContains(edit, f'data-src="{url}"')
            self.assertContains(edit, "preview.js")
            self.assertEqual(Client().get(url).status_code, 404)
            response = self.client.get(url)
            self.assertEqual(response["X-Page"], "3")
            self.assertEqual(response["X-Page-Count"], "21")
            self.assertTrue(response.content.startswith(b"\x89PNG"))
            self.assertEqual(self.client.get(url, {"page": 4})["X-Page"], "4")
            self.assertEqual(self.client.get(url, {"page": 22}).status_code, 404)
