import json
from io import BytesIO
from tempfile import TemporaryDirectory
from unittest.mock import patch

import fitz
from PIL import Image
from django.conf import settings
from django.contrib.auth.models import User
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase

from .models import Invoice, Upload
from .parser import extract, parse_scan


class ScanTests(TestCase):
    def test_complete_browser_result_still_requires_valid_image(self):
        from .parser import extraction_steps, finish

        def scan(content):
            file = SimpleUploadedFile("screen.png", content)
            return finish(extraction_steps(file, browser_pages={"1": "text"}))

        with patch("invoices.parser.browser_row", return_value={"number": "A-1"}), \
             patch.object(Image.Image, "thumbnail", side_effect=AssertionError("Unexpected resize")):
            self.assertEqual(scan(self.raster()), [{"number": "A-1"}])
            with self.assertRaises(ValueError):
                scan(b"broken")

    def test_browser_missing_date_reads_only_heading(self):
        from .ocr import read_columns

        known = dict.fromkeys(("seller", "gst", "billing", "buyer", "description", "number"), "known")
        with patch("invoices.ocr.recognize", side_effect=AssertionError("Unexpected OCR")), \
             patch("invoices.ocr.invoice_heading", return_value="Invoice Date: 21.02.2026"):
            fields = read_columns(Image.new("L", (700, 900)), {"sold": 100, "order": 500}, known=known)
        self.assertEqual(fields, {"issued": "21.02.2026"})

    def setUp(self):
        self.client.force_login(User.objects.create_user("reader"))
        self.sample = settings.BASE_DIR / "examples" / "invoice.pdf"

    def raster(self, fmt="png"):
        with fitz.open(str(self.sample)) as doc:
            return doc[0].get_pixmap(dpi=144).tobytes(fmt)

    @patch("invoices.parser.recognize", side_effect=AssertionError("Unexpected OCR"))
    def test_text_pdf_including_packing_slips(self, recognize):
        with (self.sample.parent / "batch.pdf").open("rb") as source:
            self.assertEqual(len(extract(source)), 12)
        recognize.assert_not_called()

    def test_scan_progress_after_each_file(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            content = self.sample.read_bytes()
            files = [SimpleUploadedFile(name, content) for name in ("one.pdf", "copy.pdf")]
            files.append(SimpleUploadedFile("bad.pdf", b"broken"))
            response = self.client.post("/", {"files": files}, HTTP_ACCEPT="application/x-ndjson")
            self.assertTrue(response.streaming)
            events = iter(response.streaming_content)
            self.assertEqual(json.loads(next(events))["finished"], 0)
            self.assertEqual(Upload.objects.count(), 0)
            self.assertEqual(json.loads(next(events)), {"pages": 0, "count": 1})
            self.assertEqual(json.loads(next(events)), {"pages": 1, "count": 1})
            self.assertEqual(json.loads(next(events))["finished"], 1)
            self.assertEqual(Upload.objects.count(), 1)
            tail = [json.loads(event) for event in events]
            self.assertEqual(tail[-2], {"finished": 3, "failed": 1})
            result = tail[-1]["result"]
            self.assertEqual(result["title"], "Review needed")
            self.assertIn("bad.pdf", result["error"])
            self.assertIn("Duplicates skipped: 1", result["message"])
            self.assertEqual(Invoice.objects.count(), 1)

    def test_image_workflow(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            content = self.raster()
            for _ in range(2):
                response = self.client.post(
                    "/", {"files": SimpleUploadedFile("invoice.PNG", content)}, follow=True
                )
                self.assertContains(response, "DEMO-001")
            invoice = Invoice.objects.get()
            self.assertEqual(invoice.data["total"], "1099.00")
            self.assertEqual(invoice.scanned_page, 1)
            self.assertEqual(Upload.objects.last().repeated, 1)
            self.assertContains(
                self.client.get(f"/upload/{Upload.objects.last().pk}/compare/"), "All fields match"
            )
            preview = self.client.get(f"/invoice/{invoice.pk}/preview/")
            self.assertEqual(preview["X-Page-Count"], "1")
            original = self.client.get(f"/pdf/{invoice.upload_id}/")
            self.assertEqual(b"".join(original.streaming_content), content)
            self.client.post(f"/invoice/{invoice.pk}/edit/", dict(invoice.data, seller="Edited"))
            invoice.refresh_from_db()
            self.assertEqual(invoice.data["seller"], "Edited")
            self.assertEqual(invoice.scanned_page, 1)

    def test_jpeg(self):
        row = extract(SimpleUploadedFile("photo.jpg", self.raster("jpg")))[0]
        self.assertEqual(row["tax"], "167.64")

    footer = "Please note that this invoice is not a demand for payment\nPage 2 of 2"

    @patch("invoices.parser.recognize", side_effect=AssertionError("Unexpected OCR"))
    def test_pdf_signature_page(self, recognize):
        with fitz.open(str(self.sample)) as doc:
            page = doc.new_page()
            page.insert_text((30, 200), self.footer + "\nAuthorized Signatory")
            page.insert_image(fitz.Rect(30, 30, 230, 85), stream=self.raster())
            content = doc.tobytes()
        self.assertEqual([row["number"] for row in extract(BytesIO(content))], ["DEMO-001"])
        recognize.assert_not_called()

    def test_mixed_pdf(self):
        with fitz.open(str(self.sample)) as doc:
            page = doc.new_page(width=800, height=600)
            page.insert_image(page.rect, stream=self.raster())
            page.insert_text((30, 550), self.footer, render_mode=3)
            content = doc.tobytes()
        rows = extract(BytesIO(content))
        self.assertEqual(len(rows), 2)
        self.assertNotIn("_ocr_page", rows[0])
        self.assertEqual(rows[1]["_ocr_page"], 2)
        self.assertEqual(rows[1]["total"], rows[0]["total"])

    def test_wrong_format_and_invalid_images(self):
        for name, content in [
            ("bad.png", b"oops"),
            ("fake.jpg", self.raster()),
            ("bad.svg", b"<svg/>"),
        ]:
            response = self.client.post(
                "/", {"files": SimpleUploadedFile(name, content)}, HTTP_ACCEPT="application/json"
            )
            self.assertEqual(response.status_code, 422)
        self.assertFalse(Upload.objects.exists())

    def test_additional_image_formats(self):
        with Image.open(BytesIO(self.raster())) as image:
            for fmt in ("WEBP", "BMP", "TIFF"):
                with self.subTest(fmt=fmt):
                    output = BytesIO()
                    image.save(output, fmt, lossless=True)
                    file = SimpleUploadedFile("receipt." + fmt.lower(), output.getvalue())
                    self.assertEqual(extract(file)[0]["total"], "1099.00")

    def test_ambiguous_currency_requires_consistent_amounts(self):
        text = (
            "Invoice Number : TEST-1\nOrder Date : 01.04.2026\n"
            "931.36 18% IGST 2167.64 31,099.00\nTOTAL: 4167.64 11,099.00"
        )
        with patch("invoices.parser.recognize", return_value=text):
            self.assertEqual(parse_scan(Image.new("L", (100, 100)), 1, False)["total"], "1099.00")
        with patch("invoices.parser.recognize", return_value=text.replace("11,099", "11,089")):
            with self.assertRaises(ValueError):
                parse_scan(Image.new("L", (100, 100)), 1, False)

    def test_zero_rate_requires_a_printed_zero(self):
        text = (
            "Invoice Number : TEST-8\nOrder Date : 01.04.2026\n"
            "100.00 {} IGST unreadable\nTOTAL: 0.00 100.00\n"
            "Amount in Words: One Hundred only"
        )
        for rate, expected in (("0%", "0% IGST"), ("0.0%", "0% IGST"), ("", ""), ("10%", "")):
            with self.subTest(rate=rate), patch("invoices.parser.recognize", return_value=text.format(rate)):
                row = parse_scan(Image.new("L", (100, 100)), 1, False)
                self.assertEqual(row["rates"], expected)

    def test_plain_letters_and_wide_model_glyphs_are_preserved(self):
        from .ocr import model_characters, restore_accents

        patch_image = Image.new("L", (36, 18), 255)
        self.assertEqual(restore_accents("Area", patch_image), "Area")
        for y in range(10):
            for x in (15, 23):
                patch_image.putpixel((x, y), 0)
        self.assertEqual(model_characters(patch_image, "ABO12", patch_image.getbbox()), "ABO12")

    def test_reject_repeated_tax_error(self):
        text = (
            "Invoice Number : TEST-2\nOrder Date : 01.04.2026\n"
            "18% IGST 27443.92\nTOTAL: 27443.92 48799.00"
        )
        with patch("invoices.parser.recognize", return_value=text):
            with self.assertRaises(ValueError):
                parse_scan(Image.new("L", (100, 100)), 1, False)

    def test_two_column_invoice(self):
        from PIL import ImageDraw

        from .ocr import read_columns

        image = Image.new("L", (700, 900), 255)
        grid = ImageDraw.Draw(image)
        for y in (655, 740):
            grid.line((10, y, 690, y), fill=0)
        for x in (10, 30, 360, 410, 470, 550, 690):
            grid.line((x, 655, x, 740), fill=0)
        sections = [
            "Sold By: Example Store\nGST Registration No: 12ABCDE1234F1Z1",
            "Billing Address : Demo Buyer\nExample City\nGST Registration No: unreadable",
            "GST Registration No: 34FGHIJ5678K1Z2",
            "Invoice Date\n: 21.02.2026",
            "Desk lamp\nwith cable | B012345678 (B012345678)\nHSN:1234",
        ]
        with patch("invoices.ocr.recognize", side_effect=sections):
            fields = read_columns(image, {"sold": 240, "shipping": 410, "order": 580})
        self.assertEqual(fields["seller"], "Example Store")
        self.assertEqual(fields["billing"], "Demo Buyer Example City")
        self.assertEqual(fields["gst"], "12ABCDE1234F1Z1")
        self.assertEqual(fields["buyer"], "34FGHIJ5678K1Z2")
        self.assertEqual(fields["issued"], "21.02.2026")
        self.assertEqual(fields["description"], "Desk lamp with cable")

    def test_missing_tax_row_uses_grid_and_checks_printed_total(self):
        from PIL import ImageDraw
        from .ocr import normalize, recover_tax_row
        from .parser import parse_invoice_page

        image = Image.new("L", (600, 800), 255)
        grid = ImageDraw.Draw(image)
        for y in (630, 680):
            grid.line((10, y, 580, y), fill=0)
        for x in (10, 28, 330, 370, 390, 430, 450, 478, 518, 580):
            grid.line((x, 630, x, 680), fill=0)
        header = "Invoice Number : SAMPLE-1\nOrder Date : 14.06.2024\nTOTAL:\n"
        with patch("invoices.ocr.recognize", return_value="%931.36 18% IGST %167.64 %1.099.00"):

            def scan(total):
                text = recover_tax_row(image, {"order": 540}, header + "1167.64|%" + total)
                return parse_invoice_page(normalize(text))

            self.assertEqual(scan("1,099.00")["IGST"], "167.64")
            with self.assertRaises(ValueError):
                scan("1,199.00")

    def test_discounted_shipping_and_split_tax(self):
        from PIL import ImageDraw
        from .ocr import read_grid
        from .parser import parse_invoice_page

        image = Image.new("L", (700, 830), 255)
        draw = ImageDraw.Draw(image)
        for y in (560, 590, 720, 744):
            draw.line((10, y, 690, y), fill=0)
        for x in (10, 26, 350, 395, 448, 470, 520, 550, 585, 635, 690):
            draw.line((x, 590, x, 720), fill=0)
        raw = (
            "Order Date:02.08.2026\n211.02 1 211.02\n"
            "Shipping Charges 33.90 -33.90 0.00\nTOTAL: 237.08 3249.00"
        )
        reads = [
            "%37.98|%249.00",
            "Invoice Number :TEST-1",
            "21.02 9% CGST 18.99 249.00 9% SGST 18.99 0.00 9% CGST 0.00",
        ]
        with patch("invoices.ocr.recognize", side_effect=reads):
            data = parse_invoice_page(read_grid(image, {"order": 480}, raw))
        self.assertEqual(data["total"], "249.00")
        self.assertEqual(data["CGST"], "18.99")
        self.assertEqual(data["SGST"], "18.99")
        with patch("invoices.ocr.recognize", side_effect=reads):
            with self.assertRaises(ValueError):
                read_grid(image, {"order": 480}, raw.replace("-33.90", "-30.00"))

    def test_zero_tax_currency_prefix(self):
        from .ocr import check_zero_tax_total

        raw = "1 %399.00 0% IGST %o.00_%399.00\nTOTAL: 0.00 3399.00\nAmount in Words:\n"
        row = {"net": "3399.00", "tax": "0.00", "total": "3399.00"}
        check_zero_tax_total(row, raw + "Three Thousand Three Hundred Ninety-nine only")
        self.assertEqual(row["total"], "3399.00")
        with self.assertRaises(ValueError):
            check_zero_tax_total(row, raw + "Four hundred only")
        with self.assertRaises(ValueError):
            check_zero_tax_total(
                row, raw.replace("%399.00", "%299.00") + "Three hundred ninety-nine only"
            )
        check_zero_tax_total(row, raw + "Three Hundred Ninety-nine only")
        self.assertEqual((row["net"], row["total"]), ("399.00", "399.00"))

    def test_phone_and_image_formats(self):
        from pillow_heif import register_heif_opener
        from .parser import render_page

        register_heif_opener(decode_threads=1)
        with Image.open(BytesIO(self.raster())) as image:
            for fmt, extension in [
                ("HEIF", "heic"),
                ("AVIF", "avif"),
                ("GIF", "gif"),
                ("JPEG2000", "jp2"),
                ("JPEG", "jfif"),
                ("PPM", "ppm"),
            ]:
                with self.subTest(fmt=fmt):
                    output = BytesIO()
                    image.save(output, fmt, quality=95)
                    file = SimpleUploadedFile("receipt." + extension, output.getvalue())
                    row = extract(file)[0]
                    self.assertEqual(row["total"], "1099.00")
                    file.seek(0)
                    self.assertEqual(render_page(file, row, 1)[1:], (1, 1))

    def test_multipage_tiff(self):
        from .parser import render_page

        with Image.open(BytesIO(self.raster())) as image:
            output = BytesIO()
            image.save(
                output, "TIFF", save_all=True, append_images=[image.copy()], compression="tiff_lzw"
            )
            file = SimpleUploadedFile("pages.tif", output.getvalue())
            rows = extract(file)
            self.assertEqual([row["_ocr_page"] for row in rows], [1, 2])
            file.seek(0)
            self.assertEqual(render_page(file, rows[1], 2)[1:], (2, 2))

    def test_repeat_scan_reuses_only_unchanged_rows_within_account(self):
        from .uploads import scan_source

        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            content = self.raster()

            def receipt():
                return SimpleUploadedFile("invoice.png", content)

            self.client.post("/", {"files": receipt()})
            record = Invoice.objects.get()
            with patch("invoices.parser.recognize", side_effect=AssertionError("Unexpected OCR")):
                self.client.post("/", {"files": receipt()})
                duplicate = Upload.objects.last()
                self.assertEqual(duplicate.repeated, 1)
                self.assertContains(
                    self.client.get(f"/upload/{duplicate.pk}/compare/"), "All fields match"
                )
            with patch("invoices.parser.read_scan", return_value=record.data) as scan:
                scan_source("different-owner", receipt())
                scan.assert_called_once()
            self.client.post(f"/invoice/{record.pk}/edit/", dict(record.data, seller="Edited"))
            self.assertContains(self.client.get(f"/upload/{duplicate.pk}/compare/"), "Edited")
            self.assertFalse(Upload.objects.get(pk=record.upload_id).ocr_digest)

    def test_alternative_labels_skip_ocr(self):
        with fitz.open() as document:
            document.new_page().insert_text(
                (40, 40),
                """Invoice No. : ALT-123
Order ID: 123-456
Order Date: 15 June 2026
Issued On: 2026-06-16
Supplier: Example Retail
GSTIN: 12ABCDE1234F1Z1
18% IGST INR 18.00
Grand Total: Rs. 18.00 INR 118.00""",
            )
            source = BytesIO(document.tobytes())
        with patch("invoices.parser.recognize", side_effect=AssertionError("Unexpected OCR")):
            row = extract(source)[0]
        self.assertEqual(row["number"], "ALT-123")
        self.assertEqual(row["date"], "15.06.2026")
        self.assertEqual(row["issued"], "16.06.2026")
        self.assertEqual(row["total"], "118.00")

    def test_animated_gif_rejected_before_ocr(self):
        output = BytesIO()
        Image.new("L", (40, 40), 0).save(
            output, "GIF", save_all=True, append_images=[Image.new("L", (40, 40), 255)]
        )
        with patch("invoices.parser.recognize", side_effect=AssertionError("Unexpected OCR")):
            with self.assertRaisesRegex(ValueError, "still image"):
                extract(SimpleUploadedFile("animated.gif", output.getvalue()))

    def test_dark_viewer_borders_only_affect_ocr(self):
        from .ocr import document_area

        image = Image.new("RGB", (460, 500), "#222222")
        image.paste("white", (90, 35, 370, 500))
        self.assertEqual(document_area(image).size, (280, 465))
        self.assertEqual(image.size, (460, 500))

    def test_shipping_total_requires_matching_words(self):
        from .ocr import paid_shipping

        text = (
            "100.00 5% IGST 5.00 105.00 Shipping Charges "
            "20.00 5% IGST 1.00 21.00 TOTAL: 26.00 3126.00 "
            "Amount in Words: One Hundred Twenty-six only"
        )
        self.assertTrue(paid_shipping(text).endswith("126.00"))
        mismatch = text.replace("Twenty-six", "Twenty-seven")
        self.assertEqual(paid_shipping(mismatch), mismatch)

    def test_gstin_ocr_substitutions_only_in_digit_positions(self):
        from .ocr import registration

        self.assertEqual(registration("GSTIN: O1ABCDE1O34F1Z9"), "01ABCDE1034F1Z9")
        self.assertEqual(registration("GSTIN: 01ABCDE1034F\n1Z9"), "01ABCDE1034F1Z9")
        self.assertEqual(registration("Missing GSTIN"), "")

    def test_phone_photo_edges_ignore_bright_toolbar(self):
        from PIL import ImageDraw
        from .ocr import camera_page

        image = Image.new("L", (600, 800), 20)
        draw = ImageDraw.Draw(image)
        draw.rectangle((240, 25, 360, 38), fill=240)
        draw.polygon([(20, 100), (580, 112), (570, 770), (20, 756)], fill=215)
        page = camera_page(image)
        self.assertAlmostEqual(page.width, 555, delta=3)
        self.assertAlmostEqual(page.height, 657, delta=3)
        self.assertGreater(page.crop((5, 5, 550, 650)).getextrema()[0], 220)
        self.assertEqual(image.getpixel((0, 0)), 20)
        self.assertIsNone(camera_page(Image.new("L", (600, 800), 255)))
