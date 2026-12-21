from io import BytesIO
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from django.conf import settings
from django.contrib.auth.models import User
from django.test import Client, TestCase, override_settings
from openpyxl import load_workbook

from .models import Invoice, Upload


class Workflow(TestCase):
    def setUp(self):
        self.client.force_login(User.objects.create_user("first"))
        self.other = Client()
        self.other.force_login(User.objects.create_user("second"))

    def test_mobile_invoice_controls(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            with (settings.BASE_DIR / "examples/invoice.pdf").open("rb") as source:
                self.client.post("/", {"files": source})
            dashboard = self.client.get("/")
            self.assertContains(dashboard, 'capture="environment"')
            self.assertContains(dashboard, 'aria-label="Invoice shortcuts"')
            self.assertContains(dashboard, '<details open>', count=3)
            invoice = Invoice.objects.get()
            fields = [label for _, group in invoice.detail_sections for label, _ in group]
            self.assertEqual(len(set(fields)), 17)
            editor = self.client.get(f"/invoice/{invoice.pk}/edit/")
            self.assertContains(editor, 'class="edit-actions"')
            for page in (dashboard, editor):
                self.assertContains(page, 'aria-label="Full-screen preview"')

    def test_batch(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            for path in ["examples/invoice.pdf", "examples/batch.pdf", "examples/batch.pdf"]:
                with (settings.BASE_DIR / path).open("rb") as file:
                    self.client.post("/", {"files": file})
            self.assertEqual(Invoice.objects.count(), 12)
            self.assertEqual(Upload.objects.last().repeated, 12)
            self.assertTrue(Upload.objects.last().pdf.name.startswith("duplicate/"))
            self.assertContains(self.client.get("/"), "DEMO-001")
            self.assertEqual(self.other.get("/pdf/1/").status_code, 404)
            excel = self.client.get("/excel/")
            sheet = load_workbook(BytesIO(b"".join(excel.streaming_content))).active
            self.assertEqual(sheet.max_row, 13)
            self.assertEqual(sheet["R2"].value, 1099)
            self.assertEqual(sheet["P2"].value, 83.82)

    def test_selected_invoices(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            with (settings.BASE_DIR / "examples/batch.pdf").open("rb") as pdf:
                self.client.post("/", {"files": pdf})
            first, second = Invoice.objects.order_by("pk")[:2]
            selection = {"ids": f"{first.pk},{second.pk}"}
            for action in ("excel", "zip", "delete"):
                response = self.other.post(
                    "/bulk/", dict(selection, action=action, confirm="delete")
                )
                self.assertEqual(response.status_code, 404)
            excel = self.client.post(
                "/bulk/", dict(selection, action="excel", columns=["number", "total"])
            )
            sheet = load_workbook(BytesIO(b"".join(excel.streaming_content))).active
            self.assertEqual(
                list(sheet.values),
                [
                    ("Invoice number", "Total amount"),
                    (first.data["number"], float(first.data["total"])),
                    (second.data["number"], float(second.data["total"])),
                ],
            )
            response = self.client.post("/bulk/", dict(selection, action="zip"))
            with ZipFile(BytesIO(b"".join(response.streaming_content))) as archive:
                self.assertEqual(len(archive.namelist()), 1)
                self.assertEqual(
                    archive.read(archive.namelist()[0]),
                    (settings.BASE_DIR / "examples/batch.pdf").read_bytes(),
                )
            self.assertEqual(
                self.client.post("/bulk/", dict(selection, action="delete")).status_code, 400
            )
            self.assertEqual(Invoice.objects.count(), 12)
            self.client.post("/bulk/", dict(selection, action="delete", confirm="delete"))
            self.assertEqual(Invoice.objects.count(), 10)
            self.assertTrue(first.upload.pdf.storage.exists(first.upload.pdf.name))
            remaining = ",".join(str(row.pk) for row in Invoice.objects.all())
            with patch("django.db.models.fields.files.FieldFile.delete", side_effect=OSError):
                response = self.client.post(
                    "/bulk/", {"ids": remaining, "bulk_action": "delete", "confirm": "delete"}
                )
                self.assertEqual(response.json()["title"], "Review needed")
                self.assertEqual(Invoice.objects.count(), 10)
            self.client.post("/bulk/", {"ids": remaining, "bulk_action": "delete", "confirm": "delete"})
            self.assertFalse(Upload.objects.exists())
            self.assertFalse(first.upload.pdf.storage.exists(first.upload.pdf.name))

    def test_compare_mixed_pdf(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            for path in ("examples/invoice.pdf", "examples/batch.pdf"):
                with (settings.BASE_DIR / path).open("rb") as pdf:
                    self.client.post("/", {"files": pdf})
            url = f"/upload/{Upload.objects.last().pk}/compare/"
            self.assertEqual(self.other.get(url).status_code, 404)
            self.assertContains(self.client.get(url), "All fields match", count=1)
            saved = Invoice.objects.first()
            saved.data["billing"] = "Corrected address"
            saved.save()
            response = self.client.get(url)
            self.assertContains(response, "Corrected address")
            self.assertContains(response, "1 difference")
            saved.delete()
            self.assertContains(self.client.get(url), "could not be matched")

    def test_reset(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            other = self.other
            for client in (self.client, self.client, other):
                with (settings.BASE_DIR / "examples/invoice.pdf").open("rb") as pdf:
                    client.post("/", {"files": pdf})
            files = [u.pdf for u in Upload.objects.order_by("id")]
            self.assertEqual(self.client.get("/reset/").status_code, 405)
            self.client.post("/reset/")
            self.assertEqual(Upload.objects.count(), 3)
            response = self.client.post("/reset/", {"confirm": "delete"}, follow=True)
            self.assertNotContains(response, "DEMO-001")
            self.assertEqual(Upload.objects.count(), 1)
            self.assertEqual(Invoice.objects.count(), 1)
            self.assertEqual([f.storage.exists(f.name) for f in files], [False, False, True])
            self.assertContains(other.get("/"), "DEMO-001")
            with (settings.BASE_DIR / "examples/invoice.pdf").open("rb") as pdf:
                self.client.post("/", {"files": pdf})
            self.assertEqual(Invoice.objects.count(), 2)

    def test_individual_deletion(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            for path in ["examples/invoice.pdf", "examples/batch.pdf"]:
                with (settings.BASE_DIR / path).open("rb") as pdf:
                    self.client.post("/", {"files": pdf})
            single, batch = Upload.objects.order_by("id")
            url = f"/invoice/{single.rows.get().pk}/delete/"
            self.assertContains(self.client.get("/"), url)
            self.assertEqual(self.client.get(url).status_code, 405)
            confirm = {"confirm": "delete"}
            self.assertEqual(self.other.post(url, confirm).status_code, 404)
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
            self.assertEqual(self.other.post(url, confirm).status_code, 404)
            self.client.post(url, confirm)
            self.assertFalse(batch.pdf.storage.exists(batch.pdf.name))
            self.assertFalse(Invoice.objects.exists())
            self.assertFalse(Upload.objects.exists())

    def test_edit_invoice(self):
        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            with (settings.BASE_DIR / "examples/batch.pdf").open("rb") as pdf:
                self.client.post("/", {"files": pdf})
            invoice, other = Invoice.objects.order_by("id")[:2]
            url = f"/invoice/{invoice.pk}/edit/"
            self.assertContains(self.client.get("/"), url)
            self.assertContains(self.client.get(url), invoice.data["number"])
            self.assertEqual(self.other.post(url, invoice.data).status_code, 404)
            self.assertContains(self.client.post(url, other.data), "already exists")
            invalid = dict(invoice.data, net="-10")
            self.assertContains(self.client.post(url, invalid), "errorlist")
            original = invoice.data
            invoice.refresh_from_db()
            self.assertEqual(invoice.data, original)
            data = dict(
                original,
                number="FIX-100",
                date="01.02.2025",
                net="100.50",
                IGST="0",
                CGST="9",
                SGST="9",
                seller="Corrected seller",
            )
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
            with (settings.BASE_DIR / "examples/batch.pdf").open("rb") as pdf:
                self.client.post("/", {"files": pdf})
            invoice = Invoice.objects.get(data__number="DEMO-002")
            url = f"/invoice/{invoice.pk}/preview/"
            self.assertContains(self.client.get("/"), url)
            edit = self.client.get(f"/invoice/{invoice.pk}/edit/")
            self.assertContains(edit, f'data-src="{url}"')
            self.assertContains(edit, "preview.js")
            self.assertEqual(self.other.get(url).status_code, 404)
            response = self.client.get(url)
            self.assertEqual(response["X-Page"], "3")
            self.assertEqual(response["X-Page-Count"], "21")
            self.assertTrue(response.content.startswith(b"\x89PNG"))
            self.assertEqual(self.client.get(url, {"page": 4})["X-Page"], "4")
            self.assertEqual(self.client.get(url, {"page": 22}).status_code, 404)
            compressed = self.client.get(url, HTTP_ACCEPT="image/webp, image/png;q=0.8")
            self.assertEqual(compressed["Content-Type"], "image/webp")
            from PIL import Image, ImageChops

            original = Image.open(BytesIO(response.content))
            decoded = Image.open(BytesIO(compressed.content))
            self.assertIsNone(ImageChops.difference(original, decoded).getbbox())
            scaled = self.client.get(url, {"width": 1000}, HTTP_ACCEPT="image/webp")
            self.assertEqual(scaled["X-Page"], "3")
            self.assertEqual(Image.open(BytesIO(scaled.content)).width, 1000)
            self.assertIn("no-store", scaled["Cache-Control"])
            self.assertEqual(self.client.get(url, {"width": "bad"}).status_code, 404)

    def test_navigation(self):
        for debug in (True, False):
            with override_settings(DEBUG=debug):
                missing = self.client.get("/unknown-address/")
                self.assertContains(missing, "Return to dashboard", status_code=404)
                self.assertContains(missing, "mailto:jpethad9@gmail.com", status_code=404)
        home = self.client.get("/")
        self.assertContains(home, '<a href="/">Dashboard</a>', html=True)
        self.assertContains(home, '<a href="#top">Back to top ↑</a>', html=True)
        self.assertContains(home, 'rel="icon"')
        self.assertNotContains(home, "placeholder=")
        self.assertNotContains(home, "tel:")
        self.assertContains(self.client.post("/", {}, follow=True), "Choose at least one PDF")
        self.assertContains(self.client.get("/"), 'id="upload"')

    def test_dashboard_links(self):
        import re
        from urllib.parse import urlsplit

        from django.contrib.staticfiles import finders

        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            with (settings.BASE_DIR / "examples/invoice.pdf").open("rb") as pdf:
                home = self.client.post("/", {"files": pdf}, follow=True)
            self.assertContains(home, "Invoices added: 1")
            edit = self.client.get(f"/invoice/{Invoice.objects.get().pk}/edit/")
            missing = self.client.get("/missing/")
            for page in (home, edit, missing):
                html = page.content.decode()
                self.assertIn('name="description"', html)
                for url in re.findall(r'(?:href|src)="([^"]+)"', html):
                    link = urlsplit(url)
                    if link.scheme == "mailto":
                        self.assertEqual(link.path, "jpethad9@gmail.com")
                    elif link.path.startswith("/static/"):
                        self.assertTrue(finders.find(link.path.removeprefix("/static/")), url)
                    elif link.fragment:
                        target = home if link.path == "/" else page
                        self.assertIn(f'id="{link.fragment}"', target.content.decode())
                    else:
                        result = self.client.get(url)
                        self.assertEqual(result.status_code, 200, url)
                        result.close()


class GuestDemoTests(TestCase):
    def test_demo_reads_samples_without_creating_records(self):
        with self.assertNumQueries(0):
            self.assertContains(self.client.get("/demo/"), "Juniper Studio")
            self.assertContains(self.client.get("/demo/?invoice=12"), "Maple Paper Co")
            self.assertEqual(self.client.get("/demo/preview/12/")["Content-Type"], "image/png")
            response = self.client.get("/demo/excel/")
            sheet = load_workbook(BytesIO(b"".join(response.streaming_content))).active
            self.assertEqual(sheet.max_row, 13)
            self.assertEqual(sheet["B13"].value, "DEMO-012")
            for sample in ("invoice", "batch"):
                pdf = self.client.get(f"/samples/{sample}/")
                self.assertTrue(b"".join(pdf.streaming_content).startswith(b"%PDF"))

    def test_demo_only_accepts_bundled_samples(self):
        for url in ("/samples/private/", "/demo/?invoice=0", "/demo/preview/13/"):
            self.assertEqual(self.client.get(url).status_code, 404)
        self.assertEqual(self.client.post("/demo/").status_code, 405)


class AccountTests(TestCase):
    def test_private_routes(self):
        self.assertContains(self.client.get("/"), 'href="/demo/"')
        self.assertRedirects(self.client.post("/"), "/login/?next=/", fetch_redirect_response=False)
        for url in [
            "/excel/",
            "/pdf/1/",
            "/invoice/1/preview/",
            "/invoice/1/edit/",
            "/invoice/1/delete/",
            "/upload/1/delete/",
            "/reset/",
        ]:
            self.assertRedirects(
                self.client.get(url), "/login/?next=" + url, fetch_redirect_response=False
            )
        self.assertEqual(self.client.post("/reset/", {"confirm": "delete"}).status_code, 302)

    def test_registration_and_returning_user(self):
        password = "Sample-Only-78!Test"
        credentials = {"username": "tester", "password1": password, "password2": password}
        session = self.client.session
        session["workspace"] = "previous"
        session.save()
        Upload.objects.create(owner="previous", name="previous.pdf")
        self.assertNotContains(self.client.get("/register/"), 'name="email"')
        self.assertNotContains(self.client.get("/login/"), "Forgot password")
        self.assertContains(self.client.get("/register/"), "import_scans")
        self.assertContains(
            self.client.post("/register/", dict(credentials, password2="wrong")), "errorlist"
        )
        home = self.client.post("/register/", dict(credentials, import_scans="on"), follow=True)
        self.assertContains(home, "previous.pdf")
        self.assertTrue(User.objects.get(username="tester").check_password(password))
        self.assertEqual(self.client.get("/logout/").status_code, 405)
        self.assertRedirects(self.client.post("/logout/"), "/login/")
        self.assertNotContains(self.client.get("/login/"), "previous.pdf")
        self.assertContains(self.client.post("/register/", credentials), "errorlist")
        bad = self.client.post("/login/", {"username": "tester", "password": "wrong"})
        self.assertContains(bad, "errorlist")
        new_device = Client()
        home = new_device.post("/login/", {"username": "tester", "password": password}, follow=True)
        self.assertContains(home, "previous.pdf")
        self.assertContains(home, "Log out")

    def test_email_routes_removed(self):
        for url in (
            "/verify/",
            "/register/complete/",
            "/forgot-password/",
            "/reset-password/complete/",
        ):
            self.assertEqual(self.client.get(url).status_code, 404)


@override_settings(GOOGLE_CLIENT_ID="12345-folio.apps.googleusercontent.com")
class GoogleTests(TestCase):
    def setUp(self):
        from cryptography.hazmat.primitives import serialization
        from cryptography.hazmat.primitives.asymmetric import rsa
        from google.auth import crypt

        key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        self.signer = crypt.RSASigner(key, key_id="test")
        public = key.public_key().public_bytes(
            serialization.Encoding.PEM, serialization.PublicFormat.SubjectPublicKeyInfo
        )
        certs = patch("google.oauth2.id_token._fetch_certs", return_value={"test": public})
        certs.start()
        self.addCleanup(certs.stop)

    def credential(self, **overrides):
        import time

        from google.auth import jwt

        now = int(time.time())
        claims = {
            "iat": now,
            "exp": now + 300,
            "iss": "https://accounts.google.com",
            "aud": settings.GOOGLE_CLIENT_ID,
            "sub": "123456789",
            "email": "owner@example.org",
            "email_verified": True,
            "nonce": self.client.session["google_nonce"],
        }
        claims.update(overrides)
        return jwt.encode(self.signer, claims).decode()

    def test_google_login(self):
        local = User.objects.create_user("local", email="owner@example.org")
        self.assertContains(self.client.get("/login/"), "accounts.google.com/gsi/client")
        token = self.credential()
        self.assertRedirects(self.client.post("/google/sign-in/", {"credential": token}), "/")
        pk = self.client.session["_auth_user_id"]
        self.assertNotEqual(str(local.pk), pk)
        self.assertFalse(User.objects.get(pk=pk).has_usable_password())
        self.client.logout()
        self.client.get("/register/")
        self.assertRedirects(self.client.post("/google/sign-in/", {"credential": token}), "/login/")
        self.client.post("/google/sign-in/", {"credential": self.credential()})
        self.assertEqual(self.client.session["_auth_user_id"], pk)

    def test_reject_invalid(self):
        for invalid in [
            {"nonce": "wrong"},
            {"aud": "wrong"},
            {"email_verified": False},
            {"exp": 1},
        ]:
            self.client.get("/login/")
            result = self.client.post(
                "/google/sign-in/", {"credential": self.credential(**invalid)}
            )
            self.assertRedirects(result, "/login/")
        self.assertFalse(User.objects.exists())

    def test_connect_and_keep_password(self):
        user = User.objects.create_user("original", password="test-credential")
        self.client.force_login(user)
        self.client.get("/")
        key = user.workspace.key
        self.client.get("/connect-google/")
        self.client.post("/google/sign-in/", {"credential": self.credential(), "password": "wrong"})
        self.assertIsNone(user.workspace.google_subject)
        self.client.get("/connect-google/")
        self.client.post(
            "/google/sign-in/", {"credential": self.credential(), "password": "test-credential"}
        )
        self.client.logout()
        self.client.get("/login/")
        self.client.post("/google/sign-in/", {"credential": self.credential()})
        self.assertEqual(self.client.session["_auth_user_id"], str(user.pk))
        self.assertEqual(User.objects.get(pk=user.pk).workspace.key, key)
        self.client.logout()
        self.assertTrue(self.client.login(username="original", password="test-credential"))

    def test_google_clock_difference(self):
        import time

        self.client.get("/login/")
        token = self.credential(iat=int(time.time()) + 5)
        self.assertRedirects(self.client.post("/google/sign-in/", {"credential": token}), "/")
        self.client.logout()
        for claim in ({"iat": int(time.time()) + 90}, {"exp": int(time.time()) - 90}):
            self.client.get("/login/")
            token = self.credential(**claim)
            self.assertRedirects(
                self.client.post("/google/sign-in/", {"credential": token}), "/login/"
            )
            self.assertNotIn("_auth_user_id", self.client.session)

    @override_settings(ALLOWED_HOSTS=["localhost", "127.0.0.1", "testserver"])
    def test_local_google_origin(self):
        response = self.client.get("/login/?next=/", HTTP_HOST="127.0.0.1:8000")
        self.assertRedirects(
            response, "http://localhost:8000/login/?next=/", fetch_redirect_response=False
        )
        for path in ("/login/", "/register/"):
            page = self.client.get(path, HTTP_HOST="localhost:8000")
            self.assertEqual(page["Referrer-Policy"], "strict-origin-when-cross-origin")
        self.assertEqual(self.client.get("/")["Referrer-Policy"], "same-origin")


class InteractionTests(TestCase):
    def test_confirmed_actions(self):
        from django.core.files.uploadedfile import SimpleUploadedFile

        self.client.force_login(User.objects.create_user("reviewer"))

        def post(path, data):
            return self.client.post(path, data, HTTP_ACCEPT="application/json")

        with TemporaryDirectory() as folder, self.settings(MEDIA_ROOT=folder):
            invalid = SimpleUploadedFile("bad.txt", b"not an invoice")
            self.assertEqual(post("/", {"files": invalid}).status_code, 422)
            with (settings.BASE_DIR / "examples/invoice.pdf").open("rb") as pdf:
                response = post("/", {"files": [pdf, SimpleUploadedFile("bad.txt", b"bad")]})
            self.assertEqual(response.json()["title"], "Review needed")
            record = Invoice.objects.get()
            url = f"/invoice/{record.pk}/edit/"
            self.assertEqual(post(url, {"number": "no"}).status_code, 422)
            self.assertNotEqual(Invoice.objects.get().data["number"], "no")
            result = post(url, dict(record.data, seller="Corrected"))
            self.assertEqual(result.json()["title"], "Invoice updated")
            self.assertEqual(Invoice.objects.get().data["seller"], "Corrected")
            result = post(f"/invoice/{record.pk}/delete/", {"confirm": "delete"})
            self.assertEqual(result.json()["title"], "File deleted")
            self.assertFalse(Upload.objects.exists())
            self.assertEqual(
                post("/reset/", {"confirm": "delete"}).json()["title"], "Scans cleared"
            )


@override_settings(GOOGLE_CLIENT_ID="12345-folio.apps.googleusercontent.com")
class NicknameTests(TestCase):
    def test_username_nickname(self):
        password = "New-Example-79!updated"
        credentials = {
            "username": "author",
            "password1": password,
            "password2": password,
            "nickname": "Ari",
        }
        for url in ("/login/", "/register/"):
            self.assertContains(self.client.get(url), 'id="id_nickname"')
        response = self.client.post("/register/", credentials, follow=True)
        self.assertContains(response, "<span>Ari</span>")
        self.client.logout()
        response = self.client.post(
            "/login/", {"username": "author", "password": password}, follow=True
        )
        self.assertContains(response, "<span>Ari</span>")
        self.client.logout()
        self.client.post(
            "/login/", {"username": "author", "password": "incorrect", "nickname": "Bad"}
        )
        self.assertEqual(User.objects.get().workspace.nickname, "Ari")
        self.client.post("/login/", {"username": "author", "password": password, "nickname": "Jo"})
        self.assertEqual(User.objects.get().workspace.nickname, "Jo")
        self.assertContains(self.client.post("/nickname/", {"nickname": "Z" * 33}), "errorlist")
        self.assertContains(
            self.client.post("/nickname/", {"nickname": "Sam"}, follow=True), "<span>Sam</span>"
        )
        self.assertContains(
            self.client.post("/nickname/", {"nickname": ""}, follow=True), "<span>author</span>"
        )

    @patch("invoices.google_login.verify")
    def test_google_nickname(self, verify):
        for nickname in ("Jay", "", "Jai"):
            self.client.get("/login/")
            verify.return_value = {
                "sub": "123",
                "nonce": self.client.session["google_nonce"],
                "email_verified": True,
                "given_name": "John",
            }
            response = self.client.post(
                "/google/sign-in/", {"credential": "test", "nickname": nickname}, follow=True
            )
            self.assertContains(response, "<span>" + (nickname or "Jay") + "</span>")
            self.client.logout()
        self.assertEqual(User.objects.count(), 1)
