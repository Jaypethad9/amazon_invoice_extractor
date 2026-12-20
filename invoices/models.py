import secrets

from django.db import models

FIELD_LABELS = {
    "number": "Invoice number",
    "issued": "Invoice issued",
    "order": "Order ID",
    "seller": "Seller name",
    "gst": "Seller's GST",
    "buyer": "Buyer's GST",
    "billing": "Billing address",
    "rates": "Tax rates",
    "date": "Order date",
    "net": "Net amount",
    "tax": "Tax amount",
    "IGST": "IGST amount",
    "CGST": "CGST amount",
    "SGST": "SGST amount",
    "total": "Total amount",
}


class Upload(models.Model):
    owner = models.CharField(max_length=32, db_index=True)
    name = models.CharField(max_length=255)
    pdf = models.FileField(max_length=150)
    created = models.DateTimeField(auto_now_add=True)
    repeated = models.PositiveIntegerField(default=0)
    # Only complete, unedited OCR batches can supply reusable results.
    ocr_digest = models.CharField(max_length=64, db_index=True, blank=True, default="")
    ocr_count = models.PositiveSmallIntegerField(default=0)


class Invoice(models.Model):
    upload = models.ForeignKey(Upload, on_delete=models.CASCADE, related_name="rows")
    identity = models.CharField(max_length=180, unique=True)
    data = models.JSONField()

    @property
    def scanned_page(self):
        return self.data.get("_ocr_page")

    @property
    def detail_sections(self):
        groups = (
            ("Invoice & order", ("number", "issued", "order", "date", "month", "description")),
            ("Seller & billing", ("seller", "gst", "buyer", "billing")),
            ("Amounts & taxes", ("net", "rates", "IGST", "CGST", "SGST", "tax", "total")),
        )
        for title, keys in groups:
            yield title, [(FIELD_LABELS.get(k, k.capitalize()), self.data.get(k)) for k in keys]


class Workspace(models.Model):
    user = models.OneToOneField("auth.User", on_delete=models.CASCADE)
    key = models.CharField(max_length=32, unique=True)
    google_subject = models.CharField(max_length=255, unique=True, null=True, blank=True)
    nickname = models.CharField(max_length=32, blank=True)

    @classmethod
    def for_user(cls, user):
        workspace, _ = cls.objects.get_or_create(user=user, defaults={"key": new_workspace_key})
        return workspace

    def update_nickname(self, nickname):
        # An empty sign-in field leaves the existing nickname alone.
        if nickname and nickname != self.nickname:
            self.nickname = nickname
            self.save(update_fields=["nickname"])


def new_workspace_key():
    return secrets.token_hex(16)
