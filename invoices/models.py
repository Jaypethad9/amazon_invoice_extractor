from django.db import models


class Upload(models.Model):
    owner = models.CharField(max_length=32, db_index=True)
    name = models.CharField(max_length=255)
    pdf = models.FileField(max_length=150)
    created = models.DateTimeField(auto_now_add=True)
    repeated = models.PositiveIntegerField(default=0)


class Invoice(models.Model):
    upload = models.ForeignKey(Upload, on_delete=models.CASCADE, related_name="rows")
    identity = models.CharField(max_length=180, unique=True)
    data = models.JSONField()



    @property
    def details(self):
        labels = {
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
        return [(labels.get(key, key), value) for key, value in self.data.items()]

class Workspace(models.Model):
    user = models.OneToOneField("auth.User", on_delete=models.CASCADE)
    key = models.CharField(max_length=32, unique=True)
    google_subject = models.CharField(max_length=255, unique=True, null=True, blank=True)
    nickname = models.CharField(max_length=32, blank=True)
