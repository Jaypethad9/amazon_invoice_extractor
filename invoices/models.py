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

