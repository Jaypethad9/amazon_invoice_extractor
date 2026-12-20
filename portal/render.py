"""Render web service backed by PostgreSQL and private S3-compatible storage."""

import os

import dj_database_url
from botocore.config import Config
from django.core.exceptions import ImproperlyConfigured
from django.db.backends.signals import connection_created
from django.dispatch import receiver

from .deployment import *  # noqa: F403

SECURE_PROXY_SSL_HEADER = ("HTTP_X_FORWARDED_PROTO", "https")
SECURE_SSL_REDIRECT = True
SECURE_HSTS_SECONDS = 3600

database = dj_database_url.parse(os.environ["DATABASE_URL"], conn_max_age=60)
if database["ENGINE"] != "django.db.backends.postgresql":
    raise ImproperlyConfigured("Render requires a PostgreSQL connection URL.")
database["CONN_HEALTH_CHECKS"] = True
database.setdefault("OPTIONS", {}).update(sslmode="require", connect_timeout=15)
DATABASES = {"default": database}


@receiver(connection_created)
def use_private_schema(sender, connection, **kwargs):
    # The session pooler preserves session settings across requests.
    with connection.cursor() as cursor:
        cursor.execute("SET search_path TO folio")


endpoint = os.environ["S3_ENDPOINT_URL"].rstrip("/")
if not endpoint.startswith("https://"):
    raise ImproperlyConfigured("Storage requires an HTTPS endpoint.")

STORAGES = {
    "default": {
        "BACKEND": "storages.backends.s3.S3Storage",
        "OPTIONS": {
            "endpoint_url": endpoint,
            "region_name": os.environ["S3_REGION"],
            "access_key": os.environ["S3_ACCESS_KEY_ID"],
            "secret_key": os.environ["S3_SECRET_ACCESS_KEY"],
            "bucket_name": os.environ["S3_BUCKET"],
            "default_acl": None,
            "querystring_auth": True,
            "max_memory_size": 1024 * 1024,
            "use_threads": False,
            "client_config": Config(
                signature_version="s3v4",
                s3={"addressing_style": "path"},
                request_checksum_calculation="when_required",
                response_checksum_validation="when_required",
            ),
        },
    },
    "staticfiles": {"BACKEND": "django.contrib.staticfiles.storage.StaticFilesStorage"},
}
