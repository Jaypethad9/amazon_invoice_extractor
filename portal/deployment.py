"""Single-instance deployment with persistent SQLite and private media."""

import os
from pathlib import Path

if not os.environ.get("DJANGO_SECRET_KEY"):
    raise RuntimeError("Set DJANGO_SECRET_KEY for deployment.")

from .settings import *  # noqa: E402,F403

DEBUG = False
ALLOWED_HOSTS = [
    host.strip()
    for host in os.environ.get("DJANGO_ALLOWED_HOSTS", "").split(",")
    if host.strip()
]
if os.getenv("RENDER_EXTERNAL_HOSTNAME"):
    ALLOWED_HOSTS.append(os.environ["RENDER_EXTERNAL_HOSTNAME"])
if not ALLOWED_HOSTS:
    raise RuntimeError("Set DJANGO_ALLOWED_HOSTS for deployment.")
MIDDLEWARE = list(MIDDLEWARE)
MIDDLEWARE.insert(1, "whitenoise.middleware.WhiteNoiseMiddleware")
STATIC_ROOT = BASE_DIR / "staticfiles"
STATIC_URL = "/static/"
MEDIA_ROOT = Path(os.environ.get("FOLIO_DATA_DIR", "/data"))
DATABASES["default"]["NAME"] = MEDIA_ROOT / "db.sqlite3"
SESSION_COOKIE_SECURE = True
CSRF_COOKIE_SECURE = True
