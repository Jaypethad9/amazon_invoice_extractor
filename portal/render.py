"""Single-instance Render demo with disposable SQLite and private uploads."""

from tempfile import gettempdir
from pathlib import Path

from .deployment import *  # noqa: F403

SECURE_PROXY_SSL_HEADER = ("HTTP_X_FORWARDED_PROTO", "https")
SECURE_SSL_REDIRECT = True
SECURE_HSTS_SECONDS = 3600

data_dir = Path(gettempdir()) / "folio"
data_dir.mkdir(mode=0o700, exist_ok=True)
DATABASES["default"]["NAME"] = data_dir / "db.sqlite3"
MEDIA_ROOT = data_dir / "uploads"
RENDER_ASSETS = BASE_DIR / ".render-assets"
