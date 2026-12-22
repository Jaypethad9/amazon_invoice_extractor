"""Initialize the temporary Render database in the single Gunicorn worker."""

import os
import shutil
from pathlib import Path
from tempfile import NamedTemporaryFile

from django.conf import settings
from django.core.management import call_command
from django.core.wsgi import get_wsgi_application
from django.db import connections

os.environ.setdefault("DJANGO_SETTINGS_MODULE", "portal.render")

application = get_wsgi_application()
database = Path(settings.DATABASES["default"]["NAME"])
seed = settings.RENDER_ASSETS / "empty.sqlite3"
if not database.exists() and seed.is_file():
    # Publish the complete copy atomically, without replacing an existing DB.
    with NamedTemporaryFile(dir=database.parent) as tmp:
        with seed.open("rb") as source:
            shutil.copyfileobj(source, tmp)
        tmp.flush()
        os.link(tmp.name, database)
else:
    # Worker restart with data, or a build without an initial database.
    call_command("migrate", interactive=False, skip_checks=True)
    connections.close_all()
