"""Initialize the temporary Render database in the single Gunicorn worker."""

import os

from django.core.management import call_command
from django.core.wsgi import get_wsgi_application
from django.db import connections

os.environ.setdefault("DJANGO_SETTINGS_MODULE", "portal.render")

application = get_wsgi_application()
# Finish migrations before the worker accepts requests. Let startup fail if
# the schema cannot be prepared, rather than serving a broken login page.
call_command("migrate", interactive=False, skip_checks=True)
connections.close_all()
