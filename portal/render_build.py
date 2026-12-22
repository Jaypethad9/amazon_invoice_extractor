"""Prepare private build artifacts for the disposable Render instance."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory

import django
from django.conf import settings
from django.core.management import call_command
from django.db import connections


def prepare():
    output = settings.RENDER_ASSETS
    output.mkdir(mode=0o700, exist_ok=True)
    # Always migrate a new, empty database. Never package a live database.
    with TemporaryDirectory(dir=output) as folder:
        seed = Path(folder) / "empty.sqlite3"
        settings.DATABASES["default"]["NAME"] = seed
        django.setup()
        try:
            call_command("migrate", interactive=False, verbosity=0)
        finally:
            connections.close_all()
        seed.replace(output / "empty.sqlite3")

    from invoices.demo import SAMPLES
    from invoices.parser import extract, render_page

    # Only the bundled fictional PDF is eligible for this cache.
    path = SAMPLES["batch"]
    with path.open("rb") as source:
        rows = extract(source)
    (output / "batch.json").write_text(json.dumps(rows), encoding="utf-8")
    for index, row in enumerate(rows, 1):
        with path.open("rb") as source:
            image, _, _ = render_page(source, row, row.get("_ocr_page"), width=960)
        (output / f"preview-{index}.png").write_bytes(image)
