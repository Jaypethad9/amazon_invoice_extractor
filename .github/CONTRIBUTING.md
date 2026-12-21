# Contributing to Folio

Follow the [local setup](../README.md#quick-start) and use a branch for your change. Run these commands with the project virtual environment active.

```sh
python setup_ocr.py
python manage.py check
python manage.py makemigrations --check --dry-run
python manage.py test invoices
```

The tests use fictional PDFs in `examples/`, temporary media folders and a test database. Google token tests run locally without a Google account.

- For parser changes, include a regression test with fictional invoice text. Check the extracted tax components and workbook values.
- For account or storage changes, test access from a second account and deletion of an invoice in a shared PDF.
- For interface changes, check phone and desktop widths. Long values should wrap without horizontal scrolling or clipped controls.

In a pull request, describe the behavior you changed and the checks you ran. Use fictional data in screenshots. Report sensitive issues [privately](SECURITY.md).
