# Folio · Amazon Invoice Extractor

Turn Amazon India invoice PDFs into a filterable Excel workbook. Check a value against the original page, correct it once, and include the correction in future exports.

[Quick start](#quick-start) · [Try the demo](#try-the-demo) · [Configuration](#configuration) · [Contributing](CONTRIBUTING.md)

![Folio dashboard showing 12 fictional invoices, tax amounts, filters and Excel export](docs/dashboard.png)

## What you can do

| Task | How Folio handles it |
| --- | --- |
| Scan a batch | Extract invoice numbers, order details, addresses, GSTINs, tax rates, IGST, CGST, SGST and totals. |
| Verify a record | View the PDF alongside the fields. Review old and new values before saving edits. |
| Check duplicates | Open **File history → Compare** to see differences between an upload and the current saved record. |
| Find a purchase | Search or filter by order date, seller, seller or buyer GSTIN, and total amount. |
| Export a report | Choose invoices, date range and columns for an Excel workbook, or download source PDFs as a ZIP. |

**Input limits** · Up to 25 PDFs per upload, 10 MB and 100 pages per file. Folio reads selectable text from supported invoice layouts. Image-only scans need OCR first. Password-protected PDFs are unsupported.

## Quick start

Tested with Python 3.12 and Django 5.2. SQLite is included with standard Python installations. The frontend uses Django templates, CSS and JavaScript and needs no build step.

Clone the repository or open the extracted source folder in a terminal.

```sh
git clone https://github.com/Jaypethad9/amazon_invoice_extractor.git
cd amazon_invoice_extractor
```

### Windows PowerShell

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe manage.py migrate
.\.venv\Scripts\python.exe manage.py runserver
```

### macOS and Linux

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python manage.py migrate
python manage.py runserver
```

Open [localhost:8000](http://localhost:8000/) and choose **Create account**. A username and password are enough to try every invoice feature.

## Try the demo

The [examples](examples/) folder contains fictional invoices. Start in an empty account.

1. Upload [invoice.pdf](examples/invoice.pdf) and click **Scan invoices**. Open **View** to check invoice `DEMO-001`.
2. Edit the billing address and confirm the change.
3. Scan [batch.pdf](examples/batch.pdf). It includes the first invoice again. You should now have **12 unique invoices and 1 skipped duplicate**.
4. Open **File history → Compare** on the batch. The billing address you edited should be highlighted.
5. Filter by seller, choose **Select visible**, then **Export Excel**. Try just invoice number, tax amount and total amount.

Folio matches invoices within an account using seller identity, invoice number and issue date, with fallbacks for missing fields. Comparisons use the current record. Changing a matching field or deleting the original can prevent a later match.

## Configuration

Both settings are optional for local development. Set them in the environment before starting Django. The application does not automatically load a `.env` file.

| Variable | Purpose | Local fallback |
| --- | --- | --- |
| `DJANGO_SECRET_KEY` | Django signing key | Generated once in `.folio-key` |
| `GOOGLE_CLIENT_ID` | Google sign-in web client ID | Read from `.google-client-id` if present |

For Google sign-in, configure a web client with `http://localhost:8000` as an authorized JavaScript origin. Save its public client ID in `.google-client-id` in the project root and reload the login page. No client secret is required.

## Storage and privacy

- SQLite stores accounts and invoice records in `db.sqlite3`. Uploaded PDFs are stored under `Scaned_pdfs/` and `duplicate/`. Mixed batches stay in the scanned folder.
- Edits update the database and future exports. Original PDFs and previously downloaded spreadsheets stay unchanged.
- ZIP downloads include entire source PDFs. A shared PDF may contain unselected invoices.
- Keep uploaded documents, exports, databases and local configuration out of Git. Use the fictional examples in bug reports.

**Local development only.** The supplied settings enable debug mode and store media under the project root. Before hosting, configure production settings, restrict access to uploaded files, and keep private media outside publicly served directories.

## Development

| Area | Source |
| --- | --- |
| PDF parsing and previews | [parser.py](invoices/parser.py) |
| Uploads and duplicate detection | [uploads.py](invoices/uploads.py) |
| Excel output | [exports.py](invoices/exports.py) |
| Dashboard and account pages | [Templates](invoices/templates/) · [Static assets](invoices/static/) |
| Routes and settings | [portal](portal/) |

See [Contributing](CONTRIBUTING.md) for checks and [Security](SECURITY.md) for private reporting.

Folio is an independent project and is not affiliated with Amazon.
