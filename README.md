# Folio · Amazon Invoice Extractor

Folio turns Amazon India invoices into a searchable purchase history and a customizable Excel workbook. Upload PDFs, screenshots or photos, verify GST and totals against the original, and spot repeat invoices before they affect your reports.

**Python 3.12 · Django 5.2 · SQLite · Offline Tesseract OCR · Excel export**

[Quick start](#quick-start) · [Try the demo](#try-the-demo) · [What's new](#whats-new) · [Features](#features) · [Deployment](#deployment) · [Contributing](CONTRIBUTING.md)

![Folio dashboard showing 12 fictional invoices, tax amounts, filters and Excel export](docs/dashboard.png)

## What's new

- **Compare a whole batch, one invoice at a time.** Open **File history → Compare**. The side buttons preview neighboring invoice numbers and match status. Click an arrow or focus the comparison and use **←** or **→**. Each invoice remembers its **Differences only** setting while you browse.
- **Follow a scan in real time.** The dashboard shows the current filename, PDF pages processed and completed files. The server reports progress as it works. Failed files count toward batch completion and are flagged for review.
- **Scan mixed PDFs and photos.** Folio reads embedded text first, uses OCR when needed and recognizes common Amazon continuation pages containing only a footer, logo or signature.

![Folio comparing a corrected billing address with a duplicate upload. The next invoice preview shows that all fields match.](docs/compare.png)

*The demo shows a billing address corrected after the first upload. The saved correction stays in place when the same invoice appears in a later batch.*

## Features

| Area | What you can do |
| --- | --- |
| Accounts | Register with a username and password, choose a nickname, or sign in with Google when configured. Each account has its own invoice history. |
| Dashboard | See unique invoice count, skipped duplicates and the total value of saved invoices in INR. Switch between invoice records and file history. |
| Uploads | Drag and drop files or use the file picker. Scan several invoices from one PDF, including a mix of selectable text and scanned pages. |
| Verification | Find records marked **OCR**, open **View** or **Edit**, and page through the original document alongside the extracted values. Review old and new values before confirming corrections. |
| Duplicates | Compare the current saved record with the incoming invoice, highlight changed fields and open either source file. Matching invoices are skipped automatically. |
| Search and filters | Search records and narrow results by order date range, seller name, seller or buyer GSTIN, and minimum or maximum total. |
| Excel reports | Export all invoices or a selection. Choose an order date range and the columns to include. Amounts are numeric cells you can sum in Excel. |
| File management | Download an original, select visible records for a ZIP or bulk deletion, delete a single invoice or upload, or reset the account's scan history. |
| Mobile review | Use the mobile menu, read stacked values on narrow screens and review one duplicate at a time. |

### What goes into Excel

The default workbook includes **17 invoice fields** and three tracking columns. You can deselect columns before downloading.

| Group | Columns |
| --- | --- |
| Invoice and order | Invoice number, invoice issue date, order ID, order date, order month |
| Parties and purchase | Seller name, seller GSTIN, buyer GSTIN, billing address, first product description |
| Amounts and GST | Net amount, tax rates, IGST, CGST, SGST, total tax amount, total amount |
| Tracking | Serial number, source filename, upload time in IST |

Each row represents one invoice. The product column describes the first item. Invoice totals cover the whole invoice.

### Supported files

**Input limits** · Up to 25 files per upload, 10 MB per file and 100 pages per PDF or TIFF. Folio reads selectable text first and uses offline English OCR for scanned pages and images. Supported images include PNG, JPEG/JFIF, WebP, HEIC/HEIF, AVIF, GIF, BMP, JPEG 2000, PBM, PGM, PPM and multi-page TIFF. Use still images up to 25 megapixels per page. Password-protected PDFs are unsupported.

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
.\.venv\Scripts\python.exe setup_ocr.py
.\.venv\Scripts\python.exe manage.py migrate
.\.venv\Scripts\python.exe manage.py runserver
```

### macOS and Linux

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python setup_ocr.py
python manage.py migrate
python manage.py runserver
```

Open [localhost:8000](http://localhost:8000/) and choose **Create account**. A username and password are enough to try every invoice feature.

## Try the demo

Select **Try guest demo** on the landing page to inspect 12 fictional invoices, compare fields against the original pages and download an Excel workbook. The read-only demo uses the PDF parser without creating accounts or saving records.

To test uploads, edits and duplicate detection, start in an empty account with the [examples](examples/) PDFs.

1. Upload [invoice.pdf](examples/invoice.pdf) and click **Scan invoices**. Open **View** to check invoice `DEMO-001`.
2. Edit the billing address and confirm the change.
3. Scan [batch.pdf](examples/batch.pdf). It includes the first invoice again. You should now have **12 unique invoices and 1 skipped duplicate**.
4. Open **File history → Compare** on the batch. Turn on **Differences only** to isolate the corrected address.
5. Upload the same batch again. Open **Compare** on the newest upload to browse all 12 duplicates with the side buttons. The unique invoice count stays at 12.
6. Return to **Invoices**, filter by seller, choose **Select visible**, then **Export Excel**. Try just invoice number, tax amount and total amount.

Folio matches invoices within an account using seller identity, invoice number and issue date, with fallbacks for missing fields. Comparisons use the current record. Changing a matching field or deleting the original can prevent a later match.

## Offline OCR

The setup script downloads the [English Tesseract model](https://github.com/tesseract-ocr/tessdata_fast/tree/4.1.0) once and checks its SHA-256 digest. The PyMuPDF wheel includes Tesseract. No separate executable, OpenCV, API key or external invoice processing is required. To use a preinstalled model, set TESSDATA_PREFIX to the directory containing eng.traineddata.

Folio checks embedded text on each PDF page before rendering scans. Identical OCR uploads can reuse an intact, unedited batch within the same workspace. This uses a file fingerprint and existing rows. No separate copy of the extracted text is stored. Older uploads without fingerprints need a fresh scan. Pillow adjusts orientation, size and contrast. Each OCR record is marked for review. Check identifiers, dates and prices against the original before exporting. OCR can misread characters, especially in shadows or angled photos. Use upright, sharply focused images with the entire invoice visible. Unsupported layouts and inconsistent totals can fail verification. A failed invoice page prevents that file from being saved.

## Configuration

Both settings are optional for local development. Set them in the environment before starting Django. The application does not automatically load a `.env` file.

| Variable | Purpose | Local fallback |
| --- | --- | --- |
| `DJANGO_SECRET_KEY` | Django signing key | Generated once in `.folio-key` |
| `GOOGLE_CLIENT_ID` | Google sign-in web client ID | Read from `.google-client-id` if present |

For Google sign-in, configure a web client with `http://localhost:8000` as an authorized JavaScript origin. Save its public client ID in `.google-client-id` in the project root and reload the login page. No client secret is required.

## Storage and privacy

- SQLite stores accounts and invoice records in `db.sqlite3`. Uploaded originals are stored under `Scaned_pdfs/` and `duplicate/`. Mixed batches stay in the scanned folder.
- Edits update the database and future exports. Original PDFs and previously downloaded spreadsheets stay unchanged.
- Deleting one invoice keeps a shared source file while other records still use it. **Reset all scans** permanently removes the account's stored uploads and invoice records.
- ZIP downloads include entire source files. A shared PDF may contain unselected invoices.
- Keep uploaded documents, exports, databases and local configuration out of Git. Use the fictional examples in bug reports.

**Local development only.** The supplied settings enable debug mode and store media under the project root. Before hosting, configure production settings, restrict access to uploaded files, and keep private media outside publicly served directories.

## Deployment

### Render Free demo

[Deploy with Render](https://render.com/deploy?repo=https://github.com/Jaypethad9/amazon_invoice_extractor) using the included Blueprint. Startup runs Django migrations on local SQLite. Private uploads and the database live in separate paths under the temporary directory.

**Data is temporary.** [Render Free](https://render.com/docs/free) spins down after 15 idle minutes. A spin-down, restart or redeploy clears accounts, sessions, invoice history and uploads. Use sample invoices and download exports before leaving. Register again after a reset or sign in with Google to create a fresh workspace.

Username login works by default. For Google login, set `GOOGLE_CLIENT_ID` in Render and register the exact HTTPS origin in Google's authorized JavaScript origins, without a path or trailing slash.

### Self-hosted Linux

On a Linux host, set `DJANGO_SETTINGS_MODULE=portal.deployment`, a persistent random `DJANGO_SECRET_KEY`, and a comma-separated `DJANGO_ALLOWED_HOSTS` list. Set `FOLIO_DATA_DIR` to a private, writable, persistent directory for SQLite and uploads. Keep it outside the static directory.

```sh
python -m pip install -r requirements-deploy.txt
python setup_ocr.py
python manage.py collectstatic --noinput
python manage.py migrate --noinput
gunicorn portal.wsgi:application --bind 127.0.0.1:8000 --workers 1 --threads 3 --timeout 240
```

Use one instance behind an HTTPS proxy on the same host. Disable response buffering for live scan progress and configure request limits and timeouts for batch uploads.

## Development

| Area | Source |
| --- | --- |
| PDF parsing and previews | [parser.py](invoices/parser.py) |
| Image preparation and OCR | [ocr.py](invoices/ocr.py) |
| Uploads and duplicate detection | [uploads.py](invoices/uploads.py) |
| Live scan progress | [Django views](invoices/views.py) · [Dashboard JavaScript](invoices/static/dashboard.js) |
| Duplicate comparison | [Comparison template](invoices/templates/compare.html) · [Navigation controls](invoices/static/compare.js) |
| Excel output | [exports.py](invoices/exports.py) |
| Dashboard and account pages | [Templates](invoices/templates/) · [Static assets](invoices/static/) |
| Routes and settings | [portal](portal/) |

See [Contributing](CONTRIBUTING.md) for checks and [Security](SECURITY.md) for private reporting.

Folio is an independent project and is not affiliated with Amazon.
