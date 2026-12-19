# Folio · Amazon Invoice Extractor

Turn Amazon India invoice PDFs and images into a filterable Excel workbook. Check a value against the original page, correct it once, and include the correction in future exports.

[Quick start](#quick-start) · [Try the demo](#try-the-demo) · [Configuration](#configuration) · [Contributing](CONTRIBUTING.md)

![Folio dashboard showing 12 fictional invoices, tax amounts, filters and Excel export](docs/dashboard.png)

## What you can do

| Task | How Folio handles it |
| --- | --- |
| Scan a batch | Extract invoice numbers, order details, addresses, GSTINs, tax rates, IGST, CGST, SGST and totals. |
| Verify a record | View the PDF alongside the fields. Review old and new values before saving edits. |
| Check duplicates | Open **File history → Compare** to see differences between an upload and the current saved record. |
| Find a purchase | Search or filter by order date, seller, seller or buyer GSTIN, and total amount. |
| Export a report | Choose invoices, date range and columns for an Excel workbook, or download source files as a ZIP. |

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

The [examples](examples/) folder contains fictional invoices. Start in an empty account.

1. Upload [invoice.pdf](examples/invoice.pdf) and click **Scan invoices**. Open **View** to check invoice `DEMO-001`.
2. Edit the billing address and confirm the change.
3. Scan [batch.pdf](examples/batch.pdf). It includes the first invoice again. You should now have **12 unique invoices and 1 skipped duplicate**.
4. Open **File history → Compare** on the batch. The billing address you edited should be highlighted.
5. Filter by seller, choose **Select visible**, then **Export Excel**. Try just invoice number, tax amount and total amount.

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
- ZIP downloads include entire source files. A shared PDF may contain unselected invoices.
- Keep uploaded documents, exports, databases and local configuration out of Git. Use the fictional examples in bug reports.

**Local development only.** The supplied settings enable debug mode and store media under the project root. Before hosting, configure production settings, restrict access to uploaded files, and keep private media outside publicly served directories.

## Container deployment

Build the provided Dockerfile on a Linux host. It installs the model at build time and serves the application with Gunicorn and WhiteNoise. At runtime, set DJANGO_SECRET_KEY to a persistent random secret and DJANGO_ALLOWED_HOSTS to your comma-separated hostnames. Supply these through your hosting platform. Do not put them in the image.

```sh
docker build -t folio .
docker run --rm -p 127.0.0.1:8000:8000 -e DJANGO_SECRET_KEY -e DJANGO_ALLOWED_HOSTS -v folio-data:/data folio
```

Place the container behind an HTTPS proxy. Secure session and CSRF cookies require HTTPS. The server uses PORT (default 8000), runs migrations at startup and requires a persistent writable /data volume for SQLite and private uploads. Use a single instance with this configuration. Limit request sizes and configure proxy timeouts for batch scans. OCR is synchronous and CPU-intensive, so start with small batches and measure before increasing concurrency. No paid OCR service is required.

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
