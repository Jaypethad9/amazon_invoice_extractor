# Folio · Amazon Invoice Extractor

Folio turns Amazon India invoice PDFs, screenshots and photos into a searchable purchase history. Review GST and totals alongside the original documents, compare duplicate invoices and export selected records to Excel.

[**Open the live website**](https://folio-invoice-extractor.onrender.com/) · [**Try the guest demo**](https://folio-invoice-extractor.onrender.com/demo/) · [Quick start](#quick-start) · [User guide](docs/guide.md) · [Deployment](#deployment)

> **The public site uses temporary storage.** Render can take a moment to wake up after inactivity. A spin-down, restart or deployment clears accounts, sessions, uploads and invoice history. Use the [fictional samples](examples/) and download any exports you want to keep.

[![Folio dashboard with invoice totals, seller filters and Excel export](docs/dashboard.png)](https://folio-invoice-extractor.onrender.com/demo/)

Click the dashboard to explore 12 sample invoices and download an Excel workbook without signing in.

## What's new

- **Earlier image recognition.** On supported browsers, OCR starts when you select an image. Clicking **Scan invoices** reuses work already underway. Files are uploaded when you submit.
- **Less repeated processing.** When the browser provides a complete invoice that passes validation, the server skips resizing the image and running OCR again. For incomplete results, it can reread individual sections before trying a full scan.
- **Live progress.** Follow the current file, OCR stage and page progress. If a file fails, the remaining files in the batch can still finish.
- **Batch comparison.** Browse duplicate invoices with the arrow buttons or keyboard. **Differences only** highlights changed fields and remembers your preference for each invoice.

## Try it with sample invoices

The [read-only guest demo](https://folio-invoice-extractor.onrender.com/demo/) lets you explore 12 fictional invoices, view the original pages and download an Excel workbook without creating an account.

To try uploads, edits and duplicate detection, [create an account](https://folio-invoice-extractor.onrender.com/register/) or sign in with Google when available.

1. Scan [invoice.pdf](examples/invoice.pdf) in an empty account. Open **View** to compare the extracted details with the original.
2. Edit the billing address, then scan [batch.pdf](examples/batch.pdf). The batch includes the first invoice again. You should see **12 unique invoices and 1 skipped duplicate**.
3. Open **File history → Compare** and select **Differences only** to see your edit.
4. Filter by seller and choose **Export Excel** to download the columns you need.

<details>
<summary>See the duplicate comparison</summary>

![Folio highlights the corrected billing address beside the original](docs/compare.png)

</details>

## How it works

[PDF parser](invoices/parser.py) · [Browser OCR](invoices/static/browser-ocr.js) · [Server OCR](invoices/ocr.py) · [Excel export](invoices/exports.py)

### Upload and extract

Choose files, drag them onto the dashboard or use **Camera** on mobile. Each upload accepts up to **25 files**, **10 MB per file** and **100 pages per PDF or TIFF**. Still images can contain up to 25 megapixels per page. Common formats include PNG, JPEG, WebP, HEIC and TIFF. See the [full format list](docs/guide.md#supported-files).

| Input | How Folio reads it |
| --- | --- |
| PDF with selectable text | PyMuPDF extracts embedded text. Pattern matching identifies invoice fields without OCR. |
| Scanned or mixed PDF | Folio checks each page and sends only pages that need recognition through OCR. |
| Screenshot or photo | Tesseract.js reads the image in a browser worker. Django checks the results and uses server-side OCR when needed. |
| Identical repeat upload | Folio can reuse unchanged OCR records from the same account. |

The browser downloads OCR components from jsDelivr on first use. Recognition time depends on device speed, image quality and whether server processing is needed. For best results, capture the full invoice upright, in focus and without glare.

### Review and organize

The dashboard shows unique invoices, duplicates skipped and the total amount in INR. Search your records, filter by seller or open **File history** to find the source document.

Folio checks invoice details and tax totals, but OCR can still misread digits. Review records marked **OCR** against the original, especially GSTINs, invoice numbers and amounts. Edits update saved records and future exports while preserving the uploaded file.

Duplicate matching uses the seller, invoice number and issue date within each account. A repeat upload keeps the saved version, including your corrections. Use **Compare** to inspect differences.

### Export and manage files

Choose records and columns for an Excel workbook. Each row represents one invoice, even when the invoice contains several products.

| Group | Available columns |
| --- | --- |
| Invoice and order | Invoice number, issue date, order ID, order date, order month |
| Seller and buyer | Seller name, seller GSTIN, buyer GSTIN, billing address |
| Purchase and tax | First product description, net amount, tax rates, IGST, CGST, SGST, total tax, total amount |
| Tracking | Serial number, source filename, upload time in IST |

You can download originals, collect selected files in a ZIP, delete individual records or reset all scans. ZIP downloads include entire source files, so a shared PDF may contain invoices outside your selection.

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

`setup_ocr.py` downloads and verifies the English Tesseract model for server-side recognition. PyMuPDF includes the OCR engine. No separate Tesseract installation is required.

Local accounts and invoice records live in `db.sqlite3`. Folio stores original files in `Scaned_pdfs/` and `duplicate/`. See [configuration](docs/guide.md#configuration) for the Django signing key and optional Google sign-in.

## Deployment

The [live site](https://folio-invoice-extractor.onrender.com/) runs on Render. The [Render Blueprint](render.yaml) installs deployment dependencies, prepares the OCR model and collects static files. The [startup script](render-start.sh) opens the Gunicorn listener first. The [Django worker](portal/render_wsgi.py) applies migrations before it serves requests.

For long-term use, configure persistent storage for both the database and uploaded files. The [deployment guide](docs/guide.md#deployment) covers Render and self-hosted Linux.

## Project structure

| Area | Source |
| --- | --- |
| Guest demo and sample invoices | [Demo views](invoices/demo.py) · [Sample PDFs](examples/) |
| PDF parsing and previews | [parser.py](invoices/parser.py) |
| Image preparation and OCR | [Browser OCR](invoices/static/browser-ocr.js) · [Server OCR](invoices/ocr.py) |
| Uploads and duplicate detection | [uploads.py](invoices/uploads.py) |
| Live scan progress | [Django views](invoices/views.py) · [Dashboard JavaScript](invoices/static/dashboard.js) |
| Duplicate comparison | [Comparison template](invoices/templates/compare.html) · [Navigation controls](invoices/static/compare.js) |
| Excel output | [exports.py](invoices/exports.py) |
| Dashboard and account pages | [Templates](invoices/templates/) · [Static assets](invoices/static/) |
| Routes and settings | [portal](portal/) |

See [Contributing](.github/CONTRIBUTING.md) for checks and [Security](.github/SECURITY.md) for private reporting.

Folio is an independent project and is not affiliated with Amazon.
