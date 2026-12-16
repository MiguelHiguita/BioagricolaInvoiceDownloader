# BioagricolaInvoiceDownloader

Standalone script that downloads the latest utility invoices (gas and sanitation) from the Bioagricola del Llano / Llanogas customer portal by replaying its HTTP calls with `requests.Session`, with no browser involved.

## What it does

- Reads contract numbers from a spreadsheet in `mapping/` (column `Contrato`, filtered by the `Comercializador` column).
- Queries the portal for every contract and downloads each invoice as a PDF into `output/`.
- Writes an Excel log of every processed contract (status, period, value, due date, file) and archives the previous one.
- Retries failed requests with increasing waits and keeps per-run info and error logs.

## How it works

- The portal's JSON endpoint is called with a session that sends the same headers a browser would (`User-Agent`, `Referer`, `Origin`).
- The response lists invoices; depending on the segment, the PDF is requested with a form POST (gas) or a JSON report request (sanitation), and the first bytes are validated as `%PDF`.
- Certificates come from the Windows store through `truststore` when available.
- If the Excel log cannot be written, rows are saved to a local CSV backup.

## Tech stack

Python 3, requests, truststore, openpyxl, pandas.

## Project structure

```
src/main.py
mapping/    spreadsheet with the contracts (not versioned)
output/     downloaded PDFs (created at runtime)
logs/       run logs and Excel history (created at runtime)
requirements.txt
```

## Setup

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Put one `.xlsx` file in `mapping/` with the columns `Contrato`, `Comercializador` and optionally `Centro de costo`. Contract numbers are padded with a leading `0` to build the 12-character query code. To skip the spreadsheet, fill the `CONTRATOS` list in `src/main.py`. The script uses no credentials or environment variables.

## Usage

```
python src/main.py
```

## Note

This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

Author: Miguel Angel Gonzalez Higuita
