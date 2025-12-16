# Mini Mercado Sinai - NFe Backend

Backend API for Brazilian NFe (Nota Fiscal Eletronica) finder application with real SEFAZ integration.

## Features

- Upload PFX/P12 digital certificate with password
- Fetch NFe documents from SEFAZ DF-e Distribution service
- List purchases with product details
- Search for new purchases
- Export data to XLSX format

## Requirements

- Python 3.12+
- Poetry

## Installation

```bash
# Install dependencies
poetry install
```

## Running Locally

```bash
# Start the development server
poetry run fastapi dev app/main.py
```

The API will be available at http://localhost:8000

## API Endpoints

- `POST /api/upload-certificate` - Upload PFX certificate with password
- `GET /api/purchases` - List all purchases
- `GET /api/purchases/{id}` - Get purchase details with products
- `POST /api/search-new` - Search for new purchases from SEFAZ
- `GET /api/export-xlsx` - Export all data to XLSX
- `DELETE /api/reset` - Reset all data

## Important Notes

- This application connects to the real SEFAZ production environment
- Your certificate must be a valid A1 certificate (.pfx or .p12 file)
- Data is stored in memory and will be lost when the server restarts
- Full NFe XMLs with product details require "Manifestacao do Destinatario" to be performed on the invoices
