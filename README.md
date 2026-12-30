# Invoice Generator

A local invoice and customer-management application written in Python, FastAPI, Jinja2 and ReportLab. Includes a legacy Tkinter desktop generator.

## Features
- Create invoices with multiple line items, automatic numbering and PDF exports.
- Track payments, customer history and sales prospects.
- Store records in LibreOffice Calc (ODS) with locking, atomic saves and backups.
- Optionally send invoices via SMTP.

## Quick start
Python 3.11+:
```sh
python -m pip install -r requirements.txt
python app.py
```
Visit http://localhost:8000. On Windows, `install_and_run.bat` also installs dependencies and launches the server.

Copy `.env.example` to `.env` and configure your business and optional SMTP credentials. Existing records, invoices and credentials are not included. The PDF can use a custom `logo.png` supplied locally. The legacy desktop app can be launched using `python invoice_generator.py`.

Optional Docker deployment: run `docker compose up -d` and visit http://localhost:8080/invoice/.

## Security
This is a single-user local app with no built-in user authentication. Keep it on localhost or behind a trusted private network and authenticated HTTPS reverse proxy. Never expose the HTTP interface directly to the internet. Back up the ignored data and invoices folders; do not commit customer records, SMTP credentials, or generated PDFs.
