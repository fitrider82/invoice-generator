# Invoice Manager

A self-hosted business operations platform for managing customers, prospects, invoices, expenses, and payments. Built with Python, FastAPI, SQLite, Jinja2, ReportLab, and Leaflet.

## Application preview

![Invoice Manager — guided invoice creation](assets/invoice-dashboard.png)

## Features

- Guided invoice creation, estimates, recurring invoices, payment reminders, PDF generation, and SMTP email.
- Customer and prospect management, address verification, business-card OCR, local business searches, and interactive maps.
- Payments, expenses, receipts, attachments, reporting, and recently deleted records.
- Password authentication, signed sessions, daily automated backup verification, activity logging, and a health endpoint.
- Transactional SQLite storage and portable ODS exports with migration from legacy workbooks.
- Demo data mode, mobile-friendly PWA interface, local drafts, and Docker deployment.

## Quick start

Install Python 3.11+ (the Docker image uses Python 3.12).

```sh
python -m pip install -r requirements.txt
python app.py
```

Open http://localhost:8000 and create your first administrator account. Copy `.env.example` to `.env` to configure business details and optional SMTP or Tailscale integrations. On Windows, the provided installer and startup batch files are also available.

Business-card OCR requires Tesseract installed on the host (included in the Docker image). The legacy desktop generator remains available as `invoice_generator.py`.

### Docker

```sh
docker compose up -d --build
```

Open http://localhost:8080/invoice/. The included Caddy reverse proxy binds to loopback by default; use an authenticated HTTPS configuration and a trusted network for other devices.

## Data and privacy

Authentication is enabled by default. All live customer records, workbooks, receipts, backup archives, generated PDFs, settings, session secrets, and credentials are excluded from the repository. The included example dataset is fictional. Keep the private `data/` and `invoices/` directories backed up, and do not commit them or a populated `.env`.

This release mirrors the source of the current NAS deployment with privacy-safe defaults and portable local configuration. It is not a security-audited or internet-facing hosted service. See [Professional Upgrade](Professional_Upgrade.md) for additional implementation context.

## Testing

```sh
python -m pytest -q
```

The test suite covers password hashing, signed sessions, workflow states, backups, payment reconciliation, filename safety and demo-data isolation.

## Third-party components

The included Leaflet 1.9.4 library is distributed under the BSD 2-Clause License; see [its license](assets/LEAFLET-LICENSE.txt). Maps and geocoding use external services subject to their terms.
