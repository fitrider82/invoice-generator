# Professional application upgrade

## First launch

The application now requires an administrator account by default. After deployment,
open the normal Invoice Manager URL and create the first account. Passwords are
stored using PBKDF2-SHA256; the original password is never stored.

To temporarily disable authentication on a trusted local test environment only:

```env
APP_AUTH_ENABLED=false
```

## Storage

SQLite is now the transactional primary record store:

```text
data/NobarTech_Invoice_Manager.sqlite3
```

On first launch, existing ODS invoice, customer, and prospect records are migrated
automatically. ODS files continue to be updated as portable LibreOffice exports.

## Backups and health

- A verified backup is created automatically when the latest backup is over 24 hours old.
- The running application checks hourly, so daily protection does not depend on a container restart.
- Backup ZIP files include SQLite, ODS exports, settings, activity, email history, and PDFs.
- `/invoice/health` supplies a Docker-compatible health response.
- The Settings backup tools continue to support manual creation and restoration.

## Invoice workflow

- Estimates can be converted into draft invoices.
- Invoices support draft, sent, viewed, unpaid, partial, paid, overdue, and void states.
- Existing invoices can be duplicated as drafts.
- Payment method, payment date, and payment reference are retained with the invoice.
- Outstanding invoices can send a dedicated payment-reminder email.

## iPhone installation

In Safari, open the Invoice Manager, tap **Share**, then **Add to Home Screen**.
The installed PWA uses the uploaded company logo and supports offline page caching
and local invoice/prospect drafts.

## Tests

Run:

```bash
pytest -q
```

The initial suite verifies password storage, signed sessions, workflow states,
backup integrity, and coordinate validation contracts.
