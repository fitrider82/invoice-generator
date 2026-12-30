from __future__ import annotations

import json
import mimetypes
import re
import sqlite3
import uuid
import calendar
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse


APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
DATABASE_PATH = DATA_DIR / "NobarTech_Invoice_Manager.sqlite3"
ATTACHMENT_DIR = DATA_DIR / "attachments"
RECEIPT_DIR = DATA_DIR / "expense_receipts"
ACTIVE_DATASET_PATH = DATA_DIR / ".active_dataset"

router = APIRouter(prefix="/api/operations", tags=["operations"])


@contextmanager
def connection():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(DATABASE_PATH, timeout=30)
    db.row_factory = sqlite3.Row
    db.execute("PRAGMA journal_mode=WAL")
    db.execute("PRAGMA foreign_keys=ON")
    try:
        yield db
        db.commit()
    except Exception:
        db.rollback()
        raise
    finally:
        db.close()


def initialize_operations_schema() -> None:
    ATTACHMENT_DIR.mkdir(parents=True, exist_ok=True)
    RECEIPT_DIR.mkdir(parents=True, exist_ok=True)
    with connection() as db:
        db.executescript(
            """
            CREATE TABLE IF NOT EXISTS payments (
                payment_id TEXT PRIMARY KEY,
                invoice_number TEXT NOT NULL,
                amount REAL NOT NULL CHECK(amount > 0),
                method TEXT NOT NULL DEFAULT '',
                reference TEXT NOT NULL DEFAULT '',
                paid_at TEXT NOT NULL,
                notes TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS payments_invoice_idx ON payments(invoice_number);
            CREATE TABLE IF NOT EXISTS expenses (
                expense_id TEXT PRIMARY KEY,
                expense_date TEXT NOT NULL,
                vendor TEXT NOT NULL,
                category TEXT NOT NULL,
                amount REAL NOT NULL CHECK(amount >= 0),
                notes TEXT NOT NULL DEFAULT '',
                receipt_path TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS recurring_invoices (
                recurring_id TEXT PRIMARY KEY,
                customer_id TEXT NOT NULL DEFAULT '',
                customer_name TEXT NOT NULL,
                description TEXT NOT NULL,
                quantity REAL NOT NULL DEFAULT 1,
                rate REAL NOT NULL DEFAULT 0,
                frequency TEXT NOT NULL,
                next_run TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                last_generated TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS attachments (
                attachment_id TEXT PRIMARY KEY,
                owner_type TEXT NOT NULL,
                owner_id TEXT NOT NULL,
                original_name TEXT NOT NULL,
                stored_name TEXT NOT NULL,
                content_type TEXT NOT NULL DEFAULT '',
                uploaded_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS attachments_owner_idx ON attachments(owner_type, owner_id);
            """
        )
        for table in ("payments", "expenses", "recurring_invoices", "attachments"):
            columns = {row["name"] for row in db.execute(f"PRAGMA table_info({table})").fetchall()}
            if "dataset" not in columns:
                db.execute(f"ALTER TABLE {table} ADD COLUMN dataset TEXT NOT NULL DEFAULT 'prod'")


def current_dataset() -> str:
    try:
        value = ACTIVE_DATASET_PATH.read_text(encoding="utf-8").strip().lower()
    except OSError:
        value = "prod"
    return "test" if value == "test" else "prod"


def storage_id(record_id: str) -> str:
    return f"TEST-{record_id}" if current_dataset() == "test" and not record_id.startswith("TEST-") else record_id


def rows(query: str, parameters: tuple[Any, ...] = ()) -> list[dict[str, Any]]:
    with connection() as db:
        return [dict(row) for row in db.execute(query, parameters).fetchall()]


def clean_filename(value: str) -> str:
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(value).name).strip("._")
    return stem[:120] or "attachment"


def invoice_payload(invoice_number: str) -> dict[str, Any]:
    with connection() as db:
        row = db.execute("SELECT payload_json FROM invoices WHERE record_id=?", (storage_id(invoice_number),)).fetchone()
    if not row:
        raise HTTPException(404, "Invoice not found")
    return json.loads(row["payload_json"])


def synchronize_invoice_payment(invoice_number: str) -> dict[str, Any]:
    invoice = invoice_payload(invoice_number)
    paid = sum(float(item["amount"]) for item in rows(
        "SELECT amount FROM payments WHERE invoice_number=? AND dataset=?", (invoice_number, current_dataset())
    ))
    total = float(invoice.get("total") or 0)
    balance = max(total - paid, 0)
    invoice["amount_paid"] = round(paid, 2)
    invoice["balance_due"] = round(balance, 2)
    if paid > 0:
        invoice["status"] = "paid" if balance <= 0.005 else "partial"
    now = datetime.now().isoformat(sep=" ", timespec="seconds")
    invoice["updated_at"] = now
    with connection() as db:
        db.execute(
            "UPDATE invoices SET payload_json=?,updated_at=? WHERE record_id=?",
            (json.dumps(invoice, ensure_ascii=False), now, storage_id(invoice_number)),
        )
    return invoice


def add_months(value: date, months: int) -> date:
    month_index = value.month - 1 + months
    year = value.year + month_index // 12
    month = month_index % 12 + 1
    return date(year, month, min(value.day, calendar.monthrange(year, month)[1]))


def generate_due_recurring_invoices() -> list[str]:
    """Create draft invoices only; the user must review and email them."""
    initialize_operations_schema()
    generated: list[str] = []
    today = date.today()
    with connection() as db:
        schedules = db.execute(
            "SELECT * FROM recurring_invoices WHERE active=1 AND next_run<=? AND dataset=? ORDER BY next_run",
            (today.isoformat(), current_dataset()),
        ).fetchall()
        test_mode = current_dataset() == "test"
        existing_ids = [
            row[0][5:] if test_mode else row[0]
            for row in db.execute("SELECT record_id FROM invoices").fetchall()
            if row[0].startswith("TEST-") == test_mode
        ]
        sequence = max(
            [int(match.group(1)) for item in existing_ids if (match := re.fullmatch(r"INV-(\d+)", item))] or [0]
        )
        for schedule in schedules:
            sequence += 1
            invoice_number = f"INV-{sequence:04d}"
            customer: dict[str, Any] = {}
            if schedule["customer_id"]:
                customer_row = db.execute(
                    "SELECT payload_json FROM customers WHERE record_id=?", (storage_id(schedule["customer_id"]),)
                ).fetchone()
                if customer_row:
                    customer = json.loads(customer_row["payload_json"])
            quantity, rate = float(schedule["quantity"]), float(schedule["rate"])
            total = round(quantity * rate, 2)
            now = datetime.now().isoformat(sep=" ", timespec="seconds")
            payload = {
                "invoice_number": invoice_number, "invoice_date": today.isoformat(),
                "due_date": today.isoformat(), "customer_id": schedule["customer_id"],
                "customer_name": schedule["customer_name"], "company": customer.get("company", ""),
                "email": customer.get("email", ""), "phone": customer.get("phone", ""),
                "address": customer.get("address", ""), "status": "draft",
                "payment_terms": "Due on receipt", "payment_method": "", "payment_date": "",
                "payment_reference": "", "line_items_json": json.dumps([{
                    "description": schedule["description"], "quantity": quantity, "rate": rate, "amount": total
                }]), "subtotal": total, "tax_rate": 0, "tax": 0, "total": total,
                "notes": "Automatically generated recurring invoice draft.", "pdf_path": "",
                "created_at": now, "updated_at": now,
            }
            db.execute(
                "INSERT INTO invoices(record_id,payload_json,updated_at) VALUES(?,?,?)",
                (storage_id(invoice_number), json.dumps(payload, ensure_ascii=False), now),
            )
            run_date = date.fromisoformat(schedule["next_run"])
            frequency = schedule["frequency"].lower()
            next_run = (
                run_date + timedelta(days=7)
                if frequency == "weekly" else
                add_months(run_date, {"monthly": 1, "quarterly": 3, "yearly": 12}.get(frequency, 1))
            )
            db.execute(
                "UPDATE recurring_invoices SET next_run=?,last_generated=?,updated_at=? WHERE recurring_id=?",
                (next_run.isoformat(), today.isoformat(), now, schedule["recurring_id"]),
            )
            generated.append(invoice_number)
    return generated


def seed_test_operations(reset: bool = False) -> None:
    initialize_operations_schema()
    now = datetime.now().isoformat(sep=" ", timespec="seconds")
    with connection() as db:
        if reset:
            for table in ("payments", "expenses", "recurring_invoices", "attachments"):
                db.execute(f"DELETE FROM {table} WHERE dataset='test'")
        if db.execute("SELECT COUNT(*) FROM expenses WHERE dataset='test'").fetchone()[0]:
            return
        db.executemany(
            "INSERT INTO payments(payment_id,invoice_number,amount,method,reference,paid_at,notes,created_at,dataset) VALUES(?,?,?,?,?,?,?,?,?)",
            [
                ("demo-pay-1", "DEMO-0001", 450.0, "Credit card", "DEMO-TXN-1042", date.today().isoformat(), "Fictional demo payment", now, "test"),
                ("demo-pay-2", "DEMO-0003", 225.0, "Check", "DEMO-208", date.today().isoformat(), "Fictional partial payment", now, "test"),
            ],
        )
        db.executemany(
            "INSERT INTO expenses(expense_id,expense_date,vendor,category,amount,notes,receipt_path,created_at,updated_at,dataset) VALUES(?,?,?,?,?,?,?,?,?,?)",
            [
                ("demo-exp-1", date.today().isoformat(), "TechSupply Demo", "Equipment", 184.75, "Network installation materials", "", now, now, "test"),
                ("demo-exp-2", date.today().isoformat(), "CloudTools Demo", "Software", 49.00, "Monthly software subscription", "", now, now, "test"),
                ("demo-exp-3", date.today().isoformat(), "Fuel Station Demo", "Travel", 42.30, "Customer-site travel", "", now, now, "test"),
            ],
        )
        db.execute(
            "INSERT INTO recurring_invoices(recurring_id,customer_id,customer_name,description,quantity,rate,frequency,next_run,active,last_generated,created_at,updated_at,dataset) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
            ("demo-rec-1", "demo-customer-6", "Harborview Accounting", "Managed IT support plan", 1, 325.0, "monthly", add_months(date.today(), 1).isoformat(), 1, "", now, now, "test"),
        )


@router.get("/summary")
def operations_summary() -> dict[str, Any]:
    initialize_operations_schema()
    with connection() as db:
        dataset = current_dataset()
        expense_total = db.execute("SELECT COALESCE(SUM(amount),0) FROM expenses WHERE dataset=?", (dataset,)).fetchone()[0]
        payment_total = db.execute("SELECT COALESCE(SUM(amount),0) FROM payments WHERE dataset=?", (dataset,)).fetchone()[0]
        recurring_count = db.execute("SELECT COUNT(*) FROM recurring_invoices WHERE active=1 AND dataset=?", (dataset,)).fetchone()[0]
        attachment_count = db.execute("SELECT COUNT(*) FROM attachments WHERE dataset=?", (dataset,)).fetchone()[0]
    return {
        "payments_total": round(float(payment_total), 2),
        "expenses_total": round(float(expense_total), 2),
        "net_cash": round(float(payment_total) - float(expense_total), 2),
        "active_recurring": int(recurring_count),
        "attachments": int(attachment_count),
    }


@router.get("/payments")
def list_payments(invoice_number: str = "") -> dict[str, Any]:
    initialize_operations_schema()
    query = "SELECT * FROM payments WHERE dataset=?"
    parameters: tuple[Any, ...] = (current_dataset(),)
    if invoice_number:
        query += " AND invoice_number=?"
        parameters = (current_dataset(), invoice_number)
    query += " ORDER BY paid_at DESC, created_at DESC"
    return {"payments": rows(query, parameters)}


@router.post("/payments")
async def create_payment(request: Request) -> JSONResponse:
    initialize_operations_schema()
    form = await request.form()
    invoice_number = str(form.get("invoice_number") or "").strip()
    try:
        amount = round(float(form.get("amount") or 0), 2)
    except ValueError:
        raise HTTPException(400, "Enter a valid payment amount")
    if not invoice_number or amount <= 0:
        raise HTTPException(400, "Invoice and positive payment amount are required")
    invoice_payload(invoice_number)
    now = datetime.now().isoformat(sep=" ", timespec="seconds")
    payment_id = uuid.uuid4().hex
    with connection() as db:
        db.execute(
            "INSERT INTO payments(payment_id,invoice_number,amount,method,reference,paid_at,notes,created_at,dataset) VALUES(?,?,?,?,?,?,?,?,?)",
            (
                payment_id, invoice_number, amount, str(form.get("method") or "").strip(),
                str(form.get("reference") or "").strip(), str(form.get("paid_at") or date.today().isoformat()),
                str(form.get("notes") or "").strip(), now, current_dataset(),
            ),
        )
    invoice = synchronize_invoice_payment(invoice_number)
    return JSONResponse({"ok": True, "payment_id": payment_id, "invoice": invoice})


@router.delete("/payments/{payment_id}")
def delete_payment(payment_id: str) -> dict[str, Any]:
    with connection() as db:
        row = db.execute("SELECT invoice_number FROM payments WHERE payment_id=? AND dataset=?", (payment_id, current_dataset())).fetchone()
        if not row:
            raise HTTPException(404, "Payment not found")
        db.execute("DELETE FROM payments WHERE payment_id=? AND dataset=?", (payment_id, current_dataset()))
    invoice = synchronize_invoice_payment(row["invoice_number"])
    return {"ok": True, "invoice": invoice}


@router.get("/expenses")
def list_expenses() -> dict[str, Any]:
    initialize_operations_schema()
    return {"expenses": rows("SELECT * FROM expenses WHERE dataset=? ORDER BY expense_date DESC, created_at DESC", (current_dataset(),))}


@router.post("/expenses")
async def create_expense(request: Request) -> JSONResponse:
    initialize_operations_schema()
    form = await request.form()
    try:
        amount = round(float(form.get("amount") or 0), 2)
    except ValueError:
        raise HTTPException(400, "Enter a valid expense amount")
    vendor = str(form.get("vendor") or "").strip()
    if not vendor or amount < 0:
        raise HTTPException(400, "Vendor and valid amount are required")
    expense_id = uuid.uuid4().hex
    receipt_path = ""
    upload = form.get("receipt")
    if upload and getattr(upload, "filename", ""):
        original = clean_filename(upload.filename)
        stored = f"{expense_id}_{original}"
        data = await upload.read()
        if len(data) > 15 * 1024 * 1024:
            raise HTTPException(413, "Receipt exceeds 15 MB")
        (RECEIPT_DIR / stored).write_bytes(data)
        receipt_path = stored
    now = datetime.now().isoformat(sep=" ", timespec="seconds")
    with connection() as db:
        db.execute(
            "INSERT INTO expenses(expense_id,expense_date,vendor,category,amount,notes,receipt_path,created_at,updated_at,dataset) VALUES(?,?,?,?,?,?,?,?,?,?)",
            (
                expense_id, str(form.get("expense_date") or date.today().isoformat()), vendor,
                str(form.get("category") or "Other").strip(), amount,
                str(form.get("notes") or "").strip(), receipt_path, now, now, current_dataset(),
            ),
        )
    return JSONResponse({"ok": True, "expense_id": expense_id})


@router.delete("/expenses/{expense_id}")
def delete_expense(expense_id: str) -> dict[str, Any]:
    with connection() as db:
        row = db.execute("SELECT receipt_path FROM expenses WHERE expense_id=? AND dataset=?", (expense_id, current_dataset())).fetchone()
        if not row:
            raise HTTPException(404, "Expense not found")
        db.execute("DELETE FROM expenses WHERE expense_id=? AND dataset=?", (expense_id, current_dataset()))
    if row["receipt_path"]:
        (RECEIPT_DIR / row["receipt_path"]).unlink(missing_ok=True)
    return {"ok": True}


@router.get("/recurring")
def list_recurring() -> dict[str, Any]:
    initialize_operations_schema()
    return {"recurring": rows("SELECT * FROM recurring_invoices WHERE dataset=? ORDER BY active DESC,next_run,customer_name", (current_dataset(),))}


@router.post("/recurring")
async def create_recurring(request: Request) -> JSONResponse:
    initialize_operations_schema()
    form = await request.form()
    frequency = str(form.get("frequency") or "monthly").strip().lower()
    if frequency not in {"weekly", "monthly", "quarterly", "yearly"}:
        raise HTTPException(400, "Invalid frequency")
    customer_name = str(form.get("customer_name") or "").strip()
    description = str(form.get("description") or "").strip()
    if not customer_name or not description:
        raise HTTPException(400, "Customer and description are required")
    now = datetime.now().isoformat(sep=" ", timespec="seconds")
    recurring_id = uuid.uuid4().hex
    with connection() as db:
        db.execute(
            "INSERT INTO recurring_invoices(recurring_id,customer_id,customer_name,description,quantity,rate,frequency,next_run,active,last_generated,created_at,updated_at,dataset) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                recurring_id, str(form.get("customer_id") or "").strip(), customer_name, description,
                float(form.get("quantity") or 1), float(form.get("rate") or 0), frequency,
                str(form.get("next_run") or date.today().isoformat()), 1, "", now, now, current_dataset(),
            ),
        )
    return JSONResponse({"ok": True, "recurring_id": recurring_id})


@router.post("/recurring/{recurring_id}/toggle")
def toggle_recurring(recurring_id: str) -> dict[str, Any]:
    with connection() as db:
        row = db.execute("SELECT active FROM recurring_invoices WHERE recurring_id=? AND dataset=?", (recurring_id, current_dataset())).fetchone()
        if not row:
            raise HTTPException(404, "Recurring schedule not found")
        db.execute(
            "UPDATE recurring_invoices SET active=?,updated_at=? WHERE recurring_id=?",
            (0 if row["active"] else 1, datetime.now().isoformat(sep=" ", timespec="seconds"), recurring_id),
        )
    return {"ok": True}


@router.get("/attachments")
def list_attachments(owner_type: str, owner_id: str) -> dict[str, Any]:
    initialize_operations_schema()
    return {"attachments": rows(
        "SELECT * FROM attachments WHERE owner_type=? AND owner_id=? AND dataset=? ORDER BY uploaded_at DESC",
        (owner_type, owner_id, current_dataset()),
    )}


@router.post("/attachments")
async def create_attachment(request: Request) -> JSONResponse:
    initialize_operations_schema()
    form = await request.form()
    owner_type = str(form.get("owner_type") or "").strip()
    owner_id = str(form.get("owner_id") or "").strip()
    upload = form.get("file")
    if owner_type not in {"customer", "invoice", "prospect"} or not owner_id:
        raise HTTPException(400, "Valid record type and record are required")
    if not upload or not getattr(upload, "filename", ""):
        raise HTTPException(400, "Choose a file")
    data = await upload.read()
    if len(data) > 20 * 1024 * 1024:
        raise HTTPException(413, "Attachment exceeds 20 MB")
    attachment_id = uuid.uuid4().hex
    original = clean_filename(upload.filename)
    stored = f"{attachment_id}_{original}"
    (ATTACHMENT_DIR / stored).write_bytes(data)
    content_type = getattr(upload, "content_type", "") or mimetypes.guess_type(original)[0] or "application/octet-stream"
    uploaded_at = datetime.now().isoformat(sep=" ", timespec="seconds")
    with connection() as db:
        db.execute(
            "INSERT INTO attachments(attachment_id,owner_type,owner_id,original_name,stored_name,content_type,uploaded_at,dataset) VALUES(?,?,?,?,?,?,?,?)",
            (attachment_id, owner_type, owner_id, original, stored, content_type, uploaded_at, current_dataset()),
        )
    return JSONResponse({"ok": True, "attachment_id": attachment_id})


@router.get("/attachments/{attachment_id}")
def download_attachment(attachment_id: str) -> FileResponse:
    with connection() as db:
        row = db.execute("SELECT * FROM attachments WHERE attachment_id=?", (attachment_id,)).fetchone()
    if not row:
        raise HTTPException(404, "Attachment not found")
    path = ATTACHMENT_DIR / row["stored_name"]
    if not path.exists():
        raise HTTPException(404, "Attachment file is missing")
    return FileResponse(path, filename=row["original_name"], media_type=row["content_type"])


@router.delete("/attachments/{attachment_id}")
def delete_attachment(attachment_id: str) -> dict[str, Any]:
    with connection() as db:
        row = db.execute("SELECT stored_name FROM attachments WHERE attachment_id=?", (attachment_id,)).fetchone()
        if not row:
            raise HTTPException(404, "Attachment not found")
        db.execute("DELETE FROM attachments WHERE attachment_id=?", (attachment_id,))
    (ATTACHMENT_DIR / row["stored_name"]).unlink(missing_ok=True)
    return {"ok": True}


@router.get("/diagnostics")
def diagnostics() -> dict[str, Any]:
    initialize_operations_schema()
    with connection() as db:
        integrity = db.execute("PRAGMA integrity_check").fetchone()[0]
        counts = {
            table: int(db.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0])
            for table in ("invoices", "customers", "prospects", "payments", "expenses", "recurring_invoices", "attachments")
        }
    return {
        "ok": integrity == "ok",
        "database_integrity": integrity,
        "counts": counts,
        "database_size": DATABASE_PATH.stat().st_size if DATABASE_PATH.exists() else 0,
        "attachments_size": sum(path.stat().st_size for path in ATTACHMENT_DIR.glob("*") if path.is_file()),
        "generated_at": datetime.now().isoformat(sep=" ", timespec="seconds"),
    }
