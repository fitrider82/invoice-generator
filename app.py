from __future__ import annotations

import json
import os
import re
import shutil
import socket
import subprocess
import tempfile
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from email.message import EmailMessage
from html import escape as html_escape
from pathlib import Path
from typing import Any
from urllib.parse import quote_plus

import pandas as pd
import smtplib
from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
PDF_DIR = APP_DIR / "invoices"
BACKUP_DIR = DATA_DIR / "backups"
ODS_PATH = DATA_DIR / "Invoice Manager_Invoice_Log.ods"
LEGACY_XLSX_PATH = DATA_DIR / "Invoice Manager_Invoice_Log.xlsx"
LOCK_PATH = DATA_DIR / "Invoice Manager_Invoice_Log.lock"
PROSPECTS_PATH = DATA_DIR / "Invoice Manager_Prospects.ods"
PROSPECTS_LOCK_PATH = DATA_DIR / "Invoice Manager_Prospects.lock"
LOGO_PATH = APP_DIR / "logo.png"
TEMPLATE_DIR = APP_DIR / "templates"

load_dotenv(APP_DIR / ".env")

TWOPLACES = Decimal("0.01")
INVOICE_COLUMNS = [
    "invoice_number",
    "invoice_date",
    "due_date",
    "customer_id",
    "customer_name",
    "company",
    "email",
    "phone",
    "address",
    "status",
    "payment_terms",
    "line_items_json",
    "subtotal",
    "tax_rate",
    "tax",
    "total",
    "notes",
    "pdf_path",
    "created_at",
    "updated_at",
]
CUSTOMER_COLUMNS = [
    "customer_id",
    "customer_name",
    "company",
    "email",
    "phone",
    "address",
    "last_used_at",
    "invoice_count",
]
PROSPECT_COLUMNS = [
    "prospect_id",
    "business_name",
    "contact_first_name",
    "contact_last_name",
    "phone",
    "email",
    "address",
    "website",
    "industry",
    "date_visited",
    "last_contacted",
    "status",
    "notes",
    "created_at",
    "updated_at",
]
PROSPECT_STATUSES = ["new", "visited", "interested", "follow_up", "customer", "not_interested"]

BUSINESS_NAME = os.getenv("BUSINESS_NAME", "Invoice Manager")
BUSINESS_EMAIL = os.getenv("BUSINESS_EMAIL", "billing@example.com")
BUSINESS_PHONE = os.getenv("BUSINESS_PHONE", "")
BUSINESS_WEBSITE = os.getenv("BUSINESS_WEBSITE", "example.com")
BUSINESS_TAGLINE = os.getenv("BUSINESS_TAGLINE", "Practical automation and IT support")

SMTP_HOST = os.getenv("SMTP_HOST", "").strip()
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USERNAME = os.getenv("SMTP_USERNAME", "").strip()
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "").strip()
SMTP_FROM = os.getenv("SMTP_FROM", BUSINESS_EMAIL).strip()
SMTP_USE_TLS = os.getenv("SMTP_USE_TLS", "true").strip().lower() not in {"0", "false", "no"}
SMTP_USE_SSL = os.getenv("SMTP_USE_SSL", "false").strip().lower() in {"1", "true", "yes"}

app = FastAPI(title=f"{BUSINESS_NAME} Invoice Manager")
templates = Jinja2Templates(directory=str(TEMPLATE_DIR))
ROOT_PATH = os.getenv("APP_ROOT_PATH", "").rstrip("/")


@dataclass
class LineItem:
    description: str
    quantity: Decimal | None
    rate: Decimal | None

    @property
    def amount(self) -> Decimal | None:
        if self.quantity is None or self.rate is None:
            return None
        return (self.quantity * self.rate).quantize(TWOPLACES, rounding=ROUND_HALF_UP)


@dataclass
class InvoicePayload:
    customer_id: str
    invoice_number: str
    invoice_date: str
    due_date: str
    customer_name: str
    company: str
    email: str
    phone: str
    address: str
    status: str
    payment_terms: str
    tax_rate: Decimal
    notes: str
    line_items: list[LineItem]

    @property
    def subtotal(self) -> Decimal | None:
        amounts = [line.amount for line in self.line_items]
        if any(amount is None for amount in amounts):
            return None
        return sum((amount for amount in amounts if amount is not None), start=Decimal("0")).quantize(TWOPLACES, rounding=ROUND_HALF_UP)

    @property
    def tax(self) -> Decimal | None:
        if self.subtotal is None:
            return None
        return (self.subtotal * self.tax_rate / Decimal("100")).quantize(TWOPLACES, rounding=ROUND_HALF_UP)

    @property
    def total(self) -> Decimal | None:
        if self.subtotal is None or self.tax is None:
            return None
        return (self.subtotal + self.tax).quantize(TWOPLACES, rounding=ROUND_HALF_UP)


class CrossProcessFileLock:
    def __init__(self, lock_path: Path) -> None:
        self.lock_path = lock_path
        self._handle = None

    def __enter__(self) -> "CrossProcessFileLock":
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)
        self._handle = open(self.lock_path, "a+b")
        if os.name == "nt":
            import msvcrt

            self._handle.seek(0)
            msvcrt.locking(self._handle.fileno(), msvcrt.LK_LOCK, 1)
        else:
            import fcntl

            fcntl.flock(self._handle, fcntl.LOCK_EX)
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        if self._handle is None:
            return
        try:
            if os.name == "nt":
                import msvcrt

                self._handle.seek(0)
                msvcrt.locking(self._handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl

                fcntl.flock(self._handle, fcntl.LOCK_UN)
        finally:
            self._handle.close()
            self._handle = None


def decimal_from_text(value: Any, field_name: str, allow_zero: bool = True) -> Decimal:
    text = str(value).strip().replace("$", "").replace(",", "")
    if not text:
        raise ValueError(f"{field_name} is required.")
    try:
        number = Decimal(text)
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"{field_name} must be a valid number.") from exc
    if number < 0 or (not allow_zero and number == 0):
        raise ValueError(f"{field_name} must be greater than zero.")
    return number


def clean_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def money(value: Any) -> str:
    if value is None or clean_text(value) == "":
        return ""
    return f"${Decimal(str(value)).quantize(TWOPLACES, rounding=ROUND_HALF_UP):,.2f}"


def balance_due(invoice: dict[str, Any]) -> Decimal | None:
    """Return the remaining balance while preserving the original billed total."""
    total = invoice.get("total")
    if total is None or clean_text(total) == "":
        return None
    if normalize_status(clean_text(invoice.get("status"))) in {"paid", "void"}:
        return Decimal("0.00")
    return Decimal(str(total)).quantize(TWOPLACES, rounding=ROUND_HALF_UP)


def format_timestamp(value: Any) -> str:
    text = clean_text(value)
    if not text:
        return ""
    try:
        return datetime.fromisoformat(text).strftime("%b %d, %Y %I:%M %p")
    except ValueError:
        return text


def parse_line_items(form_data: Any) -> list[LineItem]:
    descriptions = form_data.getlist("line_description")
    quantities = form_data.getlist("line_quantity")
    rates = form_data.getlist("line_rate")
    items: list[LineItem] = []
    for description, quantity_text, rate_text in zip(descriptions, quantities, rates, strict=False):
        description = clean_text(description)
        quantity_text = clean_text(quantity_text)
        rate_text = clean_text(rate_text)
        if not (description or quantity_text or rate_text):
            continue
        if not description:
            raise ValueError("Each service line item needs a description.")
        quantity = decimal_from_text(quantity_text, "Quantity / hours", allow_zero=False) if quantity_text else None
        rate = decimal_from_text(rate_text, "Rate", allow_zero=True) if rate_text else None
        items.append(LineItem(description=description, quantity=quantity, rate=rate))
    if not items:
        raise ValueError("Add at least one service line item.")
    return items



def validate_invoice_number(value: str) -> str:
    value = clean_text(value).upper()
    if not value:
        raise ValueError("Invoice number is required.")
    if len(value) > 50 or not re.fullmatch(r"[A-Z0-9_-]+", value):
        raise ValueError("Invoice number may contain only letters, numbers, hyphens, and underscores.")
    return value


def parse_invoice_payload(form_data: Any) -> InvoicePayload:
    invoice_number = validate_invoice_number(form_data.get("invoice_number"))
    invoice_date = clean_text(form_data.get("invoice_date"))
    due_date = clean_text(form_data.get("due_date"))
    customer_name = clean_text(form_data.get("customer_name"))
    if not invoice_date:
        raise ValueError("Invoice date is required.")
    if not due_date:
        raise ValueError("Due date is required.")
    if not customer_name:
        raise ValueError("Customer name is required.")
    tax_text = clean_text(form_data.get("tax_rate"))
    tax_rate = decimal_from_text(tax_text or "0", "Tax rate", allow_zero=True)
    return InvoicePayload(
        customer_id=clean_text(form_data.get("customer_id")),
        invoice_number=invoice_number,
        invoice_date=invoice_date,
        due_date=due_date,
        customer_name=customer_name,
        company=clean_text(form_data.get("company")),
        email=clean_text(form_data.get("email")),
        phone=clean_text(form_data.get("phone")),
        address=clean_text(form_data.get("address")),
        status=normalize_status(clean_text(form_data.get("status"))),
        payment_terms=clean_text(form_data.get("payment_terms")) or "Due on receipt",
        tax_rate=tax_rate,
        notes=clean_text(form_data.get("notes")),
        line_items=parse_line_items(form_data),
    )


def form_values_from_submission(form_data: Any) -> dict[str, Any]:
    return {
        "customer_id": clean_text(form_data.get("customer_id")),
        "invoice_number": clean_text(form_data.get("invoice_number")),
        "invoice_date": clean_text(form_data.get("invoice_date")),
        "due_date": clean_text(form_data.get("due_date")),
        "customer_name": clean_text(form_data.get("customer_name")),
        "company": clean_text(form_data.get("company")),
        "email": clean_text(form_data.get("email")),
        "phone": clean_text(form_data.get("phone")),
        "address": clean_text(form_data.get("address")),
        "status": normalize_status(clean_text(form_data.get("status"))),
        "payment_terms": clean_text(form_data.get("payment_terms")),
        "tax_rate": clean_text(form_data.get("tax_rate")),
        "notes": clean_text(form_data.get("notes")),
        "line_items": [
            {"description": clean_text(d), "quantity": clean_text(q), "rate": clean_text(r)}
            for d, q, r in zip(
                form_data.getlist("line_description"),
                form_data.getlist("line_quantity"),
                form_data.getlist("line_rate"),
                strict=False,
            )
        ],
    }

def normalize_status(value: str) -> str:
    allowed = {"draft", "unpaid", "partial", "paid", "overdue", "void"}
    value = clean_text(value).lower() or "unpaid"
    return value if value in allowed else "unpaid"


def make_customer_id(name: str, company: str, email: str, phone: str, existing: set[str]) -> str:
    base = "-".join(part for part in [name, company, email, phone] if part).lower()
    base = re.sub(r"[^a-z0-9]+", "-", base).strip("-") or "customer"
    candidate = base
    suffix = 2
    while candidate in existing:
        candidate = f"{base}-{suffix}"
        suffix += 1
    return candidate


def normalized_customer_value(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", clean_text(value).lower())


def customer_match_key(record: dict[str, Any]) -> tuple[str, ...]:
    """Return a conservative identity key used to prevent duplicate saved customers."""
    email = normalized_customer_value(record.get("email"))
    phone = re.sub(r"\D+", "", clean_text(record.get("phone")))
    name = normalized_customer_value(record.get("customer_name"))
    company = normalized_customer_value(record.get("company"))
    address = normalized_customer_value(record.get("address"))
    if email:
        return ("email", email)
    if phone:
        return ("phone", phone)
    if name and company:
        return ("name_company", name, company)
    if name and address:
        return ("name_address", name, address)
    return ("name", name) if name else ("id", clean_text(record.get("customer_id")))


def find_matching_customer_id(customers: pd.DataFrame, payload: InvoicePayload) -> str:
    requested = clean_text(payload.customer_id)
    if requested and not customers.empty and requested in set(customers["customer_id"].astype(str)):
        return requested
    target_key = customer_match_key({
        "customer_name": payload.customer_name,
        "company": payload.company,
        "email": payload.email,
        "phone": payload.phone,
        "address": payload.address,
    })
    for row in customers.fillna("").to_dict(orient="records"):
        if customer_match_key(row) == target_key:
            return clean_text(row.get("customer_id"))
    return ""


def merge_duplicate_customers(snapshot: dict[str, pd.DataFrame]) -> bool:
    """Merge duplicate customer rows and repoint invoices to one canonical customer ID."""
    customers = snapshot["Customers"].copy().fillna("")
    invoices = snapshot["Invoices"].copy().fillna("")
    if customers.empty:
        return False

    invoice_counts = invoices["customer_id"].astype(str).value_counts().to_dict() if not invoices.empty else {}
    groups: dict[tuple[str, ...], list[dict[str, Any]]] = {}
    for row in customers.to_dict(orient="records"):
        groups.setdefault(customer_match_key(row), []).append(row)

    changed = False
    merged_rows: list[dict[str, Any]] = []
    for rows in groups.values():
        if len(rows) == 1:
            merged_rows.append(rows[0])
            continue
        changed = True
        rows.sort(key=lambda row: (int(invoice_counts.get(clean_text(row.get("customer_id")), 0)), clean_text(row.get("last_used_at"))), reverse=True)
        keeper = dict(rows[0])
        keeper_id = clean_text(keeper.get("customer_id"))
        duplicate_ids = []
        for duplicate in rows[1:]:
            duplicate_id = clean_text(duplicate.get("customer_id"))
            duplicate_ids.append(duplicate_id)
            for field in ["customer_name", "company", "email", "phone", "address", "last_used_at"]:
                if not clean_text(keeper.get(field)) and clean_text(duplicate.get(field)):
                    keeper[field] = duplicate.get(field)
        if duplicate_ids and not invoices.empty:
            invoices.loc[invoices["customer_id"].astype(str).isin(duplicate_ids), "customer_id"] = keeper_id
        merged_rows.append(keeper)

    if changed:
        snapshot["Invoices"] = invoices.reindex(columns=INVOICE_COLUMNS)
        snapshot["Customers"] = pd.DataFrame(merged_rows, columns=CUSTOMER_COLUMNS)
        rebuild_customer_counts(snapshot)
    return changed


def parse_invoice_number(value: str) -> int:
    match = re.search(r"(\d+)$", clean_text(value))
    return int(match.group(1)) if match else 0


def format_invoice_number(number: int) -> str:
    return f"INV-{number:04d}"


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", clean_text(value))
    return cleaned.strip("_") or "Invoice"


def ensure_directories() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    PDF_DIR.mkdir(parents=True, exist_ok=True)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)


def empty_frame(columns: list[str]) -> pd.DataFrame:
    return pd.DataFrame(columns=columns)


def resolve_relative_path(raw_path: str) -> str:
    path = Path(raw_path)
    if not path.is_absolute():
        return raw_path.replace("\\", "/")
    try:
        return str(path.resolve().relative_to(APP_DIR)).replace("\\", "/")
    except ValueError:
        return raw_path.replace("\\", "/")


def migrate_legacy_workbook() -> dict[str, pd.DataFrame]:
    legacy = pd.read_excel(LEGACY_XLSX_PATH, engine="openpyxl")
    invoices: list[dict[str, Any]] = []
    customers: dict[str, dict[str, Any]] = {}
    now_text = datetime.now().isoformat(sep=" ", timespec="seconds")
    for row in legacy.fillna("").to_dict(orient="records"):
        customer_name = clean_text(row.get("Customer Name"))
        company = clean_text(row.get("Company"))
        email = clean_text(row.get("Customer Email"))
        phone = clean_text(row.get("Customer Phone"))
        address = ""
        payment_terms = clean_text(row.get("Payment Method")) or "Due on receipt"
        quantity = Decimal(str(row.get("Quantity/Hours") or 0))
        rate = Decimal(str(row.get("Rate") or 0))
        tax_rate = Decimal(str(row.get("Tax Rate %") or 0))
        line_item = LineItem(description=clean_text(row.get("Description")), quantity=quantity, rate=rate)
        invoice_number = clean_text(row.get("Invoice Number")) or format_invoice_number(parse_invoice_number(row.get("Invoice Number", "0")))
        customer_id = make_customer_id(customer_name, company, email, phone, set(customers))
        pdf_path = clean_text(row.get("PDF File"))
        if pdf_path:
            pdf_path = resolve_relative_path(pdf_path)
        subtotal = line_item.amount
        tax = (subtotal * tax_rate / Decimal("100")).quantize(TWOPLACES, rounding=ROUND_HALF_UP)
        invoices.append(
            {
                "invoice_number": invoice_number,
                "invoice_date": clean_text(row.get("Invoice Date")),
                "due_date": clean_text(row.get("Due Date")),
                "customer_id": customer_id,
                "customer_name": customer_name,
                "company": company,
                "email": email,
                "phone": phone,
                "address": address,
                "status": "unpaid",
                "payment_terms": payment_terms,
                "line_items_json": json.dumps(
                    [
                        {
                            "description": line_item.description,
                            "quantity": str(line_item.quantity),
                            "rate": str(line_item.rate),
                            "amount": str(line_item.amount),
                        }
                    ]
                ),
                "subtotal": float(subtotal),
                "tax_rate": float(tax_rate),
                "tax": float(tax),
                "total": float((subtotal + tax).quantize(TWOPLACES, rounding=ROUND_HALF_UP)),
                "notes": clean_text(row.get("Notes")),
                "pdf_path": pdf_path,
                "created_at": clean_text(row.get("Created Timestamp")) or now_text,
                "updated_at": clean_text(row.get("Created Timestamp")) or now_text,
            }
        )
        customers[customer_id] = {
            "customer_id": customer_id,
            "customer_name": customer_name,
            "company": company,
            "email": email,
            "phone": phone,
            "address": address,
            "last_used_at": now_text,
            "invoice_count": 1,
        }
    return {
        "Invoices": pd.DataFrame(invoices, columns=INVOICE_COLUMNS),
        "Customers": pd.DataFrame(customers.values(), columns=CUSTOMER_COLUMNS),
    }




INVOICE_TEXT_COLUMNS = [
    "invoice_number", "invoice_date", "due_date", "customer_id", "customer_name",
    "company", "email", "phone", "address", "status", "payment_terms",
    "line_items_json", "notes", "pdf_path", "created_at", "updated_at",
]
CUSTOMER_TEXT_COLUMNS = [
    "customer_id", "customer_name", "company", "email", "phone", "address", "last_used_at",
]

def normalize_snapshot_dtypes(snapshot: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    """Keep identifiers/contact fields as text so pandas never coerces phone numbers to integers."""
    invoices = snapshot["Invoices"].copy().reindex(columns=INVOICE_COLUMNS, fill_value="")
    customers = snapshot["Customers"].copy().reindex(columns=CUSTOMER_COLUMNS, fill_value="")

    for column in INVOICE_TEXT_COLUMNS:
        invoices[column] = invoices[column].map(lambda value: "" if pd.isna(value) else str(value)).astype(object)
    for column in CUSTOMER_TEXT_COLUMNS:
        customers[column] = customers[column].map(lambda value: "" if pd.isna(value) else str(value)).astype(object)

    # These columns may legitimately contain numbers or blanks. Object dtype allows both safely.
    for column in ["subtotal", "tax_rate", "tax", "total"]:
        invoices[column] = invoices[column].astype(object)
    customers["invoice_count"] = customers["invoice_count"].astype(object)

    snapshot["Invoices"] = invoices
    snapshot["Customers"] = customers
    return snapshot

def load_existing_snapshot() -> dict[str, pd.DataFrame]:
    if ODS_PATH.exists():
        sheets = pd.read_excel(ODS_PATH, engine="odf", sheet_name=None)
        invoices = sheets.get("Invoices", empty_frame(INVOICE_COLUMNS)).copy()
        customers = sheets.get("Customers", empty_frame(CUSTOMER_COLUMNS)).copy()
        return normalize_snapshot_dtypes({
            "Invoices": invoices.reindex(columns=INVOICE_COLUMNS, fill_value=""),
            "Customers": customers.reindex(columns=CUSTOMER_COLUMNS, fill_value=""),
        })
    if LEGACY_XLSX_PATH.exists():
        return normalize_snapshot_dtypes(migrate_legacy_workbook())
    return normalize_snapshot_dtypes({
        "Invoices": empty_frame(INVOICE_COLUMNS),
        "Customers": empty_frame(CUSTOMER_COLUMNS),
    })


def read_snapshot() -> dict[str, pd.DataFrame]:
    with CrossProcessFileLock(LOCK_PATH):
        return load_existing_snapshot()


def validate_snapshot(snapshot: dict[str, pd.DataFrame]) -> None:
    if "Invoices" not in snapshot or "Customers" not in snapshot:
        raise ValueError("ODS file must contain Invoices and Customers sheets.")
    for sheet_name, columns in {"Invoices": INVOICE_COLUMNS, "Customers": CUSTOMER_COLUMNS}.items():
        frame = snapshot[sheet_name]
        missing = [column for column in columns if column not in frame.columns]
        if missing:
            raise ValueError(f"{sheet_name} sheet is missing required columns: {', '.join(missing)}")
        if frame.empty:
            continue
        if sheet_name == "Invoices" and frame["invoice_number"].astype(str).duplicated().any():
            raise ValueError("Invoice numbers must be unique.")


def write_snapshot(snapshot: dict[str, pd.DataFrame]) -> None:
    snapshot = normalize_snapshot_dtypes(snapshot)
    validate_snapshot(snapshot)
    ensure_directories()
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".ods", dir=DATA_DIR)
    temp_path = Path(temp_file.name)
    temp_file.close()
    try:
        with pd.ExcelWriter(temp_path, engine="odf") as writer:
            snapshot["Invoices"].reindex(columns=INVOICE_COLUMNS).to_excel(writer, index=False, sheet_name="Invoices")
            snapshot["Customers"].reindex(columns=CUSTOMER_COLUMNS).to_excel(writer, index=False, sheet_name="Customers")
        validated = pd.read_excel(temp_path, engine="odf", sheet_name=None)
        validate_snapshot(
            {
                "Invoices": validated.get("Invoices", empty_frame(INVOICE_COLUMNS)),
                "Customers": validated.get("Customers", empty_frame(CUSTOMER_COLUMNS)),
            }
        )
        if ODS_PATH.exists():
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
            shutil.copy2(ODS_PATH, BACKUP_DIR / f"Invoice Manager_Invoice_Log_{stamp}.ods")
        os.replace(temp_path, ODS_PATH)
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)



def normalize_prospect_frame(frame: pd.DataFrame) -> pd.DataFrame:
    frame = frame.copy().reindex(columns=PROSPECT_COLUMNS, fill_value="")
    for column in PROSPECT_COLUMNS:
        frame[column] = frame[column].map(lambda value: "" if pd.isna(value) else str(value)).astype(object)
    return frame


def load_prospects() -> pd.DataFrame:
    if not PROSPECTS_PATH.exists():
        return empty_frame(PROSPECT_COLUMNS)
    frame = pd.read_excel(PROSPECTS_PATH, engine="odf", sheet_name="Prospects")
    return normalize_prospect_frame(frame)


def read_prospects() -> pd.DataFrame:
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        return load_prospects()


def write_prospects(frame: pd.DataFrame) -> None:
    ensure_directories()
    frame = normalize_prospect_frame(frame)
    if not frame.empty and frame["prospect_id"].astype(str).duplicated().any():
        raise ValueError("Prospect IDs must be unique.")
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".ods", dir=DATA_DIR)
    temp_path = Path(temp_file.name)
    temp_file.close()
    try:
        with pd.ExcelWriter(temp_path, engine="odf") as writer:
            frame.to_excel(writer, index=False, sheet_name="Prospects")
        validated = pd.read_excel(temp_path, engine="odf", sheet_name="Prospects")
        normalize_prospect_frame(validated)
        os.replace(temp_path, PROSPECTS_PATH)
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)


def prospect_rows() -> list[dict[str, Any]]:
    frame = read_prospects().fillna("")
    if frame.empty:
        return []
    rows = frame.to_dict(orient="records")
    rows.sort(key=lambda row: (clean_text(row.get("updated_at")), clean_text(row.get("business_name"))), reverse=True)
    for row in rows:
        row["contact_name"] = " ".join(
            part for part in [clean_text(row.get("contact_first_name")), clean_text(row.get("contact_last_name"))] if part
        )
        row["status_display"] = clean_text(row.get("status")).replace("_", " ").title()
    return rows


def make_prospect_id(business_name: str, existing: set[str]) -> str:
    base = re.sub(r"[^a-z0-9]+", "-", business_name.lower()).strip("-") or "prospect"
    candidate = base
    suffix = 2
    while candidate in existing:
        candidate = f"{base}-{suffix}"
        suffix += 1
    return candidate


def parse_prospect_form(form: Any) -> dict[str, str]:
    business_name = clean_text(form.get("business_name"))
    if not business_name:
        raise ValueError("Business name is required.")
    status = clean_text(form.get("prospect_status") or "visited").lower()
    if status not in PROSPECT_STATUSES:
        raise ValueError("Invalid prospect status.")
    return {
        "prospect_id": clean_text(form.get("prospect_id")),
        "business_name": business_name,
        "contact_first_name": clean_text(form.get("contact_first_name")),
        "contact_last_name": clean_text(form.get("contact_last_name")),
        "phone": clean_text(form.get("prospect_phone")),
        "email": clean_text(form.get("prospect_email")),
        "address": clean_text(form.get("prospect_address")),
        "website": clean_text(form.get("website")),
        "industry": clean_text(form.get("industry")),
        "date_visited": clean_text(form.get("date_visited")),
        "last_contacted": clean_text(form.get("last_contacted")),
        "status": status,
        "notes": clean_text(form.get("prospect_notes")),
    }


def save_prospect_record(values: dict[str, str]) -> tuple[dict[str, str], bool]:
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        frame = load_prospects().fillna("")
        existing_ids = set(frame.get("prospect_id", pd.Series(dtype=str)).astype(str))
        prospect_id = values.get("prospect_id", "")
        now_text = datetime.now().isoformat(sep=" ", timespec="seconds")
        created = not prospect_id or prospect_id not in existing_ids
        if created:
            prospect_id = make_prospect_id(values["business_name"], existing_ids)
            row = {**values, "prospect_id": prospect_id, "created_at": now_text, "updated_at": now_text}
            frame = pd.concat([frame, pd.DataFrame([row], columns=PROSPECT_COLUMNS)], ignore_index=True)
        else:
            mask = frame["prospect_id"].astype(str) == prospect_id
            for column in PROSPECT_COLUMNS:
                if column in {"created_at"}:
                    continue
                frame.loc[mask, column] = now_text if column == "updated_at" else values.get(column, frame.loc[mask, column])
            row = frame.loc[mask].iloc[0].to_dict()
        write_prospects(frame)
    return {key: clean_text(value) for key, value in row.items()}, created


def delete_prospect_record(prospect_id: str) -> None:
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        frame = load_prospects().fillna("")
        mask = frame["prospect_id"].astype(str) == prospect_id
        if not mask.any():
            raise ValueError("Prospect not found.")
        write_prospects(frame.loc[~mask].reset_index(drop=True))


def convert_prospect_to_customer(prospect_id: str) -> str:
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        prospects = load_prospects().fillna("")
        mask = prospects["prospect_id"].astype(str) == prospect_id
        if not mask.any():
            raise ValueError("Prospect not found.")
        prospect = prospects.loc[mask].iloc[0].to_dict()
        prospects.loc[mask, "status"] = "customer"
        prospects.loc[mask, "updated_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")
        write_prospects(prospects)

    contact_name = " ".join(
        part for part in [clean_text(prospect.get("contact_first_name")), clean_text(prospect.get("contact_last_name"))] if part
    ) or clean_text(prospect.get("business_name"))
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        customers = snapshot["Customers"].copy().fillna("")
        payload_stub = InvoicePayload(
            customer_id="", invoice_number="TEMP", invoice_date="", due_date="",
            customer_name=contact_name, company=clean_text(prospect.get("business_name")),
            email=clean_text(prospect.get("email")), phone=clean_text(prospect.get("phone")),
            address=clean_text(prospect.get("address")), status="unpaid", payment_terms="Due on receipt",
            tax_rate=Decimal("0"), notes="", line_items=[]
        )
        customer_id = find_matching_customer_id(customers, payload_stub)
        now_text = datetime.now().isoformat(sep=" ", timespec="seconds")
        if customer_id:
            customer_mask = customers["customer_id"].astype(str) == customer_id
            customers.loc[customer_mask, ["customer_name", "company", "email", "phone", "address", "last_used_at"]] = [
                contact_name, clean_text(prospect.get("business_name")), clean_text(prospect.get("email")),
                clean_text(prospect.get("phone")), clean_text(prospect.get("address")), now_text,
            ]
        else:
            customer_id = make_customer_id(contact_name, clean_text(prospect.get("business_name")), clean_text(prospect.get("email")), clean_text(prospect.get("phone")), set(customers.get("customer_id", [])))
            customers = pd.concat([customers, pd.DataFrame([{
                "customer_id": customer_id, "customer_name": contact_name,
                "company": clean_text(prospect.get("business_name")), "email": clean_text(prospect.get("email")),
                "phone": clean_text(prospect.get("phone")), "address": clean_text(prospect.get("address")),
                "last_used_at": now_text, "invoice_count": 0,
            }], columns=CUSTOMER_COLUMNS)], ignore_index=True)
        snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
        write_snapshot(snapshot)
    return customer_id

def next_invoice_number(snapshot: dict[str, pd.DataFrame] | None = None) -> str:
    if snapshot is None:
        snapshot = read_snapshot()
    numbers = [parse_invoice_number(value) for value in snapshot["Invoices"].get("invoice_number", [])]
    return format_invoice_number(max(numbers, default=0) + 1)


def customer_rows(snapshot: dict[str, pd.DataFrame] | None = None) -> list[dict[str, Any]]:
    if snapshot is None:
        snapshot = read_snapshot()
    frame = snapshot["Customers"].copy().fillna("")
    if frame.empty:
        return []

    invoices = snapshot["Invoices"].copy().fillna("")
    totals_by_customer: dict[str, Decimal] = {}
    if not invoices.empty:
        for invoice in invoices.to_dict(orient="records"):
            customer_id = clean_text(invoice.get("customer_id"))
            if not customer_id:
                continue
            raw_total = invoice.get("total")
            if raw_total is None or clean_text(raw_total) == "":
                continue
            try:
                invoice_total = Decimal(str(raw_total)).quantize(TWOPLACES, rounding=ROUND_HALF_UP)
            except (InvalidOperation, ValueError, TypeError):
                continue
            totals_by_customer[customer_id] = totals_by_customer.get(customer_id, Decimal("0.00")) + invoice_total

    frame = frame.sort_values(by=["last_used_at", "customer_name"], ascending=[False, True], na_position="last")
    rows: list[dict[str, Any]] = []
    for row in frame.to_dict(orient="records"):
        customer_id = clean_text(row.get("customer_id"))
        total_spent = totals_by_customer.get(customer_id, Decimal("0.00")).quantize(TWOPLACES)
        rows.append(
            {
                **row,
                "invoice_count": int(float(row.get("invoice_count") or 0)),
                "total_spent": float(total_spent),
                "total_spent_display": money(total_spent),
                "last_used_at_display": format_timestamp(row.get("last_used_at")),
            }
        )
    return rows


def invoice_rows(snapshot: dict[str, pd.DataFrame] | None = None) -> list[dict[str, Any]]:
    if snapshot is None:
        snapshot = read_snapshot()
    frame = snapshot["Invoices"].copy().fillna("")
    if frame.empty:
        return []
    frame = frame.sort_values(by=["created_at", "invoice_number"], ascending=[False, False], na_position="last")
    rows: list[dict[str, Any]] = []
    for row in frame.to_dict(orient="records"):
        try:
            line_items = json.loads(row.get("line_items_json") or "[]")
        except json.JSONDecodeError:
            line_items = []
        rows.append(
            {
                **row,
                "line_items": line_items,
                "subtotal_display": money(row.get("subtotal") or 0),
                "tax_display": money(row.get("tax") or 0),
                "total_display": money(row.get("total")),
                "balance_due_display": money(balance_due(row)),
                "tax_rate_display": f"{Decimal(str(row.get('tax_rate') or 0)).quantize(TWOPLACES):.2f}%",
                "created_at_display": format_timestamp(row.get("created_at")),
                "updated_at_display": format_timestamp(row.get("updated_at")),
            }
        )
    return rows


def find_invoice(invoice_number: str) -> dict[str, Any] | None:
    for row in invoice_rows():
        if row.get("invoice_number") == invoice_number:
            return row
    return None


def invoice_pdf_path(invoice_number: str, invoice_date: str, customer_name: str) -> Path:
    year_dir = PDF_DIR / date.fromisoformat(invoice_date).strftime("%Y")
    year_dir.mkdir(parents=True, exist_ok=True)
    return year_dir / f"{invoice_number}_{safe_filename(customer_name)}.pdf"


def create_invoice_pdf(invoice: dict[str, Any], line_items: list[dict[str, Any]], pdf_path: Path) -> None:
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="SmallGray", parent=styles["BodyText"], fontSize=9, textColor=colors.HexColor("#4B5563"), leading=11))
    styles.add(ParagraphStyle(name="PdfCell", parent=styles["BodyText"], fontSize=9, leading=11, wordWrap="CJK"))
    styles.add(ParagraphStyle(name="PdfLabel", parent=styles["BodyText"], fontSize=9, leading=11, fontName="Helvetica-Bold", wordWrap="CJK"))
    styles.add(ParagraphStyle(name="PdfMoney", parent=styles["BodyText"], fontSize=9, leading=11, alignment=2, wordWrap="CJK"))
    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=letter,
        rightMargin=0.45 * inch,
        leftMargin=0.45 * inch,
        topMargin=0.45 * inch,
        bottomMargin=0.45 * inch,
    )
    story: list[Any] = []
    if LOGO_PATH.exists():
        logo = Image(str(LOGO_PATH))
        logo.drawWidth = 2.6 * inch
        logo.drawHeight = 0.95 * inch
        title_table = Table([[logo, Paragraph("<font size=24><b>INVOICE</b></font>", styles["Title"])]], colWidths=[3.0 * inch, 3.9 * inch])
    else:
        title_table = Table([[Paragraph(f"<b>{BUSINESS_NAME}</b>", styles["Title"]), Paragraph("<font size=24><b>INVOICE</b></font>", styles["Title"])]], colWidths=[3.0 * inch, 3.9 * inch])
    title_table.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (1, 0), (1, 0), "RIGHT")]))
    story.extend([title_table, Spacer(1, 0.12 * inch)])
    story.append(Paragraph(f"{html_escape(BUSINESS_TAGLINE)}<br/>{html_escape(BUSINESS_EMAIL)} | {html_escape(BUSINESS_PHONE)} | {html_escape(BUSINESS_WEBSITE)}", styles["SmallGray"]))
    story.append(Spacer(1, 0.16 * inch))

    def pdf_cell(value: Any, style_name: str = "PdfCell") -> Paragraph:
        safe_value = html_escape(clean_text(value)).replace("\n", "<br/>") or "&#160;"
        return Paragraph(safe_value, styles[style_name])

    info_rows = [
        [pdf_cell("Invoice #", "PdfLabel"), pdf_cell(invoice["invoice_number"]), pdf_cell("Status", "PdfLabel"), pdf_cell(invoice["status"].title())],
        [pdf_cell("Invoice Date", "PdfLabel"), pdf_cell(invoice["invoice_date"]), pdf_cell("Due Date", "PdfLabel"), pdf_cell(invoice["due_date"])],
        [pdf_cell("Bill To", "PdfLabel"), pdf_cell(invoice["customer_name"]), pdf_cell("Email", "PdfLabel"), pdf_cell(invoice.get("email", ""))],
        [pdf_cell("Company", "PdfLabel"), pdf_cell(invoice.get("company", "")), pdf_cell("Phone", "PdfLabel"), pdf_cell(invoice.get("phone", ""))],
        [pdf_cell("Address", "PdfLabel"), pdf_cell(invoice.get("address", "")), pdf_cell("Terms", "PdfLabel"), pdf_cell(invoice.get("payment_terms", ""))],
    ]
    info = Table(info_rows, colWidths=[1.0 * inch, 2.5 * inch, 1.0 * inch, 2.5 * inch])
    info.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#CBD5E1")),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF2FF")),
                ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#EAF2FF")),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.extend([info, Spacer(1, 0.16 * inch)])

    rows = [["Service", "Qty / Hours", "Rate", "Amount"]]
    for item in line_items:
        rows.append(
            [
                pdf_cell(item.get("description")),
                pdf_cell("" if clean_text(item.get("quantity")) == "" else f'{Decimal(str(item.get("quantity"))):,.2f}', "PdfMoney"),
                pdf_cell(money(item.get("rate")), "PdfMoney"),
                pdf_cell(money(item.get("amount")), "PdfMoney"),
            ]
        )
    rows.extend(
        [
            [pdf_cell(""), pdf_cell(""), pdf_cell("Subtotal", "PdfLabel"), pdf_cell(money(invoice["subtotal"]), "PdfMoney")],
            [pdf_cell(""), pdf_cell(""), pdf_cell(f"Tax ({Decimal(str(invoice['tax_rate'])):,.2f}%)", "PdfLabel"), pdf_cell(money(invoice["tax"]), "PdfMoney")],
            [pdf_cell(""), pdf_cell(""), pdf_cell("Total Due", "PdfLabel"), pdf_cell(money(balance_due(invoice)), "PdfMoney")],
        ]
    )
    item_table = Table(rows, colWidths=[3.8 * inch, 1.0 * inch, 1.1 * inch, 1.2 * inch], repeatRows=1)
    item_table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#334155")),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F4C81")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTNAME", (2, 1), (2, -1), "Helvetica-Bold"),
                ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.extend([item_table, Spacer(1, 0.16 * inch)])

    notes = clean_text(invoice.get("notes"))
    if notes:
        story.append(Paragraph("<b>Notes</b>", styles["Heading3"]))
        story.append(Paragraph(html_escape(notes).replace("\n", "<br/>"), styles["BodyText"]))
        story.append(Spacer(1, 0.1 * inch))

    story.append(Paragraph("Thank you for your business.", styles["BodyText"]))
    doc.build(story)


def to_invoice_view(record: dict[str, Any]) -> dict[str, Any]:
    try:
        line_items = json.loads(record.get("line_items_json") or "[]")
    except json.JSONDecodeError:
        line_items = []
    return {
        **record,
        "line_items": line_items,
        "subtotal_display": money(record.get("subtotal")),
        "tax_display": money(record.get("tax")),
        "total_display": money(record.get("total")),
        "balance_due_display": money(balance_due(record)),
        "tax_rate_display": f"{Decimal(str(record.get('tax_rate') or 0)).quantize(TWOPLACES):.2f}%",
        "created_at_display": format_timestamp(record.get("created_at")),
        "updated_at_display": format_timestamp(record.get("updated_at")),
    }


def save_invoice(payload: InvoicePayload) -> dict[str, Any]:
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        invoice_number = payload.invoice_number
        existing_numbers = set(snapshot["Invoices"].get("invoice_number", pd.Series(dtype=str)).astype(str))
        if invoice_number in existing_numbers:
            raise ValueError(f"Invoice number {invoice_number} already exists.")
        customers = snapshot["Customers"].copy().fillna("")
        customer_id_existing = set(customers.get("customer_id", []))
        customer_id = find_matching_customer_id(customers, payload)
        if not customer_id:
            customer_id = make_customer_id(payload.customer_name, payload.company, payload.email, payload.phone, customer_id_existing)
        now_text = datetime.now().isoformat(sep=" ", timespec="seconds")
        line_items = payload_to_line_items(payload)
        pdf_path = invoice_pdf_path(invoice_number, payload.invoice_date, payload.customer_name)
        invoice_row = {
            "invoice_number": invoice_number,
            "invoice_date": payload.invoice_date,
            "due_date": payload.due_date,
            "customer_id": customer_id,
            "customer_name": payload.customer_name,
            "company": payload.company,
            "email": payload.email,
            "phone": payload.phone,
            "address": payload.address,
            "status": payload.status,
            "payment_terms": payload.payment_terms,
            "line_items_json": json.dumps(line_items),
            "subtotal": "" if payload.subtotal is None else float(payload.subtotal),
            "tax_rate": float(payload.tax_rate),
            "tax": "" if payload.tax is None else float(payload.tax),
            "total": "" if payload.total is None else float(payload.total),
            "notes": payload.notes,
            "pdf_path": str(pdf_path.relative_to(APP_DIR)).replace("\\", "/"),
            "created_at": now_text,
            "updated_at": now_text,
        }
        create_invoice_pdf(invoice_row, line_items, pdf_path)
        invoices = snapshot["Invoices"].copy().fillna("")
        invoices = pd.concat([invoices, pd.DataFrame([invoice_row], columns=INVOICE_COLUMNS)], ignore_index=True)
        if customer_id in set(customers.get("customer_id", [])):
            mask = customers["customer_id"].astype(str) == customer_id
            customers.loc[mask, ["customer_name", "company", "email", "phone", "address", "last_used_at"]] = [
                payload.customer_name,
                payload.company,
                payload.email,
                payload.phone,
                payload.address,
                now_text,
            ]
            customers.loc[mask, "invoice_count"] = customers.loc[mask, "invoice_count"].fillna(0).astype(float) + 1
        else:
            customers = pd.concat(
                [
                    customers,
                    pd.DataFrame(
                        [
                            {
                                "customer_id": customer_id,
                                "customer_name": payload.customer_name,
                                "company": payload.company,
                                "email": payload.email,
                                "phone": payload.phone,
                                "address": payload.address,
                                "last_used_at": now_text,
                                "invoice_count": 1,
                            }
                        ],
                        columns=CUSTOMER_COLUMNS,
                    ),
                ],
                ignore_index=True,
            )
        snapshot["Invoices"] = invoices.reindex(columns=INVOICE_COLUMNS)
        snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
        merge_duplicate_customers(snapshot)
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)
    return to_invoice_view(invoice_row)



def payload_to_line_items(payload: InvoicePayload) -> list[dict[str, Any]]:
    return [
        {
            "description": item.description,
            "quantity": "" if item.quantity is None else str(item.quantity),
            "rate": "" if item.rate is None else str(item.rate),
            "amount": "" if item.amount is None else str(item.amount),
        }
        for item in payload.line_items
    ]


def rebuild_customer_counts(snapshot: dict[str, pd.DataFrame]) -> None:
    invoices = snapshot["Invoices"].copy().fillna("")
    customers = snapshot["Customers"].copy().fillna("")
    if customers.empty:
        snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
        return
    counts = invoices["customer_id"].astype(str).value_counts() if not invoices.empty else {}
    customers["invoice_count"] = customers["customer_id"].astype(str).map(lambda cid: int(counts.get(cid, 0)))
    snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)


def update_invoice(invoice_number: str, payload: InvoicePayload) -> dict[str, Any]:
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        invoices = snapshot["Invoices"].copy().fillna("")
        mask = invoices["invoice_number"].astype(str) == invoice_number
        if not mask.any():
            raise ValueError("Invoice not found.")

        old_row = invoices.loc[mask].iloc[0].to_dict()
        new_invoice_number = payload.invoice_number
        duplicate_mask = (invoices["invoice_number"].astype(str) == new_invoice_number) & ~mask
        if duplicate_mask.any():
            raise ValueError(f"Invoice number {new_invoice_number} already exists.")
        customer_id = clean_text(old_row.get("customer_id"))
        now_text = datetime.now().isoformat(sep=" ", timespec="seconds")
        line_items = payload_to_line_items(payload)
        old_pdf_text = clean_text(old_row.get("pdf_path"))
        old_pdf_path = APP_DIR / old_pdf_text if old_pdf_text else None
        pdf_path = invoice_pdf_path(new_invoice_number, payload.invoice_date, payload.customer_name)

        updated_row = {
            **old_row,
            "invoice_number": new_invoice_number,
            "invoice_date": payload.invoice_date,
            "due_date": payload.due_date,
            "customer_id": customer_id,
            "customer_name": payload.customer_name,
            "company": payload.company,
            "email": payload.email,
            "phone": payload.phone,
            "address": payload.address,
            "status": payload.status,
            "payment_terms": payload.payment_terms,
            "line_items_json": json.dumps(line_items),
            "subtotal": "" if payload.subtotal is None else float(payload.subtotal),
            "tax_rate": float(payload.tax_rate),
            "tax": "" if payload.tax is None else float(payload.tax),
            "total": "" if payload.total is None else float(payload.total),
            "notes": payload.notes,
            "pdf_path": str(pdf_path.relative_to(APP_DIR)).replace("\\", "/"),
            "updated_at": now_text,
        }
        create_invoice_pdf(updated_row, line_items, pdf_path)
        if old_pdf_path and old_pdf_path != pdf_path and old_pdf_path.exists():
            old_pdf_path.unlink(missing_ok=True)

        for column in INVOICE_COLUMNS:
            invoices.loc[mask, column] = updated_row.get(column, "")

        customers = snapshot["Customers"].copy().fillna("")
        customer_mask = customers["customer_id"].astype(str) == customer_id
        if customer_mask.any():
            customers.loc[customer_mask, ["customer_name", "company", "email", "phone", "address", "last_used_at"]] = [
                payload.customer_name, payload.company, payload.email, payload.phone, payload.address, now_text
            ]
        else:
            customers = pd.concat([customers, pd.DataFrame([{
                "customer_id": customer_id, "customer_name": payload.customer_name, "company": payload.company,
                "email": payload.email, "phone": payload.phone, "address": payload.address,
                "last_used_at": now_text, "invoice_count": 1,
            }], columns=CUSTOMER_COLUMNS)], ignore_index=True)

        snapshot["Invoices"] = invoices.reindex(columns=INVOICE_COLUMNS)
        snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)
    return to_invoice_view(updated_row)


def delete_invoice_record(invoice_number: str) -> None:
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        invoices = snapshot["Invoices"].copy().fillna("")
        mask = invoices["invoice_number"].astype(str) == invoice_number
        if not mask.any():
            raise ValueError("Invoice not found.")
        row = invoices.loc[mask].iloc[0].to_dict()
        pdf_text = clean_text(row.get("pdf_path"))
        snapshot["Invoices"] = invoices.loc[~mask].reindex(columns=INVOICE_COLUMNS).reset_index(drop=True)
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)
        if pdf_text:
            (APP_DIR / pdf_text).unlink(missing_ok=True)


def update_customer_record(customer_id: str, form: Any) -> dict[str, Any]:
    customer_name = clean_text(form.get("customer_name"))
    if not customer_name:
        raise ValueError("Customer name is required.")

    company = clean_text(form.get("company"))
    email = clean_text(form.get("email"))
    phone = clean_text(form.get("phone"))
    address = clean_text(form.get("address"))
    now_text = datetime.now().isoformat(sep=" ", timespec="seconds")

    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        customers = snapshot["Customers"].copy().fillna("")
        customer_mask = customers["customer_id"].astype(str) == customer_id
        if not customer_mask.any():
            raise ValueError("Customer not found.")

        # Prevent an edit from making this saved customer indistinguishable from another one.
        proposed = {
            "customer_id": customer_id,
            "customer_name": customer_name,
            "company": company,
            "email": email,
            "phone": phone,
            "address": address,
        }
        proposed_key = customer_match_key(proposed)
        for row in customers.loc[~customer_mask].to_dict(orient="records"):
            if customer_match_key(row) == proposed_key:
                raise ValueError("Another saved customer already uses these identifying details.")

        customers.loc[customer_mask, [
            "customer_name", "company", "email", "phone", "address", "last_used_at"
        ]] = [customer_name, company, email, phone, address, now_text]

        # Invoice rows store a snapshot of customer contact information. Keep all invoices
        # linked to this customer synchronized and rebuild their PDFs.
        invoices = snapshot["Invoices"].copy().fillna("")
        invoice_mask = invoices["customer_id"].astype(str) == customer_id
        if invoice_mask.any():
            invoices.loc[invoice_mask, [
                "customer_name", "company", "email", "phone", "address", "updated_at"
            ]] = [customer_name, company, email, phone, address, now_text]

            for index in invoices.index[invoice_mask]:
                row = invoices.loc[index].to_dict()
                try:
                    line_items = json.loads(row.get("line_items_json") or "[]")
                except json.JSONDecodeError:
                    line_items = []
                pdf_text = clean_text(row.get("pdf_path"))
                if pdf_text:
                    pdf_path = APP_DIR / pdf_text
                else:
                    pdf_path = invoice_pdf_path(
                        clean_text(row.get("invoice_number")),
                        clean_text(row.get("invoice_date")),
                        customer_name,
                    )
                    relative = str(pdf_path.relative_to(APP_DIR)).replace("\\", "/")
                    invoices.loc[index, "pdf_path"] = relative
                    row["pdf_path"] = relative
                create_invoice_pdf(row, line_items, pdf_path)

        snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
        snapshot["Invoices"] = invoices.reindex(columns=INVOICE_COLUMNS)
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)

        updated = customers.loc[customer_mask].iloc[0].to_dict()
    return {key: clean_text(value) for key, value in updated.items()}


def delete_customer_record(customer_id: str) -> None:
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        customers = snapshot["Customers"].copy().fillna("")
        mask = customers["customer_id"].astype(str) == customer_id
        if not mask.any():
            raise ValueError("Customer not found.")
        snapshot["Customers"] = customers.loc[~mask].reindex(columns=CUSTOMER_COLUMNS).reset_index(drop=True)
        write_snapshot(snapshot)


def send_invoice_email(invoice: dict[str, Any]) -> None:
    if not SMTP_HOST or not SMTP_USERNAME or not SMTP_PASSWORD:
        raise ValueError("SMTP settings are not configured. Fill in .env before sending email.")
    to_address = clean_text(invoice.get("email"))
    if not to_address:
        raise ValueError("This invoice does not have a customer email address.")
    pdf_path = APP_DIR / clean_text(invoice.get("pdf_path"))
    if not clean_text(invoice.get("pdf_path")):
        raise ValueError("The PDF path for this invoice is missing.")

    # Always rebuild the PDF immediately before emailing so status and balance due are current.
    try:
        line_items = json.loads(invoice.get("line_items_json") or "[]")
    except json.JSONDecodeError:
        line_items = invoice.get("line_items") or []
    create_invoice_pdf(invoice, line_items, pdf_path)

    message = EmailMessage()
    message["Subject"] = f"Your invoice from {BUSINESS_NAME}"
    message["From"] = SMTP_FROM
    message["To"] = to_address
    message.set_content(
        f"Hello {clean_text(invoice.get('customer_name'))},\n\n"
        f"Thank you for choosing {BUSINESS_NAME}. Your invoice is attached to this email.\n\n"
        f"Total due: {money(balance_due(invoice)) or '$0.00'}\n"
        f"Due date: {clean_text(invoice.get('due_date'))}\n\n"
        "Please contact me if you have any questions or need anything changed.\n\n"
        f"{BUSINESS_NAME}\n"
        f"Email: {BUSINESS_EMAIL}\n"
        f"Phone: {BUSINESS_PHONE}\n"
        f"Website: {BUSINESS_WEBSITE}"
    )
    message.add_attachment(pdf_path.read_bytes(), maintype="application", subtype="pdf", filename=pdf_path.name)

    if SMTP_USE_SSL:
        server = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, timeout=30)
    else:
        server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30)
    with server:
        server.ehlo()
        if SMTP_USE_TLS and not SMTP_USE_SSL:
            import ssl

            server.starttls(context=ssl.create_default_context())
            server.ehlo()
        server.login(SMTP_USERNAME, SMTP_PASSWORD)
        server.send_message(message)


def local_ip_address() -> str:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect(("1.1.1.1", 80))
            return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"


def tailscale_ip() -> str | None:
    env_ip = clean_text(os.getenv("TAILSCALE_IP"))
    if env_ip:
        return env_ip
    try:
        result = subprocess.run(["tailscale", "ip", "-4"], capture_output=True, text=True, check=True)
    except (FileNotFoundError, subprocess.CalledProcessError):
        return None
    for line in result.stdout.splitlines():
        line = clean_text(line)
        if line:
            return line
    return None


def dashboard_context(request: Request, *, selected_invoice_number: str | None = None, notice: str = "", error: str = "", form_values: dict[str, Any] | None = None) -> dict[str, Any]:
    snapshot = read_snapshot()
    invoices = [to_invoice_view(row) for row in invoice_rows(snapshot)]
    customers = customer_rows(snapshot)
    prospects = prospect_rows()
    prospect_counts = {status: 0 for status in PROSPECT_STATUSES}
    for prospect in prospects:
        prospect_counts[clean_text(prospect.get("status"))] = prospect_counts.get(clean_text(prospect.get("status")), 0) + 1
    selected_invoice = None
    selected_line_items: list[dict[str, Any]] = []
    if selected_invoice_number:
        for invoice in invoices:
            if invoice["invoice_number"] == selected_invoice_number:
                selected_invoice = invoice
                selected_line_items = invoice.get("line_items", [])
                break
    effective_form_values = form_values or {}
    if selected_invoice and not form_values:
        effective_form_values = {
            "invoice_date": selected_invoice.get("invoice_date", ""),
            "due_date": selected_invoice.get("due_date", ""),
            "customer_name": selected_invoice.get("customer_name", ""),
            "company": selected_invoice.get("company", ""),
            "email": selected_invoice.get("email", ""),
            "phone": selected_invoice.get("phone", ""),
            "address": selected_invoice.get("address", ""),
            "status": selected_invoice.get("status", "unpaid"),
            "payment_terms": selected_invoice.get("payment_terms", ""),
            "tax_rate": selected_invoice.get("tax_rate", 0),
            "notes": selected_invoice.get("notes", ""),
            "line_items": selected_line_items,
        }
    port = int(os.getenv("APP_PORT", "8000"))
    return {
        "request": request,
        "root_path": ROOT_PATH,
        "business_name": BUSINESS_NAME,
        "business_email": BUSINESS_EMAIL,
        "business_phone": BUSINESS_PHONE,
        "business_website": BUSINESS_WEBSITE,
        "business_tagline": BUSINESS_TAGLINE,
        "invoice_number": next_invoice_number(snapshot),
        "today": date.today().isoformat(),
        "due_date": date.today().isoformat(),
        "customers": customers,
        "customer_count": len(customers),
        "invoice_count": len(invoices),
        "prospects": prospects,
        "prospect_count": len(prospects),
        "prospect_counts": prospect_counts,
        "prospect_statuses": PROSPECT_STATUSES,
        "recent_invoices": invoices,
        "selected_invoice": selected_invoice,
        "selected_line_items": selected_line_items,
        "form_values": effective_form_values,
        "notice": notice,
        "error": error,
        "app_url_local": f"http://{local_ip_address()}:{port}",
        "app_url_tailscale": tailscale_ip(),
        "app_port": port,
    }


def startup_repair() -> None:
    ensure_directories()
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        validate_snapshot(snapshot)
        repaired = merge_duplicate_customers(snapshot)
        if repaired or not ODS_PATH.exists():
            write_snapshot(snapshot)
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        if not PROSPECTS_PATH.exists():
            write_prospects(empty_frame(PROSPECT_COLUMNS))


@app.on_event("startup")
def startup_check() -> None:
    startup_repair()


@app.get("/logo.png")
def logo() -> FileResponse:
    if not LOGO_PATH.exists():
        raise HTTPException(status_code=404, detail="Logo not found")
    return FileResponse(path=str(LOGO_PATH), media_type="image/png", filename="logo.png")


@app.get("/", response_class=HTMLResponse)
def home(request: Request, notice: str = "", error: str = "") -> HTMLResponse:
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context=dashboard_context(request, notice=notice, error=error),
    )



@app.get("/api/invoices/{invoice_number}")
def invoice_api_detail(invoice_number: str) -> dict[str, Any]:
    """Return one existing invoice for read-only display in Record Management."""
    invoice = find_invoice(invoice_number)
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    return invoice


@app.get("/invoices/{invoice_number}", response_class=HTMLResponse)
def invoice_detail(request: Request, invoice_number: str, notice: str = "", error: str = "") -> HTMLResponse:
    if not find_invoice(invoice_number):
        raise HTTPException(status_code=404, detail="Invoice not found")
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context=dashboard_context(
            request,
            selected_invoice_number=invoice_number,
            notice=notice,
            error=error,
        ),
    )


@app.post("/invoices")
async def create_invoice(request: Request):
    form = await request.form()
    try:
        invoice = save_invoice(parse_invoice_payload(form))
    except Exception as exc:
        return templates.TemplateResponse(
            request=request,
            name="index.html",
            context=dashboard_context(request, error=str(exc), form_values=form_values_from_submission(form)),
            status_code=400,
        )
    return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice['invoice_number']}?notice={quote_plus('Invoice created')}", status_code=303)


@app.post("/invoices/{invoice_number}/update")
async def update_invoice_route(invoice_number: str, request: Request):
    form = await request.form()
    try:
        invoice = update_invoice(invoice_number, parse_invoice_payload(form))
    except Exception as exc:
        return templates.TemplateResponse(
            request=request,
            name="index.html",
            context=dashboard_context(
                request, selected_invoice_number=invoice_number, error=str(exc),
                form_values=form_values_from_submission(form),
            ),
            status_code=400,
        )
    return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice['invoice_number']}?notice={quote_plus('Invoice updated')}", status_code=303)


@app.post("/invoices/{invoice_number}/delete")
async def delete_invoice_route(invoice_number: str) -> RedirectResponse:
    try:
        delete_invoice_record(invoice_number)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Invoice deleted')}", status_code=303)


@app.post("/customers/{customer_id}/update")
async def update_customer_route(customer_id: str, request: Request) -> RedirectResponse:
    form = await request.form()
    try:
        update_customer_record(customer_id, form)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Customer updated')}", status_code=303)


@app.post("/customers/{customer_id}/delete")
async def delete_customer_route(customer_id: str) -> RedirectResponse:
    try:
        delete_customer_record(customer_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Customer deleted')}", status_code=303)



@app.post("/prospects")
async def save_prospect_route(request: Request) -> RedirectResponse:
    form = await request.form()
    try:
        _, created = save_prospect_record(parse_prospect_form(form))
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    message = "Prospect created" if created else "Prospect updated"
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus(message)}", status_code=303)


@app.post("/prospects/{prospect_id}/delete")
async def delete_prospect_route(prospect_id: str) -> RedirectResponse:
    try:
        delete_prospect_record(prospect_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Prospect deleted')}", status_code=303)


@app.post("/prospects/{prospect_id}/convert")
async def convert_prospect_route(prospect_id: str) -> RedirectResponse:
    try:
        convert_prospect_to_customer(prospect_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Prospect converted to customer')}", status_code=303)

@app.post("/invoices/{invoice_number}/status")
async def set_invoice_status(invoice_number: str, request: Request) -> RedirectResponse:
    form = await request.form()
    status = clean_text(form.get("status"))
    if not status:
        raise HTTPException(status_code=400, detail="Status is required")
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        invoices = snapshot["Invoices"].copy().fillna("")
        mask = invoices["invoice_number"].astype(str) == invoice_number
        if not mask.any():
            raise HTTPException(status_code=404, detail="Invoice not found")
        normalized_status = normalize_status(status)
        invoices.loc[mask, "status"] = normalized_status
        invoices.loc[mask, "updated_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")

        updated_row = invoices.loc[mask].iloc[0].to_dict()
        try:
            line_items = json.loads(updated_row.get("line_items_json") or "[]")
        except json.JSONDecodeError:
            line_items = []
        pdf_path_text = clean_text(updated_row.get("pdf_path"))
        if pdf_path_text:
            pdf_path = APP_DIR / pdf_path_text
        else:
            pdf_path = invoice_pdf_path(
                invoice_number,
                clean_text(updated_row.get("invoice_date")),
                clean_text(updated_row.get("customer_name")),
            )
            relative_pdf_path = str(pdf_path.relative_to(APP_DIR)).replace("\\", "/")
            invoices.loc[mask, "pdf_path"] = relative_pdf_path
            updated_row["pdf_path"] = relative_pdf_path
        create_invoice_pdf(updated_row, line_items, pdf_path)

        snapshot["Invoices"] = invoices
        write_snapshot(snapshot)
    return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice_number}?notice={quote_plus('Status updated')}", status_code=303)


@app.post("/invoices/{invoice_number}/email")
async def email_invoice(invoice_number: str) -> RedirectResponse:
    invoice = find_invoice(invoice_number)
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    try:
        send_invoice_email(invoice)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice_number}?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice_number}?notice={quote_plus('Email sent')}", status_code=303)


@app.get("/invoices/{invoice_number}/pdf")
def download_pdf(invoice_number: str) -> FileResponse:
    invoice = find_invoice(invoice_number)
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    pdf_path = APP_DIR / clean_text(invoice.get("pdf_path"))
    if not pdf_path.exists():
        raise HTTPException(status_code=404, detail="PDF not found")
    return FileResponse(path=str(pdf_path), media_type="application/pdf", filename=pdf_path.name)


def main() -> None:
    import uvicorn

    port = int(os.getenv("APP_PORT", "8000"))
    host = os.getenv("APP_HOST", "127.0.0.1")
    print(f"{BUSINESS_NAME} starting on {host}:{port}")
    print(f"Local URL: http://localhost:{port}{ROOT_PATH}")
    uvicorn.run("app:app", host=host, port=port, reload=False)



if __name__ == "__main__":
    main()