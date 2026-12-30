from __future__ import annotations

import json
import os
import re
import asyncio
import shutil
import socket
import subprocess
import tempfile
import csv
import io
import zipfile
import base64
import hashlib
import hmac
import secrets
import sqlite3
import time
import threading
from dataclasses import dataclass
from contextvars import ContextVar
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from email.message import EmailMessage
from html import escape as html_escape
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import quote, quote_plus, urlencode
from urllib.request import Request as URLRequest, urlopen

import pandas as pd
import pytesseract
import smtplib
from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException, Request
from fastapi.encoders import jsonable_encoder
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from PIL import Image as PILImage, ImageOps, UnidentifiedImageError
from pillow_heif import register_heif_opener
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from business_features import generate_due_recurring_invoices, initialize_operations_schema, router as operations_router, seed_test_operations


APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
PDF_DIR = APP_DIR / "invoices"
BACKUP_DIR = DATA_DIR / "backups"
MAP_TILE_CACHE_DIR = DATA_DIR / "map_tiles"
BUSINESS_SEARCH_CACHE_PATH = DATA_DIR / "NobarTech_Business_Search_Cache.json"
CUSTOMER_MAP_CACHE_PATH = DATA_DIR / "NobarTech_Customer_Map_Cache.json"
BUSINESS_CARD_DIR = DATA_DIR / "business_cards"
ATTACHMENT_DIR = DATA_DIR / "attachments"
EXPENSE_RECEIPT_DIR = DATA_DIR / "expense_receipts"
ODS_PATH = DATA_DIR / "NobarTech_Invoice_Log.ods"
LEGACY_XLSX_PATH = DATA_DIR / "NobarTech_Invoice_Log.xlsx"
LOCK_PATH = DATA_DIR / "NobarTech_Invoice_Log.lock"
PROSPECTS_PATH = DATA_DIR / "NobarTech_Prospects.ods"
PROSPECTS_LOCK_PATH = DATA_DIR / "NobarTech_Prospects.lock"

# Stable fictional locations used only by the demonstration dataset.  The demo
# street addresses are intentionally not treated as real customer data, so the
# map must not depend on a third-party geocoder recognizing them.
DEMO_MAP_LOCATIONS: dict[str, dict[str, Any]] = {
    "demo-customer-1": {"address": "245 Market Street, Detroit, MI 48226", "latitude": 42.3334, "longitude": -83.0470},
    "demo-customer-2": {"address": "88 Jefferson Avenue, Detroit, MI 48226", "latitude": 42.3295, "longitude": -83.0417},
    "demo-customer-3": {"address": "301 Woodward Avenue, Detroit, MI 48226", "latitude": 42.3321, "longitude": -83.0464},
    "demo-customer-4": {"address": "1777 Michigan Avenue, Detroit, MI 48216", "latitude": 42.3317, "longitude": -83.0687},
    "demo-customer-5": {"address": "150 West Fort Street, Detroit, MI 48226", "latitude": 42.3298, "longitude": -83.0500},
    "demo-customer-6": {"address": "400 Renaissance Center, Detroit, MI 48243", "latitude": 42.3293, "longitude": -83.0398},
    "demo-customer-7": {"address": "2934 Russell Street, Detroit, MI 48207", "latitude": 42.3473, "longitude": -83.0417},
    "demo-customer-8": {"address": "500 Griswold Street, Detroit, MI 48226", "latitude": 42.3290, "longitude": -83.0469},
    "demo-prospect-1": {"address": "1420 Woodward Avenue, Detroit, MI 48226", "latitude": 42.3353, "longitude": -83.0493},
    "demo-prospect-2": {"address": "3901 Beaubien Boulevard, Detroit, MI 48201", "latitude": 42.3512, "longitude": -83.0560},
    "demo-prospect-3": {"address": "460 West Baltimore Avenue, Detroit, MI 48202", "latitude": 42.3693, "longitude": -83.0730},
    "demo-prospect-4": {"address": "3400 Russell Street, Detroit, MI 48207", "latitude": 42.3519, "longitude": -83.0427},
    "demo-prospect-5": {"address": "1001 Woodward Avenue, Detroit, MI 48226", "latitude": 42.3329, "longitude": -83.0477},
    "demo-prospect-6": {"address": "2937 East Grand Boulevard, Detroit, MI 48202", "latitude": 42.3721, "longitude": -83.0634},
    "demo-prospect-7": {"address": "6500 Woodward Avenue, Detroit, MI 48202", "latitude": 42.3743, "longitude": -83.0738},
    "demo-prospect-8": {"address": "1300 Lafayette East, Detroit, MI 48207", "latitude": 42.3394, "longitude": -83.0357},
    "demo-prospect-9": {"address": "1900 Atwater Street, Detroit, MI 48207", "latitude": 42.3328, "longitude": -83.0275},
    "demo-prospect-10": {"address": "719 Griswold Street, Detroit, MI 48226", "latitude": 42.3306, "longitude": -83.0483},
}
DELETED_CUSTOMERS_PATH = DATA_DIR / "NobarTech_Deleted_Customers.json"
DELETED_PROSPECTS_PATH = DATA_DIR / "NobarTech_Deleted_Prospects.json"
DELETED_INVOICES_PATH = DATA_DIR / "NobarTech_Deleted_Invoices.json"
DELETED_RETENTION_DAYS = 30
SETTINGS_PATH = DATA_DIR / "NobarTech_Settings.json"
ACTIVITY_PATH = DATA_DIR / "NobarTech_Activity.json"
EMAIL_HISTORY_PATH = DATA_DIR / "NobarTech_Email_History.json"
DATABASE_PATH = DATA_DIR / "NobarTech_Invoice_Manager.sqlite3"
SESSION_SECRET_PATH = DATA_DIR / ".session_secret"
ACTIVE_DATASET_PATH = DATA_DIR / ".active_dataset"
TEST_ODS_PATH = DATA_DIR / "NobarTech_Test_Invoice_Log.ods"
TEST_PROSPECTS_PATH = DATA_DIR / "NobarTech_Test_Prospects.ods"
TEST_DELETED_CUSTOMERS_PATH = DATA_DIR / "NobarTech_Test_Deleted_Customers.json"
TEST_DELETED_PROSPECTS_PATH = DATA_DIR / "NobarTech_Test_Deleted_Prospects.json"
TEST_DELETED_INVOICES_PATH = DATA_DIR / "NobarTech_Test_Deleted_Invoices.json"
LOGO_PATH = APP_DIR / "logo.png"
TEMPLATE_DIR = APP_DIR / "templates"
BUSINESS_SEARCH_CACHE_SECONDS = 24 * 60 * 60
BUSINESS_SEARCH_LOCK = threading.Lock()
BUSINESS_SEARCH_LAST_REQUEST_AT = 0.0

load_dotenv(APP_DIR / ".env")
BUSINESS_SEARCH_API_URL = os.getenv(
    "BUSINESS_SEARCH_API_URL", "https://nominatim.openstreetmap.org/search"
).strip()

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
    "payment_method",
    "payment_date",
    "payment_reference",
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
    "formatted_address",
    "latitude",
    "longitude",
    "address_verified_at",
    "created_at",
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
    "formatted_address",
    "latitude",
    "longitude",
    "address_verified_at",
    "website",
    "industry",
    "date_visited",
    "last_contacted",
    "status",
    "notes",
    "business_card_image",
    "created_at",
    "updated_at",
]
PROSPECT_STATUSES = ["new", "visited", "interested", "follow_up", "customer", "not_interested"]

BUSINESS_NAME = os.getenv("BUSINESS_NAME", "Example Business")
BUSINESS_EMAIL = os.getenv("BUSINESS_EMAIL", "billing@example.invalid")
BUSINESS_PHONE = os.getenv("BUSINESS_PHONE", "")
BUSINESS_WEBSITE = os.getenv("BUSINESS_WEBSITE", "")
BUSINESS_TAGLINE = os.getenv("BUSINESS_TAGLINE", "Practical automation and IT support")

SMTP_HOST = os.getenv("SMTP_HOST", "").strip()
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USERNAME = os.getenv("SMTP_USERNAME", "").strip()
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "").strip()
SMTP_FROM = os.getenv("SMTP_FROM", BUSINESS_EMAIL).strip()
SMTP_USE_TLS = os.getenv("SMTP_USE_TLS", "true").strip().lower() not in {"0", "false", "no"}
SMTP_USE_SSL = os.getenv("SMTP_USE_SSL", "false").strip().lower() in {"1", "true", "yes"}
AUTH_ENABLED = os.getenv("APP_AUTH_ENABLED", "true").strip().lower() not in {"0", "false", "no"}
SESSION_HOURS = max(1, int(os.getenv("APP_SESSION_HOURS", "12")))

app = FastAPI(title=f"{BUSINESS_NAME} Invoice Manager")
app.include_router(operations_router)
templates = Jinja2Templates(directory=str(TEMPLATE_DIR))
ROOT_PATH = os.getenv("APP_ROOT_PATH", "").rstrip("/")
register_heif_opener()


def active_dataset() -> str:
    try:
        value = ACTIVE_DATASET_PATH.read_text(encoding="utf-8").strip().lower()
    except OSError:
        value = "prod"
    return "test" if value == "test" else "prod"


def is_test_record_id(record_id: str) -> bool:
    return str(record_id).startswith("TEST-")


def database_record_id(record_id: str, dataset: str | None = None) -> str:
    selected = dataset or active_dataset()
    clean = str(record_id)
    return f"TEST-{clean}" if selected == "test" and not is_test_record_id(clean) else clean


def selected_ods_path() -> Path:
    return TEST_ODS_PATH if active_dataset() == "test" else ODS_PATH


def selected_prospects_path() -> Path:
    return TEST_PROSPECTS_PATH if active_dataset() == "test" else PROSPECTS_PATH


def selected_deleted_path(kind: str) -> Path:
    production = {"customers": DELETED_CUSTOMERS_PATH, "prospects": DELETED_PROSPECTS_PATH, "invoices": DELETED_INVOICES_PATH}
    testing = {"customers": TEST_DELETED_CUSTOMERS_PATH, "prospects": TEST_DELETED_PROSPECTS_PATH, "invoices": TEST_DELETED_INVOICES_PATH}
    return (testing if active_dataset() == "test" else production)[kind]


def database_connection() -> sqlite3.Connection:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(DATABASE_PATH, timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA journal_mode=WAL")
    connection.execute("PRAGMA foreign_keys=ON")
    return connection


def initialize_database_schema() -> None:
    with database_connection() as connection:
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS app_meta (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS invoices (
                record_id TEXT PRIMARY KEY,
                payload_json TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS customers (
                record_id TEXT PRIMARY KEY,
                payload_json TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS prospects (
                record_id TEXT PRIMARY KEY,
                payload_json TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS users (
                username TEXT PRIMARY KEY,
                password_hash TEXT NOT NULL,
                created_at TEXT NOT NULL,
                last_login_at TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS audit_events (
                event_id INTEGER PRIMARY KEY AUTOINCREMENT,
                timestamp TEXT NOT NULL,
                username TEXT NOT NULL,
                kind TEXT NOT NULL,
                action TEXT NOT NULL,
                label TEXT NOT NULL,
                details TEXT NOT NULL,
                request_ip TEXT NOT NULL DEFAULT ''
            );
            """
        )
        user_columns = {row["name"] for row in connection.execute("PRAGMA table_info(users)").fetchall()}
        for column, definition in {
            "display_name": "TEXT NOT NULL DEFAULT ''",
            "email": "TEXT NOT NULL DEFAULT ''",
            "phone": "TEXT NOT NULL DEFAULT ''",
            "updated_at": "TEXT NOT NULL DEFAULT ''",
        }.items():
            if column not in user_columns:
                connection.execute(f"ALTER TABLE users ADD COLUMN {column} {definition}")


def database_is_migrated() -> bool:
    if not DATABASE_PATH.exists():
        return False
    initialize_database_schema()
    with database_connection() as connection:
        row = connection.execute("SELECT value FROM app_meta WHERE key='records_migrated'").fetchone()
        return bool(row and row["value"] == "1")


def frame_from_database(table: str, columns: list[str]) -> pd.DataFrame:
    initialize_database_schema()
    with database_connection() as connection:
        rows = connection.execute(f"SELECT record_id,payload_json FROM {table} ORDER BY record_id").fetchall()
    test_mode = active_dataset() == "test"
    rows = [row for row in rows if is_test_record_id(row["record_id"]) == test_mode]
    payloads = [json.loads(row["payload_json"]) for row in rows]
    return pd.DataFrame(payloads, columns=columns).reindex(columns=columns, fill_value="")


def replace_database_records(table: str, id_column: str, frame: pd.DataFrame) -> None:
    initialize_database_schema()
    now_text = datetime.now().isoformat(sep=" ", timespec="seconds")
    rows = []
    for raw in frame.fillna("").to_dict(orient="records"):
        payload = {key: (value.item() if hasattr(value, "item") else value) for key, value in raw.items()}
        record_id = clean_text(payload.get(id_column))
        if record_id:
            rows.append((database_record_id(record_id), json.dumps(payload, ensure_ascii=False, default=str), now_text))
    with database_connection() as connection:
        connection.execute("BEGIN IMMEDIATE")
        existing = connection.execute(f"SELECT record_id FROM {table}").fetchall()
        test_mode = active_dataset() == "test"
        delete_ids = [(row["record_id"],) for row in existing if is_test_record_id(row["record_id"]) == test_mode]
        connection.executemany(f"DELETE FROM {table} WHERE record_id=?", delete_ids)
        connection.executemany(
            f"INSERT INTO {table}(record_id,payload_json,updated_at) VALUES(?,?,?)",
            rows,
        )
        connection.execute(
            "INSERT INTO app_meta(key,value) VALUES('records_migrated','1') "
            "ON CONFLICT(key) DO UPDATE SET value='1'"
        )


def password_digest(password: str, *, encoded: str = "") -> str:
    if encoded:
        algorithm, iterations_text, salt_hex, _ = encoded.split("$", 3)
        if algorithm != "pbkdf2_sha256":
            raise ValueError("Unsupported password format")
        iterations = int(iterations_text)
        salt = bytes.fromhex(salt_hex)
    else:
        iterations = 310_000
        salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iterations)
    return f"pbkdf2_sha256${iterations}${salt.hex()}${digest.hex()}"


def verify_password(password: str, encoded: str) -> bool:
    try:
        return hmac.compare_digest(password_digest(password, encoded=encoded), encoded)
    except (ValueError, TypeError):
        return False


def session_secret() -> bytes:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    if not SESSION_SECRET_PATH.exists():
        SESSION_SECRET_PATH.write_text(secrets.token_hex(32), encoding="utf-8")
    return SESSION_SECRET_PATH.read_text(encoding="utf-8").strip().encode("utf-8")


def create_session_token(username: str) -> str:
    expires = int(time.time()) + SESSION_HOURS * 3600
    value = f"{username}|{expires}"
    signature = hmac.new(session_secret(), value.encode("utf-8"), hashlib.sha256).hexdigest()
    return base64.urlsafe_b64encode(f"{value}|{signature}".encode("utf-8")).decode("ascii")


def session_username(token: str) -> str:
    try:
        decoded = base64.urlsafe_b64decode(token.encode("ascii")).decode("utf-8")
        username, expires_text, signature = decoded.rsplit("|", 2)
        value = f"{username}|{expires_text}"
        expected = hmac.new(session_secret(), value.encode("utf-8"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(signature, expected) or int(expires_text) < int(time.time()):
            return ""
        return username
    except (ValueError, TypeError, UnicodeError):
        return ""


def user_count() -> int:
    initialize_database_schema()
    with database_connection() as connection:
        return int(connection.execute("SELECT COUNT(*) FROM users").fetchone()[0])


def account_record(username: str) -> dict[str, str]:
    initialize_database_schema()
    with database_connection() as connection:
        row = connection.execute(
            "SELECT username,display_name,email,phone,created_at,last_login_at,updated_at "
            "FROM users WHERE username=?",
            (username,),
        ).fetchone()
    return {key: clean_text(row[key]) for key in row.keys()} if row else {
        "username": username, "display_name": "", "email": "", "phone": "",
        "created_at": "", "last_login_at": "", "updated_at": "",
    }


LOGIN_ATTEMPTS: dict[str, list[float]] = {}
CURRENT_USERNAME: ContextVar[str] = ContextVar("current_username", default="system")
CURRENT_REQUEST_IP: ContextVar[str] = ContextVar("current_request_ip", default="")


@app.middleware("http")
async def authentication_middleware(request: Request, call_next):
    if not AUTH_ENABLED:
        request.state.username = "local-user"
        username_token = CURRENT_USERNAME.set("local-user")
        ip_token = CURRENT_REQUEST_IP.set(request.client.host if request.client else "")
        try:
            return await call_next(request)
        finally:
            CURRENT_USERNAME.reset(username_token)
            CURRENT_REQUEST_IP.reset(ip_token)
    path = request.url.path
    public_paths = {
        "/login", "/logout", "/setup", "/health", "/manifest.webmanifest",
        "/service-worker.js", "/logo.png",
    }
    if path in public_paths or path.startswith("/assets/"):
        return await call_next(request)
    if user_count() == 0:
        return RedirectResponse(f"{ROOT_PATH}/setup", status_code=303)
    username = session_username(request.cookies.get("nobartech_session", ""))
    if not username:
        if path.startswith("/api/"):
            return JSONResponse({"ok": False, "error": "Authentication required"}, status_code=401)
        return RedirectResponse(f"{ROOT_PATH}/login", status_code=303)
    request.state.username = username
    username_token = CURRENT_USERNAME.set(username)
    ip_token = CURRENT_REQUEST_IP.set(request.client.host if request.client else "")
    try:
        return await call_next(request)
    finally:
        CURRENT_USERNAME.reset(username_token)
        CURRENT_REQUEST_IP.reset(ip_token)


@app.middleware("http")
async def security_headers_middleware(request: Request, call_next):
    response = await call_next(request)
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("Referrer-Policy", "same-origin")
    response.headers.setdefault("Permissions-Policy", "camera=(self), microphone=(), geolocation=(self)")
    response.headers.setdefault("Cache-Control", "no-store" if request.url.path in {"/login", "/setup"} else "private")
    if request.url.scheme == "https":
        response.headers.setdefault("Strict-Transport-Security", "max-age=31536000; includeSubDomains")
    return response


@app.get("/setup", response_class=HTMLResponse)
def setup_account_page(request: Request) -> HTMLResponse:
    if not AUTH_ENABLED:
        return RedirectResponse(f"{ROOT_PATH}/", status_code=303)
    if user_count():
        return RedirectResponse(f"{ROOT_PATH}/login", status_code=303)
    return templates.TemplateResponse(
        request=request,
        name="login.html",
        context={"request": request, "root_path": ROOT_PATH, "setup": True, "error": ""},
        headers={"Cache-Control": "no-store"},
    )


@app.post("/setup")
async def setup_account(request: Request):
    if user_count():
        return RedirectResponse(f"{ROOT_PATH}/login", status_code=303)
    form = await request.form()
    username = clean_text(form.get("username")).lower()
    password = str(form.get("password") or "")
    confirmation = str(form.get("confirm_password") or "")
    error = ""
    if not re.fullmatch(r"[a-z0-9._-]{3,40}", username):
        error = "Use 3–40 letters, numbers, periods, underscores, or hyphens."
    elif len(password) < 12:
        error = "Use a password containing at least 12 characters."
    elif password != confirmation:
        error = "The passwords do not match."
    if error:
        return templates.TemplateResponse(
            request=request,
            name="login.html",
            context={"request": request, "root_path": ROOT_PATH, "setup": True, "error": error},
            status_code=400,
            headers={"Cache-Control": "no-store"},
        )
    initialize_database_schema()
    with database_connection() as connection:
        connection.execute(
            "INSERT INTO users(username,password_hash,created_at) VALUES(?,?,?)",
            (username, password_digest(password), datetime.now().isoformat(sep=" ", timespec="seconds")),
        )
    response = RedirectResponse(f"{ROOT_PATH}/", status_code=303)
    response.set_cookie(
        "nobartech_session", create_session_token(username), max_age=SESSION_HOURS * 3600,
        httponly=True, samesite="lax", secure=request.url.scheme == "https", path="/",
    )
    response.headers["Cache-Control"] = "no-store"
    return response


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request) -> HTMLResponse:
    if user_count() == 0:
        return RedirectResponse(f"{ROOT_PATH}/setup", status_code=303)
    if session_username(request.cookies.get("nobartech_session", "")):
        return RedirectResponse(f"{ROOT_PATH}/", status_code=303)
    return templates.TemplateResponse(
        request=request,
        name="login.html",
        context={"request": request, "root_path": ROOT_PATH, "setup": False, "error": ""},
        headers={"Cache-Control": "no-store"},
    )


@app.post("/login")
async def login(request: Request):
    form = await request.form()
    username = clean_text(form.get("username")).lower()
    password = str(form.get("password") or "")
    client_ip = request.client.host if request.client else "unknown"
    now = time.time()
    attempts = [stamp for stamp in LOGIN_ATTEMPTS.get(client_ip, []) if now - stamp < 900]
    if len(attempts) >= 5:
        error = "Too many unsuccessful attempts. Try again in 15 minutes."
    else:
        with database_connection() as connection:
            row = connection.execute(
                "SELECT username,password_hash FROM users WHERE username=?", (username,)
            ).fetchone()
        if row and verify_password(password, row["password_hash"]):
            LOGIN_ATTEMPTS.pop(client_ip, None)
            with database_connection() as connection:
                connection.execute(
                    "UPDATE users SET last_login_at=? WHERE username=?",
                    (datetime.now().isoformat(sep=" ", timespec="seconds"), username),
                )
            response = RedirectResponse(f"{ROOT_PATH}/", status_code=303)
            response.set_cookie(
                "nobartech_session", create_session_token(username), max_age=SESSION_HOURS * 3600,
                httponly=True, samesite="lax", secure=request.url.scheme == "https", path="/",
            )
            response.headers["Cache-Control"] = "no-store"
            return response
        attempts.append(now)
        LOGIN_ATTEMPTS[client_ip] = attempts
        error = "Incorrect username or password."
    return templates.TemplateResponse(
        request=request,
        name="login.html",
        context={"request": request, "root_path": ROOT_PATH, "setup": False, "error": error},
        status_code=401,
        headers={"Cache-Control": "no-store"},
    )


@app.get("/logout")
@app.post("/logout")
def logout() -> RedirectResponse:
    response = RedirectResponse(f"{ROOT_PATH}/login", status_code=303)
    response.delete_cookie("nobartech_session", path="/")
    response.delete_cookie("nobartech_session", path=ROOT_PATH)
    response.headers["Cache-Control"] = "no-store"
    return response


@app.post("/account")
async def update_account(request: Request) -> RedirectResponse:
    current_username = clean_text(getattr(request.state, "username", "")).lower()
    form = await request.form()
    requested_username = clean_text(form.get("username")).lower()
    display_name = clean_text(form.get("display_name"))
    email = clean_text(form.get("account_email"))
    phone = clean_text(form.get("account_phone"))
    current_password = str(form.get("current_password") or "")
    new_password = str(form.get("new_password") or "")
    confirm_password = str(form.get("confirm_password") or "")

    error = ""
    if not re.fullmatch(r"[a-z0-9._-]{3,40}", requested_username):
        error = "Use 3-40 letters, numbers, periods, underscores, or hyphens for the username."
    elif email and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        error = "Enter a valid account email address."

    initialize_database_schema()
    with database_connection() as connection:
        row = connection.execute(
            "SELECT username,password_hash FROM users WHERE username=?", (current_username,)
        ).fetchone()
        if not row or not verify_password(current_password, row["password_hash"]):
            error = error or "Current password is incorrect."
        elif requested_username != current_username and connection.execute(
            "SELECT 1 FROM users WHERE username=?", (requested_username,)
        ).fetchone():
            error = "That username is already in use."
        elif new_password and len(new_password) < 12:
            error = "A new password must contain at least 12 characters."
        elif new_password != confirm_password:
            error = "The new password confirmation does not match."

        if error:
            return RedirectResponse(
                url=f"{ROOT_PATH}/?error={quote_plus(error)}", status_code=303
            )

        password_hash = password_digest(new_password) if new_password else row["password_hash"]
        connection.execute(
            "UPDATE users SET username=?,display_name=?,email=?,phone=?,password_hash=?,updated_at=? "
            "WHERE username=?",
            (
                requested_username, display_name, email, phone, password_hash,
                datetime.now().isoformat(sep=" ", timespec="seconds"), current_username,
            ),
        )

    log_activity(
        "account", "updated", requested_username,
        f"Username changed from {current_username}" if requested_username != current_username else "Profile details updated",
    )
    response = RedirectResponse(
        url=f"{ROOT_PATH}/?notice={quote_plus('Account settings saved')}", status_code=303
    )
    response.set_cookie(
        "nobartech_session", create_session_token(requested_username),
        max_age=SESSION_HOURS * 3600, httponly=True, samesite="lax",
        secure=request.url.scheme == "https", path="/",
    )
    response.headers["Cache-Control"] = "no-store"
    return response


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
    payment_method: str
    payment_date: str
    payment_reference: str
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
    company = clean_text(form_data.get("company"))
    if not invoice_date:
        raise ValueError("Invoice date is required.")
    if not due_date:
        raise ValueError("Due date is required.")
    if not customer_name and not company:
        raise ValueError("Enter a customer name or company.")
    tax_text = clean_text(form_data.get("tax_rate"))
    tax_rate = decimal_from_text(tax_text or "0", "Tax rate", allow_zero=True)
    return InvoicePayload(
        customer_id=clean_text(form_data.get("customer_id")),
        invoice_number=invoice_number,
        invoice_date=invoice_date,
        due_date=due_date,
        customer_name=customer_name,
        company=company,
        email=clean_text(form_data.get("email")),
        phone=clean_text(form_data.get("phone")),
        address=clean_text(form_data.get("address")),
        status=normalize_status(clean_text(form_data.get("status"))),
        payment_terms=clean_text(form_data.get("payment_terms")) or "Due on receipt",
        payment_method=clean_text(form_data.get("payment_method")),
        payment_date=clean_text(form_data.get("payment_date")),
        payment_reference=clean_text(form_data.get("payment_reference")),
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
        "payment_method": clean_text(form_data.get("payment_method")),
        "payment_date": clean_text(form_data.get("payment_date")),
        "payment_reference": clean_text(form_data.get("payment_reference")),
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
    allowed = {"estimate", "draft", "sent", "viewed", "unpaid", "partial", "paid", "overdue", "void"}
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
    "payment_method", "payment_date", "payment_reference",
    "line_items_json", "notes", "pdf_path", "created_at", "updated_at",
]
CUSTOMER_TEXT_COLUMNS = [
    "customer_id", "customer_name", "company", "email", "phone", "address", "created_at", "last_used_at",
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
    if database_is_migrated():
        return normalize_snapshot_dtypes({
            "Invoices": frame_from_database("invoices", INVOICE_COLUMNS),
            "Customers": frame_from_database("customers", CUSTOMER_COLUMNS),
        })
    workbook_path = selected_ods_path()
    if workbook_path.exists():
        sheets = pd.read_excel(workbook_path, engine="odf", sheet_name=None)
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
    replace_database_records("invoices", "invoice_number", snapshot["Invoices"])
    replace_database_records("customers", "customer_id", snapshot["Customers"])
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
        workbook_path = selected_ods_path()
        if workbook_path.exists():
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
            shutil.copy2(workbook_path, BACKUP_DIR / f"{workbook_path.stem}_{stamp}.ods")
        os.replace(temp_path, workbook_path)
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)



def normalize_prospect_frame(frame: pd.DataFrame) -> pd.DataFrame:
    frame = frame.copy().reindex(columns=PROSPECT_COLUMNS, fill_value="")
    for column in PROSPECT_COLUMNS:
        frame[column] = frame[column].map(lambda value: "" if pd.isna(value) else str(value)).astype(object)
    return frame


def load_prospects() -> pd.DataFrame:
    if database_is_migrated():
        return normalize_prospect_frame(frame_from_database("prospects", PROSPECT_COLUMNS))
    prospects_path = selected_prospects_path()
    if not prospects_path.exists():
        return empty_frame(PROSPECT_COLUMNS)
    frame = pd.read_excel(prospects_path, engine="odf", sheet_name="Prospects")
    return normalize_prospect_frame(frame)


def read_prospects() -> pd.DataFrame:
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        return load_prospects()


def write_prospects(frame: pd.DataFrame) -> None:
    ensure_directories()
    frame = normalize_prospect_frame(frame)
    if not frame.empty and frame["prospect_id"].astype(str).duplicated().any():
        raise ValueError("Prospect IDs must be unique.")
    replace_database_records("prospects", "prospect_id", frame)
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".ods", dir=DATA_DIR)
    temp_path = Path(temp_file.name)
    temp_file.close()
    try:
        with pd.ExcelWriter(temp_path, engine="odf") as writer:
            frame.to_excel(writer, index=False, sheet_name="Prospects")
        validated = pd.read_excel(temp_path, engine="odf", sheet_name="Prospects")
        normalize_prospect_frame(validated)
        os.replace(temp_path, selected_prospects_path())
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
        if active_dataset() == "test":
            demo_location = DEMO_MAP_LOCATIONS.get(clean_text(row.get("prospect_id")))
            if demo_location:
                row["address"] = clean_text(row.get("address")) or demo_location["address"]
                row["formatted_address"] = clean_text(row.get("formatted_address")) or demo_location["address"]
                row["latitude"] = clean_text(row.get("latitude")) or str(demo_location["latitude"])
                row["longitude"] = clean_text(row.get("longitude")) or str(demo_location["longitude"])
                row["address_verified_at"] = clean_text(row.get("address_verified_at")) or "demo"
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
        "formatted_address": clean_text(form.get("prospect_formatted_address")),
        "latitude": clean_text(form.get("prospect_latitude")),
        "longitude": clean_text(form.get("prospect_longitude")),
        "address_verified_at": clean_text(form.get("prospect_address_verified_at")),
        "website": clean_text(form.get("website")),
        "industry": clean_text(form.get("industry")),
        "date_visited": clean_text(form.get("date_visited")),
        "last_contacted": clean_text(form.get("last_contacted")),
        "status": status,
        "notes": clean_text(form.get("prospect_notes")),
        "business_card_image": clean_text(form.get("business_card_image")),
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
        row = {key: clean_text(value) for key, value in frame.loc[mask].iloc[0].to_dict().items()}
        deleted_path = selected_deleted_path("prospects")
        deleted_rows = [r for r in _load_deleted_records(deleted_path) if clean_text(r.get("prospect_id")) != prospect_id]
        row["deleted_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")
        deleted_rows.append(row)
        _write_deleted_records(deleted_path, deleted_rows)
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
            payment_method="", payment_date="", payment_reference="",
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
        max_logo_width = 2.6 * inch
        max_logo_height = 0.95 * inch
        try:
            logo_width, logo_height = PILImage.open(LOGO_PATH).size
        except Exception:
            logo_width, logo_height = (0, 0)
        if logo_width and logo_height:
            scale = min(max_logo_width / logo_width, max_logo_height / logo_height)
            logo.drawWidth = logo_width * scale
            logo.drawHeight = logo_height * scale
        else:
            logo._restrictSize(max_logo_width, max_logo_height)
        title_table = Table(
            [[logo, Paragraph("<font size=24><b>INVOICE</b></font>", styles["Title"]), ""]],
            colWidths=[2.1 * inch, 2.7 * inch, 2.1 * inch],
        )
    else:
        title_table = Table(
            [[Paragraph(f"<b>{BUSINESS_NAME}</b>", styles["Title"]), Paragraph("<font size=24><b>INVOICE</b></font>", styles["Title"]), ""]],
            colWidths=[2.1 * inch, 2.7 * inch, 2.1 * inch],
        )
    title_table.setStyle(
        TableStyle(
            [
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ALIGN", (0, 0), (0, 0), "LEFT"),
                ("ALIGN", (1, 0), (1, 0), "CENTER"),
                ("ALIGN", (2, 0), (2, 0), "RIGHT"),
            ]
        )
    )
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
        [pdf_cell("Payment Method", "PdfLabel"), pdf_cell(invoice.get("payment_method", "")), pdf_cell("Payment Date / Reference", "PdfLabel"), pdf_cell(" · ".join(part for part in [clean_text(invoice.get("payment_date")), clean_text(invoice.get("payment_reference"))] if part))],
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
        pdf_path = invoice_pdf_path(invoice_number, payload.invoice_date, payload.customer_name or payload.company)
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
            "payment_method": payload.payment_method,
            "payment_date": payload.payment_date,
            "payment_reference": payload.payment_reference,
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
        pdf_path = invoice_pdf_path(new_invoice_number, payload.invoice_date, payload.customer_name or payload.company)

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
            "payment_method": payload.payment_method,
            "payment_date": payload.payment_date,
            "payment_reference": payload.payment_reference,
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
        row = {key: clean_text(value) for key, value in invoices.loc[mask].iloc[0].to_dict().items()}
        deleted_path = selected_deleted_path("invoices")
        deleted_rows = [r for r in _load_deleted_records(deleted_path) if clean_text(r.get("invoice_number")) != invoice_number]
        row["deleted_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")
        deleted_rows.append(row)
        _write_deleted_records(deleted_path, deleted_rows)
        snapshot["Invoices"] = invoices.loc[~mask].reindex(columns=INVOICE_COLUMNS).reset_index(drop=True)
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)


def create_customer_record(form: Any) -> dict[str, Any]:
    customer_name = clean_text(form.get("customer_name"))
    if not customer_name:
        raise ValueError("Customer name is required.")

    company = clean_text(form.get("company"))
    email = clean_text(form.get("email"))
    phone = clean_text(form.get("phone"))
    address = clean_text(form.get("address"))
    formatted_address = clean_text(form.get("formatted_address"))
    latitude = clean_text(form.get("latitude"))
    longitude = clean_text(form.get("longitude"))
    address_verified_at = clean_text(form.get("address_verified_at"))
    if not (formatted_address and latitude and longitude and address_verified_at):
        formatted_address = ""
        latitude = ""
        longitude = ""
        address_verified_at = ""
    now_text = datetime.now().isoformat(sep=" ", timespec="seconds")

    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        customers = snapshot["Customers"].copy().fillna("")

        proposed = {
            "customer_name": customer_name,
            "company": company,
            "email": email,
            "phone": phone,
            "address": address,
        }
        proposed_key = customer_match_key(proposed)
        for row in customers.to_dict(orient="records"):
            if customer_match_key(row) == proposed_key:
                raise ValueError("A saved customer already uses these identifying details.")

        existing_ids = set(customers.get("customer_id", pd.Series(dtype=str)).astype(str))
        customer_id = make_customer_id(customer_name, company, email, phone, existing_ids)
        row = {
            "customer_id": customer_id,
            "customer_name": customer_name,
            "company": company,
            "email": email,
            "phone": phone,
            "address": address,
            "formatted_address": formatted_address,
            "latitude": latitude,
            "longitude": longitude,
            "address_verified_at": address_verified_at,
            "last_used_at": now_text,
            "invoice_count": 0,
        }
        customers = pd.concat(
            [customers, pd.DataFrame([row], columns=CUSTOMER_COLUMNS)],
            ignore_index=True,
        )
        snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
        write_snapshot(snapshot)

        created = next(
            (customer for customer in customer_rows(snapshot) if clean_text(customer.get("customer_id")) == customer_id),
            row,
        )
    return created


def update_customer_record(customer_id: str, form: Any) -> dict[str, Any]:
    customer_name = clean_text(form.get("customer_name"))
    if not customer_name:
        raise ValueError("Customer name is required.")

    company = clean_text(form.get("company"))
    email = clean_text(form.get("email"))
    phone = clean_text(form.get("phone"))
    address = clean_text(form.get("address"))
    formatted_address = clean_text(form.get("formatted_address"))
    latitude = clean_text(form.get("latitude"))
    longitude = clean_text(form.get("longitude"))
    address_verified_at = clean_text(form.get("address_verified_at"))
    if not (formatted_address and latitude and longitude and address_verified_at):
        formatted_address = ""
        latitude = ""
        longitude = ""
        address_verified_at = ""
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
        customers.loc[customer_mask, [
            "formatted_address", "latitude", "longitude", "address_verified_at"
        ]] = [formatted_address, latitude, longitude, address_verified_at]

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


def _load_deleted_records(path: Path) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return []
    return data if isinstance(data, list) else []


def _write_deleted_records(path: Path, rows: list[dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = path.with_suffix(".tmp")
    temp_path.write_text(json.dumps(rows, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(temp_path, path)


def _deleted_rows_for_display(path: Path, id_field: str) -> list[dict[str, Any]]:
    now = datetime.now()
    cutoff = now - timedelta(days=DELETED_RETENTION_DAYS)
    retained: list[dict[str, Any]] = []
    display_rows: list[dict[str, Any]] = []
    changed = False
    for raw in _load_deleted_records(path):
        row = dict(raw)
        try:
            deleted_at = datetime.fromisoformat(clean_text(row.get("deleted_at")))
        except ValueError:
            changed = True
            continue
        if deleted_at < cutoff:
            if path in {DELETED_INVOICES_PATH, TEST_DELETED_INVOICES_PATH}:
                pdf_text = clean_text(row.get("pdf_path"))
                if pdf_text:
                    (APP_DIR / pdf_text).unlink(missing_ok=True)
            changed = True
            continue
        retained.append(row)
        expires_at = deleted_at + timedelta(days=DELETED_RETENTION_DAYS)
        row["deleted_at_display"] = deleted_at.strftime("%b %-d, %Y") if os.name != "nt" else deleted_at.strftime("%b %#d, %Y")
        row["days_remaining"] = max(0, (expires_at.date() - now.date()).days)
        row[id_field] = clean_text(row.get(id_field))
        display_rows.append(row)
    if changed:
        _write_deleted_records(path, retained)
    display_rows.sort(key=lambda r: clean_text(r.get("deleted_at")), reverse=True)
    return display_rows


def deleted_prospect_rows() -> list[dict[str, Any]]:
    rows = _deleted_rows_for_display(selected_deleted_path("prospects"), "prospect_id")
    for row in rows:
        row["contact_name"] = " ".join(filter(None, [clean_text(row.get("contact_first_name")), clean_text(row.get("contact_last_name"))]))
    return rows


def restore_prospect_record(prospect_id: str) -> None:
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        deleted_path = selected_deleted_path("prospects")
        deleted_rows = _load_deleted_records(deleted_path)
        row = next((r for r in deleted_rows if clean_text(r.get("prospect_id")) == prospect_id), None)
        if row is None:
            raise ValueError("Deleted prospect not found.")
        frame = load_prospects().fillna("")
        if (frame["prospect_id"].astype(str) == prospect_id).any():
            raise ValueError("A prospect with this ID already exists.")
        restored = {column: clean_text(row.get(column)) for column in PROSPECT_COLUMNS}
        frame = pd.concat([frame, pd.DataFrame([restored], columns=PROSPECT_COLUMNS)], ignore_index=True)
        write_prospects(frame)
        _write_deleted_records(deleted_path, [r for r in deleted_rows if clean_text(r.get("prospect_id")) != prospect_id])


def purge_prospect_record(prospect_id: str) -> None:
    deleted_path = selected_deleted_path("prospects")
    rows = _load_deleted_records(deleted_path)
    remaining = [r for r in rows if clean_text(r.get("prospect_id")) != prospect_id]
    if len(remaining) == len(rows):
        raise ValueError("Deleted prospect not found.")
    _write_deleted_records(deleted_path, remaining)


def deleted_invoice_rows() -> list[dict[str, Any]]:
    rows = _deleted_rows_for_display(selected_deleted_path("invoices"), "invoice_number")
    for row in rows:
        try:
            total = Decimal(clean_text(row.get("total")) or "0")
        except InvalidOperation:
            total = Decimal("0")
        row["total_display"] = f"${total:,.2f}"
    return rows


def restore_invoice_record(invoice_number: str) -> None:
    with CrossProcessFileLock(LOCK_PATH):
        deleted_path = selected_deleted_path("invoices")
        deleted_rows = _load_deleted_records(deleted_path)
        row = next((r for r in deleted_rows if clean_text(r.get("invoice_number")) == invoice_number), None)
        if row is None:
            raise ValueError("Deleted invoice not found.")
        snapshot = load_existing_snapshot()
        invoices = snapshot["Invoices"].copy().fillna("")
        if (invoices["invoice_number"].astype(str) == invoice_number).any():
            raise ValueError("An invoice with this number already exists.")
        restored = {column: clean_text(row.get(column)) for column in INVOICE_COLUMNS}
        invoices = pd.concat([invoices, pd.DataFrame([restored], columns=INVOICE_COLUMNS)], ignore_index=True)
        snapshot["Invoices"] = invoices.reindex(columns=INVOICE_COLUMNS)
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)
        _write_deleted_records(deleted_path, [r for r in deleted_rows if clean_text(r.get("invoice_number")) != invoice_number])


def purge_invoice_record(invoice_number: str) -> None:
    deleted_path = selected_deleted_path("invoices")
    rows = _load_deleted_records(deleted_path)
    row = next((r for r in rows if clean_text(r.get("invoice_number")) == invoice_number), None)
    if row is None:
        raise ValueError("Deleted invoice not found.")
    pdf_text = clean_text(row.get("pdf_path"))
    if pdf_text:
        (APP_DIR / pdf_text).unlink(missing_ok=True)
    _write_deleted_records(deleted_path, [r for r in rows if clean_text(r.get("invoice_number")) != invoice_number])


def _load_deleted_customers() -> list[dict[str, Any]]:
    deleted_path = selected_deleted_path("customers")
    if not deleted_path.exists():
        return []
    try:
        data = json.loads(deleted_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return []
    return data if isinstance(data, list) else []


def _write_deleted_customers(rows: list[dict[str, Any]]) -> None:
    ensure_directories()
    deleted_path = selected_deleted_path("customers")
    temp_path = deleted_path.with_suffix(".tmp")
    temp_path.write_text(json.dumps(rows, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(temp_path, deleted_path)


def _parse_deleted_at(value: Any) -> datetime | None:
    text = clean_text(value)
    if not text:
        return None
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return None


def cleanup_expired_deleted_customers() -> None:
    with CrossProcessFileLock(LOCK_PATH):
        rows = _load_deleted_customers()
        cutoff = datetime.now() - timedelta(days=DELETED_RETENTION_DAYS)
        active = [row for row in rows if (_parse_deleted_at(row.get("deleted_at")) or datetime.min) >= cutoff]
        if len(active) != len(rows):
            _write_deleted_customers(active)


def deleted_customer_rows() -> list[dict[str, Any]]:
    cleanup_expired_deleted_customers()
    now = datetime.now()
    rows = _load_deleted_customers()
    result: list[dict[str, Any]] = []
    for row in rows:
        deleted_at = _parse_deleted_at(row.get("deleted_at")) or now
        expires_at = deleted_at + timedelta(days=DELETED_RETENTION_DAYS)
        days_remaining = max(0, (expires_at.date() - now.date()).days)
        result.append({
            **row,
            "deleted_at_display": format_timestamp(row.get("deleted_at")),
            "days_remaining": days_remaining,
        })
    result.sort(key=lambda row: clean_text(row.get("deleted_at")), reverse=True)
    return result


def delete_customer_record(customer_id: str) -> None:
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        customers = snapshot["Customers"].copy().fillna("")
        mask = customers["customer_id"].astype(str) == customer_id
        if not mask.any():
            raise ValueError("Customer not found.")

        deleted_row = {key: clean_text(value) for key, value in customers.loc[mask].iloc[0].to_dict().items()}
        deleted_row["deleted_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")
        deleted_rows = [row for row in _load_deleted_customers() if clean_text(row.get("customer_id")) != customer_id]
        deleted_rows.append(deleted_row)

        snapshot["Customers"] = customers.loc[~mask].reindex(columns=CUSTOMER_COLUMNS).reset_index(drop=True)
        write_snapshot(snapshot)
        _write_deleted_customers(deleted_rows)


def restore_customer_record(customer_id: str) -> None:
    with CrossProcessFileLock(LOCK_PATH):
        deleted_rows = _load_deleted_customers()
        deleted_row = next((row for row in deleted_rows if clean_text(row.get("customer_id")) == customer_id), None)
        if deleted_row is None:
            raise ValueError("Deleted customer not found.")

        snapshot = load_existing_snapshot()
        customers = snapshot["Customers"].copy().fillna("")
        if customer_id in set(customers.get("customer_id", pd.Series(dtype=str)).astype(str)):
            raise ValueError("A customer with this ID already exists.")

        restored = {column: deleted_row.get(column, "") for column in CUSTOMER_COLUMNS}
        customers = pd.concat([customers, pd.DataFrame([restored], columns=CUSTOMER_COLUMNS)], ignore_index=True)
        snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)
        _write_deleted_customers([row for row in deleted_rows if clean_text(row.get("customer_id")) != customer_id])


def purge_customer_record(customer_id: str) -> None:
    with CrossProcessFileLock(LOCK_PATH):
        deleted_rows = _load_deleted_customers()
        remaining = [row for row in deleted_rows if clean_text(row.get("customer_id")) != customer_id]
        if len(remaining) == len(deleted_rows):
            raise ValueError("Deleted customer not found.")
        _write_deleted_customers(remaining)


def send_invoice_email(invoice: dict[str, Any], *, reminder: bool = False) -> None:
    if active_dataset() == "test":
        raise ValueError("Email delivery is disabled while the Test dataset is active.")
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

    subject = (
        f"Payment reminder from {BUSINESS_NAME}"
        if reminder
        else f"Your invoice from {BUSINESS_NAME}"
    )
    opening = (
        f"This is a friendly reminder that your invoice from {BUSINESS_NAME} still has an outstanding balance."
        if reminder
        else f"Thank you for choosing {BUSINESS_NAME}. Your invoice is attached to this email."
    )
    recipient_name = (
        clean_text(invoice.get("customer_name"))
        or clean_text(invoice.get("company"))
        or "there"
    )
    body = (
        f"Hello {recipient_name},\n\n"
        f"{opening}\n\n"
        f"Total due: {money(balance_due(invoice)) or '$0.00'}\n"
        f"Due date: {clean_text(invoice.get('due_date'))}\n\n"
        "Please contact me if you have any questions or need anything changed.\n\n"
        f"{BUSINESS_NAME}\n"
        f"Email: {BUSINESS_EMAIL}\n"
        f"Phone: {BUSINESS_PHONE}\n"
        f"Website: {BUSINESS_WEBSITE}"
    )
    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = SMTP_FROM
    message["To"] = to_address
    message.set_content(body)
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


def build_email_history_entry(invoice: dict[str, Any], *, reminder: bool = False) -> dict[str, Any]:
    recipient_name = (
        clean_text(invoice.get("customer_name"))
        or clean_text(invoice.get("company"))
        or "there"
    )
    subject = (
        f"Payment reminder from {BUSINESS_NAME}"
        if reminder
        else f"Your invoice from {BUSINESS_NAME}"
    )
    opening = (
        f"This is a friendly reminder that your invoice from {BUSINESS_NAME} still has an outstanding balance."
        if reminder
        else f"Thank you for choosing {BUSINESS_NAME}. Your invoice is attached to this email."
    )
    body = (
        f"Hello {recipient_name},\n\n"
        f"{opening}\n\n"
        f"Total due: {money(balance_due(invoice)) or '$0.00'}\n"
        f"Due date: {clean_text(invoice.get('due_date'))}\n\n"
        "Please contact me if you have any questions or need anything changed.\n\n"
        f"{BUSINESS_NAME}\n"
        f"Email: {BUSINESS_EMAIL}\n"
        f"Phone: {BUSINESS_PHONE}\n"
        f"Website: {BUSINESS_WEBSITE}"
    )
    return {
        "timestamp": datetime.now().isoformat(sep=" ", timespec="seconds"),
        "invoice_number": clean_text(invoice.get("invoice_number")),
        "to": clean_text(invoice.get("email")),
        "customer": clean_text(invoice.get("customer_name")),
        "subject": subject,
        "body": body,
        "type": "payment_reminder" if reminder else "invoice",
    }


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


def tailscale_network_status() -> dict[str, Any]:
    api_key = clean_text(os.getenv("TAILSCALE_API_KEY"))
    tailnet = clean_text(os.getenv("TAILSCALE_TAILNET"))
    if not api_key or not tailnet:
        return {
            "configured": False,
            "local_ip": tailscale_ip(),
            "message": "Add TAILSCALE_API_KEY and TAILSCALE_TAILNET to the app's .env file.",
            "devices": [],
        }

    endpoint = f"https://api.tailscale.com/api/v2/tailnet/{quote(tailnet, safe='')}/devices"
    credentials = base64.b64encode(f"{api_key}:".encode("utf-8")).decode("ascii")
    request = URLRequest(
        endpoint,
        headers={
            "Authorization": f"Basic {credentials}",
            "Accept": "application/json",
            "User-Agent": "NobarTech-Invoice-Manager/1.0",
            "Cache-Control": "no-cache",
            "Pragma": "no-cache",
        },
    )
    try:
        with urlopen(request, timeout=12) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except HTTPError as exc:
        if exc.code in {401, 403}:
            raise ValueError("Tailscale rejected the API credentials.") from exc
        raise ValueError(f"Tailscale returned HTTP {exc.code}.") from exc
    except (URLError, TimeoutError, json.JSONDecodeError) as exc:
        raise ValueError("The Tailscale API could not be reached.") from exc

    now = datetime.now().astimezone()
    devices: list[dict[str, Any]] = []
    for device in payload.get("devices", []):
        last_seen_text = clean_text(device.get("lastSeen"))
        recently_seen = False
        if last_seen_text:
            try:
                last_seen = datetime.fromisoformat(last_seen_text.replace("Z", "+00:00"))
                recently_seen = now - last_seen.astimezone() <= timedelta(minutes=5)
            except ValueError:
                pass
        connected_to_control = device.get("connectedToControl")
        # A reported false value is authoritative. Only use last-seen as a
        # compatibility fallback when the API omits the live connection field.
        online = connected_to_control if isinstance(connected_to_control, bool) else recently_seen
        addresses = device.get("addresses") if isinstance(device.get("addresses"), list) else []
        devices.append({
            "id": clean_text(device.get("id")),
            "name": clean_text(device.get("name") or device.get("hostname")) or "Unnamed device",
            "hostname": clean_text(device.get("hostname")),
            "os": clean_text(device.get("os")) or "Unknown",
            "ip": clean_text(addresses[0]) if addresses else "",
            "online": online,
            "authorized": bool(device.get("authorized", True)),
            "last_seen": last_seen_text,
            "client_version": clean_text(device.get("clientVersion")),
            "update_available": bool(device.get("updateAvailable")),
        })
    devices.sort(key=lambda item: (not item["online"], item["name"].lower()))
    return {
        "configured": True,
        "tailnet": tailnet,
        "local_ip": tailscale_ip(),
        "device_count": len(devices),
        "online_count": sum(1 for device in devices if device["online"]),
        "offline_count": sum(1 for device in devices if not device["online"]),
        "devices": devices,
        "checked_at": now.isoformat(timespec="seconds"),
    }


def census_address_matches(address: str) -> list[dict[str, Any]]:
    address = clean_text(address)
    if len(address) < 6:
        raise ValueError("Enter a complete street address.")
    query = urlencode({
        "address": address,
        "benchmark": "Public_AR_Current",
        "format": "json",
    })
    request = URLRequest(
        f"https://geocoding.geo.census.gov/geocoder/locations/onelineaddress?{query}",
        headers={"Accept": "application/json", "User-Agent": "NobarTech-Invoice-Manager/1.0"},
    )
    try:
        with urlopen(request, timeout=12) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except HTTPError as exc:
        raise ValueError(f"The Census address service returned HTTP {exc.code}.") from exc
    except (URLError, TimeoutError, json.JSONDecodeError) as exc:
        raise ValueError("The Census address service could not be reached.") from exc

    raw_matches = payload.get("result", {}).get("addressMatches", [])
    matches: list[dict[str, Any]] = []
    for row in raw_matches[:8]:
        coordinates = row.get("coordinates") if isinstance(row.get("coordinates"), dict) else {}
        components = row.get("addressComponents") if isinstance(row.get("addressComponents"), dict) else {}
        matches.append({
            "address": clean_text(row.get("matchedAddress")),
            "latitude": coordinates.get("y"),
            "longitude": coordinates.get("x"),
            "city": clean_text(components.get("city")),
            "state": clean_text(components.get("state")),
            "zip": clean_text(components.get("zip")),
        })
    return matches


def nearby_business_matches(query_text: str) -> list[dict[str, Any]]:
    global BUSINESS_SEARCH_LAST_REQUEST_AT
    query_text = clean_text(query_text)
    if len(query_text) < 2:
        raise ValueError("Enter at least two characters of a business name.")
    settings = read_settings()
    origin_address = clean_text(settings.get("business_address"))
    contact_email = clean_text(settings.get("business_email")) or "admin@example.invalid"
    if not origin_address:
        raise ValueError("Add your business address under Settings → Company before searching nearby businesses.")

    cache_key = hashlib.sha256(f"{query_text.lower()}|{origin_address.lower()}".encode("utf-8")).hexdigest()
    cache = read_json_list(BUSINESS_SEARCH_CACHE_PATH)
    now_timestamp = time.time()
    for entry in cache:
        if clean_text(entry.get("key")) == cache_key and now_timestamp - float(entry.get("saved_at") or 0) < BUSINESS_SEARCH_CACHE_SECONDS:
            return entry.get("results") if isinstance(entry.get("results"), list) else []

    origin_matches = census_address_matches(origin_address)
    if not origin_matches:
        raise ValueError("Your saved business address could not be located. Verify it under Settings → Company.")
    latitude = float(origin_matches[0]["latitude"])
    longitude = float(origin_matches[0]["longitude"])
    viewbox = f"{longitude - 0.35},{latitude + 0.25},{longitude + 0.35},{latitude - 0.25}"
    params = urlencode({
        "q": query_text,
        "format": "jsonv2",
        "addressdetails": 1,
        "extratags": 1,
        "namedetails": 1,
        "limit": 12,
        "viewbox": viewbox,
        "bounded": 1,
        "countrycodes": "us",
    })

    with BUSINESS_SEARCH_LOCK:
        delay = 1.05 - (time.monotonic() - BUSINESS_SEARCH_LAST_REQUEST_AT)
        if delay > 0:
            time.sleep(delay)
        request = URLRequest(
            f"{BUSINESS_SEARCH_API_URL}?{params}",
            headers={
                "Accept": "application/json",
                "Accept-Language": "en-US,en;q=0.8",
                "User-Agent": f"NobarTech-Invoice-Manager/1.0 (business-search; {contact_email})",
            },
        )
        try:
            with urlopen(request, timeout=15) as response:
                payload = json.loads(response.read().decode("utf-8"))
        except HTTPError as exc:
            raise ValueError(f"The business search service returned HTTP {exc.code}.") from exc
        except (URLError, TimeoutError, json.JSONDecodeError) as exc:
            raise ValueError("The business search service could not be reached.") from exc
        finally:
            BUSINESS_SEARCH_LAST_REQUEST_AT = time.monotonic()

    results: list[dict[str, Any]] = []
    seen: set[tuple[str, str]] = set()
    for row in payload if isinstance(payload, list) else []:
        extra = row.get("extratags") if isinstance(row.get("extratags"), dict) else {}
        names = row.get("namedetails") if isinstance(row.get("namedetails"), dict) else {}
        name = clean_text(names.get("name") or row.get("name") or clean_text(row.get("display_name")).split(",")[0])
        address = clean_text(row.get("display_name"))
        if not name or not address:
            continue
        identity = (name.lower(), address.lower())
        if identity in seen:
            continue
        seen.add(identity)
        phone = clean_text(
            extra.get("contact:phone") or extra.get("phone") or
            extra.get("contact:mobile") or extra.get("mobile")
        )
        website = clean_text(
            extra.get("contact:website") or extra.get("website") or
            extra.get("contact:facebook") or extra.get("facebook")
        )
        if website and not re.match(r"^https?://", website, flags=re.I):
            website = f"https://{website}"
        results.append({
            "business_name": name,
            "address": address,
            "phone": phone,
            "website": website,
            "latitude": clean_text(row.get("lat")),
            "longitude": clean_text(row.get("lon")),
            "category": clean_text(row.get("category") or row.get("class")),
            "type": clean_text(row.get("type")),
        })

    cache = [entry for entry in cache if clean_text(entry.get("key")) != cache_key and now_timestamp - float(entry.get("saved_at") or 0) < BUSINESS_SEARCH_CACHE_SECONDS]
    cache.append({"key": cache_key, "saved_at": now_timestamp, "results": results})
    write_json_list(BUSINESS_SEARCH_CACHE_PATH, cache[-100:])
    return results


def cached_openstreetmap_tile(zoom: int, tile_x: int, tile_y: int) -> Path:
    if not 0 <= zoom <= 19:
        raise ValueError("Invalid map zoom level.")
    maximum = (1 << zoom) - 1
    if not 0 <= tile_x <= maximum or not 0 <= tile_y <= maximum:
        raise ValueError("Invalid map tile coordinates.")
    cache_path = MAP_TILE_CACHE_DIR / str(zoom) / str(tile_x) / f"{tile_y}.png"
    if cache_path.exists():
        return cache_path
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    request = URLRequest(
        f"https://tile.openstreetmap.org/{zoom}/{tile_x}/{tile_y}.png",
        headers={"User-Agent": "NobarTech-Invoice-Manager/1.0 (local business mapping)"},
    )
    try:
        with urlopen(request, timeout=12) as response:
            content = response.read()
    except (HTTPError, URLError, TimeoutError) as exc:
        raise ValueError("The map tile service could not be reached.") from exc
    temporary_path = cache_path.with_suffix(".tmp")
    temporary_path.write_bytes(content)
    temporary_path.replace(cache_path)
    return cache_path



def read_json_list(path: Path) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except (OSError, json.JSONDecodeError):
        return []


def write_json_list(path: Path, rows: list[dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(rows, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(path)


def save_customer_map_verification(
    customer_id: str,
    original_address: str,
    formatted_address: str,
    latitude: Any,
    longitude: Any,
    customer_name: str = "",
    company: str = "",
) -> dict[str, Any]:
    customer_id = clean_text(customer_id)
    original_address = clean_text(original_address)
    formatted_address = clean_text(formatted_address) or original_address
    latitude_text = clean_text(latitude)
    longitude_text = clean_text(longitude)
    if not customer_id:
        raise ValueError("Select or save the customer before verifying their address.")
    if not original_address or not formatted_address or not latitude_text or not longitude_text:
        raise ValueError("A verified address and coordinates are required.")

    snapshot = read_snapshot()
    customers = snapshot["Customers"].copy().fillna("")
    customer_mask = customers["customer_id"].astype(str) == customer_id
    if not customer_mask.any():
        raise ValueError("Customer not found.")
    customer = customers.loc[customer_mask].iloc[0].to_dict()

    verified_at = datetime.now().isoformat(timespec="seconds")
    customers.loc[customer_mask, [
        "formatted_address", "latitude", "longitude", "address_verified_at", "last_used_at"
    ]] = [formatted_address, latitude_text, longitude_text, verified_at, customer.get("last_used_at", "")]
    rows = read_json_list(CUSTOMER_MAP_CACHE_PATH)
    keys = {original_address.lower(), formatted_address.lower()}
    rows = [
        row for row in rows
        if clean_text(row.get("address")).lower() not in keys
        and clean_text(row.get("customer_id")) != customer_id
    ]
    for address_key in dict.fromkeys([original_address, formatted_address]):
        rows.append({
            "customer_id": customer_id,
            "address": address_key,
            "formatted_address": formatted_address,
            "latitude": latitude_text,
            "longitude": longitude_text,
            "verified_at": verified_at,
            "checked_at": verified_at,
        })
    write_json_list(CUSTOMER_MAP_CACHE_PATH, rows[-1000:])
    snapshot["Customers"] = customers.reindex(columns=CUSTOMER_COLUMNS)
    write_snapshot(snapshot)
    return {
        "record_type": "customer",
        "customer_id": customer_id,
        "customer_name": clean_text(customer.get("customer_name")),
        "company": clean_text(customer.get("company")),
        "label": clean_text(customer.get("company")) or clean_text(customer.get("customer_name")) or "Customer",
        "address": original_address,
        "formatted_address": formatted_address,
        "latitude": latitude_text,
        "longitude": longitude_text,
        "verified_at": verified_at,
    }


def customer_map_locations() -> list[dict[str, Any]]:
    customers = customer_rows(read_snapshot())
    cached_rows = read_json_list(CUSTOMER_MAP_CACHE_PATH)
    cache = {
        clean_text(row.get("address")).lower(): row
        for row in cached_rows
        if clean_text(row.get("address"))
    }
    cache_changed = False
    locations: list[dict[str, Any]] = []
    for customer in customers:
        customer_id = clean_text(customer.get("customer_id"))
        address = clean_text(customer.get("address"))
        if not address:
            continue
        demo_location = DEMO_MAP_LOCATIONS.get(customer_id) if active_dataset() == "test" else None
        if demo_location:
            locations.append({
                "record_type": "customer",
                "customer_id": customer_id,
                "customer_name": clean_text(customer.get("customer_name")),
                "company": clean_text(customer.get("company")),
                "label": clean_text(customer.get("company")) or clean_text(customer.get("customer_name")) or "Customer",
                "address": address,
                "formatted_address": demo_location["address"],
                "latitude": demo_location["latitude"],
                "longitude": demo_location["longitude"],
                "verified_at": "demo",
            })
            continue
        record_latitude = clean_text(customer.get("latitude"))
        record_longitude = clean_text(customer.get("longitude"))
        record_verified_at = clean_text(customer.get("address_verified_at"))
        record_formatted_address = clean_text(customer.get("formatted_address"))
        if record_latitude and record_longitude and record_verified_at:
            locations.append({
                "record_type": "customer",
                "customer_id": customer_id,
                "customer_name": clean_text(customer.get("customer_name")),
                "company": clean_text(customer.get("company")),
                "label": clean_text(customer.get("company")) or clean_text(customer.get("customer_name")) or "Customer",
                "address": address,
                "formatted_address": record_formatted_address or address,
                "latitude": record_latitude,
                "longitude": record_longitude,
                "verified_at": record_verified_at,
            })
            continue
        cache_key = address.lower()
        cached = cache.get(cache_key)
        if cached is None:
            try:
                match = next(iter(census_address_matches(address)), None)
            except ValueError:
                match = None
            cached = {
                "address": address,
                "formatted_address": clean_text(match.get("address")) if match else "",
                "latitude": match.get("latitude") if match else "",
                "longitude": match.get("longitude") if match else "",
                "checked_at": datetime.now().isoformat(timespec="seconds"),
            }
            cache[cache_key] = cached
            cache_changed = True
        latitude = clean_text(cached.get("latitude"))
        longitude = clean_text(cached.get("longitude"))
        if not latitude or not longitude or not clean_text(cached.get("verified_at")):
            continue
        locations.append({
            "record_type": "customer",
            "customer_id": customer_id,
            "customer_name": clean_text(customer.get("customer_name")),
            "company": clean_text(customer.get("company")),
            "label": clean_text(customer.get("company")) or clean_text(customer.get("customer_name")) or "Customer",
            "address": address,
            "formatted_address": clean_text(cached.get("formatted_address")) or address,
            "latitude": latitude,
            "longitude": longitude,
            "verified_at": clean_text(cached.get("verified_at")),
        })
    if cache_changed:
        write_json_list(CUSTOMER_MAP_CACHE_PATH, list(cache.values())[-1000:])
    return locations


def log_activity(kind: str, action: str, label: str, details: str = "") -> None:
    timestamp = datetime.now().isoformat(sep=" ", timespec="seconds")
    rows = read_json_list(ACTIVITY_PATH)
    rows.insert(0, {
        "timestamp": timestamp,
        "kind": kind, "action": action, "label": label, "details": details, "dataset": active_dataset(),
    })
    write_json_list(ACTIVITY_PATH, rows[:1000])
    try:
        initialize_database_schema()
        with database_connection() as connection:
            connection.execute(
                "INSERT INTO audit_events(timestamp,username,kind,action,label,details) VALUES(?,?,?,?,?,?)",
                (timestamp, CURRENT_USERNAME.get(), kind, action, label, details),
            )
            connection.execute(
                "UPDATE audit_events SET request_ip=? WHERE event_id=last_insert_rowid()",
                (CURRENT_REQUEST_IP.get(),),
            )
    except sqlite3.Error:
        pass


def read_settings() -> dict[str, Any]:
    defaults = {
        "business_name": BUSINESS_NAME, "business_email": BUSINESS_EMAIL,
        "business_phone": BUSINESS_PHONE, "business_website": BUSINESS_WEBSITE,
        "business_address": clean_text(os.getenv("BUSINESS_ADDRESS")),
        "business_tagline": BUSINESS_TAGLINE, "default_hourly_rate": "150.00",
        "default_payment_terms": "Due on receipt", "smtp_host": SMTP_HOST,
        "smtp_port": str(SMTP_PORT), "smtp_username": SMTP_USERNAME,
        "smtp_from": SMTP_FROM, "smtp_use_tls": SMTP_USE_TLS, "smtp_use_ssl": SMTP_USE_SSL,
    }
    if SETTINGS_PATH.exists():
        try:
            loaded = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
            if isinstance(loaded, dict): defaults.update(loaded)
        except (OSError, json.JSONDecodeError): pass
    return defaults


def save_settings(values: dict[str, Any]) -> dict[str, Any]:
    current = read_settings()
    current.update(values)
    SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS_PATH.write_text(json.dumps(current, indent=2), encoding="utf-8")
    return current


def money_value(value: Any) -> float:
    try: return float(str(value or 0).replace(",", ""))
    except (ValueError, TypeError): return 0.0


def dashboard_metrics(invoices: list[dict[str, Any]], customers: list[dict[str, Any]], prospects: list[dict[str, Any]]) -> dict[str, Any]:
    today = date.today()
    month_total = year_total = outstanding = 0.0
    overdue_count = 0
    for inv in invoices:
        total = money_value(inv.get("total"))
        status = clean_text(inv.get("status")).lower()
        try: inv_date = datetime.fromisoformat(clean_text(inv.get("invoice_date"))).date()
        except ValueError: inv_date = None
        if inv_date and inv_date.year == today.year: year_total += total
        if inv_date and inv_date.year == today.year and inv_date.month == today.month: month_total += total
        if status not in {"paid", "void"}: outstanding += total
        if status == "overdue": overdue_count += 1
    return {
        "month_revenue": month_total, "year_revenue": year_total, "outstanding": outstanding,
        "overdue_count": overdue_count, "customer_count": len(customers),
        "prospect_count": len(prospects), "invoice_count": len(invoices),
    }


def create_full_backup() -> Path:
    ensure_directories()
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    initialize_database_schema()
    with database_connection() as connection:
        connection.execute("PRAGMA wal_checkpoint(FULL)")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = BACKUP_DIR / f"NobarTech_Backup_{stamp}.zip"
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in [DATABASE_PATH, ODS_PATH, PROSPECTS_PATH, TEST_ODS_PATH, TEST_PROSPECTS_PATH, DELETED_CUSTOMERS_PATH, DELETED_PROSPECTS_PATH, DELETED_INVOICES_PATH, TEST_DELETED_CUSTOMERS_PATH, TEST_DELETED_PROSPECTS_PATH, TEST_DELETED_INVOICES_PATH, ACTIVE_DATASET_PATH, SETTINGS_PATH, ACTIVITY_PATH, EMAIL_HISTORY_PATH]:
            if path.exists(): zf.write(path, arcname=f"data/{path.name}")
        if PDF_DIR.exists():
            for pdf in PDF_DIR.rglob("*.pdf"): zf.write(pdf, arcname=f"invoices/{pdf.relative_to(PDF_DIR)}")
        if BUSINESS_CARD_DIR.exists():
            for image in BUSINESS_CARD_DIR.iterdir():
                if image.is_file():
                    zf.write(image, arcname=f"business_cards/{image.name}")
        for directory, archive_name in ((ATTACHMENT_DIR, "attachments"), (EXPENSE_RECEIPT_DIR, "expense_receipts")):
            if directory.exists():
                for item in directory.iterdir():
                    if item.is_file():
                        zf.write(item, arcname=f"{archive_name}/{item.name}")
    log_activity("backup", "created", target.name)
    return target


def verify_backup_archive(path: Path) -> dict[str, Any]:
    try:
        with zipfile.ZipFile(path) as archive:
            corrupt_member = archive.testzip()
            names = set(archive.namelist())
            has_database = f"data/{DATABASE_PATH.name}" in names
            has_legacy_records = f"data/{ODS_PATH.name}" in names
            valid = corrupt_member is None and (has_database or has_legacy_records)
            return {
                "ok": valid,
                "file": path.name,
                "corrupt_member": corrupt_member or "",
                "record_store_present": has_database or has_legacy_records,
                "files": len(names),
            }
    except (OSError, zipfile.BadZipFile) as exc:
        return {"ok": False, "file": path.name, "error": str(exc)}


def customer_timeline(customer_id: str) -> list[dict[str, Any]]:
    events = []
    snapshot = read_snapshot()
    for inv in invoice_rows(snapshot):
        if clean_text(inv.get("customer_id")) == customer_id:
            events.append({"timestamp": clean_text(inv.get("updated_at") or inv.get("created_at") or inv.get("invoice_date")), "action": "Invoice", "details": f"{clean_text(inv.get('invoice_number'))} · {clean_text(inv.get('status'))} · ${money_value(inv.get('total')):,.2f}"})
    for row in read_json_list(ACTIVITY_PATH):
        if customer_id and customer_id in clean_text(row.get("details")):
            events.append({"timestamp": row.get("timestamp", ""), "action": row.get("action", "Activity"), "details": row.get("label", "")})
    return sorted(events, key=lambda x: x.get("timestamp", ""), reverse=True)

def dashboard_context(request: Request, *, selected_invoice_number: str | None = None, notice: str = "", error: str = "", form_values: dict[str, Any] | None = None) -> dict[str, Any]:
    snapshot = read_snapshot()
    invoices = [to_invoice_view(row) for row in invoice_rows(snapshot)]
    customers = customer_rows(snapshot)
    prospects = prospect_rows()
    deleted_customers = deleted_customer_rows()
    deleted_prospects = deleted_prospect_rows()
    deleted_invoices = deleted_invoice_rows()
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
            "payment_method": selected_invoice.get("payment_method", ""),
            "payment_date": selected_invoice.get("payment_date", ""),
            "payment_reference": selected_invoice.get("payment_reference", ""),
            "tax_rate": selected_invoice.get("tax_rate", 0),
            "notes": selected_invoice.get("notes", ""),
            "line_items": selected_line_items,
        }
    port = int(os.getenv("APP_PORT", "8000"))
    settings = read_settings()
    metrics = dashboard_metrics(invoices, customers, prospects)
    dataset_name = active_dataset()
    activity = [row for row in read_json_list(ACTIVITY_PATH) if clean_text(row.get("dataset") or "prod") == dataset_name][:25]
    email_history = [row for row in read_json_list(EMAIL_HISTORY_PATH) if clean_text(row.get("dataset") or "prod") == dataset_name][:50]
    signed_in_username = clean_text(getattr(request.state, "username", "")) or "local-user"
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
        "deleted_customers": deleted_customers,
        "deleted_prospects": deleted_prospects,
        "deleted_invoices": deleted_invoices,
        "deleted_count": len(deleted_customers) + len(deleted_prospects) + len(deleted_invoices),
        "deleted_retention_days": DELETED_RETENTION_DAYS,
        "show_deleted": clean_text(request.query_params.get("show_deleted")).lower() in {"1", "true", "yes"},
        "recent_invoices": invoices,
        "selected_invoice": selected_invoice,
        "selected_line_items": selected_line_items,
        "form_values": effective_form_values,
        "notice": notice,
        "error": error,
        "app_url_local": f"http://{local_ip_address()}:{port}",
        "app_url_tailscale": tailscale_ip(),
        "app_port": port,
        "settings": settings,
        "logo_version": int(LOGO_PATH.stat().st_mtime) if LOGO_PATH.exists() else 0,
        "metrics": metrics,
        "activity": activity,
        "email_history": email_history,
        "account": account_record(signed_in_username),
        "active_dataset": dataset_name,
    }


def migrate_test_growth_history() -> None:
    migration_key = "demo_growth_history_version"
    migration_version = "2026-07-v1"
    today = date.today()

    def historical_date(months_ago: int, day: int, hour: int) -> str:
        month_index = today.year * 12 + today.month - 1 - months_ago
        year, zero_based_month = divmod(month_index, 12)
        value = date(year, zero_based_month + 1, min(day, 28))
        return f"{value.isoformat()} {hour:02d}:00:00"

    customer_months_ago = [8, 7, 6, 5, 4, 3, 1, 0]
    prospect_months_ago = [8, 7, 6, 5, 4, 3, 2, 1, 0, 0]
    now_text = datetime.now().isoformat(sep=" ", timespec="seconds")

    with database_connection() as connection:
        current_version = connection.execute(
            "SELECT value FROM app_meta WHERE key = ?", (migration_key,)
        ).fetchone()
        if current_version and clean_text(current_version["value"]) == migration_version:
            return

        for index, months_ago in enumerate(customer_months_ago, start=1):
            record_id = f"TEST-demo-customer-{index}"
            row = connection.execute(
                "SELECT payload_json FROM customers WHERE record_id = ?", (record_id,)
            ).fetchone()
            if not row:
                continue
            payload = json.loads(row["payload_json"])
            payload["created_at"] = historical_date(months_ago, 7 + index, 9)
            connection.execute(
                "UPDATE customers SET payload_json = ?, updated_at = ? WHERE record_id = ?",
                (json.dumps(payload), now_text, record_id),
            )

        for index, months_ago in enumerate(prospect_months_ago, start=1):
            record_id = f"TEST-demo-prospect-{index}"
            row = connection.execute(
                "SELECT payload_json FROM prospects WHERE record_id = ?", (record_id,)
            ).fetchone()
            if not row:
                continue
            created_at = historical_date(months_ago, 5 + index, 10)
            created_date = date.fromisoformat(created_at[:10])
            payload = json.loads(row["payload_json"])
            payload["created_at"] = created_at
            payload["date_visited"] = min(today, created_date + timedelta(days=3)).isoformat()
            payload["last_contacted"] = min(today, created_date + timedelta(days=14)).isoformat()
            connection.execute(
                "UPDATE prospects SET payload_json = ?, updated_at = ? WHERE record_id = ?",
                (json.dumps(payload), now_text, record_id),
            )

        connection.execute(
            "INSERT INTO app_meta(key, value) VALUES(?, ?) "
            "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            (migration_key, migration_version),
        )


def startup_repair() -> None:
    ensure_directories()
    initialize_database_schema()
    initialize_operations_schema()
    if not database_is_migrated():
        legacy_snapshot = load_existing_snapshot()
        legacy_prospects = load_prospects()
        replace_database_records("invoices", "invoice_number", legacy_snapshot["Invoices"])
        replace_database_records("customers", "customer_id", legacy_snapshot["Customers"])
        replace_database_records("prospects", "prospect_id", legacy_prospects)
    migrate_test_growth_history()
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        validate_snapshot(snapshot)
        repaired = merge_duplicate_customers(snapshot)
        if repaired or not selected_ods_path().exists():
            write_snapshot(snapshot)
    with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
        if not selected_prospects_path().exists():
            write_prospects(empty_frame(PROSPECT_COLUMNS))


def seed_test_dataset(*, reset: bool = False) -> None:
    if active_dataset() != "test":
        raise ValueError("The Test dataset must be active before it can be seeded.")
    existing = frame_from_database("customers", CUSTOMER_COLUMNS)
    if not reset and not existing.empty:
        seed_test_operations()
        return
    today = date.today()
    now = datetime.now().isoformat(sep=" ", timespec="seconds")

    def demo_month_date(months_ago: int, day: int) -> date:
        month_index = today.year * 12 + today.month - 1 - months_ago
        year, zero_based_month = divmod(month_index, 12)
        return date(year, zero_based_month + 1, min(day, 28))

    customer_months_ago = [8, 7, 6, 5, 4, 3, 1, 0]
    prospect_months_ago = [8, 7, 6, 5, 4, 3, 2, 1, 0, 0]
    customers_data = [
        ("demo-customer-1", "Alex Rivera", "Rivera Dental Studio", "alex.rivera@example.com", "(555) 010-1101", "245 Market Street, Detroit, MI 48226"),
        ("demo-customer-2", "Morgan Lee", "Lakeshore Legal Group", "morgan.lee@example.com", "(555) 010-1102", "88 Jefferson Avenue, Detroit, MI 48226"),
        ("demo-customer-3", "Jordan Patel", "BrightPath Wellness", "jordan.patel@example.com", "(555) 010-1103", "301 Woodward Avenue, Detroit, MI 48226"),
        ("demo-customer-4", "Taylor Brooks", "Motor City Auto Care", "taylor.brooks@example.com", "(555) 010-1104", "1777 Michigan Avenue, Detroit, MI 48216"),
        ("demo-customer-5", "Casey Nguyen", "Northstar Architecture", "casey.nguyen@example.com", "(555) 010-1105", "150 West Fort Street, Detroit, MI 48226"),
        ("demo-customer-6", "Jamie Carter", "Harborview Accounting", "jamie.carter@example.com", "(555) 010-1106", "400 Renaissance Center, Detroit, MI 48243"),
        ("demo-customer-7", "Riley Thompson", "Eastern Market Foods", "riley.thompson@example.com", "(555) 010-1107", "2934 Russell Street, Detroit, MI 48207"),
        ("demo-customer-8", "Avery Wilson", "Wilson Property Group", "avery.wilson@example.com", "(555) 010-1108", "500 Griswold Street, Detroit, MI 48226"),
    ]
    invoice_specs = [
        ("DEMO-0001", 0, 450.00, "paid", 0, "Network assessment and Wi-Fi optimization"),
        ("DEMO-0002", 18, 675.00, "unpaid", 15, "Microsoft 365 migration planning"),
        ("DEMO-0003", 35, 525.00, "partial", 14, "Workstation setup and security hardening"),
        ("DEMO-0004", 62, 300.00, "paid", 0, "Staff cybersecurity awareness training"),
        ("DEMO-0005", 91, 1200.00, "paid", 0, "Office network installation"),
        ("DEMO-0006", 122, 850.00, "paid", 0, "Website performance and accessibility update"),
        ("DEMO-0007", 153, 425.00, "overdue", 30, "Backup recovery assessment"),
        ("DEMO-0008", 185, 975.00, "paid", 0, "Cloud file migration and permissions"),
        ("DEMO-0009", 218, 325.00, "paid", 0, "Managed IT support plan"),
        ("DEMO-0010", 249, 1500.00, "estimate", 14, "Multi-site network upgrade estimate"),
        ("DEMO-0011", 280, 275.00, "paid", 0, "Printer and scanner integration"),
        ("DEMO-0012", 310, 600.00, "draft", 14, "Security camera network consultation"),
    ]
    invoice_counts = {customer[0]: 0 for customer in customers_data}
    invoices: list[dict[str, Any]] = []
    for index, (number, days_ago, total, status, due_days, description) in enumerate(invoice_specs):
        customer = customers_data[index % len(customers_data)]
        invoice_counts[customer[0]] += 1
        invoice_date = today - timedelta(days=days_ago)
        due_date = invoice_date + timedelta(days=due_days)
        quantity = 1
        rate = total
        relative_pdf = f"invoices/demo/{number}.pdf"
        invoices.append({
            "invoice_number": number, "invoice_date": invoice_date.isoformat(), "due_date": due_date.isoformat(),
            "customer_id": customer[0], "customer_name": customer[1], "company": customer[2],
            "email": customer[3], "phone": customer[4], "address": customer[5], "status": status,
            "payment_terms": "Due on receipt" if due_days == 0 else f"Net {due_days}",
            "payment_method": "Credit card" if status == "paid" else "", "payment_date": invoice_date.isoformat() if status == "paid" else "",
            "payment_reference": f"DEMO-{1000 + index}" if status == "paid" else "",
            "line_items_json": json.dumps([{"description": description, "quantity": quantity, "rate": rate, "amount": total}]),
            "subtotal": total, "tax_rate": 0, "tax": 0, "total": total,
            "notes": "Fictional demonstration record.", "pdf_path": relative_pdf,
            "created_at": now, "updated_at": now,
        })
    customers = []
    for index, item in enumerate(customers_data):
        created_date = demo_month_date(customer_months_ago[index], 8 + index)
        customers.append({
            "customer_id": item[0], "customer_name": item[1], "company": item[2], "email": item[3],
            "phone": item[4], "address": item[5],
            "created_at": f"{created_date.isoformat()} 09:00:00",
            "last_used_at": now, "invoice_count": invoice_counts[item[0]],
        })
    prospects = [
        ("demo-prospect-1", "Juniper Coffee Roasters", "Sam", "Martinez", "interested", "Follow up about guest Wi-Fi redesign."),
        ("demo-prospect-2", "Great Lakes Pediatrics", "Drew", "Foster", "follow_up", "Requested a security assessment proposal."),
        ("demo-prospect-3", "Campus Print Lab", "Quinn", "Harris", "visited", "Needs workstation refresh this fall."),
        ("demo-prospect-4", "Greenline Landscaping", "Skyler", "Moore", "new", "Business card collected at networking event."),
        ("demo-prospect-5", "Beacon Home Inspections", "Parker", "Young", "interested", "Interested in mobile document automation."),
        ("demo-prospect-6", "Midtown Fitness Club", "Reese", "King", "follow_up", "Call after current ISP contract expires."),
        ("demo-prospect-7", "Copper & Pine Design", "Emerson", "Scott", "visited", "Discussed cloud backup options."),
        ("demo-prospect-8", "Metro Community Pharmacy", "Rowan", "Adams", "new", "Introductory visit completed."),
        ("demo-prospect-9", "Summit Event Rentals", "Finley", "Baker", "not_interested", "No current project; revisit next year."),
        ("demo-prospect-10", "Oak & Main Realty", "Dakota", "Nelson", "interested", "Wants shared-drive cleanup and permissions."),
    ]
    prospect_rows_data = []
    for index, item in enumerate(prospects):
        created_date = demo_month_date(prospect_months_ago[index], 6 + (index % 12))
        visited_date = min(today, created_date + timedelta(days=3))
        contacted_date = min(today, created_date + timedelta(days=12 + (index % 6)))
        prospect_rows_data.append({
            "prospect_id": item[0], "business_name": item[1], "contact_first_name": item[2],
            "contact_last_name": item[3], "phone": f"(555) 010-12{index:02d}",
            "email": f"{item[2].lower()}.{item[3].lower()}@example.com", "address": "",
            "formatted_address": "", "latitude": "", "longitude": "", "address_verified_at": "",
            "website": f"https://example.com/{item[0]}", "industry": "Professional Services",
            "date_visited": visited_date.isoformat(),
            "last_contacted": contacted_date.isoformat(),
            "status": item[4], "notes": item[5], "business_card_image": "",
            "created_at": f"{created_date.isoformat()} 10:00:00", "updated_at": now,
        })
    write_snapshot({
        "Invoices": pd.DataFrame(invoices, columns=INVOICE_COLUMNS),
        "Customers": pd.DataFrame(customers, columns=CUSTOMER_COLUMNS),
    })
    write_prospects(pd.DataFrame(prospect_rows_data, columns=PROSPECT_COLUMNS))
    for kind in ("customers", "prospects", "invoices"):
        _write_deleted_records(selected_deleted_path(kind), [])
    for invoice in invoices:
        path = APP_DIR / clean_text(invoice["pdf_path"])
        create_invoice_pdf(invoice, json.loads(invoice["line_items_json"]), path)
    seed_test_operations(reset=True)
    demo_activity = [row for row in read_json_list(ACTIVITY_PATH) if clean_text(row.get("dataset") or "prod") != "test"]
    demo_activity[:0] = [
        {"timestamp": now, "kind": "demo", "action": "dataset created", "label": "Fictional demonstration records", "details": "", "dataset": "test"},
        {"timestamp": now, "kind": "invoice", "action": "payment received", "label": "DEMO-0001", "details": "demo-customer-1", "dataset": "test"},
        {"timestamp": now, "kind": "prospect", "action": "follow-up scheduled", "label": "Great Lakes Pediatrics", "details": "", "dataset": "test"},
    ]
    write_json_list(ACTIVITY_PATH, demo_activity[:1000])


def ensure_recent_verified_backup() -> None:
    latest = max(BACKUP_DIR.glob("*.zip"), key=lambda path: path.stat().st_mtime, default=None)
    if latest is not None and time.time() - latest.stat().st_mtime <= 24 * 3600:
        return
    backup = create_full_backup()
    verification = verify_backup_archive(backup)
    if not verification.get("ok"):
        raise RuntimeError(f"Automatic backup verification failed: {verification}")


def automatic_backup_worker() -> None:
    while True:
        time.sleep(3600)
        try:
            ensure_recent_verified_backup()
        except Exception as exc:
            log_activity("backup", "automatic backup failed", "Scheduled backup", details=str(exc))


@app.on_event("startup")
def startup_check() -> None:
    startup_repair()
    generated_recurring = generate_due_recurring_invoices()
    for invoice_number in generated_recurring:
        log_activity("invoice", "recurring draft generated", invoice_number)
    ensure_recent_verified_backup()
    threading.Thread(target=automatic_backup_worker, name="verified-backup-scheduler", daemon=True).start()


@app.get("/logo.png")
def logo() -> FileResponse:
    image_path = LOGO_PATH if LOGO_PATH.exists() else APP_DIR / "assets" / "default-logo.png"
    return FileResponse(path=str(image_path), media_type="image/png", filename="logo.png")


@app.get("/manifest.webmanifest")
def web_manifest() -> JSONResponse:
    return JSONResponse({
        "name": f"{BUSINESS_NAME} Invoice Manager",
        "short_name": "Invoice Manager",
        "start_url": f"{ROOT_PATH}/",
        "scope": f"{ROOT_PATH}/",
        "display": "standalone",
        "background_color": "#0b0b0c",
        "theme_color": "#151517",
        "icons": [{"src": f"{ROOT_PATH}/logo.png", "sizes": "any", "type": "image/png"}],
    }, media_type="application/manifest+json")


@app.get("/service-worker.js")
def service_worker() -> HTMLResponse:
    script = f"""
const CACHE='nobartech-invoice-v2';
const CORE=['{ROOT_PATH}/manifest.webmanifest','{ROOT_PATH}/logo.png'];
self.addEventListener('install',event=>event.waitUntil(caches.open(CACHE).then(cache=>cache.addAll(CORE)).then(()=>self.skipWaiting())));
self.addEventListener('activate',event=>event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(key=>key!==CACHE).map(key=>caches.delete(key)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',event=>{{
  if(event.request.method!=='GET')return;
  const url=new URL(event.request.url);
  const isPublicAsset=url.pathname.endsWith('/manifest.webmanifest')||url.pathname.endsWith('/logo.png');
  if(isPublicAsset){{
    event.respondWith(caches.match(event.request).then(hit=>hit||fetch(event.request)));
    return;
  }}
  event.respondWith(fetch(event.request));
}});
"""
    return HTMLResponse(script, media_type="application/javascript", headers={"Service-Worker-Allowed": f"{ROOT_PATH}/"})


def health_snapshot() -> dict[str, Any]:
    ensure_directories()
    disk = shutil.disk_usage(DATA_DIR)
    latest_backup = max(BACKUP_DIR.glob("*.zip"), key=lambda path: path.stat().st_mtime, default=None)
    database_ok = False
    database_error = ""
    try:
        with database_connection() as connection:
            result = connection.execute("PRAGMA quick_check").fetchone()[0]
            database_ok = result == "ok"
            if not database_ok:
                database_error = str(result)
    except sqlite3.Error as exc:
        database_error = str(exc)
    return {
        "ok": database_ok and disk.free > 250 * 1024 * 1024,
        "database_ok": database_ok,
        "database_error": database_error,
        "free_space_bytes": disk.free,
        "free_space_gb": round(disk.free / (1024 ** 3), 2),
        "storage_warning": disk.free < 1024 ** 3,
        "latest_backup": latest_backup.name if latest_backup else "",
        "latest_backup_at": datetime.fromtimestamp(latest_backup.stat().st_mtime).isoformat(sep=" ", timespec="seconds") if latest_backup else "",
        "smtp_configured": bool(SMTP_HOST and SMTP_USERNAME and SMTP_PASSWORD),
        "timestamp": datetime.now().isoformat(sep=" ", timespec="seconds"),
    }


@app.get("/health")
def health() -> JSONResponse:
    snapshot = health_snapshot()
    return JSONResponse(snapshot, status_code=200 if snapshot["ok"] else 503)


@app.get("/api/health")
def health_api() -> JSONResponse:
    return JSONResponse(health_snapshot())


@app.get("/api/audit")
def audit_api(limit: int = 100) -> JSONResponse:
    safe_limit = max(1, min(limit, 500))
    initialize_database_schema()
    with database_connection() as connection:
        rows = connection.execute(
            "SELECT timestamp,username,kind,action,label,details,request_ip "
            "FROM audit_events ORDER BY event_id DESC LIMIT ?",
            (safe_limit,),
        ).fetchall()
    return JSONResponse({"ok": True, "events": [dict(row) for row in rows]})


@app.get("/", response_class=HTMLResponse)
def home(request: Request, notice: str = "", error: str = "") -> HTMLResponse:
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context=dashboard_context(request, notice=notice, error=error),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate", "Pragma": "no-cache"},
    )



@app.get("/api/invoices/{invoice_number}")
def invoice_api_detail(invoice_number: str) -> dict[str, Any]:
    """Return one existing invoice for read-only display in Record Management."""
    invoice = find_invoice(invoice_number)
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    return invoice


@app.get("/api/customers/{customer_id}")
def customer_api_detail(customer_id: str) -> dict[str, Any]:
    customer = next((row for row in customer_rows() if clean_text(row.get("customer_id")) == customer_id), None)
    if not customer:
        raise HTTPException(status_code=404, detail="Customer not found")
    return customer


@app.get("/api/prospects/{prospect_id}")
def prospect_api_detail(prospect_id: str) -> dict[str, Any]:
    prospect = next((row for row in prospect_rows() if clean_text(row.get("prospect_id")) == prospect_id), None)
    if not prospect:
        raise HTTPException(status_code=404, detail="Prospect not found")
    return prospect


@app.get("/records/customers/{customer_id}", response_class=HTMLResponse)
def customer_record_page(request: Request, customer_id: str) -> HTMLResponse:
    snapshot = read_snapshot()
    customer = next((row for row in customer_rows(snapshot) if clean_text(row.get("customer_id")) == customer_id), None)
    if not customer:
        raise HTTPException(status_code=404, detail="Customer not found")
    related = [to_invoice_view(row) for row in invoice_rows(snapshot) if clean_text(row.get("customer_id")) == customer_id]
    return templates.TemplateResponse(
        request=request,
        name="record.html",
        context={
            "request": request, "root_path": ROOT_PATH, "record_type": "Customer",
            "title": clean_text(customer.get("customer_name")) or clean_text(customer.get("company")),
            "record": customer, "related_invoices": related, "timeline": customer_timeline(customer_id),
        },
    )


@app.get("/records/prospects/{prospect_id}", response_class=HTMLResponse)
def prospect_record_page(request: Request, prospect_id: str) -> HTMLResponse:
    prospect = next((row for row in prospect_rows() if clean_text(row.get("prospect_id")) == prospect_id), None)
    if not prospect:
        raise HTTPException(status_code=404, detail="Prospect not found")
    return templates.TemplateResponse(
        request=request,
        name="record.html",
        context={
            "request": request, "root_path": ROOT_PATH, "record_type": "Prospect",
            "title": clean_text(prospect.get("business_name")), "record": prospect,
            "related_invoices": [], "timeline": [],
        },
    )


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
    log_activity("invoice", "created", invoice["invoice_number"], clean_text(invoice.get("customer_id")))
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
    log_activity("invoice", "updated", invoice["invoice_number"], clean_text(invoice.get("customer_id")))
    return RedirectResponse(
        url=f"{ROOT_PATH}/?notice={quote_plus('Invoice updated')}&invoice_saved=1",
        status_code=303,
    )


@app.post("/invoices/{invoice_number}/delete")
async def delete_invoice_route(invoice_number: str) -> RedirectResponse:
    try:
        delete_invoice_record(invoice_number)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    log_activity("invoice", "deleted", invoice_number)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Invoice deleted')}", status_code=303)


@app.post("/customers")
async def create_customer_route(request: Request):
    form = await request.form()
    wants_json = "application/json" in clean_text(request.headers.get("accept")).lower()
    try:
        customer = create_customer_record(form)
    except Exception as exc:
        if wants_json:
            return JSONResponse(
                status_code=400,
                content={"ok": False, "error": str(exc)},
            )
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)

    if wants_json:
        return JSONResponse(
            content=jsonable_encoder({
                "ok": True,
                "message": "Customer created",
                "customer": customer,
            })
        )
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Customer created')}", status_code=303)


@app.post("/customers/{customer_id}/update")
async def update_customer_route(customer_id: str, request: Request):
    form = await request.form()
    wants_json = "application/json" in clean_text(request.headers.get("accept")).lower()
    try:
        update_customer_record(customer_id, form)
        snapshot = read_snapshot()
        customer = next(
            (row for row in customer_rows(snapshot) if clean_text(row.get("customer_id")) == customer_id),
            None,
        )
        if customer is None:
            raise ValueError("Customer not found after update.")
    except Exception as exc:
        if wants_json:
            return JSONResponse(
                status_code=400,
                content={"ok": False, "error": str(exc)},
            )
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)

    if wants_json:
        return JSONResponse(
            content=jsonable_encoder({
                "ok": True,
                "message": "Customer updated",
                "customer": customer,
            })
        )
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Customer updated')}", status_code=303)


@app.post("/customers/{customer_id}/delete")
async def delete_customer_route(customer_id: str) -> RedirectResponse:
    try:
        delete_customer_record(customer_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Customer deleted')}", status_code=303)


@app.post("/deleted/customers/{customer_id}/restore")
async def restore_customer_route(customer_id: str) -> RedirectResponse:
    try:
        restore_customer_record(customer_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Customer restored')}", status_code=303)


@app.post("/deleted/customers/{customer_id}/purge")
async def purge_customer_route(customer_id: str) -> RedirectResponse:
    try:
        purge_customer_record(customer_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Customer permanently deleted')}", status_code=303)



@app.post("/deleted/prospects/{prospect_id}/restore")
async def restore_prospect_route(prospect_id: str) -> RedirectResponse:
    try:
        restore_prospect_record(prospect_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Prospect restored')}", status_code=303)


@app.post("/deleted/prospects/{prospect_id}/purge")
async def purge_prospect_route(prospect_id: str) -> RedirectResponse:
    try:
        purge_prospect_record(prospect_id)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Prospect permanently deleted')}", status_code=303)


@app.post("/deleted/invoices/{invoice_number}/restore")
async def restore_invoice_route(invoice_number: str) -> RedirectResponse:
    try:
        restore_invoice_record(invoice_number)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Invoice restored')}", status_code=303)


@app.post("/deleted/invoices/{invoice_number}/purge")
async def purge_invoice_route(invoice_number: str) -> RedirectResponse:
    try:
        purge_invoice_record(invoice_number)
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Invoice permanently deleted')}", status_code=303)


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
        if normalized_status == "paid" and not clean_text(invoices.loc[mask].iloc[0].get("payment_date")):
            invoices.loc[mask, "payment_date"] = date.today().isoformat()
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
    log_activity("invoice", "status updated", invoice_number, normalized_status)
    return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice_number}?notice={quote_plus('Status updated')}", status_code=303)


@app.post("/invoices/{invoice_number}/email")
async def email_invoice(invoice_number: str) -> RedirectResponse:
    invoice = find_invoice(invoice_number)
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    try:
        send_invoice_email(invoice)
        with CrossProcessFileLock(LOCK_PATH):
            snapshot = load_existing_snapshot()
            invoices = snapshot["Invoices"].copy()
            mask = invoices["invoice_number"].astype(str) == invoice_number
            if mask.any() and clean_text(invoices.loc[mask].iloc[0].get("status")) in {"draft", "unpaid"}:
                invoices.loc[mask, "status"] = "sent"
                invoices.loc[mask, "updated_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")
                snapshot["Invoices"] = invoices
                write_snapshot(snapshot)
        history = read_json_list(EMAIL_HISTORY_PATH)
        history.insert(0, build_email_history_entry(invoice, reminder=False))
        write_json_list(EMAIL_HISTORY_PATH, history[:1000])
        log_activity("invoice", "emailed", invoice_number, clean_text(invoice.get("customer_id")))
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice_number}?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice_number}?notice={quote_plus('Email sent')}", status_code=303)


@app.post("/invoices/{invoice_number}/remind")
async def remind_invoice(invoice_number: str) -> RedirectResponse:
    invoice = find_invoice(invoice_number)
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    if normalize_status(clean_text(invoice.get("status"))) in {"paid", "void", "estimate"}:
        return RedirectResponse(
            url=f"{ROOT_PATH}/invoices/{invoice_number}?error={quote_plus('Reminders are only available for active unpaid invoices.')}",
            status_code=303,
        )
    try:
        send_invoice_email(invoice, reminder=True)
        history = read_json_list(EMAIL_HISTORY_PATH)
        history.insert(0, build_email_history_entry(invoice, reminder=True))
        write_json_list(EMAIL_HISTORY_PATH, history[:1000])
        log_activity("invoice", "payment reminder emailed", invoice_number, clean_text(invoice.get("customer_id")))
    except Exception as exc:
        return RedirectResponse(
            url=f"{ROOT_PATH}/invoices/{invoice_number}?error={quote_plus(str(exc))}",
            status_code=303,
        )
    return RedirectResponse(
        url=f"{ROOT_PATH}/invoices/{invoice_number}?notice={quote_plus('Payment reminder sent')}",
        status_code=303,
    )


@app.post("/invoices/{invoice_number}/convert-estimate")
def convert_estimate_route(invoice_number: str) -> RedirectResponse:
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        invoices = snapshot["Invoices"].copy().fillna("")
        mask = invoices["invoice_number"].astype(str) == invoice_number
        if not mask.any():
            raise HTTPException(status_code=404, detail="Estimate not found")
        if normalize_status(clean_text(invoices.loc[mask].iloc[0].get("status"))) != "estimate":
            return RedirectResponse(
                url=f"{ROOT_PATH}/invoices/{invoice_number}?error={quote_plus('Only estimates can be converted.')}",
                status_code=303,
            )
        invoices.loc[mask, "status"] = "draft"
        invoices.loc[mask, "updated_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")
        snapshot["Invoices"] = invoices
        write_snapshot(snapshot)
    log_activity("invoice", "estimate converted to draft invoice", invoice_number)
    return RedirectResponse(
        url=f"{ROOT_PATH}/invoices/{invoice_number}?notice={quote_plus('Estimate converted to a draft invoice')}",
        status_code=303,
    )


@app.post("/invoices/{invoice_number}/duplicate")
def duplicate_invoice_route(invoice_number: str) -> RedirectResponse:
    with CrossProcessFileLock(LOCK_PATH):
        snapshot = load_existing_snapshot()
        invoices = snapshot["Invoices"].copy().fillna("")
        source = invoices.loc[invoices["invoice_number"].astype(str) == invoice_number]
        if source.empty:
            raise HTTPException(status_code=404, detail="Invoice not found")
        duplicate = source.iloc[0].to_dict()
        new_number = next_invoice_number(snapshot)
        today_text = date.today().isoformat()
        duplicate.update({
            "invoice_number": new_number,
            "invoice_date": today_text,
            "due_date": today_text,
            "status": "draft",
            "pdf_path": "",
            "created_at": datetime.now().isoformat(sep=" ", timespec="seconds"),
            "updated_at": datetime.now().isoformat(sep=" ", timespec="seconds"),
        })
        snapshot["Invoices"] = pd.concat(
            [invoices, pd.DataFrame([duplicate], columns=INVOICE_COLUMNS)], ignore_index=True
        )
        rebuild_customer_counts(snapshot)
        write_snapshot(snapshot)
    log_activity("invoice", "duplicated", new_number, f"Source invoice: {invoice_number}")
    return RedirectResponse(
        url=f"{ROOT_PATH}/invoices/{new_number}?notice={quote_plus('Draft invoice created from duplicate')}",
        status_code=303,
    )


@app.get("/invoices/{invoice_number}/pdf")
def download_pdf(invoice_number: str) -> FileResponse:
    invoice = find_invoice(invoice_number)
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    pdf_path = APP_DIR / clean_text(invoice.get("pdf_path"))
    if not pdf_path.exists():
        raise HTTPException(status_code=404, detail="PDF not found")
    return FileResponse(path=str(pdf_path), media_type="application/pdf", filename=pdf_path.name)

def parse_business_card_text(raw_text: str, detected_lines: list[dict[str, Any]] | None = None) -> dict[str, str]:
    lines = [
        re.sub(r"\s+", " ", line).strip(" |•·")
        for line in raw_text.splitlines()
        if re.sub(r"\s+", " ", line).strip(" |•·")
    ]
    joined = "\n".join(lines)

    email_match = re.search(r"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}", joined)
    website_match = re.search(
        r"(?:https?://|www\.)[^\s|]+|(?:[A-Za-z0-9-]+\.)+(?:com|net|org|io|co|us|biz|tech)(?:/[^\s|]*)?",
        joined,
        re.IGNORECASE,
    )
    phone_match = re.search(
        r"(?<!\d)(?:\+?1[\s.-]?)?(?:\(\d{3}\)|\d{3})[\s.-]?\d{3}[\s.-]?\d{4}(?!\d)",
        joined,
    )
    address_line = next(
        (
            line
            for line in lines
            if re.search(r"\b\d{1,6}\s+\S+", line)
            and re.search(
                r"\b(?:st(?:reet)?|ave(?:nue)?|rd|road|blvd|boulevard|dr(?:ive)?|ln|lane|ct|court|way|pkwy|parkway|hwy|highway|pl|place)\b",
                line,
                re.IGNORECASE,
            )
        ),
        "",
    )

    business_pattern = re.compile(
        r"\b(?:llc|inc\.?|corp\.?|company|co\.?|group|services|solutions|technology|technologies|tech|consulting|studio|agency|associates|partners)\b",
        re.IGNORECASE,
    )
    title_pattern = re.compile(
        r"\b(?:owner|president|ceo|chief|founder|manager|director|sales|consultant|technician|"
        r"specialist|agent|broker|representative|coordinator|administrator|engineer|developer|"
        r"vice\s+president|account\s+executive|operations|marketing)\b",
        re.IGNORECASE,
    )
    generic_email_names = {
        "info", "contact", "sales", "admin", "support", "hello", "office", "service",
        "billing", "team", "help", "mail", "inquiries", "customerservice",
    }

    def name_from_email() -> tuple[str, str]:
        if not email_match:
            return "", ""
        local = email_match.group(0).split("@", 1)[0].lower()
        parts = [part for part in re.split(r"[._-]+", local) if part]
        if len(parts) == 2 and all(part.isalpha() and len(part) > 1 for part in parts):
            if not any(part in generic_email_names for part in parts):
                return parts[0].title(), parts[1].title()
        return "", ""

    metadata = detected_lines or [
        {"text": line, "confidence": 50.0, "height": 1, "top": index}
        for index, line in enumerate(lines)
    ]
    max_height = max((float(row.get("height") or 1) for row in metadata), default=1)
    structured_values = [
        email_match.group(0) if email_match else "",
        website_match.group(0) if website_match else "",
        phone_match.group(0) if phone_match else "",
        address_line,
    ]
    business_candidates: list[tuple[float, str]] = []
    for row in metadata:
        line = re.sub(r"\s+", " ", clean_text(row.get("text"))).strip(" |•·")
        visible = [char for char in line if not char.isspace()]
        if (
            len(line) < 2
            or (visible and sum(char.isalnum() for char in visible) / len(visible) < 0.55)
            or any(value and value.lower() in line.lower() for value in structured_values)
        ):
            continue
        confidence = float(row.get("confidence") or 0)
        score = confidence / 100 + (float(row.get("height") or 1) / max_height) * 2
        if business_pattern.search(line):
            score += 4
        if title_pattern.search(line) or "@" in line or re.search(r"\d{3}", line):
            score -= 4
        business_candidates.append((score, line))
    business_name = max(business_candidates, default=(0, ""))[1]

    excluded_values = {
        clean_text(value).lower()
        for value in [
            business_name,
            email_match.group(0) if email_match else "",
            website_match.group(0) if website_match else "",
            phone_match.group(0) if phone_match else "",
            address_line,
        ]
        if clean_text(value)
    }
    contact_candidates: list[tuple[float, str]] = []
    for row in metadata:
        line = re.sub(r"\s+", " ", clean_text(row.get("text"))).strip(" |•·")
        normalized = line.lower()
        confidence = float(row.get("confidence") or 0)
        if (
            normalized in excluded_values
            or "@" in line
            or re.search(r"\d{3}", line)
            or business_pattern.search(line)
            or title_pattern.search(line)
            or confidence < 50
        ):
            continue
        words = re.findall(r"[A-Za-z][A-Za-z'.-]*", line)
        if 2 <= len(words) <= 3 and " ".join(words) == line.strip():
            score = confidence / 100 + (float(row.get("height") or 1) / max_height) * 2
            if all(word[:1].isupper() for word in words):
                score += 1
            contact_candidates.append((score, " ".join(words)))

    first_name, last_name = name_from_email()
    if not first_name and contact_candidates:
        best_score, contact_line = max(contact_candidates)
        if best_score >= 1.8:
            contact_parts = contact_line.split()
            first_name = contact_parts[0]
            last_name = " ".join(contact_parts[1:])
    website = website_match.group(0).rstrip(".,") if website_match else ""
    if website and not website.lower().startswith(("http://", "https://", "www.")):
        website = f"www.{website}"

    return {
        "business_name": business_name,
        "contact_first_name": first_name,
        "contact_last_name": last_name,
        "phone": phone_match.group(0) if phone_match else "",
        "email": email_match.group(0) if email_match else "",
        "address": address_line,
        "website": website,
        "raw_text": "\n".join(lines),
    }


def ocr_business_card(image_bytes: bytes) -> dict[str, str]:
    if not image_bytes:
        raise ValueError("The business card image is empty.")
    if len(image_bytes) > 15 * 1024 * 1024:
        raise ValueError("The image is too large. Choose an image smaller than 15 MB.")
    try:
        with PILImage.open(io.BytesIO(image_bytes)) as source:
            image = ImageOps.exif_transpose(source).convert("RGB")
            image.thumbnail((2600, 2600), PILImage.Resampling.LANCZOS)
            grayscale = ImageOps.grayscale(image)
            processed = ImageOps.autocontrast(grayscale, cutoff=1)
            data = pytesseract.image_to_data(
                processed,
                lang="eng",
                config="--oem 3 --psm 11",
                output_type=pytesseract.Output.DICT,
            )
            grouped: dict[tuple[int, int, int], dict[str, Any]] = {}
            for index, word in enumerate(data["text"]):
                word = clean_text(word)
                try:
                    confidence = float(data["conf"][index])
                except (TypeError, ValueError):
                    confidence = -1
                if not word or confidence < 30:
                    continue
                key = (data["block_num"][index], data["par_num"][index], data["line_num"][index])
                row = grouped.setdefault(
                    key,
                    {"words": [], "confidences": [], "height": 0, "top": data["top"][index]},
                )
                row["words"].append(word)
                row["confidences"].append(confidence)
                row["height"] = max(row["height"], data["height"][index])
                row["top"] = min(row["top"], data["top"][index])
            detected_lines = [
                {
                    "text": " ".join(row["words"]),
                    "confidence": sum(row["confidences"]) / len(row["confidences"]),
                    "height": row["height"],
                    "top": row["top"],
                }
                for row in grouped.values()
            ]
            detected_lines.sort(key=lambda row: row["top"])
            text = "\n".join(row["text"] for row in detected_lines)
    except UnidentifiedImageError as exc:
        raise ValueError("The selected file is not a supported image.") from exc
    except pytesseract.TesseractNotFoundError as exc:
        raise RuntimeError("The OCR engine is not installed in the container.") from exc
    result = parse_business_card_text(text, detected_lines)
    if not result["raw_text"]:
        raise ValueError("No readable text was found. Retake the photo in brighter light and fill the frame with the card.")
    return result


def main() -> None:
    import uvicorn

    port = int(os.getenv("APP_PORT", "8000"))
    host = os.getenv("APP_HOST", "127.0.0.1")
    print(f"Invoice Manager starting on {host}:{port}")
    print(f"Local URL: http://localhost:{port}{ROOT_PATH}")
    uvicorn.run("app:app", host=host, port=port, reload=False)


if __name__ == "__main__":
    main()

@app.get("/api/search")
def global_search(q: str = "") -> dict[str, Any]:
    term = clean_text(q).lower()
    if not term: return {"customers": [], "prospects": [], "invoices": []}
    snapshot = read_snapshot()
    def matches(row, fields): return any(term in clean_text(row.get(f)).lower() for f in fields)
    return {
        "customers": [r for r in customer_rows(snapshot) if matches(r, ["customer_name", "company", "email", "phone"])][:30],
        "prospects": [r for r in prospect_rows() if matches(r, ["business_name", "contact_first_name", "contact_last_name", "email", "phone", "industry"])][:30],
        "invoices": [to_invoice_view(r) for r in invoice_rows(snapshot) if matches(r, ["invoice_number", "customer_name", "company", "email", "status"])][:30],
    }


@app.get("/api/business-search")
async def business_search_route(q: str = "") -> JSONResponse:
    try:
        results = await asyncio.to_thread(nearby_business_matches, q)
        return JSONResponse({
            "ok": True,
            "results": results,
            "attribution": "Business information © OpenStreetMap contributors",
        })
    except ValueError as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


@app.post("/api/business-search/add-prospect")
async def add_business_search_prospect_route(request: Request) -> JSONResponse:
    try:
        payload = await request.json()
        business_name = clean_text(payload.get("business_name"))
        address = clean_text(payload.get("address"))
        if not business_name:
            raise ValueError("Business name is required.")
        for existing in prospect_rows():
            if (
                clean_text(existing.get("business_name")).lower() == business_name.lower()
                and clean_text(existing.get("address")).lower() == address.lower()
            ):
                raise ValueError("This business is already saved as a prospect.")
        latitude = clean_text(payload.get("latitude"))
        longitude = clean_text(payload.get("longitude"))
        formatted_address = address
        if address and (not latitude or not longitude):
            try:
                verified_match = next(iter(await asyncio.to_thread(census_address_matches, address)), None)
            except ValueError:
                verified_match = None
            if verified_match:
                formatted_address = clean_text(verified_match.get("address")) or address
                latitude = clean_text(verified_match.get("latitude"))
                longitude = clean_text(verified_match.get("longitude"))
        values = {
            "prospect_id": "",
            "business_name": business_name,
            "contact_first_name": "",
            "contact_last_name": "",
            "phone": clean_text(payload.get("phone")),
            "email": "",
            "address": address,
            "formatted_address": formatted_address,
            "latitude": latitude,
            "longitude": longitude,
            "address_verified_at": datetime.now().isoformat(timespec="seconds") if latitude and longitude else "",
            "website": clean_text(payload.get("website")),
            "industry": clean_text(payload.get("category")).replace("_", " ").title(),
            "date_visited": date.today().isoformat(),
            "last_contacted": "",
            "status": "visited",
            "notes": clean_text(payload.get("notes")),
            "business_card_image": "",
        }
        prospect, created = save_prospect_record(values)
        prospect["contact_name"] = ""
        prospect["status_display"] = "Visited"
        log_activity("prospect", "created", business_name, "Added from nearby business search")
        return JSONResponse({
            "ok": True,
            "created": created,
            "message": f"{business_name} added as a prospect",
            "prospect": jsonable_encoder(prospect),
        })
    except ValueError as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=500)


@app.post("/api/prospects/scan-business-card")
async def scan_business_card_route(request: Request) -> JSONResponse:
    form = await request.form()
    upload = form.get("business_card")
    if not upload or not getattr(upload, "filename", ""):
        return JSONResponse({"ok": False, "error": "Choose or photograph a business card."}, status_code=400)
    content_type = clean_text(getattr(upload, "content_type", "")).lower()
    allowed_suffixes = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif", ".tif", ".tiff"}
    if content_type and not content_type.startswith("image/") and Path(upload.filename).suffix.lower() not in allowed_suffixes:
        return JSONResponse({"ok": False, "error": "The selected file must be an image."}, status_code=400)
    try:
        image_bytes = await upload.read()
        BUSINESS_CARD_DIR.mkdir(parents=True, exist_ok=True)
        suffix = Path(upload.filename).suffix.lower()
        if suffix not in allowed_suffixes:
            suffix = ".jpg"
        stored_name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{secrets.token_hex(5)}{suffix}"
        (BUSINESS_CARD_DIR / stored_name).write_bytes(image_bytes)
        fields = await asyncio.to_thread(ocr_business_card, image_bytes)
        return JSONResponse({
            "ok": True, "fields": fields, "image_path": stored_name,
            "image_url": f"{ROOT_PATH}/business-cards/{quote(stored_name)}",
        })
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


@app.get("/business-cards/{filename}")
def business_card_image(filename: str) -> FileResponse:
    safe_name = Path(filename).name
    path = BUSINESS_CARD_DIR / safe_name
    if safe_name != filename or not path.exists():
        raise HTTPException(status_code=404, detail="Business card image not found")
    return FileResponse(path)

@app.get("/api/customers/{customer_id}/timeline")
def customer_timeline_route(customer_id: str) -> dict[str, Any]:
    return {"events": customer_timeline(customer_id)}

@app.post("/backups/create")
def backup_create_route() -> FileResponse:
    path = create_full_backup()
    return FileResponse(path=str(path), filename=path.name, media_type="application/zip")


@app.get("/api/backups/verify")
def backup_verify_route() -> JSONResponse:
    latest = max(BACKUP_DIR.glob("*.zip"), key=lambda path: path.stat().st_mtime, default=None)
    if not latest:
        return JSONResponse({"ok": False, "error": "No backup is available."}, status_code=404)
    result = verify_backup_archive(latest)
    return JSONResponse(result, status_code=200 if result.get("ok") else 500)

@app.post("/backups/restore")
async def backup_restore_route(request: Request) -> RedirectResponse:
    form = await request.form()
    upload = form.get("backup_file")
    if not upload or not getattr(upload, "filename", ""):
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus('Choose a backup ZIP file')}", status_code=303)
    try:
        data = await upload.read()
        with tempfile.TemporaryDirectory() as tmpdir:
            archive = Path(tmpdir) / "restore.zip"
            archive.write_bytes(data)
            with zipfile.ZipFile(archive) as zf:
                bad = [n for n in zf.namelist() if Path(n).is_absolute() or ".." in Path(n).parts]
                if bad: raise ValueError("Backup contains unsafe paths")
                zf.extractall(tmpdir)
            data_root = Path(tmpdir) / "data"
            for src in data_root.glob("*") if data_root.exists() else []:
                shutil.copy2(src, DATA_DIR / src.name)
            inv_root = Path(tmpdir) / "invoices"
            if inv_root.exists():
                PDF_DIR.mkdir(parents=True, exist_ok=True)
                for src in inv_root.rglob("*.pdf"):
                    dest = PDF_DIR / src.relative_to(inv_root); dest.parent.mkdir(parents=True, exist_ok=True); shutil.copy2(src, dest)
            card_root = Path(tmpdir) / "business_cards"
            if card_root.exists():
                BUSINESS_CARD_DIR.mkdir(parents=True, exist_ok=True)
                for src in card_root.iterdir():
                    if src.is_file():
                        shutil.copy2(src, BUSINESS_CARD_DIR / src.name)
            for folder_name, destination in (("attachments", ATTACHMENT_DIR), ("expense_receipts", EXPENSE_RECEIPT_DIR)):
                source_root = Path(tmpdir) / folder_name
                if source_root.exists():
                    destination.mkdir(parents=True, exist_ok=True)
                    for src in source_root.iterdir():
                        if src.is_file():
                            shutil.copy2(src, destination / src.name)
        startup_repair(); log_activity("backup", "restored", clean_text(upload.filename))
    except Exception as exc:
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus(str(exc))}", status_code=303)
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Backup restored')}", status_code=303)

def csv_response(filename: str, rows: list[dict[str, Any]]) -> HTMLResponse:
    output = io.StringIO()
    fields = list(rows[0].keys()) if rows else ["No records"]
    writer = csv.DictWriter(output, fieldnames=fields); writer.writeheader()
    for row in rows: writer.writerow({k: row.get(k, "") for k in fields})
    from fastapi.responses import Response
    return Response(output.getvalue(), media_type="text/csv", headers={"Content-Disposition": f'attachment; filename="{filename}"'})

@app.get("/exports/{record_type}.csv")
def export_csv(record_type: str):
    snapshot = read_snapshot()
    if record_type == "customers": rows = customer_rows(snapshot)
    elif record_type == "prospects": rows = prospect_rows()
    elif record_type == "invoices": rows = [to_invoice_view(r) for r in invoice_rows(snapshot)]
    elif record_type == "revenue": rows = [{"invoice_number": i.get("invoice_number"), "invoice_date": i.get("invoice_date"), "customer": i.get("customer_name"), "status": i.get("status"), "total": i.get("total")} for i in [to_invoice_view(r) for r in invoice_rows(snapshot)]]
    else: raise HTTPException(status_code=404, detail="Unknown export")
    return csv_response(f"NobarTech_{record_type}.csv", rows)

@app.post("/invoices/{invoice_number}/regenerate")
def regenerate_invoice_route(invoice_number: str) -> RedirectResponse:
    invoice = find_invoice(invoice_number)
    if not invoice: raise HTTPException(status_code=404, detail="Invoice not found")
    pdf_path = APP_DIR / clean_text(invoice.get("pdf_path")) if clean_text(invoice.get("pdf_path")) else invoice_pdf_path(invoice_number, clean_text(invoice.get("invoice_date")), clean_text(invoice.get("customer_name")) or clean_text(invoice.get("company")))
    create_invoice_pdf(invoice, invoice.get("line_items", []), pdf_path)
    log_activity("invoice", "regenerated PDF", invoice_number, clean_text(invoice.get("customer_id")))
    return RedirectResponse(url=f"{ROOT_PATH}/invoices/{invoice_number}?notice={quote_plus('PDF regenerated')}", status_code=303)

@app.get("/invoices/{invoice_number}/preview")
def preview_invoice(invoice_number: str) -> FileResponse:
    invoice = find_invoice(invoice_number)
    if not invoice: raise HTTPException(status_code=404, detail="Invoice not found")
    pdf_path = APP_DIR / clean_text(invoice.get("pdf_path"))
    if not pdf_path.exists(): create_invoice_pdf(invoice, invoice.get("line_items", []), pdf_path)
    return FileResponse(str(pdf_path), media_type="application/pdf", headers={"Content-Disposition": f'inline; filename="{pdf_path.name}"'})

@app.get("/api/network/tailscale")
async def tailscale_network_route() -> JSONResponse:
    try:
        status = await asyncio.to_thread(tailscale_network_status)
        return JSONResponse(
            {"ok": True, **status},
            headers={"Cache-Control": "no-store, no-cache, must-revalidate", "Pragma": "no-cache"},
        )
    except ValueError as exc:
        return JSONResponse(
            {"ok": False, "error": str(exc)},
            status_code=502,
            headers={"Cache-Control": "no-store, no-cache, must-revalidate", "Pragma": "no-cache"},
        )

@app.get("/api/address/verify")
async def verify_address_route(address: str = "") -> JSONResponse:
    try:
        matches = await asyncio.to_thread(census_address_matches, address)
        return JSONResponse({"ok": True, "matches": matches})
    except ValueError as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


@app.get("/api/map/locations")
async def map_locations_route() -> JSONResponse:
    try:
        customers = await asyncio.to_thread(customer_map_locations)
        return JSONResponse(
            {"ok": True, "customers": customers},
            headers={"Cache-Control": "no-store"},
        )
    except ValueError as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


@app.post("/api/customers/{customer_id}/save-verified-address")
async def save_verified_customer_address_route(customer_id: str, request: Request) -> JSONResponse:
    try:
        payload = await request.json()
        location = await asyncio.to_thread(
            save_customer_map_verification,
            customer_id,
            clean_text(payload.get("original_address")) or clean_text(payload.get("formatted_address")),
            clean_text(payload.get("formatted_address")),
            payload.get("latitude"),
            payload.get("longitude"),
            clean_text(payload.get("customer_name")),
            clean_text(payload.get("company")),
        )
        log_activity(
            "customer",
            "address verified",
            location["label"],
            customer_id,
        )
        return JSONResponse({
            "ok": True,
            "message": "Customer address verified and saved",
            "location": location,
        })
    except ValueError as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=500)


@app.post("/api/prospects/save-verified-address")
async def save_verified_prospect_address_route(request: Request) -> JSONResponse:
    try:
        form = await request.form()
        values = parse_prospect_form(form)
        if not values.get("latitude") or not values.get("longitude") or not values.get("address_verified_at"):
            raise ValueError("Verified address coordinates are required.")
        prospect, created = save_prospect_record(values)
        prospect["contact_name"] = " ".join(
            part for part in [prospect.get("contact_first_name"), prospect.get("contact_last_name")] if part
        )
        prospect["status_display"] = clean_text(prospect.get("status")).replace("_", " ").title()
        log_activity("prospect", "created" if created else "updated", clean_text(prospect.get("business_name")), "Verified address saved")
        return JSONResponse({
            "ok": True,
            "created": created,
            "message": "Address verified and prospect saved",
            "prospect": jsonable_encoder(prospect),
        })
    except ValueError as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=500)

@app.post("/api/prospects/{prospect_id}/coordinates")
async def update_prospect_coordinates_route(prospect_id: str, request: Request) -> JSONResponse:
    try:
        payload = await request.json()
        latitude = float(payload.get("latitude"))
        longitude = float(payload.get("longitude"))
        if not -85.0511 <= latitude <= 85.0511 or not -180 <= longitude <= 180:
            raise ValueError("The selected map coordinates are invalid.")
        with CrossProcessFileLock(PROSPECTS_LOCK_PATH):
            frame = load_prospects().fillna("")
            mask = frame["prospect_id"].astype(str) == prospect_id
            if not mask.any():
                raise ValueError("Prospect not found.")
            frame.loc[mask, "latitude"] = f"{latitude:.7f}"
            frame.loc[mask, "longitude"] = f"{longitude:.7f}"
            frame.loc[mask, "updated_at"] = datetime.now().isoformat(sep=" ", timespec="seconds")
            business_name = clean_text(frame.loc[mask].iloc[0].get("business_name"))
            write_prospects(frame)
        log_activity("prospect", "moved map pin", business_name, "Coordinates updated; address unchanged")
        return JSONResponse({
            "ok": True,
            "message": "Pin location saved",
            "latitude": latitude,
            "longitude": longitude,
        })
    except (TypeError, ValueError) as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=500)

@app.get("/api/map/tiles/{zoom}/{tile_x}/{tile_y}.png")
async def map_tile_route(zoom: int, tile_x: int, tile_y: int) -> FileResponse:
    try:
        tile_path = await asyncio.to_thread(cached_openstreetmap_tile, zoom, tile_x, tile_y)
        return FileResponse(tile_path, media_type="image/png", headers={"Cache-Control": "public, max-age=604800"})
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc

@app.post("/settings")
async def settings_route(request: Request) -> RedirectResponse:
    global BUSINESS_NAME, BUSINESS_EMAIL, BUSINESS_PHONE, BUSINESS_WEBSITE, BUSINESS_TAGLINE
    global SMTP_HOST, SMTP_PORT, SMTP_USERNAME, SMTP_PASSWORD, SMTP_FROM, SMTP_USE_TLS, SMTP_USE_SSL
    form = await request.form()
    values = {k: clean_text(v) for k, v in form.items() if k != "logo_file" and k != "smtp_password"}
    values["smtp_use_tls"] = form.get("smtp_use_tls") == "on"
    values["smtp_use_ssl"] = form.get("smtp_use_ssl") == "on"
    requested_dataset = clean_text(form.get("active_dataset") or active_dataset()).lower()
    if requested_dataset not in {"prod", "test"}:
        requested_dataset = "prod"
    values["active_dataset"] = requested_dataset
    save_settings(values)
    ACTIVE_DATASET_PATH.write_text(requested_dataset, encoding="utf-8")
    if requested_dataset == "test":
        seed_test_dataset()
    BUSINESS_NAME = values.get("business_name") or BUSINESS_NAME; BUSINESS_EMAIL = values.get("business_email") or BUSINESS_EMAIL
    BUSINESS_PHONE = values.get("business_phone") or BUSINESS_PHONE; BUSINESS_WEBSITE = values.get("business_website") or BUSINESS_WEBSITE; BUSINESS_TAGLINE = values.get("business_tagline") or BUSINESS_TAGLINE
    SMTP_HOST = values.get("smtp_host", SMTP_HOST)
    try:
        SMTP_PORT = int(values.get("smtp_port") or SMTP_PORT)
    except (TypeError, ValueError):
        pass
    SMTP_USERNAME = values.get("smtp_username", SMTP_USERNAME); SMTP_FROM = values.get("smtp_from") or BUSINESS_EMAIL
    if clean_text(form.get("smtp_password")): SMTP_PASSWORD = clean_text(form.get("smtp_password"))
    SMTP_USE_TLS = bool(values["smtp_use_tls"]); SMTP_USE_SSL = bool(values["smtp_use_ssl"])
    logo = form.get("logo_file")
    if logo and getattr(logo, "filename", ""):
        suffix = Path(logo.filename).suffix.lower()
        if suffix != ".png": return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus('Logo must be a PNG file')}", status_code=303)
        LOGO_PATH.write_bytes(await logo.read())
    log_activity("settings", "updated", "Application settings")
    label = "Test" if requested_dataset == "test" else "Production"
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus(f'Settings saved · {label} dataset active')}", status_code=303)


@app.post("/settings/dataset")
async def switch_dataset_route(request: Request) -> JSONResponse:
    form = await request.form()
    requested_dataset = clean_text(form.get("active_dataset")).lower()
    if requested_dataset not in {"prod", "test"}:
        return JSONResponse({"ok": False, "error": "Choose Production or Test."}, status_code=400)
    previous_dataset = active_dataset()
    try:
        ACTIVE_DATASET_PATH.write_text(requested_dataset, encoding="utf-8")
        if requested_dataset == "test":
            seed_test_dataset()
        settings = read_settings()
        settings["active_dataset"] = requested_dataset
        SETTINGS_PATH.write_text(json.dumps(settings, indent=2), encoding="utf-8")
        log_activity("settings", "dataset switched", requested_dataset)
    except Exception as exc:
        ACTIVE_DATASET_PATH.write_text(previous_dataset, encoding="utf-8")
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=500)
    return JSONResponse({"ok": True, "dataset": requested_dataset})


@app.post("/settings/dataset/reset")
def reset_test_dataset_route() -> RedirectResponse:
    if active_dataset() != "test":
        return RedirectResponse(url=f"{ROOT_PATH}/?error={quote_plus('Switch to the Test dataset before resetting it.')}", status_code=303)
    seed_test_dataset(reset=True)
    log_activity("demo", "reset", "Test dataset")
    return RedirectResponse(url=f"{ROOT_PATH}/?notice={quote_plus('Test dataset restored to its original demonstration records')}", status_code=303)
