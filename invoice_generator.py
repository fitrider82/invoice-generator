from __future__ import annotations

import os
import re
import subprocess
import sys
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, ttk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
PDF_DIR = APP_DIR / "invoices"
WORKBOOK_PATH = DATA_DIR / "Invoice Manager_Invoice_Log.xlsx"
LAST_INVOICE_NUMBER_PATH = DATA_DIR / "Invoice Manager_Last_Invoice_Number.txt"
LOGO_PATH = APP_DIR / "logo.png"

BUSINESS_EMAIL = os.getenv("BUSINESS_EMAIL", "billing@example.com")
BUSINESS_PHONE = os.getenv("BUSINESS_PHONE", "")
BUSINESS_WEBSITE = os.getenv("BUSINESS_WEBSITE", "example.com")

TWOPLACES = Decimal("0.01")


@dataclass
class InvoiceData:
    invoice_number: str
    invoice_date: str
    due_date: str
    customer_name: str
    company: str
    email: str
    phone: str
    description: str
    quantity: Decimal
    rate: Decimal
    tax_rate: Decimal
    payment_method: str
    notes: str

    @property
    def subtotal(self) -> Decimal:
        return (self.quantity * self.rate).quantize(TWOPLACES, rounding=ROUND_HALF_UP)

    @property
    def tax(self) -> Decimal:
        return (self.subtotal * self.tax_rate / Decimal("100")).quantize(TWOPLACES, rounding=ROUND_HALF_UP)

    @property
    def total(self) -> Decimal:
        return (self.subtotal + self.tax).quantize(TWOPLACES, rounding=ROUND_HALF_UP)


def ensure_directories() -> None:
    DATA_DIR.mkdir(exist_ok=True)
    PDF_DIR.mkdir(exist_ok=True)


def parse_invoice_number(value: str) -> int:
    match = re.search(r"(\d+)$", str(value).strip())
    return int(match.group(1)) if match else 0


def read_last_invoice_number() -> int:
    if not LAST_INVOICE_NUMBER_PATH.exists():
        return 0
    try:
        return int(LAST_INVOICE_NUMBER_PATH.read_text(encoding="utf-8").strip() or "0")
    except ValueError:
        return 0


def write_last_invoice_number(value: int) -> None:
    ensure_directories()
    LAST_INVOICE_NUMBER_PATH.write_text(str(max(0, int(value))), encoding="utf-8")


def workbook_highest_invoice_number() -> int:
    ensure_workbook()
    wb = load_workbook(WORKBOOK_PATH, read_only=True, data_only=True)
    ws = wb["Invoices"]
    highest = 0
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
        highest = max(highest, parse_invoice_number(str(row[0] or "")))
    wb.close()
    return highest


def remember_invoice_number(invoice_number: str) -> None:
    number = parse_invoice_number(invoice_number)
    if number > read_last_invoice_number():
        write_last_invoice_number(number)


def ensure_workbook() -> None:
    ensure_directories()
    if WORKBOOK_PATH.exists():
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Invoices"
    headers = [
        "Invoice Number", "Invoice Date", "Due Date", "Customer Name", "Company",
        "Customer Email", "Customer Phone", "Description", "Quantity/Hours",
        "Rate", "Subtotal", "Tax Rate %", "Tax", "Total", "Payment Method",
        "Notes", "PDF File", "Created Timestamp"
    ]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="1E63D0")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = [18, 13, 13, 22, 22, 28, 18, 42, 15, 13, 14, 12, 13, 14, 18, 42, 38, 22]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:R1"
    wb.save(WORKBOOK_PATH)


def next_invoice_number() -> str:
    highest = max(workbook_highest_invoice_number(), read_last_invoice_number())
    if highest > read_last_invoice_number():
        write_last_invoice_number(highest)
    return f"INV-{highest + 1:04d}"


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", value.strip())
    return cleaned.strip("_") or "Customer"


def create_pdf(data: InvoiceData, output_path: Path | None = None) -> Path:
    ensure_directories()
    if output_path is None:
        customer_part = safe_filename(data.company or data.customer_name)
        filename = f"{data.invoice_number}_{customer_part}.pdf"
        output_path = PDF_DIR / filename

    doc = SimpleDocTemplate(
        str(output_path), pagesize=letter,
        rightMargin=0.5 * inch, leftMargin=0.5 * inch,
        topMargin=0.45 * inch, bottomMargin=0.45 * inch,
    )
    styles = getSampleStyleSheet()
    elements = []

    header_data = []
    if LOGO_PATH.exists():
        logo = Image(str(LOGO_PATH), width=2.7 * inch, height=0.95 * inch)
        header_data.append([logo, Paragraph("<font size=23><b>INVOICE</b></font>", styles["Title"])])
    else:
        header_data.append([Paragraph("<b>Invoice Manager</b>", styles["Title"]), Paragraph("<font size=23><b>INVOICE</b></font>", styles["Title"])])

    header = Table(header_data, colWidths=[4.5 * inch, 2.5 * inch])
    header.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (1, 0), "RIGHT"),
    ]))
    elements.append(header)
    elements.append(Paragraph(
        f"Email: {BUSINESS_EMAIL}<br/>Phone: {BUSINESS_PHONE}<br/>Website: {BUSINESS_WEBSITE}",
        styles["BodyText"],
    ))
    elements.append(Spacer(1, 0.16 * inch))

    info_rows = [
        ["Invoice #", data.invoice_number, "Invoice Date", data.invoice_date],
        ["Bill To", data.customer_name, "Due Date", data.due_date],
        ["Company", data.company, "Phone", data.phone],
        ["Email", data.email, "Payment Method", data.payment_method],
    ]
    info = Table(info_rows, colWidths=[1.1 * inch, 3.0 * inch, 1.25 * inch, 1.65 * inch])
    info.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.45, colors.black),
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#D9EAF7")),
        ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#D9EAF7")),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    elements.extend([info, Spacer(1, 0.18 * inch)])

    line_rows = [
        ["Description of Services", "Qty/Hours", "Rate", "Amount"],
        [Paragraph(data.description.replace("\n", "<br/>"), styles["BodyText"]),
         f"{data.quantity.normalize()}", f"${data.rate:,.2f}", f"${data.subtotal:,.2f}"],
        ["", "", "Subtotal", f"${data.subtotal:,.2f}"],
        ["", "", f"Tax ({data.tax_rate.normalize()}%)", f"${data.tax:,.2f}"],
        ["", "", "Total Due", f"${data.total:,.2f}"],
    ]
    line_table = Table(line_rows, colWidths=[4.15 * inch, 0.85 * inch, 1.0 * inch, 1.0 * inch])
    line_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E63D0")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (2, 2), (2, -1), "Helvetica-Bold"),
        ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    elements.extend([line_table, Spacer(1, 0.18 * inch)])

    if data.notes.strip():
        elements.append(Paragraph("<b>Job Details / Notes</b>", styles["Heading3"]))
        elements.append(Paragraph(data.notes.replace("\n", "<br/>"), styles["BodyText"]))
        elements.append(Spacer(1, 0.15 * inch))

    elements.append(Paragraph("<b>Thank you for your business.</b>", styles["BodyText"]))
    doc.build(elements)
    return output_path


def append_to_workbook(data: InvoiceData, pdf_path: Path) -> None:
    ensure_workbook()
    wb = load_workbook(WORKBOOK_PATH)
    ws = wb["Invoices"]
    ws.append([
        data.invoice_number, data.invoice_date, data.due_date, data.customer_name,
        data.company, data.email, data.phone, data.description,
        float(data.quantity), float(data.rate), float(data.subtotal),
        float(data.tax_rate), float(data.tax), float(data.total),
        data.payment_method, data.notes, str(pdf_path),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    ])
    row = ws.max_row
    for col in [10, 11, 13, 14]:
        ws.cell(row=row, column=col).number_format = '$#,##0.00'
    ws.cell(row=row, column=12).number_format = '0.00%'
    # Store tax rate as a human-readable percentage value in the sheet.
    ws.cell(row=row, column=12).value = float(data.tax_rate) / 100
    wb.save(WORKBOOK_PATH)


def find_invoice_row(invoice_number: str) -> int | None:
    ensure_workbook()
    wb = load_workbook(WORKBOOK_PATH, read_only=True, data_only=True)
    ws = wb["Invoices"]
    row_index = None
    for idx, row in enumerate(ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True), start=2):
        if str(row[0] or "").strip() == invoice_number:
            row_index = idx
            break
    wb.close()
    return row_index


def update_workbook_row(data: InvoiceData, pdf_path: Path) -> None:
    ensure_workbook()
    wb = load_workbook(WORKBOOK_PATH)
    ws = wb["Invoices"]
    row = find_invoice_row(data.invoice_number)
    if row is None:
        wb.close()
        raise ValueError(f"Invoice {data.invoice_number} was not found in the log.")

    values = [
        data.invoice_number, data.invoice_date, data.due_date, data.customer_name,
        data.company, data.email, data.phone, data.description,
        float(data.quantity), float(data.rate), float(data.subtotal),
        float(data.tax_rate) / 100, float(data.tax), float(data.total),
        data.payment_method, data.notes, str(pdf_path),
    ]
    for col, value in enumerate(values, start=1):
        ws.cell(row=row, column=col).value = value

    for col in [10, 11, 13, 14]:
        ws.cell(row=row, column=col).number_format = '$#,##0.00'
    ws.cell(row=row, column=12).number_format = '0.00%'
    wb.save(WORKBOOK_PATH)


def list_existing_invoices() -> list[dict[str, object]]:
    ensure_workbook()
    wb = load_workbook(WORKBOOK_PATH, read_only=True, data_only=True)
    ws = wb["Invoices"]
    records: list[dict[str, object]] = []
    for row in ws.iter_rows(min_row=2, max_col=18, values_only=True):
        invoice_number = str(row[0] or "").strip()
        if not invoice_number:
            continue
        records.append({
            "invoice_number": invoice_number,
            "invoice_date": str(row[1] or "").strip(),
            "due_date": str(row[2] or "").strip(),
            "customer_name": str(row[3] or "").strip(),
            "company": str(row[4] or "").strip(),
            "email": str(row[5] or "").strip(),
            "phone": str(row[6] or "").strip(),
            "description": str(row[7] or "").strip(),
            "quantity": row[8],
            "rate": row[9],
            "tax_rate": row[11],
            "total": row[13],
            "payment_method": str(row[14] or "").strip(),
            "notes": str(row[15] or "").strip(),
            "pdf_file": str(row[16] or "").strip(),
        })
    wb.close()
    return records


def get_invoice_record(invoice_number: str) -> dict[str, object] | None:
    for record in list_existing_invoices():
        if record["invoice_number"] == invoice_number:
            return record
    return None


def delete_invoice_row(invoice_number: str) -> Path | None:
    ensure_workbook()
    wb = load_workbook(WORKBOOK_PATH)
    ws = wb["Invoices"]

    target_row = None
    pdf_value = ""
    for idx in range(2, ws.max_row + 1):
        if str(ws.cell(row=idx, column=1).value or "").strip() == invoice_number:
            target_row = idx
            pdf_value = str(ws.cell(row=idx, column=17).value or "").strip()
            break

    if target_row is None:
        wb.close()
        raise ValueError(f"Invoice {invoice_number} was not found in the log.")

    ws.delete_rows(target_row, 1)
    wb.save(WORKBOOK_PATH)
    return Path(pdf_value) if pdf_value else None


def open_path(path: Path) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception as exc:
        messagebox.showwarning("Could not open file", f"The file was created, but could not be opened automatically.\n\n{exc}")


class InvoiceApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Invoice Manager Invoice Generator")
        self.geometry("780x760")
        self.minsize(720, 680)
        self.columnconfigure(1, weight=1)

        ensure_workbook()
        self.vars = {
            "invoice_number": tk.StringVar(value=next_invoice_number()),
            "invoice_date": tk.StringVar(value=date.today().isoformat()),
            "due_date": tk.StringVar(value=date.today().isoformat()),
            "customer_name": tk.StringVar(),
            "company": tk.StringVar(),
            "email": tk.StringVar(),
            "phone": tk.StringVar(),
            "quantity": tk.StringVar(value="1"),
            "rate": tk.StringVar(),
            "tax_rate": tk.StringVar(value="0"),
            "payment_method": tk.StringVar(value="Due on receipt"),
        }
        self.is_update_mode = False
        self.editing_invoice_number = ""
        self.invoice_number_entry: ttk.Entry | None = None
        self.create_button: ttk.Button | None = None
        self.invoice_tree: ttk.Treeview | None = None
        self._build_ui()

    def _add_entry(self, row: int, label: str, key: str) -> ttk.Entry:
        ttk.Label(self, text=label).grid(row=row, column=0, padx=12, pady=6, sticky="w")
        entry = ttk.Entry(self, textvariable=self.vars[key])
        entry.grid(row=row, column=1, padx=12, pady=6, sticky="ew")
        return entry

    def _build_ui(self) -> None:
        ttk.Label(self, text="Invoice Manager Invoice Generator", font=("Segoe UI", 18, "bold")).grid(
            row=0, column=0, columnspan=2, padx=12, pady=(15, 12)
        )
        fields = [
            ("Invoice number", "invoice_number"), ("Invoice date (YYYY-MM-DD)", "invoice_date"),
            ("Due date (YYYY-MM-DD)", "due_date"), ("Customer name", "customer_name"),
            ("Company", "company"), ("Customer email", "email"), ("Customer phone", "phone"),
            ("Quantity / hours", "quantity"), ("Rate", "rate"), ("Sales tax rate %", "tax_rate"),
            ("Payment method / terms", "payment_method"),
        ]
        row = 1
        for label, key in fields:
            entry = self._add_entry(row, label, key)
            if key == "invoice_number":
                self.invoice_number_entry = entry
            row += 1

        ttk.Label(self, text="Description of services").grid(row=row, column=0, padx=12, pady=6, sticky="nw")
        self.description = tk.Text(self, height=6, wrap="word")
        self.description.grid(row=row, column=1, padx=12, pady=6, sticky="nsew")
        row += 1

        ttk.Label(self, text="Job details / notes").grid(row=row, column=0, padx=12, pady=6, sticky="nw")
        self.notes = tk.Text(self, height=6, wrap="word")
        self.notes.grid(row=row, column=1, padx=12, pady=6, sticky="nsew")
        row += 1

        button_frame = ttk.Frame(self)
        button_frame.grid(row=row, column=0, columnspan=2, padx=12, pady=15)
        self.create_button = ttk.Button(button_frame, text="Create Invoice", command=self.create_invoice)
        self.create_button.pack(side="left", padx=5)
        ttk.Button(button_frame, text="New Invoice", command=self.prepare_new_invoice).pack(side="left", padx=5)
        ttk.Button(button_frame, text="Open Invoice Log", command=lambda: open_path(WORKBOOK_PATH)).pack(side="left", padx=5)
        ttk.Button(button_frame, text="Open Invoice Folder", command=lambda: open_path(PDF_DIR)).pack(side="left", padx=5)

        row += 1
        existing_frame = ttk.LabelFrame(self, text="Existing Invoices")
        existing_frame.grid(row=row, column=0, columnspan=2, padx=12, pady=(0, 12), sticky="nsew")
        existing_frame.columnconfigure(0, weight=1)
        existing_frame.rowconfigure(0, weight=1)

        self.invoice_tree = ttk.Treeview(
            existing_frame,
            columns=("invoice_number", "invoice_date", "customer_name", "total"),
            show="headings",
            height=9,
        )
        self.invoice_tree.heading("invoice_number", text="Invoice #")
        self.invoice_tree.heading("invoice_date", text="Date")
        self.invoice_tree.heading("customer_name", text="Customer")
        self.invoice_tree.heading("total", text="Total")
        self.invoice_tree.column("invoice_number", width=120, anchor="w")
        self.invoice_tree.column("invoice_date", width=110, anchor="w")
        self.invoice_tree.column("customer_name", width=230, anchor="w")
        self.invoice_tree.column("total", width=110, anchor="e")
        self.invoice_tree.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=8)

        tree_scroll = ttk.Scrollbar(existing_frame, orient="vertical", command=self.invoice_tree.yview)
        tree_scroll.grid(row=0, column=1, sticky="ns", padx=(0, 8), pady=8)
        self.invoice_tree.configure(yscrollcommand=tree_scroll.set)

        existing_buttons = ttk.Frame(existing_frame)
        existing_buttons.grid(row=1, column=0, columnspan=2, sticky="w", padx=8, pady=(0, 8))
        ttk.Button(existing_buttons, text="Edit Selected Invoice", command=self.edit_selected_invoice).pack(side="left", padx=(0, 6))
        ttk.Button(existing_buttons, text="Delete Selected Invoice", command=self.delete_selected_invoice).pack(side="left")

        self.rowconfigure(row - 2, weight=1)
        self.rowconfigure(row, weight=1)
        self.refresh_invoice_list()

    def set_update_mode(self, active: bool, invoice_number: str = "") -> None:
        self.is_update_mode = active
        self.editing_invoice_number = invoice_number if active else ""
        if self.create_button is not None:
            self.create_button.configure(text="Update Invoice" if active else "Create Invoice")
        if self.invoice_number_entry is not None:
            self.invoice_number_entry.configure(state="readonly" if active else "normal")

    @staticmethod
    def _format_decimal_text(value: object, default: str = "0") -> str:
        if value is None or str(value).strip() == "":
            return default
        return f"{Decimal(str(value)).normalize():f}".rstrip("0").rstrip(".") or "0"

    @staticmethod
    def _tax_rate_from_sheet(value: object) -> str:
        if value is None or str(value).strip() == "":
            return "0"
        tax_value = Decimal(str(value))
        if tax_value <= Decimal("1"):
            tax_value = tax_value * Decimal("100")
        return f"{tax_value.normalize():f}".rstrip("0").rstrip(".") or "0"

    def refresh_invoice_list(self) -> None:
        if self.invoice_tree is None:
            return
        self.invoice_tree.delete(*self.invoice_tree.get_children())
        for record in list_existing_invoices():
            total = Decimal(str(record.get("total") or "0"))
            self.invoice_tree.insert(
                "",
                "end",
                iid=str(record["invoice_number"]),
                values=(
                    record["invoice_number"],
                    record["invoice_date"],
                    record["customer_name"],
                    f"${total:,.2f}",
                ),
            )

    def _selected_invoice_number(self) -> str:
        if self.invoice_tree is None:
            return ""
        selected = self.invoice_tree.selection()
        if not selected:
            return ""
        values = self.invoice_tree.item(selected[0], "values")
        return str(values[0]) if values else ""

    def edit_selected_invoice(self) -> None:
        invoice_number = self._selected_invoice_number()
        if not invoice_number:
            messagebox.showwarning("No invoice selected", "Select an invoice to edit.")
            return

        record = get_invoice_record(invoice_number)
        if record is None:
            messagebox.showerror("Invoice not found", f"Could not find {invoice_number} in the log.")
            self.refresh_invoice_list()
            return

        self.vars["invoice_number"].set(str(record["invoice_number"]))
        self.vars["invoice_date"].set(str(record.get("invoice_date") or ""))
        self.vars["due_date"].set(str(record.get("due_date") or ""))
        self.vars["customer_name"].set(str(record.get("customer_name") or ""))
        self.vars["company"].set(str(record.get("company") or ""))
        self.vars["email"].set(str(record.get("email") or ""))
        self.vars["phone"].set(str(record.get("phone") or ""))
        self.vars["quantity"].set(self._format_decimal_text(record.get("quantity"), default="1"))
        self.vars["rate"].set(self._format_decimal_text(record.get("rate"), default="0"))
        self.vars["tax_rate"].set(self._tax_rate_from_sheet(record.get("tax_rate")))
        self.vars["payment_method"].set(str(record.get("payment_method") or ""))

        self.description.delete("1.0", "end")
        self.description.insert("1.0", str(record.get("description") or ""))
        self.notes.delete("1.0", "end")
        self.notes.insert("1.0", str(record.get("notes") or ""))
        self.set_update_mode(True, invoice_number)

    def prepare_new_invoice(self) -> None:
        self.set_update_mode(False)
        self.vars["invoice_number"].set(next_invoice_number())
        self.vars["invoice_date"].set(date.today().isoformat())
        self.vars["due_date"].set(date.today().isoformat())
        self.vars["customer_name"].set("")
        self.vars["company"].set("")
        self.vars["email"].set("")
        self.vars["phone"].set("")
        self.vars["quantity"].set("1")
        self.vars["rate"].set("")
        self.vars["tax_rate"].set("0")
        self.vars["payment_method"].set("Due on receipt")
        self.description.delete("1.0", "end")
        self.notes.delete("1.0", "end")

    def delete_selected_invoice(self) -> None:
        invoice_number = self._selected_invoice_number()
        if not invoice_number:
            messagebox.showwarning("No invoice selected", "Select an invoice to delete.")
            return

        confirmed = messagebox.askyesno("Delete invoice", f"Delete invoice {invoice_number}?")
        if not confirmed:
            return

        try:
            pdf_path = delete_invoice_row(invoice_number)
            if pdf_path and pdf_path.exists():
                pdf_path.unlink()

            if self.is_update_mode and self.editing_invoice_number == invoice_number:
                self.prepare_new_invoice()
            self.refresh_invoice_list()
            messagebox.showinfo("Invoice deleted", f"Deleted {invoice_number}.")
        except Exception as exc:
            messagebox.showerror("Unable to delete invoice", str(exc))

    @staticmethod
    def parse_decimal(value: str, field_name: str) -> Decimal:
        try:
            cleaned = value.strip().replace("$", "").replace(",", "")
            if not cleaned and field_name == "Sales tax rate":
                return Decimal("0")
            result = Decimal(cleaned)
        except (InvalidOperation, AttributeError):
            raise ValueError(f"{field_name} must be a number.")
        if result < 0:
            raise ValueError(f"{field_name} cannot be negative.")
        return result

    def create_invoice(self) -> None:
        try:
            description = self.description.get("1.0", "end").strip()
            if not self.vars["customer_name"].get().strip():
                raise ValueError("Customer name is required.")
            if not description:
                raise ValueError("Description of services is required.")

            quantity = self.parse_decimal(self.vars["quantity"].get(), "Quantity / hours")
            rate = self.parse_decimal(self.vars["rate"].get(), "Rate")
            tax_rate = self.parse_decimal(self.vars["tax_rate"].get(), "Sales tax rate")

            invoice_number = self.editing_invoice_number if self.is_update_mode else self.vars["invoice_number"].get().strip()
            if self.is_update_mode and not invoice_number:
                raise ValueError("Select an invoice to update.")

            data = InvoiceData(
                invoice_number=invoice_number,
                invoice_date=self.vars["invoice_date"].get().strip(),
                due_date=self.vars["due_date"].get().strip(),
                customer_name=self.vars["customer_name"].get().strip(),
                company=self.vars["company"].get().strip(),
                email=self.vars["email"].get().strip(),
                phone=self.vars["phone"].get().strip(),
                description=description,
                quantity=quantity,
                rate=rate,
                tax_rate=tax_rate,
                payment_method=self.vars["payment_method"].get().strip(),
                notes=self.notes.get("1.0", "end").strip(),
            )
            if not data.invoice_number:
                raise ValueError("Invoice number is required.")

            existing_pdf: Path | None = None
            if self.is_update_mode:
                record = get_invoice_record(data.invoice_number)
                if record and str(record.get("pdf_file") or "").strip():
                    existing_pdf = Path(str(record.get("pdf_file")))
                else:
                    for candidate in PDF_DIR.glob(f"{data.invoice_number}_*.pdf"):
                        existing_pdf = candidate
                        break

            pdf_path = create_pdf(data, output_path=existing_pdf)
            if self.is_update_mode:
                update_workbook_row(data, pdf_path)
            else:
                append_to_workbook(data, pdf_path)
                remember_invoice_number(data.invoice_number)

            messagebox.showinfo(
                "Invoice updated" if self.is_update_mode else "Invoice created",
                f"{'Updated' if self.is_update_mode else 'Created'} {data.invoice_number}\n\nPDF: {pdf_path}\nLog: {WORKBOOK_PATH}\nTotal: ${data.total:,.2f}",
            )
            open_path(pdf_path)
            self.refresh_invoice_list()
            if self.is_update_mode:
                self.set_update_mode(True, data.invoice_number)
            else:
                self.prepare_new_invoice()
        except Exception as exc:
            messagebox.showerror("Unable to save invoice", str(exc))


def main() -> None:
    app = InvoiceApp()
    app.mainloop()


if __name__ == "__main__":
    main()
