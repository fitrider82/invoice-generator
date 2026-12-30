import json
from pathlib import Path

import business_features as features


def configure_temp_storage(tmp_path: Path) -> None:
    features.DATA_DIR = tmp_path
    features.DATABASE_PATH = tmp_path / "test.sqlite3"
    features.ATTACHMENT_DIR = tmp_path / "attachments"
    features.RECEIPT_DIR = tmp_path / "receipts"
    features.ACTIVE_DATASET_PATH = tmp_path / ".active_dataset"
    features.initialize_operations_schema()


def test_operations_schema_and_summary(tmp_path):
    configure_temp_storage(tmp_path)
    summary = features.operations_summary()
    assert summary == {
        "payments_total": 0.0,
        "expenses_total": 0.0,
        "net_cash": 0.0,
        "active_recurring": 0,
        "attachments": 0,
    }


def test_payment_updates_invoice_balance(tmp_path):
    configure_temp_storage(tmp_path)
    payload = {"invoice_number": "INV-0001", "total": 300.0, "status": "unpaid"}
    with features.connection() as db:
        db.execute("CREATE TABLE invoices(record_id TEXT PRIMARY KEY,payload_json TEXT,updated_at TEXT)")
        db.execute("INSERT INTO invoices VALUES(?,?,?)", ("INV-0001", json.dumps(payload), ""))
        db.execute(
            "INSERT INTO payments(payment_id,invoice_number,amount,method,reference,paid_at,notes,created_at,dataset) VALUES(?,?,?,?,?,?,?,?,?)",
            ("p1", "INV-0001", 125.0, "Check", "101", "2026-07-29", "", "2026-07-29", "prod"),
        )
    invoice = features.synchronize_invoice_payment("INV-0001")
    assert invoice["status"] == "partial"
    assert invoice["amount_paid"] == 125.0
    assert invoice["balance_due"] == 175.0


def test_clean_filename_blocks_paths():
    assert features.clean_filename("../../customer contract.pdf") == "customer_contract.pdf"


def test_operations_are_isolated_by_dataset(tmp_path):
    configure_temp_storage(tmp_path)
    with features.connection() as db:
        db.execute(
            "INSERT INTO expenses(expense_id,expense_date,vendor,category,amount,notes,receipt_path,created_at,updated_at,dataset) VALUES(?,?,?,?,?,?,?,?,?,?)",
            ("prod-expense", "2026-07-30", "Real Vendor", "Software", 100, "", "", "", "", "prod"),
        )
        db.execute(
            "INSERT INTO expenses(expense_id,expense_date,vendor,category,amount,notes,receipt_path,created_at,updated_at,dataset) VALUES(?,?,?,?,?,?,?,?,?,?)",
            ("test-expense", "2026-07-30", "Demo Vendor", "Software", 25, "", "", "", "", "test"),
        )
    assert features.operations_summary()["expenses_total"] == 100
    features.ACTIVE_DATASET_PATH.write_text("test", encoding="utf-8")
    assert features.operations_summary()["expenses_total"] == 25
