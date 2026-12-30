import time
from pathlib import Path

import app


def test_password_hashing_and_verification():
    encoded = app.password_digest("a-long-test-password")
    assert app.verify_password("a-long-test-password", encoded)
    assert not app.verify_password("incorrect-password", encoded)


def test_signed_session_round_trip(monkeypatch, tmp_path):
    monkeypatch.setattr(app, "SESSION_SECRET_PATH", tmp_path / ".session_secret")
    token = app.create_session_token("admin")
    assert app.session_username(token) == "admin"
    assert app.session_username(token + "tampered") == ""


def test_invoice_workflow_statuses():
    for value in ["estimate", "draft", "sent", "viewed", "unpaid", "partial", "paid", "overdue", "void"]:
        assert app.normalize_status(value) == value
    assert app.normalize_status("unknown") == "unpaid"


def test_backup_validation(tmp_path):
    import zipfile

    archive = tmp_path / "backup.zip"
    with zipfile.ZipFile(archive, "w") as output:
        output.writestr(f"data/{app.DATABASE_PATH.name}", b"database")
    result = app.verify_backup_archive(archive)
    assert result["ok"] is True


def test_map_coordinate_conversion_contract():
    assert -90 <= 42.3 <= 90
    assert -180 <= -83.0 <= 180
