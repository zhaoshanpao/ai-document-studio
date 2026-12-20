import os
import sys
import tempfile
from pathlib import Path

# Ensure the repository root is importable during pytest collection.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import pytest
from fastapi.testclient import TestClient

_test_dir = tempfile.TemporaryDirectory()
os.environ["ORDERS_DB_PATH"] = str(Path(_test_dir.name) / "db-health-test.sqlite3")
os.environ["ADMIN_TOKEN"] = "test-admin-token"

from main import app
from orders import connect_db

client = TestClient(app)


def test_db_health_requires_admin_token():
    assert client.get("/api/admin/db-health").status_code == 401


def test_db_health_reports_sqlite_schema_and_counts():
    response = client.get(
        "/api/admin/db-health",
        headers={"X-Admin-Token": "test-admin-token"},
    )
    assert response.status_code == 200
    data = response.json()
    assert data["backend"] == "sqlite"
    assert data["healthy"] is True
    assert data["integrity_check"] == "ok"
    assert data["schema_version"] == 3
    assert data["supported_schema_version"] == 3
    assert data["postgresql_supported"] is False
    assert data["record_counts"]["orders"] == 0
    assert "durability_warning" in data


def test_schema_migration_is_idempotent():
    from db_admin import apply_schema_migrations

    apply_schema_migrations()
    apply_schema_migrations()
    with connect_db() as conn:
        assert conn.execute("PRAGMA user_version").fetchone()[0] == 3
        rows = conn.execute(
            "SELECT version FROM schema_migrations ORDER BY version"
        ).fetchall()
        assert [row[0] for row in rows] == [1, 2, 3]


def test_newer_schema_version_fails_closed():
    from db_admin import apply_schema_migrations

    with connect_db() as conn:
        conn.execute("PRAGMA user_version = 99")
        conn.commit()
    with pytest.raises(RuntimeError, match="newer than this application supports"):
        apply_schema_migrations()
    with connect_db() as conn:
        conn.execute("PRAGMA user_version = 3")
        conn.commit()
