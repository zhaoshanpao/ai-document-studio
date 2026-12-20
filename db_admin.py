"""SQLite schema versioning and safe administrator diagnostics."""
import os
import sqlite3
from datetime import datetime, timezone
from pathlib import Path

from fastapi import APIRouter, Header, HTTPException

from orders import DB_PATH, connect_db, require_admin

router = APIRouter()
CURRENT_SCHEMA_VERSION = 3


def apply_schema_migrations():
    """Apply additive, idempotent schema migrations."""
    with connect_db() as conn:
        version = int(conn.execute("PRAGMA user_version").fetchone()[0])
        if version > CURRENT_SCHEMA_VERSION:
            raise RuntimeError(
                f"Database schema version {version} is newer than this application "
                f"supports ({CURRENT_SCHEMA_VERSION})."
            )
        conn.execute("""
            CREATE TABLE IF NOT EXISTS schema_migrations (
                version INTEGER PRIMARY KEY,
                description TEXT NOT NULL,
                applied_at TEXT NOT NULL
            )
        """)
        if version < 1:
            conn.execute(
                "INSERT OR IGNORE INTO schema_migrations "
                "(version, description, applied_at) VALUES (?, ?, ?)",
                (1, "Baseline for existing orders, audit and AI usage schema",
                 datetime.now(timezone.utc).isoformat(timespec="seconds")),
            )
            conn.execute("PRAGMA user_version = 1")
            version = 1
        if version < 2:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS background_tasks (
                    task_id TEXT PRIMARY KEY,
                    task_type TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    status TEXT NOT NULL CHECK(status IN ('queued','running','succeeded','failed')),
                    attempts INTEGER NOT NULL DEFAULT 0,
                    max_attempts INTEGER NOT NULL DEFAULT 3,
                    available_at TEXT NOT NULL,
                    locked_at TEXT,
                    locked_by TEXT,
                    lease_expires_at TEXT,
                    idempotency_key TEXT NOT NULL UNIQUE,
                    last_error TEXT,
                    result_summary TEXT,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
            """)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_background_tasks_ready ON background_tasks(status, available_at, created_at)")
            conn.execute(
                "INSERT OR IGNORE INTO schema_migrations "
                "(version, description, applied_at) VALUES (?, ?, ?)",
                (2, "Add idempotent leased background task queue",
                 datetime.now(timezone.utc).isoformat(timespec="seconds")),
            )
            conn.execute("PRAGMA user_version = 2")
            version = 2
        if version < 3:
            columns = {row["name"] for row in conn.execute("PRAGMA table_info(orders)")}
            additions = {
                "payment_status": "TEXT NOT NULL DEFAULT 'unpaid'",
                "payment_amount": "REAL",
                "payment_method": "TEXT",
                "payment_reference": "TEXT",
                "payment_confirmed_at": "TEXT",
            }
            for name, definition in additions.items():
                if name not in columns:
                    conn.execute(f"ALTER TABLE orders ADD COLUMN {name} {definition}")
            conn.execute(
                "INSERT OR IGNORE INTO schema_migrations "
                "(version, description, applied_at) VALUES (?, ?, ?)",
                (3, "Add manually verified payment records for order fulfillment",
                 datetime.now(timezone.utc).isoformat(timespec="seconds")),
            )
            conn.execute("PRAGMA user_version = 3")
        conn.commit()


def _table_count(conn, table):
    allowed = {"orders", "order_events", "ai_usage_events", "schema_migrations", "background_tasks"}
    if table not in allowed:
        raise ValueError("Unsupported table")
    exists = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)
    ).fetchone()
    if not exists:
        return None
    return int(conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0])


@router.get("/api/admin/db-health")
async def admin_database_health(x_admin_token: str = Header(default="")):
    """Return non-secret SQLite health metadata to an authenticated administrator."""
    require_admin(x_admin_token)
    try:
        path = Path(DB_PATH)
        with connect_db() as conn:
            integrity = conn.execute("PRAGMA quick_check").fetchone()[0]
            schema_version = int(conn.execute("PRAGMA user_version").fetchone()[0])
            journal_mode = conn.execute("PRAGMA journal_mode").fetchone()[0]
            page_count = int(conn.execute("PRAGMA page_count").fetchone()[0])
            page_size = int(conn.execute("PRAGMA page_size").fetchone()[0])
            counts = {
                "orders": _table_count(conn, "orders"),
                "order_events": _table_count(conn, "order_events"),
                "ai_usage_events": _table_count(conn, "ai_usage_events"),
                "background_tasks": _table_count(conn, "background_tasks"),
            }
        size = path.stat().st_size if path.exists() else 0
        return {
            "success": True,
            "backend": "sqlite",
            "integrity_check": integrity,
            "healthy": integrity == "ok",
            "schema_version": schema_version,
            "supported_schema_version": CURRENT_SCHEMA_VERSION,
            "journal_mode": journal_mode,
            "database_size_bytes": size,
            "allocated_pages_bytes": page_count * page_size,
            "record_counts": counts,
            "durability_warning": (
                "SQLite数据库仍位于当前实例文件系统；若该文件系统不是持久化磁盘，"
                "重新部署或实例迁移可能导致数据丢失。"
            ),
            "postgresql_supported": False,
        }
    except (sqlite3.DatabaseError, OSError) as exc:
        raise HTTPException(status_code=503, detail="数据库健康检查失败") from exc


apply_schema_migrations()
