import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
_test_dir = tempfile.TemporaryDirectory()
os.environ["ORDERS_DB_PATH"] = str(Path(_test_dir.name) / "worker-test.sqlite3")
os.environ["ADMIN_TOKEN"] = "worker-test-admin"

from orders import DB_PATH, connect_db
import orders
orders.DB_PATH = os.environ["ORDERS_DB_PATH"]

from db_admin import apply_schema_migrations
from task_queue import enqueue_task
from worker import run_once, handle_marketing_draft, handle_market_research


def setup_module():
    apply_schema_migrations()


def setup_function():
    with connect_db() as conn:
        conn.execute("DELETE FROM background_tasks")
        conn.commit()


def test_marketing_handler_creates_review_only_draft():
    draft = handle_marketing_draft({"service": "Word/PPT", "audience": "学生"})
    assert "需人工审核" in draft
    assert "学生" in draft


def test_market_research_does_not_claim_live_facts():
    brief = handle_market_research({"topic": "文档服务"})
    assert "待验证事项" in brief
    assert "未取得证据前" in brief


def test_worker_processes_task_and_persists_summary():
    task = enqueue_task("draft_marketing_post", {"service": "Word文档"}, "worker-test-1")
    assert run_once("test-worker") is True
    with connect_db() as conn:
        row = conn.execute(
            "SELECT status, result_summary FROM background_tasks WHERE task_id=?",
            (task["task_id"],),
        ).fetchone()
    assert row["status"] == "succeeded"
    assert "需人工审核" in row["result_summary"]


def test_worker_returns_false_when_queue_empty():
    assert run_once("empty-worker") is False
