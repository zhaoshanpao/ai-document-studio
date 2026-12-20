import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
_test_dir = tempfile.TemporaryDirectory()
os.environ["ADMIN_TOKEN"] = "worker-test-admin"

import orders
_original_db_path = orders.DB_PATH
_worker_db_path = str(Path(_test_dir.name) / "worker-test.sqlite3")

from orders import connect_db
from db_admin import apply_schema_migrations
from task_queue import enqueue_task
from worker import run_once, handle_marketing_draft, handle_market_research, handle_paid_order_generation


def setup_module():
    orders.DB_PATH = _worker_db_path
    orders.init_db()
    apply_schema_migrations()


def teardown_module():
    orders.DB_PATH = _original_db_path
    _test_dir.cleanup()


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


def _insert_order(order_no, payment_status):
    with connect_db() as conn:
        conn.execute(
            "INSERT INTO orders (order_no, customer_name, contact, service_type, title, requirements, status, created_at, updated_at, payment_status) VALUES (?, '测试客户', 'test@example.com', 'Word文档', '测试主题', '测试需求', '待处理', '2026-12-20T00:00:00+00:00', '2026-12-20T00:00:00+00:00', ?)",
            (order_no, payment_status),
        )
        conn.commit()


def test_paid_order_worker_refuses_unverified_payment():
    _insert_order('ADS-UNPAID', 'unpaid')
    import pytest
    with pytest.raises(ValueError, match='payment_not_verified'):
        handle_paid_order_generation({'order_no': 'ADS-UNPAID'})


def test_paid_order_worker_reuses_existing_generation_path(monkeypatch):
    _insert_order('ADS-PAID', 'confirmed')
    import orders
    async def fake_generate(order_no, token):
        assert order_no == 'ADS-PAID'
        assert token == 'worker-test-admin'
        return {'success': True, 'status': '待交付', 'filename': '测试主题.docx'}
    monkeypatch.setattr(orders, 'generate_order_draft', fake_generate, raising=False)
    summary = handle_paid_order_generation({'order_no': 'ADS-PAID'})
    assert '测试主题.docx' in summary
