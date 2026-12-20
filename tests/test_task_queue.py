import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
_test_dir = tempfile.TemporaryDirectory()
os.environ["ADMIN_TOKEN"] = "queue-test-admin"

import orders as orders_module
_original_db_path = orders_module.DB_PATH
_queue_db_path = str(Path(_test_dir.name) / "isolated-queue.sqlite3")

from db_admin import apply_schema_migrations
from orders import connect_db
from task_queue import enqueue_task, claim_task, complete_task, fail_task


def setup_module():
    # Switch databases only while these tests execute. Never mutate the shared
    # application DB_PATH during pytest collection.
    orders_module.DB_PATH = _queue_db_path
    orders_module.init_db()
    apply_schema_migrations()


def teardown_module():
    orders_module.DB_PATH = _original_db_path
    _test_dir.cleanup()


def setup_function():
    with connect_db() as conn:
        conn.execute("DELETE FROM background_tasks")
        conn.commit()


def test_enqueue_is_idempotent_and_payload_is_returned():
    first = enqueue_task("market_research", {"topic": "student document services"}, "same-key")
    second = enqueue_task("market_research", {"topic": "ignored duplicate"}, "same-key")
    assert first["task_id"] == second["task_id"]
    assert second["payload"] == {"topic": "student document services"}
    assert second["status"] == "queued"


def test_rejects_unsupported_tasks_and_secret_fields():
    import pytest
    with pytest.raises(ValueError, match="Unsupported task type"):
        enqueue_task("publish_content", {}, "publish-1")
    paid = enqueue_task("generate_paid_order", {"order_no": "ADS-TEST"}, "paid-order-test")
    assert paid["task_type"] == "generate_paid_order"
    with pytest.raises(ValueError, match="Secret-like"):
        enqueue_task("market_research", {"api_key": "do-not-store"}, "secret-1")


def test_claim_and_complete_require_matching_worker():
    task = enqueue_task("daily_metrics_summary", {"period": "yesterday"}, "metrics-1")
    claimed = claim_task("worker-a")
    assert claimed["task_id"] == task["task_id"]
    assert claimed["status"] == "running"
    assert complete_task(task["task_id"], "worker-b") is False
    assert complete_task(task["task_id"], "worker-a", "summary generated") is True
    with connect_db() as conn:
        row = conn.execute(
            "SELECT status, result_summary FROM background_tasks WHERE task_id=?",
            (task["task_id"],),
        ).fetchone()
    assert row["status"] == "succeeded"
    assert row["result_summary"] == "summary generated"


def test_fail_retries_then_stops_after_attempt_budget():
    task = enqueue_task("draft_marketing_post", {"channel": "draft-only"}, "retry-1", max_attempts=1)
    claimed = claim_task("worker-retry")
    assert claimed["task_id"] == task["task_id"]
    assert fail_task(task["task_id"], "worker-retry", "provider unavailable") is True
    with connect_db() as conn:
        row = conn.execute(
            "SELECT status, last_error FROM background_tasks WHERE task_id=?",
            (task["task_id"],),
        ).fetchone()
    assert row["status"] == "failed"
    assert row["last_error"] == "provider_unavailable"


def test_queue_schema_is_version_three():
    with connect_db() as conn:
        assert conn.execute("PRAGMA user_version").fetchone()[0] == 3
        assert conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='background_tasks'"
        ).fetchone()
