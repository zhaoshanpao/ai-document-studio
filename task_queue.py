"""Small SQLite-backed task queue primitives for controlled background work.

This queue is a development foundation, not a production durability guarantee:
it inherits the durability and single-database limits of the configured SQLite
file. External side effects (publishing, messaging, payments) are deliberately
not supported task types.
"""
import json
import re
import uuid
from datetime import datetime, timedelta, timezone

from orders import connect_db

ALLOWED_TASK_TYPES = {
    "market_research",
    "draft_marketing_post",
    "daily_metrics_summary",
    "process_order_draft",
}
MAX_PAYLOAD_BYTES = 16 * 1024
DEFAULT_LEASE_SECONDS = 180
_SECRET_KEY = re.compile(r"(token|secret|password|api.?key|credential|authorization)", re.I)


def _now():
    return datetime.now(timezone.utc)


def _iso(value):
    return value.astimezone(timezone.utc).isoformat(timespec="seconds")


def _validate_payload(task_type, payload):
    if task_type not in ALLOWED_TASK_TYPES:
        raise ValueError("Unsupported task type")
    if not isinstance(payload, dict):
        raise ValueError("Task payload must be a JSON object")

    def inspect(value):
        if isinstance(value, dict):
            for key, child in value.items():
                if _SECRET_KEY.search(str(key)):
                    raise ValueError("Secret-like fields are not allowed in task payloads")
                inspect(child)
        elif isinstance(value, list):
            for child in value:
                inspect(child)

    inspect(payload)
    encoded = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    if len(encoded.encode("utf-8")) > MAX_PAYLOAD_BYTES:
        raise ValueError("Task payload is too large")
    return encoded


def enqueue_task(task_type, payload, idempotency_key, max_attempts=3, available_at=None):
    """Create one queued task; duplicate idempotency keys return the existing task."""
    encoded = _validate_payload(task_type, payload)
    if not isinstance(idempotency_key, str) or not idempotency_key.strip() or len(idempotency_key) > 160:
        raise ValueError("A valid idempotency key is required")
    if isinstance(max_attempts, bool) or not isinstance(max_attempts, int) or not 1 <= max_attempts <= 8:
        raise ValueError("max_attempts must be between 1 and 8")
    now = _now()
    scheduled = available_at or now
    if scheduled.tzinfo is None:
        raise ValueError("available_at must be timezone-aware")
    task_id = uuid.uuid4().hex
    with connect_db() as conn:
        conn.execute(
            """INSERT OR IGNORE INTO background_tasks
               (task_id, task_type, payload_json, status, attempts, max_attempts,
                available_at, idempotency_key, created_at, updated_at)
               VALUES (?, ?, ?, 'queued', 0, ?, ?, ?, ?, ?)""",
            (task_id, task_type, encoded, max_attempts, _iso(scheduled),
             idempotency_key.strip(), _iso(now), _iso(now)),
        )
        row = conn.execute(
            "SELECT * FROM background_tasks WHERE idempotency_key=?",
            (idempotency_key.strip(),),
        ).fetchone()
    return _public_task(row)


def _public_task(row):
    if row is None:
        return None
    item = dict(row)
    item["payload"] = json.loads(item.pop("payload_json"))
    return item


def claim_task(worker_id, lease_seconds=DEFAULT_LEASE_SECONDS):
    """Atomically claim one due task, recovering expired leases first."""
    if not isinstance(worker_id, str) or not worker_id.strip() or len(worker_id) > 120:
        raise ValueError("A valid worker_id is required")
    if isinstance(lease_seconds, bool) or not isinstance(lease_seconds, int) or not 30 <= lease_seconds <= 900:
        raise ValueError("lease_seconds must be between 30 and 900")
    now = _now()
    now_s = _iso(now)
    lease_until = _iso(now + timedelta(seconds=lease_seconds))
    with connect_db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        # Expired jobs are retried only within their configured attempt budget.
        conn.execute(
            """UPDATE background_tasks
               SET status=CASE WHEN attempts >= max_attempts THEN 'failed' ELSE 'queued' END,
                   locked_at=NULL, locked_by=NULL,
                   available_at=?, last_error=COALESCE(last_error, 'Worker lease expired'),
                   updated_at=?
               WHERE status='running' AND locked_at <= ?""",
            (now_s, now_s, _iso(now - timedelta(seconds=lease_seconds))),
        )
        row = conn.execute(
            """SELECT task_id FROM background_tasks
               WHERE status='queued' AND available_at <= ?
               ORDER BY available_at, created_at LIMIT 1""",
            (now_s,),
        ).fetchone()
        if row is None:
            conn.commit()
            return None
        changed = conn.execute(
            """UPDATE background_tasks
               SET status='running', attempts=attempts+1, locked_at=?,
                   locked_by=?, lease_expires_at=?, updated_at=?
               WHERE task_id=? AND status='queued'""",
            (now_s, worker_id.strip(), lease_until, now_s, row["task_id"]),
        ).rowcount
        if changed != 1:
            conn.rollback()
            return None
        claimed = conn.execute(
            "SELECT * FROM background_tasks WHERE task_id=?", (row["task_id"],)
        ).fetchone()
        conn.commit()
    return _public_task(claimed)


def complete_task(task_id, worker_id, result_summary=""):
    """Mark a leased task successful; summaries are short and contain no payload."""
    summary = str(result_summary)[:500]
    now_s = _iso(_now())
    with connect_db() as conn:
        changed = conn.execute(
            """UPDATE background_tasks
               SET status='succeeded', result_summary=?, locked_at=NULL,
                   locked_by=NULL, lease_expires_at=NULL, updated_at=?
               WHERE task_id=? AND status='running' AND locked_by=?""",
            (summary, now_s, task_id, worker_id),
        ).rowcount
        conn.commit()
    return changed == 1


def fail_task(task_id, worker_id, error_code="task_failed"):
    """Retry with bounded exponential backoff, then stop after max_attempts."""
    safe_error = re.sub(r"[^a-zA-Z0-9_.-]", "_", str(error_code))[:80] or "task_failed"
    now = _now()
    with connect_db() as conn:
        row = conn.execute(
            """SELECT attempts, max_attempts FROM background_tasks
               WHERE task_id=? AND status='running' AND locked_by=?""",
            (task_id, worker_id),
        ).fetchone()
        if row is None:
            return False
        terminal = row["attempts"] >= row["max_attempts"]
        delay = min(3600, 30 * (2 ** max(0, row["attempts"] - 1)))
        available = _iso(now + timedelta(seconds=delay))
        conn.execute(
            """UPDATE background_tasks
               SET status=?, available_at=?, last_error=?, locked_at=NULL,
                   locked_by=NULL, lease_expires_at=NULL, updated_at=?
               WHERE task_id=? AND status='running' AND locked_by=?""",
            ("failed" if terminal else "queued", available, safe_error,
             _iso(now), task_id, worker_id),
        )
        conn.commit()
    return True
