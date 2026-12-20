"""Authenticated task queue administration endpoints."""
from typing import Any

from fastapi import APIRouter, Header, HTTPException, Query
from pydantic import BaseModel, Field

from orders import connect_db, require_admin
from task_queue import enqueue_task

router = APIRouter()


class EnqueueTaskRequest(BaseModel):
    task_type: str = Field(max_length=80)
    payload: dict[str, Any] = Field(default_factory=dict)
    idempotency_key: str = Field(min_length=1, max_length=160)
    max_attempts: int = Field(default=3, ge=1, le=8)


@router.post("/api/admin/tasks")
async def create_background_task(
    body: EnqueueTaskRequest,
    x_admin_token: str = Header(default=""),
):
    require_admin(x_admin_token)
    try:
        task = enqueue_task(
            body.task_type, body.payload, body.idempotency_key, body.max_attempts
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    return {"success": True, "task": task}


@router.get("/api/admin/tasks")
async def list_background_tasks(
    status: str | None = Query(default=None, pattern="^(queued|running|succeeded|failed)$"),
    limit: int = Query(default=30, ge=1, le=100),
    x_admin_token: str = Header(default=""),
):
    require_admin(x_admin_token)
    with connect_db() as conn:
        if status:
            rows = conn.execute(
                """SELECT task_id, task_type, status, attempts, max_attempts,
                          available_at, locked_at, locked_by, lease_expires_at,
                          idempotency_key, last_error, result_summary, created_at, updated_at
                   FROM background_tasks WHERE status=?
                   ORDER BY created_at DESC LIMIT ?""",
                (status, limit),
            ).fetchall()
        else:
            rows = conn.execute(
                """SELECT task_id, task_type, status, attempts, max_attempts,
                          available_at, locked_at, locked_by, lease_expires_at,
                          idempotency_key, last_error, result_summary, created_at, updated_at
                   FROM background_tasks
                   ORDER BY created_at DESC LIMIT ?""",
                (limit,),
            ).fetchall()
    return {"success": True, "tasks": [dict(row) for row in rows]}
