"""Manual payment verification and idempotent paid-order fulfillment queue.

This module does not display personal QR codes, read payment notifications, or
treat customer-uploaded screenshots as proof of payment. An administrator must
verify the actual credit in the receiving account before confirming an order.
"""
from datetime import datetime, timezone
from typing import Literal

from fastapi import APIRouter, Header, HTTPException
from pydantic import BaseModel, Field

from orders import connect_db, record_order_event, require_admin
from task_queue import enqueue_task

router = APIRouter()


class ConfirmPaymentRequest(BaseModel):
    amount: float = Field(gt=0, le=99999.99)
    method: Literal["alipay", "wechat", "other"]
    reference: str | None = Field(default=None, max_length=80)


@router.get("/api/admin/payments/pending")
async def pending_payment_orders(x_admin_token: str = Header(default="")):
    require_admin(x_admin_token)
    with connect_db() as conn:
        rows = conn.execute(
            """SELECT order_no, customer_name, contact, service_type, title,
                      status, payment_status, created_at
               FROM orders WHERE payment_status='unpaid'
               ORDER BY created_at ASC LIMIT 200"""
        ).fetchall()
    return {"success": True, "orders": [dict(row) for row in rows]}


@router.post("/api/admin/orders/{order_no}/confirm-payment")
async def confirm_order_payment(
    order_no: str,
    body: ConfirmPaymentRequest,
    x_admin_token: str = Header(default=""),
):
    """Record a payment only after the operator independently verifies bank/app credit."""
    require_admin(x_admin_token)
    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    reference = (body.reference or "").strip()[:80] or None

    with connect_db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        order = conn.execute(
            "SELECT order_no, status, payment_status FROM orders WHERE order_no=?",
            (order_no,),
        ).fetchone()
        if order is None:
            conn.rollback()
            raise HTTPException(status_code=404, detail="订单不存在")
        if order["status"] == "已取消":
            conn.rollback()
            raise HTTPException(status_code=409, detail="已取消订单不能确认付款")
        if order["payment_status"] != "confirmed":
            conn.execute(
                """UPDATE orders
                   SET payment_status='confirmed', payment_amount=?, revenue=?, payment_method=?,
                       payment_reference=?, payment_confirmed_at=?, updated_at=?
                   WHERE order_no=? AND payment_status='unpaid'""",
                (round(body.amount, 2), round(body.amount, 2), body.method, reference, now, now, order_no),
            )
            conn.execute(
                """INSERT INTO order_events (order_no, event_type, detail, created_at)
                   VALUES (?, 'payment_manually_verified', ?, ?)""",
                (order_no, f"管理员核实实际到账；方式={body.method}；金额={body.amount:.2f}", now),
            )
        conn.commit()

    # The unique key makes retries safe if the request is repeated.
    try:
        task = enqueue_task(
            "generate_paid_order",
            {"order_no": order_no},
            f"paid-order:{order_no}",
            max_attempts=2,
        )
    except ValueError as exc:
        raise HTTPException(status_code=503, detail="自动交付任务暂时无法入队") from exc

    return {
        "success": True,
        "order_no": order_no,
        "payment_status": "confirmed",
        "task_id": task["task_id"],
        "task_status": task["status"],
        "message": "已记录人工核实的到账信息；自动制作任务已入队。当前不代表客户文件已交付。",
    }
