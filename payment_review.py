"""Manual payment verification and idempotent paid-order fulfillment queue.

This module does not display personal QR codes, read payment notifications, or
treat customer-uploaded screenshots as proof of payment. An administrator must
verify the actual credit in the receiving account before confirming an order.
"""
from datetime import datetime, timezone
from typing import Literal

from fastapi import APIRouter, Header, HTTPException
from fastapi.responses import HTMLResponse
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


@router.get('/payments/admin', response_class=HTMLResponse)
async def payment_admin_page():
    return HTMLResponse('''<!doctype html><html lang="zh-CN"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>付款核验与自动制作</title>
<style>body{font-family:Arial,"Microsoft YaHei",sans-serif;background:#f4f6fa;color:#202938;margin:0;padding:24px}main{max-width:900px;margin:24px auto}.panel,article{background:#fff;padding:20px;border-radius:12px;margin-bottom:14px}input,select{padding:10px;border:1px solid #ccd3df;border-radius:7px;margin:5px}button{padding:9px 14px;background:#2563eb;color:white;border:0;border-radius:7px;cursor:pointer}button:disabled{opacity:.5}small{color:#64748b}.warn{color:#9a3412}article{display:grid;grid-template-columns:1fr 130px 130px auto;gap:8px;align-items:center}@media(max-width:700px){article{grid-template-columns:1fr}}</style>
<main><h1>付款核验与自动制作</h1><div class="panel"><label>管理员口令 <input id="token" type="password" autocomplete="current-password"></label><button onclick="load()">加载待核验订单</button><p class="warn">请先在支付宝/微信中核实真实到账。此页面不会读取个人收款码通知，也不接受付款截图作为到账证明。请勿确认未实际到账的订单。</p><div id="msg">仅供管理员使用。</div></div><div id="items"></div></main>
<script>
function esc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
async function load(){const token=document.getElementById('token').value;const msg=document.getElementById('msg');msg.textContent='正在加载…';try{const r=await fetch('/api/admin/payments/pending',{headers:{'X-Admin-Token':token},cache:'no-store'});const d=await r.json();if(!r.ok)throw new Error(d.detail||'读取失败');document.getElementById('items').innerHTML=(d.orders||[]).map(o=>'<article><div><b>'+esc(o.order_no)+'</b><br>'+esc(o.customer_name)+' · '+esc(o.contact)+'<br>'+esc(o.service_type)+'：'+esc(o.title)+'<br><small>'+esc(o.created_at)+'</small></div><input id="amt-'+esc(o.order_no)+'" type="number" min="0.01" step="0.01" placeholder="到账金额"><select id="method-'+esc(o.order_no)+'"><option value="wechat">微信</option><option value="alipay">支付宝</option><option value="other">其他</option></select><button onclick="confirmPaid(\''+esc(o.order_no)+'\')">确认到账并排队</button></article>').join('')||'<div class="panel">暂无待核验订单。</div>';msg.textContent='已加载 '+d.orders.length+' 笔待核验订单。';}catch(e){msg.textContent='加载失败：'+e.message;}}
async function confirmPaid(no){const token=document.getElementById('token').value;const amount=Number(document.getElementById('amt-'+no).value);const method=document.getElementById('method-'+no).value;if(!Number.isFinite(amount)||amount<=0){alert('请输入有效到账金额');return;}if(!confirm('你是否已经在收款账户中核实 '+amount.toFixed(2)+' 元真实到账？'))return;try{const r=await fetch('/api/admin/orders/'+encodeURIComponent(no)+'/confirm-payment',{method:'POST',headers:{'Content-Type':'application/json','X-Admin-Token':token},body:JSON.stringify({amount,method})});const d=await r.json();if(!r.ok)throw new Error(d.detail||'确认失败');document.getElementById('msg').textContent=d.message+' 任务ID：'+d.task_id+'；状态：'+d.task_status;load();}catch(e){document.getElementById('msg').textContent='确认失败：'+e.message;}}
</script></main></html>''')
