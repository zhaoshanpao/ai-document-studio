"""Self-service product checkout records with manual payment verification.

No personal QR-code notifications are read. Only an administrator who has
independently verified the actual incoming payment can mark an order paid.
"""
import hashlib
import os
import secrets
from datetime import datetime, timezone
from typing import Literal

from fastapi import APIRouter, Header, HTTPException
from fastapi.responses import HTMLResponse
from pydantic import BaseModel, Field

from orders import connect_db, require_admin

router = APIRouter()

PRODUCTS = {
    "article": ("AI文章生成", 0.10),
    "word": ("Word专业文档", 2.90),
    "ppt": ("PPT演示制作", 9.90),
}


def init_product_payment_db():
    with connect_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS product_payment_orders (
                order_no TEXT PRIMARY KEY,
                product TEXT NOT NULL,
                product_name TEXT NOT NULL,
                amount REAL NOT NULL,
                title TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'unpaid',
                customer_token_hash TEXT NOT NULL,
                payment_method TEXT,
                payment_reference TEXT,
                confirmed_at TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)
        conn.execute("""
            CREATE INDEX IF NOT EXISTS idx_product_payment_status
            ON product_payment_orders(status, created_at)
        """)
        conn.commit()


init_product_payment_db()


class CreateProductOrder(BaseModel):
    product: Literal["article", "word", "ppt"]
    title: str = Field(min_length=1, max_length=200)


class ConfirmProductPayment(BaseModel):
    amount: float = Field(gt=0, le=99999.99)
    method: Literal["alipay", "wechat", "other"]
    reference: str | None = Field(default=None, max_length=80)


def token_hash(token: str) -> str:
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def require_paid_product(product: str, token: str):
    """Validate a paid, unused product order before a billable operation."""
    if not token:
        raise HTTPException(status_code=402, detail="请先创建产品订单并完成付款核验")
    digest = token_hash(token)
    with connect_db() as conn:
        row = conn.execute(
            """SELECT order_no, product, amount, status
               FROM product_payment_orders
               WHERE customer_token_hash=? AND product=?""",
            (digest, product),
        ).fetchone()
    if not row:
        raise HTTPException(status_code=403, detail="产品订单凭证无效")
    if row["status"] == "used":
        raise HTTPException(status_code=409, detail="该订单已使用，请创建新订单")
    if row["status"] != "paid":
        raise HTTPException(status_code=402, detail="订单尚未核验到账，请付款后查询状态")
    return dict(row)


def mark_product_order_used(product: str, token: str):
    """Consume a paid order only after the protected operation succeeds."""
    if not token:
        return
    with connect_db() as conn:
        conn.execute(
            """UPDATE product_payment_orders SET status='used', updated_at=?
               WHERE customer_token_hash=? AND product=? AND status='paid'""",
            (datetime.now(timezone.utc).isoformat(timespec="seconds"), token_hash(token), product),
        )
        conn.commit()


def require_customer_order(order_no: str, token: str):
    if not token:
        raise HTTPException(status_code=401, detail="缺少订单查询凭证")
    with connect_db() as conn:
        row = conn.execute(
            "SELECT order_no, product, amount, status, customer_token_hash FROM product_payment_orders WHERE order_no=?",
            (order_no,),
        ).fetchone()
    if not row or not secrets.compare_digest(token_hash(token), row["customer_token_hash"]):
        raise HTTPException(status_code=404, detail="订单不存在或查询凭证无效")
    if row["status"] != "paid":
        raise HTTPException(status_code=402, detail="该产品订单尚未完成到账核验")
    return dict(row)


@router.post("/api/product-orders")
async def create_product_order(body: CreateProductOrder):
    product_name, amount = PRODUCTS[body.product]
    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    order_no = "ADS-P-" + datetime.now().strftime("%Y%m%d%H%M%S") + "-" + secrets.token_hex(3).upper()
    token = secrets.token_urlsafe(32)
    with connect_db() as conn:
        conn.execute(
            """INSERT INTO product_payment_orders
               (order_no, product, product_name, amount, title, status,
                customer_token_hash, created_at, updated_at)
               VALUES (?, ?, ?, ?, ?, 'unpaid', ?, ?, ?)""",
            (order_no, body.product, product_name, amount, body.title.strip(),
             token_hash(token), now, now),
        )
        conn.commit()
    return {
        "success": True,
        "order_no": order_no,
        "customer_token": token,
        "product": body.product,
        "product_name": product_name,
        "amount": amount,
        "status": "unpaid",
        "payment_instructions": os.getenv(
            "PRODUCT_PAYMENT_INSTRUCTIONS",
            "网站暂未配置收款说明，请联系管理员获取官方付款方式。请勿向陌生个人账户转账。",
        ),
        "payment_qr_url": os.getenv("PRODUCT_PAYMENT_QR_URL", "").strip(),
        "message": "订单已创建。请按页面展示的收款方式付款，并保留订单号；到账由管理员人工核验。",
    }


@router.get("/api/product-orders/{order_no}")
async def product_order_status(order_no: str, x_product_token: str = Header(default="")):
    if not x_product_token:
        raise HTTPException(status_code=401, detail="请提供订单查询凭证")
    with connect_db() as conn:
        row = conn.execute(
            """SELECT order_no, product, product_name, amount, title, status,
                      payment_method, payment_reference, confirmed_at, created_at
               FROM product_payment_orders WHERE order_no=?""",
            (order_no,),
        ).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="订单不存在")
    with connect_db() as conn:
        auth = conn.execute(
            "SELECT customer_token_hash FROM product_payment_orders WHERE order_no=?",
            (order_no,),
        ).fetchone()
    if not secrets.compare_digest(token_hash(x_product_token), auth["customer_token_hash"]):
        raise HTTPException(status_code=404, detail="订单不存在或查询凭证无效")
    return {"success": True, **dict(row)}


@router.get("/api/admin/product-orders/pending")
async def pending_product_orders(x_admin_token: str = Header(default="")):
    require_admin(x_admin_token)
    with connect_db() as conn:
        rows = conn.execute(
            """SELECT order_no, product, product_name, amount, title, status, created_at
               FROM product_payment_orders
               ORDER BY created_at DESC LIMIT 200"""
        ).fetchall()
    return {"success": True, "orders": [dict(row) for row in rows]}


@router.post("/api/admin/product-orders/{order_no}/confirm")
async def confirm_product_payment(
    order_no: str,
    body: ConfirmProductPayment,
    x_admin_token: str = Header(default=""),
):
    require_admin(x_admin_token)
    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    reference = (body.reference or "").strip()[:80] or None
    with connect_db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        row = conn.execute(
            "SELECT amount, status FROM product_payment_orders WHERE order_no=?",
            (order_no,),
        ).fetchone()
        if row is None:
            conn.rollback()
            raise HTTPException(status_code=404, detail="订单不存在")
        if abs(float(row["amount"]) - float(body.amount)) > 0.001:
            conn.rollback()
            raise HTTPException(status_code=409, detail="核验金额与订单金额不一致")
        if row["status"] == "paid":
            conn.commit()
            return {"success": True, "order_no": order_no, "status": "paid", "message": "该订单此前已核验，无需重复操作。"}
        conn.execute(
            """UPDATE product_payment_orders
               SET status='paid', payment_method=?, payment_reference=?,
                   confirmed_at=?, updated_at=?
               WHERE order_no=? AND status='unpaid'""",
            (body.method, reference, now, now, order_no),
        )
        conn.commit()
    return {
        "success": True,
        "order_no": order_no,
        "status": "paid",
        "message": "已记录人工核实的真实到账。客户可凭订单号和查询凭证使用对应产品。",
    }


@router.get("/payments/products/admin")
async def product_payment_admin_page():
    return HTMLResponse("""<!doctype html><html lang="zh-CN"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>自助产品订单核验</title>
<style>body{font-family:Arial,"Microsoft YaHei",sans-serif;background:#f4f6fa;color:#202938;margin:0;padding:24px}main{max-width:900px;margin:auto}.panel,article{background:#fff;padding:18px;border-radius:12px;margin:12px 0}input,select{padding:9px;border:1px solid #ccd3df;border-radius:7px;margin:5px}button{padding:9px 14px;background:#2563eb;color:#fff;border:0;border-radius:7px;cursor:pointer}.warn{color:#9a3412}article{display:grid;grid-template-columns:1fr 110px 120px auto;gap:8px;align-items:center}@media(max-width:700px){article{grid-template-columns:1fr}}</style>
<main><h1>自助产品订单核验</h1><section class="panel"><label>管理员口令 <input id="token" type="password" autocomplete="current-password"></label><button id="loadBtn" type="button" onclick="loadProductOrders()">加载订单</button><p class="warn">必须先在支付宝/微信收款账户核实真实到账。不要依据用户口头说明或付款截图确认。核验金额必须与订单金额一致。</p><div id="msg">仅管理员可用。</div></section><div id="items"></div></main>
<script>
function esc(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
async function loadProductOrders(){const btn=document.getElementById("loadBtn"),token=document.getElementById("token").value,msg=document.getElementById("msg");msg.textContent="正在连接订单接口…";if(btn)btn.disabled=true;try{const r=await fetch("/api/admin/product-orders/pending",{headers:{"X-Admin-Token":token},cache:"no-store"}),d=await r.json();if(!r.ok)throw new Error(d.detail||"读取失败");document.getElementById("items").innerHTML=(d.orders||[]).map(o=>'<article><div><b>'+esc(o.order_no)+'</b><br>'+esc(o.product_name)+' · ¥'+Number(o.amount).toFixed(2)+'<br>'+esc(o.title)+'<br><b>状态：'+esc(({unpaid:"待付款/待核验",paid:"已核验付款",used:"已使用"}[o.status]||o.status))+'</b><br><small>'+esc(o.created_at)+'</small></div>'+(o.status==="unpaid"?'<div><input id="amt-'+esc(o.order_no)+'" type="number" min="0.01" step="0.01" value="'+Number(o.amount).toFixed(2)+'"><select id="method-'+esc(o.order_no)+'"><option value="wechat">微信</option><option value="alipay">支付宝</option><option value="other">其他</option></select><button onclick="confirmPaid(\''+esc(o.order_no)+'\')">核实到账</button></div>':'<div class="checkout-muted">此订单无需再次核验</div>')+'</article>').join("")||'<section class="panel">暂无产品订单。</section>';msg.textContent="已加载 "+d.orders.length+" 笔产品订单（包含所有状态）。";}catch(e){msg.textContent="读取失败："+e.message;}finally{if(btn)btn.disabled=false;}}
async function confirmPaid(no){const token=document.getElementById("token").value,amount=Number(document.getElementById("amt-"+no).value),method=document.getElementById("method-"+no).value;if(!confirm("是否已在收款账户核实订单 "+no+" 实际到账 ¥"+amount.toFixed(2)+"？"))return;try{const r=await fetch("/api/admin/product-orders/"+encodeURIComponent(no)+"/confirm",{method:"POST",headers:{"Content-Type":"application/json","X-Admin-Token":token},body:JSON.stringify({amount,method})}),d=await r.json();if(!r.ok)throw new Error(d.detail||"确认失败");document.getElementById("msg").textContent=d.message;loadProductOrders();}catch(e){document.getElementById("msg").textContent="确认失败："+e.message;}}
</script></main>""")
