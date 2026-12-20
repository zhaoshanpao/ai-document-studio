"""Self-service product checkout records with manual payment verification.

No personal QR-code notifications are read. Only an administrator who has
independently verified the actual incoming payment can mark an order paid.
"""
import hashlib
import os
import secrets
import sqlite3
from datetime import datetime, timezone
from typing import Literal

from fastapi import APIRouter, Header, HTTPException
from fastapi.responses import HTMLResponse, Response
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
        conn.execute("""
            CREATE TABLE IF NOT EXISTS product_generation_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_no TEXT NOT NULL,
                product TEXT NOT NULL,
                title TEXT NOT NULL,
                output_blob BLOB NOT NULL,
                output_filename TEXT NOT NULL,
                output_mime TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
        """)
        conn.execute("""
            CREATE INDEX IF NOT EXISTS idx_product_generation_order
            ON product_generation_history(order_no, created_at)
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


def record_product_generation(product: str, token: str, title: str, filename: str, mime: str, blob: bytes):
    """Persist a successful generated artifact against its paid product order."""
    digest = token_hash(token)
    with connect_db() as conn:
        row = conn.execute(
            "SELECT order_no FROM product_payment_orders WHERE customer_token_hash=? AND product=?",
            (digest, product),
        ).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="关联产品订单不存在")
        conn.execute(
            """INSERT INTO product_generation_history
               (order_no, product, title, output_blob, output_filename, output_mime, created_at)
               VALUES (?, ?, ?, ?, ?, ?, ?)""",
            (row["order_no"], product, str(title)[:200], sqlite3.Binary(blob),
             str(filename)[:240], str(mime)[:160],
             datetime.now(timezone.utc).isoformat(timespec="seconds")),
        )
        conn.commit()


@router.get("/api/product-history")
async def list_product_history(x_product_token: str = Header(default="")):
    if not x_product_token:
        raise HTTPException(status_code=401, detail="缺少历史记录查询凭证")
    digest = token_hash(x_product_token)
    with connect_db() as conn:
        rows = conn.execute(
            """SELECT h.id, h.order_no, h.product, h.title, h.output_filename,
                      h.output_mime, h.created_at, p.amount, p.status AS order_status
               FROM product_generation_history h
               JOIN product_payment_orders p ON p.order_no=h.order_no
               WHERE p.customer_token_hash=?
               ORDER BY h.id DESC LIMIT 100""",
            (digest,),
        ).fetchall()
    return {"success": True, "history": [dict(row) for row in rows]}


@router.get("/api/product-history/{history_id}/download")
async def download_product_history(history_id: int, x_product_token: str = Header(default="")):
    if not x_product_token:
        raise HTTPException(status_code=401, detail="缺少历史记录查询凭证")
    digest = token_hash(x_product_token)
    with connect_db() as conn:
        row = conn.execute(
            """SELECT h.output_blob, h.output_filename, h.output_mime
               FROM product_generation_history h
               JOIN product_payment_orders p ON p.order_no=h.order_no
               WHERE h.id=? AND p.customer_token_hash=?""",
            (history_id, digest),
        ).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="历史文件不存在或查询凭证无效")
    from urllib.parse import quote
    return Response(
        content=row["output_blob"],
        media_type=row["output_mime"],
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(row['output_filename'])}",
            "Cache-Control": "no-store",
            "Pragma": "no-cache",
        },
    )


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
<style>body{font-family:Arial,"Microsoft YaHei",sans-serif;background:#f4f6fa;color:#202938;margin:0;padding:24px}main{max-width:900px;margin:auto}.panel,article{background:#fff;padding:18px;border-radius:12px;margin:12px 0}input,select{padding:9px;border:1px solid #ccd3df;border-radius:7px;margin:5px}button{padding:9px 14px;background:#2563eb;color:#fff;border:0;border-radius:7px;cursor:pointer}button:disabled{opacity:.55;cursor:wait}.warn{color:#9a3412}article{display:grid;grid-template-columns:1fr 240px;gap:8px;align-items:center}@media(max-width:700px){article{grid-template-columns:1fr}}</style>
<main><h1>自助产品订单核验</h1><section class="panel">
<label>管理员口令 <input id="token" type="password" autocomplete="current-password"></label>
<button id="loadBtn" type="button">加载订单</button>
<p class="warn">必须先在支付宝/微信收款账户核实真实到账。不要依据用户口头说明或付款截图确认。核验金额必须与订单金额一致。</p>
<div id="msg" role="status">请输入管理员口令后点击“加载订单”。</div>
</section><div id="items"></div></main>
<script>
(function(){
"use strict";
const byId = id => document.getElementById(id);
const button = byId("loadBtn");
const message = byId("msg");
const items = byId("items");
const tokenInput = byId("token");
function escapeText(value){
  return String(value == null ? "" : value).replace(/[&<>"']/g, function(ch){
    return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch];
  });
}
async function loadProductOrders(){
  const token = tokenInput.value.trim();
  if(!token){ message.textContent="请先输入管理员口令。"; tokenInput.focus(); return; }
  button.disabled=true;
  message.textContent="正在连接订单接口…";
  items.textContent="";
  try{
    const response=await fetch("/api/admin/product-orders/pending",{
      method:"GET",headers:{"X-Admin-Token":token},cache:"no-store"
    });
    const data=await response.json();
    if(!response.ok) throw new Error(data.detail || ("HTTP "+response.status));
    const orders=Array.isArray(data.orders)?data.orders:[];
    items.innerHTML=orders.map(function(order){
      const status=({unpaid:"待付款/待核验",paid:"已核验付款",used:"已使用"})[order.status] || order.status;
      let controls="";
      if(order.status==="unpaid"){
        controls='<div><input class="amount" type="number" min="0.01" step="0.01" value="'+Number(order.amount).toFixed(2)+'" aria-label="到账金额">'+
          '<select class="method" aria-label="付款方式"><option value="wechat">微信</option><option value="alipay">支付宝</option><option value="other">其他</option></select>'+
          '<button type="button" data-confirm="'+escapeText(order.order_no)+'">核实到账</button></div>';
      }else{
        controls="<div>此订单无需再次核验</div>";
      }
      return '<article><div><b>'+escapeText(order.order_no)+'</b><br>'+
        escapeText(order.product_name)+' · ¥'+Number(order.amount).toFixed(2)+'<br>'+
        escapeText(order.title)+'<br><b>状态：'+escapeText(status)+'</b><br><small>'+
        escapeText(order.created_at)+'</small></div>'+controls+'</article>';
    }).join("") || '<section class="panel">暂无产品订单。</section>';
    message.textContent="已加载 "+orders.length+" 笔产品订单（包含所有状态）。";
  }catch(error){
    message.textContent="读取失败："+(error && error.message ? error.message : String(error));
  }finally{
    button.disabled=false;
  }
}
async function confirmPaid(orderNo, card){
  const token=tokenInput.value.trim();
  const amount=Number(card.querySelector(".amount").value);
  const method=card.querySelector(".method").value;
  if(!Number.isFinite(amount) || amount<=0){message.textContent="请输入有效到账金额。";return;}
  if(!window.confirm("是否已在收款账户核实订单 "+orderNo+" 实际到账 ¥"+amount.toFixed(2)+"？"))return;
  const confirmButton=card.querySelector("[data-confirm]");
  confirmButton.disabled=true;
  message.textContent="正在提交核验…";
  try{
    const response=await fetch("/api/admin/product-orders/"+encodeURIComponent(orderNo)+"/confirm",{
      method:"POST",
      headers:{"Content-Type":"application/json","X-Admin-Token":token},
      body:JSON.stringify({amount:amount,method:method})
    });
    const data=await response.json();
    if(!response.ok)throw new Error(data.detail || ("HTTP "+response.status));
    message.textContent=data.message || "核验完成。";
    await loadProductOrders();
  }catch(error){
    message.textContent="核验失败："+(error && error.message ? error.message : String(error));
    confirmButton.disabled=false;
  }
}
button.addEventListener("click",loadProductOrders);
items.addEventListener("click",function(event){
  const target=event.target.closest("[data-confirm]");
  if(!target)return;
  const card=target.closest("article");
  if(card)confirmPaid(target.getAttribute("data-confirm"),card);
});
})();
</script></body></html>""")
