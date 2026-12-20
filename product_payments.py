"""Self-service product checkout records with manual payment verification.

No personal QR-code notifications are read. Only an administrator who has
independently verified the actual incoming payment can mark an order paid.
"""
import hashlib
import secrets
from datetime import datetime, timezone
from typing import Literal

from fastapi import APIRouter, Header, HTTPException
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
        "message": "订单已创建。请按网站公布的收款方式付款，并保留订单号；到账由管理员人工核验。",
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
               FROM product_payment_orders WHERE status='unpaid'
               ORDER BY created_at ASC LIMIT 200"""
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
