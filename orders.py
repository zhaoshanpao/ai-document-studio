import os
import sqlite3
import secrets
from datetime import datetime, timezone
from pathlib import Path

from fastapi import APIRouter, Form, Header, HTTPException
from fastapi.responses import HTMLResponse

router = APIRouter()
DB_PATH = os.getenv("ORDERS_DB_PATH", "orders.db")
ADMIN_TOKEN = os.getenv("ADMIN_TOKEN", "")

STATUSES = {"待处理", "处理中", "待交付", "已完成", "已取消"}
SERVICES = {"Word文档", "PPT制作", "文档排版", "其他需求"}


def connect_db():
    path = Path(DB_PATH)
    if str(path.parent) not in ("", "."):
        path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=20)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with connect_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_no TEXT UNIQUE NOT NULL,
                customer_name TEXT NOT NULL,
                contact TEXT NOT NULL,
                service_type TEXT NOT NULL,
                title TEXT NOT NULL,
                requirements TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT '待处理',
                revenue REAL NOT NULL DEFAULT 0,
                api_cost REAL NOT NULL DEFAULT 0,
                labor_cost REAL NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)
        conn.commit()


init_db()


def require_admin(token):
    if not ADMIN_TOKEN:
        raise HTTPException(
            status_code=503,
            detail="后台尚未配置ADMIN_TOKEN，请先在Render环境变量中设置。"
        )
    if not token or not secrets.compare_digest(token, ADMIN_TOKEN):
        raise HTTPException(status_code=401, detail="后台访问口令错误")


def row_to_dict(row):
    item = dict(row)
    item["net_profit"] = round(
        float(item["revenue"]) - float(item["api_cost"]) - float(item["labor_cost"]),
        4
    )
    return item


@router.post("/api/orders")
async def create_order(
    customer_name: str = Form(...),
    contact: str = Form(...),
    service_type: str = Form(...),
    title: str = Form(...),
    requirements: str = Form(...)
):
    customer_name = customer_name.strip()
    contact = contact.strip()
    title = title.strip()
    requirements = requirements.strip()

    if not customer_name or len(customer_name) > 60:
        raise HTTPException(status_code=400, detail="请填写有效称呼（最多60字）")
    if not contact or len(contact) > 120:
        raise HTTPException(status_code=400, detail="请填写有效联系方式（最多120字）")
    if service_type not in SERVICES:
        raise HTTPException(status_code=400, detail="请选择有效的服务类型")
    if not title or len(title) > 200:
        raise HTTPException(status_code=400, detail="标题不能为空且不能超过200字")
    if not requirements or len(requirements) > 12000:
        raise HTTPException(status_code=400, detail="需求不能为空且不能超过12000字")

    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    order_no = "ADS-" + datetime.now().strftime("%Y%m%d") + "-" + secrets.token_hex(3).upper()

    with connect_db() as conn:
        conn.execute("""
            INSERT INTO orders (
                order_no, customer_name, contact, service_type, title,
                requirements, status, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, '待处理', ?, ?)
        """, (
            order_no, customer_name, contact, service_type, title,
            requirements, now, now
        ))
        conn.commit()

    return {
        "success": True,
        "order_no": order_no,
        "message": "需求已提交，请保存订单编号以便后续查询。"
    }


@router.get("/api/admin/orders")
async def list_orders(
    x_admin_token: str = Header(default="")
):
    require_admin(x_admin_token)
    with connect_db() as conn:
        rows = conn.execute(
            "SELECT * FROM orders ORDER BY id DESC LIMIT 300"
        ).fetchall()
    return {"success": True, "orders": [row_to_dict(row) for row in rows]}


@router.post("/api/admin/orders/{order_no}/update")
async def update_order(
    order_no: str,
    status: str = Form(...),
    revenue: float = Form(0),
    api_cost: float = Form(0),
    labor_cost: float = Form(0),
    x_admin_token: str = Header(default="")
):
    require_admin(x_admin_token)
    if status not in STATUSES:
        raise HTTPException(status_code=400, detail="无效的订单状态")
    if min(revenue, api_cost, labor_cost) < 0:
        raise HTTPException(status_code=400, detail="金额不能为负数")
    if max(revenue, api_cost, labor_cost) > 10000000:
        raise HTTPException(status_code=400, detail="金额超出允许范围")

    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    with connect_db() as conn:
        cursor = conn.execute("""
            UPDATE orders
            SET status=?, revenue=?, api_cost=?, labor_cost=?, updated_at=?
            WHERE order_no=?
        """, (status, revenue, api_cost, labor_cost, now, order_no))
        conn.commit()
        if cursor.rowcount == 0:
            raise HTTPException(status_code=404, detail="订单不存在")

    return {"success": True, "message": "订单已更新"}


@router.get("/orders/admin", response_class=HTMLResponse)
async def admin_page():
    return HTMLResponse("""
<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>AI文档工作室 - 订单后台</title>
<style>
body{font-family:Arial,"Microsoft YaHei",sans-serif;background:#f4f6fa;color:#202938;margin:0;padding:24px}
main{max-width:1200px;margin:auto}.panel{background:white;padding:20px;border-radius:12px;margin-bottom:18px}
input,select{padding:9px;border:1px solid #ccd3df;border-radius:7px;margin:5px}
button{padding:9px 14px;background:#2563eb;color:white;border:0;border-radius:7px;cursor:pointer}
table{width:100%;border-collapse:collapse;background:white}th,td{padding:10px;border-bottom:1px solid #e5e7eb;text-align:left;vertical-align:top}
small{color:#64748b}.scroll{overflow-x:auto}.message{margin:10px 0;color:#2563eb}
</style></head>
<body><main>
<h1>订单管理中心</h1>
<div class="panel">
<label>后台口令 <input id="token" type="password" autocomplete="current-password" placeholder="输入Render中设置的ADMIN_TOKEN"></label>
<button onclick="loadOrders()">登录并刷新订单</button>
<div id="msg" class="message">订单后台仅供管理员使用。</div>
</div>
<div class="panel"><div class="scroll"><table>
<thead><tr><th>订单编号/时间</th><th>客户/联系方式</th><th>服务与需求</th><th>状态</th><th>收入</th><th>API成本</th><th>人工成本</th><th>净收益</th><th>操作</th></tr></thead>
<tbody id="rows"><tr><td colspan="9">请先登录</td></tr></tbody>
</table></div></div>
</main>
<script>
function esc(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
async function loadOrders(){
 const token=document.getElementById('token').value;
 const msg=document.getElementById('msg');msg.textContent='正在读取订单…';
 try{
  const r=await fetch('/api/admin/orders',{headers:{'X-Admin-Token':token}});
  const d=await r.json();if(!r.ok)throw new Error(d.detail||'读取失败');
  document.getElementById('rows').innerHTML=d.orders.map(o=>`
  <tr><td><b>${esc(o.order_no)}</b><br><small>${esc(o.created_at)}</small></td>
  <td>${esc(o.customer_name)}<br>${esc(o.contact)}</td>
  <td><b>${esc(o.service_type)}</b><br>${esc(o.title)}<br><small>${esc(o.requirements)}</small></td>
  <td><select id="s-${esc(o.order_no)}">${['待处理','处理中','待交付','已完成','已取消'].map(s=>`<option ${o.status===s?'selected':''}>${s}</option>`).join('')}</select></td>
  <td><input id="r-${esc(o.order_no)}" type="number" min="0" step="0.01" value="${o.revenue}" style="width:75px"></td>
  <td><input id="a-${esc(o.order_no)}" type="number" min="0" step="0.0001" value="${o.api_cost}" style="width:75px"></td>
  <td><input id="l-${esc(o.order_no)}" type="number" min="0" step="0.01" value="${o.labor_cost}" style="width:75px"></td>
  <td>${Number(o.net_profit).toFixed(2)}</td>
  <td><button onclick="saveOrder('${esc(o.order_no)}')">保存</button></td></tr>`).join('')||'<tr><td colspan="9">目前还没有订单</td></tr>';
  msg.textContent='已加载 '+d.orders.length+' 条订单。';
 }catch(e){msg.textContent='失败：'+e.message;}
}
async function saveOrder(no){
 const token=document.getElementById('token').value, f=new FormData();
 f.append('status',document.getElementById('s-'+no).value);
 f.append('revenue',document.getElementById('r-'+no).value);
 f.append('api_cost',document.getElementById('a-'+no).value);
 f.append('labor_cost',document.getElementById('l-'+no).value);
 const r=await fetch('/api/admin/orders/'+encodeURIComponent(no)+'/update',{method:'POST',headers:{'X-Admin-Token':token},body:f});
 const d=await r.json();document.getElementById('msg').textContent=r.ok?'订单 '+no+' 已保存':(d.detail||'保存失败');
 if(r.ok)loadOrders();
}
</script></body></html>
""")
