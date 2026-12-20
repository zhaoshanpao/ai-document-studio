import os
import sqlite3
import secrets
import hashlib
import math
import zipfile
import time
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import quote
from io import BytesIO

from fastapi import APIRouter, File, Form, Header, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, Response
from starlette.background import BackgroundTask

router = APIRouter()
DB_PATH = os.getenv("ORDERS_DB_PATH", "orders.db")
ADMIN_TOKEN = os.getenv("ADMIN_TOKEN", "")

STATUSES = {"待处理", "处理中", "待交付", "已完成", "已取消"}
_RATE_BUCKETS = {}
_RATE_WINDOW_SECONDS = 600
_RATE_LIMIT = 8
SERVICES = {"Word文档", "PPT制作", "文档排版", "其他需求"}


def max_order_output_bytes():
    try:
        configured = int(os.getenv('ORDER_OUTPUT_MAX_BYTES', str(20 * 1024 * 1024)))
    except (TypeError, ValueError):
        configured = 20 * 1024 * 1024
    return max(1_048_576, min(configured, 50 * 1024 * 1024))


def validate_office_package(blob, kind):
    if not isinstance(blob, bytes) or not blob:
        raise ValueError('文件质检失败：生成文件为空')
    if len(blob) > max_order_output_bytes():
        raise ValueError('文件质检失败：生成文件超过大小限制')
    required = {
        'docx': {'[Content_Types].xml', 'word/document.xml'},
        'pptx': {'[Content_Types].xml', 'ppt/presentation.xml'},
    }.get(kind)
    if not required:
        raise ValueError('不支持的Office文件类型')
    try:
        with zipfile.ZipFile(BytesIO(blob)) as archive:
            if not required.issubset(set(archive.namelist())):
                raise ValueError('文件质检失败：Office文档结构不完整')
            damaged = archive.testzip()
            if damaged:
                raise ValueError('文件质检失败：Office文档数据校验未通过')
    except zipfile.BadZipFile as exc:
        raise ValueError('文件质检失败：生成文件不是有效的Office压缩包') from exc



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
                updated_at TEXT NOT NULL,
                output_blob BLOB,
                output_filename TEXT,
                output_mime TEXT,
                error_message TEXT
            )
        """)
        # Safe schema migration for databases created by earlier V0.6 builds.
        existing = {row["name"] for row in conn.execute("PRAGMA table_info(orders)")}
        for column, definition in {
            "output_blob": "BLOB",
            "output_filename": "TEXT",
            "output_mime": "TEXT",
            "error_message": "TEXT",
            "customer_token_hash": "TEXT"
        }.items():
            if column not in existing:
                conn.execute(f"ALTER TABLE orders ADD COLUMN {column} {definition}")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS order_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_no TEXT NOT NULL,
                event_type TEXT NOT NULL,
                detail TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_order_events_order_no ON order_events(order_no, id)")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS ai_usage_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                provider TEXT NOT NULL,
                model TEXT NOT NULL,
                status TEXT NOT NULL,
                prompt_tokens INTEGER,
                completion_tokens INTEGER,
                total_tokens INTEGER,
                usage_source TEXT NOT NULL,
                duration_ms INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_ai_usage_created_at ON ai_usage_events(created_at, id)")
        conn.commit()


init_db()



def _safe_token_count(value):
    if isinstance(value, bool):
        return None
    try:
        number = int(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if number >= 0 else None


def record_ai_usage(provider, model, status, usage=None, duration_ms=0):
    """Persist token telemetry only; never store prompts, outputs, keys, or guessed costs."""
    usage = usage if isinstance(usage, dict) else {}
    prompt_tokens = _safe_token_count(usage.get("prompt_tokens"))
    completion_tokens = _safe_token_count(usage.get("completion_tokens"))
    total_tokens = _safe_token_count(usage.get("total_tokens"))
    if total_tokens is None and prompt_tokens is not None and completion_tokens is not None:
        total_tokens = prompt_tokens + completion_tokens
    usage_source = "provider_response" if any(
        value is not None for value in (prompt_tokens, completion_tokens, total_tokens)
    ) else "missing"
    duration = _safe_token_count(duration_ms) or 0
    with connect_db() as conn:
        conn.execute(
            """INSERT INTO ai_usage_events
               (provider, model, status, prompt_tokens, completion_tokens,
                total_tokens, usage_source, duration_ms, created_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                str(provider)[:120], str(model)[:160], str(status)[:30],
                prompt_tokens, completion_tokens, total_tokens, usage_source,
                duration, datetime.now(timezone.utc).isoformat(timespec="seconds"),
            ),
        )
        conn.commit()

def record_order_event(order_no, event_type, detail=""):
    """Append a minimal audit event; never store customer credentials or secrets."""
    with connect_db() as conn:
        conn.execute(
            "INSERT INTO order_events (order_no, event_type, detail, created_at) VALUES (?, ?, ?, ?)",
            (order_no, event_type, detail[:200], datetime.now(timezone.utc).isoformat(timespec="seconds"))
        )
        conn.commit()


def backup_max_bytes():
    try:
        configured = int(os.getenv("ORDERS_BACKUP_MAX_BYTES", "26214400"))
    except (TypeError, ValueError):
        configured = 26214400
    return max(1_048_576, min(configured, 104_857_600))


@router.get("/api/admin/backup")
async def download_database_backup(x_admin_token: str = Header(default="")):
    """Create a consistent SQLite snapshot for an authenticated administrator."""
    require_admin(x_admin_token)
    fd, backup_path = tempfile.mkstemp(prefix="ai-document-studio-", suffix=".sqlite3")
    os.close(fd)
    try:
        with connect_db() as source:
            target = sqlite3.connect(backup_path, timeout=20)
            try:
                source.backup(target)
            finally:
                target.close()

        size = os.path.getsize(backup_path)
        if size > backup_max_bytes():
            raise HTTPException(
                status_code=413,
                detail="数据库备份超过当前下载上限，请先调整备份策略或拆分归档。",
            )

        stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
        return FileResponse(
            backup_path,
            media_type="application/vnd.sqlite3",
            filename=f"ai-document-studio-backup-{stamp}.sqlite3",
            headers={"Cache-Control": "no-store", "Pragma": "no-cache"},
            background=BackgroundTask(os.unlink, backup_path),
        )
    except Exception:
        if os.path.exists(backup_path):
            os.unlink(backup_path)
        raise



def backup_verify_max_bytes():
    try:
        configured = int(os.getenv("ORDERS_BACKUP_VERIFY_MAX_BYTES", str(100 * 1024 * 1024)))
    except (TypeError, ValueError):
        configured = 100 * 1024 * 1024
    return max(1_048_576, min(configured, 200 * 1024 * 1024))


@router.post("/api/admin/backup/verify")
async def verify_database_backup(
    file: UploadFile = File(...),
    x_admin_token: str = Header(default=""),
):
    """Validate an uploaded SQLite backup without importing or modifying live data."""
    require_admin(x_admin_token)
    fd, backup_path = tempfile.mkstemp(prefix="ai-document-studio-verify-", suffix=".sqlite3")
    os.close(fd)
    total = 0
    try:
        with open(backup_path, "wb") as target:
            while True:
                chunk = await file.read(1024 * 1024)
                if not chunk:
                    break
                total += len(chunk)
                if total > backup_verify_max_bytes():
                    raise HTTPException(status_code=413, detail="备份文件超过验证大小上限")
                target.write(chunk)
        if total == 0:
            raise HTTPException(status_code=400, detail="备份文件为空")

        uri = Path(backup_path).resolve().as_uri() + "?mode=ro"
        try:
            with sqlite3.connect(uri, uri=True, timeout=10) as check:
                check.execute("PRAGMA query_only=ON")
                integrity = check.execute("PRAGMA integrity_check").fetchone()[0]
                if integrity != "ok":
                    raise HTTPException(status_code=400, detail="SQLite完整性检查未通过")
                tables = {
                    row[0] for row in check.execute(
                        "SELECT name FROM sqlite_master WHERE type='table'"
                    ).fetchall()
                }
                required_tables = {
                    "orders", "order_events", "ai_usage_events", "schema_migrations"
                }
                if not required_tables.issubset(tables):
                    raise HTTPException(
                        status_code=400,
                        detail="备份缺少订单、审计、AI用量或结构迁移数据表",
                    )

                required_columns_by_table = {
                    "orders": {
                        "order_no", "customer_name", "status", "created_at",
                        "output_blob", "output_filename", "output_mime",
                        "customer_token_hash",
                    },
                    "order_events": {"order_no", "event_type", "detail", "created_at"},
                    "ai_usage_events": {
                        "provider", "model", "status", "prompt_tokens",
                        "completion_tokens", "total_tokens", "usage_source",
                        "duration_ms", "created_at",
                    },
                    "schema_migrations": {"version", "description", "applied_at"},
                }
                for table_name, required_columns in required_columns_by_table.items():
                    actual_columns = {
                        row[1] for row in check.execute(
                            f"PRAGMA table_info({table_name})"
                        ).fetchall()
                    }
                    if not required_columns.issubset(actual_columns):
                        raise HTTPException(
                            status_code=400,
                            detail=f"备份数据表结构不完整：{table_name}",
                        )

                schema_version = int(check.execute("PRAGMA user_version").fetchone()[0])
                if schema_version < 1:
                    raise HTTPException(
                        status_code=400,
                        detail="备份缺少有效的数据库结构版本标记",
                    )
                order_count = check.execute("SELECT COUNT(*) FROM orders").fetchone()[0]
                event_count = check.execute("SELECT COUNT(*) FROM order_events").fetchone()[0]
                usage_count = check.execute("SELECT COUNT(*) FROM ai_usage_events").fetchone()[0]
                output_count = check.execute(
                    "SELECT COUNT(*) FROM orders WHERE output_blob IS NOT NULL"
                ).fetchone()[0]
        except sqlite3.DatabaseError as exc:
            raise HTTPException(status_code=400, detail="文件不是可读取的SQLite数据库备份") from exc

        return {
            "success": True,
            "valid": True,
            "size_bytes": total,
            "integrity_check": integrity,
            "orders_count": order_count,
            "order_events_count": event_count,
            "ai_usage_events_count": usage_count,
            "orders_with_output_files_count": output_count,
            "schema_version": schema_version,
            "restore_performed": False,
            "message": "备份结构与完整性检查通过；本接口只验证，不会覆盖或导入当前数据库。",
        }
    finally:
        await file.close()
        if os.path.exists(backup_path):
            os.unlink(backup_path)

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
    item["has_output"] = bool(item.pop("output_blob", None))
    item.pop("output_mime", None)
    item["net_profit"] = round(
        float(item["revenue"]) - float(item["api_cost"]) - float(item["labor_cost"]),
        4
    )
    return item


@router.post("/api/orders")
async def create_order(
    request: Request,
    customer_name: str = Form(...),
    contact: str = Form(...),
    service_type: str = Form(...),
    title: str = Form(...),
    requirements: str = Form(...)
):
    now_epoch = time.time()
    client_ip = request.client.host if request and request.client else "unknown"
    bucket = [t for t in _RATE_BUCKETS.get(client_ip, []) if now_epoch - t < _RATE_WINDOW_SECONDS]
    if len(bucket) >= _RATE_LIMIT:
        raise HTTPException(status_code=429, detail="提交过于频繁，请稍后再试")
    bucket.append(now_epoch)
    _RATE_BUCKETS[client_ip] = bucket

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

    customer_token = secrets.token_urlsafe(32)
    token_hash = hashlib.sha256(customer_token.encode("utf-8")).hexdigest()

    with connect_db() as conn:
        conn.execute("""
            INSERT INTO orders (
                order_no, customer_name, contact, service_type, title,
                requirements, status, created_at, updated_at, customer_token_hash
            ) VALUES (?, ?, ?, ?, ?, ?, '待处理', ?, ?, ?)
        """, (
            order_no, customer_name, contact, service_type, title,
            requirements, now, now, token_hash
        ))
        conn.commit()

    record_order_event(order_no, "order_created", "客户提交新订单")

    return {
        "success": True,
        "order_no": order_no,
        "customer_token": customer_token,
        "message": "需求已提交。请同时保存订单编号和查询凭证；查询凭证仅显示这一次，丢失后无法恢复。"
    }


@router.get("/api/orders/{order_no}")
async def customer_order_status(order_no: str, response: Response, x_customer_token: str = Header(default="")):
    response.headers["Cache-Control"] = "no-store"
    response.headers["Pragma"] = "no-cache"
    supplied = x_customer_token
    if not supplied:
        raise HTTPException(status_code=401, detail="请提供订单查询凭证")
    supplied_hash = hashlib.sha256(supplied.encode("utf-8")).hexdigest()
    with connect_db() as conn:
        row = conn.execute(
            """SELECT order_no, service_type, title, status, payment_status, created_at, updated_at,
                      output_blob, customer_token_hash
               FROM orders WHERE order_no=?""", (order_no,)
        ).fetchone()
    if not row or not row["customer_token_hash"] or not secrets.compare_digest(supplied_hash, row["customer_token_hash"]):
        raise HTTPException(status_code=404, detail="订单不存在或查询凭证无效")
    return {"success": True, "order_no": row["order_no"], "service_type": row["service_type"],
            "title": row["title"], "status": row["status"], "payment_status": row["payment_status"], "created_at": row["created_at"],
            "updated_at": row["updated_at"], "delivery_available": row["status"] == "已完成" and bool(row["output_blob"])}


@router.get("/api/orders/{order_no}/download")
async def customer_download_order(order_no: str, x_customer_token: str = Header(default="")):
    supplied = x_customer_token
    if not supplied:
        raise HTTPException(status_code=401, detail="请提供订单查询凭证")
    supplied_hash = hashlib.sha256(supplied.encode("utf-8")).hexdigest()
    with connect_db() as conn:
        row = conn.execute(
            """SELECT status, output_blob, output_filename, output_mime, customer_token_hash
               FROM orders WHERE order_no=?""", (order_no,)
        ).fetchone()
    if not row or not row["customer_token_hash"] or not secrets.compare_digest(supplied_hash, row["customer_token_hash"]):
        raise HTTPException(status_code=404, detail="订单不存在或查询凭证无效")
    if row["status"] != "已完成" or not row["output_blob"]:
        raise HTTPException(status_code=409, detail="订单尚未完成交付")
    filename = row["output_filename"] or "交付文件.docx"
    return Response(content=row["output_blob"], media_type=row["output_mime"] or "application/octet-stream",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}", "Cache-Control": "no-store", "Pragma": "no-cache"})


@router.get("/api/admin/metrics")
async def admin_metrics(x_admin_token: str = Header(default="")):
    require_admin(x_admin_token)
    with connect_db() as conn:
        totals = conn.execute("""
            SELECT COUNT(*) AS orders_total,
                   COALESCE(SUM(revenue), 0) AS revenue,
                   COALESCE(SUM(api_cost), 0) AS api_cost,
                   COALESCE(SUM(labor_cost), 0) AS labor_cost
            FROM orders
        """).fetchone()
        grouped = conn.execute(
            "SELECT status, COUNT(*) AS count FROM orders GROUP BY status"
        ).fetchall()
    revenue = float(totals["revenue"])
    api_cost = float(totals["api_cost"])
    labor_cost = float(totals["labor_cost"])
    return {
        "success": True,
        "orders_total": int(totals["orders_total"]),
        "status_counts": {row["status"]: int(row["count"]) for row in grouped},
        "revenue_recorded": round(revenue, 4),
        "api_cost_recorded": round(api_cost, 4),
        "labor_cost_recorded": round(labor_cost, 4),
        "net_profit_recorded": round(revenue - api_cost - labor_cost, 4),
        "note": "仅汇总后台手动录入的金额，不代表已核验的实际收款或服务商账单。",
    }




@router.get("/api/admin/ai-usage")
async def admin_ai_usage(x_admin_token: str = Header(default="")):
    require_admin(x_admin_token)
    with connect_db() as conn:
        totals = conn.execute("""
            SELECT COUNT(*) AS requests_total,
                   SUM(CASE WHEN status='success' THEN 1 ELSE 0 END) AS successful_requests,
                   SUM(CASE WHEN status!='success' THEN 1 ELSE 0 END) AS failed_requests,
                   COALESCE(SUM(prompt_tokens), 0) AS prompt_tokens,
                   COALESCE(SUM(completion_tokens), 0) AS completion_tokens,
                   COALESCE(SUM(total_tokens), 0) AS total_tokens,
                   SUM(CASE WHEN usage_source='missing' THEN 1 ELSE 0 END) AS missing_usage
            FROM ai_usage_events
        """).fetchone()
        recent = conn.execute("""
            SELECT provider, model, status, prompt_tokens, completion_tokens,
                   total_tokens, usage_source, duration_ms, created_at
            FROM ai_usage_events ORDER BY id DESC LIMIT 20
        """).fetchall()
    return {
        "success": True,
        "requests_total": int(totals["requests_total"] or 0),
        "successful_requests": int(totals["successful_requests"] or 0),
        "failed_requests": int(totals["failed_requests"] or 0),
        "prompt_tokens": int(totals["prompt_tokens"] or 0),
        "completion_tokens": int(totals["completion_tokens"] or 0),
        "total_tokens": int(totals["total_tokens"] or 0),
        "missing_usage": int(totals["missing_usage"] or 0),
        "cost_amount": None,
        "cost_note": "未配置并核验服务商价格表，因此不估算费用；Token统计不等于账单金额。",
        "recent": [dict(row) for row in recent],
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


@router.get("/api/admin/orders/{order_no}/events")
async def list_order_events(order_no: str, x_admin_token: str = Header(default="")):
    require_admin(x_admin_token)
    with connect_db() as conn:
        exists = conn.execute("SELECT 1 FROM orders WHERE order_no=?", (order_no,)).fetchone()
        if not exists:
            raise HTTPException(status_code=404, detail="订单不存在")
        rows = conn.execute(
            "SELECT event_type, detail, created_at FROM order_events WHERE order_no=? ORDER BY id ASC",
            (order_no,)
        ).fetchall()
    return {"success": True, "events": [dict(row) for row in rows]}


@router.post("/api/admin/orders/{order_no}/generate")
async def generate_order_draft(
    order_no: str,
    x_admin_token: str = Header(default="")
):
    require_admin(x_admin_token)

    with connect_db() as conn:
        order = conn.execute(
            "SELECT * FROM orders WHERE order_no=?", (order_no,)
        ).fetchone()
        if not order:
            raise HTTPException(status_code=404, detail="订单不存在")
        if order["status"] == "已取消":
            raise HTTPException(status_code=400, detail="已取消订单不能生成")
        cursor = conn.execute(
            """UPDATE orders
               SET status='处理中', error_message=NULL, updated_at=?
               WHERE order_no=? AND status != '处理中'""",
            (datetime.now(timezone.utc).isoformat(timespec="seconds"), order_no)
        )
        conn.commit()
        # The conditional update makes this guard atomic across concurrent requests.
        if cursor.rowcount == 0:
            raise HTTPException(status_code=409, detail="该订单正在生成中，请勿重复触发。")

    record_order_event(order_no, "generation_started", "管理员触发AI初稿生成")

    try:
        # Lazy import avoids a circular import: main.py mounts this router.
        from main import ask_ai, generate_docx, generate_pptx
        from docx import Document
        from pptx import Presentation
        from io import BytesIO
        from urllib.parse import quote

        prompt = f"""
你是专业的中文数字文档制作人员。请根据客户订单制作可以直接使用的完整初稿。
服务类型：{order['service_type']}
文档/演示主题：{order['title']}
客户具体要求：
{order['requirements']}

要求：
1. 直接输出最终内容，不要写创作过程、免责声明或对客户的解释。
2. 内容结构清晰、逻辑严谨、表达专业。
3. 不得虚构客户未提供的个人经历、实验数据、调查结果、参考文献或事实。
4. 缺少真实数据时，用明确的待补充提示，不要编造。
5. 如果是PPT，按适合演示的结构组织内容，标题简洁、每部分重点明确。
"""
        draft = await ask_ai(prompt)
        if not draft or not draft.strip():
            raise ValueError("AI未生成有效内容")

        title = order["title"][:100]
        if order["service_type"] == "PPT制作":
            generated = await generate_pptx(title=title, content=draft, style="商务风")
            blob = generated.body
            mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            filename = title + ".pptx"
            validate_office_package(blob, "pptx")
            presentation = Presentation(BytesIO(blob))
            if len(presentation.slides) < 2:
                raise ValueError("PPT质检失败：至少需要封面和一页内容")
            if not any(
                shape.has_text_frame and shape.text.strip()
                for index, slide in enumerate(presentation.slides)
                if index > 0
                for shape in slide.shapes
            ):
                raise ValueError("PPT质检失败：内容页没有可见文本")
        else:
            generated = await generate_docx(title=title, content=draft)
            blob = generated.body
            mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            filename = title + ".docx"
            validate_office_package(blob, "docx")
            document = Document(BytesIO(blob))
            body_text = " ".join(
                paragraph.text.strip()
                for paragraph in document.paragraphs[1:]
                if paragraph.text.strip()
            )
            table_text = " ".join(
                cell.text.strip()
                for table in document.tables
                for row in table.rows
                for cell in row.cells
                if cell.text.strip()
            )
            if not (body_text or table_text):
                raise ValueError("Word质检失败：标题之外没有正文内容")

        now = datetime.now(timezone.utc).isoformat(timespec="seconds")
        with connect_db() as conn:
            conn.execute("""
                UPDATE orders
                SET status='待交付', output_blob=?, output_filename=?,
                    output_mime=?, error_message=NULL, updated_at=?
                WHERE order_no=?
            """, (blob, filename, mime, now, order_no))
            conn.commit()

        record_order_event(order_no, "generation_ready", "AI初稿生成并通过基础文件完整性检查，等待人工审核")

        return {
            "success": True,
            "order_no": order_no,
            "status": "待交付",
            "filename": filename,
            "message": "AI初稿已生成并通过基础文件完整性检查，请人工审核后再交付。API实际成本尚未自动读取，请勿将估算值当作实际成本。"
        }
    except Exception as exc:
        now = datetime.now(timezone.utc).isoformat(timespec="seconds")
        with connect_db() as conn:
            conn.execute(
                "UPDATE orders SET status='待处理', error_message=?, updated_at=? WHERE order_no=?",
                (str(exc)[:500], now, order_no)
            )
            conn.commit()
        record_order_event(order_no, "generation_failed", "AI初稿生成失败，订单已退回待处理")
        raise HTTPException(status_code=502, detail="自动生成失败，订单已退回待处理状态，请检查AI服务配置后重试。")


@router.get("/api/admin/orders/{order_no}/download")
async def download_order_draft(
    order_no: str,
    x_admin_token: str = Header(default="")
):
    require_admin(x_admin_token)
    with connect_db() as conn:
        row = conn.execute(
            "SELECT output_blob, output_filename, output_mime FROM orders WHERE order_no=?",
            (order_no,)
        ).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="订单不存在")
    if not row["output_blob"]:
        raise HTTPException(status_code=404, detail="该订单尚无生成文件")
    filename = row["output_filename"] or "订单初稿.docx"
    return Response(
        content=row["output_blob"],
        media_type=row["output_mime"] or "application/octet-stream",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}",
            "Cache-Control": "no-store",
            "Pragma": "no-cache",
        },
    )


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
    if not all(math.isfinite(value) for value in (revenue, api_cost, labor_cost)):
        raise HTTPException(status_code=400, detail="金额必须是有效的有限数值")
    if min(revenue, api_cost, labor_cost) < 0:
        raise HTTPException(status_code=400, detail="金额不能为负数")
    if max(revenue, api_cost, labor_cost) > 10000000:
        raise HTTPException(status_code=400, detail="金额超出允许范围")

    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    with connect_db() as conn:
        current = conn.execute(
            "SELECT status, output_blob FROM orders WHERE order_no=?",
            (order_no,),
        ).fetchone()
        if not current:
            raise HTTPException(status_code=404, detail="订单不存在")
        if status in {"待交付", "已完成"} and not current["output_blob"]:
            raise HTTPException(
                status_code=409,
                detail="订单尚无已生成文件，不能进入待交付或已完成状态。",
            )
        cursor = conn.execute("""
            UPDATE orders
            SET status=?, revenue=?, api_cost=?, labor_cost=?, updated_at=?
            WHERE order_no=?
        """, (status, revenue, api_cost, labor_cost, now, order_no))
        conn.commit()
        if cursor.rowcount == 0:
            raise HTTPException(status_code=404, detail="订单不存在")

    record_order_event(order_no, "admin_updated", f"管理员将订单状态更新为：{status}")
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
<button onclick="downloadBackup()">下载数据库备份</button>
<label>验证已有备份 <input id="backupFile" type="file" accept=".sqlite,.sqlite3,.db,application/octet-stream"></label>
<button onclick="verifyBackup()">验证备份完整性</button>
<div id="msg" class="message">订单后台仅供管理员使用。</div>
</div>
<div class="panel"><h2>经营概览</h2><div id="metrics">登录后显示统计数据。金额仅统计后台手动录入值。</div><button onclick="loadMetrics()">刷新经营数据</button></div>
<div class="panel"><h2>AI用量统计</h2><div id="aiUsage">登录后显示Token用量。</div><button onclick="loadAIUsage()">刷新AI用量</button><div class="scroll"><table><thead><tr><th>时间</th><th>服务商</th><th>模型</th><th>状态</th><th>Prompt</th><th>Completion</th><th>总Token</th><th>耗时</th></tr></thead><tbody id="aiUsageRecent"><tr><td colspan="8">暂无记录</td></tr></tbody></table></div></div>
<div class="panel"><div class="scroll"><table>
<thead><tr><th>订单编号/时间</th><th>客户/联系方式</th><th>服务与需求</th><th>状态</th><th>收入</th><th>API成本</th><th>人工成本</th><th>净收益</th><th>操作</th></tr></thead>
<tbody id="rows"><tr><td colspan="9">请先登录</td></tr></tbody>
</table></div></div>
</main>
<script>
function esc(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
async function loadMetrics(){
 const token=document.getElementById('token').value;
 const box=document.getElementById('metrics');
 try{
  const r=await fetch('/api/admin/metrics',{headers:{'X-Admin-Token':token}});
  const d=await r.json();if(!r.ok)throw new Error(d.detail||'读取统计失败');
  box.textContent='订单 '+d.orders_total+' 单 | 收入记录 ¥'+Number(d.revenue_recorded).toFixed(2)
   +' | API成本 ¥'+Number(d.api_cost_recorded).toFixed(4)
   +' | 人工成本 ¥'+Number(d.labor_cost_recorded).toFixed(2)
   +' | 账面净额 ¥'+Number(d.net_profit_recorded).toFixed(2)
   +'。'+d.note;
 }catch(e){box.textContent='统计读取失败：'+e.message;}
}
async function loadAIUsage(){
 const token=document.getElementById('token').value;
 const box=document.getElementById('aiUsage');
 try{
  const r=await fetch('/api/admin/ai-usage',{headers:{'X-Admin-Token':token}});
  const d=await r.json();if(!r.ok)throw new Error(d.detail||'读取AI用量失败');
  box.textContent='调用 '+d.requests_total+' 次（成功 '+d.successful_requests+' / 失败 '+d.failed_requests+'）'
   +' | Prompt Tokens '+d.prompt_tokens+' | Completion Tokens '+d.completion_tokens
   +' | 总 Tokens '+d.total_tokens+' | 未返回用量 '+d.missing_usage+' 次。'+d.cost_note;
  document.getElementById('aiUsageRecent').innerHTML=(d.recent||[]).map(x=>'<tr><td>'+esc(x.created_at)+'</td><td>'+esc(x.provider)+'</td><td>'+esc(x.model)+'</td><td>'+esc(x.status)+'</td><td>'+esc(x.prompt_tokens??'—')+'</td><td>'+esc(x.completion_tokens??'—')+'</td><td>'+esc(x.total_tokens??'—')+'</td><td>'+esc(x.duration_ms)+' ms</td></tr>').join('')||'<tr><td colspan="8">暂无记录</td></tr>';
 }catch(e){box.textContent='AI用量读取失败：'+e.message;}
}
async function downloadBackup(){
 const token=document.getElementById('token').value;
 const msg=document.getElementById('msg');msg.textContent='正在创建数据库备份…';
 try{
  const r=await fetch('/api/admin/backup',{headers:{'X-Admin-Token':token}});
  if(!r.ok){const d=await r.json();throw new Error(d.detail||'备份下载失败');}
  const blob=await r.blob(), url=URL.createObjectURL(blob), a=document.createElement('a');
  a.href=url;a.download='ai-document-studio-backup.sqlite3';
  document.body.appendChild(a);a.click();a.remove();URL.revokeObjectURL(url);
  msg.textContent='备份已下载。请加密保存，不要上传到公开网盘或Git仓库。';
 }catch(e){msg.textContent='备份失败：'+e.message;}
}
async function verifyBackup(){
 const token=document.getElementById('token').value;
 const input=document.getElementById('backupFile');
 const msg=document.getElementById('msg');
 if(!input.files||!input.files[0]){msg.textContent='请先选择本地SQLite备份文件。';return;}
 const form=new FormData();form.append('file',input.files[0]);
 msg.textContent='正在验证备份，请稍候…';
 try{
  const r=await fetch('/api/admin/backup/verify',{method:'POST',headers:{'X-Admin-Token':token},body:form});
  const d=await r.json();if(!r.ok)throw new Error(d.detail||'验证失败');
  msg.textContent='验证通过：'+d.orders_count+'条订单、'+d.order_events_count+'条审计事件、'+d.ai_usage_events_count+'条AI用量记录、'+d.orders_with_output_files_count+'个交付文件；数据库结构版本='+d.schema_version+'；完整性检查='+d.integrity_check+'。仅验证，未执行恢复。';
 }catch(e){msg.textContent='备份验证失败：'+e.message;}
}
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
  <td><button onclick="saveOrder('${esc(o.order_no)}')">保存</button>
  <button onclick="generateDraft('${esc(o.order_no)}')">AI生成初稿</button>
  <button onclick="showEvents('${esc(o.order_no)}')">审计记录</button>
  ${o.has_output ? '<button onclick="downloadDraft(\''+esc(o.order_no)+'\')">下载初稿</button>' : ''}</td></tr>`).join('')||'<tr><td colspan="9">目前还没有订单</td></tr>';
  msg.textContent='已加载 '+d.orders.length+' 条订单。';
  loadMetrics();
  loadAIUsage();
 }catch(e){msg.textContent='失败：'+e.message;}
}
async function generateDraft(no){
 const token=document.getElementById('token').value;
 const msg=document.getElementById('msg');msg.textContent='AI正在制作订单 '+no+'，请稍候…';
 try{
  const r=await fetch('/api/admin/orders/'+encodeURIComponent(no)+'/generate',{method:'POST',headers:{'X-Admin-Token':token}});
  const d=await r.json();if(!r.ok)throw new Error(d.detail||'生成失败');
  msg.textContent=d.message;loadOrders();
 }catch(e){msg.textContent='生成失败：'+e.message;loadOrders();}
}
async function downloadDraft(no){
 const token=document.getElementById('token').value;
 const r=await fetch('/api/admin/orders/'+encodeURIComponent(no)+'/download',{headers:{'X-Admin-Token':token}});
 if(!r.ok){const d=await r.json();document.getElementById('msg').textContent=d.detail||'下载失败';return;}
 const blob=await r.blob(), url=URL.createObjectURL(blob), a=document.createElement('a');
 a.href=url;a.download=no+'-draft';document.body.appendChild(a);a.click();a.remove();URL.revokeObjectURL(url);
}
async function showEvents(no){
 const token=document.getElementById('token').value;
 const msg=document.getElementById('msg');
 try{
  const r=await fetch('/api/admin/orders/'+encodeURIComponent(no)+'/events',{headers:{'X-Admin-Token':token,'Cache-Control':'no-store'}});
  const d=await r.json();if(!r.ok)throw new Error(d.detail||'读取审计记录失败');
  const events=d.events||[];
  msg.textContent=events.length
   ? '订单 '+no+' 的操作记录：\\n'+events.map(e=>e.created_at+' | '+e.event_type+' | '+e.detail).join('\\n')
   : '订单 '+no+' 暂无审计记录。';
 }catch(e){msg.textContent='读取审计记录失败：'+e.message;}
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
