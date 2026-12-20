"""Safe, opt-in worker for controlled background work."""
import argparse
import asyncio
import json
import os
import signal
import socket
import time

from orders import connect_db
from db_admin import apply_schema_migrations
from task_queue import claim_task, complete_task, fail_task

_STOP = False


def _stop(_signum, _frame):
    global _STOP
    _STOP = True


def _text(value, limit=3000):
    return str(value or "").strip()[:limit]


def handle_market_research(payload):
    topic = _text(payload.get("topic"), 300)
    audience = _text(payload.get("audience", "大学生及小微企业客户"), 200)
    region = _text(payload.get("region", "中国大陆市场"), 200)
    if not topic:
        raise ValueError("topic_required")
    return (
        f"市场调研任务草案：{topic}\n目标客户：{audience}\n目标市场：{region}\n"
        "待验证事项：客户痛点、竞品价格、购买渠道、交付时效、获客成本。\n"
        "证据要求：收集带日期的公开来源、真实访谈或真实询价；"
        "未取得证据前不得填写市场规模、转化率或收入预测。"
    )


def handle_marketing_draft(payload):
    service = _text(payload.get("service", "AI文档制作"), 100)
    audience = _text(payload.get("audience", "大学生"), 100)
    offer = _text(payload.get("offer", "按需求制作Word文档与PPT初稿"), 300)
    price = _text(payload.get("price", "价格按需求确认"), 80)
    platform = _text(payload.get("platform", "小红书/闲鱼"), 80)
    return (
        f"【{platform}发布草稿｜需人工审核】\n"
        f"标题：{audience}需要整理材料？试试{service}\n"
        f"正文：面向{audience}，提供{offer}。\n"
        f"服务说明：{price}；交付内容、修改范围和时间以沟通确认为准。\n"
        "下单前请先确认需求与交付标准。示例内容需根据真实服务能力核实后再发布。\n"
        "标签：#文档整理 #PPT制作 #学习效率"
    )


def handle_daily_metrics(_payload):
    with connect_db() as conn:
        orders = conn.execute("SELECT status, COUNT(*) AS n FROM orders GROUP BY status").fetchall()
        totals = conn.execute(
            "SELECT COUNT(*) AS n, COALESCE(SUM(revenue),0) AS revenue, "
            "COALESCE(SUM(api_cost),0) AS api_cost, "
            "COALESCE(SUM(labor_cost),0) AS labor_cost FROM orders"
        ).fetchone()
        tasks = conn.execute("SELECT status, COUNT(*) AS n FROM background_tasks GROUP BY status").fetchall()
    order_counts = {row["status"]: row["n"] for row in orders}
    task_counts = {row["status"]: row["n"] for row in tasks}
    net = float(totals["revenue"]) - float(totals["api_cost"]) - float(totals["labor_cost"])
    return (
        "经营数据摘要（基于当前数据库，不代表银行到账）：\n"
        + json.dumps({
            "orders_by_status": order_counts,
            "order_count": int(totals["n"]),
            "recorded_revenue": round(float(totals["revenue"]), 2),
            "recorded_api_cost": round(float(totals["api_cost"]), 4),
            "recorded_labor_cost": round(float(totals["labor_cost"]), 2),
            "recorded_net": round(net, 2),
            "tasks_by_status": task_counts,
        }, ensure_ascii=False)
    )


def handle_order_draft(payload):
    order_no = _text(payload.get("order_no"), 80)
    if not order_no:
        raise ValueError("order_no_required")
    with connect_db() as conn:
        row = conn.execute(
            "SELECT order_no, service_type, title, status FROM orders WHERE order_no=?",
            (order_no,),
        ).fetchone()
    if row is None:
        raise ValueError("order_not_found")
    return (
        f"订单 {row['order_no']} 已检查。类型：{row['service_type']}；"
        f"标题：{row['title']}；当前状态：{row['status']}。"
        "本任务只做订单检查，不自动调用AI、不生成交付文件、不向客户发送消息。"
    )


def handle_paid_order_generation(payload):
    order_no = _text(payload.get("order_no"), 80)
    if not order_no:
        raise ValueError("order_no_required")
    with connect_db() as conn:
        row = conn.execute(
            "SELECT payment_status, status FROM orders WHERE order_no=?",
            (order_no,),
        ).fetchone()
    if row is None:
        raise ValueError("order_not_found")
    if row["payment_status"] != "confirmed":
        raise ValueError("payment_not_verified")
    if row["status"] == "已取消":
        raise ValueError("order_cancelled")

    # Reuse the existing, quality-checked document-generation path. This worker
    # only runs after an administrator records independently verified payment.
    from orders import generate_order_draft
    result = asyncio.run(generate_order_draft(order_no, os.getenv("ADMIN_TOKEN", "")))
    if not isinstance(result, dict) or not result.get("success"):
        raise RuntimeError("order_generation_failed")
    return f"订单 {order_no} 已生成文件 {result.get('filename', '')}；状态={result.get('status', '')}。"


HANDLERS = {
    "market_research": handle_market_research,
    "draft_marketing_post": handle_marketing_draft,
    "daily_metrics_summary": handle_daily_metrics,
    "process_order_draft": handle_order_draft,
    "generate_paid_order": handle_paid_order_generation,
}


def run_once(worker_id=None):
    worker_id = worker_id or f"worker-{socket.gethostname()}"[:120]
    task = claim_task(worker_id)
    if task is None:
        return False
    handler = HANDLERS.get(task["task_type"])
    try:
        if handler is None:
            raise ValueError("handler_not_registered")
        result = handler(task["payload"])
        if not complete_task(task["task_id"], worker_id, result):
            raise RuntimeError("task_lease_lost")
    except Exception as exc:
        fail_task(task["task_id"], worker_id, type(exc).__name__.lower())
    return True


def main():
    apply_schema_migrations()
    parser = argparse.ArgumentParser(description="AI Document Studio task worker")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--once", action="store_true", help="process at most one task and exit")
    mode.add_argument("--poll", action="store_true", help="poll until stopped")
    parser.add_argument("--interval", type=float, default=10, help="poll interval in seconds (1-300)")
    parser.add_argument("--worker-id", default=None)
    args = parser.parse_args()
    if not 1 <= args.interval <= 300:
        parser.error("--interval must be between 1 and 300 seconds")
    signal.signal(signal.SIGTERM, _stop)
    signal.signal(signal.SIGINT, _stop)
    worker_id = args.worker_id or f"worker-{socket.gethostname()}"[:120]
    if not args.poll:
        print(json.dumps({"processed": run_once(worker_id)}, ensure_ascii=False))
        return
    while not _STOP:
        if not run_once(worker_id):
            time.sleep(args.interval)


if __name__ == "__main__":
    main()
