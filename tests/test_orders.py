import os
import sys
import tempfile
import pytest
from pathlib import Path

# Ensure the repository root is importable when pytest collects this file.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

# Isolate the test database before importing the application.
_test_dir = tempfile.TemporaryDirectory()
os.environ["ORDERS_DB_PATH"] = os.path.join(_test_dir.name, "test-orders.db")
os.environ["ADMIN_TOKEN"] = "test-admin-token"
os.environ["PUBLIC_RATE_LIMIT_ENABLED"] = "false"

from fastapi.testclient import TestClient
from main import app

client = TestClient(app)


def test_health_reports_v093():
    response = client.get("/health")
    assert response.status_code == 200
    assert response.json()["status"] == "ok"
    assert response.json()["version"] == "0.9.3"


def test_customer_can_submit_order():
    response = client.post(
        "/api/orders",
        data={
            "customer_name": "测试客户",
            "contact": "test@example.com",
            "service_type": "Word文档",
            "title": "课程报告",
            "requirements": "请整理课程报告结构并生成Word文件。",
        },
    )
    assert response.status_code == 200
    data = response.json()
    assert data["success"] is True
    assert data["order_no"].startswith("ADS-")
    assert "message" in data


def test_admin_endpoint_requires_token():
    response = client.get("/api/admin/orders")
    assert response.status_code == 401


def test_admin_can_list_and_update_order():
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "订单测试",
            "contact": "test@example.com",
            "service_type": "PPT制作",
            "title": "测试PPT",
            "requirements": "制作一份测试演示文稿。",
        },
    ).json()
    order_no = created["order_no"]

    headers = {"X-Admin-Token": "test-admin-token"}
    listed = client.get("/api/admin/orders", headers=headers)
    assert listed.status_code == 200
    assert any(order["order_no"] == order_no for order in listed.json()["orders"])

    blocked = client.post(
        f"/api/admin/orders/{order_no}/update",
        headers=headers,
        data={
            "status": "已完成",
            "revenue": "19.9",
            "api_cost": "0.01",
            "labor_cost": "2",
        },
    )
    assert blocked.status_code == 409

    from orders import connect_db
    with connect_db() as conn:
        conn.execute(
            "UPDATE orders SET output_blob=?, output_filename=?, output_mime=? WHERE order_no=?",
            (b"test-artifact", "test.docx",
             "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
             order_no),
        )
        conn.commit()
    updated = client.post(
        f"/api/admin/orders/{order_no}/update",
        headers=headers,
        data={
            "status": "已完成",
            "revenue": "19.9",
            "api_cost": "0.01",
            "labor_cost": "2",
        },
    )
    assert updated.status_code == 200

    listed_again = client.get("/api/admin/orders", headers=headers).json()
    order = next(item for item in listed_again["orders"] if item["order_no"] == order_no)
    assert order["status"] == "已完成"
    assert abs(order["net_profit"] - 17.89) < 0.0001


def test_rejects_invalid_service_and_negative_cost():
    invalid_order = client.post(
        "/api/orders",
        data={
            "customer_name": "测试",
            "contact": "test@example.com",
            "service_type": "不支持的服务",
            "title": "测试",
            "requirements": "测试需求",
        },
    )
    assert invalid_order.status_code == 400

    created = client.post(
        "/api/orders",
        data={
            "customer_name": "测试",
            "contact": "test@example.com",
            "service_type": "Word文档",
            "title": "测试",
            "requirements": "测试需求",
        },
    ).json()
    bad_update = client.post(
        f"/api/admin/orders/{created['order_no']}/update",
        headers={"X-Admin-Token": "test-admin-token"},
        data={"status": "已完成", "revenue": "10", "api_cost": "-1", "labor_cost": "0"},
    )
    assert bad_update.status_code == 400



def test_admin_can_generate_and_download_word_draft(monkeypatch):
    import main

    async def fake_ai(prompt):
        return "# 测试报告\\n\\n这是用于自动化测试的正文内容。"

    monkeypatch.setattr(main, "ask_ai", fake_ai)

    created = client.post(
        "/api/orders",
        data={
            "customer_name": "生成测试",
            "contact": "test@example.com",
            "service_type": "Word文档",
            "title": "自动化测试报告",
            "requirements": "生成一份简短测试报告。",
        },
    ).json()
    order_no = created["order_no"]
    headers = {"X-Admin-Token": "test-admin-token"}

    generated = client.post(
        f"/api/admin/orders/{order_no}/generate",
        headers=headers,
    )
    assert generated.status_code == 200
    assert generated.json()["status"] == "待交付"

    downloaded = client.get(
        f"/api/admin/orders/{order_no}/download",
        headers=headers,
    )
    assert downloaded.status_code == 200
    assert downloaded.headers["content-type"].startswith(
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    assert downloaded.content[:2] == b"PK"

    listed = client.get("/api/admin/orders", headers=headers).json()
    item = next(x for x in listed["orders"] if x["order_no"] == order_no)
    assert item["has_output"] is True



def test_admin_can_generate_ppt_draft(monkeypatch):
    import main

    calls = {"count": 0}

    async def fake_ai(prompt):
        calls["count"] += 1
        if "严格按照以下JSON格式返回" in prompt:
            return (
                '{"slides":['
                '{"type":"cover","title":"测试演示文稿","subtitle":"自动化测试","points":[]},'
                '{"type":"content","title":"核心内容","points":["要点一","要点二"]},'
                '{"type":"summary","title":"总结","points":["完成测试"]}'
                ']}'
            )
        return "# 测试演示文稿\\n\\n这是PPT生成测试内容。"

    monkeypatch.setattr(main, "ask_ai", fake_ai)

    created = client.post(
        "/api/orders",
        data={
            "customer_name": "PPT生成测试",
            "contact": "test@example.com",
            "service_type": "PPT制作",
            "title": "自动化PPT测试",
            "requirements": "制作三页测试PPT。",
        },
    ).json()
    order_no = created["order_no"]
    headers = {"X-Admin-Token": "test-admin-token"}

    generated = client.post(
        f"/api/admin/orders/{order_no}/generate",
        headers=headers,
    )
    assert generated.status_code == 200
    assert generated.json()["status"] == "待交付"
    assert calls["count"] == 2

    downloaded = client.get(
        f"/api/admin/orders/{order_no}/download",
        headers=headers,
    )
    assert downloaded.status_code == 200
    assert downloaded.content[:2] == b"PK"
    assert "presentation" in downloaded.headers["content-type"]


def test_customer_token_status_and_delivery_gate():
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "客户查询测试",
            "contact": "test@example.com",
            "service_type": "Word文档",
            "title": "交付权限测试",
            "requirements": "验证客户凭证与交付权限。",
        },
    ).json()
    order_no = created["order_no"]
    token = created["customer_token"]
    assert len(token) >= 40

    unauthorized = client.get(f"/api/orders/{order_no}")
    assert unauthorized.status_code == 401
    wrong = client.get(f"/api/orders/{order_no}", headers={"X-Customer-Token": "wrong-token"})
    assert wrong.status_code == 404

    status = client.get(f"/api/orders/{order_no}", headers={"X-Customer-Token": token})
    assert status.status_code == 200
    assert status.json()["delivery_available"] is False

    blocked = client.get(f"/api/orders/{order_no}/download", headers={"X-Customer-Token": token})
    assert blocked.status_code == 409

    # Only an administrator can mark the order complete; delivery then becomes available.
    headers = {"X-Admin-Token": "test-admin-token"}
    admin_update = client.post(
        f"/api/admin/orders/{order_no}/update",
        headers=headers,
        data={"status": "已完成", "revenue": "19.9", "api_cost": "0.01", "labor_cost": "1"},
    )
    assert admin_update.status_code == 409

    # Simulate an approved output artifact, then allow completion.
    from orders import connect_db
    with connect_db() as conn:
        conn.execute(
            "UPDATE orders SET output_blob=?, output_filename=?, output_mime=? WHERE order_no=?",
            (b"PK-test-file", "approved.docx",
             "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
             order_no),
        )
        conn.commit()
    admin_update = client.post(
        f"/api/admin/orders/{order_no}/update",
        headers=headers,
        data={"status": "已完成", "revenue": "19.9", "api_cost": "0.01", "labor_cost": "1"},
    )
    assert admin_update.status_code == 200
    ready = client.get(f"/api/orders/{order_no}", headers={"X-Customer-Token": token})
    assert ready.json()["delivery_available"] is True
    delivered = client.get(f"/api/orders/{order_no}/download", headers={"X-Customer-Token": token})
    assert delivered.status_code == 200
    assert delivered.content == b"PK-test-file"


def test_customer_page_and_query_token_rejected():
    page = client.get("/order-status")
    assert page.status_code == 200
    assert "X-Customer-Token" in page.text
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "安全测试",
            "contact": "safe@example.com",
            "service_type": "Word文档",
            "title": "凭证传输测试",
            "requirements": "验证凭证不能通过URL传输。",
        },
    ).json()
    order_no = created["order_no"]
    token = created["customer_token"]
    # Query-string credentials are intentionally unsupported in V0.8.
    response = client.get(f"/api/orders/{order_no}", params={"token": token})
    assert response.status_code == 401
    header_response = client.get(
        f"/api/orders/{order_no}", headers={"X-Customer-Token": token}
    )
    assert header_response.status_code == 200




def test_public_ai_endpoint_rate_limit_without_calling_ai(monkeypatch):
    from fastapi import FastAPI
    from security import PublicRateLimitMiddleware
    monkeypatch.setenv("PUBLIC_RATE_LIMIT_ENABLED", "true")

    isolated_app = FastAPI()
    isolated_app.add_middleware(PublicRateLimitMiddleware)

    @isolated_app.post("/ai-write")
    async def fake_write():
        return {"success": True}

    isolated_client = TestClient(isolated_app)
    responses = [isolated_client.post("/ai-write") for _ in range(5)]
    assert all(response.status_code == 200 for response in responses)
    limited = isolated_client.post("/ai-write")
    assert limited.status_code == 429
    assert "retry-after" in limited.headers


def test_duplicate_generation_is_blocked_while_order_is_processing():
    import orders
    from orders import connect_db

    # Keep this test independent from the module-level in-memory submit limiter.
    orders._RATE_BUCKETS.clear()
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "并发保护测试",
            "contact": "guard@example.com",
            "service_type": "Word文档",
            "title": "防重复生成",
            "requirements": "验证处理中订单不能重复触发AI生成。",
        },
    ).json()
    order_no = created["order_no"]
    with connect_db() as conn:
        conn.execute(
            "UPDATE orders SET status='处理中' WHERE order_no=?",
            (order_no,),
        )
        conn.commit()

    response = client.post(
        f"/api/admin/orders/{order_no}/generate",
        headers={"X-Admin-Token": "test-admin-token"},
    )
    assert response.status_code == 409
    assert "正在生成中" in response.json()["detail"]



def test_admin_generation_rate_limit_is_shared_across_order_ids(monkeypatch):
    from fastapi import FastAPI
    from security import PublicRateLimitMiddleware

    monkeypatch.setenv("PUBLIC_RATE_LIMIT_ENABLED", "true")
    isolated_app = FastAPI()
    isolated_app.add_middleware(PublicRateLimitMiddleware)

    @isolated_app.post("/api/admin/orders/{order_no}/generate")
    async def fake_generate(order_no: str):
        return {"success": True, "order_no": order_no}

    isolated_client = TestClient(isolated_app)
    first = isolated_client.post("/api/admin/orders/ORDER-1/generate")
    second = isolated_client.post("/api/admin/orders/ORDER-2/generate")
    blocked = isolated_client.post("/api/admin/orders/ORDER-3/generate")

    assert first.status_code == 200
    assert second.status_code == 200
    assert blocked.status_code == 429
    assert "retry-after" in blocked.headers


def test_rate_limiter_prunes_only_expired_buckets():
    from collections import deque
    from fastapi import FastAPI
    from security import PublicRateLimitMiddleware

    middleware = PublicRateLimitMiddleware(FastAPI())
    middleware.buckets[("old", "192.0.2.1")] = deque([100.0])
    middleware.buckets[("recent", "192.0.2.2")] = deque([950.0])

    middleware.prune_stale_buckets(1000.0)

    assert ("old", "192.0.2.1") not in middleware.buckets
    assert list(middleware.buckets[("recent", "192.0.2.2")]) == [950.0]


def test_ai_write_rejects_oversized_input_without_calling_provider():
    response = client.post(
        "/ai-write",
        data={"topic": "主题", "requirements": "要求" * 2001, "length": "1500"},
    )
    assert response.status_code == 400
    assert "2000字" in response.json()["detail"]


def test_docx_generation_rejects_oversized_content():
    response = client.post(
        "/generate-docx",
        data={"title": "测试文档", "content": "正文" * 25001},
    )
    assert response.status_code == 400
    assert "50000字" in response.json()["detail"]


def test_ppt_generation_rejects_oversized_content_before_ai_call():
    response = client.post(
        "/generate-pptx",
        data={"title": "测试PPT", "content": "内容" * 10001, "style": "科技风"},
    )
    assert response.status_code == 400
    assert "20000字" in response.json()["detail"]


def test_order_audit_events_are_admin_only_and_record_lifecycle():
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "审计测试",
            "contact": "audit@example.com",
            "service_type": "Word文档",
            "title": "审计事件测试",
            "requirements": "验证订单创建和后台更新事件。",
        },
    ).json()
    order_no = created["order_no"]

    unauthorized = client.get(f"/api/admin/orders/{order_no}/events")
    assert unauthorized.status_code == 401

    headers = {"X-Admin-Token": "test-admin-token"}
    updated = client.post(
        f"/api/admin/orders/{order_no}/update",
        headers=headers,
        data={"status": "处理中", "revenue": "0", "api_cost": "0", "labor_cost": "0"},
    )
    assert updated.status_code == 200

    events = client.get(f"/api/admin/orders/{order_no}/events", headers=headers)
    assert events.status_code == 200
    event_types = [event["event_type"] for event in events.json()["events"]]
    assert "order_created" in event_types
    assert "admin_updated" in event_types


def test_customer_status_response_is_not_cacheable():
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "缓存头测试",
            "contact": "cache@example.com",
            "service_type": "Word文档",
            "title": "缓存头",
            "requirements": "检查订单查询响应头。",
        },
    ).json()
    response = client.get(
        f"/api/orders/{created['order_no']}",
        headers={"X-Customer-Token": created["customer_token"]},
    )
    assert response.status_code == 200
    assert response.headers["cache-control"] == "no-store"


def test_ai_environment_limits_are_safely_bounded(monkeypatch):
    import main

    monkeypatch.setenv("AI_REQUEST_TIMEOUT", "not-a-number")
    assert main.bounded_int_env("AI_REQUEST_TIMEOUT", 120, 15, 180) == 120
    monkeypatch.setenv("AI_MAX_CONCURRENT_REQUESTS", "99")
    assert main.bounded_int_env("AI_MAX_CONCURRENT_REQUESTS", 2, 1, 4) == 4
    monkeypatch.setenv("AI_MAX_TOKENS", "1")
    assert main.bounded_int_env("AI_MAX_TOKENS", 6000, 256, 6000) == 256



def test_admin_database_backup_is_authenticated_and_valid_sqlite():
    unauthorized = client.get("/api/admin/backup")
    assert unauthorized.status_code == 401

    response = client.get(
        "/api/admin/backup",
        headers={"X-Admin-Token": "test-admin-token"},
    )
    assert response.status_code == 200
    assert response.headers["cache-control"] == "no-store"
    assert response.headers["content-type"] == "application/vnd.sqlite3"

    import sqlite3
    snapshot = sqlite3.connect(":memory:")
    snapshot.deserialize(response.content)
    tables = {
        row[0]
        for row in snapshot.execute(
            "SELECT name FROM sqlite_master WHERE type='table'"
        )
    }
    assert "orders" in tables
    assert "order_events" in tables
    integrity = snapshot.execute("PRAGMA integrity_check").fetchone()[0]
    assert integrity == "ok"
    snapshot.close()


def test_admin_cannot_mark_order_delivered_without_file():
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "状态保护测试",
            "contact": "status@example.com",
            "service_type": "Word文档",
            "title": "状态保护",
            "requirements": "验证无文件订单不能完成。",
        },
    ).json()
    headers = {"X-Admin-Token": "test-admin-token"}
    for target_status in ("待交付", "已完成"):
        response = client.post(
            f"/api/admin/orders/{created['order_no']}/update",
            headers=headers,
            data={"status": target_status, "revenue": "0", "api_cost": "0", "labor_cost": "0"},
        )
        assert response.status_code == 409


def test_admin_rejects_non_finite_financial_values():
    created = client.post(
        "/api/orders",
        data={
            "customer_name": "金额边界测试",
            "contact": "money@example.com",
            "service_type": "Word文档",
            "title": "金额边界",
            "requirements": "验证NaN和无穷大不能写入财务字段。",
        },
    ).json()
    headers = {"X-Admin-Token": "test-admin-token"}
    for amount in ("nan", "inf", "-inf"):
        response = client.post(
            f"/api/admin/orders/{created['order_no']}/update",
            headers=headers,
            data={"status": "待处理", "revenue": amount, "api_cost": "0", "labor_cost": "0"},
        )
        assert response.status_code == 400


def test_office_package_validator_rejects_corrupt_and_oversized_files(monkeypatch):
    import io
    import zipfile
    from orders import validate_office_package

    valid = io.BytesIO()
    with zipfile.ZipFile(valid, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("word/document.xml", "<document/>")
    validate_office_package(valid.getvalue(), "docx")

    with pytest.raises(ValueError):
        validate_office_package(b"not-a-zip", "docx")

    monkeypatch.setenv("ORDER_OUTPUT_MAX_BYTES", "1048576")
    with pytest.raises(ValueError):
        validate_office_package(b"x" * (1024 * 1024 + 1), "docx")


def test_admin_metrics_are_authenticated_and_reflect_recorded_amounts():
    headers = {"X-Admin-Token": "test-admin-token"}
    unauthorized = client.get("/api/admin/metrics")
    assert unauthorized.status_code == 401

    before = client.get("/api/admin/metrics", headers=headers)
    assert before.status_code == 200
    previous = before.json()

    created = client.post(
        "/api/orders",
        data={
            "customer_name": "经营统计测试",
            "contact": "metrics@example.com",
            "service_type": "Word文档",
            "title": "经营统计",
            "requirements": "验证后台经营数据汇总。",
        },
    ).json()
    updated = client.post(
        f"/api/admin/orders/{created['order_no']}/update",
        headers=headers,
        data={"status": "待处理", "revenue": "10", "api_cost": "2", "labor_cost": "3"},
    )
    assert updated.status_code == 200

    after = client.get("/api/admin/metrics", headers=headers)
    assert after.status_code == 200
    current = after.json()
    assert current["orders_total"] == previous["orders_total"] + 1
    assert abs(current["revenue_recorded"] - previous["revenue_recorded"] - 10) < 0.0001
    assert abs(current["api_cost_recorded"] - previous["api_cost_recorded"] - 2) < 0.0001
    assert abs(current["labor_cost_recorded"] - previous["labor_cost_recorded"] - 3) < 0.0001
    assert abs(current["net_profit_recorded"] - previous["net_profit_recorded"] - 5) < 0.0001


def test_admin_page_exposes_backup_and_metrics_controls():
    page = client.get("/orders/admin")
    assert page.status_code == 200
    assert "downloadBackup()" in page.text
    assert "verifyBackup()" in page.text
    assert "loadMetrics()" in page.text
    assert "loadAIUsage()" in page.text
    assert "aiUsageRecent" in page.text



def test_admin_backup_verification_checks_snapshot_without_restoring():
    headers = {"X-Admin-Token": "test-admin-token"}
    snapshot = client.get("/api/admin/backup", headers=headers)
    assert snapshot.status_code == 200

    unauthorized = client.post(
        "/api/admin/backup/verify",
        files={"file": ("backup.sqlite3", snapshot.content, "application/octet-stream")},
    )
    assert unauthorized.status_code == 401

    verified = client.post(
        "/api/admin/backup/verify",
        headers=headers,
        files={"file": ("backup.sqlite3", snapshot.content, "application/octet-stream")},
    )
    assert verified.status_code == 200
    data = verified.json()
    assert data["valid"] is True
    assert data["integrity_check"] == "ok"
    assert data["orders_count"] >= 0
    assert data["order_events_count"] >= 0
    assert data["ai_usage_events_count"] >= 0
    assert data["orders_with_output_files_count"] >= 0
    assert data["schema_version"] >= 1
    assert data["restore_performed"] is False


def test_admin_backup_verification_rejects_invalid_sqlite():
    response = client.post(
        "/api/admin/backup/verify",
        headers={"X-Admin-Token": "test-admin-token"},
        files={"file": ("not-a-database.sqlite3", b"not sqlite", "application/octet-stream")},
    )
    assert response.status_code == 400



def test_admin_backup_verification_rejects_incomplete_schema(tmp_path):
    import sqlite3

    path = tmp_path / "incomplete.sqlite3"
    with sqlite3.connect(path) as db:
        db.execute("CREATE TABLE orders (order_no TEXT, status TEXT)")
        db.execute("CREATE TABLE order_events (order_no TEXT)")
        db.commit()

    response = client.post(
        "/api/admin/backup/verify",
        headers={"X-Admin-Token": "test-admin-token"},
        files={"file": ("incomplete.sqlite3", path.read_bytes(), "application/octet-stream")},
    )
    assert response.status_code == 400
    assert "备份缺少" in response.json()["detail"]


def test_backup_verification_endpoint_has_upload_rate_limit():
    from security import PublicRateLimitMiddleware

    bucket_name, rule = PublicRateLimitMiddleware.rule_for("/api/admin/backup/verify")
    assert bucket_name == "/api/admin/backup/verify"
    assert rule == (2, 600)


def test_admin_ai_usage_requires_token_and_reports_token_telemetry():
    from orders import record_ai_usage

    denied = client.get("/api/admin/ai-usage")
    assert denied.status_code == 401

    record_ai_usage(
        provider="api.example.test",
        model="test-model",
        status="success",
        usage={"prompt_tokens": 12, "completion_tokens": 8, "total_tokens": 20},
        duration_ms=321,
    )
    record_ai_usage(
        provider="api.example.test",
        model="test-model",
        status="failed",
        usage=None,
        duration_ms=100,
    )
    response = client.get(
        "/api/admin/ai-usage",
        headers={"X-Admin-Token": "test-admin-token"},
    )
    assert response.status_code == 200
    data = response.json()
    assert data["requests_total"] == 2
    assert data["successful_requests"] == 1
    assert data["failed_requests"] == 1
    assert data["prompt_tokens"] == 12
    assert data["completion_tokens"] == 8
    assert data["total_tokens"] == 20
    assert data["missing_usage"] == 1
    assert data["cost_amount"] is None


def test_ai_usage_token_counts_reject_invalid_values():
    from orders import record_ai_usage

    headers = {"X-Admin-Token": "test-admin-token"}
    before = client.get("/api/admin/ai-usage", headers=headers).json()
    record_ai_usage(
        provider="provider",
        model="model",
        status="success",
        usage={"prompt_tokens": -4, "completion_tokens": "bad", "total_tokens": True},
    )
    after = client.get("/api/admin/ai-usage", headers=headers).json()
    assert after["prompt_tokens"] == before["prompt_tokens"]
    assert after["completion_tokens"] == before["completion_tokens"]
    assert after["total_tokens"] == before["total_tokens"]
    assert after["missing_usage"] == before["missing_usage"] + 1


def test_ask_ai_records_provider_usage_without_storing_prompt(monkeypatch):
    import asyncio
    import main

    class FakeResponse:
        status_code = 200
        content = b'{"ok":true}'

        def json(self):
            return {
                "choices": [{"message": {"content": "生成结果"}}],
                "usage": {"prompt_tokens": 31, "completion_tokens": 17, "total_tokens": 48},
            }

    class FakeClient:
        def __init__(self, **kwargs):
            pass

        async def __aenter__(self):
            return self

        async def __aexit__(self, *args):
            return False

        async def post(self, *args, **kwargs):
            return FakeResponse()

    monkeypatch.setattr(main, "API_KEY", "test-only-key")
    monkeypatch.setattr(main, "BASE_URL", "https://api.example.test/v1")
    monkeypatch.setattr(main, "MODEL", "test-model")
    monkeypatch.setattr(main.httpx, "AsyncClient", FakeClient)

    result = asyncio.run(main.ask_ai("DO_NOT_STORE_THIS_PROMPT"))
    assert result == "生成结果"

    data = client.get(
        "/api/admin/ai-usage",
        headers={"X-Admin-Token": "test-admin-token"},
    ).json()
    event = data["recent"][0]
    assert event["provider"] == "api.example.test"
    assert event["model"] == "test-model"
    assert event["prompt_tokens"] == 31
    assert event["completion_tokens"] == 17
    assert event["total_tokens"] == 48
    assert "DO_NOT_STORE_THIS_PROMPT" not in str(event)


def test_ask_ai_records_failure_without_provider_usage(monkeypatch):
    import asyncio
    import main

    class FakeResponse:
        status_code = 503
        content = b'{"error":"unavailable"}'
        text = '{"error":"unavailable"}'

    class FakeClient:
        def __init__(self, **kwargs):
            pass

        async def __aenter__(self):
            return self

        async def __aexit__(self, *args):
            return False

        async def post(self, *args, **kwargs):
            return FakeResponse()

    monkeypatch.setattr(main, "API_KEY", "test-only-key")
    monkeypatch.setattr(main, "BASE_URL", "https://api.example.test/v1")
    monkeypatch.setattr(main, "MODEL", "test-model")
    monkeypatch.setattr(main.httpx, "AsyncClient", FakeClient)

    with pytest.raises(ValueError, match="AI服务请求失败"):
        asyncio.run(main.ask_ai("test prompt"))

    data = client.get(
        "/api/admin/ai-usage",
        headers={"X-Admin-Token": "test-admin-token"},
    ).json()
    event = data["recent"][0]
    assert event["status"] == "failed"
    assert event["usage_source"] == "missing"
