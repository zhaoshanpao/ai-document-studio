import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
_test_dir = tempfile.TemporaryDirectory()
os.environ['ORDERS_DB_PATH'] = str(Path(_test_dir.name) / 'payment-review.sqlite3')
os.environ['ADMIN_TOKEN'] = 'payment-test-admin'

import pytest
import orders
from fastapi.testclient import TestClient
from main import app
from orders import connect_db

client = TestClient(app)


def _create_order(order_no):
    with connect_db() as conn:
        conn.execute(
            "INSERT INTO orders (order_no, customer_name, contact, service_type, title, requirements, status, created_at, updated_at) VALUES (?, '测试客户', 'test@example.com', 'Word文档', '测试主题', '测试需求', '待处理', '2026-12-20T00:00:00+00:00', '2026-12-20T00:00:00+00:00')",
            (order_no,),
        )
        conn.commit()


def test_payment_confirmation_requires_admin_token():
    _create_order('ADS-PAY-AUTH')
    response = client.post('/api/admin/orders/ADS-PAY-AUTH/confirm-payment', json={'amount': 19.9, 'method': 'wechat'})
    assert response.status_code == 401


def test_confirm_payment_records_verified_amount_and_enqueues_once():
    _create_order('ADS-PAY-001')
    headers = {'X-Admin-Token': 'payment-test-admin'}
    payload = {'amount': 19.9, 'method': 'wechat', 'reference': 'manual-check-001'}
    first = client.post('/api/admin/orders/ADS-PAY-001/confirm-payment', json=payload, headers=headers)
    second = client.post('/api/admin/orders/ADS-PAY-001/confirm-payment', json=payload, headers=headers)
    assert first.status_code == 200
    assert second.status_code == 200
    assert first.json()['task_id'] == second.json()['task_id']
    with connect_db() as conn:
        order = conn.execute("SELECT payment_status, payment_amount, payment_method, revenue FROM orders WHERE order_no='ADS-PAY-001'").fetchone()
        tasks = conn.execute("SELECT COUNT(*) AS n FROM background_tasks WHERE idempotency_key='paid-order:ADS-PAY-001'").fetchone()
    assert order['payment_status'] == 'confirmed'
    assert order['payment_amount'] == 19.9
    assert order['payment_method'] == 'wechat'
    assert order['revenue'] == 19.9
    assert tasks['n'] == 1


def test_cancelled_order_cannot_be_marked_paid():
    _create_order('ADS-PAY-CANCEL')
    with connect_db() as conn:
        conn.execute("UPDATE orders SET status='已取消' WHERE order_no='ADS-PAY-CANCEL'")
        conn.commit()
    response = client.post('/api/admin/orders/ADS-PAY-CANCEL/confirm-payment', json={'amount': 10, 'method': 'alipay'}, headers={'X-Admin-Token': 'payment-test-admin'})
    assert response.status_code == 409


@pytest.fixture(autouse=True)
def isolate_payment_admin_token(monkeypatch):
    monkeypatch.setattr(orders, 'ADMIN_TOKEN', 'payment-test-admin')
