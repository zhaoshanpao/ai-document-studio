"""Lightweight single-instance abuse protection for public and admin AI endpoints.

For multi-instance production deployments, replace in-memory buckets with a
shared limiter or edge/WAF rules. This is a safety layer, not a billing meter
or a guarantee against distributed abuse.
"""
import json
import os
import time
from collections import defaultdict, deque


class PublicRateLimitMiddleware:
    LIMITS = {
        "/ai-write": (5, 60),
        "/ai-optimize": (5, 60),
        "/generate-pptx": (3, 60),
        "/api/orders": (8, 600),
    }
    ADMIN_GENERATION_LIMIT = (2, 60)

    def __init__(self, app):
        self.app = app
        self.buckets = defaultdict(deque)
        self.enabled = os.getenv("PUBLIC_RATE_LIMIT_ENABLED", "true").lower() not in {"0", "false", "no"}

    @classmethod
    def rule_for(cls, path):
        rule = cls.LIMITS.get(path)
        if rule:
            return path, rule
        # Use one shared bucket for all order IDs so changing the URL cannot
        # bypass the admin AI-generation guard.
        if path.startswith("/api/admin/orders/") and path.endswith("/generate"):
            return "/api/admin/orders/*/generate", cls.ADMIN_GENERATION_LIMIT
        return None, None

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http" or not self.enabled or scope.get("method") != "POST":
            return await self.app(scope, receive, send)

        path = scope.get("path", "")
        bucket_name, rule = self.rule_for(path)
        if not rule:
            return await self.app(scope, receive, send)

        limit, window = rule
        client = scope.get("client")
        ip = client[0] if client else "unknown"
        now = time.monotonic()
        key = (bucket_name, ip)
        bucket = self.buckets[key]
        while bucket and now - bucket[0] >= window:
            bucket.popleft()

        if len(bucket) >= limit:
            retry_after = max(1, int(window - (now - bucket[0])))
            payload = json.dumps(
                {"success": False, "detail": "请求过于频繁，请稍后重试。"},
                ensure_ascii=False,
            ).encode("utf-8")
            headers = [
                (b"content-type", b"application/json; charset=utf-8"),
                (b"content-length", str(len(payload)).encode("ascii")),
                (b"retry-after", str(retry_after).encode("ascii")),
                (b"cache-control", b"no-store"),
            ]
            await send({"type": "http.response.start", "status": 429, "headers": headers})
            await send({"type": "http.response.body", "body": payload})
            return

        bucket.append(now)
        # Bound memory by removing entries older than the longest active window.
        if len(self.buckets) > 5000:
            max_window = max(
                [window for _, window in self.LIMITS.values()]
                + [self.ADMIN_GENERATION_LIMIT[1]]
            )
            for old_key in list(self.buckets):
                old_bucket = self.buckets[old_key]
                while old_bucket and now - old_bucket[0] >= max_window:
                    old_bucket.popleft()
                if not old_bucket:
                    self.buckets.pop(old_key, None)

        await self.app(scope, receive, send)
