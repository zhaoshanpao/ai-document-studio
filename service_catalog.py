"""Focused service catalogue and transparent, non-binding quote estimator.

Prices are internal validation hypotheses, not evidence of market demand or guaranteed offers.
No payment, publishing, or customer messaging is performed here.
"""
from fastapi import APIRouter, HTTPException
from fastapi.responses import HTMLResponse
from pydantic import BaseModel, Field

router = APIRouter()

CATALOG = {
    "student_report": {
        "name": "实验/课程报告整理",
        "base": 19.9,
        "unit": 8.0,
        "unit_name": "每增加5页",
        "description": "结构整理、格式统一、图表/数据由客户提供；不代造实验数据。",
    },
    "ppt_redesign": {
        "name": "PPT结构与版式优化",
        "base": 39.9,
        "unit": 12.0,
        "unit_name": "每增加5页",
        "description": "逻辑梳理、页面重排与视觉统一；不保证未经核实的数据真实性。",
    },
    "sme_sop": {
        "name": "小商家SOP/业务资料包",
        "base": 59.9,
        "unit": 20.0,
        "unit_name": "每增加1份配套文档",
        "description": "根据客户提供的流程，整理操作SOP、检查表或报价说明初稿。",
    },
}

class QuoteRequest(BaseModel):
    service_code: str = Field(min_length=1, max_length=40)
    pages: int = Field(default=5, ge=1, le=100)
    extras: int = Field(default=0, ge=0, le=10)

def estimate_quote(service_code: str, pages: int = 5, extras: int = 0) -> dict:
    if service_code not in CATALOG:
        raise ValueError("不支持的服务类型")
    if not 1 <= pages <= 100 or not 0 <= extras <= 10:
        raise ValueError("页数或附加文档数量超出范围")
    item = CATALOG[service_code]
    if service_code == "sme_sop":
        amount = item["base"] + extras * item["unit"]
        detail = f"基础资料包 + {extras}份配套文档"
    else:
        extra_units = max(0, (pages - 5 + 4) // 5)
        amount = item["base"] + extra_units * item["unit"]
        detail = f"前5页基础价 + {extra_units}个增量档"
    return {
        "service_code": service_code,
        "service_name": item["name"],
        "estimated_price": round(amount, 2),
        "currency": "CNY",
        "calculation": detail,
        "description": item["description"],
        "notice": "这是用于市场验证的非约束性测试报价；最终价格、范围、交期须人工确认，当前不在线收款。",
    }

@router.post("/api/quote")
async def quote_api(body: QuoteRequest):
    try:
        return {"success": True, "quote": estimate_quote(body.service_code, body.pages, body.extras)}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

@router.get("/services", response_class=HTMLResponse)
async def service_catalog_page():
    cards = "".join(
        f'<article><h2>{v["name"]}</h2><p>{v["description"]}</p><b>¥{v["base"]:.2f}起</b><code>{k}</code></article>'
        for k, v in CATALOG.items()
    )
    return HTMLResponse(f"""<!doctype html><html lang="zh-CN"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>服务目录｜AI文档工作室</title>
<style>body{{font-family:Arial,'Microsoft YaHei',sans-serif;background:#f4f6fa;color:#172033;margin:0;padding:32px}}
main{{max-width:900px;margin:auto}}.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:16px}}
article{{background:white;border-radius:14px;padding:22px;box-shadow:0 5px 20px #1720330c}}b{{display:block;font-size:24px;color:#2563eb}}
code{{display:block;color:#64748b;margin-top:12px}}a{{color:#2563eb}}</style>
<main><h1>按具体任务购买，不卖“万能AI写作”</h1>
<p>先从三个可验证的小场景开始。报价为测试假设，需人工确认，不代表已验证的市场价格。</p>
<div class="grid">{cards}</div><p><a href="/">返回工作室首页</a></p></main></html>""")
