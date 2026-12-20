import os
import re
import asyncio
import json
import time
from urllib.parse import quote, urlparse

import httpx
from fastapi import FastAPI, Form, Header, Request
from fastapi.responses import HTMLResponse, JSONResponse, Response
from docx import Document
from docx.shared import Pt, RGBColor
from pptx import Presentation
from pptx.dml.color import RGBColor as PPTRGBColor
from pptx.util import Inches, Pt as PPTPt
from orders import router as orders_router, record_ai_usage
from db_admin import router as db_admin_router
from task_admin import router as task_admin_router
from payment_review import router as payment_review_router
from product_payments import router as product_payments_router, require_paid_product, mark_product_order_used
from security import PublicRateLimitMiddleware
from customer_page import router as customer_page_router


app = FastAPI(title="AI文档工作室", version="0.9.3")
app.include_router(orders_router)
app.include_router(customer_page_router)
app.include_router(db_admin_router)
app.include_router(task_admin_router)
app.include_router(payment_review_router)
app.include_router(product_payments_router)
app.add_middleware(PublicRateLimitMiddleware)

API_KEY = os.getenv("AI_API_KEY", "")
BASE_URL = os.getenv("AI_BASE_URL", "https://api.siliconflow.cn/v1").rstrip("/")
MODEL = os.getenv("AI_MODEL", "XingChenAGI/Xing4.1-Preview")
def bounded_int_env(name, default, minimum, maximum):
    try:
        value = int(os.getenv(name, str(default)))
    except (TypeError, ValueError):
        value = default
    return max(minimum, min(value, maximum))


AI_MAX_PROMPT_CHARS = 40000
AI_MAX_RESPONSE_CHARS = 150000
AI_REQUEST_TIMEOUT = bounded_int_env("AI_REQUEST_TIMEOUT", 120, 15, 180)
AI_MAX_TOKENS = bounded_int_env("AI_MAX_TOKENS", 6000, 256, 6000)
AI_MAX_CONCURRENT_REQUESTS = bounded_int_env("AI_MAX_CONCURRENT_REQUESTS", 2, 1, 4)
_AI_SEMAPHORE = asyncio.Semaphore(AI_MAX_CONCURRENT_REQUESTS)


# -----------------------------
# 通用工具
# -----------------------------

def clean_filename(name):
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    return name.strip() or "AI生成文档"


def file_response(data, filename, media_type):
    encoded = quote(filename)
    headers = {
        "Content-Disposition": (
            f"attachment; filename=output; filename*=UTF-8''{encoded}"
        )
    }
    return Response(
        content=data,
        media_type=media_type,
        headers=headers
    )


async def ask_ai(prompt):
    if not API_KEY:
        raise ValueError("AI_API_KEY尚未配置")
    if not isinstance(prompt, str) or not prompt.strip():
        raise ValueError("AI请求内容不能为空")
    if len(prompt) > AI_MAX_PROMPT_CHARS:
        raise ValueError("AI请求内容过长，请拆分后重试")

    url = f"{BASE_URL}/chat/completions"
    provider = urlparse(BASE_URL).hostname or "unknown"
    started_at = time.monotonic()

    def log_usage(status, usage=None):
        try:
            record_ai_usage(
                provider=provider,
                model=MODEL,
                status=status,
                usage=usage,
                duration_ms=int((time.monotonic() - started_at) * 1000),
            )
        except Exception as exc:
            # Telemetry must never make an otherwise successful generation fail.
            print(f"AI用量记录写入失败：{type(exc).__name__}", flush=True)

    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }
    payload = {
        "model": MODEL,
        "messages": [
            {
                "role": "system",
                "content": (
                    "你是一名专业的中文写作助手。"
                    "请根据用户要求生成结构清晰、内容完整、"
                    "逻辑严谨的中文内容。"
                    "使用Markdown格式组织标题、段落和列表。"
                    "不要输出无关的解释。"
                )
            },
            {"role": "user", "content": prompt}
        ],
        "temperature": 0.7,
        "max_tokens": AI_MAX_TOKENS
    }

    acquired = False
    try:
        await asyncio.wait_for(_AI_SEMAPHORE.acquire(), timeout=30)
        acquired = True
        timeout = httpx.Timeout(AI_REQUEST_TIMEOUT, connect=15)
        async with httpx.AsyncClient(timeout=timeout) as client:
            response = await client.post(url, headers=headers, json=payload)
    except asyncio.TimeoutError:
        log_usage("failed")
        raise ValueError("AI服务当前请求较多，请稍后重试")
    except httpx.TimeoutException:
        log_usage("failed")
        raise ValueError("AI服务响应超时，请稍后重试")
    except httpx.HTTPError:
        log_usage("failed")
        raise ValueError("暂时无法连接AI服务，请稍后重试")
    finally:
        if acquired:
            _AI_SEMAPHORE.release()

    if response.status_code != 200:
        log_usage("failed")
        print(
            f"AI API错误，状态码：{response.status_code}，返回：{response.text[:500]}",
            flush=True
        )
        raise ValueError("AI服务请求失败")

    if len(response.content) > 2_000_000:
        log_usage("failed")
        raise ValueError("AI服务返回内容过大，已停止处理")

    try:
        result = response.json()
        content = result["choices"][0]["message"]["content"]
    except (ValueError, KeyError, IndexError, TypeError):
        log_usage("failed")
        raise ValueError("AI返回内容格式异常，请重新尝试")

    if not isinstance(content, str) or not content.strip():
        log_usage("failed", result.get("usage") if isinstance(result, dict) else None)
        raise ValueError("AI未返回有效文本")
    if len(content) > AI_MAX_RESPONSE_CHARS:
        log_usage("failed", result.get("usage") if isinstance(result, dict) else None)
        raise ValueError("AI返回内容超出长度限制")

    log_usage("success", result.get("usage") if isinstance(result, dict) else None)
    return content


async def plan_ppt(title, content, style):
    """使用AI自动规划PPT页面结构"""

    title = str(title).strip()
    content = str(content).strip()
    if not title or len(title) > 200:
        raise ValueError("PPT标题不能为空且不能超过200字")
    if not content or len(content) > 20000:
        raise ValueError("PPT内容不能为空且不能超过20000字")

    allowed_styles = ["科技风", "商务风", "学术风", "简约风"]

    if style not in allowed_styles:
        style = "科技风"

    prompt = f"""
你是一名专业的PPT策划师和演示文稿设计师。

请根据用户提供的主题和内容，规划一份高质量中文PPT。

PPT标题：{title}
设计风格：{style}

用户提供的内容：
{content[:12000]}

请遵守以下要求：

1. 根据主题复杂度生成8至12页，内容不足时宁可精简，不得凑页。
2. 页面顺序采用“封面—目录/背景—核心分析—案例/方案—总结展望”的叙事结构。
3. 每页只表达一个核心观点，标题应是结论式标题，而非空泛栏目名。
4. 每页安排2至4条有信息量的要点，避免整段照搬文章。
5. 至少安排两种不同内容组织方式：对比、步骤、时间线、问题-方案、案例拆解等；只在材料支持时使用。
6. 对重要概念给出解释，对方案给出可执行步骤，对结论给出依据。
7. 不得编造数据、案例、研究结果或来源；缺少依据时明确标注“待补充”。
8. 语言专业、简洁，适合现场演示；避免机械套话。
9. 最后一页必须给出有内容的总结与下一步建议。

请严格按照以下JSON格式返回，不要输出Markdown代码块或其他解释：

{{
  "slides": [
    {{
      "type": "cover",
      "title": "PPT标题",
      "subtitle": "副标题",
      "points": []
    }},
    {{
      "type": "content",
      "title": "页面标题",
      "points": [
        "要点一",
        "要点二",
        "要点三"
      ]
    }},
    {{
      "type": "summary",
      "title": "总结与展望",
      "points": [
        "总结要点一",
        "总结要点二"
      ]
    }}
  ]
}}
"""

    result = await ask_ai(prompt)

    # 清理AI可能返回的Markdown代码块
    result = result.strip()
    result = re.sub(r"^```(?:json)?\s*", "", result)
    result = re.sub(r"\s*```$", "", result)

    # 解析JSON
    try:
        data = json.loads(result)
    except json.JSONDecodeError:
        start = result.find("{")
        end = result.rfind("}")

        if start == -1 or end == -1:
            raise ValueError("AI没有返回有效的PPT规划")

        data = json.loads(result[start:end + 1])

    slides = data.get("slides")

    if not isinstance(slides, list) or not slides:
        raise ValueError("AI返回的PPT页面结构为空")

    # 限制页数，防止生成内容过多
    slides = slides[:15]

    valid_slides = []

    for item in slides:
        if not isinstance(item, dict):
            continue

        slide_title = str(item.get("title", "")).strip()
        points = item.get("points", [])

        if not slide_title:
            continue

        if not isinstance(points, list):
            points = []

        points = [
            str(point).strip()
            for point in points
            if str(point).strip()
        ]

        valid_slides.append({
            "type": str(item.get("type", "content")),
            "title": slide_title[:80],
            "subtitle": str(item.get("subtitle", ""))[:200],
            "points": points[:6]
        })

    if not valid_slides:
        raise ValueError("AI规划结果无法生成有效幻灯片")

    # 确保第一页是封面
    valid_slides[0]["type"] = "cover"

    return valid_slides
# -----------------------------
# Markdown解析：Word
# -----------------------------

def add_inline_markdown(paragraph, text):
    """
    将 **粗体** 和 *斜体* 转换为Word文字格式。
    """

    pattern = r"(\*\*.*?\*\*|\*.*?\*)"

    parts = re.split(pattern, text)

    for part in parts:
        if not part:
            continue

        if part.startswith("**") and part.endswith("**"):
            run = paragraph.add_run(part[2:-2])
            run.bold = True

        elif part.startswith("*") and part.endswith("*"):
            run = paragraph.add_run(part[1:-1])
            run.italic = True

        else:
            paragraph.add_run(part)


def add_markdown_to_docx(doc, content):
    """
    将Markdown转换为Word标题、段落和列表。
    """

    lines = content.replace("\r\n", "\n").split("\n")

    in_code_block = False

    for line in lines:
        stripped = line.strip()

        if stripped.startswith("```"):
            in_code_block = not in_code_block
            continue

        if not stripped:
            continue

        if in_code_block:
            paragraph = doc.add_paragraph()
            run = paragraph.add_run(stripped)
            run.font.name = "Consolas"
            run.font.size = Pt(10)
            continue

        # 一级标题
        if stripped.startswith("# ") and not stripped.startswith("## "):
            paragraph = doc.add_heading(level=1)
            add_inline_markdown(paragraph, stripped[2:].strip())
            continue

        # 二级标题
        if stripped.startswith("## ") and not stripped.startswith("### "):
            paragraph = doc.add_heading(level=2)
            add_inline_markdown(paragraph, stripped[3:].strip())
            continue

        # 三级标题
        if stripped.startswith("### "):
            paragraph = doc.add_heading(level=3)
            add_inline_markdown(paragraph, stripped[4:].strip())
            continue

        # 无序列表
        if re.match(r"^[-*+]\\s+", stripped):
            paragraph = doc.add_paragraph(style="List Bullet")
            add_inline_markdown(paragraph, re.sub(r"^[-*+]\\s+", "", stripped))
            continue

        # 有序列表
        if re.match(r"^\\d+[.、]\\s*", stripped):
            paragraph = doc.add_paragraph(style="List Number")
            text = re.sub(r"^\\d+[.、]\\s*", "", stripped)
            add_inline_markdown(paragraph, text)
            continue

        # 引用
        if stripped.startswith("> "):
            paragraph = doc.add_paragraph(style="Quote")
            add_inline_markdown(paragraph, stripped[2:])
            continue

        # 普通段落
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.first_line_indent = Pt(24)
        paragraph.paragraph_format.line_spacing = 1.5
        add_inline_markdown(paragraph, stripped)


# -----------------------------
# 网页
# -----------------------------

HTML = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">

<title>AI文档工作室</title>

<style>
* {
    box-sizing: border-box;
}

body {
    margin: 0;
    background: #f4f6fa;
    color: #202938;
    font-family: "Microsoft YaHei", Arial, sans-serif;
}

.container {
    max-width: 1050px;
    margin: 40px auto;
    padding: 20px;
}

.header {
    text-align: center;
    margin-bottom: 35px;
}

.header h1 {
    font-size: 34px;
    margin-bottom: 10px;
}

.header p {
    color: #697586;
}

.pricing{margin:0 auto 26px}.pricing-head{display:flex;justify-content:space-between;align-items:center;margin:0 2px 12px;font-weight:700}.pricing-head small,.pricing-note{color:#748094;font-size:12px}.price-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}.price-grid article{background:#fff;border:1px solid #e5eaf2;border-radius:14px;padding:18px 16px;box-shadow:0 8px 24px rgba(20,40,80,.045)}.price-grid article.member{background:#172b4d;color:#fff;border-color:#172b4d}.price-grid b,.price-grid strong,.price-grid small{display:block}.price-grid strong{font-size:27px;margin:9px 0 5px;color:#2563eb}.price-grid .member strong{color:#8ec5ff}.price-grid small{font-size:12px;color:#7b8493}.price-grid .member small{color:#d4deed}.pricing-note{margin:10px 2px 0}@media(max-width:760px){.price-grid{grid-template-columns:repeat(2,minmax(0,1fr))}}

.card {
    background: white;
    padding: 28px;
    border-radius: 16px;
    margin-bottom: 25px;
    box-shadow: 0 4px 20px rgba(0,0,0,0.04);
}

h2 {
    margin-top: 0;
    font-size: 22px;
}

label {
    display: block;
    margin: 18px 0 8px;
    font-weight: bold;
}

input, textarea, select {
    width: 100%;
    padding: 13px;
    border: 1px solid #dce1e8;
    border-radius: 8px;
    font-size: 15px;
    font-family: inherit;
}

textarea {
    min-height: 150px;
    resize: vertical;
    line-height: 1.7;
}

button {
    background: #2563eb;
    color: white;
    border: none;
    padding: 13px 22px;
    border-radius: 8px;
    font-size: 15px;
    cursor: pointer;
    margin-top: 16px;
}

button:hover {
    background: #1d4ed8;
}

button:disabled {
    background: #94a3b8;
    cursor: wait;
}

.secondary {
    background: #475569;
}

.status {
    margin-top: 15px;
    color: #2563eb;
    white-space: pre-wrap;
}

.preview {
    margin-top: 20px;
    padding: 25px;
    background: #fafbfe;
    border: 1px solid #e5e9f0;
    border-radius: 10px;
    line-height: 1.8;
    overflow-wrap: anywhere;
}

.preview h1 {
    font-size: 26px;
    border-bottom: 1px solid #e5e7eb;
    padding-bottom: 10px;
}

.preview h2 {
    font-size: 21px;
    margin-top: 24px;
}

.preview h3 {
    font-size: 18px;
    margin-top: 20px;
}

.preview p {
    text-indent: 2em;
    margin: 12px 0;
}

.preview ul, .preview ol {
    padding-left: 30px;
}

.preview blockquote {
    border-left: 4px solid #94a3b8;
    padding-left: 15px;
    color: #64748b;
}

.hint {
    font-size: 13px;
    color: #7b8493;
    margin-top: 8px;
}

.footer {
    text-align: center;
    color: #9ca3af;
    font-size: 13px;
    padding: 20px;
}

 
.preview-toolbar{display:flex;justify-content:space-between;gap:12px;align-items:center;margin:22px 0 12px;color:#344256}
.preview-toolbar span{font-size:12px;color:#7b8493}
.word-paper{max-width:760px;min-height:420px;margin:0 auto;padding:54px 62px;background:#fff;border:1px solid #dfe5ee;border-radius:4px;box-shadow:0 12px 34px rgba(30,50,80,.10);color:#303846;line-height:1.8}
.word-paper .doc-title{text-align:center;font-size:25px;font-weight:700;color:#1f4e79;margin:12px 0 34px}
.word-paper h1,.word-paper h2,.word-paper h3{color:#1f4e79;text-indent:0}
.word-paper p{text-indent:2em;margin:10px 0}
.word-paper li{margin:6px 0}
.ppt-slide-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:18px}
.ppt-slide{aspect-ratio:16/9;min-width:0;overflow:hidden;border-radius:12px;padding:5.5% 6%;display:flex;flex-direction:column;justify-content:center;position:relative;box-shadow:0 8px 22px rgba(20,35,60,.12);background:#0d1930;color:#e3edf8}
.ppt-slide:before{content:"";position:absolute;left:0;top:0;bottom:0;width:7px;background:#00b4ff}
.ppt-slide.biz{background:#f5f7fa;color:#26364b}.ppt-slide.academic{background:#f8f9f6;color:#29443f}.ppt-slide.simple{background:#fafafa;color:#333}
.ppt-slide h3{font-size:clamp(12px,2vw,21px);line-height:1.3;margin:0 0 10px;color:inherit}
.ppt-slide .slide-kicker{font-size:9px;letter-spacing:1.5px;opacity:.7;margin-bottom:10px}
.ppt-slide ul{margin:0;padding-left:18px;font-size:clamp(9px,1.15vw,14px);line-height:1.55}
.ppt-slide li{margin:3px 0}
.ppt-slide .slide-number{position:absolute;right:12px;bottom:8px;font-size:10px;opacity:.6}
.ppt-slide.cover{text-align:left}.ppt-slide.cover h3{font-size:clamp(17px,2.7vw,30px);max-width:90%}
.download-link{display:inline-block;margin-top:10px;padding:10px 16px;border-radius:8px;background:#e8f1ff;color:#1d4ed8;text-decoration:none;font-weight:700}
.checkout-panel{margin-top:16px;padding:18px;border:1px solid #bfdbfe;border-radius:12px;background:#eff6ff;color:#1e293b}
.checkout-panel[hidden]{display:none}.checkout-panel .checkout-row{display:flex;gap:18px;align-items:flex-start;flex-wrap:wrap}
.checkout-panel img{width:190px;max-width:45vw;border-radius:10px;background:white;padding:8px}
.checkout-panel code{font-size:13px;overflow-wrap:anywhere}.checkout-panel .checkout-actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}
.checkout-panel button{margin:0}.checkout-muted{color:#475569;font-size:13px;white-space:pre-wrap}
@media(max-width:650px){.ppt-slide-grid{grid-template-columns:1fr}.word-paper{padding:28px 22px}.word-paper .doc-title{font-size:21px}.checkout-panel img{width:150px}}

</style>
</head>

<body>

<div class="container">

    <div class="header">
        <h1>AI文档工作室</h1>
        <p>让AI帮助你完成写作、Word文档和PPT制作</p>
        <p><a href="/order-status">查询订单进度 / 下载交付文件</a></p>
        <section class="pricing"><div class="pricing-head"><span>透明定价</span><small>按需选择 · 价格以订单确认为准</small></div><div class="price-grid">
        <article><b>AI文章生成</b><strong>¥0.10</strong><small>每次生成一篇文章</small></article>
        <article><b>Word专业文档</b><strong>¥2.90</strong><small>排版优化 · DOCX下载</small></article>
        <article><b>PPT演示制作</b><strong>¥9.90</strong><small>结构策划 · 视觉排版</small></article>
        <article class="member"><b>月度会员（暂未开放）</b><strong>¥18.90</strong><small>会员购买与权益暂未接入</small></article></div>
        <p class="pricing-note">下单后按页面付款指引转账；目前由管理员人工核验到账，核验通过后才开放对应生成/下载。</p></section>
        <section id="productCheckout" class="checkout-panel" hidden aria-live="polite">
            <h3>产品订单与付款</h3>
            <div class="checkout-row">
                <div style="flex:1;min-width:220px">
                    <p>订单编号：<code id="checkoutOrderNo"></code></p>
                    <p id="checkoutProductInfo"></p>
                    <p id="checkoutPaymentInstructions" class="checkout-muted"></p>
                    <p id="checkoutStatus" class="checkout-muted">等待付款并核验。</p>
                </div>
                <img id="checkoutQr" alt="收款二维码" hidden>
            </div>
            <div class="checkout-actions">
                <button type="button" onclick="refreshProductOrder()">我已付款，查询到账状态</button>
                <button type="button" class="secondary" onclick="document.getElementById('productCheckout').hidden=true">收起</button>
            </div>
            <p class="checkout-muted">请核对收款主体与金额。个人收款码不支持网站自动识别到账；页面状态只有管理员核实真实到账后才会变为已付款。</p>
        </section>
    </div>

    <div class="card">
        <h2>一、AI智能写作</h2>
        <label>选择专业模板</label>
<select id="template" onchange="applyTemplate()">
    <option value="">请选择模板（也可以不选）</option>
    <option value="论文">大学课程论文</option>
    <option value="课程报告">课程报告</option>
    <option value="实验报告">实验报告</option>
    <option value="实习报告">实习报告</option>
    <option value="简历">个人简历</option>
    <option value="工作总结">工作总结</option>
    <option value="商业计划书">商业计划书</option>
    <option value="活动策划书">活动策划书</option>
    <option value="调研报告">调研报告</option>
</select>
<p class="hint">选择模板后，系统会自动填写对应的写作要求。</p>

        <label>写作主题</label>
        <input id="topic" placeholder="例如：人工智能的发展与未来">

        <label>具体要求</label>
        <textarea id="requirements"
        placeholder="请输入字数、写作风格、内容要求等"></textarea>

        <label>生成长度</label>
        <select id="length">
            <option value="800">短篇（约800字）</option>
            <option value="1500" selected>中篇（约1500字）</option>
            <option value="2500">长篇（约2500字）</option>
            <option value="4000">超长篇（约4000字）</option>
        </select>

        <button id="writeBtn" onclick="generateAI()">
            开始AI写作
        </button>

        <div id="aiStatus" class="status"></div>

        <div id="previewArea" style="display:none;">
            <h3>生成内容预览</h3>
            <div id="aiPreview" class="preview"></div>
            <div class="optimize-tools" style="margin-top:20px;">

    <h3>AI一键优化</h3>

    <p class="hint">选择需要的优化方式，AI将直接修改当前文章。</p>

    <div style="display:flex;flex-wrap:wrap;gap:10px;">

        <button type="button" onclick="optimizeAI('polish')">
            ✨ AI润色
        </button>

        <button type="button" onclick="optimizeAI('expand')">
            📝 内容扩写
        </button>

        <button type="button" onclick="optimizeAI('shorten')">
            ✂️ 内容缩写
        </button>

        <button type="button" onclick="optimizeAI('correct')">
            🔍 智能纠错
        </button>

        <button type="button" onclick="optimizeAI('academic')">
            🎓 学术化改写
        </button>

    </div>

    <div id="optimizeStatus" class="status"></div>

</div>
            <p class="hint">
                下方保留原始内容供Word导出使用，下载时会自动转换标题和格式。
            </p>
        </div>
    </div>


    <div class="card" id="wordForm">
        <h2>二、生成Word文档</h2>

        <form id="wordDownloadForm">

            <label>文档标题</label>
            <input name="title" placeholder="请输入文档标题" required>

            <label>文档内容</label>
            <textarea name="content" placeholder="可以直接输入内容，也可以使用上方AI生成内容" required></textarea>

            <button type="button" onclick="previewWord()">预览Word排版</button>
            <button type="submit" class="secondary">生成并下载Word</button>
        </form>
        <div id="wordPreviewArea" style="display:none">
            <div class="preview-toolbar"><b>Word版式预览</b><span id="wordPreviewMeta"></span></div>
            <div id="wordPaper" class="word-paper"></div>
            <p class="hint">网页预览用于检查标题层级和段落排版；最终分页以下载的DOCX在Word/WPS中的显示为准。</p>
        </div>
        <div id="wordDownloadStatus" class="status" aria-live="polite"></div>
    </div>


    <div class="card">
        <h2>三、生成PPT</h2>

        <form id="pptForm">

            <label>PPT标题</label>
            <input name="title" placeholder="请输入PPT标题" required>

            <label>PPT内容</label>
            <textarea name="content" placeholder="请输入内容；也可以先写主题和核心要求，AI会自动规划页面" required></textarea>
            <label>PPT设计风格</label>
            <select name="style">
                <option value="科技风">科技风</option>
                <option value="商务风">商务风</option>
                <option value="学术风">学术风</option>
                <option value="简约风">简约风</option>
            </select>

            <button type="button" onclick="previewPPT()">先生成PPT预览</button>
            <button type="submit" class="secondary">生成并下载PPT</button>
        </form>
        <div id="pptPreviewArea" style="display:none">
            <div class="preview-toolbar"><b>PPT逐页预览</b><span id="pptPreviewMeta"></span></div>
            <div id="pptSlideGrid" class="ppt-slide-grid"></div>
        </div>
        <div id="pptDownloadStatus" class="status" aria-live="polite"></div>
    </div>


    <div class="card" id="orderForm">
        <h2>四、提交制作需求</h2>
        <p class="hint">提交后会生成订单编号，请保存编号。当前为人工确认订单阶段，暂不在线支付。</p>
        <form id="customerOrderForm">
            <label>怎么称呼你</label><input name="customer_name" maxlength="60" required placeholder="姓名或称呼">
            <label>联系方式</label><input name="contact" maxlength="120" required placeholder="微信号、邮箱或其他联系方式">
            <label>需要什么服务</label>
            <select name="service_type"><option>Word文档</option><option>PPT制作</option><option>文档排版</option><option>其他需求</option></select>
            <label>订单主题</label><input name="title" maxlength="200" required placeholder="例如：课程报告排版">
            <label>具体需求</label><textarea name="requirements" maxlength="12000" required placeholder="请描述内容、格式、页数、截止时间等"></textarea>
            <button type="submit" id="orderSubmit">提交需求</button>
        </form>
        <div id="orderStatus" class="status"></div>
    </div>
\n    <div class="footer">
        AI文档工作室 V0.9.3 · 产品订单与付费校验
    </div>

</div>


<script>

document.getElementById("customerOrderForm").addEventListener("submit", async function(e) {
    e.preventDefault();
    const button = document.getElementById("orderSubmit");
    const status = document.getElementById("orderStatus");
    button.disabled = true;
    status.textContent = "正在提交需求…";
    try {
        const response = await fetch("/api/orders", {method:"POST", body:new FormData(this)});
        const data = await response.json();
        if (!response.ok || !data.success) throw new Error(data.detail || "提交失败");
        status.textContent = "提交成功！订单编号：" + data.order_no + "；查询凭证：" + data.customer_token + "。请立即同时保存这两项信息。凭证只显示这一次，丢失后无法恢复。后续可使用订单编号和凭证查询进度。";
        this.reset();
    } catch (err) {
        status.textContent = "提交失败：" + err.message;
    } finally {
        button.disabled = false;
    }
});

function escapeHTML(text) {
    return text.replace(/[&<>"']/g, function(char) {
        return {
            "&": "&amp;",
            "<": "&lt;",
            ">": "&gt;",
            '"': "&quot;",
            "'": "&#039;"
        }[char];
    });
}


function inlineMarkdown(text) {
    let safe = escapeHTML(text);

    safe = safe.replace(/\\*\\*(.*?)\\*\\*/g, "<strong>$1</strong>");
    safe = safe.replace(/\\*(.*?)\\*/g, "<em>$1</em>");
    safe = safe.replace(/`(.*?)`/g, "<code>$1</code>");

    return safe;
}


function renderMarkdown(content) {

    const lines = content.replace(/\\r/g, "").split("\\n");

    let html = "";
    let inList = false;
    let listType = "";

    function closeList() {
        if (inList) {
            html += listType === "ol" ? "</ol>" : "</ul>";
            inList = false;
            listType = "";
        }
    }

    for (let line of lines) {

        let text = line.trim();

        if (!text) {
            closeList();
            continue;
        }

        let heading = text.match(/^(#{1,3})\\s+(.+)$/);

        if (heading) {
            closeList();
            let level = heading[1].length;
            html += "<h" + level + ">" +
                    inlineMarkdown(heading[2]) +
                    "</h" + level + ">";
            continue;
        }

        let unordered = text.match(/^[-*+]\\s+(.+)$/);

        if (unordered) {
            if (!inList || listType !== "ul") {
                closeList();
                html += "<ul>";
                inList = true;
                listType = "ul";
            }

            html += "<li>" + inlineMarkdown(unordered[1]) + "</li>";
            continue;
        }

        let ordered = text.match(/^\\d+[.、]\\s*(.+)$/);

        if (ordered) {
            if (!inList || listType !== "ol") {
                closeList();
                html += "<ol>";
                inList = true;
                listType = "ol";
            }

            html += "<li>" + inlineMarkdown(ordered[1]) + "</li>";
            continue;
        }

        if (text.startsWith("> ")) {
            closeList();
            html += "<blockquote>" +
                    inlineMarkdown(text.substring(2)) +
                    "</blockquote>";
            continue;
        }

        closeList();
        html += "<p>" + inlineMarkdown(text) + "</p>";
    }

    closeList();

    return html;
}


function applyTemplate() {

    const template = document.getElementById("template").value;

    const requirements = document.getElementById("requirements");

    const templates = {

        "论文": "请按照大学课程论文的规范撰写。包含论文标题、摘要、关键词、引言、正文、结论和参考文献。要求论点明确、逻辑严谨、语言正式，避免空洞表达。",

        "课程报告": "请按照大学课程报告的格式撰写。包含报告背景、学习目标、主要内容、分析讨论、学习收获和总结。要求内容充实、结构清晰。",

        "实验报告": "请按照大学实验报告的规范撰写。包含实验目的、实验原理、实验仪器与材料、实验步骤、实验数据、结果分析和实验结论。不得编造实验数据。",

        "实习报告": "请按照大学生实习报告的格式撰写。包含实习目的、实习单位及岗位、实习内容、实践过程、问题与收获、实习总结。",

        "简历": "请按照现代求职简历的规范撰写。突出个人教育背景、专业技能、项目经历、实践经历和个人优势。内容简洁、真实，不得虚构个人经历。",

        "工作总结": "请按照正式工作总结的格式撰写。包含工作目标、主要工作内容、完成情况、存在的问题、经验总结和下一阶段计划。",

        "商业计划书": "请按照专业商业计划书的格式撰写。包含项目概述、市场分析、产品服务、商业模式、竞争优势、营销策略、运营计划和财务规划。数据不明确时不得编造。",

        "活动策划书": "请按照正式活动策划书的格式撰写。包含活动背景、活动目的、活动主题、活动时间地点、活动对象、活动流程、人员分工、预算和应急预案。",

        "调研报告": "请按照专业调研报告的格式撰写。包含调研背景、调研目的、调研方法、调研内容、调查结果、问题分析和对策建议。不得编造调查数据。"

    };

    if (!template) {
        requirements.value = "";
        return;
    }

    requirements.value = templates[template];

}
const PRODUCT_ORDER_STORAGE_KEY = "ads_product_orders_v1";
function readProductOrders() {
    try { return JSON.parse(sessionStorage.getItem(PRODUCT_ORDER_STORAGE_KEY) || "{}"); }
    catch (_) { return {}; }
}
function saveProductOrders(orders) {
    sessionStorage.setItem(PRODUCT_ORDER_STORAGE_KEY, JSON.stringify(orders));
}
function renderProductCheckout(order) {
    const panel=document.getElementById("productCheckout");
    if(!order){panel.hidden=true;return;}
    panel.hidden=false;
    document.getElementById("checkoutOrderNo").textContent=order.order_no||"";
    document.getElementById("checkoutProductInfo").textContent=(order.product_name||"产品")+" · ¥"+Number(order.amount||0).toFixed(2)+" · "+(order.title||"");
    document.getElementById("checkoutPaymentInstructions").textContent=order.payment_instructions||"请按网站公布的收款方式付款。";
    const qr=document.getElementById("checkoutQr");
    if(order.payment_qr_url){qr.src=order.payment_qr_url;qr.hidden=false;}else{qr.removeAttribute("src");qr.hidden=true;}
    document.getElementById("checkoutStatus").textContent=order.status==="paid"?"已确认到账，可以返回对应功能再次点击生成/下载。":order.status==="used"?"该订单已使用。":"订单待付款或待人工核验。完成付款后点击“查询到账状态”。";
    panel.scrollIntoView({behavior:"smooth",block:"center"});
}
async function createProductOrder(product,title) {
    const response=await fetch("/api/product-orders",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({product,title:(title||"未命名").slice(0,200)})});
    const data=await response.json();
    if(!response.ok||!data.success)throw new Error(data.detail||"创建产品订单失败");
    const order={...data,product,title:(title||"").slice(0,200)};
    const all=readProductOrders();all[product]=order;saveProductOrders(all);
    renderProductCheckout(order);
    return order;
}
async function fetchProductOrderStatus(order) {
    const response=await fetch("/api/product-orders/"+encodeURIComponent(order.order_no),{headers:{"X-Product-Token":order.customer_token},cache:"no-store"});
    const data=await response.json();
    if(!response.ok)throw new Error(data.detail||"查询订单状态失败");
    return data;
}
async function refreshProductOrder() {
    const status=document.getElementById("checkoutStatus");
    const all=readProductOrders();
    const order=Object.values(all).find(x=>x&&x.order_no===document.getElementById("checkoutOrderNo").textContent);
    if(!order){status.textContent="找不到本次会话的订单凭证，请重新创建订单。";return;}
    status.textContent="正在查询核验状态…";
    try{
        const data=await fetchProductOrderStatus(order);
        order.status=data.status;
        all[order.product]=order;saveProductOrders(all);
        renderProductCheckout(order);
    }catch(error){status.textContent="查询失败："+error.message;}
}
async function ensureProductPaid(product,title) {
    const all=readProductOrders();
    let order=all[product];
    const requestedTitle=(title||"").slice(0,200);
    if(order && order.title!==requestedTitle){
        delete all[product];saveProductOrders(all);order=null;
    }
    if(order){
        try{
            const data=await fetchProductOrderStatus(order);
            order.status=data.status;
            all[product]=order;saveProductOrders(all);
            if(data.status==="paid")return order.customer_token;
            if(data.status==="used"){delete all[product];saveProductOrders(all);order=null;}
            else{renderProductCheckout(order);return null;}
        }catch(_){delete all[product];saveProductOrders(all);order=null;}
    }
    await createProductOrder(product,title);
    return null;
}
async function optimizeAI(action) {

    const contentBox = document.querySelector(
        '#wordForm [name="content"]'
    );

    const content = contentBox.value.trim();

    const status = document.getElementById("optimizeStatus");

    if (!content) {
        alert("请先生成文章内容");
        return;
    }

    const actionNames = {
        polish: "AI正在润色文章……",
        expand: "AI正在扩写内容……",
        shorten: "AI正在缩写文章……",
        correct: "AI正在检查错误……",
        academic: "AI正在进行学术化改写……"
    };

    let productToken;
    try { productToken = await ensureProductPaid("article", "文章优化 - " + (document.querySelector('#wordForm [name="title"]').value || "未命名")); }
    catch(error){status.textContent="订单创建失败："+error.message;return;}
    if(!productToken){status.textContent="请先完成文章优化订单付款，核验通过后再次点击优化。";return;}
    status.textContent = actionNames[action] || "AI正在优化……";

    const buttons = document.querySelectorAll(
        ".optimize-tools button"
    );

    buttons.forEach(button => button.disabled = true);

    try {

        const formData = new FormData();

        formData.append("content", content);
        formData.append("action", action);

        const response = await fetch("/ai-optimize", {
            method: "POST",
            headers: {"X-Product-Token": productToken},
            body: formData
        });

        const data = await response.json();

        if (!response.ok || !data.success) {
            throw new Error(data.detail || "优化失败");
        }

        // 更新Word导出内容
        contentBox.value = data.content;

        // 更新网页预览
        document.getElementById("aiPreview").innerHTML =
            renderMarkdown(data.content);

        status.textContent = "优化完成！可以继续优化或下载Word。";

    } catch (error) {

        status.textContent = "优化失败：" + error.message;

    } finally {

        buttons.forEach(button => button.disabled = false);

    }
}
async function generateAI() {

    const topic = document.getElementById("topic").value.trim();
    const requirements = document.getElementById("requirements").value.trim();
    const length = document.getElementById("length").value;

    const button = document.getElementById("writeBtn");
    const status = document.getElementById("aiStatus");

    if (!topic) {
        alert("请先填写写作主题");
        return;
    }

    let productToken;
    try { productToken = await ensureProductPaid("article", topic); }
    catch(error){status.textContent="订单创建失败："+error.message;return;}
    if(!productToken){status.textContent="文章订单已创建，请按付款指引付款并查询到账；核验通过后再次点击生成。";return;}

    button.disabled = true;
    status.textContent = "AI正在创作，请稍候……";

    document.getElementById("previewArea").style.display = "none";

    try {

        const formData = new FormData();

        formData.append("topic", topic);
        formData.append("requirements", requirements);
        formData.append("length", length);

        const response = await fetch("/ai-write", {
            method: "POST",
            headers: {"X-Product-Token": productToken},
            body: formData
        });

        const data = await response.json();

        if (!response.ok || !data.success) {
            throw new Error(data.detail || "生成失败");
        }

        // 原始Markdown保留在Word内容框中
        document.querySelector(
            '#wordForm [name="content"]'
        ).value = data.content;

        document.querySelector(
            '#wordForm [name="title"]'
        ).value = topic;

        // 网页预览时转换格式
        document.getElementById("aiPreview").innerHTML =
            renderMarkdown(data.content);

        document.getElementById("previewArea").style.display = "block";

        status.textContent = "生成成功！可以预览并下载Word文档。";

    } catch (error) {

        status.textContent = "生成失败：" + error.message;

    } finally {

        button.disabled = false;

    }
}


function safeFileName(name, ext) {
    const clean = (name || "AI生成文件").replace(/[\\\\/:*?"<>|]/g, "_").trim() || "AI生成文件";
    return clean + ext;
}
function saveBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url; link.download = filename;
    document.body.appendChild(link); link.click(); link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
    return url;
}
function markdownPreviewHtml(title, content) {
    return '<div class="doc-title">' + escapeHTML(title) + '</div>' + renderMarkdown(content);
}
function previewWord() {
    const form = document.getElementById("wordDownloadForm");
    const title = form.elements.title.value.trim();
    const content = form.elements.content.value.trim();
    if (!title || !content) { alert("请先填写文档标题和内容"); return; }
    document.getElementById("wordPaper").innerHTML = markdownPreviewHtml(title, content);
    document.getElementById("wordPreviewMeta").textContent = content.length + " 字符 · A4风格预览";
    document.getElementById("wordPreviewArea").style.display = "block";
    document.getElementById("wordPreviewArea").scrollIntoView({behavior:"smooth",block:"start"});
}
document.getElementById("wordDownloadForm").addEventListener("submit", async function(e) {
    e.preventDefault();
    const form=this, button=form.querySelector('button[type="submit"]'), status=document.getElementById("wordDownloadStatus");
    if (!form.reportValidity()) return;
    let productToken;
    try { productToken = await ensureProductPaid("word", form.elements.title.value.trim()); }
    catch(error){status.textContent="订单创建失败："+error.message;return;}
    if(!productToken){status.textContent="Word订单已创建，请付款并查询到账；核验通过后再次点击下载。";return;}
    button.disabled=true; status.textContent="正在生成DOCX文件…";
    try {
        const response=await fetch("/generate-docx",{method:"POST",headers:{"X-Product-Token":productToken},body:new FormData(form)});
        if(!response.ok){let d={};try{d=await response.json()}catch(_){} throw new Error(d.detail||"Word生成失败");}
        const blob=await response.blob();
        const filename=safeFileName(form.elements.title.value,".docx");
        saveBlob(blob,filename);
        status.innerHTML="";
        status.append(document.createTextNode("已生成：" + filename + " · " + (blob.size/1024).toFixed(1) + " KB "));
        const link=document.createElement("a");link.href=URL.createObjectURL(blob);link.download=filename;link.className="download-link";link.textContent="再次下载Word";status.appendChild(link);
    } catch(err){status.textContent="下载失败："+err.message;}
    finally{button.disabled=false;}
});
function pptSlideHtml(slide,index,style,total) {
    const themeClass=style==="商务风"?"biz":style==="学术风"?"academic":style==="简约风"?"simple":"";
    const points=(slide.points||[]).map(p=>"<li>"+escapeHTML(String(p))+"</li>").join("");
    const cover=index===0||slide.type==="cover";
    return '<article class="ppt-slide '+themeClass+(cover?' cover':'')+'"><div class="slide-kicker">'+(cover?'PRESENTATION':'AI DOCUMENT STUDIO')+'</div><h3>'+escapeHTML(slide.title||"")+'</h3>'+(slide.subtitle?'<p>'+escapeHTML(slide.subtitle)+'</p>':'')+(points?'<ul>'+points+'</ul>':'')+'<span class="slide-number">'+(index+1)+' / '+total+'</span></article>';
}
async function previewPPT() {
    const form=document.getElementById("pptForm"), button=form.querySelector('button[onclick="previewPPT()"]'), area=document.getElementById("pptPreviewArea"), meta=document.getElementById("pptPreviewMeta");
    if(!form.reportValidity()) return;
    let productToken;
    try { productToken = await ensureProductPaid("ppt", form.elements.title.value.trim()); }
    catch(error){meta.textContent="订单创建失败："+error.message;return;}
    if(!productToken){meta.textContent="PPT订单已创建，请付款并查询到账；核验通过后再次生成预览。";return;}
    button.disabled=true;meta.textContent="AI正在规划页面…";
    try{
        const response=await fetch("/api/preview-pptx",{method:"POST",headers:{"X-Product-Token":productToken},body:new FormData(form)});
        const data=await response.json();
        if(!response.ok||!data.success) throw new Error(data.detail||"预览生成失败");
        document.getElementById("pptSlideGrid").innerHTML=data.slides.map((s,i)=>pptSlideHtml(s,i,data.style,data.slides.length)).join("");
        window.lastPptPreview={title:form.elements.title.value.trim(),content:form.elements.content.value.trim(),style:form.elements.style.value,slides:data.slides};
        meta.textContent=data.slides.length+" 页 · "+data.style+" · 下载将沿用本次预览";
        area.style.display="block";area.scrollIntoView({behavior:"smooth",block:"start"});
    }catch(err){meta.textContent="";alert("PPT预览失败："+err.message);}
    finally{button.disabled=false;}
}
document.getElementById("pptForm").addEventListener("submit",async function(e){
    e.preventDefault();
    const form=this,button=form.querySelector('button[type="submit"]'),status=document.getElementById("pptDownloadStatus");
    if(!form.reportValidity())return;
    let productToken;
    try { productToken = await ensureProductPaid("ppt", form.elements.title.value.trim()); }
    catch(error){status.textContent="订单创建失败："+error.message;return;}
    if(!productToken){status.textContent="PPT订单已创建，请付款并查询到账；核验通过后再次点击下载。";return;}
    button.disabled=true;status.textContent="正在生成PPT，请稍候…";
    try{
        const payload=new FormData(form);
        const cached=window.lastPptPreview;
        if(cached && cached.title===form.elements.title.value.trim() && cached.content===form.elements.content.value.trim() && cached.style===form.elements.style.value){
            payload.append("slides_json",JSON.stringify(cached.slides));
        }
        const response=await fetch("/generate-pptx",{method:"POST",headers:{"X-Product-Token":productToken},body:payload});
        if(!response.ok){let d={};try{d=await response.json()}catch(_){}throw new Error(d.detail||"PPT生成失败");}
        const blob=await response.blob(),filename=safeFileName(form.elements.title.value,".pptx");
        saveBlob(blob,filename);
        status.innerHTML="";
        status.append(document.createTextNode("已生成："+filename+" · "+(blob.size/1024).toFixed(1)+" KB "));
        const link=document.createElement("a");link.href=URL.createObjectURL(blob);link.download=filename;link.className="download-link";link.textContent="再次下载PPT";status.appendChild(link);
    }catch(err){status.textContent="下载失败："+err.message;}
    finally{button.disabled=false;}
});

</script>

</body>
</html>
"""


# -----------------------------
# 首页
# -----------------------------

@app.get("/", response_class=HTMLResponse)
async def home():
    return HTML


# -----------------------------
# 健康检查
# -----------------------------

@app.get("/health")
async def health():
    return {
        "status": "ok",
        "version": "0.9.3",
        "ai_api_configured": bool(API_KEY),
        "model": MODEL,
        "ai_limits": {"max_prompt_chars": AI_MAX_PROMPT_CHARS, "max_tokens": AI_MAX_TOKENS, "max_concurrent_requests": AI_MAX_CONCURRENT_REQUESTS}
    }


# -----------------------------
# AI写作接口
# -----------------------------

@app.post("/ai-write")
async def ai_write(
    topic: str = Form(...),
    requirements: str = Form(""),
    length: str = Form("1500"),
    x_product_token: str = Header(default=""),
):
    topic = topic.strip()
    requirements = requirements.strip()

    if not topic:
        return JSONResponse(
            status_code=400,
            content={"success": False, "detail": "请输入写作主题"}
        )

    if len(topic) > 200:
        return JSONResponse(
            status_code=400,
            content={"success": False, "detail": "主题不能超过200字"}
        )

    if len(requirements) > 2000:
        return JSONResponse(
            status_code=400,
            content={"success": False, "detail": "具体要求不能超过2000字"}
        )

    allowed_lengths = ["800", "1500", "2500", "4000"]

    if length not in allowed_lengths:
        length = "1500"

    require_paid_product("article", x_product_token)

    prompt = f"""
请围绕以下主题进行写作：

主题：{topic}

具体要求：
{requirements if requirements else "请根据主题自由组织内容，要求逻辑清晰、结构完整。"}

篇幅要求：约{length}字。

请使用Markdown格式：
- 使用#表示一级标题
- 使用##表示二级标题
- 使用###表示三级标题
- 使用**表示重点加粗
- 使用规范的段落和列表

直接输出正文，不要输出创作说明。
"""

    try:
        result = await ask_ai(prompt)
        mark_product_order_used("article", x_product_token)

        return {
            "success": True,
            "content": result
        }

    except Exception as e:
        print(
            f"AI写作异常：{type(e).__name__}: {e}",
            flush=True
        )

        return JSONResponse(
            status_code=500,
            content={
                "success": False,
                "detail": "AI生成失败，请检查服务配置或稍后重试"
            }
        )


# -----------------------------
# Word生成接口
# -----------------------------

# -----------------------------
# AI一键优化接口
# -----------------------------

@app.post("/ai-optimize")
async def ai_optimize(
    content: str = Form(...),
    action: str = Form(...),
    x_product_token: str = Header(default=""),
):
    content = content.strip()

    if not content:
        return JSONResponse(
            status_code=400,
            content={
                "success": False,
                "detail": "没有找到需要优化的内容"
            }
        )

    if len(content) > 30000:
        return JSONResponse(
            status_code=400,
            content={
                "success": False,
                "detail": "文章内容过长，请适当缩短后再试"
            }
        )

    actions = {
        "polish": "润色：改善语言表达，使文章更加流畅、自然、专业。保留原意和原有结构。",
        "expand": "扩写：适当增加论据、解释和细节，使内容更加充实。不得编造事实和数据。",
        "shorten": "缩写：精简重复和冗余内容，保留核心观点和重要信息。",
        "correct": "纠错：检查错别字、语病、标点、逻辑错误，并进行必要修正。",
        "academic": "学术化：将语言调整为规范、严谨的学术表达，保持原文核心观点。"
    }

    if action not in actions:
        return JSONResponse(
            status_code=400,
            content={
                "success": False,
                "detail": "不支持的优化类型"
            }
        )

    require_paid_product("article", x_product_token)

    prompt = f"""
请对下面的文章执行指定的优化任务。

优化任务：
{actions[action]}

重要要求：
1. 保留原文的核心观点和真实信息。
2. 不得编造实验数据、调查结果、参考文献或事实。
3. 尽可能保留原文的Markdown标题和列表结构。
4. 不要输出修改说明。
5. 直接输出优化后的完整文章。

原文内容：

{content}
"""

    try:
        result = await ask_ai(prompt)
        mark_product_order_used("article", x_product_token)

        return {
            "success": True,
            "content": result
        }

    except Exception as e:
        print(
            f"AI优化异常：{type(e).__name__}: {e}",
            flush=True
        )

        return JSONResponse(
            status_code=500,
            content={
                "success": False,
                "detail": "AI优化失败，请稍后重试"
            }
        )

@app.post("/generate-docx")
async def generate_docx(
    title: str = Form(...),
    content: str = Form(...),
    x_product_token: str = Header(default=""),
    request: Request = None,
):

    title = title.strip() or "AI生成文档"
    content = content.strip()
    if len(title) > 200 or not content or len(content) > 50000:
        return JSONResponse(status_code=400, content={"success": False, "detail": "标题最多200字，文档内容需为1至50000字"})

    if request is not None:
        require_paid_product("word", x_product_token)

    doc = Document()

    # 专业版式：规范页边距、中文字体、标题层级与页眉页脚
    section = doc.sections[0]
    section.top_margin = Inches(0.82)
    section.bottom_margin = Inches(0.78)
    section.left_margin = Inches(0.92)
    section.right_margin = Inches(0.92)

    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor(48, 56, 68)
    normal.paragraph_format.line_spacing = 1.55
    normal.paragraph_format.space_after = Pt(7)
    for style_name, size, color in [("Heading 1", 17, (31, 78, 121)), ("Heading 2", 14, (39, 94, 145)), ("Heading 3", 12, (75, 91, 110))]:
        st = doc.styles[style_name]
        st.font.name = "微软雅黑"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(*color)
        st.paragraph_format.space_before = Pt(15 if style_name == "Heading 1" else 10)
        st.paragraph_format.space_after = Pt(7)
        st.paragraph_format.keep_with_next = True

    # 页眉品牌线与页脚页码
    header = section.header.paragraphs[0]
    header.text = "AI DOCUMENT STUDIO  |  智能文档生成"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in header.runs:
        run.font.name = "微软雅黑"
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(130, 140, 153)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("AI文档工作室  ·  ")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    footer._p.append(field)
    for run in footer.runs:
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(130, 140, 153)

    # 独立封面标题，正文从新页开始
    cover = doc.add_paragraph()
    cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cover.paragraph_format.space_before = Pt(72)
    cover.paragraph_format.space_after = Pt(28)
    run = cover.add_run(title)
    run.bold = True
    run.font.name = "微软雅黑"
    run.font.size = Pt(25)
    run.font.color.rgb = RGBColor(31, 78, 121)
    divider = doc.add_paragraph()
    divider.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = divider.add_run("━━━━━━━━━━━━━━━━━━━━━━━━")
    run.font.color.rgb = RGBColor(46, 117, 182)
    run.font.size = Pt(10)
    doc.add_page_break()

    add_markdown_to_docx(doc, content)

    # 统一设置中文字体并避免标题与正文孤行
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            run.font.name = "宋体" if run.font.size is None or run.font.size.pt <= 11 else "微软雅黑"
        if paragraph.style and paragraph.style.name.startswith("Heading"):
            paragraph.paragraph_format.keep_with_next = True

    from io import BytesIO

    buffer = BytesIO()
    doc.save(buffer)

    filename = clean_filename(title) + ".docx"

    if request is not None:
        mark_product_order_used("word", x_product_token)

    return file_response(
        buffer.getvalue(),
        filename,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


# -----------------------------
# PPT生成接口
# -----------------------------

# Visual preview endpoint; final export reuses the confirmed slide JSON when supplied.
@app.post("/api/preview-pptx")
async def preview_pptx(
    title: str = Form(...),
    content: str = Form(...),
    style: str = Form("科技风"),
    x_product_token: str = Header(default=""),
):
    title = title.strip()
    content = content.strip()
    if not title or len(title) > 200:
        return JSONResponse(status_code=400, content={"success": False, "detail": "PPT标题不能为空且不能超过200字"})
    if not content or len(content) > 20000:
        return JSONResponse(status_code=400, content={"success": False, "detail": "PPT内容不能为空且不能超过20000字"})
    if style not in {"科技风", "商务风", "学术风", "简约风"}:
        style = "科技风"
    require_paid_product("ppt", x_product_token)
    try:
        slides = await plan_ppt(title, content, style)
        return {"success": True, "title": title, "style": style, "slides": slides}
    except Exception as exc:
        print(f"PPT预览生成失败：{type(exc).__name__}: {exc}", flush=True)
        return JSONResponse(status_code=500, content={"success": False, "detail": "PPT预览生成失败，请稍后重试"})

@app.post("/generate-pptx")
async def generate_pptx(
    title: str = Form(...),
    content: str = Form(...),
    style: str = Form("科技风"),
    slides_json: str = Form(""),
    x_product_token: str = Header(default=""),
    request: Request = None,
):
    from io import BytesIO

    title = title.strip()
    content = content.strip()
    if not title or len(title) > 200:
        return JSONResponse(status_code=400, content={"success": False, "detail": "PPT标题不能为空且不能超过200字"})
    if not content or len(content) > 20000:
        return JSONResponse(status_code=400, content={"success": False, "detail": "PPT内容不能为空且不能超过20000字"})
    if style not in {"科技风", "商务风", "学术风", "简约风"}:
        style = "科技风"
    if request is not None:
        require_paid_product("ppt", x_product_token)

    # 1. 优先使用用户刚刚确认过的预览页面，确保预览与下载一致
    if isinstance(slides_json, str) and slides_json.strip():
        try:
            raw_slides = json.loads(slides_json)
            if not isinstance(raw_slides, list) or not raw_slides or len(raw_slides) > 15:
                raise ValueError("PPT预览数据无效")
            slides_data = []
            for item in raw_slides:
                if not isinstance(item, dict):
                    continue
                slide_title = str(item.get("title", "")).strip()
                raw_points = item.get("points", [])
                if not slide_title or not isinstance(raw_points, list):
                    continue
                slides_data.append({
                    "type": str(item.get("type", "content")),
                    "title": slide_title[:80],
                    "subtitle": str(item.get("subtitle", ""))[:200],
                    "points": [str(p).strip()[:500] for p in raw_points[:6] if str(p).strip()]
                })
            if not slides_data:
                raise ValueError("PPT预览数据为空")
            slides_data[0]["type"] = "cover"
        except (json.JSONDecodeError, TypeError, ValueError):
            return JSONResponse(status_code=400, content={"success": False, "detail": "PPT预览已失效，请重新生成预览"})
    else:
        slides_data = await plan_ppt(title, content, style)

    # 2. 设置PPT页面
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # 3. 根据风格选择配色
    themes = {
        "科技风": {
            "bg": (13, 25, 48),
            "accent": (0, 180, 255),
            "title": (255, 255, 255),
            "text": (220, 230, 245)
        },
        "商务风": {
            "bg": (245, 247, 250),
            "accent": (25, 75, 130),
            "title": (25, 45, 70),
            "text": (65, 75, 90)
        },
        "学术风": {
            "bg": (248, 249, 246),
            "accent": (40, 105, 90),
            "title": (35, 65, 60),
            "text": (65, 75, 70)
        },
        "简约风": {
            "bg": (250, 250, 250),
            "accent": (90, 90, 90),
            "title": (35, 35, 35),
            "text": (85, 85, 85)
        }
    }

    theme = themes.get(style, themes["科技风"])

    def add_text(slide, text, x, y, w, h,
                 size, color, bold=False):
        box = slide.shapes.add_textbox(
            Inches(x), Inches(y),
            Inches(w), Inches(h)
        )

        frame = box.text_frame
        frame.word_wrap = True
        frame.margin_left = Inches(0.08)
        frame.margin_right = Inches(0.08)
        frame.margin_top = Inches(0.05)
        frame.margin_bottom = Inches(0.05)

        paragraph = frame.paragraphs[0]
        paragraph.text = str(text)
        paragraph.font.size = PPTPt(size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = PPTRGBColor(*color)

        return box

    def add_rectangle(slide, x, y, w, h, color):
        shape = slide.shapes.add_shape(
            1,
            Inches(x), Inches(y),
            Inches(w), Inches(h)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = PPTRGBColor(*color)
        shape.line.fill.background()
        return shape

    # 4. 逐页生成幻灯片
    for index, item in enumerate(slides_data):

        slide = prs.slides.add_slide(prs.slide_layouts[6])

        slide_type = item["type"]
        slide_title = item["title"]
        points = item["points"]
        subtitle = item.get("subtitle", "")

        # 设置背景
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = PPTRGBColor(*theme["bg"])

        # 封面
        if index == 0 or slide_type == "cover":

            add_rectangle(
                slide, 0, 0, 0.16, 7.5,
                theme["accent"]
            )

            add_text(
                slide,
                "AI DOCUMENT STUDIO",
                1.0, 1.7, 10.5, 0.5,
                16, theme["accent"], True
            )

            add_text(
                slide,
                slide_title,
                1.0, 2.5, 10.8, 1.5,
                34, theme["title"], True
            )

            if subtitle:
                add_text(
                    slide,
                    subtitle,
                    1.05, 4.2, 10, 0.8,
                    20, theme["text"]
                )

            add_rectangle(
                slide,
                1.05, 5.5, 2.0, 0.06,
                theme["accent"]
            )

            add_text(
                slide,
                "AI文档工作室 · 智能演示文稿",
                1.05, 5.85, 9, 0.5,
                13, theme["text"]
            )

        # 总结页
        elif slide_type == "summary":

            add_rectangle(
                slide, 0, 0, 13.333, 0.16,
                theme["accent"]
            )

            add_text(
                slide,
                "SUMMARY",
                0.9, 0.8, 10, 0.5,
                15, theme["accent"], True
            )

            add_text(
                slide,
                slide_title,
                0.9, 1.5, 11.5, 1.0,
                30, theme["title"], True
            )

            for point_index, point in enumerate(points):
                y = 3.0 + point_index * 0.65

                add_rectangle(
                    slide,
                    1.0, y + 0.12, 0.12, 0.12,
                    theme["accent"]
                )

                add_text(
                    slide,
                    point,
                    1.35, y, 10.8, 0.55,
                    20, theme["text"]
                )

        # 普通内容页
        else:

            add_rectangle(
                slide, 0, 0, 13.333, 0.14,
                theme["accent"]
            )

            add_text(
                slide,
                f"SECTION {index:02d}",
                0.75, 0.55, 10, 0.35,
                12, theme["accent"], True
            )

            add_text(
                slide,
                slide_title,
                0.75, 1.05, 11.8, 0.9,
                27, theme["title"], True
            )

            add_rectangle(
                slide,
                0.8, 2.05, 1.1, 0.055,
                theme["accent"]
            )

            # 双栏信息卡片：让页面更有层次，避免整页重复项目符号
            from pptx.enum.shapes import MSO_SHAPE
            from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
            count = max(1, min(len(points), 6))
            columns = 2 if count >= 3 else count
            rows = (count + columns - 1) // columns
            card_w = 5.72 if columns == 2 else 11.55
            card_h = 1.12 if rows >= 3 else (1.42 if rows == 2 else 2.05)
            gap_x, gap_y = 0.32, 0.22
            start_x = 0.78
            start_y = 2.42 if rows >= 3 else 2.72

            for point_index, point in enumerate(points[:6]):
                col = point_index % columns
                row = point_index // columns
                x = start_x + col * (card_w + gap_x)
                y = start_y + row * (card_h + gap_y)
                card = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    Inches(x), Inches(y), Inches(card_w), Inches(card_h)
                )
                card.fill.solid()
                card.fill.fore_color.rgb = PPTRGBColor(28, 45, 70) if style == "科技风" else PPTRGBColor(255, 255, 255)
                card.line.color.rgb = PPTRGBColor(*theme["accent"])
                marker = slide.shapes.add_shape(
                    MSO_SHAPE.OVAL,
                    Inches(x + 0.18), Inches(y + 0.23), Inches(0.42), Inches(0.42)
                )
                marker.fill.solid()
                marker.fill.fore_color.rgb = PPTRGBColor(*theme["accent"])
                marker.line.fill.background()
                add_text(slide, f"{point_index + 1:02d}", x + 0.205, y + 0.255, 0.36, 0.25, 10, (255, 255, 255), True)
                box = add_text(
                    slide, point, x + 0.78, y + 0.14,
                    card_w - 0.98, card_h - 0.24,
                    16 if len(point) > 55 else 18, theme["text"]
                )
                box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                for paragraph in box.text_frame.paragraphs:
                    paragraph.alignment = PP_ALIGN.LEFT

        # 页码
        add_text(
            slide,
            f"{index + 1:02d} / {len(slides_data):02d}",
            11.5, 7.05, 1.1, 0.25,
            10, theme["text"]
        )

    # 5. 保存PPT
    buffer = BytesIO()
    prs.save(buffer)

    filename = clean_filename(title) + ".pptx"

    if request is not None:
        mark_product_order_used("ppt", x_product_token)

    return file_response(
        buffer.getvalue(),
        filename,
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )
