import os
import re
import asyncio
import json
import ast
import time
import secrets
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
from product_payments import router as product_payments_router, require_paid_product, mark_product_order_used, record_product_generation
from security import PublicRateLimitMiddleware
from customer_page import router as customer_page_router
from history_page import router as history_page_router


app = FastAPI(title="AI文档工作室", version="0.9.3")
app.include_router(orders_router)
app.include_router(customer_page_router)
app.include_router(history_page_router)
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

    style_guides = {
        "科技风": "视觉方向：未来科技产品发布会、深色数据驾驶舱、模块化信息面板、数据可视化和技术示意图。内容要适合仪表盘式布局，优先突出关键指标、系统架构、技术路径。",
        "商务风": "视觉方向：高管战略简报与咨询公司提案，强调结论先行、清晰层级、左右论证、关键决策和行动建议。内容要适合编辑式排版和经营分析。",
        "学术风": "视觉方向：学术期刊与研究答辩，强调研究问题、理论依据、方法、证据、结果、局限与参考来源。表达严谨，避免营销口吻。",
        "简约风": "视觉方向：瑞士国际主义网格与现代编辑设计，强调大留白、少量重点、清晰节奏、短句和极简图形。避免堆叠卡片。",
    }
    style_guide = style_guides.get(style, style_guides["科技风"])

    prompt = f"""
你是一名专业的PPT策划师和演示文稿设计师。

请根据用户提供的主题和内容，规划一份高质量中文PPT。

PPT标题：{title}
设计风格：{style}
该风格的设计原则：{style_guide}

用户提供的内容：
{content[:12000]}

请遵守以下要求：

1. 根据主题复杂度生成8至12页，内容不足时宁可精简，不得凑页。
2. 采用“封面—目录/背景—核心分析—案例/方案—总结展望”的叙事结构。
3. 每页只表达一个核心观点，标题使用结论式表达。
4. 页面类型必须有明显变化，按内容选择：content（要点/解释）、comparison（对比）、process（步骤流程）、timeline（时间线）、chart（真实数据图表，仅在材料含至少两个数值时使用）、quote（观点金句）、stats（关键数字/指标）、matrix（四象限/矩阵）、diagram（关系/结构图）、section（章节过渡）、summary（总结）、cover（封面）。整份PPT至少使用4种正文页面类型；相邻页面不得重复类型；连续两页不得都使用普通content。
5. 每页安排2至4条有信息量的要点，优先短句，避免整段照搬文章。
6. 至少安排三种不同版式：左右对比、流程步骤、时间线、重点数字、案例卡片、引用金句、章节分隔；只在材料支持时使用。
7. 每页可提供subtitle作为补充说明；points尽量控制在每条40字以内。
8. 不得编造数据、案例、研究结果或来源；缺少依据时明确标注“待补充”。
9. 语言专业、简洁，适合现场演示；避免机械套话。
10. 最后一页必须给出有内容的总结与下一步建议。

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

    def decode_plan(raw):
        """容错提取模型返回的JSON对象，兼容代码围栏和前后说明文字。"""
        raw = str(raw or "").strip().replace("\\ufeff", "")
        candidates = []
        # 优先提取 fenced code block 内容
        for match in re.finditer(r"```(?:json|javascript|js)?\\s*([\\s\\S]*?)```", raw, re.I):
            candidates.append(match.group(1).strip())
        candidates.append(raw)

        # 扫描完整的顶层JSON对象，避免简单首尾截取误选大括号
        for source in list(candidates):
            start = source.find("{")
            while start >= 0:
                depth = 0
                in_string = False
                escaped = False
                for index in range(start, len(source)):
                    char = source[index]
                    if in_string:
                        if escaped:
                            escaped = False
                        elif char == "\\\\":
                            escaped = True
                        elif char == '"':
                            in_string = False
                        continue
                    if char == '"':
                        in_string = True
                    elif char == "{":
                        depth += 1
                    elif char == "}":
                        depth -= 1
                        if depth == 0:
                            candidates.append(source[start:index + 1])
                            break
                start = source.find("{", start + 1)

        seen = set()
        last_error = None
        for candidate in candidates:
            candidate = candidate.strip().lstrip("\\ufeff")
            if not candidate or candidate in seen:
                continue
            seen.add(candidate)
            # 常见JSON小错误：末尾多余逗号
            candidate = re.sub(r",\\s*([}\\]])", r"\\1", candidate)
            try:
                value = json.loads(candidate)
            except (json.JSONDecodeError, TypeError) as exc:
                last_error = exc
                try:
                    value = ast.literal_eval(candidate)
                except (ValueError, SyntaxError):
                    continue
            if isinstance(value, list):
                value = {"slides": value}
            if isinstance(value, dict) and isinstance(value.get("slides"), list):
                return value
        detail = type(last_error).__name__ if last_error else "no_json_object"
        raise ValueError(f"AI返回内容无法解析为PPT页面结构（{detail}）")

    try:
        data = decode_plan(result)
    except ValueError as first_error:
        # 仅在格式异常时追加一次纠正请求；正常生成不会增加调用次数
        repair_prompt = f"""
请把下面的模型输出转换为合法JSON，不要创作新内容，不要解释。
必须只返回一个JSON对象，结构为：
{{"slides":[{{"type":"content","title":"页面标题","subtitle":"","points":["要点一","要点二"]}}]}}
要求：slides必须是非空数组；每页必须有title和points数组；只输出JSON。
待修正内容：
{str(result)[:12000]}
"""
        try:
            repaired = await ask_ai(repair_prompt)
            data = decode_plan(repaired)
        except Exception as repair_error:
            raise ValueError(
                "PPT规划格式异常，已自动尝试修复一次仍未成功。"
                "请稍后重试；若持续发生，请检查模型输出或API状态。"
            ) from repair_error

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

        allowed_types = {"cover", "content", "comparison", "process", "timeline", "chart", "quote", "stats", "matrix", "diagram", "section", "summary"}
        slide_type = str(item.get("type", "content")).lower()
        if slide_type not in allowed_types:
            slide_type = "content"
        valid_slides.append({
            "type": slide_type,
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
.ppt-slide:after{content:"";position:absolute;width:34%;aspect-ratio:1;border-radius:50%;right:-13%;top:-28%;background:linear-gradient(135deg,#60a5fa55,#a78bfa22);pointer-events:none}
.ppt-slide h3,.ppt-slide p,.ppt-slide ul,.ppt-slide .slide-kicker{position:relative;z-index:1}
 .ppt-slide{border-radius:3px}
 .ppt-slide.biz{border-radius:2px;box-shadow:0 10px 24px rgba(20,35,60,.10)}
 .ppt-slide.academic{border-radius:0;border-top:5px solid #26745f}
 .ppt-slide.simple{border-radius:0;box-shadow:none;border:1px solid #e5e7eb}
 .ppt-slide.biz:before{width:22%;height:5px;bottom:auto;background:#195391}
 .ppt-slide.academic:before{width:2px;left:5%;top:18%;bottom:18%;background:#26745f}
 .ppt-slide.simple:before{width:2px;left:5%;top:20%;bottom:20%;background:#465366}
 .ppt-slide.biz:after{width:18%;height:100%;border-radius:0;right:0;top:0;background:linear-gradient(180deg,#19539118,#19539105)}
 .ppt-slide.academic:after{width:28%;height:3px;border-radius:0;right:6%;top:15%;background:#26745f33}
 .ppt-slide.simple:after{display:none}
 .ppt-slide.variant-1{background-image:linear-gradient(90deg,transparent 0 72%,#ffffff18 72% 100%)}
 .ppt-slide.variant-2{background-image:radial-gradient(circle at 85% 20%,#ffffff22 0 12%,transparent 13%),linear-gradient(135deg,transparent,#ffffff12)}
 .ppt-slide.variant-3{background-image:linear-gradient(135deg,#ffffff12 25%,transparent 25% 50%,#ffffff0b 50% 75%,transparent 75%)}
 .ppt-slide.biz.variant-1{background-image:linear-gradient(90deg,#19539114 0 24%,transparent 24%)}
 .ppt-slide.academic.variant-2{background-image:repeating-linear-gradient(0deg,transparent 0 24px,#26745f0b 25px 26px)}
 .ppt-slide.simple.variant-3{background-image:linear-gradient(90deg,#4653660b 1px,transparent 1px);background-size:28px 100%}
.ppt-slide.biz{background:linear-gradient(135deg,#f8fbff 0%,#e9f1fb 58%,#dce8f6 100%)}
.ppt-slide.academic{background:linear-gradient(135deg,#fbfcf8 0%,#edf4eb 58%,#e1ece3 100%)}
.ppt-slide.simple{background:linear-gradient(135deg,#fff 0%,#f2f4f7 100%)}
.ppt-slide.type-comparison{background:linear-gradient(135deg,#132b4b,#244c70 65%,#326c7c)}
.ppt-slide.type-process,.ppt-slide.type-timeline{background:linear-gradient(135deg,#10243d,#1b4261 62%,#265d70)}
.ppt-slide.type-quote{background:linear-gradient(135deg,#1c2744,#3b3a67 65%,#5a4778)}
.ppt-slide.type-stats{background:linear-gradient(135deg,#102b3d,#17556a 62%,#26766f)}
.ppt-slide.type-summary{background:linear-gradient(135deg,#172e4c,#244d70 62%,#315b78)}
.ppt-slide.biz.type-comparison,.ppt-slide.academic.type-comparison,.ppt-slide.simple.type-comparison{background:linear-gradient(135deg,#e9f1fb,#d8e6f5)}
.ppt-slide.biz.type-process,.ppt-slide.academic.type-process,.ppt-slide.simple.type-process,.ppt-slide.biz.type-timeline,.ppt-slide.academic.type-timeline,.ppt-slide.simple.type-timeline{background:linear-gradient(135deg,#f2f7fb,#dcebe9)}
.ppt-slide.biz.type-quote,.ppt-slide.academic.type-quote,.ppt-slide.simple.type-quote{background:linear-gradient(135deg,#f4f0fb,#e8e2f4)}
.ppt-slide.biz.type-stats,.ppt-slide.academic.type-stats,.ppt-slide.simple.type-stats{background:linear-gradient(135deg,#edf7f5,#dceeea)}
.download-link{display:inline-block;margin-top:10px;padding:10px 16px;border-radius:8px;background:#e8f1ff;color:#1d4ed8;text-decoration:none;font-weight:700}
.checkout-panel{margin-top:16px;padding:18px;border:1px solid #bfdbfe;border-radius:12px;background:#eff6ff;color:#1e293b}
.checkout-panel[hidden]{display:none}.checkout-panel .checkout-row{display:flex;gap:18px;align-items:flex-start;flex-wrap:wrap}
.checkout-panel img{width:190px;max-width:45vw;border-radius:10px;background:white;padding:8px}
.checkout-panel code{font-size:13px;overflow-wrap:anywhere}.checkout-panel .checkout-actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}
.checkout-panel button{margin:0}.checkout-muted{color:#475569;font-size:13px;white-space:pre-wrap}
.generation-progress{margin:12px 0;padding:14px 16px;border:1px solid #c7d2fe;border-radius:12px;background:linear-gradient(120deg,#eff6ff,#f5f3ff);color:#26364b}
.generation-progress[hidden]{display:none}.progress-track{height:8px;background:#dbe4f3;border-radius:99px;overflow:hidden;margin:10px 0}
.progress-track span{display:block;height:100%;width:38%;border-radius:99px;background:linear-gradient(90deg,#2563eb,#8b5cf6,#06b6d4);animation:progress-flow 1.35s ease-in-out infinite}
@keyframes progress-flow{0%{transform:translateX(-110%)}100%{transform:translateX(290%)}}
.progress-caption{font-size:12px;color:#64748b}
@media(max-width:650px){.ppt-slide-grid{grid-template-columns:1fr}.word-paper{padding:28px 22px}.word-paper .doc-title{font-size:21px}.checkout-panel img{width:150px}}

</style>
</head>

<body>

<div class="container">

    <div class="header">
        <h1>AI文档工作室</h1>
        <p>让AI帮助你完成写作、Word文档和PPT制作</p>
        <p><a href="/order-status">查询订单进度</a>　·　<a href="/history">历史订单 / 历史生成</a></p>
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
const PRODUCT_ORDER_VAULT_KEY = "ads_product_order_vault_v1";
function readProductOrders() {
    try {
        const orders=JSON.parse(localStorage.getItem(PRODUCT_ORDER_STORAGE_KEY) || sessionStorage.getItem(PRODUCT_ORDER_STORAGE_KEY) || "{}");
        Object.values(orders).forEach(order=>{if(order&&order.order_no&&order.customer_token)rememberProductOrder(order);});
        return orders;
    } catch (_) { return {}; }
}
function saveProductOrders(orders) {
    localStorage.setItem(PRODUCT_ORDER_STORAGE_KEY, JSON.stringify(orders));
    sessionStorage.setItem(PRODUCT_ORDER_STORAGE_KEY, JSON.stringify(orders));
}
function rememberProductOrder(order) {
    try {
        const vault=JSON.parse(localStorage.getItem(PRODUCT_ORDER_VAULT_KEY)||"[]");
        const next=vault.filter(item=>item.order_no!==order.order_no);
        next.unshift({order_no:order.order_no,customer_token:order.customer_token,product:order.product,title:order.title||"",product_name:order.product_name||"",amount:order.amount||0,created_at:order.created_at||new Date().toISOString()});
        localStorage.setItem(PRODUCT_ORDER_VAULT_KEY,JSON.stringify(next.slice(0,100)));
    } catch (_) {}
}
function showGenerationProgress(target,message) {
    const el=typeof target==="string"?document.getElementById(target):target;
    if(!el)return;
    el.innerHTML='<div class="generation-progress" role="status"><strong>'+escapeHTML(message||"正在处理中…")+'</strong><div class="progress-track"><span></span></div><div class="progress-caption">正在与AI服务通信并处理文件，请不要关闭页面。此处为动态处理指示，不代表精确完成百分比。</div></div>';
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
    rememberProductOrder(order);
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

    const buttons = document.querySelectorAll(".optimize-tools button");
    buttons.forEach(button => button.disabled = true);
    showGenerationProgress(status,"正在检查文章优化订单…");
    let productToken;
    try { productToken = await ensureProductPaid("article", "文章优化 - " + (document.querySelector('#wordForm [name="title"]').value || "未命名")); }
    catch(error){status.textContent="订单创建失败："+error.message;buttons.forEach(button=>button.disabled=false);return;}
    if(!productToken){status.textContent="文章优化订单已创建/待核验，请完成付款并查询到账；核验通过后再次点击优化。";buttons.forEach(button=>button.disabled=false);return;}
    showGenerationProgress(status,actionNames[action] || "AI正在优化……");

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

    button.disabled = true;
    showGenerationProgress(status,"正在检查文章订单…");
    let productToken;
    try { productToken = await ensureProductPaid("article", topic); }
    catch(error){status.textContent="订单创建失败："+error.message;button.disabled=false;return;}
    if(!productToken){status.textContent="文章订单已创建/待核验，请按付款指引付款并查询到账；核验通过后再次点击生成。";button.disabled=false;return;}

    showGenerationProgress(status,"AI正在生成文章…");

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
    button.disabled=true; showGenerationProgress(status,"正在检查Word订单…");
    let productToken;
    try { productToken = await ensureProductPaid("word", form.elements.title.value.trim()); }
    catch(error){status.textContent="订单创建失败："+error.message;button.disabled=false;return;}
    if(!productToken){status.textContent="Word订单已创建/待核验，请付款并查询到账；核验通过后再次点击下载。";button.disabled=false;return;}
    showGenerationProgress(status,"正在排版并生成Word文档…");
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
function pptSlideHtml(slide,index,style,total,variant) {
    const themeClass=style==="商务风"?"biz":style==="学术风"?"academic":style==="简约风"?"simple":"";
    const typeClass="type-"+String(slide.type||"content").replace(/[^a-z-]/g,"");
    const points=(slide.points||[]).map(p=>"<li>"+escapeHTML(String(p))+"</li>").join("");
    const cover=index===0||slide.type==="cover";
    return '<article class="ppt-slide '+themeClass+' variant-'+variant+' '+typeClass+(cover?' cover':'')+'"><div class="slide-kicker">'+(cover?'PRESENTATION':'AI DOCUMENT STUDIO')+'</div><h3>'+escapeHTML(slide.title||"")+'</h3>'+(slide.subtitle?'<p>'+escapeHTML(slide.subtitle)+'</p>':'')+(points?'<ul>'+points+'</ul>':'')+'<span class="slide-number">'+(index+1)+' / '+total+'</span></article>';
}
async function previewPPT() {
    const form=document.getElementById("pptForm"), button=form.querySelector('button[onclick="previewPPT()"]'), area=document.getElementById("pptPreviewArea"), meta=document.getElementById("pptPreviewMeta");
    if(!form.reportValidity()) return;
    button.disabled=true;showGenerationProgress(meta,"正在检查PPT订单…");
    let productToken;
    try { productToken = await ensureProductPaid("ppt", form.elements.title.value.trim()); }
    catch(error){meta.textContent="订单创建失败："+error.message;button.disabled=false;return;}
    if(!productToken){meta.textContent="PPT订单已创建/待核验，请付款并查询到账；核验通过后再次生成预览。";button.disabled=false;return;}
    showGenerationProgress(meta,"AI正在规划PPT结构与页面…");
    try{
        const previewPayload=new FormData(form);
        const lastVariant=localStorage.getItem("ads_ppt_last_variant_"+form.elements.style.value);
        const variants=["0","1","2","3"].filter(v=>v!==lastVariant);
        const chosenVariant=variants[Math.floor(Math.random()*variants.length)];
        previewPayload.append("design_id",chosenVariant);
        const response=await fetch("/api/preview-pptx",{method:"POST",headers:{"X-Product-Token":productToken},body:previewPayload});
        const data=await response.json();
        if(!response.ok||!data.success) throw new Error(data.detail||"预览生成失败");
        document.getElementById("pptSlideGrid").innerHTML=data.slides.map((s,i)=>pptSlideHtml(s,i,data.style,data.slides.length,data.design_id)).join("");
        localStorage.setItem("ads_ppt_last_variant_"+form.elements.style.value,data.design_id);
        window.lastPptPreview={title:form.elements.title.value.trim(),content:form.elements.content.value.trim(),style:form.elements.style.value,design_id:data.design_id,design_name:data.design_name,slides:data.slides};
        meta.textContent=data.slides.length+" 页 · "+data.style+" / "+data.design_name+" · 下载将沿用本次预览";
        area.style.display="block";area.scrollIntoView({behavior:"smooth",block:"start"});
    }catch(err){meta.textContent="";alert("PPT预览失败："+err.message);}
    finally{button.disabled=false;}
}
document.getElementById("pptForm").addEventListener("submit",async function(e){
    e.preventDefault();
    const form=this,button=form.querySelector('button[type="submit"]'),status=document.getElementById("pptDownloadStatus");
    if(!form.reportValidity())return;
    button.disabled=true;showGenerationProgress(status,"正在检查PPT订单…");
    let productToken;
    try { productToken = await ensureProductPaid("ppt", form.elements.title.value.trim()); }
    catch(error){status.textContent="订单创建失败："+error.message;button.disabled=false;return;}
    if(!productToken){status.textContent="PPT订单已创建/待核验，请付款并查询到账；核验通过后再次点击下载。";button.disabled=false;return;}
    showGenerationProgress(status,"正在生成PPT文件…");
    try{
        const payload=new FormData(form);
        const cached=window.lastPptPreview;
        if(cached && cached.title===form.elements.title.value.trim() && cached.content===form.elements.content.value.trim() && cached.style===form.elements.style.value){
            payload.append("slides_json",JSON.stringify(cached.slides));
            payload.append("design_id",cached.design_id);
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
        article_blob = result.encode("utf-8")
        record_product_generation("article", x_product_token, topic, clean_filename(topic) + ".md", "text/markdown; charset=utf-8", article_blob)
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
    output_blob = buffer.getvalue()
    output_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    if request is not None:
        record_product_generation("word", x_product_token, title, filename, output_mime, output_blob)
        mark_product_order_used("word", x_product_token)

    return file_response(output_blob, filename, output_mime)


# PPT视觉设计体系：同一风格下提供多种结构化版式
def get_design_name(style, design_id):
    names = {
        "科技风": ["未来仪表盘", "数字实验室", "沉浸式数据叙事", "科技产品发布"],
        "商务风": ["高管战略简报", "咨询报告", "品牌提案", "年度经营复盘"],
        "学术风": ["学术期刊", "研究答辩", "实验报告", "知识图谱"],
        "简约风": ["瑞士网格", "极简画册", "留白编辑", "现代主义排版"],
    }
    try:
        return names.get(style, names["科技风"])[int(design_id) % 4]
    except (ValueError, TypeError):
        return names.get(style, names["科技风"])[0]


# -----------------------------
# PPT生成接口
# -----------------------------

# Visual preview endpoint; final export reuses the confirmed slide JSON when supplied.
@app.post("/api/preview-pptx")
async def preview_pptx(
    title: str = Form(...),
    content: str = Form(...),
    style: str = Form("科技风"),
    design_id: str = Form(""),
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
        design_id = design_id if design_id in {"0", "1", "2", "3"} else str(secrets.randbelow(4))
        return {"success": True, "title": title, "style": style, "design_id": design_id, "design_name": get_design_name(style, design_id), "slides": slides}
    except Exception as exc:
        print(f"PPT预览生成失败：{type(exc).__name__}: {exc}", flush=True)
        return JSONResponse(status_code=500, content={"success": False, "detail": "PPT预览生成失败，请稍后重试"})

@app.post("/generate-pptx")
async def generate_pptx(
    title: str = Form(...),
    content: str = Form(...),
    style: str = Form("科技风"),
    slides_json: str = Form(""),
    design_id: str = Form(""),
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

    # 每次新生成随机选择同风格下的视觉变体；预览下载通过design_id保持一致
    design_id = design_id if design_id in {"0", "1", "2", "3"} else str(secrets.randbelow(4))
    design_variant = int(design_id)
    design_name = get_design_name(style, design_id)

    # 2. 设置PPT页面
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # 3. 主题配色与版式组件
    themes = {
        "科技风": {"bg": (9, 19, 38), "accent": (0, 190, 255), "title": (245, 249, 255), "text": (211, 226, 244), "card": (20, 39, 66), "muted": (117, 157, 193)},
        "商务风": {"bg": (242, 246, 251), "accent": (25, 83, 145), "title": (24, 43, 68), "text": (61, 76, 96), "card": (255, 255, 255), "muted": (120, 139, 160)},
        "学术风": {"bg": (244, 247, 242), "accent": (38, 112, 91), "title": (30, 61, 53), "text": (64, 83, 76), "card": (255, 255, 252), "muted": (126, 148, 135)},
        "简约风": {"bg": (249, 249, 247), "accent": (70, 83, 102), "title": (31, 38, 49), "text": (77, 86, 99), "card": (255, 255, 255), "muted": (145, 151, 160)}
    }
    theme = themes.get(style, themes["科技风"])

    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.xmlchemy import OxmlElement

    def add_text(slide, text, x, y, w, h, size, color, bold=False, align=PP_ALIGN.LEFT):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        frame = box.text_frame
        frame.word_wrap = True
        frame.margin_left = Inches(0.08)
        frame.margin_right = Inches(0.08)
        frame.margin_top = Inches(0.04)
        frame.margin_bottom = Inches(0.04)
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = frame.paragraphs[0]
        p.text = str(text)
        p.alignment = align
        p.font.name = "Microsoft YaHei"
        p.font.size = PPTPt(size)
        p.font.bold = bold
        p.font.color.rgb = PPTRGBColor(*color)
        return box

    def add_shape(slide, shape_type, x, y, w, h, fill, line=None):
        shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = PPTRGBColor(*fill)
        if line:
            shape.line.color.rgb = PPTRGBColor(*line)
        else:
            shape.line.fill.background()
        return shape

    def add_transition(slide, number):
        # PowerPoint原生页面切换效果；每页轮换不同效果，兼容常见桌面版PowerPoint/WPS。
        effects = [
            ("fade", None), ("push", "l"), ("wipe", "r"), ("split", "horz"),
            ("reveal", "r"), ("cover", "l"), ("pull", "r"), ("dissolve", None),
            ("randomBar", "vert"), ("wheel", None)
        ]
        effect, direction = effects[number % len(effects)]
        transition = OxmlElement("p:transition")
        transition.set("spd", "med" if number % 3 else "fast")
        transition.set("advClick", "1")
        child = OxmlElement("p:" + effect)
        if effect == "split":
            child.set("orient", "horz")
            child.set("dir", "out")
        elif direction:
            child.set("dir", direction)
        transition.append(child)
        # p:sld顺序：cSld、clrMapOvr、transition、timing、extLst
        slide._element.insert(2, transition)

    def add_header(slide, index, title_text):
        if style == "科技风":
            add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 0.16, 7.5, theme["accent"])
            add_text(slide, f"SYS / {index:02d}", 0.55, 0.42, 2.5, 0.28, 9, theme["accent"], True)
            add_text(slide, title_text, 0.72, 0.92, 11.7, 0.82, 28, theme["title"], True)
            add_shape(slide, MSO_SHAPE.RECTANGLE, 0.75, 1.92, 11.7, 0.025, theme["muted"])
        elif style == "商务风":
            add_text(slide, f"STRATEGY BRIEF / {index:02d}", 0.78, 0.42, 6.0, 0.25, 9, theme["muted"], True)
            add_text(slide, title_text, 0.78, 0.82, 10.8, 0.82, 27, theme["title"], True)
            add_shape(slide, MSO_SHAPE.RECTANGLE, 0.78, 1.78, 1.35, 0.10, theme["accent"])
            add_shape(slide, MSO_SHAPE.RECTANGLE, 2.20, 1.78, 10.35, 0.018, theme["muted"])
        elif style == "学术风":
            add_text(slide, f"研究章节 {index:02d}", 0.82, 0.38, 3.2, 0.30, 10, theme["accent"], True)
            add_text(slide, title_text, 0.82, 0.88, 11.4, 0.88, 26, theme["title"], True)
            add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 1.88, 11.7, 0.035, theme["accent"])
            add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 1.96, 11.7, 0.012, theme["muted"])
        else:
            add_text(slide, f"{index:02d} — {title_text}", 0.90, 0.70, 11.4, 0.82, 25, theme["title"], True)
            add_shape(slide, MSO_SHAPE.RECTANGLE, 0.90, 1.68, 0.48 + design_variant * 0.18, 0.045, theme["accent"])

    def add_footer(slide, index, total):
        add_text(slide, "AI DOCUMENT STUDIO", 0.72, 7.08, 3.0, 0.20, 8, theme["muted"])
        add_text(slide, f"{index:02d}  /  {total:02d}", 11.55, 7.04, 1.0, 0.25, 9, theme["muted"], align=PP_ALIGN.RIGHT)

    def add_visual_background(slide, index):
        """按风格绘制真正不同的背景构图；variant改变结构，不只是颜色。"""
        def translucent(shape, alpha):
            solid = shape.fill._xPr.solidFill
            if solid is not None and len(solid):
                alpha_node = OxmlElement("a:alpha")
                alpha_node.set("val", str(alpha))
                solid[0].append(alpha_node)

        variant = (design_variant + index) % 4
        bg = theme["bg"]
        accent = theme["accent"]
        muted = theme["muted"]
        pale = tuple(int(c * 0.16 + 255 * 0.84) for c in accent)
        mid = tuple(int(c * 0.42 + bg[i] * 0.58) for i, c in enumerate(accent))

        if style == "科技风":
            # 深色技术界面：网格、扫描线、芯片节点和同心环
            grid_color = (25, 48, 72)
            for x in range(0, 14):
                line = add_shape(slide, MSO_SHAPE.RECTANGLE, x * 1.02, 0, 0.012, 7.5, grid_color)
                translucent(line, 42000)
            for y in range(0, 9):
                line = add_shape(slide, MSO_SHAPE.RECTANGLE, 0, y * 0.94, 13.333, 0.012, grid_color)
                translucent(line, 42000)
            if variant == 0:
                for size, alpha in [(4.5, 9000), (3.4, 15000), (2.3, 23000)]:
                    ring = add_shape(slide, MSO_SHAPE.OVAL, 9.25 + (4.5-size)/2, 1.0 + (4.5-size)/2, size, size, accent)
                    ring.fill.background()
                    ring.line.color.rgb = PPTRGBColor(*accent)
                    ring.line.width = PPTPt(1.4)
                for x, y, w in [(0.8, 5.9, 3.0), (1.5, 6.35, 4.4), (8.8, 0.65, 3.6)]:
                    seg = add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, 0.025, accent)
                    translucent(seg, 42000)
            elif variant == 1:
                for x in [1.0, 2.2, 3.4, 10.2, 11.4, 12.4]:
                    node = add_shape(slide, MSO_SHAPE.OVAL, x, 0.9 + (int(x*10)%4)*1.1, 0.14, 0.14, accent)
                    translucent(node, 30000)
                    trace = add_shape(slide, MSO_SHAPE.RECTANGLE, x+0.06, 1.04, 0.025, 4.9, accent)
                    translucent(trace, 48000)
                panel = add_shape(slide, MSO_SHAPE.RECTANGLE, 9.25, 0.5, 3.45, 6.4, (15, 34, 57))
                translucent(panel, 28000)
            elif variant == 2:
                for j in range(8):
                    bar = add_shape(slide, MSO_SHAPE.RECTANGLE, 8.7+j*0.48, 0.5, 0.12, 5.9, accent)
                    translucent(bar, 14000 + (j%3)*5000)
                for x, y in [(1.0,1.0),(2.0,1.8),(3.0,2.6),(4.0,3.4)]:
                    dot = add_shape(slide, MSO_SHAPE.OVAL, x, y, 0.22, 0.22, accent)
                    translucent(dot, 18000)
            else:
                for size in [5.2, 4.2, 3.2, 2.2]:
                    ring = add_shape(slide, MSO_SHAPE.OVAL, 9.2+(5.2-size)/2, 1.0+(5.2-size)/2, size, size, accent)
                    ring.fill.background()
                    ring.line.color.rgb = PPTRGBColor(*accent)
                    ring.line.width = PPTPt(1.1)
                for j in range(6):
                    block = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.8+j*0.65, 6.35, 0.38, 0.10, accent)
                    translucent(block, 18000 + j*3500)

        elif style == "商务风":
            # 咨询报告/商业杂志：大版面色块、侧栏、底部信息带和切角构图
            if variant == 0:
                slab = add_shape(slide, MSO_SHAPE.RECTANGLE, 9.65, 0, 3.683, 7.5, pale)
                translucent(slab, 52000)
                band = add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 6.72, 13.333, 0.78, accent)
                translucent(band, 17000)
                block = add_shape(slide, MSO_SHAPE.RECTANGLE, 10.25, 0.65, 2.25, 1.15, accent)
                translucent(block, 18000)
            elif variant == 1:
                slab = add_shape(slide, MSO_SHAPE.PARALLELOGRAM, 8.65, -0.35, 4.9, 8.2, pale)
                translucent(slab, 36000)
                for j in range(4):
                    rule = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.8, 5.65+j*0.25, 7.3-j*0.8, 0.035, accent)
                    translucent(rule, 22000)
                block = add_shape(slide, MSO_SHAPE.RECTANGLE, 11.45, 0.75, 0.85, 0.85, accent)
                translucent(block, 15000)
            elif variant == 2:
                top = add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 1.05, accent)
                translucent(top, 13000)
                side = add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 1.05, 0.42, 6.45, accent)
                translucent(side, 22000)
                panel = add_shape(slide, MSO_SHAPE.RECTANGLE, 9.4, 4.5, 3.933, 3.0, pale)
                translucent(panel, 43000)
            else:
                left = add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 2.4, 7.5, accent)
                translucent(left, 10000)
                large = add_shape(slide, MSO_SHAPE.OVAL, 9.3, 4.5, 4.8, 4.8, pale)
                translucent(large, 35000)
                rule = add_shape(slide, MSO_SHAPE.RECTANGLE, 3.0, 6.7, 8.8, 0.045, accent)
                translucent(rule, 18000)

        elif style == "学术风":
            # 学术期刊/论文版式：页边线、基线网格、图表框和章节标记
            margin = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.58, 0, 0.025, 7.5, accent)
            translucent(margin, 32000)
            if variant == 0:
                for y in [0.72, 1.18, 6.65, 6.92]:
                    rule = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, y, 11.7, 0.018, muted)
                    translucent(rule, 26000)
                for x in [10.6, 11.15, 11.7, 12.25]:
                    tick = add_shape(slide, MSO_SHAPE.RECTANGLE, x, 0.72, 0.018, 0.42, accent)
                    translucent(tick, 22000)
            elif variant == 1:
                panel = add_shape(slide, MSO_SHAPE.RECTANGLE, 9.25, 0.65, 3.2, 5.95, pale)
                translucent(panel, 33000)
                for j in range(7):
                    rule = add_shape(slide, MSO_SHAPE.RECTANGLE, 9.6, 1.2+j*0.65, 2.5, 0.018, muted)
                    translucent(rule, 26000)
                for j in range(5):
                    bar = add_shape(slide, MSO_SHAPE.RECTANGLE, 10.0+j*0.42, 5.55-(j%3)*0.35, 0.18, 0.55+(j%3)*0.35, accent)
                    translucent(bar, 22000)
            elif variant == 2:
                for x in range(1, 13):
                    for y in range(1, 7):
                        dot = add_shape(slide, MSO_SHAPE.OVAL, x*0.92, y*0.92, 0.035, 0.035, muted)
                        translucent(dot, 20000)
                corner = add_shape(slide, MSO_SHAPE.RECTANGLE, 10.2, 0.75, 2.2, 0.025, accent)
                translucent(corner, 26000)
            else:
                top = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 0.72, 11.7, 0.10, accent)
                translucent(top, 18000)
                side = add_shape(slide, MSO_SHAPE.RECTANGLE, 11.95, 0.82, 0.025, 5.7, accent)
                translucent(side, 26000)
                for j in range(3):
                    rule = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 6.25+j*0.16, 7.8+j*0.9, 0.018, muted)
                    translucent(rule, 25000)

        else:
            # 瑞士极简：大留白、非对称单色几何体，不使用卡片式背景装饰
            if variant == 0:
                block = add_shape(slide, MSO_SHAPE.RECTANGLE, 10.75, 0, 2.583, 7.5, pale)
                translucent(block, 35000)
                accent_line = add_shape(slide, MSO_SHAPE.RECTANGLE, 0.92, 6.82, 8.6, 0.035, accent)
                translucent(accent_line, 26000)
            elif variant == 1:
                circle = add_shape(slide, MSO_SHAPE.OVAL, 9.1, -1.55, 5.7, 5.7, pale)
                translucent(circle, 32000)
                small = add_shape(slide, MSO_SHAPE.OVAL, 11.0, 4.95, 1.25, 1.25, accent)
                translucent(small, 18000)
            elif variant == 2:
                slab = add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 5.9, 13.333, 1.6, pale)
                translucent(slab, 28000)
                vertical = add_shape(slide, MSO_SHAPE.RECTANGLE, 11.9, 0.7, 0.055, 4.7, accent)
                translucent(vertical, 20000)
            else:
                circle = add_shape(slide, MSO_SHAPE.OVAL, -2.1, 4.5, 5.0, 5.0, pale)
                translucent(circle, 32000)
                block = add_shape(slide, MSO_SHAPE.RECTANGLE, 10.0, 0, 3.333, 0.22, accent)
                translucent(block, 18000)


    # 4. 逐页生成：根据内容类型切换版式，而不是重复同一种项目符号页
    for index, item in enumerate(slides_data):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide_type = item["type"]
        slide_title = item["title"]
        points = item["points"][:6]
        subtitle = item.get("subtitle", "")
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = PPTRGBColor(*theme["bg"])
        add_visual_background(slide, index)

        if index == 0 or slide_type == "cover":
            if style == "科技风":
                if design_variant == 0:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 8.55, 0, 4.78, 7.5, theme["card"])
                    add_shape(slide, MSO_SHAPE.OVAL, 9.25, 1.05, 3.0, 3.0, theme["accent"])
                    add_shape(slide, MSO_SHAPE.OVAL, 10.0, 1.80, 1.5, 1.5, theme["bg"])
                    title_x, title_y, title_w = 0.95, 2.0, 7.2
                elif design_variant == 1:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 5.65, 11.4, 0.035, theme["accent"])
                    for j in range(12):
                        add_shape(slide, MSO_SHAPE.RECTANGLE, 8.4+j*0.30, 4.55-(j%4)*0.25, 0.10, 0.7+(j%4)*0.25, theme["accent"])
                    title_x, title_y, title_w = 0.95, 1.75, 10.8
                elif design_variant == 2:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 9.45, 0.7, 2.9, 5.9, theme["card"])
                    for j in range(5):
                        add_shape(slide, MSO_SHAPE.RECTANGLE, 9.9, 1.35+j*0.85, 1.9, 0.045, theme["accent"])
                    title_x, title_y, title_w = 0.95, 2.35, 7.8
                else:
                    add_shape(slide, MSO_SHAPE.OVAL, 8.7, 0.6, 4.0, 4.0, theme["accent"])
                    add_shape(slide, MSO_SHAPE.OVAL, 9.45, 1.35, 2.5, 2.5, theme["bg"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 5.9, 6.5, 0.05, theme["accent"])
                    title_x, title_y, title_w = 1.15, 2.25, 9.8
                add_text(slide, "FUTURE / SYSTEM", 0.95, 1.15, 6.8, 0.35, 12, theme["accent"], True)
                add_text(slide, slide_title, title_x, title_y, title_w, 1.65, 35, theme["title"], True)
                if subtitle: add_text(slide, subtitle, title_x+0.04, title_y+1.85, min(title_w, 7.2), 0.72, 16, theme["text"])
                add_text(slide, f"TECH REPORT / {design_variant+1:02d}", 1.0, 6.65, 6.8, 0.30, 10, theme["muted"])
            elif style == "商务风":
                if design_variant == 0:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 4.15, 7.5, theme["accent"])
                    add_text(slide, "EXECUTIVE PRESENTATION", 0.55, 1.0, 3.1, 1.0, 13, theme["card"], True)
                    add_text(slide, f"BRIEF / {design_variant+1:02d}", 0.65, 5.9, 3.0, 0.35, 10, theme["card"], True)
                    title_x, title_y, title_w = 4.85, 1.55, 7.5
                elif design_variant == 1:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 1.15, theme["accent"])
                    add_text(slide, "BUSINESS REVIEW  /  EXECUTIVE SUMMARY", 0.85, 0.42, 8.5, 0.32, 11, theme["card"], True)
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 9.4, 2.1, 3.1, 3.8, theme["card"])
                    title_x, title_y, title_w = 0.95, 2.15, 7.8
                elif design_variant == 2:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.85, 0.85, 0.12, 5.9, theme["accent"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 8.8, 0, 4.533, 7.5, theme["card"])
                    add_text(slide, "STRATEGY / INSIGHT", 9.35, 1.15, 3.2, 0.45, 12, theme["accent"], True)
                    title_x, title_y, title_w = 1.35, 2.05, 7.0
                else:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 5.85, 13.333, 1.65, theme["accent"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 9.75, 0.7, 2.7, 3.7, theme["card"])
                    title_x, title_y, title_w = 0.95, 1.55, 8.2
                add_text(slide, slide_title, title_x, title_y, title_w, 1.75, 33, theme["title"], True)
                if subtitle: add_text(slide, subtitle, title_x+0.05, title_y+2.0, min(title_w, 7.0), 0.82, 16, theme["text"])
                add_shape(slide, MSO_SHAPE.RECTANGLE, title_x, 5.55, 1.2+design_variant*0.3, 0.075, theme["accent"])
            elif style == "学术风":
                if design_variant == 0:
                    add_text(slide, "研究报告 / 学术交流", 0.95, 0.95, 7.5, 0.35, 12, theme["accent"], True)
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 3.72, 11.2, 0.035, theme["accent"])
                    title_x, title_y, title_w = 0.95, 1.85, 10.8
                elif design_variant == 1:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 9.35, 0.75, 2.9, 5.85, theme["card"])
                    for j in range(5):
                        add_shape(slide, MSO_SHAPE.RECTANGLE, 9.75, 1.35+j*0.82, 2.1, 0.018, theme["muted"])
                    title_x, title_y, title_w = 0.95, 2.05, 7.8
                elif design_variant == 2:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 1.05, 11.2, 0.09, theme["accent"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 5.95, 11.2, 0.018, theme["muted"])
                    title_x, title_y, title_w = 0.95, 2.15, 10.8
                else:
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 0.95, 3.2, 0.045, theme["accent"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 10.8, 0.95, 1.35, 5.7, theme["card"])
                    title_x, title_y, title_w = 0.95, 2.25, 8.9
                add_text(slide, "研究报告 / 学术交流", 0.95, 0.95, 7.5, 0.35, 12, theme["accent"], True)
                add_text(slide, slide_title, title_x, title_y, title_w, 1.55, 32, theme["title"], True)
                add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 4.15, 10.8, 0.025, theme["muted"])
                if subtitle: add_text(slide, subtitle, 0.98, 4.55, 9.8, 0.8, 16, theme["text"])
                add_text(slide, f"研究综述 · 方法 · 结论 / {design_variant+1:02d}", 0.98, 6.55, 9.0, 0.30, 10, theme["muted"])
            else:
                if design_variant == 0:
                    title_x, title_y, title_w = 0.95, 2.0, 10.8
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 10.9, 0, 2.433, 7.5, theme["card"])
                elif design_variant == 1:
                    title_x, title_y, title_w = 1.25, 2.35, 9.9
                    add_shape(slide, MSO_SHAPE.OVAL, 9.6, -0.8, 4.1, 4.1, theme["card"])
                elif design_variant == 2:
                    title_x, title_y, title_w = 0.95, 1.55, 8.6
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 5.95, 13.333, 1.55, theme["card"])
                else:
                    title_x, title_y, title_w = 1.0, 2.55, 10.2
                    add_shape(slide, MSO_SHAPE.OVAL, -2.0, 4.7, 4.5, 4.5, theme["card"])
                add_text(slide, f"{design_variant+1:02d} / PRESENTATION", 0.95, 1.15, 3.0, 0.35, 10, theme["muted"], True)
                add_text(slide, slide_title, title_x, title_y, title_w, 1.8, 36, theme["title"], True)
                if subtitle: add_text(slide, subtitle, title_x+0.03, title_y+1.95, min(title_w, 8.7), 0.75, 16, theme["text"])
                add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 6.65, 0.75+design_variant*0.4, 0.055, theme["accent"])
        elif slide_type == "summary":
            # 总结页保留前面绘制的风格背景，并按风格使用不同的信息组织方式
            add_text(slide, "KEY TAKEAWAYS" if style != "学术风" else "研究结论", 0.9, 0.58, 8.0, 0.35, 11, theme["accent"], True)
            add_text(slide, slide_title, 0.9, 1.05, 11.4, 0.82, 28, theme["title"], True)
            if style == "科技风":
                # 控制台式纵向结论列表 + 右侧状态轨道
                rail = add_shape(slide, MSO_SHAPE.RECTANGLE, 10.75, 2.25, 1.65, 3.9, theme["card"], theme["muted"])
                for j, point in enumerate(points[:4]):
                    y = 2.35 + j * 0.91
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, y, 9.15, 0.68, theme["card"], theme["muted"])
                    add_text(slide, f"0{j+1} / DATA", 1.16, y+0.08, 1.45, 0.45, 10, theme["accent"], True)
                    add_text(slide, point, 2.65, y+0.06, 7.15, 0.52, 14, theme["text"])
                    add_shape(slide, MSO_SHAPE.OVAL, 11.28, y+0.22, 0.16, 0.16, theme["accent"])
            elif style == "商务风":
                # 管理咨询式2×2重点结论版面
                for j, point in enumerate(points[:4]):
                    x = 0.95 + (j % 2) * 5.85
                    y = 2.35 + (j // 2) * 1.85
                    add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, 5.45, 1.48, theme["card"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, 0.10, 1.48, theme["accent"])
                    add_text(slide, f"0{j+1}", x+0.30, y+0.18, 0.75, 0.45, 22, theme["accent"], True)
                    add_text(slide, point, x+1.12, y+0.18, 4.05, 1.08, 16, theme["text"], j == 0)
            elif style == "学术风":
                # 期刊论文式发现列表，强调层级与证据陈述
                for j, point in enumerate(points[:4]):
                    y = 2.30 + j * 0.96
                    add_text(slide, f"结论 {j+1}", 1.02, y+0.04, 1.55, 0.42, 12, theme["accent"], True)
                    add_text(slide, point, 2.70, y, 9.2, 0.62, 15, theme["text"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 1.0, y+0.73, 11.25, 0.018, theme["muted"])
            else:
                # 极简编辑式大字号序列，弱化卡片和边框
                for j, point in enumerate(points[:4]):
                    y = 2.30 + j * 0.98
                    add_text(slide, f"{j+1:02d}", 1.02, y, 0.75, 0.58, 20, theme["accent"], True)
                    add_text(slide, point, 2.05, y+0.02, 9.7, 0.58, 17, theme["text"], j == 0)
                    if j < min(len(points), 4)-1:
                        add_shape(slide, MSO_SHAPE.RECTANGLE, 2.05, y+0.72, 9.7, 0.012, theme["muted"])

        else:
            custom_types = {"section", "diagram", "matrix", "chart"}
            if slide_type not in custom_types:
                add_header(slide, index + 1, slide_title)
            if subtitle and slide_type not in custom_types:
                add_text(slide, subtitle, 0.78, 1.88, 11.7, 0.42, 11, theme["muted"])

            if slide_type == "section":
                # 章节过渡页：以大号章节编号和强留白打断连续信息页
                chapter_no = max(1, index)
                if style == "科技风":
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 2.18, 0.14, 3.55, theme["accent"])
                    add_text(slide, f"MODULE / {chapter_no:02d}", 1.25, 2.12, 4.2, 0.42, 12, theme["accent"], True)
                    add_text(slide, slide_title, 1.20, 2.78, 10.5, 1.35, 34, theme["title"], True)
                    add_text(slide, subtitle or "核心内容展开", 1.25, 4.42, 8.8, 0.62, 16, theme["text"])
                    for k in range(5):
                        add_shape(slide, MSO_SHAPE.RECTANGLE, 9.65+k*0.42, 5.65, 0.18, 0.18+(k%2)*0.22, theme["accent"])
                elif style == "商务风":
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 2.15, 2.0, 3.55, theme["accent"])
                    add_text(slide, f"PART\n{chapter_no:02d}", 1.05, 2.75, 1.55, 1.3, 25, theme["card"], True, PP_ALIGN.CENTER)
                    add_text(slide, slide_title, 3.35, 2.72, 8.4, 1.35, 32, theme["title"], True)
                    add_text(slide, subtitle or "关键议题与行动方向", 3.42, 4.35, 7.8, 0.65, 15, theme["text"])
                elif style == "学术风":
                    add_text(slide, f"SECTION {chapter_no:02d}  /  研究章节", 0.95, 2.15, 8.0, 0.4, 12, theme["accent"], True)
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 2.78, 0.85, 0.055, theme["accent"])
                    add_text(slide, slide_title, 0.95, 3.15, 10.5, 1.25, 32, theme["title"], True)
                    add_text(slide, subtitle or "本章节内容提要", 0.98, 4.72, 9.0, 0.55, 15, theme["text"])
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, 5.75, 11.1, 0.018, theme["muted"])
                else:
                    add_text(slide, f"{chapter_no:02d}", 0.95, 2.05, 2.2, 1.65, 64, theme["accent"], True)
                    add_shape(slide, MSO_SHAPE.RECTANGLE, 3.05, 2.35, 0.025, 2.9, theme["muted"])
                    add_text(slide, slide_title, 3.55, 2.62, 8.4, 1.25, 32, theme["title"], True)
                    add_text(slide, subtitle or "章节重点", 3.6, 4.15, 7.4, 0.62, 15, theme["text"])
            elif slide_type == "diagram":
                # 中心主题 + 环绕关系节点；不是把要点继续堆成卡片
                nodes = points[:5] or [subtitle or slide_title]
                cx, cy = 6.65, 4.15
                center_color = theme["accent"]
                add_shape(slide, MSO_SHAPE.OVAL, cx-1.05, cy-0.72, 2.1, 1.44, center_color)
                add_text(slide, slide_title[:18], cx-0.88, cy-0.48, 1.76, 0.92, 15, theme["bg"] if style == "科技风" else (255,255,255), True, PP_ALIGN.CENTER)
                import math
                radius_x, radius_y = 4.25, 1.72
                node_positions = []
                for j, point in enumerate(nodes):
                    angle = -math.pi/2 + (2*math.pi*j/len(nodes))
                    nx = cx + math.cos(angle)*radius_x
                    ny = cy + math.sin(angle)*radius_y
                    node_positions.append((nx, ny))
                for nx, ny in node_positions:
                    connector = slide.shapes.add_connector(
                        MSO_CONNECTOR.STRAIGHT,
                        Inches(cx), Inches(cy), Inches(nx), Inches(ny)
                    )
                    connector.line.color.rgb = PPTRGBColor(*theme["muted"])
                    connector.line.width = PPTPt(1.35)
                for j, point in enumerate(nodes):
                    nx, ny = node_positions[j]
                    add_shape(slide, MSO_SHAPE.OVAL, nx-0.07, ny-0.07, 0.14, 0.14, theme["accent"])
                    box_w, box_h = 2.55, 0.88
                    bx = min(10.55, max(0.25, nx-box_w/2))
                    by = min(5.72, max(2.25, ny-0.44))
                    add_shape(slide, MSO_SHAPE.RECTANGLE, bx, by, box_w, box_h, theme["card"], theme["muted"])
                    add_text(slide, f"{j+1:02d}", bx+0.10, by+0.08, 0.42, 0.25, 9, theme["accent"], True)
                    add_text(slide, point, bx+0.12, by+0.32, box_w-0.24, 0.48, 11, theme["text"], True)
            elif slide_type == "matrix":
                # 2x2矩阵：用于维度分析、优先级、利弊或四类归纳
                matrix_points = points[:4]
                labels = ["01 / 维度一", "02 / 维度二", "03 / 维度三", "04 / 维度四"]
                for j, point in enumerate(matrix_points):
                    col, row = j % 2, j // 2
                    x, y = 0.95 + col*5.85, 2.42 + row*1.82
                    if style == "简约风":
                        add_text(slide, f"0{j+1}", x, y, 0.82, 0.72, 30, theme["accent"], True)
                        add_text(slide, point, x+0.95, y+0.04, 4.05, 0.92, 16, theme["text"], j == 0)
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y+1.18, 5.1, 0.018, theme["muted"])
                    else:
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, 5.35, 1.48, theme["card"], theme["muted"])
                        add_text(slide, labels[j], x+0.22, y+0.14, 4.85, 0.28, 10, theme["accent"], True)
                        add_text(slide, point, x+0.22, y+0.52, 4.88, 0.78, 15, theme["text"], j == 0)
            elif slide_type == "chart":
                # 只从模型给出的原文要点提取数值，不生成或猜测数据
                chart_rows = []
                for point in points[:6]:
                    match = re.search(r"[-+]?\d+(?:\.\d+)?", point.replace(",", ""))
                    if match:
                        try:
                            chart_rows.append((point, float(match.group(0))))
                        except ValueError:
                            pass
                chart_rows = chart_rows[:6]
                if len(chart_rows) >= 2:
                    max_value = max(abs(value) for _, value in chart_rows) or 1.0
                    chart_left, chart_top, chart_width = 3.25, 2.45, 7.75
                    row_gap = min(0.72, 3.9 / len(chart_rows))
                    for j, (label, value) in enumerate(chart_rows):
                        y = chart_top + j * row_gap
                        add_text(slide, label[:28], 0.95, y+0.02, 2.15, 0.42, 11, theme["text"])
                        bar_w = max(0.08, chart_width * abs(value) / max_value)
                        add_shape(slide, MSO_SHAPE.RECTANGLE, chart_left, y+0.08, bar_w, 0.28, theme["accent"])
                        add_text(slide, f"{value:g}", min(11.15, chart_left+bar_w+0.12), y+0.01, 1.0, 0.38, 12, theme["title"], True)
                else:
                    add_text(slide, "原始材料中缺少至少两项可比较的数值，未生成数据图表。", 1.15, 2.75, 10.8, 0.8, 19, theme["title"], True)
                    for j, point in enumerate(points[:4]):
                        add_text(slide, f"—  {point}", 1.2, 3.75+j*0.55, 10.5, 0.42, 13, theme["text"])
            elif slide_type == "quote":
                quote = points[0] if points else subtitle or slide_title
                add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, 2.55, 11.4, 3.0, theme["card"], theme["accent"])
                add_text(slide, "“", 1.35, 2.55, 1.0, 1.0, 58, theme["accent"], True)
                add_text(slide, quote, 2.05, 3.10, 9.3, 1.55, 25, theme["title"], True, PP_ALIGN.CENTER)
                if len(points) > 1:
                    add_text(slide, points[1], 2.0, 4.85, 9.4, 0.45, 12, theme["muted"], align=PP_ALIGN.CENTER)
            elif slide_type == "comparison":
                mid = max(1, (len(points) + 1) // 2)
                groups = [points[:mid], points[mid:]]
                labels = ["方案 / 视角 A", "方案 / 视角 B"]
                for col, group in enumerate(groups):
                    x = 0.82 + col * 6.05
                    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, 2.55, 5.72, 3.55, theme["card"], theme["accent"])
                    add_text(slide, labels[col], x + 0.28, 2.76, 5.15, 0.45, 15, theme["accent"], True)
                    for j, point in enumerate(group[:3]):
                        add_text(slide, f"•  {point}", x + 0.30, 3.40 + j * 0.78, 5.08, 0.62, 14, theme["text"])
            elif slide_type in {"process", "timeline"}:
                count = max(1, min(len(points), 5))
                gap = 11.65 / count
                y_line = 4.0 if slide_type == "timeline" else 3.65
                add_shape(slide, MSO_SHAPE.RECTANGLE, 0.85, y_line, 11.65, 0.045, theme["accent"])
                for j, point in enumerate(points[:5]):
                    x = 0.95 + j * gap
                    add_shape(slide, MSO_SHAPE.OVAL, x, y_line - 0.16, 0.36, 0.36, theme["accent"])
                    card_y = 2.48 if j % 2 == 0 else 4.38
                    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x - 0.18, card_y, max(1.8, gap - 0.22), 1.12, theme["card"], theme["accent"])
                    add_text(slide, f"STEP {j+1:02d}", x - 0.04, card_y + 0.08, gap - 0.48, 0.24, 9, theme["accent"], True)
                    add_text(slide, point, x - 0.04, card_y + 0.36, gap - 0.48, 0.62, 11, theme["text"], True)
            elif slide_type == "stats":
                count = max(1, min(len(points), 4))
                card_w = 11.55 / count - 0.15
                for j, point in enumerate(points[:4]):
                    x = 0.82 + j * (card_w + 0.15)
                    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, 2.72, card_w, 2.55, theme["card"], theme["accent"])
                    add_text(slide, f"0{j+1}", x + 0.22, 2.92, card_w - 0.44, 0.45, 13, theme["accent"], True)
                    add_text(slide, point, x + 0.22, 3.55, card_w - 0.44, 1.35, 18, theme["title"], True, PP_ALIGN.CENTER)
            else:
                # 内容页按页序交替：左右分栏、三列重点卡片、横向大卡片
                count = max(1, min(len(points), 6))
                if count >= 4 and index % 2 == 0:
                    positions = [(0.82,2.55),(6.72,2.55),(0.82,4.42),(6.72,4.42)]
                    card_w, card_h = 5.72, 1.55
                elif count == 3:
                    positions = [(0.82,2.85),(4.72,2.85),(8.62,2.85)]
                    card_w, card_h = 3.70, 2.25
                else:
                    positions = [(0.82,2.55 + j*0.88) for j in range(count)]
                    card_w, card_h = 11.55, 0.70
                # 同一风格下的四种构图：常规卡片、横向目录、错位网格、主次分栏
                if design_variant == 1 and count >= 3:
                    positions = [(0.82, 2.48 + j * 0.62) for j in range(count)]
                    card_w, card_h = 11.55, 0.50
                elif design_variant == 2 and count >= 3:
                    positions = [(0.82 + (j % 2) * 5.90, 2.55 + (j // 2) * 1.35 + (j % 2) * 0.22) for j in range(count)]
                    card_w, card_h = 5.55, 1.12
                elif design_variant == 3 and count >= 3:
                    positions = [(0.82, 2.55)] + [(6.72, 2.55 + (j-1) * 0.88) for j in range(1, count)]
                    card_w, card_h = 5.55, 0.72
                for j, point in enumerate(points[:count]):
                    x, y = positions[j]
                    if style == "科技风":
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, card_h, theme["card"], theme["muted"])
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, 0.07, card_h, theme["accent"])
                        add_text(slide, f"NODE {j+1:02d}", x + 0.22, y + 0.10, card_w - 0.4, 0.30, 9, theme["accent"], True)
                        add_text(slide, point, x + 0.22, y + 0.42, card_w - 0.42, card_h - 0.52, 15, theme["text"], True)
                    elif style == "商务风":
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, card_h, theme["card"])
                        add_text(slide, f"{j+1:02d}", x + 0.20, y + 0.12, 0.65, 0.45, 22, theme["accent"], True)
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x + 0.95, y + 0.18, 0.025, card_h - 0.36, theme["muted"])
                        add_text(slide, point, x + 1.15, y + 0.12, card_w - 1.35, card_h - 0.24, 15, theme["text"], j == 0)
                    elif style == "学术风":
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, card_h, theme["card"])
                        add_text(slide, f"观点 {j+1}", x + 0.16, y + 0.08, card_w - 0.32, 0.28, 10, theme["accent"], True)
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x + 0.16, y + 0.42, card_w - 0.32, 0.018, theme["muted"])
                        add_text(slide, point, x + 0.16, y + 0.50, card_w - 0.32, card_h - 0.58, 14, theme["text"])
                    else:
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, card_h, theme["card"])
                        add_text(slide, f"{j+1:02d}", x + 0.12, y + 0.10, 0.50, 0.38, 12, theme["accent"], True)
                        add_shape(slide, MSO_SHAPE.RECTANGLE, x + 0.72, y + 0.16, 0.018, card_h - 0.32, theme["muted"])
                        add_text(slide, point, x + 0.92, y + 0.08, card_w - 1.10, card_h - 0.16, 15, theme["text"], j == 0)
        add_footer(slide, index + 1, len(slides_data))
        add_transition(slide, index)

    # 5. 保存PPT
    buffer = BytesIO()
    prs.save(buffer)

    filename = clean_filename(title) + ".pptx"
    output_blob = buffer.getvalue()
    output_mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

    if request is not None:
        record_product_generation("ppt", x_product_token, title, filename, output_mime, output_blob)
        mark_product_order_used("ppt", x_product_token)

    return file_response(output_blob, filename, output_mime)