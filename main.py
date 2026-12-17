import os
import re
from urllib.parse import quote

import httpx
from fastapi import FastAPI, Form
from fastapi.responses import HTMLResponse, JSONResponse, Response
from docx import Document
from docx.shared import Pt, RGBColor
from pptx import Presentation
from pptx.util import Inches, Pt as PPTPt


app = FastAPI(title="AI文档工作室", version="0.3.1")

API_KEY = os.getenv("AI_API_KEY", "")
BASE_URL = os.getenv("AI_BASE_URL", "https://api.siliconflow.cn/v1").rstrip("/")
MODEL = os.getenv("AI_MODEL", "XingChenAGI/Xing4.1-Preview")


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

    url = f"{BASE_URL}/chat/completions"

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
            {
                "role": "user",
                "content": prompt
            }
        ],
        "temperature": 0.7,
        "max_tokens": 6000
    }

    async with httpx.AsyncClient(timeout=180) as client:
        response = await client.post(
            url,
            headers=headers,
            json=payload
        )

    if response.status_code != 200:
        print(
            f"AI API错误，状态码：{response.status_code}，返回：{response.text[:1000]}",
            flush=True
        )
        raise ValueError("AI服务请求失败")

    result = response.json()

    try:
        return result["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError):
        raise ValueError("AI返回内容格式异常，请重新尝试")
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

</style>
</head>

<body>

<div class="container">

    <div class="header">
        <h1>AI文档工作室</h1>
        <p>让AI帮助你完成写作、Word文档和PPT制作</p>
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

        <form action="/generate-docx" method="post">

            <label>文档标题</label>
            <input name="title" placeholder="请输入文档标题" required>

            <label>文档内容</label>
            <textarea name="content" placeholder="可以直接输入内容，也可以使用上方AI生成内容" required></textarea>

            <button type="submit">下载Word文档</button>

        </form>
    </div>


    <div class="card">
        <h2>三、生成PPT</h2>

        <form action="/generate-pptx" method="post">

            <label>PPT标题</label>
            <input name="title" placeholder="请输入PPT标题" required>

            <label>PPT内容</label>
            <textarea name="content" placeholder="请输入PPT内容，每段内容可以用空行分隔" required></textarea>

            <button type="submit" class="secondary">下载PPT</button>

        </form>
    </div>

    <div class="footer">
        AI文档工作室 V0.3.1
    </div>

</div>


<script>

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
    status.textContent = "AI正在创作，请稍候……";

    document.getElementById("previewArea").style.display = "none";

    try {

        const formData = new FormData();

        formData.append("topic", topic);
        formData.append("requirements", requirements);
        formData.append("length", length);

        const response = await fetch("/ai-write", {
            method: "POST",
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
        "version": "0.3.1",
        "ai_api_configured": bool(API_KEY),
        "model": MODEL
    }


# -----------------------------
# AI写作接口
# -----------------------------

@app.post("/ai-write")
async def ai_write(
    topic: str = Form(...),
    requirements: str = Form(""),
    length: str = Form("1500")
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
    action: str = Form(...)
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
    content: str = Form(...)
):

    title = title.strip() or "AI生成文档"

    doc = Document()

    # 页面边距
    section = doc.sections[0]
    section.top_margin = Inches(0.9)
    section.bottom_margin = Inches(0.9)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)

    # 正文默认字体
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(11)

    # 标题
    heading = doc.add_heading(title, level=0)
    heading.alignment = 1

    # 正文Markdown解析
    add_markdown_to_docx(doc, content)

    # 统一设置中文字体
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            run.font.name = "宋体"

    from io import BytesIO

    buffer = BytesIO()
    doc.save(buffer)

    filename = clean_filename(title) + ".docx"

    return file_response(
        buffer.getvalue(),
        filename,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


# -----------------------------
# PPT生成接口
# -----------------------------

@app.post("/generate-pptx")
async def generate_pptx(
    title: str = Form(...),
    content: str = Form(...)
):

    prs = Presentation()

    # 封面
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title

    if slide.placeholders:
        try:
            slide.placeholders[1].text = "AI文档工作室生成"
        except (KeyError, IndexError):
            pass

    # 按空行拆分内容
    sections = [
        part.strip()
        for part in re.split(r"\\n\\s*\\n", content)
        if part.strip()
    ]

    if not sections:
        sections = [content]

    for index, section_text in enumerate(sections):

        slide = prs.slides.add_slide(prs.slide_layouts[1])

        lines = section_text.splitlines()

        slide_title = lines[0].strip()

        slide_title = re.sub(r"^#{1,3}\\s*", "", slide_title)

        slide.shapes.title.text = slide_title[:80]

        body = slide.placeholders[1].text_frame
        body.clear()

        for line in lines[1:]:

            text = line.strip()

            if not text:
                continue

            text = re.sub(r"^[-*+]\\s*", "", text)
            text = re.sub(r"^\\d+[.、]\\s*", "", text)
            text = re.sub(r"^#{1,3}\\s*", "", text)
            text = text.replace("**", "").replace("*", "")

            paragraph = body.add_paragraph()
            paragraph.text = text
            paragraph.font.size = PPTPt(20)

    from io import BytesIO

    buffer = BytesIO()
    prs.save(buffer)

    filename = clean_filename(title) + ".pptx"

    return file_response(
        buffer.getvalue(),
        filename,
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )
