import os
import re
from io import BytesIO
from urllib.parse import quote

from fastapi import FastAPI, Form
from fastapi.responses import HTMLResponse, StreamingResponse, JSONResponse
from docx import Document
from docx.shared import Pt
from pptx import Presentation
from pptx.util import Inches, Pt as PPTPt


app = FastAPI(title="AI文档工作室", version="0.2.0")

MAX_CONTENT_LENGTH = 12000
MAX_TITLE_LENGTH = 100


def clean_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]', "", name).strip()
    return name[:MAX_TITLE_LENGTH] or "未命名文档"


def check_input(title: str, content: str):
    title = (title or "").strip()
    content = (content or "").strip()

    if not title:
        raise ValueError("请输入标题。")

    if not content:
        raise ValueError("请输入正文内容。")

    if len(title) > MAX_TITLE_LENGTH:
        raise ValueError("标题不能超过100个字符。")

    if len(content) > MAX_CONTENT_LENGTH:
        raise ValueError("正文不能超过12000个字符。")

    return title, content


def split_content(content: str):
    parts = [
        item.strip()
        for item in re.split(r"\n\s*\n", content)
        if item.strip()
    ]

    if not parts:
        parts = [content.strip()]

    return parts[:30]


def make_download_response(data, filename, media_type):
    filename = clean_filename(filename)

    headers = {
        "Content-Disposition": (
            f"attachment; filename=document; "
            f"filename*=UTF-8''{quote(filename)}"
        )
    }

    return StreamingResponse(
        BytesIO(data),
        media_type=media_type,
        headers=headers
    )


@app.get("/", response_class=HTMLResponse)
async def home():
    return HTMLResponse("""
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>AI文档工作室</title>
<style>
*{box-sizing:border-box}
body{
    margin:0;
    font-family:Arial,"Microsoft YaHei",sans-serif;
    background:#f4f6fb;
    color:#202638;
}
header{
    background:linear-gradient(120deg,#243b80,#536fe0);
    color:white;
    padding:48px 20px;
    text-align:center;
}
header h1{font-size:34px;margin:0 0 12px}
header p{margin:0;color:#e0e7ff}
.container{
    max-width:1050px;
    margin:35px auto;
    padding:0 18px;
}
.notice{
    background:#fff8e7;
    border:1px solid #f0dca6;
    border-radius:12px;
    padding:15px 18px;
    color:#775b1d;
    line-height:1.7;
    margin-bottom:25px;
}
.grid{
    display:grid;
    grid-template-columns:1fr 1fr;
    gap:22px;
}
.card{
    background:white;
    padding:26px;
    border-radius:16px;
    box-shadow:0 5px 24px rgba(30,50,100,.07);
}
.card h2{margin-top:0}
label{
    display:block;
    font-weight:bold;
    margin:17px 0 8px;
}
input,textarea,select{
    width:100%;
    padding:12px;
    border:1px solid #d9deea;
    border-radius:9px;
    font-size:15px;
    font-family:inherit;
}
textarea{
    min-height:190px;
    resize:vertical;
    line-height:1.7;
}
button{
    width:100%;
    margin-top:18px;
    padding:14px;
    background:#4565d8;
    color:white;
    border:0;
    border-radius:9px;
    font-size:16px;
    cursor:pointer;
}
button:hover{background:#304fbd}
button:disabled{background:#9ba9d9;cursor:wait}
.status{
    margin-top:12px;
    font-size:14px;
    color:#53617c;
    min-height:22px;
}
footer{
    text-align:center;
    color:#8790a5;
    padding:30px;
}
@media(max-width:750px){
    .grid{grid-template-columns:1fr}
    header h1{font-size:27px}
}
</style>
</head>
<body>

<header>
    <h1>AI文档工作室</h1>
    <p>让文档创作和办公效率更简单</p>
</header>

<div class="container">

<div class="notice">
    <strong>当前版本：V0.2 模板辅助模式</strong><br>
    目前可以免费生成 Word 和 PPT 文件，并对内容进行基础整理与排版。
    真正的 AI 内容生成需要后续接入大模型 API，目前不会将模板功能冒充为 AI。
</div>

<div class="grid">

<div class="card">
    <h2>📄 Word 文档生成</h2>
    <p>输入标题和正文，自动生成排版后的 Word 文档。</p>

    <form id="wordForm">
        <label>文档标题</label>
        <input name="title" placeholder="例如：大学生职业规划报告" required>

        <label>正文内容</label>
        <textarea name="content" placeholder="在这里输入你的文档内容。不同段落之间空一行。" required></textarea>

        <button type="submit">生成 Word 文档</button>
        <div class="status" id="wordStatus"></div>
    </form>
</div>

<div class="card">
    <h2>📊 PPT 演示文稿生成</h2>
    <p>将正文内容自动拆分为多个页面，生成 PPT 文件。</p>

    <form id="pptForm">
        <label>PPT 标题</label>
        <input name="title" placeholder="例如：项目汇报" required>

        <label>演示风格</label>
        <select name="style">
            <option value="business">商务汇报</option>
            <option value="academic">学术答辩</option>
            <option value="simple">简洁通用</option>
        </select>

        <label>正文内容</label>
        <textarea name="content" placeholder="输入内容，不同主题或页面之间空一行。系统会自动拆分页面。" required></textarea>

        <button type="submit">生成 PPT</button>
        <div class="status" id="pptStatus"></div>
    </form>
</div>

</div>
</div>

<footer>AI文档工作室 V0.2 · 持续开发中</footer>

<script>
async function submitForm(formId, endpoint, statusId, filename){
    const form = document.getElementById(formId);
    const status = document.getElementById(statusId);
    const button = form.querySelector("button");

    button.disabled = true;
    status.innerText = "正在生成，请稍候……";

    try{
        const response = await fetch(endpoint,{
            method:"POST",
            body:new FormData(form)
        });

        if(!response.ok){
            const data = await response.json();
            throw new Error(data.detail || "生成失败");
        }

        const blob = await response.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");

        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();

        URL.revokeObjectURL(url);
        status.innerText = "生成成功，文件已开始下载！";

    }catch(error){
        status.innerText = "生成失败：" + error.message;
    }finally{
        button.disabled = false;
    }
}

document.getElementById("wordForm").addEventListener("submit",function(e){
    e.preventDefault();
    const title = this.elements.title.value.trim() || "文档";
    submitForm("wordForm","/generate-docx","wordStatus",title+".docx");
});

document.getElementById("pptForm").addEventListener("submit",function(e){
    e.preventDefault();
    const title = this.elements.title.value.trim() || "演示文稿";
    submitForm("pptForm","/generate-pptx","pptStatus",title+".pptx");
});
</script>

</body>
</html>
""")


@app.get("/health")
async def health():
    return {
        "status": "ok",
        "version": "0.2.0",
        "mode": "template",
        "ai_api_configured": bool(os.getenv("AI_API_KEY"))
    }


@app.post("/generate-docx")
async def generate_docx(
    title: str = Form(...),
    content: str = Form(...)
):
    try:
        title, content = check_input(title, content)

        doc = Document()

        doc.styles["Normal"].font.name = "宋体"
        doc.styles["Normal"].font.size = Pt(12)

        heading = doc.add_heading(title, level=0)
        heading.alignment = 1

        for paragraph in split_content(content):
            p = doc.add_paragraph(paragraph)
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(8)

        doc.add_paragraph()
        doc.add_paragraph("由 AI文档工作室 V0.2 生成")

        output = BytesIO()
        doc.save(output)

        return make_download_response(
            output.getvalue(),
            title + ".docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    except ValueError as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except Exception:
        return JSONResponse(
            status_code=500,
            content={"detail": "Word生成失败，请稍后重试。"}
        )


@app.post("/generate-pptx")
async def generate_pptx(
    title: str = Form(...),
    content: str = Form(...),
    style: str = Form("business")
):
    try:
        title, content = check_input(title, content)

        if style not in ("business", "academic", "simple"):
            style = "business"

        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        # 封面
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        title_box = slide.shapes.add_textbox(
            Inches(1), Inches(2.3), Inches(11.3), Inches(1.3)
        )
        tf = title_box.text_frame
        tf.text = title
        tf.paragraphs[0].font.size = PPTPt(32)
        tf.paragraphs[0].font.bold = True

        subtitle = slide.shapes.add_textbox(
            Inches(1), Inches(3.7), Inches(11), Inches(0.6)
        )
        subtitle.text_frame.text = "AI文档工作室 · 演示文稿"
        subtitle.text_frame.paragraphs[0].font.size = PPTPt(18)

        # 内容页
        sections = split_content(content)

        for index, section in enumerate(sections, start=1):
            slide = prs.slides.add_slide(prs.slide_layouts[6])

            heading = slide.shapes.add_textbox(
                Inches(0.7), Inches(0.45), Inches(11.8), Inches(0.8)
            )
            heading.text_frame.text = f"{index}. 内容要点"
            heading.text_frame.paragraphs[0].font.size = PPTPt(26)
            heading.text_frame.paragraphs[0].font.bold = True

            body = slide.shapes.add_textbox(
                Inches(0.9), Inches(1.6), Inches(11.4), Inches(4.8)
            )
            body.text_frame.word_wrap = True

            paragraphs = section.splitlines()

            for line_index, line in enumerate(paragraphs):
                line = line.strip()
                if not line:
                    continue

                if line_index == 0:
                    p = body.text_frame.paragraphs[0]
                else:
                    p = body.text_frame.add_paragraph()

                p.text = line
                p.font.size = PPTPt(19)
                p.space_after = PPTPt(12)

            page_number = slide.shapes.add_textbox(
                Inches(11.8), Inches(6.9), Inches(0.8), Inches(0.3)
            )
            page_number.text_frame.text = str(index + 1)
            page_number.text_frame.paragraphs[0].font.size = PPTPt(12)

        output = BytesIO()
        prs.save(output)

        return make_download_response(
            output.getvalue(),
            title + ".pptx",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )

    except ValueError as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except Exception:
        return JSONResponse(
            status_code=500,
            content={"detail": "PPT生成失败，请稍后重试。"}
        )
