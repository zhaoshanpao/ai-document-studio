from io import BytesIO
from urllib.parse import quote
from fastapi import FastAPI, Form
from fastapi.responses import HTMLResponse, StreamingResponse
from docx import Document
from pptx import Presentation

app = FastAPI(title="AI Document Studio")

HTML = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>AI文档工作室</title>
<style>
body{font-family:Arial;background:#f2f4f8;padding:40px}
main{max-width:700px;margin:auto;background:white;padding:30px;border-radius:15px}
input,textarea,select{width:100%;padding:12px;margin:8px 0 18px;box-sizing:border-box}
textarea{height:200px}
button{background:#3157d5;color:white;padding:12px 25px;border:0;border-radius:8px}
</style>
</head>
<body>
<main>
<h1>AI文档工作室</h1>
<p>在线生成 Word 和 PPT 文件</p>
<form action="/generate" method="post">
<label>文档标题</label>
<input name="title" value="我的文档" required>
<label>文件类型</label>
<select name="kind">
<option value="docx">Word</option>
<option value="pptx">PPT</option>
</select>
<label>正文内容</label>
<textarea name="content" required placeholder="请输入内容。PPT每行生成一页，可使用 标题|正文"></textarea>
<button type="submit">生成并下载</button>
</form>
</main>
</body>
</html>
"""

@app.get("/", response_class=HTMLResponse)
def home():
    return HTML

@app.get("/health")
def health():
    return {"status": "ok"}

@app.post("/generate")
def generate(title: str = Form(...), kind: str = Form(...), content: str = Form(...)):
    filename = title.strip().replace("/", "_").replace("\\", "_") or "document"
    output = BytesIO()

    if kind == "pptx":
        prs = Presentation()
        for i, line in enumerate(content.splitlines()):
            if not line.strip():
                continue
            if "|" in line:
                slide_title, body = line.split("|", 1)
            else:
                slide_title, body = f"第{i+1}页", line
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = slide_title.strip()
            slide.placeholders[1].text = body.strip()
        if not prs.slides:
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = filename
            slide.placeholders[1].text = content
        prs.save(output)
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            headers={
    "Content-Disposition": f"attachment; filename=document.pptx; filename*=UTF-8''{quote(filename)}.pptx"
}
        )

    doc = Document()
    doc.add_heading(filename, 0)
    for line in content.splitlines():
        doc.add_paragraph(line)
    doc.save(output)
    output.seek(0)
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
    "Content-Disposition": f"attachment; filename=document.docx; filename*=UTF-8''{quote(filename)}.docx"
}
    )
