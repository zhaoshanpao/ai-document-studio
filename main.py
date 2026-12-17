import os
import re
from io import BytesIO
from urllib.parse import quote

import httpx
from fastapi import FastAPI, Form
from fastapi.responses import HTMLResponse, StreamingResponse, JSONResponse
from docx import Document
from docx.shared import Pt
from pptx import Presentation
from pptx.util import Inches, Pt as PPTPt

app = FastAPI(title="AI文档工作室", version="0.3.0")

API_KEY = os.getenv("AI_API_KEY", "")
BASE_URL = os.getenv("AI_BASE_URL", "https://api.siliconflow.cn/v1").rstrip("/")
MODEL = os.getenv("AI_MODEL", "XingChenAGI/Xing4.1-Preview")

MAX_CONTENT_LENGTH = 12000


def clean_filename(name):
    name = re.sub(r'[\\/:*?"<>|]', "", name or "").strip()
    return name[:100] or "未命名文档"


def split_content(content):
    return [
        x.strip()
        for x in re.split(r"\n\s*\n", content)
        if x.strip()
    ][:30]


async def ask_ai(prompt):
    if not API_KEY:
        raise ValueError("尚未配置 AI_API_KEY，请检查 Render 环境变量。")

    url = BASE_URL + "/chat/completions"

    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }

    payload = {
        "model": MODEL,
        "messages": [
            {
                "role": "system",
                "content": "你是一名专业的中文写作助手。请根据用户要求生成结构清晰、逻辑严谨、内容具体的中文文本。不要编造事实、数据或参考文献。"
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
        raise ValueError(
            f"AI接口调用失败，HTTP状态码：{response.status_code}。"
            "请检查模型权限、账户余额和API配置。"
        )

    data = response.json()

    try:
        result = data["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError):
        raise ValueError("AI返回的数据格式异常。")

    if not result:
        raise ValueError("AI没有返回有效内容。")

    return result


def create_docx(title, content):
    doc = Document()
    doc.styles["Normal"].font.name = "宋体"
    doc.styles["Normal"].font.size = Pt(12)

    heading = doc.add_heading(title, 0)
    heading.alignment = 1

    for paragraph in split_content(content):
        p = doc.add_paragraph(paragraph)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(8)

    output = BytesIO()
    doc.save(output)
    return output.getvalue()


def download_response(data, filename, media_type):
    filename = clean_filename(filename)

    return StreamingResponse(
        BytesIO(data),
        media_type=media_type,
        headers={
            "Content-Disposition": (
                f"attachment; filename=document; "
                f"filename*=UTF-8''{quote(filename)}"
            )
        }
    )


@app.get("/", response_class=HTMLResponse)
async def home():
    return HTMLResponse("""
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>AI文档工作室</title>
<style>
*{box-sizing:border-box}
body{
    margin:0;
    background:#f3f5fa;
    color:#202638;
    font-family:Arial,"Microsoft YaHei",sans-serif
}
header{
    padding:48px 20px;
    text-align:center;
    color:white;
    background:linear-gradient(120deg,#243b80,#536fe0)
}
header h1{font-size:34px;margin:0 0 12px}
.container{max-width:1100px;margin:35px auto;padding:0 18px}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:22px}
.card{
    background:white;
    padding:25px;
    border-radius:15px;
    box-shadow:0 5px 24px #253d8010;
    margin-bottom:22px
}
.card h2{margin-top:0}
label{display:block;font-weight:bold;margin:16px 0 8px}
input,textarea,select{
    width:100%;
    padding:12px;
    border:1px solid #d9deea;
    border-radius:8px;
    font-size:15px;
    font-family:inherit
}
textarea{min-height:150px;resize:vertical;line-height:1.7}
button{
    width:100%;
    padding:14px;
    margin-top:17px;
    border:0;
    border-radius:8px;
    background:#4565d8;
    color:white;
    font-size:16px;
    cursor:pointer
}
button:disabled{opacity:.6}
.status{margin-top:12px;color:#53617c;min-height:22px}
.notice{
    background:#eaf0ff;
    padding:14px;
    border-radius:9px;
    line-height:1.7;
    margin-bottom:22px
}
footer{text-align:center;padding:25px;color:#8790a5}
@media(max-width:750px){.grid{grid-template-columns:1fr}}
</style>
</head>
<body>

<header>
<h1>AI文档工作室</h1>
<p>让AI帮助你完成写作、报告和办公文档</p>
</header>

<div class="container">

<div class="notice">
<strong>V0.3 AI智能写作版</strong><br>
使用大模型自动生成中文内容，并支持导出 Word。
AI生成内容仍需人工核对，尤其是数据、事实和参考文献。
</div>

<div class="card">
<h2>✨ AI智能写作</h2>
<form id="aiForm">

<label>文章主题</label>
<input name="topic" placeholder="例如：人工智能对未来教育的影响" required>

<label>文章类型</label>
<select name="kind">
<option>工作报告</option>
<option>学习总结</option>
<option>商业计划书</option>
<option>职业规划</option>
<option>课程论文初稿</option>
<option>项目方案</option>
<option>其他文章</option>
</select>

<label>目标字数</label>
<select name="length">
<option value="800">约800字</option>
<option value="1500" selected>约1500字</option>
<option value="2500">约2500字</option>
<option value="4000">约4000字</option>
</select>

<label>写作要求</label>
<textarea name="requirements" placeholder="例如：语言正式，逻辑清晰，分成多个章节，适合大学生使用。"></textarea>

<button type="submit">开始AI写作</button>
<div class="status" id="aiStatus"></div>

</form>
</div>

<div class="grid">

<div class="card">
<h2>📄 Word文档生成</h2>
<form id="wordForm">
<label>文档标题</label>
<input name="title" required>
<label>正文内容</label>
<textarea name="content" required></textarea>
<button type="submit">生成Word</button>
<div class="status" id="wordStatus"></div>
</form>
</div>

<div class="card">
<h2>📊 PPT演示文稿</h2>
<form id="pptForm">
<label>PPT标题</label>
<input name="title" required>
<label>正文内容</label>
<textarea name="content" required></textarea>
<button type="submit">生成PPT</button>
<div class="status" id="pptStatus"></div>
</form>
</div>

</div>
</div>

<footer>AI文档工作室 V0.3</footer>

<script>
async function downloadFile(response,name){
    const blob=await response.blob();
    const url=URL.createObjectURL(blob);
    const a=document.createElement("a");
    a.href=url;
    a.download=name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
}

async function submitFile(formId,endpoint,statusId,filename){
    const form=document.getElementById(formId);
    const status=document.getElementById(statusId);
    const button=form.querySelector("button");
    button.disabled=true;
    status.innerText="正在处理……";

    try{
        const response=await fetch(endpoint,{
            method:"POST",
            body:new FormData(form)
        });

        if(!response.ok){
            const data=await response.json();
            throw new Error(data.detail||"处理失败");
        }

        await downloadFile(response,filename);
        status.innerText="成功！文件已开始下载。";
    }catch(e){
        status.innerText="失败："+e.message;
    }finally{
        button.disabled=false;
    }
}

document.getElementById("aiForm").addEventListener("submit",async function(e){
    e.preventDefault();
    const form=this;
    const button=form.querySelector("button");
    const status=document.getElementById("aiStatus");
    button.disabled=true;
    status.innerText="AI正在创作，请耐心等待……";

    try{
        const response=await fetch("/ai-write",{
            method:"POST",
            body:new FormData(form)
        });

        const data=await response.json();

        if(!response.ok)throw new Error(data.detail||"生成失败");

        document.querySelector('[name="title"]').value=form.elements.topic.value;
        document.querySelector('#wordForm [name="title"]').value=form.elements.topic.value;
        document.querySelector('#wordForm [name="content"]').value=data.content;

        status.innerText="生成成功！内容已填入Word文档区域。";
        document.getElementById("wordForm").scrollIntoView({behavior:"smooth"});

    }catch(e){
        status.innerText="生成失败："+e.message;
    }finally{
        button.disabled=false;
    }
});

document.getElementById("wordForm").addEventListener("submit",function(e){
    e.preventDefault();
    const title=this.elements.title.value.trim()||"文档";
    submitFile("wordForm","/generate-docx","wordStatus",title+".docx");
});

document.getElementById("pptForm").addEventListener("submit",function(e){
    e.preventDefault();
    const title=this.elements.title.value.trim()||"演示文稿";
    submitFile("pptForm","/generate-pptx","pptStatus",title+".pptx");
});
</script>

</body>
</html>
""")


@app.get("/health")
async def health():
    return {
        "status": "ok",
        "version": "0.3.0",
        "ai_api_configured": bool(API_KEY),
        "model": MODEL
    }


@app.post("/ai-write")
async def ai_write(
    topic: str = Form(...),
    kind: str = Form("其他文章"),
    length: int = Form(1500),
    requirements: str = Form("")
):
    try:
        topic = topic.strip()
        requirements = requirements.strip()

        if not topic:
            raise ValueError("请输入文章主题。")

        if len(topic) > 200:
            raise ValueError("主题不能超过200个字符。")

        if len(requirements) > 2000:
            raise ValueError("写作要求不能超过2000个字符。")

        if length not in (800, 1500, 2500, 4000):
            length = 1500

        prompt = f"""
请围绕以下主题创作一篇完整的中文文章。

主题：{topic}
文章类型：{kind}
目标长度：约{length}字
其他要求：{requirements or "结构清晰、逻辑严谨、语言自然。"}

要求：
1. 生成完整文章，不要只给提纲。
2. 根据主题合理设置标题和章节。
3. 内容具体，有清晰的逻辑关系。
4. 不要编造数据、调查结果和参考文献。
5. 如果某些信息无法确认，应明确说明。
6. 直接输出文章正文。
"""

        content = await ask_ai(prompt)

        return {"success": True, "content": content}

    except ValueError as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except httpx.TimeoutException:
        return JSONResponse(
            status_code=504,
            content={"detail": "AI生成超时，请稍后重试。"}
        )
    except Exception:
        return JSONResponse(
            status_code=500,
            content={"detail": "AI服务暂时不可用，请检查接口配置。"}
        )


@app.post("/generate-docx")
async def generate_docx(
    title: str = Form(...),
    content: str = Form(...)
):
    try:
        title = title.strip()
        content = content.strip()

        if not title or not content:
            raise ValueError("标题和正文不能为空。")

        if len(content) > MAX_CONTENT_LENGTH:
            raise ValueError("正文不能超过12000个字符。")

        return download_response(
            create_docx(title, content),
            title + ".docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    except ValueError as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except Exception:
        return JSONResponse(status_code=500, content={"detail": "Word生成失败。"})


@app.post("/generate-pptx")
async def generate_pptx(
    title: str = Form(...),
    content: str = Form(...)
):
    try:
        title = title.strip()
        content = content.strip()

        if not title or not content:
            raise ValueError("标题和正文不能为空。")

        if len(content) > MAX_CONTENT_LENGTH:
            raise ValueError("正文不能超过12000个字符。")

        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        slide = prs.slides.add_slide(prs.slide_layouts[6])

        box = slide.shapes.add_textbox(
            Inches(1), Inches(2.5), Inches(11), Inches(1.2)
        )
        box.text_frame.text = title
        box.text_frame.paragraphs[0].font.size = PPTPt(32)
        box.text_frame.paragraphs[0].font.bold = True

        for index, section in enumerate(split_content(content), start=1):
            slide = prs.slides.add_slide(prs.slide_layouts[6])

            heading = slide.shapes.add_textbox(
                Inches(0.8), Inches(0.5), Inches(11.5), Inches(0.8)
            )
            heading.text_frame.text = f"内容要点 {index}"
            heading.text_frame.paragraphs[0].font.size = PPTPt(26)

            body = slide.shapes.add_textbox(
                Inches(1), Inches(1.6), Inches(11), Inches(4.8)
            )
            body.text_frame.word_wrap = True
            body.text_frame.text = section

            for p in body.text_frame.paragraphs:
                p.font.size = PPTPt(20)

        output = BytesIO()
        prs.save(output)

        return download_response(
            output.getvalue(),
            title + ".pptx",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )

    except ValueError as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except Exception:
        return JSONResponse(status_code=500, content={"detail": "PPT生成失败。"})
