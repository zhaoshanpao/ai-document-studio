#!/usr/bin/env python3
"""Premium multilingual Word generator with semantic Markdown support; offline only."""
import argparse,json,re
from pathlib import Path
from docx import Document
from docx.shared import Inches,Pt,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

LANG={'en':('Arial','REPORT / DOCUMENT','Prepared document',0,1.22),'zh':('Microsoft YaHei','专业报告','文档生成',22,1.5),'es':('Arial','INFORME / DOCUMENTO','Documento preparado',0,1.22),'fr':('Arial','RAPPORT / DOCUMENT','Document préparé',0,1.22),'de':('Arial','BERICHT / DOKUMENT','Erstelltes Dokument',0,1.22),'ja':('Yu Gothic','レポート / 文書','作成文書',0,1.35)}
NAVY='183653'; BLUE='245B83'; TEAL='168A83'; PALE='EAF1F6'; LIGHT='F4F7F9'; GREY='667786'; WHITE='FFFFFF'
def set_font(run,name):
    run.font.name=name
    rpr=run._element.get_or_add_rPr(); rf=rpr.rFonts
    if rf is not None:
        for a in ('ascii','hAnsi','eastAsia','cs'):rf.set(qn('w:'+a),name)
def shade(cell,fill):
    tcPr=cell._tc.get_or_add_tcPr(); shd=OxmlElement('w:shd'); shd.set(qn('w:fill'),fill); tcPr.append(shd)
def set_cell_border(cell,color='D8E1E8',sz='6'):
    tc=cell._tc; tcPr=tc.get_or_add_tcPr(); borders=tcPr.first_child_found_in('w:tcBorders')
    if borders is None:borders=OxmlElement('w:tcBorders');tcPr.append(borders)
    for edge in ('top','left','bottom','right','insideH','insideV'):
        tag='w:'+edge; el=borders.find(qn(tag))
        if el is None:el=OxmlElement(tag);borders.append(el)
        el.set(qn('w:val'),'single');el.set(qn('w:sz'),sz);el.set(qn('w:color'),color)
def add_field(p,instruction):
    r=p.add_run(); begin=OxmlElement('w:fldChar');begin.set(qn('w:fldCharType'),'begin');instr=OxmlElement('w:instrText');instr.set(qn('xml:space'),'preserve');instr.text=instruction;sep=OxmlElement('w:fldChar');sep.set(qn('w:fldCharType'),'separate');txt=OxmlElement('w:t');txt.text='1';end=OxmlElement('w:fldChar');end.set(qn('w:fldCharType'),'end')
    for x in (begin,instr,sep,txt,end):r._r.append(x)
def detect_language(text,requested=None):
    aliases={'chinese':'zh','中文':'zh','english':'en','spanish':'es','español':'es','french':'fr','français':'fr','german':'de','deutsch':'de','japanese':'ja','日本語':'ja'};k=aliases.get(str(requested).lower(),str(requested).lower().split('-')[0]) if requested else ''
    if k in LANG:return k
    if re.search('[\u3040-\u30ff]',text):return 'ja'
    if re.search('[\u4e00-\u9fff]',text):return 'zh'
    low=' '+text.lower()+' ';scores={x:sum(low.count(w) for w in ws) for x,ws in {'es':[' el ',' la ',' de ',' que ',' y ','ción'],'fr':[' le ',' la ',' et ',' les ',' des ','é'],'de':[' der ',' die ',' das ',' und ',' ist ',' für ']}.items()};m=max(scores,key=scores.get);return m if scores[m]>=2 else 'en'
def add_inline(p,text,font):
    pos=0
    for m in re.finditer(r'(\*\*.+?\*\*|\*[^*]+\*)',str(text)):
        r=p.add_run(str(text)[pos:m.start()]);set_font(r,font);v=m.group();r=p.add_run(v[2:-2] if v.startswith('**') else v[1:-1]);set_font(r,font);r.bold=v.startswith('**');r.italic=v.startswith('*') and not v.startswith('**');pos=m.end()
    r=p.add_run(str(text)[pos:]);set_font(r,font)
def add_page_number(section,font):
    p=section.footer.paragraphs[0];p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run('— ');set_font(r,font);r.font.size=Pt(8);r.font.color.rgb=RGBColor.from_string(GREY)
    add_field(p,'PAGE')
    r=p.add_run(' —');set_font(r,font);r.font.size=Pt(8);r.font.color.rgb=RGBColor.from_string(GREY)
def add_table(doc,rows,font):
    clean=[[c.strip() for c in row.strip().strip('|').split('|')] for row in rows]
    clean=[r for r in clean if r and not all(re.fullmatch(r':?-{3,}:?',c.replace(' ','')) for c in r)]
    if not clean:return
    cols=max(len(r) for r in clean);table=doc.add_table(rows=len(clean),cols=cols);table.alignment=WD_TABLE_ALIGNMENT.CENTER;table.autofit=True
    for ri,row in enumerate(clean):
        for ci in range(cols):
            cell=table.cell(ri,ci);cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER;cell.text=''
            p=cell.paragraphs[0];add_inline(p,row[ci] if ci<len(row) else '',font);p.paragraph_format.space_after=Pt(3);p.paragraph_format.space_before=Pt(3)
            for run in p.runs:run.font.size=Pt(9)
            if ri==0:
                shade(cell,NAVY)
                for run in p.runs:run.font.bold=True;run.font.color.rgb=RGBColor.from_string(WHITE)
            elif ri%2==0:shade(cell,LIGHT)
            set_cell_border(cell)
    doc.add_paragraph().paragraph_format.space_after=Pt(1)
def generate(data,output):
    title=str(data.get('title') or 'Untitled Document')[:180];body=str(data.get('content') or '').strip()
    if not body:raise ValueError('content must not be empty')
    if len(body)>100000:raise ValueError('content exceeds 100,000 characters')
    lang=detect_language(title+'\n'+body,data.get('language'));font,header_label,footer_label,indent,spacing=LANG[lang]
    doc=Document();sec=doc.sections[0];sec.top_margin=Inches(.82);sec.bottom_margin=Inches(.78);sec.left_margin=Inches(.92);sec.right_margin=Inches(.92)
    normal=doc.styles['Normal'];normal.font.name=font;normal.font.size=Pt(10.5);normal.font.color.rgb=RGBColor.from_string('303C49');normal.paragraph_format.line_spacing=spacing;normal.paragraph_format.space_after=Pt(7)
    for nm,size,col in [('Title',30,NAVY),('Heading 1',19,NAVY),('Heading 2',14,BLUE),('Heading 3',11,TEAL)]:
        st=doc.styles[nm];st.font.name=font;st.font.size=Pt(size);st.font.bold=True;st.font.color.rgb=RGBColor.from_string(col);st.paragraph_format.keep_with_next=True;st.paragraph_format.space_before=Pt(14 if nm!='Title' else 0);st.paragraph_format.space_after=Pt(6)
    hp=sec.header.paragraphs[0];hp.alignment=WD_ALIGN_PARAGRAPH.RIGHT;r=hp.add_run(header_label);set_font(r,font);r.font.size=Pt(8);r.font.bold=True;r.font.color.rgb=RGBColor.from_string(TEAL)
    add_page_number(sec,font)
    # Refined cover page with editable elements and a restrained accent band.
    p=doc.add_paragraph();p.paragraph_format.space_before=Pt(82);p.paragraph_format.space_after=Pt(18)
    r=p.add_run('━  ');set_font(r,font);r.font.color.rgb=RGBColor.from_string(TEAL);r.font.size=Pt(22)
    r=p.add_run(header_label);set_font(r,font);r.font.size=Pt(9);r.font.bold=True;r.font.color.rgb=RGBColor.from_string(GREY)
    p=doc.add_paragraph();p.paragraph_format.space_before=Pt(8);p.paragraph_format.space_after=Pt(15);p.paragraph_format.keep_with_next=True
    r=p.add_run(title);set_font(r,font);r.bold=True;r.font.size=Pt(30);r.font.color.rgb=RGBColor.from_string(NAVY)
    if data.get('subtitle'):
        p=doc.add_paragraph();r=p.add_run(str(data['subtitle'])[:240]);set_font(r,font);r.font.size=Pt(13);r.font.color.rgb=RGBColor.from_string(GREY)
    if data.get('date'):
        p=doc.add_paragraph();p.paragraph_format.space_before=Pt(25);r=p.add_run(str(data['date'])[:80]);set_font(r,font);r.font.size=Pt(9);r.font.color.rgb=RGBColor.from_string(TEAL)
    doc.add_page_break()
    lines=body.replace('\r\n','\n').split('\n');i=0;in_code=False
    while i<len(lines):
        raw=lines[i];s=raw.strip()
        if s.startswith('```'):in_code=not in_code;i+=1;continue
        if not s:i+=1;continue
        if in_code:
            p=doc.add_paragraph();p.paragraph_format.left_indent=Inches(.22);p.paragraph_format.space_before=Pt(2);p.paragraph_format.space_after=Pt(2);r=p.add_run(raw);set_font(r,'Consolas');r.font.size=Pt(8.5);i+=1;continue
        if s.startswith('|'):
            block=[]
            while i<len(lines) and lines[i].strip().startswith('|'):block.append(lines[i]);i+=1
            add_table(doc,block,font);continue
        if s in ('---','***','___'):
            p=doc.add_paragraph();p.paragraph_format.space_before=Pt(5);p.paragraph_format.space_after=Pt(8);pPr=p._p.get_or_add_pPr();bdr=OxmlElement('w:pBdr');btm=OxmlElement('w:bottom');btm.set(qn('w:val'),'single');btm.set(qn('w:sz'),'8');btm.set(qn('w:color'),TEAL);bdr.append(btm);pPr.append(bdr);i+=1;continue
        if s.startswith('# '):p=doc.add_heading(level=1);add_inline(p,s[2:],font)
        elif s.startswith('## '):p=doc.add_heading(level=2);add_inline(p,s[3:],font)
        elif s.startswith('### '):p=doc.add_heading(level=3);add_inline(p,s[4:],font)
        elif re.match(r'^[-*+]\s+',s):p=doc.add_paragraph(style='List Bullet');add_inline(p,re.sub(r'^[-*+]\s+','',s),font)
        elif re.match(r'^\d+[.)、]\s*',s):p=doc.add_paragraph(style='List Number');add_inline(p,re.sub(r'^\d+[.)、]\s*','',s),font)
        elif s.startswith('> '):
            p=doc.add_paragraph(style='Quote');p.paragraph_format.left_indent=Inches(.22);p.paragraph_format.right_indent=Inches(.18);add_inline(p,s[2:],font)
            for r in p.runs:r.font.color.rgb=RGBColor.from_string(BLUE)
        else:p=doc.add_paragraph();p.paragraph_format.first_line_indent=Pt(indent) if indent else None;p.paragraph_format.keep_together=True;add_inline(p,s,font)
        i+=1
    doc.core_properties.title=title;doc.core_properties.language=lang;doc.core_properties.subject='Professionally formatted editable document'
    out=Path(output);out.parent.mkdir(parents=True,exist_ok=True);doc.save(out);check=Document(out)
    if not any(p.text.strip() for p in check.paragraphs) and not check.tables:raise RuntimeError('empty DOCX')
    return {'file':str(out),'paragraphs':len(check.paragraphs),'tables':len(check.tables),'bytes':out.stat().st_size,'language':lang}
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('input');ap.add_argument('--output',default='report.docx');a=ap.parse_args();print(json.dumps(generate(json.loads(Path(a.input).read_text(encoding='utf-8')),a.output),ensure_ascii=False))
