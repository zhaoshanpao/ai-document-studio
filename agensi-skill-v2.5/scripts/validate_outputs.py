#!/usr/bin/env python3
"""Offline structural and heuristic content checks; not a fact checker or visual QA system."""
import argparse, json, re
from collections import Counter
from pathlib import Path
from docx import Document
from pptx import Presentation

GENERIC_TITLES = {'overview','introduction','conclusion','summary','市场概况','介绍','总结','结论','背景'}

def words(text):
    # Count CJK characters as content units; whitespace tokenization undercounts CJK text.
    cjk = len(re.findall(r'[\u3040-\u30ff\u3400-\u9fff]', text))
    if cjk:
        return [None] * cjk
    return re.findall(r"[\w'-]+", text, flags=re.UNICODE)

def checktext(t):
    f=[]
    if '\ufffd' in t: f.append('replacement_character_found')
    if re.search(r'\b(TODO|TBD|Lorem ipsum)\b|\[(insert|placeholder|your )',t,re.I): f.append('possible_placeholder')
    return f

def validate(path):
    p=Path(path)
    if not p.is_file() or p.stat().st_size<1000:
        return {'file':str(p),'ok':False,'error':'missing or too small'}
    if p.suffix.lower()=='.docx':
        d=Document(p)
        paras=[x.text.strip() for x in d.paragraphs if x.text.strip()]
        t='\n'.join(paras); flags=checktext(t); warnings=[]
        counts=Counter(re.sub(r'\s+',' ',x).casefold() for x in paras if len(words(x))>=8)
        repeated=[x for x,n in counts.items() if n>1]
        if repeated: warnings.append(f'repeated_paragraphs:{len(repeated)}')
        body_words=len(words(t))
        if body_words<120: warnings.append('short_document_review_content_depth')
        if body_words>12000: warnings.append('long_document_review_structure_and_repetition')
        return {'file':str(p),'ok':bool(t.strip()) and 'replacement_character_found' not in flags,'kind':'docx','paragraphs':len(paras),'body_words':body_words,'language':d.core_properties.language or 'unset','flags':flags,'warnings':warnings,'spellcheck':'not_performed_offline'}
    if p.suffix.lower()=='.pptx':
        d=Presentation(p); slide_text=[]; outside=[]; warnings=[]; titles=[]; per_slide=[]
        for i,s in enumerate(d.slides,1):
            texts=[]; title_candidates=[]
            for sh in s.shapes:
                if getattr(sh,'has_text_frame',False) and sh.text.strip():
                    texts.append(sh.text.strip())
                    sizes=[run.font.size.pt for para in sh.text_frame.paragraphs for run in para.runs if run.font.size]
                    title_candidates.append((max(sizes) if sizes else 0, sh.text.strip()))
                if sh.left<0 or sh.top<0 or sh.left+sh.width>d.slide_width or sh.top+sh.height>d.slide_height: outside.append(i)
            slide_text.append('\n'.join(texts)); per_slide.append(len(words(slide_text[-1])))
            if title_candidates:
                largest=max(title_candidates,key=lambda x:x[0])[1]
                titles.append(re.sub(r'\s+',' ',largest).casefold())
        alltext='\n'.join(slide_text); flags=checktext(alltext)
        title_counts=Counter(t for t in titles if t)
        repeated=sum(n-1 for n in title_counts.values() if n>1)
        if repeated: warnings.append(f'repeated_first_text_blocks:{repeated}')
        if len(d.slides)>=4 and sum(n<12 for n in per_slide[1:])>=max(2,(len(d.slides)-1)//3): warnings.append('many_sparse_slides_review_content_depth')
        if any(n>100 for n in per_slide): warnings.append('dense_slide_review_readability')
        if any(t in GENERIC_TITLES for t in titles): warnings.append('generic_slide_title_review_takeaway_titles')
        if outside: flags.append('shapes_outside_slide_bounds:'+','.join(map(str,sorted(set(outside)))))
        return {'file':str(p),'ok':bool(d.slides) and bool(alltext.strip()) and 'replacement_character_found' not in flags,'kind':'pptx','slides':len(d.slides),'words_per_slide':per_slide,'flags':flags,'warnings':warnings,'spellcheck':'not_performed_offline'}
    return {'file':str(p),'ok':False,'error':'unsupported extension'}

if __name__=='__main__':
    a=argparse.ArgumentParser(); a.add_argument('files',nargs='+'); x=a.parse_args()
    r=[validate(p) for p in x.files]
    print(json.dumps(r,ensure_ascii=False,indent=2))
    raise SystemExit(0 if all(v['ok'] for v in r) else 1)
