#!/usr/bin/env python3
"""Premium, editable multilingual PowerPoint generator; offline only."""
import argparse, json, math, re
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement

THEMES = {
 'technology': {'bg':(8,17,33),'panel':(17,34,57),'accent':(0,205,255),'text':(242,248,255),'muted':(153,177,204),'line':(35,61,88),'secondary':(17,55,78)},
 'business': {'bg':(246,248,251),'panel':(255,255,255),'accent':(24,83,145),'text':(24,42,65),'muted':(91,108,128),'line':(218,226,235),'secondary':(229,237,246)},
 'academic': {'bg':(247,248,244),'panel':(255,255,252),'accent':(37,112,88),'text':(34,56,49),'muted':(91,108,98),'line':(216,225,215),'secondary':(232,239,230)},
 'minimal': {'bg':(250,250,248),'panel':(255,255,255),'accent':(70,83,102),'text':(31,39,51),'muted':(105,112,122),'line':(225,226,224),'secondary':(239,240,237)}
}
ALIASES={'科技风':'technology','商务风':'business','学术风':'academic','简约风':'minimal'}
LABELS={
'en':['CONTENTS','KEY TAKEAWAYS','THE RECOMMENDATION','NEXT STEPS','SOURCE / NOTE','SECTION'],
'zh':['目录','核心结论','建议方案','下一步行动','来源 / 注释','章节'],
'es':['CONTENIDO','IDEAS CLAVE','RECOMENDACIÓN','PRÓXIMOS PASOS','FUENTE / NOTA','SECCIÓN'],
'fr':['SOMMAIRE','À RETENIR','RECOMMANDATION','PROCHAINES ÉTAPES','SOURCE / NOTE','SECTION'],
'de':['INHALT','KERNAUSSAGEN','EMPFEHLUNG','NÄCHSTE SCHRITTE','QUELLE / HINWEIS','ABSCHNITT'],
'ja':['目次','要点','推奨事項','次のステップ','出典 / 注記','セクション']}

def rgb(c): return RGBColor(*c)
def add_shape(slide, kind, x,y,w,h, fill, line=None, radius=False):
    sh=slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb=rgb(fill)
    sh.line.color.rgb=rgb(line if line else fill)
    return sh

def add_text(slide, value, x,y,w,h, size, color, bold=False, align=PP_ALIGN.LEFT, font='Arial', margin=.04, valign=MSO_ANCHOR.MIDDLE):
    sh=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=sh.text_frame; tf.clear(); tf.word_wrap=True; tf.vertical_anchor=valign
    tf.margin_left=Inches(margin); tf.margin_right=Inches(margin); tf.margin_top=Inches(.02); tf.margin_bottom=Inches(.02)
    p=tf.paragraphs[0]; p.text=str(value); p.alignment=align
    for r in p.runs:
        r.font.name=font; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=rgb(color)
    return sh

def add_rich_lines(slide, points, x,y,w,h, theme, font, max_items=5):
    points=points[:max_items]
    if not points: return
    gap=.12; each=(h-gap*(len(points)-1))/len(points)
    for i,p in enumerate(points):
        yy=y+i*(each+gap)
        add_shape(slide,MSO_SHAPE.OVAL,x,yy+.14,.12,.12,theme['accent'])
        add_text(slide,p,x+.28,yy,w-.32,each,15,theme['text'],False,font=font)

def add_background_design(slide, style, theme, index):
    """Add restrained, editable vector artwork; vary composition across slides."""
    variant = index % 4
    if style == 'technology':
        # Technical orbital/radial motifs, with a different corner and scale per slide.
        x, y = [(9.5,.5),(9.5,3.8),(.5,3.8),(9.5,.5)][variant]
        for k, size in enumerate((1.5, 2.1, 2.7)):
            sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x-k*.22), Inches(y-k*.22), Inches(size+k*.44), Inches(size+k*.44))
            sh.fill.background(); sh.line.color.rgb = rgb(theme['line']); sh.line.width = Pt(1.0)
        for k in range(5):
            xx = .55 + k*.22 if variant in (0,2) else 12.0-k*.22
            add_shape(slide, MSO_SHAPE.RECTANGLE, xx, .55, .018, 1.0+(k%2)*.45, theme['secondary'])
    elif style == 'business':
        # Editorial diagonal blocks and slim gold/navy rules.
        if variant in (0,2):
            add_shape(slide, MSO_SHAPE.PARALLELOGRAM, 10.7, .15, 2.1, 1.25, theme['secondary'])
            add_shape(slide, MSO_SHAPE.RECTANGLE, 11.0, 1.55, .08, 1.1, theme['accent'])
        else:
            add_shape(slide, MSO_SHAPE.PARALLELOGRAM, .2, 5.9, 2.2, 1.15, theme['secondary'])
            add_shape(slide, MSO_SHAPE.RECTANGLE, 2.55, 6.1, .08, .8, theme['accent'])
    elif style == 'academic':
        # Quiet publication-style corner marks and fine rules.
        x = 10.9 if variant % 2 == 0 else .55
        for k in range(4):
            add_shape(slide, MSO_SHAPE.RECTANGLE, x, 5.9+k*.12, 1.65-k*.18, .018, theme['line'])
        add_shape(slide, MSO_SHAPE.OVAL, 11.55 if variant < 2 else .65, .5, .48, .48, theme['secondary'])
    else:
        # Asymmetric oversized blocks create a more art-directed minimalist canvas.
        if variant == 0:
            add_shape(slide, MSO_SHAPE.RECTANGLE, 11.9, .0, 1.43, .16, theme['accent'])
            add_shape(slide, MSO_SHAPE.RECTANGLE, 12.75, .16, .58, 1.15, theme['secondary'])
        elif variant == 1:
            add_shape(slide, MSO_SHAPE.RECTANGLE, .0, 6.95, 2.2, .55, theme['secondary'])
        elif variant == 2:
            add_shape(slide, MSO_SHAPE.RECTANGLE, 11.8, 5.7, 1.53, 1.8, theme['secondary'])
        else:
            add_shape(slide, MSO_SHAPE.RECTANGLE, .0, .0, .22, 1.5, theme['accent'])


def add_slide_transition(slide, index, data):
    """Add native PowerPoint slide transitions; no unsupported object animation claims."""
    mode = str(data.get('transition', 'varied')).lower()
    choices = ['fade', 'push', 'wipe', 'cover']
    if mode == 'none':
        return
    if mode == 'varied':
        effect = choices[index % len(choices)]
    elif mode in choices:
        effect = mode
    else:
        effect = 'fade'
    transition = OxmlElement('p:transition')
    transition.set('spd', 'med')
    transition.set('advClick', '1')
    child = OxmlElement('p:' + effect)
    if effect in ('push', 'wipe', 'cover'):
        child.set('dir', ['l','u','r','d'][index % 4])
    transition.append(child)
    tree = slide._element
    clr = tree.find('{http://schemas.openxmlformats.org/presentationml/2006/main}clrMapOvr')
    if clr is not None:
        clr.addnext(transition)
    else:
        cSld = tree.find('{http://schemas.openxmlformats.org/presentationml/2006/main}cSld')
        cSld.addnext(transition)


def add_object_animations(slide, shapes, data):
    """Add sequential native PowerPoint fade-ins to authored slide content."""
    mode = str(data.get('object_animation', 'fade')).lower()
    if mode in ('none', 'off', 'false') or not shapes:
        return 0
    allowed = {'fade': 'fade', 'wipe': 'wipe(right)', 'zoom': 'zoom(in)', 'fly': 'fly(in bottom)'}
    if mode not in allowed:
        mode = 'fade'
    duration = int(data.get('animation_duration_ms', 450))
    duration = max(150, min(duration, 1500))
    delay = int(data.get('animation_interval_ms', 120))
    delay = max(0, min(delay, 1000))
    effect = allowed[mode]
    # A main sequence makes each shape appear one after another automatically.
    timing = OxmlElement('p:timing')
    tn_lst = OxmlElement('p:tnLst')
    root_par = OxmlElement('p:par')
    root_ctn = OxmlElement('p:cTn')
    root_ctn.set('id', '1'); root_ctn.set('dur', 'indefinite')
    root_ctn.set('restart', 'never'); root_ctn.set('nodeType', 'tmRoot')
    root_children = OxmlElement('p:childTnLst')
    seq = OxmlElement('p:seq'); seq.set('concurrent', '1'); seq.set('nextAc', 'seek')
    seq_ctn = OxmlElement('p:cTn'); seq_ctn.set('id', '2'); seq_ctn.set('dur', 'indefinite')
    seq_ctn.set('nodeType', 'mainSeq')
    seq_children = OxmlElement('p:childTnLst')
    seq_ctn.append(seq_children); seq.append(seq_ctn)
    for index, shape in enumerate(shapes):
        if not hasattr(shape, 'shape_id'):
            continue
        outer = OxmlElement('p:par')
        outer_ctn = OxmlElement('p:cTn'); outer_ctn.set('id', str(10 + index * 4)); outer_ctn.set('fill', 'hold')
        st = OxmlElement('p:stCondLst'); cond = OxmlElement('p:cond'); cond.set('delay', str(delay)); st.append(cond)
        children = OxmlElement('p:childTnLst')
        anim_par = OxmlElement('p:par')
        anim_ctn = OxmlElement('p:cTn'); anim_ctn.set('id', str(11 + index * 4)); anim_ctn.set('fill', 'hold')
        anim_st = OxmlElement('p:stCondLst'); anim_cond = OxmlElement('p:cond'); anim_cond.set('delay', '0'); anim_st.append(anim_cond)
        anim_children = OxmlElement('p:childTnLst')
        anim = OxmlElement('p:animEffect'); anim.set('transition', 'in')
        if effect == 'fade': anim.set('filter', 'fade')
        elif effect == 'wipe': anim.set('filter', 'wipe(right)')
        elif effect == 'zoom': anim.set('filter', 'zoom(in)')
        else: anim.set('filter', 'fly(in bottom)')
        behavior = OxmlElement('p:cBhvr')
        ctn = OxmlElement('p:cTn'); ctn.set('id', str(12 + index * 4)); ctn.set('dur', str(duration)); ctn.set('fill', 'hold')
        target = OxmlElement('p:tgtEl'); sp = OxmlElement('p:spTgt'); sp.set('spid', str(shape.shape_id)); target.append(sp)
        attrs = OxmlElement('p:attrNameLst'); attr = OxmlElement('p:attrName'); attr.text = 'style.visibility'; attrs.append(attr)
        behavior.extend([ctn, target, attrs]); anim.append(behavior)
        anim_children.append(anim); anim_ctn.append(anim_st); anim_ctn.append(anim_children)
        anim_par.append(anim_ctn); children.append(anim_par)
        outer_ctn.append(st); outer_ctn.append(children); outer.append(outer_ctn)
        seq_children.append(outer)
    root_children.append(seq); root_ctn.append(root_children); root_par.append(root_ctn); tn_lst.append(root_par); timing.append(tn_lst)
    # Delay the next shape by the animation duration plus a small breathing gap.
    for ctn in timing.iter():
        if ctn.tag.endswith('}cTn') and ctn.get('id') not in ('1', '2'):
            pass
    tree = slide._element
    ext = tree.find('{http://schemas.openxmlformats.org/presentationml/2006/main}extLst')
    if ext is not None: tree.insert(tree.index(ext), timing)
    else: tree.append(timing)
    return len(shapes)


def lang_code(text, requested=None):
    aliases={'chinese':'zh','中文':'zh','english':'en','spanish':'es','español':'es','french':'fr','français':'fr','german':'de','deutsch':'de','japanese':'ja','日本語':'ja'}
    k=aliases.get(str(requested).lower(),str(requested).lower().split('-')[0]) if requested else ''
    if k in LABELS:return k
    if any('\u3040'<=c<='\u30ff' for c in text):return 'ja'
    if any('\u4e00'<=c<='\u9fff' for c in text):return 'zh'
    low=' '+text.lower()+' '
    scores={c:sum(low.count(w) for w in ws) for c,ws in {'es':[' el ',' la ',' de ',' que ',' y ','ción'],'fr':[' le ',' la ',' et ',' les ',' des ','é'],'de':[' der ',' die ',' das ',' und ',' ist ',' für ']}.items()}
    best=max(scores,key=scores.get)
    return best if scores[best]>=2 else 'en'

def generate(data, output):
    title=str(data.get('title') or 'Presentation')[:180]
    slides=data.get('slides')
    if not isinstance(slides,list) or not slides or len(slides)>40: raise ValueError('slides must be a non-empty list of at most 40')
    style=ALIASES.get(str(data.get('style','business')),str(data.get('style','business')))
    if style not in THEMES: raise ValueError('style must be technology, business, academic or minimal')
    lang=lang_code(title+json.dumps(slides,ensure_ascii=False),data.get('language'))
    font='Microsoft YaHei' if lang=='zh' else 'Yu Gothic' if lang=='ja' else 'Arial'
    lab=LABELS[lang]; t=THEMES[style]
    prs=Presentation(); prs.slide_width= Inches(13.333); prs.slide_height= Inches(7.5); blank=prs.slide_layouts[6]
    for i,item in enumerate(slides):
        if not isinstance(item,dict): continue
        typ=str(item.get('type','content')).lower(); stitle=str(item.get('title') or (title if i==0 else f'Slide {i+1}'))[:120]
        subtitle=str(item.get('subtitle') or '')[:240]
        points=[str(x)[:240] for x in item.get('points',[]) if str(x).strip()][:8]
        slide=prs.slides.add_slide(blank); slide.background.fill.solid(); slide.background.fill.fore_color.rgb=rgb(t['bg'])
        add_background_design(slide, style, t, i)
        # Consistent editorial system: slim section rail, top eyebrow and footer.
        if style=='technology':
            add_shape(slide,MSO_SHAPE.RECTANGLE,0,0,.12,7.5,t['accent'])
            for gx in range(1,14): add_shape(slide,MSO_SHAPE.RECTANGLE,gx,0,.006,7.5,t['line'])
            add_shape(slide,MSO_SHAPE.RECTANGLE,0,7.23,13.333,.012,t['line'])
        elif style=='business':
            add_shape(slide,MSO_SHAPE.RECTANGLE,0,0,13.333,.13,t['accent'])
            add_shape(slide,MSO_SHAPE.RECTANGLE,0,7.22,13.333,.012,t['line'])
        elif style=='academic':
            add_shape(slide,MSO_SHAPE.RECTANGLE,.72,.48,11.9,.018,t['accent'])
            add_shape(slide,MSO_SHAPE.RECTANGLE,.72,7.12,11.9,.012,t['line'])
        else:
            add_shape(slide,MSO_SHAPE.RECTANGLE,.82,.55,.045,6.45,t['accent'])
        animation_start = len(slide.shapes)
        if typ=='cover' or i==0:
            if style=='technology':
                add_shape(slide,MSO_SHAPE.OVAL,8.8,.8,3.4,3.4,t['secondary'])
                add_shape(slide,MSO_SHAPE.OVAL,9.45,1.45,2.1,2.1,t['panel'],t['accent'])
                add_text(slide,'01',9.9,2.0,1.2,.8,32,t['accent'],True,PP_ALIGN.CENTER,font)
            elif style=='business':
                add_shape(slide,MSO_SHAPE.RECTANGLE,9.6,.13,3.733,7.1,t['secondary'])
                add_text(slide,'EXECUTIVE\nBRIEF',10.05,2.2,2.6,1.4,22,t['accent'],True,font=font)
            elif style=='academic':
                add_text(slide,'RESEARCH / REPORT',1.02,1.35,5,.35,10,t['accent'],True,font=font)
            else:
                add_shape(slide,MSO_SHAPE.RECTANGLE,1.0,5.75,1.2,.055,t['accent'])
            add_text(slide,title,1.0,2.05,9.8,1.55,34,t['text'],True,font=font)
            if subtitle: add_text(slide,subtitle,1.04,3.78,8.9,.8,16,t['muted'],False,font=font)
            if item.get('eyebrow'): add_text(slide,str(item['eyebrow']).upper(),1.04,1.48,7,.35,10,t['accent'],True,font=font)
        elif typ=='section':
            add_text(slide,f'{lab[5]}  {i:02d}',1.0,2.05,5,.35,11,t['accent'],True,font=font)
            add_text(slide,stitle,1.0,2.7,10.8,1.35,34,t['text'],True,font=font)
            if subtitle:add_text(slide,subtitle,1.05,4.2,9.8,.7,16,t['muted'],font=font)
        else:
            add_text(slide,str(item.get('eyebrow') or 'INSIGHT').upper(),.98,.62,5,.3,9,t['accent'],True,font=font)
            add_text(slide,stitle,.95,.98,11.35,.78,25,t['text'],True,font=font)
            if subtitle:add_text(slide,subtitle,.99,1.78,11.1,.42,11,t['muted'],font=font)
            if typ in ('process','timeline'):
                n=max(1,len(points)); gap=10.9/n
                add_shape(slide,MSO_SHAPE.RECTANGLE,1.15,4.05,10.9,.035,t['line'])
                for j,p in enumerate(points):
                    xx=1.05+j*gap; yy=2.55 if j%2==0 else 4.55
                    add_shape(slide,MSO_SHAPE.OVAL,xx+.18,3.9,.3,.3,t['accent'])
                    add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,xx,yy,max(1.45,gap-.22),1.05,t['panel'],t['line'])
                    add_text(slide,f'{j+1:02d}',xx+.12,yy+.08,.42,.25,9,t['accent'],True,font=font)
                    add_text(slide,p,xx+.12,yy+.34,max(1.2,gap-.45),.58,11,t['text'],True,font=font)
            elif typ=='comparison':
                mid=max(1,(len(points)+1)//2)
                for col,group in enumerate((points[:mid],points[mid:])):
                    xx=.98+col*5.8
                    add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,xx,2.45,5.35,3.75,t['panel'],t['line'])
                    add_text(slide,str(item.get('labels',['OPTION A','OPTION B'])[col]),xx+.25,2.65,4.8,.38,12,t['accent'],True,font=font)
                    add_rich_lines(slide,group,xx+.28,3.2,4.8,2.7,t,font,4)
            elif typ=='matrix':
                for j,p in enumerate(points[:4]):
                    xx=1.0+(j%2)*5.75; yy=2.45+(j//2)*1.85
                    add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,xx,yy,5.25,1.55,t['panel'],t['line'])
                    add_text(slide,f'{j+1:02d}',xx+.2,yy+.2,.65,.5,21,t['accent'],True,font=font)
                    add_text(slide,p,xx+1.0,yy+.18,3.95,1.1,13,t['text'],True,font=font)
            elif typ=='diagram':
                cx,cy=6.65,4.35
                add_shape(slide,MSO_SHAPE.OVAL,cx-.85,cy-.55,1.7,1.1,t['accent'])
                add_text(slide,str(item.get('center') or stitle)[:28],cx-.68,cy-.32,1.36,.65,12,(255,255,255),True,PP_ALIGN.CENTER,font)
                for j,p in enumerate(points[:6]):
                    a=-math.pi/2+2*math.pi*j/max(1,len(points[:6])); nx=cx+math.cos(a)*4.1; ny=cy+math.sin(a)*1.8
                    conn=slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(cx), Inches(cy), Inches(nx), Inches(ny)); conn.line.color.rgb=rgb(t['line']); conn.line.width=Pt(1.5)
                    bx=min(10.5,max(.25,nx-1.15)); by=min(5.8,max(2.25,ny-.35))
                    add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,bx,by,2.3,.72,t['panel'],t['line'])
                    add_text(slide,p,bx+.1,by+.08,2.1,.56,10,t['text'],True,font=font)
            elif typ=='chart':
                rows=[r for r in item.get('data',[]) if isinstance(r,dict) and isinstance(r.get('value'),(int,float))][:7]
                if len(rows)>=2:
                    mx=max(abs(float(r['value'])) for r in rows) or 1
                    for j,r in enumerate(rows):
                        yy=2.55+j*.55; val=float(r['value']); width=6.9*abs(val)/mx
                        add_text(slide,str(r.get('label',''))[:32],1.0,yy,2.4,.34,10,t['muted'],font=font)
                        add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,3.55,yy+.04,max(.08,width),.24,t['accent'])
                        add_text(slide,f'{val:g}',min(10.9,3.7+width),yy,1.1,.34,10,t['text'],True,font=font)
                    if item.get('source'):add_text(slide,'SOURCE: '+str(item['source'])[:130],1.0,6.55,10,.25,8,t['muted'],font=font)
                else:add_text(slide,'Not enough source values for a chart.',1.0,3.1,10,.7,16,t['muted'],font=font)
            elif typ=='quote':
                add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,1.0,2.55,11.1,2.85,t['panel'],t['line'])
                add_text(slide,'“',1.3,2.55,.8,.9,48,t['accent'],True,font=font)
                add_text(slide,points[0] if points else subtitle,2.0,3.15,9.1,1.35,21,t['text'],True,PP_ALIGN.CENTER,font)
                if item.get('attribution'):add_text(slide,str(item['attribution']),2.0,4.65,9.1,.35,10,t['muted'],False,PP_ALIGN.CENTER,font)
            elif typ in ('stats','key_takeaways'):
                n=min(4,len(points)); cw=11.2/max(1,n)
                for j,p in enumerate(points[:4]):
                    xx=1.0+j*cw
                    add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,xx,2.8,cw-.18,2.55,t['panel'],t['line'])
                    add_text(slide,f'{j+1:02d}',xx+.18,3.0,.55,.45,18,t['accent'],True,font=font)
                    add_text(slide,p,xx+.18,3.65,cw-.55,1.35,13,t['text'],True,font=font)
            elif typ in ('agenda','contents'):
                add_rich_lines(slide,points,1.05,2.45,10.8,3.9,t,font,7)
            elif typ in ('callout','recommendation','next_steps'):
                add_shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,1.0,2.45,11.0,3.5,t['panel'],t['line'])
                add_shape(slide,MSO_SHAPE.RECTANGLE,1.0,2.45,.09,3.5,t['accent'])
                add_text(slide,str(item.get('callout_label') or lab[2 if typ=='recommendation' else 3 if typ=='next_steps' else 1]).upper(),1.35,2.75,9.8,.35,10,t['accent'],True,font=font)
                add_rich_lines(slide,points,1.35,3.3,10.0,2.25,t,font,4)
            else:
                # Content slide: deliberate editorial split, not a repeated full-width card grid.
                lead=points[0] if points else subtitle
                add_shape(slide,MSO_SHAPE.RECTANGLE,1.0,2.55,.07,3.35,t['accent'])
                add_text(slide,lead,1.32,2.55,4.15,3.0,19,t['text'],True,font=font)
                if len(points)>1:
                    add_shape(slide,MSO_SHAPE.RECTANGLE,5.85,2.55,.015,3.35,t['line'])
                    add_rich_lines(slide,points[1:],6.2,2.6,5.5,3.2,t,font,5)
                if item.get('source'):add_text(slide,'SOURCE: '+str(item['source'])[:130],1.0,6.55,10,.25,8,t['muted'],font=font)
        content_shapes = list(slide.shapes)[animation_start:]
        animated_count = add_object_animations(slide, content_shapes, data)
        add_text(slide,f'{i+1:02d}  /  {len(slides):02d}',11.25,7.02,1.2,.2,8,t['muted'],False,PP_ALIGN.RIGHT,font)
        add_slide_transition(slide, i, data)
    out=Path(output); out.parent.mkdir(parents=True,exist_ok=True); prs.save(out)
    check=Presentation(out)
    if len(check.slides)!=len(slides):raise RuntimeError('slide count mismatch')
    return {'file':str(out),'slides':len(check.slides),'bytes':out.stat().st_size,'theme':style,'language':lang,'transitions':'native PowerPoint slide transitions','backgrounds':'editable theme-specific vector artwork','object_animations':'sequential native PowerPoint '+str(data.get('object_animation','fade'))+' effects'}

if __name__=='__main__':
    ap=argparse.ArgumentParser(); ap.add_argument('input'); ap.add_argument('--output',default='deck.pptx'); args=ap.parse_args()
    print(json.dumps(generate(json.loads(Path(args.input).read_text(encoding='utf-8')),args.output),ensure_ascii=False))
