#!/usr/bin/env python3
"""Source-based history and ethics additions; Italian master and English translation."""
import base64, hashlib, io, json, re, time, urllib.request
from html import escape
from pathlib import Path
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from docx import Document
from docx.shared import Inches as DI
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

ROOT=Path(__file__).resolve().parents[1]
J=json.loads((ROOT/'tools'/'history_ethics.json').read_text(encoding='utf-8'))
PHOTO_URL='https://upload.wikimedia.org/wikipedia/commons/b/b1/Papa_Le%C3%B3n_XIV.jpg'
INK='19344A'; TEAL='126E75'; PALE='E9F4F4'; MUTED='526773'
def refs(n,lang):
    label,url=J['refs'][str(n)]
    if n==135 and lang=='IT': url='https://magazine.unibo.it/it/articoli/come-sara-il-centro-europeo-di-ricerca-sull2019intelligenza-artificiale'
    if n==133 and lang=='EN': url=url.replace('{lang}','it')
    return label,url.replace('{lang}',lang.lower())
def photo():
    cache=ROOT/'sources'/'pope_leo_xiv.jpg'; digest=cache.with_suffix('.sha256')
    if cache.exists():
        b=cache.read_bytes()
        if not digest.exists() or hashlib.sha256(b).hexdigest()!=digest.read_text().strip(): raise ValueError('Pope photo checksum mismatch')
    else:
        err=None
        for url in [PHOTO_URL,'https://commons.wikimedia.org/wiki/Special:FilePath/Papa_Le%C3%B3n_XIV.jpg',PHOTO_URL]:
            try:
                req=urllib.request.Request(url,headers={'User-Agent':'SanRemigioAI/1.0 (educational publication; https://github.com/desalvo/AI)'})
                with urllib.request.urlopen(req,timeout=40) as r: b=r.read(25*1024*1024+1)
                if len(b)>25*1024*1024: raise ValueError('Image too large')
                with Image.open(io.BytesIO(b)) as im:
                    im.verify()
                cache.write_bytes(b); digest.write_text(hashlib.sha256(b).hexdigest()+'\n')
                break
            except Exception as e:
                err=e; time.sleep(3)
        else: raise RuntimeError('Cannot retrieve licensed documentary photograph') from err
    with Image.open(io.BytesIO(b)) as im:
        im=ImageOps.exif_transpose(im).convert('RGB'); im.thumbnail((1400,1400))
        out=io.BytesIO(); im.save(out,format='JPEG',quality=92); return out.getvalue()
def txt(slide,x,y,w,h,content,size=18,color=INK,bold=False):
    s=slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=s.text_frame
    tf.clear(); tf.word_wrap=True; tf.margin_left=Inches(.04); tf.margin_right=Inches(.04); tf.margin_top=Inches(.02); tf.margin_bottom=Inches(.02)
    p=tf.paragraphs[0]; r=p.add_run(); r.text=content; r.font.name='Aptos'; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=RGBColor.from_string(color)
    return r
def rect(slide,x,y,w,h,fill=PALE):
    s=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x),Inches(y),Inches(w),Inches(h)); s.fill.solid(); s.fill.fore_color.rgb=RGBColor.from_string(fill); s.line.fill.background(); return s
def fitpic(slide,b,x,y,w,h):
    with Image.open(io.BytesIO(b)) as im: a=im.width/im.height
    iw=min(w,h*a); ih=iw/a
    slide.shapes.add_picture(io.BytesIO(b),Inches(x+(w-iw)/2),Inches(y+(h-ih)/2),width=Inches(iw),height=Inches(ih))
def addslide(prs,lang,key,photo_bytes,footer):
    d=J[lang]; a=d[key]; it=lang=='IT'; s=prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb=RGBColor.from_string('FFFFFF')
    txt(s,.65,.32,11.8,.4,'02 / '+('STORIA' if it else 'HISTORY') if key=='ape' else '04 / '+('ETICA E DIRITTO' if it else 'ETHICS AND LAW'),14,TEAL,True)
    txt(s,.65,.80,12.0,.62,a['title'],30,INK,True)
    txt(s,.65,1.48,12.0,.48,a['sub'],18,MUTED)
    for i,b in enumerate(a['bullets']):
        txt(s,.67,2.13+i*.81,7.40,.77,'•  '+b,17)
    if key=='pope':
        fitpic(s,photo_bytes,8.35,2.03,4.27,3.55)
        txt(s,8.38,5.63,4.22,.45,d['photoCredit'],10,MUTED)
    else:
        for i,(label,desc) in enumerate(a['flow']):
            y=2.10+i*1.13
            rect(s,8.45,y,4.12,.91)
            txt(s,8.62,y+.09,3.8,.32,label,16,TEAL,True)
            txt(s,8.62,y+.43,3.8,.38,desc,13)
            if i<2: txt(s,10.31,y+.90,.4,.27,'↓',14,TEAL,True)
    rect(s,.65,5.62,7.35,.65)
    txt(s,.83,5.72,7.0,.51,a['take'],15,TEAL,True)
    rr=list(a['refs'])+([139] if key=='pope' else [])
    for i,n in enumerate(rr):
        label,url=refs(n,lang)
        short=({132:'Enciclica integrale' if it else 'Full encyclical',133:'Promulgazione' if it else 'Promulgation',134:'Manifesto e petizione' if it else 'Manifesto and petition',135:'Università di Bologna' if it else 'University of Bologna',136:'Storia INFN' if it else 'INFN history',137:'APE Lab / HBP',138:'APE Lab / EBRAINS',139:'Foto / Photo CC0'})[n]
        r=txt(s,.68+i*4.12,6.45,3.95,.32,short,13,TEAL); r.hyperlink.address=url
    txt(s,.65,7.02,12,.26,footer,10,MUTED)
    txt(s,12.45,7.02,.52,.25,'0',10,MUTED)
    s.notes_slide.notes_text_frame.text='\n\n'.join(a['paragraphs'])+'\n\n'+'\n'.join(f'{refs(n,lang)[0]} — {refs(n,lang)[1]}' for n in rr)
    return s
def slide_text(s):
    return [sh.text.strip() for sh in s.shapes if sh.has_text_frame and sh.text.strip()]
def slides(path,lang,b):
    prs=Presentation(path); d=J[lang]
    if len(prs.slides)!=136: raise ValueError('Unexpected base slide count')
    footer=next(t for t in slide_text(prs.slides[0]) if '10/12/2026' in t and 'alessandro.desalvo@' in t)
    # Skip the cover and table of contents: their labels can repeat chapter titles.
    # Still require exactly one matching slide in the actual presentation body.
    def find(title):
        m=[i for i,s in enumerate(prs.slides) if i >= 2 and title in slide_text(s)]
        if len(m)!=1: raise ValueError('Slide anchor: '+title+' '+str(m))
        return m[0]
    for key,anchor in [('ape',d['history']),('pope',d['chapter5']),('manifesto',d['chapter5'])]:
        idx=find(anchor); addslide(prs,lang,key,b,footer)
        lst=prs.slides._sldIdLst; sid=lst[-1]; lst.remove(sid); lst.insert(idx,sid)
    for i,s in enumerate(prs.slides,1):
        nums=[sh for sh in s.shapes if sh.has_text_frame and re.fullmatch(r'\d+',sh.text.strip()) and sh.top>Inches(6.8) and sh.left>Inches(11.9)]
        if len(nums)!=1: raise ValueError(f'Page number on slide {i}: {len(nums)}')
        p=nums[0].text_frame.paragraphs[0]
        if p.runs:
            p.runs[0].text=str(i)
            for r in p.runs[1:]: r.text=''
        else: p.text=str(i)
    prs.save(path)
def hyperlink(p,label,url):
    h=OxmlElement('w:hyperlink'); h.set(qn('r:id'),p.part.relate_to(url,RT.HYPERLINK,is_external=True))
    r=OxmlElement('w:r'); rp=OxmlElement('w:rPr')
    color=OxmlElement('w:color'); color.set(qn('w:val'),TEAL); rp.append(color)
    u=OxmlElement('w:u'); u.set(qn('w:val'),'single'); rp.append(u); r.append(rp)
    t=OxmlElement('w:t'); t.text=label; r.append(t); h.append(r); p._p.append(h)
def word(path,lang,b):
    doc=Document(path); d=J[lang]; it=lang=='IT'
    def anchor(title):
        ps=[p for p in doc.paragraphs if p.text==title and p.style.name.startswith('Heading')]
        if len(ps)!=1: raise ValueError('Word anchor: '+title)
        return ps[0]
    for key,title in [('ape',d['history']),('pope',d['ethics']),('manifesto',d['ethics'])]:
        a=d[key]; p=anchor(title)
        p.insert_paragraph_before(a['title'],'Heading 2')
        p.insert_paragraph_before(a['sub'])
        for i,v in enumerate(a['paragraphs']):
            p.insert_paragraph_before(v)
            if i==0 and key=='pope':
                pp=p.insert_paragraph_before(); pp.alignment=WD_ALIGN_PARAGRAPH.CENTER
                pp.add_run().add_picture(io.BytesIO(b),height=DI(2.15))
                cap=p.insert_paragraph_before(d['photoCredit'],'Caption'); cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
        if key!='pope':
            table=doc.add_table(rows=0,cols=2); table.style='Table Grid'
            for label,desc in a['flow']:
                c=table.add_row().cells; c[0].text=label; c[1].text=desc
            p._p.addprevious(table._tbl)
        q=p.insert_paragraph_before()
        q.add_run(d['sourceLabel']+': ').bold=True
        for i,n in enumerate(a['refs']+([139] if key=='pope' else [])):
            if i: q.add_run(' · ')
            label,url=refs(n,lang); hyperlink(q,label,url)
    p=anchor(d['bio'])
    for n in range(132,140):
        q=p.insert_paragraph_before(style='Reference'); label,url=refs(n,lang)
        q.add_run(f'[{n}] {label} — '); hyperlink(q,url,url)
    doc.save(path)
def html(path,lang,b):
    d=J[lang]; s=path.read_text(encoding='utf-8')
    for key,title in [('ape',d['history']),('pope',d['ethics']),('manifesto',d['ethics'])]:
        a=d[key]; block=f'<h3 id="new-{key}">{escape(a["title"])}</h3><p class="subtitle">{escape(a["sub"])}</p>'
        for i,v in enumerate(a['paragraphs']):
            block+='<p>'+escape(v)+'</p>'
            if i==0 and key=='pope':
                block+='<figure><img alt="Leo XIV" style="max-height:300px;width:auto" src="data:image/jpeg;base64,'+base64.b64encode(b).decode()+'"><figcaption>'+escape(d['photoCredit'])+'</figcaption></figure>'
        if key!='pope':
            block+='<table><tbody>'+''.join('<tr><th scope="row">'+escape(x)+'</th><td>'+escape(y)+'</td></tr>' for x,y in a['flow'])+'</tbody></table>'
        block+='<p class="reference">'+escape(d['sourceLabel'])+': '+ ' · '.join('<a href="'+escape(refs(n,lang)[1],quote=True)+'">'+escape(refs(n,lang)[0])+'</a>' for n in a['refs']+([139] if key=='pope' else []))+'</p>'
        pattern=r'<h[23]\b[^>]*>'+re.escape(escape(title)) +r'</h[23]>'
        s,count=re.subn(pattern,lambda m:block+m[0],s)
        if count!=1: raise ValueError('HTML anchor: '+title)
    block=''.join(f'<p class="reference">[{n}] {escape(refs(n,lang)[0])} — <a href="{escape(refs(n,lang)[1],quote=True)}">{escape(refs(n,lang)[1])}</a></p>' for n in range(132,140))
    s,count=re.subn(r'<h2\b[^>]*>'+re.escape(escape(d['bio']))+r'</h2>',lambda m:block+m[0],s)
    if count!=1: raise ValueError('HTML biography anchor')
    path.write_text(s,encoding='utf-8')
def apply(out):
    b=photo()
    for lang in ('IT','EN'):
        slides(out/f'San_Remigio_AI_{lang}.pptx',lang,b)
        word(out/f'San_Remigio_AI_Articolo_{lang}.docx',lang,b)
        html(out/f'San_Remigio_AI_Articolo_{lang}.html',lang,b)
    print('History and ethics: three new slides per language; articles and references updated.')
