#!/usr/bin/env python3
"""Source-based history and ethics additions; Italian master and English translation."""
import base64, hashlib, io, json, re, time, urllib.request
from html import escape, unescape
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
# Bilingual historical profiles and image-level attribution.
for _lang, _profiles in json.loads("{\"IT\":{\"cabibbo\":{\"title\":\"Nicola Cabibbo (1935–2010)\",\"sub\":\"Fisica delle particelle, ricerca pubblica e supercalcolo\",\"bullets\":[\"1963: formula la teoria del mescolamento dei quark (angolo di Cabibbo), base della futura matrice CKM.\",\"Docente alla Sapienza; presidente dell’INFN e della Pontificia Accademia delle Scienze.\",\"Nel 1984 avvia APE con Giorgio Parisi e altri ricercatori: la fisica teorica incontra l’informatica.\",\"Il Nobel 2008 premiò Kobayashi e Maskawa per un’estensione della teoria; la sua esclusione fu molto discussa.\"],\"take\":\"Un contributo da Nobel, pur senza ricevere il premio.\",\"paragraphs\":[\"Nicola Cabibbo, nato a Roma nel 1935 e scomparso nel 2010, fu uno dei protagonisti della fisica teorica italiana. Nel 1963 spiegò la struttura delle interazioni deboli mediante il mescolamento oggi descritto dall’angolo di Cabibbo; questo lavoro preparò la teoria di Kobayashi e Maskawa e la matrice CKM del Modello Standard.\",\"Fu docente alla Sapienza, presidente dell’INFN e della Pontificia Accademia delle Scienze. Con Giorgio Parisi e altri colleghi promosse il progetto APE, dimostrando quanto simulazione numerica e progettazione hardware potessero contribuire alla ricerca fondamentale.\",\"Cabibbo fu pubblicamente considerato meritevole del Nobel per la fisica. Nel 2008 il premio andò a Kobayashi e Maskawa (insieme a Nambu per un altro contributo), suscitando ampio dibattito sulla sua esclusione. Non si può confermare una specifica candidatura ufficiale recente: le nomine Nobel sono riservate per 50 anni. [140–142]\"],\"refs\":[140,141,142],\"photo\":\"Nicola Cabibbo, Nagoya 2006. Marcella Bona / Wikimedia Commons, CC BY-SA 2.0.\"},\"parisi\":{\"title\":\"Giorgio Parisi (1948–)\",\"sub\":\"Premio Nobel per la Fisica 2021 • Dai quark ai sistemi complessi\",\"bullets\":[\"Allievo di Cabibbo alla Sapienza; fisico teorico e ricercatore associato INFN.\",\"Ha studiato sistemi disordinati, vetri di spin e fenomeni collettivi complessi.\",\"Nobel 2021 per le scoperte sulle relazioni tra disordine e fluttuazioni nei sistemi fisici.\",\"Cofondatore di APE: architettura, compilatore e algoritmi per le simulazioni.\"],\"take\":\"Dalla fisica computazionale alla ricerca indipendente sull’AI.\",\"paragraphs\":[\"Giorgio Parisi, nato a Roma nel 1948, si laureò alla Sapienza nel 1970 sotto la guida di Nicola Cabibbo. Ha contribuito alla fisica delle particelle, alla meccanica statistica e alla comprensione dei sistemi complessi, in particolare dei vetri di spin e dei sistemi disordinati.\",\"Nel 2021 ricevette il premio Nobel per la Fisica per il suo lavoro sul rapporto fra disordine e fluttuazioni nei sistemi fisici. Le sue ricerche hanno ricadute in discipline diverse, dalle reti neurali alla biologia e all’ottimizzazione.\",\"Fu tra gli ideatori di APE con Cabibbo, contribuendo all’architettura, al compilatore e agli algoritmi di simulazione. La sua successiva iniziativa per un centro europeo di ricerca indipendente sull’AI è ripresa nel capitolo dedicato all’etica. [143–145]\"],\"refs\":[143,144,145],\"photo\":\"Giorgio Parisi, 2006. Lorenza Parisi / Wikimedia Commons, CC BY-SA 4.0.\"}},\"EN\":{\"cabibbo\":{\"title\":\"Nicola Cabibbo (1935–2010)\",\"sub\":\"Particle physics, public research and supercomputing\",\"bullets\":[\"1963: formulated quark mixing (the Cabibbo angle), a foundation of the later CKM matrix.\",\"Professor at Sapienza; president of INFN and the Pontifical Academy of Sciences.\",\"In 1984 launched APE with Giorgio Parisi and other researchers, connecting physics and computing.\",\"The 2008 Nobel honoured Kobayashi and Maskawa for an extension of the theory; his omission was widely debated.\"],\"take\":\"Nobel-worthy scientific contributions, despite never receiving the prize.\",\"paragraphs\":[\"Nicola Cabibbo, born in Rome in 1935 and deceased in 2010, was a leading Italian theoretical physicist. In 1963 he explained aspects of weak interactions through the mixing now described by the Cabibbo angle, laying the groundwork for the Kobayashi–Maskawa theory and the Standard Model CKM matrix.\",\"He taught at Sapienza and served as president of INFN and the Pontifical Academy of Sciences. Together with Giorgio Parisi and colleagues he initiated APE, demonstrating how numerical simulation and hardware design could advance fundamental research.\",\"Cabibbo was publicly regarded as deserving a physics Nobel. In 2008 the prize went to Kobayashi and Maskawa (alongside Nambu for a separate contribution), prompting debate over Cabibbo’s omission. A particular recent official nomination cannot be confirmed: Nobel nominations remain confidential for 50 years. [140–142]\"],\"refs\":[140,141,142],\"photo\":\"Nicola Cabibbo, Nagoya 2006. Marcella Bona / Wikimedia Commons, CC BY-SA 2.0.\"},\"parisi\":{\"title\":\"Giorgio Parisi (1948–)\",\"sub\":\"2021 Nobel Prize in Physics • From quarks to complex systems\",\"bullets\":[\"Cabibbo’s student at Sapienza; theoretical physicist and INFN research associate.\",\"Studied disordered systems, spin glasses and complex collective phenomena.\",\"2021 Nobel Prize for discoveries about disorder and fluctuations in physical systems.\",\"APE co-founder: architecture, compiler and simulation algorithms.\"],\"take\":\"From computational physics to independent AI research.\",\"paragraphs\":[\"Giorgio Parisi, born in Rome in 1948, graduated from Sapienza in 1970 under Nicola Cabibbo. His contributions span particle physics, statistical mechanics and the understanding of complex systems, notably spin glasses and disordered systems.\",\"In 2021 he received the Nobel Prize in Physics for work on the relationship between disorder and fluctuations in physical systems. His research has implications across disciplines, from neural networks to biology and optimisation.\",\"He co-founded APE with Cabibbo, contributing to the architecture, compiler and simulation algorithms. His later initiative for an independent European AI research centre is discussed in the ethics chapter. [143–145]\"],\"refs\":[143,144,145],\"photo\":\"Giorgio Parisi, 2006. Lorenza Parisi / Wikimedia Commons, CC BY-SA 4.0.\"}}}").items():
    J[_lang].update(_profiles)
J['refs'].update(json.loads("{\"140\":[\"INFN — Nicola Cabibbo biography\",\"https://scienzapertutti.infn.it/rubriche/biografie/905-nicola-cabibbo\"],\"141\":[\"INFN — Physics and the Nobel Prize\",\"https://www.infn.it/fisica-da-nobel/\"],\"142\":[\"Nobel Prize — nomination confidentiality\",\"https://www.nobelprize.org/nomination/map1/help.php\"],\"143\":[\"INFN — Giorgio Parisi, Nobel Prize 2021\",\"https://w3.lnf.infn.it/a-giorgio-parisi-il-premio-nobel-per-la-fisica-2021/\"],\"144\":[\"Giorgio Parisi — Biography\",\"https://www.parisigiorgio.it/en/biography/\"],\"145\":[\"A scientific portrait of Giorgio Parisi (2023)\",\"https://doi.org/10.1088/2632-072X/acb8a1\"],\"146\":[\"Marcella Bona — Nicola Cabibbo, CC BY-SA 2.0\",\"https://commons.wikimedia.org/wiki/File:Nicola_Cabibbo.jpg\"],\"147\":[\"Lorenza Parisi — Giorgio Parisi, CC BY-SA 4.0\",\"https://commons.wikimedia.org/wiki/File:Parisi_giorgio.jpg\"],\"148\":[\"Cabibbo and Bonolis, EPJ H 50, 8 (2025), fig. 10; Enzo Marinari, CC BY 4.0\",\"https://doi.org/10.1140/epjh/s13129-025-00099-6\"]}"))
for _lang in ('IT','EN'):
    J[_lang]['cabibbo']['refs'].append(146)
    J[_lang]['parisi']['refs'].append(147)
    J[_lang]['ape']['refs'].append(148)
    J[_lang]['ape']['title'] = 'APE: il supercalcolo italiano' if _lang=='IT' else 'APE: Italian supercomputing'
    J[_lang]['ape']['photo'] = ('Il primo APE e il gruppo di ricerca. Foto: cortesia di Enzo Marinari; Cabibbo e Bonolis, EPJ H (2025), fig. 10, CC BY 4.0.' if _lang=='IT' else 'Early APE and the research team. Photo courtesy of Enzo Marinari; Cabibbo and Bonolis, EPJ H (2025), fig. 10, CC BY 4.0.')
    J[_lang]['ape']['bullets'][0] = ('1984: Nicola Cabibbo e Giorgio Parisi promuovono APE all’INFN per simulare la cromodinamica quantistica.' if _lang=='IT' else '1984: Nicola Cabibbo and Giorgio Parisi initiate APE at INFN for quantum chromodynamics simulations.')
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
def history_photo(key):
    names={'cabibbo':'Nicola_Cabibbo.jpg','parisi':'Parisi_giorgio.jpg'}
    if key in names:
        name=names[key]
        h=hashlib.md5(name.encode()).hexdigest()
        urls=[f'https://upload.wikimedia.org/wikipedia/commons/{h[0]}/{h[:2]}/{name}',f'https://commons.wikimedia.org/wiki/Special:FilePath/{name}']
    else:
        urls=['https://media.springernature.com/lw685/springer-static/image/art%3A10.1140%2Fepjh%2Fs13129-025-00099-6/MediaObjects/13129_2025_99_Fig10_HTML.jpg']
    err=None
    for url in urls*2:
        try:
            req=urllib.request.Request(url,headers={'User-Agent':'SanRemigioAI/1.0 (educational publication; https://github.com/desalvo/AI)'})
            with urllib.request.urlopen(req,timeout=40) as r: b=r.read(15*1024*1024+1)
            if len(b)>15*1024*1024: raise ValueError('Historical photo too large')
            with Image.open(io.BytesIO(b)) as im: im.verify()
            return b
        except Exception as e:
            err=e; time.sleep(2)
    raise RuntimeError('Cannot retrieve credited historical photo: '+key) from err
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
    txt(s,.65,.32,11.8,.4,('APPENDICE A / BIOGRAFIE' if it else 'APPENDIX A / BIOGRAPHIES') if key in ('cabibbo','parisi') else ('02 / '+('STORIA' if it else 'HISTORY') if key=='ape' else '04 / '+('ETICA E DIRITTO' if it else 'ETHICS AND LAW')),14,TEAL,True)
    txt(s,.65,.80,12.0,.62,a['title'],30,INK,True)
    txt(s,.65,1.48,12.0,.48,('Giorgio Parisi (Nobel 2021) e Pierluigi Contucci • Bologna, 9 ottobre 2025' if it else 'Giorgio Parisi (2021 Nobel) and Pierluigi Contucci • Bologna, 9 October 2025') if key=='manifesto' else a['sub'],18,MUTED)
    for i,b in enumerate(a['bullets']):
        txt(s,.67,2.13+i*.81,7.40,.77,'•  '+b,17)
    if key in ('pope','cabibbo','parisi','ape'):
        fitpic(s,photo_bytes,8.35,2.03,4.27,2.45 if key in ('cabibbo','parisi') else (3.25 if key=='ape' else 3.55))
        credit=d['photoCredit'] if key=='pope' else a['photo']
        r=txt(s,8.38,4.56 if key in ('cabibbo','parisi') else (5.35 if key=='ape' else 5.63),4.22,.66,credit,10,MUTED)
        if key!='pope':
            r.hyperlink.address={'cabibbo':'https://creativecommons.org/licenses/by-sa/2.0/','parisi':'https://creativecommons.org/licenses/by-sa/4.0/','ape':'https://creativecommons.org/licenses/by/4.0/'}[key]
        if key=='ape':
            txt(s,8.38,6.03,4.22,.32,'APE → APE100 → APEmille → apeNEXT',11,TEAL,True)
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
        short=({132:'Enciclica integrale' if it else 'Full encyclical',133:'Promulgazione' if it else 'Promulgation',134:'Manifesto e petizione' if it else 'Manifesto and petition',135:'Università di Bologna' if it else 'University of Bologna',136:'Storia INFN' if it else 'INFN history',137:'APE Lab / HBP',138:'APE Lab / EBRAINS',139:'Foto / Photo CC0',140:'INFN / Cabibbo',141:'Nobel 2008',142:'Nobel nominations',143:'INFN / Nobel 2021',144:'Biografia / Biography',145:'Scientific portrait',146:'Foto / Photo CC BY-SA',147:'Foto / Photo CC BY-SA',148:'Foto APE / APE photo'}).get(n,label)
        r=txt(s,.68+i*(12.0/len(rr)),6.45,12.0/len(rr)-.13,.32,short,11 if len(rr)>3 else 13,TEAL); r.hyperlink.address=url
    txt(s,.65,7.02,12,.26,footer,10,MUTED)
    txt(s,12.45,7.02,.52,.25,'0',10,MUTED)
    s.notes_slide.notes_text_frame.text='\n\n'.join(a['paragraphs'])+'\n\n'+'\n'.join(f'{refs(n,lang)[0]} — {refs(n,lang)[1]}' for n in rr)
    return s
def internal_link(slide,x,y,w,h,label,target,size=13):
    txt(slide,x,y,w,h,label,size,TEAL,True)
    slide.shapes[-1].click_action.target_slide=target

def compact_ape(prs,lang,images,footer):
    """Keep the main history slide focused on hardware and scientific continuity."""
    d=J[lang]; it=lang=='IT'; s=prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb=RGBColor.from_string('FFFFFF')
    txt(s,.65,.32,11.8,.4,'02 / '+('STORIA' if it else 'HISTORY'),14,TEAL,True)
    txt(s,.65,.80,12,.62,'APE: il supercalcolo italiano' if it else 'APE: Italian supercomputing',30,INK,True)
    txt(s,.65,1.48,12,.43,'Dalla fisica teorica al calcolo parallelo e alle neuroscienze' if it else 'From theoretical physics to parallel computing and neuroscience',17,MUTED)
    points=[
        '1984: Nicola Cabibbo, fisico teorico, e Giorgio Parisi, Nobel per la Fisica 2021, promuovono APE all’INFN.' if it else '1984: Nicola Cabibbo, theoretical physicist, and Giorgio Parisi, 2021 Physics Nobel laureate, initiate APE at INFN.',
        'APE, APE100, APEmille e apeNEXT: simulazioni QCD, architetture parallele e interconnessioni.' if it else 'APE, APE100, APEmille and apeNEXT: QCD simulations, parallel architectures and interconnects.',
        '2016–2023: WaveScalES e DPSNN nello Human Brain Project; continuità in EBRAINS (Cobrawap).' if it else '2016–2023: WaveScalES and DPSNN in the Human Brain Project; continuity in EBRAINS (Cobrawap).']
    for i,body in enumerate(points):
        txt(s,.67,2.13+i*1.03,7.40,.95,'•  '+body,17)
    fitpic(s,images['ape'],8.35,2.05,4.27,2.85)
    cr=txt(s,8.38,4.96,4.22,.60,d['ape']['photo'],10,MUTED); cr.hyperlink.address='https://creativecommons.org/licenses/by/4.0/'
    rect(s,.65,5.62,7.35,.65)
    txt(s,.83,5.72,7.0,.51,d['ape']['take'],15,TEAL,True)
    for i,(n,label) in enumerate([(136,'INFN / APE'),(137,'APE Lab / HBP'),(138,'EBRAINS'),(148,'Foto APE / APE photo')]):
        r=txt(s,.68+i*3.0,6.45,2.85,.30,label,12,TEAL); r.hyperlink.address=refs(n,lang)[1]
    txt(s,.65,7.02,12,.26,footer,10,MUTED)
    txt(s,12.45,7.02,.52,.25,'0',10,MUTED)
    s.notes_slide.notes_text_frame.text='\n\n'.join(d['ape']['paragraphs'])+'\n\n'+('Biografie: appendice A.' if it else 'Biographies: Appendix A.')+'\n'+'\n'.join(f'{refs(n,lang)[0]} — {refs(n,lang)[1]}' for n in d['ape']['refs'])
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
    # Base slide 61 is the Appendix A divider, as recorded in the handoff.
    # Place biographies immediately after it; keep the main section length unchanged.
    divider=prs.slides[60]
    if not any(('APPENDICE A' if lang=='IT' else 'APPENDIX A') in t.upper() for t in slide_text(divider)):
        raise ValueError('Appendix A divider mismatch')
    targets={}
    for offset,key in enumerate(('cabibbo','parisi')):
        targets[key]=addslide(prs,lang,key,b[key],footer)
        lst=prs.slides._sldIdLst; sid=lst[-1]; lst.remove(sid); lst.insert(61+offset,sid)
    main={}
    for key,anchor in [('ape',d['history']),('pope',d['chapter5']),('manifesto',d['chapter5'])]:
        idx=find(anchor)
        main[key]=compact_ape(prs,lang,b,footer) if key=='ape' else addslide(prs,lang,key,b[key] if key=='pope' else b['pope'],footer)
        lst=prs.slides._sldIdLst; sid=lst[-1]; lst.remove(sid); lst.insert(idx,sid)
    # Native internal slide actions, resolved to final slide numbers after reordering.
    it=lang=='IT'
    numbers={key:next(i for i,s in enumerate(prs.slides,1) if s.slide_id==target.slide_id) for key,target in targets.items()}
    for i,key in enumerate(('cabibbo','parisi')):
        label=('Appendice A' if it else 'Appendix A')+f' · {key.capitalize()} ({numbers[key]})'
        internal_link(main['ape'],8.38,5.66+i*.36,4.22,.33,label,targets[key],12)
    internal_link(main['manifesto'],8.45,5.68,4.12,.40,('Appendice A' if it else 'Appendix A')+f' · Parisi ({numbers["parisi"]})',targets['parisi'],13)
    for key,target in targets.items():
        internal_link(target,8.38,5.55,4.22,.35,'Torna ad APE' if it else 'Back to APE',main['ape'],13)
        if key=='parisi':
            internal_link(target,8.38,5.94,4.22,.35,'Torna al manifesto' if it else 'Back to manifesto',main['manifesto'],13)
    if len(prs.slides)!=141: raise ValueError('Expected 141 slides after appendix insertion')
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
def article_plan(d):
    # Main history/ethics sections first; complete biographies belong to Appendix A.
    return [('ape',d['history']),('pope',d['ethics']),('manifesto',d['ethics']),('cabibbo',None),('parisi',None)]

def appendix_heading(text,lang,letter):
    prefix='Appendice' if lang=='IT' else 'Appendix'
    return bool(re.match(r'^'+prefix+r'\s+'+letter+r'(?:\s|[.:—–-]|$)',text.strip(),re.I)) and not bool(re.match(r'^'+prefix+r'\s+'+letter+r'\.\d',text.strip(),re.I))

def article_paragraphs(d,key,lang):
    ps=list(d[key]['paragraphs'])
    if key=='ape':
        if lang=='IT':
            ps[0]=ps[0].replace('Nicola Cabibbo','Nicola Cabibbo, fisico teorico',1).replace('Giorgio Parisi','Giorgio Parisi (Nobel per la Fisica 2021)',1)
        else:
            ps[0]=ps[0].replace('Nicola Cabibbo','Nicola Cabibbo, a theoretical physicist',1).replace('Giorgio Parisi','Giorgio Parisi (2021 Physics Nobel laureate)',1)
    if key=='manifesto':
        if lang=='IT':
            ps[0]=ps[0].replace('Giorgio Parisi','Giorgio Parisi (Nobel per la Fisica 2021)',1)
        else:
            ps[0]=ps[0].replace('Giorgio Parisi','Giorgio Parisi (2021 Physics Nobel laureate)',1)
    return ps

def article_nav(key,lang):
    it=lang=='IT'
    if key=='ape':
        return [('cabibbo','Appendice A: Nicola Cabibbo' if it else 'Appendix A: Nicola Cabibbo'),('parisi','Appendice A: Giorgio Parisi' if it else 'Appendix A: Giorgio Parisi')]
    if key=='manifesto':
        return [('parisi','Appendice A: Giorgio Parisi' if it else 'Appendix A: Giorgio Parisi')]
    if key in ('cabibbo','parisi'):
        links=[('ape','Torna alla sezione APE' if it else 'Back to APE')]
        if key=='parisi':
            links.append(('manifesto','Torna al manifesto' if it else 'Back to the manifesto'))
        return links
    return []

def bookmark(p,name,number):
    a=OxmlElement('w:bookmarkStart'); a.set(qn('w:id'),str(number)); a.set(qn('w:name'),name)
    z=OxmlElement('w:bookmarkEnd'); z.set(qn('w:id'),str(number))
    p._p.insert(1 if p._p.pPr is not None else 0,a); p._p.append(z)

def internal_word_link(p,label,target):
    h=OxmlElement('w:hyperlink'); h.set(qn('w:anchor'),'AI_'+target); h.set(qn('w:history'),'1')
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
    def appendix(letter):
        ps=[p for p in doc.paragraphs if p.style.name.startswith('Heading') and appendix_heading(p.text,lang,letter)]
        if len(ps)!=1: raise ValueError(f'Word Appendix {letter}: {[p.text for p in ps]}')
        return ps[0]
    aa,ab=appendix('A'),appendix('B')
    bookmark_ids=[int(x.get(qn('w:id'))) for x in doc.element.xpath('.//w:bookmarkStart') if x.get(qn('w:id'),'').isdigit()]
    base=max(bookmark_ids,default=0)+1
    for offset,(key,title) in enumerate(article_plan(d)):
        a=d[key]; p=anchor(title) if title is not None else ab
        heading=p.insert_paragraph_before(a['title'],'Heading 2')
        bookmark(heading,'AI_'+key,base+offset)
        p.insert_paragraph_before(a['sub'])
        for i,v in enumerate(article_paragraphs(d,key,lang)):
            p.insert_paragraph_before(v)
            if i==0 and key in ('pope','cabibbo','parisi','ape'):
                pp=p.insert_paragraph_before(); pp.alignment=WD_ALIGN_PARAGRAPH.CENTER
                pp.add_run().add_picture(io.BytesIO(b[key]),height=DI(.85 if key in ('cabibbo','parisi') else 2.15))
                cap=p.insert_paragraph_before(d['photoCredit'] if key=='pope' else a['photo'],'Caption'); cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
                if key!='pope':
                    cap.add_run(' · '); hyperlink(cap,'CC',{'cabibbo':'https://creativecommons.org/licenses/by-sa/2.0/','parisi':'https://creativecommons.org/licenses/by-sa/4.0/','ape':'https://creativecommons.org/licenses/by/4.0/'}[key])
        if 'flow' in a:
            table=doc.add_table(rows=0,cols=2); table.style='Table Grid'
            for label,desc in a['flow']:
                c=table.add_row().cells; c[0].text=label; c[1].text=desc
            p._p.addprevious(table._tbl)
        nav=article_nav(key,lang)
        if nav:
            q=p.insert_paragraph_before()
            for i,(target,label) in enumerate(nav):
                if i: q.add_run(' · ')
                internal_word_link(q,label,target)
        q=p.insert_paragraph_before()
        q.add_run(d['sourceLabel']+': ').bold=True
        for i,n in enumerate(a['refs']+([139] if key=='pope' else [])):
            if i: q.add_run(' · ')
            label,url=refs(n,lang); hyperlink(q,label,url)
    p=anchor(d['bio'])
    for n in range(132,149):
        q=p.insert_paragraph_before(style='Reference'); label,url=refs(n,lang)
        q.add_run(f'[{n}] {label} — '); hyperlink(q,url,url)
    # Check placement and uniqueness in the final paragraph sequence before publication.
    paragraphs=doc.paragraphs
    def pos(el):
        return next(i for i,p in enumerate(paragraphs) if p._p is el)
    pa,pb=pos(aa._p),pos(ab._p)
    for key in ('cabibbo','parisi'):
        matches=[i for i,p in enumerate(paragraphs) if p.text==d[key]['title'] and p.style.name.startswith('Heading')]
        if len(matches)!=1 or not pa<matches[0]<pb:
            raise ValueError('Biography not exclusively in Word Appendix A: '+key)
        for v in d[key]['paragraphs']:
            if any(p.text==v for p in paragraphs[:pa]):
                raise ValueError('Biography paragraph leaked into Word main body: '+key)
    for key in ('ape','manifesto'):
        if not pos(anchor(d[key]['title'])._p)<pa:
            raise ValueError('Main article section misplaced: '+key)
    doc.save(path)

def html(path,lang,b):
    d=J[lang]; s=path.read_text(encoding='utf-8')
    def appendix_match(letter):
        matches=[]
        for m in re.finditer(r'<h([1-6])\b[^>]*>(.*?)</h\1\s*>',s,re.I|re.S):
            label=unescape(re.sub(r'<[^>]+>','',m.group(2))).strip()
            if appendix_heading(label,lang,letter):
                matches.append(m)
        if len(matches)!=1: raise ValueError(f'HTML Appendix {letter}: {len(matches)}')
        return matches[0]
    for key,title in article_plan(d):
        a=d[key]; block=f'<h3 id="new-{key}">{escape(a["title"])}</h3><p class="subtitle">{escape(a["sub"])}</p>'
        for i,v in enumerate(article_paragraphs(d,key,lang)):
            block+='<p>'+escape(v)+'</p>'
            if i==0 and key in ('pope','cabibbo','parisi','ape'):
                credit=d['photoCredit'] if key=='pope' else a['photo']
                license_url={'pope':'https://creativecommons.org/publicdomain/zero/1.0/','cabibbo':'https://creativecommons.org/licenses/by-sa/2.0/','parisi':'https://creativecommons.org/licenses/by-sa/4.0/','ape':'https://creativecommons.org/licenses/by/4.0/'}[key]
                height=112 if key in ('cabibbo','parisi') else 300
                block+='<figure><img alt="'+escape(a['title'],quote=True)+'" style="max-height:'+str(height)+'px;width:auto" src="data:image/jpeg;base64,'+base64.b64encode(b[key]).decode()+'"><figcaption>'+escape(credit)+' · <a href="'+license_url+'">CC</a></figcaption></figure>'
        if 'flow' in a:
            block+='<table><tbody>'+''.join('<tr><th scope="row">'+escape(x)+'</th><td>'+escape(y)+'</td></tr>' for x,y in a['flow'])+'</tbody></table>'
        nav=article_nav(key,lang)
        if nav:
            block+='<p class="reference">'+ ' · '.join('<a href="#new-'+target+'">'+escape(label)+'</a>' for target,label in nav)+'</p>'
        block+='<p class="reference">'+escape(d['sourceLabel'])+': '+ ' · '.join('<a href="'+escape(refs(n,lang)[1],quote=True)+'">'+escape(refs(n,lang)[0])+'</a>' for n in a['refs']+([139] if key=='pope' else []))+'</p>'
        if title is None:
            m=appendix_match('B'); s=s[:m.start()]+block+s[m.start():]
        else:
            pattern=r'<h[23]\b[^>]*>'+re.escape(escape(title)) +r'</h[23]>'
            s,count=re.subn(pattern,lambda m:block+m[0],s)
            if count!=1: raise ValueError('HTML anchor: '+title)
    block=''.join(f'<p class="reference">[{n}] {escape(refs(n,lang)[0])} — <a href="{escape(refs(n,lang)[1],quote=True)}">{escape(refs(n,lang)[1])}</a></p>' for n in range(132,149))
    s,count=re.subn(r'<h2\b[^>]*>'+re.escape(escape(d['bio']))+r'</h2>',lambda m:block+m[0],s)
    if count!=1: raise ValueError('HTML biography anchor')
    pa,pb=appendix_match('A').start(),appendix_match('B').start()
    for key in ('cabibbo','parisi'):
        marker='id="new-'+key+'"'
        if s.count(marker)!=1 or not pa<s.index(marker)<pb:
            raise ValueError('Biography not exclusively in HTML Appendix A: '+key)
        if any(escape(v) in s[:pa] for v in d[key]['paragraphs']):
            raise ValueError('Biography paragraph leaked into HTML main body: '+key)
    for key in ('ape','manifesto'):
        if not s.index('id="new-'+key+'"')<pa:
            raise ValueError('Main HTML section misplaced: '+key)
    path.write_text(s,encoding='utf-8')
def apply(out):
    b={'pope':photo()}
    b.update({key:history_photo(key) for key in ('cabibbo','parisi','ape')})
    for lang in ('IT','EN'):
        slides(out/f'San_Remigio_AI_{lang}.pptx',lang,b)
        word(out/f'San_Remigio_AI_Articolo_{lang}.docx',lang,b)
        html(out/f'San_Remigio_AI_Articolo_{lang}.html',lang,b)
    handoff=out/'HANDOFF.md'
    if handoff.exists():
        t=handoff.read_text(encoding='utf-8')
        marker='## APE historical portraits and documentary photograph'
        section=marker+'\n\nFive new slides relative to the 136-slide base (141 total; 63 main, 78 appendix/end matter). The APE history slide contains a brief introduction to Cabibbo and Parisi plus a documentary hardware photograph. The manifesto slide briefly identifies Parisi as a Nobel laureate. Two illustrated biographies immediately follow the Appendix A divider; native internal links connect APE and the manifesto to the biographies and back. The illustrated biographies are in Appendix A of both manuscripts as well (DOCX, PDF and HTML), with internal cross-references in APE and the manifesto; structural validation prevents their reappearance in the main article. References 140–148; individual image licences and credits remain. Nobel 2008 omission is distinguished from confidential official nominations. The 50-minute target is retained.\n'
        if marker in t:
            t=re.sub(re.escape(marker)+r'\n.*?(?=\n## |\Z)',lambda _:section.rstrip(),t,flags=re.S)+'\n'
        else:
            t=t.rstrip()+'\n\n'+section
        handoff.write_text(t,encoding='utf-8')
    print('History and ethics: three main and two appendix slides per language; internal biography navigation; biographies moved to article Appendix A and validated; references updated.')
