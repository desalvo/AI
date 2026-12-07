#!/usr/bin/env python3
"""Stage the public, bilingual GitHub Pages site from the checked publications."""
from pathlib import Path
import shutil
import hashlib
from html import escape
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'_site'
DOC=OUT/'San_Remigio'
SRC=ROOT/'San_Remigio'
PORTRAIT='7484edd6382d4ad6dbd4c523c63fada034620952ac86a2811bc4388ef14ad0fe'
STYLE="""*{box-sizing:border-box}body{margin:0;background:#f4f7f8;color:#233b49;font:16px/1.65 system-ui,-apple-system,Arial,sans-serif}main{max-width:980px;margin:auto;padding:28px 22px 64px}nav{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}a{color:#086d76;text-underline-offset:.2em}h1{font-size:clamp(2rem,5vw,3.8rem);line-height:1.13;color:#123d53;margin:16px 0}h2{font-size:1.45rem;color:#123d53;margin-top:30px}h3{margin:0 0 6px;color:#123d53}p{margin:0 0 12px}.eyebrow{font-weight:650;letter-spacing:.07em;color:#146e74;text-transform:uppercase;font-size:.82rem}.hero{padding:42px 0 28px;border-bottom:1px solid #ccdadd}.muted{color:#526b77}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:16px}.card{background:white;border:1px solid #d5e0e4;border-radius:12px;padding:20px}.actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}.actions a{border:1px solid #126f76;border-radius:6px;padding:7px 12px;text-decoration:none;font-weight:600}.actions a.primary{background:#126f76;color:white}.author{display:flex;gap:20px;align-items:flex-start;flex-wrap:wrap}.author img{width:64px;height:auto;border-radius:6px;flex:none}.bio{flex:1;min-width:210px}footer{border-top:1px solid #ccdadd;margin-top:32px;padding-top:16px;font-size:.9rem}a:focus-visible{outline:3px solid #c37b23;outline-offset:3px}"""
def page(lang):
    it=lang=='IT'
    title='Intelligenza artificiale — Persona, comunità e creato' if it else 'Artificial intelligence — Person, community and creation'
    sub='Incontro di San Remigio · 10 dicembre 2026' if it else 'San Remigio meeting · 10 December 2026'
    abstract=('Una riflessione sui fondamenti, le applicazioni e i limiti dell’intelligenza artificiale, con particolare attenzione alla responsabilità umana, alla vita delle comunità e alla sostenibilità. Gli approfondimenti distinguono il livello divulgativo da quello tecnico-scientifico avanzato.' if it else 'An exploration of the foundations, applications and limits of artificial intelligence, with particular attention to human responsibility, community life and sustainability. The appendices distinguish accessible explanations from advanced scientific and technical material.')
    role=('Dirigente Tecnologo, INFN Sezione di Roma1 (Italia); ricercatore al CERN (Svizzera/Francia).' if it else 'Senior Technologist (Dirigente Tecnologo), INFN Roma1 (Italy); researcher at CERN (Switzerland/France).')
    def link(name,label,primary=False,download=False):
        return f'<a class="{"primary" if primary else ""}" href="San_Remigio/{name}"{" download" if download else ""}>{escape(label)}</a>'
    def card(code):
        language='Italiano' if code=='IT' else 'English'
        pres=f'San_Remigio_AI_{code}'
        article=f'San_Remigio_AI_Articolo_{code}'
        read='Leggi HTML' if it else 'Read HTML'
        view='Apri PDF' if it else 'View PDF'
        return f'''<section class="card"><h3>{language}</h3><p class="muted">{'Presentazione' if it else 'Presentation'}</p><div class="actions">{link(pres+'.pdf',view,True)}{link(pres+'.pptx','PowerPoint',download=True)}</div><p style="margin-top:18px" class="muted">{'Articolo illustrato' if it else 'Illustrated article'}</p><div class="actions">{link(article+'.html',read,True)}{link(article+'.pdf','PDF')}{link(article+'.docx','Word',download=True)}</div></section>'''
    duties = ["Coordinatore del Servizio Impianti Calcolo e Reti del Dipartimento di Fisica (INFN e Università di Roma Sapienza).","Direttore del Centro di Calcolo internazionale «Tier2» (WLCG), affiliato al Centro Nazionale di Ricerca in High Performance Computing, Big Data e Quantum Computing (ICSC).","Membro della Commissione nazionale Calcolo e Reti dell’INFN."] if it else ["Coordinator of the Computing and Networking Facilities Service of the Department of Physics (INFN and Sapienza University of Rome).","Director of the international Tier-2 Computing Centre (WLCG), affiliated with the National Research Centre for High Performance Computing, Big Data and Quantum Computing (ICSC).","Member of the INFN National Computing and Networking Commission."]
    responsibilities = '<ul>' + ''.join('<li>'+escape(d)+'</li>' for d in duties) + '</ul>'
    bio=('Si occupa di calcolo scientifico, infrastrutture distribuite e applicazioni informatiche alla ricerca; partecipa alla collaborazione ATLAS e alle attività ML_INFN.' if it else 'His work focuses on scientific computing, distributed infrastructure and applications of computing to research, including the ATLAS collaboration and ML_INFN activities.')
    return f'''<!doctype html><html lang="{lang.lower()}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><meta name="description" content="{escape(abstract,quote=True)}"><title>{title}</title><style>{STYLE}</style></head><body><main><nav><span class="eyebrow">AI · San Remigio</span><span><a href="index.html" lang="en">English</a> · <a href="it.html" lang="it">Italiano</a></span></nav><header class="hero"><p class="eyebrow">{sub}</p><h1>{title}</h1><p>Alessandro De Salvo · INFN / CERN</p><p>{abstract}</p></header><h2>{'Consulta e scarica i materiali' if it else 'Read and download the materials'}</h2><p class="muted">{'L’edizione italiana è il testo di riferimento. Le versioni PDF e HTML sono consultabili nel browser; PowerPoint e Word sono scaricabili.' if it else 'The Italian edition is the master. Read PDF and HTML in the browser or download the editable PowerPoint and Word files.'}</p><div class="grid">{card(lang)}{card('EN' if it else 'IT')}</div><h2>{'L’autore' if it else 'About the author'}</h2><section class="author"><img src="author.png" alt="Alessandro De Salvo" width="64"><div class="bio"><h3>Alessandro De Salvo</h3><p>{role}</p><p><strong>{'Incarichi attuali' if it else 'Current responsibilities'}</strong></p>{responsibilities}<p>{bio}</p><p><a href="mailto:alessandro.desalvo@roma1.infn.it">alessandro.desalvo@roma1.infn.it</a></p></div></section><footer><a href="https://github.com/desalvo/AI">{'Repository e sorgenti' if it else 'Repository and sources'}</a> · <span>{'Le immagini di repertorio conservano i rispettivi crediti e diritti.' if it else 'Documentary images retain their individual credits and rights.'}</span></footer></main></body></html>'''
def main():
    if OUT.exists(): shutil.rmtree(OUT)
    DOC.mkdir(parents=True)
    for lang in ('IT','EN'):
        for name in [f'San_Remigio_AI_{lang}.pptx', f'San_Remigio_AI_{lang}.pdf', *[f'San_Remigio_AI_Articolo_{lang}.{ext}' for ext in ('docx','pdf','html')]]:
            shutil.copy2(SRC/name,DOC/name)
    portrait=(ROOT/'sources'/'assets'/PORTRAIT).read_bytes()
    if hashlib.sha256(portrait).hexdigest()!=PORTRAIT: raise ValueError('Author image hash mismatch')
    (OUT/'author.png').write_bytes(portrait)
    (OUT/'index.html').write_text(page('EN'),encoding='utf-8')
    (OUT/'it.html').write_text(page('IT'),encoding='utf-8')
    (OUT/'.nojekyll').touch()
    print('Pages site staged with all ten public documents.')
if __name__=='__main__': main()
