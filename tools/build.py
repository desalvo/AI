#!/usr/bin/env python3
"""Rebuild all bilingual deliverables from versioned OOXML and HTML sources."""
import argparse, base64, hashlib, json, pathlib, re, shutil, subprocess, tempfile, zipfile
import editorial, publication, history_ethics
ROOT=pathlib.Path(__file__).resolve().parents[1]
SRC=ROOT/'sources'; OUT=ROOT/'San_Remigio'
def asset(key):
    if not re.fullmatch(r'[0-9a-f]{64}',key): raise ValueError(key)
    data=(SRC/'assets'/key).read_bytes()
    if hashlib.sha256(data).hexdigest()!=key: raise ValueError('Asset hash mismatch: '+key)
    return data
def main():
    p=argparse.ArgumentParser(); p.add_argument('--no-pdf',action='store_true'); a=p.parse_args(); OUT.mkdir(exist_ok=True)
    for mf in sorted(SRC.glob('*/manifest.json')):
        m=json.loads(mf.read_text()); dest=OUT/m['output']; folder=mf.parent
        if m['kind']=='html':
            html=publication.links((folder/'document.html').read_text()); html=editorial.html(html) if 'Articolo' in m['output'] else html; html=re.sub(r'@@ASSET:([0-9a-f]{64})@@',lambda x:base64.b64encode(asset(x[1])).decode(),html)
            dest.write_text(html,encoding='utf-8')
        elif m['kind']=='ooxml':
            with zipfile.ZipFile(dest,'w',zipfile.ZIP_DEFLATED,compresslevel=6) as z:
                for e in m['entries']:
                    data=(folder/'parts'/e['path']).read_bytes() if e.get('text') else asset(e['asset'])
                    if e.get('text'):
                        value=publication.links(data.decode('utf-8'))
                        if 'Articolo' in m['output'] and e['path']=='word/document.xml': value=editorial.word(value)
                        data=value.encode('utf-8')
                    info=zipfile.ZipInfo(e['path'],(2026,1,1,0,0,0)); info.compress_type=zipfile.ZIP_DEFLATED; z.writestr(info,data)
            with zipfile.ZipFile(dest) as z:
                assert z.testzip() is None
        else: raise ValueError(m['kind'])
        print(dest.relative_to(ROOT),flush=True)
    history_ethics.apply(OUT)
    if not a.no_pdf:
        for f in sorted([*OUT.glob('*.pptx'),*OUT.glob('*.docx')]):
            dest=f.with_suffix('.pdf')
            with tempfile.TemporaryDirectory() as tmp:
                work=pathlib.Path(tmp); profile=work/'profile'; render=work/'pdf'; render.mkdir()
                subprocess.run(['libreoffice','-env:UserInstallation='+profile.as_uri(),'--headless','--convert-to','pdf','--outdir',str(render),str(f)],check=True,timeout=600)
                result=render/dest.name
                if not result.exists() or result.stat().st_size<1000: raise RuntimeError('PDF generation failed: '+str(f))
                subprocess.run(['pdfinfo',str(result)],check=True,stdout=subprocess.DEVNULL)
                shutil.move(str(result),str(dest))
    names=[f'San_Remigio_AI_{lang}.{ext}' for lang in ('IT','EN') for ext in (('pptx',) if a.no_pdf else ('pptx','pdf'))]+[f'San_Remigio_AI_Articolo_{lang}.{ext}' for lang in ('IT','EN') for ext in (('docx','html') if a.no_pdf else ('docx','pdf','html'))]
    for name in names:
        if not (OUT/name).is_file(): raise RuntimeError('Missing '+name)
    print('All expected formats present.')
if __name__=='__main__': main()
