"""Editorial normalization for the articles, not the slides."""
import re

REMOVE = {
    28: ('Vignetta originale: Etica e diritto.', 'Original cartoon: Ethics and law.'),
    68: ('Permeazione del tessuto sociale e morale', 'AI and the social and moral fabric'),
    107: ('Ricerca e infrastrutture', 'Research and infrastructure'),
    159: ('Fondamenti, storia e rischi', 'Foundations, history and risks'),
    160: ('Legislazione e comunità ecclesiastiche', 'Legislation and church communities'),
    161: ('Mercato e programmi di agevolazione', 'Market and discount programmes'),
    162: ('Ricerca, sostenibilità e costi', 'Research, sustainability and costs'),
}
PAIR = ('Confronto fra i modelli generativi', 'Comparing generative model families')
CAP = re.compile(r'(?:Figura|Figure) (\d+) — ')
PAR = re.compile(r'<w:p(?:\s[^>]*)?>.*?</w:p>', re.S)
FIG = re.compile(r'(<figure\b[^>]*>.*?</figure>)(\s*<figcaption\b[^>]*>.*?</figcaption>)', re.S)

def selected(s):
    m = CAP.search(s)
    if m and int(m[1]) in REMOVE and any(s[m.end():].startswith(t) for t in REMOVE[int(m[1])]):
        return int(m[1])
    return None

# Remove production/layout commentary from reader-facing prose, preserving credits.
READER_META = (
    "Le fotografie scientifiche, gli schemi, i grafici, le tabelle e le vignette sono integrati nei paragrafi pertinenti.",
    "Scientific photographs, diagrams, charts, tables and cartoons are integrated into the relevant sections.",
    "Le figure sono collocate nei paragrafi pertinenti.",
    "Figures appear within the relevant sections.",
    "Grafici e schemi provengono dagli elementi grafici della presentazione; le tabelle sono modificabili.",
    "Charts and diagrams come from the original graphical elements of the presentation; tables are editable.",
)

def caption_spacing(s):
    """Preserve word boundaries when a slide title becomes a running caption."""
    def word_caption(m):
        p=m[0]
        if '<w:pStyle w:val="Caption"' not in p:
            return p
        # A manual line break within a text run is a word separator, not deletion.
        return re.sub(r'</w:t>\s*<w:br\s*/>\s*<w:t(?:\s[^>]*)?>', ' ', p)
    def html_caption(m):
        p=m[0]
        p=re.sub(r'<br\s*/?>\s*', ' ', p, flags=re.I)
        return p.replace('Intelligenzaartificiale','Intelligenza artificiale').replace('ArtificialIntelligence','Artificial intelligence')
    s=PAR.sub(word_caption,s)
    s=re.sub(r'<figcaption\b[^>]*>.*?</figcaption>',html_caption,s,flags=re.S|re.I)
    # Match the English caption's ordinary sentence case in both formats.
    s=s.replace('Figure 1 — Artificial Intelligence','Figure 1 — Artificial intelligence')
    return s

def clean_text(s):
    s=caption_spacing(s)
    for sentence in READER_META:
        s=s.replace(sentence+' ', '').replace(sentence, '')
    replacements = {
        'Vignetta originale: ': '', 'Original cartoon: ': '',
        ' — illustrazione concettuale originale': '', ' — original conceptual illustration': '',
        ' — grafico/schema originale': '', ' — original chart/diagram': '',
        ' — schema didattico originale e illustrazione concettuale generata con AI, non fotografia documentaria.': '',
        ' — original teaching diagram and AI-generated conceptual illustration, not a documentary photograph.': '',
        'illustrazione originale generata con AI': 'raffigurazione generata con AI',
        'original AI-generated illustration': 'AI-generated depiction',
        'Le illustrazioni e vignette sono originali generate con AI;': 'Le immagini concettuali e le vignette sono generate con AI e non costituiscono fotografie documentarie;',
        'Illustrations and cartoons are original AI-generated material;': 'Conceptual illustrations and cartoons are AI-generated and are not documentary photographs;',
    }
    for a,b in replacements.items(): s=s.replace(a,b)
    return s

def renumber(s, removed):
    return re.sub(r'\b(Figura|Figure) (\d+)\b', lambda m: f'{m[1]} {int(m[2])-sum(x<int(m[2]) for x in removed)}', s)

def word(s):
    matches=list(PAR.finditer(s)); edits=[]; removed=set()
    for i,m in enumerate(matches):
        v=m[0]; n=selected(v)
        if n is not None and '<w:pStyle w:val="Caption"' in v:
            prev=matches[i-1]
            if prev[0].count('<w:drawing>')!=1 or s[prev.end():m.start()].strip(): raise ValueError(f'Unexpected image paragraph for figure {n}')
            edits.append((prev.start(),m.end(),'')); removed.add(n)
        elif CAP.search(v) and any(t in v for t in PAIR) and '<w:pStyle w:val="Caption"' in v:
            prev=matches[i-1]
            if prev[0].count('<w:drawing>')==2:
                runs=list(re.finditer(r'<w:r(?:\s[^>]*)?>.*?</w:r>',prev[0],re.S)); last=runs[-1]; start=runs[-2].start() if '<w:drawing>' not in runs[-2][0] else last.start()
                if '<w:drawing>' not in last[0]: raise ValueError('Unexpected figure layout')
                edits.append((prev.start()+start,prev.start()+last.end(),''))
    breaks=[m for m in matches if m[0]=='<w:p><w:r><w:br w:type="page"/></w:r></w:p>']
    if len(breaks)==6:
        for m in breaks[1:]: edits.append((m.start(),m.end(),''))
    for a,b,v in sorted(edits,reverse=True): s=s[:a]+v+s[b:]
    return renumber(clean_text(s),removed)

def html(s):
    removed=set()
    def replace(m):
        image,caption=m[1],m[2]; n=selected(caption)
        if n is not None:
            if len(re.findall(r'<img\b',image))!=1: raise ValueError(f'Unexpected image count for figure {n}')
            removed.add(n); return ''
        if CAP.search(caption) and any(t in caption for t in PAIR):
            images=list(re.finditer(r'<img\b[^>]*>',image))
            if len(images)==2:
                last=images[-1]; image=image[:last.start()]+image[last.end():]
                image=image.replace('width:min(63%,550px)','width:min(100%,700px)')
        return image+caption
    s=FIG.sub(replace,s)
    s=s.replace('figure{text-align:center;margin:20px 0 4px}', 'figure{text-align:center;margin:12px 0 4px}').replace('margin:4px 0 24px','margin:4px 0 14px').replace('margin-top:55px','margin-top:36px').replace('margin-top:34px','margin-top:24px')
    return renumber(clean_text(s),removed)
