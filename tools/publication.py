"""Canonical public URLs for all generated document formats."""
PUBLIC = 'https://desalvo.github.io/AI/'
def links(text):
    for old in (
        'https://github.com/desalvo/AI/raw/refs/heads/main/San_Remigio/',
        'https://github.com/desalvo/AI/raw/main/San_Remigio/',
        'https://raw.githubusercontent.com/desalvo/AI/main/San_Remigio/',
        'https://github.com/desalvo/AI/blob/main/San_Remigio/',
    ):
        text = text.replace(old, PUBLIC+'San_Remigio/')
    text = text.replace('https://github.com/desalvo/AI/tree/main/San_Remigio', PUBLIC)
    text = text.replace('>github.com/desalvo/AI<', '>desalvo.github.io/AI/<')
    return text
