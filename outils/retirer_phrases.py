#!/usr/bin/env python3
"""Retire des modèles publics (modeles/*.pptx) des morceaux de phrase formés de runs entiers et consécutifs.
Usage : retirer_phrases.py   (les suites à retirer sont dans SUITES)"""
import html, os, re, shutil, sys, tempfile, zipfile
ICI = os.path.dirname(os.path.abspath(__file__))
SUITES = [
    ['. ', '[Eau chaude]'],
    ['. Climatisation ', '[climatisation]'],
    ['. Points d’attention : ', '[points d’attention]'],
    ['. ', '[Autres précisions sur la copropriété]'],
]
RUN = re.compile(r'<a:r>.*?</a:r>', re.S)
def texte(r): return html.unescape(''.join(re.findall(r'<a:t>([^<]*)</a:t>', r)))
def traiter(xml):
    n = 0
    def para(m):
        nonlocal n
        p = m.group(0)
        for suite in SUITES:
            runs = list(RUN.finditer(p))
            ts = [texte(r.group(0)) for r in runs]
            for i in range(len(runs) - len(suite) + 1):
                if ts[i:i + len(suite)] == suite:
                    a, b = runs[i].start(), runs[i + len(suite) - 1].end()
                    p = p[:a] + p[b:]; n += 1
                    break
        return p
    return re.sub(r'<a:p>.*?</a:p>', para, xml, flags=re.S), n
for nom in ('maison.pptx', 'appartement.pptx'):
    src = os.path.join(ICI, '..', 'modeles', nom)
    tmp = tempfile.mktemp(suffix='.pptx')
    total = 0
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            d = zi.read(it.filename)
            if re.match(r'ppt/slides/slide\d+\.xml$', it.filename):
                x, n = traiter(d.decode('utf-8')); total += n; d = x.encode('utf-8')
            zo.writestr(it, d)
    shutil.move(tmp, src)
    print(nom, ':', total, 'morceau(x) retiré(s)')
