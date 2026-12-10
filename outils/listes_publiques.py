"""Copie publique des listes de choix (Listes.txt de l'outil) pour le dépôt GitHub.

Le dépôt est public : la liste des conseillers est remplacée par des conseillers fictifs,
et les résidences connues (adresses) sont retirées. Les vraies listes viendront du SharePoint de l'agence.
Usage : python3 outils/listes_publiques.py "../OUTIL AVIS DE VALEUR/Listes.txt" listes.txt
"""
import re, sys

FICTIFS = ['Conseiller ESSAI | 06.00.00.00.01 | essai@exemple.fr | H',
           'Conseillère TEST | 06.00.00.00.02 | test@exemple.fr | F']
RETIRES = {'résidences connues'}

src, dst = sys.argv[1], sys.argv[2]
out, sec = [], None
for l in open(src, encoding='utf-8-sig').read().splitlines():
    m = re.match(r'\s*\[([^\]]+)\]', l)
    if m:
        sec = m.group(1).strip().lower().replace("'", '’')
        if sec in RETIRES:
            continue
        out.append(l)
        if sec == 'conseiller':
            out.append('; (conseillers fictifs : les vrais viennent des données de l’agence)')
            out.extend(FICTIFS)
        continue
    if sec in RETIRES:
        continue
    if sec == 'conseiller' and l.strip() and not l.strip().startswith(';'):
        continue
    if sec == 'conseiller' and 'Photo et signature' in l:
        continue
    out.append(l)
txt = '\n'.join(out).rstrip() + '\n'
if re.search(r'@(?!exemple\.fr)|0[67]\.(?!00\.00\.00)', txt):
    raise SystemExit('coordonnée réelle restante')
open(dst, 'w', encoding='utf-8').write(txt)
print(dst, ':', sum(1 for l in out if l.startswith('[')), 'listes')
