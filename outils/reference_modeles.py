#!/usr/bin/env python3
"""Change le complément auquel les modèles (modeles/*.pptx) attachent leur panneau, pour qu'il s'ouvre tout seul :
   - « admin »    : complément déployé par l'administrateur Microsoft 365 (postes de l'agence) ;
   - « manuel »   : complément installé à la main dans PowerPoint (manifeste posé dans le dossier wef).
PowerPoint Mac n'essaie pas de référence de secours : un modèle ne vise qu'une seule installation.
Usage : reference_modeles.py admin|manuel [version, défaut 1.0.0.0 pour admin, 0.3.0.0 pour manuel]"""
import os, re, sys, zipfile

ID = '6f4b2c1e-8a3d-4e7b-9c51-2d0a7e3f5b18'
ICI = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'modeles')

def changer(chemin, store, type_, version):
    with zipfile.ZipFile(chemin) as z:
        noms = z.namelist()
        f = {n: z.read(n) for n in noms}
    p = 'ppt/webextensions/webextension1.xml'
    x = f[p].decode('utf8')
    ref = f'<we:reference id="{ID}" version="{version}" store="{store}" storeType="{type_}"/>'
    x, n = re.subn(r'<we:reference [^>]*/>', ref, x, count=1)
    if n != 1: raise SystemExit(f'{chemin} : référence du complément introuvable')
    f[p] = x.encode()
    tmp = chemin + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
        for nom in noms: z.writestr(nom, f[nom])
    os.replace(tmp, chemin)
    print(f'{os.path.basename(chemin)} : {ref}')

if __name__ == '__main__':
    mode = sys.argv[1] if len(sys.argv) > 1 else ''
    if mode not in ('admin', 'manuel'): raise SystemExit(__doc__)
    store, type_, v = ('EXCatalog', 'EXCatalog', '1.0.0.0') if mode == 'admin' else ('developer', 'Registry', '0.3.0.0')
    v = sys.argv[2] if len(sys.argv) > 2 else v
    for m in ('maison.pptx', 'appartement.pptx'): changer(os.path.join(ICI, m), store, type_, v)
