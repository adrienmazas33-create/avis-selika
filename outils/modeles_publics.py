#!/usr/bin/env python3
"""Copies publiques des modèles d'avis pour le dépôt (public) :
   - photo du conseiller et signature remplacées par des images neutres,
   - repère CONSEILLER retiré,
   - panneau web attaché au document (il s'ouvre tout seul dans un nouvel avis).
Usage : modeles_publics.py <dossier des modèles> <dossier de sortie> [version du complément]"""
import io, re, struct, sys, zipfile, zlib, os

NOMS_REELS = set()
ID_COMPLEMENT = '6f4b2c1e-8a3d-4e7b-9c51-2d0a7e3f5b18'

def png(w, h, pixel):
    lignes = b''.join(b'\x00' + b''.join(bytes(pixel(x, y)) for x in range(w)) for y in range(h))
    def bloc(t, d): return struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    return (b'\x89PNG\r\n\x1a\n' + bloc(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 6, 0, 0, 0))
            + bloc(b'IDAT', zlib.compress(lignes, 9)) + bloc(b'IEND', b''))

def photo_neutre(n=240):
    r = n / 2
    def px(x, y):
        dx, dy = x - r + .5, y - r + .5
        if dx * dx + dy * dy > r * r: return (0, 0, 0, 0)
        # silhouette simple : tête et épaules, gris clair sur gris
        if dx * dx + (dy + n * .12) ** 2 < (n * .17) ** 2 or (dy > n * .15 and dx * dx + (dy - n * .45) ** 2 < (n * .33) ** 2):
            return (215, 222, 219, 255)
        return (178, 190, 185, 255)
    return png(n, n, px)

def signature_vide(): return png(8, 4, lambda x, y: (0, 0, 0, 0))

def image_de(fichiers, slide, nom):
    xml = fichiers.get(f'ppt/slides/{slide}', b'').decode('utf8')
    for pic in re.findall(r'<p:pic>.*?</p:pic>', xml, re.S):
        if f'name="{nom}"' in pic:
            rid = re.search(r'r:embed="([^"]+)"', pic).group(1)
            rels = fichiers[f'ppt/slides/_rels/{slide}.rels'].decode('utf8')
            cible = re.search(rf'Id="{rid}"[^>]*Target="\.\./media/([^"]+)"', rels) or \
                    re.search(rf'Target="\.\./media/([^"]+)"[^>]*Id="{rid}"', rels)
            return 'ppt/media/' + cible.group(1)
    return None

WEBEXT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" '
          'id="{8A1D3C52-6B0E-4F27-9D41-3E5B7C2A9F10}"><we:reference id="' + ID_COMPLEMENT + '" version="{v}" store="developer" storeType="Registry"/>'
          '<we:alternateReferences/><we:properties><we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/></we:properties>'
          '<we:bindings/><we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></we:webextension>')
TASKPANES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">'
             '<wetp:taskpane dockstate="right" visibility="1" width="350" row="0"><wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>')
TP_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
           '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"/></Relationships>')

def publier(src, dst, version):
    with zipfile.ZipFile(src) as z:
        noms = z.namelist()
        f = {n: z.read(n) for n in noms}
    remplace = {}
    for slide in [n.split('/')[-1] for n in noms if re.match(r'ppt/slides/slide\d+\.xml$', n)]:
        p = image_de(f, slide, 'Photo conseiller')
        if p: remplace[p] = photo_neutre()
        s = image_de(f, slide, 'Signature')
        if s: remplace[s] = signature_vide()
    for p in remplace:
        if not p.endswith('.png'): raise SystemExit(f'image inattendue (pas en PNG) : {p}')
        f[p] = remplace[p]
    for n in list(f):
        if n.startswith('ppt/tags/'):
            f[n] = re.sub(rb'<p:tag name="CONSEILLER" val="[^"]*"/>', b'', f[n])
    f['ppt/webextensions/webextension1.xml'] = WEBEXT.replace('{v}', version).encode()
    f['ppt/webextensions/taskpanes.xml'] = TASKPANES.encode()
    f['ppt/webextensions/_rels/taskpanes.xml.rels'] = TP_RELS.encode()
    ct = f['[Content_Types].xml'].decode('utf8')
    if 'webextensiontaskpanes' not in ct:
        ct = ct.replace('</Types>', '<Override PartName="/ppt/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>'
                        '<Override PartName="/ppt/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/></Types>')
    f['[Content_Types].xml'] = ct.encode()
    rels = f['_rels/.rels'].decode('utf8')
    if 'webextensiontaskpanes' not in rels:
        rels = rels.replace('</Relationships>', '<Relationship Id="rIdWetp" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="ppt/webextensions/taskpanes.xml"/></Relationships>')
    f['_rels/.rels'] = rels.encode()
    ordre = ['[Content_Types].xml'] + [n for n in f if n != '[Content_Types].xml']
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in ordre: z.writestr(n, f[n])
    # contrôle : plus de nom de conseiller réel ni d'image d'origine
    tout = b''.join(v for n, v in f.items() if n.endswith('.xml'))
    for nom in NOMS_REELS:
        if nom in tout: raise SystemExit(f'{dst} : nom réel restant {nom!r}')
    print(f'{dst} : {len(remplace)} image(s) neutralisée(s) : {", ".join(sorted(remplace))}')

if __name__ == '__main__':
    src, out = sys.argv[1], sys.argv[2]
    version = sys.argv[3] if len(sys.argv) > 3 else '0.3.0.0'
    os.makedirs(out, exist_ok=True)
    # noms des conseillers (lus dans le dossier Conseillers de l'outil, jamais écrits dans le dépôt) : aucun ne doit rester
    dc = os.path.join(src, 'Conseillers')
    NOMS_REELS.update({f.rsplit('.', 1)[0].replace(' signature', '').split(' ')[-1].encode()
                  for f in (os.listdir(dc) if os.path.isdir(dc) else []) if f.lower().endswith(('.png', '.jpg', '.jpeg'))})
    NOMS_REELS.discard(b'fenetre')
    publier(os.path.join(src, 'Modele avis maison villa.pptx'), os.path.join(out, 'maison.pptx'), version)
    publier(os.path.join(src, 'Modele avis appartement.pptx'), os.path.join(out, 'appartement.pptx'), version)
