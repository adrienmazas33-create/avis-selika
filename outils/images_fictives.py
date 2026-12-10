"""Images fictives des conseillers d'essai (dépôt public) : silhouette et signature griffonnée.
Les vraies photos et signatures restent sur le SharePoint de l'agence.
Usage : python3 outils/images_fictives.py   (écrit dans conseillers/)"""
import math, os, struct, zlib

def png(chemin, w, h, px):
    brut = b''.join(b'\x00' + bytes(v for x in range(w) for v in px(x, y)) for y in range(h))
    def bloc(t, d): return struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    with open(chemin, 'wb') as f:
        f.write(b'\x89PNG\r\n\x1a\n' + bloc(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 6, 0, 0, 0))
                + bloc(b'IDAT', zlib.compress(brut, 9)) + bloc(b'IEND', b''))

def silhouette(chemin, teinte):
    w, h = 400, 500
    def px(x, y):
        tete = (x - 200) ** 2 + (y - 190) ** 2 < 85 ** 2
        buste = ((x - 200) / 170) ** 2 + ((y - 520) / 210) ** 2 < 1
        return (*teinte, 255) if tete or buste else (227, 232, 229, 255)
    png(chemin, w, h, px)

def signature(chemin, graine):
    w, h = 600, 200
    pts = []
    for i in range(1200):
        t = i / 1199
        x = 40 + 520 * t
        y = 100 + 45 * math.sin(t * math.pi * (5 + graine)) * math.cos(t * math.pi * 1.5) + 20 * math.sin(t * 40)
        pts.append((x, y))
    grille = {}
    for x, y in pts:
        for dx in range(-2, 3):
            for dy in range(-2, 3):
                if dx * dx + dy * dy <= 5: grille[(int(x) + dx, int(y) + dy)] = 1
    png(chemin, w, h, lambda x, y: (30, 50, 110, 255) if (x, y) in grille else (0, 0, 0, 0))

ici = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'conseillers')
os.makedirs(ici, exist_ok=True)
for nom, teinte, g in [('Conseiller ESSAI', (46, 125, 87), 0), ('Conseillère TEST', (120, 90, 140), 2)]:
    silhouette(os.path.join(ici, nom + '.png'), teinte)
    signature(os.path.join(ici, nom + ' signature.png'), g)
print('ok')
