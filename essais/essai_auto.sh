#!/bin/zsh
# Essai automatique sur PowerPoint Mac : ouvre une copie neuve du modèle public nommée « Essai web - auto.pptx »
# (le panneau s'ouvre tout seul et joue son scénario), l'enregistre sous une autre copie, puis contrôle le résultat.
# Usage : essai_auto.sh [maison|appartement]   (sortie dans $TMPDIR/avis_essai)
set -u
setopt nullglob
ICI="${0:A:h}"
TYPE="${1:-maison}"
T="${TMPDIR:-/tmp}/avis_essai"
ESSAI="$T/Essai web - auto.pptx"
PPT='tell application "Microsoft PowerPoint" to'
mkdir -p "$T"

fermer() {
  timeout 20 osascript -e "$PPT if exists presentation \"Essai web - auto.pptx\" then close presentation \"Essai web - auto.pptx\" saving no" >/dev/null 2>&1
  timeout 20 osascript -e "$PPT if exists presentation \"r.pptx\" then close presentation \"r.pptx\" saving no" >/dev/null 2>&1
}

fermer
cp "$ICI/../modeles/$TYPE.pptx" "$ESSAI"
open -a "Microsoft PowerPoint" "$ESSAI"
ok=0
for i in {1..30}; do
  sleep 10
  rm -rf "$T/out" "$T/r" && mkdir -p "$T/out" "$T/r"
  timeout 30 osascript -e "$PPT save presentation \"Essai web - auto.pptx\" in (POSIX file \"$T/out/r.pptx\") as save as Open XML presentation" >/dev/null 2>&1 || continue
  (cd "$T/r" && unzip -q -o ../out/r.pptx)
  timeout 20 osascript -e "$PPT close presentation \"r.pptx\" saving no" >/dev/null 2>&1
  if grep -q "Essai automatique : fin" "$T"/r/ppt/tags/*.xml 2>/dev/null; then ok=1; break; fi
  open -a "Microsoft PowerPoint" "$ESSAI"
done
[[ $ok = 1 ]] || echo "!! le panneau n'a pas fini son scénario en 5 minutes"
echo "== journal"
python3 - "$T/r" <<'PY'
import glob, html, re, sys
for f in glob.glob(sys.argv[1] + '/ppt/tags/*.xml'):
    for m in re.finditer(r'<p:tag name="([^"]+)" val="([^"]*)"', open(f, encoding='utf8').read()):
        if m.group(1) == 'JOURNAL_ESSAI': print(html.unescape(m.group(2)).replace(' || ', '\n'))
        elif m.group(1) != 'AVIS_CHAMPS': print('repère', m.group(1), '=', html.unescape(m.group(2))[:80])
PY
echo "== texte des pages 1 à 5 et 12"
python3 - "$T/r" <<'PY'
import html, re, sys
for i in [1, 2, 3, 4, 5, 12]:
    x = open(f'{sys.argv[1]}/ppt/slides/slide{i}.xml', encoding='utf8').read()
    for p in re.findall(r'<a:p>(.*?)</a:p>', x, re.S):
        t = html.unescape(''.join(re.findall(r'<a:t>([^<]*)</a:t>', p))).strip()
        if t and len(t) < 400: print(f'p{i} | {t}')
    # texte posé encore surligné ou vert (doit être vide)
    for r in re.findall(r'<a:r>(.*?)</a:r>', x, re.S):
        t = html.unescape(''.join(re.findall(r'<a:t>([^<]*)</a:t>', r)))
        if ('E3F1E9' in r or '2E7D57' in r) and t.strip() and '[' not in t and ']' not in t:
            print(f'!! p{i} texte encore marqué comme un champ : {t!r}')
PY
