// Essais des pièces, annexes et niveaux (règles d'Avis.bas) : node essais/pieces.test.js
const P = require('../pieces.js');
let n = 0, ko = 0;
function egal(a, b, nom) { n++; if (a !== b) { ko++; console.log(`ÉCHEC ${nom}\n  obtenu : ${JSON.stringify(a)}\n  attendu: ${JSON.stringify(b)}`); } }
const N = ' ';
const champ = (t, k) => { const s = t.indexOf('[' + k + ']'); return { s, e: s + k.length + 1 }; };
const BASE = 'Une villa à étage comprenant :\r\r[niveau] : [+ pièce].\r\rAnnexes : [+ annexe].';

egal(P.TexteSurfaces('12,5', ''), `12,50${N}m²`, 'surface');
egal(P.TexteSurfaces('10,5', '4,2'), `10,50${N}m² + 4,20${N}m² annexes`, 'surface + annexe');
egal(P.TexteSurfaces('', '1,5'), `1,50${N}m² annexe`, 'annexe seule (singulier)');
egal(P.TexteSurfaces('4,2 x 3', ''), `12,60${N}m²`, 'surface calculée');
egal(JSON.stringify(P.CouperSurface('chambre 12,5')), JSON.stringify({ nom: 'chambre', surf: '12,5' }), 'couper « chambre 12,5 »');
egal(JSON.stringify(P.CouperSurface('séjour 32 m²')), JSON.stringify({ nom: 'séjour', surf: '32' }), 'couper « séjour 32 m² »');
egal(P.CouperSurface('chambre 3,2 x 4').surf, '12,80', 'couper un calcul');
egal(P.CouperSurface('chambre 2'), null, '« chambre 2 » : un numéro');
egal(P.CouperSurface('cave n° 12'), null, '« cave n° 12 » : un numéro de lot');
egal(P.CouperSurface('cave n° 12 8 m²').surf, '8', 'cave numérotée avec sa surface');
egal(P.CouperSurface('place de parking 2', ['place de parking 2']), null, 'choix de la liste tel quel');

// ajout, numérotation
let t = 'Une villa de plain-pied comprenant :\r\r[+ pièce].\r\rAnnexes : [+ annexe].';
let c = champ(t, '+ pièce');
let r = P.Ajouter(t, c.s, c.e, '+ pièce', 'séjour', '32', '');
egal(r.t.split('\r')[2], `Séjour (32${N}m²) ; [+ pièce].`, 'première pièce (majuscule)');
r = P.Ajouter(r.t, r.s, r.e, '+ pièce', 'Chambre', '12', '');
r = P.Ajouter(r.t, r.s, r.e, '+ pièce', 'chambre', '11,5', '3,2');
egal(r.t.split('\r')[2], `Séjour (32${N}m²) ; chambre 1 (12${N}m²) ; chambre 2 (11,50${N}m² + 3,20${N}m² annexes) ; [+ pièce].`, 'chambres numérotées');
r = P.Ajouter(r.t, r.s, r.e, '+ pièce', 'WC', '', '');
r = P.Ajouter(r.t, r.s, r.e, '+ pièce', 'WC', '', '');
egal(r.t.split('\r')[2].endsWith('; WC ; WC ; [+ pièce].'), true, 'WC pas numérotés (ni en minuscules)');
// retirer la chambre 1 : l'autre perd son numéro
let r2 = P.Modifier(r.t, r.s, r.e, '+ pièce', 2, 0);
egal(r2.t.split('\r')[2].startsWith(`Séjour (32${N}m²) ; chambre (11,50`), true, 'renumérotées après retrait');
// déplacer
let r3 = P.Modifier(r.t, r.s, r.e, '+ pièce', 3, 1);
egal(r3.t.split('\r')[2].startsWith('Chambre 1 (11,50'), true, 'déplacée en tête (majuscule, renumérotée)');
// remplacer
let r4 = P.Remplacer(r.t, r.s, r.e, '+ pièce', 1, 'salon', '30', '');
egal(r4.t.split('\r')[2].startsWith(`Salon (30${N}m²) ; chambre 1`), true, 'remplacée à sa place');
// fin
egal(P.FinListe(r.t, r.s, r.e).split('\r')[2].endsWith('; WC ; WC.'), true, 'fin de liste');
c = champ(t, '+ annexe');
egal(P.FinListe(t, c.s, c.e), 'Une villa de plain-pied comprenant :\r\r[+ pièce].\r', 'aucune annexe : la ligne part');
// totaux
egal(JSON.stringify(P.Totaux([r.t])), JSON.stringify({ pieces: 55.5, annexes: 3.2 }), 'totaux');
egal(P.SurfaceAnnexe(`d’une surface habitable de 126${N}m² sur une parcelle`, 3.2), `d’une surface habitable de 126${N}m² et de 3,20${N}m² de surface annexe sur une parcelle`, 'surface annexe dans la description');
egal(P.SurfaceAnnexe(`de 126${N}m² et de 3,20${N}m² de surface annexe sur`.replace('de 126', 'surface habitable de 126'), 0), `surface habitable de 126${N}m² sur`, 'surface annexe retirée');
// niveaux
t = BASE.replace('[niveau]', 'Au rez-de-chaussée');
c = champ(t, '+ pièce');
r = P.Ajouter(t, c.s, c.e, '+ pièce', 'séjour', '30', '');
egal(r.t.split('\r')[2], `Au rez-de-chaussée : Séjour (30${N}m²) ; [+ pièce].`, 'pièce après le niveau (majuscule)');
const nv = P.NouveauNiveau(r.t, r.s, r.e);
egal(nv.t, `Une villa à étage comprenant :\r\rAu rez-de-chaussée : Séjour (30${N}m²).\r\r[niveau] : [+ pièce].\r\rAnnexes : [+ annexe].`, 'niveau suivant');
c = champ(nv.t, '+ pièce');
egal(P.NumeroNiveau(nv.t, c.s), 2, 'numéro du niveau');
egal(P.NiveauParDefaut(2, 'à étage', false) + ' / ' + P.NiveauParDefaut(2, 'sur trois niveaux', true), 'À l’étage / Au niveau intermédiaire', 'niveau par défaut');
egal(P.ResumeNiveaux(nv.t, c.s, 'à étage', false).map((x) => x.etat + ':' + x.nom + (x.total ? ':' + x.total : '')).join(' | '), 'ok:Au rez-de-chaussée:30 | cours:À l’étage', 'résumé des niveaux');
egal(P.NouveauNiveau(t, champ(t, '+ pièce').s, champ(t, '+ pièce').e), null, 'niveau suivant sans pièce : non');
// écarts paragraphe par paragraphe
egal(JSON.stringify(P.Ecarts('a\rSéjour ; [x].\rb', 'a\rSéjour ; Cuisine ; [x].\rb')), JSON.stringify([{ pos: 11, len: 0, txt: 'Cuisine ; ' }]), 'écarts');
egal(P.Frequentes(['Séjour', 'Cuisine', 'Chambre', 'Bureau'], (x) => ({ Bureau: 3 })[x], '+ pièce', false).join(','), 'Bureau,Séjour,Cuisine,Chambre', 'boutons fréquents');
// rouvrir une ligne terminée (l'inverse de « Terminer »)
const FAIT = `Une villa à étage comprenant :\r\rAu rez-de-chaussée : Séjour (32${N}m²) ; WC.\r\rÀ l’étage : Chambre 1 (12${N}m²) ; chambre 2.\r\rAnnexes : Garage (18${N}m²) ; terrasse.`;
const lf = P.LignesFaites(FAIT);
egal(lf.map((x) => x.k + ':' + FAIT.slice(x.s, x.s + 6)).join('|'), '+ pièce:Au rez|+ pièce:À l’ét|+ annexe:Annexe', 'lignes terminées');
for (const x of lf) { const o = P.Rouvrir(FAIT, x); egal(o.t.slice(o.s, o.e + 1), '[' + x.k + ']', 'ligne rouverte : le champ'); egal(P.FinListe(o.t, o.s, o.e), FAIT, 'ligne rouverte puis refermée : identique'); }
const CAVE = `Un appartement comprenant :\rChambre 1 (12${N}m²) ; chambre 2.\rAnnexes : Cave n° 12 ; parking couvert.`;
const oc = P.Rouvrir(CAVE, P.LignesFaites(CAVE)[0]), rc = P.Remplacer(oc.t, oc.s, oc.e, '+ pièce', 2, 'chambre', '10', '');
egal(P.FinListe(rc.t, rc.s, rc.e), CAVE.replace('chambre 2.', `chambre 2 (10${N}m²).`), 'pièce corrigée : le numéro de la cave reste');
egal(P.SansNumero('cave n° 12') + '/' + P.SansNumero('chambre 2'), 'cave n° 12/chambre', 'numéro de lot gardé');
const o1 = P.Rouvrir(FAIT, lf[0]);
egal(P.Segment(o1.t, o1.s).items.map((x) => x.nom).join(','), 'Séjour,WC', 'pièces de la ligne rouverte');
egal(P.NiveauxApres(o1.t, o1.s).length, 1, 'un niveau rempli sous la ligne rouverte');
egal(P.ResumeNiveaux(o1.t, o1.s, 'à étage', false).map((x) => x.etat).join(','), 'cours,ok', 'niveaux : le premier rouvert, l’étage fait');
console.log(`${n - ko}/${n} essais réussis`);
process.exit(ko ? 1 : 0);
