// Essais du prix du quartier (ventes DVF) : node essais/quartier.test.js
const Q = require('../quartier.js');
let n = 0, ko = 0;
function egal(a, b, nom) { n++; if (a !== b) { ko++; console.log(`ÉCHEC ${nom}\n  obtenu : ${JSON.stringify(a)}\n  attendu: ${JSON.stringify(b)}`); } }
const p = (prix, s, d, nat) => ({ valeurfonc: String(prix), sbati: String(s), datemut: d || '2025-01-01', libnatmut: nat || 'Vente' });

egal(Q.Vente(p(300000, 50)).m2, 6000, 'prix au m²');
egal(Q.Vente(p(300000, 50, '', 'Vente en l\'état futur d\'achèvement')), null, 'VEFA écartée');
egal(Q.Vente(p(40000, 0)), null, 'sans surface écartée');
egal(Q.Vente(p(10000, 60)), null, 'prix au m² aberrant écarté');
egal(Q.Synthese([Q.Vente(p(300000, 50))], 50).n, 1, 'trop peu de ventes : pas de prix');
egal(Q.Synthese([Q.Vente(p(300000, 50))], 50).mediane, undefined, 'trop peu de ventes : pas de médiane');
const v = [[300000, 50], [350000, 50], [400000, 50], [700000, 100], [800000, 100], [900000, 100], [450000, 60], [480000, 60], [330000, 55]].map(([a, b], i) => Q.Vente(p(a, b, '2025-0' + (i + 1) + '-01')));
const s = Q.Synthese(v, 55);  // (30–77 m² : 6 ventes, assez pour ne garder qu'elles)
egal(s.n, 6, 'ventes de taille proche gardées (± 40 %)');
egal(s.proches, true, 'tri par taille appliqué');
egal(s.mediane, 7250, 'médiane au m²');
egal(s.estimation, 399000, 'estimation pour 55 m²');
egal(s.retenues[0].date, '2025-09-01', 'la plus récente en premier');
const t = Q.Synthese(v, 0);
egal(t.n, 9, 'sans surface du bien : toutes les ventes');
egal(t.estimation, undefined, 'sans surface du bien : pas d’estimation');

egal(Q.AdresseVente({ adresse_numero: 11, adresse_suffixe: 'B', adresse_nom_voie: 'ALL JEANNE D ARC' }), '11 bis allée Jeanne d’Arc', 'adresse d’une vente');
egal(Q.AdresseVente({ adresse_numero: null, adresse_suffixe: null, adresse_nom_voie: 'CRS LAMARQUE DE PLAISANCE' }), 'cours Lamarque de Plaisance', 'adresse sans numéro');
egal(Q.AdresseVente({}), '', 'adresse absente');
egal([['33009000AE0262'], ['33009000AE0262', '33527000AB0001'], ['33529000AB0001'], []].map((parcelles) => Q.MemeCommune({ parcelles }, '33009')).join('/'), 'true/false/false/false', 'autre commune ou vente groupée sur deux communes : écartée');

console.log(ko ? `${ko} échec(s) sur ${n}` : `${n}/${n} essais réussis`);
process.exit(ko ? 1 : 0);
