// Essais de la relecture avant envoi (Relecture, Verifier, ControlesPieces d'Avis.bas) : node essais/relecture.test.js
const R = require('../relecture.js');
let n = 0, ko = 0;
function egal(a, b, nom) { n++; if (a !== b) { ko++; console.log(`ÉCHEC ${nom}\n  obtenu : ${JSON.stringify(a)}\n  attendu: ${JSON.stringify(b)}`); } }
const N = ' ';
const textes = [
  { page: 1, cle: 'a', text: 'Madame DUPONT,\r12 rue des Pins,\r33120 Arcachon' },
  { page: 3, cle: 'b', text: '1 - QUALIFICATION DU BIEN\r\rIl s’agit d’une villa bâtie en 1990, d’une surface habitable de 120 m² sur un terrain de 50 m².' },
  { page: 3, cle: 'c', text: `Une villa à étage comprenant :\r\rAu rez-de-chaussée : Séjour (32${N}m²) ; cuisine (12,60${N}m²) ; chambre 1 (12${N}m²) ; WC.\rÀ l’étage : Chambre 2 (11,50${N}m² + 3,20${N}m² annexes) ; chambre 2 (10${N}m²).\r\rAnnexes : Garage (18${N}m²).` },
  { page: 5, cle: 'd', text: 'La villa est estimée pour une valeur vénale comprise entre :' },
  { page: 12, cle: 'e', text: 'Fait à ARCACHON, le 10 décembre 2026' },
  { page: 12, cle: 'f', text: 'Jean MAZAS - 06 - mail' },
];
const tags = { NOM: 'DUPONT', CIVILITE: 'Madame', ADRESSE: '12 rue des Pins', CPVILLE: '33120 Arcachon', SH: '120', TERRAIN: '50',
  PRIXBAS: '650 000', PRIXHAUT: '600 000', CONSEILLER: 'Jean MAZAS', CONFIG: 'à étage', TYPE: 'maison', PHOTO: '0' };
const r = R.Relecture(textes, tags, [{ lab: 'date de l’avis', page: 12, cle: 'e' }], true, 2);
const info = (t) => r.infos.find((x) => x.titre === t);
egal(info('Client').v, 'Madame DUPONT', 'client');
egal(info('Client').page, 1, 'client : page');
egal(info('Bien').v.slice(0, 14), 'Il s’agit d’un', 'bien');
egal(info('Surfaces').v, `120 m² habitables · total des pièces 78,1 m² · annexes 3,2 m²`, 'surfaces');
egal(info('Prix').v, 'entre 650 000 € et 600 000 €', 'prix');
egal(info('Prix').page, 5, 'prix : page');
egal(info('Date').v, 'Fait à ARCACHON, le 10 décembre 2026', 'date');
egal(info('Conseiller').page, 12, 'conseiller : page');
const rv = r.revoir.map((x) => x.t);
egal(rv[0], 'Un champ reste à remplir : date de l’avis.', 'champ restant');
egal(rv.includes('La photo de la façade n’est pas insérée.'), true, 'photo');
egal(rv.includes('Le prix bas est supérieur ou égal au prix haut.'), true, 'prix inversés');
egal(rv.some((x) => x.startsWith('Total des pièces : 78,1 m² pour 120 m²')), true, 'écart des surfaces');
egal(rv.some((x) => x.startsWith('Terrain de 50 m² pour 120 m² habitables sur 2 niveaux')), true, 'terrain trop petit');
egal(rv.includes('Pièce sans surface : WC.'), true, 'pièce sans surface');
egal(rv.includes('En double dans les pièces : chambre 2 (vérifiez la numérotation).'), true, 'chambre en double');

// avis propre : rien à revoir
const ok = R.Relecture(textes.slice(0, 2).concat([{ page: 3, cle: 'c', text: `Une villa comprenant :\rSéjour (60${N}m²) ; chambre (60${N}m²).\rAnnexes : garage.` }]),
  { NOM: 'DUPONT', SH: '120', TERRAIN: '800', PRIXBAS: '1 200 000', PRIXHAUT: '1 300 000', PHOTO: '1' }, [], true, 1);
egal(ok.revoir.length, 0, 'rien à revoir');
egal(R.Relecture(textes, { TYPE: 'appartement', SH: '120', TERRAIN: '50' }, [], false, 1).revoir.some((x) => /Terrain/.test(x.t)), false, 'appartement : pas de terrain');

egal(R.NomPdf({ NOM: 'DUPONT', CIVILITE: 'Madame' }, new Date(2026, 11, 10)), 'Avis de valeur – Madame DUPONT – 10-12-2026.pdf', 'nom du PDF');
egal(R.NomPdf({ NOM: 'DU/PONT', CIVILITE: '[civilité]' }, new Date(2026, 0, 5)), 'Avis de valeur – DU PONT – 05-01-2026.pdf', 'nom du PDF nettoyé');
egal(R.NomPdf({}, new Date(2026, 0, 5)), 'Avis de valeur – 05-01-2026.pdf', 'sans client');

console.log(ko ? `${ko} échec(s) sur ${n}` : `${n}/${n} essais réussis`);
process.exit(ko ? 1 : 0);
