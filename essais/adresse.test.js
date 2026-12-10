// Essais des adresses et résidences (cas de la fiche projet et d'EssaiResidences du VBA) : node essais/adresse.test.js
// Le registre des copropriétés est une donnée de l'agence : il n'est pas dans le dépôt. Les essais le lisent dans
// prive/coproprietes.txt (copie locale, ignorée par git) ; sans lui, seuls les essais sans registre tournent.
const fs = require('fs');
const A = require('../adresse.js');
const T = require('../texte.js');
let n = 0, ko = 0;
function egal(a, b, nom) { n++; if (a !== b) { ko++; console.log(`ÉCHEC ${nom}\n  obtenu : ${JSON.stringify(a)}\n  attendu: ${JSON.stringify(b)}`); } }
const liste = T.LireListes(fs.readFileSync(__dirname + '/../listes.txt', 'utf8')).listes['code postal et ville'];
const ARC = '33120  ARCACHON';
// (liste [résidences connues] fictive)
const connues = ['33120 | 9 allée de l’Essai | Les Essais', '33120 | 48 ter boulevard Deganne | Résidence Témoin'];

egal(A.CleAdresse('48ter Bd du Général Deganne'), '48t boulevard deganne', 'clé adresse');
egal(A.CleAdresse('30 Boulevard Cote d\'Argent'), A.CleAdresse('30 boulevard de la Côte d’Argent'), 'clé adresse (petits mots)');
egal(A.CleAdresse('2 rue de la Pêcherie'), A.CleAdresse('2 Rue des Pecheries'), 'clé adresse (pluriel)');
egal(A.CodePostal('33120  ARCACHON'), '33120', 'code postal');
egal(A.NomLache('Résidence Les Hippocampes'), 'hipocampe', 'nom lâche');
egal(['Zéphir|Zéphyr|1', 'Villa Bergame|Bergame|1', 'La Canellete|La Canelette|1', 'Les Hespérides|Les Hespérides de la Plage|0',
  'Port|Port Arcachon|0', 'Port|Port Arcachon|1', 'Les Pins|Les Pinsons|1'].map((x) => { const q = x.split('|'); return A.NomProche(q[0], q[1], q[2] === '1') ? 'o' : 'n'; }).join(''),
  'oooonon', 'noms proches');
egal(A.CPDeListe(liste, '33470', 'Le Teich'), '33470  LE TEICH', 'cp de la liste');
egal(A.ResidenceConnue(null, {}, connues, '9 allée de l\'essai', ARC), 'Les Essais', 'résidence de la liste de l’agence');
egal(A.ResidenceConnue(null, { '7 allee essai': '33120|Appris|7 Allée de l’Essai|33120  ARCACHON' }, [], '7 allée de l\'essai', '33120'), 'Appris', 'appris par le poste');
egal(A.ResidencesParNom(null, {}, connues, liste, 'essai')[0].nom, 'Les Essais', 'nom « essai » (liste)');
egal(A.ResidencesParNom(null, {}, connues, liste, '12 allée').length, 0, 'un numéro : pas de résidence');
const js = { features: [
  { properties: { name: 'Bd de la Plage', postcode: '66440', city: 'Torreilles', type: 'street', distance: 397200 } },
  { properties: { name: '12 Boulevard de la Plage', postcode: '33120', city: 'Arcachon', type: 'housenumber', distance: 1757 } },
  { properties: { name: 'Allée des Pins', postcode: '33470', city: 'Le Teich', type: 'street', distance: 9000 } }] };
egal(A.AdressesDeReponse(js, '12 bd de la plage', liste).map((x) => x.rue + ' / ' + x.cpv).join(' ; '),
  '12 Boulevard de la Plage / 33120  ARCACHON ; 12 Allée des Pins / 33470  LE TEICH ; 12 Bd de la Plage / 66440  TORREILLES', 'adresses proposées');

const f = __dirname + '/../prive/coproprietes.txt';
if (fs.existsSync(f)) {
  const reg = A.LireRegistre(fs.readFileSync(f, 'utf8'));
  egal(A.CoproInfo(reg, '48 ter bd Deganne', ARC, 2), 'Zéphyr', 'registre : 48 ter bd Deganne = Zéphyr');
  egal(A.CoproInfo(reg, '3 Allée des Sablines', ARC, 3), '', 'registre : deux Cigales au 3 allée des Sablines');
  egal(A.CoproInfo(reg, '2 Rue des Pecheries', ARC, 2), 'Port Arcachon', 'registre : 2 rue des Pêcheries');
  egal(A.ResidenceConnue(reg, { '48t boulevard deganne': '33120|Zéphir|48ter Boulevard Deganne|33120  ARCACHON' }, [], '48ter Boulevard Deganne', ARC), 'Zéphyr', 'le registre fait foi contre le poste');
  egal(A.ResidenceConnue(reg, {}, connues, '48ter Boulevard Deganne', ARC), 'Zéphyr', 'le registre passe avant la liste');
  egal(A.ARetenir(reg, 'Zéphir', '9 Allée de l’Essai', ARC), null, 'nom du registre : pas retenu');
  egal(A.ARetenir(reg, 'Les Essais', '7 Allée de l’Essai', ARC)[0], '7 allee essai', 'adresse inconnue : retenue');
  egal(A.ResidencesParNom(reg, {}, [], liste, 'perli')[0].nom, 'Les Perlières', 'nom « perli »');
  egal(A.ResidencesParNom(reg, {}, [], liste, 'port arc').some((x) => x.nom === 'Port Arcachon'), true, 'nom « port arc »');
  const deganne = { copro: '', adresse: '50 Boulevard Deganne', cpv: ARC };
  egal((A.CoproDuNom(reg, [], 'Plein Ciel', deganne).split('|')[1] || '').trim(), '50bis Boulevard Deganne', 'Plein Ciel : au 50 bis');
  egal(A.CoproDuNom(reg, [], 'Résidence Inconnue', deganne), '', 'nom inconnu : rien');
  egal(A.AutreCopro(A.CoproLigne(reg, '48ter Boulevard Deganne', ARC), 'Plein Ciel'), true, 'autre copropriété à l’adresse');
} else console.log('(registre absent : essais du registre sautés)');
console.log(`${n - ko}/${n} essais réussis`);
process.exit(ko ? 1 : 0);
