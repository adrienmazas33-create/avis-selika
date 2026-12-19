// Essais du terrain et de l'année de construction (sans internet) : node essais/parcelle.test.js
const P = require('../parcelle.js');
let n = 0, ko = 0;
function egal(a, b, nom) { n++; if (JSON.stringify(a) !== JSON.stringify(b)) { ko++; console.log(`ÉCHEC ${nom}\n  obtenu : ${JSON.stringify(a)}\n  attendu: ${JSON.stringify(b)}`); } }

egal(P.Idu('33009000BD0099'), { id: '33009000BD0099', insee: '33009', section: 'BD', numero: '0099', court: 'BD 99' }, 'identifiant de parcelle');
egal(P.Idu('335290000A0012').court, 'A 12', 'section à une lettre');
egal(P.Idu('n’importe quoi'), null, 'identifiant invalide');
egal(P.Annee(0), null, 'année 0 écartée');
egal(P.Annee(1948), 1948, 'année gardée');
egal(P.MeilleurBatiment([{ usage_niveau_1_txt: 'Tertiaire' }, { usage_niveau_1_txt: 'Résidentiel individuel', annee_construction: 1990 }]).annee_construction, 1990, 'la maison avant le reste');

// réponses fictives des services
const rep = (o) => ({ ok: true, json: async () => o });
function faux(adr) {
  return async (u) => {
    if (u.includes('geocodage')) return rep({ features: [{ properties: Object.assign({ type: 'housenumber', score: 0.9, id: '33009_1605_00012', label: '12 Allée des Mimosas 33120 Arcachon', citycode: '33009' }, adr) }] });
    if (u.includes('rel_batiment_groupe_adresse')) return rep([{ batiment_groupe_id: 'bg-1' }]);
    if (u.includes('batiment_groupe_complet')) return rep([{ annee_construction: 1948, usage_niveau_1_txt: 'Résidentiel individuel', nb_niveau: 1, mat_mur_txt: 'BRIQUES', l_parcelle_id: ['33009000BD0099', '33009000BD0100'] }]);
    if (u.includes('apicarto')) return rep({ features: [{ properties: { contenance: u.includes('numero=0099') ? 1042 : 300 } }] });
    return { ok: false, status: 404 };
  };
}
(async () => {
  const r = await P.Chercher('12 allée des Mimosas 33120 Arcachon', faux({}));
  egal(r.annee, 1948, 'année de construction');
  egal(r.terrain, 1342, 'terrain = somme des parcelles');
  egal(r.parcelles.map((x) => x.court), ['BD 99', 'BD 100'], 'parcelles nommées');
  egal((await P.Chercher('x', faux({ citycode: '33063' }))).hors, true, 'hors de la zone : rien');
  egal((await P.Chercher('x', faux({ type: 'street' }))).introuvable, true, 'rue sans numéro : rien');
  console.log(ko ? `${ko} échec(s) sur ${n}` : `${n}/${n} essais réussis`);
  process.exitCode = ko ? 1 : 0;
})();
