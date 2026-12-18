// Essais du registre des copropriétés refait par le panneau (sans internet) : node essais/registre.test.js
const R = require('../registre.js');
let n = 0, ko = 0;
function egal(a, b, nom) { n++; if (a !== b) { ko++; console.log(`ÉCHEC ${nom}\n  obtenu : ${JSON.stringify(a)}\n  attendu: ${JSON.stringify(b)}`); } }

egal(R.Nettoyer('SDC LES PERLIERES'), 'Les Perlières', 'préfixe SDC et accent');
egal(R.Nettoyer('RESIDENCE VILLA PERLA - MS251659'), 'Villa Perla', 'numéro de dossier retiré');
egal(R.Nettoyer('SDC 205 Bd de la Plage'), '', 'une adresse n’est pas un nom');
egal(R.Nettoyer('LES JARDINS D EDEN'), 'Les Jardins d’Éden', 'apostrophe perdue');
egal(R.Nettoyer('Ateliers Lalesque (Les)'), 'Les Ateliers Lalesque', 'article entre parenthèses');
egal(R.Nettoyer('RCE ZEPHYR'), 'Zéphyr', 'préfixe RCE');
egal(R.Cle('48T bd deganne'), R.Cle('48 TER BOULEVARD DEGANNE'), 'même adresse écrite autrement');
egal(R.DateExtrait('; Registre … extrait du 08/11/2026.').getMonth(), 10, 'date d’extraction lue');

const fiche = (o) => Object.assign({ commune: '33009', nom_usage_copropriete: '', numero_voie_adresse: '', code_postal_adresse: '33120', adresse_complementaire_1: '',
  adresse_complementaire_2: '', adresse_complementaire_3: '', latitude: '44.66', longitude: '-1.17', date_reglement_copropriete: '1972-01-01',
  syndicat_principal_ou_secondaire: 'True', nombre_total_lots: '10', nombre_lots_habitation: '5', nombre_lots_stationnement: '5',
  periode_construction: 'DE_1949_A_1974', numero_immatriculation: 'X' }, o);
const d = [
  fiche({ nom_usage_copropriete: 'SDC LES PERLIERES', numero_voie_adresse: '182 bd de la plage', nombre_total_lots: '519', numero_immatriculation: 'A' }),
  fiche({ nom_usage_copropriete: 'CONSUL', numero_voie_adresse: '21 bd du general leclerc', numero_immatriculation: 'B' }),
  fiche({ nom_usage_copropriete: 'ZEPHYR', numero_voie_adresse: '48T bd deganne', adresse_complementaire_1: '50 bd Deganne', numero_immatriculation: 'C' }),
];
const geo = async (csv) => 'id,result_name,result_type,result_citycode,result_postcode,latitude,longitude\n' +
  csv.trim().split('\n').slice(1).map(l => `${l.split(',')[0]},,street,33009,33120,44.66,-1.17`).join('\n');
R.Fabriquer(d, geo, new Date(2026, 11, 18)).then(t => {
  const l = t.split('\r\n');
  egal(l[0].includes('extrait du 18/12/2026'), true, 'en-tête daté');
  egal(l[3], '33120 | 182 Boulevard de la Plage | Les Perlières | 519 | 5 | 5 | de 1949 à 1974 | 1972 | Arcachon', 'ligne complète, plus grand nombre de lots d’abord');
  egal(l.some(x => x.includes('| Le Consul |')), true, 'nom corrigé par l’agence');
  egal(l.some(x => x.includes('50 Boulevard Deganne')), false, 'adresse reconnue fausse écartée');
  console.log(ko ? `${ko} échec(s) sur ${n}` : `${n}/${n} essais réussis`);
  process.exitCode = ko ? 1 : 0;
});
