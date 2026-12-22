// Essais des fonctions de texte : node essais/texte.test.js
'use strict';
const T = require('../texte.js');
let ko = 0, n = 0;
function egal(a, b, quoi) { n++; if (a !== b) { ko++; console.log('ÉCHEC', quoi, '\n  obtenu :', JSON.stringify(a), '\n  attendu:', JSON.stringify(b)); } }
function joue(t, ops) { for (const o of ops) t = T.Appliquer(t, o); return t; }
const N = T.NBSP;

// noms (mêmes cas que EssaiNoms du VBA)
for (const [a, b] of [['dupont', 'DUPONT'], ['jean dupont', 'Jean DUPONT'], ['jean et marie dupont', 'Jean et Marie DUPONT'],
  ['jean dupont et marie martin', 'Jean DUPONT et Marie MARTIN'], ['JEAN DUPONT', 'Jean DUPONT'], ['jean-pierre DUPONT', 'Jean-Pierre DUPONT'],
  ['Jean de la fontaine', 'Jean DE LA FONTAINE'], ['DUPONT-TEST', 'DUPONT-TEST'], ['marie  le  gall', 'Marie LE GALL'],
  ['Jean DUPONT', 'Jean DUPONT'], ['jean & marie dupont', 'Jean & Marie DUPONT'], ['SCI les pins', 'SCI Les PINS']]) egal(T.NomClient(a), b, 'nom ' + a);
egal(T.VoieMinuscule('12 Allée des Pins'), '12 allée des Pins', 'voie');
egal(T.VoieMinuscule('12 bis Boulevard de la Plage'), '12 bis boulevard de la Plage', 'voie bis');
egal(T.VoieMinuscule('12 Grande Rue'), '12 Grande Rue', 'grande rue');
egal(T.Formater('surface habitable', '4,2 x 3,1'), '13,02', 'calcul');
egal(T.Formater('surface habitable', '142.5'), '142,50', 'surface');
egal(T.Formater('prix bas', '650000'), '650' + N + '000', 'prix');
egal(T.Formater('distance', '450,7'), '450', 'distance');
egal(T.Formater('date de l’avis', '3/2/26'), '03/02/2026', 'date');
egal(T.Cle(' NOM  DU CLIENT '), 'nom du client', 'clé');
egal(T.Cle("date de l'échange"), 'date de l’échange', 'clé apostrophe');

// recherche des champs
const p1 = '[civilité] [NOM DU CLIENT],\r[adresse],\r[code postal et ville] ';
egal(T.Champs(p1).length, 4, 'champs');
egal(T.Cle(p1.slice(T.Champs(p1)[1].s + 1, T.Champs(p1)[1].e)), 'nom du client', 'champ 2');

// poser : majuscule en début de phrase, point en double
let t = 'Il s’agit d’une [type de bien] dénommée.\r[Eau chaude]. Fin';
let c = T.ChercherChamp(t, 0, 'eau chaude');
let r = T.OperationsPoser(t, c.s, c.e, 'eau chaude', 'ballon électrique.');
egal(joue(t, r.ops), 'Il s’agit d’une [type de bien] dénommée.\rBallon électrique. Fin', 'poser maj + point');

// laisser vide : petits mots retirés
t = 'Il s’agit d’une villa dénommée «' + N + '[nom de la villa]' + N + '» bâtie à usage individuel construite en [année de construction] par [constructeur], d’une surface';
c = T.ChercherChamp(t, 0, 'nom de la villa');
t = joue(t, T.RetirerChamp(t, c.s, c.e, 'nom de la villa'));
egal(t, 'Il s’agit d’une villa bâtie à usage individuel construite en [année de construction] par [constructeur], d’une surface', 'vide villa');
c = T.ChercherChamp(t, 0, 'constructeur');
t = joue(t, T.RetirerChamp(t, c.s, c.e, 'constructeur'));
egal(t, 'Il s’agit d’une villa bâtie à usage individuel construite en [année de construction], d’une surface', 'vide constructeur');

// champ en début de phrase laissé vide : la phrase part
t = 'Chauffage gaz. [Eau chaude]. Climatisation [climatisation].';
c = T.ChercherChamp(t, 0, 'eau chaude');
egal(joue(t, T.RetirerChamp(t, c.s, c.e, 'eau chaude')), 'Chauffage gaz. Climatisation [climatisation].', 'vide eau chaude');
// liste dans une courte phrase : la phrase part
t = 'Volets [volets]. Chauffage [chauffage].';
c = T.ChercherChamp(t, 0, 'volets');
egal(joue(t, T.RetirerChamp(t, c.s, c.e, 'volets')), 'Chauffage [chauffage].', 'vide liste');
// mais pas si une réponse est déjà posée dans la phrase
t = 'Menuiseries en PVC [vitrage]. Volets roulants.';
c = T.ChercherChamp(t, 0, 'vitrage');
egal(joue(t, T.RetirerChamp(t, c.s, c.e, 'vitrage', ['PVC'])), 'Menuiseries en PVC. Volets roulants.', 'vide liste avec réponse');
// paragraphe vidé : supprimé
t = 'Ligne 1\r[Autres prestations].\rLigne 3';
c = T.ChercherChamp(t, 0, 'autres prestations');
egal(joue(t, T.RetirerChamp(t, c.s, c.e, 'autres prestations')), 'Ligne 1\rLigne 3', 'paragraphe vidé');
// retirer la phrase
t = 'Les prestations sont bonnes. Menuiseries en [menuiseries] [vitrage]. Volets [volets].';
c = T.ChercherChamp(t, 0, 'vitrage');
egal(joue(t, T.RetirerPhrase(t, c.s, c.e)), 'Les prestations sont bonnes. Volets [volets].', 'retirer phrase');
// lots
t = 'dans [immeuble] de [nombre de lots] lots, dont [nombre de lots d’habitation] lots à usage d’habitation et [nombre de lots de stationnement] lots à usage de stationnement.';
c = T.ChercherChamp(t, 0, 'nombre de lots');
r = T.OperationsPoser(t, c.s, c.e, 'nombre de lots', '1');
egal(joue(t, r.ops).slice(0, 30), 'dans [immeuble] de 1 lot, dont', 'accord lot');
c = T.ChercherChamp(t, 0, 'nombre de lots de stationnement');
egal(joue(t, T.RetirerChamp(t, c.s, c.e, 'nombre de lots de stationnement')).endsWith('lots à usage d’habitation.'), true, 'lots stationnement fin');
// différence (Précédent)
egal(JSON.stringify(T.Difference('Madame DUPONT,', '[civilité] DUPONT,')), JSON.stringify({ pos: 0, len: 6, txt: '[civilité]' }), 'différence');
// contexte
t = 'À l’attention de M. et Mme [NOM DU CLIENT]'; c = T.ChercherChamp(t, 0, '');
egal(T.PhraseContexte(t, c.s, c.e), 'et Mme ______', 'contexte (coupé après « M. », comme le VBA)');
// ordre des formes
egal(T.Ordre([{ top: 100, left: 0, n: 'b' }, { top: 10, left: 50, n: 'a2' }, { top: 12, left: 5, n: 'a1' }]).map((x) => x.n).join(','), 'a1,a2,b', 'ordre');

// listes de choix
const L = T.LireListes('; note\n[civilité]\nMonsieur\nMadame\n\n[menuiseries] (plusieurs)\nPVC\nbois\n[conseiller]\nConseiller ESSAI | 06.00.00.00.01 | essai@exemple.fr | H\n');
egal(L.listes['civilité'].join('/'), 'Monsieur/Madame', 'listes lues');
egal(L.multi.has('menuiseries') && !L.multi.has('civilité'), true, 'listes (plusieurs)');
egal(L.multi.has('cheminée ou poêle'), true, 'liste cheminée ou poêle fournie');
egal(T.JoinFr(['PVC', 'bois', 'aluminium']), 'PVC, bois et aluminium', 'et final');
egal(T.TexteChoix('toiture refaite en', '2019') + '/' + T.TexteChoix('toiture refaite en', ''), 'toiture refaite en 2019/toiture refaite', 'année des travaux');
egal(T.Filtrer(['-- Titre', 'maison de ville', 'villa', 'villa d’architecte', 'portion de villa'], 'villa').join('/'), 'villa/villa d’architecte/portion de villa/maison de ville', 'filtre (« ville » approchant, comme le VBA)');
egal(T.Filtrer(['chauffage électrique', 'électrique'], 'electriqe').join('/'), 'électrique/chauffage électrique', 'filtre approchant');
{ const x = T.AvecHabitudes(['a', 'b', 'c', 'd', 'e', 'f', 'g'], (o) => ({ c: 3, f: 5 })[o]);
  egal(x.opts.join('/'), 'f/c/a/b/d/e/g', 'habitudes en tête, une seule fois');
  egal(x.habit.has('f') && !x.habit.has('a'), true, 'habitudes marquées'); }
egal(T.AvecHabitudes(['-- A', 'x', '-- B', 'y', 'z', 'u', 'v', 'w'], (o) => ({ x: 4 })[o]).opts.join('/'), 'x/-- B/y/z/u/v/w', 'intertitre vide retiré');
egal(T.Conseiller(L.listes['conseiller'], 'conseiller essai').tel, '06.00.00.00.01', 'conseiller de la liste');

// « Un appartement [exposition] [vue] comprenant : » : rien choisi -> la ligne reste « Un appartement comprenant : »
{
  let t = 'Un appartement [exposition] [vue] comprenant :\r[niveau] : [+ pièce].';
  let c = T.ChercherChamp(t, 0, 'exposition'); t = joue(t, T.RetirerChamp(t, c.s, c.e, 'exposition', []));
  c = T.ChercherChamp(t, 0, 'vue'); t = joue(t, T.RetirerChamp(t, c.s, c.e, 'vue', []));
  egal(t, 'Un appartement comprenant :\r[niveau] : [+ pièce].', 'ligne « comprenant : » gardée');
  let m = 'Une maison [configuration] comprenant :\r[niveau]';
  c = T.ChercherChamp(m, 0, 'configuration'); m = joue(m, T.RetirerChamp(m, c.s, c.e, 'configuration', []));
  egal(m, 'Une maison comprenant :\r[niveau]', 'ligne maison « comprenant : » gardée');
}
egal(T.ReperesDe('des commerces, des plages, de toutes commodités et du port d’Arcachon').join('/'), 'des commerces/des plages/du port d’Arcachon', 'repères depuis « à proximité »');
egal(T.ReperesDe('').length, 0, 'repères : rien');

// étages en lettres, type d'appartement à compléter par un numéro
egal(T.Formater('étage', '8') + '/' + T.Formater('étage', '1er') + '/' + T.Formater('étage', '0') + '/' + T.Formater('étage', '21'), 'au huitième étage/au premier étage/au rez-de-chaussée/au 21e étage', 'étage tapé en chiffre');
egal(T.Formater('étage', 'en attique'), 'en attique', 'étage de la liste inchangé');
egal(T.NumeroEtage('au sixième étage') + '/' + T.NumeroEtage('au dernier étage'), '6/0', 'étages numérotés de la liste');
egal(T.Formater('type d’appartement', 'T3') + '/' + T.Formater('type d’appartement', 'en duplex de type 4'), 'de type 3/en duplex de type 4', 'type d’appartement');
egal([T.AvecNumero('de type'), T.AvecNumero('en duplex de type'), T.AvecNumero('de type studio')].join('/'), 'true/true/false', 'choix à compléter par un numéro');
egal(T.Affiche('en duplex de type'), 'en duplex de type …', 'affichage « … »');

// réponses retrouvées dans le texte (pour rouvrir l'outil dessus)
const D = 'La villa est en bon état général. La couverture est en bon état. Les façades sont en très bon état. Les menuiseries sont en bon état.\rProche des commerces et de la plage.\rDistance des commerces : 300 m\rDistance de la plage : 1 200 m';
const ent = [['état des menuiseries', '', 'bon état'], ['état des façades', '', 'très bon état'], ['état de la couverture', '', 'bon état'], ['état général', '', 'bon état général'],
  ['à proximité', '', 'des commerces et de la plage'], ['villa ou maison', '', 'villa']];
const rp = T.Reponses(D, ent);
egal(rp.map((x) => x.k + '=' + D.slice(x.s, x.e + 1)).join(' | '), 'villa ou maison=villa | état général=bon état général | état de la couverture=bon état | état des façades=très bon état | état des menuiseries=bon état | à proximité=des commerces et de la plage | distance=300 | distance=1 200', 'réponses à leur place');
egal(rp[4].s > rp[3].s, true, 'deux réponses identiques : chacune la sienne');
egal(T.PlusProche(rp, D, D.indexOf('menuiseries')).k, 'état des menuiseries', 'clic à côté de la réponse : celle de la phrase');
egal(T.LibelleDe('Distance de la plage : [distance] m', 23, 'distance'), 'Distance de la plage', 'distance : nom du lieu');
egal(T.LibelleDe('Distance [repère] : [distance] m', 20, 'distance'), 'Distance', 'distance sans lieu');
egal(T.AjusterDistances(D, ['de la plage', 'du port']).split('\r').slice(2).join('|'), 'Distance de la plage : 1 200 m|Distance du port : [distance] m', 'lieux changés : les distances suivent');
console.log(`${n - ko}/${n} essais réussis`);
process.exit(ko ? 1 : 0);
