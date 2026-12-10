/* Avis Sélika — adresses et résidences (portées d'Avis.bas : CleAdresse, registre des copropriétés,
   ResidenceConnue, ResidencesParNom, CoproDuNom, AdressesProposees).
   Fonctions pures : le registre, les listes et la mémoire du poste sont passés en paramètres. */
(function (racine) {
  'use strict';
  const NBSP = ' ';

  function sansAccents(s) {
    return String(s).toLowerCase().replace(/œ/g, 'oe').replace(/æ/g, 'ae').normalize('NFD').replace(/[̀-ͯ]/g, '');
  }

  // « 33120  ARCACHON » -> « 33120 » (5 chiffres, sinon '')
  function CodePostal(s) {
    let d = '';
    for (const c of String(s || '')) {
      if (/[0-9]/.test(c)) d += c;
      else if (d && c !== ' ') break;
      if (d.length === 5) break;
    }
    return d.length === 5 ? d : '';
  }

  const PETITS = new Set(['de', 'du', 'des', 'la', 'le', 'les', 'l', 'd', 'a', 'au', 'aux', 'et']);
  const TITRES = new Set(['general', 'gal', 'gen', 'gl', 'marechal', 'mal', 'docteur', 'dr', 'president', 'pdt', 'capitaine', 'cne',
    'commandant', 'cdt', 'colonel', 'col', 'lieutenant', 'amiral', 'abbe', 'professeur', 'mgr', 'monseigneur']);
  const ABREV = { bd: 'boulevard', bld: 'boulevard', boul: 'boulevard', bvd: 'boulevard', av: 'avenue', ave: 'avenue', avn: 'avenue',
    st: 'saint', ste: 'sainte', crs: 'cours', pl: 'place', imp: 'impasse', che: 'chemin', ch: 'chemin', chem: 'chemin', r: 'rue',
    all: 'allee', prom: 'promenade', qu: 'quai', rte: 'route', sq: 'square', pass: 'passage', res: 'residence' };
  const SUFFIXES = new Set(['bis', 'b', 'ter', 't', 'quater', 'q']);

  // Adresse comparable : « 48ter Bd du Général Deganne » = « 48 t boulevard deganne »
  function CleAdresse(a) {
    let t = sansAccents(String(a || '').split(NBSP).join(' ')).replace(/[^a-z0-9]/g, ' ');
    t = t.replace(/([0-9])(?=[a-z])/g, '$1 ');
    let num = '', suf = '', r = '';
    for (let w of t.split(' ')) {
      if (!w) continue;
      if (!num && /^[0-9]/.test(w) && !r) { num = w; continue; }
      if (num && !suf && !r && SUFFIXES.has(w)) { suf = w[0]; continue; }
      if (PETITS.has(w) || TITRES.has(w)) continue;
      w = ABREV[w] || w;
      if (w.length > 3 && /[sx]$/.test(w)) w = w.slice(0, -1);
      r += ' ' + w;
    }
    return num && r ? num + suf + r : '';
  }
  function RueDe(k) { const i = k.indexOf(' '); return i > 0 ? k.slice(i + 1) : ''; }
  function MemeRue(a, b) {
    if (!a || !b) return false;
    if (a === b) return true;
    if (a.length > b.length) [a, b] = [b, a];
    const mots = a.split(' ');
    if (mots.length < 2) return false;
    return mots.every((w) => (' ' + b + ' ').indexOf(' ' + w + ' ') >= 0);
  }

  // Nom comparable : minuscules, sans accents ni ponctuation
  function CleNom(s) {
    return sansAccents(String(s || '').split(NBSP).join(' ')).replace(/[^a-z0-9]/g, ' ').replace(/ +/g, ' ').trim();
  }
  const MOTS_VIDES = new Set(['le', 'la', 'les', 'l', 'd', 'de', 'du', 'des', 'et', 'a', 'au', 'aux', 'residence', 'residences', 'res',
    'villa', 'villas', 'sdc', 'rce']);
  // Plus large : sans « Résidence », « Villa », articles ni pluriels ; y = i ; lettres doubles simples
  function NomLache(s) {
    const r = [];
    for (let x of CleNom(s).split(' ')) {
      if (!x || MOTS_VIDES.has(x)) continue;
      x = x.replace(/y/g, 'i');
      if (x.length > 3 && /[sx]$/.test(x)) x = x.slice(0, -1);
      x = x.replace(/([a-z])\1+/g, '$1');
      r.push(x);
    }
    return r.join(' ');
  }
  function NomProche(a, b, large) {
    let x = NomLache(a), y = NomLache(b);
    if (!x || !y) return false;
    if (x === y) return true;
    if (x.length > y.length) [x, y] = [y, x];
    if (!large && x.length < 6) return false;
    return (' ' + y + ' ').indexOf(' ' + x + ' ') >= 0;
  }
  // Commune d'un « code postal et ville », pour les codes partagés (33470 Gujan / Le Teich, 33260 La Teste / Cazaux)
  function CommuneCle(cpv) {
    const t = ' ' + CleNom(cpv) + ' ';
    if (t.indexOf(' teich ') >= 0) return 'le teich';
    if (t.indexOf(' gujan ') >= 0) return 'gujan mestras';
    if (/ (teste|pyla|pilat|cazaux) /.test(t)) return 'la teste de buch';
    if (t.indexOf(' arcachon ') >= 0) return 'arcachon';
    return '';
  }
  function VilleSimple(s) { return sansAccents(s).replace(/[^a-z0-9]/g, ''); }

  // « code postal et ville » écrit comme dans la liste de l'agence
  function CPDeListe(liste, cp, ville) {
    let seul = '', n = 0;
    for (const o of liste || []) {
      const x = o.split('|')[0].trim();
      if (x.startsWith(cp)) {
        n++; seul = x;
        if (VilleSimple(x.slice(cp.length)) === VilleSimple(ville)) return x;
      }
    }
    if (n === 1) return seul;
    return cp + '  ' + String(ville).toUpperCase();
  }
  function CPVilleDe(reg, liste, cp, ville, rue) {
    cp = CodePostal(cp);
    if (!cp) return '';
    if (!ville && rue && reg) ville = CoproInfo(reg, rue, cp, 8);
    if (ville) return CPDeListe(liste, cp, ville);
    for (const o of liste || []) { const x = o.split('|')[0].trim(); if (x.startsWith(cp)) return x; }
    return cp;
  }

  // ---------- registre des copropriétés (« Coproprietes du Bassin.txt ») ----------
  // code postal | numéro et rue | nom | lots | lots d'habitation | lots de stationnement | période | année du règlement | commune
  function LireRegistre(txt) {
    const reg = { lignes: [], nc: [], nl: [], index: new Map(), ambigu: new Set() };
    for (const l of String(txt).replace(/^﻿/, '').split(/\r?\n/)) {
      if (!l || l[0] === ';') continue;
      const p = l.split('|');
      if (p.length < 6) continue;
      reg.lignes.push(l); reg.nc.push(CleNom(p[2])); reg.nl.push(NomLache(p[2]));
      const k = CleAdresse(p[1]);
      if (!k) continue;
      const cp = CodePostal(p[0]);
      if (p.length >= 9) { const c = cp + '|' + CommuneCle(p[8]) + '|' + k; if (!reg.index.has(c)) reg.index.set(c, l); }
      const c2 = cp + '|' + k;
      if (!reg.index.has(c2)) reg.index.set(c2, l);
      else {
        // (même adresse, même nom, lots différents : « Les Cigales » au 3 allée des Sablines : on ne sait pas laquelle)
        const p0 = reg.index.get(c2).split('|');
        if (p0[3].trim() !== p[3].trim() && (NomProche(p0[2], p[2], true) || (!p0[2].trim() && !p[2].trim()))) reg.ambigu.add(c2);
      }
      if (!reg.index.has('|' + k)) reg.index.set('|' + k, l);
    }
    return reg;
  }
  function CoproLigne(reg, adr, cpv) {
    const k = CleAdresse(adr);
    if (!k || !reg) return '';
    const cp = CodePostal(cpv);
    if (reg.ambigu.has(cp + '|' + k)) return '';
    if (cp && CommuneCle(cpv)) return reg.index.get(cp + '|' + CommuneCle(cpv) + '|' + k) || '';
    if (cp) return reg.index.get(cp + '|' + k) || '';
    return reg.index.get('|' + k) || '';
  }
  function CoproInfo(reg, adr, cpv, n) {
    const l = CoproLigne(reg, adr, cpv);
    return l ? (l.split('|')[n] || '').trim() : '';
  }
  function NomAuRegistre(reg, nom, cpv) {
    const nl = NomLache(nom);
    if (!nl || !reg) return false;
    const cp = CodePostal(cpv), cc = CommuneCle(cpv);
    for (let i = 0; i < reg.lignes.length; i++) {
      if (reg.nl[i] !== nl) continue;
      const p = (reg.lignes[i] + '|||||||||').split('|');
      if (cp && CodePostal(p[0]) !== cp) continue;
      if (!cc || !CommuneCle(p[8]) || CommuneCle(p[8]) === cc) return true;
    }
    return false;
  }

  // ---------- résidence d'une adresse ----------
  // poste : { cleAdresse: 'cp|nom|adresse|cpv' } (ce que le poste a appris) ; connues : lignes « cp | numéro et rue | nom »
  function ResidenceConnue(reg, poste, connues, adr, cpv) {
    const k = CleAdresse(adr);
    if (!k) return '';
    const cp = CodePostal(cpv);
    // 1. le registre fait foi
    const r = CoproInfo(reg, adr, cpv, 2);
    if (r) return r;
    // 2. le poste, sauf un nom que le registre connaît ailleurs
    const m = poste && poste[k];
    if (m) {
      const p = m.split('|');
      if (p.length >= 2 && (!cp || !p[0] || p[0] === cp)) {
        let nom = p[1];
        if (p.length >= 4 && CommuneCle(p[3]) && CommuneCle(cpv) && CommuneCle(p[3]) !== CommuneCle(cpv)) nom = '';
        if (nom && NomAuRegistre(reg, nom, cpv)) nom = '';
        if (nom) return nom;
      }
    }
    // 3. la liste de l'agence
    return NomDansListes(connues, adr, cpv);
  }
  function NomDansListes(connues, adr, cpv) {
    const k = CleAdresse(adr), cp = CodePostal(cpv);
    if (!k) return '';
    for (const x of connues || []) {
      const p = x.split('|');
      if (p.length >= 3 && CleAdresse(p[1]) === k && (!cp || !CodePostal(p[0]) || CodePostal(p[0]) === cp)) return p[2].trim();
    }
    return '';
  }
  // Ce que le poste retient (rien quand le registre connaît l'adresse ou le nom) -> [clé, valeur] ou null
  function ARetenir(reg, nom, adr, cpv) {
    nom = String(nom || '').split(NBSP).join(' ').trim();
    const k = CleAdresse(adr);
    if (!nom || nom.indexOf('|') >= 0 || !k) return null;
    if (CoproInfo(reg, adr, cpv, 2) || NomAuRegistre(reg, nom, cpv)) return null;
    return [k, `${CodePostal(cpv)}|${nom}|${String(adr).trim()}|${String(cpv || '').trim()}`];
  }

  // ---------- résidences par leur nom (case adresse d'un appartement) ----------
  // -> [{ rue, cpv, nom, ligne }] (ligne : n° de ligne du registre + 1, ou 0), 5 au plus
  function ResidencesParNom(reg, poste, connues, liste, q) {
    q = CleNom(q);
    if (!q || /^[0-9]/.test(q)) return [];
    let mots = q.split(' ').filter((w) => w && !['de', 'du', 'des', 'la', 'le', 'les', 'l', 'd', 'residence', 'res', 'villa'].includes(w));
    if (!mots.length) { if (/^villa/.test(q)) mots = ['villa']; else return []; }
    if (mots.length === 1 && mots[0].length < 3) return [];
    const prem = mots[0];
    const correspond = (nc) => !!nc && mots.every((w) => (' ' + nc).indexOf(' ' + w) >= 0);
    const debut = [], suite = [], vusNom = new Set(), vusAdr = new Map();
    function ajouter(nom, rue, cpv, ligne) {
      nom = String(nom || '').split(NBSP).join(' ').trim(); rue = String(rue || '').trim();
      if (!nom || !rue || !cpv) return;
      const nc = CleNom(nom);
      if (!correspond(nc)) return;
      const vu = nc + '#' + CodePostal(cpv);
      if (vusNom.has(vu)) return;
      const ad = CleAdresse(rue) ? CleAdresse(rue) + '@' + CodePostal(cpv) : '';
      if (ad && (vusAdr.get(ad) || []).some((n) => NomProche(nom, n, true))) return;
      vusNom.add(vu);
      if (ad) vusAdr.set(ad, [...(vusAdr.get(ad) || []), nom]);
      if (!ligne) { const l = CoproLigne(reg, rue, cpv); if (l) rue = l.split('|')[1].trim(); }
      const x = { rue, cpv, nom, ligne: ligne || 0 };
      if ((' ' + NomSansArticle(nc)).startsWith(' ' + prem)) debut.push(x); else suite.push(x);
    }
    // 1. le poste (adresses et noms inconnus du registre)
    for (const v of Object.values(poste || {})) {
      const p = (v + '|||').split('|');
      if (!p[2]) continue;
      const cpvP = p[3] || CPVilleDe(reg, liste, p[0], '', p[2]);
      if (correspond(CleNom(p[1])) && !CoproInfo(reg, p[2], cpvP, 2) && !NomAuRegistre(reg, p[1], cpvP)) ajouter(p[1], p[2], cpvP, 0);
    }
    // 2. la liste de l'agence
    for (const x of connues || []) {
      const p = (x + '||').split('|').map((s) => s.trim());
      ajouter(p[2], p[1], CPVilleDe(reg, liste, p[0], '', p[1]), 0);
    }
    // 3. le registre
    if (reg) reg.lignes.forEach((l, i) => {
      if (!correspond(reg.nc[i])) return;
      const p = (l + '|||||||||').split('|').map((s) => s.trim());
      ajouter(p[2], p[1], CPVilleDe(reg, liste, p[0], p[8], ''), i + 1);
    });
    return [...debut, ...suite].slice(0, 5);
  }
  function NomSansArticle(nc) {
    for (const w of ['residence ', 'les ', 'le ', 'la ', 'l ', 'villa ']) if (nc.startsWith(w)) nc = nc.slice(w.length);
    return nc;
  }

  // ---------- copropriété du nom validé (lots écrits tout de suite) ----------
  // avis : { copro (ligne choisie), adresse, cpv }
  function CoproDuNom(reg, connues, nom, avis) {
    if (!NomLache(nom) || !reg) return '';
    if (avis.copro) {
      const p = (avis.copro + '||').split('|');
      if (NomProche(nom, p[2], true) || CleAdresse(p[1]) === CleAdresse(avis.adresse)) return avis.copro;
    }
    const cp = avis.cpv;
    const l = CoproLigne(reg, avis.adresse, cp);
    if (l && NomProche(nom, l.split('|')[2], true)) return l;
    const rue = RueDe(CleAdresse(avis.adresse));
    if (!rue) return '';
    const nl = NomLache(nom);
    for (let passe = 1; passe <= 2; passe++) {
      if (passe === 2 && (nl.length < 6 || !NomProche(nom, NomDansListes(connues, avis.adresse, cp), true))) return '';
      let trouve = '';
      for (const ligne of reg.lignes) {
        const p = (ligne + '|||||||||').split('|');
        let ok = !CodePostal(cp) || CodePostal(p[0]) === CodePostal(cp);
        if (ok && CommuneCle(cp) && CommuneCle(p[8])) ok = CommuneCle(cp) === CommuneCle(p[8]);
        if (!ok) continue;
        ok = passe === 1 ? NomProche(nom, p[2], false) && MemeRue(rue, RueDe(CleAdresse(p[1]))) : NomLache(p[2]) === nl;
        if (!ok) continue;
        if (!trouve) trouve = ligne;
        else if (trouve.split('|')[3].trim() !== p[3].trim()) return '';
      }
      if (trouve) return trouve;
    }
    return '';
  }
  // La copropriété de l'adresse porte un autre vrai nom que la résidence de l'avis : ses lots ne sont pas proposés
  function AutreCopro(l, residence) {
    if (!residence) return false;
    const nr = (l + '||').split('|')[2].trim();
    if (!nr || /^[0-9]/.test(nr)) return false;
    return !NomProche(residence, nr, true);
  }

  // ---------- adresses officielles (Géoplateforme IGN / Base Adresse Nationale) ----------
  function UrlAdresses(q) {
    return 'https://data.geopf.fr/geocodage/search?q=' + encodeURIComponent(q) + '&index=address&limit=10&autocomplete=1&lat=44.66&lon=-1.17';
  }
  // réponse du service -> [{ rue, cpv }] : à moins de 40 km d'abord, 5 au plus
  function AdressesDeReponse(js, q, liste) {
    const m = /^([0-9]+)( bis| ter)?/i.exec(String(q).trim());
    const num = m ? m[1] + (m[2] ? m[2].toLowerCase() : '') : '';
    const pres = [], loin = [], vus = new Set();
    for (const f of (js && js.features) || []) {
      const p = f.properties || {};
      let nom = p.name || '';
      const cp = p.postcode || '', ville = p.city || '', typ = p.type || '';
      if (!nom || !cp || !ville || !['housenumber', 'street', 'locality'].includes(typ)) continue;
      if (typ !== 'housenumber' && num && !/^[0-9]/.test(nom)) nom = num + ' ' + nom;
      const cpv = CPDeListe(liste, cp, ville);
      const cle = (nom + '|' + cpv).toLowerCase();
      if (vus.has(cle)) continue;
      vus.add(cle);
      const d = typeof p.distance === 'number' ? p.distance : -1;
      (d >= 0 && d < 40000 ? pres : loin).push({ rue: nom, cpv });
    }
    return [...pres, ...loin].slice(0, 5);
  }
  // (affichage seulement) « 182 boulevard de la Plage » -> « 182 bd de la Plage »
  function RueCourte(r) {
    for (const [a, b] of [['boulevard ', 'bd '], ['avenue ', 'av. '], ['impasse ', 'imp. '], ['promenade ', 'prom. '], ['allée ', 'all. ']]) {
      const i = r.toLowerCase().indexOf(a);
      if (i >= 0) { r = r.slice(0, i) + b + r.slice(i + a.length); }
    }
    return r;
  }

  const A = { CodePostal, CleAdresse, RueDe, MemeRue, CleNom, NomLache, NomProche, CommuneCle, CPDeListe, CPVilleDe,
    LireRegistre, CoproLigne, CoproInfo, NomAuRegistre, ResidenceConnue, NomDansListes, ARetenir, ResidencesParNom,
    CoproDuNom, AutreCopro, UrlAdresses, AdressesDeReponse, RueCourte };
  if (typeof module !== 'undefined' && module.exports) module.exports = A;
  else racine.Adresse = A;
})(this);
