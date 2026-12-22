/* Avis Sélika — fonctions de texte, sans PowerPoint (portées d'Avis.bas).
   Positions comptées à partir de 0 (le VBA compte à partir de 1).
   Utilisable dans le panneau (window.Texte) et sous Node pour les essais (module.exports). */
'use strict';
(function (racine) {
  const NBSP = ' ';
  const APO = '’';
  const FIN_LIGNE = /[\r\n\v\u000b]/;

  // ---------- champs ----------
  function Cle(s) {
    s = String(s).split(NBSP).join(' ').trim().toLowerCase().split("'").join(APO);
    return s.replace(/ {2,}/g, ' ');
  }

  // Champ suivant à partir de pos (k = '' : n'importe lequel) -> {s, e} (positions des crochets) ou null
  function ChercherChamp(t, pos, k) {
    if (pos < 0) pos = 0;
    for (;;) {
      const a = t.indexOf('[', pos);
      if (a < 0) return null;
      const b = t.indexOf(']', a + 1);
      if (b < 0) return null;
      const dedans = t.slice(a + 1, b);
      if (!FIN_LIGNE.test(dedans) && dedans.indexOf('[') < 0) {
        if (!k || Cle(dedans) === k) return { s: a, e: b };
      }
      pos = a + 1;
    }
  }

  // Tous les champs d'un texte, dans l'ordre
  function Champs(t) {
    const r = [];
    let pos = 0, c;
    while ((c = ChercherChamp(t, pos, ''))) { r.push(c); pos = c.e + 1; }
    return r;
  }

  function Maj1(s) { return s ? s.charAt(0).toUpperCase() + s.slice(1) : s; }

  function LibelleChamp(lab) {
    switch (Cle(lab)) {
      case '+ pièce': return 'Pièces';
      case '+ annexe': return 'Annexes';
      case 'niveau': return 'Niveau';
      default: return lab.length > 1 && lab === lab.toUpperCase() ? Maj1(lab.toLowerCase()) : Maj1(lab);
    }
  }

  function DebutPhrase(t, s) {
    for (let i = s - 1; i >= 0; i--) {
      const c = t[i];
      if (c !== ' ' && c !== '\t' && c !== NBSP) return c === '.' || FIN_LIGNE.test(c);
    }
    return true;
  }

  // Position du point qui termine la phrase commencée avant e (-1 si le paragraphe se termine avant)
  function FinPhrase(t, e) {
    for (let i = e + 1; i < t.length; i++) {
      if (t[i] === '.') return i;
      if (FIN_LIGNE.test(t[i])) return -1;
    }
    return -1;
  }

  // ---------- listes (jalon 2 : les choix viendront du SharePoint ; ici seulement les noms des listes) ----------
  const LISTES = new Set(['conseiller', 'civilité', 'code postal et ville', 'type de bien', 'villa ou maison', 'configuration',
    'niveau', 'type d’appartement', 'étage', 'immeuble', 'exposition', 'vue', 'équipements de la résidence', '+ pièce', '+ annexe',
    'niveau des prestations', 'menuiseries', 'vitrage', 'volets', 'chauffage', 'eau chaude', 'climatisation', 'isolation', 'sols',
    'cuisine', 'type de pièces d’eau', 'pièces d’eau', 'cheminée ou poêle', 'cheminée', 'piscine', 'équipements', 'état général',
    'travaux récents', 'état d’un élément', 'peintures', 'points d’attention', 'qualificatif du quartier', 'quartier',
    'à proximité', 'repère']);
  function CleListe(k) {
    if (LISTES.has(k)) return k;
    if (/^état d(e|u|es) /.test(k)) return 'état d’un élément';
    return '';
  }

  // Champs recopiés partout dans l'avis (une seule saisie)
  const PARTOUT = new Set(['civilité', 'nom du client', 'adresse', 'complément d’adresse', 'code postal et ville',
    'villa ou maison', 'nom de la résidence', 'conseiller', 'téléphone du conseiller', 'email du conseiller']);
  function EstPartout(k) { return PARTOUT.has(k); }

  function SansMajuscule(k) { return k.indexOf('email') >= 0 || k.indexOf('téléphone') >= 0; }

  // Repères de l'avis (mêmes noms que le VBA)
  const MEMOIRE = {
    'nom du client': 'NOM', 'civilité': 'CIVILITE', 'adresse': 'ADRESSE', 'code postal et ville': 'CPVILLE',
    'surface habitable': 'SH', 'surface du terrain': 'TERRAIN', 'prix bas': 'PRIXBAS', 'prix haut': 'PRIXHAUT',
    'conseiller': 'CONSEILLER', 'configuration': 'CONFIG', 'nombre de lots': 'LOTS', 'nom de la résidence': 'RESIDENCE',
  };
  const NOMS_MEMOIRE = ['NOM', 'CIVILITE', 'ADRESSE', 'CPVILLE', 'SH', 'PRIXBAS', 'PRIXHAUT', 'CONSEILLER', 'CONFIG', 'TERRAIN', 'LOTS', 'RESIDENCE',
    'RESCHOISIE', 'COPRO'];

  // ---------- mise en forme des réponses (Formater) ----------
  function estEt(w) { return w.toLowerCase() === 'et' || w === '&'; }
  const PARTICULES = new Set(['de', 'du', 'des', 'la', 'le', "d'", 'd’', 'van', 'von', 'der', 'den', 'di', 'da', 'del', 'della', 'dos', 'ben', 'el', 'al']);
  function motPrenom(w, toutMaj) {
    if (!toutMaj && w.length > 1 && w === w.toUpperCase() && w !== w.toLowerCase()) return w;
    return w.toLowerCase().split('-').map(Maj1).join('-');
  }
  // « jean et marie dupont » -> « Jean et Marie DUPONT » (voir NomClient du VBA)
  function NomClient(v) {
    v = String(v).split(NBSP).join(' ').trim().replace(/ {2,}/g, ' ');
    if (!v) return '';
    const toutMaj = v === v.toUpperCase();
    const m = v.split(' '), n = m.length - 1;
    let a = 0;
    while (a <= n) {
      let b = a;
      while (b < n && !estEt(m[b + 1])) b++;
      if (estEt(m[a])) {
        m[a] = m[a] === '&' ? '&' : 'et'; b = a;
      } else if (a === b && b < n) {
        m[a] = motPrenom(m[a], toutMaj);
      } else {
        let s = b;
        while (s - 1 > a && PARTICULES.has(m[s - 1].toLowerCase())) s--;
        for (let i = a; i <= b; i++) m[i] = i >= s ? m[i].toUpperCase() : motPrenom(m[i], toutMaj);
      }
      a = b + 1;
    }
    return m.join(' ');
  }

  const TYPES_VOIE = new Set(['rue', 'ruelle', 'boulevard', 'avenue', 'allée', 'allées', 'allee', 'allees', 'impasse', 'chemin', 'place',
    'placette', 'cours', 'cour', 'quai', 'route', 'square', 'passage', 'voie', 'sentier', 'sente', 'esplanade', 'promenade', 'parvis',
    'rond-point', 'cité', 'cite', 'lotissement', 'hameau', 'lieu-dit', 'traverse', 'venelle', 'mail', 'carrefour', 'faubourg',
    'corniche', 'montée', 'galerie', 'bd', 'bld', 'bvd', 'boul', 'av', 'ave', 'avn', 'imp', 'ch', 'chem', 'rte', 'pl', 'sq', 'crs', 'all', 'prom']);
  // « 12 Allée des Pins » -> « 12 allée des Pins » (seul le premier mot après le numéro)
  function VoieMinuscule(v) {
    if (!String(v).trim()) return v;
    const m = String(v).split(' ');
    for (let i = 0; i < m.length; i++) {
      const w = m[i].replace(/[,.]/g, '').toLowerCase();
      if (w === '' || /^[0-9]/.test(w)) continue;
      if (i > 0 && (w === 'bis' || w === 'ter' || w === 'quater' || /^[a-z]$/.test(w))) continue;
      if (TYPES_VOIE.has(w)) { m[i] = m[i].toLowerCase(); return m.join(' '); }
      return v;
    }
    return v;
  }

  function arrondi2(d) { return Math.floor(d * 100 + 0.5) / 100; }
  function Nombre(v) {
    let x = String(v).replace(/[  ]/g, '').replace(/,/g, '.').replace(/m²/g, '').replace(/m2/g, '');
    if (x === '' || /[^0-9.]/.test(x) || (x.match(/\./g) || []).length > 1) return v;
    const d = arrondi2(parseFloat(x) || 0);
    const ip = Math.floor(d), dec = Math.round((d - ip) * 100);
    return dec === 0 ? String(ip) : ip + ',' + String(dec).padStart(2, '0');
  }
  // « 4,2 x 3,1 », « 12 + 3,5 » -> nombre ; null si ce n'est pas un calcul
  function Calcul(v) {
    let x = String(v).replace(/ /g, ' ').replace(/\t/g, ' ').trim().replace(/ {2,}/g, ' ');
    if (/[0-9.,] [0-9.,]/.test(x)) return null;
    x = x.replace(/ /g, '').toLowerCase().replace(/m²/g, '').replace(/m2/g, '');
    x = x.replace(/×/g, '*').replace(/x/g, '*').replace(/,/g, '.');
    if (x === '' || /[^0-9.*+-]/.test(x) || !/[*+-]/.test(x) || /^[-+*]/.test(x)) return null;
    let s = 0;
    for (let f of x.replace(/-/g, '+-').split('+')) {
      let sg = 1;
      if (f[0] === '-') { sg = -1; f = f.slice(1); }
      if (f === '') return null;
      let p = 1;
      for (const fac of f.split('*')) {
        if (fac === '' || fac === '.' || /[^0-9.]/.test(fac) || (fac.match(/\./g) || []).length > 1) return null;
        p *= parseFloat(fac);
      }
      s += sg * p;
    }
    return s > 0 ? arrondi2(s) : null;
  }
  function Entier(v, coupeDecimales) {
    v = String(v);
    if (coupeDecimales) { v = v.split(',')[0]; v = v.split('.')[0]; }
    const x = v.replace(/[^0-9]/g, '');
    if (!x) return v;
    let r = '';
    for (let i = x.length - 1, n = 1; i >= 0; i--, n++) {
      r = x[i] + r;
      if (n % 3 === 0 && i > 0) r = NBSP + r;
    }
    return r;
  }
  function DateFr(v) {
    const m = String(v).trim().match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2}|\d{4})$/);
    if (!m) return v;
    let [j, mo, a] = [+m[1], +m[2], +m[3]];
    if (a < 100) a += 2000;
    const d = new Date(a, mo - 1, j);
    if (d.getMonth() !== mo - 1 || d.getDate() !== j) return v;
    return String(j).padStart(2, '0') + '/' + String(mo).padStart(2, '0') + '/' + a;
  }
  function Aujourdhui() {
    const d = new Date();
    return String(d.getDate()).padStart(2, '0') + '/' + String(d.getMonth() + 1).padStart(2, '0') + '/' + d.getFullYear();
  }

  // étages en lettres : 1 -> « premier », 8 -> « huitième » (jusqu'à 20, au-delà « 21e »)
  const ORDINAUX = ['', 'premier', 'deuxième', 'troisième', 'quatrième', 'cinquième', 'sixième', 'septième', 'huitième', 'neuvième',
    'dixième', 'onzième', 'douzième', 'treizième', 'quatorzième', 'quinzième', 'seizième', 'dix-septième', 'dix-huitième',
    'dix-neuvième', 'vingtième'];
  function Etage(n) {
    n = parseInt(n, 10);
    if (!(n >= 0)) return '';
    if (n === 0) return 'au rez-de-chaussée';
    return 'au ' + (ORDINAUX[n] || n + 'e') + ' étage';
  }
  // « au troisième étage » -> 3 (0 si ce n'est pas un étage numéroté)
  function NumeroEtage(o) {
    const m = /^au (\S+) étage$/.exec(SansDetail(o));
    return m ? ORDINAUX.indexOf(m[1]) > 0 ? ORDINAUX.indexOf(m[1]) : 0 : 0;
  }
  // « modernes » -> « moderne », « rénovées » -> « rénovée » (adjectifs en -es ; « en bon état », « à rafraîchir » inchangés)
  function Singulier(v) { return String(v).replace(/([A-Za-zÀ-ÿ’'-]*e)s\b/g, '$1'); }
  // choix à compléter par un numéro (« de type », « en duplex de type »)
  function AvecNumero(o) { return / de type$|^de type$/.test(SansDetail(o)); }

  function Formater(k, v) {
    if (k === 'nom du client') return NomClient(v);
    // étage tapé en chiffre (« 8 », « 8e », « 8ème ») ; type d'appartement tapé seul (« 3 », « T3 »)
    if (k === 'étage') { const m = /^\s*(\d{1,2})\s*(e|è|ème|eme|er|ier)?\s*$/i.exec(v); if (m) return Etage(m[1]); }
    if (k === 'type d’appartement') { const m = /^\s*[tf]?\s*(\d)\s*$/i.exec(v); if (m) return 'de type ' + m[1]; }
    if (k.indexOf('surface') >= 0) { const r = Calcul(v); return r !== null ? Nombre(String(r)) : Nombre(v); }
    if (k === 'distance') return Entier(v, true);
    if (k === 'prix bas' || k === 'prix haut') return Entier(v, false);
    if (k.startsWith('date de')) return DateFr(v);
    if (k === 'adresse') return VoieMinuscule(v);
    return v;
  }

  function AideChamp(k) {
    if (k.indexOf('surface') >= 0) return 'En m² (ex. : 142,50), ou un calcul (4,2 x 3,1 ou 12 + 3,5). L’unité est déjà dans le texte.';
    if (k === 'prix bas' || k === 'prix haut') return 'Montant en euros, chiffres seulement (ex. : 650000).';
    if (k === 'distance') return 'En mètres (ex. : 450).';
    if (k.startsWith('date de')) return 'Format jj/mm/aaaa.';
    if (k === 'nom du client') return 'Nom de famille (passé en majuscules automatiquement).';
    if (k === 'adresse') return 'Numéro et rue (ex. : 12 allée des Pins).';
    if (k === 'complément d’adresse') return 'Bâtiment, étage, n° d’appartement (ex. : bât C, 2e étage, appt n°21). Recopié partout.';
    if (k === 'nombre de lots') return 'Nombre total de lots de la copropriété, en chiffres (ex. : 66). Le mot « lots » est déjà dans le texte.';
    if (k === 'nombre de lots de stationnement') return 'En chiffres (ex. : 21). Aucun : « Laisser vide » (ou 0), la fin de la phrase est retirée.';
    if (k.startsWith('nombre de lots ')) return 'En chiffres (ex. : 21). « Laisser vide » retire le détail des lots.';
    if (k === 'nom de la résidence') return 'Nom seul, sans guillemets (ex. : La Frégate). Les guillemets sont ajoutés. Pas de résidence : « Laisser vide ». Recopié partout.';
    if (k.startsWith('année de ')) return 'Année (ex. : 1994).';
    if (k.startsWith('autres')) return 'Texte libre (marques, années, détails…). « Laisser vide » le retire.';
    return '';
  }

  function ValeurParDefaut(k) { return k.startsWith('date de') ? Aujourdhui() : ''; }

  // Phrase de l'avis autour du champ, le champ remplacé par « ______ » (PhraseContexte)
  function PhraseContexte(t, s, e) {
    let a = 0;
    for (let i = s - 1; i >= 0; i--) {
      if (FIN_LIGNE.test(t[i])) { a = i + 1; break; }
      if (t[i] === '.' && t[i + 1] === ' ') { a = i + 2; break; }
    }
    let b = t.length - 1;
    for (let i = e + 1; i < t.length; i++) {
      if (FIN_LIGNE.test(t[i])) { b = i - 1; break; }
      if (t[i] === '.') {
        if (i === t.length - 1 || /[ \r\n\v]/.test(t[i + 1])) { b = i; break; }
      }
    }
    let x = t.slice(a, s) + '\u0001' + t.slice(e + 1, b + 1);
    x = x.replace(/\[[^\]]*\]/g, '…').replace(/[\t \n]/g, ' ').replace(/ {2,}/g, ' ').trim();
    let p = x.indexOf('\u0001');
    if (x.length > 230) {
      if (p > 110) { x = '…' + x.slice(p - 100); p = x.indexOf('\u0001'); }
      if (x.length - p > 120) x = x.slice(0, p + 110) + '…';
    }
    if (x.replace(/[\u0001…\s,.]/g, '').length < 4) return '';
    return x.replace('\u0001', '______');
  }

  // ---------- retirer un champ (« Laisser vide ») ou sa phrase ----------
  // Chaque fonction renvoie les opérations à faire dans l'ordre : {pos, len, txt} sur le texte au moment de l'opération.
  // Le texte attendu après chaque opération se calcule avec Appliquer().
  function Appliquer(t, op) { return t.slice(0, op.pos) + op.txt + t.slice(op.pos + op.len); }

  // Mots qui accompagnent un champ et disparaissent avec lui quand on le laisse vide
  function Connecteurs(k) {
    switch (k) {
      case 'nom de la villa': return [' dénommée «' + NBSP, NBSP + '»'];
      case 'année de construction': return [' construite en ', ''];
      case 'constructeur': return [' par ', ''];
      case 'configuration': case 'qualificatif du quartier': return [' ', ''];
      case 'menuiseries': return [' en ', ''];
      case 'niveau': return ['', ' : '];
      case 'surface du terrain': return [' sur une parcelle de ', NBSP + 'm²'];
      case 'complément d’adresse': return [', ', ''];
      case 'type d’appartement': case 'exposition': case 'vue': return [' ', ''];
      case 'étage': return [', situé ', ''];
      case 'immeuble': return [' dans ', ''];
      case 'nom de la résidence': return [' «' + NBSP, NBSP + '»'];
      case 'année de l’immeuble': return [' datant de ', ''];
      case 'lots de la copropriété': return [' de ', ''];
      case 'nombre de lots': return [' de ', ' lots'];
      case 'nombre de lots d’habitation': return [', dont ', ' lots à usage d’habitation'];
      case 'nombre de lots de stationnement': return [' et ', ' lots à usage de stationnement'];
      default: return ['', ''];
    }
  }

  function PostLots(t, e, k, post) {
    let r = post;
    if (t.substr(e + 1, post.length) !== post) {
      const m = post.replace(' lots', ' lot');
      if (t.substr(e + 1, m.length) === m) r = m;
    }
    if (k === 'nombre de lots de stationnement') return r;
    const fins = ['usage de stationnement', 'usage d’habitation'];
    for (let i = 0; i <= 1; i++) {
      if (k === 'nombre de lots' || i === 0) {
        const f = t.indexOf(fins[i], e + 1);
        const cr = t.slice(e + 1).search(/[\r\n\v]/);
        const crAbs = cr < 0 ? -1 : cr + e + 1;
        if (f >= 0 && f - e < 200 && (crAbs < 0 || crAbs > f)) return t.slice(e + 1, f + fins[i].length);
      }
    }
    return r;
  }

  // bornes [a, b] (incluses) de la phrase qui contient le champ s..e
  function bornesPhrase(t, s, e) {
    let a = 0;
    for (let i = s - 1; i >= 0; i--) {
      const c = t[i];
      if (c === '.' || c === '\t' || FIN_LIGNE.test(c)) { a = i + 1; break; }
    }
    let b = t.length - 1;
    for (let i = e + 1; i < t.length; i++) {
      if (t[i] === '.') { b = i; break; }
      if (FIN_LIGNE.test(t[i])) { b = i - 1; break; }
    }
    return [a, b];
  }

  // Champ d'une liste dans une courte phrase sans autre champ ni réponse déjà posée -> la phrase part avec lui.
  // reponses : textes déjà posés dans cette forme (repère AVIS_CHAMPS), qui remplacent le marquage par la langue du VBA.
  function PhraseDeListe(t, s, e, k, reponses) {
    if (!CleListe(k) || EstPartout(k)) return false;
    if (k === 'niveau' || k === '+ pièce' || k === '+ annexe') return false;
    const [a, b] = bornesPhrase(t, s, e);
    const reste = t.slice(a, s) + t.slice(e + 1, b + 1);
    if (reste.indexOf('[') >= 0 || reste.trim().length > 45) return false;
    // (« Un appartement [vue] comprenant : » : la phrase annonce la liste des pièces, elle reste)
    if (reste.trim().endsWith(':')) return false;
    for (const v of reponses || []) if (v && (t.slice(a, s).indexOf(v) >= 0 || t.slice(e + 1, b + 1).indexOf(v) >= 0)) return false;
    return true;
  }

  // Supprime le paragraphe où a eu lieu une suppression (position pos) s'il ne contient plus que des espaces
  function NettoyerParagraphe(t, pos) {
    if (t.length === 0) return [];
    pos = Math.max(0, Math.min(pos, t.length));
    let ps = 0;
    for (let i = pos - 1; i >= 0; i--) if (t[i] === '\r' || t[i] === '\n') { ps = i + 1; break; }
    let pe = t.length;
    for (let i = pos; i < t.length; i++) if (t[i] === '\r' || t[i] === '\n') { pe = i; break; }
    if (t.slice(ps, pe).replace(/[ \t ]/g, '') !== '') return [];
    if (pe < t.length) return [{ pos: ps, len: pe - ps + 1, txt: '' }];
    if (ps > 0) return [{ pos: ps - 1, len: pe - ps + 1, txt: '' }];
    return [];
  }

  function RetirerPhrase(t, s, e) {
    let [a, b] = bornesPhrase(t, s, e);
    while (a < s && t[a] === ' ') a++;
    if (b < t.length - 1 && t[b + 1] === ' ') b++;
    else if (a > 0 && t[a - 1] === ' ') a--;
    const op = { pos: a, len: b - a + 1, txt: '' };
    return [op].concat(NettoyerParagraphe(Appliquer(t, op), a));
  }

  function RetirerChamp(t, s, e, k, reponses) {
    let [pre, post] = Connecteurs(k);
    if (pre === '' && post === '' && DebutPhrase(t, s) && FinPhrase(t, e) >= 0) return RetirerPhrase(t, s, e);
    if (PhraseDeListe(t, s, e, k, reponses)) return RetirerPhrase(t, s, e);
    let a = s, b = e;
    if (k.startsWith('nombre de lots')) post = PostLots(t, e, k, post);
    if (pre && a - pre.length >= 0 && t.substr(a - pre.length, pre.length) === pre) a -= pre.length;
    if (k === 'nom de la résidence' && a >= 9 && t.substr(a - 9, 9).toLowerCase() === 'résidence') {
      a -= 9;
      if (a >= 2 && t.substr(a - 2, 2) === ', ') a -= 2;
      else if (a >= 1 && t[a - 1] === ' ') a -= 1;
    }
    if (post && t.substr(b + 1, post.length) === post) b += post.length;
    if (pre === '' && post === '' && a > 0) {
      const c = t[b + 1];
      if (t[a - 1] === ' ' && (c === ' ' || c === '.' || c === ',' || c === undefined)) a--;
    }
    const op = { pos: a, len: b - a + 1, txt: '' };
    return [op].concat(NettoyerParagraphe(Appliquer(t, op), a));
  }

  // ---------- poser une réponse ----------
  function EstVilla(v) { v = v.trim().toLowerCase(); return v === 'villa' || /^villa[ s'’]/.test(v); }

  // Opérations pour poser v (déjà formatée) dans le champ s..e. La dernière opération de type « champ » est le remplacement.
  function OperationsPoser(t, s, e, k, v) {
    const ops = [];
    // nom en « Villa … » : le mot « Résidence » devant est de trop
    if (k === 'nom de la résidence' && EstVilla(v)) {
      const a = s - 2;
      if (a >= 10 && t.substr(a, 2) === '«' + NBSP && t.substr(a - 10, 10).toLowerCase() === 'résidence ') {
        ops.push({ pos: a - 10, len: 10, txt: '' });
        t = Appliquer(t, ops[0]); s -= 10; e -= 10;
      }
    }
    if (v.endsWith('.') && t[e + 1] === '.') v = v.slice(0, -1);
    if (DebutPhrase(t, s) && !SansMajuscule(k)) v = Maj1(v);
    const op = { pos: s, len: e - s + 1, txt: v, champ: true };
    ops.push(op);
    t = Appliquer(t, op);
    // « 1 lot » / « 2 lots »
    if (k.startsWith('nombre de lots')) {
      const p = s + v.length, n = parseInt(v, 10);
      if (t.substr(p, 5) === ' lots') { if (n === 1) ops.push({ pos: p + 4, len: 1, txt: '' }); }
      else if (t.substr(p, 4) === ' lot') { if (n !== 1) ops.push({ pos: p + 4, len: 0, txt: 's' }); }
    }
    return { ops, valeur: v };
  }

  // Différence entre deux textes : préfixe et suffixe communs -> {pos, len, txt} qui transforme cur en ancien
  function Difference(cur, ancien) {
    let p = 0;
    while (p < cur.length && p < ancien.length && cur[p] === ancien[p]) p++;
    let q = 0;
    while (q < cur.length - p && q < ancien.length - p && cur[cur.length - 1 - q] === ancien[ancien.length - 1 - q]) q++;
    return { pos: p, len: cur.length - p - q, txt: ancien.slice(p, ancien.length - q) };
  }

  // Ordre des formes : de haut en bas, puis de gauche à droite (même tri par insertion que le VBA)
  function Ordre(formes) {
    const c = [];
    const avant = (a, b) => (Math.abs(a.top - b.top) > 6 ? a.top < b.top : a.left < b.left);
    for (const f of formes) {
      let j = 0;
      for (; j < c.length; j++) if (avant(f, c[j])) break;
      c.splice(j, 0, f);
    }
    return c;
  }


  // ---------- listes de choix (Listes.txt : ChargerListes, Proximite, AvecHabitudes) ----------
  function LireListes(txt) {
    const listes = {}, multi = new Set();
    let cur = null;
    for (let l of String(txt).replace(/^﻿/, '').split(/\r\n|\r|\n/)) {
      l = l.replace(/\t/g, ' ').trim();
      if (!l || l[0] === ';') continue;
      if (l[0] === '[' && l.indexOf(']') > 0) {
        const h = Cle(l.slice(1, l.indexOf(']')));
        cur = listes[h] || (listes[h] = []);
        if (/plusieurs/i.test(l.slice(l.indexOf(']')))) multi.add(h);
      } else if (cur) cur.push(l);
    }
    // (Listes.txt d'avant le 08/11/2026 : la liste du nouveau modèle est fournie)
    if (!listes['cheminée ou poêle']) {
      listes['cheminée ou poêle'] = ['cheminée fonctionnelle', 'cheminée avec insert', 'cheminée à foyer ouvert', 'cheminée au gaz',
        'cheminée suspendue', 'cheminée décorative', 'cheminée non fonctionnelle', 'poêle à granulés', 'poêle à bois'];
      multi.add('cheminée ou poêle');
    }
    return { listes, multi };
  }

  const EstTitre = (o) => o.startsWith('--');
  function SansDetail(o) { const i = o.indexOf('|'); return (i >= 0 ? o.slice(0, i) : o).trim(); }
  function Affiche(o) { return EstTitre(o) ? o.slice(2).trim() : SansDetail(o) + (AvecNumero(o) ? ' …' : ''); }
  function JoinFr(a) { return a.length < 2 ? (a[0] || '') : a.slice(0, -1).join(', ') + ' et ' + a[a.length - 1]; }
  // « toiture refaite en » + 2019 -> « toiture refaite en 2019 » ; sans année -> « toiture refaite »
  function TexteChoix(o, annee) {
    o = SansDetail(o);
    if (!/ en$/.test(o)) return o;
    return annee && String(annee).trim() ? o + ' ' + String(annee).trim() : o.slice(0, -3);
  }
  function AvecAnnee(o) { return / en$/.test(SansDetail(o)); }

  function SansAccent(s) {
    return String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/’/g, "'");
  }
  function Ecart(a, b, maxi) {
    if (Math.abs(a.length - b.length) > maxi) return maxi + 1;
    const d = [];
    for (let i = 0; i <= a.length; i++) { d[i] = [i]; }
    for (let j = 0; j <= b.length; j++) d[0][j] = j;
    for (let i = 1; i <= a.length; i++) {
      for (let j = 1; j <= b.length; j++) {
        const c = a[i - 1] === b[j - 1] ? 0 : 1;
        let m = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + c);
        if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) m = Math.min(m, d[i - 2][j - 2] + 1);
        d[i][j] = m;
      }
    }
    return d[a.length][b.length];
  }
  // 0 identique, 1 commence par, 2 un mot commence par, 3 contient, 4-5 approchant, 9 non
  function Proximite(o, f) {
    o = SansAccent(o); f = SansAccent(f);
    if (o === f) return 0;
    if (o.startsWith(f)) return 1;
    if ((' ' + o.replace(/['-]/g, ' ')).indexOf(' ' + f) >= 0) return 2;
    if (o.indexOf(f) >= 0) return 3;
    if (f.length < 4) return 9;
    const tol = f.length >= 7 ? 2 : 1;
    for (let p = 0; p < o.length; p++) {
      if (p > 0 && !/[ '-]/.test(o[p - 1])) continue;
      for (let L = f.length - 1; L <= f.length + 1; L++) {
        if (p + L > o.length && L !== f.length - 1) continue;
        if (Ecart(o.substr(p, L), f, tol) <= tol) return p === 0 ? 4 : 5;
      }
    }
    return 9;
  }
  // Choix montrés pour un texte tapé : les plus proches en premier, sans intertitres ni doublons
  function Filtrer(opts, filtre) {
    filtre = String(filtre || '').trim();
    if (!filtre) return opts.slice();
    const r = [], vus = new Set();
    const sc = opts.map((o) => (EstTitre(o) ? 9 : Proximite(SansDetail(o), filtre)));
    for (let rang = 0; rang <= 5; rang++) {
      opts.forEach((o, i) => {
        if (sc[i] !== rang || vus.has(o)) return;
        vus.add(o); r.push(o);
      });
    }
    return r;
  }
  // Choix habituels : les 5 plus pris (au moins 2 fois), remontés en tête des listes de 7 choix et plus,
  // une seule fois (retirés de leur place plus bas). -> { opts, habit : les choix remontés }
  function AvecHabitudes(opts, compte) {
    if (!opts || opts.length < 6) return { opts: opts || [], habit: new Set() };
    const h = opts.filter((o) => !EstTitre(o) && (compte(SansDetail(o)) || 0) >= 2)
      .map((o, i) => ({ o, n: compte(SansDetail(o)), i }))
      .sort((a, b) => b.n - a.n || a.i - b.i).slice(0, 5).map((x) => x.o);
    const habit = new Set(h);
    // (un intertitre resté sans choix dessous disparaît)
    const reste = opts.filter((o) => !habit.has(o));
    const net = reste.filter((o, i) => !EstTitre(o) || (i + 1 < reste.length && !EstTitre(reste[i + 1])));
    return { opts: h.concat(net), habit };
  }
  // « des commerces, des plages et du port » -> lieux pour les lignes « Distance [repère] » (sans les « commodités »)
  function ReperesDe(v) {
    return String(v || '').split(/,\s*|\s+et\s+/).map((x) => x.trim().replace(/\.$/, ''))
      .filter((x) => x && !/commodit/i.test(x));
  }
  // Conseiller de la liste : « Nom | téléphone | email | H ou F »
  function Conseiller(opts, nom) {
    for (const o of opts || []) {
      const p = (o + '|||').split('|').map((x) => x.trim());
      if (Cle(p[0]) === Cle(nom)) return { nom: p[0], tel: p[1], mail: p[2], sexe: p[3].toUpperCase() };
    }
    return null;
  }

  // « Distance de la plage : [distance] m » -> « Distance de la plage » ; sinon le libellé habituel
  function LibelleDe(t, s, lab) {
    if (Cle(lab) === 'distance') {
      const m = /Distance\s+([^\r\n\v\u000b:]+?)\s*:\s*$/.exec(String(t || '').slice(0, s));
      if (m && m[1].indexOf('[') < 0) return 'Distance ' + m[1].split(NBSP).join(' ').trim();
    }
    return LibelleChamp(lab);
  }

  // ---------- réponses déjà écrites dans un texte (pour rouvrir l'outil dessus) ----------
  // ordre des champs dans les modèles : deux réponses identiques (« bon état ») sont rendues chacune à son champ
  const ORDRE = ['conseiller', 'téléphone du conseiller', 'civilité', 'nom du client', 'adresse', 'nom de la résidence', 'complément d’adresse',
    'code postal et ville', 'date de l’échange', 'email du conseiller',
    'type de bien', 'nom de la villa', 'année de construction', 'constructeur', 'type d’appartement', 'étage', 'immeuble', 'année de l’immeuble',
    'nombre de lots', 'nombre de lots d’habitation', 'nombre de lots de stationnement', 'surface habitable', 'surface du terrain',
    'configuration', 'exposition', 'vue',
    'niveau des prestations', 'menuiseries', 'vitrage', 'volets', 'chauffage', 'isolation', 'sols', 'cuisine', 'type de pièces d’eau',
    'pièces d’eau', 'cheminée ou poêle', 'piscine', 'équipements', 'équipements de la résidence', 'autres prestations',
    'état général', 'travaux récents', 'état de la couverture', 'état des façades', 'peintures', 'état des peintures',
    'état des parties communes', 'état des menuiseries', 'autres précisions sur l’état',
    'qualificatif du quartier', 'quartier', 'à proximité', 'autres précisions sur l’environnement',
    'prix bas', 'prix haut', 'date de l’avis'];
  const PARTOUT_LIBRE = new Set(['villa ou maison']);   // (répété à plusieurs endroits du même texte)
  const estLettre = (c) => !!c && /[0-9A-Za-zÀ-ÖØ-öø-ÿŒœ]/.test(c);
  function trouverMot(t, v, de) {
    let i = t.indexOf(v, de);
    while (i >= 0) {
      if (!(estLettre(v[0]) && estLettre(t[i - 1])) && !(estLettre(v[v.length - 1]) && estLettre(t[i + v.length]))) return i;
      i = t.indexOf(v, i + 1);
    }
    return -1;
  }
  // entrees : [[champ, libellé, texte posé]] -> [{k, lab, v, s, e}] dans l'ordre du texte (e : dernier caractère)
  function Reponses(t, entrees) {
    const r = [];
    if (!t) return r;
    const parCle = new Map();
    for (const [k, lab, v] of entrees || []) if (k && v) { if (!parCle.has(k)) parCle.set(k, []); parCle.get(k).push({ k, lab: lab || k, v }); }
    let pos = 0;
    for (const k of ORDRE) {
      let mieux = null;
      for (const x of parCle.get(k) || []) {
        const i = trouverMot(t, x.v, pos);
        if (i >= 0 && (!mieux || i < mieux.s || (i === mieux.s && x.v.length > mieux.v.length))) mieux = { ...x, s: i, e: i + x.v.length - 1 };
      }
      if (mieux) { r.push(mieux); pos = mieux.e + 1; }
    }
    for (const k of PARTOUT_LIBRE) for (const x of parCle.get(k) || []) {
      for (let i = trouverMot(t, x.v, 0); i >= 0; i = trouverMot(t, x.v, i + 1))
        if (/(^|\s)(la|une) $/i.test(t.slice(Math.max(0, i - 5), i)) && !r.some((y) => i <= y.e && i + x.v.length > y.s)) r.push({ ...x, s: i, e: i + x.v.length - 1 });
    }
    // distances : lues dans leur ligne (« Distance de la plage : 450 m »)
    const re = /Distance ([^\r\n\v\u000b:\[]+?) : ([0-9][0-9 \u00a0\u202f]*?)(?=[ \u00a0]*m\b)/g;
    let m;
    while ((m = re.exec(t))) { const s = m.index + m[0].length - m[2].length; r.push({ k: 'distance', lab: 'distance', v: m[2], s, e: s + m[2].length - 1 }); }
    return r.sort((a, b) => a.s - b.s);
  }
  // réponse la plus proche d'une position du texte (dedans, sinon dans la même phrase, sinon la plus proche)
  function PlusProche(items, t, pos) {
    const d = (x) => (pos >= x.s && pos <= x.e + 1 ? 0 : pos < x.s ? x.s - pos : pos - x.e);
    const [a, b] = bornesPhrase(t, Math.min(pos, t.length - 1), Math.min(pos, t.length - 1) - 1);
    const dedans = items.filter((x) => x.s >= a && x.e <= b + 1);
    return (dedans.length ? dedans : items).slice().sort((x, y) => d(x) - d(y))[0] || null;
  }
  // Lignes « Distance … » après un changement de « à proximité » : un lieu gardé garde sa distance,
  // un lieu retiré perd sa ligne, un lieu ajouté reçoit une ligne à remplir. -> nouveau texte
  function AjusterDistances(t, lieux) {
    const sep = (/[\r\n]/.exec(t) || ['\r'])[0], l = t.split(sep);
    const est = (x) => /^\s*Distance .+ : .*m\s*$/.test(x.split(NBSP).join(' '));
    const i = l.findIndex(est);
    if (i < 0) return t;
    let j = i; while (j + 1 < l.length && est(l[j + 1])) j++;
    const vieux = l.slice(i, j + 1);
    const net = lieux.map((x) => vieux.find((y) => y.split(NBSP).join(' ').indexOf('Distance ' + x + ' :') >= 0) || `Distance ${x} : [distance] m`);
    if (!net.length) return t;
    return l.slice(0, i).concat(net, l.slice(j + 1)).join(sep);
  }

  const SEP_E = '␞', SEP_C = '␟';

  const T = { NBSP, Cle, ChercherChamp, Champs, Maj1, LibelleChamp, DebutPhrase, FinPhrase, CleListe, EstPartout, SansMajuscule,
    MEMOIRE, NOMS_MEMOIRE, NomClient, VoieMinuscule, Nombre, Calcul, Entier, DateFr, Aujourdhui, Formater, AideChamp,
    ValeurParDefaut, PhraseContexte, Appliquer, Connecteurs, PhraseDeListe, NettoyerParagraphe, RetirerPhrase, RetirerChamp,
    OperationsPoser, Difference, Ordre, SEP_E, SEP_C,
    LireListes, EstTitre, SansDetail, Affiche, JoinFr, TexteChoix, AvecAnnee, Proximite, Filtrer, AvecHabitudes, Conseiller, ReperesDe,
    Etage, NumeroEtage, AvecNumero, Singulier, SansAccent, LibelleDe, Reponses, PlusProche, AjusterDistances };
  if (typeof module !== 'undefined' && module.exports) module.exports = T;
  else racine.Texte = T;
})(this);
