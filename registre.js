/* Avis Sélika — registre des copropriétés du Bassin, refait par le panneau lui-même chaque mois.
   Même travail que _sources/coproprietes/rnic_mac.py (et rnic.ps1 + rnic_fichier.ps1 sous Windows) : télécharge le
   Registre national d'immatriculation des copropriétés (ANAH, data.gouv.fr, Licence Ouverte) des 4 communes, nettoie les
   noms et les adresses, confirme les adresses par la Base Adresse Nationale (géocodage en lot), et rend le texte du
   fichier « Coproprietes du Bassin.txt ». Données publiques ; rien de privé ici. */
(function (racine) {
  'use strict';
  const RID = '3ea8e2c3-0038-464a-b17e-cd5c91f65ce2';
  const Q = '\u2019';

  // ---------- casse (comme TextInfo.ToTitleCase de .NET) ----------
  function titre(s) {
    s = s.toLowerCase(); let r = '', avant = ' ';
    for (const ch of s) { r += (/\p{L}/u.test(ch) && !(/\p{L}/u.test(avant) || avant === "'" || avant === Q)) ? ch.toUpperCase() : ch; avant = ch; }
    return r;
  }
  const maj1 = s => s.slice(0, 1).toUpperCase() + s.slice(1);
  function rogner(s, cars) { let a = 0, b = s.length; while (a < b && cars.includes(s[a])) a++; while (b > a && cars.includes(s[b - 1])) b--; return s.slice(a, b); }

  const ACC = { residence:'résidence', residences:'résidences', ocean:'océan', oceane:'océane', oceanes:'océanes', oceanide:'océanide', hesperides:'hespérides',
    ete:'été', eden:'éden', helios:'hélios', elysee:'élysée', elysees:'élysées', regence:'régence', 'frégate':'frégate', fregate:'frégate', goelette:'goélette', goelettes:'goélettes',
    etoile:'étoile', etoiles:'étoiles', ecume:'écume', ecrin:'écrin', emeraude:'émeraude', medicis:'médicis', pres:'prés', pre:'pré', foret:'forêt', forets:'forêts',
    chene:'chêne', chenes:'chênes', plein:'plein', mediterranee:'méditerranée', riviera:'riviera', beausejour:'beauséjour', sejour:'séjour', eolia:'éolia', alienor:'aliénor',
    'cyprès':'cyprès', cypres:'cyprès', galeries:'galeries', cote:'côte', cotes:'côtes', jetee:'jetée', marees:'marées', maree:'marée', ile:'île', iles:'îles',
    hotel:'hôtel', chateau:'château', theatre:'théâtre', eglise:'église', general:'général', marechal:'maréchal', perliere:'perlière', perlieres:'perlières',
    preludes:'préludes', prelude:'prélude', bruyeres:'bruyères', bruyere:'bruyère', lumieres:'lumières', lumiere:'lumière', tchanquees:'tchanquées', dunes:'dunes',
    genets:'genêts', pinede:'pinède', pinedes:'pinèdes', gueriniere:'guérinière', cle:'clé', creche:'crèche', phare:'phare', eole:'éole', aerium:'aérium',
    meridien:'méridien', zephyr:'zéphyr', zephir:'zéphir', epis:'épis', ecluse:'écluse', reve:'rêve', reves:'rêves', derive:'dérive', sirenes:'sirènes', sirene:'sirène',
    allees:'allées', azalees:'azalées', bateliere:'batelière', belvedere:'belvédère', bougainvillees:'bougainvillées', canopee:'canopée', chaumiere:'chaumière', colisee:'colisée',
    croisiere:'croisière', ebene:'ébène', ecureuils:'écureuils', eglantine:'églantine', emeraudes:'émeraudes', epoque:'époque', erables:'érables', etiers:'étiers', eugenie:'eugénie',
    exupery:'exupéry', fagotiere:'fagotière', felix:'félix', forestiere:'forestière', helianthes:'hélianthes', heliodore:'héliodore', mariniere:'marinière', moliere:'molière',
    orchidee:'orchidée', orchidees:'orchidées', oree:'orée', pecherie:'pêcherie', pecheries:'pêcheries', pecheur:'pêcheur', pecheurs:'pêcheurs', pere:'père', ronciere:'roncière',
    tchanquee:'tchanquée', vallee:'vallée', carre:'carré', veronese:'véronèse', thetis:'thétis', senioriales:'sénioriales', nereides:'néréides', regates:'régates', edouard:'édouard', cedre:'cèdre', cedres:'cèdres', sales:'salés' };
  const acc = m => Object.prototype.hasOwnProperty.call(ACC, m) ? ACC[m] : m;
  const PETITS = ['de', 'du', 'des', 'la', 'le', 'les', 'et', 'à', 'a', 'au', 'aux', 'en', 'sur', 'sous', 'dans', 'par', 'd', 'l'];
  const VOIES = '(r|rue|av|ave|avenue|bd|bld|bvd|boulevard|crs|cours|cour|all|all[ée]e|all[ée]es|pl|place|imp|impasse|che|chemin|qu|quai|rte|route)';

  function Nettoyer(n) {
    n = rogner(n.replace(/\s+/g, ' ').trim(), ',. ');
    n = n.replace(/\s*\bms\s*\d{3,}\b/gi, '').trim();
    for (let k = 0; k < 3; k++) {
      n = n.replace(/^(synd(ic|icat)?\.? (des |de )?copropri[ée]taires?|syndicat|s\.?d\.?c\.?|r\.?c\.?e\.?|copropri[ée]t[ée]|copro|asl|immeuble|r[ée]sidence|r[ée]s\.|ensemble immobilier|syndic)(?=\W|$)[\s\-:]*/i, '');
      n = n.replace(new RegExp("^(du|de la|de l['" + Q + "]|des|de)\\s+(?=(r[ée]sidence|immeuble|\\d))", 'i'), '');
      n = rogner(n, ' -:"«»,');
    }
    if (n === '') return '';
    n = n.replace(/^(\(\d+\)|c\d{3,}|co ?propri[ée]t[ée]s?|cpropri[ée]t[ée]|(les )?copropri[ée]taires( r[ée]s)?( du| de la| des| de)?|sdt( des)?( copropri[ée]taires)?|coop\.?( de copropri[ée]t[ée])?|des copro|de copropri[ée]t[ée]|rsidence|residene|res(?=\s)|sdc|sccv|sci|s c)[\s\-:]+/i, '');
    n = n.replace(/^(sdc|r[ée]sidence|res)[\s\-:]+/i, '');
    n = n.replace(/^(du|des|de la|de l.)\s+/i, '');
    if (/^(arcachon|la teste( de buch)?|gujan( mestras)?|le teich)[\s,]*\d/i.test(n)) return '';
    if (/^(sci|sccv|lot|lots)\b/i.test(n)) return '';
    let m = /^(.*?)\s*\((les|la|le)\)\s*$/i.exec(n);
    if (m) n = titre(m[2].toLowerCase()) + ' ' + m[1];
    n = n.replace(/\s*[-,(]?\s*\b(b[aâ]t(iment)?s?|fa[cç]ade)\b.*$/i, '');
    n = n.replace(new RegExp('\\s*[-,]?\\s*\\b\\d+\\s*(bis|ter|b|t)?\\s*,?\\s*' + VOIES + '\\b.*$', 'i'), '');
    n = rogner(n, ' -,');
    if (/^(\d+[a-z]?|r|rue|av|ave|avenue|bd|bld|bvd|boulevard|crs|cours|all|all[ée]e|pl|place|imp|impasse|che|chemin|qu|quai|rte|route|passage)\b/i.test(n)) return '';
    if (/^(arcachon|la teste( de buch)?|gujan( mestras)?|le teich|pyla|la hume)\W*$/i.test(n) || n.length < 2) return '';
    if (/^\d+\s*(bis|ter|b|t)?\s*((et|\/|-|à)\s*\d+\s*)?[\s,]*(r|rue|av|ave|avenue|bd|boulevard|crs|cours|all|allée|allee|pl|place|imp|impasse|che|chemin|qu|quai|rte|route|sq|square|pass|passage|lieu-dit)\b/i.test(n)) return '';
    if (/^(arcachon|la teste|gujan|le teich|pyla)\W*$/i.test(n)) return '';
    const tout = n === n.toUpperCase() || n === n.toLowerCase();
    if (!tout) {
      n = n.split(' ').map(w => (w.length >= 3 && w === w.toUpperCase() && /[A-Z]/.test(w) && !/^(II|III|IV|VI|VII)$/i.test(w)) ? titre(w.toLowerCase()) : w).join(' ');
      n = n.split(' ').map(w => { const l = w.toLowerCase(); if (acc(l) !== l) { let r = acc(l); if (/^[A-Z]/.test(w)) r = maj1(r); return r; } return w; }).join(' ');
    } else {
      const mots = n.toLowerCase().split(' ');
      for (let i = 0; i < mots.length; i++) {
        let w = mots[i];
        const a = new RegExp("^([ld])['" + Q + "](.+)$").exec(w);
        if (a) { mots[i] = a[1] + Q + titre(acc(a[2])); if (i === 0) mots[i] = maj1(mots[i]); continue; }
        w = acc(w);
        mots[i] = (i > 0 && PETITS.includes(w)) ? w : w.split('-').filter(Boolean).map(titre).join('-');
      }
      n = mots.join(' ').replace(/\bIii\b/g, 'III').replace(/\bIi\b/g, 'II').replace(/\bIv\b/g, 'IV');
    }
    n = n.replace(/(?:(?<=\s)|^)([dlDL]) (?=[AEIOUYÉÈÊÎÔaeiouyéèêîôHh])/g, '$1' + Q);
    n = n.replace(/\s+/g, ' ').trim();
    n = n.replace(/(?<=\s)[a-z](?=\s|$)/g, c => c.toUpperCase());
    return maj1(n).replace(/'/g, Q);
  }

  function Adresses(r) {
    const l = [];
    for (let a of [r.numero_voie_adresse, r.adresse_complementaire_1, r.adresse_complementaire_2, r.adresse_complementaire_3]) {
      if (!a) continue;
      a = a.replace(/\s+/g, ' ').trim();
      const p = /\d/.exec(a);
      if (!p) continue;
      a = a.slice(p.index);
      a = rogner(a.replace(/,?\s*\d{5}\b.*$/, ''), ' ,');
      a = rogner(a.replace(/[\s,]+(arcachon|la teste[- ]de[- ]buch|gujan[- ]mestras|le teich|pyla[- ]sur[- ]mer|cazaux)$/i, ''), ' ,');
      const m = /^(\d+)\s*(?:\/|-|à|au|et)\s*(\d+)\s+(.*)$/i.exec(a);
      if (m) {
        const x = +m[1], y = +m[2], rue = m[3];
        if (y > x && y - x <= 12) { for (let k = x; k <= y; k += 2) l.push(k + ' ' + rue); } else { l.push(x + ' ' + rue, y + ' ' + rue); }
      } else if (/^\d+\s*(bis|ter|b|t)?\s*\D{3,}/i.test(a)) l.push(a);
    }
    return [...new Set(l)];
  }

  const TITRES = ['general', 'gal', 'gen', 'gl', 'marechal', 'mal', 'docteur', 'dr', 'president', 'pdt', 'capitaine', 'cne', 'commandant', 'cdt', 'colonel', 'col', 'lieutenant', 'amiral', 'abbe', 'professeur', 'mgr', 'monseigneur'];
  const ABREV = { bd:'boulevard', bld:'boulevard', boul:'boulevard', bvd:'boulevard', av:'avenue', ave:'avenue', avn:'avenue', st:'saint', ste:'sainte', crs:'cours', pl:'place', imp:'impasse',
    che:'chemin', ch:'chemin', chem:'chemin', r:'rue', all:'allee', prom:'promenade', qu:'quai', rte:'route', sq:'square', pass:'passage', res:'residence' };
  function Cle(a) {
    let t = a.toLowerCase().replace(/\u00a0/g, ' ').normalize('NFD').replace(/\p{Mn}/gu, '');
    t = t.replace(/[^a-z0-9]/g, ' ').replace(/(\d)(?=[a-z])/g, '$1 ');
    let num = '', suf = ''; const r = [];
    for (let w of t.split(' ').filter(Boolean)) {
      if (!num && !r.length && /^\d/.test(w)) { num = w; continue; }
      if (num && !suf && !r.length && ['bis', 'b', 'ter', 't', 'quater', 'q'].includes(w)) { suf = w[0]; continue; }
      if (['de', 'du', 'des', 'la', 'le', 'les', 'l', 'd', 'a', 'au', 'aux', 'et'].includes(w) || TITRES.includes(w)) continue;
      if (Object.prototype.hasOwnProperty.call(ABREV, w)) w = ABREV[w];
      if (w.length > 3 && /[sx]$/.test(w)) w = w.slice(0, -1);
      r.push(w);
    }
    if (!num || !r.length) return '';
    return num + suf + ' ' + r.join(' ');
  }

  const JOLIS = { bd:'Boulevard', av:'Avenue', r:'Rue', crs:'Cours', pl:'Place', imp:'Impasse', che:'Chemin', all:'Allée', allee:'Allée', prom:'Promenade', qu:'Quai', rte:'Route', sq:'Square', pass:'Passage', st:'Saint', ste:'Sainte', gal:'Général', general:'Général', mal:'Maréchal', marechal:'Maréchal', dr:'Docteur' };
  function Jolie(a) {
    return a.toLowerCase().split(' ').map((w, i) => {
      if (Object.prototype.hasOwnProperty.call(JOLIS, w)) return JOLIS[w];
      if (i > 0 && PETITS.includes(w)) return w;
      const x = /^([ld])'(.+)$/.exec(w);
      if (x) return x[1] + Q + titre(x[2]);
      if (!/^\d/.test(w)) return w.split('-').map(titre).join('-');
      return w;
    }).join(' ');
  }

  const COMMUNES = { '33009': 'Arcachon', '33529': 'La Teste-de-Buch', '33199': 'Gujan-Mestras', '33527': 'Le Teich' };
  // adresses reconnues fausses (code INSEE | adresse) ; 50 bd Deganne = lycée Saint-Elme, déclaré par erreur pour le Zéphyr (48 ter)
  const IGNORER = ['33009|50 bd Deganne'];
  // noms corrigés par l'agence (code INSEE | nom après nettoyage = vrai nom) ; 12/11/2026 : 21 bd du Général Leclerc = « Le Consul »
  const RENOMMER = { '33009|Consul': 'Le Consul' };
  const IGN = new Set(IGNORER.map(x => { const i = x.indexOf('|'); return x.slice(0, i) + '|' + Cle(x.slice(i + 1)); }));
  function dist(a1, o1, a2, o2) { const k = Math.PI / 180, x = (o2 - o1) * k * Math.cos(a1 * k), y = (a2 - a1) * k; return Math.trunc(6371000 * Math.sqrt(x * x + y * y)); }
  const nb = v => v ? parseFloat(String(v).replace(',', '.')) : null;
  function periode(p) {
    p = p.replace(/_/g, ' ')
      .replace(/^de (\d{4}) a (\d{4})$/i, 'de $1 à $2').replace(/^avant (\d{4})$/i, 'avant $1').replace(/^apres (\d{4})$/i, 'après $1')
      .replace(/^De /i, 'de ').replace(/^Avant/i, 'avant').replace(/^À compter de/i, 'à partir de');
    return p.toLowerCase() === 'inconnue' ? '' : p;
  }
  function memeRue(a, b) {
    if (!a || !b) return false; if (a === b) return true;
    if (a.length > b.length) [a, b] = [b, a];
    const m = a.split(' '); if (m.length < 2) return false;
    return m.every(w => (' ' + b + ' ').includes(' ' + w + ' '));
  }
  // CSV (virgules, guillemets) -> objets
  function lireCsv(t) {
    const lignes = []; let champ = '', ligne = [], g = false;
    for (let i = 0; i < t.length; i++) {
      const c = t[i];
      if (g) { if (c === '"') { if (t[i + 1] === '"') { champ += '"'; i++; } else g = false; } else champ += c; }
      else if (c === '"') g = true;
      else if (c === ',') { ligne.push(champ); champ = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && t[i + 1] === '\n') i++; ligne.push(champ); champ = ''; lignes.push(ligne); ligne = []; }
      else champ += c;
    }
    if (champ || ligne.length) { ligne.push(champ); lignes.push(ligne); }
    const tete = (lignes.shift() || []).map(x => x.replace(/^\uFEFF/, ''));
    return lignes.filter(l => l.length > 1).map(l => Object.fromEntries(tete.map((k, i) => [k, l[i] || ''])));
  }
  const ch = v => (v === null || v === undefined) ? '' : (v === true ? 'True' : v === false ? 'False' : String(v));

  async function Telecharger(f) {
    const tout = [];
    for (const c of ['33009', '33529', '33199', '33527']) {
      let url = `https://tabular-api.data.gouv.fr/api/resources/${RID}/data/?commune__exact=${c}&page_size=200`;
      while (url) {
        const r = await f(url); if (!r.ok) throw new Error('registre : HTTP ' + r.status);
        const x = await r.json();
        for (const d of x.data) { const o = {}; for (const k in d) o[k] = ch(d[k]); tout.push(o); }
        url = x.links && x.links.next;
      }
    }
    return tout;
  }

  // Lignes du fichier, d'après les fiches du registre ; geocoder(csv) -> texte CSV du géocodage en lot de la BAN
  async function Fabriquer(d, geocoder, aujourdhui) {
    let lignes = [];
    const tri = d.map((r, i) => [r, i]).sort((a, b) => ((a[0].syndicat_principal_ou_secondaire !== 'True') - (b[0].syndicat_principal_ou_secondaire !== 'True'))
      || ((parseInt(b[0].nombre_total_lots, 10) || 0) - (parseInt(a[0].nombre_total_lots, 10) || 0)) || (a[1] - b[1])).map(x => x[0]);
    for (const r of tri) {
      let nom = Nettoyer(r.nom_usage_copropriete);
      const cn = r.commune + '|' + nom; if (Object.prototype.hasOwnProperty.call(RENOMMER, cn)) nom = RENOMMER[cn];
      const per = periode(r.periode_construction), reg = r.date_reglement_copropriete.slice(0, 4);
      let j = 0; const vus = new Set();
      for (const a of Adresses(r)) {
        const k = Cle(a);
        if (k && vus.has(k)) { j++; continue; }
        vus.add(k);
        const cpr = r.code_postal_adresse || ({ '33009': '33120', '33199': '33470', '33527': '33470' }[r.commune] || '');
        lignes.push({ cp: cpr, adr: a, cle: k, v: [nom, r.nombre_total_lots, r.nombre_lots_habitation, r.nombre_lots_stationnement, per, reg],
          commune: COMMUNES[r.commune] || '', insee: r.commune, lat: nb(r.latitude), lon: nb(r.longitude), imm: r.numero_immatriculation,
          compl: (j > 0 || !r.numero_voie_adresse), ban: null, cpBan: null, blat: null, blon: null, loin: false });
        j++;
      }
    }
    lignes = lignes.filter(l => !l.compl).concat(lignes.filter(l => l.compl));
    const ent = 'id,adresse,citycode,lat,lon\n' + lignes.map((l, i) => `${i},"${l.adr.replace(/"/g, '')}",${l.insee},${l.lat ? l.lat : ''},${l.lon ? l.lon : ''}`).join('\n') + '\n';
    const res = lireCsv(await geocoder(ent));
    for (const b of res) {
      const l = lignes[+b.id]; if (!l) continue;
      let kb = Cle(b.result_name || '');
      if (b.result_type !== 'housenumber' || b.result_citycode !== l.insee || !kb || !l.cle) continue;
      const bl = parseFloat(b.latitude), bo = parseFloat(b.longitude);
      const dr = l.lat ? dist(l.lat, l.lon, bl, bo) : -1;
      if (kb !== l.cle) {
        const nb_ = kb.split(' '), nl = l.cle.split(' ');
        const rb = nb_.slice(1).join(' '), rl = nl.slice(1).join(' ');
        if (nb_[0] !== nl[0] || !memeRue(rb, rl) || dr < 0 || dr > 150) continue;
        l.cle = kb;
      }
      if (dr > 600) { l.loin = true; continue; }
      Object.assign(l, { ban: b.result_name, cpBan: b.result_postcode, blat: bl, blon: bo });
    }
    const reperes = {};
    for (const l of lignes) {
      if (!l.ban) continue;
      if (!l.compl || (l.lat && dist(l.lat, l.lon, l.blat, l.blon) <= 120)) (reperes[l.imm] = reperes[l.imm] || []).push(l);
    }
    lignes = lignes.filter(l => {
      if (IGN.has(l.insee + '|' + l.cle)) return false;
      if (l.compl && l.loin) return false;
      if (l.compl && l.ban && l.lat) {
        const dr = dist(l.lat, l.lon, l.blat, l.blon); let dp = -1;
        for (const p of (reperes[l.imm] || [])) if (p !== l) { const x = dist(p.blat, p.blon, l.blat, l.blon); if (dp < 0 || x < dp) dp = x; }
        if (dr > 120 && (dp < 0 || dp > 120)) return false;
      }
      return true;
    });
    const rues = {};
    for (const l of lignes) if (l.ban && l.cle) { const m = /^\S+\s+(.*)$/.exec(l.ban); if (m) rues[l.insee + '|' + l.cle.split(' ').slice(1).join(' ')] = m[1]; }
    const sortie = lignes.map(l => {
      let a = l.ban, cp = l.cp;
      if (a) { cp = l.cpBan; if (!/[A-Z]/.test(a)) a = Jolie(a); }
      else {
        const m = /^(\d+\s*(?:bis|ter|quater|[a-z])?)\b\s*(.*)$/i.exec(l.adr);
        const rue = l.cle ? rues[l.insee + '|' + l.cle.split(' ').slice(1).join(' ')] : null;
        a = (rue && m) ? m[1].replace(/\s+/g, '').toLowerCase() + ' ' + rue : Jolie(l.adr);
      }
      return [cp, a.replace(/'/g, Q)].concat(l.v, [l.commune]).join(' | ');
    });
    const j2 = n => String(n).padStart(2, '0'), t = aujourdhui || new Date();
    const tete = [`; Registre national d'immatriculation des copropriétés (ANAH, data.gouv.fr, Licence Ouverte), extrait du ${j2(t.getDate())}/${j2(t.getMonth() + 1)}/${t.getFullYear()}.`,
      '; Arcachon, La Teste-de-Buch (Pyla, Cazaux), Gujan-Mestras, Le Teich. Fichier remplacé à chaque installation : corrections dans Listes.txt, [résidences connues].',
      "; code postal | numéro et rue | nom d'usage | lots | lots d'habitation | lots de stationnement | période de construction | année du règlement de copropriété | commune"];
    return tete.concat(sortie).join('\r\n') + '\r\n';
  }

  // Le registre complet, refait d'après internet -> texte du fichier (ou une erreur)
  async function Construire(f) {
    f = f || ((u, o) => fetch(u, o));
    const d = await Telecharger(f);
    if (d.length < 1000) throw new Error(`registre incomplet (${d.length} copropriétés)`);
    return Fabriquer(d, async csv => {
      const fd = new FormData();
      fd.append('data', new Blob([csv], { type: 'text/csv' }), 'adresses.csv');
      for (const [k, v] of [['columns', 'adresse'], ['citycode', 'citycode'], ['lat', 'lat'], ['lon', 'lon'], ['indexes', 'address']]) fd.append(k, v);
      const r = await f('https://data.geopf.fr/geocodage/search/csv', { method: 'POST', body: fd });
      if (!r.ok) throw new Error('géocodage : HTTP ' + r.status);
      return r.text();
    });
  }
  // date d'extraction écrite dans l'en-tête du fichier -> Date, ou null
  function DateExtrait(txt) {
    const m = /extrait du (\d{2})\/(\d{2})\/(\d{4})/.exec(String(txt).slice(0, 400));
    return m ? new Date(+m[3], +m[2] - 1, +m[1]) : null;
  }

  const api = { Construire, Fabriquer, Telecharger, DateExtrait, Nettoyer, Cle };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else racine.Registre = api;
})(typeof window !== 'undefined' ? window : this);
