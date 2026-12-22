/* Avis Sélika — relecture avant envoi : informations clés et points à revoir (Relecture, Verifier, ControlesPieces d'Avis.bas).
   Fonctions pures : le panneau leur passe les textes de l'avis (dans l'ordre de lecture) et ses repères. */
(function (racine) {
  'use strict';
  const NBSP = ' ';
  const FIN = /[\r\n\v\u000b]/;
  const M2 = 'm²';
  const net = (s) => String(s || '').split(NBSP).join(' ').replace(/[\t\u000b]/g, ' ').replace(/ {2,}/g, ' ').trim();
  // « 1 250 000 » / « 12,5 » -> nombre (NaN si vide)
  const num = (s) => { const x = String(s || '').replace(/[\s  €]/g, '').replace(',', '.').replace(/m²$/, ''); return x === '' ? NaN : Number(x); };
  const fr = (n) => (Math.round(n * 100) / 100).toLocaleString('fr-FR', { maximumFractionDigits: 2 }).replace(/ /g, NBSP);
  const champ = /\[[^\]]+\]/;

  // textes = [{page, text, cle}]
  function ParagrapheAvec(textes, x) {
    if (!x) return null;
    const lx = x.toLowerCase();
    for (const f of textes) {
      if (!f.text) continue;
      for (const p of f.text.split(FIN)) if (p.toLowerCase().indexOf(lx) >= 0) return { t: net(p), page: f.page, cle: f.cle };
    }
    return null;
  }
  function ParagrapheApres(textes, x) {
    for (const f of textes) {
      if (!f.text || f.text.indexOf(x) < 0) continue;
      const ps = f.text.split(FIN);
      const i = ps.findIndex((p) => p.indexOf(x) >= 0);
      for (let j = i + 1; j < ps.length; j++) if (net(ps[j])) return { t: net(ps[j]), page: f.page, cle: f.cle };
    }
    return null;
  }
  const EstLigneAnnexes = (l) => /^annexes/i.test(net(l)) || /^B \//.test(net(l));

  // lignes de pièces (après « comprenant : », avant les annexes) : [{nom}] et somme des surfaces habitables
  function LignesPieces(textes) {
    const pieces = [];
    let total = 0, annexes = 0, ou = null;
    for (const f of textes) {
      const t = f.text || '';
      const a = t.indexOf('comprenant :');
      if (a < 0) continue;
      ou = ou || { page: f.page, cle: f.cle };
      const lignes = t.slice(a).split(FIN).slice(1);
      for (const brut of lignes) {
        let x = net(brut);
        if (!x) continue;
        if (EstLigneAnnexes(x)) break;          // (pièces annexes : hors total, comme TotalPieces)
        if (!(x.indexOf(M2) >= 0 || x.indexOf(' ; ') >= 0 || x.indexOf('[+ pi') >= 0)) continue;
        const d = x.indexOf(' : ');
        if (d >= 0) x = x.slice(d + 3);
        for (let nom of x.split(';')) {
          nom = nom.trim().replace(/\.$/, '').trim();
          if (!nom || nom[0] === '[') continue;
          const m = nom.match(/\(([^)]*)\)/);
          const s = m ? surf(m[1]) : { hab: 0, utile: 0 };
          total += s.hab; annexes += s.utile;
          pieces.push({ nom, base: nom.replace(/\s*\(.*$/, '').toLowerCase().trim(), avecSurface: nom.indexOf(M2) >= 0 });
        }
      }
    }
    return { pieces, total: Math.round(total * 100) / 100, annexes: Math.round(annexes * 100) / 100, ou };
  }
  // « 11,50 m² + 3,20 m² annexes » -> {hab: 11.5, utile: 3.2}
  function surf(su) {
    let hab = 0, utile = 0;
    for (const x of net(su).split(' + ')) {
      const v = num(x.replace(/utiles?|annexes?/g, '').replace(M2, '').trim());
      if (isNaN(v)) continue;
      if (/utile|annexe/.test(x)) utile += v; else hab += v;
    }
    return { hab, utile };
  }

  // tags : NOM, CIVILITE, ADRESSE, SH, TERRAIN, PRIXBAS, PRIXHAUT, CONSEILLER, CONFIG, TYPE, PHOTO
  // restants : [{lab, page, ...}] champs encore entre crochets (dans l'ordre du pas à pas)
  // photoPresente : le cadre « Photo façade » existe dans l'avis
  function Relecture(textes, tags, restants, photoPresente, niveaux) {
    tags = tags || {};
    restants = restants || [];
    const infos = [], revoir = [];
    const info = (titre, v, ou, k) => infos.push({ titre, v: net(v) || '(vide)', page: ou ? ou.page : 0, cle: ou ? ou.cle : '', k });   // (k : le champ à rouvrir d'un clic)
    const aRevoir = (t, ou, extra) => revoir.push(Object.assign({ t, page: ou ? ou.page : 0, cle: ou ? ou.cle : '' }, extra || {}));
    const appart = tags.TYPE === 'appartement';

    info('Client', [tags.CIVILITE, tags.NOM].filter(Boolean).join(' '), ParagrapheAvec(textes, tags.NOM), 'nom du client');
    const adr = ParagrapheAvec(textes, tags.ADRESSE);
    info('Adresse', [tags.ADRESSE, tags.CPVILLE].filter(Boolean).join(', '), adr, 'adresse');
    const bien = ParagrapheApres(textes, 'QUALIFICATION DU BIEN');
    info('Bien', bien ? bien.t : '', bien, appart ? 'type d’appartement' : 'type de bien');
    const lp = LignesPieces(textes);
    const sh = num(tags.SH);
    const s = [];
    s.push(!isNaN(sh) ? `${tags.SH} ${M2} habitables` : 'surface habitable non renseignée');
    if (lp.total > 0) s.push(`total des pièces ${fr(lp.total)} ${M2}`);
    if (lp.annexes > 0) s.push(`annexes ${fr(lp.annexes)} ${M2}`);
    info('Surfaces', s.join(' · '), bien || lp.ou, 'surface habitable');
    const prix = ParagrapheAvec(textes, 'valeur vénale');
    info('Prix', tags.PRIXBAS || tags.PRIXHAUT ? `entre ${tags.PRIXBAS || '?'} € et ${tags.PRIXHAUT || '?'} €` : 'non renseigné', prix, 'prix bas');
    const date = ParagrapheAvec(textes, 'Fait à');
    info('Date', date ? date.t : '', date, 'date de l’avis');
    info('Conseiller', tags.CONSEILLER, ParagrapheAvec(textes, tags.CONSEILLER), 'conseiller');

    // points à revoir
    if (restants.length) {
      const ex = restants.slice(0, 6).map((r) => r.lab).join(', ') + (restants.length > 6 ? '…' : '.');
      aRevoir(`${restants.length === 1 ? 'Un champ reste' : restants.length + ' champs restent'} à remplir : ${ex}`, restants[0], { champ: true });
    }
    if (photoPresente && tags.PHOTO === '0') aRevoir('La photo de la façade n’est pas insérée.', null, { photo: true });
    const pb = num(tags.PRIXBAS), ph = num(tags.PRIXHAUT);
    if (pb > 0 && ph > 0 && pb >= ph) aRevoir('Le prix bas est supérieur ou égal au prix haut.', prix, { k: 'prix bas' });
    else if (pb > 0 && ph > 0 && (ph - pb) / pb > 0.2)
      aRevoir(`Écart important entre le prix bas et le prix haut (${Math.round(100 * (ph - pb) / pb)} %).`, prix, { k: 'prix bas' });
    // (un zéro en trop ou en moins se voit au prix du m²)
    if (pb > 0 && ph > 0 && sh > 0) {
      const m2 = Math.round((pb + ph) / 2 / sh);
      if (m2 < 1500 || m2 > 25000) aRevoir(`Prix au m² de ${fr(m2)} € : vérifiez le prix et la surface.`, prix, { k: 'prix bas' });
    }
    if (appart && bien && !/étage|rez-de|attique/i.test(bien.t) && !restants.some((r) => /étage/i.test(r.lab)))
      aRevoir('L’étage de l’appartement n’est pas indiqué.', bien, { k: 'étage' });
    // « de type 3 » : 2 chambres au plus (le séjour compte pour une pièce)
    const ty = bien && /de type (\d+)/.exec(bien.t);
    if (ty) {
      const nch = lp.pieces.filter((p) => /^(chambre|suite)/.test(p.base)).length;
      if (nch > Math.max(Number(ty[1]) - 1, 1)) aRevoir(`Type ${ty[1]} annoncé, mais ${nch} chambres saisies.`, lp.ou, { k: '+ pièce' });
    }
    if (sh > 0 && lp.total > 0 && Math.abs(lp.total - sh) / sh > 0.05)
      aRevoir(`Total des pièces : ${fr(lp.total)} ${M2} pour ${tags.SH} ${M2} habitables (écart de plus de 5 %).`, lp.ou, { k: '+ pièce' });
    const terrain = num(tags.TERRAIN);
    if (!appart && terrain > 0 && sh > 0) {
      const nv = niveaux || 1;
      if (terrain < sh / nv)
        aRevoir(`Terrain de ${fr(terrain)} ${M2} pour ${fr(sh)} ${M2} habitables ${nv > 1 ? 'sur ' + nv + ' niveaux' : 'de plain-pied'} : vérifiez la surface du terrain.`,
          ParagrapheAvec(textes, 'terrain') || bien, { k: 'surface du terrain' });
    }
    const sans = lp.pieces.filter((p) => !p.avecSurface).map((p) => p.nom);
    if (sans.length)
      aRevoir(`${sans.length > 1 ? sans.length + ' pièces sans surface' : 'Pièce sans surface'} : ${sans.slice(0, 4).join(', ')}${sans.length > 4 ? '…' : ''}.`, lp.ou, { k: '+ pièce', nom: sans[0] });
    const vus = new Set(), doubles = [];
    for (const p of lp.pieces) {
      if (!p.base.startsWith('chambre')) continue;
      if (vus.has(p.base)) { if (!doubles.includes(p.base)) doubles.push(p.base); } else vus.add(p.base);
    }
    if (doubles.length) aRevoir(`En double dans les pièces : ${doubles.join(', ')} (vérifiez la numérotation).`, lp.ou, { k: '+ pièce', nom: doubles[0] });
    return { infos, revoir };
  }

  // « Avis de valeur – Madame CHATOUX – 07-11-2026.pdf » (NomPdf + ClientFichier d'Avis.bas)
  function NomPdf(tags, date) {
    const propre = (x) => net(x).replace(/[\/:*?"<>|\\]/g, ' ').replace(/ {2,}/g, ' ').trim();
    const nom = propre((tags || {}).NOM);
    let civ = propre((tags || {}).CIVILITE);
    if (champ.test(civ) || /[\[\]]/.test(civ)) civ = '';
    const d = date || new Date();
    const jj = String(d.getDate()).padStart(2, '0'), mm = String(d.getMonth() + 1).padStart(2, '0');
    const client = nom ? [civ, nom].filter(Boolean).join(' ') + ' – ' : '';
    return `Avis de valeur – ${client}${jj}-${mm}-${d.getFullYear()}.pdf`;
  }

  const R = { Relecture, NomPdf, LignesPieces, ParagrapheAvec, ParagrapheApres };
  if (typeof module !== 'undefined' && module.exports) module.exports = R;
  else racine.Relecture = R;
})(this);
