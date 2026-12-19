/* Terrain et année de construction d'une maison, d'après son adresse (données publiques, licence ouverte) :
   - Base Adresse Nationale (data.geopf.fr) : l'adresse et son identifiant ;
   - Base de données nationale des bâtiments (api.bdnb.io, CSTB) : le bâtiment à cette adresse, son année de
     construction et les parcelles où il se trouve ;
   - cadastre (apicarto.ign.fr) : la contenance de chaque parcelle.
   Une proposition pour le conseiller, qui valide ou corrige : rien n'est écrit sans lui. */
(function (racine) {
  'use strict';
  const GEOCODE = 'https://data.geopf.fr/geocodage/search?index=address&limit=1&q=';
  const BDNB = 'https://api.bdnb.io/v1/bdnb/donnees/';
  const LOOKUP = 'https://plateforme.adresse.data.gouv.fr/lookup/';
  const CADASTRE = 'https://apicarto.ign.fr/api/cadastre/parcelle?';
  // même zone que le registre des copropriétés : Arcachon, La Teste-de-Buch (Pyla, Cazaux), Gujan-Mestras, Le Teich
  const COMMUNES = ['33009', '33529', '33199', '33527'];

  // « 33009000BD0099 » -> { insee, section, numero, court: 'BD 99' }
  function Idu(id) {
    const m = /^(\d{5})(\d{3})([0-9A-Z]{2})(\d{4})$/.exec(String(id || '').trim());
    if (!m) return null;
    return { id: m[0], insee: m[1], section: m[3], numero: m[4], court: m[3].replace(/^0/, '') + ' ' + String(+m[4]) };
  }
  // bâtiments BDNB à l'adresse -> le meilleur (maison individuelle, puis résidentiel, puis le premier)
  function MeilleurBatiment(b) {
    const t = (b || []).filter(Boolean);
    return t.find((x) => /individuel/i.test(x.usage_niveau_1_txt || '')) || t.find((x) => /sidentiel/i.test(x.usage_niveau_1_txt || '')) || t[0] || null;
  }
  // année plausible (la BDNB met parfois 0 ou une année future)
  function Annee(a) { const n = parseInt(a, 10); return n >= 1700 && n <= new Date().getFullYear() ? n : null; }

  async function json(f, u) { const r = await f(u); if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); }

  // adresse -> { label, terrain, parcelles: [{court, m2}], annee, niveaux, murs } ; hors zone ou introuvable : { label?, hors|introuvable }
  async function Chercher(adresse, f) {
    f = f || ((u) => fetch(u));
    const g = await json(f, GEOCODE + encodeURIComponent(adresse));
    const a = g.features && g.features[0];
    if (!a || a.properties.type !== 'housenumber' || a.properties.score < 0.5) return { introuvable: true };
    const p = a.properties, r = { label: p.label };
    if (!COMMUNES.includes(p.citycode)) return Object.assign(r, { hors: true });
    let bats = [];
    try {
      const rel = await json(f, BDNB + 'rel_batiment_groupe_adresse?cle_interop_adr=eq.' + encodeURIComponent(p.id) + '&select=batiment_groupe_id&limit=10');
      const ids = [...new Set(rel.map((x) => x.batiment_groupe_id).filter(Boolean))];
      if (ids.length) bats = await json(f, BDNB + 'batiment_groupe_complet?batiment_groupe_id=in.(' + ids.map(encodeURIComponent).join(',') + ')'
        + '&select=batiment_groupe_id,annee_construction,usage_niveau_1_txt,nb_niveau,mat_mur_txt,nb_log,l_parcelle_id');
    } catch (e) { /* (BDNB indisponible : le cadastre peut encore répondre) */ }
    const b = MeilleurBatiment(bats);
    if (b) { r.annee = Annee(b.annee_construction); r.niveaux = b.nb_niveau || null; r.murs = b.mat_mur_txt || ''; }
    let ids = (b && b.l_parcelle_id) || [];
    if (!ids.length) { try { ids = (await json(f, LOOKUP + encodeURIComponent(p.id))).parcelles || []; } catch (e) { /* (sans parcelle) */ } }
    r.parcelles = [];
    for (const x of [...new Set(ids)].map(Idu).filter((x) => x && x.insee === p.citycode).slice(0, 4)) {
      try {
        const c = await json(f, CADASTRE + `code_insee=${x.insee}&section=${x.section}&numero=${x.numero}`);
        const m2 = c.features && c.features[0] && c.features[0].properties.contenance;
        if (m2 > 0) r.parcelles.push({ court: x.court, m2 });
      } catch (e) { /* (parcelle suivante) */ }
    }
    r.terrain = r.parcelles.reduce((s, x) => s + x.m2, 0) || null;
    return r;
  }

  const api = { Chercher, Idu, MeilleurBatiment, Annee, COMMUNES };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else racine.Parcelle = api;
})(typeof window !== 'undefined' ? window : this);
