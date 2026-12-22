/* Prix du quartier : ventes réelles autour du bien (DVF, données publiques des notaires et de la DGFiP,
   servies par le Cerema : apidf-preprod.cerema.fr, licence ouverte). Une aide pour fixer la fourchette :
   rien n'est écrit dans l'avis. */
(function (racine) {
  'use strict';

  const API = 'https://apidf-preprod.cerema.fr/dvf_opendata/geomutations/';
  const GEOCODE = 'https://data.geopf.fr/geocodage/search?index=address&limit=1&q=';
  const TYPES = { appartement: '121', maison: '111' };

  // une vente -> { date, surface, prix, m2 } (ou null : pas une vente simple d'un logement)
  function Vente(p) {
    const prix = Number(p.valeurfonc), surface = Number(p.sbati);
    if (p.libnatmut !== 'Vente' || !(prix > 0) || !(surface >= 9 && surface <= 400)) return null;
    const m2 = prix / surface;
    if (m2 < 800 || m2 > 40000) return null;
    return { date: p.datemut, surface, prix, m2, parcelles: [...new Set([].concat(p.l_idparmut || [], p.l_idpar || []))] };
  }
  function quantile(t, q) {
    const s = t.slice().sort((a, b) => a - b);
    const i = (s.length - 1) * q, b = Math.floor(i);
    return s[b] + (s[Math.min(b + 1, s.length - 1)] - s[b]) * (i - b);
  }
  // ventes -> synthèse ; surface du bien : les ventes de taille proche (± 40 %) si elles sont assez nombreuses
  function Synthese(ventes, surfaceBien) {
    let v = ventes.filter(Boolean);
    let proches = false;
    if (surfaceBien > 0) {
      const p = v.filter((x) => Math.abs(x.surface - surfaceBien) / surfaceBien <= 0.4);
      if (p.length >= 6) { v = p; proches = true; }
    }
    if (v.length < 3) return { n: v.length };
    const m2 = v.map((x) => x.m2);
    const r = {
      n: v.length, proches,
      mediane: Math.round(quantile(m2, 0.5) / 10) * 10,
      bas: Math.round(quantile(m2, 0.25) / 10) * 10,
      haut: Math.round(quantile(m2, 0.75) / 10) * 10,
      depuis: v.map((x) => x.date).sort()[0],
      retenues: v.slice().sort((a, b) => (a.date < b.date ? 1 : -1)),   // (toutes les ventes qui font le prix médian)
    };
    if (surfaceBien > 0) r.estimation = Math.round(r.mediane * surfaceBien / 1000) * 1000;
    return r;
  }

  async function json(url) {
    const r = await fetch(url);
    if (!r.ok) throw new Error('service ' + r.status);
    return r.json();
  }
  // adresse -> [lon, lat, code de la commune]
  async function Situer(adresse) {
    const js = await json(GEOCODE + encodeURIComponent(adresse));
    const f = js.features && js.features[0];
    if (!f) throw new Error('adresse introuvable');
    return [f.geometry.coordinates[0], f.geometry.coordinates[1], (f.properties || {}).citycode || ''];
  }
  // la vente est entièrement dans la commune du bien (une vente groupée sur plusieurs communes est écartée aussi)
  function MemeCommune(v, commune) { return !commune || (v.parcelles.length > 0 && v.parcelles.every((p) => p.slice(0, 5) === commune)); }
  // ventes de ce type autour du point, dans la même commune : d'abord à ~350 m, puis ~700 m s'il y en a trop peu (3 dernières années)
  async function Ventes(lon, lat, type, annee, commune) {
    const code = TYPES[type] || TYPES.maison;
    for (const [dLat, rayon] of [[0.0032, 350], [0.0063, 700]]) {
      const dLon = dLat / Math.cos(lat * Math.PI / 180);
      const bbox = [lon - dLon, lat - dLat, lon + dLon, lat + dLat].map((x) => x.toFixed(5)).join(',');
      const js = await json(`${API}?in_bbox=${bbox}&codtypbien=${code}&anneemut_min=${annee - 3}&page_size=500`);
      const v = (js.features || []).map((f) => Vente(f.properties)).filter((x) => x && MemeCommune(x, commune));
      if (v.length >= 8 || rayon === 700) return { ventes: v, rayon };
    }
  }
  // ---------- adresses des ventes : base DVF de data.gouv.fr, retrouvées par parcelle et par date ----------
  const DVF = 'https://dvf-api.data.gouv.fr/mutations/';
  const VOIES = { ALL: 'allée', AV: 'avenue', BD: 'boulevard', CHE: 'chemin', CHEM: 'chemin', CRS: 'cours', IMP: 'impasse', LOT: 'lotissement', PAS: 'passage',
    PL: 'place', PROM: 'promenade', RES: 'résidence', RTE: 'route', SQ: 'square', DOM: 'domaine', ESP: 'esplanade', QU: 'quai', QUAI: 'quai', RUE: 'rue',
    HAM: 'hameau', SEN: 'sentier', VLA: 'villa', TRA: 'traverse', MTE: 'montée', RPT: 'rond-point', CITE: 'cité', CLOS: 'clos', VC: 'voie communale' };
  const PETITS = new Set(['de', 'du', 'des', 'la', 'le', 'les', 'et', 'en', 'sur', 'aux', 'au']);
  // « 11 » « B » « ALL JEANNE D ARC » -> « 11 bis allée Jeanne d’Arc »
  function AdresseVente(l) {
    let mots = String(l.adresse_nom_voie || '').trim().split(/\s+/).filter(Boolean);
    if (!mots.length) return '';
    mots = mots.map((m, i) => {
      if (i === 0 && VOIES[m]) return VOIES[m];
      const x = m.toLowerCase();
      if (i > 0 && (PETITS.has(x) || x === 'd' || x === 'l')) return x;
      return x[0].toUpperCase() + x.slice(1);
    });
    const voie = mots.join(' ').replace(/(^| )([dl]) (?=\S)/g, '$1$2’');
    const n = parseInt(l.adresse_numero, 10), sx = String(l.adresse_suffixe || '').trim();
    const suf = !sx || /^none$/i.test(sx) ? '' : ({ B: ' bis', T: ' ter', Q: ' quater' })[sx.toUpperCase()] || ' ' + sx.toUpperCase();
    return (n > 0 ? n + suf + ' ' : '') + voie;
  }
  // ajoute v.adresse à chaque vente ('' : la base ne la donne pas)
  async function Adresses(ventes) {
    const sections = [...new Set(ventes.flatMap((v) => v.parcelles.map((p) => p.slice(0, 10))))];
    const par = new Map();
    let i = 0, ko = 0;
    await Promise.all([1, 2, 3, 4].map(async () => {
      while (i < sections.length) {
        const s = sections[i++];
        try {
          for (const l of (await json(DVF + s.slice(0, 5) + '/' + s.slice(5))).data || []) {
            const c = l.id_parcelle + '|' + String(l.date_mutation).slice(0, 10);
            if (par.has(c)) par.get(c).push(l); else par.set(c, [l]);
          }
        } catch (e) { ko++; }
      }
    }));
    for (const v of ventes) {
      const l = v.parcelles.flatMap((p) => par.get(p + '|' + v.date) || []);
      const x = l.find((y) => /^(Maison|Appartement)$/.test(y.type_local) && Number(y.surface_reelle_bati) === v.surface)
        || l.find((y) => /^(Maison|Appartement)$/.test(y.type_local)) || l.find((y) => y.type_local);
      v.adresse = x ? AdresseVente(x) : '';
      v.commune = x ? x.nom_commune || '' : '';
    }
    return { sections: sections.length, ko };
  }
  async function Quartier(adresse, type, surfaceBien, annee) {
    const [lon, lat, commune] = await Situer(adresse);
    const { ventes, rayon } = await Ventes(lon, lat, type, annee || new Date().getFullYear(), commune);
    return Object.assign(Synthese(ventes, surfaceBien), { rayon, type });
  }

  const Q = { Vente, Synthese, Quartier, Adresses, AdresseVente, MemeCommune };
  if (typeof module !== 'undefined' && module.exports) module.exports = Q;
  else racine.Quartier = Q;
})(this);
