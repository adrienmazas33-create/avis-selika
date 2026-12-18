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
    return { date: p.datemut, surface, prix, m2 };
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
      recentes: v.slice().sort((a, b) => (a.date < b.date ? 1 : -1)).slice(0, 8),
    };
    if (surfaceBien > 0) r.estimation = Math.round(r.mediane * surfaceBien / 1000) * 1000;
    return r;
  }

  async function json(url) {
    const r = await fetch(url);
    if (!r.ok) throw new Error('service ' + r.status);
    return r.json();
  }
  // adresse -> [lon, lat]
  async function Situer(adresse) {
    const js = await json(GEOCODE + encodeURIComponent(adresse));
    const f = js.features && js.features[0];
    if (!f) throw new Error('adresse introuvable');
    return f.geometry.coordinates;
  }
  // ventes de ce type autour du point : d'abord à ~350 m, puis ~700 m s'il y en a trop peu (3 dernières années)
  async function Ventes(lon, lat, type, annee) {
    const code = TYPES[type] || TYPES.maison;
    for (const [dLat, rayon] of [[0.0032, 350], [0.0063, 700]]) {
      const dLon = dLat / Math.cos(lat * Math.PI / 180);
      const bbox = [lon - dLon, lat - dLat, lon + dLon, lat + dLat].map((x) => x.toFixed(5)).join(',');
      const js = await json(`${API}?in_bbox=${bbox}&codtypbien=${code}&anneemut_min=${annee - 3}&page_size=500`);
      const v = (js.features || []).map((f) => Vente(f.properties)).filter(Boolean);
      if (v.length >= 8 || rayon === 700) return { ventes: v, rayon };
    }
  }
  async function Quartier(adresse, type, surfaceBien, annee) {
    const [lon, lat] = await Situer(adresse);
    const { ventes, rayon } = await Ventes(lon, lat, type, annee || new Date().getFullYear());
    return Object.assign(Synthese(ventes, surfaceBien), { rayon, type });
  }

  const Q = { Vente, Synthese, Quartier };
  if (typeof module !== 'undefined' && module.exports) module.exports = Q;
  else racine.Quartier = Q;
})(this);
