/* Avis Sélika — pièces, annexes et niveaux (portés d'Avis.bas : Repeteur, AjouterPiece, Numeroter, ModifierPieces,
   RenumeroterPieces, FinListe, NouveauNiveau, SommeM2, TotalPieces, MajSurfaceAnnexe, NiveauParDefaut...).
   Fonctions pures sur le texte d'une forme : elles rendent le nouveau texte ; le panneau l'écrit (Ecarts).
   Positions à partir de 0 ; s, e = crochets du champ ([+ pièce] ou [+ annexe]). */
(function (racine) {
  'use strict';
  const NBSP = ' ', M2 = 'm²';
  const FIN = /[\r\n\v\u000b]/;
  const T = racine.Texte || (typeof require !== 'undefined' ? require('./texte.js') : null);

  const Maj1 = (x) => (x ? x[0].toUpperCase() + x.slice(1) : x);
  const Min1 = (x) => (!x || /^.[A-Z]/.test(x) ? x : x[0].toLowerCase() + x.slice(1));   // (« WC » reste en majuscules)
  const debutLigne = (t, s) => { let i = s - 1; while (i >= 0 && !FIN.test(t[i])) i--; return i + 1; };
  const finLigne = (t, s) => { let i = s; while (i < t.length && !FIN.test(t[i])) i++; return i; };
  function sepLigne(t) { const m = /[\r\n\v]/.exec(t); return m ? m[0] : '\r'; }
  function DebutParagraphe(t, s) {
    for (let i = s - 1; i >= 0; i--) { const c = t[i]; if (FIN.test(c)) return true; if (c !== ' ' && c !== '\t' && c !== NBSP && c !== ':') return false; }
    return true;
  }
  // (« Au rez-de-chaussée : [+ pièce] » : début de paragraphe après le nom du niveau)
  function DebutListe(t, s) {
    const a = debutLigne(t, s), x = t.slice(a, s), d = x.indexOf(': ');
    return (d >= 0 ? x.slice(d + 2) : x).trim() === '';
  }

  // ---------- surfaces ----------
  function nb(v) { return T.Nombre(v); }
  function calculOuNombre(v) { v = String(v || '').trim(); if (!v) return ''; const c = T.Calcul(v); return c !== null ? nb(String(c)) : nb(v); }
  function val(x) { return parseFloat(String(x).replace(/[  ]/g, '').replace(',', '.')) || 0; }
  // « 12,50 m² », « 12,50 m² + 3,20 m² annexes », « 3,20 m² annexe »
  function TexteSurfaces(hab, utile) {
    hab = calculOuNombre(hab); utile = calculOuNombre(utile);
    let r = hab ? hab + NBSP + M2 : '';
    if (utile) r += (r ? ' + ' : '') + utile + NBSP + M2 + ' ' + (val(utile) >= 2 ? 'annexes' : 'annexe');
    return r;
  }
  function SurfacesPiece(su) {
    let hab = '', utile = '';
    for (let x of String(su || '').split(NBSP).join(' ').split(' + ')) {
      x = x.trim();
      if (!x) continue;
      if (/utile|annexe/.test(x)) utile = x.replace(/utiles?|annexes?/g, '').replace(M2, '').trim();
      else hab = x.replace(M2, '').trim();
    }
    return { hab, utile };
  }
  // « chambre 12,5 » / « séjour 32 m² » / « chambre 3,2 x 4 » -> { nom, surf } ; null si rien à séparer
  function CouperSurface(v, liste) {
    v = String(v || '').split(NBSP).join(' ').trim();
    if (!v) return null;
    let x = v.toLowerCase(), unite = false;
    for (const o of [M2, 'm2', 'm']) {
      if (x.length > o.length && x.endsWith(o) && /[0-9 ]/.test(x[x.length - o.length - 1])) { x = x.slice(0, -o.length).trimEnd(); unite = true; break; }
    }
    // (un calcul en fin de texte donne la surface ; « chambre 1 3x4 » : le « 1 » reste dans le nom)
    let j = x.length;
    while (j > 0 && /[0-9.,x*+ \-×]/.test(x[j - 1])) j--;
    if (j > 0 && j < x.length) {
      let ex = x.slice(j).trim();
      while (ex) {
        const c = T.Calcul(ex);
        if (c !== null) {
          let nom = v.slice(0, x.length - ex.length).trim().replace(/[:\-]$/, '').trim();
          return nom ? { nom, surf: nb(String(c)) } : null;
        }
        const sp = ex.indexOf(' ');
        if (sp < 0) break;
        ex = ex.slice(sp + 1).trim();
      }
    }
    const d = x.lastIndexOf(' ');
    if (d < 1) return null;
    if (!unite && /n°$/.test(x.slice(0, d))) return null;   // (« cave n° 12 » : un numéro de lot)
    const n = x.slice(d + 1);
    if (!/^[0-9][0-9.,]*$/.test(n) || (n.match(/[.,]/g) || []).length > 1 || /[.,]$/.test(n)) return null;
    if (!unite && !/[.,]/.test(n) && parseFloat(n) < 10 && /^chambre/i.test(v.slice(0, d).trim())) return null;
    if ((liste || []).some((o) => o.trim().toLowerCase() === v.toLowerCase())) return null;
    const nom = v.slice(0, d).trim().replace(/[:\-]$/, '').trim();
    return nom ? { nom, surf: n.replace('.', ',') } : null;
  }

  // ---------- la ligne de pièces ----------
  // éléments déjà saisis devant le champ s : { ps, items: [{ nom, su }] } (items vide si rien)
  function Segment(t, s) {
    let ps = debutLigne(t, s);
    let x = t.slice(ps, s);
    const d = x.indexOf(': ');
    if (d >= 0) { ps += d + 2; x = x.slice(d + 2); }
    while (x[0] === ' ' || x[0] === NBSP) { x = x.slice(1); ps++; }
    if (!x.endsWith(' ; ')) return { ps, items: [] };
    const items = x.slice(0, -3).split(' ; ').map((it) => {
      let nom = it.trim(), su = '';
      const i = nom.lastIndexOf(' (');
      if (i > 0 && nom.endsWith(')')) { su = nom.slice(i + 2, -1).split(NBSP).join(' '); nom = nom.slice(0, i); }
      return { nom, su };
    }).filter((it) => it.nom);
    return { ps, items };
  }
  function SansNumero(nom) {
    nom = String(nom).trim();
    const d = nom.lastIndexOf(' ');
    if (/n°\s*[0-9]+$/.test(nom)) return nom;   // (« cave n° 12 » : un numéro de lot, pas un rang)
    return d > 0 && /^[0-9]+$/.test(nom.slice(d + 1)) ? nom.slice(0, d).trim() : nom;
  }
  function rang(t, s, k) { let n = 0, p = t.indexOf('[' + k + ']'); while (p >= 0 && p <= s) { n++; p = t.indexOf('[' + k + ']', p + 1); } return n; }
  function retrouver(t, k, r) {
    let n = 0, p = t.indexOf('[' + k + ']');
    while (p >= 0) { if (++n === r) return { s: p, e: p + k.length + 1 }; p = t.indexOf('[' + k + ']', p + 1); }
    return null;
  }
  // bloc des pièces : de la ligne après « comprenant : » à la fin de la ligne « Annexes »
  function Bloc(t) {
    let a = t.indexOf('comprenant :');
    if (a < 0) return null;
    a = finLigne(t, a);
    if (a >= t.length) return null;
    const sep = sepLigne(t);
    let b = t.toLowerCase().indexOf(sep + 'annexes', a);
    if (b >= 0) b = finLigne(t, b + 1); else { b = t.indexOf(sep + 'B /', a); if (b < 0) b = t.length; }
    return { a: a + 1, b };
  }

  const SANS_NUMERO = new Set(['wc', 'placard', 'placards', 'dégagement', 'couloir', 'palier', 'sas', 'penderie', 'cave', 'grenier', 'cellier',
    'buanderie', 'entrée', 'hall d’entrée']);
  // Numérote les pièces répétées : la première « chambre » devient « chambre 1 », la nouvelle « chambre 2 »
  function Numeroter(t, nom) {
    const base = nom.toLowerCase();
    if (SANS_NUMERO.has(base)) return { t, lbl: nom };
    const tl = t.toLowerCase();
    let n = 0, premier = -1, numerote = false, p = tl.indexOf(base);
    while (p >= 0) {
      const avant = p > 0 ? tl[p - 1] : ' ', suiv = tl.substr(p + base.length, 2);
      if ((avant === ' ' || avant === '\t' || FIN.test(avant) || avant === ':') &&
          (suiv === ' (' || suiv === ' ;' || suiv[0] === '.' || (suiv[0] === ' ' && /[0-9]/.test(suiv[1] || '')))) {
        n++;
        if (n === 1) { premier = p; numerote = suiv[0] === ' ' && /[0-9]/.test(suiv[1] || ''); }
      }
      p = tl.indexOf(base, p + 1);
    }
    if (n === 0) return { t, lbl: nom };
    if (n === 1 && !numerote) {
      const i = premier + base.length;
      return { t: t.slice(0, i) + ' 1' + t.slice(i), lbl: nom + ' 2' };
    }
    return { t, lbl: nom + ' ' + (n + 1) };
  }
  // Renumérote dans l'ordre de lecture les pièces numérotées ; une seule restante perd son numéro
  function Renumeroter(t) {
    const b = Bloc(t);
    if (!b) return t;
    const ed = [], cpt = {}, vus = {};
    for (let passe = 1; passe <= 2; passe++) {
      let p = b.a;
      while (p < b.b) {
        let q = finLigne(t, p); if (q > b.b) q = b.b;
        const ligne = t.slice(p, q), d = ligne.indexOf(': ');
        let pos = p + (d >= 0 ? d + 2 : 0);
        for (const x of t.slice(pos, q).split(' ; ')) {
          let nom = x;
          if (nom.indexOf(' (') >= 0) nom = nom.slice(0, nom.indexOf(' ('));
          nom = nom.trimEnd().replace(/\.$/, '');
          const sp = nom.lastIndexOf(' ');
          if (sp > 0 && /^[0-9]+$/.test(nom.slice(sp + 1)) && !/n°$/.test(nom.slice(0, sp).split(NBSP).join(' ').trim())) {
            const base = nom.slice(0, sp).split(NBSP).join(' ').trim().toLowerCase();
            if (passe === 1) cpt[base] = (cpt[base] || 0) + 1;
            else {
              vus[base] = (vus[base] || 0) + 1;
              const lead = x.length - x.trimStart().length;
              ed.push([pos + lead + sp, nom.length - sp, cpt[base] === 1 ? '' : ' ' + vus[base]]);
            }
          }
          pos += x.length + 3;
        }
        p = q + 1;
      }
    }
    for (let i = ed.length - 1; i >= 0; i--) {
      const [pos, len, txt] = ed[i];
      if (t.substr(pos, len) !== txt) t = t.slice(0, pos) + txt + t.slice(pos + len);
    }
    return t;
  }

  // Ajoute une pièce devant le champ : « Séjour (32 m²) ; [+ pièce] » -> { t, s, e } (nouvelle place du champ)
  function Ajouter(t, s, e, k, nom, hab, utile) {
    const r0 = rang(t, s, k);
    const nmr = Numeroter(t, String(nom).trim());
    t = nmr.t;
    const c = retrouver(t, k, r0); s = c.s; e = c.e;
    let lbl = DebutListe(t, s) ? Maj1(nmr.lbl) : Min1(nmr.lbl);
    const ts = TexteSurfaces(hab, utile);
    if (ts) lbl += ' (' + ts + ')';
    t = t.slice(0, s) + lbl + ' ; ' + t.slice(s);
    return { t, ...retrouver(t, k, r0) };
  }
  // Retire l'élément i (1 = premier ; versA = 0) ou le déplace au rang versA, puis renumérote
  function Modifier(t, s, e, k, i, versA) {
    const r0 = rang(t, s, k);
    const seg = Segment(t, s);
    if (!seg.items.length || i < 1 || i > seg.items.length) return { t, s, e };
    const brut = t.slice(seg.ps, s - 3).split(' ; ');
    const el = brut.splice(i - 1, 1)[0];
    if (versA > 0) brut.splice(Math.min(versA - 1, brut.length), 0, el);
    const debut = DebutListe(t, seg.ps);
    const x = brut.map((it, j) => (j === 0 && debut ? Maj1(it) : Min1(it)));
    t = t.slice(0, seg.ps) + (x.length ? x.join(' ; ') + ' ; ' : '') + t.slice(s);
    t = Renumeroter(t);
    return { t, ...retrouver(t, k, r0) };
  }
  // Remplace l'élément i (même place)
  function Remplacer(t, s, e, k, i, nom, hab, utile) {
    const n0 = Segment(t, s).items.length;
    if (i > n0) return Ajouter(t, s, e, k, nom, hab, utile);
    let r = Modifier(t, s, e, k, i, 0);
    r = Ajouter(r.t, r.s, r.e, k, SansNumero(nom), hab, utile);
    const n = Segment(r.t, r.s).items.length;
    if (i < n) r = Modifier(r.t, r.s, r.e, k, n, i);
    return r;
  }
  // Fin de la liste : « Séjour ; [+ pièce]. » -> « Séjour. » ; rien de saisi : le paragraphe part
  function FinListe(t, s, e) {
    if (s >= 3 && t.slice(s - 3, s) === ' ; ') return t.slice(0, s - 3) + t.slice(e + 1);
    const ps = debutLigne(t, s), pe = finLigne(t, s);
    let r = pe < t.length ? t.slice(0, ps) + t.slice(pe + 1) : (ps > 0 ? t.slice(0, ps - 1) : '');
    // (la ligne vide qui séparait ce niveau du précédent ne reste pas en double)
    if (ps >= 2 && FIN.test(r[ps - 1]) && FIN.test(r[ps - 2]) && (ps >= r.length || FIN.test(r[ps]))) r = r.slice(0, ps - 1) + r.slice(ps);
    return r;
  }
  // Niveau suivant : la ligne se termine, une nouvelle « [niveau] : [+ pièce]. » suit (une ligne vide entre les deux)
  function NouveauNiveau(t, s, e) {
    if (s < 3 || t.slice(s - 3, s) !== ' ; ') return null;
    const sep = sepLigne(t);
    t = FinListe(t, s, e);
    const pe = finLigne(t, s - 3);
    t = t.slice(0, pe) + sep + sep + '[niveau] : [+ pièce].' + t.slice(pe);
    return { t, ns: pe + 2 };
  }

  // ---------- niveaux ----------
  function lignesAvant(t, s) {
    let a = t.indexOf('comprenant :');
    if (a < 0 || a > s) return null;
    a = finLigne(t, a);
    if (a >= s) return null;
    return t.slice(a + 1, debutLigne(t, s)).split(FIN).map((x) => x.split(NBSP).join(' ').replace(/\t/g, '').trim()).filter(Boolean);
  }
  function NumeroNiveau(t, s) { const l = lignesAvant(t, s); return l ? l.length + 1 : 1; }
  // niveaux déjà remplis sous la ligne en cours (pièces rouvertes sur un niveau du haut)
  function NiveauxApres(t, s) {
    const a = t.indexOf('comprenant :');
    if (a < 0 || a > s) return [];
    const r = [];
    for (const x of t.slice(finLigne(t, s) + 1).split(FIN)) {
      if (EstLigneAnnexes(x) || /^\s*B \//.test(x)) break;
      if (x.trim() && /\(|;/.test(x)) r.push(x.split(NBSP).join(' ').replace(/\t/g, '').trim());
    }
    return r;
  }
  // lignes de pièces et d'annexes terminées : [{ k, s, e }] (e : dernier caractère de la ligne)
  function LignesFaites(t) {
    const b = t ? Bloc(t) : null;
    if (!b) return [];
    const r = [];
    for (let p = b.a; p < b.b;) {
      const q = Math.min(finLigne(t, p), b.b), x = t.slice(p, q);
      if (x.trim() && x.indexOf('[') < 0) r.push({ k: EstLigneAnnexes(x) ? '+ annexe' : '+ pièce', s: p, e: q - 1 });
      p = q + 1;
    }
    return r;
  }
  // Rouvre une ligne terminée (l'inverse de FinListe) : « Séjour. » -> « Séjour ; [+ pièce]. »
  function Rouvrir(t, ligne) {
    let i = ligne.e + 1;
    while (i > ligne.s && /[\s.]/.test(t[i - 1])) i--;
    const champ = '[' + ligne.k + ']';
    return { t: t.slice(0, i) + ' ; ' + champ + t.slice(i), s: i + 3, e: i + 2 + champ.length };
  }
  function NomNiveau(t, s) {
    const x = t.slice(debutLigne(t, s), s), d = x.indexOf(' : ');
    if (d < 0) return '';
    const n = x.slice(0, d).trim();
    return n.indexOf('[') >= 0 ? '' : n;
  }
  function NiveauxAttendus(config) {
    const c = String(config || '').toLowerCase();
    if (c.indexOf('trois') >= 0) return 3;
    if (c.indexOf('deux') >= 0 || c.indexOf('étage') >= 0 || c.indexOf('sous-sol') >= 0) return 2;
    return 1;
  }
  function NiveauParDefaut(n, config, appart) {
    const c = String(config || '').toLowerCase();
    if (appart) return ['', 'Au niveau inférieur', c.indexOf('trois') >= 0 ? 'Au niveau intermédiaire' : 'Au niveau supérieur', 'Au niveau supérieur'][n] || '';
    if (n === 1) return 'Au rez-de-chaussée';
    if (n === 2) return c.indexOf('sous-sol') >= 0 ? 'Au sous-sol' : c.indexOf('trois') >= 0 ? 'Au premier étage' : 'À l’étage';
    if (n === 3) return 'Au deuxième étage';
    return '';
  }
  // [{ etat: 'ok'|'cours'|'apres', nom, total }]
  function ResumeNiveaux(t, s, config, appart) {
    const l = lignesAvant(t, s);
    if (!l) return [];
    const r = l.map((x, i) => { const d = x.indexOf(' : '); return { etat: 'ok', nom: d > 0 ? x.slice(0, d).trim() : 'Niveau ' + (i + 1), total: SommeM2(x) }; });
    const n = r.length + 1;
    r.push({ etat: 'cours', nom: NomNiveau(t, s) || NiveauParDefaut(n, config, appart) || 'Niveau ' + n });
    const ap = NiveauxApres(t, s);
    ap.forEach((x, i) => { const d = x.indexOf(' : '); r.push({ etat: 'ok', nom: d > 0 ? x.slice(0, d).trim() : 'Niveau ' + (n + 1 + i), total: SommeM2(x) }); });
    for (let k = n + 1 + ap.length; k <= NiveauxAttendus(config); k++) r.push({ etat: 'apres', nom: NiveauParDefaut(k, config, appart) || 'Niveau ' + k });
    return r;
  }

  // ---------- totaux ----------
  // surfaces habitables « (12,50 m²) » d'une ligne (les surfaces annexes ne comptent pas)
  function SommeM2(ligne) {
    let tot = 0;
    const re = /\(([^)]*)\)/g; let m;
    while ((m = re.exec(ligne))) tot += val(SurfacesPiece(m[1]).hab.replace(/ /g, ''));
    return Math.round(tot * 100) / 100;
  }
  function AnnexesM2(ligne) {
    let tot = 0;
    const re = /\(([^)]*)\)/g; let m;
    while ((m = re.exec(ligne))) tot += val(SurfacesPiece(m[1]).utile.replace(/ /g, ''));
    return Math.round(tot * 100) / 100;
  }
  const EstLigneAnnexes = (l) => /^annexes/i.test(l.replace(/[\t\u000b ]/g, ' ').split(NBSP).join(' ').trimStart());
  function Totaux(textes) {
    let pieces = 0, annexes = 0;
    for (const t of textes) {
      if (!t || t.indexOf('comprenant :') < 0) continue;
      for (const l of t.split(FIN)) if (!EstLigneAnnexes(l)) { pieces += SommeM2(l); annexes += AnnexesM2(l); }
    }
    return { pieces: Math.round(pieces * 100) / 100, annexes: Math.round(annexes * 100) / 100 };
  }
  // « d'une surface habitable de 142,50 m² et de 10,20 m² de surface annexe » (retiré s'il n'y en a plus)
  function SurfaceAnnexe(t, tot) {
    const p = t.indexOf('surface habitable de ');
    if (p < 0) return t;
    let q = t.indexOf(M2, p);
    if (q < 0 || q - p >= 60) return t;
    q += 2;
    const fin = ' de surface annexe';
    let anc = '';
    if (t.substr(q, 7) === ' et de ') { const f = t.indexOf(fin, q); if (f > 0 && f - q < 40) anc = t.slice(q, f + fin.length); }
    const nouv = tot > 0.004 ? ' et de ' + nb(String(Math.round(tot * 100) / 100)) + NBSP + M2 + fin : '';
    return anc === nouv ? t : t.slice(0, q) + nouv + t.slice(q + anc.length);
  }

  // Boutons d'un clic : les plus saisies sur ce poste (2 fois au moins), puis les pièces courantes ; 8 au plus
  function Frequentes(opts, compte, k, appart, max) {
    max = max || 8;
    const r = [];
    const vrais = (opts || []).filter((o) => !o.startsWith('--')).map((o) => o.split('|')[0].trim()).filter(Boolean);
    vrais.map((x, i) => ({ x, n: compte(x) || 0, i })).filter((o) => o.n >= 2).sort((a, b) => b.n - a.n || a.i - b.i)
      .slice(0, max).forEach((o) => r.push(Maj1(o.x)));
    const d = k === '+ annexe'
      ? (appart ? ['balcon', 'loggia', 'terrasse', 'parking couvert', 'parking aérien', 'box', 'cave n°', 'cellier', 'jardin privatif']
        : ['garage', 'terrasse', 'terrasse couverte', 'piscine', 'abri de jardin', 'atelier', 'carport', 'dépendance', 'pool house', 'cave', 'balcon'])
      : ['Entrée', 'Séjour', 'Cuisine', 'Chambre', 'Salle d’eau', 'Salle de bains', 'WC', 'Dressing', 'Bureau', 'Cellier', 'Dégagement'];
    for (const o of d) {
      if (r.length >= max) break;
      if (r.some((x) => x.toLowerCase() === o.toLowerCase())) continue;
      const w = vrais.find((x) => x.toLowerCase() === o.toLowerCase());
      if (w) r.push(Maj1(w));
    }
    return r;
  }

  // Toutes les pièces (ou annexes) de la liste, des plus fréquentes aux moins fréquentes :
  // d'abord celles que la personne utilise le plus, puis l'ordre habituel d'une visite, puis le reste de la liste
  function Toutes(opts, compte, k, appart) {
    const vrais = (opts || []).filter((o) => !o.startsWith('--') && !o.startsWith(';')).map((o) => o.split('|')[0].trim()).filter(Boolean);
    const d = k === '+ annexe'
      ? (appart ? ['balcon', 'loggia', 'terrasse', 'parking couvert', 'parking aérien', 'box', 'cave n°', 'cellier', 'jardin privatif']
        : ['garage', 'terrasse', 'terrasse couverte', 'piscine', 'abri de jardin', 'atelier', 'carport', 'dépendance', 'pool house', 'cave', 'balcon'])
      : ['Entrée', 'Séjour', 'Cuisine', 'Chambre', 'Salle d’eau', 'Salle de bains', 'WC', 'Dressing', 'Séjour avec cuisine ouverte', 'Bureau',
        'Cellier', 'Dégagement', 'Salon', 'Salle à manger', 'Buanderie', 'Suite parentale', 'Palier', 'Mezzanine', 'Placard'];
    const rang = (x) => { const i = d.findIndex((o) => o.toLowerCase() === x.toLowerCase()); return i < 0 ? d.length : i; };
    const vus = new Set();
    return vrais.map((x, i) => ({ x, n: compte(x) || 0, r: rang(x), i }))
      .sort((a, b) => (b.n >= 2 ? b.n : 0) - (a.n >= 2 ? a.n : 0) || a.r - b.r || a.i - b.i)
      .map((o) => Maj1(o.x)).filter((x) => !vus.has(x.toLowerCase()) && vus.add(x.toLowerCase()));
  }

  // Différences d'un texte à l'autre, paragraphe par paragraphe quand leur nombre ne change pas
  // -> opérations { pos, len, txt } à appliquer de la fin vers le début
  function Ecarts(ancien, nouveau) {
    if (ancien === nouveau) return [];
    const la = ancien.split(FIN), lb = nouveau.split(FIN);
    if (la.length !== lb.length) return [T.Difference(ancien, nouveau)];
    const ops = [];
    let pos = 0;
    for (let i = 0; i < la.length; i++) {
      if (la[i] !== lb[i]) { const d = T.Difference(la[i], lb[i]); ops.push({ pos: pos + d.pos, len: d.len, txt: d.txt }); }
      pos += la[i].length + 1;
    }
    return ops.reverse();
  }

  const P = { TexteSurfaces, SurfacesPiece, CouperSurface, Segment, SansNumero, Numeroter, Renumeroter, Ajouter, Modifier,
    Remplacer, FinListe, NouveauNiveau, NumeroNiveau, NiveauxApres, LignesFaites, Rouvrir, NomNiveau, NiveauxAttendus, NiveauParDefaut, ResumeNiveaux, SommeM2,
    AnnexesM2, Totaux, SurfaceAnnexe, Frequentes, Toutes, Ecarts };
  if (typeof module !== 'undefined' && module.exports) module.exports = P;
  else racine.Pieces = P;
})(this);
