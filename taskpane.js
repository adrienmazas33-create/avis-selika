/* Avis Sélika — complément web PowerPoint (Office.js).
   Jalon 1 : nouvel avis à partir du modèle, champs verts remplis un par un dans le panneau
   (Valider, Précédent, Passer, Laisser vide, Retirer la phrase), recopie partout, repères compatibles avec le VBA.
   Les règles de texte sont dans texte.js (portées d'Avis.bas). */
'use strict';
const VERSION = '0.19.0';
const A = window.Adresse;
const P = window.Pieces;
const T = window.Texte;

// Listes de choix : listes.txt du complément (copie publique, conseillers fictifs) en attendant
// celles de l'agence (SharePoint, jalon 5 : adresse à mettre dans localStorage « avisListesURL »).
let LST = { listes: {}, multi: new Set() };
// Données de l'agence (SharePoint), si la connexion est faite ; null sinon
const AG = () => (window.Agence && window.msal ? window.Agence : null);
async function texteAgence(nom) {
  const ag = AG();
  if (!ag || !ag.connecte()) return null;
  try { return await ag.texte(nom); } catch (e) { log(`${nom} (agence) : ${e.message}`, true); return null; }
}
async function chargerListes() {
  const t = await texteAgence('Listes.txt');
  if (t) { LST = T.LireListes(t); log(`Listes : ${Object.keys(LST.listes).length} (SharePoint de l’agence)`); return; }
  const urls = [localStorage.getItem('avisListesURL'), 'listes.txt?t=' + Date.now()].filter(Boolean);
  for (const u of urls) {
    try {
      const r = await fetch(u, { cache: 'no-store' });
      if (!r.ok) throw new Error('HTTP ' + r.status);
      LST = T.LireListes(await r.text());
      log(`Listes : ${Object.keys(LST.listes).length} (${u.split('?')[0]})`);
      return;
    } catch (e) { log(`Listes introuvables à ${u.split('?')[0]} : ${e.message}`, true); }
  }
}
// Registre des copropriétés : donnée de l'agence, jamais dans le dépôt public. Lu à l'adresse privée
// (localStorage « avisRegistreURL », SharePoint au jalon 5) ou, en essai local, dans prive/coproprietes.txt.
let REG = null;
// Le registre est refait chaque mois par le panneau, d'après internet (registre.js) : la copie du poste
// (localStorage « avisRegistre ») sert tant qu'elle est plus récente que le fichier de l'agence.
const REG_JOURS = 30;
async function chargerRegistre() {
  let t = '', src = '';
  try { t = await texteAgence('Coproprietes du Bassin.txt') || ''; if (t) src = 'SharePoint de l’agence'; } catch (e) { /* (hors connexion) */ }
  if (!t) {
    const urls = [localStorage.getItem('avisRegistreURL'), 'prive/coproprietes.txt?t=' + Date.now()].filter(Boolean);
    for (const u of urls) {
      try { const r = await fetch(u, { cache: 'no-store' }); if (r.ok) { t = await r.text(); src = u.split('?')[0]; break; } } catch (e) { /* (suivante) */ }
    }
  }
  const poste = localStorage.getItem('avisRegistre') || '';
  const date = x => (window.Registre && x && Registre.DateExtrait(x)) || null;
  if (poste && (!t || (date(poste) || 0) > (date(t) || 0))) { t = poste; src = 'mis à jour sur ce poste'; }
  if (t) { REG = A.LireRegistre(t); log(`Registre des copropriétés : ${REG.lignes.length} lignes (${src}, extrait du ${(date(t) || new Date(0)).toLocaleDateString('fr-FR')})`); }
  else log('Registre des copropriétés : absent');
  const d = date(t);
  if (!E.essai && window.Registre && (!d || Date.now() - d > REG_JOURS * 864e5)) majRegistre();   // (en arrière-plan)
}
async function majRegistre() {
  if (majRegistre.enCours) return;
  majRegistre.enCours = true;
  try {
    const t = await Registre.Construire();
    try { localStorage.setItem('avisRegistre', t); } catch (e) { /* (place) */ }
    REG = A.LireRegistre(t);
    log(`Registre des copropriétés mis à jour : ${REG.lignes.length} lignes`);
  } catch (e) { log('Registre des copropriétés : mise à jour impossible (' + e.message + '), le précédent reste utilisé'); }
  finally { majRegistre.enCours = false; }
}
// Résidences apprises par ce poste (adresses absentes du registre)
function posteResidences() { try { return JSON.parse(localStorage.getItem('avisResidences') || '{}'); } catch (e) { return {}; } }
function retenirResidence(nom) {
  const r = A.ARetenir(REG, nom, E.tags.ADRESSE, E.cpPropose || E.tags.CPVILLE);
  if (!r || E.essai) return;
  const m = posteResidences(); m[r[0]] = r[1];
  localStorage.setItem('avisResidences', JSON.stringify(m));
}
const connues = () => LST.listes['résidences connues'] || [];
const cpvAvis = () => E.cpPropose || E.tags.CPVILLE || '';
// Résidence proposée pour l'adresse de l'avis (choisie par son nom, déjà saisie, sinon registre / poste / agence)
function residenceProposee() {
  if (E.tags.RESCHOISIE) return E.tags.RESCHOISIE;
  if (E.tags.RESIDENCE) return E.tags.RESIDENCE;
  if (!E.tags.ADRESSE) return '';
  return A.ResidenceConnue(REG, posteResidences(), connues(), E.tags.ADRESSE, cpvAvis());
}
// Copropriété de l'avis (choisie par son nom, sinon celle de l'adresse sauf si elle porte un autre nom)
function coproAvis(n) {
  let l = E.tags.COPRO;
  if (!l) {
    l = A.CoproLigne(REG, E.tags.ADRESSE, cpvAvis());
    if (!l || A.AutreCopro(l, E.tags.RESIDENCE)) return '';
  }
  return (l.split('|')[n] || '').trim();
}
function aideCopro(k) {
  const nom = coproAvis(2), lots = coproAvis(3), hab = coproAvis(4), sta = coproAvis(5), per = coproAvis(6), reg = coproAvis(7);
  if (!lots) return '';
  const x = 'Registre des copropriétés' + (nom ? ` (${nom})` : '') + ' : ';
  if (k.startsWith('nombre de lots')) return x + `${lots} lots, dont ${hab} d’habitation et ${sta} de stationnement. Entrée pour garder, ou corrigez d’après le PV d’AG.`;
  if (k === 'année de l’immeuble' && (per || reg))
    return x + (per ? 'construit ' + per : '') + (per && reg ? ' ; ' : '') + (reg ? 'règlement de copropriété de ' + reg : '') + '. Tapez l’année (ex. : 1994).';
  return '';
}
async function lireTags(ctx) {
  const noms = [...new Set(['TYPE', 'PHOTO', 'AVIS_FAITS'].concat(T.NOMS_MEMOIRE))];
  const it = noms.map((n) => { const t = ctx.presentation.tags.getItemOrNullObject(n); t.load('value'); return t; });
  await ctx.sync();
  E.tags = {};
  noms.forEach((n, i) => { E.tags[n] = it[i].isNullObject ? '' : it[i].value; });
  surfacesDuTexte();
}
// avancement gardé dans l'avis (pages des champs déjà remplis) : en rouvrant un avis commencé,
// la barre et le pourcentage reprennent où on en était
async function garderAvancement(ctx) {
  const avant = E.tags.AVIS_FAITS || '';
  if (!E.avancementLu && !E.faits.length && avant) E.faits = avant.split(',').map(Number).filter(Boolean).map((page) => ({ page, lab: '', v: '' }));
  E.avancementLu = true;   // (une seule fois, à l'ouverture : « Précédent » jusqu'au début ne doit pas tout recharger)
  const now = E.faits.map((x) => x.page).join(',');
  if (now === avant) return;
  if (now) ctx.presentation.tags.add('AVIS_FAITS', now); else ctx.presentation.tags.delete('AVIS_FAITS');
  await ctx.sync();
  E.tags.AVIS_FAITS = now;
}
// surface habitable et terrain : ce qui est écrit dans l'avis fait foi (corrigé à la main dans la diapo, par ex.)
function surfacesDuTexte() {
  const t = (E.textes || []).filter(Boolean).join('\n');
  const lire = (re) => { const m = re.exec(t); return m ? m[1].replace(/[\s\u00a0\u202f]+/g, ' ').trim() : ''; };
  const sh = lire(/surface habitable de ([0-9][0-9\s\u00a0\u202f.,]*?)\s*m²/i);
  const te = lire(/parcelle de ([0-9][0-9\s\u00a0\u202f.,]*?)\s*m²/i);
  if (sh) E.tags.SH = sh;
  if (te) E.tags.TERRAIN = te;
}

// Habitudes (les choix les plus pris remontent en tête), gardées sur ce poste
function habitudes() { try { return JSON.parse(localStorage.getItem('avisHabitudes') || '{}'); } catch (e) { return {}; } }
function noterHabitude(cl, v) {
  const opts = LST.listes[cl];
  if (!opts || E.essai) return;
  const h = habitudes();
  for (const o of opts) {
    const x = T.SansDetail(o);
    if (!T.EstTitre(o) && x && v.toLowerCase().indexOf(x.toLowerCase()) >= 0) h[cl + '|' + x] = (h[cl + '|' + x] || 0) + 1;
  }
  localStorage.setItem('avisHabitudes', JSON.stringify(h));
}
const TEXTE_TYPES = ['GeometricShape', 'TextBox', 'Placeholder', 'Callout', 'Freeform'];
const VERT_CHAMP = '#2E7D57';   // texte des champs
const MARQUE = '#E3F1E9';       // surlignage des champs
const FIN_LIGNE = /[\r\n\v\u000b]/;
let HL = false;                 // l'API sait-elle lire et poser le surlignage ?

const $ = (id) => document.getElementById(id);

// ---------- journal (aussi écrit dans le document pendant un essai, repère JOURNAL_ESSAI) ----------
const JOURNAL = [];
function log(msg, err) {
  const li = document.createElement('li');
  li.textContent = msg;
  if (err) li.className = 'err';
  $('journal').prepend(li);
  JOURNAL.push((err ? '!! ' : '') + msg);
  if (err) console.error(msg); else console.log(msg);
}
async function ecrireJournal() {
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.tags.add('JOURNAL_ESSAI', JOURNAL.join(' || ').slice(-6000));
    await ctx.sync();
  });
}
function message(t) { $('message').textContent = t || ''; $('message').hidden = !t; if (t) { const m = document.querySelector('main'); if (m) m.scrollTop = 0; } }

async function garde(f) {
  document.body.classList.add('occupe');
  try { return await f(); } catch (e) {
    log('Erreur : ' + (e.message || e) + (e.debugInfo ? ' — ' + JSON.stringify(e.debugInfo) : ''), true);
    message('Erreur : ' + (e.message || e));
  } finally { document.body.classList.remove('occupe'); }
}

// ---------- état du pas à pas ----------
// pos = {iSl, iSh, saut} : diapo, forme (dans l'ordre de lecture), nombre de champs « passés » au début de la forme
const E = { pos: { iSl: 0, iSh: 0, saut: 0 }, pile: [], faits: [], dernier: '', saute: false, champ: null, precedente: null, sig: '',
  tags: {}, cpPropose: '', adrProp: null };

// ---------- lecture du document ----------
// [{id, n, formes: [{shape, cle, type, top, left, tr, text}]}], formes dans l'ordre de lecture (comme Formes + Ordre du VBA)
async function lireAvis(ctx) {
  const slides = ctx.presentation.slides;
  slides.load('items/id');
  await ctx.sync();
  const listes = slides.items.map((s) => { const c = s.shapes; c.load('items/id,items/name,items/type,items/left,items/top'); return c; });
  await ctx.sync();
  const groupes18 = Office.context.requirements.isSetSupported('PowerPointApi', '1.8');
  const pages = slides.items.map((s, i) => ({ id: s.id, n: i + 1, brut: [] }));
  const groupes = [];
  slides.items.forEach((s, i) => {
    for (const sh of listes[i].items) {
      if (sh.type === 'Group') {
        if (!groupes18) continue;
        const c = sh.group.shapes;
        c.load('items/id,items/name,items/type,items/left,items/top');
        const g = { groupe: true, c, cleG: s.id + '/' + sh.id };
        pages[i].brut.push(g);
        groupes.push(g);
      } else pages[i].brut.push({ shape: sh, cle: s.id + '/' + sh.id });
    }
  });
  if (groupes.length) await ctx.sync();
  const aLire = [];
  for (const p of pages) {
    const formes = [];
    for (const b of p.brut) {
      const membres = b.groupe ? b.c.items.map((sh) => ({ shape: sh, cle: b.cleG + '/' + sh.id })) : [b];
      for (const m of membres) {
        const f = { shape: m.shape, cle: m.cle, type: m.shape.type, top: m.shape.top, left: m.shape.left, name: m.shape.name, text: null };
        if (TEXTE_TYPES.includes(f.type)) { f.tr = f.shape.textFrame.textRange; f.tr.load('text'); aLire.push(f); }
        formes.push(f);
      }
    }
    p.formes = T.Ordre(formes);
    delete p.brut;
  }
  await ctx.sync();
  for (const f of aLire) f.text = f.tr.text;
  return pages;
}

function trouverForme(doc, cle) {
  for (const p of doc) for (const f of p.formes) if (f.cle === cle) return f;
  return null;
}

// Champ suivant à partir de pos (Prochain du VBA ; les photos viendront au jalon 5)
function prochain(doc, pos) {
  let { iSl, iSh, saut } = pos;
  while (iSl < doc.length) {
    const fs = doc[iSl].formes;
    while (iSh < fs.length) {
      const f = fs[iSh];
      if (f.name === NOM_PHOTO && !(E.tags || {}).PHOTO) {
        if (saut < 1) return { iSl, iSh, saut, forme: f, s: -1, e: -1, lab: 'photo de la façade', k: 'photo de la façade', page: doc[iSl], photo: true };
      } else if (f.text) {
        const cs = T.Champs(f.text);
        if (saut < cs.length) {
          const c = cs[saut];
          const lab = f.text.slice(c.s + 1, c.e);
          return { iSl, iSh, saut, forme: f, s: c.s, e: c.e, lab, k: T.Cle(lab), page: doc[iSl] };
        }
      }
      iSh++; saut = 0;
    }
    iSl++; iSh = 0; saut = 0;
  }
  return null;
}

// libellé d'un champ ; une distance dit de quel lieu il s'agit (« Distance de la plage »)
function nomChamp(c) { return c.photo ? 'Photo de la façade' : T.LibelleDe(c.forme && c.forme.text, c.s, c.lab); }

// Tous les champs encore à remplir, dans l'ordre
function champsRestants(doc) {
  const r = [];
  let p = { iSl: 0, iSh: 0, saut: 0 }, c;
  while ((c = prochain(doc, p)) && r.length < 300) {
    r.push(c);
    p = { iSl: c.iSl, iSh: c.iSh, saut: c.saut + 1 };
  }
  return r;
}

// ---------- écriture : remplacement en gardant la mise en forme du texte voisin (RemplacerPlage du VBA) ----------
// La valeur est écrite « à partir » d'un caractère voisin hors champ, dont elle prend toute la mise en forme
// (pas de surlignage, pas de vert). Le champ est ensuite effacé.
function estNormal(t, i, champs) {
  return i >= 0 && i < t.length && !FIN_LIGNE.test(t[i]) && !champs.some((c) => i >= c.s && i <= c.e);
}

async function remplacerPlage(ctx, f, pos, len, txt) {
  const t = f.text, champs = T.Champs(t);
  let j;
  if (txt === '') {
    if (len > 0) f.tr.getSubstring(pos, len).text = '';
  } else if (estNormal(t, pos - 1, champs)) {
    f.tr.getSubstring(pos - 1, len + 1).text = t[pos - 1] + txt;
  } else if (estNormal(t, pos + len, champs)) {
    f.tr.getSubstring(pos + len, 1).text = txt + t[pos + len];
    await ctx.sync();
    if (len > 0) f.tr.getSubstring(pos, len).text = '';
  } else if (txt !== '' && (j = voisinParagraphe(t, pos, len, champs)) >= 0) {
    // voisin ordinaire plus loin dans le paragraphe (« [+ pièce]. ») : sa mise en forme est reprise,
    // puis les champs réécrits au passage sont remis en vert
    let a, n;
    if (j < pos) { a = j; n = pos - j + txt.length; f.tr.getSubstring(j, pos + len - j).text = t.slice(j, pos) + txt; }
    else {
      const ajout = txt + t.slice(pos + len, j);
      f.tr.getSubstring(j, 1).text = ajout + t[j];
      await ctx.sync();
      f.tr.getSubstring(pos, j - pos).text = '';
      a = pos; n = ajout.length;
    }
    await ctx.sync();
    const nt = T.Appliquer(t, { pos, len, txt });
    for (const c of T.Champs(nt)) if (c.s < a + n && c.e >= a) await surligner(ctx, f, c.s, c.e - c.s + 1);
  } else {
    // aucun voisin ordinaire (champ seul dans son paragraphe) : couleur reprise d'un autre caractère de la forme
    f.tr.getSubstring(pos, len).text = txt;
    await ctx.sync();
    await commeLeTexte(ctx, f, pos, txt.length, champs);
  }
  await ctx.sync();
  await verifier(ctx, f, T.Appliquer(t, { pos, len, txt }));
}

// caractère ordinaire le plus proche dans le même paragraphe (à gauche d'abord), -1 s'il n'y en a pas
function voisinParagraphe(t, pos, len, champs) {
  for (let i = pos - 1; i >= 0 && !/[\r\n\v\u000b]/.test(t[i]); i--) if (estNormal(t, i, champs)) return i;
  for (let i = pos + len; i < t.length && !/[\r\n\v\u000b]/.test(t[i]); i++) if (estNormal(t, i, champs)) return i;
  return -1;
}

async function commeLeTexte(ctx, f, pos, len, champs) {
  const t = f.text;
  let i = -1;
  for (let j = 0; j < t.length; j++) if (estNormal(t, j, champs) && (j < pos || j >= pos + len) && t[j].trim()) { i = j; break; }
  const cible = f.tr.getSubstring(pos, len);
  let couleur = '#000000';
  if (i >= 0) {
    const ft = f.tr.getSubstring(i, 1).font;
    ft.load('color');
    await ctx.sync();
    couleur = ft.color || couleur;
  }
  cible.font.color = couleur;
  if (HL) {
    try { cible.font.highlightColor = null; await ctx.sync(); } catch (e) { log('Surlignage non retiré : ' + e.message, true); }
  }
}

// Relit le texte ; retire l'espace ajoutée par l'« espacement intelligent » de PowerPoint s'il y en a une
async function verifier(ctx, f, attendu) {
  f.tr.load('text');
  await ctx.sync();
  let vu = f.tr.text;
  if (vu !== attendu && vu.length === attendu.length + 1) {
    let i = 0;
    while (i < attendu.length && vu[i] === attendu[i]) i++;
    if (vu[i] === ' ' && vu.slice(i + 1) === attendu.slice(i)) {
      f.tr.getSubstring(i, 1).text = '';
      f.tr.load('text');
      await ctx.sync();
      vu = f.tr.text;
    }
  }
  if (vu !== attendu) log(`Texte inattendu dans « ${f.name} » : ${JSON.stringify(vu.slice(0, 120))}`, true);
  f.text = vu;
}

async function executer(ctx, f, ops) {
  for (const op of ops) await remplacerPlage(ctx, f, op.pos, op.len, op.txt);
}

async function surligner(ctx, f, s, len) {
  const r = f.tr.getSubstring(s, len);
  r.font.color = VERT_CHAMP;
  if (HL) r.font.highlightColor = MARQUE;
  await ctx.sync();
}

// ---------- repères ----------
async function lireRepere(ctx, nom) {
  const t = ctx.presentation.tags.getItemOrNullObject(nom);
  t.load('value');
  await ctx.sync();
  return t.isNullObject ? '' : t.value;
}

function champModifiable(k) {
  return !['', 'niveau', '+ pièce', '+ annexe'].includes(k);
}

// Repère AVIS_CHAMPS de la forme : champ, libellé et texte posé (même format que le VBA)
async function reponsesDe(ctx, f) {
  const t = f.shape.tags.getItemOrNullObject('AVIS_CHAMPS');
  t.load('value');
  await ctx.sync();
  if (t.isNullObject || !t.value) return [];
  return t.value.split(T.SEP_E).filter(Boolean).map((x) => x.split(T.SEP_C));
}
async function noterEntree(ctx, f, k, lab, v) {
  if (!champModifiable(k) || !v) return;
  const n = [k, lab, v].join(T.SEP_C);
  // (une seule réponse par champ dans un texte, la dernière ; sauf les lieux et les distances, un par ligne)
  const tous = (await reponsesDe(ctx, f)), garde_ = tous.filter((p) => k === 'repère' || k === 'distance' || p[0] !== k || p[2] === v);
  const deja = garde_.map((p) => p.join(T.SEP_C));
  if (deja.includes(n) && garde_.length === tous.length) return;
  if (deja.includes(n)) deja.splice(deja.indexOf(n), 1);
  f.shape.tags.add('AVIS_CHAMPS', deja.concat([n]).join(T.SEP_E));
  await ctx.sync();
}

async function memoriser(ctx, k, v) {
  const n = T.MEMOIRE[k];
  if (n) { ctx.presentation.tags.add(n, v); await ctx.sync(); }
  if (n === 'RESIDENCE') { await lireTags(ctx); retenirResidence(v); }
}

// ---------- poser, retirer ----------
async function poser(ctx, f, s, e, k, v, lab) {
  v = String(v).replace(/[\r\n]+/g, ' ').trim();
  if (!v) return retirer(ctx, f, s, e, k);
  if (k === 'nombre de lots de stationnement' && /^[0 ]+$/.test(v)) return retirer(ctx, f, s, e, k);
  v = T.Formater(k, v);
  lab = lab || f.text.slice(s + 1, e);   // (lab : réponse modifiée, il n'y a plus de crochets)
  const r = T.OperationsPoser(f.text, s, e, k, v);
  await executer(ctx, f, r.ops);
  await noterEntree(ctx, f, k, lab, r.valeur);
  await memoriser(ctx, k, v);
  await consequences(ctx, k, v);
  return v;
}

async function retirer(ctx, f, s, e, k) {
  const reps = (await reponsesDe(ctx, f)).map((p) => p[2]);
  await executer(ctx, f, T.RetirerChamp(f.text, s, e, k, reps));
  if (k === 'type d’appartement') await sansNiveaux(ctx);
  if (k === 'nom de la résidence') await retirerPartout(ctx, k);
  return '';
}

async function consequences(ctx, k, v) {
  if (k === 'type de bien') await remplirPartout(ctx, 'villa ou maison', /villa/i.test(v) ? 'villa' : 'maison');
  if (k === 'conseiller') {
    const c = T.Conseiller(LST.listes['conseiller'], v);
    if (c && c.tel) await remplirPartout(ctx, 'téléphone du conseiller', c.tel);
    if (c && c.mail) await remplirPartout(ctx, 'email du conseiller', c.mail);
    if (c && c.sexe) await votreConseiller(ctx, c.sexe === 'F');
    await imagesConseiller(ctx, c ? c.nom : v.trim());
  }
  if (k === 'configuration' && /plain-pied/i.test(v)) await retirerPartout(ctx, 'niveau');
  if (k === 'nom de la résidence') await poserLotsResidence(ctx, v);
  if (k === 'type d’appartement') {
    if (/triplex/i.test(v)) ctx.presentation.tags.add('CONFIG', 'sur trois niveaux');
    else if (/duplex/i.test(v)) ctx.presentation.tags.add('CONFIG', 'sur deux niveaux');
    else await sansNiveaux(ctx);
    await ctx.sync();
  }
  if (k === 'à proximité') await (MODIF.oui ? ajusterDistances(ctx, T.ReperesDe(v)) : poserReperes(ctx, T.ReperesDe(v)));
  if (T.EstPartout(k)) await remplirPartout(ctx, k, v);
}

// Lieux cochés « à proximité » (« des commerces, des plages et du port ») : un par ligne « Distance [repère] : … »,
// dans l'ordre ; il ne reste qu'à taper les distances. Les lignes en trop restent à remplir (ou à retirer).
async function poserReperes(ctx, lieux) {
  if (!lieux.length) return;
  const doc = await lireAvis(ctx);
  // plus de lieux que de lignes « Distance … » : la dernière ligne est recopiée autant de fois que nécessaire
  const avec = [];
  for (const p of doc) for (const f of p.formes) if (f.text) for (const c of T.Champs(f.text)) if (/^\[rep[eè]re\]$/i.test(f.text.slice(c.s, c.e + 1))) avec.push(f);
  const manque = lieux.length - avec.length;
  if (manque > 0 && avec.length) {
    const f = avec[avec.length - 1];
    const c = [...T.Champs(f.text)].filter((x) => /^\[rep[eè]re\]$/i.test(f.text.slice(x.s, x.e + 1))).pop();
    let a = c.s, b = c.e;
    while (a > 0 && !/[\r\n]/.test(f.text[a - 1])) a--;
    while (b < f.text.length - 1 && !/[\r\n]/.test(f.text[b + 1])) b++;
    const ligne = f.text.slice(a, b + 1), sep = /\r/.test(f.text) ? '\r' : '\n';
    await executer(ctx, f, [{ pos: b + 1, len: 0, txt: (sep + ligne).repeat(manque) }]);
    for (const x of T.Champs(f.text)) if (x.s > b) await surligner(ctx, f, x.s, x.e - x.s + 1);
    log(`Lignes de distance ajoutées : ${manque}`);
  }
  let i = 0;
  for (const p of doc) for (const f of p.formes) {
    if (!f.text) continue;
    let pos = 0, c;
    while (i < lieux.length && (c = T.ChercherChamp(f.text, pos, 'repère'))) {
      const lab = f.text.slice(c.s + 1, c.e);
      const r = T.OperationsPoser(f.text, c.s, c.e, 'repère', lieux[i++]);
      await executer(ctx, f, r.ops);
      await noterEntree(ctx, f, 'repère', lab, r.valeur);
      pos = c.s + r.valeur.length;
    }
  }
  if (i) log(`Repères posés depuis « à proximité » : ${lieux.slice(0, i).join(', ')}`);
  // autant de lignes « Distance … » que de lieux choisis : les lignes en trop sont retirées
  let n = 0;
  for (const p of doc) for (const f of p.formes) {
    let c;
    while (f.text && (c = T.ChercherChamp(f.text, 0, 'repère'))) {
      const avant = f.text;
      await executer(ctx, f, T.RetirerPhrase(f.text, c.s, c.e));
      if (f.text === avant) break;
      n++;
    }
  }
  if (n) log(`Lignes de distance en trop retirées : ${n}`);
}

// « Votre conseiller » / « Votre conseillère » selon la liste (H ou F)
async function votreConseiller(ctx, femme) {
  const doc = await lireAvis(ctx);
  for (const p of doc) for (const f of p.formes) {
    if (!f.text || f.text.length >= 25) continue;
    const i = f.text.indexOf('Votre conseill');
    if (i < 0) continue;
    const m = /^Votre conseill(ère|er)/.exec(f.text.slice(i));
    const voulu = femme ? 'ère' : 'er';
    if (m && m[1] !== voulu) await executer(ctx, f, [{ pos: i + 14, len: m[1].length, txt: voulu }]);
  }
}

// Nom de la résidence validé : s'il est au registre, les trois nombres de lots s'écrivent tout de suite (PoserLotsResidence)
async function poserLotsResidence(ctx, nom) {
  await lireTags(ctx);
  if (E.tags.TYPE !== 'appartement') return;
  const l = A.CoproDuNom(REG, connues(), nom, { copro: E.tags.COPRO, adresse: E.tags.ADRESSE, cpv: cpvAvis() });
  if (!l) return;
  const p = l.split('|');
  if (p.length < 6 || !(parseInt(p[3], 10) > 0)) return;
  ctx.presentation.tags.add('COPRO', l);
  await ctx.sync();
  const cles = ['nombre de lots', 'nombre de lots d’habitation', 'nombre de lots de stationnement'];
  for (let i = 0; i < 3; i++) if (p[3 + i].trim()) await remplirPartout(ctx, cles[i], p[3 + i].trim());
  log(`Lots du registre (${p[2].trim()}) : ${p[3].trim()} / ${p[4].trim()} / ${p[5].trim()}`);
}

async function sansNiveaux(ctx) {
  ctx.presentation.tags.add('CONFIG', 'de plain-pied');
  await ctx.sync();
  await retirerPartout(ctx, 'niveau');
}

// « à proximité » modifié après coup : les lignes « Distance … » suivent
async function ajusterDistances(ctx, lieux) {
  for (const p of await lireAvis(ctx)) for (const f of p.formes) {
    if (!f.text || f.text.indexOf('Distance ') < 0) continue;
    const nt = T.AjusterDistances(f.text, lieux);
    if (nt === f.text) continue;
    await ecrire(ctx, f, nt);
    for (const x of lieux) await noterEntree(ctx, f, 'repère', 'repère', x);
  }
}

// Ce qui est saisi une fois se recopie partout (RemplirPartout)
// (réponse modifiée après coup : les endroits où l'ancienne est écrite sont mis à jour aussi)
async function remplirPartout(ctx, k, v) {
  const doc = await lireAvis(ctx);
  let n = 0;
  for (const p of doc) for (const f of p.formes) {
    if (!f.text) continue;
    if (MODIF.oui) for (const x of (await repondus(ctx, f)).filter((y) => y.k === k).reverse()) {
      const r = T.OperationsPoser(f.text, x.s, x.e, k, v);
      if (r.valeur === x.v) continue;
      await executer(ctx, f, r.ops);
      await noterEntree(ctx, f, k, x.lab, r.valeur);
      n++;
    }
    let pos = 0, c;
    while ((c = T.ChercherChamp(f.text, pos, k))) {
      const lab = f.text.slice(c.s + 1, c.e);
      const r = T.OperationsPoser(f.text, c.s, c.e, k, v);
      await executer(ctx, f, r.ops);
      await noterEntree(ctx, f, k, lab, r.valeur);
      const op = r.ops.find((o) => o.champ);
      pos = op.pos + r.valeur.length;
      n++;
    }
  }
  if (n) log(`Recopié partout : ${k} (${n} fois)`);
}

async function retirerPartout(ctx, k) {
  const doc = await lireAvis(ctx);
  for (const p of doc) for (const f of p.formes) {
    if (!f.text) continue;
    if (MODIF.oui) for (const x of (await repondus(ctx, f)).filter((y) => y.k === k).reverse()) await executer(ctx, f, T.RetirerChamp(f.text, x.s, x.e, k, []));
    let c, garde = 0;
    while ((c = T.ChercherChamp(f.text, 0, k)) && garde++ < 20) await executer(ctx, f, T.RetirerChamp(f.text, c.s, c.e, k, []));
  }
}

// ---------- « Précédent » : instantané des textes et des repères avant chaque champ (Instantane du VBA) ----------
async function instantane(ctx, doc) {
  const textes = {};
  for (const p of doc) for (const f of p.formes) if (f.text !== null) textes[f.cle] = f.text;
  const tags = {};
  for (const n of T.NOMS_MEMOIRE) tags[n] = await lireRepere(ctx, n);
  return { pos: { ...E.pos }, textes, tags, faits: E.faits.length, dernier: E.dernier, reponse: null };
}

async function restaurer(ctx, snap) {
  const doc = await lireAvis(ctx);
  for (const p of doc) for (const f of p.formes) {
    const ancien = snap.textes[f.cle];
    if (ancien === undefined || f.text === ancien) continue;
    for (let essai = 0; essai < 3 && f.text !== ancien; essai++) {
      const op = T.Difference(f.text, ancien);
      await remplacerPlage(ctx, f, op.pos, op.len, op.txt);
      // les [champs] de la partie réécrite redeviennent verts
      for (const c of T.Champs(f.text)) if (c.e >= op.pos && c.s <= op.pos + op.txt.length) await surligner(ctx, f, c.s, c.e - c.s + 1);
    }
  }
  for (const n of T.NOMS_MEMOIRE) {
    if (snap.tags[n]) ctx.presentation.tags.add(n, snap.tags[n]);
    else { const t = ctx.presentation.tags.getItemOrNullObject(n); t.load('value'); await ctx.sync(); if (!t.isNullObject) ctx.presentation.tags.delete(n); }
  }
  await ctx.sync();
}

// ---------- le pas à pas ----------
function vue(nom) {
  for (const v of ['vAccueil', 'vChamp', 'vFin', 'vRelecture']) $(v).hidden = v !== nom;
  $('pied').hidden = nom !== 'vChamp';
  $('hPct').hidden = nom === 'vAccueil';
  // (version épurée : pages ‹ n › et menu ⋯ pendant le remplissage ; le bandeau de l'agence seulement à l'accueil)
  $('navPages').hidden = $('btnMenu').hidden = nom !== 'vChamp';
  $('hPage').hidden = nom === 'vChamp';
  $('bandeauAgence').hidden = nom !== 'vAccueil' || connecteAgence();
  // (accueil : mise en page centrée, icône de maison, pas de barre de progression)
  document.body.classList.toggle('accueil', nom === 'vAccueil');
  document.body.classList.toggle('finR', nom === 'vFin' || nom === 'vRelecture');
  document.body.classList.remove('sansTitre');   // (fin complète et relecture : pas de titre, la carte suffit)
  if (nom === 'vAccueil') { titreIcone('home-2'); majEtapes(null); }
  if (nom !== 'vChamp') $('etapeNom').textContent = '';
  if (nom !== 'vChamp') ouvrirMenu(false);
}
function connecteAgence() { const ag = AG(); return !!(ag && ag.connecte()); }
function ouvrirMenu(oui) {
  $('menu').hidden = !oui;
  $('btnMenu').classList.toggle('ouvert', oui);
  $('btnConnexionMenu').hidden = connecteAgence();
  if (oui) document.querySelector('main').scrollTop = 0;
}

async function suivant() {
  message('');
  E.modifCle = '';
  await PowerPoint.run(async (ctx) => {
    const t0 = performance.now();
    let doc = await lireAvis(ctx);
    E.textes = doc.flatMap((p) => p.formes.map((g) => g.text));
    await lireTags(ctx);          // (avant prochain : la photo déjà posée n'est plus demandée)
    await garderAvancement(ctx);
    let c = prochain(doc, E.pos);
    // (sécurité : le même champ revient alors qu'il a été traité -> on le saute)
    if (c && E.sig && E.sig === `${c.forme.cle}|${c.s}|${c.forme.text}`) { E.pos.saut++; c = prochain(doc, E.pos); }
    E.sig = '';
    if (!c && E.saute) { E.saute = false; E.pos = { iSl: 0, iSh: 0, saut: 0 }; c = prochain(doc, E.pos); }
    if (!c) { E.champ = null; afficherFin(doc); return; }
    E.pos = { iSl: c.iSl, iSh: c.iSh, saut: c.saut };
    const snap = await instantane(ctx, doc);
    E.pile.push(snap);
    E.champ = c;
    E.textes = doc.flatMap((p) => p.formes.map((g) => g.text));
    await lireTags(ctx);
    afficherChamp(doc, c);
    // montrer le champ dans l'avis : sa diapo et sa forme. (Pas le texte du champ : tant que le complément VBA est
    // installé, un champ sélectionné ouvre aussi sa fenêtre.)
    try {
      SEL.ignorerJusqu = Date.now() + 1500;
      ctx.presentation.setSelectedSlides([c.page.id]);
      await ctx.sync();
      ctx.presentation.slides.getItem(c.page.id).setSelectedShapes([c.forme.cle.split('/')[1]]);
      await ctx.sync();
    } catch (e) { /* (API trop ancienne : le panneau suffit) */ }
    setTimeout(() => champSaisie().focus(), 50);
    log(`→ ${T.LibelleChamp(c.lab)} (p. ${c.page.n}) prêt en ${Math.round(performance.now() - t0)} ms`);
  });
  // adresse choisie juste avant parmi les propositions : son code postal et sa ville se posent tout seuls
  if (E.champ && E.champ.k === 'code postal et ville' && E.cpPropose) {
    $('saisie').value = E.cpPropose;
    E.cpPropose = '';
    await repondre('ok');
  }
}

// ---------- style C : icône de chaque question, étapes (une par page) ----------
const ICONES_CHAMPS = [
  [/client|civilit/, 'user'], [/adresse|code postal|résidence/, 'map-pin'], [/conseiller/, 'id-badge-2'], [/date/, 'calendar'],
  [/photo/, 'camera'], [/type d’appartement|villa ou maison|type de bien|configuration/, 'home-2'], [/étage|niveau/, 'stairs'],
  [/immeuble|lots|copropriété|parties communes/, 'building-community'], [/année/, 'calendar'], [/surface|terrain/, 'ruler-2'],
  [/\+ pièce/, 'door'], [/\+ annexe/, 'car'], [/exposition/, 'sun'], [/vue/, 'eye'], [/menuiseries|vitrage|volets/, 'window'],
  [/chauffage|cheminée|poêle/, 'flame'], [/isolation/, 'home-cog'], [/sols/, 'layout-grid'], [/cuisine/, 'tools-kitchen-2'],
  [/pièces d’eau/, 'bath'], [/piscine/, 'pool'], [/équipements|prestations|travaux/, 'tool'], [/état|peintures|couverture|façades/, 'checks'],
  [/proximité|quartier|environnement/, 'map-2'], [/distance|repère/, 'walk'], [/prix/, 'currency-euro'],
];
function iconeDe(k) { for (const [re, ic] of ICONES_CHAMPS) if (re.test(k)) return ic; return 'pencil'; }
function titreIcone(ic) { $('hIcone').innerHTML = window.Icone ? Icone(ic, 18) : ''; }
// une barre par page de l'avis : faite, en cours, à venir
function majEtapes(doc, pageN, restants) {
  const d = $('etapesC');
  if (!doc) { d.innerHTML = ''; return; }
  const reste = new Set((restants || []).map((r) => r.page.n));
  // seulement les pages qui ont des champs à remplir (les pages de texte fixe ne comptent pas)
  E.pagesC = new Set([...(E.pagesC || []), ...reste, ...E.faits.map((x) => x.page)]);
  $('etapeNom').textContent = pageN ? nomPartie(doc, pageN) : '';
  d.innerHTML = doc.filter((p) => E.pagesC.has(p.n))
    .map((p) => `<span class="${p.n === pageN ? 'ici' : !reste.has(p.n) ? 'fait' : ''}" title="Page ${p.n}"></span>`).join('');
}

// nom de la partie d'une page : son titre, sinon celui de la dernière page titrée avant
function nomPartie(doc, n) {
  let nom = '';
  for (let i = doc.findIndex((p) => p.n === n); i >= 0 && !nom; i--) nom = nomPage(doc[i]);
  return nom;
}
// nom de la partie : le titre en haut de la page (« Description », « Environnement »…)
function nomPage(p) {
  if (!p || !p.formes) return '';
  for (const f of p.formes) {
    const t = (f.text || '').trim();
    if (t && t.length <= 40 && !/[\[\]\r\n\v]/.test(t) && !/sélika|immobilier/i.test(t)) return t;
  }
  return '';
}
// petite entrée en douceur quand la question change
function animer(el) { if (!el) return; el.classList.remove('entre'); void el.offsetWidth; el.classList.add('entre'); }

// ---------- prix du quartier (ventes DVF autour du bien) : une aide pour le conseiller, rien n'est écrit dans l'avis ----------
const QU = { cle: '', res: null, ouvert: false };
const euros = (n) => Math.round(n).toLocaleString('fr-FR').replace(/\s/g, ' ');
async function montrerQuartier(oui) {
  const d = $('prixQuartier');
  if (!d) return;
  d.hidden = !oui || E.essai || !window.Quartier;
  if (d.hidden) return;
  const adr = [E.tags.ADRESSE, E.tags.CPVILLE].filter((x) => x && !/[\[\]]/.test(x)).join(' ');
  const type = E.tags.TYPE === 'appartement' ? 'appartement' : 'maison';
  const sh = parseFloat(String(E.tags.SH || '').replace(/\s/g, '').replace(',', '.'));
  if (!adr) { d.innerHTML = '<span class="qGris">Prix du quartier : l’adresse du bien n’est pas encore remplie.</span>'; return; }
  const cle = [adr, type, sh].join('|');
  if (QU.cle !== cle) {
    QU.cle = cle; QU.res = null;
    d.innerHTML = '<div class="qAttente"><span class="pts"><i></i><i></i><i></i></span>Recherche des ventes proches</div>'
      + '<div class="sk" style="width:55%;height:16px;margin-top:10px"></div><div class="sk" style="width:85%"></div><div class="sk" style="width:70%"></div>';
    try { QU.res = await Quartier.Quartier(adr, type, sh); }
    catch (e) { QU.res = { erreur: e.message }; log('Prix du quartier : ' + e.message, true); }
    if (QU.cle !== cle) return;
  }
  dessinerQuartier();
  if (QU.ouvert) chercherAdresses();
}
// les adresses se cherchent seulement quand la liste des ventes est ouverte
async function chercherAdresses() {
  const r = QU.res;
  if (!r || !r.retenues || r.adresses) return;
  r.adresses = 'cours';
  dessinerQuartier();
  try { const x = await Quartier.Adresses(r.retenues); r.adresses = x.ko && x.ko === x.sections ? 'erreur' : 'ok'; if (x.ko) log(`Adresses des ventes : ${x.ko} section(s) sur ${x.sections} sans réponse`, true); }
  catch (e) { r.adresses = 'erreur'; log('Adresses des ventes : ' + e.message, true); }
  if (QU.res === r) dessinerQuartier();
}
function dessinerQuartier() {
  const d = $('prixQuartier'), r = QU.res;
  if (!r) return;
  if (r.erreur) { d.innerHTML = '<span class="qGris">Prix du quartier indisponible pour le moment.</span>'; return; }
  const genre = r.type === 'appartement' ? 'appartements' : 'maisons';
  if (!r.mediane) { d.innerHTML = `<span class="qGris">Trop peu de ventes de ${genre} à moins de ${r.rayon} m pour donner un prix.</span>`; return; }
  const an = (x) => x.slice(0, 4);
  const MOIS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
  const mois = (x) => MOIS[Number(x.slice(5, 7)) - 1] + ' ' + an(x);
  let h = `<div class="qTete">${window.Icone ? Icone('map-pin', 16) : ''}<span>${r.n} ventes ${genre === 'maisons' ? 'de maisons' : 'd’appartements'}${r.proches ? ' de taille proche' : ''} à moins de ${r.rayon} m, depuis ${an(r.depuis)}</span></div>`
    + `<div class="qPrix"><b>${euros(r.mediane)} €/m²</b><small>médian</small></div>`
    + `<div class="qFourch">la moitié entre ${euros(r.bas)} et ${euros(r.haut)} €/m²</div>`;
  if (r.estimation) h += `<div class="qEstim">Pour ${String(E.tags.SH).replace('.', ',')} m² : environ <b>${euros(r.estimation)} €</b></div>`;
  // toutes les ventes qui font le prix, de la plus récente à la plus ancienne, avec leur adresse
  const esc = (x) => String(x).replace(/[&<>"]/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[ch]);
  const ville = String(E.tags.CPVILLE || '').replace(/^\d+\s*/, '');
  const memeVille = (c) => T.SansAccent(c).replace(/-/g, ' ') === T.SansAccent(ville).replace(/-/g, ' ').trim();
  const ou = (v) => (r.adresses === 'cours' ? '<i class="sk"></i>' : v.adresse ? `<b>${esc(v.adresse)}${v.commune && ville && !memeVille(v.commune) ? ', ' + esc(v.commune) : ''}</b>`
    : `<b class="qSans">${r.adresses === 'erreur' ? 'Adresse indisponible' : 'Adresse non communiquée'}</b>`);
  if (QU.ouvert) h += '<ul class="qListe">' + r.retenues.map((v) =>
    `<li><div>${ou(v)}<small>${euros(v.surface)} m² · ${mois(v.date)}</small></div><span><b>${euros(v.prix)} €</b><small>${euros(v.m2)} €/m²</small></span></li>`).join('') + '</ul>';
  h += `<button class="lien qPlus">${QU.ouvert ? 'Masquer les ventes' : `Voir les ${r.n} ventes et leurs adresses`}</button>`
    + '<div class="qSource">Source : DVF (ventes enregistrées), Cerema et data.gouv.fr. Repère indicatif, sans l’état ni la vue du bien.</div>';
  d.innerHTML = h;
  d.querySelector('.qPlus').onclick = () => { QU.ouvert = !QU.ouvert; dessinerQuartier(); if (QU.ouvert) chercherAdresses(); };
}

function champSaisie() { return E.champ && E.champ.k.startsWith('autres') ? $('saisieLongue') : $('saisie'); }

function afficherChamp(doc, c) {
  lancerParcelle();
  vue('vChamp');
  document.querySelector('main').scrollTop = 0;
  const restants = champsRestants(doc);
  const total = restants.length + E.faits.length;
  const pct = total ? Math.round(100 * E.faits.length / total) : 100;
  $('hPage').textContent = `Page ${c.page.n} · Votre avis de valeur`;
  ouvrirMenu(false);
  // ‹ n › : page précédente / suivante qui a encore des champs à remplir
  const pagesR = [...new Set(restants.map((r) => r.page.n))];
  const prec = restants.filter((r) => r.page.n < c.page.n).pop();
  const suiv = restants.find((r) => r.page.n > c.page.n);
  const avant = prec && restants.find((r) => r.page.n === prec.page.n);
  $('btnPageN').textContent = 'p. ' + c.page.n;
  $('btnPageN').title = `${pagesR.length} page${pagesR.length > 1 ? 's' : ''} à compléter : toutes les pages`;
  $('btnPagePrec').disabled = !avant; $('btnPageSuiv').disabled = !suiv;
  $('btnPagePrec').onclick = () => avant && garde(() => aller(avant));
  $('btnPageSuiv').onclick = () => suiv && garde(() => aller(suiv));
  const nivNom = c.k === '+ pièce' ? P.NomNiveau(c.forme.text, c.s) : '';
  titreIcone(c.photo ? 'camera' : iconeDe(c.k));
  animer(document.querySelector('#vChamp .carte'));
  majEtapes(doc, c.page.n, restants);
  $('hTitre').textContent = nomChamp(c) + (nivNom ? ' · ' + nivNom.charAt(0).toLowerCase() + nivNom.slice(1) : '');
  $('hPctN').textContent = pct + ' %';
  $('hRestants').textContent = `${restants.length} à remplir`;
  $('barre').style.width = pct + '%';
  $('rappel').textContent = E.dernier;
  $('aide').textContent = aideDe(c.k);
  $('aide').hidden = !$('aide').textContent;
  const ph = c.photo ? '' : T.PhraseContexte(c.forme.text, c.s, c.e);
  $('phrase').textContent = ph;
  $('blocPhrase').hidden = !ph;
  const long = c.k.startsWith('autres');
  $('saisie').hidden = long || !!c.photo; $('saisieLongue').hidden = !long;
  $('blocPhoto').hidden = !c.photo;
  if (c.photo) preparerPhoto();
  let v = T.ValeurParDefaut(c.k);
  if (c.k === 'nom de la résidence') v = residenceProposee();
  if (c.k === 'nombre de lots') v = coproAvis(3);
  if (c.k === 'nombre de lots d’habitation') v = coproAvis(4);
  if (c.k === 'nombre de lots de stationnement') v = coproAvis(5);
  if (CHAMPS_PARCELLE.includes(c.k) && !v) v = valeurParcelle(c.k, PA.res);
  if (c.k === 'adresse') E.adrProp = null;
  if (c.k === 'niveau') v = P.NiveauParDefaut(P.NumeroNiveau(c.forme.text, c.s), E.tags.CONFIG, E.tags.TYPE === 'appartement');
  if (E.precedente && E.precedente.act === 'ok' && E.precedente.v.trim()) v = E.precedente.v;
  champSaisie().value = v;
  preparerChoix(c.k, v);
  if (c.k === 'adresse') preparerAdresses();
  if (!champSaisie().placeholder) champSaisie().placeholder = indiceDe(c.k);
  montrerQuartier(c.k === 'prix bas' || c.k === 'prix haut');
  proposerParcelle(c);
  $('blocPieces').hidden = !EST_PIECES(c.k);
  if (!EST_PIECES(c.k)) $('vChamp').classList.remove('modePieces');
  $('btnValider').textContent = EST_PIECES(c.k) ? 'Ajouter ›' : c.photo ? 'Insérer la photo ›' : c.modif ? 'Modifier ›' : 'Valider ›';
  if (EST_PIECES(c.k)) preparerPieces(c);
  // date de l'échange : case « recontacté »
  const avecCase = c.k === 'date de l’échange' && !c.modif;
  $('blocCase').hidden = !avecCase;
  $('caseTexte').textContent = 'Client d’accord pour être recontacté';
  $('caseV').checked = !(E.precedente && E.precedente.act === 'ok' && E.precedente.caseV === false);
  E.precedente = null;
  piedModif(c);
  $('btnPrecedent').disabled = !c.modif && E.pile.length < 2 && !(EST_PIECES(c.k) && piecesSurLaLigne());
  // sur cette page : champs faits, celui-ci, ceux qui restent
  const ul = $('surPage');
  ul.innerHTML = '';
  const ici = E.faits.filter((x) => x.page === c.page.n && x.lab);   // (avancement repris à l'ouverture : sans libellés, pas listé)
  for (const x of ici) {
    const li = ligne(x.lab, x.v, 'fait va');
    li.title = 'Modifier';
    li.onclick = () => garde(() => modifier({ page: c.page.n, lab: x.lab }));
    ul.appendChild(li);
  }
  const reste = restants.filter((r) => r.page.n === c.page.n);
  for (const r of reste) {
    const moi = r.forme.cle === c.forme.cle && r.s === c.s;
    const li = ligne(nomChamp(r), '', moi ? 'ici' : 'reste');
    if (!moi) li.onclick = () => garde(() => aller(r));
    ul.appendChild(li);
  }
  $('surPageN').textContent = c.modif ? '' : `${ici.length + 1} / ${ici.length + reste.length}`;
  // les autres pages qui ont encore des champs : un clic va au premier
  const pg = $('autresPages');
  if (pg) {
  pg.innerHTML = '';
  const parPage = new Map();
  for (const r of restants) if (r.page.n !== c.page.n) { const x = parPage.get(r.page.n); if (x) x.n++; else parPage.set(r.page.n, { r, n: 1 }); }
  for (const [n, x] of parPage) {
    const b = document.createElement('button'); b.className = 'puce';
    b.innerHTML = `<b>Page ${n}</b> · ${x.n}`;
    b.title = `${x.n} champ${x.n > 1 ? 's' : ''} à remplir, à commencer par « ${nomChamp(x.r)} »`;
    b.onclick = () => garde(() => aller(x.r));
    pg.appendChild(b);
  }
  pg.parentElement.hidden = !parPage.size;
  }
  const ens = prochain(doc, { iSl: c.iSl, iSh: c.iSh, saut: c.saut + 1 });
  $('ensuite').textContent = 'Ensuite → ' + (ens ? nomChamp(ens) : 'fin de l’avis');
}

const SANS_LISTE = new Set();
const EST_PIECES = (k) => k === '+ pièce' || k === '+ annexe';

// ---------- liste de choix sous la saisie (une ou plusieurs réponses) ----------
const CH = { cl: '', opts: [], multi: false, montres: [], cur: -1, sel: new Map() };   // sel : choix coché -> année

// « toiture refaite en 2019 » : l'année revient dans sa case
function anneeDe(v, o) {
  if (!T.AvecAnnee(o)) return '';
  const m = /^ en (\d{4})/.exec(v.slice(v.indexOf(T.TexteChoix(o, '')) + T.TexteChoix(o, '').length));
  return m ? m[1] : '';
}
function preparerChoix(k, v) {
  const cl = SANS_LISTE.has(k) ? '' : T.CleListe(k);
  let base = cl && LST.listes[cl];
  // une seule salle d'eau ou de bains : les choix au singulier (« moderne », « rénovée »)
  if (cl === 'pièces d’eau' && base && unePieceDeau()) base = base.map((o) => (T.EstTitre(o) ? o : T.Singulier(o)));
  // étage : les étages numérotés de la liste deviennent une rangée de numéros (immeubles jusqu'à 10 étages et plus)
  // choix numérotés en rangées de numéros : étages (1 à 10), « de type … » (1 à 6), « en duplex de type … » (2 à 6)
  const rangees = [];
  if (base && cl === 'étage' && base.some((o) => T.NumeroEtage(o))) {
    base = base.filter((o) => !T.NumeroEtage(o));
    rangees.push({ lib: '', de: 1, a: 10, texte: T.Etage, astuce: 'Plus haut : tapez-le (ex. : 12)' });
  }
  if (base && base.some((o) => T.AvecNumero(o))) {
    for (const o of base.filter((x) => T.AvecNumero(x))) {
      const t = T.SansDetail(o), duplex = /duplex|triplex/.test(t);
      rangees.push({ lib: T.Maj1(t.replace(/\s*de type$/, '') || 'Type') + (duplex ? ', type' : ''), de: duplex ? 2 : 1, a: 6, texte: (n) => t + ' ' + n });
    }
    base = base.filter((o) => !T.AvecNumero(o));
  }
  preparerNumeros(rangees, v);
  CH.cl = base ? cl : '';
  CH.multi = !!base && LST.multi.has(cl);
  const h = habitudes();
  const ah = !base ? { opts: [], habit: new Set() } : cl === 'exposition' ? { opts: base, habit: new Set() } : T.AvecHabitudes(base, (x) => h[cl + '|' + x]);
  CH.opts = ah.opts; CH.habit = ah.habit;
  CH.sel = new Map(); CH.cur = -1;
  // (réponse remise par « Précédent » : les choix qu'elle contient sont recochés)
  if (CH.multi && v && cl === 'exposition') {
    const dirs = v.replace(/^exposée? /, '').split(/, | et /).map((x) => x.trim());
    for (const o of CH.opts) if (dirs.includes(T.SansDetail(o).replace(/^exposée? /, ''))) CH.sel.set(o, '');
  } else if (CH.multi && v) for (const o of CH.opts) if (!T.EstTitre(o) && v.indexOf(T.TexteChoix(o, '')) >= 0 && !CH.sel.has(o)) CH.sel.set(o, anneeDe(v, o));
  $('blocChoix').hidden = !base;
  $('saisie').placeholder = base ? 'Rechercher ou écrire' : '';
  montrerChoix(CH.multi ? '' : '');
  // (réponse déjà donnée : elle est montrée dans la liste)
  if (base && !CH.multi && v && E.champ && E.champ.modif) {
    const i = CH.montres.findIndex((o) => !T.EstTitre(o) && T.SansDetail(o) === v);
    if (i >= 0) { CH.cur = i; $('choix').children[i].classList.add('cur'); }
  }
}

// La phrase « [Type de pièces d’eau] [pièces d’eau] » ne cite qu'une pièce (« Salle d’eau »), pas deux ou « salles »
function unePieceDeau() {
  const c = E.champ;
  if (!c || !c.forme || !c.forme.text) return false;
  const t = c.forme.text;
  let a = t.lastIndexOf('.', c.s - 1) + 1;
  let seg = t.slice(a, c.s).toLowerCase();
  if (/salles|\d/.test(seg)) return false;
  let n = 0;
  const types = (LST.listes['type de pièces d’eau'] || []).filter((o) => !T.EstTitre(o)).map((o) => T.SansDetail(o).toLowerCase())
    .sort((x, y) => y.length - x.length);
  for (const ty of types) while (ty && seg.indexOf(ty) >= 0) { n++; seg = seg.replace(ty, ' '); }
  return n === 1 || (n === 0 && !/ et |,/.test(seg));
}

// rangées de numéros (« Étage 1 2 3 … 10 », « Type 1 … 6 », « En duplex, type 2 … 6 ») : un clic écrit le texte complet
function preparerNumeros(rangees, v) {
  let d = $('etages');
  if (!d && rangees.length) { d = document.createElement('div'); d.id = 'etages'; d.className = 'etages'; $('choix').before(d); }
  if (!d) return;
  d.hidden = !rangees.length;
  d.innerHTML = '';
  for (const r of rangees) {
    const lib = document.createElement('span'); lib.className = 'lib'; lib.textContent = r.lib; if (r.lib) d.appendChild(lib);
    for (let n = r.de; n <= r.a; n++) {
      const b = document.createElement('button');
      b.className = 'pastille'; b.textContent = n; b.title = r.texte(n);
      if (v === r.texte(n)) b.classList.add('cur');
      b.onmousedown = (ev) => ev.preventDefault();
      b.onclick = () => {
        $('saisie').value = r.texte(n);
        [...d.querySelectorAll('.pastille')].forEach((x) => x.classList.toggle('cur', x === b));
        [...$('choix').children].forEach((x) => x.classList.remove('cur'));
        CH.cur = -1;
      };
      b.ondblclick = () => $('btnValider').click();
      d.appendChild(b);
    }
    if (r.astuce) { const a = document.createElement('div'); a.className = 'astuce'; a.textContent = r.astuce; d.appendChild(a); }
  }
}

// listes courtes montrées en tuiles avec une icône (étiquette courte : « Plage », « Sud-ouest », « Bassin »)
const TUILES_LISTES = {
  'à proximité': [[/commerces/, 'shopping-cart'], [/plage/, 'beach'], [/écoles/, 'school'], [/centre-ville/, 'building-community'],
    [/gare/, 'train'], [/port/, 'anchor'], [/forêt/, 'trees'], [/golf/, 'golf'], [/parc/, 'tree'], [/dune/, 'mountain']],
  'vue': [[/deuxième ligne/, 'binoculars'], [/bassin/, 'ripple'], [/mer/, 'sunset'], [/port/, 'sailboat'], [/pinède/, 'trees'],
    [/jardin/, 'plant-2'], [/dégagée/, 'eye']],
  'exposition': [[/./, 'arrow-up']],
};
const POS_CAP = { 'nord-ouest': '1 / 1', 'nord': '1 / 2', 'nord-est': '1 / 3', 'ouest': '2 / 1', 'est': '2 / 3', 'sud-ouest': '3 / 1', 'sud': '3 / 2', 'sud-est': '3 / 3' };
const CAP = { 'nord': 0, 'nord-est': 45, 'est': 90, 'sud-est': 135, 'sud': 180, 'sud-ouest': 225, 'ouest': 270, 'nord-ouest': 315 };
function tuileListe(cl, o) {
  const t = T.SansDetail(o), x = t.toLowerCase();
  const ic = ((TUILES_LISTES[cl] || []).find(([re]) => re.test(x)) || [])[1] || 'map-pin';
  let lib = t.replace(/^(exposée? |avec vue sur (le |la )?|avec vue |vue |des |de la |du |de l’|de )/i, '').trim();
  lib = T.Maj1(lib.replace(/^(le |la )/, ''));
  const cap = ic === 'arrow-up' ? CAP[x.replace(/^exposé /, '')] : undefined;
  const svg = window.Icone ? Icone(ic, 22) : '';
  return { lib, svg: cap !== undefined ? `<span class="cap" style="transform:rotate(${cap}deg)">${svg}</span>` : svg };
}

function montrerChoix(filtre) {
  if (!CH.cl) return;
  const enTuiles = !!TUILES_LISTES[CH.cl];
  $('choix').classList.toggle('tuilesC', enTuiles);
  $('choix').classList.toggle('boussole', CH.cl === 'exposition');
  CH.montres = T.Filtrer(CH.opts, filtre);
  const ul = $('choix');
  ul.innerHTML = '';
  CH.montres.forEach((o, i) => {
    const li = document.createElement('li');
    if (T.EstTitre(o)) { li.className = 'tit'; li.textContent = T.Affiche(o); ul.appendChild(li); return; }
    if (CH.multi) {
      const cb = document.createElement('span'); cb.className = 'cb'; li.appendChild(cb);
      if (CH.sel.has(o)) li.classList.add('coche');
    }
    if (enTuiles) {
      const tl = tuileListe(CH.cl, o); li.insertAdjacentHTML('beforeend', tl.svg); li.title = T.Affiche(o);
      if (CH.cl === 'exposition') li.style.gridArea = POS_CAP[T.SansDetail(o).replace(/^exposée? /, '')] || 'auto';
    }
    const t = document.createElement('span'); t.className = 'txt'; t.textContent = enTuiles ? tuileListe(CH.cl, o).lib : T.Affiche(o); li.appendChild(t);
    if (CH.habit && CH.habit.has(o)) { li.classList.add('habit'); li.title = 'Un de vos choix habituels'; }
    if (CH.multi && T.AvecAnnee(o)) {
      const an = document.createElement('input');
      an.className = 'an'; an.placeholder = 'année'; an.inputMode = 'numeric'; an.maxLength = 4; an.value = CH.sel.get(o) || '';
      an.onclick = (ev) => ev.stopPropagation();
      an.oninput = () => { CH.sel.set(o, an.value); li.classList.add('coche'); majMulti(); };
      li.appendChild(an);
    }
    li.onmousedown = (ev) => { if (ev.target.tagName !== 'INPUT') ev.preventDefault(); };   // (la saisie garde le focus)
    li.onclick = () => { choisir(i, true); if (E.champ && EST_PIECES(E.champ.k)) choisirPiece($('saisie').value); };   // (pièce choisie : sa surface)
    li.ondblclick = () => { if (!CH.multi && !T.AvecNumero(o)) $('btnValider').click(); };
    if (i === CH.cur) li.classList.add('cur');
    ul.appendChild(li);
  });
  if (CH.cl === 'exposition' && !(filtre || '').trim()) {
    const c = document.createElement('li'); c.className = 'centre'; c.style.gridArea = '2 / 2';
    c.innerHTML = window.Icone ? Icone('compass', 30) : ''; ul.appendChild(c);
  }
  const nb = CH.opts.filter((o) => !T.EstTitre(o)).length, n = CH.montres.filter((o) => !T.EstTitre(o)).length;
  $('choixN').textContent = filtre && filtre.trim() ? `${n} choix sur ${nb}` : `${nb} choix`;
  $('choixVide').hidden = n > 0 || !(filtre || '').trim();
  const garde_ = E.champ ? T.Formater(E.champ.k, (filtre || '').trim()) : (filtre || '').trim();
  $('choixVide').textContent = garde_ !== (filtre || '').trim()
    ? `Entrée pour « ${garde_} ».` : `Aucun choix ne correspond. Entrée pour garder « ${garde_} ».`;
}

// clic (ou flèches) sur un choix : une réponse -> le texte ; plusieurs -> coché / décoché
function choisir(i, bascule) {
  const o = CH.montres[i];
  if (!o || T.EstTitre(o)) return;
  CH.cur = i;
  if (CH.multi) {
    if (bascule) { if (CH.sel.has(o)) CH.sel.delete(o); else CH.sel.set(o, ''); }
    majMulti();
  } else {
    $('saisie').value = T.SansDetail(o) + (T.AvecNumero(o) ? ' ' : '');
    if (T.AvecNumero(o)) { const s = $('saisie'); setTimeout(() => { s.focus(); s.setSelectionRange(s.value.length, s.value.length); }, 0); }
    if ($('etages')) [...$('etages').querySelectorAll('.pastille')].forEach((x) => x.classList.remove('cur'));
  }
  const li = $('choix').children[i];
  [...$('choix').children].forEach((x, j) => x.classList.toggle('cur', j === i));
  if (CH.multi) li.classList.toggle('coche', CH.sel.has(o));
  li.scrollIntoView({ block: 'nearest' });
}

// plusieurs choix : le texte suit, dans l'ordre de la liste (« PVC, bois et aluminium »)
function majMulti() {
  const vus = new Set(), a = [];
  for (const o of CH.opts) {
    if (!CH.sel.has(o) || vus.has(T.SansDetail(o))) continue;
    vus.add(T.SansDetail(o));
    a.push(T.TexteChoix(o, CH.sel.get(o)));
  }
  // exposition : « exposé sud et ouest » (le mot « exposé » une seule fois)
  if (CH.cl === 'exposition') { $('saisie').value = a.length ? 'exposé ' + T.JoinFr(a.map((x) => x.replace(/^exposée? /, ''))) : ''; return; }
  $('saisie').value = T.JoinFr(a);
}

function deplacer(pas) {
  if (!CH.cl || !CH.montres.length) return false;
  let q = CH.cur;
  do { q += pas; } while (q >= 0 && q < CH.montres.length && T.EstTitre(CH.montres[q]));
  if (q < 0 || q >= CH.montres.length) return true;
  if (CH.multi) {
    CH.cur = q;
    [...$('choix').children].forEach((x, j) => x.classList.toggle('cur', j === q));
    $('choix').children[q].scrollIntoView({ block: 'nearest' });
  } else choisir(q, false);
  return true;
}

// ---------- adresses proposées (Base Adresse Nationale) et résidences par leur nom (appartement) ----------
const AD = { q: '', ban: null, msgBan: '', minuterie: 0, props: [], cur: -1 };
function messageAdresses() {
  return E.tags.TYPE === 'appartement'
    ? 'Tapez le numéro et la rue, ou le nom de la résidence : les propositions s’affichent ici.'
    : 'Tapez le numéro et la rue : les adresses officielles correspondantes s’affichent ici.';
}
function preparerAdresses() {
  Object.assign(AD, { q: '', ban: null, msgBan: '', props: [], cur: -1 });
  $('blocChoix').hidden = false;
  $('saisie').placeholder = '';
  majAdresses(true);
}
async function majAdresses(tout) {
  const q = $('saisie').value.trim();
  if (q.length < 5) { AD.ban = null; AD.q = ''; AD.msgBan = ''; }
  else if (tout && q.toLowerCase() !== AD.q.toLowerCase()) {
    AD.q = q;
    try {
      const r = await fetch(A.UrlAdresses(q), { headers: { Accept: 'application/json' } });
      if (!r.ok) throw new Error('HTTP ' + r.status);
      const js = await r.json();
      if ($('saisie').value.trim() !== q) return;      // (la frappe a continué : une autre recherche suit)
      AD.ban = A.AdressesDeReponse(js, q, LST.listes['code postal et ville']);
      AD.msgBan = AD.ban.length ? '' : 'Aucune adresse trouvée pour l’instant : continuez à taper (Entrée garde votre texte).';
    } catch (e) {
      AD.ban = null;
      AD.msgBan = 'Propositions indisponibles (pas de connexion internet) : tapez l’adresse normalement.';
    }
  }
  // résidences d'abord (en laissant 2 lignes aux adresses officielles s'il y en a), puis les adresses
  const res = E.tags.TYPE === 'appartement' ? A.ResidencesParNom(REG, posteResidences(), connues(), LST.listes['code postal et ville'], q) : [];
  const nRes = AD.ban && AD.ban.length ? 3 : 5;
  AD.props = [...res.slice(0, nRes), ...(AD.ban || [])].slice(0, 7);
  AD.cur = -1;
  const ul = $('choix');
  ul.innerHTML = '';
  AD.props.forEach((p, i) => {
    const li = document.createElement('li');
    const rue = T.VoieMinuscule(p.rue);
    const t = document.createElement('span'); t.className = 'txt';
    t.textContent = p.nom ? `${p.nom}  ·  ${A.RueCourte(rue)}` : rue;
    const d = document.createElement('span'); d.className = 'cpv'; d.textContent = p.cpv.replace(/  /g, ' ');
    li.append(t, d);
    li.onmousedown = (ev) => ev.preventDefault();
    li.onclick = () => choisirAdresse(i);
    ul.appendChild(li);
  });
  $('choixN').textContent = '';
  const msg = AD.props.length ? '' : (AD.q && AD.msgBan) || messageAdresses();
  $('choixVide').textContent = msg; $('choixVide').hidden = !msg;
}
// adresse choisie : la case la reçoit, le code postal et la ville suivront tout seuls, et c'est validé
function choisirAdresse(i) {
  const p = AD.props[i];
  if (!p) return;
  const rue = T.VoieMinuscule(p.rue);
  $('saisie').value = rue;
  E.adrProp = { rue, cpv: p.cpv, nom: p.nom || '', ligne: p.ligne || 0 };
  return garde(() => repondre('ok'));
}
function deplacerAdresse(pas) {
  if (!AD.props.length) return false;
  AD.cur = Math.max(0, Math.min(AD.props.length - 1, AD.cur + pas));
  [...$('choix').children].forEach((x, j) => x.classList.toggle('cur', j === AD.cur));
  return true;
}

// ---------- images : photo de la façade, photo et signature du conseiller (ChoisirPhoto, RemplacerImage) ----------
const NOM_PHOTO = 'Photo façade';
const PH = { fichier: null, url: '' };
async function chargerBitmap(blob) {
  try { return await createImageBitmap(blob, { imageOrientation: 'from-image' }); } catch (e) { /* (plus ancien : <img>) */ }
  return new Promise((ok, ko) => {
    const im = new Image();
    im.onload = () => ok(im);
    im.onerror = () => ko(new Error('image illisible (une photo iPhone HEIC doit d’abord être enregistrée en JPEG)'));
    im.src = URL.createObjectURL(blob);
  });
}
// une photo détourée (ronde) a des coins transparents : elle reste en PNG, le JPEG les remplirait de noir
function coinsTransparents(c, g) {
  const m = 2, x = c.width - 1 - m, y = c.height - 1 - m;
  try { return [[m, m], [x, m], [m, y], [x, y]].some(([a, b]) => g.getImageData(a, b, 1, 1).data[3] < 250); } catch (e) { return false; }
}
// remplir : recadrée au centre pour couvrir tout le cadre (JPEG, ou PNG si elle est détourée) ; sinon entière au centre, fond transparent (PNG)
async function imagePourCadre(blob, W, H, remplir) {
  const b = await chargerBitmap(blob);
  const bw = b.naturalWidth || b.width, bh = b.naturalHeight || b.height, r = W / H;
  const c = document.createElement('canvas'), g = c.getContext('2d');
  g.imageSmoothingQuality = 'high';
  if (remplir) {
    let sw = bw, sh = bh;
    if (bw / bh > r) sw = bh * r; else sh = bw / r;
    c.width = Math.round(Math.min(sw, 1600)); c.height = Math.round(c.width / r);
    g.drawImage(b, (bw - sw) / 2, (bh - sh) / 2, sw, sh, 0, 0, c.width, c.height);
    if (coinsTransparents(c, g)) {
      // (en PNG une photo pèse lourd : 900 points de côté suffisent pour un portrait)
      const k = Math.min(1, 900 / Math.max(c.width, c.height));
      if (k === 1) return c.toDataURL('image/png').split(',')[1];
      const d = document.createElement('canvas'), h = d.getContext('2d');
      d.width = Math.round(c.width * k); d.height = Math.round(c.height * k);
      h.imageSmoothingQuality = 'high';
      h.drawImage(c, 0, 0, d.width, d.height);
      return d.toDataURL('image/png').split(',')[1];
    }
    return c.toDataURL('image/jpeg', 0.85).split(',')[1];
  }
  let cw = bw, ch = bh;
  if (bw / bh > r) ch = bw / r; else cw = bh * r;
  const k = Math.min(1, 1600 / Math.max(cw, ch));
  c.width = Math.round(cw * k); c.height = Math.round(ch * k);
  g.drawImage(b, (c.width - bw * k) / 2, (c.height - bh * k) / 2, bw * k, bh * k);
  return c.toDataURL('image/png').split(',')[1];
}
// Pose une image à la place de l'image « nom » de la diapo : même endroit, même taille, même rang.
// garderCadre : l'image d'origine du modèle reste dessous (son ombre et son cadre restent visibles) ;
// une image déjà posée par l'outil est remplacée.
async function insererImage(ctx, pageId, nom, fabrique, garderCadre) {
  const sh = ctx.presentation.slides.getItem(pageId).shapes;
  sh.load('items/id,items/name,items/left,items/top,items/width,items/height,items/zOrderPosition');
  await ctx.sync();
  const cadre = sh.items.find((x) => x.name === nom + ' (cadre)');
  const ancien = sh.items.find((x) => x.name === nom);
  const ref = ancien || cadre;
  if (!ref) return false;
  const b64 = await fabrique(ref.width, ref.height);
  const avant = new Set(sh.items.map((x) => x.id));
  ctx.presentation.setSelectedSlides([pageId]);
  await ctx.sync();
  const r = await new Promise((ok) => Office.context.document.setSelectedDataAsync(b64,
    { coercionType: Office.CoercionType.Image, imageLeft: ref.left, imageTop: ref.top, imageWidth: ref.width, imageHeight: ref.height }, ok));
  if (r.status !== Office.AsyncResultStatus.Succeeded) throw new Error('image non insérée' + (r.error ? ' : ' + r.error.message : ''));
  sh.load('items/id,items/name');
  await ctx.sync();
  const n = sh.items.find((x) => !avant.has(x.id));
  if (!n) throw new Error('image insérée introuvable');
  const rang = ref.zOrderPosition;
  let garde = null;
  if (ancien && garderCadre && !cadre) { ancien.name = nom + ' (cadre)'; garde = ancien; }
  else if (ancien) ancien.delete();
  if (cadre && !garderCadre) cadre.delete();
  else if (!garde && cadre) garde = cadre;
  n.name = nom;
  n.tags.add('AVIS_IMAGE', '1');
  await ctx.sync();
  // (au rang de l'image remplacée, ou juste au-dessus du cadre gardé)
  let cible = rang;
  if (garde) { garde.load('zOrderPosition'); await ctx.sync(); cible = garde.zOrderPosition + 1; }
  for (let i = 0; i < 80; i++) {
    n.load('zOrderPosition');
    await ctx.sync();
    if (n.zOrderPosition <= cible) break;
    n.setZOrder('SendBackward');
  }
  return true;
}

function preparerPhoto() {
  PH.fichier = null;
  if (PH.url) URL.revokeObjectURL(PH.url);
  PH.url = '';
  $('apercuPhoto').hidden = true;
  $('photoNom').textContent = 'Aucune photo choisie.';
  $('fichierPhoto').value = '';
}
function photoChoisie(f) {
  if (!f) return;
  PH.fichier = f;
  if (PH.url) URL.revokeObjectURL(PH.url);
  PH.url = URL.createObjectURL(f);
  $('apercuPhoto').src = PH.url; $('apercuPhoto').hidden = false;
  $('photoNom').textContent = f.name || 'photo';
  message('');
}
async function repondrePhoto(act) {
  const c = E.champ;
  if (act === 'ok' && !PH.fichier) { message('Choisissez d’abord la photo (bouton « Choisir la photo »), ou « Passer ».'); return; }
  if (act === 'passer') {
    E.pos.saut++; E.sig = '';
    E.dernier = 'Photo de la façade : passée (à faire plus tard)';
    return suivant();
  }
  if (act === 'ok') {
    await PowerPoint.run(async (ctx) => {
      await insererImage(ctx, c.page.id, NOM_PHOTO, (W, H) => imagePourCadre(PH.fichier, W, H, true), true);
      ctx.presentation.tags.add('PHOTO', '1');
      await ctx.sync();
    });
    E.tags.PHOTO = '1';
    E.dernier = 'Photo de la façade : posée';
    if (!c.modif) E.faits.push({ page: c.page.n, lab: 'Photo de la façade', v: PH.fichier.name || 'posée' });
    log('Photo de la façade : ' + (PH.fichier.name || 'posée'));
  } else {
    // (vide ou phrase : le cadre reste sans photo et n'est plus demandé)
    await PowerPoint.run(async (ctx) => { ctx.presentation.tags.add('PHOTO', '0'); await ctx.sync(); });
    E.tags.PHOTO = '0';
    E.dernier = 'Photo de la façade : sans photo';
    E.faits.push({ page: c.page.n, lab: 'Photo de la façade', v: 'sans photo' });
  }
  preparerPhoto();
  E.sig = '';
  if (c.modif) return modifFinie();
  await suivant();
}

// Photo et signature du conseiller : <dossier des conseillers>/<Nom>.png|.jpg et <Nom> signature.png
// (dossier fictif du dépôt en attendant le SharePoint de l'agence : localStorage « avisConseillersURL »)
function dossierConseillers() { return localStorage.getItem('avisConseillersURL') || 'conseillers/'; }
async function fichierConseiller(nom, suffixe) {
  const ag = AG();
  if (ag && ag.connecte()) {
    for (const x of ['.png', '.jpg', '.jpeg']) {
      try { const b = await ag.image(`Conseillers/${nom}${suffixe}${x}`); if (b) return b; } catch (e) { log(`Image du conseiller (agence) : ${e.message}`, true); }
    }
    return null;
  }
  for (const x of ['.png', '.jpg', '.jpeg']) {
    try {
      const r = await fetch(dossierConseillers() + encodeURIComponent(nom + suffixe + x), { cache: 'no-cache' });
      if (r.ok) return await r.blob();
    } catch (e) { /* (suivant) */ }
  }
  return null;
}
async function imagesConseiller(ctx, nom) {
  if (!nom) return;
  const doc = await lireAvis(ctx);
  const manque = [];
  for (const [forme, suffixe, remplir, quoi] of [['Photo conseiller', '', true, 'la photo'], ['Signature', ' signature', false, 'la signature']]) {
    const pages = doc.filter((p) => p.formes.some((f) => f.name === forme || f.name === forme + ' (cadre)'));
    if (!pages.length) continue;
    const blob = await fichierConseiller(nom, suffixe);
    if (!blob) { manque.push(`${quoi} (« ${nom}${suffixe}.png »)`); continue; }
    for (const p of pages) await insererImage(ctx, p.id, forme, (W, H) => imagePourCadre(blob, W, H, remplir), false);
  }
  log(`Images du conseiller ${nom} : ${manque.length ? 'manque ' + manque.join(', ') : 'photo et signature posées'}`, manque.length > 0);
  if (manque.length) E.manqueConseiller = `Pour ${nom}, il manque ${manque.join(' et ')} dans le dossier des conseillers : l’image du modèle reste en place.`;
}

// ---------- pièces, annexes et niveaux (Repeteur) ----------
const PC = { cle: '', ajoutees: 0, ed: 0, confirme: false };
function preparerPieces(c) {
  if (PC.cle !== c.forme.cle + '|' + c.k) Object.assign(PC, { cle: c.forme.cle + '|' + c.k, ajoutees: 0, ed: 0, confirme: false, confirmeSurf: false, ordre: null });
  const annexe = c.k === '+ annexe', appart = E.tags.TYPE === 'appartement';
  const t = c.forme.text;
  // niveaux (déjà remplis, en cours, annoncés par la configuration)
  const nv = annexe ? [] : P.ResumeNiveaux(t, c.s, E.tags.CONFIG, appart);
  $('niveaux').innerHTML = '';
  if (nv.length > 1) for (const x of nv) {
    const li = document.createElement('li');
    li.className = x.etat;
    li.textContent = x.nom + (x.etat === 'ok' ? ` · ${String(x.total).replace('.', ',')} m²` : x.etat === 'cours' ? ' · en cours' : '');
    if (c.modif && x.etat === 'ok') { li.classList.add('va'); li.title = 'Modifier ce niveau'; li.onclick = () => garde(() => modifier({ cle: c.forme.cle, k: c.k, niveau: x.nom })); }
    $('niveaux').appendChild(li);
  }
  // ce qui est déjà sur la ligne : clic = corriger, ↑ = monter, × = retirer
  const items = P.Segment(t, c.s).items;
  const ul = $('piecesListe');
  ul.innerHTML = '';
  items.forEach((it, i) => {
    const li = document.createElement('li');
    if (PC.ed === i + 1) li.className = 'ed';
    const a = document.createElement('span'); a.className = 'nom'; a.textContent = it.nom;
    const b = document.createElement('span'); b.className = 'su'; b.textContent = it.su;
    const up = document.createElement('button'); up.className = 'mini'; up.textContent = '↑'; up.title = 'Monter';
    up.disabled = i === 0;
    up.onclick = (ev) => { ev.stopPropagation(); garde(() => actionPieces('deplacer', i + 1, i)); };
    const x = document.createElement('button'); x.className = 'mini'; x.textContent = '×'; x.title = 'Retirer';
    x.onclick = (ev) => { ev.stopPropagation(); garde(() => actionPieces('retirer', i + 1)); };
    li.append(a, b, up, x);
    li.onclick = () => corrigerPiece(i + 1, it);
    ul.appendChild(li);
  });
  $('piecesVide').hidden = items.length > 0;
  $('piecesVide').textContent = '';
  // toutes les pièces en tuiles, des plus fréquentes aux moins fréquentes (ordre fixé à l'arrivée sur le champ :
  // les tuiles ne bougent pas pendant la saisie)
  if (!PC.ordre) { const h = habitudes(); PC.ordre = P.Toutes(LST.listes[c.k], (x) => h[c.k + '|' + x], c.k, appart); }
  $('frequentes').innerHTML = '';
  for (const nom of PC.ordre) {
    const b = document.createElement('button'); b.dataset.nom = nom;
    b.innerHTML = (window.Icone ? Icone(iconePiece(nom), 20) : '') + '<span></span>';
    b.lastChild.textContent = nom;
    b.onmousedown = (ev) => ev.preventDefault();
    b.onclick = () => choisirPiece(nom);
    $('frequentes').appendChild(b);
  }
  $('titreTuiles').textContent = annexe ? 'Touchez l’annexe, ou tapez-la avec sa surface' : 'Touchez la pièce, ou tapez-la avec sa surface';
  $('saisie').placeholder = annexe ? 'Ex. : garage 18 ou garage 3 x 6' : 'Ex. : chambre 12,5 ou chambre 3 x 4,2';
  $('titreDeja').textContent = 'Saisi';
  $('titreDeja').hidden = !items.length;
  $('libSurfA').hidden = annexe || appart; $('surfA').hidden = annexe || appart;
  $('surfH').value = ''; $('surfA').value = '';
  $('vChamp').classList.add('modePieces');
  choisirPiece('');
  // total des pièces et surface habitable
  const tot = P.Totaux(E.textes || [t]);
  const sh = E.tags.SH;
  const shN = parseFloat(String(sh || '').replace(/\s/g, '').replace(',', '.'));
  const fr2 = (n) => String(Math.round(n * 100) / 100).replace('.', ',');
  if (annexe || !(shN > 0)) $('totalPieces').textContent = annexe ? '' : `Total des pièces : ${fr2(tot.pieces)} m²`;
  else {
    const r = tot.pieces / shN, ok = Math.abs(r - 1) <= 0.05;
    $('totalPieces').innerHTML = `<div class="jauge${ok ? ' ok' : r > 1.05 ? ' trop' : ''}"><i style="width:${Math.min(100, Math.round(100 * r))}%"></i></div>`
      + `<span>${fr2(tot.pieces)} / ${sh} m² habitables${ok ? ' ✓' : ''}</span>`;
  }
  $('btnFinPieces').textContent = annexe ? 'Terminer les annexes' : 'Terminer les pièces';
  majBoutonPieces();
}
// une icône différente par pièce et par annexe (nom exact d'abord, puis mot-clé pour une pièce tapée à la main)
const ICONES_PIECES = {
  'entrée': 'door-enter', 'séjour': 'sofa', 'salon': 'armchair', 'salle à manger': 'tools-kitchen', 'séjour avec cuisine ouverte': 'chef-hat',
  'cuisine': 'tools-kitchen-2', 'arrière-cuisine': 'fridge', 'cellier': 'bottle', 'buanderie': 'wash-machine', 'chambre': 'bed',
  'suite parentale': 'bed-flat', 'bureau': 'device-desktop', 'dressing': 'hanger', 'salle d’eau': 'droplet', 'salle de bains': 'bath',
  'wc': 'toilet-paper', 'dégagement': 'arrows-horizontal', 'palier': 'stairs', 'mezzanine': 'stairs-up', 'véranda': 'plant', 'placard': 'layout-rows',
};
const ICONES_ANNEXES = {
  'garage': 'car-garage', 'garage double': 'building-warehouse', 'carport': 'car', 'parking couvert': 'parking', 'parking aérien': 'parking-circle',
  'box': 'package', 'terrasse': 'sun-high', 'terrasse couverte': 'umbrella', 'balcon': 'building', 'loggia': 'window', 'jardin privatif': 'plant-2',
  'abri de jardin': 'home', 'atelier': 'tool', 'dépendance': 'home-2', 'studio indépendant': 'building-cottage', 'cave': 'barrel', 'cave n°': 'stack-2',
  'cellier': 'bottle', 'piscine': 'pool', 'pool house': 'beach',
};
const ICONES_MOTS = [[/chambre|suite/, 'bed'], [/salle d’eau|douche/, 'droplet'], [/bain/, 'bath'], [/cuisine/, 'tools-kitchen-2'],
  [/séjour|salon/, 'sofa'], [/garage|parking/, 'car-garage'], [/terrasse/, 'sun-high'], [/jardin/, 'plant-2'], [/cave/, 'barrel']];
function iconePiece(nom) {
  const n = nom.toLowerCase().trim(), t = E.champ && E.champ.k === '+ annexe' ? ICONES_ANNEXES : ICONES_PIECES;
  if (t[n]) return t[n];
  for (const [re, ic] of ICONES_MOTS) if (re.test(n)) return ic;
  return 'door';
}

// une pièce choisie (tuile, liste ou saisie) : sa surface est demandée ; le bouton principal suit
function choisirPiece(nom, frappe) {
  if (!frappe) $('saisie').value = nom;
  const n = $('saisie').value.trim();
  // ce qui est tapé (« cham », « chambre 12,5 ») garde visibles les tuiles dont un mot commence pareil
  const cle = frappe ? T.SansAccent(n.replace(/[\s\d,.x×*]+$/i, '')) : '';
  [...$('frequentes').children].forEach((b) => {
    const t = T.SansAccent(b.dataset.nom);
    b.classList.toggle('cur', !frappe && !!n && b.dataset.nom === n);
    b.hidden = !!cle && !t.startsWith(cle) && !t.split(/[\s'-]+/).some((m) => m.startsWith(cle));
  });
  $('pieceChoisie').hidden = !n || !!frappe;
  $('pieceNom').textContent = n;
  if (n && !frappe) setTimeout(() => $('surfH').focus(), 0);
  majBoutonPieces();
}
function majBoutonPieces() {
  const c = E.champ;
  if (!c || !EST_PIECES(c.k)) return;
  const annexe = c.k === '+ annexe', n = $('saisie').value.trim(), niv = niveauAttendu();
  $('btnValider').textContent = PC.ed ? 'Corriger ›' : n ? 'Ajouter ›'
    : annexe ? 'Terminer les annexes ›' : niv ? 'Niveau suivant ›' : 'Terminer les pièces ›';
  // (le bouton principal fait déjà « Niveau suivant » ; « Terminer » passe en second)
  $('btnNiveau').hidden = annexe || (c.modif && P.NiveauxApres(c.forme.text, c.s).length > 0) || /plain-pied/i.test(E.tags.CONFIG) || (!n && niv);
  $('btnFinPieces').hidden = annexe || !(!n && niv);
}
// la configuration annonce un niveau de plus que ceux déjà saisis (« à étage » : rez-de-chaussée, puis étage)
function niveauAttendu() {
  const c = E.champ;
  return !!c && c.k === '+ pièce' && P.NumeroNiveau(c.forme.text, c.s) + P.NiveauxApres(c.forme.text, c.s).length < P.NiveauxAttendus(E.tags.CONFIG)
    && P.Segment(c.forme.text, c.s).items.length > 0;
}
function corrigerPiece(i, it) {
  PC.ed = i;
  const su = P.SurfacesPiece(it.su);
  $('saisie').value = P.SansNumero(it.nom);
  choisirPiece(P.SansNumero(it.nom));
  $('surfH').value = su.hab; $('surfA').value = su.utile;
  [...$('piecesListe').children].forEach((li, j) => li.classList.toggle('ed', j === i - 1));
  $('btnValider').textContent = 'Corriger ›';
  $('saisie').focus();
}

// ajouter, corriger, retirer, déplacer, précédent, niveau suivant, terminer
async function actionPieces(act, i, j) {
  const c = E.champ;
  let nom = $('saisie').value.trim(), hab = $('surfH').value.trim(), utile = $('surfA').value.trim();
  // « chambre 12,5 » tapé d'un trait : le nom et la surface sont séparés
  if (nom && !hab) { const x = P.CouperSurface(nom, LST.listes[c.k]); if (x) { nom = x.nom; hab = x.surf; } }
  // (« wc » tapé à la main : l'orthographe de la liste, « WC »)
  if (nom) { const o = (LST.listes[c.k] || []).find((x) => T.SansAccent(x).toLowerCase() === T.SansAccent(nom).toLowerCase()); if (o) nom = o; }
  if (act === 'ajouter' && !nom) act = niveauAttendu() ? 'niveau' : 'fin';
  // (la configuration annonce plus de niveaux : on le dit une fois avant de terminer)
  // (le total des pièces s'éloigne de la surface habitable : on le dit une fois avant de terminer)
  if (act === 'fin' && c.k === '+ pièce' && !PC.confirmeSurf && !E.essai) {
    const shN = parseFloat(String(E.tags.SH || '').replace(/\s/g, '').replace(',', '.')), tot = P.Totaux(E.textes || []).pieces;
    if (shN > 0 && tot > 0 && Math.abs(tot - shN) / shN > 0.05) {
      PC.confirmeSurf = true;
      message(`Total des pièces : ${String(tot).replace('.', ',')} m² pour ${E.tags.SH} m² habitables. Vérifiez une surface, ou « Terminer les pièces » encore une fois.`);
      return;
    }
  }
  if (act === 'fin' && c.k === '+ pièce' && !PC.confirme) {
    const att = P.NiveauxAttendus(E.tags.CONFIG), n = P.NumeroNiveau(c.forme.text, c.s) + P.NiveauxApres(c.forme.text, c.s).length;
    if (n < att && (P.Segment(c.forme.text, c.s).items.length || nom)) {
      PC.confirme = true;
      message(`Vous avez indiqué « ${E.tags.CONFIG} », mais ${n === 1 ? 'un seul niveau est rempli' : 'seulement ' + n + ' niveaux sont remplis'}. « Niveau suivant » pour le saisir, ou « Terminer les pièces » encore une fois.`);
      return;
    }
  }
  message('');
  let fini = false, rappel = '';
  await PowerPoint.run(async (ctx) => {
    const doc = await lireAvis(ctx);
    const f = trouverForme(doc, c.forme.cle);
    let r;
    if (c.modif && !c.ecrit) {
      // (ligne terminée rouverte : l'avis n'a pas encore bougé, le champ y revient avec la première correction)
      if (!f || f.text !== c.brut) { message('Ce texte a changé dans l’avis : cliquez dessus à nouveau.'); return; }
      c.snap = await instantane(ctx, doc);
      r = P.Rouvrir(f.text, c.ligne);
      c.ecrit = true;
    } else {
      const ch = f && memeChamp(f, c);
      if (!ch) { message('Ce champ a changé dans l’avis.'); return; }
      r = { t: f.text, s: ch.s, e: ch.e };
    }
    const avant = P.Segment(r.t, r.s).items;
    // pièce tapée mais pas encore ajoutée : ajoutée avant de changer de niveau ou de terminer
    if ((act === 'fin' || act === 'niveau') && nom) r = PC.ed ? P.Remplacer(r.t, r.s, r.e, c.k, PC.ed, nom, hab, utile) : P.Ajouter(r.t, r.s, r.e, c.k, nom, hab, utile);
    if (act === 'ajouter') {
      if (PC.ed) { r = P.Remplacer(r.t, r.s, r.e, c.k, PC.ed, nom, hab, utile); rappel = 'Corrigé : ' + nom; }
      else { r = P.Ajouter(r.t, r.s, r.e, c.k, nom, hab, utile); PC.ajoutees++; rappel = (c.k === '+ annexe' ? 'Annexe ajoutée : ' : 'Pièce ajoutée : ') + nom; }
      noterHabitude(c.k, P.SansNumero(nom));
    } else if (act === 'retirer') {
      r = P.Modifier(r.t, r.s, r.e, c.k, i, 0); rappel = 'Retiré : ' + avant[i - 1].nom;
      if (PC.ajoutees > 0) PC.ajoutees--;
    } else if (act === 'deplacer') {
      r = P.Modifier(r.t, r.s, r.e, c.k, i, j); rappel = 'Déplacé : ' + avant[i - 1].nom;
    } else if (act === 'precedent') {
      const der = avant[avant.length - 1];
      if (!der) return;
      r = P.Modifier(r.t, r.s, r.e, c.k, avant.length, 0);
      PC.ajoutees = Math.max(0, PC.ajoutees - 1);
      const su = P.SurfacesPiece(der.su);
      nom = P.SansNumero(der.nom); hab = su.hab; utile = su.utile;
      rappel = (c.k === '+ annexe' ? 'Annexe' : 'Pièce') + ' retirée pour correction : ' + der.nom;
    } else if (act === 'niveau') {
      const nv = P.NouveauNiveau(r.t, r.s, r.e);
      if (!nv) { message('Ajoutez d’abord au moins une pièce sur ce niveau.'); return; }
      r = { t: nv.t };
      fini = true; rappel = 'Pièces : niveau terminé';
    } else if (act === 'fin') {
      r = { t: P.FinListe(r.t, r.s, r.e) };
      fini = true; rappel = (c.k === '+ annexe' ? 'Annexes' : 'Pièces') + ' : terminées';
    }
    if (fini && !c.modif) {
      // (« Précédent » depuis le champ suivant : on retrouve les pièces saisies)
      E.pile[E.pile.length - 1] = await instantane(ctx, doc);
    }
    await ecrire(ctx, f, r.t);
    // surface annexe dans la description (« et de 4,20 m² de surface annexe »)
    const textes = doc.flatMap((p) => p.formes.map((g) => (g === f ? r.t : g.text)));
    const tot = P.Totaux(textes).annexes;
    for (const p of doc) for (const g of p.formes) {
      if (!g.text || g.text.indexOf('surface habitable de ') < 0) continue;
      const nt = P.SurfaceAnnexe(g === f ? f.text : g.text, tot);
      if (nt !== g.text) await ecrire(ctx, g, nt);
      break;
    }
  });
  if (rappel) E.dernier = rappel;
  PC.ed = 0; PC.confirme = false; PC.confirmeSurf = false;
  if (fini && c.modif) { PC.cle = ''; return act === 'niveau' ? modifFinie('niveau') : modifFinie(); }
  if (fini) {
    E.faits.push({ page: c.page.n, lab: T.LibelleChamp(c.lab), v: rappel.split(' : ')[1] || '' });
    PC.cle = '';
    E.sig = '';
    return suivant();
  }
  await rafraichirPieces();
  choisirPiece(act === 'precedent' ? nom : '');
  $('surfH').value = act === 'precedent' ? hab : ''; $('surfA').value = act === 'precedent' ? utile : '';
}
// le même champ [+ pièce] après une écriture (plusieurs niveaux peuvent être ouverts : même rang)
function memeChamp(f, c) {
  const rang = T.Champs(c.forme.text).filter((x) => x.s < c.s && T.Cle(c.forme.text.slice(x.s + 1, x.e)) === c.k).length;
  const l = T.Champs(f.text).filter((x) => T.Cle(f.text.slice(x.s + 1, x.e)) === c.k);
  return l[rang] || l[0] || null;
}
// écrit le nouveau texte d'une forme (paragraphe par paragraphe), puis remet les champs en vert
async function ecrire(ctx, f, nt) {
  const ops = P.Ecarts(f.text, nt);
  if (!ops.length) return;
  await executer(ctx, f, ops);
  for (const x of T.Champs(f.text)) await surligner(ctx, f, x.s, x.e - x.s + 1);
}
// le champ des pièces après une modification : relu, panneau redessiné
async function rafraichirPieces() {
  await PowerPoint.run(async (ctx) => {
    const doc = await lireAvis(ctx);
    E.textes = doc.flatMap((p) => p.formes.map((g) => g.text));
    const f = trouverForme(doc, E.champ.forme.cle);
    const ch = f && memeChamp(f, E.champ);
    if (!ch) return;
    Object.assign(E.champ, { forme: f, s: ch.s, e: ch.e });
    await lireTags(ctx);
    $('rappel').textContent = E.dernier;
    preparerChoix(E.champ.k, '');
    preparerPieces(E.champ);
    $('btnValider').textContent = 'Ajouter ›';
    $('btnPrecedent').disabled = E.pile.length < 2 && PC.ajoutees === 0 && !piecesSurLaLigne() && !E.champ.modif;
  });
}

// ---------- connexion à l'agence ----------
async function connexionAgence(interactif) {
  const ag = AG();
  if (!ag) { log('Connexion à l’agence : module absent (hors ligne ?)', true); majBandeau(); return false; }
  ag.journal((m) => log(m));
  const ok = !!(await ag.connecter(interactif));
  majBandeau();
  return ok;
}
function majBandeau() {
  $('bandeauAgence').hidden = !$('vAccueil') || $('vAccueil').hidden || connecteAgence();
  if ($('btnConnexionMenu')) $('btnConnexionMenu').hidden = connecteAgence();
}
async function boutonConnexion() {
  if (!(await connexionAgence(true))) { message('Connexion à l’agence impossible : voir le journal.'); return; }
  await chargerListes();
  await chargerRegistre();
  message('Connecté à l’agence (' + AG().compte() + ') : listes, conseillers et registre à jour.');
  if (E.champ) preparerChoix(E.champ.k, $('saisie').value);
}

// ---------- maison : terrain et année de construction d'après l'adresse (parcelle.js, données publiques) ----------
const PA = { cle: '', res: null, prom: null };
const CHAMPS_PARCELLE = ['surface du terrain', 'année de construction'];
function lancerParcelle() {
  if (E.essai || !window.Parcelle || E.tags.TYPE === 'appartement') return null;
  const ok = (x) => x && !/[\[\]]/.test(x);
  if (!ok(E.tags.ADRESSE) || !ok(E.tags.CPVILLE)) return null;
  const adr = E.tags.ADRESSE + ' ' + E.tags.CPVILLE;
  if (PA.cle !== adr) {
    PA.cle = adr; PA.res = null;
    PA.prom = Parcelle.Chercher(adr)
      .then((r) => { if (PA.cle === adr) PA.res = r; return r; })
      .catch((e) => { log('Terrain et année de construction : ' + e.message, true); return null; });
  }
  return PA.prom;
}
function valeurParcelle(k, r) {
  if (!r) return '';
  if (k === 'surface du terrain' && r.terrain) return String(r.terrain);
  if (k === 'année de construction' && r.annee) return String(r.annee);
  return '';
}
function aideParcelle(k) {
  const r = PA.res;
  if (!r || !CHAMPS_PARCELLE.includes(k)) return '';
  const n = (x) => Number(x).toLocaleString('fr-FR');
  // (adresse trouvée écrite autrement que celle tapée : on la montre, pour vérifier que c'est la bonne)
  const autre = A.CleAdresse(r.label.replace(/\s\d{5}\s.*$/, '')) !== A.CleAdresse(E.tags.ADRESSE) ? ` (trouvé au ${r.label})` : '';
  if (k === 'surface du terrain' && r.terrain)
    return 'Cadastre : ' + r.parcelles.map((x) => `parcelle ${x.court}, ${n(x.m2)} m²`).join(' + ') + autre;
  if (k === 'année de construction' && r.annee) return 'Base des bâtiments : construit en ' + r.annee + autre;
  return '';
}
// remplit la case du terrain ou de l'année quand la recherche répond après l'affichage du champ
function proposerParcelle(c) {
  if (!CHAMPS_PARCELLE.includes(c.k)) return;
  const p = lancerParcelle();
  if (!p || PA.res) return;
  p.then((r) => {
    if (E.champ !== c || champSaisie().value) return;
    const v = valeurParcelle(c.k, r);
    if (v) { champSaisie().value = v; preparerChoix(c.k, v); }
    $('aide').textContent = aideDe(c.k); $('aide').hidden = !$('aide').textContent;
  });
}

// texte d'aide : seulement ce qui apporte une information (registre des copropriétés, format de la photo)
function aideDe(k) {
  if (k === 'photo de la façade') return 'JPEG ou PNG.';
  return aideParcelle(k) || aideCopro(k);
}
// l'exemple de saisie va dans la case elle-même, pas dans une phrase au-dessus
function indiceDe(k) {
  if (k.indexOf('surface') >= 0) return 'Ex. : 142,5 ou 120 + 22,5 ou 4,2 x 3,1';
  if (k === 'prix bas' || k === 'prix haut') return '€ (ex. : 650000)';
  if (k === 'distance') return 'mètres (ex. : 450)';
  if (k.startsWith('date de')) return 'jj/mm/aaaa';
  if (k === 'nom du client') return 'Nom de famille';
  if (k === 'adresse') return E.tags.TYPE === 'appartement' ? 'Rue ou nom de la résidence' : 'Ex. : 12 allée des Pins';
  if (k === 'complément d’adresse') return 'Ex. : bât C, appt 21';
  if (k.startsWith('nombre de lots')) return 'Ex. : 21';
  if (k === 'nom de la résidence') return 'Ex. : La Frégate';
  if (k.startsWith('année de ')) return 'Ex. : 1994';
  if (k.startsWith('autres')) return 'Texte libre';
  return '';
}

function ligne(lab, v, cls) {
  const li = document.createElement('li');
  li.className = cls;
  const a = document.createElement('span'); a.textContent = lab; li.appendChild(a);
  if (v) { const b = document.createElement('span'); b.className = 'v'; b.textContent = v; li.appendChild(b); }
  return li;
}

function afficherFin(doc) {
  vue('vFin');
  const rest = champsRestants(doc);
  $('hPage').textContent = 'Fin';
  $('hTitre').textContent = rest.length ? 'Champs passés' : 'Avis complet';
  document.body.classList.toggle('sansTitre', !rest.length);
  titreIcone(rest.length ? 'pencil' : 'checks'); majEtapes(doc, 0, rest);
  $('hPctN').textContent = rest.length ? Math.round(100 * E.faits.length / (E.faits.length + rest.length)) + ' %' : '100 %';
  $('hRestants').textContent = rest.length ? `${rest.length} à remplir` : '';
  $('barre').style.width = rest.length ? '90%' : '100%';
  $('finTexte').textContent = rest.length
    ? 'Touchez un champ pour le remplir.'
    : 'Pour corriger, cliquez sur le texte dans l’avis.';
  // avis complet : une carte résumé (client, bien, surface, prix)
  $('resume').hidden = !!rest.length;
  if (!rest.length) {
    const tg = E.tags, net = (x) => (x && !/[\[\]]/.test(x) ? x : '');
    const esc = (x) => String(x).replace(/[&<>"]/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[ch]);
    const cases = casesBien(tg);
    const qui = [[net(tg.CIVILITE), net(tg.NOM)].filter(Boolean).join(' '), [net(tg.ADRESSE), net(tg.CPVILLE)].filter(Boolean).join(', ')].filter(Boolean).join(' · ');
    const prix = prixAffiche(tg);
    $('resume').innerHTML = `<div class="coche">${window.Icone ? Icone('circle-check', 40) : ''}</div>`
      + '<div class="rTitre">Avis complet</div>'
      + `<div class="rAdr">${esc(qui)}</div>`
      + (prix ? `<div class="rPrix">${esc(prix)}</div><div class="rPrixL">valeur estimée</div>` : '')
      + `<div class="rGrille" style="--n:${cases.length}">${cases.map(([v, l]) => `<div><b>${esc(v)}</b><small>${esc(l)}</small></div>`).join('')}</div>`;
    $('resume').appendChild($('btnRelire'));
    animer($('resume'));
  }
  if (rest.length) $('vFin').querySelector('.carte').appendChild($('btnRelire'));
  const ul = $('finListe');
  ul.innerHTML = '';
  let pagePrec = 0;
  for (const r of rest.slice(0, 60)) {
    if (r.page.n !== pagePrec) {
      pagePrec = r.page.n;
      const t = document.createElement('li'); t.className = 'pg';
      const nom = nomPartie(doc, r.page.n);
      t.textContent = 'Page ' + r.page.n + (nom ? ' · ' + nom : '');
      ul.appendChild(t);
    }
    const li = ligne(nomChamp(r), '', 'reste');
    li.onclick = () => garde(() => aller(r));
    ul.appendChild(li);
  }
  log(`Fin du parcours : ${rest.length} champ(s) restant(s).`);
}

// résumé du bien : type, surface, terrain (maison) ; la valeur à part, en grand
const netT = (x) => (x && !/[\[\]]/.test(x) ? x : '');
function casesBien(tg) {
  const c = [[tg.TYPE === 'appartement' ? 'Appartement' : 'Maison', netT(tg.CONFIG) || 'type de bien']];
  if (netT(tg.SH)) c.push([tg.SH + ' m²', 'habitables']);
  if (tg.TYPE !== 'appartement' && netT(tg.TERRAIN)) c.push([tg.TERRAIN + ' m²', 'terrain']);
  return c;
}
function prixAffiche(tg) {
  const p = [netT(tg.PRIXBAS), netT(tg.PRIXHAUT)].filter(Boolean);
  return p.length ? p.join(' – ') + ' €' : '';
}

// ---------- relecture (Relecture du VBA) ; le PDF se fait à la main dans PowerPoint ----------
const RL = window.Relecture;
let REL = null;
async function relire() {
  await quitterModif();
  message('');
  await PowerPoint.run(async (ctx) => {
    const doc = await lireAvis(ctx);
    E.textes = doc.flatMap((p) => p.formes.map((g) => g.text));
    await lireTags(ctx);
    const textes = doc.flatMap((p) => p.formes.filter((f) => f.text).map((f) => ({ page: p.n, text: f.text, cle: f.cle })));
    const restants = champsRestants(doc).map((r) => ({ lab: nomChamp(r), page: r.page.n, cle: r.forme.cle, r }));
    const photo = doc.flatMap((p) => p.formes).find((f) => f.name === NOM_PHOTO);
    REL = RL.Relecture(textes, E.tags, restants, !!photo, P.NiveauxAttendus(E.tags.CONFIG));
    for (const x of REL.revoir) {
      if (x.champ) x.r = restants[0].r;
      if (x.photo && photo) x.cle = photo.cle;
    }
    REL.restants = restants.length;
  });
  vue('vRelecture');
  $('hPage').textContent = 'Relecture';
  $('hTitre').textContent = 'Relecture';
  document.body.classList.add('sansTitre');
  titreIcone('checklist');
  $('relContexte').textContent = '';
  const remplir = (ul, items, f) => {
    ul.innerHTML = '';
    for (const x of items) {
      const li = document.createElement('li');
      f(li, x);
      if (x.cle || x.r) { li.className = 'va'; li.onclick = () => garde(() => ouvrirPoint(x)); li.title = x.page ? 'Page ' + x.page : ''; }
      ul.appendChild(li);
    }
  };
  // le résumé : client, adresse, valeur en grand, puis le bien, les surfaces, la date et le conseiller ; un clic va au texte dans l'avis
  const carte = $('relInfos');
  carte.innerHTML = '';
  const el = (cl, txt, x) => {
    const d = document.createElement('div'); d.className = cl;
    if (typeof txt === 'string') d.textContent = txt; else d.append(...txt);
    if (x && (x.cle || x.r)) { d.classList.add('va'); d.onclick = () => garde(() => ouvrirPoint(x)); d.title = x.page ? 'Page ' + x.page : ''; }
    carte.appendChild(d);
  };
  const inf = (t) => REL.infos.find((x) => x.titre === t) || { v: '' };
  el('rNom', inf('Client').v, inf('Client'));
  el('rAdr', inf('Adresse').v, inf('Adresse'));
  el('rPrix', prixAffiche(E.tags) || inf('Prix').v, inf('Prix'));
  el('rPrixL', 'valeur estimée');
  for (const t of ['Bien', 'Surfaces', 'Date', 'Conseiller']) {
    const x = inf(t), s = document.createElement('small'), v = document.createElement('span');
    s.textContent = t; v.textContent = x.v;
    el('rInfo', [s, v], x);
  }
  remplir($('relRevoir'), REL.revoir, (li, x) => { li.textContent = x.t; });
  $('blocRevoir').hidden = !REL.revoir.length;
  $('relRien').hidden = !!REL.revoir.length;
  $('relRevoirN').textContent = REL.revoir.length > 1 ? `${REL.revoir.length} points à revoir` : 'Un point à revoir';
  log(`Relecture : ${REL.revoir.length} point(s) à revoir.`);
}
// un point ou une information de la relecture : le champ encore vert, sinon l'outil rouvert sur la réponse, sinon l'endroit dans l'avis
async function ouvrirPoint(x) {
  if (x.r) return aller(x.r);
  if (x.cle) await allerForme(x.cle);
  if (x.photo) return modifier({ photo: true });
  if (x.k && await modifier({ cle: x.cle, k: x.k, nom: x.nom, suite: x.k === 'prix bas' ? 'prix haut' : '' }, true)) return;
}
async function allerForme(cle) {
  SEL.ignorerJusqu = Date.now() + 1500;
  const [sid, shid] = cle.split('/');
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.setSelectedSlides([sid]);
    await ctx.sync();
    try { ctx.presentation.slides.getItem(sid).setSelectedShapes([shid]); await ctx.sync(); } catch (e) { /* (la diapo suffit) */ }
  });
}

// Un clic sur un champ vert dans l'avis : le panneau y va (sans suivre l'ordre). Le panneau sélectionne lui-même
// la forme du champ en cours : cette sélection-là est ignorée.
const SEL = { minuterie: 0, ignorerJusqu: 0 };
function selectionChangee() {
  clearTimeout(SEL.minuterie);
  SEL.minuterie = setTimeout(() => { if (!document.body.classList.contains('occupe')) garde(allerSelection); }, 350);
}
async function allerSelection() {
  if (Date.now() < SEL.ignorerJusqu || E.essai) return;
  if (!E.champ && $('vFin').hidden && $('vRelecture').hidden) return;
  let cible = null, rep = null;
  await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.getSelectedSlides(), shapes = ctx.presentation.getSelectedShapes();
    slides.load('items/id'); shapes.load('items/id');
    await ctx.sync();
    let tr = null;
    try { tr = ctx.presentation.getSelectedTextRange(); tr.load('start,length'); await ctx.sync(); } catch (e) { tr = null; }
    if (shapes.items.length !== 1 || slides.items.length !== 1) return;
    const id = shapes.items[0].id, sl = slides.items[0].id;
    const doc = await lireAvis(ctx);
    const ici = champsRestants(doc).filter((r) => r.page.id === sl && (r.forme.cle === sl + '/' + id || r.forme.cle.endsWith('/' + id)));
    // (curseur dans le texte : le champ où il se trouve, sinon le premier de la forme)
    const page = doc.find((p) => p.id === sl), f = page && page.formes.find((x) => x.cle.endsWith('/' + id));
    let deb = tr && !tr.isNullObject && typeof tr.start === 'number' ? tr.start : -1;
    const fini = !E.champ || !!E.champ.modif;
    // (bloc entier sélectionné : ce n'est pas un clic dans une réponse)
    if (f && f.text && deb === 0 && tr.length >= f.text.length) deb = -1;
    if (f && !ici.some((r) => deb >= r.s && deb <= r.e + 1)) {
      if (!ici.length && !E.champ && (f.name === NOM_PHOTO || f.name === NOM_PHOTO + ' (cadre)')) { rep = { photo: true }; return; }
      // (texte déjà rempli : pendant le remplissage il faut cliquer dans la réponse ; avis fini, la plus proche suffit)
      if (f.text && (deb >= 0 || fini)) {
        const items = await repondus(ctx, f), dedans = items.find((x) => deb >= x.s && deb <= x.e + 1);
        const x = dedans || (!ici.length && fini ? T.PlusProche(items, f.text, Math.max(0, deb)) : null);
        if (x) { rep = { cle: f.cle, k: x.k, s: x.s, clic: true }; return; }
      }
    }
    if (!ici.length) return;
    cible = (deb >= 0 && ici.find((r) => deb >= r.s && deb <= r.e + 1)) || ici[0];
  });
  if (rep) {
    if (E.champ && E.champ.modif && E.modifCle === rep.cle + '|' + rep.k + '|' + rep.s) return;
    log(`Réponse cliquée dans l’avis : ${rep.k || 'photo'}`);
    await modifier(rep);
    return;
  }
  if (!cible) return;
  if (E.champ && cible.forme.cle === E.champ.forme.cle && cible.s === E.champ.s) return;
  log(`Champ cliqué dans l’avis : ${T.LibelleChamp(cible.lab)} (p. ${cible.page.n})`);
  await aller(cible);
}

// ---------- modifier une réponse déjà écrite : l'outil se rouvre dessus, l'avis ne bouge qu'à la validation ----------
const MODIF = { oui: false };   // (vrai pendant l'écriture d'une réponse modifiée : elle est corrigée partout où elle est écrite)
// réponses retrouvées dans un texte, avec les lignes de pièces et d'annexes : [{ k, lab, v, s, e }]
async function repondus(ctx, f) {
  if (!f || !f.text) return [];
  const it = T.Reponses(f.text, await reponsesDe(ctx, f));
  return it.concat(P.LignesFaites(f.text).map((x) => ({ ...x, lab: x.k, v: '', ligne: x }))).sort((a, b) => a.s - b.s);
}
// d = { cle, k, s, nom, niveau, page, lab, photo, clic, suite } : ce que l'on cherche. -> vrai si l'outil s'est rouvert
async function modifier(d, discret) {
  await quitterModif(true);
  const av = E.champ && !E.champ.modif ? E.champ : (E.champ && E.champ.avant) || E.avantModif || null;
  const retour = !$('vRelecture').hidden ? 'relire' : E.champ && E.champ.modif ? E.champ.retour : E.champ ? 'champ' : E.retourModif || 'fin';
  let ok = false;
  await PowerPoint.run(async (ctx) => {
    const doc = await lireAvis(ctx);
    E.textes = doc.flatMap((p) => p.formes.map((g) => g.text));
    await lireTags(ctx);
    let c = null;
    if (d.photo) {
      for (const p of doc) for (const f of p.formes) if (!c && f.name === NOM_PHOTO) c = { forme: f, page: p, s: -1, e: -1, lab: 'photo de la façade', k: 'photo de la façade', photo: true };
    } else {
      // (la forme cliquée d'abord, puis tout l'avis)
      const formes = doc.flatMap((p) => p.formes.map((f) => ({ p, f }))).filter((x) => x.f.text && (!d.page || x.p.n === d.page));
      formes.sort((a, b) => (b.f.cle === d.cle) - (a.f.cle === d.cle));
      for (const { p, f } of formes) {
        const items = (await repondus(ctx, f)).filter((x) => (d.k ? x.k === d.k : T.LibelleDe(f.text, x.s, x.lab) === d.lab));
        let x = null;
        if (d.s !== undefined) x = items.find((y) => y.s === d.s);
        else if (d.niveau) x = items.find((y) => f.text.slice(y.s, y.e).split(T.NBSP).join(' ').trim().startsWith(d.niveau));
        else if (d.nom) x = items.find((y) => pieceDeLigne(f.text, y, d.nom) > 0) || items[0];
        else x = items[0];
        if (!x && d.k === 'étage') x = placeEtage(f.text, await repondus(ctx, f));
        if (!x) continue;
        c = { forme: f, page: p, s: x.s, e: x.e, lab: x.lab, k: x.k, v: x.v, ajout: x.ajout };
        if (x.ligne) {
          const r = P.Rouvrir(f.text, x.ligne);
          Object.assign(c, { ligne: x.ligne, brut: f.text, forme: { ...f, text: r.t }, s: r.s, e: r.e, lab: x.k, v: '' });
        } else if (x.ajout) c.brut = f.text;
        else { c.brut = f.text; c.lab = x.lab; }
        break;
      }
    }
    if (!c) return;
    const iSl = doc.indexOf(c.page), iSh = c.page.formes.findIndex((f) => f.cle === c.forme.cle);
    Object.assign(c, { iSl, iSh, saut: -1, modif: true, avant: av, retour, suite: d.suite || '', d });
    ok = true;
    E.modifCle = c.forme.cle + '|' + c.k + '|' + (d.s !== undefined ? d.s : c.s);
    E.champ = c;
    E.precedente = c.v ? { act: 'ok', v: valeurSaisie(c.k, c.v) } : null;
    PC.cle = '';
    afficherChamp(doc, c);
    if (d.nom && c.ligne) {
      const i = pieceDeLigne(c.brut, c.ligne, d.nom), it = P.Segment(c.forme.text, c.s).items[i - 1];
      if (it) { corrigerPiece(i, it); setTimeout(() => { $('surfH').focus(); $('pieceChoisie').scrollIntoView({ block: 'center' }); }, 60); }
    } else if (!d.clic) setTimeout(() => champSaisie().focus(), 50);   // (texte cliqué dans l'avis : le curseur y reste)
    log(`Modifier : ${nomChamp(c)} (p. ${c.page.n})`);
  });
  if (!ok && !discret) message('Cette réponse n’est plus dans l’avis : elle a été retirée ou réécrite à la main.');
  return ok;
}
// rang (1 = première) d'une pièce dans une ligne terminée ; 0 si elle n'y est pas (ou si elle a déjà sa surface alors qu'une autre du même nom n'en a pas)
function pieceDeLigne(t, l, nom) {
  if (!l || l.k !== '+ pièce') return 0;
  const n = (x) => T.SansAccent(x).split(T.NBSP).join(' ').trim();
  const r = P.Rouvrir(t, l), it = P.Segment(r.t, r.s).items;
  const i = it.findIndex((x) => n(x.nom) === n(nom) && !x.su);
  return (i >= 0 ? i : it.findIndex((x) => n(x.nom) === n(nom))) + 1;
}
// étage laissé vide puis demandé : il se remet à sa place, après « appartement de type 3 »
function placeEtage(t, items) {
  const ty = items.find((x) => x.k === 'type d’appartement');
  const m = /Il s’agit d’un appartement( [^,.\r\n]*?de type \d+)?/.exec(t);
  const p = ty ? ty.e + 1 : m ? m.index + m[0].length : -1;
  return p < 0 ? null : { k: 'étage', lab: 'étage', v: '', s: p, e: p - 1, ajout: ', situé ' };
}
// texte écrit -> valeur de la case (majuscule de début de phrase retirée quand la réponse vient d'une liste)
function valeurSaisie(k, v) {
  v = v.split(T.NBSP).join(' ');
  const l = LST.listes[T.CleListe(k)], b = v[0].toLowerCase() + v.slice(1);
  return l && b !== v && !l.some((o) => v.startsWith(T.SansDetail(o))) && l.some((o) => !T.EstTitre(o) && b.startsWith(T.TexteChoix(o, ''))) ? b : v;
}
// pied du panneau : « Annuler » à la place de « Précédent », pas de « Passer »
function piedModif(c) {
  const m = !!c.modif, sansVide = m && (c.photo || EST_PIECES(c.k));
  $('btnPrecedent').textContent = m ? '‹ Annuler' : '‹ Précédent';
  $('btnPasser').hidden = m; $('btnPasser').previousElementSibling.hidden = m;
  $('btnVide').hidden = sansVide; $('btnVide').previousElementSibling.hidden = sansVide;
  $('btnPhrase').hidden = m && (c.photo || EST_PIECES(c.k) || !!c.ajout);
}
// écrit la réponse modifiée (act : ok, vide ou phrase) ; rend le rappel, ou null si le texte a changé entre-temps
async function ecrireModif(ctx, c, act, v) {
  const f = trouverForme(await lireAvis(ctx), c.forme.cle);
  if (!f || f.text !== c.brut) { message('Ce texte a changé dans l’avis : cliquez dessus à nouveau.'); return null; }
  const nom = nomChamp(c);
  if (c.ajout) {
    if (act !== 'ok' || !v.trim()) return '';
    await executer(ctx, f, [{ pos: c.s, len: 0, txt: c.ajout + T.Formater(c.k, v.trim()) }]);
    await noterEntree(ctx, f, c.k, c.lab, T.Formater(c.k, v.trim()));
    return `${nom} : ${v.trim()}`;
  }
  if (act === 'ok' && v.trim() === valeurSaisie(c.k, c.v)) return '';   // (rien de changé)
  MODIF.oui = true;
  try {
    if (act === 'phrase') { await executer(ctx, f, T.RetirerPhrase(f.text, c.s, c.e)); return `${nom} : phrase retirée`; }
    if (act === 'ok' && v.trim()) {
      if (CH.cl) noterHabitude(CH.cl, v);
      const x = await poser(ctx, f, c.s, c.e, c.k, v, c.lab);
      if (c.k === 'adresse' && E.cpPropose) { await remplirPartout(ctx, 'code postal et ville', E.cpPropose); await memoriser(ctx, 'code postal et ville', E.cpPropose); E.cpPropose = ''; }
      return x ? `${nom} : ${x.replace(/\u00a0/g, ' ')}` : `${nom} : laissé vide`;
    }
    await retirer(ctx, f, c.s, c.e, c.k);
    if (T.EstPartout(c.k)) await retirerPartout(ctx, c.k);
    const n = T.MEMOIRE[c.k];
    if (n) { const t = ctx.presentation.tags.getItemOrNullObject(n); t.load('value'); await ctx.sync(); if (!t.isNullObject) { ctx.presentation.tags.delete(n); await ctx.sync(); } }
    return `${nom} : laissé vide`;
  } finally { MODIF.oui = false; }
}
// la ligne de pièces rouverte et déjà corrigée se referme (les corrections restent)
async function quitterModif(garderVue) {
  const c = E.champ;
  if (!c || !c.modif) return;
  if (c.ligne && c.ecrit) {
    await PowerPoint.run(async (ctx) => {
      const f = trouverForme(await lireAvis(ctx), c.forme.cle), ch = f && memeChamp(f, c);
      if (ch) await ecrire(ctx, f, P.FinListe(f.text, ch.s, ch.e));
    });
    E.pile = [];
    c.ecrit = false;
  }
  if (!garderVue) E.champ = c.avant;
}
// fin d'une modification (validée ou annulée) : retour à la relecture, à la question en cours ou à l'écran de fin
async function modifFinie(cas) {
  const c = E.champ;
  E.modifCle = '';
  E.sig = '';
  SEL.ignorerJusqu = Date.now() + 1500;   // (le texte réécrit ne doit pas rouvrir l'outil tout seul)
  if (cas !== 'annule') E.pile = [];   // (les instantanés d'avant déferaient la modification)
  if (cas !== 'annule' && c.suite) { const s = c.suite; E.avantModif = c.avant; E.retourModif = c.retour; E.champ = null; const ok = await modifier({ k: s }, true); E.avantModif = null; E.retourModif = ''; if (ok) return; }
  E.champ = c.avant;
  if (cas === 'niveau') { E.champ = null; E.pos = { iSl: c.iSl, iSh: c.iSh, saut: 0 }; E.saute = true; return suivant(); }
  if (c.retour === 'relire') return relire();
  if (c.avant) { E.pile.pop(); E.saute = true; return suivant(); }
  await PowerPoint.run(async (ctx) => { const doc = await lireAvis(ctx); E.textes = doc.flatMap((p) => p.formes.map((g) => g.text)); await lireTags(ctx); afficherFin(doc); });
}
async function annulerModif() {
  const c = E.champ;
  if (c.snap && c.ecrit) await PowerPoint.run(async (ctx) => { await restaurer(ctx, c.snap); });
  await modifFinie('annule');
}
function noterFait(page, lab, v) {
  const i = E.faits.findIndex((x) => x.page === page && x.lab === lab);
  if (i >= 0) E.faits[i].v = v;
}

async function aller(r) {
  await quitterModif();
  if (E.champ) E.pile.pop();  // (le champ en cours n'a pas bougé : son instantané est inutile)
  E.pos = { iSl: r.iSl, iSh: r.iSh, saut: r.saut };
  E.saute = true;
  await suivant();
}

// Réponse au champ en cours : ok, vide, phrase, passer
async function repondre(act) {
  const c = E.champ;
  if (!c) return;
  if (EST_PIECES(c.k) && act === 'ok') return actionPieces('ajouter');
  if (c.photo) return repondrePhoto(act);
  const v = champSaisie().value;
  const caseV = $('caseV').checked;
  if (c.modif) {
    if (act === 'passer') return annulerModif();
    if (EST_PIECES(c.k)) return;
  }
  if (act === 'ok' && /(^|\s)de type$/.test(v.trim())) { message('Indiquez le numéro (ex. : « ' + v.trim() + ' 3 »).'); champSaisie().focus(); return; }
  if (c.modif) {
    let x = null;
    if (c.k === 'adresse') { const pr = act === 'ok' && E.adrProp && E.adrProp.rue === v.trim() ? E.adrProp : null; E.cpPropose = pr ? pr.cpv : ''; }
    await PowerPoint.run(async (ctx) => { x = await ecrireModif(ctx, c, act, v); });
    if (x === null) return;
    if (x) { E.dernier = x; noterFait(c.page.n, nomChamp(c), x.split(' : ').slice(1).join(' : ')); log('Modifié : ' + x); }
    await modifFinie();
    if (E.manqueConseiller) { message(E.manqueConseiller); E.manqueConseiller = ''; }
    return;
  }
  E.pile[E.pile.length - 1].reponse = { act, v, caseV };
  let rappel = '';
  await PowerPoint.run(async (ctx) => {
    const t0 = performance.now();
    const doc = await lireAvis(ctx);
    const f = trouverForme(doc, c.forme.cle);
    // le champ doit être toujours là (le document a pu être modifié à la main)
    let s = c.s, e = c.e;
    if (!f || f.text.slice(s, e + 1) !== '[' + c.lab + ']') {
      const x = f && T.ChercherChamp(f.text, 0, c.k);
      if (!x) { message('Ce champ a changé dans l’avis : on passe au suivant.'); return; }
      s = x.s; e = x.e;
    }
    E.sig = `${f.cle}|${s}|${f.text}`;
    if (c.k === 'adresse') {
      const pr = act === 'ok' && E.adrProp && E.adrProp.rue === v.trim() ? E.adrProp : null;
      E.cpPropose = pr ? pr.cpv : '';
      if (act === 'ok') {
        // (résidence choisie par son nom : son nom et sa copropriété servent aux champs suivants)
        for (const n of ['RESCHOISIE', 'COPRO']) {
          try { ctx.presentation.tags.delete(n); await ctx.sync(); } catch (e) { /* (absent) */ }
        }
        if (pr && pr.nom) ctx.presentation.tags.add('RESCHOISIE', pr.nom);
        if (pr && pr.ligne && REG) ctx.presentation.tags.add('COPRO', REG.lignes[pr.ligne - 1]);
        await ctx.sync();
      }
    }
    if (act === 'ok' && c.k === 'date de l’échange' && !caseV) {
      f.shape.delete();
      await ctx.sync();
      E.pos.saut = 0; E.sig = '';
      rappel = 'Paragraphe du rappel retiré (pas de recontact)';
    } else if (act === 'ok') {
      if (CH.cl && v.trim()) noterHabitude(CH.cl, v);
      const x = await poser(ctx, f, s, e, c.k, v);
      rappel = x ? `${T.LibelleChamp(c.lab)} : ${x.replace(/ /g, ' ')}` : `${T.LibelleChamp(c.lab)} : laissé vide`;
    } else if (act === 'vide') {
      await retirer(ctx, f, s, e, c.k);
      rappel = `${T.LibelleChamp(c.lab)} : laissé vide`;
    } else if (act === 'phrase') {
      await executer(ctx, f, T.RetirerPhrase(f.text, s, e));
      rappel = `${T.LibelleChamp(c.lab)} : phrase retirée`;
    } else if (act === 'passer') {
      E.pos.saut++; E.sig = '';
      rappel = `${T.LibelleChamp(c.lab)} : passé (à faire plus tard)`;
    }
    log(`${T.LibelleChamp(c.lab)} : ${act}${act === 'ok' ? ' « ' + v + ' »' : ''} (${Math.round(performance.now() - t0)} ms)`);
  });
  if (rappel.length > 70) rappel = rappel.slice(0, 67) + '…';
  if (rappel) E.dernier = rappel;
  if (act !== 'passer' && rappel) E.faits.push({ page: c.page.n, lab: nomChamp(c), v: act === 'ok' ? rappel.split(' : ').slice(1).join(' : ') : rappel.split(' : ')[1] || '' });
  await suivant();
  if (E.manqueConseiller) { message(E.manqueConseiller); E.manqueConseiller = ''; }
}

async function precedent() {
  if (E.champ && E.champ.modif) return annulerModif();
  // pièces ajoutées à ce champ : « Précédent » retire seulement la dernière et la remet dans les cases
  // (même en revenant sur le champ : sinon le retour au champ d'avant effacerait toutes les pièces de la ligne)
  if (E.champ && EST_PIECES(E.champ.k) && (PC.ajoutees > 0 || piecesSurLaLigne())) return actionPieces('precedent');
  if (E.pile.length < 2) return;
  E.pile.pop();
  const snap = E.pile.pop();
  await PowerPoint.run(async (ctx) => { await restaurer(ctx, snap); });
  E.pos = { ...snap.pos };
  E.precedente = snap.reponse;
  E.faits.length = snap.faits;
  E.dernier = snap.dernier;
  E.cpPropose = '';   // (en revenant en arrière, le code postal se redemande)
  E.sig = '';
  log(`Précédent : retour à la page ${snap.pos.iSl + 1}`);
  await suivant();
}

function piecesSurLaLigne() {
  const c = E.champ;
  return c && c.forme && c.forme.text ? P.Segment(c.forme.text, c.s).items.length : 0;
}

async function arreter() {
  await quitterModif();
  E.pile = []; E.champ = null;
  vue('vAccueil');
  $('hPage').textContent = 'Sélika Immobilier';
  $('hTitre').textContent = 'Avis de valeur';
  majEtapes(null);
  $('accueilTexte').textContent = '';
  $('btnReprendre').hidden = false;
  $('reprendreInfo').textContent = 'Au premier champ vert restant';
}

// ---------- nouvel avis ----------
function versBase64(buf) {
  const o = new Uint8Array(buf);
  let s = '';
  for (let i = 0; i < o.length; i += 0x8000) s += String.fromCharCode.apply(null, o.subarray(i, i + 0x8000));
  return btoa(s);
}

async function nouvelAvis(type) {
  message('');
  $('accueilTexte').textContent = 'Préparation du nouvel avis…';
  const t0 = performance.now();
  const r = await fetch('modeles/' + type + '.pptx');
  if (!r.ok) throw new Error('modèle introuvable (' + r.status + ')');
  const b64 = versBase64(await r.arrayBuffer());
  await PowerPoint.createPresentation(b64);
  log(`Nouvel avis (${type}) ouvert en ${Math.round(performance.now() - t0)} ms`);
  $('accueilTexte').textContent = 'Le nouvel avis s’est ouvert dans une autre fenêtre : le remplissage continue dans son panneau.';
}

// ---------- démarrage ----------
async function diagnostic() {
  const ok = [];
  for (let i = 1; i <= 12; i++) if (Office.context.requirements.isSetSupported('PowerPointApi', '1.' + i)) ok.push('1.' + i);
  const d = Office.context.diagnostics || {};
  log(`Panneau v${VERSION} — PowerPoint ${d.platform || ''} ${d.version || ''} — API ${ok.join(', ') || 'aucune'}`);
  // surlignage : l'API le connaît-elle ?
  await PowerPoint.run(async (ctx) => {
    try {
      const sl = ctx.presentation.slides; sl.load('items/id'); await ctx.sync();
      if (!sl.items.length) return;
      const sh = sl.items[0].shapes; sh.load('items/type'); await ctx.sync();
      const f = sh.items.find((x) => TEXTE_TYPES.includes(x.type));
      if (!f) return;
      const font = f.textFrame.textRange.font;
      font.load('highlightColor');
      await ctx.sync();
      HL = true;
    } catch (e) { HL = false; }
  });
  log('Surlignage par l’API : ' + (HL ? 'oui' : 'non (les champs remis par « Précédent » seront verts sans fond)'));
}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.PowerPoint) { $('hTitre').textContent = 'Ouvrez ce panneau dans PowerPoint.'; return; }
  // (page du panneau gardée en cache, plus ancienne que ce code : elle est rechargée une fois, sans cache)
  if (!$('etapesC') && !/[?&]frais=/.test(location.search)) { location.replace(location.pathname + '?frais=' + Date.now()); return; }
  if (window.Icone) document.querySelectorAll('[data-ic]').forEach((x) => { x.innerHTML = Icone(x.dataset.ic, 20); });
  $('btnMaison').onclick = () => garde(() => nouvelAvis('maison'));
  $('btnAppart').onclick = () => garde(() => nouvelAvis('appartement'));
  $('btnReprendre').onclick = () => garde(() => { E.pos = { iSl: 0, iSh: 0, saut: 0 }; E.pile = []; return suivant(); });
  $('btnValider').onclick = () => garde(() => repondre('ok'));
  $('btnVide').onclick = () => garde(() => repondre('vide'));
  $('btnPhrase').onclick = () => garde(() => repondre('phrase'));
  $('btnPasser').onclick = () => garde(() => repondre('passer'));
  $('btnPrecedent').onclick = () => garde(precedent);
  $('btnArreter').onclick = () => garde(arreter);
  $('btnNiveau').onclick = () => garde(() => actionPieces('niveau'));
  $('btnConnexion').onclick = () => garde(boutonConnexion);
  $('btnConnexionMenu').onclick = () => { ouvrirMenu(false); garde(boutonConnexion); };
  $('btnMenu').onclick = () => ouvrirMenu($('menu').hidden);
  $('btnPageN').onclick = () => ouvrirMenu($('menu').hidden);
  $('btnRelire').onclick = () => garde(relire);
  $('btnRelire2').onclick = () => garde(relire);
  $('btnRelireP').onclick = () => { ouvrirMenu(false); garde(relire); };
  // retour : au champ en cours (relecture ouverte en route), sinon à l'écran de fin
  $('btnRelRetour').onclick = () => garde(async () => { if (E.champ) { E.pile.pop(); await suivant(); } else await PowerPoint.run(async (ctx) => afficherFin(await lireAvis(ctx))); });
  $('fichierPhoto').onchange = (ev) => photoChoisie(ev.target.files && ev.target.files[0]);
  $('btnFinPieces').onclick = () => garde(() => actionPieces('fin'));
  try { Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, selectionChangee); } catch (e) { /* (non pris en charge) */ }
  for (const id of ['surfH', 'surfA']) $(id).addEventListener('keydown', (ev) => { if (ev.key === 'Enter') { ev.preventDefault(); $('btnValider').click(); } });
  $('saisie').addEventListener('keydown', (ev) => {
    if (E.champ && E.champ.k === 'adresse') {
      if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') { if (deplacerAdresse(ev.key === 'ArrowDown' ? 1 : -1)) ev.preventDefault(); return; }
      if (ev.key === 'Enter' && AD.cur >= 0) { ev.preventDefault(); choisirAdresse(AD.cur); return; }
    }
    if (ev.key === 'Enter') { ev.preventDefault(); $('btnValider').click(); }
    else if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') { if (deplacer(ev.key === 'ArrowDown' ? 1 : -1)) ev.preventDefault(); }
    else if (ev.key === ' ' && ev.ctrlKey && CH.multi && CH.cur >= 0) { ev.preventDefault(); choisir(CH.cur, true); }
  });
  // une réponse : ce qui est tapé filtre la liste
  $('saisie').addEventListener('input', () => {
    if (E.champ && E.champ.k === 'adresse') {
      // résidences à chaque lettre ; adresses officielles à chaque mot fini, ou après une courte pause
      clearTimeout(AD.minuterie);
      const fin = / $/.test($('saisie').value);
      majAdresses(fin);
      if (!fin) AD.minuterie = setTimeout(() => majAdresses(true), 350);
      return;
    }
    if (CH.cl && !CH.multi) { CH.cur = -1; montrerChoix($('saisie').value); }
    if (E.champ && EST_PIECES(E.champ.k)) choisirPiece('', true);
  });
  $('saisieLongue').addEventListener('keydown', (ev) => { if (ev.key === 'Enter' && !ev.shiftKey) { ev.preventDefault(); $('btnValider').click(); } });
  await garde(async () => {
    await diagnostic();
    // (essai automatique : données fictives du dépôt, jamais celles de l'agence)
    if (!/Essai web/i.test(decodeURIComponent(Office.context.document.url || ''))) await connexionAgence(false); else majBandeau();
    await chargerListes();
    await chargerRegistre();
    const avis = await PowerPoint.run(async (ctx) => (await lireRepere(ctx, 'AVIS_SELIKA')) === '1');
    if (!avis) { vue('vAccueil'); return; }
    Office.context.document.settings.set('Office.AutoShowTaskpaneWithDocument', true);
    Office.context.document.settings.saveAsync();
    await suivant();
    if (/Essai web/i.test(decodeURIComponent(Office.context.document.url || ''))) await essaiAuto();
  });
});

// ---------- essai automatique (fichier « Essai web… ») ----------
const SCENARIO = {
  'conseiller': [['liste', 'test']],
  'photo de la façade': [['photo']],
  'civilité': [['ok', 'Monsieur et Madame']],
  'nom du client': [['ok', 'jean et marie dupont-essai']],
  'adresse': [['adresse', '182 bd de la plage', 0]],
  'date de l’échange': [['ok', '']],
  'type de bien': [['liste', 'arcachonn']],
  'nom de la villa': [['vide']],
  'année de construction': [['ok', '1995'], ['ok', '1996']],
  'constructeur': [['precedent'], ['ok', 'Maisons Essai']],
  'surface habitable': [['ok', '4,2 x 30']],
  'surface du terrain': [['ok', '850']],
  'configuration': [['liste', 'à étage']],
  'niveau': [['ok', ''], ['ok', '']],
  // pièces : [nom, surface, sous 1,80 m] ; 'precedent' retire la dernière et la remet dans les cases
  '+ pièce': [['pieces', [['séjour 32'], ['cuisine', '4,2 x 3'], ['chambre', '12'], ['WC'], 'precedent', ['WC']], 'niveau'],
    ['pieces', [['chambre', '11,5', '3,2'], ['chambre 10'], ['salle d’eau', '4']], 'fin']],
  '+ annexe': [['pieces', [['garage 18'], ['terrasse']], 'fin']],
  'niveau des prestations': [['ok', 'de bonne qualité']],
  'menuiseries': [['coche', ['PVC', 'aluminium']]],
  'vitrage': [['liste', 'double']],
  'travaux récents': [['coche', ['toiture refaite en', 'cuisine refaite en'], { 'toiture refaite en': '2019' }]],
  'volets': [['vide']],
  'chauffage': [['phrase']],
  'prix bas': [['ok', '650000']],
  'prix haut': [['ok', '690000']],
  'date de l’avis': [['ok', '']],
};
// appartement : la résidence tapée par son nom dans la case adresse (registre : nom, code postal et lots suivent)
const SCENARIO_APPART = {
  'type de pièces d’eau': [['coche', ['salle d’eau']]],
  'pièces d’eau': [['coche', ['moderne', 'rénovée']]],
  'adresse': [['adresse', 'perli', 0]],
  'nom de la résidence': [['ok', '']],
  'complément d’adresse': [['ok', 'bât A, 3e étage']],
  'type d’appartement': [['liste', 't3']],
  'année de l’immeuble': [['ok', '1972']],
  'étage': [['ok', '8']],
  'exposition': [['ok', '']],
  'vue': [['ok', '']],
  // pièces terminées, Précédent depuis les annexes, puis Précédent dans les pièces : seule la dernière revient
  '+ pièce': [['pieces', [['entrée'], ['séjour 28,4'], ['cuisine 4 x 2,5'], ['chambre', '11'], ['chambre', '10,2'], ['salle de bains 4,5']], 'fin'],
    ['pieces', ['precedent', ['salle de bains 4,5']], 'fin']],
  '+ annexe': [['precedent'], ['pieces', [['balcon 6'], ['cave n° 12'], ['parking couvert']], 'fin']],
  'à proximité': [['coche', ['des commerces', 'de la plage', 'du port']]],
  'distance': [['ok', '300'], ['ok', '800'], ['ok', '1200']],

};
// réponses modifiées après coup, depuis la relecture : [champ, réponse ('' : laissé vide, null : annulé)] ou [champ, pièce, surface]
const MODIFS = {
  maison: [['type de bien', 'villa d’architecte'], ['menuiseries', 'aluminium'], ['menuiseries', null], ['conseiller', 'Conseiller ESSAI'], ['conseiller', 'Conseillère TEST'],
    ['adresse', '184 boulevard de la Plage'], ['prix bas', '640000'], ['surface du terrain', '900'], ['travaux récents', ''], ['+ pièce', 'WC', '1,5'], ['+ pièce', 'chambre 2', null]],
  appartement: [['type d’appartement', 'de type 4'], ['étage', ''], ['étage', 'au troisième étage'], ['à proximité', 'du port, de la gare et de la plage'], ['distance', '350'],
    ['civilité', 'Madame'], ['+ annexe', 'balcon', null], ['+ pièce', 'chambre 1', '11,8']],
};
async function essaiModifs(type) {
  const textes = () => PowerPoint.run(async (ctx) => (await lireAvis(ctx)).flatMap((p) => p.formes.filter((f) => f.text).map((f) => f.text.split(FIN_LIGNE))).flat());
  for (const [k, v, su] of MODIFS[type]) {
    const avant = await textes(), piece = EST_PIECES(k);
    if ($('vRelecture').hidden) await garde(relire);
    const ok = await modifier(piece ? { k, nom: v } : { k }, true);
    if (!ok) { log(`Modif ${k} : introuvable`, true); continue; }
    const case_ = $('saisie').value;
    if (piece) {
      $('surfH').value = su || '99';
      await garde(() => actionPieces('ajouter'));
      if (su) await garde(async () => { await actionPieces('fin'); if (E.champ && E.champ.modif) await actionPieces('fin'); });
      else await garde(precedent);
    } else if (v === null) await garde(precedent);
    else {
      champSaisie().value = v;
      await garde(() => repondre(v ? 'ok' : 'vide'));
      if (E.champ && E.champ.modif) await garde(precedent);   // (prix haut proposé à la suite)
    }
    const apres = await textes(), de = avant.filter((x) => !apres.includes(x)), a = apres.filter((x) => !avant.includes(x));
    log(`Modif ${k} (« ${case_} » -> ${v === null || (piece && !su) ? 'annulé' : '« ' + v + (su ? ' ' + su : '') + ' »'}) : ${de.length} ligne(s) changée(s) ; ${a.map((x) => x.trim().slice(0, 170)).join(' / ')} ; retour ${$('vRelecture').hidden ? 'ailleurs' : 'relecture'}`);
  }
}
// clic simulé dans l'avis : le curseur est posé sur un mot, l'outil doit se rouvrir sur la bonne réponse
async function essaiClics(type) {
  const mots = type === 'maison' ? ['d’architecte', 'aluminium', 'WC (1,50', 'Garage', '640'] : ['de type 4', 'troisième étage', 'chambre 2', 'gare et', '1 200', 'Madame'];
  for (const m of mots) {
    if ($('vRelecture').hidden) await garde(relire);
    SEL.ignorerJusqu = 0; E.essai = false;
    await garde(() => PowerPoint.run(async (ctx) => {
      const x = (await lireAvis(ctx)).flatMap((p) => p.formes.map((f) => ({ p, f }))).find((y) => y.f.text && y.f.text.split(T.NBSP).join(' ').indexOf(m) >= 0);
      if (!x) return;
      ctx.presentation.setSelectedSlides([x.p.id]); await ctx.sync();
      x.f.tr.getSubstring(x.f.text.split(T.NBSP).join(' ').indexOf(m) + 1, 1).setSelected(); await ctx.sync();
    }));
    for (let i = 0; i < 15 && !(E.champ && E.champ.modif); i++) await new Promise((ok) => setTimeout(ok, 200));
    E.essai = true;
    log(`Clic sur « ${m} » : ${E.champ && E.champ.modif ? $('hTitre').textContent + ' = « ' + champSaisie().value + ' »' : 'RIEN'}`, !(E.champ && E.champ.modif));
    if (E.champ && E.champ.modif) await garde(precedent);
  }
}
async function essaiAuto() {
  if (await PowerPoint.run(async (ctx) => (await lireRepere(ctx, 'ESSAI_FAIT')) !== '')) { log('Essai automatique déjà joué sur ce fichier.'); return; }
  log('Essai automatique : début.');
  E.essai = true;
  const t0 = performance.now();
  const appart = await PowerPoint.run(async (ctx) => (await lireRepere(ctx, 'TYPE')) === 'appartement');
  const plan = JSON.parse(JSON.stringify(appart ? { ...SCENARIO, ...SCENARIO_APPART } : SCENARIO));
  for (let i = 0; i < 200 && E.champ; i++) {
    const k = E.champ.k;
    const r = (plan[k] && plan[k].shift()) || ['passer'];
    if (r[0] === 'precedent') {
      await garde(precedent);
      log(`Essai : Précédent depuis « ${k} » -> « ${E.champ.k} », valeur remise « ${champSaisie().value} »`);
      continue;
    }
    if (r[0] === 'ok' && r[1]) champSaisie().value = r[1];
    if (r[0] === 'adresse') {
      // comme à la main : on tape, on clique la proposition n° r[2]
      $('saisie').value = r[1];
      await majAdresses(true);
      log(`Essai : adresse « ${r[1]} » -> ${AD.props.map((p) => (p.nom ? p.nom + ' · ' : '') + p.rue + ' / ' + p.cpv).join(' ; ') || $('choixVide').textContent}`);
      if (AD.props[r[2]]) { await choisirAdresse(r[2]); continue; }
      r[0] = 'ok';
    }
    if (r[0] === 'photo') {
      // (photo d'essai en hauteur : le recadrage doit la mettre au format du cadre)
      const c = document.createElement('canvas'); c.width = 900; c.height = 1200;
      const g = c.getContext('2d'), d = g.createLinearGradient(0, 0, 0, 1200);
      d.addColorStop(0, '#2E7D57'); d.addColorStop(1, '#F2C94C'); g.fillStyle = d; g.fillRect(0, 0, 900, 1200);
      g.fillStyle = '#fff'; g.font = '120px sans-serif'; g.fillText('ESSAI', 260, 640);
      const blob = await new Promise((ok) => c.toBlob(ok, 'image/jpeg', 0.85));
      photoChoisie(new File([blob], 'essai.jpg', { type: 'image/jpeg' }));
      await garde(() => repondre('ok'));
      continue;
    }
    if (r[0] === 'pieces') {
      for (const x of r[1]) {
        if (x === 'precedent') { await garde(precedent); log(`Essai : Précédent dans les pièces -> « ${$('saisie').value} » remis dans la case`); $('saisie').value = ''; continue; }
        $('saisie').value = x[0]; $('surfH').value = x[1] || ''; $('surfA').value = x[2] || '';
        await garde(() => actionPieces('ajouter'));
      }
      log(`Essai : ${k} -> ${P.Segment(E.champ.forme.text, E.champ.s).items.map((it) => it.nom + (it.su ? ' (' + it.su + ')' : '')).join(' ; ')} -> ${r[2]}`);
      await garde(() => actionPieces(r[2]));
      continue;
    }
    if (r[0] === 'liste') {
      // comme à la main : on tape le début, la flèche prend le premier choix montré
      $('saisie').value = r[1];
      $('saisie').dispatchEvent(new Event('input'));
      deplacer(1);
      log(`Essai : liste « ${k} » (${$('choixN').textContent}) -> « ${$('saisie').value} »`);
      r[0] = 'ok';
    }
    if (r[0] === 'coche') {
      for (const nom of r[1]) {
        const i = CH.montres.findIndex((o) => T.SansDetail(o) === nom);
        if (i >= 0) choisir(i, true); else log(`Essai : choix « ${nom} » absent de la liste « ${k} »`, true);
      }
      for (const [nom, an] of Object.entries(r[2] || {})) { const o = CH.opts.find((x) => T.SansDetail(x) === nom); if (o) CH.sel.set(o, an); }
      majMulti();
      log(`Essai : cochés dans « ${k} » -> « ${$('saisie').value} »`);
      r[0] = 'ok';
    }
    await garde(() => repondre(r[0]));
  }
  await garde(relire);
  if (REL) {
    for (const x of REL.infos) log(`Relecture : ${x.titre} = ${x.v} (p. ${x.page})`);
    for (const x of REL.revoir) log(`Relecture : à revoir = ${x.t} (p. ${x.page})`);
  }
  await essaiModifs(appart ? 'appartement' : 'maison');
  await essaiClics(appart ? 'appartement' : 'maison');
  await PowerPoint.run(async (ctx) => { ctx.presentation.tags.add('ESSAI_FAIT', new Date().toISOString()); await ctx.sync(); });
  log(`Registre : ${REG ? REG.lignes.length + ' lignes' : 'absent'} ; mise à jour mensuelle ${window.Registre ? 'prête' : 'absente'}`);
  log(`Essai automatique : fin (${Math.round((performance.now() - t0) / 1000)} s).`);
  await ecrireJournal();
}
