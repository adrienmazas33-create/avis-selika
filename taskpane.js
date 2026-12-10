/* Avis Sélika — complément web PowerPoint (Office.js).
   Jalon 1 : nouvel avis à partir du modèle, champs verts remplis un par un dans le panneau
   (Valider, Précédent, Passer, Laisser vide, Retirer la phrase), recopie partout, repères compatibles avec le VBA.
   Les règles de texte sont dans texte.js (portées d'Avis.bas). */
'use strict';
const VERSION = '0.9.0';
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
async function chargerRegistre() {
  const t = await texteAgence('Coproprietes du Bassin.txt');
  if (t) { REG = A.LireRegistre(t); log(`Registre des copropriétés : ${REG.lignes.length} lignes (SharePoint de l’agence)`); return; }
  const urls = [localStorage.getItem('avisRegistreURL'), 'prive/coproprietes.txt?t=' + Date.now()].filter(Boolean);
  for (const u of urls) {
    try {
      const r = await fetch(u, { cache: 'no-store' });
      if (!r.ok) continue;
      REG = A.LireRegistre(await r.text());
      log(`Registre des copropriétés : ${REG.lignes.length} lignes`);
      return;
    } catch (e) { /* (pas de registre : les résidences viennent du poste et de la liste de l'agence) */ }
  }
  log('Registre des copropriétés : absent (données de l’agence à brancher)');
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
  const noms = [...new Set(['TYPE', 'PHOTO'].concat(T.NOMS_MEMOIRE))];
  const it = noms.map((n) => { const t = ctx.presentation.tags.getItemOrNullObject(n); t.load('value'); return t; });
  await ctx.sync();
  E.tags = {};
  noms.forEach((n, i) => { E.tags[n] = it[i].isNullObject ? '' : it[i].value; });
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
function message(t) { $('message').textContent = t || ''; $('message').hidden = !t; }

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
  return !['', 'niveau', '+ pièce', '+ annexe', 'configuration', 'type d’appartement', 'date de l’échange'].includes(k);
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
  const deja = (await reponsesDe(ctx, f)).map((p) => p.join(T.SEP_C));
  if (deja.includes(n)) return;
  f.shape.tags.add('AVIS_CHAMPS', deja.concat([n]).join(T.SEP_E));
  await ctx.sync();
}

async function memoriser(ctx, k, v) {
  const n = T.MEMOIRE[k];
  if (n) { ctx.presentation.tags.add(n, v); await ctx.sync(); }
  if (n === 'RESIDENCE') { await lireTags(ctx); retenirResidence(v); }
}

// ---------- poser, retirer ----------
async function poser(ctx, f, s, e, k, v) {
  v = String(v).replace(/[\r\n]+/g, ' ').trim();
  if (!v) return retirer(ctx, f, s, e, k);
  if (k === 'nombre de lots de stationnement' && /^[0 ]+$/.test(v)) return retirer(ctx, f, s, e, k);
  v = T.Formater(k, v);
  const lab = f.text.slice(s + 1, e);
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
  if (T.EstPartout(k)) await remplirPartout(ctx, k, v);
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

// Ce qui est saisi une fois se recopie partout (RemplirPartout)
async function remplirPartout(ctx, k, v) {
  const doc = await lireAvis(ctx);
  let n = 0;
  for (const p of doc) for (const f of p.formes) {
    if (!f.text) continue;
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
}

async function suivant() {
  message('');
  await PowerPoint.run(async (ctx) => {
    const t0 = performance.now();
    let doc = await lireAvis(ctx);
    await lireTags(ctx);          // (avant prochain : la photo déjà posée n'est plus demandée)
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

function champSaisie() { return E.champ && E.champ.k.startsWith('autres') ? $('saisieLongue') : $('saisie'); }

function afficherChamp(doc, c) {
  vue('vChamp');
  document.querySelector('main').scrollTop = 0;
  const restants = champsRestants(doc);
  const total = restants.length + E.faits.length;
  const pct = total ? Math.round(100 * E.faits.length / total) : 100;
  $('hPage').textContent = `Page ${c.page.n} · Votre avis de valeur`;
  const nivNom = c.k === '+ pièce' ? P.NomNiveau(c.forme.text, c.s) : '';
  $('hTitre').textContent = T.LibelleChamp(c.lab) + (nivNom ? ' · ' + nivNom.charAt(0).toLowerCase() + nivNom.slice(1) : '');
  $('hPctN').textContent = pct + ' %';
  $('hRestants').textContent = `${restants.length} à remplir`;
  $('barre').style.width = pct + '%';
  $('rappel').textContent = E.dernier;
  $('aide').textContent = aideDe(c.k);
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
  if (c.k === 'adresse') E.adrProp = null;
  if (c.k === 'niveau') v = P.NiveauParDefaut(P.NumeroNiveau(c.forme.text, c.s), E.tags.CONFIG, E.tags.TYPE === 'appartement');
  if (E.precedente && E.precedente.act === 'ok' && E.precedente.v.trim()) v = E.precedente.v;
  champSaisie().value = v;
  preparerChoix(c.k, v);
  if (c.k === 'adresse') preparerAdresses();
  $('blocPieces').hidden = !EST_PIECES(c.k);
  $('btnValider').textContent = EST_PIECES(c.k) ? 'Ajouter ›' : c.photo ? 'Insérer la photo ›' : 'Valider ›';
  if (EST_PIECES(c.k)) preparerPieces(c);
  // date de l'échange : case « recontacté »
  const avecCase = c.k === 'date de l’échange';
  $('blocCase').hidden = !avecCase;
  $('caseTexte').textContent = 'Le client a accepté d’être recontacté (sinon ce paragraphe est retiré)';
  $('caseV').checked = !(E.precedente && E.precedente.act === 'ok' && E.precedente.caseV === false);
  E.precedente = null;
  $('btnPrecedent').disabled = E.pile.length < 2;
  // sur cette page : champs faits, celui-ci, ceux qui restent
  const ul = $('surPage');
  ul.innerHTML = '';
  const ici = E.faits.filter((x) => x.page === c.page.n);
  for (const x of ici) ul.appendChild(ligne(x.lab, x.v, 'fait'));
  const reste = restants.filter((r) => r.page.n === c.page.n);
  for (const r of reste) {
    const moi = r.forme.cle === c.forme.cle && r.s === c.s;
    const li = ligne(T.LibelleChamp(r.lab), '', moi ? 'ici' : 'reste');
    if (!moi) li.onclick = () => garde(() => aller(r));
    ul.appendChild(li);
  }
  $('surPageN').textContent = `${ici.length + 1} / ${ici.length + reste.length}`;
  const ens = prochain(doc, { iSl: c.iSl, iSh: c.iSh, saut: c.saut + 1 });
  $('ensuite').textContent = 'Ensuite → ' + (ens ? T.LibelleChamp(ens.lab) : 'fin de l’avis');
}

const SANS_LISTE = new Set();
const EST_PIECES = (k) => k === '+ pièce' || k === '+ annexe';

// ---------- liste de choix sous la saisie (une ou plusieurs réponses) ----------
const CH = { cl: '', opts: [], multi: false, montres: [], cur: -1, sel: new Map() };   // sel : choix coché -> année

function preparerChoix(k, v) {
  const cl = SANS_LISTE.has(k) ? '' : T.CleListe(k);
  const base = cl && LST.listes[cl];
  CH.cl = base ? cl : '';
  CH.multi = !!base && LST.multi.has(cl);
  const h = habitudes();
  CH.opts = base ? T.AvecHabitudes(base, (x) => h[cl + '|' + x]) : [];
  CH.sel = new Map(); CH.cur = -1;
  // (réponse remise par « Précédent » : les choix qu'elle contient sont recochés)
  if (CH.multi && v) for (const o of CH.opts) if (!T.EstTitre(o) && v.indexOf(T.TexteChoix(o, '')) >= 0 && !CH.sel.has(o)) CH.sel.set(o, '');
  $('blocChoix').hidden = !base;
  $('saisie').placeholder = base ? (CH.multi ? 'Cochez dans la liste, ou tapez votre texte' : 'Tapez pour chercher, ou votre texte') : '';
  montrerChoix(CH.multi ? '' : '');
}

function montrerChoix(filtre) {
  if (!CH.cl) return;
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
    const t = document.createElement('span'); t.className = 'txt'; t.textContent = T.Affiche(o); li.appendChild(t);
    if (CH.multi && T.AvecAnnee(o)) {
      const an = document.createElement('input');
      an.className = 'an'; an.placeholder = 'année'; an.inputMode = 'numeric'; an.maxLength = 4; an.value = CH.sel.get(o) || '';
      an.onclick = (ev) => ev.stopPropagation();
      an.oninput = () => { CH.sel.set(o, an.value); li.classList.add('coche'); majMulti(); };
      li.appendChild(an);
    }
    li.onmousedown = (ev) => { if (ev.target.tagName !== 'INPUT') ev.preventDefault(); };   // (la saisie garde le focus)
    li.onclick = () => { choisir(i, true); if (E.champ && EST_PIECES(E.champ.k)) $('surfH').focus(); };   // (pièce choisie : sa surface)
    li.ondblclick = () => { if (!CH.multi) $('btnValider').click(); };
    if (i === CH.cur) li.classList.add('cur');
    ul.appendChild(li);
  });
  const nb = CH.opts.filter((o) => !T.EstTitre(o)).length, n = CH.montres.filter((o) => !T.EstTitre(o)).length;
  $('choixN').textContent = filtre && filtre.trim() ? `${n} choix sur ${nb}` : `${nb} choix`;
  $('choixVide').hidden = n > 0;
  $('choixVide').textContent = `Aucun choix ne correspond. Entrée pour garder « ${(filtre || '').trim()} ».`;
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
    $('saisie').value = T.SansDetail(o);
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
// remplir : recadrée au centre pour couvrir tout le cadre (JPEG) ; sinon entière au centre, fond transparent (PNG)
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
  if (!garde && cadre) garde = cadre;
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
    E.faits.push({ page: c.page.n, lab: 'Photo de la façade', v: PH.fichier.name || 'posée' });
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
    for (const p of pages) await insererImage(ctx, p.id, forme, (W, H) => imagePourCadre(blob, W, H, remplir), remplir);
  }
  log(`Images du conseiller ${nom} : ${manque.length ? 'manque ' + manque.join(', ') : 'photo et signature posées'}`, manque.length > 0);
  if (manque.length) E.manqueConseiller = `Pour ${nom}, il manque ${manque.join(' et ')} dans le dossier des conseillers : l’image du modèle reste en place.`;
}

// ---------- pièces, annexes et niveaux (Repeteur) ----------
const PC = { cle: '', ajoutees: 0, ed: 0, confirme: false };
function preparerPieces(c) {
  if (PC.cle !== c.forme.cle + '|' + c.k) Object.assign(PC, { cle: c.forme.cle + '|' + c.k, ajoutees: 0, ed: 0, confirme: false });
  const annexe = c.k === '+ annexe', appart = E.tags.TYPE === 'appartement';
  const t = c.forme.text;
  // niveaux (déjà remplis, en cours, annoncés par la configuration)
  const nv = annexe ? [] : P.ResumeNiveaux(t, c.s, E.tags.CONFIG, appart);
  $('niveaux').innerHTML = '';
  if (nv.length > 1) for (const x of nv) {
    const li = document.createElement('li');
    li.className = x.etat;
    li.textContent = x.nom + (x.etat === 'ok' ? ` · ${String(x.total).replace('.', ',')} m²` : x.etat === 'cours' ? ' · en cours' : '');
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
  $('piecesVide').textContent = annexe ? 'Aucune annexe pour l’instant.' : 'Aucune pièce sur ce niveau pour l’instant.';
  // boutons d'un clic
  const h = habitudes();
  $('frequentes').innerHTML = '';
  for (const nom of P.Frequentes(LST.listes[c.k], (x) => h[c.k + '|' + x], c.k, appart)) {
    const b = document.createElement('button'); b.className = 'puce'; b.textContent = '+ ' + nom;
    b.onclick = () => { $('saisie').value = nom; $('surfH').focus(); };
    $('frequentes').appendChild(b);
  }
  $('libSurfA').hidden = annexe; $('surfA').hidden = annexe;
  $('surfH').value = ''; $('surfA').value = '';
  // total des pièces et surface habitable
  const tot = P.Totaux(E.textes || [t]);
  const sh = E.tags.SH;
  $('totalPieces').textContent = annexe ? '' : `Total des pièces : ${String(tot.pieces).replace('.', ',')} m²`
    + (tot.annexes ? ` (+ ${String(tot.annexes).replace('.', ',')} m² annexes)` : '') + (sh ? `   ·   surface habitable : ${sh} m²` : '');
  $('btnNiveau').hidden = annexe || /plain-pied/i.test(E.tags.CONFIG);
  $('btnFinPieces').textContent = annexe ? 'Terminer les annexes' : 'Terminer les pièces';
  $('saisie').placeholder = annexe ? 'Annexe (ex. : garage 18)' : 'Pièce (ex. : chambre 12,5)';
}
function corrigerPiece(i, it) {
  PC.ed = i;
  const su = P.SurfacesPiece(it.su);
  $('saisie').value = P.SansNumero(it.nom);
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
  if (act === 'ajouter' && !nom) act = 'fin';
  // (la configuration annonce plus de niveaux : on le dit une fois avant de terminer)
  if (act === 'fin' && c.k === '+ pièce' && !PC.confirme) {
    const att = P.NiveauxAttendus(E.tags.CONFIG), n = P.NumeroNiveau(c.forme.text, c.s);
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
    const ch = f && T.ChercherChamp(f.text, 0, c.k);
    if (!ch) { message('Ce champ a changé dans l’avis.'); return; }
    let r = { t: f.text, s: ch.s, e: ch.e };
    const avant = P.Segment(f.text, ch.s).items;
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
      r = P.Modifier(r.t, r.s, r.e, c.k, avant.length, 0);
      PC.ajoutees--;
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
    if (fini) {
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
  PC.ed = 0; PC.confirme = false;
  if (fini) {
    E.faits.push({ page: c.page.n, lab: T.LibelleChamp(c.lab), v: rappel.split(' : ')[1] || '' });
    PC.cle = '';
    E.sig = '';
    return suivant();
  }
  await rafraichirPieces();
  $('saisie').value = act === 'precedent' ? nom : '';
  $('surfH').value = act === 'precedent' ? hab : ''; $('surfA').value = act === 'precedent' ? utile : '';
  $('saisie').focus();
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
    const ch = f && T.ChercherChamp(f.text, 0, E.champ.k);
    if (!ch) return;
    Object.assign(E.champ, { forme: f, s: ch.s, e: ch.e });
    await lireTags(ctx);
    $('rappel').textContent = E.dernier;
    preparerChoix(E.champ.k, '');
    preparerPieces(E.champ);
    $('btnValider').textContent = 'Ajouter ›';
    $('btnPrecedent').disabled = E.pile.length < 2 && PC.ajoutees === 0;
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
  const ag = AG();
  $('bandeauAgence').hidden = !!(ag && ag.connecte());
}
async function boutonConnexion() {
  if (!(await connexionAgence(true))) { message('Connexion à l’agence impossible : voir le journal.'); return; }
  await chargerListes();
  await chargerRegistre();
  message('Connecté à l’agence (' + AG().compte() + ') : listes, conseillers et registre à jour.');
  if (E.champ) preparerChoix(E.champ.k, $('saisie').value);
}

function aideDe(k) {
  if (k === 'photo de la façade') return 'Choisissez la photo de la façade (JPEG ou PNG ; une photo iPhone HEIC peut ne pas s’ouvrir) : elle est recadrée pour remplir le cadre de la première page. « Laisser vide » garde le cadre sans photo.';
  if (k === '+ annexe') return 'Choisissez l’annexe (ou tapez-la), sa surface si besoin, puis Entrée. « Terminer les annexes » quand la liste est complète.';
  if (k === '+ pièce') return 'Tapez la pièce et sa surface d’un trait (« chambre 12,5 ») puis Entrée, ou choisissez-la dans la liste. '
    + (/plain-pied/i.test(E.tags.CONFIG) ? '' : '« Niveau suivant » pour l’étage, ') + '« Terminer les pièces » quand tout est saisi.';
  if (k === 'conseiller') return 'Choisissez le conseiller : son téléphone, son e-mail, sa photo et sa signature suivent tout seuls.' + (AG() && AG().connecte() ? '' : ' (Conseillers fictifs : connectez-vous à l’agence pour les vrais.)');
  if (k === 'adresse') return E.tags.TYPE === 'appartement'
    ? 'Numéro et rue (ex. : 12 allée des Pins), ou le nom de la résidence. Cliquez une proposition : le code postal et la ville suivent tout seuls.'
    : 'Numéro et rue (ex. : 12 allée des Pins). Cliquez une adresse proposée : le code postal et la ville suivent tout seuls.';
  const ac = aideCopro(k);
  if (ac) return ac;
  const cl = T.CleListe(k);
  if (cl && LST.listes[cl]) return LST.multi.has(cl)
    ? 'Cochez un ou plusieurs choix. Vous pouvez compléter le texte avant de valider.'
    : 'Choisissez dans la liste ou tapez votre texte. Vous pouvez le compléter avant de valider.';
  return T.AideChamp(k) || 'Tapez la réponse, puis Entrée.';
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
  $('hPage').textContent = 'Votre avis de valeur';
  $('hTitre').textContent = rest.length ? 'Champs passés' : 'Avis complet';
  $('hPctN').textContent = rest.length ? Math.round(100 * E.faits.length / (E.faits.length + rest.length)) + ' %' : '100 %';
  $('hRestants').textContent = rest.length ? `${rest.length} à remplir` : '';
  $('barre').style.width = rest.length ? '90%' : '100%';
  $('finTexte').textContent = rest.length
    ? `Tous les champs ont été parcourus, sauf ${rest.length === 1 ? 'un champ passé' : rest.length + ' champs passés'}. Cliquez sur un champ pour le remplir maintenant.`
    : 'Tous les champs ont été parcourus. Relisez l’avis avant de créer le PDF.';
  const ul = $('finListe');
  ul.innerHTML = '';
  for (const r of rest.slice(0, 60)) {
    const li = ligne(T.LibelleChamp(r.lab), 'p. ' + r.page.n, 'reste');
    li.onclick = () => garde(() => aller(r));
    ul.appendChild(li);
  }
  log(`Fin du parcours : ${rest.length} champ(s) restant(s).`);
}

// ---------- relecture avant envoi, puis PDF (Relecture et Terminer du VBA) ----------
const RL = window.Relecture;
let REL = null;
async function relire() {
  message('');
  await PowerPoint.run(async (ctx) => {
    const doc = await lireAvis(ctx);
    await lireTags(ctx);
    const textes = doc.flatMap((p) => p.formes.filter((f) => f.text).map((f) => ({ page: p.n, text: f.text, cle: f.cle })));
    const restants = champsRestants(doc).map((r) => ({ lab: T.LibelleChamp(r.lab), page: r.page.n, cle: r.forme.cle, r }));
    const photo = doc.flatMap((p) => p.formes).find((f) => f.name === NOM_PHOTO);
    REL = RL.Relecture(textes, E.tags, restants, !!photo, P.NiveauxAttendus(E.tags.CONFIG));
    for (const x of REL.revoir) {
      if (x.champ) x.r = restants[0].r;
      if (x.photo && photo) x.cle = photo.cle;
    }
    REL.restants = restants.length;
  });
  vue('vRelecture');
  $('hPage').textContent = 'Votre avis de valeur';
  $('hTitre').textContent = 'Relecture avant envoi';
  $('blocPdf').hidden = true;
  $('relContexte').textContent = REL.revoir.length ? 'Vérifiez les informations clés. Quelques points sont à revoir (en bas).' : 'Vérifiez les informations clés. Tout est rempli.';
  const remplir = (ul, items, f) => {
    ul.innerHTML = '';
    for (const x of items) {
      const li = document.createElement('li');
      f(li, x);
      if (x.cle || x.r) { li.className = 'va'; li.onclick = () => garde(() => (x.r ? aller(x.r) : allerForme(x.cle))); li.title = x.page ? 'Page ' + x.page : ''; }
      ul.appendChild(li);
    }
  };
  remplir($('relInfos'), REL.infos, (li, x) => { const b = document.createElement('b'); b.textContent = x.titre; li.append(b, ' ' + x.v); });
  remplir($('relRevoir'), REL.revoir, (li, x) => { li.textContent = x.t; });
  $('blocRevoir').hidden = !REL.revoir.length;
  $('btnPdf').textContent = REL.revoir.length ? 'Créer le PDF quand même ›' : 'Tout est bon : créer le PDF ›';
  log(`Relecture : ${REL.revoir.length} point(s) à revoir.`);
}
async function allerForme(cle) {
  const [sid, shid] = cle.split('/');
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.setSelectedSlides([sid]);
    await ctx.sync();
    try { ctx.presentation.slides.getItem(sid).setSelectedShapes([shid]); await ctx.sync(); } catch (e) { /* (la diapo suffit) */ }
  });
}
function plateforme() {
  const p = (Office.context.diagnostics && Office.context.diagnostics.platform) || '';
  return /mac/i.test(p) ? 'mac' : /online|web/i.test(p) ? 'web' : 'pc';
}
function preparerPdf() {
  const nom = RL.NomPdf(E.tags);
  $('nomPdf').value = nom;
  const pl = plateforme();
  const etapes = pl === 'mac'
    ? ['Enregistrez l’avis (⌘ S).', 'Menu Fichier › Exporter…', 'Format de fichier : PDF ; collez le nom ci-dessous dans « Exporter sous », puis Exporter.']
    : pl === 'web'
      ? ['Fichier › Créer une copie › Télécharger au format PDF (ou Fichier › Exporter › PDF).', 'Renommez le PDF téléchargé avec le nom ci-dessous.']
      : ['Enregistrez l’avis (Ctrl + S).', 'Fichier › Exporter › Créer un document PDF/XPS.', 'Collez le nom ci-dessous comme nom de fichier, puis Publier.'];
  const ol = $('pdfEtapes'); ol.innerHTML = '';
  for (const e of etapes) { const li = document.createElement('li'); li.textContent = e; ol.appendChild(li); }
  $('pdfNote').textContent = (REL && REL.restants ? 'Attention : il reste des champs entre crochets, ils apparaîtront dans le PDF. ' : '') +
    'Le PDF se range à côté de l’avis ; vous pourrez encore corriger l’avis et refaire le PDF.';
  $('blocPdf').hidden = false;
  $('blocPdf').scrollIntoView({ behavior: 'smooth' });
  log('PDF : ' + nom);
}
async function copierNom() {
  const i = $('nomPdf');
  let ok = false;
  try { await navigator.clipboard.writeText(i.value); ok = true; } catch (e) { /* (presse-papiers refusé : copie classique) */ }
  if (!ok) { i.focus(); i.select(); try { ok = document.execCommand('copy'); } catch (e) { ok = false; } }
  $('btnCopierNom').textContent = ok ? 'Copié ✓' : 'Sélectionné : ⌘C / Ctrl+C';
  setTimeout(() => { $('btnCopierNom').textContent = 'Copier le nom'; }, 2500);
}

async function aller(r) {
  E.pile.pop();               // (le champ en cours n'a pas bougé : son instantané est inutile)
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
  if (act !== 'passer' && rappel) E.faits.push({ page: c.page.n, lab: T.LibelleChamp(c.lab), v: act === 'ok' ? rappel.split(' : ').slice(1).join(' : ') : rappel.split(' : ')[1] || '' });
  await suivant();
  if (E.manqueConseiller) { message(E.manqueConseiller); E.manqueConseiller = ''; }
}

async function precedent() {
  // pièces ajoutées à ce champ : « Précédent » retire seulement la dernière et la remet dans les cases
  if (E.champ && EST_PIECES(E.champ.k) && PC.ajoutees > 0) return actionPieces('precedent');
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

function arreter() {
  E.pile = []; E.champ = null;
  vue('vAccueil');
  $('hPage').textContent = 'Sélika Immobilier';
  $('hTitre').textContent = 'Avis de valeur';
  $('accueilTexte').textContent = 'Remplissage arrêté. Vous pouvez modifier l’avis à la main, puis reprendre.';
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
  $('btnMaison').onclick = () => garde(() => nouvelAvis('maison'));
  $('btnAppart').onclick = () => garde(() => nouvelAvis('appartement'));
  $('btnReprendre').onclick = () => garde(() => { E.pos = { iSl: 0, iSh: 0, saut: 0 }; E.pile = []; return suivant(); });
  $('btnValider').onclick = () => garde(() => repondre('ok'));
  $('btnVide').onclick = () => garde(() => repondre('vide'));
  $('btnPhrase').onclick = () => garde(() => repondre('phrase'));
  $('btnPasser').onclick = () => garde(() => repondre('passer'));
  $('btnPrecedent').onclick = () => garde(precedent);
  $('btnArreter').onclick = arreter;
  $('btnNiveau').onclick = () => garde(() => actionPieces('niveau'));
  $('btnConnexion').onclick = () => garde(boutonConnexion);
  $('btnRelire').onclick = () => garde(relire);
  $('btnRelire2').onclick = () => garde(relire);
  $('btnRelireP').onclick = () => garde(relire);
  // retour : au champ en cours (relecture ouverte en route), sinon à l'écran de fin
  $('btnRelRetour').onclick = () => garde(async () => { if (E.champ) { E.pile.pop(); await suivant(); } else await PowerPoint.run(async (ctx) => afficherFin(await lireAvis(ctx))); });
  $('btnPdf').onclick = preparerPdf;
  $('btnCopierNom').onclick = copierNom;
  $('fichierPhoto').onchange = (ev) => photoChoisie(ev.target.files && ev.target.files[0]);
  $('btnFinPieces').onclick = () => garde(() => actionPieces('fin'));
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
  'eau chaude': [['ok', 'ballon thermodynamique']],
  'prix bas': [['ok', '650000']],
  'prix haut': [['ok', '690000']],
  'date de l’avis': [['ok', '']],
};
// appartement : la résidence tapée par son nom dans la case adresse (registre : nom, code postal et lots suivent)
const SCENARIO_APPART = {
  'adresse': [['adresse', 'perli', 0]],
  'nom de la résidence': [['ok', '']],
  'complément d’adresse': [['ok', 'bât A, 3e étage']],
  'type d’appartement': [['liste', 't3']],
  'année de l’immeuble': [['ok', '1972']],
  '+ pièce': [['pieces', [['entrée'], ['séjour 28,4'], ['cuisine 4 x 2,5'], ['chambre', '11'], ['chambre', '10,2'], ['salle de bains 4,5']], 'fin']],
  '+ annexe': [['pieces', [['balcon 6'], ['cave n° 12'], ['parking couvert']], 'fin']],
};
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
    preparerPdf();
  }
  await PowerPoint.run(async (ctx) => { ctx.presentation.tags.add('ESSAI_FAIT', new Date().toISOString()); await ctx.sync(); });
  log(`Essai automatique : fin (${Math.round((performance.now() - t0) / 1000)} s).`);
  await ecrireJournal();
}
