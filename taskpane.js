/* Avis Sélika — complément web PowerPoint (Office.js).
   Jalon 1 : nouvel avis à partir du modèle, champs verts remplis un par un dans le panneau
   (Valider, Précédent, Passer, Laisser vide, Retirer la phrase), recopie partout, repères compatibles avec le VBA.
   Les règles de texte sont dans texte.js (portées d'Avis.bas). */
'use strict';
const VERSION = '0.3.0';
const T = window.Texte;

// Données fictives : le dépôt est public. Les vrais conseillers viendront du SharePoint de l'agence (jalon 5).
const CONSEILLERS = [
  ['Conseiller ESSAI', '06.00.00.00.01', 'essai@exemple.fr'],
  ['Conseillère TEST', '06.00.00.00.02', 'test@exemple.fr'],
];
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
const E = { pos: { iSl: 0, iSh: 0, saut: 0 }, pile: [], faits: [], dernier: '', saute: false, champ: null, precedente: null, sig: '' };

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
      if (f.text) {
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
  if (txt === '') {
    if (len > 0) f.tr.getSubstring(pos, len).text = '';
  } else if (estNormal(t, pos - 1, champs)) {
    f.tr.getSubstring(pos - 1, len + 1).text = t[pos - 1] + txt;
  } else if (estNormal(t, pos + len, champs)) {
    f.tr.getSubstring(pos + len, 1).text = txt + t[pos + len];
    await ctx.sync();
    if (len > 0) f.tr.getSubstring(pos, len).text = '';
  } else {
    // aucun voisin ordinaire (champ seul dans son paragraphe) : couleur reprise d'un autre caractère de la forme
    f.tr.getSubstring(pos, len).text = txt;
    await ctx.sync();
    await commeLeTexte(ctx, f, pos, txt.length, champs);
  }
  await ctx.sync();
  await verifier(ctx, f, T.Appliquer(t, { pos, len, txt }));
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
    const c = CONSEILLERS.find((x) => T.Cle(x[0]) === T.Cle(v));
    if (c) { await remplirPartout(ctx, 'téléphone du conseiller', c[1]); await remplirPartout(ctx, 'email du conseiller', c[2]); }
  }
  if (k === 'configuration' && /plain-pied/i.test(v)) await retirerPartout(ctx, 'niveau');
  if (k === 'type d’appartement') {
    if (/triplex/i.test(v)) ctx.presentation.tags.add('CONFIG', 'sur trois niveaux');
    else if (/duplex/i.test(v)) ctx.presentation.tags.add('CONFIG', 'sur deux niveaux');
    else await sansNiveaux(ctx);
    await ctx.sync();
  }
  if (T.EstPartout(k)) await remplirPartout(ctx, k, v);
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
  for (const v of ['vAccueil', 'vChamp', 'vFin']) $(v).hidden = v !== nom;
  $('pied').hidden = nom !== 'vChamp';
  $('hPct').hidden = nom === 'vAccueil';
}

async function suivant() {
  message('');
  await PowerPoint.run(async (ctx) => {
    const t0 = performance.now();
    let doc = await lireAvis(ctx);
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
}

function champSaisie() { return E.champ && E.champ.k.startsWith('autres') ? $('saisieLongue') : $('saisie'); }

function afficherChamp(doc, c) {
  vue('vChamp');
  const restants = champsRestants(doc);
  const total = restants.length + E.faits.length;
  const pct = total ? Math.round(100 * E.faits.length / total) : 100;
  $('hPage').textContent = `Page ${c.page.n} · Votre avis de valeur`;
  $('hTitre').textContent = T.LibelleChamp(c.lab);
  $('hPctN').textContent = pct + ' %';
  $('hRestants').textContent = `${restants.length} à remplir`;
  $('barre').style.width = pct + '%';
  $('rappel').textContent = E.dernier;
  $('aide').textContent = aideDe(c.k);
  const ph = T.PhraseContexte(c.forme.text, c.s, c.e);
  $('phrase').textContent = ph;
  $('blocPhrase').hidden = !ph;
  const long = c.k.startsWith('autres');
  $('saisie').hidden = long; $('saisieLongue').hidden = !long;
  let v = T.ValeurParDefaut(c.k);
  if (E.precedente && E.precedente.act === 'ok' && E.precedente.v.trim()) v = E.precedente.v;
  champSaisie().value = v;
  // propositions (conseillers fictifs en attendant les listes du SharePoint)
  $('propositions').innerHTML = '';
  if (c.k === 'conseiller') for (const x of CONSEILLERS) { const o = document.createElement('option'); o.value = x[0]; $('propositions').appendChild(o); }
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

function aideDe(k) {
  if (k === '+ pièce' || k === '+ annexe' || k === 'niveau') return 'La saisie guidée des pièces arrive à l’étape 4 du portage. Pour l’instant : « Passer », ou tapez le texte tel qu’il doit paraître.';
  if (k === 'conseiller') return 'Choisissez le conseiller : son téléphone et son e-mail suivent tout seuls. (Conseillers fictifs en attendant les données de l’agence.)';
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
    : 'Tous les champs ont été parcourus. Relisez l’avis (la relecture guidée et le PDF arrivent aux étapes suivantes du portage).';
  const ul = $('finListe');
  ul.innerHTML = '';
  for (const r of rest.slice(0, 60)) {
    const li = ligne(T.LibelleChamp(r.lab), 'p. ' + r.page.n, 'reste');
    li.onclick = () => garde(() => aller(r));
    ul.appendChild(li);
  }
  log(`Fin du parcours : ${rest.length} champ(s) restant(s).`);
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
    if (act === 'ok' && c.k === 'date de l’échange' && !caseV) {
      f.shape.delete();
      await ctx.sync();
      E.pos.saut = 0; E.sig = '';
      rappel = 'Paragraphe du rappel retiré (pas de recontact)';
    } else if (act === 'ok') {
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
}

async function precedent() {
  if (E.pile.length < 2) return;
  E.pile.pop();
  const snap = E.pile.pop();
  await PowerPoint.run(async (ctx) => { await restaurer(ctx, snap); });
  E.pos = { ...snap.pos };
  E.precedente = snap.reponse;
  E.faits.length = snap.faits;
  E.dernier = snap.dernier;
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
  $('saisie').addEventListener('keydown', (ev) => { if (ev.key === 'Enter') { ev.preventDefault(); $('btnValider').click(); } });
  $('saisieLongue').addEventListener('keydown', (ev) => { if (ev.key === 'Enter' && !ev.shiftKey) { ev.preventDefault(); $('btnValider').click(); } });
  await garde(async () => {
    await diagnostic();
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
  'conseiller': [['ok', 'Conseiller ESSAI']],
  'civilité': [['ok', 'Monsieur et Madame']],
  'nom du client': [['ok', 'jean et marie dupont-essai']],
  'adresse': [['ok', '15 Allée Stora']],
  'code postal et ville': [['ok', '33120 Arcachon']],
  'date de l’échange': [['ok', '']],
  'type de bien': [['ok', 'villa']],
  'nom de la villa': [['vide']],
  'année de construction': [['ok', '1995'], ['ok', '1996']],
  'constructeur': [['precedent'], ['ok', 'Maisons Essai']],
  'surface habitable': [['ok', '4,2 x 30']],
  'surface du terrain': [['ok', '850']],
  'configuration': [['ok', 'de plain-pied']],
  'niveau des prestations': [['ok', 'de bonne qualité']],
  'menuiseries': [['ok', 'PVC']],
  'vitrage': [['ok', 'double vitrage']],
  'volets': [['vide']],
  'chauffage': [['phrase']],
  'eau chaude': [['ok', 'ballon thermodynamique']],
  'prix bas': [['ok', '650000']],
  'prix haut': [['ok', '690000']],
  'date de l’avis': [['ok', '']],
};
async function essaiAuto() {
  if (await PowerPoint.run(async (ctx) => (await lireRepere(ctx, 'ESSAI_FAIT')) !== '')) { log('Essai automatique déjà joué sur ce fichier.'); return; }
  log('Essai automatique : début.');
  const t0 = performance.now();
  const plan = JSON.parse(JSON.stringify(SCENARIO));
  for (let i = 0; i < 200 && E.champ; i++) {
    const k = E.champ.k;
    const r = (plan[k] && plan[k].shift()) || ['passer'];
    if (r[0] === 'precedent') {
      await garde(precedent);
      log(`Essai : Précédent depuis « ${k} » -> « ${E.champ.k} », valeur remise « ${champSaisie().value} »`);
      continue;
    }
    if (r[0] === 'ok' && r[1]) champSaisie().value = r[1];
    await garde(() => repondre(r[0]));
  }
  await PowerPoint.run(async (ctx) => { ctx.presentation.tags.add('ESSAI_FAIT', new Date().toISOString()); await ctx.sync(); });
  log(`Essai automatique : fin (${Math.round((performance.now() - t0) / 1000)} s).`);
  await ecrireJournal();
}
