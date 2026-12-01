/* Prototype « Avis Sélika » en complément web (Office.js).
   But : vérifier que PowerPoint Mac/Windows permet ce que fait le complément VBA :
   remplacer les [champs] en gardant la mise en forme du texte voisin, retirer le surlignage,
   recopier le conseiller, changer une photo, lire/écrire des repères (tags). */
'use strict';
const VERSION = '0.1.3';

// Données fictives : les pages du prototype sont publiques, les coordonnées réelles n'y figurent pas.
// (Version finale : la liste viendra des réglages de l'agence, comme Listes.txt aujourd'hui.)
const CONSEILLERS = [
  ['Conseiller ESSAI', '06.00.00.00.01', 'essai@exemple.fr'],
  ['Conseillère TEST', '06.00.00.00.02', 'test@exemple.fr'],
];
const TEXTE_TYPES = ['GeometricShape', 'TextBox', 'Placeholder', 'Callout', 'Freeform'];
const MARQUE = 'E3F1E9'; // surlignage des champs

const $ = (id) => document.getElementById(id);
const JOURNAL = [];
function log(msg, cls) {
  const li = document.createElement('li');
  li.textContent = msg;
  if (cls) li.className = cls;
  $('journal').prepend(li);
  JOURNAL.push((cls === 'err' ? '!! ' : '') + msg);
}
// Le journal est aussi écrit dans le document (repère JOURNAL_ESSAI), pour être relu hors de PowerPoint.
async function ecrireJournal() {
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.tags.add('JOURNAL_ESSAI', JOURNAL.join(' || ').slice(-3500));
    await ctx.sync();
  });
}

// ---------- essai automatique ----------
// Si le fichier s'appelle « Essai web… » et n'a pas encore été essayé, le scénario se joue tout seul.
async function essaiAuto() {
  const url = decodeURIComponent(Office.context.document.url || '');
  if (!/Essai web/i.test(url)) return;
  const fait = await PowerPoint.run(async (ctx) => {
    const t = ctx.presentation.tags.getItemOrNullObject('ESSAI_FAIT'); t.load('value'); await ctx.sync();
    return !t.isNullObject;
  });
  if (fait) { log('Essai automatique déjà joué sur ce fichier.'); return; }
  log('Essai automatique : début.');
  $('civilite').value = 'Monsieur et Madame';
  $('nom').value = 'Dupont-Essai';
  $('adresse').value = '15 Allée Stora';
  $('cpville').value = '33120 Arcachon';
  await garde(remplirClient);
  await garde(remplirConseiller);
  try {
    const r = await fetch('icone-80.png');
    const b = await r.blob();
    await garde(() => changerPhotoBase64(b));
  } catch (e) { log('Photo (essai) : ' + e.message, 'err'); }
  await PowerPoint.run(async (ctx) => { ctx.presentation.tags.add('ESSAI_FAIT', new Date().toISOString()); await ctx.sync(); });
  log('Essai automatique : fin.', 'ok');
  await ecrireJournal();
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.PowerPoint) {
    $('etat').textContent = 'Ouvrez ce panneau dans PowerPoint.';
    return;
  }
  for (const c of CONSEILLERS) {
    const o = document.createElement('option');
    o.value = c[0]; o.textContent = c[0];
    $('conseiller').appendChild(o);
  }
  $('btnClient').onclick = () => garde(remplirClient);
  $('btnConseiller').onclick = () => garde(remplirConseiller);
  $('btnPhoto').onclick = () => $('fichierPhoto').click();
  $('fichierPhoto').onchange = () => garde(changerPhoto);
  $('btnScan').onclick = () => garde(afficherChamps);
  $('btnDiag').onclick = () => garde(diagnostic);
  $('adresse').oninput = suggererAdresse;
  // le panneau se rouvre tout seul avec ce document
  Office.context.document.settings.set('Office.AutoShowTaskpaneWithDocument', true);
  Office.context.document.settings.saveAsync();
  diagnostic().then(afficherChamps).then(essaiAuto).then(ecrireJournal)
    .catch((e) => { log('Erreur : ' + e.message, 'err'); ecrireJournal(); });
});

async function garde(f) {
  document.body.classList.add('occupe');
  try { await f(); } catch (e) { log('Erreur : ' + (e.message || e) + (e.debugInfo ? ' — ' + JSON.stringify(e.debugInfo) : ''), 'err'); console.error(e); }
  finally { document.body.classList.remove('occupe'); }
}

// ---------- diagnostic : versions de l'API disponibles ----------
async function diagnostic() {
  const ok = [];
  for (let i = 1; i <= 10; i++) if (Office.context.requirements.isSetSupported('PowerPointApi', '1.' + i)) ok.push('1.' + i);
  const d = Office.context.diagnostics || {};
  $('etat').textContent = `PowerPoint ${d.platform || ''} ${d.version || ''} — API ${ok.length ? ok[ok.length - 1] : 'aucune'}`;
  log('Panneau v' + VERSION + ' — API PowerPoint disponibles : ' + (ok.join(', ') || 'aucune'));
  await PowerPoint.run(async (ctx) => {
    const t = ctx.presentation.tags.getItemOrNullObject('AVIS_SELIKA');
    const ty = ctx.presentation.tags.getItemOrNullObject('TYPE');
    t.load('value'); ty.load('value');
    await ctx.sync();
    log(t.isNullObject ? 'Ce document n\'est pas un avis Sélika (repère absent).' : `Repère lu : avis Sélika, type ${ty.isNullObject ? '?' : ty.value}.`, t.isNullObject ? 'err' : 'ok');
  });
}

// ---------- parcours des zones de texte ----------
// Renvoie [{slide, shape, text}] pour toutes les zones de texte (y compris dans les groupes si l'API le permet)
async function zonesTexte(ctx) {
  const slides = ctx.presentation.slides;
  slides.load('items/id');
  await ctx.sync();
  const res = [];
  let ignorees = 0;
  const parSlide = slides.items.map((s) => { const sh = s.shapes; sh.load('items/id,items/name,items/type'); return sh; });
  await ctx.sync();
  for (let i = 0; i < slides.items.length; i++) {
    let liste = parSlide[i].items.map((shape) => ({ shape, n: i + 1 }));
    // groupes (API 1.8)
    const groupes = liste.filter((x) => x.shape.type === 'Group');
    if (groupes.length && Office.context.requirements.isSetSupported('PowerPointApi', '1.8')) {
      const gs = groupes.map((g) => { const c = g.shape.group.shapes; c.load('items/id,items/name,items/type'); return { c, n: g.n }; });
      await ctx.sync();
      for (const g of gs) liste = liste.concat(g.c.items.map((shape) => ({ shape, n: g.n })));
    } else ignorees += groupes.length;
    for (const x of liste) {
      if (TEXTE_TYPES.includes(x.shape.type)) {
        x.tr = x.shape.textFrame.textRange;
        x.tr.load('text');
        res.push(x);
      } else if (x.shape.type === 'Table') ignorees++;
    }
  }
  await ctx.sync();
  for (const x of res) x.text = x.tr.text;
  return { zones: res, ignorees };
}

async function afficherChamps() {
  await PowerPoint.run(async (ctx) => {
    const { zones, ignorees } = await zonesTexte(ctx);
    const compte = {};
    for (const z of zones) for (const m of z.text.matchAll(/\[[^\]\r\n]+\]/g)) compte[m[0]] = (compte[m[0]] || 0) + 1;
    const cles = Object.keys(compte);
    $('restants').textContent = cles.length ? `${cles.length} champs restants : ` + cles.join(' ') : 'Plus aucun champ vert.';
    if (ignorees) log(`${ignorees} forme(s) non lues (tableaux ou groupes) : API insuffisante.`, 'err');
  });
}

// ---------- remplacement d'un champ, comme RemplacerPlage du VBA ----------
// Astuce du VBA : la valeur est écrite « à partir » du caractère voisin (hors champ), dont elle prend
// toute la mise en forme — surlignage compris, c'est-à-dire aucun. Le champ est ensuite effacé.
const FIN_LIGNE = /[\r\n\v\u000b]/;
async function remplacerChamp(ctx, cle, valeur) {
  const { zones } = await zonesTexte(ctx);
  let n = 0;
  for (const z of zones) {
    const positions = [];
    let p = z.text.indexOf(cle);
    while (p >= 0) { positions.push(p); p = z.text.indexOf(cle, p + cle.length); }
    let texte = z.text;
    for (const pos of positions.reverse()) {   // de la fin vers le début : les positions restent valables
      const fin = pos + cle.length;
      const avant = pos > 0 && !FIN_LIGNE.test(texte[pos - 1]) && texte[pos - 1] !== ']';
      const apres = fin < texte.length && !FIN_LIGNE.test(texte[fin]) && texte[fin] !== '[';
      if (valeur === '') {
        z.tr.getSubstring(pos, cle.length).text = '';
      } else if (avant) {
        // « X[champ] » -> « Xvaleur » : la plage commence par X, le nouveau texte prend son format
        z.tr.getSubstring(pos - 1, cle.length + 1).text = texte[pos - 1] + valeur;
      } else if (apres) {
        // « [champ]Y » : d'abord « Y » -> « valeurY » (format de Y), puis effacer le champ
        z.tr.getSubstring(fin, 1).text = valeur + texte[fin];
        await ctx.sync();
        z.tr.getSubstring(pos, cle.length).text = '';
      } else {
        z.tr.getSubstring(pos, cle.length).text = valeur;
        await ctx.sync();
        z.tr.getSubstring(pos, valeur.length).font.color = '#000000';
      }
      await ctx.sync();
      texte = texte.slice(0, pos) + valeur + texte.slice(fin);
      n++;
    }
  }
  return n;
}

// ---------- étape 1 : client ----------
function voieMinuscule(a) {
  // « 12 Allée des Pins » -> « 12 allée des Pins » : seul le premier mot après le numéro
  return a.replace(/^(\s*\d+\s*(?:bis|ter|quater)?\s+)(\S+)/i, (m, num, mot) => num + mot.toLowerCase());
}

async function remplirClient() {
  const civ = $('civilite').value, nom = $('nom').value.trim().toUpperCase();
  const adr = voieMinuscule($('adresse').value.trim()), cpv = $('cpville').value.trim();
  await PowerPoint.run(async (ctx) => {
    const t0 = performance.now();
    let n = 0;
    if (civ) n += await remplacerChamp(ctx, '[civilité]', civ);
    if (nom) n += await remplacerChamp(ctx, '[NOM DU CLIENT]', nom);
    if (adr) n += await remplacerChamp(ctx, '[adresse]', adr);
    if (cpv) n += await remplacerChamp(ctx, '[code postal et ville]', cpv);
    log(`Client : ${n} champ(s) remplacé(s) en ${Math.round(performance.now() - t0)} ms.`, 'ok');
  });
  await afficherChamps();
  await ecrireJournal();
}

// propositions de la Base Adresse Nationale
let minuterie;
function suggererAdresse() {
  clearTimeout(minuterie);
  const q = $('adresse').value.trim();
  if (q.length < 4) { $('propositions').innerHTML = ''; return; }
  minuterie = setTimeout(async () => {
    try {
      const r = await fetch('https://api-adresse.data.gouv.fr/search/?autocomplete=1&limit=5&lat=44.66&lon=-1.17&q=' + encodeURIComponent(q));
      const j = await r.json();
      const ul = $('propositions');
      ul.innerHTML = '';
      for (const f of j.features) {
        const li = document.createElement('li');
        li.textContent = f.properties.label;
        li.onclick = () => {
          $('adresse').value = voieMinuscule(f.properties.name);
          $('cpville').value = f.properties.postcode + ' ' + f.properties.city;
          ul.innerHTML = '';
        };
        ul.appendChild(li);
      }
    } catch (e) { log('Adresses : ' + e.message, 'err'); }
  }, 250);
}

// ---------- étape 2 : conseiller ----------
async function remplirConseiller() {
  const c = CONSEILLERS.find((x) => x[0] === $('conseiller').value);
  await PowerPoint.run(async (ctx) => {
    let n = 0;
    n += await remplacerChamp(ctx, '[conseiller]', c[0]);
    n += await remplacerChamp(ctx, '[téléphone du conseiller]', c[1]);
    n += await remplacerChamp(ctx, '[email du conseiller]', c[2]);
    // repère du conseiller sur la photo (comme le VBA : tag CONSEILLER)
    const ph = await trouverForme(ctx, 'Photo conseiller');
    if (ph) {
      ph.shape.tags.add('CONSEILLER', c[0]);
      await ctx.sync();
      const t = ph.shape.tags.getItemOrNullObject('CONSEILLER'); t.load('value'); await ctx.sync();
      log(`Repère de la photo : CONSEILLER = ${t.value}`, 'ok');
    }
    log(`Conseiller : ${n} champ(s) remplacé(s).`, 'ok');
  });
  await afficherChamps();
}

async function trouverForme(ctx, nom) {
  const slides = ctx.presentation.slides;
  slides.load('items/id');
  await ctx.sync();
  const listes = slides.items.map((s) => { const sh = s.shapes; sh.load('items/id,items/name,items/left,items/top,items/width,items/height'); return sh; });
  await ctx.sync();
  for (let i = 0; i < listes.length; i++) {
    const shape = listes[i].items.find((x) => x.name === nom);
    if (shape) return { shape, slide: slides.items[i], index: i };
  }
  return null;
}

// ---------- étape 3 : photo du conseiller ----------
function lireBase64(f) {
  return new Promise((ok, ko) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).split(',')[1]);
    r.onerror = () => ko(r.error);
    r.readAsDataURL(f);
  });
}

async function changerPhoto() {
  const f = $('fichierPhoto').files[0];
  if (!f) return;
  $('fichierPhoto').value = '';
  await changerPhotoBase64(f);
  await ecrireJournal();
}

async function changerPhotoBase64(f) {
  const b64 = await lireBase64(f);
  await PowerPoint.run(async (ctx) => {
    const ph = await trouverForme(ctx, 'Photo conseiller');
    if (!ph) { log('Forme « Photo conseiller » introuvable.', 'err'); return; }
    const { left, top, width, height } = ph.shape;
    const tag = ph.shape.tags.getItemOrNullObject('CONSEILLER'); tag.load('value');
    await ctx.sync();
    const ancienTag = tag.isNullObject ? '' : tag.value;
    const avant = ctx.presentation.slides.getItem(ph.slide.id).shapes;
    avant.load('items/id');
    await ctx.sync();
    const idsAvant = new Set(avant.items.map((s) => s.id));
    // 1) aller sur la diapo, 2) insérer l'image au même endroit, 3) supprimer l'ancienne, 4) renommer + repère
    ctx.presentation.setSelectedSlides([ph.slide.id]);
    await ctx.sync();
    await new Promise((ok, ko) => Office.context.document.setSelectedDataAsync(b64,
      { coercionType: Office.CoercionType.Image, imageLeft: left, imageTop: top, imageWidth: width, imageHeight: height },
      (r) => (r.status === Office.AsyncResultStatus.Succeeded ? ok() : ko(new Error(r.error.message)))));
    // la nouvelle image : la forme de la diapo qui n'existait pas avant l'insertion
    const formes = ctx.presentation.slides.getItem(ph.slide.id).shapes;
    formes.load('items/id,items/name,items/type');
    await ctx.sync();
    const nouvelles = formes.items.filter((s) => !idsAvant.has(s.id));
    if (nouvelles.length !== 1) { log(`Image insérée, mais ${nouvelles.length} forme(s) nouvelle(s) trouvée(s).`, 'err'); return; }
    const neuve = nouvelles[0];
    ph.shape.delete();
    neuve.name = 'Photo conseiller';
    if (ancienTag) neuve.tags.add('CONSEILLER', ancienTag);
    await ctx.sync();
    log(`Photo du conseiller remplacée (diapo ${ph.index + 1}, ${Math.round(width)}×${Math.round(height)} pt).`, 'ok');
  });
}
