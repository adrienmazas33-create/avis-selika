/* Avis Sélika — connexion au compte Microsoft de l'agence et lecture de ses données sur SharePoint (Microsoft Graph).
   Les données (listes, registre des copropriétés, photos et signatures des conseillers) restent sur le SharePoint
   de l'agence : sans connexion, SharePoint refuse l'accès. Rien de privé n'est dans ce dépôt.
   Connexion : 1) celle d'Office (NAA, sans rien demander si PowerPoint est connecté au compte de l'agence),
   2) session déjà ouverte dans ce panneau, 3) petite fenêtre de connexion (connexion.html), sur un clic. */
(function (racine) {
  'use strict';
  const CONFIG = {
    client: 'd391e572-f79a-4f0b-921b-62ea67f1f630',            // application « Avis Sélika » (Entra de l'agence)
    locataire: 'ab7461c1-aa4a-4243-981c-a861372ebe1c',
    portees: ['Files.Read.All', 'Sites.Read.All'],
    site: 'selikaimobilier.sharepoint.com',                      // site principal, bibliothèque « Documents »
    dossier: 'Outil avis de valeur',
  };
  CONFIG.autorite = 'https://login.microsoftonline.com/' + CONFIG.locataire;
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const ici = () => location.href.split(/[?#]/)[0].replace(/[^/]*$/, '');
  let jeton = null, expire = 0, compte = '', journal = () => {};

  function pcaLocale() {
    return new msal.PublicClientApplication({
      auth: { clientId: CONFIG.client, authority: CONFIG.autorite, redirectUri: ici() + 'connexion.html' },
      cache: { cacheLocation: 'localStorage' },
    });
  }
  // 1) connexion d'Office (Nested App Authentication)
  async function parOffice(interactif) {
    if (!Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')) { journal('Connexion Office : non prise en charge ici'); return null; }
    const pca = await msal.createNestablePublicClientApplication({ auth: { clientId: CONFIG.client, authority: CONFIG.autorite } });
    try { return await pca.acquireTokenSilent({ scopes: CONFIG.portees }); } catch (e) {
      journal('Connexion Office silencieuse : ' + (e.errorCode || e.message));
      if (!interactif) return null;
      return await pca.acquireTokenPopup({ scopes: CONFIG.portees });
    }
  }
  // 2) session déjà ouverte par la fenêtre de connexion (même stockage que le panneau)
  async function parSession() {
    const pca = pcaLocale();
    await pca.initialize();
    const c = pca.getAllAccounts()[0];
    return c ? pca.acquireTokenSilent({ scopes: CONFIG.portees, account: c }) : null;
  }
  // 3) fenêtre de connexion
  function parFenetre() {
    return new Promise((ok, ko) => {
      Office.context.ui.displayDialogAsync(ici() + 'connexion.html', { height: 60, width: 30, promptBeforeOpen: false }, (r) => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) { ko(new Error('fenêtre de connexion : ' + r.error.message)); return; }
        const d = r.value;
        d.addEventHandler(Office.EventType.DialogMessageReceived, (m) => {
          d.close();
          let x = {};
          try { x = JSON.parse(m.message); } catch (e) { x = { erreur: 'réponse illisible' }; }
          if (x.erreur) ko(new Error(x.erreur)); else ok(x);
        });
        d.addEventHandler(Office.EventType.DialogEventReceived, (ev) => ko(new Error(ev.error === 12006 ? 'fenêtre fermée' : 'fenêtre : ' + ev.error)));
      });
    });
  }
  function garder(r) {
    jeton = r.accessToken;
    expire = r.expiresOn ? new Date(r.expiresOn).getTime() : Date.now() + 50 * 60000;
    compte = (r.account && r.account.username) || r.compte || compte;
    return jeton;
  }
  // jeton d'accès à Graph ; interactif = sur un clic (une fenêtre peut s'ouvrir)
  async function connecter(interactif) {
    if (jeton && Date.now() < expire - 60000) return jeton;
    const essais = [['Office', () => parOffice(interactif)], ['session', parSession]];
    if (interactif) essais.push(['fenêtre', parFenetre]);
    for (const [nom, f] of essais) {
      try {
        const r = await f();
        if (r && r.accessToken) { journal(`Connexion à l’agence (${nom}) : ${r.account ? r.account.username : r.compte || 'ok'}`); return garder(r); }
      } catch (e) { journal(`Connexion ${nom} : ${e.errorCode || e.message}`); }
    }
    return null;
  }

  async function graph(chemin) {
    const t = await connecter(false);
    if (!t) throw new Error('non connecté');
    const r = await fetch(GRAPH + chemin, { headers: { Authorization: 'Bearer ' + t } });
    if (r.status === 404) return null;
    if (!r.ok) throw new Error('Graph ' + r.status);
    return r.json();
  }
  // fichier du dossier de l'agence (« Listes.txt », « Conseillers/Jean MAZAS.png ») -> Response, ou null s'il n'existe pas
  async function fichier(nom) {
    const p = (CONFIG.dossier + '/' + nom).split('/').map(encodeURIComponent).join('/');
    const it = await graph(`/sites/${CONFIG.site}/drive/root:/${p}`);
    if (!it) return null;
    const url = it['@microsoft.graph.downloadUrl'];
    if (!url) throw new Error('lien de téléchargement absent');
    const r = await fetch(url, { cache: 'no-store' });
    if (!r.ok) throw new Error('téléchargement ' + r.status);
    return r;
  }

  const Agence = {
    CONFIG,
    connecter,
    connecte: () => !!jeton && Date.now() < expire,
    compte: () => compte,
    texte: async (nom) => { const r = await fichier(nom); return r ? r.text() : null; },
    image: async (nom) => { const r = await fichier(nom); return r ? r.blob() : null; },
    journal: (f) => { journal = f; },
  };
  racine.Agence = Agence;
})(this);
