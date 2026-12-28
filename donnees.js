// Données de l'appli « Territoires TREMPLIN » (FEMAS HDF), par Microsoft Graph, avec le compte de la personne connectée.
// - Cartes : liste SharePoint « Suivi territoires » (lecture et écriture des seuls champs modifiés).
// - Pipeline 2 : Tableau_de_bord_TREMPLIN.xlsx (LECTURE SEULE).
// - Simili MSP : fichier Excel de l'ARS sur le site TREMPLIN (lecture), source remplaçable par un JSON du site.
// - Équipes-projets : fichier equipes-projets.json du site TREMPLIN.
// Rien n'est stocké dans ce dépôt. Mode démo (données fictives, sans connexion ni écriture) : ajouter ?demo à l'adresse.
(function () {
  const C = window.TRCONFIG;
  const GR = 'https://graph.microsoft.com/v1.0';
  const S = { app: null, compte: null, demo: /[?&]demo\b/.test(location.search), memo: {} };
  const ITEMS = () => GR + '/sites/' + C.siteId + '/lists/' + C.listId + '/items/';
  const chemin = p => GR + '/sites/' + C.siteId + '/drive/root:/' + p.split('/').map(encodeURIComponent).join('/') + ':';

  // ---------- connexion ----------
  async function jetonFrais() {
    try { return (await S.app.acquireTokenSilent({ scopes: C.scopes, account: S.compte })).accessToken }
    catch (e) { await S.app.acquireTokenRedirect({ scopes: C.scopes, account: S.compte }); return null }
  }
  async function brut(url, opt) {
    const jeton = await jetonFrais();
    if (!jeton) throw new Error('reconnexion Microsoft nécessaire');
    return fetch(url, Object.assign({}, opt, { headers: Object.assign({ Authorization: 'Bearer ' + jeton }, (opt || {}).headers) }));
  }
  async function appel(url, opt) {
    const rep = await brut(url, Object.assign({}, opt, { headers: Object.assign({ 'Content-Type': 'application/json' }, (opt || {}).headers) }));
    const j = rep.status === 204 ? {} : await rep.json().catch(() => ({}));
    if (!rep.ok || j.error) { const e = new Error((j.error && j.error.message) || ('Graph ' + rep.status)); e.status = rep.status; throw e }
    return j;
  }
  async function connexion() {
    const app = new msal.PublicClientApplication({
      auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri: location.origin + location.pathname.replace(/\/$/, '') }, // sans barre finale, comme dans Entra ID
      cache: { cacheLocation: 'localStorage' }
    });
    const retour = await app.handleRedirectPromise();
    // Seuls les comptes de la Fédération (@femas-hdf.fr) sont acceptés : un compte invité ou personnel est refusé
    const ok = a => a && /@femas-hdf\.fr$/i.test(a.username || '');
    const compte = [retour && retour.account, ...app.getAllAccounts()].find(ok);
    if (!compte) {
      const intrus = (retour && retour.account) || app.getAllAccounts()[0];
      if (intrus && !sessionStorage.getItem('tremplin-relogin')) {
        sessionStorage.setItem('tremplin-relogin', '1');
        await app.loginRedirect({ scopes: C.scopes, prompt: 'select_account', domainHint: 'femas-hdf.fr' }); return null;
      }
      if (intrus) throw new Error('compte ' + intrus.username + ' refusé : connecte-toi avec ton adresse @femas-hdf.fr');
      await app.loginRedirect({ scopes: C.scopes, prompt: 'select_account', domainHint: 'femas-hdf.fr' }); return null;
    }
    sessionStorage.removeItem('tremplin-relogin');
    S.app = app; S.compte = compte;
    return (await jetonFrais()) ? compte.username : null;
  }

  // ---------- outils ----------
  const dateSP = d => d ? d + 'T12:00:00Z' : null; // midi UTC : le jour ne change jamais
  const jjmmaa = iso => { const [y, m, d] = String(iso).split('-'); return d + '/' + m + '/' + y.slice(2) };
  const auj = () => { const t = new Date(); return t.getFullYear() + '-' + String(t.getMonth() + 1).padStart(2, '0') + '-' + String(t.getDate()).padStart(2, '0') };
  const cle = l => { const m = /^(\d\d)\/(\d\d)\/(\d\d)\s*:/.exec(l || ''); return m ? +('20' + m[3] + m[2] + m[1]) : 0 };
  // Insère une ligne datée dans le Suivi à sa date (en tête si elle est la plus récente), sans rien effacer
  function insererSuivi(note, entree) {
    const lignes = String(note || '').replace(/\r\n/g, '\n').split('\n');
    if (lignes.length === 1 && !lignes[0].trim()) return entree;
    const k = cle(entree);
    let pos = lignes.findIndex(l => cle(l) && cle(l) <= k);
    if (pos < 0) pos = lignes.length;
    lignes.splice(pos, 0, entree);
    return lignes.join('\n');
  }
  // Fiche Graph → objet au format REST lu par l'appli (mêmes noms internes que le flux d'export)
  const versListe = it => Object.assign({}, it.fields || {}, { Id: +it.id, Modified: (it.fields && it.fields.Modified) || it.lastModifiedDateTime });

  // ---------- lecture ----------
  async function lireCartes() {
    if (S.demo) return S.memo.cartes || (S.memo.cartes = await fetch('demo/cartes.json').then(r => r.json()));
    const L = []; let u = ITEMS() + '?expand=fields&$top=999';
    while (u) { const j = await appel(u); j.value.forEach(it => L.push(versListe(it))); u = j['@odata.nextLink'] }
    return L;
  }
  async function lireFichier(path, type) {
    if (S.demo) return null;
    const rep = await brut(chemin(path) + '/content');
    if (rep.status === 404) return null;
    if (!rep.ok) throw new Error('lecture de ' + path + ' : ' + rep.status);
    return type === 'json' ? rep.json() : rep.arrayBuffer();
  }
  // Classeur Excel → texte « ## Sheet: <nom> » puis une ligne par rangée, cellules séparées par des tabulations
  function classeurTexte(buf, onglet) {
    const wb = XLSX.read(buf, { type: 'array', cellDates: true });
    const nom = wb.SheetNames.find(n => n.trim().toLowerCase() === onglet.toLowerCase()) || wb.SheetNames[0];
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[nom], { header: 1, defval: '', raw: true, blankrows: true });
    let iav = -1;
    const cell = (v, i) => {
      if (v instanceof Date) { const d = new Date(v.getTime() + 12 * 3600e3); return String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + d.getUTCFullYear() }
      if (typeof v === 'number' && i === iav && v <= 1) return Math.round(v * 100) + ' %';
      return String(v).replace(/[\t\r\n]+/g, ' ').trim();
    };
    const out = ['## Sheet: ' + nom];
    rows.forEach(r => { if (String(r[0]).trim() === 'MSP') iav = r.findIndex(x => /^Avancement/i.test(String(x).trim())); out.push(r.map(cell).join('\t')) });
    return out.join('\n');
  }
  async function lireP2() {
    if (S.demo) return fetch('demo/p2.txt').then(r => r.text());
    const rep = await brut(GR + '/drives/' + C.driveId + '/items/' + C.p2ItemId + '/content');
    if (!rep.ok) throw new Error('tableau de bord du Pipeline 2 illisible (' + rep.status + ')');
    return classeurTexte(await rep.arrayBuffer(), 'Tableau de bord');
  }
  async function lireSimili() {
    if (S.demo) return null;
    const imp = await lireFichier(C.similiImportPath, 'json').catch(() => null);
    const buf = await lireFichier(C.similiPath).catch(e => { console.warn('TREMPLIN simili :', e); return null });
    return { importe: imp, defaut: buf };
  }
  async function lireEquipes() {
    if (S.demo) return S.memo.eq || (S.memo.eq = []);
    const rep = await brut(chemin(C.equipesPath));
    if (rep.status === 404) return [];
    const meta = await rep.json();
    S.eqTag = meta.eTag;
    const c = await brut(chemin(C.equipesPath) + '/content');
    const j = c.ok ? await c.json() : { equipes: [] };
    return Array.isArray(j.equipes) ? j.equipes : [];
  }

  // ---------- écriture ----------
  async function relireCarte(id) {
    if (S.demo) return S.memo.cartes.find(c => c.Id === id);
    return versListe(await appel(ITEMS() + id + '?expand=fields'));
  }
  // Écrit des champs ; « entrees » (lignes datées) sont ajoutées au Suivi relu juste avant (rien n'est écrasé)
  async function ecrire(id, champs, entrees) {
    const f = Object.assign({}, champs);
    const L = [].concat(entrees || []).filter(Boolean);
    if (S.demo) {
      const c = S.memo.cartes.find(x => x.Id === id);
      L.forEach(e => { c.Suivi = insererSuivi(c.Suivi, e) });
      Object.entries(f).forEach(([k, v]) => { c[k] = k === 'ProchaineRelance' ? dateSP(v) : (v === '' ? null : v) });
      c.Modified = new Date().toISOString(); return c;
    }
    if (L.length) {
      const avant = await appel(ITEMS() + id + '/fields?$select=Suivi');
      f.Suivi = L.reduce((n, e) => insererSuivi(n, e), avant.Suivi);
    }
    if ('ProchaineRelance' in f) f.ProchaineRelance = dateSP(f.ProchaineRelance);
    Object.keys(f).forEach(k => { if (f[k] === '') f[k] = null });
    await appel(ITEMS() + id + '/fields', { method: 'PATCH', body: JSON.stringify(f) });
    return relireCarte(id);
  }
  // Enregistre la liste des équipes-projets ; refuse si le fichier a changé ailleurs depuis sa lecture
  async function ecrireEquipes(eqs) {
    if (S.demo) { S.memo.eq = eqs; return }
    const corps = JSON.stringify({ source: 'Appli Territoires TREMPLIN', maj: new Date().toISOString(), equipes: eqs }, null, 1);
    const rep = await brut(chemin(C.equipesPath) + '/content', { method: 'PUT', headers: Object.assign({ 'Content-Type': 'application/json' }, S.eqTag ? { 'If-Match': S.eqTag } : { 'If-None-Match': '*' }), body: corps });
    if (rep.status === 412) throw new Error('les équipes-projets ont été modifiées ailleurs entre-temps : recharge la page (F5) et recommence');
    if (!rep.ok) throw new Error('enregistrement des équipes-projets impossible (' + rep.status + ')');
    S.eqTag = (await rep.json()).eTag;
  }
  async function ecrireJSON(path, doc) {
    if (S.demo) return;
    const rep = await brut(chemin(path) + '/content', { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(doc) });
    if (!rep.ok) throw new Error('enregistrement impossible (' + rep.status + ')');
  }
  async function supprimerFichier(path) {
    if (S.demo) return;
    const rep = await brut(chemin(path));
    if (rep.status === 404) return;
    const m = await rep.json();
    await brut(GR + '/sites/' + C.siteId + '/drive/items/' + m.id, { method: 'DELETE' }); // va dans la corbeille du site
  }

  window.TRDATA = {
    get demo() { return S.demo },
    get user() { return S.demo ? 'demo@femas-hdf.fr' : (S.compte && S.compte.username) },
    connexion: () => S.demo ? Promise.resolve('demo@femas-hdf.fr') : connexion(),
    lireCartes, lireP2, lireSimili, lireEquipes, relireCarte,
    ecrire, ecrireEquipes, insererSuivi, jjmmaa, auj,
    enregistrerSimili: doc => ecrireJSON(C.similiImportPath, doc),
    oublierSimili: () => supprimerFichier(C.similiImportPath)
  };
})();
