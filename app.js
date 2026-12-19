/* Suivi des projets — ASSDCA
   Application web : données dans un dossier SharePoint (Microsoft Graph) ou, sans configuration,
   en mode démonstration dans le navigateur. */
(function () {
'use strict';

const CFG = window.APP_CONFIG || {};
const DEMO = !CFG.clientId;
const SCOPES = ['User.Read', 'Files.ReadWrite.All'];
const LOCK_MIN = 10;
const APP_VERSION = 31;

/* ---------- Référentiels ---------- */
const POLES = {
  'Solidaires': ['#0F766E', '#E0F2F1', '#5EEAD4'],
  'Sécurité civile': ['#B42318', '#FDECEA', '#FCA5A5'],
  'Cadets': ['#B54708', '#FEF0E1', '#FDBA74'],
  'Communication': ['#6D28D9', '#F1EBFE', '#C4B5FD'],
  'Direction': ['#1C1C68', '#E8E8F3', '#C7C9F5']
};
const METEO = {
  ok: ['En bonne voie', '#067647', '#E3F4EA', 'sun'],
  watch: ['À surveiller', '#93370D', '#FEF3DC', 'cloud'],
  late: ['En retard', '#B42318', '#FDECEA', 'storm']
};
const STATUTS = { afaire: 'À faire', encours: 'En cours', attente: 'En attente', avalider: 'À valider', termine: 'Terminé' };
const PSTATUT = { actif: 'En cours', suspendu: 'Suspendu', termine: 'Terminé' };
const PERS_STATUTS = ['Administrateur', 'Salarié', 'Service civique', 'Bénévole', 'Partenaire externe'];
const FIN_STATUTS = { adeposer: 'À déposer', depose: 'Déposé', accorde: 'Accordé', verse: 'Versé', refuse: 'Refusé' };
const DOC_DOSSIERS = ['Réunions', 'Livrables', 'Conventions', 'Divers'];
const MODELES = {
  'Ouverture d\'une structure': ['Conventions et cadrage', 'Financements', 'Équipe et bénévoles', 'Aménagement et équipement', 'Outils numériques', 'Nom et communication', 'Ouverture'],
  'Événement / DPS': ['Cadrage et convention', 'Moyens humains', 'Moyens matériels', 'Logistique', 'Communication', 'Bilan et RETEX'],
  'Projet numérique': ['Cahier des charges', 'Conception', 'Développement', 'Tests', 'Déploiement', 'Formation des utilisateurs'],
  'Projet vierge': []
};
const MOIS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
const MOIS_L = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
const JOURS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];

const ICON = {
  grid: '<rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/>',
  check: '<path d="M9 11l3 3 8-8"/><path d="M20 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>',
  cal: '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
  users: '<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75"/>',
  file: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h6"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/>',
  cloud: '<path d="M18 10h-1.26A8 8 0 1 0 9 20h9a5 5 0 0 0 0-10z"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
  storm: '<path d="M19 16.9A5 5 0 0 0 18 7h-1.26a8 8 0 1 0-11.62 9"/><path d="M13 11l-4 6h6l-4 6"/>',
  folder: '<path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  alert: '<circle cx="12" cy="12" r="10"/><path d="M12 8v4M12 16h.01"/>',
  home: '<path d="M3 11l9-8 9 8"/><path d="M5 10v10h14V10"/>',
  present: '<rect x="2" y="3" width="20" height="14" rx="2"/><path d="M8 21h8M12 17v4"/>',
  left: '<path d="M15 18l-6-6 6-6"/>',
  right: '<path d="M9 18l6-6-6-6"/>',
  arrow: '<path d="M5 12h14M13 6l6 6-6 6"/>',
  clock: '<circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/>',
  layers: '<path d="M12 2L2 7l10 5 10-5-10-5z"/><path d="M2 17l10 5 10-5M2 12l10 5 10-5"/>',
  edit: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/>',
  back: '<path d="M15 18l-6-6 6-6"/>',
  upload: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M17 8l-5-5-5 5M12 3v12"/>',
  print: '<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>',
  settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06A1.65 1.65 0 0 0 4.68 15a1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06A1.65 1.65 0 0 0 9 4.68a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06A1.65 1.65 0 0 0 19.4 9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/>',
  chat: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
  phone: '<path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1.9.4 1.8.7 2.7a2 2 0 0 1-.5 2.1L8 9.8a16 16 0 0 0 6 6l1.3-1.3a2 2 0 0 1 2.1-.4c.9.3 1.8.6 2.7.7a2 2 0 0 1 1.7 2z"/>',
  mail: '<rect x="2" y="4" width="20" height="16" rx="2"/><path d="M22 6l-10 7L2 6"/>',
  down: '<path d="M12 3v12M7 10l5 5 5-5M5 21h14"/>',
  video: '<path d="M15 10l4.55-2.28A1 1 0 0 1 21 8.62v6.76a1 1 0 0 1-1.45.9L15 14M5 18h8a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2H5a2 2 0 0 0-2-2v8a2 2 0 0 0 2 2z"/>',
  pin: '<path d="M21 10c0 7-9 13-9 13S3 17 3 10a9 9 0 0 1 18 0z"/><circle cx="12" cy="10" r="3"/>',
  chev: '<path d="M6 9l6 6 6-6"/>',
  logout: '<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><path d="M16 17l5-5-5-5M21 12H9"/>',
  refresh: '<path d="M23 4v6h-6M1 20v-6h6"/><path d="M3.5 9a9 9 0 0 1 14.9-3.4L23 10M1 14l4.6 4.4A9 9 0 0 0 20.5 15"/>'
};
const ic = (n, s = 18, c = 'currentColor') => `<svg class="i" width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="${c}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICON[n]}</svg>`;

/* ---------- Utilitaires ---------- */
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4);
const pad = n => String(n).padStart(2, '0');
const isoDay = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const today = () => isoDay(new Date());
const parseD = s => { if (!s) return null; const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const fmtD = s => { const d = parseD(s); return d ? `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}` : ''; };
const fmtDs = s => { const d = parseD(s); return d ? `${pad(d.getDate())}/${pad(d.getMonth() + 1)}` : ''; };
const fmtLong = s => { const d = parseD(s); return d ? `${JOURS[d.getDay()]} ${d.getDate() === 1 ? '1er' : d.getDate()} ${MOIS_L[d.getMonth()]} ${d.getFullYear()}` : ''; };
const days = (a, b) => Math.round((parseD(b) - parseD(a)) / 864e5);
const addDays = (s, n) => { const d = parseD(s); d.setDate(d.getDate() + n); return isoDay(d); };
const eur = n => (Number(n) || 0).toLocaleString('fr-FR', { maximumFractionDigits: 0 }) + ' €';
const initials = n => String(n || '?').split(/[\s-]+/).filter(Boolean).slice(0, 2).map(w => w[0].toUpperCase()).join('');
const slug = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^\w\s-]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60);
const clone = o => JSON.parse(JSON.stringify(o));
const byDate = k => (a, b) => (a[k] || '9999').localeCompare(b[k] || '9999');

function toast(msg, err) {
  const t = document.getElementById('toast');
  t.textContent = msg; t.className = 'on' + (err ? ' err' : '');
  clearTimeout(toast._t); toast._t = setTimeout(() => { t.className = ''; }, err ? 5000 : 2600);
}

/* ---------- Stockage : mode démonstration ---------- */
const DemoStore = {
  label: 'Mode démonstration',
  sub: 'données dans ce navigateur',
  KEY: 'assdca_projets_demo',
  db() { try { return JSON.parse(localStorage.getItem(this.KEY)) || { projets: {}, annuaire: null, docs: {} }; } catch (e) { return { projets: {}, annuaire: null, docs: {} }; } },
  put(db) { localStorage.setItem(this.KEY, JSON.stringify(db)); },
  async init() { return { nom: 'Utilisateur démo', email: 'demo@assdca.local' }; },
  async listProjects() { const db = this.db(); return Object.entries(db.projets).map(([key, v]) => ({ key, data: v.data, etag: v.etag })); },
  async getProject(key) { const v = this.db().projets[key]; return v ? { key, data: v.data, etag: v.etag } : null; },
  async saveProject(key, data, etag) {
    const db = this.db(); const cur = db.projets[key];
    if (cur && etag && cur.etag !== etag) throw { code: 412 };
    const ne = 'e' + uid(); db.projets[key] = { data, etag: ne }; this.put(db); return ne;
  },
  async createProject(data) { const key = 'p' + uid(); const etag = await this.saveProject(key, data, null); return { key, etag }; },
  async getAnnuaire() { const db = this.db(); return db.annuaire ? clone(db.annuaire) : { data: null, etag: null }; },
  async saveAnnuaire(data, etag) {
    const db = this.db(); if (db.annuaire && etag && db.annuaire.etag !== etag) throw { code: 412 };
    const ne = 'a' + uid(); db.annuaire = { data, etag: ne }; this.put(db); return ne;
  },
  async readCom() { return null; },
  async listDocs(key) { return (this.db().docs[key] || []).map(d => Object.assign({ webUrl: '' }, d)); },
  async uploadDoc(key, sub, file) {
    const db = this.db(); (db.docs[key] = db.docs[key] || []).push({ name: file.name, dossier: sub, size: file.size, date: new Date().toISOString() }); this.put(db);
  },
  async listAccess(item) {
    const db = this.db(); db.acc = db.acc || {};
    const k = item || 'root';
    if (!db.acc.root) { db.acc.root = [{ id: 'own', roles: ['owner'], nom: 'Utilisateur démo', email: 'demo@assdca.local', type: 'user', inherited: false }]; this.put(db); }
    const own = k === 'root' ? [] : db.acc.root.map(a => Object.assign({}, a, { inherited: true }));
    return own.concat(db.acc[k] || []);
  },
  async grantAccess(email, role, notify, msg, item) { const db = this.db(); db.acc = db.acc || {}; const k = item || 'root'; db.acc[k] = (db.acc[k] || []).filter(a => a.email !== email); db.acc[k].push({ id: uid(), roles: [role], nom: email, email, type: 'user', inherited: false }); this.put(db); },
  async grantAnnuaire() { /* rien en démonstration */ },
  async setRole(id, role, item) { const db = this.db(); const a = ((db.acc || {})[item || 'root'] || []).find(x => x.id === id); if (a) a.roles = [role]; this.put(db); },
  async revoke(id, item) { const db = this.db(); const k = item || 'root'; db.acc[k] = ((db.acc || {})[k] || []).filter(x => x.id !== id); this.put(db); },
  async getPhoto() { return null; },
  async syncCalendar() { throw { code: 'demo' }; },
  async writeRecaps(files) { const db = this.db(); db.recaps = files; this.put(db); },
  async monthlyBackup() { return false; },
  async searchUsers(q) { return persons().filter(p => p.nom.toLowerCase().includes(q.toLowerCase())).map(p => ({ nom: p.nom, email: p.email || '', fonction: p.fonction || '' })); }
};

/* ---------- Stockage : SharePoint via Microsoft Graph ---------- */
const G = 'https://graph.microsoft.com/v1.0';
const GraphStore = {
  label: 'SharePoint',
  sub: 'enregistré',
  app: null, account: null, driveId: null, rootId: null, projetsId: null,
  async token(scopes, quiet) {
    const req = { scopes: scopes || SCOPES, account: this.account };
    try { return (await this.app.acquireTokenSilent(req)).accessToken; }
    catch (e) { if (quiet) throw { code: 'consent' }; await this.app.acquireTokenRedirect(req); throw e; }
  },
  async getPhoto(email) {
    const tok = await this.token(['User.ReadBasic.All'], true);
    const r = await fetch(`${G}/users/${encodeURIComponent(email)}/photos/96x96/$value`, { headers: { Authorization: 'Bearer ' + tok } });
    if (!r.ok) return null;
    return URL.createObjectURL(await r.blob());
  },
  async syncCalendar(items, quiet) {
    const o = { scopes: ['Calendars.ReadWrite'], quiet };
    const J = { 'Content-Type': 'application/json' };
    let cal = (await this.gf('/me/calendars?$top=100&$select=id,name', o)).value.find(c => c.name === 'Projets ASSDCA');
    if (!cal) cal = await this.gf('/me/calendars', Object.assign({ method: 'POST', headers: J, body: JSON.stringify({ name: 'Projets ASSDCA', color: 'lightBlue' }) }, o));
    const ev = await this.gf(`/me/calendars/${cal.id}/events?$top=500&$select=id`, o);
    for (const e of ev.value) await this.gf(`/me/events/${e.id}`, Object.assign({ method: 'DELETE' }, o));
    for (const it of items) await this.gf(`/me/calendars/${cal.id}/events`, Object.assign({ method: 'POST', headers: J, body: JSON.stringify(it) }, o));
    return items.length;
  },
  async writeRecaps(files) {
    if (!this.rootId) return;
    const dir = await this.ensureFolder(this.rootId, 'Recapitulatifs');
    const kids = (await this.gf(`/drives/${this.driveId}/items/${dir.id}/children?$select=id,name&$top=999`)).value;
    const want = new Set(files.map(f => f.name));
    for (const f of files) await this.gf(`/drives/${this.driveId}/items/${dir.id}:/${this.enc(f.name)}:/content`, { method: 'PUT', headers: { 'Content-Type': 'text/html; charset=utf-8' }, body: f.html });
    for (const k of kids) if (!want.has(k.name)) await this.gf(`/drives/${this.driveId}/items/${k.id}`, { method: 'DELETE' });
  },
  async monthlyBackup(snapshot) {
    if (!this.rootId) return false;
    const dir = await this.ensureFolder(this.rootId, 'Sauvegardes');
    const name = `sauvegarde-${today().slice(0, 7)}.json`;
    const ex = await this.gf(`/drives/${this.driveId}/items/${dir.id}:/${name}`, { nullOn404: true });
    if (ex) return false;
    await this.gf(`/drives/${this.driveId}/items/${dir.id}:/${name}:/content`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(snapshot) });
    return true;
  },
  enablePhotos() { return this.app.acquireTokenRedirect({ scopes: ['User.ReadBasic.All'], account: this.account }); },
  async gf(path, opt = {}) {
    const tok = await this.token(opt.scopes, opt.quiet);
    const headers = Object.assign({ Authorization: 'Bearer ' + tok }, opt.headers || {});
    const r = await fetch(path.startsWith('http') ? path : G + path, { method: opt.method || 'GET', headers, body: opt.body });
    if (r.status === 404 && opt.nullOn404) return null;
    if (!r.ok) {
      let msg = ''; try { msg = (await r.json()).error.message; } catch (e) { /* vide */ }
      throw { code: r.status, msg };
    }
    if (opt.raw) return r;
    if (r.status === 204) return null;
    return r.json();
  },
  async init() {
    this.app = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + (CFG.tenantId || 'organizations'), redirectUri: location.origin + location.pathname.replace(/index\.html$/, '') },
      cache: { cacheLocation: 'sessionStorage' }
    });
    await this.app.initialize();
    const res = await this.app.handleRedirectPromise();
    this.account = (res && res.account) || this.app.getAllAccounts()[0] || null;
    if (!this.account) return null;
    this.app.setActiveAccount(this.account);
    S.step = 'lecture de votre profil Microsoft 365';
    const me = await this.gf('/me?$select=displayName,mail,userPrincipalName');
    S.step = 'recherche du dossier SharePoint';
    await this.resolveFolder();
    return { nom: me.displayName, email: (me.mail || me.userPrincipalName || '').toLowerCase() };
  },
  login() { return this.app.loginRedirect({ scopes: SCOPES }); },
  logout() { return this.app.logoutRedirect({ account: this.account }); },
  enc(p) { return p.split('/').map(x => encodeURIComponent(x).replace(/'/g, '%27')).join('/'); },
  // Campagnes de l'application communication (même bibliothèque SharePoint), en lecture seule
  async readCom() { if (!CFG.comDossier) return null; const t = await this.token(); const r = await fetch(G + `/drives/${this.driveId}/root:/${this.enc(CFG.comDossier + '/communication.json')}:/content`, { headers: { Authorization: 'Bearer ' + t } }); if (!r.ok) throw { code: r.status }; return r.json(); },
  async resolveFolder() {
    const url = (CFG.dossierUrl || '').trim();
    if (!url) throw { code: 'config', msg: 'L\'adresse du dossier SharePoint (dossierUrl) n\'est pas renseignée dans config.js.' };
    const cacheKey = 'assdca_dossier_' + url;
    const cached = localStorage.getItem(cacheKey);
    let item = null;
    if (cached) { const c = JSON.parse(cached); this.driveId = c.d; this.rootId = c.r; this.rel = c.rel || ''; }
    else {
      const u = new URL(url);
      let path = u.searchParams.get('id') || (u.pathname.startsWith('/:') ? '' : decodeURIComponent(u.pathname));
      if (path) {
        const segs = path.split('/').filter(Boolean);
        const sitePath = '/' + segs.slice(0, 2).join('/');
        const site = await this.gf(`/sites/${u.host}:${this.enc(sitePath)}`);
        const drives = (await this.gf(`/sites/${site.id}/drives`)).value;
        const drive = drives.filter(d => d.webUrl).map(d => ({ d, p: decodeURIComponent(new URL(d.webUrl).pathname) })).filter(x => path === x.p || path.startsWith(x.p + '/')).sort((a, b) => b.p.length - a.p.length)[0];
        if (!drive) throw { code: 'config', msg: 'Bibliothèque SharePoint introuvable pour cette adresse.' };
        const rel = path.slice(drive.p.length);
        this.driveId = drive.d.id; this.rel = rel;
        try { item = rel ? await this.gf(`/drives/${drive.d.id}/root:${this.enc(rel)}`) : await this.gf(`/drives/${drive.d.id}/root`); }
        catch (e) { if (e.code === 403 || e.code === 404) item = null; else throw e; }
      } else {
        const b64 = btoa(unescape(encodeURIComponent(url))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
        item = await this.gf(`/shares/u!${b64}/driveItem`);
        this.driveId = item.parentReference.driveId;
      }
      this.rootId = item ? item.id : null;
      if (this.rootId) localStorage.setItem(cacheKey, JSON.stringify({ d: this.driveId, r: this.rootId, rel: this.rel || '' }));
    }
    this.projetsId = null;
    if (this.rootId) {
      S.step = 'accès au sous-dossier Projets';
      try { this.projetsId = (await this.ensureFolder(this.rootId, 'Projets')).id; }
      catch (e) { if (e.code !== 403 && e.code !== 404) throw e; }
    }
  },
  annBase() { return this.rootId ? `/drives/${this.driveId}/items/${this.rootId}:/annuaire.json` : `/drives/${this.driveId}/root:${this.enc((this.rel || '') + '/annuaire.json')}`; },
  async ensureFolder(parentId, name) {
    const ex = await this.gf(`/drives/${this.driveId}/items/${parentId}:/${this.enc(name)}`, { nullOn404: true });
    if (ex) return ex;
    try {
      return await this.gf(`/drives/${this.driveId}/items/${parentId}/children`, {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' })
      });
    } catch (e) { if (e.code === 409) return this.gf(`/drives/${this.driveId}/items/${parentId}:/${this.enc(name)}`); throw e; }
  },
  readJson(parentId, name) { return this.readAt(`/drives/${this.driveId}/items/${parentId}:/${this.enc(name)}`, name); },
  async readAt(base, name) {
    const meta = await this.gf(base, { nullOn404: true });
    if (!meta) return null;
    if (name === 'annuaire.json') this.annId = meta.id;
    const dl = meta['@microsoft.graph.downloadUrl'];
    const r = dl ? await fetch(dl, { cache: 'no-store' }) : await this.gf(`/drives/${this.driveId}/items/${meta.id}/content`, { raw: true });
    const txt = await r.text();
    let data = null; try { data = txt ? JSON.parse(txt) : null; } catch (e) { throw { code: 'json', msg: `Le fichier ${name} est illisible (contenu JSON invalide).` }; }
    return { data, etag: meta.eTag };
  },
  writeJson(parentId, name, data, etag) { return this.writeAt(`/drives/${this.driveId}/items/${parentId}:/${this.enc(name)}`, data, etag); },
  async writeAt(base, data, etag) {
    const headers = { 'Content-Type': 'application/json' };
    if (etag) headers['If-Match'] = etag;
    const it = await this.gf(base + ':/content', { method: 'PUT', headers, body: JSON.stringify(data, null, 1) });
    if (base.endsWith('annuaire.json')) this.annId = it.id;
    return it.eTag;
  },
  async listProjects(index) {
    let ids = null;
    if (this.projetsId) {
      try { ids = (await this.gf(`/drives/${this.driveId}/items/${this.projetsId}/children?$select=id,name,folder&$top=999`)).value.filter(k => k.folder).map(k => k.id); }
      catch (e) { ids = null; }
    }
    this.listed = !!ids;
    if (!ids) ids = index || [];
    const out = await Promise.all(ids.map(async id => { try { const j = await this.readJson(id, 'projet.json'); return j ? { key: id, data: j.data, etag: j.etag } : null; } catch (e) { return null; } }));
    return out.filter(Boolean);
  },
  async getProject(key) { const j = await this.readJson(key, 'projet.json'); return j ? { key, data: j.data, etag: j.etag } : null; },
  saveProject(key, data, etag) { return this.writeJson(key, 'projet.json', data, etag); },
  async createProject(data) {
    if (!this.projetsId) throw { code: 403 };
    const f = await this.ensureFolder(this.projetsId, `${data.ref} ${slug(data.nom)}`.trim());
    const docs = await this.ensureFolder(f.id, 'Documents');
    await Promise.all(DOC_DOSSIERS.map(n => this.ensureFolder(docs.id, n)));
    const etag = await this.writeJson(f.id, 'projet.json', data, null);
    return { key: f.id, etag };
  },
  async getAnnuaire() { return (await this.readAt(this.annBase(), 'annuaire.json')) || { data: null, etag: null }; },
  saveAnnuaire(data, etag) { return this.writeAt(this.annBase(), data, etag); },
  async listDocs(key) {
    const docs = await this.gf(`/drives/${this.driveId}/items/${key}:/Documents:/children?$top=500`, { nullOn404: true });
    if (!docs) return [];
    const out = [];
    await Promise.all(docs.value.map(async it => {
      if (it.folder) {
        const sub = await this.gf(`/drives/${this.driveId}/items/${it.id}/children?$top=500`);
        sub.value.filter(s => !s.folder).forEach(s => out.push({ name: s.name, dossier: it.name, size: s.size, date: s.lastModifiedDateTime, webUrl: s.webUrl }));
      } else out.push({ name: it.name, dossier: '', size: it.size, date: it.lastModifiedDateTime, webUrl: it.webUrl });
    }));
    return out;
  },
  async listAccess(item) {
    const r = await this.gf(`/drives/${this.driveId}/items/${item || this.rootId}/permissions`);
    return r.value.map(p => {
      const g = p.grantedToV2 || {};
      const u = g.user || g.siteUser || g.group || g.siteGroup || (p.grantedTo && p.grantedTo.user) || {};
      const isGroup = !!(g.group || g.siteGroup);
      return { id: p.id, roles: p.roles || [], nom: u.displayName || (p.link ? 'Lien de partage' : '—'), email: (u.email || '').toLowerCase(), type: p.link ? 'link' : isGroup ? 'group' : 'user', inherited: !!p.inheritedFrom };
    });
  },
  grantAnnuaire(email) {
    if (!this.annId) return Promise.resolve();
    return this.grantAccess(email, 'write', false, '', this.annId);
  },
  grantAccess(email, role, notify, message, item) {
    return this.gf(`/drives/${this.driveId}/items/${item || this.rootId}/invite`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ recipients: [{ email }], roles: [role], requireSignIn: true, sendInvitation: !!notify, message: notify ? message : undefined })
    });
  },
  setRole(id, role, item) { return this.gf(`/drives/${this.driveId}/items/${item || this.rootId}/permissions/${id}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ roles: [role] }) }); },
  revoke(id, item) { return this.gf(`/drives/${this.driveId}/items/${item || this.rootId}/permissions/${id}`, { method: 'DELETE' }); },
  async searchUsers(q) {
    const s = q.replace(/'/g, "''");
    const f = `startswith(displayName,'${s}') or startswith(givenName,'${s}') or startswith(surname,'${s}') or startswith(mail,'${s}')`;
    const r = await this.gf(`/users?$filter=${encodeURIComponent(f)}&$select=displayName,mail,userPrincipalName,jobTitle&$top=8`, { scopes: ['User.ReadBasic.All'] });
    return r.value.map(u => ({ nom: u.displayName, email: (u.mail || u.userPrincipalName || '').toLowerCase(), fonction: u.jobTitle || '' }));
  },
  async uploadDoc(key, sub, file) {
    const p = this.enc(`Documents/${sub}/${file.name}`);
    if (file.size < 4e6) {
      await this.gf(`/drives/${this.driveId}/items/${key}:/${p}:/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', body: file });
      return;
    }
    const s = await this.gf(`/drives/${this.driveId}/items/${key}:/${p}:/createUploadSession`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } })
    });
    const CH = 327680 * 16;
    for (let i = 0; i < file.size; i += CH) {
      const end = Math.min(i + CH, file.size);
      const r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${i}-${end - 1}/${file.size}` }, body: file.slice(i, end) });
      if (!r.ok && r.status !== 202) throw { code: r.status, msg: 'Envoi interrompu' };
    }
  }
};

const store = DEMO ? DemoStore : GraphStore;

/* ---------- État ---------- */
const S = {
  user: null, meId: null, projects: new Map(), ann: { personnes: [], reglages: {} }, annEtag: null,
  route: { name: 'home' }, filt: { pole: '', tProj: '', tResp: '', tEch: '' }, docs: {}, lastRoute: '', loaded: false
};

const persons = () => S.ann.personnes || [];
const person = id => persons().find(p => p.id === id);
const pname = id => { const p = person(id); return p ? p.nom : ''; };
const activeProjects = () => [...S.projects.values()].filter(p => (p.data.statut || 'actif') === 'actif').sort((a, b) => a.data.nom.localeCompare(b.data.nom, 'fr'));
const allProjects = () => [...S.projects.values()].sort((a, b) => a.data.nom.localeCompare(b.data.nom, 'fr'));
const tasksOf = d => d.taches || [];
const progress = d => { const t = tasksOf(d); const done = t.filter(x => x.statut === 'termine').length; return { done, total: t.length, pct: t.length ? Math.round(done * 100 / t.length) : 0 }; };
const isLate = t => t.statut !== 'termine' && t.echeance && t.echeance < today();
const lockedByOther = d => d.verrou && d.verrou.email !== S.user.email && new Date(d.verrou.jusqua) > new Date();
const canEdit = p => !lockedByOther(p.data);
const isPil = p => !p.data.piloteId || p.data.piloteId === S.meId;
const doneStatus = (p, t) => isPil(p) || (t && t.respId === p.data.piloteId) ? 'termine' : 'avalider';
function allTasks(filter) {
  const out = [];
  activeProjects().forEach(p => tasksOf(p.data).forEach(t => { if (!filter || filter(t, p)) out.push({ t, p }); }));
  return out;
}
function nextDeadline(d) {
  const c = tasksOf(d).filter(t => t.statut !== 'termine' && t.echeance).sort(byDate('echeance'))[0];
  return c ? { date: c.echeance, label: c.titre } : null;
}
function countdown(d) {
  if (!d.cible) return null;
  const n = days(today(), d.cible);
  return n >= 0 ? `J-${n}` : `J+${-n}`;
}

/* ---------- Chargement et enregistrement ---------- */
async function loadAll() {
  S.step = 'lecture des projets et de l\'annuaire';
  const ann = await store.getAnnuaire();
  S.ann = ann.data || { personnes: [], reglages: {} };
  S.ann.personnes = S.ann.personnes || []; S.ann.reglages = S.ann.reglages || {}; S.ann.index = S.ann.index || [];
  S.annEtag = ann.etag;
  const list = await store.listProjects(S.ann.index);
  S.projects = new Map(list.map(p => [p.key, p]));
  S.step = 'vérification de votre accès';
  const bootAdmin = DEMO || (CFG.admins || []).map(x => x.toLowerCase()).includes(S.user.email);
  // Première mise en place des accès (faite par un administrateur de config.js) : chacun garde l'accès qu'il avait dans un projet, les comptes ajoutés automatiquement sont retirés
  if (!S.ann.reglages.accesInit && bootAdmin && !DEMO) {
    const inTeam = id => list.some(p => p.data.piloteId === id || (p.data.equipe || []).some(m => m.personId === id));
    await mutateAnn(a => {
      a.personnes = a.personnes.filter(x => (CFG.admins || []).map(y => y.toLowerCase()).includes((x.email || '').toLowerCase()) || inTeam(x.id) || x.statut || x.fonction);
      a.personnes.forEach(x => { if ((CFG.admins || []).map(y => y.toLowerCase()).includes((x.email || '').toLowerCase())) x.acces = 'admin'; else if (inTeam(x.id)) x.acces = 'membre'; });
      a.reglages.accesInit = new Date().toISOString(); a.demandesAcces = a.demandesAcces || [];
    }, { allowBulk: true });
  }
  let me = persons().find(p => (p.email || '').toLowerCase() === S.user.email);
  if (bootAdmin && (!me || me.acces !== 'admin')) { await mutateAnn(a => { const x = a.personnes.find(y => (y.email || '').toLowerCase() === S.user.email); if (x) x.acces = 'admin'; else a.personnes.push({ id: uid(), nom: S.user.nom, email: S.user.email, statut: '', fonction: '', acces: 'admin' }); }); me = persons().find(p => (p.email || '').toLowerCase() === S.user.email); }
  S.acces = me && me.acces;
  if (!S.acces) { await requestAccess(); return; }
  S.meId = me.id;
  // Un membre ne voit que les projets où il est pilote ou dans l'équipe
  for (const [k, p] of [...S.projects]) if (!canSee(p)) S.projects.delete(k);
  S.guardIssues = isAdm() ? GUARD.scan(S.ann).concat(...[...S.projects.values()].map(p => GUARD.scan(p.data, 20).map(g => Object.assign(g, { path: (p.data.ref || p.data.nom || '') + ' › ' + g.path })))).slice(0, 80) : [];
  if (store.listed && list.some(p => !S.ann.index.includes(p.key))) {
    try { await mutateAnn(a => { a.index = [...new Set([...(a.index || []), ...list.map(p => p.key)])]; }); } catch (e) { /* lecture seule */ }
  }
  S.loaded = true;
}

const isAdm = () => S.acces === 'admin';
const canSee = p => isAdm() || (S.meId && (p.data.piloteId === S.meId || (p.data.equipe || []).some(m => m.personId === S.meId)));
async function requestAccess() {
  S.pending = true;
  let ok = true;
  const deja = (S.ann.demandesAcces || []).some(d => d.email === S.user.email);
  if (!deja) { try { await mutateAnn(a => { a.demandesAcces = a.demandesAcces || []; a.demandesAcces.push({ email: S.user.email, nom: S.user.nom, le: new Date().toISOString() }); }); } catch (e) { ok = false; } }
  S.projects = new Map(); S.ann = { personnes: [], reglages: {} };
  pendingScreen(ok);
}
// Garde de sécurité : contrôle ce qui change avant chaque enregistrement
const bootAdm = () => DEMO || (!!S.user && (CFG.admins || []).map(x => x.toLowerCase()).includes(S.user.email));
function guardCheck(before, after, opts = {}) {
  const g = GUARD.checkSave(before, after, Object.assign({}, opts, opts.roles ? { roles: Object.assign({ canChange: isAdm() || bootAdm() }, opts.roles) } : {}));
  if (g) { console.warn('[sécurité]', g); throw { code: 'guard', msg: g }; }
}
async function mutateAnn(fn, opts = {}) {
  for (let i = 0; i < 4; i++) {
    if (i > 0) { const a = await store.getAnnuaire(); S.ann = a.data || { personnes: [], reglages: {} }; S.annEtag = a.etag; }
    const d = clone(S.ann); d.personnes = d.personnes || []; d.reglages = d.reglages || {};
    fn(d);
    guardCheck(S.ann, d, Object.assign({ roles: { list: x => x && x.personnes, key: 'acces' } }, opts));
    try { S.annEtag = await store.saveAnnuaire(d, S.annEtag); S.ann = d; return; }
    catch (e) { if (e.code !== 412) throw e; }
  }
  throw { code: 412, msg: 'L\'annuaire a été modifié par quelqu\'un d\'autre. Réessayez.' };
}

async function mutateProject(key, fn, action, opts = {}) {
  for (let i = 0; i < 4; i++) {
    let cur = S.projects.get(key);
    if (i > 0) { cur = await store.getProject(key); S.projects.set(key, cur); }
    if (lockedByOther(cur.data) && !opts.force) { render(); throw { code: 'lock', msg: `${cur.data.verrou.nom} modifie ce projet. Réessayez dans quelques minutes.` }; }
    const d = clone(cur.data);
    fn(d);
    if (opts.release) d.verrou = null;
    else d.verrou = { nom: S.user.nom, email: S.user.email, jusqua: new Date(Date.now() + LOCK_MIN * 60000).toISOString() };
    if (action) {
      d.historique = d.historique || [];
      d.historique.unshift({ q: new Date().toISOString(), par: S.user.nom, action });
      d.historique = d.historique.slice(0, 200);
      d.majLe = new Date().toISOString(); d.majPar = S.user.nom;
    }
    guardCheck(cur.data, d, { allowBulk: opts.allowBulk });
    try { const etag = await store.saveProject(key, d, cur.etag); S.projects.set(key, { key, data: d, etag }); if (action) scheduleRecap(); return d; }
    catch (e) { if (e.code !== 412) throw e; }
  }
  throw { code: 412, msg: 'Le projet a été modifié en même temps par quelqu\'un d\'autre. Réessayez.' };
}

async function act(fn, okMsg) {
  try { await fn(); if (okMsg) toast(okMsg); }
  catch (e) {
    console.error(e);
    const m = e && (e.code === 403 ? 'Vous n\'avez pas le droit de modifier ce dossier SharePoint.' : e.msg) || 'Une erreur est survenue.';
    toast(m, true);
  }
  render();
}

async function releaseLock(key) {
  const p = S.projects.get(key);
  if (p && p.data.verrou && p.data.verrou.email === S.user.email) {
    try { await mutateProject(key, () => {}, null, { release: true }); } catch (e) { /* sans effet */ }
  }
}

async function refreshProject(key) {
  try {
    const p = await store.getProject(key);
    if (p && canSee(p) && (!S.projects.get(key) || S.projects.get(key).etag !== p.etag)) { S.projects.set(key, p); render(); }
  } catch (e) { /* hors ligne */ }
}

/* ---------- Routage ---------- */
function parseRoute() {
  const h = location.hash.replace(/^#\/?/, '').split('/').map(decodeURIComponent);
  const r = { name: h[0] || 'home' };
  if (r.name === 'projet') { r.key = h[1]; r.tab = h[2] || 'bord'; r.sub = h[3]; }
  if (r.name === 'personne') r.id = h[1];
  return r;
}
const SEEN = {
  key: () => 'assdca_vu_' + (S.user ? S.user.email : ''),
  all() { try { return JSON.parse(localStorage.getItem(this.key())) || {}; } catch (e) { return {}; } },
  mark(k) { const a = this.all(); a[k] = new Date().toISOString(); try { localStorage.setItem(this.key(), JSON.stringify(a)); } catch (e) { /* stockage indisponible */ } }
};
S.prevSeen = {};
const isNew = p => { const v = SEEN.all()[p.key]; return !!(v && p.data.majLe && p.data.majLe > v && p.data.majPar !== S.user.nom); };
function enterProject(k) { if (!(k in S.prevSeen)) S.prevSeen[k] = SEEN.all()[k] || null; SEEN.mark(k); }
window.addEventListener('hashchange', () => {
  const prev = S.route;
  S.route = parseRoute();
  if (S.route.name === 'projet' && S.route.key !== prev.key) { delete S.prevSeen[S.route.key]; enterProject(S.route.key); }
  if (S.route.name === 'projet' && S.route.tab && S.route.tab !== 'bord') {
    if (S.route.tab === 'reunions' && S.route.sub) S.selR[S.route.key] = S.route.sub;
  }
  if (prev.name === 'projet' && (S.route.name !== 'projet' || S.route.key !== prev.key)) releaseLock(prev.key);
  if (S.route.name === 'projet') refreshProject(S.route.key);
  render();
  if (S.route.name === 'projet' && prev.name === 'projet' && S.route.key === prev.key) return;
  window.scrollTo(0, 0);
});
const go = h => { location.hash = h; };

/* ---------- Photos Microsoft 365 ---------- */
const PHOTOS = new Map();
const photoAsked = new Set();
let photosOff = false;
function hydratePhotos() {
  if (DEMO || photosOff) return;
  document.querySelectorAll('[data-ph]').forEach(el => {
    const em = el.dataset.ph;
    if (PHOTOS.has(em) || photoAsked.has(em)) return;
    photoAsked.add(em);
    store.getPhoto(em).then(url => {
      PHOTOS.set(em, url || '');
      if (url) document.querySelectorAll(`[data-ph="${CSS.escape(em)}"]`).forEach(x => { x.style.backgroundImage = `url(${url})`; x.textContent = ''; });
    }).catch(e => { if (e && e.code === 'consent') photosOff = true; PHOTOS.set(em, ''); });
  });
}

/* ---------- Composants ---------- */
const poleChip = p => { const c = POLES[p] || POLES.Direction; return p ? `<span class="chip" style="background:${c[1]};color:${c[0]}"><span class="dot" style="width:7px;height:7px;border-radius:50%;background:${c[0]}"></span>${esc(p)}</span>` : ''; };
const meteoChip = m => { const x = METEO[m || 'ok']; return `<span class="chip" style="background:${x[2]};color:${x[1]}">${ic(x[3], 14)}${x[0]}</span>`; };
const av = (id, s = 28, bg = '#1C1C68', fg = '#fff') => { const pe = typeof id === 'string' ? (person(id) || (id === S.user.nom ? person(S.meId) : null) || persons().find(x => x.nom === id)) : null; const n = pe ? pe.nom : id; const em = pe && pe.email ? pe.email.toLowerCase() : ''; const ph = em && PHOTOS.get(em); return `<span class="av" style="width:${s}px;height:${s}px;background:${bg};color:${fg};font-size:${Math.round(s * .38)}px;background-size:cover;background-position:center${ph ? `;background-image:url(${ph})` : ''}" title="${esc(n)}"${em ? ` data-ph="${esc(em)}"` : ''}>${ph ? '' : esc(initials(n))}</span>`; };
const bar = (pct, col = '#1C1C68') => `<div class="bar"><i style="width:${pct}%;background:${col}"></i></div>`;
const kpi = (icn, val, lab, col = '#1C1C68', bg = '#E8E8F3', pct = null) => `<div class="kpi"><span class="ic" style="background:${bg};color:${col}">${ic(icn, 20)}</span><div><b style="color:${col}">${val}</b><span>${lab}</span></div>${pct !== null ? bar(pct, col) : ''}</div>`;
const dateBox = (s, red) => { const d = parseD(s); return d ? `<span class="date${red ? ' red' : ''}">${pad(d.getDate())}<small>${MOIS[d.getMonth()].toUpperCase()}</small></span>` : '<span class="date">—</span>'; };
const empty = t => `<div class="empty">${t}</div>`;
const opts = (list, sel) => list.map(([v, l]) => `<option value="${esc(v)}"${String(v) === String(sel) ? ' selected' : ''}>${esc(l)}</option>`).join('');
const personOpts = (sel, blank = 'Non attribué') => opts([['', blank], ...persons().slice().sort((a, b) => a.nom.localeCompare(b.nom, 'fr')).map(p => [p.id, p.nom])], sel);

/* ---------- Fenêtres de saisie ---------- */
function openForm({ title, fields, values = {}, submit = 'Enregistrer', onSubmit, onDelete, after }) {
  const root = document.getElementById('modal-root');
  const f = fields.map(x => {
    const v = values[x.n] != null ? values[x.n] : (x.def != null ? x.def : '');
    const cls = x.full ? ' class="full"' : '';
    const req = x.req ? ' required' : '';
    if (x.t === 'textarea') return `<label${cls}>${esc(x.l)}<textarea name="${x.n}" rows="${x.rows || 3}" placeholder="${esc(x.ph || '')}"${req}>${esc(v)}</textarea></label>`;
    if (x.t === 'select') return `<label${cls}>${esc(x.l)}<select name="${x.n}"${req}>${x.html || opts(x.o, v)}</select></label>`;
    if (x.t === 'multi') return `<label${cls}>${esc(x.l)}<select name="${x.n}" multiple>${x.o.map(([a, b]) => `<option value="${esc(a)}"${(v || []).includes(a) ? ' selected' : ''}>${esc(b)}</option>`).join('')}</select><small class="muted" style="font-weight:400">Ctrl (ou Cmd) + clic pour en choisir plusieurs.</small></label>`;
    if (x.t === 'checkbox') return `<label class="cb${x.full ? ' full' : ''}"><input type="checkbox" name="${x.n}" class="check"${v ? ' checked' : ''}>${esc(x.l)}</label>`;
    if (x.t === 'checklist') return `<div class="full" style="display:flex;flex-direction:column;gap:6px"><b style="font-size:13px">${esc(x.l)}</b>${(v || []).map(it => `<label class="cb" style="font-weight:400;display:flex;align-items:center;gap:10px"><input type="checkbox" class="check" data-clid="${esc(it.id)}"${it.fait ? ' checked' : ''}><span style="flex:1">${esc(it.texte)}</span><button type="button" class="btn sm" data-clrm aria-label="Retirer cet élément" style="min-height:30px;padding:0 8px">×</button></label>`).join('')}<textarea name="${x.n}_new" rows="2" placeholder="Ajouter des éléments, un par ligne" style="min-height:44px;border:1px solid #D0D5DD;border-radius:10px;padding:10px 12px"></textarea></div>`;
    if (x.t === 'info') return `<div class="full info">${x.html}</div>`;
    if (x.t === 'file') return `<label${cls}>${esc(x.l)}<input type="file" name="${x.n}"${x.multiple ? ' multiple' : ''}${req}></label>`;
    return `<label${cls}>${esc(x.l)}<input type="${x.t || 'text'}" name="${x.n}" value="${esc(v)}" placeholder="${esc(x.ph || '')}"${x.step ? ` step="${x.step}"` : ''}${req}></label>`;
  }).join('');
  root.innerHTML = `<div class="ovl" data-close="1"><form class="dlg" novalidate><h2>${esc(title)}</h2><div class="form">${f}</div>
    <div class="acts">${onDelete ? '<button type="button" class="btn d" data-del>Supprimer</button>' : ''}<div><button type="button" class="btn" data-cancel>Annuler</button><button type="submit" class="btn p">${esc(submit)}</button></div></div></form></div>`;
  const form = root.querySelector('form');
  const close = () => { root.innerHTML = ''; };
  root.querySelector('.ovl').addEventListener('mousedown', e => { if (e.target.dataset.close) close(); });
  root.querySelector('[data-cancel]').onclick = close;
  form.addEventListener('click', e => { const rm = e.target.closest('[data-clrm]'); if (rm) rm.closest('label').remove(); });
  if (onDelete) root.querySelector('[data-del]').onclick = async () => { if (confirm('Confirmer la suppression ?')) { close(); await onDelete(); } };
  form.onsubmit = async e => {
    e.preventDefault();
    const vals = {};
    for (const x of fields) {
      if (x.t === 'info') continue;
      const el = form.elements[x.n];
      if (x.t === 'checkbox') vals[x.n] = el.checked;
      else if (x.t === 'multi') vals[x.n] = [...el.selectedOptions].map(o => o.value);
      else if (x.t === 'file') vals[x.n] = [...el.files];
      else if (x.t === 'checklist') {
        vals[x.n] = [...form.querySelectorAll('[data-clid]')].map(cb => ({ id: cb.dataset.clid, texte: cb.nextElementSibling.textContent, fait: cb.checked }))
          .concat(form.elements[x.n + '_new'].value.split('\n').map(t => t.trim()).filter(Boolean).map(t => ({ id: uid(), texte: t, fait: false })));
        continue;
      }
      else if (x.t === 'number') vals[x.n] = el.value === '' ? '' : Number(el.value);
      else vals[x.n] = el.value.trim();
      if (x.req && (vals[x.n] === '' || (Array.isArray(vals[x.n]) && !vals[x.n].length))) { el.focus(); toast(`« ${x.l} » est obligatoire.`, true); return; }
    }
    form.querySelector('button[type=submit]').disabled = true;
    close();
    await onSubmit(vals);
  };
  setTimeout(() => { const first = form.querySelector('input,textarea,select'); if (first && window.innerWidth > 860 && !form.contains(document.activeElement)) first.focus(); }, 30);
  if (after) after(form);
}

/* ---------- Formulaires métier ---------- */
function taskForm(key, task, preset = {}) {
  const global = !key;
  const projs = activeProjects();
  if (!projs.length) { toast('Créez d\'abord un projet.', true); return; }
  const pk = key || preset.key || (S.route.key && S.projects.has(S.route.key) ? S.route.key : projs[0].key);
  const lotOpts = k => opts([['', 'Sans phase'], ...((S.projects.get(k).data.lots) || []).map(l => [l.id, l.nom])], task ? task.lotId : preset.lotId);
  const fields = [
    { n: 'titre', l: 'Tâche', req: true, full: true },
    ...(global ? [{ n: 'key', l: 'Projet', t: 'select', o: projs.map(p => [p.key, p.data.nom]), full: true }] : []),
    { n: 'lotId', l: 'Phase', t: 'select', html: lotOpts(pk) },
    { n: 'respId', l: 'Responsable', t: 'select', html: personOpts(task ? task.respId : (preset.respId != null ? preset.respId : S.meId)) },
    { n: 'debut', l: 'Date de début', t: 'date' },
    { n: 'duree', l: 'Durée (jours)', t: 'number', ph: 'ex. 10' },
    { n: 'apres', l: 'Démarre après la tâche', t: 'select', full: true, html: opts([['', '— aucune, date libre —'], ...tasksOf(S.projects.get(pk).data).filter(x => !task || x.id !== task.id).map(x => [x.id, x.titre])], task ? task.apres : '') },
    { n: 'echeance', l: 'Échéance (si pas de durée)', t: 'date' },
    { n: 'statut', l: 'Statut', t: 'select', o: Object.entries(STATUTS) },
    { n: 'checklist', l: 'Liste de contrôle', t: 'checklist', full: true },
    { n: 'bloque', l: 'Bloquée par (facultatif)', full: true, ph: 'un partenaire, un fournisseur…' },
    { n: 'note', l: 'Note', t: 'textarea', full: true, rows: 2 }
  ];
  openForm({
    title: task ? 'Modifier la tâche' : 'Nouvelle tâche', fields,
    values: task ? task : { key: pk, statut: 'afaire', echeance: preset.echeance || '' },
    submit: task ? 'Enregistrer' : 'Ajouter la tâche',
    after: form => { if (global) form.elements.key.onchange = () => { form.elements.lotId.innerHTML = lotOpts(form.elements.key.value); }; },
    onSubmit: v => {
      const k = global ? v.key : pk, nid = task ? task.id : uid();
      if (global && k !== pk) v.apres = '';
      v.duree = Number(v.duree) || 0;
      if (v.debut && !v.duree && v.echeance && v.echeance >= v.debut) v.duree = days(v.debut, v.echeance) + 1;
      const p0 = S.projects.get(k);
      if (v.statut === 'termine' && (!task || task.statut !== 'termine') && doneStatus(p0, Object.assign({}, task, v)) === 'avalider') { v.statut = 'avalider'; v.rendu = { par: S.meId, le: today() }; }
      return planChange(k, d => {
        d.taches = d.taches || [];
        if (task) { const t = d.taches.find(x => x.id === task.id); Object.assign(t, v); delete t.key; if (v.statut === 'termine' && !t.termineLe) t.termineLe = today(); if (v.statut !== 'termine') t.termineLe = ''; }
        else { const t = Object.assign({ id: nid, creeLe: today(), termineLe: v.statut === 'termine' ? today() : '' }, v); delete t.key; d.taches.push(t); }
        return [nid];
      }, task ? `a modifié la tâche « ${v.titre} »` : `a ajouté la tâche « ${v.titre} »`, task ? 'Tâche enregistrée' : 'Tâche ajoutée');
    },
    onDelete: task ? () => act(() => mutateProject(pk, d => { d.taches = d.taches.filter(x => x.id !== task.id); }, `a supprimé la tâche « ${task.titre} »`), 'Tâche supprimée') : null
  });
}

function toggleTask(key, tid, done) {
  const p = S.projects.get(key), t0 = tasksOf(p.data).find(x => x.id === tid);
  const st = done ? doneStatus(p, t0) : 'afaire';
  act(() => mutateProject(key, d => { const t = d.taches.find(x => x.id === tid); t.statut = st; t.termineLe = st === 'termine' ? today() : ''; if (st === 'avalider') t.rendu = { par: S.meId, le: today() }; }, st === 'avalider' ? `a rendu la tâche « ${t0.titre} » pour validation` : done ? 'a terminé une tâche' : 'a rouvert une tâche'), st === 'avalider' ? 'Tâche transmise au pilote pour validation' : undefined);
}
function validerTask(key, tid) {
  const t0 = tasksOf(S.projects.get(key).data).find(x => x.id === tid);
  act(() => mutateProject(key, d => { const t = d.taches.find(x => x.id === tid); t.statut = 'termine'; t.termineLe = today(); t.validePar = S.meId; }, `a validé la tâche « ${t0.titre} »`), 'Tâche validée');
}
function renvoyerTask(key, tid) {
  const t0 = tasksOf(S.projects.get(key).data).find(x => x.id === tid);
  openForm({ title: 'Renvoyer la tâche', fields: [{ n: 'i', t: 'info', html: `<p style="margin:0">« ${esc(t0.titre)} » repassera « En cours » chez ${esc(pname(t0.respId) || 'son responsable')}.</p>` }, { n: 'msg', l: 'Commentaire', t: 'textarea', full: true, req: true, ph: 'Ce qu\'il reste à faire' }], submit: 'Renvoyer',
    onSubmit: v => act(() => mutateProject(key, d => { const t = d.taches.find(x => x.id === tid); t.statut = 'encours'; t.note = (t.note ? t.note + '\n' : '') + `Renvoyée le ${fmtD(today())} : ${v.msg}`; }, `a renvoyé la tâche « ${t0.titre} »`), 'Tâche renvoyée') });
}

/* Rétroplanning : date de début, durée, dépendance, décalage en cascade */
const tEnd = t => t.debut && t.duree > 0 ? addDays(t.debut, t.duree - 1) : t.echeance;
function schedule(d) {
  const T = tasksOf(d), by = Object.fromEntries(T.map(t => [t.id, t])), moved = new Set();
  for (const t of T) { t.duree = Number(t.duree) || 0; if (t.debut && t.duree > 0) t.echeance = addDays(t.debut, t.duree - 1); }
  for (let i = 0; i <= T.length; i++) {
    let ch = false;
    for (const t of T) {
      const pr = t.apres && by[t.apres];
      if (!pr || pr === t || t.statut === 'termine') continue;
      const pf = tEnd(pr); if (!pf) continue;
      const min = addDays(pf, 1);
      if (!t.debut || t.debut < min) {
        const dur = t.duree > 0 ? t.duree : (t.debut && t.echeance && t.echeance >= t.debut ? days(t.debut, t.echeance) + 1 : 1);
        t.debut = min; t.duree = dur; t.echeance = addDays(min, dur - 1); moved.add(t.id); ch = true;
      }
    }
    if (!ch) break;
  }
  for (const l of d.lots || []) {
    const ts = T.filter(t => t.lotId === l.id && (t.debut || t.echeance));
    if (ts.length) { l.debut = ts.map(t => t.debut || t.echeance).sort()[0]; l.fin = ts.map(t => tEnd(t) || t.debut).sort().pop(); }
  }
  return moved;
}
const lotRange = (d, l) => { const ts = tasksOf(d).filter(t => t.lotId === l.id && (t.debut || t.echeance)); return ts.length ? [ts.map(t => t.debut || t.echeance).sort()[0], ts.map(t => tEnd(t) || t.debut).sort().pop()] : [l.debut, l.fin]; };
const lastEnd = d => tasksOf(d).map(t => tEnd(t)).filter(Boolean).sort().pop();
function planChange(key, fn, label, okMsg) {
  const p = S.projects.get(key);
  const sim = JSON.parse(JSON.stringify(p.data));
  const before = Object.fromEntries(tasksOf(sim).map(t => [t.id, t.debut || t.echeance]));
  const edited = fn(sim) || [];
  const moved = [...schedule(sim)].filter(id => !edited.includes(id));
  const lab = label + (moved.length ? ` · ${moved.length} tâche${moved.length > 1 ? 's' : ''} décalée${moved.length > 1 ? 's' : ''} en cascade` : '');
  const run = () => act(() => mutateProject(key, d => { fn(d); schedule(d); }, lab), okMsg);
  if (!moved.length) return run();
  const T = tasksOf(sim);
  const rows = moved.map(id => { const t = T.find(x => x.id === id), b = before[id]; return `<li><b>${esc(t.titre)}</b> : ${b ? fmtD(b) + ' → ' : 'commence le '}${fmtD(t.debut)}${b && t.debut > b ? ` <span style="color:#B54708;font-weight:700">(+${days(b, t.debut)} j)</span>` : ''}</li>`; }).join('');
  const le = lastEnd(sim), marge = sim.cible && le ? days(le, sim.cible) : null;
  openForm({ title: 'Décalage en cascade', submit: 'Confirmer le décalage', fields: [{ n: 'i', t: 'info', html: `<p style="margin:0 0 8px">Ce changement décale ${moved.length > 1 ? moved.length + ' tâches qui en dépendent' : 'une tâche qui en dépend'} :</p><ul style="margin:0;padding-left:20px;line-height:1.7">${rows}</ul>${marge != null ? `<p style="margin:10px 0 0;font-weight:700;color:${marge < 0 ? '#B42318' : marge < 8 ? '#B54708' : '#067647'}">${marge < 0 ? `La fin prévue dépasse la date cible de ${-marge} jour${marge < -1 ? 's' : ''}.` : `Marge restante avant la date cible : ${marge} jour${marge > 1 ? 's' : ''}.`}</p>` : ''}` }], onSubmit: () => run() });
}


function projectFields(d) {
  return [
    { n: 'nom', l: 'Nom du projet', req: true, full: true },
    { n: 'description', l: 'Description courte', t: 'textarea', full: true, rows: 2 },
    { n: 'pole', l: 'Pôle', t: 'select', o: Object.keys(POLES).map(p => [p, p]) },
    { n: 'piloteId', l: 'Pilote', t: 'select', html: personOpts(d.piloteId, 'À désigner') },
    { n: 'axe', l: 'Axe CAP 2031', ph: 'Facultatif' },
    { n: 'debut', l: 'Date de début', t: 'date' },
    { n: 'cible', l: 'Date cible', t: 'date' },
    { n: 'libelleCible', l: 'Libellé du compte à rebours', ph: 'avant l\'ouverture' },
    { n: 'financementsVises', l: 'Financements visés (€)', t: 'number' },
    { n: 'budgetDepenses', l: 'Budget de dépenses prévu (€)', t: 'number' },
    { n: 'inclureCA', l: 'Inclure dans la synthèse CA', t: 'checkbox', full: true }
  ];
}

function editProject(key) {
  const p = S.projects.get(key);
  openForm({
    title: 'Modifier le projet',
    fields: [...projectFields(p.data), { n: 'statut', l: 'Statut du projet', t: 'select', o: Object.entries(PSTATUT), full: true }],
    values: Object.assign({ statut: 'actif' }, p.data),
    onSubmit: v => act(async () => {
      const old = p.data.piloteId;
      await mutateProject(key, d => Object.assign(d, v), 'a modifié les informations du projet');
      if (v.statut === 'termine' && !p.data.bilan) setTimeout(() => closeForm(key), 60);
      if (v.piloteId && v.piloteId !== old && v.piloteId !== S.meId) { const r = await shareProject(key, v.piloteId, 'write', true); if (r !== 'ok') toast('Projet enregistré.' + shareMsg(r, pname(v.piloteId)), true); }
    }, 'Projet enregistré')
  });
}

function closeForm(key) {
  const p = S.projects.get(key);
  openForm({
    title: (p.data.statut === 'termine' ? 'Bilan du projet' : 'Clôturer le projet'),
    fields: [
      { n: 'atteints', l: 'Objectifs atteints ?', t: 'select', o: [['oui', 'Oui'], ['partiel', 'En partie'], ['non', 'Non']] },
      { n: 'dateCloture', l: 'Date de clôture', t: 'date' },
      { n: 'reussites', l: 'Ce qui a bien fonctionné', t: 'textarea', full: true, rows: 3 },
      { n: 'difficultes', l: 'Difficultés rencontrées', t: 'textarea', full: true, rows: 3 },
      { n: 'enseignements', l: 'Enseignements pour les prochains projets (RETEX)', t: 'textarea', full: true, rows: 3 }
    ],
    values: Object.assign({ dateCloture: today(), atteints: 'oui' }, p.data.bilan || {}),
    submit: p.data.statut === 'termine' ? 'Enregistrer le bilan' : 'Clôturer le projet',
    onSubmit: v => act(async () => {
      const first = p.data.statut !== 'termine';
      await mutateProject(key, d => { d.bilan = v; d.statut = 'termine'; }, first ? 'a clôturé le projet' : 'a mis à jour le bilan du projet');
      await releaseLock(key);
    }, 'Bilan enregistré')
  });
}

function lotForm(key, lot) {
  const d = S.projects.get(key).data;
  openForm({
    title: lot ? 'Modifier le lot' : 'Nouveau lot',
    fields: [{ n: 'nom', l: 'Nom du lot', req: true, full: true }, { n: 'debut', l: 'Début', t: 'date' }, { n: 'fin', l: 'Fin', t: 'date' }],
    values: lot || { debut: d.debut || today(), fin: d.cible || '' },
    onSubmit: v => act(() => mutateProject(key, x => {
      x.lots = x.lots || [];
      if (lot) Object.assign(x.lots.find(l => l.id === lot.id), v); else x.lots.push(Object.assign({ id: uid() }, v));
    }, lot ? `a modifié le lot « ${v.nom} »` : `a ajouté le lot « ${v.nom} »`)),
    onDelete: lot ? () => act(() => mutateProject(key, x => {
      x.lots = x.lots.filter(l => l.id !== lot.id); (x.taches || []).forEach(t => { if (t.lotId === lot.id) t.lotId = ''; });
    }, `a supprimé le lot « ${lot.nom} »`)) : null
  });
}

function jalonForm(key, j) {
  openForm({
    title: j ? 'Modifier le jalon' : 'Nouveau jalon',
    fields: [{ n: 'nom', l: 'Jalon', req: true, full: true }, { n: 'date', l: 'Date', t: 'date', req: true }, { n: 'lotId', l: 'Phase', t: 'select', html: opts([['', 'Aucune (jalon du projet)'], ...((S.projects.get(key).data.lots) || []).map(l => [l.id, l.nom])], j ? j.lotId : (S.jalonLot || '')) }],
    values: j || {},
    onSubmit: v => act(() => mutateProject(key, x => { x.jalons = x.jalons || []; if (j) Object.assign(x.jalons.find(y => y.id === j.id), v); else x.jalons.push(Object.assign({ id: uid() }, v)); }, `a enregistré le jalon « ${v.nom} »`)),
    onDelete: j ? () => act(() => mutateProject(key, x => { x.jalons = x.jalons.filter(y => y.id !== j.id); }, `a supprimé le jalon « ${j.nom} »`)) : null
  });
}

function reunionForm(key, r) {
  openForm({
    title: r ? 'Modifier la réunion' : 'Nouvelle réunion',
    fields: [
      { n: 'type', l: 'Type', t: 'select', o: ['Réunion d\'équipe', 'Comité de pilotage', 'Réunion de lancement', 'Réunion avec un partenaire', 'Point d\'étape', 'Autre'].map(x => [x, x]) },
      { n: 'titre', l: 'Titre (facultatif)' },
      { n: 'date', l: 'Date', t: 'date', req: true },
      { n: 'heure', l: 'Heure', t: 'time' },
      { n: 'lieu', l: 'Lieu ou lien de visio', full: true },
      { n: 'participants', l: 'Participants (annuaire)', t: 'multi', full: true, o: persons().map(p => [p.id, p.nom]) },
      { n: 'invites', l: 'Autres participants', full: true, ph: 'ADRESS, CRAR, CC Falaises du Talou…' },
      { n: 'odj', l: 'Ordre du jour (un point par ligne)', t: 'textarea', full: true, rows: 4 }
    ],
    values: r ? Object.assign({}, r, { odj: (r.odj || []).join('\n') }) : { date: today(), participants: S.meId ? [S.meId] : [] },
    onSubmit: v => {
      const rid = r ? r.id : uid();
      v.odj = v.odj ? v.odj.split('\n').map(s => s.trim()).filter(Boolean) : [];
      act(async () => {
        await mutateProject(key, x => {
          x.reunions = x.reunions || [];
          if (r) Object.assign(x.reunions.find(y => y.id === r.id), v);
          else x.reunions.push(Object.assign({ id: rid, pointsAbordes: '', actions: [] }, v));
        }, r ? 'a modifié une réunion' : `a planifié une réunion le ${fmtD(v.date)}`);
        go(`#/projet/${key}/reunions/${rid}`);
      }, 'Réunion enregistrée');
    },
    onDelete: r ? () => act(async () => { await mutateProject(key, x => { x.reunions = x.reunions.filter(y => y.id !== r.id); }, 'a supprimé une réunion'); go(`#/projet/${key}/reunions`); }) : null
  });
}

function actionForm(key, rid, a) {
  const d = S.projects.get(key).data;
  openForm({
    title: a ? 'Modifier l\'action' : 'Nouvelle action',
    fields: [
      { n: 'texte', l: 'Action', req: true, full: true },
      { n: 'lotId', l: 'Lot', t: 'select', o: [['', 'Sans lot'], ...(d.lots || []).map(l => [l.id, l.nom])] },
      { n: 'echeance', l: 'Échéance', t: 'date' },
      { n: 'respId', l: 'Responsable', t: 'select', html: personOpts(a ? a.respId : '') },
      { n: 'creer', l: 'Créer aussi la tâche correspondante', t: 'checkbox', full: true, def: !a }
    ],
    values: a || {},
    onSubmit: v => act(() => mutateProject(key, x => {
      const r = x.reunions.find(y => y.id === rid); r.actions = r.actions || [];
      let ac = a ? r.actions.find(y => y.id === a.id) : null;
      const creer = v.creer; delete v.creer;
      if (ac) Object.assign(ac, v); else { ac = Object.assign({ id: uid(), tacheId: '' }, v); r.actions.push(ac); }
      if (creer && !ac.tacheId) {
        const tid = uid(); x.taches = x.taches || [];
        x.taches.push({ id: tid, titre: ac.texte, lotId: ac.lotId, echeance: ac.echeance, respId: ac.respId, statut: 'afaire', creeLe: today(), note: `Décidée en réunion le ${fmtD(r.date)}` });
        ac.tacheId = tid;
      }
    }, `a enregistré l'action « ${v.texte} »`), 'Action enregistrée'),
    onDelete: a ? () => act(() => mutateProject(key, x => { const r = x.reunions.find(y => y.id === rid); r.actions = r.actions.filter(y => y.id !== a.id); }, 'a supprimé une action')) : null
  });
}

function financementForm(key, f) {
  openForm({
    title: f ? 'Modifier le financement' : 'Nouveau financement',
    fields: [
      { n: 'financeur', l: 'Financeur', req: true, full: true },
      { n: 'nature', l: 'Nature', t: 'select', o: ['Subvention', 'Mécénat', 'Appel à projets', 'Fonds propres', 'Autre'].map(x => [x, x]) },
      { n: 'montant', l: 'Montant (€)', t: 'number' },
      { n: 'depot', l: 'Date de dépôt / échéance', t: 'date' },
      { n: 'statut', l: 'Statut', t: 'select', o: Object.entries(FIN_STATUTS) },
      { n: 'note', l: 'Note', t: 'textarea', full: true, rows: 2 }
    ],
    values: f || { statut: 'adeposer', nature: 'Subvention' },
    onSubmit: v => act(() => mutateProject(key, x => { x.financements = x.financements || []; if (f) Object.assign(x.financements.find(y => y.id === f.id), v); else x.financements.push(Object.assign({ id: uid() }, v)); }, `a enregistré le financement « ${v.financeur} »`), 'Financement enregistré'),
    onDelete: f ? () => act(() => mutateProject(key, x => { x.financements = x.financements.filter(y => y.id !== f.id); }, `a supprimé le financement « ${f.financeur} »`)) : null
  });
}

function partenaireForm(key, pa) {
  openForm({
    title: pa ? 'Modifier le partenaire' : 'Nouveau partenaire',
    fields: [
      { n: 'nom', l: 'Partenaire', req: true, full: true },
      { n: 'type', l: 'Rôle', t: 'select', o: ['Collectivité', 'Accompagnement', 'Financeur', 'Prestataire', 'Association', 'Autre'].map(x => [x, x]) },
      { n: 'contact', l: 'Contact (nom, fonction)' },
      { n: 'tel', l: 'Téléphone', t: 'tel' },
      { n: 'email', l: 'E-mail', t: 'email' },
      { n: 'note', l: 'Note', t: 'textarea', full: true, rows: 2 }
    ],
    values: pa || { type: 'Collectivité' },
    onSubmit: v => act(() => mutateProject(key, x => { x.partenaires = x.partenaires || []; if (pa) Object.assign(x.partenaires.find(y => y.id === pa.id), v); else x.partenaires.push(Object.assign({ id: uid() }, v)); }, `a enregistré le partenaire « ${v.nom} »`), 'Partenaire enregistré'),
    onDelete: pa ? () => act(() => mutateProject(key, x => { x.partenaires = x.partenaires.filter(y => y.id !== pa.id); }, `a retiré le partenaire « ${pa.nom} »`)) : null
  });
}

/* Recherche des comptes Microsoft 365 (Entra ID) */
function userSearch(form, field) {
  const inp = form.elements[field]; if (!inp) return;
  const box = document.createElement('div');
  box.className = 'full usr'; box.setAttribute('role', 'listbox');
  inp.closest('label').after(box);
  inp.setAttribute('autocomplete', 'off');
  let t = null, n = 0;
  inp.addEventListener('input', () => {
    clearTimeout(t);
    const q = inp.value.trim();
    if (q.length < 2) { box.innerHTML = ''; return; }
    box.innerHTML = '<span class="muted" style="font-size:13px">Recherche dans Microsoft 365…</span>';
    const my = ++n;
    t = setTimeout(async () => {
      try {
        const res = await store.searchUsers(q);
        if (my !== n) return;
        box.innerHTML = res.length ? res.map((u, i) => `<button type="button" class="usri" data-i="${i}">${av(u.nom, 28)}<span><b>${esc(u.nom)}</b><small>${esc(u.email)}${u.fonction ? ' · ' + esc(u.fonction) : ''}</small></span></button>`).join('') : '<span class="muted" style="font-size:13px">Aucun compte Microsoft 365 trouvé : saisissez le nom et l\'e-mail vous-même.</span>';
        box.querySelectorAll('button').forEach(b => { b.onclick = () => { const u = res[+b.dataset.i]; if (form.elements.nom) form.elements.nom.value = u.nom; if (form.elements.email) form.elements.email.value = u.email; if (u.fonction && form.elements.fonction && !form.elements.fonction.value) form.elements.fonction.value = u.fonction; if (field !== 'nom') inp.value = u.nom; box.innerHTML = `<span class="usrok">${ic('check', 14)}Compte Microsoft 365 sélectionné : ${esc(u.email)}</span>`; }; });
      } catch (e) {
        if (my !== n) return;
        const m = String(e && e.message || e);
        box.innerHTML = `<span class="muted" style="font-size:13px">La recherche dans Microsoft 365 n'a pas répondu${/consent|AADSTS65001|interaction|403|Authorization/i.test(m) ? ' : l\'autorisation « User.ReadBasic.All » doit être accordée à l\'application dans Entra ID (consentement administrateur)' : ''}. Saisissez le nom et l'e-mail vous-même.</span>`;
      }
    }, 300);
  });
}

function personForm(pe) {
  openForm({
    title: pe ? 'Modifier la fiche' : 'Ajouter une personne',
    fields: [
      { n: 'nom', l: pe ? 'Prénom et nom' : 'Prénom et nom (tapez pour chercher dans Microsoft 365)', req: true, full: true },
      { n: 'email', l: 'E-mail Microsoft 365', t: 'email', full: true, ph: 'prenom.nom@…' },
      { n: 'statut', l: 'Statut', t: 'select', o: [['', '—'], ...PERS_STATUTS.map(x => [x, x])] },
      { n: 'fonction', l: 'Fonction' },
      { n: 'pole', l: 'Pôle de rattachement', t: 'select', o: [['', '—'], ...Object.keys(POLES).map(x => [x, x])] },
      { n: 'notes', l: 'Notes', t: 'textarea', full: true, rows: 2 },
      { n: 'recap', l: 'Recevoir le récapitulatif hebdomadaire par e-mail', t: 'checkbox', full: true, def: true }
    ],
    values: pe || {},
    after: form => { if (!pe) userSearch(form, 'nom'); },
    onSubmit: v => { v.email = (v.email || '').toLowerCase(); act(() => mutateAnn(a => { if (pe) Object.assign(a.personnes.find(x => x.id === pe.id), v); else a.personnes.push(Object.assign({ id: uid() }, v)); }), 'Fiche enregistrée'); },
    onDelete: pe && pe.id !== S.meId ? () => act(async () => { await mutateAnn(a => { a.personnes = a.personnes.filter(x => x.id !== pe.id); }); go('#/personnes'); }, 'Personne retirée de l\'annuaire') : null
  });
}

async function shareProject(key, personId, droit, notify) {
  const pe = person(personId);
  if (!pe || !pe.email || DEMO && !pe.email) return 'noemail';
  try {
    await store.grantAccess(pe.email.toLowerCase(), droit || 'write', notify, `Vous avez accès au projet « ${S.projects.get(key).data.nom} » dans le suivi des projets de l'ASSDCA : ${appUrl()}`, key);
    await store.grantAnnuaire(pe.email.toLowerCase());
    return 'ok';
  } catch (e) { return e.code === 403 ? 'forbidden' : 'error'; }
}
async function unshareProject(key, personId) {
  const pe = person(personId);
  if (!pe || !pe.email) return;
  try {
    const ps = await store.listAccess(key);
    for (const a of ps.filter(a => !a.inherited && a.email === pe.email.toLowerCase() && !a.roles.includes('owner'))) await store.revoke(a.id, key);
  } catch (e) { /* droits insuffisants : l'accès reste à retirer dans SharePoint */ }
}
function sendInvite(email, nom, all) {
  if (!email) { toast('Cette personne n\'a pas d\'e-mail dans l\'annuaire.', true); return; }
  const pe = persons().find(x => (x.email || '').toLowerCase() === email.toLowerCase());
  const projs = all ? [] : activeProjects().filter(p => pe && (p.data.piloteId === pe.id || (p.data.equipe || []).some(m => m.personId === pe.id))).map(p => p.data.nom);
  const me = person(S.meId);
  const prenom = String(nom || '').split(' ')[0];
  const body = [
    `Bonjour ${prenom},`, '',
    all ? 'Vous avez désormais accès à l\'application de suivi des projets de l\'ASSDCA, pour l\'ensemble des projets.'
      : projs.length ? `Vous avez désormais accès à l'application de suivi des projets de l'ASSDCA, pour ${projs.length > 1 ? 'les projets suivants' : 'le projet suivant'} :\n${projs.map(n => '- ' + n).join('\n')}`
        : 'Vous avez désormais accès à l\'application de suivi des projets de l\'ASSDCA.',
    '', 'Pour y accéder :',
    `1. Ouvrez ${appUrl()}`,
    `2. Cliquez sur « Se connecter avec Microsoft 365 » et utilisez votre compte de l'association (${email}).`,
    '3. Sur téléphone, ajoutez l\'application à votre écran d\'accueil : dans Chrome, menu ⋮ puis « Ajouter à l\'écran d\'accueil » ; sur iPhone, dans Safari, bouton Partager puis « Sur l\'écran d\'accueil ».',
    '', 'Vous y retrouverez vos tâches, les réunions et les documents des projets.', '',
    'Bien cordialement,', S.user.nom + (me && me.fonction ? '\n' + me.fonction : ''), 'ASSDCA — Secourir, Aider, Protéger'
  ].join('\n');
  location.href = `mailto:${encodeURIComponent(email)}?subject=${encodeURIComponent('Accès au suivi des projets de l\'ASSDCA')}&body=${encodeURIComponent(body)}`;
}
function offerInvite(email, nom, all) {
  openForm({ title: 'Accès accordé', fields: [], submit: 'Envoyer l\'invitation', onSubmit: () => sendInvite(email, nom, all),
    after: f => { const p = document.createElement('p'); p.className = 'muted'; p.style.margin = '0'; p.textContent = `Envoyez maintenant à ${nom} un e-mail depuis votre messagerie, avec l'adresse de l'application et la marche à suivre.`; f.querySelector('.form').replaceWith(p); } });
}
const inviteBtn = (email, nom, all, label) => email ? `<button class="btn sm" data-a="invite" data-email="${esc(email)}" data-nom="${esc(nom)}"${all ? ' data-all="1"' : ''} title="Envoyer l'invitation par e-mail">${ic('mail', 14)}${label === false ? '' : (label || 'Inviter')}</button>` : '';
const shareMsg = (r, nom) => r === 'ok' ? '' : r === 'noemail' ? ` ${nom} n'a pas d'e-mail dans l'annuaire : son accès au dossier n'a pas été ouvert.` : ` Le dossier du projet n'a pas pu être partagé avec ${nom} : seul un propriétaire du dossier peut le faire.`;

function membreForm(key) {
  const d = S.projects.get(key).data;
  const deja = new Set((d.equipe || []).map(m => m.personId));
  const dispo = persons().filter(p => !deja.has(p.id));
  if (!dispo.length) { toast('Toutes les personnes de l\'annuaire sont déjà dans l\'équipe. Ajoutez-en dans « Personnes ».', true); return; }
  openForm({
    title: 'Ajouter un membre',
    fields: [
      { n: 'personId', l: 'Personne', t: 'select', o: dispo.map(p => [p.id, p.nom]), full: true },
      { n: 'role', l: 'Rôle dans le projet', ph: 'Contributeur, référent…' },
      { n: 'droit', l: 'Droit sur le projet', t: 'select', o: [['write', 'Modification'], ['read', 'Lecture']] },
      { n: 'notify', l: 'Envoyer aussi l\'e-mail automatique de SharePoint', t: 'checkbox', full: true, def: false }
    ],
    onSubmit: v => act(async () => {
      await mutateProject(key, x => { x.equipe = x.equipe || []; x.equipe.push({ personId: v.personId, role: v.role, droit: v.droit }); }, `a ajouté ${pname(v.personId)} à l'équipe`);
      const r = await shareProject(key, v.personId, v.droit, v.notify);
      toast('Membre ajouté.' + shareMsg(r, pname(v.personId)), r !== 'ok');
      const pe = person(v.personId);
      if (r === 'ok' && pe && pe.email) setTimeout(() => offerInvite(pe.email, pe.nom, false), 50);
    })
  });
}

function uploadForm(key, dossier) {
  openForm({
    title: 'Déposer des documents',
    values: dossier ? { dossier } : {},
    fields: [{ n: 'dossier', l: 'Ranger dans', t: 'select', o: DOC_DOSSIERS.map(x => [x, x]), full: true }, { n: 'files', l: 'Fichiers', t: 'file', multiple: true, req: true, full: true }],
    submit: 'Déposer',
    onSubmit: v => act(async () => {
      toast('Envoi en cours…');
      for (const f of v.files) await store.uploadDoc(key, v.dossier, f);
      delete S.docs[key];
      await mutateProject(key, () => {}, `a déposé ${v.files.length > 1 ? v.files.length + ' documents' : '« ' + v.files[0].name + ' »'}`);
      loadDocs(key);
    }, 'Document(s) déposé(s)')
  });
}

const docsLoading = new Set();
async function loadDocs(key) {
  if (docsLoading.has(key)) return;
  docsLoading.add(key);
  try { S.docs[key] = await store.listDocs(key); } catch (e) { S.docs[key] = []; }
  docsLoading.delete(key);
  if (S.route.key === key) render();
}

/* ---------- Coquille ---------- */
// Bandeau de sécurité (administrateurs) : éléments suspects repérés au chargement
const guardBar = () => isAdm() && !DEMO && (S.guardIssues || []).length ? `<div class="gbar">${ic('alert', 16)}<span><b>${S.guardIssues.length} élément${S.guardIssues.length > 1 ? 's' : ''} suspect${S.guardIssues.length > 1 ? 's' : ''}</b> dans les données. Ils ne sont pas exécutés ; vérifiez-les.</span><button class="btn sm" data-a="guardShow">Voir</button></div>` : '';
function shell(content, crumb) {
  const r = S.route, n = r.name;
  const sec = ['home', 'mes-taches'].includes(n) ? 'home' : ['projets', 'projet', 'nouveau', 'taches', 'synthese'].includes(n) ? 'projets' : ['agenda', 'reunions'].includes(n) ? 'agenda' : ['personnes', 'personne'].includes(n) ? 'personnes' : '';
  const mine = allTasks(t => t.respId === S.meId && t.statut !== 'termine' && isLate(t)).length + allTasks((t, p) => t.statut === 'avalider' && isPil(p)).length;
  const nav = [['home', 'Accueil', 'home', '#/'], ['projets', 'Projets', 'layers', '#/projets'], ['agenda', 'Agenda', 'cal', '#/agenda'], ['personnes', 'Personnes', 'users', '#/personnes']];
  const item = ([k, l, i, h], sz) => `<a href="${h}" class="${sec === k ? 'on' : ''}">${ic(i, sz)}<span>${l}</span>${k === 'home' && mine ? `<span class="badge">${mine}</span>` : ''}</a>`;
  return `<div class="shell">
  <aside class="rail" aria-label="Navigation principale">
    <a href="#/" class="rlogo" title="Accueil"><img src="logo.png" alt="Logo ASSDCA"></a>
    <nav>${nav.map(x => item(x, 21)).join('')}</nav>
    <button class="radd" data-a="addMenu" aria-label="Ajouter" title="Ajouter une tâche, une réunion, un document…">${ic('plus', 26)}</button>
    <div class="rfoot">
      <a href="#/ca" class="rca" title="Présenter les projets au conseil d'administration">${ic('present', 20)}<span>Mode CA</span></a>
      ${isAdm() ? `<a href="#/parametres" class="rset${n === 'parametres' ? ' on' : ''}" aria-label="Paramètres" title="Paramètres">${ic('settings', 20)}${(S.ann.demandesAcces || []).length ? `<span class="badge">${S.ann.demandesAcces.length}</span>` : ''}</a>` : ''}
      ${DEMO ? `<button class="rme" data-a="resetDemo" title="Effacer la démo">${av(S.user.nom, 36, '#fff', '#1C1C68')}</button>` : `<button class="rme" data-a="logout" title="${esc(S.user.nom)} · se déconnecter">${av(S.user.nom, 36, '#fff', '#1C1C68')}</button>`}
    </div>
  </aside>
  <div class="main">
    ${DEMO ? '<div class="demo">Mode démonstration : les données sont enregistrées uniquement dans ce navigateur. Renseignez config.js pour utiliser SharePoint.</div>' : ''}
    <header class="top">
      <span class="crumb">${crumb || ''}</span>
      <div class="right">
        <label class="search">${ic('search', 16)}<input type="search" id="q" placeholder="Rechercher…" aria-label="Rechercher" autocomplete="off"><kbd class="hide-m">Ctrl K</kbd><div class="sresults" id="sres" hidden></div></label>
        ${isAdm() ? `<a href="#/parametres" class="btn only-m" aria-label="Paramètres" title="Paramètres" style="padding:0 10px">${ic('settings', 18)}</a>` : ''}${DEMO ? '' : `<button class="btn only-m" data-a="logout" aria-label="Se déconnecter" title="Se déconnecter" style="padding:0 10px">${ic('logout', 18)}</button>`}
      </div>
    </header>
    <main class="content">${guardBar()}${content}</main>
  </div>
</div>
<nav class="bottomnav" aria-label="Navigation">${nav.slice(0, 2).map(x => item(x, 22)).join('')}<button class="badd" data-a="addMenu" aria-label="Ajouter">${ic('plus', 26)}</button>${nav.slice(2).map(x => item(x, 22)).join('')}</nav>`;
}
function addMenu() {
  const k = S.route.name === 'projet' ? K() : '';
  const b = (a, i, l, sub) => `<button type="button" class="addit" data-a="${a}">${ic(i, 20)}<span><b>${l}</b><small>${sub}</small></span></button>`;
  openForm({ title: 'Ajouter', submit: 'Fermer', fields: [{ n: 'i', t: 'info', html: `<div class="addg">${b('addTask', 'check', 'Une tâche', k ? 'dans ce projet' : 'dans un projet au choix')}${b('addReunion', 'cal', 'Une réunion', 'avec ordre du jour et participants')}${b('addDoc', 'folder', 'Un document', 'rangé dans SharePoint')}${b('addProjet', 'layers', 'Un projet', 'nouveau projet de l\'association')}</div>` }], onSubmit: () => {} });
}
function pickProject(title, then) {
  if (S.route.name === 'projet') return then(K());
  const ps = activeProjects();
  if (!ps.length) { toast('Créez d\'abord un projet.', true); return; }
  if (ps.length === 1) return then(ps[0].key);
  openForm({ title, submit: 'Continuer', fields: [{ n: 'key', l: 'Projet', t: 'select', full: true, o: ps.map(p => [p.key, p.data.nom]) }], onSubmit: v => setTimeout(() => then(v.key), 0) });
}

/* Frise des phases */
function phases(d) {
  const T = tasksOf(d), lots = (d.lots || []).slice();
  const LR = Object.fromEntries(lots.map(l => [l.id, lotRange(d, l)]));
  lots.sort((a, b) => (LR[a.id][0] || '9').localeCompare(LR[b.id][0] || '9'));
  const done = new Set(lots.filter(l => { const ts = T.filter(t => t.lotId === l.id); return ts.length && ts.every(t => t.statut === 'termine'); }).map(l => l.id));
  const covering = lots.filter(l => !done.has(l.id) && LR[l.id][0] && LR[l.id][0] <= today() && LR[l.id][1] >= today());
  const withT = covering.filter(l => T.some(t => t.lotId === l.id && t.statut !== 'termine'));
  const cur = (withT[0] || covering[0] || lots.find(l => !done.has(l.id)) || {}).id;
  return { lots, LR, done, cur };
}
function frise(d, compact) {
  const f = phases(d);
  if (!f.lots.length) return '';
  return `<div class="frise${compact ? ' cp' : ''}">${f.lots.map(l => { const st = f.done.has(l.id) ? 'done' : l.id === f.cur ? 'cur' : 'todo'; const [a, b] = f.LR[l.id];
    return `<div class="fz ${st}" title="${esc(l.nom)}${a ? ' : ' + fmtD(a) + ' → ' + fmtD(b) : ''}"><i></i><b>${st === 'done' ? '✓ ' : ''}${esc(l.nom)}</b>${compact || !a ? '' : `<small>${fmtDs(a)}${b ? ' → ' + fmtDs(b) : ''}${(() => { const nj = (d.jalons || []).filter(j => j.lotId === l.id).length; return nj ? ` · ◆ ${nj}` : ''; })()}</small>`}</div>`; }).join('')}</div>`;
}

/* ---------- Vues ---------- */
function projectCard(p) {
  const d = p.data, pr = progress(d), col = (POLES[d.pole] || POLES.Direction)[0], nx = nextDeadline(d), late = nx && nx.date < today(), cd = countdown(d);
  return `<a class="pcard" href="#/projet/${p.key}">
    <div class="hd"><span class="chips">${poleChip(d.pole)}${isNew(p) ? `<span class="chip" style="background:#1C1C68;color:#fff">Nouveau · ${esc(d.majPar || '')}</span>` : ''}</span>${meteoChip(d.meteo)}</div>
    <div style="display:flex;flex-direction:column;gap:6px"><span class="tt">${esc(d.nom)}</span><span class="meta">${d.piloteId ? av(d.piloteId, 22) + esc(pname(d.piloteId)) : 'Pilote à désigner'}</span></div>
    <div style="display:flex;flex-direction:column;gap:6px"><div class="hd" style="font-size:13px"><span class="muted">Avancement</span><b>${pr.done}/${pr.total} tâches · ${pr.pct} %</b></div>${bar(pr.pct, col)}</div>
    <div class="ft">${nx ? `<span class="${late ? 'late' : 'muted'}" style="display:flex;gap:6px;align-items:center">${ic('clock', 14)}${fmtDs(nx.date)} · ${esc(nx.label)}</span>` : '<span class="muted">Aucune échéance</span>'}
    ${cd ? `<span class="cd">${cd} · ${esc(d.libelleCible || 'échéance')} ${fmtD(d.cible)}</span>` : ''}</div>
  </a>`;
}

function projectCard(p) {
  const d = p.data, pr = progress(d), col = (POLES[d.pole] || POLES.Direction)[0], cd = countdown(d), f = phases(d);
  const cur = f.lots.find(l => l.id === f.cur);
  const late = tasksOf(d).filter(isLate).length, aval = tasksOf(d).filter(t => t.statut === 'avalider').length;
  return `<a class="pcard2" href="#/projet/${p.key}" style="--pc:${col}">
    <div class="hd"><b class="tt">${esc(d.nom)}</b>${cd && (d.statut || 'actif') === 'actif' ? `<span class="cdn">${cd}</span>` : ''}</div>
    ${f.lots.length ? `<div class="mini">${f.lots.map(l => `<i class="${f.done.has(l.id) ? 'done' : l.id === f.cur ? 'cur' : ''}"></i>`).join('')}</div>` : bar(pr.pct, col)}
    <div class="hd" style="font-size:12.5px"><span class="muted">${cur ? `Phase : <b style="color:#101828">${esc(cur.nom)}</b>` : d.piloteId ? esc(pname(d.piloteId)) : 'Pilote à désigner'}</span><span class="muted">${pr.pct} %</span></div>
    <div class="chips">${isNew(p) ? `<span class="chip" style="background:#1C1C68;color:#fff">Nouveau · ${esc(d.majPar || '')}</span>` : ''}${meteoChip(d.meteo)}${aval ? `<span class="late" style="color:#B54708;font-size:12px;font-weight:700">${aval} à valider</span>` : ''}${late ? `<span class="late" style="font-size:12px;font-weight:700">${late} en retard</span>` : ''}</div>
  </a>`;
}
function agendaItems(from, to, f = 'tout') {
  const out = [];
  activeProjects().forEach(p => {
    const d = p.data, col = (POLES[d.pole] || POLES.Direction)[0];
    if (f === 'tout' || f === 'reunions') (d.reunions || []).forEach(r => { if (r.date >= from && r.date <= to) out.push({ k: 'r', date: r.date, h: r.heure || '', t: r.titre || r.type, sub: [r.heure ? r.heure.replace(':', ' h ') : '', r.lieu, d.nom].filter(Boolean).join(' · '), col, href: `#/projet/${p.key}/reunions/${r.id}` }); });
    if (f === 'tout' || f === 'jalons') {
      (d.jalons || []).forEach(j => { const ph = (d.lots || []).find(l => l.id === j.lotId); if (j.date >= from && j.date <= to) out.push({ k: 'j', date: j.date, t: j.nom, sub: 'Jalon · ' + (ph ? ph.nom + ' · ' : '') + d.nom, col, href: `#/projet/${p.key}/planning` }); });
      if (d.cible && d.cible >= from && d.cible <= to) out.push({ k: 'j', date: d.cible, t: d.libelleCible ? 'Échéance : ' + d.nom : 'Date cible', sub: d.nom, col, href: `#/projet/${p.key}` });
    }
    if (f === 'tout' || f === 'mes') tasksOf(d).forEach(t => { const e = tEnd(t); if (t.respId === S.meId && t.statut !== 'termine' && e && e >= from && e <= to) out.push({ k: 't', date: e, t: t.titre, sub: 'Échéance · ' + d.nom, col, a: `data-a="editTask" data-k="${p.key}" data-t="${t.id}"`, late: isLate(t) }); });
  });
  return out.sort((a, b) => (a.date + (a.h || '')).localeCompare(b.date + (b.h || '')));
}
const MARK = { r: '', j: '◆ ', t: '☐ ' };
function vHome() {
  const projs = activeProjects();
  const aval = allTasks((t, p) => t.statut === 'avalider' && isPil(p) && canEdit(p));
  const late = allTasks((t, p) => isLate(t) && t.statut !== 'avalider' && (t.respId === S.meId || isPil(p))).sort((a, b) => (tEnd(a.t) || '').localeCompare(tEnd(b.t) || ''));
  const week = allTasks(t => t.respId === S.meId && t.statut !== 'termine' && t.statut !== 'avalider' && !isLate(t) && tEnd(t) && tEnd(t) <= addDays(today(), 7)).sort((a, b) => tEnd(a.t).localeCompare(tEnd(b.t)));
  const ag = agendaItems(today(), addDays(today(), 7));
  const poles = [...new Set(projs.map(p => p.data.pole).filter(Boolean))];
  const shown = projs.filter(p => !S.filt.pole || p.data.pole === S.filt.pole);
  const prenom = (S.user.nom || '').split(' ')[0];
  const dot = p => `<i class="pdot" style="background:${(POLES[p.data.pole] || POLES.Direction)[0]}"></i>`;
  const acard = ({ t, p }, meta, btns) => `<div class="acard"><div class="hd" style="align-items:flex-start"><b class="t" data-a="editTask" data-k="${p.key}" data-t="${t.id}">${esc(t.titre)}</b>${t.respId ? av(t.respId, 24) : ''}</div><a class="am" href="#/projet/${p.key}">${dot(p)}${esc(p.data.nom)} · ${meta}</a><div class="chips">${btns}</div></div>`;
  const blk = (title, n, col, body, more = '') => `<section class="card hblk"><div class="hd" style="justify-content:flex-start;gap:8px"><h2 style="color:${col}">${title}</h2>${n != null ? `<span class="nb" style="background:${col}">${n}</span>` : ''}${more}</div>${body}</section>`;
  const vB = aval.slice(0, 3).map(x => acard(x, `rendue${x.t.rendu && x.t.rendu.par ? ' par ' + esc(pname(x.t.rendu.par).split(' ')[0]) : ''}${x.t.rendu && x.t.rendu.le ? ' le ' + fmtDs(x.t.rendu.le) : ''}`, `<button class="btn p sm" data-a="validerTask" data-k="${x.p.key}" data-t="${x.t.id}">Valider</button><button class="btn sm" data-a="renvoyerTask" data-k="${x.p.key}" data-t="${x.t.id}">Renvoyer</button>`)).join('') || '<p class="muted hempty">Rien à valider.</p>';
  const lB = late.slice(0, 3).map(x => acard(x, `prévue le ${fmtDs(tEnd(x.t))}`, `<button class="btn p sm" data-a="doneTask" data-k="${x.p.key}" data-t="${x.t.id}">Fait</button><button class="btn sm" data-a="reportTask" data-k="${x.p.key}" data-t="${x.t.id}">Reporter</button>`)).join('') || '<p class="muted hempty">Aucun retard.</p>';
  const wB = week.slice(0, 6).map(({ t, p }) => `<div class="row"><input type="checkbox" class="check" data-chg="toggleTask" data-k="${p.key}" data-t="${t.id}" aria-label="Terminée"${canEdit(p) ? '' : ' disabled'}><span class="t" style="cursor:pointer" data-a="editTask" data-k="${p.key}" data-t="${t.id}"><b>${esc(t.titre)}</b><small>${esc(p.data.nom)}</small></span><span class="muted" style="font-size:12.5px;font-weight:700">${tEnd(t) === today() ? 'auj.' : JOURS[parseD(tEnd(t)).getDay()].slice(0, 3) + '.'}</span></div>`).join('') || '<p class="muted hempty">Rien de prévu cette semaine.</p>';
  const gB = ag.slice(0, 5).map(e => `<a class="row rowlink" ${e.href ? `href="${e.href}"` : e.a}>${dateBox(e.date, e.late)}<span class="t"><b>${MARK[e.k]}${esc(e.t)}</b><small>${esc(e.sub)}</small></span></a>`).join('') || '<p class="muted hempty">Rien dans les 7 prochains jours.</p>';
  return shell(`
  <div class="pagehd"><div><h1>Bonjour ${esc(prenom)}</h1><p>${esc(fmtLong(today()))}</p></div><a href="#/ca" class="btn p hide-m">${ic('present', 16)}Préparer le CA</a></div>
  <div class="mcount only-mb"><button data-a="jump" data-v="h-val" style="background:#FEF0E1;color:#B54708"><b>${aval.length}</b>à valider</button><button data-a="jump" data-v="h-late" style="background:#FDECEA;color:#B42318"><b>${late.length}</b>en retard</button><button data-a="jump" data-v="h-week" style="background:#EEF0F8;color:#1C1C68"><b>${week.length}</b>cette semaine</button></div>
  <div class="slab">Ce qui m'attend</div>
  <div class="hgrid">
    <div id="h-val">${blk('À valider', aval.length, '#B54708', vB, aval.length > 3 ? `<a href="#/mes-taches" class="more">Tout voir</a>` : '')}</div>
    <div id="h-late">${blk('En retard', late.length, '#B42318', lB, late.length > 3 ? `<a href="#/taches" class="more">Tout voir</a>` : '')}</div>
    <div id="h-week">${blk('Cette semaine', week.length, '#1C1C68', wB, `<a href="#/mes-taches" class="more">Mes tâches</a>`)}</div>
    <div>${blk('Agenda · 7 jours', null, '#1C1C68', gB, `<a href="#/agenda" class="more">Agenda</a>`)}</div>
  </div>
  <div class="hd" style="justify-content:flex-start;gap:10px;flex-wrap:wrap"><span class="slab" style="margin:0">Mes projets</span>${poles.length > 1 ? `<div class="chips">${['', ...poles].map(po => `<button class="fchip${S.filt.pole === po ? ' on' : ''}" data-a="fpole" data-v="${esc(po)}">${po ? esc(po) : 'Tous'}</button>`).join('')}</div>` : ''}<a href="#/nouveau" class="btn sm hide-m" style="margin-left:auto">${ic('plus', 14)}Nouveau projet</a></div>
  ${shown.length ? `<div class="pgrid">${shown.map(projectCard).join('')}</div>` : empty(`Aucun projet pour l'instant. <a href="#/nouveau">Créer le premier projet</a>`)}`, '<b>Accueil</b>');
}

function vAgenda() {
  const c = S.cal || (S.cal = { m: today().slice(0, 7), sel: today(), f: 'tout' });
  const [y, m] = c.m.split('-').map(Number);
  const first = new Date(y, m - 1, 1), off = (first.getDay() + 6) % 7;
  const start = new Date(y, m - 1, 1 - off);
  const cells = []; for (let i = 0; i < 42; i++) { const dd = new Date(start); dd.setDate(start.getDate() + i); cells.push(isoDay(dd)); }
  while (cells.length > 35 && cells.slice(-7).every(x => x.slice(0, 7) !== c.m)) cells.splice(-7);
  const items = agendaItems(cells[0], cells[cells.length - 1], c.f);
  const byD = {}; items.forEach(e => { (byD[e.date] = byD[e.date] || []).push(e); });
  const chip = e => `<a class="ev ${e.k}${e.late ? ' lt' : ''}" style="--c:${e.col}" ${e.href ? `href="${e.href}"` : e.a} title="${esc(e.t)} · ${esc(e.sub)}">${MARK[e.k]}${esc(e.t)}</a>`;
  const grid = cells.map(dte => { const ev = byD[dte] || [], out = dte.slice(0, 7) !== c.m;
    return `<div class="cday${out ? ' out' : ''}${dte === c.sel ? ' sel' : ''}" data-a="calSel" data-v="${dte}"><span class="dn${dte === today() ? ' td' : ''}">${+dte.slice(8)}</span>${ev.slice(0, 3).map(chip).join('')}${ev.length > 3 ? `<span class="more">+${ev.length - 3}</span>` : ''}</div>`; }).join('');
  const selItems = agendaItems(c.sel, c.sel, c.f);
  const fl = [['tout', 'Tout'], ['reunions', 'Réunions'], ['jalons', 'Jalons'], ['mes', 'Mes échéances']];
  const list = agendaItems(today(), addDays(today(), 60), c.f);
  const byL = []; list.forEach(e => { const g = byL[byL.length - 1]; if (g && g[0] === e.date) g[1].push(e); else byL.push([e.date, [e]]); });
  const row = e => `<a class="row rowlink" ${e.href ? `href="${e.href}"` : e.a}><i class="pdot" style="background:${e.col};width:10px;height:10px"></i><span class="t"><b>${MARK[e.k]}${esc(e.t)}</b><small>${esc(e.sub)}</small></span></a>`;
  return shell(`
  <div class="pagehd"><div><h1>Agenda</h1><p>Réunions, jalons et échéances de tous les projets</p></div><button class="btn p" data-a="addReunion">${ic('plus', 16)}Réunion</button></div>
  <div class="hd" style="flex-wrap:wrap;gap:10px"><div class="chips" style="align-items:center"><button class="btn sm" data-a="calMove" data-v="-1" aria-label="Mois précédent">${ic('left', 16)}</button><b class="calt">${MOIS_L[m - 1]} ${y}</b><button class="btn sm" data-a="calMove" data-v="1" aria-label="Mois suivant">${ic('right', 16)}</button><button class="btn sm" data-a="calMove" data-v="0">Aujourd'hui</button></div>
    <div class="chips">${fl.map(([k, l]) => `<button class="fchip${c.f === k ? ' on' : ''}" data-a="calF" data-v="${k}">${l}</button>`).join('')}</div></div>
  <div class="agrid hide-m">
    <div class="cal"><div class="cw">${['lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.', 'dim.'].map(x => `<span>${x}</span>`).join('')}</div><div class="cg">${grid}</div></div>
    <section class="card"><h2>${esc(fmtLong(c.sel))}</h2><div>${selItems.map(row).join('') || '<p class="muted" style="margin:0">Rien ce jour-là.</p>'}</div>
      <div class="legend">${Object.entries(POLES).map(([n, v]) => `<span><i style="background:${v[0]}"></i>${esc(n)}</span>`).join('')}<span class="muted">Réunion · ◆ jalon ou échéance du projet · ☐ échéance de tâche</span></div></section>
  </div>
  <div class="only-mb">${byL.map(([dte, es]) => `<section class="card"><h2 style="font-size:15px">${esc(fmtLong(dte))}</h2><div>${es.map(row).join('')}</div></section>`).join('') || empty('Rien dans les deux prochains mois.')}</div>`, '<b>Agenda</b>');
}

function vCA() {
  const ps = activeProjects().filter(p => p.data.inclureCA !== false);
  if (!ps.length) return shell(empty('Aucun projet à présenter. <a href="#/">Retour à l\'accueil</a>'), '<b>Mode CA</b>');
  S.caI = Math.max(0, Math.min(ps.length - 1, S.caI || 0));
  const p = ps[S.caI], d = p.data, pr = progress(d), cd = countdown(d), f = phases(d);
  const late = tasksOf(d).filter(isLate).length;
  const F = d.financements || [], ok = F.filter(x => x.statut === 'accorde' || x.statut === 'verse').reduce((a, x) => a + (Number(x.montant) || 0), 0), vis = Number(d.financementsVises) || 0;
  const nr = (d.reunions || []).filter(r => r.date >= today()).sort((a, b) => a.date.localeCompare(b.date))[0];
  const le = lastEnd(d), marge = d.cible && le ? days(le, d.cible) : null;
  const lines = t => (t || '').split(/\n+/).map(x => x.replace(/^[-•·*]\s*/, '').trim()).filter(Boolean);
  const fm = lines(d.faitsMarquants), pa = lines(d.pointsAttention);
  const kp = (v, l, c) => `<div class="kp"><b style="${c ? 'color:' + c : ''}">${v}</b><span>${l}</span></div>`;
  return `<div class="camode">
    <div class="cahd"><img src="logo.png" alt="Logo ASSDCA"><span>Conseil d'administration · projet ${S.caI + 1} sur ${ps.length}</span><span class="cab"><button data-a="caFull">Plein écran</button><a href="#/synthese">Synthèse PDF</a><a href="#/">Quitter</a></span></div>
    <div class="catitle"><div><div class="chips">${poleChip(d.pole)}${meteoChip(d.meteo)}</div><h1>${esc(d.nom)}</h1><p>${d.piloteId ? 'Pilote : ' + esc(pname(d.piloteId)) : 'Pilote à désigner'}${d.cible ? ' · ' + esc(d.libelleCible || 'échéance') + ' le ' + esc(fmtLong(d.cible)) : ''}</p></div>${cd ? `<div class="cacd"><b>${cd}</b>${marge != null ? `<span>${marge < 0 ? `${-marge} j de dépassement prévu` : `marge ${marge} jour${marge > 1 ? 's' : ''}`}</span>` : ''}</div>` : ''}</div>
    ${f.lots.length ? `<div class="cafz">${f.lots.map(l => `<div class="${f.done.has(l.id) ? 'done' : l.id === f.cur ? 'cur' : ''}"><i></i><span>${esc(l.nom)}</span></div>`).join('')}</div>` : ''}
    <div class="cakp">${kp(`${pr.done} / ${pr.total}`, 'tâches réalisées')}${kp(late, late > 1 ? 'tâches en retard' : 'tâche en retard', late ? '#FCA5A5' : '')}${kp(eur(ok), vis ? 'obtenus sur ' + eur(vis) : 'financements obtenus')}${kp(nr ? esc(fmtDs(nr.date)) : '—', nr ? 'prochaine réunion · ' + esc(nr.titre || nr.type) : 'aucune réunion prévue')}</div>
    <div class="catx"><section><h3 style="color:#2EC4B6">FAITS MARQUANTS</h3>${fm.length ? `<ul>${fm.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : '<p>À compléter dans le point pour le CA.</p>'}</section><section><h3 style="color:#FCA5A5">POINTS D'ATTENTION</h3>${pa.length ? `<ul>${pa.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : '<p>Aucun point signalé.</p>'}</section></div>
    <div class="canav"><button data-a="caGo" data-v="-1" aria-label="Projet précédent"${S.caI ? '' : ' disabled'}>${ic('left', 22)}</button><span class="dots">${ps.map((x, i) => `<i class="${i === S.caI ? 'on' : ''}" data-a="caGo" data-v="${i - S.caI}"></i>`).join('')}</span><span class="nx">${ps[S.caI + 1] ? 'Suivant : ' + esc(ps[S.caI + 1].data.nom) : 'Dernier projet'}</span><button class="go" data-a="caGo" data-v="1" aria-label="Projet suivant"${S.caI < ps.length - 1 ? '' : ' disabled'}>${ic('right', 22)}</button></div>
  </div>`;
}

function vProjets() {
  const groups = Object.entries(PSTATUT).map(([s, l]) => [l, allProjects().filter(p => (p.data.statut || 'actif') === s)]).filter(g => g[1].length);
  return shell(`<div class="pagehd"><div><h1>Projets</h1><p>${S.projects.size} projet${S.projects.size > 1 ? 's' : ''} au total</p></div><a href="#/nouveau" class="btn p">${ic('plus', 16)}Nouveau projet</a></div>
  ${groups.map(([l, ps]) => `<section style="display:flex;flex-direction:column;gap:12px"><h2 style="font-size:17px">${l} · ${ps.length}</h2><div class="grid3">${ps.map(projectCard).join('')}</div></section>`).join('') || empty('Aucun projet pour l\'instant. <a href="#/nouveau">Créer le premier projet</a>')}`, '<b>Projets</b>');
}

function taskRow(t, p, showProj) {
  const lot = (p.data.lots || []).find(l => l.id === t.lotId);
  const ro = !canEdit(p);
  return `<div class="row"><input type="checkbox" class="check" data-chg="toggleTask" data-k="${p.key}" data-t="${t.id}"${t.statut === 'termine' ? ' checked' : ''}${ro ? ' disabled' : ''} aria-label="Terminée">
    <span class="t" style="cursor:pointer" data-a="editTask" data-k="${p.key}" data-t="${t.id}"><b style="${t.statut === 'termine' ? 'text-decoration:line-through;color:#475467' : ''}">${esc(t.titre)}</b><small>${[showProj ? p.data.nom : '', lot ? lot.nom : '', t.statut !== 'afaire' && t.statut !== 'termine' ? STATUTS[t.statut] : '', t.bloque ? 'bloquée par : ' + t.bloque : '', (t.checklist || []).length ? `${t.checklist.filter(c => c.fait).length}/${t.checklist.length} étapes` : ''].filter(Boolean).map(esc).join(' · ')}</small></span>
    ${t.respId ? av(t.respId, 26) : ''}<span style="font-size:13px;min-width:74px;text-align:right" class="${isLate(t) ? 'late' : 'muted'}">${fmtD(t.echeance)}</span></div>`;
}

function vMesTaches() {
  const mine = allTasks(t => t.respId === S.meId);
  const open = mine.filter(x => x.t.statut !== 'termine');
  const wk = addDays(today(), 7);
  const groups = [
    ['En retard', open.filter(x => isLate(x.t))],
    ['Cette semaine', open.filter(x => x.t.echeance && x.t.echeance >= today() && x.t.echeance <= wk)],
    ['Plus tard', open.filter(x => x.t.echeance && x.t.echeance > wk)],
    ['Sans échéance', open.filter(x => !x.t.echeance)],
    ['Terminées ces 14 derniers jours', mine.filter(x => x.t.statut === 'termine' && x.t.termineLe && x.t.termineLe >= addDays(today(), -14))]
  ].filter(g => g[1].length);
  return shell(`<div class="pagehd"><div><h1>Mes tâches</h1><p>${open.length} tâche${open.length > 1 ? 's' : ''} à réaliser</p></div><div class="chips"><button class="btn" data-a="syncCal">${ic('cal', 16)}${DEMO ? 'Télécharger pour Outlook (.ics)' : 'Mettre dans mon Outlook'}</button><button class="btn p" data-a="quickTask">${ic('plus', 16)}Nouvelle tâche</button></div></div>
  ${groups.map(([l, xs]) => `<section class="card"><div class="hd"><h2>${l} · ${xs.length}</h2></div><div>${xs.sort((a, b) => (a.t.echeance || '9').localeCompare(b.t.echeance || '9')).map(x => taskRow(x.t, x.p, true)).join('')}</div></section>`).join('') || empty('Aucune tâche ne vous est attribuée. Bravo, ou ajoutez-en une avec le bouton ci-dessus.')}`, '<b>Mes tâches</b>');
}

function vTaches() {
  const f = S.filt;
  const xs = allTasks((t, p) => (!f.tProj || p.key === f.tProj) && (!f.tResp || (f.tResp === 'moi' ? t.respId === S.meId : t.respId === f.tResp))
    && (!f.tEch || (f.tEch === 'retard' ? isLate(t) : f.tEch === '30' ? (t.echeance && t.echeance <= addDays(today(), 30) && t.statut !== 'termine') : f.tEch === 'ca' ? (S.ann.reglages.prochainCA && t.echeance && t.echeance <= S.ann.reglages.prochainCA && t.statut !== 'termine') : true)));
  const cols = Object.entries(STATUTS).map(([s, l]) => {
    let items = xs.filter(x => (x.t.statut || 'afaire') === s).sort((a, b) => (a.t.echeance || '9').localeCompare(b.t.echeance || '9'));
    const more = s === 'termine' && items.length > 8 ? items.length - 8 : 0;
    if (more) items = items.sort((a, b) => (b.t.termineLe || '').localeCompare(a.t.termineLe || '')).slice(0, 8);
    return `<section class="kcol" data-drop="${s}"><h3>${l} · ${xs.filter(x => (x.t.statut || 'afaire') === s).length}</h3>
    ${items.map(({ t, p }) => `<div class="kc${s === 'termine' ? ' isdone' : ''}" draggable="${canEdit(p)}" data-drag="${p.key}|${t.id}" data-a="editTask" data-k="${p.key}" data-t="${t.id}"><b>${esc(t.titre)}</b>${(t.checklist || []).length ? `<span style="font-size:12px;color:#475467">${ic('check', 12)} ${t.checklist.filter(c => c.fait).length}/${t.checklist.length} étapes</span>` : ''}<span class="muted">${esc(p.data.nom)}</span><div class="ln"><span>${esc(pname(t.respId) || 'Non attribuée')}</span><span class="${isLate(t) ? 'late' : ''}">${fmtDs(t.echeance)}${isLate(t) ? ' · en retard' : ''}</span></div>${t.bloque ? `<span style="color:#93370D;font-size:12px">Bloquée par : ${esc(t.bloque)}</span>` : ''}</div>`).join('')}
    ${more ? `<span class="muted" style="font-size:12.5px;padding:0 4px">et ${more} autres</span>` : ''}
    ${s === 'afaire' ? '<button class="btn ghost" data-a="quickTask">+ Ajouter une tâche</button>' : ''}</section>`;
  }).join('');
  return shell(`<div class="pagehd"><div><h1>Toutes les tâches</h1><p>Tous projets confondus · ${allTasks(isLate).length} en retard</p></div></div>
  <div class="chips" style="align-items:center">
    <label class="muted" style="display:flex;gap:6px;align-items:center">Projet <select class="fsel" data-f="tProj" style="min-height:38px;border:1px solid #D0D5DD;border-radius:10px;padding:0 8px">${opts([['', 'Tous'], ...activeProjects().map(p => [p.key, p.data.nom])], f.tProj)}</select></label>
    <label class="muted" style="display:flex;gap:6px;align-items:center">Responsable <select class="fsel" data-f="tResp" style="min-height:38px;border:1px solid #D0D5DD;border-radius:10px;padding:0 8px">${opts([['', 'Tout le monde'], ['moi', 'Mes tâches'], ...persons().map(p => [p.id, p.nom])], f.tResp)}</select></label>
    <label class="muted" style="display:flex;gap:6px;align-items:center">Échéance <select class="fsel" data-f="tEch" style="min-height:38px;border:1px solid #D0D5DD;border-radius:10px;padding:0 8px">${opts([['', 'Toutes'], ['retard', 'En retard'], ['30', 'Sous 30 jours']], f.tEch)}</select></label>
  </div>
  <div class="kanban">${cols}</div>
  <p class="muted hide-m" style="margin:0;font-size:12.5px">Astuce : faites glisser une carte d'une colonne à l'autre pour changer son statut.</p>`, '<b>Toutes les tâches</b>');
}

function vReunions() {
  const all = [];
  activeProjects().forEach(p => (p.data.reunions || []).forEach(r => all.push({ r, p })));
  const up = all.filter(x => x.r.date >= today()).sort((a, b) => (a.r.date + (a.r.heure || '')).localeCompare(b.r.date + (b.r.heure || '')));
  const past = all.filter(x => x.r.date < today()).sort((a, b) => b.r.date.localeCompare(a.r.date)).slice(0, 30);
  const row = ({ r, p }) => `<a class="row rowlink" href="#/projet/${p.key}/reunions/${r.id}">${dateBox(r.date)}<span class="t"><b>${esc(r.titre || r.type)}</b><small>${esc(p.data.nom)}${r.heure ? ' · ' + esc(r.heure.replace(':', ' h ')) : ''}${r.lieu ? ' · ' + esc(r.lieu) : ''}</small></span>${r.date < today() ? `<span class="muted" style="font-size:12.5px">${r.pointsAbordes ? 'compte rendu saisi' : 'sans compte rendu'}</span>` : ''}</a>`;
  return shell(`<div class="pagehd"><div><h1>Réunions</h1><p>Toutes les réunions des projets en cours</p></div>${activeProjects().length ? `<button class="btn p" data-a="newReunionGlobal">${ic('plus', 16)}Nouvelle réunion</button>` : ''}</div>
  <section class="card"><div class="hd"><h2>À venir · ${up.length}</h2></div><div>${up.map(row).join('') || empty('Aucune réunion à venir.')}</div></section>
  <section class="card"><div class="hd"><h2>Passées</h2></div><div>${past.map(row).join('') || empty('Aucune réunion passée.')}</div></section>`, '<b>Réunions</b>');
}

function vPersonnes() {
  const sel = S.route.sel ? person(S.route.sel) : person(S.meId);
  const aff = pid => activeProjects().filter(p => p.data.piloteId === pid || (p.data.equipe || []).some(m => m.personId === pid));
  const open = pid => allTasks(t => t.respId === pid && t.statut !== 'termine');
  const rows = persons().slice().sort((a, b) => a.nom.localeCompare(b.nom, 'fr')).map(p => {
    const o = open(p.id), l = o.filter(x => isLate(x.t)).length;
    return `<tr class="click" data-a="openPerson" data-id="${p.id}"><td><span style="display:flex;align-items:center;gap:10px">${av(p.id, 30)}<b>${esc(p.nom)}</b></span></td><td>${esc(p.statut || '')}</td><td>${esc(p.fonction || '')}</td><td>${aff(p.id).length}</td><td>${o.length}${l ? ` · <span class="late">${l} en retard</span>` : ''}</td></tr>`;
  }).join('');
  const detail = sel ? `<section class="card"><div style="display:flex;gap:12px;align-items:center">${av(sel.id, 46)}<div style="flex:1"><h2 style="font-size:17px">${esc(sel.nom)}</h2><span class="muted">${esc([sel.fonction, sel.statut].filter(Boolean).join(' · '))}</span></div><div class="chips">${sel.id !== S.meId ? inviteBtn(sel.email, sel.nom, false) : ''}<button class="btn sm" data-a="editPerson" data-id="${sel.id}">${ic('edit', 14)}Modifier</button></div></div>
    <div style="font-size:13px;display:flex;flex-direction:column;gap:4px">${sel.email ? `<a href="mailto:${esc(sel.email)}">${esc(sel.email)}</a>` : ''}</div>
    <b style="color:#1C1C68">Affecté à</b>${aff(sel.id).map(p => `<a href="#/projet/${p.key}" style="display:flex;justify-content:space-between;font-size:13.5px;text-decoration:none"><span>${esc(p.data.nom)}</span><span class="muted">${p.data.piloteId === sel.id ? 'pilote' : esc(((p.data.equipe || []).find(m => m.personId === sel.id) || {}).role || 'membre')}</span></a>`).join('') || '<span class="muted">Aucun projet.</span>'}
    <b style="color:#1C1C68">Tâches ouvertes</b><div>${open(sel.id).slice(0, 8).map(x => taskRow(x.t, x.p, true)).join('') || '<span class="muted">Aucune.</span>'}</div></section>` : '';
  return shell(`<div class="pagehd"><div><h1>Personnes</h1><p>Annuaire commun à tous les projets</p></div><div class="chips">${isAdm() ? `<a href="#/parametres" class="btn">${ic('settings', 16)}Gérer les accès</a>` : ''}<button class="btn p" data-a="newPerson">${ic('plus', 16)}Ajouter à l'annuaire</button></div></div>
  <section class="card flush"><div class="scroll"><table class="t"><thead><tr><th>Nom</th><th>Statut</th><th>Fonction</th><th>Projets</th><th>Tâches ouvertes</th></tr></thead><tbody>${rows}</tbody></table></div></section>`, '<b>Personnes</b>');
}

function linkProjectForm(pid) {
  const pe = person(pid);
  const dispo = activeProjects().filter(p => p.data.piloteId !== pid && !(p.data.equipe || []).some(m => m.personId === pid));
  if (!dispo.length) { toast(`${pe.nom} est déjà rattaché(e) à tous les projets en cours.`, true); return; }
  openForm({
    title: `Rattacher ${pe.nom} à un projet`,
    fields: [
      { n: 'key', l: 'Projet', t: 'select', o: dispo.map(p => [p.key, p.data.nom]), full: true },
      { n: 'role', l: 'Rôle dans le projet', ph: 'Contributeur, référent…' },
      { n: 'droit', l: 'Droit sur le projet', t: 'select', o: [['write', 'Modification'], ['read', 'Lecture']] },
      { n: 'notify', l: 'Envoyer aussi l\'e-mail automatique de SharePoint', t: 'checkbox', full: true, def: false }
    ],
    submit: 'Rattacher',
    onSubmit: v => act(async () => {
      if (!canEdit(S.projects.get(v.key))) throw { msg: `${S.projects.get(v.key).data.verrou.nom} modifie ce projet. Réessayez dans quelques minutes.` };
      await mutateProject(v.key, x => { x.equipe = x.equipe || []; x.equipe.push({ personId: pid, role: v.role, droit: v.droit }); }, `a ajouté ${pe.nom} à l'équipe`);
      await releaseLock(v.key);
      const r = await shareProject(v.key, pid, v.droit, v.notify);
      toast('Projet rattaché.' + shareMsg(r, pe.nom), r !== 'ok');
      if (r === 'ok' && pe.email && pid !== S.meId) setTimeout(() => offerInvite(pe.email, pe.nom, false), 50);
    })
  });
}

function vPersonne() {
  const pe = person(S.route.id);
  if (!pe) return shell(empty('Personne introuvable. <a href="#/personnes">Retour à l\'annuaire</a>'), '<a href="#/personnes">Personnes</a>');
  const me = pe.id === S.meId;
  const projs = activeProjects().map(p => {
    const d = p.data;
    if (d.piloteId === pe.id) return { p, role: 'Pilote', droit: 'write', pilote: true };
    const m = (d.equipe || []).find(x => x.personId === pe.id);
    return m ? { p, role: m.role || 'Membre', droit: m.droit || 'write' } : null;
  }).filter(Boolean);
  const tasks = allTasks(t => t.respId === pe.id);
  const open = tasks.filter(x => x.t.statut !== 'termine').sort((a, b) => (a.t.echeance || '9').localeCompare(b.t.echeance || '9'));
  const late = open.filter(x => isLate(x.t)).length;
  const done = tasks.filter(x => x.t.statut === 'termine').length;
  const reus = [];
  activeProjects().forEach(p => (p.data.reunions || []).forEach(r => { if (r.date >= today() && (r.participants || []).includes(pe.id)) reus.push({ r, p }); }));
  reus.sort((a, b) => a.r.date.localeCompare(b.r.date));
  const lim = addDays(today(), 7);
  const soon = open.filter(x => x.t.echeance && x.t.echeance <= lim);
  const soonR = reus.filter(x => x.r.date <= lim);
  const col = POLES[pe.pole] ? POLES[pe.pole][0] : '#1C1C68';
  const info = (l, v) => v ? `<div style="display:flex;flex-direction:column;gap:2px"><span class="muted" style="font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.5px">${l}</span><span style="white-space:pre-line">${v}</span></div>` : '';
  return shell(`
  <section class="phead"><div class="in">
    <div style="display:flex;gap:18px;align-items:center;flex:1 1 420px;min-width:0">
      ${av(pe.id, 76, col)}
      <div style="display:flex;flex-direction:column;gap:6px;min-width:0">
        <div class="chips">${pe.pole ? poleChip(pe.pole) : ''}${pe.statut ? `<span class="chip" style="background:#F2F4F7;color:#344054">${esc(pe.statut)}</span>` : ''}</div>
        <h1 style="text-transform:none">${esc(pe.nom)}${me ? ' <span class="muted" style="font-size:16px;font-weight:600">(vous)</span>' : ''}</h1>
        ${pe.fonction ? `<p>${esc(pe.fonction)}</p>` : ''}
      </div>
    </div>
    <div class="chips pacts" style="align-self:flex-start">${!me && pe.email ? `<a class="btn" href="https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(pe.email)}" target="_blank" rel="noopener">${ic('chat', 15)}<span class="lbl">Discuter sur Teams</span><span class="sl">Teams</span></a><a class="btn" href="https://teams.microsoft.com/l/call/0/0?users=${encodeURIComponent(pe.email)}" target="_blank" rel="noopener">${ic('phone', 15)}<span class="lbl">Appeler sur Teams</span><span class="sl">Appeler</span></a><a class="btn" href="https://outlook.office.com/calendar/deeplink/compose?to=${encodeURIComponent(pe.email)}&subject=${encodeURIComponent('Réunion ASSDCA')}" target="_blank" rel="noopener">${ic('cal', 15)}<span class="lbl">Planifier une réunion</span><span class="sl">Réunion</span></a>` : ''}${!me ? inviteBtn(pe.email, pe.nom, false, '<span class="lbl">Envoyer l\'invitation</span><span class="sl">Inviter</span>').replace('btn sm', 'btn') : ''}<button class="btn" data-a="editPerson" data-id="${pe.id}">${ic('edit', 15)}<span class="lbl">Modifier la fiche</span><span class="sl">Modifier</span></button></div>
  </div></section>
  <div class="grid4">
    ${kpi('layers', projs.length, projs.length > 1 ? 'projets' : 'projet')}
    ${kpi('check', open.length, 'tâches en cours')}
    ${kpi('alert', late, late > 1 ? 'tâches en retard' : 'tâche en retard', late ? '#B42318' : '#067647', late ? '#FDECEA' : '#E3F4EA')}
    ${kpi('sun', done, 'tâches terminées', '#067647', '#E3F4EA')}
  </div>
  <section class="card" style="outline:2px solid ${soon.some(x => isLate(x.t)) ? '#B42318' : '#1C1C68'};outline-offset:-2px">
    <div class="hd"><h2>Prochaines échéances · 7 jours</h2><span class="muted" style="font-size:13px">${soon.length} tâche${soon.length > 1 ? 's' : ''}${soonR.length ? ` · ${soonR.length} réunion${soonR.length > 1 ? 's' : ''}` : ''}</span></div>
    <div>${soon.map(x => `<div class="row">${dateBox(x.t.echeance, isLate(x.t))}<span class="t" style="cursor:pointer" data-a="editTask" data-k="${x.p.key}" data-t="${x.t.id}"><b>${esc(x.t.titre)}</b><small>${esc(x.p.data.nom)}${isLate(x.t) ? ' · <span class="late">en retard</span>' : ''}</small></span><input type="checkbox" class="check" data-chg="toggleTask" data-k="${x.p.key}" data-t="${x.t.id}"${canEdit(x.p) ? '' : ' disabled'} aria-label="Terminée"></div>`).join('')}${soonR.map(({ r, p }) => `<a class="row rowlink" href="#/projet/${p.key}/reunions/${r.id}">${dateBox(r.date)}<span class="t"><b>${esc(r.titre || r.type)}${r.heure ? ' · ' + esc(r.heure.replace(':', ' h ')) : ''}</b><small>Réunion · ${esc(p.data.nom)}</small></span></a>`).join('') || (soon.length ? '' : '<span class="muted">Rien à rendre ni réunion dans les 7 prochains jours.</span>')}</div>
  </section>
  <div class="cols">
    <div class="l">
      <section class="card flush"><div class="hd" style="padding:18px 20px 6px"><h2>Projets rattachés</h2><button class="btn p sm" data-a="linkProject" data-id="${pe.id}">${ic('plus', 15)}Rattacher à un projet</button></div>
        ${projs.length ? `<div class="scroll"><table class="t"><thead><tr><th>Projet</th><th>Rôle</th><th>Droit</th><th>Tâches</th><th></th></tr></thead><tbody>${projs.map(({ p, role, droit, pilote }) => {
          const ts = tasksOf(p.data).filter(t => t.respId === pe.id && t.statut !== 'termine');
          return `<tr><td><a href="#/projet/${p.key}" style="text-decoration:none;display:flex;flex-direction:column;gap:4px"><b>${esc(p.data.nom)}</b><span>${poleChip(p.data.pole)}</span></a></td><td>${esc(role)}</td><td>${droit === 'read' ? 'Lecture' : 'Modification'}</td><td>${ts.length}${ts.some(isLate) ? ' · <span class="late">en retard</span>' : ''}</td><td style="text-align:right">${pilote ? '<span class="muted" style="font-size:12.5px">changer dans le projet</span>' : `<button class="btn sm d" data-a="unlinkProject" data-k="${p.key}" data-id="${pe.id}">Retirer</button>`}</td></tr>`;
        }).join('')}</tbody></table></div>` : `<div style="padding:0 20px 20px">${empty('Rattaché(e) à aucun projet pour l\'instant.')}</div>`}
      </section>
      <section class="card"><div class="hd"><h2>Tâches en cours · ${open.length}</h2></div><div>${open.map(x => taskRow(x.t, x.p, true)).join('') || empty('Aucune tâche en cours.')}</div></section>
    </div>
    <div class="r">
      <section class="card"><h2>Coordonnées</h2>
        ${info('E-mail', pe.email ? `<a href="mailto:${esc(pe.email)}">${esc(pe.email)}</a>` : '')}
        ${!pe.email ? '<span class="muted">Aucun e-mail renseigné.</span>' : ''}
      </section>
      ${pe.notes ? `<section class="card"><h2>Notes</h2><span style="white-space:pre-line">${esc(pe.notes)}</span></section>` : ''}
      <section class="card"><h2>Prochaines réunions</h2><div>${reus.slice(0, 5).map(({ r, p }) => `<a class="row rowlink" href="#/projet/${p.key}/reunions/${r.id}">${dateBox(r.date)}<span class="t"><b>${esc(r.titre || r.type)}</b><small>${esc(p.data.nom)}</small></span></a>`).join('') || '<span class="muted">Aucune réunion prévue.</span>'}</div></section>
    </div>
  </div>`, `<a href="#/personnes">Personnes</a> › <b>${esc(pe.nom)}</b>`);
}

function vNouveau() {
  const fields = projectFields({ piloteId: S.meId });
  return shell(`<div class="pagehd"><div><h1 style="text-transform:uppercase">Nouveau projet</h1><p>Un dossier est créé automatiquement dans SharePoint, avec ses sous-dossiers de documents.</p></div></div>
  <form class="card" id="newp" novalidate>
    <div class="form">${fields.map(x => {
      if (x.t === 'textarea') return `<label class="full">${x.l}<textarea name="${x.n}" rows="2"></textarea></label>`;
      if (x.t === 'select') return `<label>${x.l}<select name="${x.n}">${x.html || opts(x.o, '')}</select></label>`;
      if (x.t === 'checkbox') return `<label class="cb full"><input type="checkbox" class="check" name="${x.n}" checked>${x.l}</label>`;
      return `<label${x.full ? ' class="full"' : ''}>${x.l}<input type="${x.t || 'text'}" name="${x.n}" placeholder="${esc(x.ph || '')}"${x.n === 'debut' ? ` value="${today()}"` : ''}></label>`;
    }).join('')}
    <label class="full">Lots de travail : partir d'un modèle<select name="modele">${opts(Object.keys(MODELES).map(m => [m, m]), '')}</select></label>
    <label class="full">Lots (un par ligne, modifiables ensuite)<textarea name="lots" rows="6">${MODELES[Object.keys(MODELES)[0]].join('\n')}</textarea></label></div>
    <div class="dlg-acts" style="display:flex;justify-content:flex-end;gap:10px"><a href="#/" class="btn">Annuler</a><button class="btn p" type="submit">Créer le projet</button></div>
  </form>`, '<a href="#/">Tableau de bord</a> › <b>Nouveau projet</b>');
}

async function createProject(form) {
  const v = {};
  [...form.elements].forEach(el => { if (el.name) v[el.name] = el.type === 'checkbox' ? el.checked : el.type === 'number' ? (el.value === '' ? '' : Number(el.value)) : el.value.trim(); });
  if (!v.nom) { toast('Le nom du projet est obligatoire.', true); form.elements.nom.focus(); return; }
  const year = (v.debut || today()).slice(0, 4);
  const n = [...S.projects.values()].filter(p => (p.data.ref || '').startsWith(year + '-')).length + 1;
  const lots = v.lots.split('\n').map(s => s.trim()).filter(Boolean).map(nom => ({ id: uid(), nom, debut: v.debut || '', fin: v.cible || '' }));
  const data = {
    id: uid(), ref: `${year}-${String(n).padStart(3, '0')}`, nom: v.nom, description: v.description, pole: v.pole, piloteId: v.piloteId, axe: v.axe,
    debut: v.debut, cible: v.cible, libelleCible: v.libelleCible, financementsVises: v.financementsVises, budgetDepenses: v.budgetDepenses, inclureCA: v.inclureCA,
    statut: 'actif', meteo: 'ok', faitsMarquants: '', pointsAttention: '', depensesEngagees: '', lots, taches: [], reunions: [], jalons: [], financements: [], partenaires: [],
    equipe: [], historique: [{ q: new Date().toISOString(), par: S.user.nom, action: 'a créé le projet' }], creeLe: today(), creePar: S.user.nom, verrou: null
  };
  try { guardCheck(null, data); } catch (e) { toast(e.msg, true); return; }
  form.querySelector('button[type=submit]').disabled = true;
  try {
    const { key, etag } = await store.createProject(data);
    S.projects.set(key, { key, data, etag });
    try { await mutateAnn(a => { a.index = [...new Set([...(a.index || []), key])]; }); } catch (e) { /* index mis à jour plus tard */ }
    if (data.piloteId && data.piloteId !== S.meId) await shareProject(key, data.piloteId, 'write', true);
    toast('Projet créé'); go(`#/projet/${key}`);
  } catch (e) { console.error(e); toast(e.code === 403 ? 'Seuls les administrateurs (accès à tous les projets) peuvent créer un projet.' : (e.msg || 'Création impossible.'), true); form.querySelector('button[type=submit]').disabled = false; }
}

/* ---------- Projet ---------- */
function newsBanner(p) {
  const since = S.prevSeen[p.key];
  if (!since || S.newsHidden === p.key) return '';
  const items = (p.data.historique || []).filter(h => h.q > since && h.par !== S.user.nom);
  if (!items.length) return '';
  const q = new Date(since);
  return `<section class="card" style="background:#EEF0F8;gap:10px"><div class="hd"><h2 style="font-size:16px">Nouveau depuis votre dernière visite · ${items.length}</h2><button class="btn sm" data-a="hideNews">Masquer</button></div>
    <span class="muted" style="font-size:12.5px">Dernière visite le ${pad(q.getDate())}/${pad(q.getMonth() + 1)} à ${pad(q.getHours())}:${pad(q.getMinutes())}</span>
    ${items.slice(0, 8).map(x => { const d = new Date(x.q); return `<div style="display:flex;gap:10px;font-size:13.5px">${av(x.par, 26, '#fff', '#1C1C68')}<span><b>${esc(x.par)}</b> ${esc(x.action)} <span class="muted" style="font-size:12px">· ${pad(d.getDate())}/${pad(d.getMonth() + 1)} ${pad(d.getHours())}:${pad(d.getMinutes())}</span></span></div>`; }).join('')}${items.length > 8 ? `<a href="#/projet/${p.key}/historique" style="font-size:13px">Voir les ${items.length - 8} autres</a>` : ''}</section>`;
}

function pHeader(p, tab) {
  const d = p.data, cd = countdown(d), pr = progress(d), ro = !canEdit(p);
  const tabs = [['bord', 'Tableau de bord'], ['planning', 'Rétroplanning'], ['taches', 'Tâches'], ['reunions', 'Réunions'], ['documents', 'Documents'], ['equipe', 'Équipe'], ['finances', 'Finances'], ['partenaires', 'Partenaires'], ['historique', 'Historique']];
  const full = true;
  const lots = (d.lots || []).map(l => { const t = tasksOf(d).filter(x => x.lotId === l.id); const dn = t.filter(x => x.statut === 'termine').length; return `<div class="lot" ${ro ? '' : `data-a="editLot" data-id="${l.id}" style="cursor:pointer"`}><div><span style="font-weight:600">${esc(l.nom)}</span><span class="muted">${dn}/${t.length}</span></div>${bar(t.length ? Math.round(dn * 100 / t.length) : 0, (POLES[d.pole] || POLES.Direction)[0])}</div>`; }).join('');
  return `${lockedByOther(d) ? `<div class="lock" role="status"><span style="display:flex;align-items:center;gap:10px">${ic('alert', 18)}<span><b>${esc(d.verrou.nom)} modifie ce projet.</b> Vous êtes en lecture seule jusqu'à la fin de sa modification.</span></span><button class="btn sm" data-a="refreshP">${ic('refresh', 14)}Actualiser</button></div>` : ''}
  <section class="phead">
    <div class="in">
      <div class="tl">
        <div class="chips">${poleChip(d.pole)}${meteoChip(d.meteo)}${(d.statut || 'actif') !== 'actif' ? `<span class="chip" style="background:#F2F4F7;color:#344054">${PSTATUT[d.statut]}</span>` : ''}<span class="chip" style="background:#F2F4F7;color:#475467">${esc(d.ref || '')}</span></div>
        <h1>${esc(d.nom)}</h1>
        ${full && d.description ? `<p>${esc(d.description)}</p>` : ''}
        <div class="meta"><span style="display:flex;align-items:center;gap:8px">${d.piloteId ? av(d.piloteId, 26) + `<span><b style="color:#101828">${esc(pname(d.piloteId))}</b> · pilote</span>` : 'Pilote à désigner'}</span>${d.debut || d.cible ? `<span style="display:flex;align-items:center;gap:6px">${ic('cal', 15)}${fmtD(d.debut)} → ${fmtD(d.cible)}</span>` : ''}${d.axe ? `<span>CAP 2031 · ${esc(d.axe)}</span>` : ''}</div>
      </div>
      <div class="pprog"><div class="hd" style="font-size:13px"><span class="muted">Avancement</span><b>${pr.done} / ${pr.total}</b></div>${bar(pr.pct, '#0F766E')}<span class="muted" style="font-size:12px">${pr.pct} % des tâches faites${(d.lots || []).length ? ' · ' + (d.lots || []).length + ' phases' : ''}</span></div>
      ${cd && (d.statut || 'actif') === 'actif' ? `<div class="count"><b>${cd}</b><span>${esc(d.libelleCible || 'avant l\'échéance')}<br>le ${esc(fmtLong(d.cible).replace(/^\S+ /, ''))}</span></div>` : ''}
    </div>
    <div class="pfz">${frise(d)}</div>
    <div class="pacts2">${ro ? '' : `<button class="btn p sm" data-a="newTask">${ic('plus', 14)}Tâche</button><button class="btn sm" data-a="newReunion">${ic('plus', 14)}Réunion</button><button class="btn sm" data-a="upload">${ic('plus', 14)}Document</button>`}<a class="btn sm" href="#/projet/${p.key}/synthese">${ic('grid', 14)}Point CA</a>${ro ? '' : `<button class="btn sm" data-a="editProject">${ic('edit', 14)}Modifier</button>${(d.statut || 'actif') === 'actif' ? `<button class="btn sm" data-a="closeProject">${ic('check', 14)}Clôturer</button>` : ''}`}${(() => { const le = lastEnd(d), m = d.cible && le ? days(le, d.cible) : null; return m != null && m < 8 ? `<span class="alertb pal" style="${m < 0 ? 'background:#FDECEA;color:#B42318' : ''}">${ic('alert', 14)}${m < 0 ? `Fin prévue ${-m} j après la date cible` : `Marge avant la date cible : ${m} j`}</span>` : ''; })()}</div>
  </section>`;
}

function tBord(p) {
  const d = p.data, pr = progress(d), ro = !canEdit(p);
  const late = tasksOf(d).filter(isLate).length;
  const fin = (d.financements || []).filter(f => f.statut === 'accorde' || f.statut === 'verse').reduce((s, f) => s + (Number(f.montant) || 0), 0);
  const vis = Number(d.financementsVises) || 0;
  const nextR = (d.reunions || []).filter(r => r.date >= today()).sort(byDate('date'))[0];
  const next = tasksOf(d).filter(t => t.statut !== 'termine').sort((a, b) => (a.echeance || '9').localeCompare(b.echeance || '9')).slice(0, 6);
  const reus = (d.reunions || []).slice().sort((a, b) => b.date.localeCompare(a.date)).slice(0, 4);
  const team = [d.piloteId ? { personId: d.piloteId, role: 'pilote' } : null, ...(d.equipe || []).filter(m => m.personId !== d.piloteId)].filter(Boolean);
  const docs = S.docs[p.key];
  if (!docs) loadDocs(p.key);
  const ca = '';
  return `<div class="grid4">
    ${kpi('check', `${pr.done}/${pr.total}`, 'tâches faites', '#1C1C68', '#E8E8F3', pr.pct)}
    ${kpi('alert', late, late > 1 ? 'tâches en retard' : 'tâche en retard', late ? '#B42318' : '#067647', late ? '#FDECEA' : '#E3F4EA')}
    ${kpi('layers', eur(fin), vis ? `financés sur ${eur(vis)} visés` : 'financements obtenus', '#0F766E', '#E0F2F1', vis ? Math.min(100, Math.round(fin * 100 / vis)) : null)}
    ${kpi('cal', nextR ? fmtDs(nextR.date) : '—', nextR ? 'prochaine réunion · ' + esc(nextR.titre || nextR.type) : 'aucune réunion prévue')}
  </div>
  <div class="cols">
    <div class="l">
      <section class="card"><div class="hd"><h2>Prochaines tâches</h2>${ro ? '' : `<button class="btn p sm" data-a="newTask">${ic('plus', 15)}Tâche</button>`}</div><div>${next.map(t => taskRow(t, p)).join('') || empty('Aucune tâche ouverte.')}</div></section>
      <section class="card"><div class="hd"><h2>Réunions</h2>${ro ? '' : `<button class="btn sm" data-a="newReunion">${ic('plus', 15)}Réunion</button>`}</div><div>${reus.map(r => `<a class="row rowlink" href="#/projet/${p.key}/reunions/${r.id}">${dateBox(r.date)}<span class="t"><b>${esc(r.titre || r.type)} · ${r.date >= today() ? 'à venir' : r.pointsAbordes ? 'compte rendu saisi' : 'compte rendu à saisir'}</b><small>${esc([(r.participants || []).map(pname).filter(Boolean).join(', '), r.invites].filter(Boolean).join(' · '))}</small></span></a>`).join('') || empty('Aucune réunion.')}</div></section>
    </div>
    <div class="r">
      ${d.bilan ? (() => { const b = d.bilan, at = { oui: ['Objectifs atteints', '#067647', '#E3F4EA'], partiel: ['Objectifs atteints en partie', '#93370D', '#FEF3DC'], non: ['Objectifs non atteints', '#B42318', '#FDECEA'] }[b.atteints] || ['', '#1C1C68', '#EEF0F8'];
        return `<section class="card"><div class="hd"><h2>Bilan du projet</h2>${ro ? '' : '<button class="btn sm" data-a="closeProject">Modifier</button>'}</div><span class="chip" style="background:${at[2]};color:${at[1]};align-self:flex-start">${at[0]}${b.dateCloture ? ' · clôturé le ' + fmtD(b.dateCloture) : ''}</span>
        ${[['Ce qui a bien fonctionné', b.reussites], ['Difficultés', b.difficultes], ['Enseignements (RETEX)', b.enseignements]].filter(x => x[1]).map(([l, t]) => `<div><b style="font-size:13px;color:#1C1C68">${l}</b><p style="margin:4px 0 0;white-space:pre-line;font-size:14px">${esc(t)}</p></div>`).join('')}</section>`; })() : ''}
      ${(d.statut || 'actif') === 'termine' ? '' : `<section class="card" style="outline:2px solid #1C1C68;outline-offset:-2px">
        <h2>Point d'avancement${ca ? ' · CA du ' + fmtDs(ca) : ' pour le CA'}</h2>
        <div class="chips" role="group" aria-label="Météo du projet">${Object.entries(METEO).map(([k, x]) => `<button class="fchip" data-a="meteo" data-v="${k}" ${ro ? 'disabled' : ''} style="display:inline-flex;align-items:center;gap:6px;${(d.meteo || 'ok') === k ? `border:2px solid ${x[1]};background:${x[2]};color:${x[1]};font-weight:700` : ''}">${ic(x[3], 15)}${x[0]}</button>`).join('')}</div>
        <label style="display:flex;flex-direction:column;gap:6px;font-size:13px;font-weight:700">Faits marquants depuis le dernier CA<textarea class="ta" id="faits" rows="3" ${ro ? 'disabled' : ''}>${esc(d.faitsMarquants || '')}</textarea></label>
        <label style="display:flex;flex-direction:column;gap:6px;font-size:13px;font-weight:700">Points d'attention<textarea class="ta" id="attention" rows="2" placeholder="Retards, risques, points bloquants" ${ro ? 'disabled' : ''}>${esc(d.pointsAttention || '')}</textarea></label>
        ${ro ? '' : '<button class="btn p" data-a="savePoint">Enregistrer le point</button>'}
      </section>`}
      <section class="card"><div class="hd"><h2>Équipe projet</h2><a href="#/projet/${p.key}/equipe" style="font-size:13px;font-weight:600">Gérer</a></div>
        ${team.map(m => `<div style="display:flex;align-items:center;gap:12px;font-size:14px">${av(m.personId, 34)}<span><b>${esc(pname(m.personId))}</b><br><span class="muted" style="font-size:13px">${esc(m.role || 'membre')}</span></span></div>`).join('') || '<span class="muted">Aucun membre.</span>'}</section>
      <section class="card"><div class="hd"><h2>Documents</h2><a href="#/projet/${p.key}/documents" style="font-size:13px;font-weight:600">Tout voir</a></div>
        ${ro ? '' : `<button class="empty" style="cursor:pointer;background:none;font:inherit;display:flex;flex-direction:column;align-items:center;gap:6px" data-a="upload">${ic('upload', 22, '#1C1C68')}<b style="color:#101828">Déposer un document</b></button>`}
        ${docs ? docs.slice().sort((a, b) => (b.date || '').localeCompare(a.date || '')).slice(0, 4).map(f => `<a href="${esc(f.webUrl || '#')}" target="_blank" rel="noopener" style="display:flex;gap:8px;align-items:center;font-size:13.5px">${ic('file', 16)}${esc(f.name)}</a>`).join('') : '<span class="muted">Chargement…</span>'}</section>
      <section class="card"><div class="hd"><h2>Historique</h2><a href="#/projet/${p.key}/historique" style="font-size:13px;font-weight:600">Tout voir</a></div>${histList(d, 4)}</section>
    </div>
  </div>`;
}

function histList(d, n) {
  const h = (d.historique || []).slice(0, n);
  return h.map(x => { const q = new Date(x.q); return `<div style="display:flex;gap:10px;font-size:13px">${av(x.par, 28, '#EEF0F8', '#1C1C68')}<span><b>${esc(x.par)}</b> ${esc(x.action)}<br><span class="muted" style="font-size:12px">${pad(q.getDate())}/${pad(q.getMonth() + 1)}/${q.getFullYear()} à ${pad(q.getHours())}:${pad(q.getMinutes())}</span></span></div>`; }).join('') || '<span class="muted">Aucune modification.</span>';
}

function tTaches(p) {
  const d = p.data, ro = !canEdit(p);
  const groups = [...(d.lots || []).map(l => [l.nom, tasksOf(d).filter(t => t.lotId === l.id), l.id]), ['Sans lot', tasksOf(d).filter(t => !t.lotId || !(d.lots || []).some(l => l.id === t.lotId)), '']].filter(g => g[1].length || g[2]);
  return `<div class="hd"><span class="muted">${tasksOf(d).length} tâches · ${tasksOf(d).filter(isLate).length} en retard</span>${ro ? '' : `<button class="btn p" data-a="newTask">${ic('plus', 16)}Nouvelle tâche</button>`}</div>
  ${groups.map(([l, ts, lid]) => `<section class="card"><div class="hd"><h2>${esc(l)} · ${ts.filter(t => t.statut === 'termine').length}/${ts.length}</h2>${ro ? '' : `<button class="btn sm ghost" data-a="newTask" data-lot="${lid}">+ Tâche</button>`}</div><div>${ts.sort((a, b) => ((a.statut === 'termine') - (b.statut === 'termine')) || (a.echeance || '9').localeCompare(b.echeance || '9')).map(t => taskRow(t, p)).join('') || '<span class="muted">Aucune tâche dans ce lot.</span>'}</div></section>`).join('')}`;
}

function tPlanning(p) {
  const d = p.data, ro = !canEdit(p), T = tasksOf(d);
  const ds = [d.debut, d.cible, ...(d.lots || []).flatMap(l => lotRange(d, l)), ...T.flatMap(t => [t.debut, tEnd(t)]), ...(d.jalons || []).map(j => j.date), today()].filter(Boolean).sort();
  const addBtns = ro ? '' : `<div class="chips"><button class="btn sm" data-a="newLot">+ Phase</button><button class="btn sm" data-a="newJalon">+ Jalon</button><button class="btn p sm" data-a="newTask">${ic('plus', 14)}Tâche</button></div>`;
  if (ds.length < 2) return `<div class="hd">${addBtns}</div>` + empty('Donnez une date de début et une durée aux tâches pour afficher le rétroplanning.');
  const s0 = parseD(ds[0]); const e0 = parseD(ds[ds.length - 1]);
  const start = new Date(s0.getFullYear(), s0.getMonth(), 1); const end = new Date(e0.getFullYear(), e0.getMonth() + 1, 1);
  const months = []; for (let m = new Date(start); m < end; m.setMonth(m.getMonth() + 1)) months.push(new Date(m));
  const total = (end - start) / 864e5;
  const pos = s => Math.max(0, Math.min(100, ((parseD(s) - start) / 864e5) / total * 100));
  const col = (POLES[d.pole] || POLES.Direction)[0];
  const tl = pos(today());
  const lane = inner => `<div class="lane">${months.map((m, i) => `<span style="position:absolute;top:0;bottom:0;left:${i / months.length * 100}%;border-left:1px solid #EEF0F3"></span>`).join('')}<span class="today" style="left:${tl}%"></span>${inner}</div>`;
  const tpl = `grid-template-columns:minmax(170px,240px) minmax(0,1fr)`;
  const SC = { afaire: '#98A2B3', encours: '#1D4ED8', attente: '#B54708', avalider: '#B54708', termine: '#067647' };
  const by = Object.fromEntries(T.map(t => [t.id, t]));
  const trow = t => {
    const a = t.debut || t.echeance, b = tEnd(t) || t.debut;
    const c = isLate(t) ? '#B42318' : SC[t.statut || 'afaire'] || '#98A2B3';
    const bar = a && b ? `<span class="gb tb${ro ? '' : ' drag'}" ${ro ? '' : `data-task="${t.id}" data-total="${total}"`} data-a="editTask" data-k="${p.key}" data-t="${t.id}" style="left:${pos(a)}%;width:${Math.max(1.2, pos(addDays(b, 1)) - pos(a))}%;background:${c}" title="${esc(t.titre)} : ${fmtD(a)} → ${fmtD(b)}${t.duree ? ' · ' + t.duree + ' j' : ''}">${t.duree ? t.duree + ' j' : ''}</span>` : '';
    return `<div class="lab tl" data-a="editTask" data-k="${p.key}" data-t="${t.id}"><span>${esc(t.titre)}</span>${t.apres && by[t.apres] ? `<small>après « ${esc(by[t.apres].titre)} »</small>` : !a ? '<small>à planifier</small>' : ''}</div>${lane(bar)}`;
  };
  const groups = [...(d.lots || []).map(l => [l, T.filter(t => t.lotId === l.id)]), [null, T.filter(t => !t.lotId || !(d.lots || []).some(l => l.id === t.lotId))]].filter(([l, ts]) => l || ts.length);
  const rows = groups.map(([l, ts]) => {
    let head = '';
    if (l) {
      const dn = ts.filter(x => x.statut === 'termine').length, [a, b] = lotRange(d, l);
      const inner = a && b ? `<span class="gb${ro ? '' : ' drag'}" ${ro ? '' : `data-lot="${l.id}" data-total="${total}"`} data-a="editLot" data-id="${l.id}" style="left:${pos(a)}%;width:${Math.max(1.5, pos(addDays(b, 1)) - pos(a))}%;background:${col}" title="${esc(l.nom)} : ${fmtD(a)} → ${fmtD(b)}">${fmtDs(a)} → ${fmtDs(b)} · ${dn}/${ts.length}</span>` : '';
      const jl = (d.jalons || []).filter(j => j.lotId === l.id).map(j => `<span class="ms msl" ${ro ? '' : `data-a="editJalon" data-id="${j.id}"`} style="${ro ? '' : 'cursor:pointer;'}left:${pos(j.date)}%;${pos(j.date) > 70 ? 'transform:translateX(calc(-100% + 11px));flex-direction:row-reverse;' : ''}" title="${esc(j.nom)} · ${fmtD(j.date)}"><i></i>${esc(j.nom)}</span>`).join('');
      head = `<div class="lab ph" ${ro ? '' : `data-a="editLot" data-id="${l.id}" style="cursor:pointer"`}>${esc(l.nom)}</div>${lane(inner + jl)}`;
    } else head = `<div class="lab ph">Sans phase</div>${lane('')}`;
    const sorted = ts.slice().sort((x, y) => (x.debut || x.echeance || '9').localeCompare(y.debut || y.echeance || '9'));
    return head + sorted.map(trow).join('');
  }).join('');
  const ms = (d.jalons || []).filter(j => !j.lotId || !(d.lots || []).some(l => l.id === j.lotId)).map(j => `<span class="ms" ${ro ? '' : `data-a="editJalon" data-id="${j.id}"`} style="${ro ? '' : 'cursor:pointer;'}left:${pos(j.date)}%;${pos(j.date) > 70 ? 'transform:translateX(calc(-100% + 11px));flex-direction:row-reverse;' : ''}"><i></i>${esc(j.nom)} ${fmtDs(j.date)}</span>`).join('');
  const cible = d.cible ? `<span class="ms" style="left:${pos(d.cible)}%;${pos(d.cible) > 70 ? 'transform:translateX(calc(-100% + 11px));flex-direction:row-reverse;' : ''}"><i style="background:#B42318"></i>${esc(d.libelleCible ? 'Cible' : 'Date cible')} ${fmtDs(d.cible)}</span>` : '';
  const le = lastEnd(d), marge = d.cible && le ? days(le, d.cible) : null;
  return `<div class="hd"><b style="color:#1C1C68">${MOIS_L[start.getMonth()]} ${start.getFullYear()} → ${MOIS_L[(end.getMonth() + 11) % 12]} ${new Date(end - 1).getFullYear()}</b>${addBtns}</div>
  ${marge != null && marge < 8 ? `<div class="alertb" style="${marge < 0 ? 'background:#FDECEA;color:#B42318' : ''}">${ic('alert', 16)}${marge < 0 ? `La fin prévue (${fmtD(le)}) dépasse la date cible de ${-marge} jour${marge < -1 ? 's' : ''}.` : `Marge avant la date cible : ${marge} jour${marge > 1 ? 's' : ''}.`}</div>` : ''}
  <div class="scroll"><div class="gantt"><div class="g gt" style="${tpl}"><div class="mh" style="padding-left:0">Phase / tâche</div><div class="mh mrow" style="grid-template-columns:repeat(${months.length},1fr)">${months.map(m => `<span>${MOIS[m.getMonth()]}${m.getMonth() === 0 || m === months[0] ? ' ' + m.getFullYear() : ''}</span>`).join('')}</div>${rows}${ms || cible ? `<div class="lab" style="color:#475467">Jalons du projet</div>${lane(ms + cible)}` : ''}</div></div></div>
  <p class="muted" style="margin:0;font-size:12.5px">Faites glisser une barre de tâche pour changer sa date de début, ou tirez son bord droit pour changer sa durée : les tâches qui en dépendent se décalent en cascade, après confirmation. Une phase se déplace avec toutes ses tâches. Le trait rouge marque aujourd'hui.</p>`;
}

function tReunions(p) {
  const d = p.data, ro = !canEdit(p);
  const list = (d.reunions || []).slice().sort((a, b) => b.date.localeCompare(a.date));
  const sel = list.find(r => r.id === S.route.sub) || list.find(r => r.date >= today()) || list[0];
  const side = `<section class="card" style="gap:8px">${ro ? '' : `<button class="btn p" data-a="newReunion">${ic('plus', 16)}Nouvelle réunion</button>`}
    ${list.map(r => `<a href="#/projet/${p.key}/reunions/${r.id}" style="text-decoration:none;color:inherit;border-radius:10px;padding:10px 12px;display:flex;flex-direction:column;gap:2px;font-size:13px;${sel && sel.id === r.id ? 'background:#EEF0F8' : ''}"><b style="color:#1C1C68">${esc(r.titre || r.type)}</b><span>${fmtD(r.date)}${r.heure ? ' · ' + esc(r.heure.replace(':', ' h ')) : ''}${r.date < today() ? (r.pointsAbordes ? ' · CR saisi' : ' · CR à saisir') : ' · à venir'}</span></a>`).join('') || '<span class="muted">Aucune réunion.</span>'}</section>`;
  if (!sel) return `<div class="cols"><div class="r" style="flex:1 1 280px;max-width:320px">${side}</div><div class="l">${empty('Planifiez la première réunion du projet.')}</div></div>`;
  const acts = sel.actions || [];
  return `<div class="cols"><div class="r" style="flex:1 1 260px;max-width:320px">${side}</div><div class="l">
  <section class="card">
    <div class="hd" style="align-items:flex-start"><div><span class="muted" style="font-size:12px;font-weight:700;text-transform:uppercase">${esc(sel.type)} · ${sel.date >= today() ? 'à venir' : 'passée'}</span><h2 style="font-size:21px;font-weight:800">${esc(sel.titre ? sel.titre + ' · ' : '')}${esc(fmtLong(sel.date))}${sel.heure ? ' · ' + esc(sel.heure.replace(':', ' h ')) : ''}</h2>${sel.lieu ? `<span class="muted">${/^https?:/.test(sel.lieu) ? `<a href="${esc(GUARD.safeHref(sel.lieu))}" target="_blank" rel="noopener">Lien de visio</a>` : esc(sel.lieu)}</span>` : ''}</div>
    ${ro ? '' : `<button class="btn sm" data-a="editReunion" data-id="${sel.id}">${ic('edit', 14)}Modifier</button>`}</div>
    <div><b style="color:#1C1C68">Participants</b><div class="chips" style="margin-top:8px">${(sel.participants || []).map(id => `<span class="chip" style="background:#EEF0F8;color:#1C1C68">${esc(pname(id))}</span>`).join('')}${sel.invites ? `<span class="chip" style="background:#F2F4F7;color:#344054">${esc(sel.invites)}</span>` : ''}${!(sel.participants || []).length && !sel.invites ? '<span class="muted">Non renseignés</span>' : ''}</div></div>
    <div><b style="color:#1C1C68">Ordre du jour</b>${(sel.odj || []).length ? `<ol style="margin:8px 0 0;padding-left:20px;line-height:1.8">${sel.odj.map(x => `<li>${esc(x)}</li>`).join('')}</ol>` : '<p class="muted" style="margin:6px 0 0">Non renseigné.</p>'}</div>
  </section>
  <section class="card"><h2>Points abordés</h2><textarea class="ta" id="cr" rows="6" placeholder="Synthèse des échanges, point par point" ${ro ? 'disabled' : ''}>${esc(sel.pointsAbordes || '')}</textarea>${ro ? '' : `<button class="btn p" style="align-self:flex-end" data-a="saveCR" data-id="${sel.id}">Enregistrer le compte rendu</button>`}</section>
  <section class="card flush"><div class="hd" style="padding:16px 20px"><h2>Actions à mener</h2>${ro ? '' : `<button class="btn sm" data-a="newAction" data-id="${sel.id}">${ic('plus', 14)}Action</button>`}</div>
    ${acts.length ? `<div class="scroll"><table class="t"><thead><tr><th>Action</th><th>Responsable</th><th>Échéance</th><th>Tâche</th></tr></thead><tbody>${acts.map(a => { const t = a.tacheId && tasksOf(d).find(x => x.id === a.tacheId); return `<tr class="click" ${ro ? '' : `data-a="editAction" data-r="${sel.id}" data-id="${a.id}"`}><td>${esc(a.texte)}</td><td>${esc(pname(a.respId))}</td><td>${fmtD(a.echeance)}</td><td>${t ? `<span class="chip" style="background:${t.statut === 'termine' ? '#E3F4EA;color:#067647' : '#EEF0F8;color:#1C1C68'}">${STATUTS[t.statut]}</span>` : a.tacheId ? '<span class="muted">supprimée</span>' : '<span class="muted">—</span>'}</td></tr>`; }).join('')}</tbody></table></div>` : `<div style="padding:0 20px 20px">${empty('Aucune action. Chaque action peut devenir une tâche du projet.')}</div>`}</section>
  </div></div>`;
}

function tDocuments(p) {
  const docs = S.docs[p.key], ro = !canEdit(p);
  if (!docs) { loadDocs(p.key); return `<section class="card">${empty('Chargement des documents…')}</section>`; }
  const groups = {};
  docs.forEach(f => { (groups[f.dossier || 'Racine'] = groups[f.dossier || 'Racine'] || []).push(f); });
  const size = n => n > 1e6 ? (n / 1e6).toFixed(1).replace('.', ',') + ' Mo' : Math.max(1, Math.round(n / 1e3)) + ' Ko';
  return `<div class="hd"><span class="muted">${docs.length} document${docs.length > 1 ? 's' : ''} · rangés dans le dossier SharePoint du projet</span><div class="chips"><button class="btn" data-a="reloadDocs">${ic('refresh', 15)}Actualiser</button>${ro ? '' : `<button class="btn p" data-a="upload">${ic('upload', 16)}Déposer</button>`}</div></div>
  ${Object.keys(groups).sort().map(g => `<section class="card flush"><div class="hd" style="padding:16px 20px 0"><h2>${esc(g)}</h2></div><div class="scroll"><table class="t"><thead><tr><th>Nom</th><th>Modifié le</th><th>Taille</th></tr></thead><tbody>${groups[g].sort((a, b) => (b.date || '').localeCompare(a.date || '')).map(f => `<tr><td>${f.webUrl ? `<a href="${esc(f.webUrl)}" target="_blank" rel="noopener">${esc(f.name)}</a>` : esc(f.name)}</td><td>${f.date ? fmtD(f.date.slice(0, 10)) : ''}</td><td>${size(f.size || 0)}</td></tr>`).join('')}</tbody></table></div></section>`).join('') || empty('Aucun document. Déposez le premier avec le bouton ci-dessus.')}`;
}

function tEquipe(p) {
  const d = p.data, ro = !canEdit(p);
  const rows = [d.piloteId ? { personId: d.piloteId, role: 'Pilote', pilote: true } : null, ...(d.equipe || []).filter(m => m.personId !== d.piloteId)].filter(Boolean);
  return `<section class="card flush"><div class="hd" style="padding:16px 20px"><h2>Équipe projet · ${rows.length}</h2>${ro ? '' : `<button class="btn p sm" data-a="newMembre">${ic('plus', 14)}Ajouter un membre</button>`}</div>
  <div class="scroll"><table class="t"><thead><tr><th>Nom</th><th>Rôle</th><th>Tâches ouvertes</th><th></th></tr></thead><tbody>${rows.map(m => `<tr><td><a href="#/personne/${m.personId}" style="display:flex;align-items:center;gap:10px;text-decoration:none">${av(m.personId, 30)}<b>${esc(pname(m.personId) || 'Personne retirée')}</b></a></td><td>${esc(m.role || 'membre')}</td><td>${tasksOf(d).filter(t => t.respId === m.personId && t.statut !== 'termine').length}</td><td style="text-align:right;white-space:nowrap">${person(m.personId) && person(m.personId).id !== S.meId ? inviteBtn(person(m.personId).email, person(m.personId).nom, false) + ' ' : ''}${m.pilote || ro ? '' : `<button class="btn sm d" data-a="removeMembre" data-id="${m.personId}">Retirer</button>`}</td></tr>`).join('')}</tbody></table></div></section>
  <p class="muted" style="margin:0;font-size:13px">Le pilote se change dans « Modifier » en haut du projet. Les personnes se créent dans l'<a href="#/personnes">annuaire</a>.</p>`;
}

function tFinances(p) {
  const d = p.data, ro = !canEdit(p), F = d.financements || [];
  const sum = st => F.filter(f => st.includes(f.statut)).reduce((s, f) => s + (Number(f.montant) || 0), 0);
  const vis = Number(d.financementsVises) || F.reduce((s, f) => s + (Number(f.montant) || 0), 0);
  const stc = { adeposer: '#F2F4F7;color:#344054', depose: '#FEF3DC;color:#93370D', accorde: '#E3F4EA;color:#067647', verse: '#E0F2F1;color:#0F766E', refuse: '#FDECEA;color:#B42318' };
  return `<div class="grid4">
    ${kpi('layers', eur(vis), 'financements visés')}
    ${kpi('check', eur(sum(['accorde', 'verse'])), 'accordés', '#067647', '#E3F4EA', vis ? Math.min(100, Math.round(sum(['accorde', 'verse']) * 100 / vis)) : null)}
    ${kpi('clock', eur(sum(['depose'])), 'demandés, en attente de réponse', '#93370D', '#FEF3DC')}
    <div class="kpi"><span class="ic" style="background:#E8E8F3;color:#1C1C68">${ic('file', 20)}</span><div><b style="color:#1C1C68">${eur(d.depensesEngagees)}</b><span>dépenses engagées${d.budgetDepenses ? ' sur ' + eur(d.budgetDepenses) : ''}</span></div>${ro ? '' : '<button class="btn sm" data-a="editDepenses">Mettre à jour</button>'}</div>
  </div>
  <section class="card flush"><div class="hd" style="padding:16px 20px"><h2>Plan de financement</h2>${ro ? '' : `<button class="btn p sm" data-a="newFin">${ic('plus', 14)}Financement</button>`}</div>
  ${F.length ? `<div class="scroll"><table class="t"><thead><tr><th>Financeur</th><th>Nature</th><th>Montant</th><th>Dépôt</th><th>Statut</th></tr></thead><tbody>${F.map(f => `<tr class="click" ${ro ? '' : `data-a="editFin" data-id="${f.id}"`}><td><b>${esc(f.financeur)}</b>${f.note ? `<br><small class="muted">${esc(f.note)}</small>` : ''}</td><td>${esc(f.nature)}</td><td>${eur(f.montant)}</td><td>${fmtD(f.depot)}</td><td><span class="chip" style="background:${stc[f.statut] || stc.adeposer}">${FIN_STATUTS[f.statut] || ''}</span></td></tr>`).join('')}</tbody><tfoot><tr><td>Total</td><td></td><td>${eur(F.reduce((s, f) => s + (Number(f.montant) || 0), 0))}</td><td></td><td></td></tr></tfoot></table></div>` : `<div style="padding:0 20px 20px">${empty('Aucun financement enregistré.')}</div>`}</section>`;
}

function tPartenaires(p) {
  const d = p.data, ro = !canEdit(p), P = d.partenaires || [];
  return `<div class="hd"><span class="muted">${P.length} partenaire${P.length > 1 ? 's' : ''}</span>${ro ? '' : `<button class="btn p" data-a="newPart">${ic('plus', 16)}Partenaire</button>`}</div>
  ${P.length ? `<div class="grid3">${P.map(x => `<section class="card" style="gap:6px;font-size:13.5px;${ro ? '' : 'cursor:pointer'}" ${ro ? '' : `data-a="editPart" data-id="${x.id}"`}><span class="muted" style="font-size:11px;font-weight:700;text-transform:uppercase">${esc(x.type)}</span><b style="font-size:15px;color:#1C1C68">${esc(x.nom)}</b>${x.contact ? `<span>${esc(x.contact)}</span>` : ''}${x.tel ? `<a href="tel:${esc(x.tel)}">${esc(x.tel)}</a>` : ''}${x.email ? `<a href="mailto:${esc(x.email)}">${esc(x.email)}</a>` : ''}${x.note ? `<span class="muted">${esc(x.note)}</span>` : ''}</section>`).join('')}</div>` : empty('Aucun partenaire enregistré.')}`;
}

S.volets = (() => { try { const v = JSON.parse(localStorage.getItem('assdca_volets2')); return new Set(Array.isArray(v) ? v : []); } catch (e) { return new Set(); } })();
const saveVolets = () => { try { localStorage.setItem('assdca_volets2', JSON.stringify([...S.volets])); } catch (e) { /* stockage indisponible */ } };
const TAB2VOLET = { bord: 'synthese', planning: 'planning', equipe: 'equipe', finances: 'finances', partenaires: 'partenaires', historique: 'historique' };
const TAB2ZONE = { reunions: 'z-reunions', documents: 'z-documents', taches: 'z-taches' };
S.selR = {}; S.allD = {}; S.docF = {}; S.lotF = {}; S.tSeg = {}; S.allR = {};

const pEmail = id => { const x = person(id); return x && x.email ? x.email : ''; };
const isoLocal = (dt, h) => `${dt}T${h || '09:00'}:00`;
const plusH = (h, n) => { const [a, b] = (h || '09:00').split(':').map(Number); return `${pad(Math.min(23, a + n))}:${pad(b || 0)}`; };
function meetLinks(r, p) {
  const subj = `${r.titre || r.type} · ${p.data.nom}`;
  const mails = (r.participants || []).map(pEmail).filter(Boolean);
  const body = (r.odj || []).length ? 'Ordre du jour :\n' + r.odj.map((x, i) => `${i + 1}. ${x}`).join('\n') : '';
  const st = isoLocal(r.date, r.heure), en = isoLocal(r.date, plusH(r.heure, 1));
  const ol = `https://outlook.office.com/calendar/deeplink/compose?subject=${encodeURIComponent(subj)}&startdt=${encodeURIComponent(st)}&enddt=${encodeURIComponent(en)}&location=${encodeURIComponent(r.lieu || '')}&to=${encodeURIComponent(mails.join(','))}&body=${encodeURIComponent(body)}`;
  const tm = `https://teams.microsoft.com/l/meeting/new?subject=${encodeURIComponent(subj)}&startTime=${encodeURIComponent(st)}&endTime=${encodeURIComponent(en)}&attendees=${encodeURIComponent(mails.join(','))}&content=${encodeURIComponent(body)}`;
  return `<a class="btn sm" href="${ol}" target="_blank" rel="noopener">${ic('cal', 15)}Outlook</a><a class="btn sm" href="${tm}" target="_blank" rel="noopener">${ic('video', 15)}Teams</a>`;
}
const RST = { avenir: ['À venir', '#1C1C68', '#EEF0F8'], cr: ['CR saisi', '#067647', '#E3F4EA'], attente: ['CR attendu', '#93370D', '#FEF3DC'] };
const rState = r => r.date >= today() ? 'avenir' : (r.pointsAbordes || (r.actions || []).length) ? 'cr' : 'attente';
function zone(id, title, icon, count, right, body, extra = '') {
  if (S.inCmp) return `<div class="zin" id="${id}">${right ? `<div class="chips" style="justify-content:flex-end">${right}</div>` : ''}${body}</div>`;
  return `<section class="card zone" id="${id}" ${extra}><div class="zhd"><span class="vic">${ic(icon, 18)}</span><h2>${title}</h2><span class="zc">${count}</span><div class="chips" style="margin-left:auto">${right}</div></div>${body}</section>`;
}

function zReunions(p) {
  const d = p.data, ro = !canEdit(p);
  const all = (d.reunions || []).slice();
  const up = all.filter(r => r.date >= today()).sort((a, b) => (a.date + (a.heure || '')).localeCompare(b.date + (b.heure || '')));
  const past = all.filter(r => r.date < today()).sort((a, b) => b.date.localeCompare(a.date));
  const ordered = [...up, ...past];
  const sel = ordered.find(r => r.id === S.selR[p.key]) || up[0] || past[0];
  const shown = S.allR[p.key] ? ordered : [...up.slice(0, 3), ...past.slice(0, Math.max(1, 4 - Math.min(3, up.length)))];
  const more = ordered.length - shown.length;
  const item = r => { const st = RST[rState(r)], on = sel && sel.id === r.id, [y, m, j] = r.date.split('-');
    return `<button class="ritem${on ? ' on' : ''}" data-a="selR" data-id="${r.id}"><span class="db" style="background:${st[2]};color:${st[1]}">${j}<small>${MOIS[+m - 1]}</small></span><span class="t"><b>${esc(r.titre || r.type)}</b><small>${r.heure ? esc(r.heure.replace(':', ' h ')) : ''}${r.heure && r.lieu ? ' · ' : ''}${esc(r.lieu || '')}</small><span class="rst" style="background:${st[2]};color:${st[1]}">${st[0]}</span></span></button>`; };
  const add = ro ? '' : `<button class="btn p sm" data-a="newReunion">${ic('plus', 15)}<span class="lbl">Nouvelle réunion</span></button>`;
  if (!sel) return zone('z-reunions', 'Réunions', 'cal', 0, add, empty('Aucune réunion. Planifiez la première avec le bouton « Nouvelle réunion ».'));
  const acts = sel.actions || [];
  const T = tasksOf(d);
  const detail = `<div class="rdet">
    <div class="hd" style="align-items:flex-start"><div style="display:flex;flex-direction:column;gap:4px;min-width:0"><span class="muted" style="font-size:11.5px;font-weight:700;text-transform:uppercase">${esc(sel.type)}</span><b class="rtitle">${esc(sel.titre || sel.type)}</b>
      <span class="muted" style="display:flex;flex-wrap:wrap;gap:12px;font-size:12.5px"><span style="display:flex;gap:5px;align-items:center">${ic('cal', 14)}${esc(fmtLong(sel.date))}${sel.heure ? ' · ' + esc(sel.heure.replace(':', ' h ')) : ''}</span>${sel.lieu ? `<span style="display:flex;gap:5px;align-items:center">${ic('pin', 14)}${esc(sel.lieu)}</span>` : ''}</span></div>
      <div class="chips">${sel.date >= today() ? meetLinks(sel, p) : ''}${ro ? '' : `<button class="btn sm" data-a="editReunion" data-id="${sel.id}" aria-label="Modifier la réunion">${ic('edit', 14)}</button>`}</div></div>
    <div><span class="rlab">Participants</span><div class="chips" style="margin-top:6px">${(sel.participants || []).map(id => `<span class="pchip">${av(id, 22)}${esc(pname(id))}</span>`).join('')}${sel.invites ? `<span class="pchip" style="padding-left:10px">${esc(sel.invites)}</span>` : ''}${!(sel.participants || []).length && !sel.invites ? '<span class="muted" style="font-size:13px">Non renseignés.</span>' : ''}</div></div>
    <div><span class="rlab">Ordre du jour</span>${(sel.odj || []).length ? `<ol style="margin:6px 0 0;padding-left:20px;line-height:1.7;font-size:13.5px">${sel.odj.map(x => `<li>${esc(x)}</li>`).join('')}</ol>` : '<p class="muted" style="margin:4px 0 0;font-size:13px">Non renseigné.</p>'}</div>
    ${sel.date < today() || sel.pointsAbordes ? `<div><span class="rlab">Points abordés</span><textarea class="ta" id="cr" rows="3" style="margin-top:6px" placeholder="Synthèse des échanges" ${ro ? 'disabled' : ''}>${esc(sel.pointsAbordes || '')}</textarea>${ro ? '' : `<div style="display:flex;justify-content:flex-end;margin-top:6px"><button class="btn sm" data-a="saveCR" data-id="${sel.id}">Enregistrer</button></div>`}</div>` : ''}
    <div><span class="rlab">Actions décidées → tâches</span>
      ${acts.map(a => { const t = a.tacheId && T.find(x => x.id === a.tacheId); const done = t && t.statut === 'termine';
        return `<div class="row">${t ? `<input type="checkbox" class="check" data-chg="toggleTask" data-k="${p.key}" data-t="${t.id}"${done ? ' checked' : ''}${ro ? ' disabled' : ''} aria-label="Terminée">` : `<span style="width:20px"></span>`}<span class="t" ${ro ? '' : `data-a="editAction" data-r="${sel.id}" data-id="${a.id}" style="cursor:pointer"`}><b style="font-weight:600;${done ? 'text-decoration:line-through;color:#475467' : ''}">${esc(a.texte)}</b><small>${t ? 'tâche créée' : 'pas encore de tâche'}</small></span>${a.respId ? av(a.respId, 24) : ''}<span class="muted" style="font-size:12.5px">${fmtDs(a.echeance)}</span></div>`; }).join('') || '<p class="muted" style="margin:4px 0 0;font-size:13px">Aucune action pour le moment.</p>'}
      ${ro ? '' : `<button class="btn ghost sm" style="margin-top:8px" data-a="newAction" data-id="${sel.id}">+ Ajouter une action</button>`}</div>
    ${ro ? '' : `<button class="drop" data-a="upload" data-v="Réunions">${ic('upload', 18, '#1C1C68')}<span><b>Déposer le compte rendu ou une pièce</b> · rangé dans Documents › Réunions</span></button>`}
  </div>`;
  return zone('z-reunions', 'Réunions', 'cal', all.length, add, `<div class="rgrid"><div class="rlist">${shown.map(item).join('')}${more > 0 ? `<button class="btn ghost sm" data-a="allR">Toutes les réunions (${ordered.length})</button>` : S.allR[p.key] && ordered.length > 4 ? '<button class="btn ghost sm" data-a="allR">Réduire la liste</button>' : ''}</div>${detail}</div>`);
}

const EXT = { pdf: ['PDF', '#B42318', '#FDECEA'], doc: ['DOC', '#1D4ED8', '#E6EEFC'], docx: ['DOCX', '#1D4ED8', '#E6EEFC'], xls: ['XLS', '#067647', '#E3F4EA'], xlsx: ['XLSX', '#067647', '#E3F4EA'], csv: ['CSV', '#067647', '#E3F4EA'], ppt: ['PPT', '#B54708', '#FEF0E1'], pptx: ['PPTX', '#B54708', '#FEF0E1'], jpg: ['JPG', '#6941C6', '#F4EBFF'], jpeg: ['JPG', '#6941C6', '#F4EBFF'], png: ['PNG', '#6941C6', '#F4EBFF'] };
function zDocuments(p) {
  const docs = S.docs[p.key], ro = !canEdit(p);
  const add = (ro ? '' : `<button class="btn p sm" data-a="upload">${ic('upload', 15)}Déposer</button>`) + `<button class="btn sm" data-a="reloadDocs" aria-label="Actualiser">${ic('refresh', 14)}</button>`;
  if (!docs) { loadDocs(p.key); return zone('z-documents', 'Documents', 'folder', '…', add, empty('Chargement des documents…')); }
  const dossiers = [...DOC_DOSSIERS, ...[...new Set(docs.map(f => f.dossier || 'Racine'))].filter(x => !DOC_DOSSIERS.includes(x))];
  const cnt = g => docs.filter(f => (f.dossier || 'Racine') === g).length;
  const cur = S.docF[p.key] || '';
  const list = docs.filter(f => !cur || (f.dossier || 'Racine') === cur).sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const shown = S.allD[p.key] ? list : list.slice(0, 8);
  const row = f => { const e = EXT[(f.name.split('.').pop() || '').toLowerCase()] || [(f.name.split('.').pop() || '?').slice(0, 4).toUpperCase(), '#475467', '#F2F4F7'];
    return `<a class="drow" href="${esc(f.webUrl || '#')}" target="_blank" rel="noopener"><span class="ext" style="background:${e[2]};color:${e[1]}">${esc(e[0])}</span><span class="t"><b>${esc(f.name)}</b><small>${esc(f.dossier || 'Racine')}${f.date ? ' · ' + fmtD(f.date.slice(0, 10)) : ''}</small></span>${ic('down', 16, '#475467')}</a>`; };
  return zone('z-documents', 'Documents', 'folder', docs.length, add, `<div class="dfold">${['', ...dossiers].map(g => `<button class="fchip${cur === g ? ' on' : ''}" data-a="docF" data-v="${esc(g)}">${g || 'Tous'}<span>${g ? cnt(g) : docs.length}</span></button>`).join('')}</div>
    <div>${shown.map(row).join('') || empty(cur ? 'Aucun document dans ce dossier.' : 'Aucun document. Déposez le premier avec le bouton « Déposer ».')}</div>
    ${list.length > 8 ? `<button class="btn ghost sm" data-a="docsAll">${S.allD[p.key] ? 'Réduire la liste' : `Voir les ${list.length} documents`}</button>` : ''}`);
}

function tcard(t, p) {
  const ro = !canEdit(p), lot = (p.data.lots || []).find(l => l.id === t.lotId), ck = t.checklist || [];
  return `<div class="kc${t.statut === 'termine' ? ' isdone' : ''}" draggable="${!ro}" data-drag="${p.key}|${t.id}" data-a="editTask" data-k="${p.key}" data-t="${t.id}"><b>${esc(t.titre)}</b>${lot ? `<span style="font-size:11.5px;font-weight:700;color:#0F766E">${esc(lot.nom)}</span>` : ''}${t.statut === 'attente' ? '<span style="font-size:11.5px;font-weight:700;color:#93370D">En attente</span>' : ''}
    ${isLate(t) ? '<span style="font-size:11.5px;font-weight:700;color:#B42318">En retard</span>' : ''}${t.statut === 'avalider' ? `<span style="font-size:11.5px;color:#475467">rendue${t.rendu && t.rendu.le ? ' le ' + fmtDs(t.rendu.le) : ''}</span>${!ro && isPil(p) ? `<span class="chips"><button class="btn p sm" data-a="validerTask" data-k="${p.key}" data-t="${t.id}">Valider</button><button class="btn sm" data-a="renvoyerTask" data-k="${p.key}" data-t="${t.id}">Renvoyer</button></span>` : ''}` : ''}
    <div class="ln"><span style="display:flex;align-items:center;gap:6px">${t.respId ? av(t.respId, 22) : ''}${ck.length ? `${ic('check', 12)} ${ck.filter(c => c.fait).length}/${ck.length}` : ''}</span><span class="${isLate(t) ? 'late' : ''}">${fmtDs(tEnd(t))}</span></div></div>`;
}
function zTaches(p) {
  const d = p.data, ro = !canEdit(p);
  const lf = S.lotF[p.key] || '';
  const all = tasksOf(d), T = all.filter(t => !lf || (lf === '_' ? !t.lotId : t.lotId === lf));
  const late = T.filter(isLate), notLate = t => !isLate(t);
  const cols = [
    ['afaire', 'À faire', '#98A2B3', T.filter(t => (t.statut || 'afaire') === 'afaire')],
    ['encours', 'En cours', '#1D4ED8', T.filter(t => t.statut === 'encours' || t.statut === 'attente')],
    ['avalider', 'À valider', '#B54708', T.filter(t => t.statut === 'avalider')],
    ['termine', 'Terminées', '#067647', T.filter(t => t.statut === 'termine').sort((a, b) => (b.termineLe || '').localeCompare(a.termineLe || ''))]
  ];
  const byE = (a, b) => (a.echeance || '9').localeCompare(b.echeance || '9');
  const kan = cols.map(([st, l, c, xs]) => { const items = st === 'termine' ? xs : xs.slice().sort(byE); const sh = items.slice(0, st === 'termine' ? 5 : 12);
    return `<section class="kcol" ${st ? `data-drop="${st}"` : ''}><h3 style="display:flex;align-items:center;gap:8px;text-transform:none;font-size:13.5px"><span style="width:9px;height:9px;border-radius:50%;background:${c}"></span>${l}<span class="muted" style="font-weight:400">${xs.length}</span></h3>
      ${sh.map(t => tcard(t, p)).join('')}${items.length > sh.length ? `<span class="muted" style="font-size:12.5px;padding:0 4px">et ${items.length - sh.length} autres</span>` : ''}
      ${!ro && st === 'afaire' ? `<button class="btn ghost sm" data-a="newTask" data-lot="${lf && lf !== '_' ? lf : ''}">+ Tâche</button>` : ''}</section>`; }).join('');
  const seg = S.tSeg[p.key] || 'afaire';
  const segs = [['afaire', 'À faire', T.filter(t => t.statut !== 'termine').length], ['retard', 'En retard', late.length], ['avalider', 'À valider', T.filter(t => t.statut === 'avalider').length], ['termine', 'Faites', T.filter(t => t.statut === 'termine').length]];
  const mlist = (seg === 'retard' ? late : seg === 'avalider' ? T.filter(t => t.statut === 'avalider') : seg === 'termine' ? T.filter(t => t.statut === 'termine') : T.filter(t => t.statut !== 'termine')).slice().sort(byE);
  const lots = d.lots || [];
  const filt = lots.length ? `<div class="dfold">${[['', 'Toutes les phases'], ...lots.map(l => [l.id, l.nom]), ...(all.some(t => !t.lotId) ? [['_', 'Sans phase']] : [])].map(([v, l]) => `<button class="fchip${lf === v ? ' on' : ''}" data-a="lotF" data-v="${v}">${esc(l)}</button>`).join('')}</div>` : '';
  const add = ro ? '' : `<button class="btn p sm" data-a="newTask" data-lot="${lf && lf !== '_' ? lf : ''}">${ic('plus', 15)}<span class="lbl">Nouvelle tâche</span></button>`;
  return zone('z-taches', 'Tâches', 'check', all.length, add, `${filt}
    <div class="kanban hide-m">${kan}</div>
    <div class="only-mb"><div class="seg">${segs.map(([k, l, n]) => `<button class="${seg === k ? 'on' : ''}" data-a="tSeg" data-v="${k}">${l} ${n}</button>`).join('')}</div>
      <div>${mlist.slice(0, 15).map(t => taskRow(t, p)).join('') || empty('Aucune tâche ici.')}</div>${mlist.length > 15 ? `<span class="muted" style="font-size:12.5px">et ${mlist.length - 15} autres</span>` : ''}</div>
    ${ro ? '' : '<p class="muted hide-m" style="margin:0;font-size:12.5px">Faites glisser une carte pour changer son étape. Une tâche terminée par son responsable passe « À valider » : le pilote la valide ou la renvoie. Un clic ouvre la tâche.</p>'}`);
}

function tSynthese(p) {
  const d = p.data, pr = progress(d), ro = !canEdit(p);
  const late = tasksOf(d).filter(isLate).length;
  const fin = (d.financements || []).filter(f => f.statut === 'accorde' || f.statut === 'verse').reduce((a, f) => a + (Number(f.montant) || 0), 0);
  const vis = Number(d.financementsVises) || 0;
  const nextR = (d.reunions || []).filter(r => r.date >= today()).sort(byDate('date'))[0];
  const soon = tasksOf(d).filter(t => t.statut !== 'termine' && t.echeance).sort(byDate('echeance')).slice(0, 5);
  const b = d.bilan;
  const at = b ? ({ oui: ['Objectifs atteints', '#067647', '#E3F4EA'], partiel: ['Objectifs atteints en partie', '#93370D', '#FEF3DC'], non: ['Objectifs non atteints', '#B42318', '#FDECEA'] }[b.atteints] || ['', '#1C1C68', '#EEF0F8']) : null;
  return `<div class="grid4">
    ${kpi('check', `${pr.done}/${pr.total}`, 'tâches faites', '#1C1C68', '#E8E8F3', pr.pct)}
    ${kpi('alert', late, late > 1 ? 'tâches en retard' : 'tâche en retard', late ? '#B42318' : '#067647', late ? '#FDECEA' : '#E3F4EA')}
    ${kpi('layers', eur(fin), vis ? `financés sur ${eur(vis)} visés` : 'financements obtenus', '#0F766E', '#E0F2F1', vis ? Math.min(100, Math.round(fin * 100 / vis)) : null)}
    ${kpi('cal', nextR ? fmtDs(nextR.date) : '—', nextR ? 'prochaine réunion · ' + esc(nextR.titre || nextR.type) : 'aucune réunion prévue')}
  </div>
  <div class="grid2">
    ${b ? `<section class="card"><div class="hd"><h2>Bilan du projet</h2>${ro ? '' : '<button class="btn sm" data-a="closeProject">Modifier</button>'}</div><span class="chip" style="background:${at[2]};color:${at[1]};align-self:flex-start">${at[0]}${b.dateCloture ? ' · clôturé le ' + fmtD(b.dateCloture) : ''}</span>
      ${[['Ce qui a bien fonctionné', b.reussites], ['Difficultés', b.difficultes], ['Enseignements (RETEX)', b.enseignements]].filter(x => x[1]).map(([l, t]) => `<div><b style="font-size:13px;color:#1C1C68">${l}</b><p style="margin:4px 0 0;white-space:pre-line;font-size:14px">${esc(t)}</p></div>`).join('')}</section>` : `<section class="card" style="outline:2px solid #1C1C68;outline-offset:-2px">
      <h2>Point d'avancement pour le CA</h2>
      <div class="chips" role="group" aria-label="Météo du projet">${Object.entries(METEO).map(([k, x]) => `<button class="fchip" data-a="meteo" data-v="${k}" ${ro ? 'disabled' : ''} style="display:inline-flex;align-items:center;gap:6px;${(d.meteo || 'ok') === k ? `border:2px solid ${x[1]};background:${x[2]};color:${x[1]};font-weight:700` : ''}">${ic(x[3], 15)}${x[0]}</button>`).join('')}</div>
      <label style="display:flex;flex-direction:column;gap:6px;font-size:13px;font-weight:700">Faits marquants depuis le dernier CA<textarea class="ta" id="faits" rows="3" ${ro ? 'disabled' : ''}>${esc(d.faitsMarquants || '')}</textarea></label>
      <label style="display:flex;flex-direction:column;gap:6px;font-size:13px;font-weight:700">Points d'attention<textarea class="ta" id="attention" rows="2" placeholder="Retards, risques, points bloquants" ${ro ? 'disabled' : ''}>${esc(d.pointsAttention || '')}</textarea></label>
      ${ro ? '' : '<button class="btn p" data-a="savePoint">Enregistrer le point</button>'}
    </section>`}
    <section class="card"><div class="hd"><h2>Prochaines échéances</h2>${ro ? '' : `<button class="btn p sm" data-a="newTask">${ic('plus', 15)}Tâche</button>`}</div><div>${soon.map(t => taskRow(t, p)).join('') || empty('Aucune échéance à venir.')}</div></section>
  </div>`;
}

function volet(id, title, icon, summary, body) {
  const open = S.volets.has(id);
  return `<section class="volet${open ? ' open' : ''}" id="v-${id}">
    <button class="vhead" data-a="toggleVolet" data-v="${id}" aria-expanded="${open}"><span class="vic">${ic(icon, 18)}</span><span class="vt">${title}</span><span class="vs">${summary}</span><span class="vch">${ic('chev', 20)}</span></button>
    ${open ? `<div class="vbody">${body()}</div>` : ''}
  </section>`;
}

const CMP = [['planning', 'Phases et rétroplanning', 'layers'], ['taches', 'Tâches', 'check'], ['reunions', 'Réunions', 'cal'], ['documents', 'Documents', 'folder'], ['equipe', 'Équipe', 'users'], ['finances', 'Finances', 'file'], ['partenaires', 'Partenaires', 'users'], ['communication', 'Communication', 'mail'], ['synthese', 'Point pour le CA', 'grid'], ['historique', 'Historique', 'clock']];
const CMP_ALIAS = { bord: '', point: 'synthese' };
const mini = (a, b = '', c = '') => `<div class="mli"><span class="t">${a}</span>${b}<span class="d">${c}</span></div>`;
const pill = (l, c, bg) => `<span class="pill" style="color:${c};background:${bg}">${l}</span>`;
const SPILL = { afaire: ['À faire', '#475467', '#F2F4F7'], encours: ['En cours', '#1D4ED8', '#E6EEFC'], attente: ['En attente', '#93370D', '#FEF3DC'], avalider: ['À valider', '#B54708', '#FEF0E1'], termine: ['Terminée', '#067647', '#E3F4EA'] };
function loadCom() {
  if (S.com !== undefined || S.comLoading) return;
  S.comLoading = true;
  store.readCom().then(d => { S.com = d ? { campagnes: d.campagnes || [], publications: d.publications || [] } : null; }, e => { S.com = { err: e && e.code }; }).finally(() => { S.comLoading = false; if (S.route.name === 'projet') render(); });
}
const comCamps = key => ((S.com && S.com.campagnes) || []).filter(c => c.projet && c.projet.id === key);
function comList(p, full) {
  if (S.com === undefined) { loadCom(); return '<span class="muted" style="font-size:13px">Chargement…</span>'; }
  if (S.com && S.com.err) return `<span class="muted" style="font-size:13px">${S.com.err === 403 || S.com.err === 404 ? 'Vous n\'avez pas accès au dossier de l\'application communication.' : 'Campagnes indisponibles pour le moment.'}</span>`;
  const cs = comCamps(p.key);
  if (!cs.length) return `<span class="muted" style="font-size:13px">Aucune campagne de communication liée. Rattachez-la depuis la campagne, dans l'application communication.</span>`;
  const pubs = S.com.publications || [];
  return cs.map(c => { const ps = pubs.filter(x => x.campagne === c.id); const parues = ps.filter(x => x.statut === 'pub').length, avenir = ps.filter(x => ['prog', 'valid', 'redac', 'idee', 'revoir'].includes(x.statut)).length;
    const url = (CFG.comUrl || '') + '#/campagne/' + encodeURIComponent(c.id);
    return full ? `<div class="card" style="gap:6px"><div style="display:flex;justify-content:space-between;gap:10px;align-items:flex-start"><b style="font-size:15px">${esc(c.nom)}</b><a class="btn sm" href="${esc(url)}" target="_blank" rel="noopener">Ouvrir</a></div><span class="muted" style="font-size:13px">${c.debut ? fmtD(c.debut) : ''}${c.fin ? ' → ' + fmtD(c.fin) : ''}${c.public ? ' · ' + esc(c.public) : ''}</span><span style="font-size:13.5px">${parues} publication${parues > 1 ? 's' : ''} parue${parues > 1 ? 's' : ''} · ${avenir} en préparation${c.budget ? ' · budget ' + eur(c.budget) : ''}</span>${(c.objectifs || []).map(o => `<span style="font-size:13px">${esc(o.libelle)} : <b>${+o.actuel || 0} / ${+o.cible || 0}</b></span>`).join('')}</div>`
      : `<div class="mli"><span class="t">${esc(c.nom)}</span><span class="d">${parues} parue${parues > 1 ? 's' : ''} · ${avenir} à venir</span></div>`; }).join('');
}
function tile(p, id, title, icon, count, body, opts = {}) {
  return `<a class="tile${opts.wide ? ' wide' : ''}${opts.accent ? ' acc' : ''}" href="#/projet/${p.key}/${id}" style="${opts.accent ? '--acc:' + opts.accent : ''}"><div class="thd"><span class="vic">${ic(icon, 16)}</span><b>${title}</b>${count !== '' ? `<span class="zc">${count}</span>` : ''}<span class="open">${opts.foot || 'Ouvrir'}${ic('arrow', 13)}</span></div><div class="tbd">${body}</div>${opts.key ? `<div class="tkey"><b>${opts.key[0]}</b><span>${opts.key[1]}</span>${opts.key[2] ? `<em>${opts.key[2]}</em>` : ''}</div>` : ''}</a>`;
}
function tiles(p) {
  const d = p.data, T = tasksOf(d);
  // Phases et rétroplanning
  const lots = d.lots || [];
  const LR = Object.fromEntries(lots.map(l => [l.id, lotRange(d, l)]));
  const ds = [d.debut, d.cible, ...lots.flatMap(l => LR[l.id]), today()].filter(Boolean).sort();
  let plan = '';
  if (lots.some(l => LR[l.id][0] && LR[l.id][1]) && ds.length > 1) {
    const s0 = parseD(ds[0]), e0 = parseD(ds[ds.length - 1]);
    const st = new Date(s0.getFullYear(), s0.getMonth(), 1), en = new Date(e0.getFullYear(), e0.getMonth() + 1, 1), tot = (en - st) / 864e5;
    const ms = []; for (let m = new Date(st); m < en; m.setMonth(m.getMonth() + 1)) ms.push(new Date(m));
    const pos = x => Math.max(0, Math.min(100, (parseD(x) - st) / 864e5 / tot * 100));
    const grid = ms.map((m, i) => `<span class="gl" style="left:${i / ms.length * 100}%"></span>`).join('') + `<span class="gt" style="left:${pos(today())}%"></span>`;
    const shown = lots.filter(l => LR[l.id][0] && LR[l.id][1]).slice(0, 6);
    plan = `<div class="mg"><span></span><div class="mgm" style="grid-template-columns:repeat(${ms.length},1fr)">${ms.map(m => `<span>${MOIS[m.getMonth()]}</span>`).join('')}</div></div>` + shown.map(l => {
      const ts = T.filter(t => t.lotId === l.id), dn = ts.filter(t => t.statut === 'termine').length, [la, lb] = LR[l.id], cur = la <= today() && lb >= today();
      const c = ts.length && dn === ts.length ? '#067647' : cur ? '#1C1C68' : '#98A2B3';
      return `<div class="mg"><span class="mgl${cur ? ' cur' : ''}">${esc(l.nom)}</span><div class="mgb">${grid}<span class="bar" style="left:${pos(la)}%;width:${Math.max(1.5, pos(addDays(lb, 1)) - pos(la))}%;background:${c}"></span>${(d.jalons || []).filter(j => j.lotId === l.id && j.date).map(j => `<span class="jd" style="left:${pos(j.date)}%" title="${esc(j.nom)} · ${fmtD(j.date)}"></span>`).join('')}</div></div>`;
    }).join('') + (lots.length > shown.length ? `<span class="muted" style="font-size:12px">et ${lots.length - shown.length} autres phases</span>` : '');
  } else plan = `<span class="muted" style="font-size:13px">Ajoutez des phases et donnez une date de début et une durée aux tâches : le rétroplanning se construit tout seul.</span>`;
  const le = lastEnd(d), marge = d.cible && le ? days(le, d.cible) : null;
  if (marge != null && marge < 8) plan += `<div class="alertb" style="${marge < 0 ? 'background:#FDECEA;color:#B42318' : ''}">${ic('alert', 14)}${marge < 0 ? `Fin prévue après la date cible (${-marge} j de dépassement)` : `Marge avant la date cible : ${marge} j`}</div>`;
  const covering = lots.filter(l => LR[l.id][0] && LR[l.id][0] <= today() && LR[l.id][1] >= today()), withT = covering.filter(l => T.some(t => t.lotId === l.id && t.statut !== 'termine'));
  const curLot = (withT.length ? withT : covering)[0];
  // Tâches
  const open = T.filter(t => t.statut !== 'termine');
  const prio = open.slice().sort((a, b) => (b.statut === 'avalider') - (a.statut === 'avalider') || isLate(b) - isLate(a) || (a.echeance || '9').localeCompare(b.echeance || '9')).slice(0, 5);
  const nVal = T.filter(t => t.statut === 'avalider').length, nLate = T.filter(isLate).length;
  const tTask = prio.map(t => mini(esc(t.titre), isLate(t) && t.statut !== 'avalider' ? pill('En retard', '#B42318', '#FDECEA') : pill(...SPILL[t.statut || 'afaire']), fmtDs(tEnd(t)))).join('') || '<span class="muted" style="font-size:13px">Aucune tâche en cours.</span>';
  const tSum = `<span class="tsum">${(n => n + (n > 1 ? ' faites' : ' faite'))(T.filter(t => t.statut === 'termine').length)} · ${open.length} à faire${nVal ? ` · <b style="color:#B54708">${nVal} à valider</b>` : ''}${nLate ? ` · <b style="color:#B42318">${nLate} en retard</b>` : ''}</span>`;
  // Réunions
  const R = (d.reunions || []).slice();
  const up = R.filter(r => r.date >= today()).sort((a, b) => a.date.localeCompare(b.date)), past = R.filter(r => r.date < today()).sort((a, b) => b.date.localeCompare(a.date));
  const rList = [...up.slice(0, 2), ...past.slice(0, 3)].slice(0, 4).map(r => { const st = RST[rState(r)]; return mini(`${r === up[0] ? '<b>' : ''}${esc(r.titre || r.type)}${r === up[0] ? '</b>' : ''}`, pill(st[0], st[1], st[2]), fmtDs(r.date)); }).join('') || '<span class="muted" style="font-size:13px">Aucune réunion.</span>';
  const lastR = past[0], lastA = lastR ? (lastR.actions || []).length : 0;
  // Documents
  const docs = S.docs[p.key]; if (!docs) loadDocs(p.key);
  const dList = docs ? docs.slice().sort((a, b) => (b.date || '').localeCompare(a.date || '')).slice(0, 4).map(f => { const e = EXT[(f.name.split('.').pop() || '').toLowerCase()] || ['DOC', '#475467', '#F2F4F7']; return `<div class="mli"><span class="ext" style="background:${e[2]};color:${e[1]}">${esc(e[0])}</span><span class="t">${esc(f.name)}</span><span class="d">${f.date ? fmtDs(f.date.slice(0, 10)) : ''}</span></div>`; }).join('') || '<span class="muted" style="font-size:13px">Aucun document.</span>' : '<span class="muted" style="font-size:13px">Chargement…</span>';
  // Équipe
  const ids = [...new Set([d.piloteId, ...(d.equipe || []).map(m => m.personId)].filter(Boolean))];
  const eq = ids.slice(0, 5).map(id => { const n = open.filter(t => t.respId === id).length; return `<div class="mli">${av(id, 24)}<span class="t">${esc(pname(id))}</span><span class="d">${id === d.piloteId ? 'pilote · ' : ''}${n} tâche${n > 1 ? 's' : ''}</span></div>`; }).join('') || '<span class="muted" style="font-size:13px">Aucun membre.</span>';
  // Finances
  const F = d.financements || [], ok = F.filter(f => f.statut === 'accorde' || f.statut === 'verse').reduce((a, f) => a + (Number(f.montant) || 0), 0), vis = Number(d.financementsVises) || 0;
  const fin = `<div class="mli"><span class="t muted">Obtenus</span><b>${eur(ok)}${vis ? ' / ' + eur(vis) : ''}</b></div>${vis ? bar(Math.min(100, Math.round(ok * 100 / vis)), '#0F766E') : ''}` + F.slice(0, 3).map(f => mini(esc(f.financeur || f.nom || 'Financement'), pill(FIN_STATUTS[f.statut] || '', f.statut === 'accorde' || f.statut === 'verse' ? '#067647' : f.statut === 'refuse' ? '#B42318' : '#93370D', f.statut === 'accorde' || f.statut === 'verse' ? '#E3F4EA' : f.statut === 'refuse' ? '#FDECEA' : '#FEF3DC'), eur(Number(f.montant) || 0))).join('');
  // Point CA
  const ca = d.bilan ? `<span style="font-size:13px"><b>Projet clôturé.</b> Bilan saisi.</span>` : `<span class="pill" style="align-self:flex-start;color:${METEO[d.meteo || 'ok'][1]};background:${METEO[d.meteo || 'ok'][2]}">${METEO[d.meteo || 'ok'][0]}</span>${d.faitsMarquants ? `<span class="clamp"><b>Faits marquants :</b> ${esc(d.faitsMarquants)}</span>` : ''}${d.pointsAttention ? `<span class="clamp" style="color:#B42318"><b>Attention :</b> ${esc(d.pointsAttention)}</span>` : ''}${!d.faitsMarquants && !d.pointsAttention ? '<span class="muted" style="font-size:13px">Point d\'avancement à rédiger.</span>' : ''}`;
  return `<div class="tiles">
    ${tile(p, 'taches', 'Tâches', 'check', T.length, tTask + tSum, { accent: nVal ? '#B54708' : nLate ? '#B42318' : '', key: [`${open.length} à faire`, nVal ? `${nVal} à valider` : 'aucune à valider', nLate ? `${nLate} en retard` : ''] })}
    ${tile(p, 'reunions', 'Réunions', 'cal', R.length, rList + (lastR ? `<span class="tsum">${esc(lastR.titre || lastR.type)} : ${lastA} décision${lastA > 1 ? 's' : ''} → tâches</span>` : ''), { key: up[0] ? [fmtDs(up[0].date), esc(up[0].titre || up[0].type)] : [String(R.length), 'réunion' + (R.length > 1 ? 's' : '')] })}
    ${tile(p, 'documents', 'Documents', 'folder', docs ? docs.length : '…', dList, { key: [docs ? String(docs.length) : '…', docs && docs.length ? 'dernier : ' + esc(docs.slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''))[0].name) : 'documents'] })}
    ${tile(p, 'equipe', 'Équipe', 'users', ids.length, eq, { key: [String(ids.length), 'personne' + (ids.length > 1 ? 's' : '')] })}
    ${tile(p, 'planning', 'Rétroplanning', 'layers', lots.length ? `${lots.filter(l => { const ts = T.filter(t => t.lotId === l.id); return ts.length && ts.every(t => t.statut === 'termine'); }).length} / ${lots.length}` : '', (curLot ? `<span style="font-size:13px"><b>Phase en cours : ${esc(curLot.nom)}</b> · ${fmtDs(LR[curLot.id][0])} → ${fmtDs(LR[curLot.id][1])}</span>` : '') + plan, { wide: true, key: [curLot ? esc(curLot.nom) : lots.length + ' phases', curLot ? fmtDs(LR[curLot.id][0]) + ' → ' + fmtDs(LR[curLot.id][1]) : 'rétroplanning', marge != null && marge < 8 ? (marge < 0 ? `fin prévue ${-marge} j après la cible` : `marge ${marge} j`) : ''] })}
    ${tile(p, 'finances', 'Finances', 'file', ok ? eur(ok) : F.length, fin, { key: [eur(ok), vis ? 'sur ' + eur(vis) + ' visés' : 'obtenus'] })}
    ${CFG.comDossier || DEMO ? tile(p, 'communication', 'Communication', 'mail', S.com && !S.com.err ? comCamps(p.key).length : '', comList(p), { key: [S.com && !S.com.err ? String(comCamps(p.key).length) : '…', 'campagne' + (comCamps(p.key).length > 1 ? 's' : '') + ' liée' + (comCamps(p.key).length > 1 ? 's' : '')] }) : ''}
    ${tile(p, 'synthese', 'Point pour le CA', 'grid', '', ca, { foot: 'Préparer', key: [d.faitsMarquants || d.pointsAttention ? 'À jour' : 'À rédiger', METEO[d.meteo || 'ok'][0]] })}
  </div>`;
}
function cmpBody(p, id) {
  const d = p.data;
  S.inCmp = true;
  try {
    if (id === 'planning') return tPlanning(p);
    if (id === 'taches') return zTaches(p);
    if (id === 'reunions') return zReunions(p);
    if (id === 'documents') return zDocuments(p);
    if (id === 'equipe') return tEquipe(p);
    if (id === 'finances') return tFinances(p);
    if (id === 'partenaires') return tPartenaires(p);
    if (id === 'synthese') return tSynthese(p);
    if (id === 'communication') return `<div style="display:flex;flex-direction:column;gap:12px">${comList(p, true)}</div>`;
    if (id === 'historique') return `<div style="display:flex;flex-direction:column;gap:12px">${histList(d, 200)}</div>`;
    return '';
  } finally { S.inCmp = false; }
}
function vProjet() {
  const p = S.projects.get(S.route.key);
  if (!p) return shell(empty('Projet introuvable. Il a peut-être été déplacé dans SharePoint. <a href="#/">Retour au tableau de bord</a>'), '');
  const d = p.data;
  const crumb = `<a href="#/projets">Projets</a> › ${esc(d.pole || '')} › <b>${esc(d.nom)}</b>`;
  let cur = S.route.tab || '';
  if (cur in CMP_ALIAS) cur = CMP_ALIAS[cur];
  const c = CMP.find(x => x[0] === cur);
  const ovl = c ? `<div class="cmp-ovl" data-cmpclose="1"><div class="cmp" role="dialog" aria-modal="true" aria-label="${esc(c[1])}">
    <div class="cmphd"><span class="vic">${ic(c[2], 17)}</span><h2>${esc(c[1])}</h2>
      <nav class="cmpnav" aria-label="Compartiments">${CMP.map(([id, l]) => `<a href="#/projet/${p.key}/${id}" class="${id === cur ? 'on' : ''}">${l}</a>`).join('')}</nav>
      <a class="btn cmpx" href="#/projet/${p.key}" aria-label="Fermer">✕</a></div>
    <div class="cmpbd">${cmpBody(p, cur)}</div></div></div>` : '';
  return shell(pHeader(p, 'bord') + newsBanner(p) + tiles(p), crumb) + ovl;
}

/* ---------- Paramètres et accès ---------- */
const ROLE_L = r => r.includes('owner') ? 'Propriétaire' : r.includes('write') ? 'Modification' : 'Lecture';
const appUrl = () => location.origin + location.pathname.replace(/index\.html$/, '');
async function loadAccess() {
  S.accessLoading = true;
  try {
    S.access = await store.listAccess(); S.accessErr = '';
    const ps = activeProjects();
    const lists = await Promise.all(ps.map(p => store.listAccess(p.key).catch(() => [])));
    S.paccess = ps.map((p, i) => ({ p, list: lists[i].filter(a => !a.inherited && a.type === 'user') }));
  }
  catch (e) { S.access = []; S.accessErr = e.code === 403 ? 'Seuls les propriétaires du dossier SharePoint peuvent voir et gérer les accès.' : (e.msg || 'Lecture des accès impossible.'); }
  S.accessLoading = false;
  if (S.route.name === 'parametres') render();
}
const byEmail = em => em ? persons().find(x => (x.email || '').toLowerCase() === em.toLowerCase()) : null;
const personLink = (nom, email) => { const pe = byEmail(email); return pe ? `<a href="#/personne/${pe.id}" style="font-weight:600">${esc(nom)}</a>` : esc(nom); };
function vParametres() {
  if (!S.access && !S.accessLoading) loadAccess();
  const list = (S.access || []).slice().sort((a, b) => (a.type === 'user' ? 0 : 1) - (b.type === 'user' ? 0 : 1) || a.nom.localeCompare(b.nom, 'fr'));
  const rows = list.map(a => {
    const mine = a.email && a.email === S.user.email;
    const editable = !a.inherited && a.type !== 'link' && !a.roles.includes('owner') && !mine;
    const who = a.type === 'group' ? `${esc(a.nom)}<br><small class="muted">Groupe</small>` : a.type === 'link' ? `${esc(a.nom)}<br><small class="muted">Toute personne disposant du lien</small>` : `${personLink(a.nom, a.email)}${mine ? ' (vous)' : ''}${a.email ? `<br><small class="muted">${esc(a.email)}</small>` : ''}${a.email && !byEmail(a.email) ? `<br><button class="btn sm" style="margin-top:6px" data-a="createFiche" data-email="${esc(a.email)}" data-nom="${esc(a.nom)}">${ic('plus', 13)}Créer sa fiche</button>` : ''}`;
    const droit = editable ? `<select data-chg="setRole" data-id="${esc(a.id)}" style="min-height:36px;border:1px solid #D0D5DD;border-radius:8px;padding:0 8px">${opts([['write', 'Modification'], ['read', 'Lecture']], a.roles.includes('write') ? 'write' : 'read')}</select>` : ROLE_L(a.roles);
    return `<tr><td>${who}</td><td>${droit}</td><td>${a.inherited ? '<span class="muted">Hérité du dossier parent</span>' : 'Direct'}</td><td style="text-align:right;white-space:nowrap">${a.type === 'user' && !mine ? inviteBtn(a.email, a.nom, true) + ' ' : ''}${editable ? `<button class="btn sm d" data-a="revokeAccess" data-id="${esc(a.id)}" data-n="${esc(a.nom)}">Retirer</button>` : ''}</td></tr>`;
  }).join('');
  const dem = S.ann.demandesAcces || [];
  const acc = persons().filter(x => x.acces).sort((a, b) => a.nom.localeCompare(b.nom, 'fr'));
  return shell(`<div class="pagehd"><div><h1>Paramètres</h1><p>Accès à l'application et réglages communs</p></div></div>
  <section class="card flush"><div class="hd" style="padding:18px 20px 4px"><h2>Demandes d'accès${dem.length ? ` <span class="badge" style="position:static;display:inline-flex">${dem.length}</span>` : ''}</h2></div>
    <p class="muted" style="margin:0;padding:0 20px 12px;font-size:13px">Toute personne qui se connecte sans avoir été approuvée arrive ici et ne voit rien de l'application tant qu'elle n'est pas approuvée.</p>
    ${dem.length ? `<div class="scroll"><table class="t"><thead><tr><th>Personne</th><th>Demandé le</th><th></th></tr></thead><tbody>${dem.map(d => `<tr><td>${esc(d.nom)}<br><small class="muted">${esc(d.email)}</small></td><td>${new Date(d.le).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' })}</td><td style="text-align:right;white-space:nowrap"><button class="btn sm p" data-a="approveReq" data-e="${esc(d.email)}">Approuver</button> <button class="btn sm d" data-a="refuseReq" data-e="${esc(d.email)}">Refuser</button></td></tr>`).join('')}</tbody></table></div>` : `<div style="padding:0 20px 20px">${empty('Aucune demande en attente.')}</div>`}</section>
  <section class="card flush"><div class="hd" style="padding:18px 20px 4px"><h2>Accès à l'application</h2></div>
    <p class="muted" style="margin:0;padding:0 20px 12px;font-size:13px">Seules ces personnes peuvent entrer dans l'application. <b>Administrateur</b> : tous les projets et les paramètres. <b>Membre</b> : uniquement les projets dont il est pilote ou membre de l'équipe.</p>
    <div class="scroll"><table class="t"><thead><tr><th>Personne</th><th>Accès</th><th></th></tr></thead><tbody>${acc.map(x => `<tr><td>${esc(x.nom)}${x.id === S.meId ? ' (vous)' : ''}<br><small class="muted">${esc(x.email || '')}</small></td><td>${x.id === S.meId ? 'Administrateur' : `<select data-chg="setAcces" data-id="${x.id}" style="min-height:36px;border:1px solid #D0D5DD;border-radius:8px;padding:0 8px">${opts([['admin', 'Administrateur'], ['membre', 'Membre']], x.acces)}</select>`}</td><td style="text-align:right">${x.id === S.meId ? '' : `<button class="btn sm d" data-a="removeAcces" data-id="${x.id}">Retirer l'accès</button>`}</td></tr>`).join('')}</tbody></table></div></section>
  <section class="card flush">
    <div class="hd" style="padding:18px 20px 4px"><h2>Qui a accès</h2><div class="chips"><button class="btn" data-a="reloadAccess">${ic('refresh', 15)}Actualiser</button><button class="btn p" data-a="addAccess">${ic('plus', 16)}Donner l'accès</button></div></div>
    <p class="muted" style="margin:0;padding:0 20px 12px;font-size:13px">Ces droits sont ceux du dossier SharePoint des projets : « Modification » permet de créer et mettre à jour, « Lecture » de consulter seulement.</p>
    ${S.accessErr ? `<div style="padding:0 20px 20px">${empty(esc(S.accessErr))}</div>` : !S.access ? `<div style="padding:0 20px 20px">${empty('Chargement des accès…')}</div>` : `${(S.access || []).some(a => a.inherited) ? `<div class="lock" style="margin:0 20px 12px">${ic('alert', 18)}<span>Des accès sont <b>hérités du site SharePoint</b> : ces personnes voient tous les projets. Pour que chacun ne voie que ses projets, arrête l'héritage une fois dans SharePoint (dossier « Projets ASSDCA » › Gérer l'accès › Avancé › Arrêter l'héritage des autorisations), puis retire les groupes du site.</span></div>` : ''}<h3 style="font-size:14px;padding:4px 20px 8px">Administrateurs · accès à tous les projets</h3><div class="scroll"><table class="t"><thead><tr><th>Personne</th><th>Droit</th><th>Origine</th><th></th></tr></thead><tbody>${rows}</tbody></table></div>`}
  </section>
  ${S.paccess ? `<section class="card flush"><div class="hd" style="padding:18px 20px 4px"><h2>Accès par projet</h2></div><p class="muted" style="margin:0;padding:0 20px 12px;font-size:13px">Chaque personne ne voit que les projets auxquels elle a accès. Ajouter quelqu'un à l'équipe d'un projet lui ouvre l'accès ; l'en retirer le lui ferme.</p>
    <div class="scroll"><table class="t"><thead><tr><th>Projet</th><th>Personnes ayant accès</th></tr></thead><tbody>${S.paccess.map(({ p, list }) => `<tr><td><a href="#/projet/${p.key}/equipe"><b>${esc(p.data.nom)}</b></a></td><td><div class="chips">${list.map(a => `<span class="chip" style="background:#EEF0F8;color:#1C1C68">${byEmail(a.email) ? `<a href="#/personne/${byEmail(a.email).id}" style="color:#1C1C68">${esc(a.nom)}</a>` : esc(a.nom)} · ${ROLE_L(a.roles)}${a.email ? `<button data-a="invite" data-email="${esc(a.email)}" data-nom="${esc(a.nom)}" aria-label="Envoyer l'invitation à ${esc(a.nom)}" title="Envoyer l'invitation" style="border:0;background:none;color:#1C1C68;cursor:pointer;padding:0 0 0 6px;display:inline-flex">${ic('mail', 14)}</button>` : ''}<button data-a="revokeP" data-k="${p.key}" data-id="${esc(a.id)}" data-n="${esc(a.nom)}" aria-label="Retirer l'accès de ${esc(a.nom)}" style="border:0;background:none;color:#B42318;font-weight:800;cursor:pointer;padding:0 0 0 4px">×</button></span>`).join('') || '<span class="muted">Administrateurs seulement</span>'}</div></td></tr>`).join('')}</tbody></table></div></section>` : ''}
  <section class="card"><h2>Votre compte</h2>
    <div style="display:flex;flex-wrap:wrap;align-items:center;gap:12px;justify-content:space-between"><span style="display:flex;align-items:center;gap:12px">${av(S.user.nom, 40)}<span><b>${esc(S.user.nom)}</b><br><span class="muted" style="font-size:13px">${esc(S.user.email)}</span></span></span>${DEMO ? '<button class="btn" data-a="resetDemo">Effacer les données de démonstration</button>' : `<button class="btn d" data-a="logout">${ic('logout', 16)}Se déconnecter</button>`}</div>
  </section>
  <section class="card"><h2>Application</h2>
    ${DEMO ? '' : (() => { let c = null; try { c = JSON.parse(localStorage.getItem(CAL_KEY())); } catch (e) { /* rien */ } return `<label class="muted" style="display:flex;align-items:center;gap:10px;font-size:13px"><input type="checkbox" class="check" id="calauto"${c && c.on ? ' checked' : ''}>Mettre à jour automatiquement mes échéances et réunions dans mon calendrier Outlook « Projets ASSDCA »</label>`; })()}
    ${DEMO ? '' : `<p class="muted" style="margin:0;font-size:13px">Photos de profil Microsoft 365 : ${photosOff ? `non autorisées · <button class="btn sm" data-a="enablePhotos">Autoriser l'affichage des photos</button>` : 'affichées quand la personne en a une'}</p>`}
    <p class="muted" style="margin:0;font-size:13px">Version ${APP_VERSION} · <button class="btn sm" data-a="forceUpdate">${ic('refresh', 13)}Rechercher une mise à jour</button></p>
    <p class="muted" style="margin:0;font-size:13px">Adresse de l'application à communiquer : <a href="${esc(appUrl())}">${esc(appUrl())}</a></p>
  </section>`, '<b>Paramètres</b>');
}
function accessForm(pre) {
  openForm({ values: pre || {},
    title: 'Donner l\'accès à l\'application',
    fields: [
      { n: 'q', l: 'Rechercher dans Microsoft 365 (nom ou prénom)', full: true, ph: 'Tapez au moins 2 lettres' },
      { n: 'nom', l: 'Prénom et nom', req: true },
      { n: 'email', l: 'E-mail Microsoft 365', t: 'email', req: true },
      { n: 'portee', l: 'Projets accessibles', t: 'multi', full: true, req: true, o: [['__all', 'Tous les projets (administrateur)'], ...activeProjects().map(p => [p.key, p.data.nom])] },
      { n: 'droit', l: 'Droit', t: 'select', o: [['write', 'Modification'], ['read', 'Lecture']] },
      { n: 'statut', l: 'Statut', t: 'select', o: [['', '—'], ...PERS_STATUTS.map(x => [x, x])] },
      { n: 'fonction', l: 'Fonction', full: true },
      { n: 'notify', l: 'Envoyer aussi l\'e-mail automatique de SharePoint', t: 'checkbox', full: true, def: false }
    ],
    submit: 'Donner l\'accès',
    after: form => userSearch(form, 'q'),
    onSubmit: v => act(async () => {
      const email = v.email.toLowerCase();
      await mutateAnn(a => {
        const p = a.personnes.find(x => (x.email || '').toLowerCase() === email);
        const acces = v.portee.includes('__all') ? 'admin' : 'membre';
        if (p) { p.statut = v.statut || p.statut; p.fonction = v.fonction || p.fonction; if (p.acces !== 'admin') p.acces = acces; }
        else a.personnes.push({ id: uid(), nom: v.nom, email, statut: v.statut, fonction: v.fonction, acces });
        a.demandesAcces = (a.demandesAcces || []).filter(d => d.email !== email);
      });
      const pid = persons().find(x => (x.email || '').toLowerCase() === email).id;
      try {
        if (v.portee.includes('__all')) await store.grantAccess(email, v.droit, v.notify, `Vous avez accès au suivi des projets de l'ASSDCA : ${appUrl()}`);
        else {
          let first = true;
          for (const k of v.portee) {
            await store.grantAccess(email, v.droit, v.notify && first, `Vous avez accès au suivi des projets de l'ASSDCA : ${appUrl()}`, k);
            first = false;
            await mutateProject(k, x => { x.equipe = x.equipe || []; if (!x.equipe.some(m => m.personId === pid)) x.equipe.push({ personId: pid, role: 'membre', droit: v.droit }); }, `a ajouté ${v.nom} à l'équipe`);
          }
          await store.grantAnnuaire(email);
        }
      } catch (e) { if (e.code === 403) throw { msg: 'Seuls les propriétaires du dossier SharePoint peuvent donner des accès.' }; throw e; }
      S.access = null; S.paccess = null;
      setTimeout(() => offerInvite(email, v.nom, v.portee.includes('__all')), 50);
    }, `${v.nom} a maintenant accès`)
  });
}

/* ---------- Synthèse CA ---------- */
function syntheseData() {
  const ps = activeProjects().filter(p => p.data.inclureCA !== false);
  const ech = [];
  const lim = addDays(today(), 60);
  ps.forEach(p => {
    tasksOf(p.data).filter(t => t.statut !== 'termine' && t.echeance && t.echeance <= lim).forEach(t => ech.push({ date: t.echeance, p: p.data.nom, l: t.titre }));
    (p.data.jalons || []).filter(j => j.date >= today() && j.date <= lim).forEach(j => ech.push({ date: j.date, p: p.data.nom, l: j.nom }));
  });
  ech.sort(byDate('date'));
  return { ps, ech };
}

function vSynthese() {
  const { ps, ech } = syntheseData();
  const ca = '';
  const cnt = k => ps.filter(p => (p.data.meteo || 'ok') === k).length;
  return shell(`<div class="pagehd"><div><h1>Synthèse pour le CA</h1><p>État d'avancement des projets cochés « Inclure dans la synthèse CA ».</p></div>
  <div class="chips"><button class="btn p" data-a="print">${ic('print', 16)}Imprimer / PDF</button></div></div>
  <div class="grid4">${kpi('layers', ps.length, 'projets suivis')}${kpi('sun', cnt('ok'), 'en bonne voie', '#067647', '#E3F4EA')}${kpi('cloud', cnt('watch'), 'à surveiller', '#93370D', '#FEF3DC')}${kpi('storm', cnt('late'), 'en retard', '#B42318', '#FDECEA')}</div>
  <section class="card flush"><div class="scroll"><table class="t"><thead><tr><th>Projet · pilote</th><th>Météo</th><th>Avancement</th><th>Faits marquants</th><th>Points d'attention</th></tr></thead><tbody>
  ${ps.map(p => { const d = p.data, pr = progress(d); return `<tr class="click" data-a="goP" data-k="${p.key}"><td><b>${esc(d.nom)}</b><br><small class="muted">${esc(pname(d.piloteId) || 'Pilote à désigner')}${d.cible ? ' · ' + esc(d.libelleCible || 'cible') + ' ' + fmtD(d.cible) : ''}</small></td><td>${meteoChip(d.meteo)}</td><td>${pr.done}/${pr.total} tâches<br><small class="muted">${pr.pct} %</small></td><td style="white-space:pre-line">${esc(d.faitsMarquants || '—')}</td><td style="white-space:pre-line">${esc(d.pointsAttention || '—')}</td></tr>`; }).join('') || `<tr><td colspan="5">${empty('Aucun projet inclus.')}</td></tr>`}
  </tbody></table></div></section>
  <section class="card"><h2>Prochaines échéances (60 jours)</h2>${ech.slice(0, 15).map(e => `<div class="row">${dateBox(e.date, e.date < today())}<span class="t"><b>${esc(e.l)}</b><small>${esc(e.p)}</small></span></div>`).join('') || empty('Aucune échéance dans les 60 prochains jours.')}</section>
  <p class="muted" style="margin:0;font-size:13px">Pour mettre à jour un projet, ouvrez-le et remplissez son « Point d'avancement ». Pour obtenir un PDF, choisissez « Enregistrer au format PDF » dans la fenêtre d'impression.</p>`, '<b>Synthèse CA</b>');
}

function buildPrint() {
  const { ps, ech } = syntheseData();
  const ca = '';
  let el = document.getElementById('print');
  if (!el) { el = document.createElement('div'); el.id = 'print'; document.body.appendChild(el); }
  const M = { ok: ['En bonne voie', '#067647'], watch: ['À surveiller', '#93370D'], late: ['En retard', '#B42318'] };
  el.innerHTML = `<div class="ph"><div><div style="font-family:Montserrat;font-weight:800;font-size:18pt;color:#1C1C68">ASSDCA</div><div style="font-size:9pt;color:#475467">Association de Sauvetage et de Secourisme Dieppe Côte d'Albâtre<br><i>Secourir, Aider, Protéger</i></div></div><img src="logo.png" alt="" style="width:70px;height:70px"></div>
  <h1 style="font-family:Montserrat;color:#1C1C68">État d'avancement des projets</h1>
  <div style="color:#475467;margin-bottom:12px">${ca ? 'Conseil d\'administration du ' + esc(fmtLong(ca)) + ' · ' : ''}document établi le ${fmtD(today())}</div>
  <table><thead><tr><th style="width:24%">Projet · pilote</th><th style="width:12%">Météo</th><th style="width:12%">Avancement</th><th>Faits marquants</th><th style="width:22%">Points d'attention</th></tr></thead><tbody>
  ${ps.map(p => { const d = p.data, pr = progress(d), m = M[d.meteo || 'ok']; return `<tr><td><b>${esc(d.nom)}</b><br>${esc(pname(d.piloteId))}${d.cible ? '<br>' + esc(d.libelleCible || 'cible') + ' ' + fmtD(d.cible) : ''}</td><td style="color:${m[1]};font-weight:700">${m[0]}</td><td>${pr.done}/${pr.total} tâches<br>${pr.pct} %</td><td style="white-space:pre-line">${esc(d.faitsMarquants || '—')}</td><td style="white-space:pre-line">${esc(d.pointsAttention || '—')}</td></tr>`; }).join('')}
  </tbody></table>
  ${ech.length ? `<h2 style="font-family:Montserrat;color:#1C1C68;font-size:12pt;text-transform:uppercase;margin:18px 0 6px">Prochaines échéances</h2>${ech.slice(0, 12).map(e => `<div style="padding:2px 0">${fmtD(e.date)} · ${esc(e.p)} · ${esc(e.l)}</div>`).join('')}` : ''}
  <div class="foot"><span>ASSDCA · 8 rue Léon Rogé, 76200 Dieppe · SIRET 792 667 743 00035</span><span>Agrément sécurité civile n° 76D-2014-03-ADSC</span></div>`;
}

/* ---------- Recherche ---------- */
function search(q) {
  const box = document.getElementById('sres');
  if (!box) return;
  q = q.trim().toLowerCase();
  if (q.length < 2) { box.hidden = true; return; }
  const res = [];
  allProjects().forEach(p => { if (p.data.nom.toLowerCase().includes(q)) res.push(`<a href="#/projet/${p.key}"><b>${esc(p.data.nom)}</b><small>Projet · ${esc(p.data.pole || '')}</small></a>`); });
  allTasks(t => t.titre.toLowerCase().includes(q)).slice(0, 8).forEach(({ t, p }) => res.push(`<a href="#/projet/${p.key}/taches">${esc(t.titre)}<small>Tâche · ${esc(p.data.nom)}</small></a>`));
  persons().filter(x => x.nom.toLowerCase().includes(q)).slice(0, 5).forEach(x => res.push(`<a href="#/personne/${x.id}">${esc(x.nom)}<small>Personne</small></a>`));
  box.innerHTML = res.join('') || '<span class="muted" style="padding:8px 10px;display:block">Aucun résultat</span>';
  box.hidden = false;
}

/* ---------- Rendu ---------- */
function render() {
  const app = document.getElementById('app');
  if (!S.loaded) return;
  const active = document.activeElement;
  const keep = active && active.id && ['q', 'faits', 'attention', 'cr'].includes(active.id) ? { id: active.id, v: active.value, s: active.selectionStart } : null;
  const saved = {};
  ['faits', 'attention', 'cr'].forEach(id => { const el = document.getElementById(id); if (el && el.dataset.dirty) saved[id] = el.value; });
  const views = { agenda: vAgenda, ca: vCA, home: vHome, projets: vProjets, 'mes-taches': vMesTaches, taches: vTaches, reunions: vReunions, personnes: vPersonnes, synthese: vSynthese, nouveau: vNouveau, projet: vProjet, parametres: vParametres, personne: vPersonne };
  if ((S.route.name === 'parametres' || S.route.name === 'nouveau') && !isAdm()) S.route = { name: 'home' };
  app.innerHTML = (views[S.route.name] || vHome)();
  Object.entries(saved).forEach(([id, v]) => { const el = document.getElementById(id); if (el) { el.value = v; el.dataset.dirty = '1'; } });
  if (keep) { const el = document.getElementById(keep.id); if (el) { el.value = keep.v; el.focus(); try { el.setSelectionRange(keep.s, keep.s); } catch (e) { /* champ sans sélection */ } } }
  hydratePhotos();
}

/* ---------- Actions ---------- */
const K = () => S.route.key;
const P = () => S.projects.get(K());
const A = {
  guardShow: () => openForm({ title: 'Éléments suspects', submit: 'Fermer', fields: [{ n: 'x', t: 'info', html: `<p class="muted" style="margin:0 0 10px;font-size:13px">Ces textes ont été repérés par la garde de sécurité au chargement. Ils sont affichés sans être exécutés. Corrigez-les ou supprimez l'élément concerné ; si vous ne les reconnaissez pas, prévenez le président.</p>${(S.guardIssues || []).map(g => `<div class="kv" style="align-items:flex-start"><span style="font-size:12.5px">${esc(g.path)}</span><b style="font-weight:600;font-size:13px">${esc(g.reason)}<br><span class="muted" style="font-weight:400">« ${esc(g.extrait)} »</span></b></div>`).join('')}` }], onSubmit: () => {} }),
  logout: () => { if (confirm('Se déconnecter de l\'application ?')) store.logout(); },
  resetDemo: () => { if (confirm('Effacer toutes les données de démonstration de ce navigateur ?')) { localStorage.removeItem(DemoStore.KEY); location.hash = '#/'; location.reload(); } },
  fpole: el => { S.filt.pole = el.dataset.v; render(); },
  quickTask: () => taskForm(S.route.name === 'projet' ? K() : null, null, S.route.name === 'projet' ? {} : { respId: S.meId }),
  newTask: el => taskForm(K(), null, { lotId: el.dataset.lot || '' }),
  editTask: el => { const p = S.projects.get(el.dataset.k); const t = tasksOf(p.data).find(x => x.id === el.dataset.t); if (!canEdit(p)) { toast(`${p.data.verrou.nom} modifie ce projet : lecture seule.`, true); return; } taskForm(p.key, t); },
  editProject: () => editProject(K()),
  newLot: () => lotForm(K()),
  editLot: el => lotForm(K(), (P().data.lots || []).find(l => l.id === el.dataset.id)),
  newJalon: () => jalonForm(K()),
  editJalon: el => jalonForm(K(), (P().data.jalons || []).find(j => j.id === el.dataset.id)),
  newReunion: () => reunionForm(K()),
  newReunionGlobal: () => openForm({ title: 'Pour quel projet ?', fields: [{ n: 'k', l: 'Projet', t: 'select', o: activeProjects().map(p => [p.key, p.data.nom]), full: true }], submit: 'Continuer', onSubmit: v => { go(`#/projet/${v.k}/reunions`); setTimeout(() => reunionForm(v.k), 50); } }),
  editReunion: el => reunionForm(K(), P().data.reunions.find(r => r.id === el.dataset.id)),
  saveCR: el => { const v = document.getElementById('cr').value; act(() => mutateProject(K(), d => { d.reunions.find(r => r.id === el.dataset.id).pointsAbordes = v; }, 'a saisi le compte rendu d\'une réunion'), 'Compte rendu enregistré'); },
  newAction: el => actionForm(K(), el.dataset.id),
  editAction: el => actionForm(K(), el.dataset.r, P().data.reunions.find(r => r.id === el.dataset.r).actions.find(a => a.id === el.dataset.id)),
  meteo: el => act(() => mutateProject(K(), d => { d.meteo = el.dataset.v; }, `a indiqué la météo « ${METEO[el.dataset.v][0]} »`)),
  savePoint: () => { const f = document.getElementById('faits').value, a = document.getElementById('attention').value; act(() => mutateProject(K(), d => { d.faitsMarquants = f; d.pointsAttention = a; d.pointMaj = today(); }, 'a mis à jour le point d\'avancement'), 'Point d\'avancement enregistré'); },
  upload: el => uploadForm(K(), el && el.dataset.v),
  reloadDocs: () => { delete S.docs[K()]; render(); },
  newMembre: () => membreForm(K()),
  removeMembre: el => { if (confirm('Retirer cette personne de l\'équipe ? Elle n\'aura plus accès à ce projet.')) act(async () => { await mutateProject(K(), d => { d.equipe = (d.equipe || []).filter(m => m.personId !== el.dataset.id); }, `a retiré ${pname(el.dataset.id)} de l'équipe`); await unshareProject(K(), el.dataset.id); }, 'Membre retiré'); },
  newFin: () => financementForm(K()),
  editFin: el => financementForm(K(), P().data.financements.find(f => f.id === el.dataset.id)),
  editDepenses: () => openForm({ title: 'Dépenses engagées', fields: [{ n: 'depensesEngagees', l: 'Montant engagé (€)', t: 'number', full: true }], values: P().data, onSubmit: v => act(() => mutateProject(K(), d => { d.depensesEngagees = v.depensesEngagees; }, 'a mis à jour les dépenses engagées')) }),
  newPart: () => partenaireForm(K()),
  editPart: el => partenaireForm(K(), P().data.partenaires.find(x => x.id === el.dataset.id)),
  newPerson: () => personForm(),
  editPerson: el => personForm(person(el.dataset.id)),
  selPerson: el => { S.route.sel = el.dataset.id; if (S.route.name !== 'personnes') go('#/personnes'); setTimeout(() => { S.route.sel = el.dataset.id; render(); }, 0); },
  refreshP: () => refreshProject(K()).then(render),
  goP: el => go(`#/projet/${el.dataset.k}`),
  print: () => { buildPrint(); setTimeout(() => window.print(), 300); },
  addAccess: () => accessForm(),
  approveReq: el => { const d = (S.ann.demandesAcces || []).find(x => x.email === el.dataset.e); accessForm({ nom: d.nom, email: d.email, droit: 'write' }); },
  refuseReq: el => { if (confirm('Refuser la demande de ' + el.dataset.e + ' ?')) act(() => mutateAnn(a => { a.demandesAcces = (a.demandesAcces || []).filter(x => x.email !== el.dataset.e); }), 'Demande refusée'); },
  removeAcces: el => { const x = persons().find(y => y.id === el.dataset.id); if (!confirm(`Retirer l'accès de ${x.nom} à l'application ? Ses droits sur le dossier SharePoint des projets seront aussi retirés.`)) return; act(async () => {
    await mutateAnn(a => { const y = a.personnes.find(z => z.id === x.id); delete y.acces; });
    const em = (x.email || '').toLowerCase(); let left = 0;
    for (const item of [undefined, ...[...S.projects.keys()]]) { try { for (const g of (await store.listAccess(item)).filter(g => !g.inherited && (g.email || '').toLowerCase() === em)) { try { await store.revoke(g.id, item); } catch (e) { left++; } } } catch (e) { /* dossier inaccessible */ } }
    S.access = null; S.paccess = null;
    if (left) toast(`Accès à l'application retiré. ${left} droit(s) SharePoint n'ont pas pu être retirés : seuls les propriétaires du dossier le peuvent.`, true);
  }, x.nom + ' n\'a plus accès'); },
  validerTask: el => validerTask(el.dataset.k, el.dataset.t),
  renvoyerTask: el => renvoyerTask(el.dataset.k, el.dataset.t),
  addMenu: () => addMenu(),
  addTask: () => { document.getElementById('modal-root').innerHTML = ''; taskForm(S.route.name === 'projet' ? K() : null, null, S.route.name === 'projet' ? {} : { respId: S.meId }); },
  addReunion: () => { document.getElementById('modal-root').innerHTML = ''; pickProject('Nouvelle réunion', k => reunionForm(k)); },
  addDoc: () => { document.getElementById('modal-root').innerHTML = ''; pickProject('Déposer un document', k => uploadForm(k)); },
  addProjet: () => { document.getElementById('modal-root').innerHTML = ''; location.hash = '#/nouveau'; },
  doneTask: el => toggleTask(el.dataset.k, el.dataset.t, true),
  reportTask: el => {
    const k = el.dataset.k, t0 = tasksOf(S.projects.get(k).data).find(x => x.id === el.dataset.t);
    openForm({ title: 'Reporter la tâche', submit: 'Reporter', values: { date: addDays(today(), 7) }, fields: [{ n: 'i', t: 'info', html: `<p style="margin:0">« ${esc(t0.titre)} » · prévue le ${fmtD(tEnd(t0))}</p>` }, { n: 'date', l: 'Nouvelle échéance', t: 'date', req: true, full: true }],
      onSubmit: v => planChange(k, d => { const t = d.taches.find(x => x.id === t0.id); if (t.debut && v.date >= t.debut) t.duree = days(t.debut, v.date) + 1; else { if (t.debut) t.debut = v.date; t.duree = t.debut ? 1 : t.duree; } t.echeance = v.date; return [t.id]; }, `a reporté la tâche « ${t0.titre} » au ${fmtD(v.date)}`, 'Tâche reportée') });
  },
  calSel: el => { S.cal.sel = el.dataset.v; render(); },
  calF: el => { S.cal.f = el.dataset.v; render(); },
  calMove: el => { const n = +el.dataset.v; if (!n) { S.cal.m = today().slice(0, 7); S.cal.sel = today(); } else { const [y, m] = S.cal.m.split('-').map(Number); const dd = new Date(y, m - 1 + n, 1); S.cal.m = isoDay(dd).slice(0, 7); } render(); },
  caGo: el => { S.caI = (S.caI || 0) + Number(el.dataset.v); render(); },
  caFull: () => { const e = document.documentElement; if (document.fullscreenElement) document.exitFullscreen(); else if (e.requestFullscreen) e.requestFullscreen().catch(() => {}); },
  selR: el => { S.selR[K()] = el.dataset.id; render(); },
  allR: () => { S.allR[K()] = !S.allR[K()]; render(); },
  docF: el => { S.docF[K()] = el.dataset.v; render(); },
  docsAll: () => { S.allD[K()] = !S.allD[K()]; render(); },
  lotF: el => { S.lotF[K()] = el.dataset.v; render(); },
  tSeg: el => { S.tSeg[K()] = el.dataset.v; render(); },
  jump: el => { const x = document.getElementById(el.dataset.v); if (x) { x.scrollIntoView({ block: 'start' }); window.scrollBy(0, -70); } },
  openVolet: el => { const v = el.dataset.v; S.volets.add(v); saveVolets(); render(); const x = document.getElementById('v-' + v); if (x) { x.scrollIntoView({ block: 'start' }); window.scrollBy(0, -70); } },
  toggleVolet: el => { const v = el.dataset.v; if (S.volets.has(v)) S.volets.delete(v); else S.volets.add(v); saveVolets(); render(); },
  voletsAll: el => { S.volets = new Set(el.dataset.v === '1' ? ['synthese', 'taches', 'planning', 'reunions', 'documents', 'equipe', 'finances', 'partenaires', 'historique'] : []); saveVolets(); render(); },
  closeProject: () => closeForm(K()),
  hideNews: () => { S.newsHidden = K(); render(); },
  syncCal: () => syncCal(false),
  enablePhotos: () => store.enablePhotos(),
  createFiche: el => act(async () => {
    const email = el.dataset.email.toLowerCase();
    await mutateAnn(a => { if (!a.personnes.some(x => (x.email || '').toLowerCase() === email)) a.personnes.push({ id: uid(), nom: el.dataset.nom, email, statut: '', fonction: '' }); });
    go(`#/personne/${byEmail(email).id}`);
  }, 'Fiche créée'),
  forceUpdate: async () => { try { sessionStorage.removeItem('assdca_maj'); } catch (e) { /* rien */ } const v = APP_VERSION; await checkUpdate(); setTimeout(() => { if (APP_VERSION === v && !document.getElementById('maj')) toast('Vous avez déjà la dernière version.'); }, 800); },
  openPerson: el => go(`#/personne/${el.dataset.id}`),
  linkProject: el => linkProjectForm(el.dataset.id),
  unlinkProject: el => { if (confirm(`Retirer ${pname(el.dataset.id)} de ce projet ? Il ou elle n'y aura plus accès.`)) act(async () => { await mutateProject(el.dataset.k, d => { d.equipe = (d.equipe || []).filter(m => m.personId !== el.dataset.id); }, `a retiré ${pname(el.dataset.id)} de l'équipe`); await releaseLock(el.dataset.k); await unshareProject(el.dataset.k, el.dataset.id); }, 'Retiré du projet'); },
  invite: el => sendInvite(el.dataset.email, el.dataset.nom, el.dataset.all === '1'),
  reloadAccess: () => { S.access = null; S.paccess = null; render(); },
  revokeP: el => { if (confirm(`Retirer l'accès de ${el.dataset.n} à ce projet ?`)) act(async () => {
    try { await store.revoke(el.dataset.id, el.dataset.k); } catch (e) { if (e.code === 403) throw { msg: 'Seuls les propriétaires du dossier SharePoint peuvent retirer des accès.' }; throw e; }
    const ac = (S.paccess || []).find(x => x.p.key === el.dataset.k); const a = ac && ac.list.find(x => x.id === el.dataset.id);
    const pe = a && persons().find(x => (x.email || '').toLowerCase() === a.email);
    if (pe) await mutateProject(el.dataset.k, d => { d.equipe = (d.equipe || []).filter(m => m.personId !== pe.id); }, `a retiré ${pe.nom} de l'équipe`);
    S.access = null; S.paccess = null;
  }, 'Accès retiré'); },
  revokeAccess: el => { if (confirm(`Retirer l'accès de ${el.dataset.n} ?`)) act(async () => { try { await store.revoke(el.dataset.id); } catch (e) { if (e.code === 403) throw { msg: 'Seuls les propriétaires du dossier SharePoint peuvent retirer des accès.' }; throw e; } S.access = null; }, 'Accès retiré'); }
};

let gdrag = null, suppressClick = false;
document.addEventListener('pointerdown', e => {
  const b = e.target.closest && e.target.closest('.gb[data-lot], .gb[data-task]');
  if (!b) return;
  const lane = b.parentElement, br = b.getBoundingClientRect();
  gdrag = { b, x0: e.clientX, w: lane.getBoundingClientRect().width, total: +b.dataset.total, left0: parseFloat(b.style.left), width0: parseFloat(b.style.width), edge: e.clientX > br.right - 12 ? 'end' : 'move', moved: false, id: b.dataset.lot || b.dataset.task, kind: b.dataset.task ? 'task' : 'lot' };
  try { b.setPointerCapture(e.pointerId); } catch (err) { /* sans capture */ }
});
document.addEventListener('pointermove', e => {
  if (!gdrag) return;
  const dx = e.clientX - gdrag.x0;
  if (Math.abs(dx) > 4) gdrag.moved = true;
  if (!gdrag.moved) return;
  const dp = dx / gdrag.w * 100;
  if (gdrag.edge === 'move') gdrag.b.style.left = (gdrag.left0 + dp) + '%';
  else gdrag.b.style.width = Math.max(1.5, gdrag.width0 + dp) + '%';
});
document.addEventListener('pointerup', e => {
  if (!gdrag) return;
  const g = gdrag; gdrag = null;
  if (!g.moved) return;
  suppressClick = true; setTimeout(() => { suppressClick = false; }, 400);
  const n = Math.round((e.clientX - g.x0) / g.w * g.total);
  if (!n) { render(); return; }
  const key = S.route.key;
  const pl = Math.abs(n) > 1 ? 's' : '';
  if (g.kind === 'task') {
    return planChange(key, d => {
      const t = d.taches.find(x => x.id === g.id);
      const a = t.debut || t.echeance, b = tEnd(t) || a;
      if (!t.duree) t.duree = days(a, b) + 1;
      if (g.edge === 'move') t.debut = addDays(a, n);
      else { t.debut = a; t.duree = Math.max(1, t.duree + n); }
      t.echeance = addDays(t.debut, t.duree - 1);
      return [t.id];
    }, `a ${g.edge === 'move' ? 'décalé' : 'changé la durée de'} une tâche de ${Math.abs(n)} jour${pl}`);
  }
  const lotTasks = tasksOf(S.projects.get(key).data).filter(t => t.lotId === g.id && (t.debut || t.echeance) && t.statut !== 'termine');
  if (lotTasks.length && g.edge === 'move') {
    return planChange(key, d => {
      const ids = [];
      for (const t of d.taches.filter(t => t.lotId === g.id && (t.debut || t.echeance) && t.statut !== 'termine')) {
        const a = t.debut || t.echeance, b = tEnd(t) || a;
        if (!t.duree) t.duree = days(a, b) + 1;
        t.debut = addDays(a, n); t.echeance = addDays(t.debut, t.duree - 1); ids.push(t.id);
      }
      return ids;
    }, `a décalé une phase et ses tâches de ${Math.abs(n)} jour${pl}`);
  }
  if (lotTasks.length) { render(); toast('Les dates d\'une phase suivent ses tâches : changez la durée des tâches.'); return; }
  act(() => mutateProject(key, d => {
    const l = d.lots.find(x => x.id === g.id);
    const a = l.debut || d.debut, b = l.fin || d.cible;
    if (g.edge === 'move') { l.debut = addDays(a, n); l.fin = addDays(b, n); }
    else { l.fin = addDays(b, n); if (l.fin < a) l.fin = a; l.debut = a; }
  }, `a ${g.edge === 'move' ? 'décalé' : 'modifié la fin de'} un lot de ${Math.abs(n)} jour${Math.abs(n) > 1 ? 's' : ''}`));
});
document.addEventListener('click', e => {
  if (suppressClick) { suppressClick = false; e.preventDefault(); return; }
  const el = e.target.closest('[data-a]');
  if (!el || el.disabled) return;
  if (el.tagName === 'A' && el.dataset.a !== 'selPerson') return;
  const ln = e.target.closest('a[href]'); if (ln && ln !== el && el.contains(ln)) return;
  if (el.closest('input[type=checkbox]')) return;
  e.preventDefault();
  const fn = A[el.dataset.a];
  if (fn) fn(el, e);
});
document.addEventListener('change', e => {
  const el = e.target;
  if (el.dataset.chg === 'toggleTask') toggleTask(el.dataset.k, el.dataset.t, el.checked);
  if (el.id === 'calauto') { if (el.checked) syncCal(false); else { try { localStorage.removeItem(CAL_KEY()); } catch (err) { /* rien */ } toast('Mise à jour automatique désactivée'); } }
  if (el.dataset.chg === 'setAcces') { act(() => mutateAnn(a => { a.personnes.find(z => z.id === el.dataset.id).acces = el.value; }), 'Accès modifié'); return; }
  if (el.dataset.chg === 'setRole') act(async () => { try { await store.setRole(el.dataset.id, el.value); } catch (e) { if (e.code === 403) throw { msg: 'Seuls les propriétaires du dossier SharePoint peuvent modifier les accès.' }; throw e; } S.access = null; }, 'Droit modifié');
  if (el.classList.contains('fsel')) { S.filt[el.dataset.f] = el.value; render(); }
  if (el.id === 'cadate') act(() => mutateAnn(a => { a.reglages.prochainCA = el.value; }), 'Date du CA enregistrée');
  if (el.name === 'modele' && el.form && el.form.id === 'newp') el.form.elements.lots.value = MODELES[el.value].join('\n');
});
document.addEventListener('input', e => {
  if (e.target.id === 'q') search(e.target.value);
  if (['faits', 'attention', 'cr'].includes(e.target.id)) e.target.dataset.dirty = '1';
});
document.addEventListener('submit', e => { if (e.target.id === 'newp') { e.preventDefault(); createProject(e.target); } });
document.addEventListener('focusout', e => { if (e.target.id === 'q') setTimeout(() => { const b = document.getElementById('sres'); if (b) b.hidden = true; }, 200); });
document.addEventListener('keydown', e => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') { const q = document.getElementById('q'); if (q) { e.preventDefault(); q.focus(); } return; }
  if (S.route.name === 'ca' && !document.getElementById('modal-root').innerHTML && (e.key === 'ArrowRight' || e.key === 'ArrowLeft' || e.key === ' ')) { e.preventDefault(); S.caI = (S.caI || 0) + (e.key === 'ArrowLeft' ? -1 : 1); render(); return; }
  if (e.key !== 'Escape') return;
  const mr = document.getElementById('modal-root');
  if (mr.innerHTML) { mr.innerHTML = ''; return; }
  if (S.route.name === 'projet' && S.route.tab && document.querySelector('.cmp-ovl')) location.hash = '#/projet/' + S.route.key;
});
document.addEventListener('mousedown', e => { if (e.target.dataset && e.target.dataset.cmpclose) location.hash = '#/projet/' + S.route.key; });

// Glisser-déposer des tâches entre colonnes
document.addEventListener('dragstart', e => { const c = e.target.closest && e.target.closest('[data-drag]'); if (c) e.dataTransfer.setData('text/plain', c.dataset.drag); });
document.addEventListener('dragover', e => { const col = e.target.closest && e.target.closest('[data-drop]'); if (col) { e.preventDefault(); col.classList.add('over'); } });
document.addEventListener('dragleave', e => { const col = e.target.closest && e.target.closest('[data-drop]'); if (col) col.classList.remove('over'); });
document.addEventListener('drop', e => {
  const col = e.target.closest && e.target.closest('[data-drop]');
  if (!col) return;
  e.preventDefault();
  const [key, tid] = e.dataTransfer.getData('text/plain').split('|');
  const st = col.dataset.drop;
  if (key && tid) { const p = S.projects.get(key), t0 = tasksOf(p.data).find(x => x.id === tid); const s2 = st === 'termine' && t0.statut !== 'termine' ? doneStatus(p, t0) : st;
    act(() => mutateProject(key, d => { const t = d.taches.find(x => x.id === tid); t.statut = s2; t.termineLe = s2 === 'termine' ? today() : ''; if (s2 === 'avalider') t.rendu = { par: S.meId, le: today() }; }, `a passé une tâche à « ${STATUTS[s2]} »`), s2 !== st ? 'Tâche transmise au pilote pour validation' : undefined); }
});

// Actualisation automatique (verrous et modifications des autres)
setInterval(async () => {
  if (document.hidden || !S.loaded || document.getElementById('modal-root').innerHTML) return;
  if (document.activeElement && ['TEXTAREA', 'INPUT', 'SELECT'].includes(document.activeElement.tagName)) return;
  try {
    const list = await store.listProjects(S.ann.index);
    let changed = false;
    list.filter(canSee).forEach(p => { const c = S.projects.get(p.key); if (!c || c.etag !== p.etag) { S.projects.set(p.key, p); changed = true; } });
    if (changed) render();
  } catch (e) { /* hors ligne */ }
}, 90000);
window.addEventListener('pagehide', () => { if (S.route.name === 'projet') releaseLock(S.route.key); });

/* ---------- Écrans d'accueil ---------- */
function loginScreen(err) {
  const li = (i, t, d) => `<div class="li"><span class="ic">${ic(i)}</span><span><b>${t}</b><br><span class="muted">${d}</span></span></div>`;
  document.getElementById('app').innerHTML = `<div class="login"><div class="box">
    <div class="a"><img src="logo.png" alt="Logo ASSDCA"><div><h1 style="font-size:28px;font-weight:800">Suivi des projets</h1><p class="muted" style="font-size:15px">Connectez-vous avec votre compte Microsoft 365 de l'ASSDCA.</p></div>
    ${err ? `<p style="color:#B42318;font-size:14px;margin:0">${esc(err)}</p>` : ''}
    <button class="btn p" id="login" style="width:100%;max-width:340px;min-height:54px;font-size:16px">Se connecter avec Microsoft 365</button>
    <span class="muted" style="font-size:13px">Un accès manquant ? Contactez le président de l'association.</span><span class="muted" style="font-size:11px">version ${APP_VERSION}</span></div>
    <div class="b">${li('users', 'Votre compte, vos droits', 'Chacun se connecte avec son compte. Les droits du dossier SharePoint s’appliquent : consultation ou modification.')}${li('folder', 'Les données restent chez nous', 'Tout est enregistré dans le dossier SharePoint de l’association. Rien n’est stocké ailleurs.')}${li('check', 'Partout', 'Ordinateur, tablette ou téléphone : ajoutez l’application à votre écran d’accueil.')}${li('alert', 'Sans conflit', 'Un projet modifié par quelqu’un d’autre est signalé, et rien n’est écrasé.')}</div>
  </div></div>`;
  document.getElementById('login').onclick = () => store.login();
}

function fatal(msg, detail) {
  document.getElementById('app').innerHTML = `<div class="login"><div class="box"><div class="a"><img src="logo.png" alt="Logo ASSDCA"><h1 style="font-size:24px">Connexion au dossier impossible</h1><p class="muted" style="font-size:15px">${esc(msg)}</p>${detail ? `<p style="font-size:12.5px;color:#475467;background:#F2F4F7;border-radius:10px;padding:10px 12px;text-align:left;word-break:break-word;margin:0">${esc(detail)}</p>` : ''}<button class="btn p" id="retry">Réessayer</button><span class="muted" style="font-size:11px">version ${APP_VERSION}</span>${DEMO ? '' : '<button class="btn" id="lo">Se déconnecter</button>'}</div></div></div>`;
  const lo = document.getElementById('lo'); if (lo) lo.onclick = () => store.logout();
  const rt = document.getElementById('retry'); if (rt) rt.onclick = () => location.reload();
}

/* ---------- Calendrier ---------- */
function myAgenda() {
  const out = [];
  allTasks(t => t.respId === S.meId && t.statut !== 'termine' && t.echeance).forEach(({ t, p }) => out.push({ kind: 't', id: t.id, titre: 'Échéance : ' + t.titre, projet: p.data.nom, date: t.echeance }));
  activeProjects().forEach(p => (p.data.reunions || []).forEach(r => { if (r.date >= addDays(today(), -7) && (r.participants || []).includes(S.meId)) out.push({ kind: 'r', id: r.id, titre: (r.titre || r.type) + ' · ' + p.data.nom, projet: p.data.nom, date: r.date, heure: r.heure, lieu: r.lieu }); }));
  return out;
}
function graphEvents() {
  return myAgenda().map(x => {
    const body = { contentType: 'text', content: `Projet : ${x.projet}\nSuivi des projets ASSDCA : ${appUrl()}` };
    if (x.kind === 'r' && x.heure) {
      const st = `${x.date}T${x.heure}:00`; const [h, m] = x.heure.split(':').map(Number); const e = new Date(2000, 0, 1, h, m + 90);
      return { subject: x.titre, body, start: { dateTime: st, timeZone: 'Europe/Paris' }, end: { dateTime: `${x.date}T${pad(e.getHours())}:${pad(e.getMinutes())}:00`, timeZone: 'Europe/Paris' }, location: { displayName: x.lieu || '' }, isReminderOn: true, reminderMinutesBeforeStart: 60 };
    }
    return { subject: x.titre, body, isAllDay: true, showAs: 'free', start: { dateTime: `${x.date}T00:00:00`, timeZone: 'Europe/Paris' }, end: { dateTime: `${addDays(x.date, 1)}T00:00:00`, timeZone: 'Europe/Paris' }, location: { displayName: x.lieu || '' }, isReminderOn: true, reminderMinutesBeforeStart: 960 };
  });
}
function downloadIcs() {
  const L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//ASSDCA//Suivi des projets//FR', 'CALSCALE:GREGORIAN', 'X-WR-CALNAME:Projets ASSDCA'];
  const e = s => String(s || '').replace(/[\\;,]/g, m => '\\' + m).replace(/\n/g, '\\n');
  const stamp = new Date().toISOString().replace(/[-:]/g, '').slice(0, 15) + 'Z';
  myAgenda().forEach(x => {
    L.push('BEGIN:VEVENT', `UID:${x.kind}-${x.id}@assdca`, `DTSTAMP:${stamp}`, `SUMMARY:${e(x.titre)}`, `DESCRIPTION:${e('Projet : ' + x.projet)}`);
    if (x.kind === 'r' && x.heure) { const d = x.date.replace(/-/g, ''); const [h, m] = x.heure.split(':').map(Number); const end = new Date(2000, 0, 1, h, m + 90); L.push(`DTSTART:${d}T${pad(h)}${pad(m)}00`, `DTEND:${d}T${pad(end.getHours())}${pad(end.getMinutes())}00`); }
    else L.push(`DTSTART;VALUE=DATE:${x.date.replace(/-/g, '')}`, `DTEND;VALUE=DATE:${addDays(x.date, 1).replace(/-/g, '')}`);
    if (x.lieu) L.push(`LOCATION:${e(x.lieu)}`);
    L.push('END:VEVENT');
  });
  L.push('END:VCALENDAR');
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([L.join('\r\n')], { type: 'text/calendar' }));
  a.download = 'echeances-projets-assdca.ics'; document.body.appendChild(a); a.click(); a.remove();
}
const CAL_KEY = () => 'assdca_cal_' + S.user.email;
async function syncCal(quiet) {
  try {
    const n = await store.syncCalendar(graphEvents(), quiet);
    try { localStorage.setItem(CAL_KEY(), JSON.stringify({ on: true, last: Date.now() })); } catch (e) { /* stockage indisponible */ }
    if (!quiet) toast(`${n} échéance${n > 1 ? 's' : ''} et réunion${n > 1 ? 's' : ''} dans votre calendrier Outlook « Projets ASSDCA »`);
  } catch (e) {
    if (quiet) return;
    if (e && e.code === 'demo') { downloadIcs(); return; }
    toast((e && e.msg) || 'Synchronisation avec Outlook impossible.', true);
  }
}
function autoSync() {
  if (DEMO) return;
  let c = null; try { c = JSON.parse(localStorage.getItem(CAL_KEY())); } catch (e) { /* rien */ }
  if (c && c.on && Date.now() - (c.last || 0) > 6 * 3600e3) syncCal(true);
}

/* ---------- Récapitulatif hebdomadaire et sauvegarde ---------- */
function recapFiles() {
  const lim = addDays(today(), 14), files = [];
  persons().filter(pe => pe.email && pe.recap !== false).forEach(pe => {
    const ts = allTasks(t => t.respId === pe.id && t.statut !== 'termine' && t.echeance && t.echeance <= lim).sort((a, b) => a.t.echeance.localeCompare(b.t.echeance));
    const rs = [];
    activeProjects().forEach(p => (p.data.reunions || []).forEach(r => { if (r.date >= today() && r.date <= addDays(today(), 7) && (r.participants || []).includes(pe.id)) rs.push({ r, p }); }));
    if (!ts.length && !rs.length) return;
    const li = (d, t, sub, red) => `<tr><td style="padding:6px 10px 6px 0;white-space:nowrap;color:${red ? '#B42318' : '#1C1C68'};font-weight:700">${fmtD(d)}</td><td style="padding:6px 0">${esc(t)}<br><span style="color:#475467;font-size:13px">${esc(sub)}</span></td></tr>`;
    const late = ts.filter(x => isLate(x.t));
    const html = `<div style="font-family:Arial,sans-serif;color:#101828;font-size:14px;max-width:620px">
<p>Bonjour ${esc(pe.nom.split(' ')[0])},</p><p>Voici le point sur vos projets ASSDCA (situation au ${fmtD(today())}).</p>
${late.length ? `<h3 style="color:#B42318;font-size:15px;margin:18px 0 6px">En retard · ${late.length}</h3><table style="border-collapse:collapse">${late.map(x => li(x.t.echeance, x.t.titre, x.p.data.nom, true)).join('')}</table>` : ''}
${ts.length - late.length ? `<h3 style="color:#1C1C68;font-size:15px;margin:18px 0 6px">À rendre dans les deux semaines · ${ts.length - late.length}</h3><table style="border-collapse:collapse">${ts.filter(x => !isLate(x.t)).map(x => li(x.t.echeance, x.t.titre, x.p.data.nom)).join('')}</table>` : ''}
${rs.length ? `<h3 style="color:#1C1C68;font-size:15px;margin:18px 0 6px">Réunions de la semaine · ${rs.length}</h3><table style="border-collapse:collapse">${rs.map(({ r, p }) => li(r.date, (r.titre || r.type) + (r.heure ? ' · ' + r.heure.replace(':', ' h ') : ''), p.data.nom)).join('')}</table>` : ''}
<p style="margin-top:20px"><a href="${appUrl()}" style="background:#1C1C68;color:#fff;padding:10px 16px;border-radius:8px;text-decoration:none;font-weight:700">Ouvrir le suivi des projets</a></p>
<p style="color:#475467;font-size:12px;margin-top:20px">ASSDCA · Secourir, Aider, Protéger — message envoyé automatiquement chaque semaine.</p></div>`;
    files.push({ name: pe.email.toLowerCase() + '.html', html });
  });
  return files;
}
let recapTimer = null;
function scheduleRecap() {
  if (!store.listed && !DEMO) return;
  clearTimeout(recapTimer);
  recapTimer = setTimeout(() => { store.writeRecaps(recapFiles()).catch(() => { /* droits insuffisants */ }); }, 8000);
}
async function backupIfNeeded() {
  if (DEMO || !store.listed) return;
  try { await store.monthlyBackup({ date: new Date().toISOString(), par: S.user.nom, annuaire: S.ann, projets: [...S.projects.values()].map(p => ({ key: p.key, data: p.data })) }); } catch (e) { /* sauvegarde au prochain passage */ }
}

/* ---------- Mise à jour automatique ---------- */
function editing() {
  const a = document.activeElement;
  return !!document.getElementById('modal-root').innerHTML || (a && ['TEXTAREA', 'INPUT', 'SELECT'].includes(a.tagName) && a.id !== 'q');
}
async function checkUpdate() {
  let v = 0;
  try { v = (await (await fetch('version.json?t=' + Date.now(), { cache: 'no-store' })).json()).version || 0; } catch (e) { return; }
  if (v <= APP_VERSION) return;
  const url = location.origin + location.pathname.replace(/index\.html$/, '') + '?v=' + v + location.hash;
  let tried = ''; try { tried = sessionStorage.getItem('assdca_maj'); } catch (e) { /* stockage indisponible */ }
  if (tried !== String(v) && !editing()) {
    try { sessionStorage.setItem('assdca_maj', String(v)); } catch (e) { /* stockage indisponible */ }
    location.replace(url);
    return;
  }
  if (!document.getElementById('maj')) {
    const b = document.createElement('div');
    b.id = 'maj';
    b.style.cssText = 'position:fixed;left:50%;top:12px;transform:translateX(-50%);z-index:70;background:#1C1C68;color:#fff;border-radius:12px;padding:10px 14px;display:flex;gap:12px;align-items:center;font-size:14px;box-shadow:0 8px 24px rgba(0,0,0,.25)';
    b.innerHTML = '<span>Une nouvelle version de l\'application est disponible.</span>';
    const btn = document.createElement('button');
    btn.className = 'btn sm'; btn.textContent = 'Mettre à jour';
    btn.onclick = () => location.replace(url);
    b.appendChild(btn); document.body.appendChild(b);
  }
}
setInterval(checkUpdate, 300000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) checkUpdate(); });

/* ---------- Démarrage ---------- */
function pendingScreen(ok) {
  document.getElementById('app').innerHTML = `<div class="login"><div class="box"><div class="a"><img src="logo.png" alt="Logo ASSDCA"><h1 style="font-size:24px">Accès en attente d'approbation</h1><p class="muted" style="font-size:15px">${ok ? `Bonjour ${esc(S.user.nom)}, votre demande d'accès au suivi des projets a bien été transmise. Un administrateur doit l'approuver : vous pourrez ensuite vous connecter.` : `Bonjour ${esc(S.user.nom)}, votre compte n'a pas accès au suivi des projets. Demandez l'accès au président de l'association.`}</p><button class="btn" id="lo">Se déconnecter</button></div></div></div>`;
  document.getElementById('lo').onclick = () => store.logout();
}
async function start() {
  S.route = parseRoute();
  checkUpdate();
  try {
    S.user = await store.init();
    if (!S.user) { loginScreen(sessionStorage.getItem('assdca_idle') ? 'Vous avez été déconnecté après 30 minutes d\'inactivité.' : undefined); sessionStorage.removeItem('assdca_idle'); return; }
    if (!DEMO) GUARD.idle(30, () => { try { sessionStorage.setItem('assdca_idle', '1'); } catch (e) { /* rien */ } store.logout(); });
    await loadAll();
    if (S.pending) return;
    if (S.route.name === 'projet') { enterProject(S.route.key); refreshProject(S.route.key); }
    render();
    scheduleRecap(); backupIfNeeded(); autoSync();
  } catch (e) {
    console.error(e);
    if (e && e.errorCode) { loginScreen('La connexion a échoué. Réessayez.'); return; }
    const detail = `Étape : ${S.step || 'démarrage'} · code : ${(e && (e.code || e.errorCode || e.name)) || '?'} · ${(e && (e.msg || e.message || e.errorMessage)) || String(e)}`;
    fatal(e && e.code === 403 ? 'Votre compte n\'a pas accès au dossier SharePoint des projets. Demandez au président de vous donner l\'accès.' : e && e.code === 404 ? 'Le dossier SharePoint indiqué dans config.js est introuvable.' : (e && e.msg) || 'Erreur inattendue.', detail);
  }
}
start();
})();
