/* Garde de sécurité commune aux applications ASSDCA
   - refuse d'afficher l'application dans le cadre d'un autre site ;
   - contrôle chaque enregistrement : scripts, liens suspects, caractères piégés, longueurs, couleurs,
     changements de rôles, suppressions en masse ;
   - repère au chargement les éléments suspects (quarantaine : signalés, jamais supprimés) ;
   - neutralise les liens dangereux à l'affichage ;
   - déconnecte après une période d'inactivité. */
(function () {
  'use strict';

  // 1. Pas d'affichage dans un cadre (détournement de clic)
  if (window.top !== window.self) {
    try { window.top.location = window.self.location.href; } catch (e) { /* bloqué par le navigateur */ }
    document.documentElement.innerHTML = '';
    throw new Error('Application chargée dans un cadre : arrêt.');
  }

  const OFFICIAL = ['assdca.fr', 'les-solidaires.org', 'geosecours.fr', 'assdca-76.github.io', 'assdca76200.sharepoint.com', 'facebook.com', 'instagram.com', 'tiktok.com', 'linkedin.com', 'youtube.com', 'microsoft.com', 'office.com', 'sharepoint.com', 'assoconnect.com', 'helloasso.com'];
  const BRANDS = ['assdca', 'solidaire', 'geosecours', 'cadets'];
  const SHORT = ['bit.ly', 'tinyurl.com', 'goo.gl', 't.co', 'ow.ly', 'is.gd', 'buff.ly', 'cutt.ly', 'rebrand.ly', 'shorturl.at', 'tiny.cc', 'rb.gy', 'lnkd.in', 's.id', 'shorturl.com', 't.ly', 'v.gd', 'qrco.de'];
  const URL_KEYS = /^(url|lien|liens|ctaurl|lieu|site|web|href)$/i;
  const SHORT_KEYS = /^(titre|nom|objet|libelle|label|sujet)$/i;
  const COLOR_KEYS = /^(couleur|fond|color|bg)$/i;
  const SKIP_KEYS = /^(historique|id|itemId|etag|thumb|webUrl|token|q|mime|downloadUrl)$/i;
  const MAX_LEN = 20000, MAX_SHORT = 300;
  const MARKUP = /<\s*\/?\s*(script|iframe|object|embed|svg|img|link|meta|style|form|base|frame|frameset|math|template)\b|javascript\s*:|vbscript\s*:|data\s*:\s*text\/html|<[^>]*\bon[a-z]+\s*=|&#x?0*(60|3c);?\s*script/i;
  const INVISIBLE = /[\u200B\u200E\u200F\u202A-\u202E\u2060-\u2064\u2066-\u2069\uFEFF]/;
  const URL_IN_TEXT = /\b(?:https?:\/\/|www\.)[^\s<>"')\]]+/gi;

  const hostOf = u => { try { return new URL(/^www\./i.test(u) ? 'https://' + u : u).hostname.toLowerCase(); } catch (e) { return null; } };
  const endsWithDomain = (h, d) => h === d || h.endsWith('.' + d);

  // Contrôle d'une adresse : renvoie la raison du refus, ou null
  function checkUrl(raw, strict) {
    const u = String(raw || '').trim();
    if (!u) return null;
    if (/^(mailto|tel):/i.test(u)) return INVISIBLE.test(u) ? 'caractère invisible dans le lien' : null;
    if (/^\s*(javascript|vbscript|data|file|blob):/i.test(u)) return 'type de lien interdit';
    let url;
    try { url = new URL(/^www\./i.test(u) ? 'https://' + u : u); } catch (e) { return strict ? 'adresse de lien invalide' : null; }
    const h0 = url.hostname.toLowerCase();
    if (url.protocol === 'http:' && !OFFICIAL.some(d => endsWithDomain(h0, d))) return 'lien non sécurisé (http) : utilisez https';
    if (url.protocol !== 'http:' && url.protocol !== 'https:') return 'type de lien interdit';
    if (url.username || url.password) return 'lien contenant un identifiant';
    const h = url.hostname.toLowerCase();
    if (/^\d{1,3}(\.\d{1,3}){3}$/.test(h) || h.startsWith('[')) return 'lien vers une adresse IP';
    if (h.split('.').some(p => p.startsWith('xn--')) || /[^\x00-\x7f]/.test(raw.split('/')[2] || '')) return 'nom de domaine avec caractères trompeurs';
    if (SHORT.some(s => endsWithDomain(h, s))) return 'lien raccourci (' + h + ') : mettez l\'adresse complète';
    const official = OFFICIAL.some(d => endsWithDomain(h, d));
    if (!official && BRANDS.some(b => h.replace(/[-_.0-9]/g, '').includes(b))) return 'domaine qui imite l\'association (' + h + ')';
    return null;
  }

  // Contrôle d'un texte (clé = nom du champ)
  function checkString(s, key) {
    if (typeof s !== 'string' || !s) return null;
    if (MARKUP.test(s)) return 'code HTML ou script';
    if (INVISIBLE.test(s)) return 'caractères invisibles';
    if (s.length > MAX_LEN) return 'texte trop long (' + s.length + ' caractères)';
    if (key && SHORT_KEYS.test(key) && s.length > MAX_SHORT) return 'titre trop long (' + s.length + ' caractères, 300 au plus)';
    if (key && COLOR_KEYS.test(key) && !/^#[0-9a-f]{3}([0-9a-f]{3})?([0-9a-f]{2})?$/i.test(s.trim())) return 'couleur invalide';
    if (key && URL_KEYS.test(key) && /^(https?:|www\.|[a-z]+:)/i.test(s.trim())) { const r = checkUrl(s, true); if (r) return r; }
    const links = s.match(URL_IN_TEXT) || [];
    for (const l of links) { const r = checkUrl(l.replace(/[.,;:!?]+$/, ''), false); if (r) return r; }
    return null;
  }

  // Parcourt un objet ; appelle visit(valeur, clé, chemin) pour chaque texte
  function walk(o, visit, path, key, depth) {
    if (depth > 12 || o == null) return;
    if (typeof o === 'string') { visit(o, key, path); return; }
    if (Array.isArray(o)) { o.forEach((x, i) => walk(x, visit, path + '[' + i + ']', key, depth + 1)); return; }
    if (typeof o === 'object') for (const k of Object.keys(o)) { if (SKIP_KEYS.test(k)) continue; walk(o[k], visit, path ? path + '.' + k : k, k, depth + 1); }
  }

  const label = o => (o && (o.titre || o.nom || o.libelle || o.objet || o.email)) || '';

  // Contrôle au chargement : liste des éléments suspects
  function scan(data, max = 50) {
    const out = [];
    walk(data, (s, key, path) => {
      if (out.length >= max) return;
      const r = checkString(s, key);
      if (r) {
        const m = /^([A-Za-z]+)\[(\d+)\]\.?(.*)$/.exec(path), it = m && data[m[1]] && data[m[1]][+m[2]];
        out.push({ path: m ? `${m[1]} « ${String(label(it) || '#' + m[2]).slice(0, 40)} » › ${m[3] || 'valeur'}` : path, reason: r, extrait: s.slice(0, 80) });
      }
    }, '', '', 0);
    return out;
  }

  // Contrôle d'un enregistrement : uniquement ce qui a changé
  function checkSave(oldData, newData, opts = {}) {
    const known = new Set();
    walk(oldData, s => known.add(s), '', '', 0);
    let problem = null;
    if (!opts.lenient) walk(newData, (s, key, path) => {
      if (problem || known.has(s)) return;
      const r = checkString(s, key);
      if (r) problem = { path, reason: r, extrait: s.slice(0, 60) };
    }, '', '', 0);
    if (problem) return 'Enregistrement bloqué par la sécurité : ' + problem.reason + (problem.extrait ? ' (« ' + problem.extrait + (problem.extrait.length >= 60 ? '…' : '') + ' »)' : '') + '.';
    // Suppressions en masse
    if (oldData && newData && !opts.allowBulk) {
      for (const k of Object.keys(oldData)) {
        if (k === 'historique' || !Array.isArray(oldData[k]) || !Array.isArray(newData[k])) continue;
        const a = oldData[k].length, b = newData[k].length;
        if (a >= 5 && a - b >= 3 && b < a * 0.9) return `Enregistrement bloqué par la sécurité : ${a - b} éléments supprimés d'un coup (${k}). Contactez un administrateur si c'est voulu.`;
      }
    }
    // Changements de rôles
    if (opts.roles) {
      const { list, key: rk, id = 'email', canChange } = opts.roles;
      const before = new Map(((oldData && list(oldData)) || []).map(p => [String(p[id] || '').toLowerCase(), p[rk] || '']));
      const after = (list(newData) || []);
      const changed = after.filter(p => { const k = String(p[id] || '').toLowerCase(); return (before.get(k) || '') !== (p[rk] || '') && (p[rk] || ''); });
      if (changed.length && !canChange) return 'Enregistrement bloqué par la sécurité : seul un administrateur peut attribuer ou modifier un rôle.';
    }
    return null;
  }

  // Lien sûr pour l'affichage
  function safeHref(u) {
    const s = String(u || '').trim();
    if (!s) return '#';
    if (/^(mailto|tel):/i.test(s)) return s;
    if (/^https?:\/\//i.test(s) && !/^\s*(javascript|vbscript|data):/i.test(s)) return s;
    if (/^www\./i.test(s)) return 'https://' + s;
    return '#';
  }

  const safeColor = (c, def) => /^#[0-9a-f]{3}([0-9a-f]{3})?([0-9a-f]{2})?$/i.test(String(c || '').trim()) ? String(c).trim() : def;

  // Déconnexion après inactivité
  function idle(minutes, onIdle) {
    let t;
    const reset = () => { clearTimeout(t); t = setTimeout(onIdle, minutes * 60000); };
    ['click', 'keydown', 'pointerdown', 'scroll', 'touchstart', 'visibilitychange'].forEach(e => document.addEventListener(e, reset, { passive: true, capture: true }));
    reset();
  }

  window.GUARD = { checkUrl, checkString, checkSave, scan, safeHref, safeColor, idle, label, version: 1 };
})();
