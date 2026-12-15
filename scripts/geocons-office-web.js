/* GEOCONS: native OneDrive Office navigation, no theme changes. */
(() => {
  'use strict';
  if (window.__geoconsOfficeWeb) return;
  window.__geoconsOfficeWeb = true;
  const ext = /\.(xlsx?|xlsm|xlsb|docx?|docm|pptx?|pptm)$/i;
  const path = s => {
    try { return decodeURIComponent(s).normalize('NFC').replace(/\/+$/, '') || '/'; }
    catch { return ''; }
  };
  function isGetApi(value, method) {
    try {
      const u = new URL(value, location.href);
      return String(method || 'GET').toUpperCase() === 'POST' &&
        u.origin === location.origin && u.pathname === '/api/fs/get';
    } catch { return false; }
  }
  function requestPath(body) {
    try {
      const p = JSON.parse(body).path;
      return typeof p === 'string' && p.startsWith('/') ? path(p) : '';
    } catch { return ''; }
  }
  function nativeUrl(s) {
    try {
      const u = new URL(s);
      if (u.protocol !== 'https:' || u.username || u.password || u.port || u.hash) return '';
      if (u.hostname !== 'onedrive.live.com' && !u.hostname.endsWith('.sharepoint.com')) return '';
      for (const k of u.searchParams.keys()) {
        if (/^(authkey|access_token|token|tempauth|sig|sign|share|sharingtoken)$/i.test(k)) return '';
      }
      return u.href;
    } catch { return ''; }
  }
  function handle(payload, reqPath) {
    const data = payload && payload.data;
    if (payload?.code !== 200 || !data || data.is_dir !== false || !ext.test(data.name || '') || !reqPath) return;
    const target = nativeUrl(data.web_url);
    if (!target) return;
    // Only redirect for the currently displayed file, not background metadata
    // requests, administration, or a folder with an Office-like name.
    const current = path(location.pathname);
    if (new URLSearchParams(location.search).get('geocons_preview') === '1') return;
    if (!current || /^\/(?:@manage|@login|@init|@setup|api)(?:\/|$)/i.test(current)) return;
    const same = current === reqPath || ('/@s' + current) === reqPath;
    if (!same || !ext.test(current)) return;
    location.replace(target);
  }
  const fetch0 = window.fetch;
  if (typeof fetch0 === 'function') {
    window.fetch = function(input, init) {
      const url = typeof input === 'string' || input instanceof URL ? String(input) : input?.url;
      const method = init?.method || input?.method;
      let p = null;
      if (isGetApi(url, method)) {
        try {
          p = typeof init?.body === 'string' ? Promise.resolve(requestPath(init.body)) :
            input instanceof Request ? input.clone().text().then(requestPath).catch(() => '') : null;
        } catch { /* keep native request */ }
      }
      const result = fetch0.apply(this, arguments);
      if (p) result.then(res => {
        if (!res.ok) return;
        try { Promise.all([p, res.clone().json()]).then(([rp, body]) => handle(body, rp)).catch(() => {}); }
        catch { /* keep OpenList preview */ }
      }).catch(() => {});
      return result;
    };
  }
  // Axios and older frontend builds can use XMLHttpRequest instead of fetch.
  if (typeof XMLHttpRequest !== 'undefined') {
    const proto = XMLHttpRequest.prototype;
    const open0 = proto.open, send0 = proto.send;
    const pending = new WeakMap();
    proto.open = function(method, url) {
      const result = open0.apply(this, arguments);
      pending.set(this, isGetApi(url, method));
      return result;
    };
    proto.send = function(body) {
      const rp = pending.get(this) && requestPath(body);
      if (rp) this.addEventListener('load', () => {
        try {
          if (this.status < 200 || this.status >= 300) return;
          const json = this.responseType === 'json' ? this.response : JSON.parse(this.responseText);
          handle(json, rp);
        } catch { /* keep OpenList preview */ }
      }, { once: true });
      return send0.apply(this, arguments);
    };
  }
})();
