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
  function apiKind(value, method) {
    try {
      const u = new URL(value, location.href);
      if (String(method || 'GET').toUpperCase() !== 'POST' || u.origin !== location.origin) return '';
      return u.pathname === '/api/fs/get' ? 'get' : u.pathname === '/api/fs/list' ? 'list' : '';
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
  // Preserve the folder tab; open the file route during the user's click.
  const listings = new Map();
  const marker = 'geocons_office_tab';
  const restricted = p => /^\/(?:@manage|@login|@init|@setup|api)(?:\/|$)/i.test(p);
  function samePath(a, b) { return a === b || ('/@s' + a) === b || ('/@s' + b) === a; }
  function childPath(base, child) {
    return child.slice(0, child.lastIndexOf('/')) === (base === '/' ? '' : base);
  }
  function recordList(payload, reqPath) {
    if (payload?.code !== 200 || !reqPath || !Array.isArray(payload.data?.content)) return;
    const names = new Set(payload.data.content.filter(i => i && i.is_dir === false && ext.test(i.name || '') && !i.name.includes('/')).map(i => i.name.normalize('NFC')));
    listings.set(reqPath, names);
    if (listings.size > 30) listings.delete(listings.keys().next().value);
  }
  function openFileTab(url) {
    try {
      const u = new URL(url, location.href);
      if (u.origin !== location.origin || restricted(path(u.pathname))) return false;
      u.searchParams.set(marker, '1');
      // Same-origin file page runs the existing authenticated fs/get check.
      // Do not use noopener in window.open: it returns null even on success.
      const tab = window.open('about:blank', '_blank');
      if (!tab) return false;
      try { tab.opener = null; tab.location.replace(u.href); }
      catch { try { tab.close(); } catch {} return false; }
      return true;
    } catch { return false; }
  }
  function knownFiles() {
    const cur = path(location.pathname);
    return listings.get(cur) || listings.get('/@s' + cur) || (cur.startsWith('/@s/') && listings.get(cur.slice(3)));
  }
  document.addEventListener('click', e => {
    if (!e.isTrusted || e.defaultPrevented || e.button !== 0 || e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return;
    const current = path(location.pathname);
    if (!current || restricted(current) || ext.test(current)) return;
    const names = knownFiles();
    if (!names || !names.size) return;
    const el = e.target instanceof Element ? e.target : e.target?.parentElement;
    if (!el || el.closest('button,input,textarea,select,[role="button"],[role="checkbox"],[contenteditable="true"]')) return;
    const a = el.closest('a[href]');
    let target;
    if (a && !a.hasAttribute('download')) {
      try {
        const u = new URL(a.href, location.href), pp = path(u.pathname);
        if (u.origin === location.origin && childPath(current, pp) && names.has(pp.split('/').pop())) target = u;
      } catch {}
    }
    if (!target) {
      // Some OpenList versions render the file name as a div instead of an anchor.
      for (let node = el, i = 0; node && i < 4; node = node.parentElement, i++) {
        const name = (node.textContent || '').trim().normalize('NFC');
        if (!names.has(name)) continue;
        target = new URL(location.href);
        target.pathname = location.pathname.replace(/\/+$/, '') + '/' + encodeURIComponent(name);
        target.hash = ''; target.search = '';
        break;
      }
    }
    if (target && openFileTab(target)) {
      e.preventDefault(); e.stopImmediatePropagation();
    }
  }, true);
  // Fallback for frontend rows that navigate via history instead of a filename link.
  for (const method of ['pushState', 'replaceState']) {
    const original = history[method];
    history[method] = function(state, title, url) {
      const current = path(location.pathname), names = knownFiles();
      let candidate;
      try {
        if (navigator.userActivation?.isActive && names?.size && url != null && !restricted(current)) {
          const u = new URL(url, location.href), pp = path(u.pathname);
          if (u.origin === location.origin && childPath(current, pp) && names.has(pp.split('/').pop())) candidate = u;
        }
      } catch {}
      const result = original.apply(this, arguments);
      if (candidate) openFileTab(candidate);
      return result;
    };
  }
  function offerNativeLink(target, current) {
    const id = 'geocons-office-open-native';
    let link = document.getElementById(id);
    if (!link) {
      link = document.createElement('a'); link.id = id;
      link.target = '_blank'; link.rel = 'noopener noreferrer';
      link.textContent = 'Mở file gốc trên OneDrive ↗';
      link.style.cssText = 'position:fixed;top:12px;right:12px;z-index:9999;padding:10px 14px;border-radius:8px;background:#217346;color:white;font:600 14px system-ui;text-decoration:none;box-shadow:0 2px 8px #0002';
      document.body?.appendChild(link);
    }
    link.href = target;
    // Remove the fallback link on navigation so it never points to a stale file.
    link.dataset.path = current;
  }
  function clearStaleLink() {
    const link = document.getElementById('geocons-office-open-native');
    if (link && link.dataset.path !== path(location.pathname)) link.remove();
  }
  window.addEventListener('popstate', clearStaleLink);
  setInterval(clearStaleLink, 350);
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
    if (new URLSearchParams(location.search).get(marker) === '1') {
      // Short GEOCONS share URLs render /@s/... in a same-origin iframe.
      // Navigate the NEW browser tab itself, never the nested frame: Microsoft
      // sign-in refuses to render in frames. Keep the source folder tab open.
      try {
        window.top.location.replace(target);
      } catch {
        offerNativeLink(target, current);
      }
    } else {
      // No asynchronous popup: provide a real link if the browser blocked a tab,
      // or if the Office page was opened directly rather than clicked in a list.
      offerNativeLink(target, current);
    }
  }
  const fetch0 = window.fetch;
  if (typeof fetch0 === 'function') {
    window.fetch = function(input, init) {
      const url = typeof input === 'string' || input instanceof URL ? String(input) : input?.url;
      const method = init?.method || input?.method;
      let p = null;
      const kind = apiKind(url, method);
      if (kind) {
        try {
          p = typeof init?.body === 'string' ? Promise.resolve(requestPath(init.body)) :
            input instanceof Request ? input.clone().text().then(requestPath).catch(() => '') : null;
        } catch { /* keep native request */ }
      }
      const result = fetch0.apply(this, arguments);
      if (p) result.then(res => {
        if (!res.ok) return;
        try { Promise.all([p, res.clone().json()]).then(([rp, body]) => kind === 'list' ? recordList(body, rp) : handle(body, rp)).catch(() => {}); }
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
      pending.set(this, apiKind(url, method));
      return result;
    };
    proto.send = function(body) {
      const kind = pending.get(this);
      const rp = kind && requestPath(body);
      if (rp) this.addEventListener('load', () => {
        try {
          if (this.status < 200 || this.status >= 300) return;
          const json = this.responseType === 'json' ? this.response : JSON.parse(this.responseText);
          if (kind === 'list') recordList(json, rp); else handle(json, rp);
        } catch { /* keep OpenList preview */ }
      }, { once: true });
      return send0.apply(this, arguments);
    };
  }
})();
