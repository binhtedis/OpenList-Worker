/* GEOCONS Office Web v4: direct authorized lookup, new tab, no theme changes. */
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
  // API JSON paths are already decoded; do not decode literal percent signs.
  function requestContext(body, headers, credentials) {
    try {
      const json = JSON.parse(body);
      if (typeof json.path !== 'string' || !json.path.startsWith('/')) return null;
      return {
        rawPath: json.path.replace(/\/+$/, '') || '/',
        password: typeof json.password === 'string' ? json.password : '',
        headers: new Headers(headers),
        credentials: credentials || 'same-origin'
      };
    } catch { return null; }
  }
  const pathKey = p => p.normalize('NFC').replace(/\/+$/, '') || '/';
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
  function recordList(payload, ctx) {
    if (payload?.code !== 200 || !ctx || !Array.isArray(payload.data?.content)) return;
    const key = pathKey(ctx.rawPath);
    const names = new Map();
    for (const item of payload.data.content) {
      if (item && item.is_dir === false && typeof item.name === 'string' && ext.test(item.name) && !item.name.includes('/') && !item.name.includes('\\')) {
        names.set(item.name.normalize('NFC'), item.name);
      }
    }
    // Keep only this directory's request context in memory. Never persist
    // authorization, passwords or the resolved native URL in browser storage.
    listings.clear();
    listings.set(key, { names, ctx, time: Date.now() });
  }
  function knownListing() {
    const cur = path(location.pathname);
    return listings.get(cur) || listings.get('/@s' + cur) || (cur.startsWith('/@s/') && listings.get(cur.slice(3)));
  }
  function knownFiles() { return knownListing()?.names; }
  function openFileTab(url) {
    try {
      const u = new URL(url, location.href);
      if (u.origin !== location.origin || restricted(path(u.pathname))) return false;
      const listing = knownListing();
      const name = listing?.names.get(path(u.pathname).split('/').pop());
      if (!listing || !name) return false;
      u.searchParams.set(marker, '1');
      const fallback = u.href;
      // Open synchronously in the trusted click; only this new tab is navigated.
      const tab = window.open('about:blank', '_blank');
      if (!tab) return false;
      try { tab.opener = null; }
      catch { try { tab.close(); } catch {} return false; }
      const go = target => {
        try { if (!tab.closed) tab.location.replace(target); }
        catch { /* tab closed or navigation blocked by browser */ }
      };
      // A small, local status page avoids loading a second copy of the SPA.
      try {
        tab.document.title = 'OneDrive - GEOCONS';
        const doc = tab.document;
        const msg = doc.createElement('p');
        msg.textContent = 'Đang mở tài liệu gốc trên OneDrive…';
        msg.style.cssText = 'font:16px system-ui;color:#514329;padding:24px';
        doc.body.appendChild(msg);
      } catch {}
      // If context is old or the fast request fails, use the proven file-page
      // flow, which can ask for a password and handles non-OneDrive files.
      if (typeof fetch0 !== 'function' || Date.now() - listing.time > 120000) { go(fallback); return true; }
      const ctx = listing.ctx;
      const filePath = (ctx.rawPath === '/' ? '' : ctx.rawPath) + '/' + name;
      const headers = new Headers(ctx.headers);
      headers.set('content-type', 'application/json');
      headers.delete('content-length');
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 8000);
      Promise.resolve().then(() => fetch0.call(window, '/api/fs/get', {
        method: 'POST', headers, credentials: ctx.credentials,
        body: JSON.stringify({ path: filePath, password: ctx.password }),
        cache: 'no-store', redirect: 'error', signal: controller.signal
      })).then(async res => {
        if (!res.ok) return '';
        const payload = await res.json();
        const item = payload?.data;
        if (payload?.code !== 200 || item?.is_dir !== false || item.name !== name) return '';
        return nativeUrl(item.web_url);
      }).then(target => go(target || fallback), () => go(fallback)).finally(() => clearTimeout(timer));
      return true;
    } catch { return false; }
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
      // Do not change the folder tab if the new tab was successfully opened.
      if (candidate && openFileTab(candidate)) return;
      return original.apply(this, arguments);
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
    const same = samePath(current, pathKey(reqPath));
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
  function authChange(value) {
    try { const u = new URL(value, location.href); return u.origin === location.origin && /^\/api\/auth\//.test(u.pathname); } catch { return false; }
  }
  window.addEventListener('pagehide', () => listings.clear());
  const fetch0 = window.fetch;
  if (typeof fetch0 === 'function') {
    window.fetch = function(input, init) {
      const url = typeof input === 'string' || input instanceof URL ? String(input) : input?.url;
      const method = init?.method || input?.method;
      let p = null;
      if (authChange(url)) listings.clear();
      const kind = apiKind(url, method);
      if (kind) {
        try {
          const headers = init?.headers ?? input?.headers;
          const credentials = init?.credentials ?? input?.credentials;
          p = typeof init?.body === 'string' ? Promise.resolve(requestContext(init.body, headers, credentials)) :
            input instanceof Request ? input.clone().text().then(body => requestContext(body, headers, credentials)).catch(() => null) : null;
        } catch { /* keep native request */ }
      }
      const result = fetch0.apply(this, arguments);
      if (p) result.then(res => {
        if (!res.ok) return;
        try { Promise.all([p, res.clone().json()]).then(([ctx, body]) => {
          if (!ctx) return;
          if (kind === 'list') recordList(body, ctx); else handle(body, ctx.rawPath);
        }).catch(() => {}); }
        catch { /* keep OpenList preview */ }
      }).catch(() => {});
      return result;
    };
  }
  // Axios / XMLHttpRequest: preserve the same headers and password as /fs/list.
  if (typeof XMLHttpRequest !== 'undefined') {
    const proto = XMLHttpRequest.prototype;
    const open0 = proto.open, send0 = proto.send, header0 = proto.setRequestHeader;
    const pending = new WeakMap();
    proto.open = function(method, url) {
      const result = open0.apply(this, arguments);
      if (authChange(url)) listings.clear();
      pending.set(this, { kind: apiKind(url, method), headers: new Headers() });
      return result;
    };
    proto.setRequestHeader = function(name, value) {
      const result = header0.apply(this, arguments);
      const entry = pending.get(this);
      if (entry?.kind) { try { entry.headers.append(name, value); } catch {} }
      return result;
    };
    proto.send = function(body) {
      const entry = pending.get(this);
      const ctx = entry?.kind && requestContext(body, entry.headers, this.withCredentials ? 'include' : 'same-origin');
      if (ctx) this.addEventListener('load', () => {
        try {
          if (this.status < 200 || this.status >= 300) return;
          const json = this.responseType === 'json' ? this.response : JSON.parse(this.responseText);
          if (entry.kind === 'list') recordList(json, ctx); else handle(json, ctx.rawPath);
        } catch { /* keep OpenList preview */ }
      }, { once: true });
      return send0.apply(this, arguments);
    };
  }
})();
