/* GHSS GitHub Pages <-> Google Apps Script bridge + offline storage.
   Existing google.script.run call chains are supported without rewriting the UI. */
(function () {
  'use strict';
  const API_URL = 'https://script.google.com/macros/s/AKfycbw3s-QLlQ72C1dNOqghvE_rlRlS3fGh4Q4wl4fvYzhyF7mdGsK_PgJa7Zt6ApH6o1Suog/exec';
  const DB_NAME = 'GHSS_Attendance_PWA_V3';
  const DB_VERSION = 1;
  const STORE = 'records';
  const AUTH_PREFIX = 'ghss_offline_auth_v1_';
  let dbPromise;
  let requestCounter = 0;

  function openDB() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      if (!('indexedDB' in window)) return reject(new Error('IndexedDB is not supported on this device.'));
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE);
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error('Could not open offline storage.'));
    });
    return dbPromise;
  }
  async function dbGet(key) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, 'readonly');
      const req = tx.objectStore(STORE).get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  async function dbSet(key, value) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).put(value, key);
      tx.oncomplete = resolve;
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error || new Error('Offline storage transaction aborted.'));
    });
  }
  async function dbDelete(key) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).delete(key);
      tx.oncomplete = resolve;
      tx.onerror = () => reject(tx.error);
    });
  }
  async function dbKeys(prefix) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, 'readonly');
      const req = tx.objectStore(STORE).getAllKeys();
      req.onsuccess = () => resolve(req.result.filter(k => String(k).startsWith(prefix)));
      req.onerror = () => reject(req.error);
    });
  }
  function stable(value) {
    if (Array.isArray(value)) return '[' + value.map(stable).join(',') + ']';
    if (value && typeof value === 'object') {
      return '{' + Object.keys(value).sort().map(k => JSON.stringify(k) + ':' + stable(value[k])).join(',') + '}';
    }
    return JSON.stringify(value);
  }
  function cacheKey(method, args) {
    // Session tokens change between logins and must not affect a cached data key.
    const safeArgs = args.slice();
    if (safeArgs.length && typeof safeArgs[0] === 'string' && /^(OFFLINE|[0-9a-f-]{20,})/i.test(safeArgs[0])) safeArgs.shift();
    return 'cache:' + method + ':' + stable(safeArgs);
  }
  function randomId() {
    return (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : ('ghss-' + Date.now() + '-' + Math.random().toString(16).slice(2));
  }
  async function sha256(text) {
    if (!crypto || !crypto.subtle) throw new Error('Secure offline login requires HTTPS and Web Crypto. Open the GitHub Pages HTTPS address.');
    const bytes = new TextEncoder().encode(String(text));
    const hash = await crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(hash)).map(b => b.toString(16).padStart(2, '0')).join('');
  }
  async function rememberOfflineLogin(username, password, user) {
    const digest = await sha256(String(username).toLowerCase() + '|' + password);
    localStorage.setItem(AUTH_PREFIX + String(username).toLowerCase(), JSON.stringify({digest, user, savedAt: Date.now()}));
  }
  async function offlineLogin(username, password) {
    const key = AUTH_PREFIX + String(username || '').toLowerCase();
    const saved = localStorage.getItem(key);
    if (!saved) throw new Error('اس ڈیوائس پر پہلے Online Login نہیں ہوا۔ پہلی مرتبہ Login کے لیے انٹرنیٹ ضروری ہے۔');
    const record = JSON.parse(saved);
    const digest = await sha256(String(username).toLowerCase() + '|' + password);
    if (digest !== record.digest) throw new Error('غلط Username یا Password۔');
    return {token: 'OFFLINE-' + randomId(), user: record.user, offline: true};
  }

  function postToAppsScript(method, args) {
    return new Promise((resolve, reject) => {
      const id = 'req-' + Date.now() + '-' + (++requestCounter) + '-' + Math.random().toString(16).slice(2);
      const frame = document.createElement('iframe');
      frame.name = 'ghss_api_' + id.replace(/[^a-z0-9]/gi, '');
      frame.style.display = 'none';
      frame.setAttribute('aria-hidden', 'true');
      const form = document.createElement('form');
      form.method = 'POST'; form.action = API_URL; form.target = frame.name; form.style.display = 'none';
      const input = document.createElement('input');
      input.type = 'hidden'; input.name = 'payload';
      input.value = JSON.stringify({id, method, args});
      form.appendChild(input);
      let finished = false;
      const cleanup = () => {
        window.removeEventListener('message', onMessage);
        clearTimeout(timer);
        setTimeout(() => { form.remove(); frame.remove(); }, 100);
      };
      const done = (fn, value) => { if (finished) return; finished = true; cleanup(); fn(value); };
      const onMessage = event => {
        // Apps Script may wrap HtmlService output in an additional Google iframe.
        // In that case event.source is the inner frame, not the named target frame.
        // The per-request random id is the correlation check, so do not reject
        // a valid response solely because the source WindowProxy is nested.
        const data = event.data;
        if (!data || data.id !== id) return;
        if (data.ok) done(resolve, data.result);
        else done(reject, new Error(data.error || 'Server request failed.'));
      };
      const timer = setTimeout(() => done(reject, new Error('Server response timed out. Check Apps Script deployment access (Anyone), the current /exec URL, and the doPost bridge.')), 18000);
      window.addEventListener('message', onMessage);
      document.body.appendChild(frame);
      document.body.appendChild(form);
      form.submit();
    });
  }

  async function callServer(method, args) {
    return postToAppsScript(method, args);
  }
  async function getCached(method, args) {
    return dbGet(cacheKey(method, args));
  }
  async function setCached(method, args, result) {
    try { await dbSet(cacheKey(method, args), {result, savedAt: Date.now()}); } catch (e) { console.warn('Could not cache ' + method, e); }
  }
  function isOfflineToken(args) { return args.length && String(args[0]).startsWith('OFFLINE-'); }

  async function flushPending(token) {
    if (!navigator.onLine || !token || String(token).startsWith('OFFLINE-')) return;
    const keys = await dbKeys('queue:');
    for (const key of keys) {
      const batch = await dbGet(key);
      if (!batch) continue;
      try {
        await callServer('syncOfflineAttendance', [token, batch]);
        await dbDelete(key);
        window.dispatchEvent(new CustomEvent('ghss-sync-success', {detail: batch}));
      } catch (err) {
        console.warn('Offline attendance remains queued:', err);
        window.dispatchEvent(new CustomEvent('ghss-sync-pending', {detail: {batch, error: err.message}}));
        break;
      }
    }
  }

  async function queueAttendance(args) {
    const className = args[1], date = args[2], records = args[3] || [];
    if (!className || !records.length) throw new Error('Class یا طلبہ کا ریکارڈ موجود نہیں۔');
    const batch = {id: randomId(), className, date, records, createdAt: new Date().toISOString()};
    await dbSet('queue:' + batch.id, batch);
    return {message: 'انٹرنیٹ موجود نہیں۔ حاضری اس ڈیوائس میں محفوظ ہے؛ انٹرنیٹ آنے پر Online Login کے بعد Sync ہوگی۔', total: records.length,
      present: records.filter(x => x.status === 'Present').length,
      absent: records.filter(x => x.status === 'Absent').length,
      leave: records.filter(x => x.status === 'C/Leave').length, locked: true, offline: true};
  }

  async function invoke(method, args, success, failure) {
    try {
      let result;
      // Always try a real server login first, even when navigator.onLine says
      // false. That browser flag can be inaccurate on some GitHub Pages/mobile
      // connections. Only use local offline credentials after the server call fails.
      if (method === 'login') {
        try {
          result = await callServer(method, args);
        } catch (networkError) {
          result = await offlineLogin(args[0], args[1]);
        }
        if (result && result.user && !result.offline) {
          try { await rememberOfflineLogin(args[0], args[1], result.user); }
          catch (e) { console.warn('Offline login could not be prepared:', e); }
        }
        if (result && result.token && !result.offline) {
          flushPending(result.token).catch(e => console.warn('Queue sync deferred:', e));
        }
        if (success) success(result);
        return;
      } else if (method === 'saveAttendance' && (isOfflineToken(args) || !navigator.onLine)) {
        result = await queueAttendance(args);
      } else if (isOfflineToken(args) || !navigator.onLine) {
        const cached = await getCached(method, args);
        if (!cached) throw new Error('یہ معلومات ابھی اس ڈیوائس پر محفوظ نہیں۔ پہلے انٹرنیٹ کے ساتھ اس صفحے/رپورٹ کو ایک بار کھولیں۔');
        result = cached.result;
      } else {
        try {
          result = await callServer(method, args);
        } catch (networkError) {
          // If the browser reports online but the Google endpoint is unreachable,
          // use the same offline path instead of losing a teacher's submitted register.
          if (method === 'login') {
            result = await offlineLogin(args[0], args[1]);
          } else if (method === 'saveAttendance') {
            result = await queueAttendance(args);
          } else {
            const cached = await getCached(method, args);
            if (!cached) throw networkError;
            result = cached.result;
          }
        }
        if (method !== 'logout' && method !== 'changePassword' && !(result && result.offline)) await setCached(method, args, result);
      }
      if (success) success(result);
    } catch (err) {
      if (failure) failure(err); else console.error(err);
    }
  }

  // Proxy keeps all existing .withSuccessHandler().withFailureHandler().method() calls working.
  function makeRunner(handlers) {
    return new Proxy({}, {
      get(_target, prop) {
        if (prop === 'withSuccessHandler') return fn => makeRunner({...handlers, success: fn});
        if (prop === 'withFailureHandler') return fn => makeRunner({...handlers, failure: fn});
        if (prop === 'withUserObject') return () => makeRunner(handlers);
        if (typeof prop === 'symbol') return undefined;
        return (...args) => { invoke(String(prop), args, handlers.success, handlers.failure); };
      }
    });
  }
  window.google = window.google || {};
  window.google.script = window.google.script || {};
  Object.defineProperty(window.google.script, 'run', {configurable: true, get: () => makeRunner({})});
  window.GHSSOffline = {flushPending, pendingCount: async () => (await dbKeys('queue:')).length};
  window.addEventListener('online', () => {
    // No token is persisted as a trusted server session. A fresh online login triggers sync.
    window.dispatchEvent(new CustomEvent('ghss-network-online'));
  });
})();
