(function (global) {
  'use strict';

  const API_URL = 'https://script.google.com/macros/s/AKfycbxNANEJO-7NGGWhXCZ-LuQR-2HzpawTkBLUkIATmJq3dSV8FHzIMBYgA_sw6csOBQ_m_w/exec';
  const COOKIE_NAME = 'monperjadin_session';
  const SESSION_STORAGE_KEY = 'monperjadin_auth_v1';
  const DATA_CACHE_KEY = 'monperjadin_data_v5';
  const LEGACY_CACHE_KEYS = ['monperjadin_data_v2', 'monperjadin_data_v3', 'monperjadin_data_v4'];
  const DEFAULT_TTL_MS = 8 * 60 * 60 * 1000; // 8 hours
  const EXPIRY_BUFFER_MS = 60 * 1000;        // 60 seconds safety margin
  const DEFAULT_TIMEOUT_MS = 25000;          // 25 seconds per attempt (Apps Script cold start + 302)
  const MUTATION_TIMEOUT_MS = 35000;         // 35 seconds for write operations
  const PREWARM_TIMEOUT_MS = 15000;          // 15 seconds for cold-start warm-up ping
  const PREWARM_COOLDOWN_MS = 45000;         // Avoid redundant prewarms within 45s

  let activePrewarmPromise = null;
  let lastPrewarmOkAt = 0;

  function isEmbeddedHttps() {
    try {
      return Boolean(global.location && global.location.protocol === 'https:' && global.self !== global.top);
    } catch (_) {
      return Boolean(global.location && global.location.protocol === 'https:');
    }
  }

  function getCookieFlags() {
    const isHttps = Boolean(global.location && global.location.protocol === 'https:');
    if (isEmbeddedHttps()) {
      return '; SameSite=None; Secure; Partitioned';
    }
    return '; SameSite=Lax' + (isHttps ? '; Secure' : '');
  }

  function readCookie(name) {
    try {
      const prefix = encodeURIComponent(name) + '=';
      const parts = document.cookie ? document.cookie.split(';') : [];
      for (let i = 0; i < parts.length; i++) {
        const item = parts[i].trim();
        if (item.indexOf(prefix) === 0) {
          return decodeURIComponent(item.substring(prefix.length));
        }
      }
    } catch (_) {}
    return null;
  }

  function writeCookie(name, value, maxAgeSeconds) {
    try {
      const maxAge = Math.max(0, Math.floor(maxAgeSeconds));
      const expiresUtc = new Date(Date.now() + maxAge * 1000).toUTCString();
      document.cookie = `${encodeURIComponent(name)}=${encodeURIComponent(value)}; max-age=${maxAge}; expires=${expiresUtc}; path=/${getCookieFlags()}`;
    } catch (_) {}
  }

  function deleteCookie(name) {
    try {
      document.cookie = `${encodeURIComponent(name)}=; max-age=0; expires=Thu, 01 Jan 1970 00:00:00 GMT; path=/${getCookieFlags()}`;
    } catch (_) {}
  }

  function parseValidSession(rawStr) {
    if (!rawStr) return null;
    try {
      const obj = JSON.parse(rawStr);
      if (!obj || !obj.token || !obj.username) return null;
      const exp = Number(obj.exp) || 0;
      if (!exp || (Date.now() + EXPIRY_BUFFER_MS) >= exp) {
        return null;
      }
      return {
        token: String(obj.token),
        username: String(obj.username),
        isAdmin: Boolean(obj.isAdmin),
        exp: exp
      };
    } catch (_) {
      return null;
    }
  }

  function getSession() {
    const fromCookie = parseValidSession(readCookie(COOKIE_NAME));
    if (fromCookie) {
      try {
        sessionStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(fromCookie));
      } catch (_) {}
      return fromCookie;
    }

    let fromSession = null;
    try {
      fromSession = parseValidSession(sessionStorage.getItem(SESSION_STORAGE_KEY));
    } catch (_) {}

    if (fromSession) {
      const remainingSec = Math.max(60, Math.floor((fromSession.exp - Date.now()) / 1000));
      writeCookie(COOKIE_NAME, JSON.stringify(fromSession), remainingSec);
      return fromSession;
    }

    let fromLocal = null;
    try {
      fromLocal = parseValidSession(localStorage.getItem(SESSION_STORAGE_KEY));
    } catch (_) {}

    if (fromLocal) {
      const serialized = JSON.stringify(fromLocal);
      const remainingSec = Math.max(60, Math.floor((fromLocal.exp - Date.now()) / 1000));
      writeCookie(COOKIE_NAME, serialized, remainingSec);
      try {
        sessionStorage.setItem(SESSION_STORAGE_KEY, serialized);
      } catch (_) {}
      return fromLocal;
    }

    clearSession(false);
    return null;
  }

  function setSession(sessionObj) {
    const exp = Number(sessionObj.exp) || (Date.now() + DEFAULT_TTL_MS);
    const clean = {
      token: String(sessionObj.token),
      username: String(sessionObj.username),
      isAdmin: Boolean(sessionObj.isAdmin),
      exp: exp
    };
    const serialized = JSON.stringify(clean);
    const maxAgeSec = Math.max(60, Math.floor((exp - Date.now()) / 1000));
    writeCookie(COOKIE_NAME, serialized, maxAgeSec);
    try {
      sessionStorage.setItem(SESSION_STORAGE_KEY, serialized);
      localStorage.setItem(SESSION_STORAGE_KEY, serialized);
    } catch (_) {}
    return clean;
  }

  function clearSession(clearDataCache) {
    deleteCookie(COOKIE_NAME);
    try {
      sessionStorage.removeItem(SESSION_STORAGE_KEY);
      localStorage.removeItem(SESSION_STORAGE_KEY);
      if (clearDataCache) {
        localStorage.removeItem(DATA_CACHE_KEY);
        for (let i = 0; i < LEGACY_CACHE_KEYS.length; i++) {
          localStorage.removeItem(LEGACY_CACHE_KEYS[i]);
        }
      }
    } catch (_) {}
  }

  function requireAuth(loginPath) {
    const targetLogin = loginPath || './login.html';
    const session = getSession();
    if (!session) {
      global.location.replace(targetLogin);
      return null;
    }
    return session;
  }

  function redirectIfAuthenticated(appPath) {
    const targetApp = appPath || './monperjadin.html';
    const session = getSession();
    if (session) {
      global.location.replace(targetApp);
      return session;
    }
    return null;
  }

  function logout(loginPath) {
    clearSession(true);
    global.location.replace(loginPath || './login.html');
  }

  function sleep(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
  }

  function isOffline() {
    return Boolean(global.navigator && global.navigator.onLine === false);
  }

  function isNetworkError(err) {
    if (!err) return false;
    if (err instanceof TypeError) return true;
    const name = String(err.name || '');
    const msg = String(err.message || '');
    return name === 'TypeError' ||
      name === 'NetworkError' ||
      /failed to fetch|load failed|networkerror|network request failed|connection/i.test(msg);
  }

  function computeBackoffMs(attempt) {
    const base = 750 * Math.pow(2, Math.max(0, attempt - 1));
    const jitter = Math.floor(Math.random() * 350);
    return base + jitter;
  }

  async function prewarm(timeoutMs) {
    if (isOffline()) return false;
    if (lastPrewarmOkAt && (Date.now() - lastPrewarmOkAt) < PREWARM_COOLDOWN_MS) {
      return true;
    }
    if (activePrewarmPromise) return activePrewarmPromise;

    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timerId = controller ? setTimeout(() => controller.abort(), Number(timeoutMs) || PREWARM_TIMEOUT_MS) : null;

    activePrewarmPromise = fetch(`${API_URL}?ping=1`, {
      method: 'GET',
      redirect: 'follow',
      cache: 'no-store',
      credentials: 'omit',
      signal: controller ? controller.signal : undefined
    })
      .then(function (res) {
        if (res && res.ok) {
          lastPrewarmOkAt = Date.now();
          return true;
        }
        return false;
      })
      .catch(function () {
        return false;
      })
      .finally(function () {
        if (timerId) clearTimeout(timerId);
        activePrewarmPromise = null;
      });

    return activePrewarmPromise;
  }

  async function singlePostRequest(payload, timeoutMs) {
    if (isOffline()) {
      const offlineErr = new Error('Perangkat sedang offline. Periksa koneksi internet Anda.');
      offlineErr.retryable = false;
      offlineErr.code = 'OFFLINE';
      throw offlineErr;
    }

    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timerId = controller ? setTimeout(() => controller.abort(), timeoutMs || DEFAULT_TIMEOUT_MS) : null;

    try {
      const response = await fetch(API_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload),
        redirect: 'follow',
        cache: 'no-store',
        credentials: 'omit',
        signal: controller ? controller.signal : undefined
      });

      if (!response.ok) {
        const httpErr = new Error('Kesalahan HTTP ' + response.status);
        httpErr.retryable = response.status === 408 || response.status === 429 || response.status >= 500;
        throw httpErr;
      }

      const rawText = await response.text();
      if (!rawText || !rawText.trim()) {
        const emptyErr = new Error('Respons server kosong. Coba beberapa saat lagi.');
        emptyErr.retryable = true;
        throw emptyErr;
      }

      try {
        return JSON.parse(rawText);
      } catch (_) {
        const parseErr = new Error('Respons server tidak valid. Coba beberapa saat lagi.');
        parseErr.retryable = true;
        throw parseErr;
      }
    } catch (err) {
      if (err && err.code === 'OFFLINE') throw err;
      if (err && err.name === 'AbortError') {
        const timeoutErr = new Error('Koneksi ke server habis waktu (timeout).');
        timeoutErr.retryable = true;
        timeoutErr.code = 'TIMEOUT';
        throw timeoutErr;
      }
      if (isNetworkError(err)) {
        if (isOffline()) {
          const offlineErr = new Error('Perangkat sedang offline. Periksa koneksi internet Anda.');
          offlineErr.retryable = false;
          offlineErr.code = 'OFFLINE';
          throw offlineErr;
        }
        const netErr = new Error('Koneksi terputus saat menghubungi server.');
        netErr.retryable = true;
        netErr.code = 'NETWORK';
        throw netErr;
      }
      throw err;
    } finally {
      if (timerId) clearTimeout(timerId);
    }
  }

  async function apiPost(action, extraBody, options) {
    const opts = options || {};
    const skipAuth = Boolean(opts.skipAuth);
    const retries = Number.isInteger(opts.retries) ? opts.retries : 2;
    const defaultTimeout = (action === 'create' || action === 'update' || action === 'delete') ? MUTATION_TIMEOUT_MS : DEFAULT_TIMEOUT_MS;
    const timeoutMs = Number(opts.timeoutMs) || defaultTimeout;
    const loginPath = opts.loginPath || './login.html';
    const maxAttempts = retries + 1;

    let payload = Object.assign({ action: action }, extraBody || {});

    if (!skipAuth) {
      const session = requireAuth(loginPath);
      if (!session) {
        const authErr = new Error('Sesi berakhir. Silakan masuk kembali.');
        authErr.code = 'AUTH_EXPIRED';
        throw authErr;
      }
      payload.token = session.token;
    }

    let attempt = 0;
    while (true) {
      try {
        const result = await singlePostRequest(payload, timeoutMs);
        if (!skipAuth && result && result.code === 'AUTH_EXPIRED') {
          logout(loginPath);
          const expiredErr = new Error(result.message || 'Sesi tidak valid atau telah berakhir.');
          expiredErr.code = 'AUTH_EXPIRED';
          throw expiredErr;
        }
        return result;
      } catch (err) {
        if (err && (err.code === 'AUTH_EXPIRED' || err.code === 'OFFLINE')) throw err;
        if (!err || !err.retryable || attempt >= retries || isOffline()) throw err;
        attempt += 1;
        if (typeof opts.onRetry === 'function') {
          try { opts.onRetry(attempt, maxAttempts, err); } catch (_) {}
        }
        await sleep(computeBackoffMs(attempt));
        if (isOffline()) {
          const offlineErr = new Error('Perangkat sedang offline. Periksa koneksi internet Anda.');
          offlineErr.retryable = false;
          offlineErr.code = 'OFFLINE';
          throw offlineErr;
        }
      }
    }
  }

  const THEME_STORAGE_KEY = 'monperjadin_theme';

  function getPreferredTheme() {
    try {
      const saved = localStorage.getItem(THEME_STORAGE_KEY);
      if (saved === 'dark' || saved === 'light') return saved;
    } catch (_) {}
    if (global.matchMedia && global.matchMedia('(prefers-color-scheme: dark)').matches) {
      return 'dark';
    }
    return 'light';
  }

  function syncThemeButtons(theme) {
    if (!global.document) return;
    const buttons = global.document.querySelectorAll('[data-theme-choice]');
    for (let i = 0; i < buttons.length; i++) {
      const btn = buttons[i];
      const isMatch = btn.getAttribute('data-theme-choice') === theme;
      btn.classList.toggle('is-active', isMatch);
      btn.setAttribute('aria-pressed', isMatch ? 'true' : 'false');
    }
  }

  function applyTheme(theme) {
    if (!global.document || !global.document.documentElement) return theme;
    const resolved = theme === 'dark' ? 'dark' : 'light';
    const root = global.document.documentElement;
    root.classList.toggle('dark', resolved === 'dark');
    root.style.colorScheme = resolved;
    syncThemeButtons(resolved);
    return resolved;
  }

  function setTheme(theme) {
    const resolved = applyTheme(theme);
    try {
      localStorage.setItem(THEME_STORAGE_KEY, resolved);
    } catch (_) {}
    return resolved;
  }

  function toggleTheme() {
    const isDark = global.document && global.document.documentElement.classList.contains('dark');
    return setTheme(isDark ? 'light' : 'dark');
  }

  applyTheme(getPreferredTheme());

  if (global.document) {
    global.document.addEventListener('DOMContentLoaded', function () {
      syncThemeButtons(getPreferredTheme());
    });
  }

  global.addEventListener('storage', function (e) {
    if (e.key === SESSION_STORAGE_KEY && !e.newValue) {
      deleteCookie(COOKIE_NAME);
      try { sessionStorage.removeItem(SESSION_STORAGE_KEY); } catch (_) {}
      if (global.location && !/login\.html$/i.test(global.location.pathname)) {
        global.location.replace('./login.html');
      }
    }
    if (e.key === THEME_STORAGE_KEY) {
      applyTheme(getPreferredTheme());
    }
  });

  global.MonTheme = {
    STORAGE_KEY: THEME_STORAGE_KEY,
    getTheme: getPreferredTheme,
    setTheme: setTheme,
    toggleTheme: toggleTheme,
    syncButtons: syncThemeButtons
  };

  global.MonAuth = {
    API_URL: API_URL,
    DATA_CACHE_KEY: DATA_CACHE_KEY,
    getSession: getSession,
    setSession: setSession,
    clearSession: clearSession,
    requireAuth: requireAuth,
    redirectIfAuthenticated: redirectIfAuthenticated,
    logout: logout,
    prewarm: prewarm,
    apiPost: apiPost
  };
})(window);
