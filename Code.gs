const USERS_SPREADSHEET_ID = '1NfVcy1FutwkjRpMUwan7rA3OVO5zihuQARC8kF49QD8';
const DATA_SPREADSHEET_ID  = '1GW0a8jngoW_ZLCDealtARgGDOE7a_dDZAMQ5v4oDnFo';

const DATA_SHEET_NAME  = 'data';
const USERS_SHEET_NAME = 'users';

const DATA_CACHE_KEY           = 'PERJADIN_DATA_V4';
const USERS_CACHE_KEY          = 'PERJADIN_USERS_V2';
const USERS_RELOAD_GUARD_KEY   = 'PERJADIN_USERS_RELOAD_CD';
const LOGIN_FAIL_PREFIX        = 'PERJADIN_LOGIN_FAIL_';

const DATA_CACHE_TTL           = 900;      // 15 minutes
const USERS_CACHE_TTL          = 600;      // 10 minutes
const USERS_RELOAD_COOLDOWN    = 45;       // 45 seconds between forced users reloads
const LOGIN_FAIL_WINDOW_SEC    = 300;      // 5 minutes throttle window
const LOGIN_MAX_FAILS          = 5;        // Max consecutive failed logins before cooldown
const SESSION_TTL_MS           = 28800000; // 8 hours
const CACHE_CHUNK_SIZE         = 90000;    // Safe margin under CacheService 100KB limit
const MAX_CACHE_CHUNKS         = 50;

const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'
];

let cachedHmacSecret = null;

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.ping === '1') {
    return jsonResponse({ status: 'ok', ts: Date.now() });
  }
  return jsonResponse({
    status: 'error',
    code: 'AUTH_REQUIRED',
    message: 'Gunakan aplikasi untuk login.'
  });
}

function getSheetByBookAndName(spreadsheetId, sheetName) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const s = ss.getSheetByName(sheetName);
  if (!s) throw Error('Sheet tidak ditemukan: ' + sheetName);
  return s;
}

function getHmacSecret() {
  if (cachedHmacSecret) return cachedHmacSecret;

  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('AUTH_HMAC_SECRET');
  if (!secret) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      secret = props.getProperty('AUTH_HMAC_SECRET');
      if (!secret) {
        secret = Utilities.getUuid() + Utilities.getUuid();
        props.setProperty('AUTH_HMAC_SECRET', secret);
      }
    } finally {
      lock.releaseLock();
    }
  }
  cachedHmacSecret = secret;
  return secret;
}

function base64Url(bytesOrStr) {
  return Utilities.base64EncodeWebSafe(bytesOrStr).replace(/=+$/, '');
}

function constantTimeEqual(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) {
    return false;
  }
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

function hashPasswordForCache(rawPassword, secret) {
  return base64Url(
    Utilities.computeHmacSha256Signature(
      String(rawPassword || ''),
      secret,
      Utilities.Charset.UTF_8
    )
  );
}

function signPayload(payloadB64) {
  return base64Url(Utilities.computeHmacSha256Signature(payloadB64, getHmacSecret()));
}

function loadUsersMap(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    try {
      const cached = cache.get(USERS_CACHE_KEY);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && typeof parsed === 'object') return parsed;
      }
    } catch (_) {}
  }

  const secret = getHmacSecret();
  const s = getSheetByBookAndName(USERS_SPREADSHEET_ID, USERS_SHEET_NAME);
  const n = s.getLastRow();
  const map = {};

  if (n >= 2) {
    const rows = s.getRange(2, 1, n - 1, 3).getDisplayValues();
    for (let i = 0; i < rows.length; i++) {
      const rawUser = String(rows[i][0] || '').trim();
      if (!rawUser) continue;
      const key = rawUser.toLowerCase();
      const rawPwd = String(rows[i][1] || '').trim();
      map[key] = {
        username: rawUser,
        pwdDigest: rawPwd ? hashPasswordForCache(rawPwd, secret) : '',
        isAdmin: String(rows[i][2] || '').trim().toUpperCase() === 'YES'
      };
    }
  }

  try {
    cache.put(USERS_CACHE_KEY, JSON.stringify(map), USERS_CACHE_TTL);
    cache.put(USERS_RELOAD_GUARD_KEY, '1', USERS_RELOAD_COOLDOWN);
  } catch (_) {}

  return map;
}

function canForceReloadUsers(cache) {
  try {
    return !cache.get(USERS_RELOAD_GUARD_KEY);
  } catch (_) {
    return true;
  }
}

function getLoginFailKey(cleanName) {
  return LOGIN_FAIL_PREFIX + base64Url(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, cleanName, Utilities.Charset.UTF_8)
  ).slice(0, 24);
}

function getFailedLoginCount(cache, cleanName) {
  try {
    return Number(cache.get(getLoginFailKey(cleanName))) || 0;
  } catch (_) {
    return 0;
  }
}

function recordFailedLogin(cache, cleanName) {
  try {
    const key = getLoginFailKey(cleanName);
    const next = (Number(cache.get(key)) || 0) + 1;
    cache.put(key, String(next), LOGIN_FAIL_WINDOW_SEC);
    return next;
  } catch (_) {
    return 1;
  }
}

function clearFailedLogin(cache, cleanName) {
  try {
    cache.remove(getLoginFailKey(cleanName));
  } catch (_) {}
}

function findUser(name, password, requirePassword) {
  const cleanName = String(name || '').trim().toLowerCase();
  if (!cleanName) return null;

  const cache = CacheService.getScriptCache();

  if (requirePassword && getFailedLoginCount(cache, cleanName) >= LOGIN_MAX_FAILS) {
    const err = Error('Terlalu banyak percobaan login gagal. Silakan tunggu beberapa menit.');
    err.code = 'RATE_LIMITED';
    throw err;
  }

  let usersMap = loadUsersMap(false);
  let record = usersMap[cleanName] || null;

  if (!record && requirePassword && canForceReloadUsers(cache)) {
    usersMap = loadUsersMap(true);
    record = usersMap[cleanName] || null;
  }

  if (!record) {
    if (requirePassword) recordFailedLogin(cache, cleanName);
    return null;
  }

  if (requirePassword) {
    const cleanPwd = String(password || '').trim();
    if (!cleanPwd) {
      recordFailedLogin(cache, cleanName);
      return null;
    }

    const inputDigest = hashPasswordForCache(cleanPwd, getHmacSecret());
    if (!record.pwdDigest || !constantTimeEqual(record.pwdDigest, inputDigest)) {
      if (canForceReloadUsers(cache)) {
        usersMap = loadUsersMap(true);
        record = usersMap[cleanName] || null;
      }
      if (!record || !record.pwdDigest || !constantTimeEqual(record.pwdDigest, inputDigest)) {
        recordFailedLogin(cache, cleanName);
        return null;
      }
    }

    clearFailedLogin(cache, cleanName);
  }

  return {
    username: record.username,
    isAdmin: Boolean(record.isAdmin)
  };
}

function createSessionToken(userObj) {
  const exp = Date.now() + SESSION_TTL_MS;
  const payloadB64 = base64Url(JSON.stringify({ u: userObj.username, exp: exp }));
  return {
    token: payloadB64 + '.' + signPayload(payloadB64),
    exp: exp
  };
}

function verifySessionToken(rawToken) {
  const parts = String(rawToken || '').split('.');
  if (parts.length !== 2) return null;

  const expectedSig = signPayload(parts[0]);
  if (!constantTimeEqual(expectedSig, parts[1])) return null;

  let claims;
  try {
    const padded = parts[0] + '='.repeat((4 - (parts[0].length % 4)) % 4);
    claims = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(padded)).getDataAsString('UTF-8'));
  } catch (_) {
    return null;
  }

  if (!claims || !claims.u || !Number.isFinite(claims.exp) || claims.exp <= Date.now()) {
    return null;
  }

  return findUser(claims.u, null, false);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: 'error', message: 'Payload kosong.' });
    }

    let body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (_) {
      return jsonResponse({ status: 'error', message: 'Format payload tidak valid.' });
    }

    if (!body || typeof body !== 'object') {
      return jsonResponse({ status: 'error', message: 'Payload tidak valid.' });
    }

    if (body.action === 'login') {
      const uname = String(body.username || '').trim();
      const pwd = String(body.password || '').trim();
      if (!uname || !pwd) {
        return jsonResponse({ status: 'error', message: 'Username atau password salah.' });
      }
      const userObj = findUser(uname, pwd, true);
      if (!userObj) {
        return jsonResponse({ status: 'error', message: 'Username atau password salah.' });
      }
      const tok = createSessionToken(userObj);
      return jsonResponse({
        status: 'success',
        token: tok.token,
        user: {
          username: userObj.username,
          isAdmin: userObj.isAdmin,
          exp: tok.exp
        }
      });
    }

    const activeUser = verifySessionToken(body.token);
    if (!activeUser) {
      return jsonResponse({
        status: 'error',
        code: 'AUTH_EXPIRED',
        message: 'Sesi tidak valid atau telah berakhir.'
      });
    }

    if (body.action === 'read') {
      return jsonResponse(readData(body.nocache === true));
    }

    if (!activeUser.isAdmin) {
      return jsonResponse({
        status: 'error',
        code: 'FORBIDDEN',
        message: 'Akses ditolak. Hanya Admin yang dapat mengubah data.'
      });
    }

    if (body.action !== 'update' && body.action !== 'delete') {
      throw Error('Aksi tidak dikenali.');
    }

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      throw Error('Server sibuk. Muat ulang sebelum mencoba lagi.');
    }
    try {
      return jsonResponse(mutateData(body));
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return jsonResponse({
      status: 'error',
      code: err && err.code ? err.code : undefined,
      message: (err && err.code === 'RATE_LIMITED') ? err.message : ('Permintaan gagal: ' + err.message)
    });
  }
}

function formatDateText(val, tz) {
  return val instanceof Date
    ? Utilities.formatDate(val, tz, 'dd/MM/yyyy')
    : String(val || '').trim();
}

function extractMonthFromFormattedOrRaw(rawVal, formattedStr) {
  if (rawVal instanceof Date) {
    const m = Number(formattedStr.slice(3, 5));
    return MONTH_NAMES[m - 1] || '';
  }
  const s = formattedStr;
  const match = s.match(/^\d{4}[-/](\d{1,2})[-/]/) || s.match(/^\d{1,2}[-/](\d{1,2})[-/]/);
  const m = match ? Number(match[1]) : 0;
  return MONTH_NAMES[m - 1] || '';
}

function buildDataPayload(existingSheet, existingTz) {
  const s = existingSheet || getSheetByBookAndName(DATA_SPREADSHEET_ID, DATA_SHEET_NAME);
  const tz = existingTz || s.getParent().getSpreadsheetTimeZone();
  const n = s.getLastRow();
  const data = [];

  if (n > 1) {
    const rows = s.getRange(2, 1, n - 1, 12).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const nama = String(r[1] || '').trim();
      if (!nama) continue;

      const berangkatStr = formatDateText(r[3], tz);
      const pulangStr = formatDateText(r[4], tz);

      data.push([
        r[0] || (i + 1),
        nama,
        String(r[2] || '').trim(),
        berangkatStr,
        pulangStr,
        Number(r[5]) || 0,
        Number(r[6]) || 0,
        Number(r[7]) || 0,
        Number(r[8]) || 0,
        Number(r[9]) || 0,
        String(r[10] || '').trim(),
        Number(r[11]) || 0,
        extractMonthFromFormattedOrRaw(r[3], berangkatStr),
        i + 2
      ]);
    }
  }

  return {
    status: 'success',
    compact: true,
    data: data
  };
}

function invalidateDataCache(cacheOpt) {
  try {
    const cache = cacheOpt || CacheService.getScriptCache();
    const metaRaw = cache.get(DATA_CACHE_KEY);
    if (metaRaw) {
      try {
        const meta = JSON.parse(metaRaw);
        if (meta && meta.id && meta.n > 0 && meta.n <= MAX_CACHE_CHUNKS) {
          const keys = Array.from({ length: meta.n }, (_, i) => meta.id + ':' + i);
          keys.push(DATA_CACHE_KEY);
          cache.removeAll(keys);
          return;
        }
      } catch (_) {}
    }
    cache.remove(DATA_CACHE_KEY);
  } catch (_) {}
}

function cacheDataPayload(payload, cacheOpt) {
  try {
    const cache = cacheOpt || CacheService.getScriptCache();
    const serialized = JSON.stringify(payload);
    const gzBlob = Utilities.gzip(Utilities.newBlob(serialized, 'application/json'));
    const b64 = Utilities.base64Encode(gzBlob.getBytes());

    if (b64.length <= CACHE_CHUNK_SIZE) {
      cache.put(DATA_CACHE_KEY, JSON.stringify({ v: 2, gz: true, b64: b64 }), DATA_CACHE_TTL);
      return;
    }

    const chunkId = Utilities.getUuid();
    const chunks = {};
    let count = 0;
    for (let i = 0; i < b64.length; i += CACHE_CHUNK_SIZE) {
      chunks[chunkId + ':' + (count++)] = b64.slice(i, i + CACHE_CHUNK_SIZE);
    }
    if (count > MAX_CACHE_CHUNKS) return;

    cache.putAll(chunks, DATA_CACHE_TTL);
    cache.put(DATA_CACHE_KEY, JSON.stringify({ v: 2, gz: true, id: chunkId, n: count }), DATA_CACHE_TTL);
  } catch (_) {}
}

function readCachedDataPayload(cache) {
  try {
    const raw = cache.get(DATA_CACHE_KEY);
    if (!raw) return null;

    const meta = JSON.parse(raw);
    if (!meta || meta.v !== 2 || !meta.gz) return null;

    let b64 = null;
    if (typeof meta.b64 === 'string') {
      b64 = meta.b64;
    } else if (meta.id && meta.n > 0 && meta.n <= MAX_CACHE_CHUNKS) {
      const keys = Array.from({ length: meta.n }, (_, i) => meta.id + ':' + i);
      const parts = cache.getAll(keys);
      if (!keys.every(k => typeof parts[k] === 'string')) {
        return null;
      }
      b64 = keys.map(k => parts[k]).join('');
    }

    if (!b64) return null;

    const gzBytes = Utilities.base64Decode(b64);
    const jsonStr = Utilities.ungzip(Utilities.newBlob(gzBytes, 'application/x-gzip')).getDataAsString('UTF-8');
    return JSON.parse(jsonStr);
  } catch (_) {
    return null;
  }
}

function readData(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cachedPayload = readCachedDataPayload(cache);
    if (cachedPayload) return cachedPayload;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw Error('Server sibuk. Silakan coba lagi.');
  }
  try {
    if (!forceRefresh) {
      const cachedAfterLock = readCachedDataPayload(cache);
      if (cachedAfterLock) return cachedAfterLock;
    }

    const payload = buildDataPayload();
    cacheDataPayload(payload, cache);
    return payload;
  } finally {
    lock.releaseLock();
  }
}

function parseInputDate(val, tz) {
  if (!val) return null;
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return Utilities.parseDate(s, tz, 'yyyy-MM-dd');
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return Utilities.parseDate(s, tz, 'dd/MM/yyyy');
  throw Error('Format tanggal tidak valid.');
}

function parseNonNegativeCost(val, label) {
  if (val === undefined || val === null || val === '') return 0;
  const num = Number(val);
  if (!Number.isFinite(num) || num < 0) {
    throw Error(label + ' harus berupa angka non-negatif.');
  }
  return num;
}

function mutateData(body) {
  const trip = body.trip || {};
  const rowIndex = Number(trip.rowIndex);
  const s = getSheetByBookAndName(DATA_SPREADSHEET_ID, DATA_SHEET_NAME);

  if (!Number.isInteger(rowIndex) || rowIndex < 2 || rowIndex > s.getLastRow()) {
    throw Error('Baris tidak valid. Muat ulang data.');
  }

  const existing = s.getRange(rowIndex, 1, 1, 12).getValues()[0];
  if (!trip.originalNama || String(existing[1]).trim() !== String(trip.originalNama).trim()) {
    throw Error('Data telah berubah. Muat ulang data terlebih dahulu.');
  }

  const cache = CacheService.getScriptCache();
  const tz = s.getParent().getSpreadsheetTimeZone();

  if (body.action === 'delete') {
    invalidateDataCache(cache);
    s.deleteRow(rowIndex);
    const remaining = s.getLastRow() - 1;
    if (remaining > 0) {
      s.getRange(2, 1, remaining, 1).setValues(
        Array.from({ length: remaining }, (_, idx) => [idx + 1])
      );
    }
  } else {
    const lokus = String(trip.lokus !== undefined ? trip.lokus : (existing[10] || '')).trim();
    if (!lokus) {
      throw Error('Tujuan (Lokus) tidak boleh kosong.');
    }

    const startDate = parseInputDate(trip.berangkat, tz) || existing[3];
    const endDate = parseInputDate(trip.pulang, tz) || existing[4];
    if (startDate instanceof Date && endDate instanceof Date && endDate.getTime() < startDate.getTime()) {
      throw Error('Tanggal pulang tidak boleh sebelum tanggal berangkat.');
    }

    const durasi = Math.floor(Number(trip.durasi));
    if (!Number.isFinite(durasi) || durasi < 1) {
      throw Error('Durasi perjalanan minimal 1 hari.');
    }

    const costs = [
      parseNonNegativeCost(trip.uh, 'Uang Harian'),
      parseNonNegativeCost(trip.transport, 'Transport'),
      parseNonNegativeCost(trip.penginapan, 'Penginapan'),
      parseNonNegativeCost(trip.representatif, 'Representatif')
    ];
    const totalBiaya = costs.reduce((acc, v) => acc + v, 0);

    invalidateDataCache(cache);
    s.getRange(rowIndex, 4, 1, 9).setValues([[
      startDate,
      endDate,
      durasi,
      costs[0],
      costs[1],
      costs[2],
      costs[3],
      lokus,
      totalBiaya
    ]]);
  }

  SpreadsheetApp.flush();
  const updatedPayload = buildDataPayload(s, tz);
  cacheDataPayload(updatedPayload, cache);

  return {
    status: 'success',
    payload: updatedPayload,
    message: 'Data berhasil diperbarui.'
  };
}
