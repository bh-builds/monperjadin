const USERS_SPREADSHEET_ID = '1GW0a8jngoW_ZLCDealtARgGDOE7a_dDZAMQ5v4oDnFo';
const DATA_SPREADSHEET_ID  = '1GW0a8jngoW_ZLCDealtARgGDOE7a_dDZAMQ5v4oDnFo';

const DATA_SHEET_NAME    = 'data';
const USERS_SHEET_NAME   = 'admin';
const PEGAWAI_SHEET_NAME = 'listpegawai';

const DATA_CACHE_KEY           = 'PERJADIN_DATA_V6';
const USERS_CACHE_KEY          = 'PERJADIN_USERS_V3';
const PEGAWAI_CACHE_KEY        = 'PERJADIN_PEGAWAI_V1';
const HMAC_CACHE_KEY           = 'PERJADIN_HMAC_V1';
const USERS_RELOAD_GUARD_KEY   = 'PERJADIN_USERS_RELOAD_CD';
const LOGIN_FAIL_PREFIX        = 'PERJADIN_LOGIN_FAIL_';

const HMAC_SECRET_PROP         = 'AUTH_HMAC_SECRET';
const USERS_SNAPSHOT_PROP      = 'PERJADIN_USERS_SNAP_V2';

const DATA_CACHE_TTL           = 21600;    // 6 hours (ScriptCache max)
const USERS_CACHE_TTL          = 3600;     // 1 hour
const PEGAWAI_CACHE_TTL        = 21600;    // 6 hours (ScriptCache max)
const HMAC_CACHE_TTL           = 21600;    // 6 hours (ScriptCache max)
const USERS_RELOAD_COOLDOWN    = 45;       // 45 seconds between forced users reloads
const LOGIN_FAIL_WINDOW_SEC    = 300;      // 5 minutes throttle window
const LOGIN_MAX_FAILS          = 5;        // Max consecutive failed logins before cooldown
const SESSION_TTL_MS           = 28800000; // 8 hours
const CACHE_CHUNK_SIZE         = 90000;    // Safe margin under CacheService 100KB limit
const MAX_CACHE_CHUNKS         = 50;
const MAX_PROP_VALUE_LEN       = 8800;     // Safe margin under PropertiesService 9KB limit

const DATA_COL_COUNT           = 13;       // A:M (No, Nama, NIP, LinkST, Berangkat, Pulang, Durasi, UH, Transport, Penginapan 30%, Representatif, Lokus, Total)
const PEGAWAI_COL_COUNT        = 3;        // A:C (No, Nama, NIP)

const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'
];

let cachedHmacSecret = null;

function rawJsonResponse(jsonStr) {
  return ContentService
    .createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonResponse(obj) {
  return rawJsonResponse(JSON.stringify(obj));
}

function safeReleaseLock(lock) {
  if (!lock) return;
  try {
    lock.releaseLock();
  } catch (_) {}
}

function doGet(e) {
  if (e && e.parameter && e.parameter.ping === '1') {
    try {
      const cache = CacheService.getScriptCache();
      const batch = cache.getAll([HMAC_CACHE_KEY, USERS_CACHE_KEY, DATA_CACHE_KEY, PEGAWAI_CACHE_KEY]);
      if (batch && typeof batch[HMAC_CACHE_KEY] === 'string' && batch[HMAC_CACHE_KEY]) {
        cachedHmacSecret = batch[HMAC_CACHE_KEY];
      }
      if (!batch || !batch[HMAC_CACHE_KEY] || !batch[USERS_CACHE_KEY]) {
        const allProps = PropertiesService.getScriptProperties().getProperties();
        if (allProps[HMAC_SECRET_PROP] && !cachedHmacSecret) {
          cachedHmacSecret = allProps[HMAC_SECRET_PROP];
          cache.put(HMAC_CACHE_KEY, cachedHmacSecret, HMAC_CACHE_TTL);
        }
        if (!batch || !batch[USERS_CACHE_KEY]) {
          const snap = decodeUsersSnapshot(allProps[USERS_SNAPSHOT_PROP]);
          if (snap && Number.isFinite(snap.ts) && (Date.now() - snap.ts) < (USERS_CACHE_TTL * 1000)) {
            cache.put(USERS_CACHE_KEY, JSON.stringify(snap.map), USERS_CACHE_TTL);
          }
        }
      }
      // Pre-warm data & listpegawai caches silently if missing so first login load is instant
      if (!batch || !batch[DATA_CACHE_KEY] || !batch[PEGAWAI_CACHE_KEY]) {
        const lock = LockService.getScriptLock();
        if (lock.tryLock(2000)) {
          try {
            if (!batch || !batch[DATA_CACHE_KEY]) {
              if (!decodeCachedRawJson(cache)) {
                const built = buildDataPayload();
                cacheRawJson(built.rawJson, cache);
              }
            }
            if (!batch || !batch[PEGAWAI_CACHE_KEY]) {
              const builtPegawai = buildPegawaiPayload();
              cache.put(PEGAWAI_CACHE_KEY, builtPegawai.rawJson, PEGAWAI_CACHE_TTL);
            }
          } finally {
            safeReleaseLock(lock);
          }
        }
      }
    } catch (_) {}
    return jsonResponse({ status: 'ok', ts: Date.now() });
  }
  return jsonResponse({
    status: 'error',
    code: 'AUTH_REQUIRED',
    message: 'Gunakan aplikasi untuk login.'
  });
}

function getBookAndSheet(spreadsheetId, sheetName) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const s = ss.getSheetByName(sheetName);
  if (!s) throw Error('Sheet tidak ditemukan: ' + sheetName);
  return { ss: ss, sheet: s };
}

function getLastPopulatedRowIndex(sheet, keyColOneBased) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;

  const rowCount = lastRow - 1;
  const keyVals = sheet.getRange(2, keyColOneBased, rowCount, 1).getValues();
  for (let i = keyVals.length - 1; i >= 0; i--) {
    if (String(keyVals[i][0] || '').trim() !== '') {
      return i + 2;
    }
  }
  return 1;
}

function getPopulatedRows(sheet, maxCols, keyColOneBased, scanThreshold) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  let rowCount = lastRow - 1;
  if (rowCount > (scanThreshold || 3000)) {
    const keyVals = sheet.getRange(2, keyColOneBased, rowCount, 1).getValues();
    let lastNonEmpty = -1;
    for (let i = keyVals.length - 1; i >= 0; i--) {
      if (String(keyVals[i][0] || '').trim() !== '') {
        lastNonEmpty = i;
        break;
      }
    }
    if (lastNonEmpty < 0) return [];
    rowCount = lastNonEmpty + 1;
  }

  return sheet.getRange(2, 1, rowCount, maxCols).getValues();
}

function ensureHmacSecretFromProps(allProps, cache) {
  if (cachedHmacSecret) return cachedHmacSecret;

  const props = PropertiesService.getScriptProperties();
  let secret = allProps ? allProps[HMAC_SECRET_PROP] : props.getProperty(HMAC_SECRET_PROP);
  if (!secret) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      secret = props.getProperty(HMAC_SECRET_PROP);
      if (!secret) {
        secret = Utilities.getUuid() + Utilities.getUuid();
        props.setProperty(HMAC_SECRET_PROP, secret);
      }
    } finally {
      safeReleaseLock(lock);
    }
  }

  cachedHmacSecret = secret;
  try {
    (cache || CacheService.getScriptCache()).put(HMAC_CACHE_KEY, secret, HMAC_CACHE_TTL);
  } catch (_) {}
  return secret;
}

function getHmacSecret(cacheOpt) {
  if (cachedHmacSecret) return cachedHmacSecret;

  const cache = cacheOpt || CacheService.getScriptCache();
  try {
    const cachedSecret = cache.get(HMAC_CACHE_KEY);
    if (cachedSecret) {
      cachedHmacSecret = cachedSecret;
      return cachedSecret;
    }
  } catch (_) {}

  return ensureHmacSecretFromProps(null, cache);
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

function signPayload(payloadB64, cacheOpt) {
  return base64Url(Utilities.computeHmacSha256Signature(payloadB64, getHmacSecret(cacheOpt)));
}

function encodeUsersSnapshot(map) {
  const payload = JSON.stringify({ v: 2, ts: Date.now(), map: map });
  const gzBlob = Utilities.gzip(Utilities.newBlob(payload, 'application/json'));
  return Utilities.base64Encode(gzBlob.getBytes());
}

function decodeUsersSnapshot(b64) {
  if (!b64 || typeof b64 !== 'string') return null;
  try {
    const gzBytes = Utilities.base64Decode(b64);
    const jsonStr = Utilities.ungzip(Utilities.newBlob(gzBytes, 'application/x-gzip')).getDataAsString('UTF-8');
    const parsed = JSON.parse(jsonStr);
    if (!parsed || parsed.v !== 2 || !parsed.map || typeof parsed.map !== 'object') return null;
    return parsed;
  } catch (_) {
    return null;
  }
}

function loadUsersMap(forceRefresh, cacheOpt, opts) {
  const cache = cacheOpt || CacheService.getScriptCache();
  const options = opts || {};

  if (!forceRefresh) {
    const rawCached = (options.preloadedUsersRaw !== undefined)
      ? options.preloadedUsersRaw
      : cache.get(USERS_CACHE_KEY);
    if (rawCached) {
      try {
        const parsed = JSON.parse(rawCached);
        if (parsed && typeof parsed === 'object') return parsed;
      } catch (_) {}
    }

    try {
      const allProps = PropertiesService.getScriptProperties().getProperties();
      ensureHmacSecretFromProps(allProps, cache);
      const snap = decodeUsersSnapshot(allProps[USERS_SNAPSHOT_PROP]);
      if (snap) {
        const isFresh = Number.isFinite(snap.ts) && (Date.now() - snap.ts) < (USERS_CACHE_TTL * 1000);
        if (options.allowStaleSnapshot || isFresh) {
          try {
            cache.put(USERS_CACHE_KEY, JSON.stringify(snap.map), USERS_CACHE_TTL);
          } catch (_) {}
          return snap.map;
        }
      }
    } catch (_) {}
  }

  const secret = getHmacSecret(cache);
  const s = getBookAndSheet(USERS_SPREADSHEET_ID, USERS_SHEET_NAME).sheet;
  const rows = getPopulatedRows(s, 3, 1, 500);
  const map = {};

  for (let i = 0; i < rows.length; i++) {
    const rawUser = String(rows[i][0] || '').trim();
    if (!rawUser) continue;
    const key = rawUser.toLowerCase();
    const rawPwdCell = rows[i][1];
    const rawPwd = (rawPwdCell === null || rawPwdCell === undefined) ? '' : String(rawPwdCell).trim();
    map[key] = {
      username: rawUser,
      pwdDigest: rawPwd ? hashPasswordForCache(rawPwd, secret) : '',
      isAdmin: String(rows[i][2] || '').trim().toUpperCase() === 'YES'
    };
  }

  try {
    cache.putAll({
      [USERS_CACHE_KEY]: JSON.stringify(map)
    }, USERS_CACHE_TTL);
    cache.put(USERS_RELOAD_GUARD_KEY, '1', USERS_RELOAD_COOLDOWN);
  } catch (_) {}

  try {
    const props = PropertiesService.getScriptProperties();
    const snapB64 = encodeUsersSnapshot(map);
    if (snapB64.length <= MAX_PROP_VALUE_LEN) {
      props.setProperty(USERS_SNAPSHOT_PROP, snapB64);
    } else {
      props.deleteProperty(USERS_SNAPSHOT_PROP);
    }
  } catch (_) {}

  return map;
}

function getLoginFailKey(cleanName) {
  return LOGIN_FAIL_PREFIX + base64Url(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, cleanName, Utilities.Charset.UTF_8)
  ).slice(0, 24);
}

function recordFailedLogin(cache, failKey, currentFailCount) {
  try {
    const next = (Number(currentFailCount) || 0) + 1;
    cache.put(failKey, String(next), LOGIN_FAIL_WINDOW_SEC);
    return next;
  } catch (_) {
    return 1;
  }
}

function findUserForLogin(name, password, cache) {
  const cleanName = String(name || '').trim().toLowerCase();
  if (!cleanName) return null;

  const failKey = getLoginFailKey(cleanName);
  let preloadedUsersRaw = null;
  let failCount = 0;
  let reloadBlocked = false;

  try {
    const batch = cache.getAll([HMAC_CACHE_KEY, USERS_CACHE_KEY, failKey, USERS_RELOAD_GUARD_KEY]);
    if (batch) {
      if (typeof batch[HMAC_CACHE_KEY] === 'string' && batch[HMAC_CACHE_KEY]) {
        cachedHmacSecret = batch[HMAC_CACHE_KEY];
      }
      preloadedUsersRaw = (typeof batch[USERS_CACHE_KEY] === 'string') ? batch[USERS_CACHE_KEY] : null;
      failCount = Number(batch[failKey]) || 0;
      reloadBlocked = Boolean(batch[USERS_RELOAD_GUARD_KEY]);
    }
  } catch (_) {}

  if (failCount >= LOGIN_MAX_FAILS) {
    const err = Error('Terlalu banyak percobaan login gagal. Silakan tunggu beberapa menit.');
    err.code = 'RATE_LIMITED';
    throw err;
  }

  let usersMap = loadUsersMap(false, cache, {
    preloadedUsersRaw: preloadedUsersRaw,
    allowStaleSnapshot: true
  });
  let record = usersMap[cleanName] || null;

  if (!record && !reloadBlocked) {
    usersMap = loadUsersMap(true, cache);
    record = usersMap[cleanName] || null;
    reloadBlocked = true;
  }

  if (!record) {
    recordFailedLogin(cache, failKey, failCount);
    return null;
  }

  const cleanPwd = String(password || '').trim();
  if (!cleanPwd) {
    recordFailedLogin(cache, failKey, failCount);
    return null;
  }

  const inputDigest = hashPasswordForCache(cleanPwd, getHmacSecret(cache));
  if (!record.pwdDigest || !constantTimeEqual(record.pwdDigest, inputDigest)) {
    if (!reloadBlocked) {
      usersMap = loadUsersMap(true, cache);
      record = usersMap[cleanName] || null;
    }
    if (!record || !record.pwdDigest || !constantTimeEqual(record.pwdDigest, inputDigest)) {
      recordFailedLogin(cache, failKey, failCount);
      return null;
    }
  }

  if (failCount > 0) {
    try {
      cache.remove(failKey);
    } catch (_) {}
  }

  return {
    username: record.username,
    isAdmin: Boolean(record.isAdmin)
  };
}

function findUserLive(name, cache) {
  const cleanName = String(name || '').trim().toLowerCase();
  if (!cleanName) return null;

  const usersMap = loadUsersMap(false, cache, { allowStaleSnapshot: false });
  const record = usersMap[cleanName] || null;
  if (!record) return null;

  return {
    username: record.username,
    isAdmin: Boolean(record.isAdmin)
  };
}

function createSessionToken(userObj, cacheOpt) {
  const exp = Date.now() + SESSION_TTL_MS;
  const payloadB64 = base64Url(JSON.stringify({ u: userObj.username, exp: exp }));
  return {
    token: payloadB64 + '.' + signPayload(payloadB64, cacheOpt),
    exp: exp
  };
}

function verifySessionToken(rawToken, checkLiveUser, cacheOpt) {
  const parts = String(rawToken || '').split('.');
  if (parts.length !== 2) return null;

  const expectedSig = signPayload(parts[0], cacheOpt);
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

  if (!checkLiveUser) {
    return { username: String(claims.u), isAdmin: false };
  }

  return findUserLive(claims.u, cacheOpt);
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

    const cache = CacheService.getScriptCache();

    if (body.action === 'login') {
      const uname = String(body.username || '').trim();
      const pwd = String(body.password || '').trim();
      if (!uname || !pwd) {
        return jsonResponse({ status: 'error', message: 'Username atau password salah.' });
      }
      const userObj = findUserForLogin(uname, pwd, cache);
      if (!userObj) {
        return jsonResponse({ status: 'error', message: 'Username atau password salah.' });
      }
      const tok = createSessionToken(userObj, cache);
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

    if (body.action === 'logout') {
      // Avoid wiping shared script caches or releasing unowned locks for other active users.
      if (body.token) {
        try {
          const active = verifySessionToken(body.token, false, cache);
          if (active && active.username) {
            cache.remove(getLoginFailKey(String(active.username).trim().toLowerCase()));
          }
        } catch (_) {}
      }
      return jsonResponse({
        status: 'success',
        message: 'Logout berhasil.'
      });
    }

    if (body.action === 'read') {
      const forceRefresh = body.nocache === true;
      let preloadedDataRaw;
      try {
        const keysToFetch = forceRefresh ? [HMAC_CACHE_KEY] : [HMAC_CACHE_KEY, DATA_CACHE_KEY];
        const batch = cache.getAll(keysToFetch);
        if (batch && typeof batch[HMAC_CACHE_KEY] === 'string' && batch[HMAC_CACHE_KEY]) {
          cachedHmacSecret = batch[HMAC_CACHE_KEY];
        }
        if (!forceRefresh && batch) {
          preloadedDataRaw = (typeof batch[DATA_CACHE_KEY] === 'string') ? batch[DATA_CACHE_KEY] : null;
        }
      } catch (_) {}

      const activeUser = verifySessionToken(body.token, false, cache);
      if (!activeUser) {
        return jsonResponse({
          status: 'error',
          code: 'AUTH_EXPIRED',
          message: 'Sesi tidak valid atau telah berakhir.'
        });
      }

      return rawJsonResponse(readData(forceRefresh, cache, preloadedDataRaw));
    }

    if (body.action === 'pegawai' || body.action === 'listpegawai') {
      const forceRefresh = body.nocache === true;
      let preloadedPegawaiRaw;
      try {
        const keysToFetch = forceRefresh ? [HMAC_CACHE_KEY] : [HMAC_CACHE_KEY, PEGAWAI_CACHE_KEY];
        const batch = cache.getAll(keysToFetch);
        if (batch && typeof batch[HMAC_CACHE_KEY] === 'string' && batch[HMAC_CACHE_KEY]) {
          cachedHmacSecret = batch[HMAC_CACHE_KEY];
        }
        if (!forceRefresh && batch) {
          preloadedPegawaiRaw = (typeof batch[PEGAWAI_CACHE_KEY] === 'string') ? batch[PEGAWAI_CACHE_KEY] : null;
        }
      } catch (_) {}

      const activeUser = verifySessionToken(body.token, false, cache);
      if (!activeUser) {
        return jsonResponse({
          status: 'error',
          code: 'AUTH_EXPIRED',
          message: 'Sesi tidak valid atau telah berakhir.'
        });
      }

      return rawJsonResponse(readPegawai(forceRefresh, cache, preloadedPegawaiRaw));
    }

    const activeUser = verifySessionToken(body.token, true, cache);
    if (!activeUser) {
      return jsonResponse({
        status: 'error',
        code: 'AUTH_EXPIRED',
        message: 'Sesi tidak valid atau telah berakhir.'
      });
    }

    if (!activeUser.isAdmin) {
      return jsonResponse({
        status: 'error',
        code: 'FORBIDDEN',
        message: 'Akses ditolak. Hanya Admin yang dapat mengubah data.'
      });
    }

    if (body.action !== 'create' && body.action !== 'update' && body.action !== 'delete') {
      throw Error('Aksi tidak dikenali.');
    }

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(8000)) {
      throw Error('Server sibuk. Muat ulang sebelum mencoba lagi.');
    }
    try {
      if (body.action === 'create') {
        return jsonResponse(createRows(body, cache));
      }
      return jsonResponse(mutateData(body, cache));
    } finally {
      safeReleaseLock(lock);
    }
  } catch (err) {
    return jsonResponse({
      status: 'error',
      code: err && err.code ? err.code : undefined,
      message: (err && err.code === 'RATE_LIMITED') ? err.message : ('Permintaan gagal: ' + err.message)
    });
  }
}

function getTzOffsetMs(tz) {
  const z = Utilities.formatDate(new Date(), tz, 'Z');
  const match = z.match(/^([+-])(\d{2})(\d{2})$/);
  if (!match) return 0;
  const sign = match[1] === '-' ? -1 : 1;
  return sign * ((Number(match[2]) * 60) + Number(match[3])) * 60000;
}

function buildPegawaiPayload(existingSheet) {
  const s = existingSheet || getBookAndSheet(DATA_SPREADSHEET_ID, PEGAWAI_SHEET_NAME).sheet;
  // Columns A:C (3 columns): 0: No, 1: Nama, 2: NIP
  const rows = getPopulatedRows(s, PEGAWAI_COL_COUNT, 2, 1000);
  const pegawai = [];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const nama = String(r[1] || '').trim();
    if (!nama) continue;

    pegawai.push({
      no: r[0] || (i + 1),
      nama: nama,
      nip: String(r[2] || '').trim()
    });
  }

  const payload = {
    status: 'success',
    pegawai: pegawai
  };

  return {
    payload: payload,
    rawJson: JSON.stringify(payload)
  };
}

function readPegawai(forceRefresh, cacheOpt, preloadedPegawaiRaw) {
  const cache = cacheOpt || CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = (preloadedPegawaiRaw !== undefined) ? preloadedPegawaiRaw : cache.get(PEGAWAI_CACHE_KEY);
    if (cached) return cached;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) {
    if (!forceRefresh) {
      const cachedAfterWait = cache.get(PEGAWAI_CACHE_KEY);
      if (cachedAfterWait) return cachedAfterWait;
    }
    throw Error('Server sibuk. Silakan coba lagi.');
  }
  try {
    if (!forceRefresh) {
      const cachedAfterLock = cache.get(PEGAWAI_CACHE_KEY);
      if (cachedAfterLock) return cachedAfterLock;
    }

    const built = buildPegawaiPayload();
    try {
      cache.put(PEGAWAI_CACHE_KEY, built.rawJson, PEGAWAI_CACHE_TTL);
    } catch (_) {}
    return built.rawJson;
  } finally {
    safeReleaseLock(lock);
  }
}

function buildDataPayload(existingSheet, existingTz) {
  let s = existingSheet;
  let tz = existingTz;
  if (!s) {
    const book = getBookAndSheet(DATA_SPREADSHEET_ID, DATA_SHEET_NAME);
    s = book.sheet;
    tz = tz || book.ss.getSpreadsheetTimeZone();
  } else if (!tz) {
    tz = s.getParent().getSpreadsheetTimeZone();
  }

  // Columns A:M (13 columns):
  // 0: No, 1: Nama, 2: NIP, 3: LinkST, 4: Berangkat, 5: Pulang,
  // 6: Durasi, 7: UH, 8: Transport, 9: Penginapan 30%, 10: Representatif, 11: Lokus, 12: Total
  const rows = getPopulatedRows(s, DATA_COL_COUNT, 2, 3000);
  const data = [];

  if (rows.length > 0) {
    const tzOffsetMs = getTzOffsetMs(tz);
    const tmpDate = new Date(0);

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const nama = String(r[1] || '').trim();
      if (!nama) continue;

      const linkST = String(r[3] || '').trim();

      let berangkatStr;
      let helperMonth;
      const rawBerangkat = r[4];
      if (rawBerangkat instanceof Date) {
        tmpDate.setTime(rawBerangkat.getTime() + tzOffsetMs);
        const day = tmpDate.getUTCDate();
        const month = tmpDate.getUTCMonth() + 1;
        berangkatStr = (day < 10 ? '0' : '') + day + '/' + (month < 10 ? '0' : '') + month + '/' + tmpDate.getUTCFullYear();
        helperMonth = MONTH_NAMES[month - 1] || '';
      } else {
        berangkatStr = String(rawBerangkat || '').trim();
        const mMatch = berangkatStr.match(/^\d{4}[-/](\d{1,2})[-/]/) || berangkatStr.match(/^\d{1,2}[-/](\d{1,2})[-/]/);
        helperMonth = mMatch ? (MONTH_NAMES[Number(mMatch[1]) - 1] || '') : '';
      }

      let pulangStr;
      const rawPulang = r[5];
      if (rawPulang instanceof Date) {
        tmpDate.setTime(rawPulang.getTime() + tzOffsetMs);
        const pDay = tmpDate.getUTCDate();
        const pMonth = tmpDate.getUTCMonth() + 1;
        pulangStr = (pDay < 10 ? '0' : '') + pDay + '/' + (pMonth < 10 ? '0' : '') + pMonth + '/' + tmpDate.getUTCFullYear();
      } else {
        pulangStr = String(rawPulang || '').trim();
      }

      // Preserve legacy indices 0..13; expose LinkST at index 14
      data.push([
        r[0] || (i + 1),
        nama,
        String(r[2] || '').trim(),
        berangkatStr,
        pulangStr,
        Number(r[6]) || 0,
        Number(r[7]) || 0,
        Number(r[8]) || 0,
        Number(r[9]) || 0,
        Number(r[10]) || 0,
        String(r[11] || '').trim(),
        Number(r[12]) || 0,
        helperMonth,
        i + 2,
        linkST
      ]);
    }
  }

  const payload = {
    status: 'success',
    compact: true,
    data: data
  };

  return {
    payload: payload,
    rawJson: JSON.stringify(payload)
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

function cacheRawJson(rawJson, cacheOpt) {
  try {
    const cache = cacheOpt || CacheService.getScriptCache();
    const gzBlob = Utilities.gzip(Utilities.newBlob(rawJson, 'application/json'));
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

function decodeCachedRawJson(cache, preloadedRaw) {
  try {
    const raw = (preloadedRaw !== undefined) ? preloadedRaw : cache.get(DATA_CACHE_KEY);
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
        cache.remove(DATA_CACHE_KEY);
        return null;
      }
      b64 = keys.map(k => parts[k]).join('');
    }

    if (!b64) return null;

    const gzBytes = Utilities.base64Decode(b64);
    return Utilities.ungzip(Utilities.newBlob(gzBytes, 'application/x-gzip')).getDataAsString('UTF-8');
  } catch (_) {
    try { cache.remove(DATA_CACHE_KEY); } catch (__) {}
    return null;
  }
}

function readData(forceRefresh, cacheOpt, preloadedDataRaw) {
  const cache = cacheOpt || CacheService.getScriptCache();
  if (!forceRefresh) {
    const cachedJson = decodeCachedRawJson(cache, preloadedDataRaw);
    if (cachedJson) return cachedJson;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) {
    if (!forceRefresh) {
      const cachedAfterWait = decodeCachedRawJson(cache);
      if (cachedAfterWait) return cachedAfterWait;
    }
    throw Error('Server sibuk. Silakan coba lagi.');
  }
  try {
    if (!forceRefresh) {
      const cachedAfterLock = decodeCachedRawJson(cache);
      if (cachedAfterLock) return cachedAfterLock;
    }

    const built = buildDataPayload();
    cacheRawJson(built.rawJson, cache);
    return built.rawJson;
  } finally {
    safeReleaseLock(lock);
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

function createRows(body, cacheOpt) {
  const st = body.st || body.trip || {};
  const linkST = String(st.linkST || '').trim();
  const lokus = String(st.lokus || '').trim();
  if (!lokus) {
    throw Error('Tujuan (Lokus) tidak boleh kosong.');
  }

  const book = getBookAndSheet(DATA_SPREADSHEET_ID, DATA_SHEET_NAME);
  const s = book.sheet;
  const tz = book.ss.getSpreadsheetTimeZone();

  const startDate = parseInputDate(st.berangkat, tz);
  const endDate = parseInputDate(st.pulang, tz);
  if (!startDate || !endDate) {
    throw Error('Tanggal berangkat dan tanggal pulang wajib diisi.');
  }
  if (endDate.getTime() < startDate.getTime()) {
    throw Error('Tanggal pulang tidak boleh sebelum tanggal berangkat.');
  }

  const computedDays = Math.round((endDate.getTime() - startDate.getTime()) / 86400000) + 1;
  const durasiRaw = Math.floor(Number(st.durasi));
  const durasi = (Number.isFinite(durasiRaw) && durasiRaw >= 1) ? durasiRaw : computedDays;

  const rawParticipants = Array.isArray(st.participants) ? st.participants : [];
  const seenKeys = {};
  const participants = [];
  for (let i = 0; i < rawParticipants.length; i++) {
    const p = rawParticipants[i] || {};
    const nama = String(p.nama || '').trim();
    const nip = String(p.nip || '').trim();
    if (!nama) continue;
    const dedupeKey = (nip || nama).toLowerCase();
    if (seenKeys[dedupeKey]) continue;
    seenKeys[dedupeKey] = true;
    participants.push({ nama: nama, nip: nip });
  }

  if (participants.length === 0) {
    throw Error('Pilih minimal satu pegawai dari daftar.');
  }

  const lastPopulatedRow = getLastPopulatedRowIndex(s, 2);
  const startRow = lastPopulatedRow + 1;
  const startNo = Math.max(1, lastPopulatedRow); // Row 2 starts at No = 1

  const newRows = participants.map((p, idx) => ([
    startNo + idx,
    p.nama,
    p.nip,
    linkST,
    startDate,
    endDate,
    durasi,
    0, // UH
    0, // Transport
    0, // Penginapan 30%
    0, // Representatif
    lokus,
    0  // Total
  ]));

  const cache = cacheOpt || CacheService.getScriptCache();
  invalidateDataCache(cache);
  s.getRange(startRow, 1, newRows.length, DATA_COL_COUNT).setValues(newRows);
  SpreadsheetApp.flush();

  const built = buildDataPayload(s, tz);
  cacheRawJson(built.rawJson, cache);

  return {
    status: 'success',
    addedCount: newRows.length,
    payload: built.payload,
    message: newRows.length + ' data Surat Tugas berhasil ditambahkan.'
  };
}

function mutateData(body, cacheOpt) {
  const trip = body.trip || {};
  const rowIndex = Number(trip.rowIndex);
  const book = getBookAndSheet(DATA_SPREADSHEET_ID, DATA_SHEET_NAME);
  const s = book.sheet;
  const tz = book.ss.getSpreadsheetTimeZone();

  if (!Number.isInteger(rowIndex) || rowIndex < 2 || rowIndex > s.getLastRow()) {
    throw Error('Baris tidak valid. Muat ulang data.');
  }

  const existing = s.getRange(rowIndex, 1, 1, DATA_COL_COUNT).getValues()[0];
  if (!trip.originalNama || String(existing[1]).trim() !== String(trip.originalNama).trim()) {
    throw Error('Data telah berubah. Muat ulang data terlebih dahulu.');
  }

  const cache = cacheOpt || CacheService.getScriptCache();

  if (body.action === 'delete') {
    invalidateDataCache(cache);
    s.deleteRow(rowIndex);
    const lastRow = s.getLastRow();
    if (lastRow >= 2) {
      const names = s.getRange(2, 2, lastRow - 1, 1).getValues();
      let populatedCount = 0;
      for (let i = names.length - 1; i >= 0; i--) {
        if (String(names[i][0] || '').trim() !== '') {
          populatedCount = i + 1;
          break;
        }
      }
      if (populatedCount > 0) {
        s.getRange(2, 1, populatedCount, 1).setValues(
          Array.from({ length: populatedCount }, (_, idx) => [idx + 1])
        );
      }
    }
  } else {
    const linkST = trip.linkST !== undefined
      ? String(trip.linkST || '').trim()
      : String(existing[3] || '').trim();

    const lokus = String(trip.lokus !== undefined ? trip.lokus : (existing[11] || '')).trim();
    if (!lokus) {
      throw Error('Tujuan (Lokus) tidak boleh kosong.');
    }

    const startDate = parseInputDate(trip.berangkat, tz) || existing[4];
    const endDate = parseInputDate(trip.pulang, tz) || existing[5];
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
    // Write columns D:M (LinkST, Berangkat, Pulang, Durasi, UH, Transport, Penginapan 30%, Representatif, Lokus, Total)
    s.getRange(rowIndex, 4, 1, 10).setValues([[
      linkST,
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
  const built = buildDataPayload(s, tz);
  cacheRawJson(built.rawJson, cache);

  return {
    status: 'success',
    payload: built.payload,
    message: 'Data berhasil diperbarui.'
  };
}

/**
 * Optional installable On-Edit trigger handler for DATA_SPREADSHEET_ID.
 * Clears the corresponding cache immediately when a sheet is edited manually outside the web app.
 */
function onSheetEdit(e) {
  const cache = CacheService.getScriptCache();
  const ssId = e && e.source ? e.source.getId() : '';
  const sheetName = e && e.range ? e.range.getSheet().getName() : '';

  if ((!ssId || ssId === DATA_SPREADSHEET_ID) && (!sheetName || sheetName === DATA_SHEET_NAME)) {
    invalidateDataCache(cache);
  }
  if ((!ssId || ssId === DATA_SPREADSHEET_ID) && (!sheetName || sheetName === PEGAWAI_SHEET_NAME)) {
    cache.remove(PEGAWAI_CACHE_KEY);
  }
  if ((!ssId || ssId === USERS_SPREADSHEET_ID) && (!sheetName || sheetName === USERS_SHEET_NAME)) {
    cache.remove(USERS_CACHE_KEY);
    try {
      PropertiesService.getScriptProperties().deleteProperty(USERS_SNAPSHOT_PROP);
    } catch (_) {}
  }
}

/**
 * Optional Time-Driven trigger handler (e.g., every 30 minutes).
 * Rebuilds the data & listpegawai caches only if ScriptCache has expired or been evicted.
 */
function warmCacheScheduled() {
  const cache = CacheService.getScriptCache();
  if (!decodeCachedRawJson(cache)) {
    readData(true, cache);
  }
  if (!cache.get(PEGAWAI_CACHE_KEY)) {
    readPegawai(true, cache);
  }
}
