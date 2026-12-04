const USERS_SPREADSHEET_ID = '1NfVcy1FutwkjRpMUwan7rA3OVO5zihuQARC8kF49QD8';
const DATA_SPREADSHEET_ID  = '1GW0a8jngoW_ZLCDealtARgGDOE7a_dDZAMQ5v4oDnFo';

const DATA_SHEET_NAME  = 'data';
const USERS_SHEET_NAME = 'users';

const DATA_CACHE_KEY   = 'PERJADIN_DATA_V3';
const USERS_CACHE_KEY  = 'PERJADIN_USERS_V1';
const DATA_CACHE_TTL   = 900;      // 15 minutes
const USERS_CACHE_TTL  = 600;      // 10 minutes
const SESSION_TTL_MS   = 28800000; // 8 hours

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

  const s = getSheetByBookAndName(USERS_SPREADSHEET_ID, USERS_SHEET_NAME);
  const n = s.getLastRow();
  const map = {};
  if (n >= 2) {
    const rows = s.getRange(2, 1, n - 1, 3).getDisplayValues();
    for (let i = 0; i < rows.length; i++) {
      const rawUser = String(rows[i][0] || '').trim();
      if (!rawUser) continue;
      const key = rawUser.toLowerCase();
      map[key] = {
        username: rawUser,
        password: String(rows[i][1] || '').trim(),
        isAdmin: String(rows[i][2] || '').trim().toUpperCase() === 'YES'
      };
    }
  }

  try {
    cache.put(USERS_CACHE_KEY, JSON.stringify(map), USERS_CACHE_TTL);
  } catch (_) {}

  return map;
}

function findUser(name, password, requirePassword) {
  const cleanName = String(name || '').trim().toLowerCase();
  if (!cleanName) return null;

  let usersMap = loadUsersMap(false);
  let record = usersMap[cleanName] || null;

  if (!record && requirePassword) {
    usersMap = loadUsersMap(true);
    record = usersMap[cleanName] || null;
  }

  if (!record) return null;

  if (requirePassword) {
    const cleanPwd = String(password || '').trim();
    if (!cleanPwd || record.password !== cleanPwd) {
      usersMap = loadUsersMap(true);
      record = usersMap[cleanName] || null;
      if (!record || record.password !== cleanPwd) return null;
    }
  }

  return {
    username: record.username,
    isAdmin: Boolean(record.isAdmin)
  };
}

function getHmacSecret() {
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
  return secret;
}

function base64Url(bytesOrStr) {
  return Utilities.base64EncodeWebSafe(bytesOrStr).replace(/=+$/, '');
}

function signPayload(payloadB64) {
  return base64Url(Utilities.computeHmacSha256Signature(payloadB64, getHmacSecret()));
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
  if (expectedSig.length !== parts[1].length) return null;

  let diff = 0;
  for (let i = 0; i < expectedSig.length; i++) {
    diff |= expectedSig.charCodeAt(i) ^ parts[1].charCodeAt(i);
  }
  if (diff !== 0) return null;

  let claims;
  try {
    const padded = parts[0] + '='.repeat((4 - (parts[0].length % 4)) % 4);
    claims = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(padded)).getDataAsString());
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

    const body = JSON.parse(e.postData.contents);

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
      message: 'Permintaan gagal: ' + err.message
    });
  }
}

function formatDateText(val, tz) {
  return val instanceof Date
    ? Utilities.formatDate(val, tz, 'dd/MM/yyyy')
    : String(val || '').trim();
}

function extractMonthName(val, tz) {
  const m = val instanceof Date
    ? Number(Utilities.formatDate(val, tz, 'M'))
    : Number((String(val || '').match(/^\d{4}[-/](\d{1,2})[-/]/) || String(val || '').match(/^\d{1,2}[-/](\d{1,2})[-/]/) || [])[1]);
  return [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ][m - 1] || '';
}

function buildDataPayload() {
  const s = getSheetByBookAndName(DATA_SPREADSHEET_ID, DATA_SHEET_NAME);
  const tz = s.getParent().getSpreadsheetTimeZone();
  const n = s.getLastRow();
  const data = [];

  if (n > 1) {
    const rows = s.getRange(2, 1, n - 1, 12).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (!String(r[1] || '').trim()) continue;
      data.push([
        r[0] || (i + 1),
        String(r[1]).trim(),
        String(r[2] || '').trim(),
        formatDateText(r[3], tz),
        formatDateText(r[4], tz),
        Number(r[5]) || 0,
        Number(r[6]) || 0,
        Number(r[7]) || 0,
        Number(r[8]) || 0,
        Number(r[9]) || 0,
        String(r[10] || '').trim(),
        Number(r[11]) || 0,
        extractMonthName(r[3], tz),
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

function invalidateDataCache() {
  try {
    CacheService.getScriptCache().remove(DATA_CACHE_KEY);
  } catch (_) {}
}

function cacheDataPayload(payload) {
  try {
    const cache = CacheService.getScriptCache();
    const serialized = JSON.stringify(payload).replace(
      /[\uD800-\uDFFF]/g,
      ch => '\\u' + ch.charCodeAt(0).toString(16).padStart(4, '0')
    );
    const chunkId = Utilities.getUuid();
    const chunks = {};
    let count = 0;
    for (let i = 0; i < serialized.length; i += 20000) {
      chunks[chunkId + ':' + (count++)] = serialized.slice(i, i + 20000);
    }
    if (count > 100) return;
    cache.putAll(chunks, DATA_CACHE_TTL);
    cache.put(DATA_CACHE_KEY, JSON.stringify({ id: chunkId, n: count }), DATA_CACHE_TTL);
  } catch (_) {}
}

function readData(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    try {
      const metaRaw = cache.get(DATA_CACHE_KEY);
      if (metaRaw) {
        const meta = JSON.parse(metaRaw);
        if (meta && meta.n > 0 && meta.n <= 100) {
          const keys = Array.from({ length: meta.n }, (_, i) => meta.id + ':' + i);
          const parts = cache.getAll(keys);
          if (keys.every(k => typeof parts[k] === 'string')) {
            return JSON.parse(keys.map(k => parts[k]).join(''));
          }
        }
      }
    } catch (_) {}
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw Error('Server sibuk. Silakan coba lagi.');
  }
  try {
    const payload = buildDataPayload();
    cacheDataPayload(payload);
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

  invalidateDataCache();

  if (body.action === 'delete') {
    s.deleteRow(rowIndex);
    const remaining = s.getLastRow() - 1;
    if (remaining > 0) {
      s.getRange(2, 1, remaining, 1).setValues(
        Array.from({ length: remaining }, (_, idx) => [idx + 1])
      );
    }
  } else {
    const tz = s.getParent().getSpreadsheetTimeZone();
    const costs = [trip.uh, trip.transport, trip.penginapan, trip.representatif].map(v => Number(v) || 0);
    const totalBiaya = costs.reduce((acc, v) => acc + v, 0);
    const startDate = parseInputDate(trip.berangkat, tz) || existing[3];
    const endDate = parseInputDate(trip.pulang, tz) || existing[4];
    const durasi = Math.max(1, Number(trip.durasi) || 1);
    const lokus = String(trip.lokus || existing[10] || '').trim();

    s.getRange(rowIndex, 2, 1, 11).setValues([[
      existing[1],
      existing[2],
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
  invalidateDataCache();
  const updatedPayload = buildDataPayload();
  cacheDataPayload(updatedPayload);

  return {
    status: 'success',
    payload: updatedPayload,
    message: 'Data berhasil diperbarui.'
  };
}
