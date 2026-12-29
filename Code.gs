const SHEETS = {
  BARANG: 'Barang',
  UNIT: 'Unit',
  PINJAM: 'Peminjaman',
  USERS: 'Users',
  LOG: 'AuditLog',
  SESSIONS: 'Sessions',
  ARSIP: 'ArsipHapus'
};

const HEADERS = {
  // Barang: master kode+nama+foto (total dihitung); Unit: id global + kode + status + keterangan + bmn.
  'Barang': ['kode', 'nama', 'foto'],
  'Unit': ['id', 'kode', 'status', 'keterangan', 'bmn', 'lokasi'],
  'Peminjaman': ['id', 'kode_unik', 'nama_barang', 'email', 'nama_peminjam', 'tgl_pinjam', 'status', 'tgl_kembali'],
  'Users': ['email', 'nama', 'divisi', 'role', 'terdaftar', 'password_hash'],
  'AuditLog': ['waktu', 'actor_email', 'aksi', 'target', 'detail'],
  'Sessions': ['token_hash', 'email', 'dibuat', 'kedaluwarsa', 'dicabut'],
  'ArsipHapus': ['waktu', 'actor_email', 'jenis', 'target', 'data_json']
};

function getCfg_(key, fallback) {
  try {
    const v = PropertiesService.getScriptProperties().getProperty(key);
    return (v === null || v === undefined || v === '') ? fallback : v;
  } catch (e) {
    return fallback;
  }
}
function getCfgList_(key, fallback) {
  const raw = getCfg_(key, '');
  if (!raw) return fallback;
  try {
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed)) return parsed.map(function(s) { return String(s); });
  } catch (e) {}
  return String(raw).split(',').map(function(s) { return s.trim(); }).filter(function(s) { return !!s; });
}
function getCfgBool_(key, fallback) {
  const raw = getCfg_(key, '');
  if (raw === '') return fallback;
  return String(raw).toLowerCase() === 'true';
}

const APP_NAME = getCfg_('APP_NAME', 'Aplikasi Peminjaman Aset');
const ORG_NAME = getCfg_('ORG_NAME', '');
const CONTACT_EMAIL = getCfg_('CONTACT_EMAIL', '');
const ALLOWED_SUFFIX = getCfg_('ALLOWED_SUFFIX', '');
const DEV_EMAILS = getCfgList_('DEV_EMAILS', []);
const GOOGLE_CLIENT_ID = getCfg_('GOOGLE_CLIENT_ID', '');
const GOOGLE_AUTO_REGISTER = getCfgBool_('GOOGLE_AUTO_REGISTER', true);
const VALID_ROLES = getCfgList_('VALID_ROLES', ['admin', 'user']);
const VALID_DIVISI = getCfgList_('VALID_DIVISI', ['Deputi 1', 'Deputi 2', 'Deputi 3', 'Deputi 4', 'Sekretariat']);
const LOGO_FILE_ID = getCfg_('LOGO_FILE_ID', '');
const WEB_APP_EXEC_URL = getCfg_('WEB_APP_EXEC_URL', '');
const PUBLIC_BASE_URL = getCfg_('PUBLIC_BASE_URL', '');
const VALID_LOKASI = getCfgList_('VALID_LOKASI', ['Belum diatur', 'Loker 1', 'Loker 2', 'Gudang']);
const APP_TIMEZONE = getCfg_('APP_TIMEZONE', 'Asia/Jakarta');

function getSS() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function formatHeaderRow_(sh, expectedHeaders) {
  sh.getRange(1, 1, 1, expectedHeaders.length)
    .setValues([expectedHeaders])
    .setFontWeight('bold')
    .setBackground('#1B3A6B')
    .setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
}

function applyTextFormats_(sh, name) {
  const maxRows = Math.max(sh.getMaxRows(), 2);
  if (name === SHEETS.BARANG) {
    sh.getRange(2, 1, maxRows - 1, 1).setNumberFormat('@');
  } else if (name === SHEETS.UNIT || name === SHEETS.PINJAM) {
    sh.getRange(2, 1, maxRows - 1, 2).setNumberFormat('@');
  }
}

function recoverConflictSheet_(ss, targetName, mainSh) {
  const prefix = targetName + '_conflict';
  const conflictSheets = ss.getSheets().filter(s => s.getName().indexOf(prefix) === 0);
  if (!conflictSheets.length) return;

  try {
    let bestConflict = null;
    let bestRows = 0;
    conflictSheets.forEach(cs => {
      const r = cs.getLastRow();
      if (r > bestRows) {
        bestRows = r;
        bestConflict = cs;
      }
    });

    if (bestConflict && bestRows > 1 && mainSh.getLastRow() <= 1) {
      const expected = HEADERS[targetName];
      const raw = bestConflict.getDataRange().getValues();
      const restored = [];
      for (let i = 1; i < raw.length; i++) {
        if (raw[i].join('') === '') continue;
        const row = [];
        for (let c = 0; c < expected.length; c++) {
          const val = raw[i][c];
          row.push(val == null ? '' : val);
        }
        restored.push(row);
      }
      if (restored.length > 0) {
        mainSh.getRange(2, 1, restored.length, expected.length).setValues(restored);
      }
    }

    conflictSheets.forEach(cs => {
      if (ss.getSheets().length > 1) ss.deleteSheet(cs);
    });
  } catch (e) {
    Logger.log('Recover conflict error: ' + e);
  }
}

function sheet_(name) {
  const ss = getSS();
  let sh = ss.getSheetByName(name);
  const expected = HEADERS[name];

  if (!sh) {
    sh = ss.insertSheet(name);
    formatHeaderRow_(sh, expected);
    applyTextFormats_(sh, name);
  } else if (expected && sh.getLastColumn() < expected.length) {
    formatHeaderRow_(sh, expected);
    applyTextFormats_(sh, name);
  }

  try { const c = CacheService.getScriptCache(); if (!c.get('RECOVER_OK')) { recoverConflictSheet_(ss, name, sh); c.put('RECOVER_OK', '1', 60); } } catch (e) { recoverConflictSheet_(ss, name, sh); }
  return sh;
}

// Revisi ikut berubah kalau sheet diedit manual (jumlah baris ikut dihitung).
function getEffectiveRev_() {
  const baseRev = PropertiesService.getScriptProperties().getProperty('DATA_REV') || '1'; try { const cachedRev = CacheService.getScriptCache().get('EFF_REV_' + baseRev); if (cachedRev) return cachedRev; } catch (e) {}
  const ss = getSS();
  const sig = [SHEETS.BARANG, SHEETS.UNIT, SHEETS.PINJAM, SHEETS.USERS]
    .map(n => {
      const s = ss.getSheetByName(n);
      return s ? s.getLastRow() : 0;
    })
    .join('.');
  const rev = baseRev + ':' + sig; try { CacheService.getScriptCache().put('EFF_REV_' + baseRev, rev, 3); } catch (e) {} return rev;
}

function bumpRev_() {
  const next = String(Date.now());
  PropertiesService.getScriptProperties().setProperty('DATA_REV', next);
  try {
    CacheService.getScriptCache().remove('MASTER_SNAPSHOT');
  } catch (e) {}
  return getEffectiveRev_();
}

function serializeVal_(val) {
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? '' : val.toISOString();
  }
  if (val && typeof val.getContentUrl === 'function') return val.getContentUrl();
  return val;
}

function readAll_(name) {
  const sh = sheet_(name);
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow <= 1 || lastCol < 1) return [];

  const data = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const formulas = name === SHEETS.BARANG ? sh.getRange(1, 1, lastRow, lastCol).getFormulas() : [];
  const rawHead = data[0].map(h => String(h || '').trim());
  const head = HEADERS[name] || rawHead;
  const rows = [];

  for (let rIdx = 1; rIdx < data.length; rIdx++) {
    const r = data[rIdx];
    let hasContent = false;
    for (let c = 0; c < r.length; c++) {
      if (r[c] !== '' && r[c] !== null && r[c] !== undefined) {
        hasContent = true;
        break;
      }
    }
    if (!hasContent) continue;

    const o = {};
    for (let i = 0; i < rawHead.length; i++) {
      if (rawHead[i]) o[rawHead[i]] = serializeVal_(r[i]);
    }
    for (let j = 0; j < head.length; j++) {
      if (o[head[j]] === undefined) o[head[j]] = serializeVal_(r[j]);
    }
    for (let i = 0; i < r.length; i++) {
      const f = formulas[rIdx] ? formulas[rIdx][i] : '';
      if (f) {
        const m = String(f).match(/^=IMAGE\(\s*"([^"]+)"/i);
        if (m && (rawHead[i] || head[i])) o[rawHead[i] || head[i]] = m[1];
      }
    }
    rows.push(o);
  }
  return rows;
}

function getMasterSnapshot_() {
  const currentRev = getEffectiveRev_();
  const cache = CacheService.getScriptCache();
  const cached = cache.get('MASTER_SNAPSHOT');
  if (cached) {
    try {
      const parsed = JSON.parse(cached);
      if (parsed && parsed.rev === currentRev && Array.isArray(parsed.barang)) {
        return parsed;
      }
    } catch (e) {}
  }

  const snap = {
    rev: currentRev,
    barang: readAll_(SHEETS.BARANG),
    unit: readAll_(SHEETS.UNIT),
    pinjam: readAll_(SHEETS.PINJAM),
    users: readAll_(SHEETS.USERS)
  };
  enrichSnapshotCompat_(snap);

  try {
    const json = JSON.stringify(snap);
    if (json.length < 95000) {
      cache.put('MASTER_SNAPSHOT', json, 600);
    }
  } catch (e) {}
  return snap;
}

function logAudit_(actor, aksi, target, detail) {
  try {
    getSS().getSheetByName(SHEETS.LOG).appendRow([new Date(), actor, aksi, target, detail]);
  } catch (e) {}
}

// Sanitasi input teks sekaligus mencegah formula injection di Google Sheets
function cleanStr_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 80);
  if (/^[=+\-@\t\r]/.test(s)) {
    s = s.replace(/^[=+\-@\t\r]+/, '').trim();
  }
  return s;
}

function normUnitCode_(s) {
  s = String(s == null ? '' : s).trim().toUpperCase();
  return /^\d+$/.test(s) ? String(parseInt(s, 10)).padStart(3, '0') : s;
}

// ID unit berikutnya (global, lanjut dari nomor terbesar yang ada): '001', '002', ...
function nextUnitId_(units) {
  let max = 0;
  (units || []).forEach(u => {
    const n = parseInt(String(u.id || u.kode_unik || '').trim(), 10);
    if (!isNaN(n) && n > max) max = n;
  });
  return String(max + 1).padStart(3, '0');
}

// Lengkapi snapshot: total_unit dihitung, unit diberi kode_unik/nama/kondisi, bmn diteruskan.
function enrichSnapshotCompat_(snap) {
  const barangByKode = {};
  (snap.barang || []).forEach(b => {
    barangByKode[String(b.kode || '').trim().toUpperCase()] = b;
  });
  const counts = {};
  (snap.unit || []).forEach(u => {
    const k = String(u.kode || '').trim().toUpperCase();
    counts[k] = (counts[k] || 0) + 1;
  });
  (snap.barang || []).forEach(b => {
    b.total_unit = counts[String(b.kode || '').trim().toUpperCase()] || 0;
  });
  (snap.unit || []).forEach(u => {
    const k = String(u.kode || '').trim().toUpperCase();
    const master = barangByKode[k];
    u.kode_unik = normUnitCode_(u.id);
    u.kode_barang = String(u.kode || '').trim();
    u.nama = master ? String(master.nama || '').trim() : '';
    u.foto = master ? String(master.foto || '').trim() : '';
    u.kondisi = String(u.keterangan || '').trim();
    if (u.bmn == null) u.bmn = '';
    u.lokasi = VALID_LOKASI.indexOf(String(u.lokasi || '').trim()) >= 0 ? String(u.lokasi).trim() : VALID_LOKASI[0];
  });
  return snap;
}

function isEmailAllowed_(email) {
  email = String(email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') === -1) return { allowed: false, isDev: false };
  const isDev = DEV_EMAILS.map(e => String(e).trim().toLowerCase()).indexOf(email) !== -1;
  const isDomain = !!ALLOWED_SUFFIX && email.endsWith(ALLOWED_SUFFIX);
  return { allowed: isDev || isDomain, isDev: isDev };
}

function hashPassword_(email, password) {
  const raw = 'BAKOM_SALT_2026::' + String(email).trim().toLowerCase() + '::' + String(password);
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return digest.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function sessionHash_(token) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token || ''), Utilities.Charset.UTF_8);
  return digest.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}
function createSessionToken_(email) {
  const token = Utilities.getUuid() + '-' + Utilities.getUuid() + '-' + Utilities.getUuid();
  const now = new Date();
  sheet_(SHEETS.SESSIONS).appendRow([sessionHash_(token), String(email).trim().toLowerCase(), now, new Date(now.getTime() + 21600000), '']);
  return token;
}
function resolveAuth_(sessionToken) {
  if (sessionToken) {
    const hash = sessionHash_(sessionToken);
    const shS = getSS().getSheetByName(SHEETS.SESSIONS); const rows = shS && shS.getLastRow() > 1 ? shS.getRange(2, 1, shS.getLastRow() - 1, 5).getValues() : [];
    const sess = rows.find(r => String(r[0]) === hash && !r[4] && new Date(r[3]).getTime() > Date.now());
    if (sess) {
      const email = String(sess[1]).trim().toLowerCase();
      const check = isEmailAllowed_(email);
      return { email: email, allowed: check.allowed, isDev: check.isDev };
    }
  }
  return { email: null, allowed: false, isDev: false };
}
function archiveDeleted_(actor, jenis, target, data) {
  sheet_(SHEETS.ARSIP).appendRow([new Date(), actor, jenis, target, JSON.stringify(data)]);
}

function checkLoginRateLimit_(email, isFailure) {
  const cache = CacheService.getScriptCache();
  const key = 'RL_LOGIN_' + email;
  const count = parseInt(cache.get(key) || '0', 10);
  if (!isFailure && count >= 10) return false;
  if (isFailure) {
    cache.put(key, String(count + 1), 600);
  } else {
    cache.remove(key);
  }
  return true;
}

function apiGetLogo() {
  const cache = CacheService.getScriptCache();
  const cachedLogo = cache.get('BAKOM_LOGO_V6');
  if (cachedLogo) return cachedLogo;

  const id = LOGO_FILE_ID.trim();
  try {
    const file = DriveApp.getFileById(id);
    const blob = file.getBlob();
    if (blob && blob.getContentType().indexOf('image/') === 0) {
      const dataUrl = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
      if (dataUrl.length < 95000) {
        cache.put('BAKOM_LOGO_V6', dataUrl, 21600);
      }
      return dataUrl;
    }
  } catch (e) {}

  const urls = [
    'https://lh3.googleusercontent.com/d/' + id + '=w400',
    'https://drive.google.com/uc?export=download&id=' + id
  ];

  for (let i = 0; i < urls.length; i++) {
    try {
      const resp = UrlFetchApp.fetch(urls[i], { muteHttpExceptions: true });
      if (resp.getResponseCode() === 200) {
        const blob = resp.getBlob();
        if (blob && blob.getContentType().indexOf('image/') === 0) {
          const dataUrl = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
          if (dataUrl.length < 95000) {
            cache.put('BAKOM_LOGO_V6', dataUrl, 21600);
          }
          return dataUrl;
        }
      }
    } catch (e) {}
  }
  return '';
}

function sanitizeUserObj_(u) {
  if (!u) return null;
  return {
    email: u.email,
    nama: u.nama,
    divisi: u.divisi,
    role: u.role,
    terdaftar: u.terdaftar
  };
}

function buildPublicPayload_(snap) {
  const validBorrowers = (snap.users || [])
    .filter(u => isEmailAllowed_(u.email).allowed && String(u.nama || '').trim())
    .map(u => ({
      email: String(u.email).trim().toLowerCase(),
      nama: String(u.nama).trim(),
      divisi: String(u.divisi || '').trim()
    }))
    .sort((a, b) => a.nama.localeCompare(b.nama, 'id'));

  const minimalUnits = (snap.unit || []).map(u => ({
    id: u.id,
    kode_unik: u.kode_unik,
    kode_barang: u.kode_barang,
    nama: u.nama,
    status: u.status,
    kondisi: u.kondisi,
    bmn: u.bmn || '',
    lokasi: u.lokasi || VALID_LOKASI[0],
    foto: u.foto || ''
  }));

  // Pinjaman AKTIF saja (status Dipinjam) supaya halaman scan bisa membedakan pinjam vs kembali.
  const pinjamAktif = (snap.pinjam || [])
    .filter(p => String(p.status || '').trim() === 'Dipinjam')
    .map(p => ({
      kode_unik: normUnitCode_(p.kode_unik),
      email: String(p.email || '').trim().toLowerCase()
    }));

  return {
    appUrl: WEB_APP_EXEC_URL,
    publicUrl: PUBLIC_BASE_URL,
    appName: APP_NAME,
    orgName: ORG_NAME,
    allowedSuffix: ALLOWED_SUFFIX,
    validDivisi: VALID_DIVISI,
    validLokasi: VALID_LOKASI,
    timezone: APP_TIMEZONE,
    unit: minimalUnits,
    borrowers: validBorrowers,
    pinjamAktif: pinjamAktif
  };
}

function buildState_(auth, forceFresh, sessionToken) {
  const snap = forceFresh ? {
    rev: bumpRev_(),
    barang: readAll_(SHEETS.BARANG),
    unit: readAll_(SHEETS.UNIT),
    pinjam: readAll_(SHEETS.PINJAM),
    users: readAll_(SHEETS.USERS)
  } : getMasterSnapshot_();
  enrichSnapshotCompat_(snap);

  const pub = buildPublicPayload_(snap);
  const rawUser = auth.email ? snap.users.find(u => String(u.email).toLowerCase() === auth.email) : null;

  if (!rawUser) {
    return {
      ok: true,
      authenticated: false,
      rev: snap.rev,
      appUrl: pub.appUrl,
      publicUrl: pub.publicUrl,
    appName: pub.appName,
    orgName: pub.orgName,
    allowedSuffix: pub.allowedSuffix,
    validDivisi: pub.validDivisi,
    validLokasi: pub.validLokasi,
      appName: pub.appName,
      orgName: pub.orgName,
      allowedSuffix: pub.allowedSuffix,
      validDivisi: pub.validDivisi,
      validLokasi: pub.validLokasi,
      email: '',
      isDev: false,
      registered: false,
      role: null,
      user: null,
      unit: [],
      borrowers: [],
      pinjamAktif: []
    };
  }

  const isAdmin = rawUser.role === 'admin';
  const filteredPinjam = isAdmin
    ? snap.pinjam
    : (snap.pinjam || []).filter(p => String(p.email || '').trim().toLowerCase() === auth.email);

  return {
    ok: true,
    authenticated: true,
    sessionToken: sessionToken || '',
    rev: snap.rev,
    appUrl: pub.appUrl,
    publicUrl: pub.publicUrl,
    email: auth.email,
    isDev: auth.isDev,
    registered: true,
    role: rawUser.role,
    user: sanitizeUserObj_(rawUser),
    barang: isAdmin ? snap.barang : [],
    unit: isAdmin ? snap.unit : pub.unit,
    borrowers: pub.borrowers,
    pinjam: filteredPinjam,
    pinjamAktif: pub.pinjamAktif,
    users: isAdmin ? snap.users.map(sanitizeUserObj_) : []
  };
}

function findReqResult_(reqId) { if (!reqId) return null; try { const sh = getSS().getSheetByName(SHEETS.LOG); if (!sh || sh.getLastRow() <= 1) return null; const found = sh.getRange(2, 4, sh.getLastRow() - 1, 1).createTextFinder(String(reqId)).matchEntireCell(true).findNext(); if (!found) return null; return JSON.parse(String(sh.getRange(found.getRow(), 5).getValue() || '')); } catch (e) { return null; } } function saveReqResult_(actor, reqId, res) { if (!reqId || !res || !res.ok) return; try { logAudit_(actor, 'REQ_OK', String(reqId), JSON.stringify(res)); } catch (e) {} } function runAtomicWithState_(sessionToken, reqId, fn) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.allowed || !auth.email) {
    return { ok: false, message: 'Sesi berakhir atau tidak memiliki izin akses. Silakan login kembali.' };
  }

  const cache = CacheService.getScriptCache();
  if (reqId) {
    const cached = cache.get('REQ_' + reqId);
    if (cached) return JSON.parse(cached); const savedReq = findReqResult_(reqId); if (savedReq) return savedReq;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { ok: false, conflict: true, message: 'Server sedang sibuk. Silakan coba sesaat lagi.' };
  }

  try {
    const res = fn(auth);
    SpreadsheetApp.flush();
    if (res && res.ok) {
      res.rev = bumpRev_();
    }
    if (reqId && res && res.ok) {
      try {
        cache.put('REQ_' + reqId, JSON.stringify(res), 300); saveReqResult_(auth.email, reqId, res);
      } catch (e) {}
    }
    return res;
  } finally {
    lock.releaseLock();
  }
}

function apiGetState(clientRev, sessionToken) {
  const auth = resolveAuth_(sessionToken);
  const currentRev = getEffectiveRev_();
  if (clientRev && String(clientRev) === String(currentRev)) {
    return { ok: true, unchanged: true, rev: currentRev };
  }
  return buildState_(auth, !clientRev, sessionToken);
}

function fetchFotoDataUrl_(url) {
  try {
    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (resp.getResponseCode() !== 200) return '';
    let blob = resp.getBlob();
    try { blob = ImagesService.open(blob).resize(320, 320).getBlob().setContentType('image/jpeg'); } catch (e) {}
    return 'data:image/jpeg;base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    return '';
  }
}

function fotoDataUrlForUnit_(code) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'FOTO_' + normUnitCode_(code) + '_' + getEffectiveRev_();
  const cached = cache.get(cacheKey);
  if (cached) return cached;
  const snap = getMasterSnapshot_();
  const u = (snap.unit || []).find(x => normUnitCode_(x.id) === normUnitCode_(code));
  let url = u ? String(u.foto || '').trim() : '';
  let dataUrl = url ? fetchFotoDataUrl_(url) : '';
  if (!dataUrl) {
    const units = readAll_(SHEETS.UNIT);
    const fresh = units.find(x => normUnitCode_(x.id) === normUnitCode_(code));
    const barang = readAll_(SHEETS.BARANG);
    const master = fresh ? barang.find(b => String(b.kode || '').trim().toUpperCase() === String(fresh.kode || '').trim().toUpperCase()) : null;
    url = master ? String(master.foto || '').trim() : '';
    if (url) dataUrl = fetchFotoDataUrl_(url);
  }
  if (dataUrl && dataUrl.length < 95000) { try { cache.put(cacheKey, dataUrl, 21600); } catch (e) {} }
  return dataUrl || '';
}

function fotoUrlForUnit_(code) {
  const snap = getMasterSnapshot_();
  const u = (snap.unit || []).find(x => normUnitCode_(x.id) === normUnitCode_(code));
  return u ? String(u.foto || '').trim() : '';
}
function apiGetFotoData(unitCode, sessionToken) {
  const auth = resolveAuth_(sessionToken);
  if (!auth || !auth.email) return { ok: false, message: 'Perlu login.' };
  const dataUrl = fotoDataUrlForUnit_(unitCode);
  if (!dataUrl) return { ok: false, message: 'Foto tidak dapat diambil.' };
  return { ok: true, dataUrl: dataUrl };
}

function apiRegister(email, password, nama, divisi, requestedRole, reqId) {
  // Registrasi publik ditutup; akun baru dibuat admin atau otomatis saat login Google pertama.
  return { ok: false, message: 'Registrasi publik ditutup. Hubungi admin IT untuk dibuatkan akun, atau masuk dengan Google (' + ALLOWED_SUFFIX + ').' };
}

function apiLoginPassword(email, password) {
  return { ok: false, message: 'Login password dinonaktifkan. Gunakan Login Google.' };
}
function verifyGoogleIdToken_(idToken) {
  if (!GOOGLE_CLIENT_ID || GOOGLE_CLIENT_ID.indexOf('PASTE_') === 0) {
    return { ok: false, message: 'Login Google belum dikonfigurasi. Isi GOOGLE_CLIENT_ID di Script Properties terlebih dahulu.' };
  }
  if (!idToken) {
    return { ok: false, message: 'Token Google tidak ditemukan. Silakan coba login dengan Google lagi.' };
  }
  try {
    const resp = UrlFetchApp.fetch(
      'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(String(idToken).trim()),
      { muteHttpExceptions: true }
    );
    if (resp.getResponseCode() !== 200) {
      return { ok: false, message: 'Token Google tidak valid atau sudah kedaluwarsa. Silakan login dengan Google lagi.' };
    }
    const info = JSON.parse(resp.getContentText());
    // Token harus diterbitkan untuk Client ID aplikasi ini, bukan aplikasi lain.
    if (String(info.aud || '') !== GOOGLE_CLIENT_ID) {
      return { ok: false, message: 'Token Google tidak diterbitkan untuk aplikasi ini.' };
    }
    if (info.iss !== 'https://accounts.google.com' && info.iss !== 'accounts.google.com') {
      return { ok: false, message: 'Token Google tidak diterbitkan oleh Google.' };
    }
    if (String(info.email_verified) !== 'true' && info.email_verified !== true) {
      return { ok: false, message: 'Email Google Anda belum terverifikasi.' };
    }
    const expMs = parseInt(info.exp, 10) * 1000;
    if (!expMs || expMs <= Date.now()) {
      return { ok: false, message: 'Token Google sudah kedaluwarsa. Silakan login dengan Google lagi.' };
    }
    const email = String(info.email || '').trim().toLowerCase();
    if (!email || email.indexOf('@') === -1) {
      return { ok: false, message: 'Google tidak mengembalikan alamat email.' };
    }
    return {
      ok: true,
      email: email,
      name: String(info.name || '').trim(),
      givenName: String(info.given_name || '').trim(),
      familyName: String(info.family_name || '').trim()
    };
  } catch (e) {
    return { ok: false, message: 'Gagal memverifikasi token Google. Silakan coba lagi.' };
  }
}

function apiGetGoogleClientId() {
  const configured = !!(GOOGLE_CLIENT_ID && GOOGLE_CLIENT_ID.indexOf('PASTE_') !== 0);
  return { ok: true, configured: configured, clientId: configured ? GOOGLE_CLIENT_ID : '' };
}

function loginWithGoogleIdToken_(idToken) {
  idToken = String(idToken || '').trim();
  if (!idToken) {
    return { ok: false, message: 'Token Google tidak ditemukan. Silakan coba login dengan Google lagi.' };
  }

  // Verifikasi token di server: mencegah pemalsuan email domain instansi dari client.
  const verified = verifyGoogleIdToken_(idToken);
  if (!verified.ok) return verified;

  const email = verified.email;
  const check = isEmailAllowed_(email);
  if (!check.allowed) {
    return { ok: false, message: 'Akses ditolak: Login Google hanya untuk email ' + ALLOWED_SUFFIX + ' atau Gmail pengecualian.' };
  }

  if (!checkLoginRateLimit_(email, false)) {
    return { ok: false, message: 'Terlalu banyak percobaan login gagal. Coba lagi dalam 10 menit.' };
  }

  let users = readAll_(SHEETS.USERS);
  let user = users.find(u => String(u.email).toLowerCase() === email);

  if (!user) {
    if (!GOOGLE_AUTO_REGISTER) {
      checkLoginRateLimit_(email, true);
      return { ok: false, message: 'Email belum terdaftar. Hubungi admin IT untuk dibuatkan akun.' };
    }
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      return { ok: false, message: 'Server sedang sibuk, coba sesaat lagi.' };
    }
    try {
      users = readAll_(SHEETS.USERS);
      user = users.find(u => String(u.email).toLowerCase() === email);
      if (!user) {
        const nama = verified.name || verified.givenName || email.split('@')[0];
        const role = check.isDev ? 'admin' : 'user';
        sheet_(SHEETS.USERS).appendRow([email, nama, '', role, new Date(), '']);
        bumpRev_();
        logAudit_(email, 'REGISTER_GOOGLE', email, 'Role: ' + role + ' via Google');
      }
    } finally {
      lock.releaseLock();
    }
    users = readAll_(SHEETS.USERS);
    user = users.find(u => String(u.email).toLowerCase() === email);
    if (!user) {
      return { ok: false, message: 'Gagal membuat akun Google. Silakan coba lagi.' };
    }
  }

  const token = createSessionToken_(email);
  const auth = { email: email, allowed: true, isDev: check.isDev };
  logAudit_(email, 'LOGIN_GOOGLE', email, 'Login berhasil via Google');
  return {
    ok: true,
    message: 'Login berhasil. Selamat datang, ' + user.nama + '.',
    state: buildState_(auth, true, token)
  };
}

function apiLoginGoogle(idToken) {
  // Kompatibilitas: pemanggil lama (bila ada) tetap bisa login via id_token.
  return loginWithGoogleIdToken_(idToken);
}

function getGoogleClientSecret_() {
  try {
    return String(PropertiesService.getScriptProperties().getProperty('GOOGLE_CLIENT_SECRET') || '').trim();
  } catch (e) {
    return '';
  }
}

function apiGetGoogleAuthUrl(unitCode) {
  if (!GOOGLE_CLIENT_ID || GOOGLE_CLIENT_ID.indexOf('PASTE_') === 0) {
    return { ok: false, message: 'Login Google belum dikonfigurasi. Isi GOOGLE_CLIENT_ID di Script Properties terlebih dahulu.' };
  }
  if (!getGoogleClientSecret_()) {
    return { ok: false, message: 'Login Google belum dikonfigurasi: Client Secret belum diisi di Script Properties (key GOOGLE_CLIENT_SECRET).' };
  }
  const state = Utilities.getUuid() + '-' + Date.now();
  const pendingUnit = normUnitCode_(unitCode || '');
  try { CacheService.getScriptCache().put('OAUTH_STATE_' + state, pendingUnit || '1', 600); if (pendingUnit) fotoDataUrlForUnit_(pendingUnit); } catch (e) {}
  const url = 'https://accounts.google.com/o/oauth2/v2/auth'
    + '?client_id=' + encodeURIComponent(GOOGLE_CLIENT_ID)
    + '&redirect_uri=' + encodeURIComponent(WEB_APP_EXEC_URL)
    + '&response_type=code'
    + '&scope=' + encodeURIComponent('openid email profile')
    + '&state=' + encodeURIComponent(state)
    + '&prompt=select_account'
    + '&access_type=online';
  return { ok: true, url: url };
}

function exchangeGoogleAuthCode_(code, state) {
  if (!code) {
    return { ok: false, message: 'Kode login Google tidak ditemukan. Silakan klik Masuk dengan Google lagi.' };
  }
  if (!state) {
    return { ok: false, message: 'Sesi login Google tidak valid. Silakan klik Masuk dengan Google lagi.' };
  }
  const cache = CacheService.getScriptCache();
  let seen = null;
  try { seen = cache.get('OAUTH_STATE_' + state); cache.remove('OAUTH_STATE_' + state); } catch (e) {}
  if (!seen) {
    return { ok: false, message: 'Sesi login Google sudah kedaluwarsa. Silakan klik Masuk dengan Google lagi.' };
  }
  const secret = getGoogleClientSecret_();
  if (!secret) {
    return { ok: false, message: 'Login Google belum dikonfigurasi: Client Secret belum diisi di Script Properties (key GOOGLE_CLIENT_SECRET).' };
  }
  try {
    const resp = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
      method: 'post',
      payload: {
        code: String(code),
        client_id: GOOGLE_CLIENT_ID,
        client_secret: secret,
        redirect_uri: WEB_APP_EXEC_URL,
        grant_type: 'authorization_code'
      },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) {
      return { ok: false, message: 'Google menolak kode login. Silakan coba lagi.' };
    }
    const data = JSON.parse(resp.getContentText());
    if (!data.id_token) {
      return { ok: false, message: 'Google tidak mengembalikan token. Silakan coba lagi.' };
    }
    const res = loginWithGoogleIdToken_(data.id_token);
    res.pendingUnit = seen === '1' ? '' : seen;
    return res;
  } catch (e) {
    return { ok: false, message: 'Gagal menukar kode login Google. Silakan coba lagi.' };
  }
}

function apiLogout(sessionToken) {
  if (sessionToken) {
    const sh = sheet_(SHEETS.SESSIONS);
    const data = sh.getDataRange().getValues();
    const hash = sessionHash_(sessionToken);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === hash && !data[i][4]) sh.getRange(i + 1, 5).setValue(new Date());
    }
  }
  return { ok: true };
}

function apiPublicPinjam(sessionToken, kodeUnik, borrowerEmail, reqId) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.allowed) {
    return { ok: false, message: 'Silakan login dengan Google terlebih dahulu.' };
  }
  borrowerEmail = auth.email;
  kodeUnik = cleanStr_(kodeUnik, 30).toUpperCase();

  if (!kodeUnik) return { ok: false, message: 'Kode unit tidak terbaca dari hasil scan.' };

  const check = isEmailAllowed_(borrowerEmail);
  if (!check.allowed) {
    return { ok: false, message: 'Validasi gagal: Email peminjam harus terdaftar dengan domain ' + ALLOWED_SUFFIX + '.' };
  }

  const cache = CacheService.getScriptCache();
  if (reqId) {
    const cached = cache.get('REQ_' + reqId);
    if (cached) return JSON.parse(cached); const savedReq = findReqResult_(reqId); if (savedReq) return savedReq;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { ok: false, conflict: true, message: 'Server sedang sibuk. Silakan coba sesaat lagi.' };
  }

  try {
    const users = readAll_(SHEETS.USERS);
    const borrower = users.find(u => String(u.email).trim().toLowerCase() === borrowerEmail);
    if (!borrower) {
      return { ok: false, message: 'Nama peminjam belum terdaftar di sistem.' };
    }

    const unitSh = sheet_(SHEETS.UNIT);
    const lastUnitRow = unitSh.getLastRow();
    if (lastUnitRow <= 1) return { ok: false, message: 'Data unit masih kosong.' };

    const unitData = unitSh.getRange(2, 1, lastUnitRow - 1, 5).getValues();
    let unitRowIdx = -1;
    let unitObj = null;

    for (let i = 0; i < unitData.length; i++) {
      if (normUnitCode_(unitData[i][0]) === normUnitCode_(kodeUnik)) {
        unitRowIdx = i + 2;
        unitObj = {
          kode_unik: normUnitCode_(unitData[i][0]),
          kode_barang: String(unitData[i][1]).trim(),
          status: String(unitData[i][2]).trim(),
          keterangan: String(unitData[i][3] || '').trim(),
          bmn: String(unitData[i][4] || '').trim()
        };
        break;
      }
    }

    if (!unitObj) return { ok: false, message: 'Kode unit tidak ditemukan: ' + kodeUnik };
    if (unitObj.status !== 'Tersedia') {
      return { ok: false, conflict: true, message: 'Unit ' + unitObj.kode_unik + ' sedang ' + unitObj.status + '.' };
    }
    const masterNama = (readAll_(SHEETS.BARANG).find(b => String(b.kode).trim().toUpperCase() === unitObj.kode_barang) || {}).nama || unitObj.kode_barang;

    const id = 'TRX-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    const now = new Date();
        const pinjamSh = sheet_(SHEETS.PINJAM);
    pinjamSh.getRange(pinjamSh.getLastRow() + 1, 1, 1, 7).setValues([[id, unitObj.kode_unik, masterNama, borrowerEmail, borrower.nama, now, 'Dipinjam']]);

    unitSh.getRange(unitRowIdx, 3).setValue('Dipinjam');
    logAudit_(borrowerEmail, 'EXTERNAL_SCAN_PINJAM', unitObj.kode_unik, 'Peminjam: ' + borrower.nama + ' — ' + id);

    SpreadsheetApp.flush();
      const res = {
      ok: true,
      message: 'Berhasil! ' + masterNama + ' — ' + unitObj.kode_unik + ' tercatat dipinjam oleh ' + borrower.nama + '.',
      rev: bumpRev_()
    };

    if (reqId) {
      try { cache.put('REQ_' + reqId, JSON.stringify(res), 300); saveReqResult_(auth.email, reqId, res); } catch (e) {}
    }
    return res;
  } finally {
    lock.releaseLock();
  }
}

// Scan QR publik bolak-balik: pinjaman aktif unit+email ini -> KEMBALI, kalau tidak ada dan unit Tersedia -> PINJAM.
function apiPublicScan(sessionToken, kodeUnik, borrowerEmail, reqId) {
  const auth = resolveAuth_(sessionToken);
  if (!auth.allowed) {
    return { ok: false, message: 'Silakan login dengan Google terlebih dahulu.' };
  }
  borrowerEmail = auth.email;
  kodeUnik = cleanStr_(kodeUnik, 30).toUpperCase();

  if (!kodeUnik) return { ok: false, message: 'Kode unit tidak terbaca dari hasil scan.' };

  const check = isEmailAllowed_(borrowerEmail);
  if (!check.allowed) {
    return { ok: false, message: 'Validasi gagal: Email peminjam harus terdaftar dengan domain ' + ALLOWED_SUFFIX + '.' };
  }

  const cache = CacheService.getScriptCache();
  if (reqId) {
    const cached = cache.get('REQ_' + reqId);
    if (cached) return JSON.parse(cached); const savedReq = findReqResult_(reqId); if (savedReq) return savedReq;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { ok: false, conflict: true, message: 'Server sedang sibuk. Silakan coba sesaat lagi.' };
  }

  try {
    const users = readAll_(SHEETS.USERS);
    const borrower = users.find(u => String(u.email).trim().toLowerCase() === borrowerEmail);
    if (!borrower) {
      return { ok: false, message: 'Nama peminjam belum terdaftar di sistem.' };
    }

    const unitSh = sheet_(SHEETS.UNIT);
    const lastUnitRow = unitSh.getLastRow();
    if (lastUnitRow <= 1) return { ok: false, message: 'Data unit masih kosong.' };

    const unitData = unitSh.getRange(2, 1, lastUnitRow - 1, 5).getValues();
    let unitRowIdx = -1;
    let unitObj = null;
    for (let i = 0; i < unitData.length; i++) {
      if (normUnitCode_(unitData[i][0]) === normUnitCode_(kodeUnik)) {
        unitRowIdx = i + 2;
        unitObj = {
          kode_unik: normUnitCode_(unitData[i][0]),
          kode_barang: String(unitData[i][1]).trim(),
          status: String(unitData[i][2]).trim(),
          keterangan: String(unitData[i][3] || '').trim(),
          bmn: String(unitData[i][4] || '').trim()
        };
        break;
      }
    }
    if (!unitObj) return { ok: false, message: 'Kode unit tidak ditemukan: ' + kodeUnik };

    const masterNama = (readAll_(SHEETS.BARANG).find(b => String(b.kode).trim().toUpperCase() === unitObj.kode_barang) || {}).nama || unitObj.kode_barang;

    const pinjamSh = sheet_(SHEETS.PINJAM);
    const lastPRow = pinjamSh.getLastRow();
    const pinjamData = lastPRow > 1 ? pinjamSh.getRange(2, 1, lastPRow - 1, 7).getValues() : [];
    let myActiveIdx = -1;
    let otherActive = null;
    for (let p = pinjamData.length - 1; p >= 0; p--) {
      if (normUnitCode_(pinjamData[p][1]) === normUnitCode_(kodeUnik) && String(pinjamData[p][6]).trim() === 'Dipinjam') {
        if (String(pinjamData[p][3]).trim().toLowerCase() === borrowerEmail) {
          if (myActiveIdx === -1) myActiveIdx = p + 2;
        } else if (!otherActive) {
          otherActive = { nama: String(pinjamData[p][4] || '').trim(), email: String(pinjamData[p][3] || '').trim() };
        }
      }
    }

      const finish = function(res) {
      if (reqId) {
        try { cache.put('REQ_' + reqId, JSON.stringify(res), 300); saveReqResult_(auth.email, reqId, res); } catch (e) {}
      }
      return res;
    };

    if (myActiveIdx !== -1) {
      pinjamSh.getRange(myActiveIdx, 7).setValue('Dikembalikan'); // arsip: baris TIDAK dihapus
      pinjamSh.getRange(myActiveIdx, 8).setValue(new Date());
      unitSh.getRange(unitRowIdx, 3).setValue('Tersedia');
      const loanId = String(pinjamData[myActiveIdx - 2][0] || '').trim();
      logAudit_(borrowerEmail, 'EXTERNAL_SCAN_KEMBALI', unitObj.kode_unik, 'Dikembalikan oleh ' + borrower.nama + (loanId ? ' — ' + loanId : ''));
      SpreadsheetApp.flush();
      return finish({
        ok: true,
        action: 'kembali',
        message: 'Berhasil! ' + masterNama + ' — ' + unitObj.kode_unik + ' tercatat dikembalikan oleh ' + borrower.nama + '.',
        rev: bumpRev_()
      });
    }

    if (unitObj.status !== 'Tersedia') {
      const who = otherActive && otherActive.nama ? ' oleh ' + otherActive.nama : '';
      return { ok: false, conflict: true, message: 'Unit ' + unitObj.kode_unik + ' sedang ' + unitObj.status + who + '.' };
    }

    const id = 'TRX-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    const now = new Date();
    pinjamSh.getRange(lastPRow + 1, 1, 1, 7).setValues([[id, unitObj.kode_unik, masterNama, borrowerEmail, borrower.nama, now, 'Dipinjam']]);
    unitSh.getRange(unitRowIdx, 3).setValue('Dipinjam');
    logAudit_(borrowerEmail, 'EXTERNAL_SCAN_PINJAM', unitObj.kode_unik, 'Peminjam: ' + borrower.nama + ' — ' + id);
    SpreadsheetApp.flush();
    return finish({
      ok: true,
      action: 'pinjam',
      message: 'Berhasil! ' + masterNama + ' — ' + unitObj.kode_unik + ' tercatat dipinjam oleh ' + borrower.nama + '.',
      rev: bumpRev_()
    });
  } finally {
    lock.releaseLock();
  }
}

function checkAdmin_(auth) {
  const sh = getSS().getSheetByName(SHEETS.USERS); if (!sh || sh.getLastRow() <= 1) return false; const me = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().find(r => String(r[0]).trim().toLowerCase() === auth.email);
  return !!me && String(me[3]).trim() === 'admin';
}

function apiCreateBarang(sessionToken, kode, nama, jumlahUnit, lokasi, fotoDataUrl, bmnList, reqId) {
  kode = cleanStr_(kode, 10).toUpperCase().replace(/[^A-Z0-9]/g, '');
  nama = cleanStr_(nama, 60);
  const qty = Math.max(1, Math.min(200, parseInt(jumlahUnit, 10) || 1));
  lokasi = VALID_LOKASI.indexOf(cleanStr_(lokasi, 20)) >= 0 ? cleanStr_(lokasi, 20) : VALID_LOKASI[0];
  fotoDataUrl = String(fotoDataUrl || '');
  bmnList = Array.isArray(bmnList) ? bmnList.map(v => cleanStr_(v, 40)) : [];
  if (!kode || !nama) return { ok: false, message: 'Kode dan Nama Barang wajib diisi.' };

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin yang diizinkan.' };

    const barangSh = sheet_(SHEETS.BARANG);
    const lastBRow = barangSh.getLastRow();
    const barangData = lastBRow > 1 ? barangSh.getRange(2, 1, lastBRow - 1, 2).getValues() : [];
    let existingRow = -1;
    let existingNama = nama;

    for (let i = 0; i < barangData.length; i++) {
      const rKode = String(barangData[i][0]).trim().toUpperCase();
      const rNama = String(barangData[i][1]).trim();
      if (rKode === kode) {
        existingRow = i + 2;
        existingNama = rNama;
      } else if (rNama.toLowerCase() === nama.toLowerCase()) {
        return { ok: false, message: 'Duplikasi: Nama barang "' + rNama + '" sudah terdaftar dengan kode ' + rKode };
      }
    }

    const unitSh = sheet_(SHEETS.UNIT);
    const existingUnits = readAll_(SHEETS.UNIT);

    // ID unit baru global: lanjut dari nomor terbesar yang ada.
    const newRows = [];
    let nextNum = parseInt(nextUnitId_(existingUnits), 10);
    while (newRows.length < qty) {
      newRows.push([String(nextNum).padStart(3, '0'), kode, 'Tersedia', '', bmnList[newRows.length] || '', lokasi]);
      nextNum++;
    }

    const startRow = unitSh.getLastRow() + 1;
    const targetRange = unitSh.getRange(startRow, 1, newRows.length, 6);
    targetRange.setNumberFormat('@');
    targetRange.setValues(newRows);

    let fotoCell = '';
    if (fotoDataUrl) {
      if (!/^data:image\/(?:jpeg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(fotoDataUrl)) return { ok: false, message: 'Format foto tidak valid.' };
      fotoCell = SpreadsheetApp.newCellImage().setSourceUrl(fotoDataUrl).setAltTextTitle(nama).build();
    }
    if (existingRow === -1) {
      const bRow = barangSh.getLastRow() + 1;
      barangSh.getRange(bRow, 1).setNumberFormat('@');
      barangSh.getRange(bRow, 1, 1, 3).setValues([[kode, nama, fotoCell]]);
    } else if (fotoCell) {
      barangSh.getRange(existingRow, 3).setValue(fotoCell);
    }
    logAudit_(auth.email, 'CREATE_BARANG', kode, existingNama + ' +' + newRows.length + ' unit');
    return { ok: true, message: 'Berhasil menambahkan ' + newRows.length + ' unit untuk ' + existingNama + '.' };
  });
}

function apiUpdateBarang(sessionToken, kode, namaBaru, targetTotalUnit, bmnMap, reqId) {
  kode = cleanStr_(kode, 10).toUpperCase();
  namaBaru = cleanStr_(namaBaru, 60);
  const targetQty = Math.max(1, Math.min(200, parseInt(targetTotalUnit, 10) || 1));
  if (!kode || !namaBaru) return { ok: false, message: 'Nama barang tidak boleh kosong.' };

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' };

    const barangSh = sheet_(SHEETS.BARANG);
    const lastBRow = barangSh.getLastRow();
    if (lastBRow <= 1) return { ok: false, message: 'Kode barang tidak ditemukan.' };

    const bData = barangSh.getRange(2, 1, lastBRow - 1, 2).getValues();
    let barangRow = -1;
    for (let i = 0; i < bData.length; i++) {
      if (String(bData[i][0]).trim().toUpperCase() === kode) {
        barangRow = i + 2;
        break;
      }
    }
    if (barangRow === -1) return { ok: false, message: 'Kode barang tidak ditemukan.' };

    const unitSh = sheet_(SHEETS.UNIT);
    const allUnits = readAll_(SHEETS.UNIT);
    const myUnits = allUnits.filter(u => String(u.kode).trim().toUpperCase() === kode);
    const borrowedCount = myUnits.filter(u => u.status === 'Dipinjam').length;

    if (targetQty < borrowedCount) {
      return {
        ok: false,
        message: 'Gagal mengubah stok ke ' + targetQty + ': Saat ini ada ' + borrowedCount + ' unit ' + kode + ' yang sedang dipinjam.'
      };
    }

    if (targetQty < myUnits.length) {
      let toRemove = myUnits.length - targetQty;
      const uData = unitSh.getDataRange().getValues();
      const keptRows = [];
      for (let j = uData.length - 1; j >= 1; j--) {
        if (toRemove > 0 && String(uData[j][1]).trim().toUpperCase() === kode && String(uData[j][2]).trim() === 'Tersedia') {
          toRemove--;
        } else {
          keptRows.unshift(uData[j]);
        }
      }
      unitSh.getRange(2, 1, uData.length - 1, 6).clearContent();
      if (keptRows.length > 0) {
        const rng = unitSh.getRange(2, 1, keptRows.length, 6);
        rng.setNumberFormat('@');
        rng.setValues(keptRows.map(r => r.slice(0, 6)));
      }
    }

    if (targetQty > myUnits.length) {
      const toAdd = targetQty - myUnits.length;
      const latestUnits = readAll_(SHEETS.UNIT);

      const newRows = [];
      let nextNum = parseInt(nextUnitId_(latestUnits), 10);
      while (newRows.length < toAdd) {
        newRows.push([String(nextNum).padStart(3, '0'), kode, 'Tersedia', '', '', VALID_LOKASI[0]]);
        nextNum++;
      }
      const startRow = unitSh.getLastRow() + 1;
      const targetRange = unitSh.getRange(startRow, 1, newRows.length, 6);
      targetRange.setNumberFormat('@');
      targetRange.setValues(newRows);
    }

    if (bmnMap && typeof bmnMap === 'object') {
      const rows = unitSh.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        const id = String(rows[i][0]).trim().padStart(3, '0');
        if (String(rows[i][1]).trim().toUpperCase() === kode && Object.prototype.hasOwnProperty.call(bmnMap, id)) {
          unitSh.getRange(i + 1, 5).setNumberFormat('@').setValue(cleanStr_(bmnMap[id], 40));
        }
      }
    }
    // Nama hanya disimpan di master Barang; tidak ada sinkronisasi nama ke Unit.
    barangSh.getRange(barangRow, 2).setValue(namaBaru);

    logAudit_(auth.email, 'UPDATE_BARANG', kode, namaBaru + ', Total Unit: ' + targetQty);
    return { ok: true, message: 'Data & stok ' + namaBaru + ' sebanyak ' + targetQty + ' unit berhasil diperbarui.' };
  });
}

function apiDeleteBarang(sessionToken, kode, reqId) {
  kode = cleanStr_(kode, 10).toUpperCase();

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' };

    const units = readAll_(SHEETS.UNIT).filter(u => String(u.kode).toUpperCase() === kode);
    archiveDeleted_(auth.email, 'Barang', kode, { barang: readAll_(SHEETS.BARANG).filter(b => String(b.kode).toUpperCase() === kode), unit: units });
    if (units.some(u => u.status === 'Dipinjam')) {
      return { ok: false, message: 'Gagal menghapus: Masih ada unit berkode ' + kode + ' yang sedang dipinjam.' };
    }

    // Batch write pada sheet Unit agar penghapusan puluhan unit selesai dalam 1 kali operasi
    const unitSh = sheet_(SHEETS.UNIT);
    const uData = unitSh.getDataRange().getValues();
    if (uData.length > 1) {
      const remainingUnits = [];
      for (let j = 1; j < uData.length; j++) {
        if (String(uData[j][1]).trim().toUpperCase() !== kode) {
          remainingUnits.push(uData[j]);
        }
      }
      unitSh.getRange(2, 1, uData.length - 1, 6).clearContent();
      if (remainingUnits.length > 0) {
        const rng = unitSh.getRange(2, 1, remainingUnits.length, 6);
        rng.setNumberFormat('@');
        rng.setValues(remainingUnits.map(r => r.slice(0, 6)));
      }
    }

    const barangSh = sheet_(SHEETS.BARANG);
    const bData = barangSh.getDataRange().getValues();
    for (let i = bData.length - 1; i >= 1; i--) {
      if (String(bData[i][0]).trim().toUpperCase() === kode) {
        barangSh.deleteRow(i + 1);
      }
    }

    logAudit_(auth.email, 'DELETE_BARANG', kode, 'Menghapus barang dan ' + units.length + ' unit');
    return { ok: true, message: 'Jenis barang ' + kode + ' dan seluruh unitnya berhasil dihapus.' };
  });
}

// Kolom "kondisi" sudah tidak ada; fungsi ini menulis keterangan bebas (kolom 4).
function apiUpdateUnitKondisi(sessionToken, kodeUnik, kondisiBaru, kondisiLama, reqId) {
  kodeUnik = cleanStr_(kodeUnik, 30).toUpperCase();
  kondisiBaru = cleanStr_(kondisiBaru, 100);

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' };

    const sh = sheet_(SHEETS.UNIT);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (normUnitCode_(data[i][0]) === normUnitCode_(kodeUnik)) {
        if (String(data[i][2]).trim() === 'Dipinjam') {
          return { ok: false, message: 'Unit sedang dipinjam, ubah status unit ke Tersedia dulu.' };
        }
        const kondisiSekarang = String(data[i][3] || '').trim(); if (kondisiLama !== undefined && kondisiSekarang !== String(kondisiLama || '').trim() && kondisiSekarang !== kondisiBaru) return { ok: false, conflict: true, message: 'Konflik: kondisi ' + kodeUnik + ' sudah diubah oleh pengguna lain.' }; sh.getRange(i + 1, 4).setValue(kondisiBaru);
        logAudit_(auth.email, 'UPDATE_UNIT', kodeUnik, 'Keterangan: ' + kondisiBaru);
        return { ok: true, message: 'Keterangan ' + kodeUnik + ' diperbarui.' };
      }
    }
    return { ok: false, message: 'Unit tidak ditemukan.' };
  });
}

function apiUpdateUnitLokasi(sessionToken, kodeUnik, lokasiBaru, lokasiLama, reqId) { const savedLokasi = findReqResult_(reqId); if (savedLokasi) return savedLokasi; kodeUnik = cleanStr_(kodeUnik, 30).toUpperCase(); lokasiBaru = cleanStr_(lokasiBaru, 20); if (VALID_LOKASI.indexOf(lokasiBaru) < 0) return { ok: false, message: 'Lokasi tidak valid.' }; const auth = resolveAuth_(sessionToken); if (!auth.allowed || !auth.email || !checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' }; const lock = LockService.getScriptLock(); if (!lock.tryLock(15000)) return { ok: false, conflict: true, message: 'Server sedang sibuk. Silakan coba sesaat lagi.' }; try { const sh = getSS().getSheetByName(SHEETS.UNIT); const data = sh.getRange(1, 1, sh.getLastRow(), 6).getValues(); for (let i = 1; i < data.length; i++) { if (normUnitCode_(data[i][0]) === normUnitCode_(kodeUnik)) { const lokasiSekarang = String(data[i][5] || 'Belum diatur').trim() || 'Belum diatur'; if (lokasiLama && lokasiSekarang !== String(lokasiLama).trim() && lokasiSekarang !== lokasiBaru) return { ok: false, conflict: true, message: 'Konflik: lokasi ' + kodeUnik + ' sudah diubah menjadi ' + lokasiSekarang + ' oleh pengguna lain.' }; sh.getRange(i + 1, 6).setValue(lokasiBaru); logAudit_(auth.email, 'UPDATE_UNIT_LOKASI', kodeUnik, 'Lokasi -> ' + lokasiBaru); SpreadsheetApp.flush(); const lokasiRes = { ok: true, rev: bumpRev_(), message: 'Lokasi ' + kodeUnik + ' diubah menjadi ' + lokasiBaru + '.' }; saveReqResult_(auth.email, reqId, lokasiRes); return lokasiRes; } } return { ok: false, message: 'Unit tidak ditemukan.' }; } finally { lock.releaseLock(); } }
function apiSetUnitStatus(sessionToken, kodeUnik, statusBaru, statusLama, reqId) {
  kodeUnik = cleanStr_(kodeUnik, 30).toUpperCase();
  statusBaru = (cleanStr_(statusBaru, 20) === 'Dipinjam') ? 'Dipinjam' : 'Tersedia';

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' };

    const sh = sheet_(SHEETS.UNIT);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (normUnitCode_(data[i][0]) === normUnitCode_(kodeUnik)) {
        const statusSekarang = String(data[i][2] || '').trim(); if (statusLama && statusSekarang !== String(statusLama).trim() && statusSekarang !== statusBaru) return { ok: false, conflict: true, message: 'Konflik: status ' + kodeUnik + ' sudah diubah menjadi ' + statusSekarang + ' oleh pengguna lain.' }; sh.getRange(i + 1, 3).setValue(statusBaru);

        // Sinkronkan status transaksi aktif di sheet Peminjaman saat unit dikembalikan ke Tersedia
        if (statusBaru === 'Tersedia') {
          const pSh = sheet_(SHEETS.PINJAM);
          const pLast = pSh.getLastRow();
          if (pLast > 1) {
            const pData = pSh.getRange(2, 1, pLast - 1, 7).getValues();
            for (let p = pData.length - 1; p >= 0; p--) {
              if (normUnitCode_(pData[p][1]) === normUnitCode_(kodeUnik) && String(pData[p][6]).trim() === 'Dipinjam') {
                pSh.getRange(p + 2, 7).setValue('Dikembalikan');

                pSh.getRange(p + 2, 8).setValue(new Date());
                break;
              }
            }
          }
        }

        logAudit_(auth.email, 'SET_UNIT_STATUS', kodeUnik, 'Status -> ' + statusBaru);
        return { ok: true, message: 'Status ' + kodeUnik + ' diubah menjadi ' + statusBaru + '.' };
      }
    }
    return { ok: false, message: 'Unit tidak ditemukan.' };
  });
}

function apiDeleteUnit(sessionToken, kodeUnik, reqId) {
  kodeUnik = cleanStr_(kodeUnik, 30).toUpperCase();

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' };

    const sh = sheet_(SHEETS.UNIT);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (normUnitCode_(data[i][0]) === normUnitCode_(kodeUnik)) {
        if (String(data[i][2]) === 'Dipinjam') {
          return { ok: false, message: 'Gagal: Unit ' + kodeUnik + ' sedang dipinjam.' };
        }
        archiveDeleted_(auth.email, 'Unit', kodeUnik, data[i]);
        sh.deleteRow(i + 1);
        logAudit_(auth.email, 'DELETE_UNIT', kodeUnik, 'Unit dihapus permanen');
        return { ok: true, message: 'Unit ' + kodeUnik + ' berhasil dihapus.' };
      }
    }
    return { ok: false, message: 'Unit tidak ditemukan.' };
  });
}

function apiAdminCreateUser(sessionToken, email, nama, divisi, role, reqId) {
  email = cleanStr_(email, 80).toLowerCase();
  nama = cleanStr_(nama, 60);
  divisi = cleanStr_(divisi, 60);
  role = cleanStr_(role, 10);

  if (!email || !nama || !divisi) {
    return { ok: false, message: 'Semua kolom pengguna baru wajib diisi.' };
  }
  if (VALID_ROLES.indexOf(role) === -1) role = 'user';
  if (VALID_DIVISI.indexOf(divisi) === -1) {
    return { ok: false, message: 'Divisi tidak valid. Pilih Deputi 1, Deputi 2, Deputi 3, Deputi 4, atau Sekretariat.' };
  }

  const check = isEmailAllowed_(email);
  if (!check.allowed) {
    return { ok: false, message: 'Email pengguna harus berdomain ' + ALLOWED_SUFFIX + ' atau Gmail pengecualian.' };
  }

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin yang dapat menambahkan pengguna.' };

    const users = readAll_(SHEETS.USERS);
    if (users.some(u => String(u.email).toLowerCase() === email)) {
      return { ok: false, message: 'Email ' + email + ' sudah terdaftar.' };
    }

    sheet_(SHEETS.USERS).appendRow([email, nama, divisi, role, new Date(), '']);
    logAudit_(auth.email, 'ADMIN_CREATE_USER', email, 'Nama: ' + nama + ', Role: ' + role);
    return { ok: true, message: 'Pengguna ' + nama + ' berhasil ditambahkan.' };
  });
}

function apiSetRole(sessionToken, targetEmail, role, roleLama, reqId) {
  targetEmail = cleanStr_(decodeURIComponent(targetEmail), 80).toLowerCase();
  role = cleanStr_(role, 10);
  if (VALID_ROLES.indexOf(role) === -1) return { ok: false, message: 'Role tidak valid.' };

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' };
    if (targetEmail === auth.email && !auth.isDev) {
      return { ok: false, message: 'Tidak dapat mengubah role akun sendiri.' };
    }

    const sh = sheet_(SHEETS.USERS);
    const data = sh.getDataRange().getValues();
    if (role !== 'admin' && data.filter(r => String(r[3]).trim() === 'admin').length <= 1 && data.some(r => String(r[0]).trim().toLowerCase() === targetEmail && String(r[3]).trim() === 'admin')) return { ok: false, message: 'Admin terakhir tidak dapat diturunkan.' };
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === targetEmail) {
        const roleSekarang = String(data[i][3] || '').trim(); if (roleLama && roleSekarang !== String(roleLama).trim() && roleSekarang !== role) return { ok: false, conflict: true, message: 'Konflik: role ' + targetEmail + ' sudah diubah oleh pengguna lain.' }; sh.getRange(i + 1, 4).setValue(role);
        const label = role === 'admin' ? 'ADMIN' : 'PEGAWAI';
        logAudit_(auth.email, 'SET_ROLE', targetEmail, 'Role -> ' + label);
        return { ok: true, message: 'Role ' + targetEmail + ' diubah menjadi ' + label + '.' };
      }
    }
    return { ok: false, message: 'Pengguna tidak ditemukan.' };
  });
}

function apiDeleteUser(sessionToken, targetEmail, reqId) {
  targetEmail = cleanStr_(decodeURIComponent(targetEmail), 80).toLowerCase();

  return runAtomicWithState_(sessionToken, reqId, function(auth) {
    if (!checkAdmin_(auth)) return { ok: false, message: 'Hanya Admin.' };
    if (targetEmail === auth.email) return { ok: false, message: 'Tidak dapat menghapus akun sendiri.' };

    const sh = sheet_(SHEETS.USERS);
    const data = sh.getDataRange().getValues();
    if (data.filter(r => String(r[3]).trim() === 'admin').length <= 1 && data.some(r => String(r[0]).trim().toLowerCase() === targetEmail && String(r[3]).trim() === 'admin')) return { ok: false, message: 'Admin terakhir tidak dapat dihapus.' };
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]).trim().toLowerCase() === targetEmail) {
        archiveDeleted_(auth.email, 'Pengguna', targetEmail, data[i].slice(0, 5));
        sh.deleteRow(i + 1);
        logAudit_(auth.email, 'DELETE_USER', targetEmail, 'Akun dihapus');
        return { ok: true, message: 'Pengguna ' + targetEmail + ' berhasil dihapus.' };
      }
    }
    return { ok: false, message: 'Pengguna tidak ditemukan.' };
  });
}

function doGet(e) {
  if (e && e.parameter && (e.parameter.privacy === '1' || e.parameter.page === 'privacy')) {
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">' +
      '<title>Kebijakan Privasi — ' + APP_NAME + '</title></head>' +
      '<body style="font-family:system-ui,Arial,sans-serif;max-width:720px;margin:32px auto;padding:0 16px;line-height:1.6;color:#111">' +
      '<h1>Kebijakan Privasi — ' + APP_NAME + '</h1>' +
      '<p><b>Aplikasi:</b> ' + APP_NAME + ' — ' + ORG_NAME + '. <b>Pengelola:</b> Tim IT, ' + ORG_NAME + '. <b>Kontak:</b> ' + CONTACT_EMAIL + '.</p>' +
      '<h2>Data yang kami kumpulkan</h2>' +
      '<p>Saat login dengan Google kami menerima nama, alamat email, dan foto profil dari akun Google Anda (scope openid, email, profile). Saat memakai aplikasi kami menyimpan nama, email, divisi (' + VALID_DIVISI.join(', ') + '), peran (Admin/Pegawai), dan riwayat peminjaman aset IT. Data disimpan di Google Spreadsheet milik ' + ORG_NAME + ' dan hanya diakses oleh admin aplikasi.</p>' +
      '<h2>Siapa yang bisa login</h2>' +
      '<p>Hanya email <b>' + ALLOWED_SUFFIX + '</b> dan Gmail pengecualian pengelola yang dapat login. Email lain ditolak oleh server, dan token Google diverifikasi di server sebelum sesi dibuat.</p>' +
      '<h2>Penggunaan data</h2>' +
      '<p>Data hanya dipakai untuk mengelola peminjaman dan pengembalian aset IT, serta pencatatan (audit log) siapa meminjam apa dan kapan. Data tidak dijual, tidak dibagikan ke pihak ketiga, dan tidak dipakai untuk iklan.</p>' +
      '<h2>Penyimpanan dan penghapusan</h2>' +
      '<p>Data tersimpan selama akun masih terdaftar. Untuk menghapus akun atau data Anda, hubungi admin IT di ' + CONTACT_EMAIL + '.</p>' +
      '<p><i>Terakhir diperbarui: 22 November 2026.</i></p>' +
      '</body></html>'
    ).setTitle('Kebijakan Privasi — ' + APP_NAME);
  }
  const tpl = HtmlService.createTemplateFromFile('Index');
      
tpl.initialUnit = (e && e.parameter && e.parameter.unit) ? String(e.parameter.unit).trim().toUpperCase() : '';
      tpl.scanFotoDataUrl = '';tpl
  .logoDataUrl = apiGetLogo();
  tpl.appName = APP_NAME;
    tpl.orgName = ORG_NAME;
    tpl.allowedSuffix = ALLOWED_SUFFIX;
    tpl.validDivisiJson = JSON.stringify(VALID_DIVISI);
    tpl.logoFileId = LOGO_FILE_ID;
    tpl.appTimezone = APP_TIMEZONE;
    tpl.googleClientId = GOOGLE_CLIENT_ID;
  tpl.oauthSessionToken = '';
  tpl.initialStateJson = 'null';
  tpl.oauthError = '';
  // Kembalian dari alur redirect Login Google: ?code=...&state=...
  if (e && e.parameter && e.parameter.code) {
    const res = exchangeGoogleAuthCode_(e.parameter.code, e.parameter.state);
    if (res.ok && res.state && res.state.sessionToken) {
      tpl.oauthSessionToken = String(res.state.sessionToken);
      tpl.initialStateJson = JSON.stringify(res.state).replace(/</g, '\\u003c');
      if (res.pendingUnit) { tpl.initialUnit = res.pendingUnit; res.state.scanFotoDataUrl = fotoDataUrlForUnit_(res.pendingUnit); tpl.scanFotoDataUrl = res.state.scanFotoDataUrl; tpl.initialStateJson = JSON.stringify(res.state).replace(/</g, '\\u003c'); }
    } else {
      tpl.oauthError = String(res.message || 'Login Google gagal.').replace(/["\r\n]/g, ' ');
    }
  } else if (e && e.parameter && e.parameter.error) {
    tpl.oauthError = 'Login Google dibatalkan atau ditolak. Silakan coba lagi.';
  }
  return tpl.evaluate()
    .setTitle(APP_NAME + (ORG_NAME ? ' — ' + ORG_NAME : ''))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}



  