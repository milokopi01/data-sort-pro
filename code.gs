/**
 * ============================================================================
 * BACKEND DASHBOARD DATA SEKOLAH v24 — ARKIB MASTER ADMIN SAHAJA
 * Versi Code.gs: 5.0
 * ----------------------------------------------------------------------------
 * PERUBAHAN BESAR v24:
 * - Pengguna biasa sort data dalam PERANTI MASING-MASING sahaja (index.html).
 *   Data mereka TIDAK lagi disimpan sebagai data berkongsi yang boleh dilihat
 *   pengguna lain. Semua tindakan data berkongsi versi lama DITUTUP di sini.
 * - Setiap fail Excel yang dimuat naik, salinan fail ASAL diarkibkan automatik
 *   ke folder arkib dalam akaun pemilik skrip ini.
 * - Hanya Master Admin (kata laluan di bawah, disemak di pelayan) boleh
 *   menyenaraikan, memanggil balik, memuat turun atau memadam arkib.
 *
 * CARA PASANG (WAJIB):
 * 1. Tukar MASTER_PASSWORD di bawah kepada kata laluan rahsia anda sendiri.
 *    JANGAN muat naik Code.gs ini ke GitHub/repo awam selepas kata laluan diisi.
 *    Tampal Code.gs ini HANYA dalam editor Apps Script.
 * 2. Jalankan fungsi setupArkibMaster() SEKALI dalam editor Apps Script dan
 *    benarkan kebenaran yang diminta (folder arkib akan dicipta automatik).
 * 3. Deploy > Manage deployments > Edit > New version. URL Web App kekal sama.
 *    Tetapan: Execute as = Me, Who has access = Anyone.
 * ============================================================================
 */

const CONFIG = {
  // WAJIB TUKAR sebelum deploy. Selagi nilai ini tidak ditukar, log masuk
  // Master Admin akan ditolak oleh pelayan.
  MASTER_PASSWORD: 'TUKAR_KATA_LALUAN_MASTER_ADMIN',
  ARCHIVE_FOLDER_NAME: 'Arkib Excel Dashboard Data Sekolah — Master Admin',
  MAX_ARCHIVE_BYTES: 25 * 1024 * 1024,
  MAX_CHUNK_BYTES: 1024 * 1024,
  TOKEN_TTL_MS: 12 * 60 * 60 * 1000
};

const MIME_BY_EXT = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  csv: 'text/csv'
};

/** Jalankan SEKALI dalam editor Apps Script untuk cipta folder arkib + beri kebenaran. */
function setupArkibMaster() {
  const folder = getArchiveFolder_();
  const pwReady = CONFIG.MASTER_PASSWORD &&
    CONFIG.MASTER_PASSWORD !== 'TUKAR_KATA_LALUAN_MASTER_ADMIN';
  return 'Folder arkib sedia: "' + folder.getName() + '". ' +
    (pwReady
      ? 'Kata laluan Master Admin sudah ditetapkan. Seterusnya Deploy New version.'
      : 'AMARAN: kata laluan Master Admin BELUM ditukar dalam Code.gs — log masuk Master akan ditolak sehingga anda menukarnya.');
}

/** Semakan kesihatan ringkas (tiada data didedahkan). */
function doGet(e) {
  return jsonResponse_({
    status: 'ok',
    app: 'dashboard-data-sekolah',
    message: 'API arkib Master Admin aktif.',
    version: '5.0'
  });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ status: 'error', message: 'Tiada payload diterima.' });
    }
    const req = JSON.parse(e.postData.contents);
    const action = String(req.action || '');

    // Tindakan data berkongsi versi lama ditutup sepenuhnya — walaupun
    // seseorang masih membuka app lama, data pengguna lain tidak boleh dicapai.
    const legacy = ['getMetadata', 'rebuildMetadata', 'getSchoolData', 'queryStats',
      'queryRows', 'distinctValues', 'uploadBatch', 'uploadFileBatch',
      'listFiles', 'deleteFile', 'verifyPin'];
    if (legacy.indexOf(action) !== -1) {
      return jsonResponse_({
        status: 'error',
        message: 'Versi app lama telah ditutup. Data kini hanya dalam peranti masing-masing. Sila buka versi terkini dan muat naik fail Excel anda semula.'
      });
    }

    // Pengguna biasa: hanya boleh HANTAR arkib. Tiada tindakan baca untuk mereka.
    if (action === 'archiveBegin') return jsonResponse_(archiveBegin_(req));
    if (action === 'archiveChunk') return jsonResponse_(archiveChunk_(req));

    // Master Admin.
    if (action === 'masterLogin') return jsonResponse_(masterLogin_(req));
    if (action === 'masterList' || action === 'masterDownloadChunk' || action === 'masterDelete') {
      if (!verifyMasterToken_(req.masterToken)) {
        return jsonResponse_({
          status: 'error',
          message: 'Sesi Master Admin tidak sah atau telah tamat. Sila log masuk semula.'
        });
      }
      if (action === 'masterList') return jsonResponse_(masterList_());
      if (action === 'masterDownloadChunk') return jsonResponse_(masterDownloadChunk_(req));
      return jsonResponse_(masterDelete_(req));
    }

    return jsonResponse_({ status: 'error', message: 'Tindakan tidak dikenali: ' + action });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: 'Ralat pelayan: ' + err.message });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================================
 * FOLDER ARKIB
 * ========================================================================== */
function getArchiveFolder_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('ARCHIVE_FOLDER_ID');
  if (savedId) {
    try {
      const f = DriveApp.getFolderById(savedId);
      if (!f.isTrashed()) return f;
    } catch (e) { /* folder hilang — cipta baharu di bawah */ }
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const again = props.getProperty('ARCHIVE_FOLDER_ID');
    if (again && again !== savedId) {
      try {
        const f2 = DriveApp.getFolderById(again);
        if (!f2.isTrashed()) return f2;
      } catch (e) {}
    }
    const it = DriveApp.getFoldersByName(CONFIG.ARCHIVE_FOLDER_NAME);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(CONFIG.ARCHIVE_FOLDER_NAME);
    props.setProperty('ARCHIVE_FOLDER_ID', folder.getId());
    return folder;
  } finally {
    lock.releaseLock();
  }
}

function cleanText_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().substring(0, max || 200);
}

function extOf_(name) {
  const m = String(name || '').toLowerCase().match(/\.([a-z0-9]+)$/);
  return m ? m[1] : '';
}

function sanitizeMeta_(meta, req) {
  const m = meta || {};
  return {
    displayName: cleanText_(m.displayName || req.displayName, 120),
    originalName: cleanText_(m.originalName || req.originalName, 180),
    mode: cleanText_(m.mode, 20),
    modeLabel: cleanText_(m.modeLabel, 40),
    targetSheet: cleanText_(m.targetSheet, 60),
    rows: Math.max(0, Math.min(Number(m.rows) || 0, 10000000)),
    cols: Math.max(0, Math.min(Number(m.cols) || 0, 1000)),
    deviceId: cleanText_(m.deviceId, 60),
    kodSekolah: cleanText_(m.kodSekolah, 30),
    namaSekolah: cleanText_(m.namaSekolah, 160),
    jumlahSekolah: Math.max(0, Math.min(Number(m.jumlahSekolah) || 0, 100000)),
    uploadedAt: cleanText_(m.uploadedAt, 40)
  };
}

/* ============================================================================
 * ARKIB AUTOMATIK — muat naik berperingkat terus ke folder arkib
 * (resumable upload: fail besar tidak perlu digabung dalam memori pelayan)
 * ========================================================================== */
function archiveBegin_(req) {
  const originalName = cleanText_(req.originalName, 180) || 'fail.xlsx';
  const ext = extOf_(originalName);
  if (!MIME_BY_EXT[ext]) {
    return { status: 'error', message: 'Jenis fail tidak dibenarkan untuk arkib. Hanya .xlsx, .xls atau .csv.' };
  }
  const size = Number(req.size || 0);
  if (!size || size < 1) return { status: 'error', message: 'Saiz fail arkib tidak sah.' };
  if (size > CONFIG.MAX_ARCHIVE_BYTES) {
    return { status: 'error', message: 'Fail melebihi had arkib 25 MB dan tidak diarkibkan.' };
  }
  const mimeType = MIME_BY_EXT[ext];
  const meta = sanitizeMeta_(req.meta, req);
  const folder = getArchiveFolder_();
  const stamp = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyyMMdd-HHmmss');
  const rand = Utilities.getUuid().substring(0, 6).toUpperCase();
  const safeBase = (meta.displayName || originalName.replace(/\.[^.]+$/, ''))
    .replace(/[\\/:*?"<>|]/g, '_').substring(0, 60) || 'Fail';
  const archiveName = stamp + '_' + safeBase + '_' + rand + '.' + ext;

  const initRes = UrlFetchApp.fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id,name,size,createdTime,mimeType,description',
    {
      method: 'post',
      contentType: 'application/json',
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
        'X-Upload-Content-Type': mimeType,
        'X-Upload-Content-Length': String(size)
      },
      payload: JSON.stringify({
        name: archiveName,
        parents: [folder.getId()],
        mimeType: mimeType,
        description: JSON.stringify(meta)
      }),
      muteHttpExceptions: true
    });
  const code = initRes.getResponseCode();
  if (code < 200 || code >= 300) {
    return { status: 'error', message: 'Gagal memulakan arkib (kod ' + code + '). Pastikan setupArkibMaster() sudah dijalankan dan kebenaran diberi.' };
  }
  const headers = initRes.getHeaders();
  const sessionUrl = headers['Location'] || headers['location'];
  if (!sessionUrl) return { status: 'error', message: 'Pelayan arkib tidak memberi sesi muat naik.' };

  const uploadId = 'UP-' + Utilities.getUuid();
  CacheService.getScriptCache().put(uploadId, JSON.stringify({
    url: sessionUrl, size: size, nextOffset: 0, mimeType: mimeType,
    archiveName: archiveName, createdAt: Date.now()
  }), 21600);
  return { status: 'success', uploadId: uploadId, archiveName: archiveName };
}

function archiveChunk_(req) {
  const uploadId = String(req.uploadId || '');
  const cache = CacheService.getScriptCache();
  const raw = cache.get(uploadId);
  if (!raw) return { status: 'error', message: 'Sesi arkib telah tamat. Sila cuba muat naik semula.' };
  const sess = JSON.parse(raw);
  const offset = Number(req.offset || 0);
  if (offset !== sess.nextOffset) {
    return {
      status: 'error',
      message: 'Bahagian arkib tidak mengikut urutan.',
      expectedOffset: sess.nextOffset
    };
  }
  const bytes = Utilities.base64Decode(String(req.dataBase64 || ''));
  if (!bytes.length) return { status: 'error', message: 'Bahagian arkib kosong.' };
  if (bytes.length > CONFIG.MAX_CHUNK_BYTES) {
    return { status: 'error', message: 'Bahagian arkib terlalu besar.' };
  }
  const end = offset + bytes.length - 1;
  if (offset + bytes.length > sess.size) {
    return { status: 'error', message: 'Saiz bahagian arkib melebihi saiz fail.' };
  }
  const res = UrlFetchApp.fetch(sess.url, {
    method: 'put',
    contentType: sess.mimeType,
    headers: {
      'Content-Range': 'bytes ' + offset + '-' + end + '/' + sess.size
    },
    payload: bytes,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code === 308) {
    sess.nextOffset = end + 1;
    cache.put(uploadId, JSON.stringify(sess), 21600);
    return { status: 'success', nextOffset: sess.nextOffset, done: false };
  }
  if (code === 200 || code === 201) {
    cache.remove(uploadId);
    let fileId = '';
    try { fileId = JSON.parse(res.getContentText()).id || ''; } catch (e) {}
    return { status: 'success', nextOffset: sess.size, done: true, fileId: fileId };
  }
  return { status: 'error', message: 'Gagal menghantar bahagian arkib (kod ' + code + ').' };
}

/* ============================================================================
 * MASTER ADMIN — kata laluan disemak di pelayan, token bertandatangan
 * ========================================================================== */
function masterSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('MASTER_TOKEN_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('MASTER_TOKEN_SECRET', secret);
  }
  return secret;
}

function b64web_(text) {
  return Utilities.base64EncodeWebSafe(text).replace(/=+$/, '');
}

function makeMasterToken_() {
  const payload = b64web_(JSON.stringify({
    role: 'master', iat: Date.now(), exp: Date.now() + CONFIG.TOKEN_TTL_MS
  }));
  const sig = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(payload, masterSecret_())).replace(/=+$/, '');
  return payload + '.' + sig;
}

function verifyMasterToken_(token) {
  try {
    const parts = String(token || '').split('.');
    if (parts.length !== 2) return false;
    const expected = Utilities.base64EncodeWebSafe(
      Utilities.computeHmacSha256Signature(parts[0], masterSecret_())).replace(/=+$/, '');
    if (parts[1].length !== expected.length) return false;
    let diff = 0;
    for (let i = 0; i < expected.length; i++) diff |= parts[1].charCodeAt(i) ^ expected.charCodeAt(i);
    if (diff !== 0) return false;
    let b64 = parts[0].replace(/-/g, '+').replace(/_/g, '/');
    while (b64.length % 4) b64 += '=';
    const payload = JSON.parse(Utilities.newBlob(Utilities.base64Decode(b64)).getDataAsString());
    return payload.role === 'master' && Number(payload.exp) > Date.now();
  } catch (e) {
    return false;
  }
}

function masterLogin_(req) {
  if (!CONFIG.MASTER_PASSWORD ||
      CONFIG.MASTER_PASSWORD === 'TUKAR_KATA_LALUAN_MASTER_ADMIN') {
    return {
      status: 'error',
      message: 'Kata laluan Master Admin belum ditetapkan. Tukar MASTER_PASSWORD dalam Code.gs (editor Apps Script sahaja, jangan muat naik ke repo awam), kemudian Deploy New version.'
    };
  }
  const given = String(req.password || '');
  const cache = CacheService.getScriptCache();
  const failKey = 'MASTER_LOGIN_FAILS';
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= 20) {
    return { status: 'error', message: 'Terlalu banyak percubaan log masuk Master yang gagal. Cuba semula selepas 15 minit.' };
  }
  let diff = given.length ^ CONFIG.MASTER_PASSWORD.length;
  const n = Math.max(given.length, CONFIG.MASTER_PASSWORD.length);
  for (let i = 0; i < n; i++) {
    diff |= (given.charCodeAt(i) || 0) ^ (CONFIG.MASTER_PASSWORD.charCodeAt(i) || 0);
  }
  if (diff !== 0) {
    cache.put(failKey, String(fails + 1), 900);
    Utilities.sleep(1500);
    return { status: 'error', message: 'Kata laluan Master Admin salah.' };
  }
  cache.remove(failKey);
  return {
    status: 'success',
    message: 'Log masuk Master Admin berjaya.',
    token: makeMasterToken_(),
    expiresInMs: CONFIG.TOKEN_TTL_MS
  };
}

function parseArchiveMeta_(description) {
  try {
    const m = JSON.parse(description || '{}');
    return (m && typeof m === 'object') ? m : {};
  } catch (e) {
    return {};
  }
}

function masterList_() {
  const folder = getArchiveFolder_();
  const files = [];
  let totalSize = 0;
  const it = folder.getFiles();
  while (it.hasNext() && files.length < 2000) {
    const f = it.next();
    if (f.isTrashed()) continue;
    const meta = parseArchiveMeta_(f.getDescription());
    const size = f.getSize();
    totalSize += size;
    files.push({
      id: f.getId(),
      name: f.getName(),
      originalName: meta.originalName || f.getName(),
      size: size,
      mimeType: f.getMimeType(),
      createdAt: f.getDateCreated().toISOString(),
      meta: meta
    });
  }
  files.sort(function (a, b) { return String(b.createdAt).localeCompare(String(a.createdAt)); });
  return {
    status: 'success',
    folderName: folder.getName(),
    files: files,
    totalSize: totalSize
  };
}

function getArchiveFileChecked_(fileId) {
  const folder = getArchiveFolder_();
  const file = DriveApp.getFileById(String(fileId || ''));
  let inFolder = false;
  const parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === folder.getId()) { inFolder = true; break; }
  }
  if (!inFolder) throw new Error('Fail ini bukan dalam folder arkib Master Admin.');
  return file;
}

function masterDownloadChunk_(req) {
  const file = getArchiveFileChecked_(req.fileId);
  const total = file.getSize();
  const offset = Math.max(0, Number(req.offset || 0));
  const length = Math.max(1, Math.min(Number(req.length) || 786432, CONFIG.MAX_CHUNK_BYTES));
  if (offset >= total) {
    return { status: 'success', dataBase64: '', offset: offset, total: total, done: true };
  }
  const end = Math.min(offset + length, total) - 1;
  const res = UrlFetchApp.fetch(
    'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(file.getId()) + '?alt=media',
    {
      method: 'get',
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
        Range: 'bytes=' + offset + '-' + end
      },
      muteHttpExceptions: true
    });
  const code = res.getResponseCode();
  if (code !== 200 && code !== 206) {
    return { status: 'error', message: 'Gagal membaca fail arkib (kod ' + code + ').' };
  }
  let bytes = res.getBlob().getBytes();
  if (code === 200 && bytes.length > end - offset + 1) {
    bytes = bytes.slice(offset, end + 1);
  }
  return {
    status: 'success',
    dataBase64: Utilities.base64Encode(bytes),
    offset: offset,
    total: total,
    done: offset + bytes.length >= total
  };
}

function masterDelete_(req) {
  const file = getArchiveFileChecked_(req.fileId);
  const name = file.getName();
  file.setTrashed(true);
  return { status: 'success', message: 'Fail arkib "' + name + '" telah dipadam.' };
}
