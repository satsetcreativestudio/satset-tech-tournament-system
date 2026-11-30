/**
 * SATSET TECH - Badminton Tournament Manager Backend (Code.gs v10.7)
 * Kompatibel penuh dengan:
 * - index.html (Admin Control Panel)
 * - public-viewer.html (Public Viewer, GOR TV Display, Registrasi Online, & Hasil)
 * - promotion.html (Landing Page Promosi SATSET TECH)
 *
 * Update v10.7: branding + notice (pengumuman, jeda lisensi, pemeliharaan) dari Control Center ditampilkan sebagai banner lunak.
 *   Layanan TIDAK pernah diputus otomatis. Respons GET menyertakan ccNotice.
 *
 * Update v10.6 (Control Center, Backup & Branding Terkunci):
 * 1. Backup harian otomatis ke folder Google Drive "SATSET_BACKUP" (simpan 14 salinan terakhir).
 *    Jalankan sekali dari editor: installDailyBackupTrigger()
 * 2. Endpoint pemantauan bertanda tangan (HMAC) untuk Control Center: ping, statistik, backup, kode reset, branding.
 *    Wajib mengisi Script Property: CC_SECRET (kunci dari Control Center).
 * 3. Reset password dengan kode sekali pakai (berlaku 15 menit) tanpa ada pihak yang melihat password.
 * 4. Branding agensi (footer & link landing page) hanya bisa diubah lewat Control Center. Nilai dari admin/Sheet diabaikan.
 *
 * Update v10.5 (Keamanan & Keandalan):
 * 1. Aksi tulis admin kini wajib token sesi (didapat dari verifyAuth). Token disimpan di CacheService (6 jam, geser otomatis).
 * 2. Password & Master PIN disimpan sebagai hash SHA-256 + salt (bukan teks biasa). Kredensial lama otomatis dimigrasi.
 * 3. GET publik tidak lagi membocorkan antrean pendaftaran, No. WhatsApp, maupun foto peserta. Admin mengirim ?token=...
 * 4. LockService pada semua aksi tulis agar penulisan bersamaan tidak saling menimpa.
 * 5. Pendaftaran online: Foto Peserta & Bukti Bayar terpisah (bukti bayar dipecah multi-kolom), cegah pendaftaran ganda.
 *
 * Update v10.4:
 * 1. Auto-Chunking Multi-Row pada _BRANDING & _SPONSORS: Mencegah pemotongan base64 (>50.000 karakter)
 *    sehingga upload Favicon (icon.png), OG Banner (og-banner.png), Logo, & Watermark resolusi tinggi tetap utuh 100%.
 * 2. Sinkronisasi penuh OOP Date & OOP Time (oopDate & oopTime) pada partai live maupun partai pending.
 * 3. Dukungan promotionUrl & mode query ringan (?mode=branding) untuk pemuatan cepat di promotion.html.
 */

const CONFIG_SHEET = '_CONFIG';
const LIVE_SHEET = '_LIVE_COURTS';
const REG_SHEET = '_PENDAFTARAN';
const RESULTS_SHEET = '_HASIL_PERTANDINGAN';
const BRACKET_SHEET = '_BAGAN_JSON';
const SPONSORS_SHEET = '_SPONSORS';
const BRANDING_SHEET = '_BRANDING';

const DEFAULT_USER = 'admin';
const DEFAULT_PASS = 'admin2026';
const DEFAULT_PIN  = '123456';
const CHUNK_SIZE   = 48000;

const SCRIPT_VERSION = '10.7';
// Branding bawaan jika Control Center belum mengirim branding. Isi url dengan alamat landing page SATSET TECH.
const DEFAULT_AGENCY = { name: 'SATSET TECH', url: '', wa: '' };
const BACKUP_FOLDER_NAME = 'SATSET_BACKUP';
const BACKUP_KEEP = 14;
const TOKEN_TTL_SEC = 21600; // 6 jam, diperpanjang otomatis setiap dipakai
const ADMIN_ACTIONS = ['syncClassParticipants', 'syncLiveState', 'resetAllTournamentData', 'archiveClassSheet', 'updateRegistrationStatus'];
const PROOF_COLS = 3; // kolom Bukti Bayar (K, L, M) untuk menampung gambar yang lebih besar

function hmacHex_(key, value) {
  const bytes = Utilities.computeHmacSha256Signature(String(value), String(key));
  return bytes.map(function (b) { const v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}

function safeEquals_(a, b) {
  a = String(a || ''); b = String(b || '');
  if (a.length !== b.length) return false;
  let r = 0;
  for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}

function getAgencyConfig_(props) {
  try {
    const raw = props.getProperty('AGENCY_CONFIG');
    if (raw) {
      const o = JSON.parse(raw);
      return { name: String(o.name || DEFAULT_AGENCY.name), url: String(o.url || ''), wa: String(o.wa || '') };
    }
  } catch (e) {}
  return { name: DEFAULT_AGENCY.name, url: DEFAULT_AGENCY.url, wa: DEFAULT_AGENCY.wa };
}

function getCcNotice_(props, isAdmin) {
  let n = {};
  try { n = JSON.parse(props.getProperty('CC_NOTICE') || '{}') || {}; } catch (e) { n = {}; }
  const ag = getAgencyConfig_(props);
  let text = '';
  if (n.maintenance) text = 'Pemeliharaan sistem sedang berlangsung. Sebagian fitur dapat terganggu sementara.';
  if (n.broadcastActive && n.broadcastText) text = (text ? text + ' ' : '') + String(n.broadcastText);
  let adminText = '';
  if (isAdmin) {
    const today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
    if (n.suspended) adminText = 'Lisensi sistem sedang dijeda oleh penyedia layanan. Hubungi ' + ag.name + '.';
    else if (n.licenseUntil && today > String(n.licenseUntil)) adminText = 'Masa lisensi berakhir pada ' + n.licenseUntil + '. Hubungi ' + ag.name + ' untuk perpanjangan.';
  }
  return { text: text, adminText: adminText };
}

function touchWrite_(props, action) {
  props.setProperty('LAST_WRITE_AT', new Date().toISOString());
  props.setProperty('LAST_WRITE_ACTION', String(action));
}

// ===== Backup harian otomatis =====
function dailyBackup() {
  const props = PropertiesService.getScriptProperties();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const it = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER_NAME);
    const stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd_HHmm');
    const file = DriveApp.getFileById(ss.getId()).makeCopy(ss.getName() + ' - BACKUP ' + stamp, folder);
    const all = [];
    const fi = folder.getFiles();
    while (fi.hasNext()) { const f = fi.next(); if (f.getName().indexOf(' - BACKUP ') >= 0) all.push(f); }
    all.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
    all.slice(BACKUP_KEEP).forEach(function (f) { f.setTrashed(true); });
    props.setProperty('LAST_BACKUP_AT', new Date().toISOString());
    props.setProperty('LAST_BACKUP_RESULT', 'OK: ' + file.getName());
    return { ok: true, name: file.getName() };
  } catch (err) {
    props.setProperty('LAST_BACKUP_RESULT', 'GAGAL: ' + String(err).slice(0, 180));
    return { ok: false, error: String(err) };
  }
}

// Jalankan SEKALI dari editor Apps Script (akan meminta izin Drive), lalu backup berjalan tiap hari jam 03.00.
function installDailyBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(3).create();
  return dailyBackup();
}

function hasBackupTrigger_() {
  try { return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyBackup'; }); } catch (e) { return false; }
}

// ===== Pemantauan: statistik tanpa data pribadi =====
function buildStats_(props) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = getConfigMeta(ss);
  let participants = 0, checkedIn = 0, classCount = 0;
  const perClass = {};
  ss.getSheets().forEach(function (sh) {
    const n = sh.getName();
    if (n.indexOf('_') === 0 || n.toLowerCase() === 'sheet1') return;
    classCount++;
    const last = sh.getLastRow();
    const cnt = last > 1 ? last - 1 : 0;
    perClass[n] = cnt;
    participants += cnt;
    if (cnt > 0 && sh.getLastColumn() >= 8) {
      sh.getRange(2, 8, cnt, 1).getValues().forEach(function (r) { if (String(r[0]).toUpperCase() === 'HADIR') checkedIn++; });
    }
  });
  const reg = { pending: 0, approved: 0, rejected: 0 };
  const regSheet = ss.getSheetByName(REG_SHEET);
  if (regSheet && regSheet.getLastRow() > 1) {
    regSheet.getRange(2, 9, regSheet.getLastRow() - 1, 1).getValues().forEach(function (r) {
      const st = String(r[0] || 'PENDING').toUpperCase();
      if (st === 'APPROVED') reg.approved++; else if (st === 'REJECTED') reg.rejected++; else reg.pending++;
    });
  }
  let results = 0;
  const resSheet = ss.getSheetByName(RESULTS_SHEET);
  if (resSheet && resSheet.getLastRow() > 1) results = resSheet.getLastRow() - 1;
  let liveCourts = 0;
  const liveSheet = ss.getSheetByName(LIVE_SHEET);
  if (liveSheet && liveSheet.getLastRow() > 1) {
    liveSheet.getRange(2, 2, liveSheet.getLastRow() - 1, 1).getValues().forEach(function (r) { if (String(r[0]).toUpperCase() === 'LIVE') liveCourts++; });
  }
  let ownerHash = '';
  try { ownerHash = hashSecret_(Session.getEffectiveUser().getEmail()).slice(0, 12); } catch (e) {}
  const ag = getAgencyConfig_(props);
  return {
    version: SCRIPT_VERSION,
    eventName: meta.eventName || '',
    dateRange: meta.dateRange || '',
    regOpen: meta.regOpen || 'OPEN',
    maintenance: Boolean(meta.maintenanceMode),
    classes: classCount,
    participants: participants,
    checkedIn: checkedIn,
    perClass: perClass,
    registrations: reg,
    results: results,
    liveCourts: liveCourts,
    lastWriteAt: props.getProperty('LAST_WRITE_AT') || '',
    lastWriteAction: props.getProperty('LAST_WRITE_ACTION') || '',
    usingDefaults: isUsingDefaultCredentials_(props),
    loginFails: Number(CacheService.getScriptCache().get('auth_fails') || 0),
    backup: {
      triggerInstalled: hasBackupTrigger_(),
      lastAt: props.getProperty('LAST_BACKUP_AT') || '',
      lastResult: props.getProperty('LAST_BACKUP_RESULT') || ''
    },
    brandingFingerprint: hashSecret_(JSON.stringify(ag)).slice(0, 12),
    ownerHash: ownerHash,
    serverTime: new Date().toISOString()
  };
}

// ===== Perintah bertanda tangan dari Control Center =====
function handleCcCall_(props, payload) {
  const secret = props.getProperty('CC_SECRET');
  if (!secret) return { status: 'error', message: 'CC_SECRET belum diisi di Script Properties.' };
  const cmd = String(payload.cmd || '');
  const ts = Number(payload.ts || 0);
  const nonce = String(payload.nonce || '');
  const argsJson = String(payload.argsJson || '{}');
  if (!cmd || !nonce || Math.abs(Date.now() - ts) > 300000) return { status: 'error', message: 'Permintaan kedaluwarsa.' };
  const expected = hmacHex_(secret, [cmd, ts, nonce, argsJson].join('|'));
  if (!safeEquals_(expected, payload.sig)) return { status: 'error', message: 'Tanda tangan tidak valid.' };
  const cache = CacheService.getScriptCache();
  if (cache.get('nonce_' + nonce)) return { status: 'error', message: 'Permintaan duplikat.' };
  cache.put('nonce_' + nonce, '1', 600);
  let args = {};
  try { args = JSON.parse(argsJson) || {}; } catch (e) {}

  if (cmd === 'ping' || cmd === 'stats') return { status: 'ok', stats: buildStats_(props) };
  if (cmd === 'issueResetCode') {
    const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    let code = '';
    for (let i = 0; i < 8; i++) code += chars.charAt(Math.floor(Math.random() * chars.length));
    props.setProperty('RESET_CODE_HASH', hashSecret_(code));
    props.setProperty('RESET_CODE_EXP', String(Date.now() + 15 * 60 * 1000));
    CacheService.getScriptCache().remove('rc_fails');
    return { status: 'ok', code: code, expiresInMinutes: 15 };
  }
  if (cmd === 'setBranding') {
    const cfg = { name: String(args.name || DEFAULT_AGENCY.name).slice(0, 80), url: String(args.url || '').slice(0, 300), wa: String(args.wa || '').slice(0, 30) };
    props.setProperty('AGENCY_CONFIG', JSON.stringify(cfg));
    const nt = args.notice || {};
    props.setProperty('CC_NOTICE', JSON.stringify({
      broadcastActive: !!nt.broadcastActive, broadcastText: String(nt.broadcastText || '').slice(0, 300),
      maintenance: !!nt.maintenance, suspended: !!nt.suspended, licenseUntil: String(nt.licenseUntil || '').slice(0, 10)
    }));
    return { status: 'ok', agencyConfig: cfg, fingerprint: hashSecret_(JSON.stringify(getAgencyConfig_(props))).slice(0, 12) };
  }
  if (cmd === 'backupNow') {
    const r = dailyBackup();
    return r.ok ? { status: 'ok', name: r.name } : { status: 'error', message: r.error };
  }
  return { status: 'error', message: 'Perintah tidak dikenal.' };
}

function hashSecret_(value) {
  const props = PropertiesService.getScriptProperties();
  let salt = props.getProperty('AUTH_SALT');
  if (!salt) { salt = Utilities.getUuid(); props.setProperty('AUTH_SALT', salt); }
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + String(value));
  return bytes.map(function (b) { const v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}

function initAuthProps() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ADMIN_PASS_HASH') && props.getProperty('MASTER_PIN_HASH')) return;
  // Migrasi dari versi lama (teks biasa) atau pemasangan baru (kredensial bawaan)
  const user = props.getProperty('ADMIN_USER') || DEFAULT_USER;
  const pass = props.getProperty('ADMIN_PASS') || DEFAULT_PASS;
  const pin  = props.getProperty('MASTER_PIN')  || DEFAULT_PIN;
  props.setProperty('ADMIN_USER', user);
  props.setProperty('ADMIN_PASS_HASH', hashSecret_(pass));
  props.setProperty('MASTER_PIN_HASH', hashSecret_(pin));
  props.deleteProperty('ADMIN_PASS');
  props.deleteProperty('MASTER_PIN');
}

// Jalankan manual dari editor Apps Script jika lupa password / PIN: mengembalikan kredensial ke bawaan.
function resetAdminCredentialsToDefault() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('ADMIN_USER', DEFAULT_USER);
  props.setProperty('ADMIN_PASS_HASH', hashSecret_(DEFAULT_PASS));
  props.setProperty('MASTER_PIN_HASH', hashSecret_(DEFAULT_PIN));
}

function isUsingDefaultCredentials_(props) {
  return props.getProperty('ADMIN_PASS_HASH') === hashSecret_(DEFAULT_PASS) ||
         props.getProperty('MASTER_PIN_HASH') === hashSecret_(DEFAULT_PIN);
}

function matchesPassOrPin_(props, secret) {
  if (secret === undefined || secret === null || String(secret) === '') return false;
  const h = hashSecret_(secret);
  return h === props.getProperty('ADMIN_PASS_HASH') || h === props.getProperty('MASTER_PIN_HASH');
}

function issueToken_() {
  const t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('tok_' + t, '1', TOKEN_TTL_SEC);
  return t;
}

function isValidToken_(token) {
  if (!token) return false;
  const cache = CacheService.getScriptCache();
  const key = 'tok_' + String(token);
  if (cache.get(key)) { cache.put(key, '1', TOKEN_TTL_SEC); return true; }
  return false;
}

function doGet(e) {
  initAuthProps();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = getConfigMeta(ss);
  const mode = (e && e.parameter && e.parameter.mode) ? String(e.parameter.mode).toLowerCase() : 'full';
  const isAdmin = isValidToken_(e && e.parameter && e.parameter.token);

  // Mode ringan khusus untuk promotion.html / sinkronisasi favicon & OG banner cepat
  if (mode === 'branding') {
    return jsonResponse({
      status: 'ok',
      eventName: meta.eventName,
      venueLocation: (meta.venueList && meta.venueList[0]) || meta.venueLocation,
      city: meta.city,
      dateRange: meta.dateRange,
      regOpen: meta.regOpen,
      maintenanceMode: Boolean(meta.maintenanceMode),
      adminContacts: meta.adminContacts,
      themeConfig: meta.themeConfig,
      brandingConfig: meta.brandingConfig,
      sponsorsList: meta.sponsorsList,
      handbookUrl: meta.handbookUrl,
      promotionUrl: meta.promotionUrl,
      agencyConfig: getAgencyConfig_(PropertiesService.getScriptProperties()),
      ccNotice: getCcNotice_(PropertiesService.getScriptProperties(), isAdmin),
      sponsorDisplayMode: meta.sponsorDisplayMode || 'AUTO',
      sponsorSpeed: Number(meta.sponsorSpeed) || 24
    });
  }

  const sheets = ss.getSheets();
  const sheetClasses = [];
  const participants = {};

  sheets.forEach(sheet => {
    const name = sheet.getName();
    if (!name.startsWith('_') && name.toLowerCase() !== 'sheet1') {
      sheetClasses.push(name);
      const lastRow = sheet.getLastRow();
      const list = [];
      if (lastRow > 1) {
        const numCols = Math.max(sheet.getLastColumn(), 11);
        const rows = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
        rows.forEach(r => {
          if (r[0] || r[3]) {
            list.push({
              id: String(r[0]),
              player1: String(r[1]),
              player2: String(r[2]),
              name: String(r[3]),
              club: String(r[4]),
              pairType: String(r[5] || 'MD'),
              seed: r[6] !== '' && r[6] !== null ? Number(r[6]) : null,
              checkedIn: String(r[7] || '').toUpperCase() === 'HADIR',
              checkInTime: String(r[8] || ''),
              whatsapp: isAdmin ? String(r[9] || '') : '',
              photoData: isAdmin ? String(r[10] || '') : ''
            });
          }
        });
      }
      participants[name] = list;
    }
  });

  let classes = [];
  if (meta.activeClasses && meta.activeClasses.length > 0) {
    classes = meta.activeClasses;
    classes.forEach(cls => {
      if (!participants[cls]) participants[cls] = [];
    });
  } else {
    classes = sheetClasses;
  }

  const courts = [];
  const liveSheet = ss.getSheetByName(LIVE_SHEET);
  if (liveSheet && liveSheet.getLastRow() > 1) {
    const numCols = Math.max(liveSheet.getLastColumn(), 11);
    const cRows = liveSheet.getRange(2, 1, liveSheet.getLastRow() - 1, numCols).getValues();
    cRows.forEach(r => {
      let pendingObj = null;
      if (r[7]) {
        try {
          pendingObj = JSON.parse(String(r[7]));
          if (pendingObj && typeof pendingObj === 'object') {
            pendingObj.oopDate = String(pendingObj.oopDate || '');
            pendingObj.oopTime = String(pendingObj.oopTime || '');
          }
        } catch (err) {}
      }
      courts.push({
        court: r[0],
        status: r[1],
        className: r[2],
        matchNr: r[3],
        team1: r[4],
        team2: r[5],
        score: r[6],
        venue: String(r[8] || ''),
        oopDate: String(r[9] || ''),
        oopTime: String(r[10] || ''),
        pending: pendingObj
      });
    });
  }

  const registrations = [];
  let regSheet = ss.getSheetByName(REG_SHEET);
  if (!regSheet) {
    regSheet = ss.insertSheet(REG_SHEET);
    regSheet.appendRow(['Reg ID', 'Waktu Daftar', 'Kelas', 'Pemain 1', 'Pemain 2', 'Klub / PB', 'Tipe', 'No WhatsApp', 'Status', 'Foto Peserta', 'Bukti Bayar', 'Bukti Bayar (lanjutan 2)', 'Bukti Bayar (lanjutan 3)']);
    regSheet.getRange(1, 1, 1, 13).setFontWeight('bold').setBackground('#ccff00');
  }
  if (isAdmin && regSheet && regSheet.getLastRow() > 1) {
    const numRegCols = Math.max(regSheet.getLastColumn(), 13);
    const rRows = regSheet.getRange(2, 1, regSheet.getLastRow() - 1, numRegCols).getValues();
    rRows.forEach(r => {
      if (r[0]) {
        registrations.push({
          regId: String(r[0]),
          timestamp: String(r[1]),
          className: String(r[2]),
          player1: String(r[3]),
          player2: String(r[4]),
          club: String(r[5]),
          pairType: String(r[6] || 'MD'),
          whatsapp: String(r[7] || ''),
          status: String(r[8] || 'PENDING'),
          photoData: String(r[9] || ''),
          // Bukti bayar hanya dikirim untuk antrean PENDING agar respons tetap ringan
          paymentProofData: String(r[8] || 'PENDING') === 'PENDING' ? (String(r[10] || '') + String(r[11] || '') + String(r[12] || '')) : ''
        });
      }
    });
  }

  const results = [];
  const resSheet = ss.getSheetByName(RESULTS_SHEET);
  if (resSheet && resSheet.getLastRow() > 1) {
    const numResCols = Math.max(resSheet.getLastColumn(), 14);
    const resRows = resSheet.getRange(2, 1, resSheet.getLastRow() - 1, numResCols).getValues();
    resRows.forEach(r => {
      if (r[0]) {
        results.push({
          resultId: String(r[0]),
          finishedAt: String(r[1]),
          className: String(r[2]),
          matchNr: String(r[3]),
          roundLabel: String(r[4]),
          team1: String(r[5]),
          team2: String(r[6]),
          score: String(r[7]),
          winner: String(r[8]),
          winNote: String(r[9] || 'NORMAL'),
          officials: String(r[10] || ''),
          startedTime: String(r[11] || ''),
          finishedTime: String(r[12] || ''),
          durationLabel: String(r[13] || '')
        });
      }
    });
  }

  let brackets = {};
  const bracketSheet = ss.getSheetByName(BRACKET_SHEET);
  if (bracketSheet && bracketSheet.getLastRow() > 1) {
    const bRows = bracketSheet.getRange(2, 1, bracketSheet.getLastRow() - 1, 2).getValues();
    bRows.forEach(r => {
      if (r[0] && r[1]) {
        try { brackets[String(r[0])] = JSON.parse(String(r[1])); } catch (err) {}
      }
    });
  }

  return jsonResponse({
    status: 'ok',
    authenticated: isAdmin,
    eventName: meta.eventName,
    venueLocation: (meta.venueList && meta.venueList[0]) || meta.venueLocation,
    venueList: meta.venueList,
    courtVenues: meta.courtVenues,
    city: meta.city,
    dateRange: meta.dateRange,
    regOpen: meta.regOpen,
    maintenanceMode: Boolean(meta.maintenanceMode),
    paymentInfo: meta.paymentInfo,
    adminContacts: meta.adminContacts,
    themeConfig: meta.themeConfig,
    brandingConfig: meta.brandingConfig,
    sponsorsList: meta.sponsorsList,
    publicTabsConfig: meta.publicTabsConfig,
    announcementText: meta.announcementText,
    waPromoTemplate: meta.waPromoTemplate,
    handbookUrl: meta.handbookUrl,
    promotionUrl: meta.promotionUrl,
    agencyConfig: getAgencyConfig_(PropertiesService.getScriptProperties()),
    ccNotice: getCcNotice_(PropertiesService.getScriptProperties(), isAdmin),
    regFieldsConfig: meta.regFieldsConfig,
    sponsorDisplayMode: meta.sponsorDisplayMode || 'AUTO',
    sponsorSpeed: Number(meta.sponsorSpeed) || 24,
    scoringRule: meta.scoringRule || '21_3SET',
    minRestMinutes: Number(meta.minRestMinutes) || 45,
    refereeName: meta.refereeName || '',
    pdfFooterNote: meta.pdfFooterNote || '',
    classes: classes,
    participants: participants,
    courts: courts,
    registrations: registrations,
    results: results,
    brackets: brackets
  });
}

function doPost(e) {
  initAuthProps();
  let lock = null;
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const props = PropertiesService.getScriptProperties();

    if (ADMIN_ACTIONS.indexOf(action) !== -1 && !isValidToken_(payload.token)) {
      return jsonResponse({ status: 'error', code: 'AUTH_REQUIRED', message: 'Sesi admin tidak valid atau sudah berakhir. Silakan login ulang.' });
    }
    if (ADMIN_ACTIONS.indexOf(action) !== -1 || action === 'submitRegistration') touchWrite_(props, action);

    const noLock = (action === 'verifyAuth') || (action === 'ccCall' && (payload.cmd === 'ping' || payload.cmd === 'stats'));
    if (!noLock) {
      lock = LockService.getScriptLock();
      lock.waitLock(25000);
    }

    if (action === 'ccCall') {
      return jsonResponse(handleCcCall_(props, payload));
    }

    if (action === 'resetWithCode') {
      const cacheR = CacheService.getScriptCache();
      const rfails = Number(cacheR.get('rc_fails') || 0);
      if (rfails >= 5) return jsonResponse({ status: 'error', message: 'Terlalu banyak percobaan kode. Minta kode baru ke SATSET TECH.' });
      const exp = Number(props.getProperty('RESET_CODE_EXP') || 0);
      const stored = props.getProperty('RESET_CODE_HASH');
      const given = String(payload.code || '').trim().toUpperCase();
      if (!stored || !exp || Date.now() > exp || !given || !safeEquals_(hashSecret_(given), stored)) {
        cacheR.put('rc_fails', String(rfails + 1), 900);
        Utilities.sleep(1000);
        return jsonResponse({ status: 'error', message: 'Kode reset salah atau sudah kedaluwarsa.' });
      }
      const nu = String(payload.newUser || '').trim();
      const np = String(payload.newPass || '');
      if (!nu || np.length < 6) return jsonResponse({ status: 'error', message: 'Username wajib diisi dan password minimal 6 karakter.' });
      props.setProperty('ADMIN_USER', nu);
      props.setProperty('ADMIN_PASS_HASH', hashSecret_(np));
      if (payload.newMasterPin && String(payload.newMasterPin).length >= 4) props.setProperty('MASTER_PIN_HASH', hashSecret_(payload.newMasterPin));
      props.deleteProperty('RESET_CODE_HASH');
      props.deleteProperty('RESET_CODE_EXP');
      cacheR.remove('auth_fails');
      cacheR.remove('rc_fails');
      return jsonResponse({ status: 'ok', usingDefaults: isUsingDefaultCredentials_(props) });
    }

    if (action === 'verifyAuth') {
      const cache = CacheService.getScriptCache();
      const fails = Number(cache.get('auth_fails') || 0);
      if (fails >= 30) {
        return jsonResponse({ status: 'error', message: 'Terlalu banyak percobaan login. Coba lagi beberapa menit lagi.' });
      }
      const userOk = String(payload.user || '') === props.getProperty('ADMIN_USER');
      const isValid = userOk && (matchesPassOrPin_(props, payload.pass) || matchesPassOrPin_(props, payload.pin));
      if (!isValid) {
        cache.put('auth_fails', String(fails + 1), 600);
        Utilities.sleep(1200);
        return jsonResponse({ status: 'error', message: 'Kredensial salah' });
      }
      return jsonResponse({ status: 'ok', message: 'Login berhasil', token: issueToken_(), usingDefaults: isUsingDefaultCredentials_(props) });
    }

    if (action === 'updateCredentials') {
      if (!matchesPassOrPin_(props, payload.oldPassOrPin)) {
        return jsonResponse({ status: 'error', message: 'Verifikasi lama gagal' });
      }
      if (payload.newUser) props.setProperty('ADMIN_USER', String(payload.newUser));
      if (payload.newPass) props.setProperty('ADMIN_PASS_HASH', hashSecret_(payload.newPass));
      if (payload.newMasterPin) props.setProperty('MASTER_PIN_HASH', hashSecret_(payload.newMasterPin));
      return jsonResponse({ status: 'ok', usingDefaults: isUsingDefaultCredentials_(props) });
    }

    if (action === 'syncClassParticipants') {
      const className = String(payload.className || 'UMUM').trim();
      const list = payload.participants || [];
      let sheet = ss.getSheetByName(className);
      if (!sheet) { sheet = ss.insertSheet(className); }
      sheet.clear();
      sheet.appendRow(['ID Pasangan', 'Pemain 1', 'Pemain 2', 'Nama Pasangan', 'Klub / PB', 'Tipe', 'Seed', 'Kehadiran', 'Jam Check-In', 'No WhatsApp', 'Foto Peserta']);
      sheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#ccff00');

      if (list.length > 0) {
        const rows = list.map(p => [
          p.id || '', p.player1 || '', p.player2 || '', p.name || '', p.club || '', p.pairType || 'MD', p.seed || '',
          p.checkedIn ? 'HADIR' : 'BELUM', p.checkInTime || '', p.whatsapp || '', p.photoData || ''
        ]);
        sheet.getRange(2, 1, rows.length, 11).setValues(rows);
      }

      const defaultSheet = ss.getSheetByName('Sheet1');
      if (defaultSheet && ss.getSheets().length > 1) {
        try { ss.deleteSheet(defaultSheet); } catch (err) {}
      }

      return jsonResponse({ status: 'ok', className: className, count: list.length });
    }

    if (action === 'syncLiveState') {
      setConfigMeta(ss, {
        eventName: payload.eventName || 'SATSET BADMINTON OPEN 2026',
        venueLocation: (Array.isArray(payload.venueList) && payload.venueList[0]) || payload.venueLocation || 'GOR PLATINUM ARENA MALANG',
        venueList: Array.isArray(payload.venueList) && payload.venueList.length > 0 ? payload.venueList : [payload.venueLocation || 'GOR PLATINUM ARENA MALANG'],
        courtVenues: payload.courtVenues || {},
        city: payload.city || 'MALANG, INA',
        dateRange: payload.dateRange || '08-13 Nov 2026',
        regOpen: payload.regOpen || 'OPEN',
        maintenanceMode: payload.maintenanceMode !== undefined ? Boolean(payload.maintenanceMode) : undefined,
        paymentInfo: payload.paymentInfo !== undefined ? payload.paymentInfo : undefined,
        adminContacts: Array.isArray(payload.adminContacts) ? payload.adminContacts : undefined,
        themeConfig: payload.themeConfig !== undefined ? payload.themeConfig : undefined,
        brandingConfig: payload.brandingConfig !== undefined ? payload.brandingConfig : undefined,
        sponsorsList: Array.isArray(payload.sponsorsList) ? payload.sponsorsList : undefined,
        publicTabsConfig: payload.publicTabsConfig !== undefined ? payload.publicTabsConfig : undefined,
        announcementText: payload.announcementText !== undefined ? payload.announcementText : undefined,
        waPromoTemplate: payload.waPromoTemplate !== undefined ? payload.waPromoTemplate : undefined,
        handbookUrl: payload.handbookUrl !== undefined ? payload.handbookUrl : undefined,
        promotionUrl: payload.promotionUrl !== undefined ? payload.promotionUrl : undefined,
        // agencyConfig sengaja diabaikan: hanya Control Center yang boleh mengubah branding
        regFieldsConfig: payload.regFieldsConfig !== undefined ? payload.regFieldsConfig : undefined,
        sponsorDisplayMode: payload.sponsorDisplayMode !== undefined ? payload.sponsorDisplayMode : undefined,
        sponsorSpeed: payload.sponsorSpeed !== undefined ? Number(payload.sponsorSpeed) : undefined,
        scoringRule: payload.scoringRule !== undefined ? payload.scoringRule : undefined,
        minRestMinutes: payload.minRestMinutes !== undefined ? Number(payload.minRestMinutes) : undefined,
        refereeName: payload.refereeName !== undefined ? payload.refereeName : undefined,
        pdfFooterNote: payload.pdfFooterNote !== undefined ? payload.pdfFooterNote : undefined,
        activeClasses: Array.isArray(payload.activeClasses) ? payload.activeClasses : null
      });

      let liveSheet = ss.getSheetByName(LIVE_SHEET);
      if (!liveSheet) liveSheet = ss.insertSheet(LIVE_SHEET);
      liveSheet.clear();
      liveSheet.appendRow(['Court', 'Status', 'Kelas', 'No Partai', 'Team 1', 'Team 2', 'Skor Live', 'Pending Next Match', 'Lokasi Lapangan', 'Tanggal OOP', 'Jam OOP']);
      liveSheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#0b0f17').setFontColor('#ccff00');

      const courts = payload.courts || [];
      if (courts.length > 0) {
        const cRows = courts.map(c => {
          let pendingSerialized = '';
          if (c.pending && typeof c.pending === 'object') {
            const cleanPending = Object.assign({}, c.pending, {
              oopDate: String(c.pending.oopDate || ''),
              oopTime: String(c.pending.oopTime || '')
            });
            pendingSerialized = JSON.stringify(cleanPending);
          }
          return [
            c.court,
            c.status || 'STANDBY',
            c.className || '-',
            c.matchNr || '-',
            c.team1 || '-',
            c.team2 || '-',
            c.score || '-',
            pendingSerialized,
            c.venue || '',
            String(c.oopDate || ''),
            String(c.oopTime || '')
          ];
        });
        liveSheet.getRange(2, 1, cRows.length, 11).setValues(cRows);
      }

      if (Array.isArray(payload.results)) {
        let resSheet = ss.getSheetByName(RESULTS_SHEET);
        if (!resSheet) resSheet = ss.insertSheet(RESULTS_SHEET);
        resSheet.clear();
        resSheet.appendRow(['Result ID', 'Waktu Selesai', 'Kelas', 'No Partai', 'Babak', 'Team 1', 'Team 2', 'Skor', 'Pemenang', 'Keterangan', 'Perangkat Pertandingan', 'Mulai', 'Selesai', 'Durasi']);
        resSheet.getRange(1, 1, 1, 14).setFontWeight('bold').setBackground('#0b0f17').setFontColor('#ccff00');
        if (payload.results.length > 0) {
          const rRows = payload.results.map(r => [
            r.resultId || '', r.finishedAt || '', r.className || '', r.matchNr || '', r.roundLabel || '',
            r.team1 || '', r.team2 || '', r.score || '', r.winner || '', r.winNote || 'NORMAL', r.officials || '',
            r.startedTime || '', r.finishedTime || '', r.durationLabel || ''
          ]);
          resSheet.getRange(2, 1, rRows.length, 14).setValues(rRows);
        }
      }

      if (payload.brackets && typeof payload.brackets === 'object') {
        let bSheet = ss.getSheetByName(BRACKET_SHEET);
        if (!bSheet) bSheet = ss.insertSheet(BRACKET_SHEET);
        bSheet.clear();
        bSheet.appendRow(['Class', 'BracketJSON']);
        const bEntries = Object.keys(payload.brackets).map(k => [k, JSON.stringify(payload.brackets[k])]);
        if (bEntries.length > 0) {
          bSheet.getRange(2, 1, bEntries.length, 2).setValues(bEntries);
        }
      }

      return jsonResponse({ status: 'ok' });
    }

    if (action === 'submitRegistration') {
      const meta = getConfigMeta(ss);
      if (meta.regOpen === 'CLOSED') {
        return jsonResponse({ status: 'error', message: 'Maaf, pendaftaran online sudah ditutup oleh panitia.' });
      }
      const clsName = String(payload.className || 'UMUM').trim();
      const p1 = String(payload.player1 || '').trim();
      const p2 = String(payload.player2 || '').trim();
      if (!p1) return jsonResponse({ status: 'error', message: 'Nama pemain wajib diisi.' });
      const photo = String(payload.photoData || '');
      const proof = String(payload.paymentProofData || '');
      if (photo.length > 49000) return jsonResponse({ status: 'error', message: 'Ukuran foto peserta terlalu besar.' });
      if (proof.length > CHUNK_SIZE * PROOF_COLS) return jsonResponse({ status: 'error', message: 'Ukuran bukti pembayaran terlalu besar. Gunakan foto yang lebih kecil.' });

      let regSheet = ss.getSheetByName(REG_SHEET);
      if (!regSheet) {
        regSheet = ss.insertSheet(REG_SHEET);
        regSheet.appendRow(['Reg ID', 'Waktu Daftar', 'Kelas', 'Pemain 1', 'Pemain 2', 'Klub / PB', 'Tipe', 'No WhatsApp', 'Status', 'Foto Peserta', 'Bukti Bayar', 'Bukti Bayar (lanjutan 2)', 'Bukti Bayar (lanjutan 3)']);
        regSheet.getRange(1, 1, 1, 13).setFontWeight('bold').setBackground('#ccff00');
      } else if (regSheet.getLastColumn() < 13 || !regSheet.getRange(1, 11).getValue()) {
        regSheet.getRange(1, 11, 1, 3).setValues([['Bukti Bayar', 'Bukti Bayar (lanjutan 2)', 'Bukti Bayar (lanjutan 3)']]).setFontWeight('bold').setBackground('#ccff00');
      }

      // Cegah pendaftaran ganda (kelas + pasangan yang sama, selain yang sudah ditolak)
      const norm = function (v) { return String(v || '').toLowerCase().replace(/\s+/g, ' ').trim(); };
      const pairKey = [norm(p1), norm(p2)].filter(Boolean).sort().join('|');
      if (regSheet.getLastRow() > 1) {
        const existing = regSheet.getRange(2, 1, regSheet.getLastRow() - 1, 9).getValues();
        for (let i = 0; i < existing.length; i++) {
          const row = existing[i];
          if (!row[0] || String(row[8]) === 'REJECTED') continue;
          if (norm(row[2]) !== norm(clsName)) continue;
          const key = [norm(row[3]), norm(row[4])].filter(Boolean).sort().join('|');
          if (key === pairKey) {
            return jsonResponse({ status: 'error', message: 'Pasangan ini sudah terdaftar atau sedang menunggu persetujuan pada kelas tersebut.' });
          }
        }
      }

      const regId = 'REG-' + new Date().getTime().toString().slice(-7);
      const nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
      const proofChunks = [];
      for (let c = 0; c < PROOF_COLS; c++) proofChunks.push(proof.substr(c * CHUNK_SIZE, CHUNK_SIZE));
      regSheet.appendRow([
        regId,
        nowStr,
        clsName,
        p1,
        p2,
        String(payload.club || 'UMUM').trim().toUpperCase(),
        String(payload.pairType || 'MD').trim(),
        String(payload.whatsapp || '').trim(),
        'PENDING',
        photo
      ].concat(proofChunks));
      return jsonResponse({ status: 'ok', regId: regId });
    }

    if (action === 'resetAllTournamentData') {
      const sheets = ss.getSheets();
      sheets.forEach(sh => {
        const sName = sh.getName();
        if (sName === LIVE_SHEET || sName === RESULTS_SHEET || sName === BRACKET_SHEET || sName === REG_SHEET) {
          if (sh.getLastRow() > 1) {
            sh.deleteRows(2, sh.getLastRow() - 1);
          }
        } else if (!sName.startsWith('_')) {
          if (ss.getSheets().length > 1) {
            try { ss.deleteSheet(sh); } catch (err) {}
          } else {
            sh.clear();
          }
        }
      });
      return jsonResponse({ status: 'ok', message: 'Semua data turnamen berhasil direset bersih.' });
    }

    if (action === 'archiveClassSheet') {
      const className = String(payload.className || '').trim();
      if (className) {
        const sheet = ss.getSheetByName(className);
        if (sheet) {
          const stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmm');
          const archiveName = '_ARSIP_' + className + '_' + stamp;
          sheet.setName(archiveName);
        }
      }
      return jsonResponse({ status: 'ok', archived: className });
    }

    if (action === 'updateRegistrationStatus') {
      const regSheet = ss.getSheetByName(REG_SHEET);
      if (regSheet && regSheet.getLastRow() > 1) {
        const lastRow = regSheet.getLastRow();
        const ids = regSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]) === String(payload.regId)) {
            regSheet.getRange(i + 2, 9).setValue(payload.status || 'APPROVED');
            break;
          }
        }
      }
      return jsonResponse({ status: 'ok' });
    }

    return jsonResponse({ status: 'error', message: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (x) {} }
  }
}

function getConfigMeta(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET);
  const meta = {
    eventName: 'SATSET BADMINTON OPEN 2026',
    venueLocation: 'GOR PLATINUM ARENA MALANG',
    venueList: ['GOR PLATINUM ARENA MALANG'],
    city: 'MALANG, INA',
    dateRange: 'Min, 08 - Jum, 13 Nov 2026',
    regOpen: 'OPEN',
    maintenanceMode: false,
    paymentInfo: '',
    adminContacts: [],
    activeClasses: [],
    courtVenues: {},
    themeConfig: null,
    brandingConfig: null,
    sponsorsList: [],
    publicTabsConfig: null,
    announcementText: '',
    waPromoTemplate: '',
    handbookUrl: '',
    promotionUrl: '',
    agencyConfig: null,
    regFieldsConfig: null,
    sponsorDisplayMode: 'AUTO',
    sponsorSpeed: 24,
    scoringRule: '21_3SET',
    minRestMinutes: 45,
    refereeName: '',
    pdfFooterNote: ''
  };

  if (sheet && sheet.getLastRow() > 1) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
    rows.forEach(r => {
      if (r[0] === 'eventName') meta.eventName = r[1];
      if (r[0] === 'venueLocation') meta.venueLocation = r[1];
      if (r[0] === 'venueList' && r[1]) {
        try { meta.venueList = JSON.parse(r[1]); } catch (e) {}
      }
      if (r[0] === 'city') meta.city = r[1];
      if (r[0] === 'dateRange') meta.dateRange = r[1];
      if (r[0] === 'regOpen') meta.regOpen = r[1];
      if (r[0] === 'maintenanceMode') meta.maintenanceMode = (r[1] === true || String(r[1]).toUpperCase() === 'TRUE');
      if (r[0] === 'paymentInfo') meta.paymentInfo = r[1];
      if (r[0] === 'adminContacts' && r[1]) { try { meta.adminContacts = JSON.parse(r[1]); } catch (e) {} }
      if (r[0] === 'themeConfig' && r[1]) { try { meta.themeConfig = JSON.parse(r[1]); } catch (e) {} }
      if (r[0] === 'brandingConfig' && r[1] && r[1] !== ('STORED_IN_' + BRANDING_SHEET)) {
        try { meta.brandingConfig = JSON.parse(r[1]); } catch (e) {}
      }
      if (r[0] === 'sponsorsList' && r[1] && r[1] !== ('STORED_IN_' + SPONSORS_SHEET)) {
        try { meta.sponsorsList = JSON.parse(r[1]); } catch (e) {}
      }
      if (r[0] === 'publicTabsConfig' && r[1]) { try { meta.publicTabsConfig = JSON.parse(r[1]); } catch (e) {} }
      if (r[0] === 'announcementText') meta.announcementText = String(r[1] || '');
      if (r[0] === 'waPromoTemplate') meta.waPromoTemplate = String(r[1] || '');
      if (r[0] === 'handbookUrl') meta.handbookUrl = String(r[1] || '');
      if (r[0] === 'promotionUrl') meta.promotionUrl = String(r[1] || '');
      if (r[0] === 'agencyConfig' && r[1]) { try { meta.agencyConfig = JSON.parse(r[1]); } catch (e) {} }
      if (r[0] === 'regFieldsConfig' && r[1]) { try { meta.regFieldsConfig = JSON.parse(r[1]); } catch (e) {} }
      if (r[0] === 'sponsorDisplayMode' && r[1]) meta.sponsorDisplayMode = String(r[1]);
      if (r[0] === 'sponsorSpeed' && r[1] !== '') meta.sponsorSpeed = Number(r[1]) || 24;
      if (r[0] === 'scoringRule' && r[1]) meta.scoringRule = String(r[1]);
      if (r[0] === 'minRestMinutes' && r[1] !== '') meta.minRestMinutes = Number(r[1]) || 45;
      if (r[0] === 'refereeName') meta.refereeName = String(r[1] || '');
      if (r[0] === 'pdfFooterNote') meta.pdfFooterNote = String(r[1] || '');
      if (r[0] === 'courtVenues' && r[1]) {
        try { meta.courtVenues = JSON.parse(r[1]); } catch (e) {}
      }
      if (r[0] === 'activeClasses' && r[1]) {
        try { meta.activeClasses = JSON.parse(r[1]); } catch (e) {}
      }
    });
  }

  // Load dedicated _BRANDING sheet with multi-row chunk reconstruction (supports large icon.png, og-banner.png, logoData, watermarkData)
  const brSheet = ss.getSheetByName(BRANDING_SHEET);
  if (brSheet && brSheet.getLastRow() > 1) {
    const brRows = brSheet.getRange(2, 1, brSheet.getLastRow() - 1, 2).getValues();
    const loadedBranding = meta.brandingConfig && typeof meta.brandingConfig === 'object' ? Object.assign({}, meta.brandingConfig) : {};
    const chunkedMap = {};

    brRows.forEach(br => {
      const k = String(br[0] || '');
      const v = br[1];
      if (!k) return;

      const partMatch = k.match(/^(.+)__part(\d+)$/);
      if (partMatch) {
        const baseKey = partMatch[1];
        const partIdx = Number(partMatch[2]);
        if (!chunkedMap[baseKey]) chunkedMap[baseKey] = [];
        chunkedMap[baseKey][partIdx] = String(v || '');
        return;
      }

      if (typeof v === 'string' && (v.startsWith('{') || v.startsWith('[') || v === 'true' || v === 'false' || v === 'null')) {
        try { loadedBranding[k] = JSON.parse(v); } catch (e) { loadedBranding[k] = v; }
      } else {
        loadedBranding[k] = v;
      }
    });

    Object.keys(chunkedMap).forEach(baseKey => {
      const fullStr = chunkedMap[baseKey].join('');
      if (fullStr.startsWith('{') || fullStr.startsWith('[') || fullStr === 'true' || fullStr === 'false' || fullStr === 'null') {
        try { loadedBranding[baseKey] = JSON.parse(fullStr); } catch (e) { loadedBranding[baseKey] = fullStr; }
      } else {
        loadedBranding[baseKey] = fullStr;
      }
    });

    meta.brandingConfig = loadedBranding;
  }

  // Load dedicated _SPONSORS sheet with multi-row chunk reconstruction for large sponsor logos
  const spSheet = ss.getSheetByName(SPONSORS_SHEET);
  if (spSheet && spSheet.getLastRow() > 1) {
    const spRows = spSheet.getRange(2, 1, spSheet.getLastRow() - 1, 4).getValues();
    const sponsorMap = {};
    const sponsorOrder = [];

    spRows.forEach(sr => {
      const idOrIdx = String(sr[0] || '');
      const name = String(sr[1] || '');
      const tier = String(sr[2] || '');
      const logoPart = String(sr[3] || '');
      if (!logoPart && !name) return;

      const partMatch = idOrIdx.match(/^(.+)__part(\d+)$/);
      if (partMatch) {
        const baseId = partMatch[1];
        const partIdx = Number(partMatch[2]);
        if (!sponsorMap[baseId]) {
          sponsorMap[baseId] = { name: name, tier: tier, parts: [] };
          sponsorOrder.push(baseId);
        }
        sponsorMap[baseId].parts[partIdx] = logoPart;
      } else {
        const key = idOrIdx || ('row_' + sponsorOrder.length);
        sponsorMap[key] = { name: name, tier: tier, parts: [logoPart] };
        sponsorOrder.push(key);
      }
    });

    const loadedSponsors = [];
    sponsorOrder.forEach(key => {
      const item = sponsorMap[key];
      const fullLogo = item.parts.join('');
      if (fullLogo) {
        loadedSponsors.push({
          name: item.name,
          tier: item.tier,
          logoData: fullLogo
        });
      }
    });
    meta.sponsorsList = loadedSponsors;
  }

  return meta;
}

function setConfigMeta(ss, meta) {
  const existing = getConfigMeta(ss);
  const classesToSave = (meta.activeClasses && meta.activeClasses.length > 0) ? meta.activeClasses : existing.activeClasses;
  const venuesToSave = (meta.courtVenues && typeof meta.courtVenues === 'object') ? meta.courtVenues : existing.courtVenues;
  const venueListToSave = (Array.isArray(meta.venueList) && meta.venueList.length > 0) ? meta.venueList : existing.venueList;

  let sheet = ss.getSheetByName(CONFIG_SHEET);
  if (!sheet) sheet = ss.insertSheet(CONFIG_SHEET);
  sheet.clear();
  sheet.appendRow(['Key', 'Value']);
  sheet.appendRow(['eventName', meta.eventName]);
  sheet.appendRow(['venueLocation', (venueListToSave && venueListToSave[0]) || meta.venueLocation || 'GOR PLATINUM ARENA MALANG']);
  sheet.appendRow(['venueList', JSON.stringify(venueListToSave || ['GOR PLATINUM ARENA MALANG'])]);
  sheet.appendRow(['courtVenues', JSON.stringify(venuesToSave || {})]);
  sheet.appendRow(['city', meta.city]);
  sheet.appendRow(['dateRange', meta.dateRange]);
  sheet.appendRow(['regOpen', meta.regOpen || 'OPEN']);
  sheet.appendRow(['maintenanceMode', meta.maintenanceMode !== undefined ? Boolean(meta.maintenanceMode) : Boolean(existing.maintenanceMode)]);
  sheet.appendRow(['paymentInfo', meta.paymentInfo || '']);
  sheet.appendRow(['adminContacts', JSON.stringify(meta.adminContacts || existing.adminContacts || [])]);
  sheet.appendRow(['themeConfig', JSON.stringify(meta.themeConfig !== undefined ? meta.themeConfig : (existing.themeConfig || null))]);

  // Save brandingConfig per-key into dedicated _BRANDING sheet with automatic chunking (>48k chars split across rows)
  const brandingToSave = meta.brandingConfig !== undefined ? meta.brandingConfig : (existing.brandingConfig || null);
  let brSheet = ss.getSheetByName(BRANDING_SHEET);
  if (!brSheet) brSheet = ss.insertSheet(BRANDING_SHEET);
  brSheet.clear();
  brSheet.appendRow(['BrandingKey', 'BrandingValue']);
  brSheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#0b0f17').setFontColor('#ccff00');

  if (brandingToSave && typeof brandingToSave === 'object') {
    const brKeys = Object.keys(brandingToSave);
    const brRows = [];
    brKeys.forEach(k => {
      const val = brandingToSave[k];
      const serialized = (val !== null && typeof val === 'object') ? JSON.stringify(val) : (val === undefined ? '' : val);
      if (typeof serialized === 'string' && serialized.length > CHUNK_SIZE) {
        let partIdx = 0;
        for (let offset = 0; offset < serialized.length; offset += CHUNK_SIZE) {
          brRows.push([k + '__part' + partIdx, serialized.slice(offset, offset + CHUNK_SIZE)]);
          partIdx++;
        }
      } else {
        brRows.push([k, serialized]);
      }
    });
    if (brRows.length > 0) {
      brSheet.getRange(2, 1, brRows.length, 2).setValues(brRows);
    }
  }
  sheet.appendRow(['brandingConfig', 'STORED_IN_' + BRANDING_SHEET]);

  // Save sponsorsList into dedicated _SPONSORS sheet with automatic chunking for large sponsor logos
  const sponsorsToSave = meta.sponsorsList !== undefined ? meta.sponsorsList : (existing.sponsorsList || []);
  let spSheet = ss.getSheetByName(SPONSORS_SHEET);
  if (!spSheet) spSheet = ss.insertSheet(SPONSORS_SHEET);
  spSheet.clear();
  spSheet.appendRow(['No', 'Nama Sponsor', 'Kategori / Tier', 'Logo Data']);
  spSheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#0b0f17').setFontColor('#ccff00');

  if (Array.isArray(sponsorsToSave) && sponsorsToSave.length > 0) {
    const spRows = [];
    sponsorsToSave.forEach((sp, i) => {
      const spName = String(sp.name || '');
      const spTier = String(sp.tier || '');
      const spLogo = String(sp.logoData || '');
      const baseId = String(i + 1);
      if (spLogo.length > CHUNK_SIZE) {
        let partIdx = 0;
        for (let offset = 0; offset < spLogo.length; offset += CHUNK_SIZE) {
          spRows.push([baseId + '__part' + partIdx, spName, spTier, spLogo.slice(offset, offset + CHUNK_SIZE)]);
          partIdx++;
        }
      } else {
        spRows.push([baseId, spName, spTier, spLogo]);
      }
    });
    if (spRows.length > 0) {
      spSheet.getRange(2, 1, spRows.length, 4).setValues(spRows);
    }
  }
  sheet.appendRow(['sponsorsList', 'STORED_IN_' + SPONSORS_SHEET]);

  sheet.appendRow(['publicTabsConfig', JSON.stringify(meta.publicTabsConfig !== undefined ? meta.publicTabsConfig : (existing.publicTabsConfig || null))]);
  sheet.appendRow(['announcementText', meta.announcementText !== undefined ? meta.announcementText : (existing.announcementText || '')]);
  sheet.appendRow(['waPromoTemplate', meta.waPromoTemplate !== undefined ? meta.waPromoTemplate : (existing.waPromoTemplate || '')]);
  sheet.appendRow(['handbookUrl', meta.handbookUrl !== undefined ? meta.handbookUrl : (existing.handbookUrl || '')]);
  sheet.appendRow(['promotionUrl', meta.promotionUrl !== undefined ? meta.promotionUrl : (existing.promotionUrl || '')]);
  sheet.appendRow(['agencyConfig', JSON.stringify(meta.agencyConfig !== undefined ? meta.agencyConfig : (existing.agencyConfig || null))]);
  sheet.appendRow(['regFieldsConfig', JSON.stringify(meta.regFieldsConfig !== undefined ? meta.regFieldsConfig : (existing.regFieldsConfig || null))]);
  sheet.appendRow(['sponsorDisplayMode', meta.sponsorDisplayMode !== undefined ? meta.sponsorDisplayMode : (existing.sponsorDisplayMode || 'AUTO')]);
  sheet.appendRow(['sponsorSpeed', meta.sponsorSpeed !== undefined ? Number(meta.sponsorSpeed) : (Number(existing.sponsorSpeed) || 24)]);
  sheet.appendRow(['scoringRule', meta.scoringRule !== undefined ? meta.scoringRule : (existing.scoringRule || '21_3SET')]);
  sheet.appendRow(['minRestMinutes', meta.minRestMinutes !== undefined ? Number(meta.minRestMinutes) : (Number(existing.minRestMinutes) || 45)]);
  sheet.appendRow(['refereeName', meta.refereeName !== undefined ? meta.refereeName : (existing.refereeName || '')]);
  sheet.appendRow(['pdfFooterNote', meta.pdfFooterNote !== undefined ? meta.pdfFooterNote : (existing.pdfFooterNote || '')]);
  sheet.appendRow(['activeClasses', JSON.stringify(classesToSave || [])]);
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}