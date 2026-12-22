/**
 * KKKT Dashboard - Google Apps Script Backend (Protected)
 * ========================================================
 * Cara Pasang / Kemaskini:
 * 1. Buka Google Sheets anda > Extensions > Apps Script.
 * 2. Padam semua kod sedia ada, tampal keseluruhan kod ini, klik Save.
 * 3. (Disyorkan) Pergi ke Project Settings > Script Properties dan tambah:
 *      - ADMIN_PASS : kata laluan admin yang kuat (cth: UpliKKKT#2027)
 *      - KP_PIN     : PIN Pengurusan / Ketua Program (cth: KP#8842)
 *    Jika belum ditetapkan, nilai lalai sementara ialah admin123 / KP2027 —
 *    SILA TUKAR SEGERA melalui Script Properties atau panel Admin!
 * 4. Untuk kemaskini tanpa tukar URL:
 *      Deploy > Manage deployments > Edit (ikon pensel) > Version: New version > Deploy.
 *    Untuk pemasangan baharu:
 *      Deploy > New Deployment > Web app (Execute as: Me | Who has access: Anyone).
 *
 * Sheet yang disokong (auto-detect):
 * - MASTER atau "Pemantauan LI" (data pelajar LI Aktif)
 * - MONITORING (status pemantauan LI Aktif)
 * - NOTICES (hebahan / pemakluman)
 * - data_sem3 atau "data_sem 3" (data Pra-LI Sem 3; No.KP tidak pernah dihantar)
 */

var SPREADSHEET_ID  = SpreadsheetApp.getActiveSpreadsheet().getId();
var MON_SHEET_NAME  = 'MONITORING';
var NOT_SHEET_NAME  = 'NOTICES';
var SEM3_SHEET_NAME = 'data_sem3';
var TOKEN_TTL_SEC   = 21600; // 6 jam (had maksimum CacheService)

/* ═══════════════════════════════════════════════
   KONFIGURASI RAHSIA & SESI (PropertiesService + CacheService)
   ═══════════════════════════════════════════════ */
function setupDefaultProperties() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PASS')) props.setProperty('ADMIN_PASS', 'admin123');
  if (!props.getProperty('KP_PIN'))     props.setProperty('KP_PIN', 'KP2027');
}

function getAdminPassword() {
  return PropertiesService.getScriptProperties().getProperty('ADMIN_PASS') || 'admin123';
}

function getKpPin() {
  return PropertiesService.getScriptProperties().getProperty('KP_PIN') || 'KP2027';
}

function safeEqual(a, b) {
  var sa = String(a || '');
  var sb = String(b || '');
  var len = Math.max(sa.length, sb.length);
  var diff = sa.length ^ sb.length;
  for (var i = 0; i < len; i++) {
    diff |= (sa.charCodeAt(i) || 0) ^ (sb.charCodeAt(i) || 0);
  }
  return diff === 0;
}

function createSessionToken(role, user) {
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var session = { role: role, user: String(user || role) };
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify(session), TOKEN_TTL_SEC);
  return token;
}

function getSession(token) {
  if (!token) return null;
  var raw = CacheService.getScriptCache().get('tok_' + String(token));
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (err) { return null; }
}

function revokeSession(token) {
  if (!token) return;
  CacheService.getScriptCache().remove('tok_' + String(token));
}

function requireAdmin(token) {
  var session = getSession(token);
  if (!session || session.role !== 'admin') return null;
  return session;
}

function buildPayload(ss, includePrivate) {
  var students   = getMasterData(ss, includePrivate);
  var monitoring = getMonitoringData(ss, includePrivate);
  var notices    = getNoticesData(ss);
  var sem3       = getSem3Data(ss, includePrivate);
  return {
    ok             : true,
    scope          : includePrivate ? 'full' : 'public',
    students       : students,
    monitoring     : monitoring,
    notices        : notices,
    sem3Students   : sem3.students,
    sem3Monitoring : sem3.map
  };
}

/* ═══════════════════════════════════════════════
   GET - data awam (tanpa maklumat peribadi sensitif)
   ═══════════════════════════════════════════════ */
function doGet(e) {
  try {
    var ss     = SpreadsheetApp.openById(SPREADSHEET_ID);
    var params = (e && e.parameter) ? e.parameter : {};
    var action = params.action || 'public';

    if (action === 'notices') {
      return jsonResponse({ ok: true, data: getNoticesData(ss) });
    }

    var session = getSession(params.token);
    var includePrivate = !!session;

    if (action === 'monitoring') {
      return jsonResponse({ ok: true, data: getMonitoringData(ss, includePrivate) });
    }

    return jsonResponse(buildPayload(ss, includePrivate));
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

/* ═══════════════════════════════════════════════
   POST - log masuk, baca penuh (auth), & kemaskini admin (auth)
   ═══════════════════════════════════════════════ */
function doPost(e) {
  try {
    var payload = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    var ss      = SpreadsheetApp.openById(SPREADSHEET_ID);
    var type    = payload.type || 'monitoring_update';

    // ── Log masuk Pengurusan / Ketua Program (PIN) ──
    if (type === 'login_kp') {
      if (!safeEqual(String(payload.pin || '').trim(), getKpPin())) {
        return jsonResponse({ ok: false, error: 'PIN tidak tepat.' });
      }
      var kpToken = createSessionToken('kp', 'Pengurusan / KP');
      var kpData  = buildPayload(ss, true);
      kpData.token = kpToken;
      kpData.role  = 'kp';
      return jsonResponse(kpData);
    }

    // ── Log masuk Admin / Pensyarah / PHLIP / PPIA ──
    if (type === 'login_admin') {
      var user = String(payload.user || '').trim();
      var pass = String(payload.pass || '');
      if (!user || !safeEqual(pass, getAdminPassword())) {
        return jsonResponse({ ok: false, error: 'Nama pengguna atau kata laluan tidak tepat.' });
      }
      var admToken = createSessionToken('admin', user);
      var admData  = buildPayload(ss, true);
      admData.token = admToken;
      admData.role  = 'admin';
      admData.user  = user;
      return jsonResponse(admData);
    }

    // ── Log keluar ──
    if (type === 'logout') {
      revokeSession(payload.token);
      return jsonResponse({ ok: true });
    }

    // ── Muat data penuh bagi sesi aktif (token dihantar dalam body POST) ──
    if (type === 'get_all') {
      var s = getSession(payload.token);
      if (!s) {
        return jsonResponse({ ok: false, authError: true, error: 'Sesi tamat atau tidak sah. Sila log masuk semula.' });
      }
      var fullData = buildPayload(ss, true);
      fullData.role = s.role;
      fullData.user = s.user;
      return jsonResponse(fullData);
    }

    // ── Semua tindakan tulis di bawah WAJIB sesi ADMIN sah ──
    var adminSession = requireAdmin(payload.token);
    if (!adminSession) {
      return jsonResponse({ ok: false, authError: true, error: 'Sesi admin tamat atau tidak sah. Sila log masuk semula.' });
    }

    if (type === 'notice_add')        return handleNoticeAdd(ss, payload);
    if (type === 'notice_delete')     return handleNoticeDelete(ss, payload);
    if (type === 'sem3_update')       return handleSem3Update(ss, payload);
    if (type === 'change_admin_pass') return handleChangeAdminPass(payload);
    if (type === 'change_kp_pin')     return handleChangeKpPin(payload);

    // Default: kemaskini monitoring LI Aktif
    var noPend     = String(payload.noPend || '').trim();
    var monitoring = payload.monitoring;
    if (!noPend || !monitoring) {
      return jsonResponse({ ok: false, error: 'Parameter tidak lengkap.' });
    }

    var mon    = getOrCreateMonSheet(ss);
    var data   = mon.getDataRange().getValues();
    var rowIdx = -1;

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === noPend) {
        rowIdx = i + 1;
        break;
      }
    }

    var now    = new Date().toLocaleString('ms-MY', { timeZone: 'Asia/Kuala_Lumpur' });
    var newRow = [
      noPend,
      String(monitoring.kad          || ''),
      String(monitoring.pantau1      || ''),
      String(monitoring.pantau2      || ''),
      String(monitoring.pantauPP     || ''),
      String(monitoring.pemantauNama || ''),
      String(monitoring.pantau4      || ''),
      String(monitoring.bukuLog      || ''),
      String(monitoring.d1           || ''),
      String(monitoring.d2           || ''),
      adminSession.user || 'Admin',
      now
    ];

    if (rowIdx > 0) {
      mon.getRange(rowIdx, 1, 1, newRow.length).setValues([newRow]);
    } else {
      mon.appendRow(newRow);
    }

    updatePemantauanLIRow(ss, noPend, monitoring);
    SpreadsheetApp.flush();
    return jsonResponse({ ok: true, message: 'Monitoring dikemaskini.', kemaskiniOleh: adminSession.user, tarikhKemaskini: now });

  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function handleChangeAdminPass(payload) {
  var newPass = String(payload.newPass || '');
  if (newPass.length < 6) {
    return jsonResponse({ ok: false, error: 'Kata laluan mestilah sekurang-kurangnya 6 aksara.' });
  }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASS', newPass);
  return jsonResponse({ ok: true, message: 'Kata laluan admin berjaya dikemaskini.' });
}

function handleChangeKpPin(payload) {
  var newPin = String(payload.newPin || '').trim();
  if (newPin.length < 4) {
    return jsonResponse({ ok: false, error: 'PIN mestilah sekurang-kurangnya 4 aksara.' });
  }
  PropertiesService.getScriptProperties().setProperty('KP_PIN', newPin);
  return jsonResponse({ ok: true, message: 'PIN Pengurusan / KP berjaya dikemaskini.' });
}

// Tambah notis baru ke sheet NOTICES
function handleNoticeAdd(ss, payload) {
  var title = String(payload.title || '').trim();
  if (!title) return jsonResponse({ ok: false, error: 'Tajuk hebahan wajib diisi.' });
  var sheet = getOrCreateNoticesSheet(ss);
  var now   = new Date().toLocaleString('ms-MY', { timeZone: 'Asia/Kuala_Lumpur' });
  sheet.appendRow([
    String(payload.id   || Date.now()),
    String(payload.cat  || 'MAKLUMAN').trim(),
    title,
    String(payload.date || '').trim(),
    String(payload.desc || '').trim(),
    now
  ]);
  SpreadsheetApp.flush();
  return jsonResponse({ ok: true, message: 'Notis ditambah.' });
}

// Padam notis dari sheet NOTICES
function handleNoticeDelete(ss, payload) {
  var target = String(payload.id || '').trim();
  if (!target) return jsonResponse({ ok: false, error: 'ID notis tidak sah.' });
  var sheet  = ss.getSheetByName(NOT_SHEET_NAME);
  if (!sheet) return jsonResponse({ ok: true, message: 'Tiada notis.' });
  var rows   = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === target) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return jsonResponse({ ok: true, message: 'Notis dipadam.' });
    }
  }
  return jsonResponse({ ok: false, error: 'Notis tidak dijumpai.' });
}

// Baca semua notis dari sheet NOTICES
function getNoticesData(ss) {
  var sheet = ss.getSheetByName(NOT_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var rows    = sheet.getDataRange().getValues();
  var notices = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    notices.push({
      id   : String(r[0]),
      cat  : String(r[1] || 'MAKLUMAN'),
      title: String(r[2] || ''),
      date : String(r[3] || ''),
      desc : String(r[4] || '')
    });
  }
  return notices;
}

// Dapatkan atau cipta sheet NOTICES
function getOrCreateNoticesSheet(ss) {
  var sheet = ss.getSheetByName(NOT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(NOT_SHEET_NAME);
    sheet.appendRow(['id','cat','title','date','desc','tarikhCipta']);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#1e3a5f').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Baca data pelajar - sokong FORMAT A (Pemantauan LI) dan FORMAT B (MASTER)
// includePrivate = false => buang telefon, e-mel & alamat penuh untuk paparan awam
function getMasterData(ss, includePrivate) {
  var masterSheet    = ss.getSheetByName('MASTER');
  var liSheet        = ss.getSheetByName('Pemantauan LI');
  var sheet          = masterSheet || liSheet || ss.getSheets()[0];
  var sheetName      = sheet.getName();
  var rows           = sheet.getDataRange().getValues();
  var isPemantauanLI = (sheetName === 'Pemantauan LI');
  var students       = [];

  var hdrIdx = -1;
  for (var h = 0; h < rows.length; h++) {
    if (String(rows[h][0]).trim().toLowerCase() === 'bil') { hdrIdx = h; break; }
  }
  if (hdrIdx < 0) hdrIdx = 0;

  for (var i = hdrIdx + 1; i < rows.length; i++) {
    var r = rows[i];

    if (isPemantauanLI) {
      // FORMAT A: Bil(0) Nama(1) NoPend(2) Program(3) Tel(4) Penyelia(5)
      //           Syarikat(6) Negeri(7) Kategori(8)
      if (!r[1]) continue;
      students.push({
        bil           : r[0],
        sesi          : '',
        nama          : String(r[1]).trim(),
        institusi     : '',
        noPend        : String(r[2]).trim(),
        program       : String(r[3]).trim(),
        telPelajar    : includePrivate ? String(r[4] || '') : '',
        namaPenyelia  : String(r[5] || ''),
        emelPenyelia  : '',
        namaSyarikat  : String(r[6] || ''),
        alamatSyarikat: '',
        negeri        : String(r[7] || '').trim(),
        telSyarikat   : '',
        kategori      : String(r[8] || '').trim(),
        bidang        : ''
      });
    } else {
      // FORMAT B: Bil(0) Sesi(1) Nama(2) Institusi(3) NoPend(4) Program(5)
      //           Tel(6) Penyelia(7) Emel(8) Syarikat(9) Alamat(10)
      //           Negeri(11) TelSyarikat(12) Kategori(13) Bidang(14)
      if (!r[2]) continue;
      students.push({
        bil           : r[0],
        sesi          : r[1],
        nama          : String(r[2]).trim(),
        institusi     : r[3],
        noPend        : String(r[4]).trim(),
        program       : String(r[5]).trim(),
        telPelajar    : includePrivate ? String(r[6]  || '') : '',
        namaPenyelia  : String(r[7] || ''),
        emelPenyelia  : includePrivate ? String(r[8]  || '') : '',
        namaSyarikat  : String(r[9] || ''),
        alamatSyarikat: includePrivate ? String(r[10] || '') : '',
        negeri        : String(r[11] || '').trim(),
        telSyarikat   : includePrivate ? String(r[12] || '') : '',
        kategori      : String(r[13] || '').trim(),
        bidang        : String(r[14] || '')
      });
    }
  }
  return students;
}

// Baca monitoring - keutamaan: sheet MONITORING > kolum J-R dalam Pemantauan LI
function getMonitoringData(ss, includePrivate) {
  var monSheet = ss.getSheetByName(MON_SHEET_NAME);
  if (monSheet && monSheet.getLastRow() > 1) {
    var rows   = monSheet.getDataRange().getValues();
    var result = {};
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r[0]) continue;
      result[String(r[0]).trim()] = {
        kad             : String(r[1]  || ''),
        pantau1         : String(r[2]  || ''),
        pantau2         : String(r[3]  || ''),
        pantauPP        : String(r[4]  || ''),
        pemantauNama    : String(r[5]  || ''),
        pantau4         : String(r[6]  || ''),
        bukuLog         : String(r[7]  || ''),
        d1              : String(r[8]  || ''),
        d2              : String(r[9]  || ''),
        kemaskiniOleh   : includePrivate ? String(r[10] || '') : '',
        tarikhKemaskini : includePrivate ? String(r[11] || '') : ''
      };
    }
    return result;
  }
  return getMonitoringFromPemantauanLI(ss);
}

// Baca monitoring dari kolum J-R dalam sheet Pemantauan LI
function getMonitoringFromPemantauanLI(ss) {
  var sheet = ss.getSheetByName('Pemantauan LI');
  if (!sheet) return {};
  var rows   = sheet.getDataRange().getValues();
  var hdrIdx = -1;
  for (var h = 0; h < rows.length; h++) {
    if (String(rows[h][0]).trim().toLowerCase() === 'bil') { hdrIdx = h; break; }
  }
  if (hdrIdx < 0) hdrIdx = 0;
  var result = {};
  for (var i = hdrIdx + 1; i < rows.length; i++) {
    var r   = rows[i];
    var key = String(r[2] || '').trim();
    if (!key) continue;
    result[key] = {
      kad             : String(r[9]  || ''),
      pantau1         : String(r[10] || ''),
      pantau2         : String(r[11] || ''),
      pantauPP        : String(r[12] || ''),
      pemantauNama    : String(r[13] || ''),
      pantau4         : String(r[14] || ''),
      bukuLog         : String(r[15] || ''),
      d1              : String(r[16] || ''),
      d2              : String(r[17] || ''),
      kemaskiniOleh   : '',
      tarikhKemaskini : ''
    };
  }
  return result;
}

// Kemaskini kolum J-R dalam sheet Pemantauan LI selepas admin edit
function updatePemantauanLIRow(ss, noPend, monitoring) {
  var sheet = ss.getSheetByName('Pemantauan LI');
  if (!sheet) return;
  var rows   = sheet.getDataRange().getValues();
  var hdrIdx = -1;
  for (var h = 0; h < rows.length; h++) {
    if (String(rows[h][0]).trim().toLowerCase() === 'bil') { hdrIdx = h; break; }
  }
  if (hdrIdx < 0) hdrIdx = 0;
  for (var i = hdrIdx + 1; i < rows.length; i++) {
    if (String(rows[i][2]).trim() === String(noPend).trim()) {
      sheet.getRange(i + 1, 10, 1, 9).setValues([[
        String(monitoring.kad          || ''),
        String(monitoring.pantau1      || ''),
        String(monitoring.pantau2      || ''),
        String(monitoring.pantauPP     || ''),
        String(monitoring.pemantauNama || ''),
        String(monitoring.pantau4      || ''),
        String(monitoring.bukuLog      || ''),
        String(monitoring.d1           || ''),
        String(monitoring.d2           || '')
      ]]);
      return;
    }
  }
}

/* ═══════════════════════════════════════════════
   PRA-LI SEM 3 – BACA & KEMASKINI sheet data_sem3 / "data_sem 3"
   ═══════════════════════════════════════════════ */
function getSem3Sheet(ss) {
  var direct = ss.getSheetByName(SEM3_SHEET_NAME) || ss.getSheetByName('data_sem 3');
  if (direct) return direct;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().replace(/\s/g, '').toLowerCase() === 'datasem3') {
      return sheets[i];
    }
  }
  return null;
}

function getSem3Data(ss, includePrivate) {
  var sheet = getSem3Sheet(ss);
  if (!sheet || sheet.getLastRow() < 3) return { students: [], map: {} };

  var rows     = sheet.getDataRange().getValues();
  var students = [];
  var map      = {};

  // Data bermula indeks 2 (baris ke-3, 0-based)
  for (var i = 2; i < rows.length; i++) {
    var r      = rows[i];
    var noPend = String(r[4] || '').trim();
    var nama   = String(r[2] || '').trim();
    if (!noPend || !nama) continue;

    // Tambah sifar hadapan jika nombor telefon hilang '0' akibat format nombor Sheets
    var tel = String(r[5] || '').trim();
    if (tel && !/^0/.test(tel) && tel.length >= 9) tel = '0' + tel;

    students.push({
      nama   : nama,
      program: String(r[3] || '').trim(),
      noPend : noPend,
      tel    : includePrivate ? tel : '',
      emel   : includePrivate ? String(r[6] || '').trim() : ''
      // No.KP (r[1]) sengaja tidak dihantar atas faktor privasi
    });

    map[noPend] = {
      taklimat1 : String(r[7] || '').trim(),
      taklimat2 : String(r[8] || '').trim(),
      bjpli     : String(r[9] || '').trim()
    };
  }
  return { students: students, map: map };
}

function handleSem3Update(ss, payload) {
  var sheet = getSem3Sheet(ss);
  if (!sheet) return jsonResponse({ ok: false, error: 'Sheet data_sem3 tidak dijumpai.' });

  var noPend = String(payload.noPend || '').trim();
  var sem3   = payload.sem3 || {};
  var rows   = sheet.getDataRange().getValues();

  for (var i = 2; i < rows.length; i++) {
    if (String(rows[i][4] || '').trim() !== noPend) continue;
    var rowNum = i + 1;  // 1-based
    sheet.getRange(rowNum, 8, 1, 3).setValues([[
      String(sem3.taklimat1 || ''),  // kolum H
      String(sem3.taklimat2 || ''),  // kolum I
      String(sem3.bjpli     || '')   // kolum J
    ]]);
    SpreadsheetApp.flush();
    return jsonResponse({ ok: true });
  }
  return jsonResponse({ ok: false, error: 'Pelajar tidak dijumpai dalam data_sem3.' });
}

// Dapatkan atau cipta sheet MONITORING
function getOrCreateMonSheet(ss) {
  var sheet = ss.getSheetByName(MON_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(MON_SHEET_NAME);
    sheet.appendRow(['NoPend','kad','pantau1','pantau2','pantauPP','pemantauNama','pantau4','bukuLog','d1','d2','kemaskiniOleh','tarikhKemaskini']);
    sheet.getRange(1, 1, 1, 12).setFontWeight('bold').setBackground('#1e3a5f').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// JSON response
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
