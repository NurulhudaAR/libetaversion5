/**
 * KKKT Dashboard - Google Apps Script Backend
 * =============================================
 * Cara Pasang:
 * 1. Buka Google Sheets anda (import fail data_li.xlsx atau spreadsheet KKKT).
 * 2. Pergi ke Extensions > Apps Script.
 * 3. Padam semua kod sedia ada, tampal keseluruhan kod ini.
 * 4. Klik Deploy > New Deployment > pilih jenis "Web app".
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Klik Deploy > Salin URL Web App yang diberikan.
 * 6. Tampal URL tersebut ke dalam index.html pada pembolehubah SHEETS_API_URL.
 *
 * Sheet yang disokong (auto-detect):
 * FORMAT A - data_li.xlsx (sheet "Pemantauan LI"):
 *   Bil | Nama | NoPend | Program | Tel | NamaPenyelia | Syarikat | Negeri | Kategori |
 *   Kad(J) | Pantau1(K) | Pantau2(L) | PantauPP(M) | NamaPemantau(N) | Pantau4(O) | BukuLog(P) | D1(Q) | D2(R)
 *
 * FORMAT B - fail MASTER KKKT (sheet "MASTER"):
 *   Bil | Sesi | Nama | Institusi | NoPend | Program | Tel | NamaPenyelia | Emel | Syarikat |
 *   Alamat | Negeri | TelSyarikat | Kategori | Bidang
 */

var SPREADSHEET_ID  = SpreadsheetApp.getActiveSpreadsheet().getId();
var MON_SHEET_NAME  = 'MONITORING';
var NOT_SHEET_NAME  = 'NOTICES';

// GET - baca semua data
function doGet(e) {
  try {
    var ss     = SpreadsheetApp.openById(SPREADSHEET_ID);
    var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'all';

    if (action === 'monitoring') {
      return jsonResponse({ ok: true, data: getMonitoringData(ss) });
    }
    if (action === 'notices') {
      return jsonResponse({ ok: true, data: getNoticesData(ss) });
    }

    // Default: kembalikan students + monitoring + notices sekaligus
    var students   = getMasterData(ss);
    var monitoring = getMonitoringData(ss);
    var notices    = getNoticesData(ss);
    return jsonResponse({ ok: true, students: students, monitoring: monitoring, notices: notices });

  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

// POST - kemaskini monitoring ATAU notis
function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var ss      = SpreadsheetApp.openById(SPREADSHEET_ID);

    // Routing berdasarkan type dalam payload
    if (payload.type === 'notice_add') {
      return handleNoticeAdd(ss, payload);
    }
    if (payload.type === 'notice_delete') {
      return handleNoticeDelete(ss, payload);
    }

    // Default: kemaskini monitoring
    var noPend        = payload.noPend;
    var monitoring    = payload.monitoring;
    var kemaskiniOleh = payload.kemaskiniOleh;

    if (!noPend || !monitoring) {
      return jsonResponse({ ok: false, error: 'Parameter tidak lengkap.' });
    }

    var mon    = getOrCreateMonSheet(ss);
    var data   = mon.getDataRange().getValues();
    var rowIdx = -1;

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(noPend).trim()) {
        rowIdx = i + 1;
        break;
      }
    }

    var now    = new Date().toLocaleString('ms-MY', { timeZone: 'Asia/Kuala_Lumpur' });
    var newRow = [
      noPend,
      monitoring.kad          || '',
      monitoring.pantau1      || '',
      monitoring.pantau2      || '',
      monitoring.pantauPP     || '',
      monitoring.pemantauNama || '',
      monitoring.pantau4      || '',
      monitoring.bukuLog      || '',
      monitoring.d1           || '',
      monitoring.d2           || '',
      kemaskiniOleh           || 'Admin',
      now
    ];

    if (rowIdx > 0) {
      mon.getRange(rowIdx, 1, 1, newRow.length).setValues([newRow]);
    } else {
      mon.appendRow(newRow);
    }

    updatePemantauanLIRow(ss, noPend, monitoring);
    SpreadsheetApp.flush();
    return jsonResponse({ ok: true, message: 'Monitoring dikemaskini.' });

  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

// Tambah notis baru ke sheet NOTICES
function handleNoticeAdd(ss, payload) {
  var sheet = getOrCreateNoticesSheet(ss);
  var now   = new Date().toLocaleString('ms-MY', { timeZone: 'Asia/Kuala_Lumpur' });
  sheet.appendRow([
    payload.id    || String(Date.now()),
    payload.cat   || 'MAKLUMAN',
    payload.title || '',
    payload.date  || '',
    payload.desc  || '',
    now
  ]);
  SpreadsheetApp.flush();
  return jsonResponse({ ok: true, message: 'Notis ditambah.' });
}

// Padam notis dari sheet NOTICES
function handleNoticeDelete(ss, payload) {
  var sheet  = ss.getSheetByName(NOT_SHEET_NAME);
  if (!sheet) return jsonResponse({ ok: true, message: 'Tiada notis.' });
  var rows   = sheet.getDataRange().getValues();
  var target = String(payload.id);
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
function getMasterData(ss) {
  var masterSheet    = ss.getSheetByName('MASTER');
  var liSheet        = ss.getSheetByName('Pemantauan LI');
  var sheet          = masterSheet || liSheet || ss.getSheets()[0];
  var sheetName      = sheet.getName();
  var rows           = sheet.getDataRange().getValues();
  var isPemantauanLI = (sheetName === 'Pemantauan LI');
  var students       = [];

  var hdrIdx = -1;
  for (var h = 0; h < rows.length; h++) {
    if (String(rows[h][0]).toLowerCase() === 'bil') { hdrIdx = h; break; }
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
        telPelajar    : String(r[4] || ''),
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
        telPelajar    : String(r[6] || ''),
        namaPenyelia  : String(r[7] || ''),
        emelPenyelia  : String(r[8] || ''),
        namaSyarikat  : String(r[9] || ''),
        alamatSyarikat: String(r[10] || ''),
        negeri        : String(r[11] || '').trim(),
        telSyarikat   : String(r[12] || ''),
        kategori      : String(r[13] || '').trim(),
        bidang        : String(r[14] || '')
      });
    }
  }
  return students;
}

// Baca monitoring - keutamaan: sheet MONITORING > kolum J-R dalam Pemantauan LI
function getMonitoringData(ss) {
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
        kemaskiniOleh   : String(r[10] || ''),
        tarikhKemaskini : String(r[11] || '')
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
    if (String(rows[h][0]).toLowerCase() === 'bil') { hdrIdx = h; break; }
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
    if (String(rows[h][0]).toLowerCase() === 'bil') { hdrIdx = h; break; }
  }
  if (hdrIdx < 0) hdrIdx = 0;
  for (var i = hdrIdx + 1; i < rows.length; i++) {
    if (String(rows[i][2]).trim() === String(noPend).trim()) {
      sheet.getRange(i + 1, 10, 1, 9).setValues([[
        monitoring.kad          || '',
        monitoring.pantau1      || '',
        monitoring.pantau2      || '',
        monitoring.pantauPP     || '',
        monitoring.pemantauNama || '',
        monitoring.pantau4      || '',
        monitoring.bukuLog      || '',
        monitoring.d1           || '',
        monitoring.d2           || ''
      ]]);
      return;
    }
  }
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
