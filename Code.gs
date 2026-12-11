/**
 * Google Apps Script Backend — Portal FMSGA Mayapada Hospital Kuningan
 * File: Code.gs (atau Kode.gs di Editor Apps Script -> script.google.com)
 *
 * Fitur:
 * 1. Otomatis membaca file HTML bernama "Index.html" ATAU "index.html" (bebas huruf besar/kecil).
 * 2. Menyimpan seluruh data Portal FMSGA ke Google Spreadsheet di Google Drive
 *    (otomatis membuat file "Database Portal FMSGA - Mayapada Hospital Kuningan" jika belum ada).
 * 3. Sinkronisasi ke sheet terstruktur: Indikator_Mutu, Jadwal_Tim, Pengumuman_Program,
 *    Daftar_Personel, Pengaturan_Shift_Tim, dan Galeri_Aktivitas.
 */

const PROP_FMSGA_STATE = 'MHK_FMSGA_DASHBOARD_STATE_V2';
const PROP_SPREADSHEET_ID = 'MHK_FMSGA_SPREADSHEET_ID';
const PROP_ADMIN_PASSCODE = 'MHK_FMSGA_ADMIN_PASSCODE';
const DEFAULT_ADMIN_PASSCODE = 'FMSGA2026';
const SPREADSHEET_NAME = 'Database Portal FMSGA - Mayapada Hospital Kuningan';
const DRIVE_PHOTO_FOLDER_NAME = 'Galeri Foto FMSGA - Mayapada Hospital Kuningan';
const CUSTOM_SPREADSHEET_ID = '';
const JSON_STORE_SHEET = '_FMSGA_JSON_STORE';
const CHUNK_SIZE = 40000;

function getAdminPasscode_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty(PROP_ADMIN_PASSCODE);
  if (saved && saved.trim().length >= 4) {
    return saved.trim();
  }
  return DEFAULT_ADMIN_PASSCODE;
}

function verifyAdminPasscode_(passcode) {
  const input = String(passcode || '').trim();
  return input.length > 0 && input === getAdminPasscode_();
}

function maskPasscodeInState_(rawJson) {
  if (!rawJson) return '';
  try {
    const parsed = JSON.parse(rawJson);
    if (parsed && parsed.webConfig && typeof parsed.webConfig === 'object') {
      parsed.webConfig.adminPasscode = '';
    }
    return JSON.stringify(parsed);
  } catch (err) {
    return rawJson;
  }
}

function getOrCreatePhotoFolder_() {
  const folders = DriveApp.getFoldersByName(DRIVE_PHOTO_FOLDER_NAME);
  while (folders.hasNext()) {
    const folder = folders.next();
    if (!folder.isTrashed()) {
      return folder;
    }
  }
  return DriveApp.createFolder(DRIVE_PHOTO_FOLDER_NAME);
}

function saveBase64PhotosToDrive_(parsed) {
  if (!parsed || !Array.isArray(parsed.photos)) return false;
  let changed = false;
  let folder = null;

  for (let i = 0; i < parsed.photos.length; i++) {
    const item = parsed.photos[i];
    if (!item || typeof item.imageUrl !== 'string') continue;
    if (item.imageUrl.indexOf('data:image/') !== 0) continue;

    const match = item.imageUrl.match(/^data:(image\/[a-zA-Z0-9+.-]+);base64,(.+)$/);
    if (!match) continue;

    try {
      if (!folder) folder = getOrCreatePhotoFolder_();
      const mime = match[1];
      const bytes = Utilities.base64Decode(match[2]);
      const ext = mime === 'image/png' ? 'png' : (mime === 'image/webp' ? 'webp' : 'jpg');
      const safeId = String(item.id || ('FOT-' + Date.now() + '-' + i)).replace(/[^a-zA-Z0-9_-]/g, '');
      const safeDiv = String(item.division || 'FMSGA').replace(/[^a-zA-Z0-9_-]/g, '');
      const fileName = safeDiv + '_' + safeId + '.' + ext;
      const blob = Utilities.newBlob(bytes, mime, fileName);
      const file = folder.createFile(blob);
      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {
        // Abaikan jika domain membatasi sharing publik
      }
      item.imageUrl = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200';
      changed = true;
    } catch (uploadErr) {
      // Jika gagal upload ke Drive, pertahankan URL sebelumnya agar tidak hilang
    }
  }
  return changed;
}

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === 'state') {
    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      state: maskPasscodeInState_(getFmsgaDashboardState() || ''),
      info: getFmsgaSpreadsheetInfo()
    })).setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'info') {
    return ContentService.createTextOutput(JSON.stringify(getFmsgaSpreadsheetInfo()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const candidates = ['Index', 'index', 'Index.html', 'index.html'];
  for (let i = 0; i < candidates.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(candidates[i])
        .setTitle('Mayapada Hospital Kuningan — Portal FMSGA (FMS, GA & K3L)')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    } catch (err) {
      // Lanjut cek variasi nama file HTML berikutnya
    }
  }
  return HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;padding:24px;max-width:560px;margin:auto">' +
      '<h2>File HTML Portal FMSGA Belum Ditemukan</h2>' +
      '<p>Pastikan di editor Google Apps Script terdapat file HTML bernama <b>Index</b> (Index.html) atau <b>index</b> (index.html) berisi bundel dari modal Deploy Apps Script.</p>' +
    '</div>'
  ).setTitle('Portal FMSGA — Setup Diperlukan');
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '';
    const payload = raw ? JSON.parse(raw) : (e && e.parameter ? e.parameter : {});
    const action = payload && payload.action ? String(payload.action) : 'saveState';

    if (action === 'verifyAdmin') {
      const valid = verifyAdminPasscode_(payload.passcode);
      return ContentService.createTextOutput(JSON.stringify({
        ok: valid,
        error: valid ? null : 'Kode akses admin tidak sesuai (ditolak server).'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (!verifyAdminPasscode_(payload.passcode)) {
      return ContentService.createTextOutput(JSON.stringify({
        ok: false,
        error: 'Otorisasi admin ditolak oleh server Apps Script. Silakan login ulang sebagai Admin.'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    const stateStr = typeof payload.state === 'string' ? payload.state : JSON.stringify(payload.state || '');
    const result = saveFmsgaDashboardState(stateStr);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      error: err && err.message ? err.message : String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function getBmkgWeather(adm4) {
  const code = adm4 || '31.74.02.1003'; // Karet Kuningan, Setiabudi, Jakarta Selatan
  const url = 'https://api.bmkg.go.id/publik/prakiraan-cuaca?adm4=' + encodeURIComponent(code);
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  return JSON.parse(res.getContentText());
}

/**
 * Jalankan fungsi ini sekali di Editor Apps Script (Run -> setupSpreadsheetDatabase)
 * jika ingin langsung membuat & mengecek lokasi Spreadsheet Google Drive Anda.
 */
function setupSpreadsheetDatabase() {
  const ss = getOrCreateFmsgaSpreadsheet_();
  Logger.log('Spreadsheet FMSGA siap: ' + ss.getName() + ' | ' + ss.getUrl());
  return {
    ok: true,
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl(),
    spreadsheetName: ss.getName()
  };
}

function getFmsgaSpreadsheetInfo() {
  try {
    const ss = getOrCreateFmsgaSpreadsheet_();
    return {
      ok: true,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: ss.getName(),
      mode: 'spreadsheet'
    };
  } catch (err) {
    return {
      ok: false,
      error: err && err.message ? err.message : String(err)
    };
  }
}

function getFmsgaDashboardState() {
  try {
    const ss = getOrCreateFmsgaSpreadsheet_();
    const jsonSheet = ss.getSheetByName(JSON_STORE_SHEET);
    if (jsonSheet && jsonSheet.getLastRow() >= 2) {
      const rows = jsonSheet.getRange(2, 1, jsonSheet.getLastRow() - 1, 2).getValues();
      const chunks = [];
      for (let i = 0; i < rows.length; i++) {
        if (rows[i][1]) chunks.push(String(rows[i][1]));
      }
      const combined = chunks.join('');
      if (combined.trim().length > 0) {
        return combined;
      }
    }
  } catch (err) {
    // Fallback ke PropertiesService jika Spreadsheet belum siap
  }

  const props = PropertiesService.getScriptProperties();
  return props.getProperty(PROP_FMSGA_STATE) || '';
}

function saveFmsgaDashboardState(stateJson) {
  if (!stateJson) return { ok: false, error: 'Payload state kosong.' };

  let parsed;
  try {
    parsed = JSON.parse(String(stateJson));
  } catch (err) {
    return { ok: false, error: 'Format JSON tidak valid.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (parsed.webConfig && typeof parsed.webConfig.adminPasscode === 'string' && parsed.webConfig.adminPasscode.trim().length >= 4) {
      PropertiesService.getScriptProperties().setProperty(PROP_ADMIN_PASSCODE, parsed.webConfig.adminPasscode.trim());
    }

    const driveChanged = saveBase64PhotosToDrive_(parsed);
    const finalJson = driveChanged ? JSON.stringify(parsed) : String(stateJson);

    const ss = getOrCreateFmsgaSpreadsheet_();
    const nowIso = new Date().toISOString();

    writeChunkedJsonStore_(ss, finalJson, nowIso);
    syncReadableSheets_(ss, parsed);

    if (finalJson.length < 8500) {
      PropertiesService.getScriptProperties().setProperty(PROP_FMSGA_STATE, finalJson);
    }

    return {
      ok: true,
      updatedAt: nowIso,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: ss.getName(),
      mode: 'spreadsheet',
      photos: Array.isArray(parsed.photos) ? parsed.photos : undefined
    };
  } catch (err) {
    return {
      ok: false,
      error: err && err.message ? err.message : String(err)
    };
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateFmsgaSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();

  if (CUSTOM_SPREADSHEET_ID) {
    const customSs = SpreadsheetApp.openById(CUSTOM_SPREADSHEET_ID);
    props.setProperty(PROP_SPREADSHEET_ID, customSs.getId());
    return customSs;
  }

  const activeSs = SpreadsheetApp.getActiveSpreadsheet();
  if (activeSs) {
    props.setProperty(PROP_SPREADSHEET_ID, activeSs.getId());
    return activeSs;
  }

  const savedId = props.getProperty(PROP_SPREADSHEET_ID);
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (err) {
      // Lanjut cari berdasarkan nama file atau buat baru jika file lama dihapus
    }
  }

  const existingFiles = DriveApp.getFilesByName(SPREADSHEET_NAME);
  if (existingFiles.hasNext()) {
    const file = existingFiles.next();
    if (!file.isTrashed()) {
      const opened = SpreadsheetApp.openById(file.getId());
      props.setProperty(PROP_SPREADSHEET_ID, opened.getId());
      return opened;
    }
  }

  const created = SpreadsheetApp.create(SPREADSHEET_NAME);
  props.setProperty(PROP_SPREADSHEET_ID, created.getId());
  return created;
}

function writeChunkedJsonStore_(ss, rawJson, updatedAt) {
  let sheet = ss.getSheetByName(JSON_STORE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(JSON_STORE_SHEET);
    try {
      sheet.hideSheet();
    } catch (err) {
      // Abaikan jika tidak diizinkan menyembunyikan sheet
    }
  }

  sheet.clearContents();
  const rows = [['Chunk', 'PayloadJSON', 'UpdatedAt']];
  for (let offset = 0, idx = 1; offset < rawJson.length; offset += CHUNK_SIZE, idx++) {
    rows.push([idx, rawJson.slice(offset, offset + CHUNK_SIZE), updatedAt]);
  }
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
}

function syncReadableSheets_(ss, state) {
  if (!state || typeof state !== 'object') return;

  if (Array.isArray(state.indicators)) {
    writeTableSheet_(
      ss,
      'Indikator_Mutu',
      ['ID', 'Unit', 'Judul Indikator', 'Target', 'Realisasi', 'Skor (%)', 'Status', 'Periode', 'Catatan'],
      state.indicators.map(function (item) {
        return [
          item.id || '',
          item.division || '',
          item.title || '',
          item.targetLabel || '',
          item.actualLabel || '',
          item.achievementPct != null ? item.achievementPct : '',
          item.status || '',
          item.period || '',
          item.notes || ''
        ];
      })
    );
  }

  if (Array.isArray(state.schedules)) {
    writeTableSheet_(
      ss,
      'Jadwal_Tim',
      ['ID', 'Tanggal', 'Hari', 'Unit', 'Jenis Tim', 'Kode Shift', 'Shift', 'Jam Masuk', 'Nama Petugas', 'NIK', 'Jabatan / Tugas', 'Area Penugasan', 'Status'],
      state.schedules.map(function (item) {
        return [
          item.id || '',
          item.dateStr || '',
          item.day || '',
          item.division || '',
          item.subTeam || '',
          item.shiftCode || '',
          item.shift || '',
          item.shiftHours || '',
          item.staffName || '',
          item.employeeCode || '',
          item.role || '',
          item.area || '',
          item.status || ''
        ];
      })
    );
  }

  if (Array.isArray(state.programs)) {
    writeTableSheet_(
      ss,
      'Pengumuman_Program',
      ['ID', 'Unit', 'Judul Program', 'PIC', 'Target Tanggal', 'Progress (%)', 'Status', 'Ringkasan'],
      state.programs.map(function (item) {
        return [
          item.id || '',
          item.division || '',
          item.title || '',
          item.pic || '',
          item.targetDate || '',
          item.progressPct != null ? item.progressPct : '',
          item.status || '',
          item.summary || ''
        ];
      })
    );
  }

  if (Array.isArray(state.staffMembers)) {
    writeTableSheet_(
      ss,
      'Daftar_Personel',
      ['ID', 'Unit', 'Nama Petugas', 'Jenis Tim', 'NIK', 'Jabatan / Tugas', 'Area Penugasan'],
      state.staffMembers.map(function (item) {
        return [
          item.id || '',
          item.division || '',
          item.staffName || '',
          item.subTeam || '',
          item.employeeCode || '',
          item.role || '',
          item.area || ''
        ];
      })
    );
  }

  const shiftAndTeamRows = [];
  if (Array.isArray(state.shiftDefinitions)) {
    state.shiftDefinitions.forEach(function (def) {
      shiftAndTeamRows.push([
        'SHIFT',
        def.code || '',
        def.label || '',
        def.shiftHours || '',
        def.shift || '',
        def.status || ''
      ]);
    });
  }
  if (Array.isArray(state.teamTypes)) {
    state.teamTypes.forEach(function (teamName, idx) {
      shiftAndTeamRows.push([
        'JENIS_TIM',
        'TIM-' + (idx + 1),
        teamName,
        '',
        '',
        'Aktif'
      ]);
    });
  }
  if (shiftAndTeamRows.length > 0) {
    writeTableSheet_(
      ss,
      'Pengaturan_Shift_Tim',
      ['Tipe', 'Kode / ID', 'Nama / Label', 'Jam Masuk', 'Kategori Waktu', 'Status'],
      shiftAndTeamRows
    );
  }

  if (Array.isArray(state.photos)) {
    writeTableSheet_(
      ss,
      'Galeri_Aktivitas',
      ['ID', 'Unit', 'Judul Kegiatan', 'Lokasi', 'Tanggal', 'Diunggah Oleh', 'Tampil di Banner', 'Sumber Foto'],
      state.photos.map(function (item) {
        const src = String(item.imageUrl || '');
        const shortSrc = src.indexOf('data:image/') === 0 ? '[Foto Upload Lokal - Tersimpan di _FMSGA_JSON_STORE]' : src;
        return [
          item.id || '',
          item.division || '',
          item.title || '',
          item.location || '',
          item.dateLabel || '',
          item.uploadedBy || '',
          item.featuredInBanner === false ? 'Tidak' : 'Ya',
          shortSrc
        ];
      })
    );
  }
}

function writeTableSheet_(ss, sheetName, headers, dataRows) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  sheet.clearContents();

  const allRows = [headers].concat(dataRows || []);
  sheet.getRange(1, 1, allRows.length, headers.length).setValues(allRows);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#00549F')
    .setFontColor('#FFFFFF');
  sheet.setFrozenRows(1);
}
