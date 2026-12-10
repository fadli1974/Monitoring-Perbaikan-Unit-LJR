/**
 * Lestari Jaya Raya — Monitoring Perbaikan Motor Box (Google Apps Script Backend)
 *
 * Database Utama : Google Sheets (Spreadsheet ID & GID di bawah)
 * Penyimpanan Foto: Google Drive (link Drive disimpan ke Google Sheets)
 */

const SPREADSHEET_ID = '1sHssz1FOZYfPvuka8IWi1UBryqeCXGYiRbEViiFUclk';
const TARGET_GID = 2087015574;

// Opsional: isi dengan ID Folder Google Drive tujuan upload foto.
// Jika dikosongkan (''), script otomatis membuat/menggunakan folder bernama DRIVE_FOLDER_NAME di Google Drive Anda.
const DRIVE_FOLDER_ID = '';
const DRIVE_FOLDER_NAME = 'Monitoring Perbaikan Motor Box - Foto';

const DEFAULT_MONITORING_SHEET_NAME = 'Monitoring';
const DEFAULT_HOLIDAY_SHEET_NAME = 'Hari Libur';

const STANDARD_HEADERS = [
  'ID',
  'No.',
  'Cabang',
  'Nopol',
  'Issue / Kerusakan',
  'Bukti Foto Kerusakan',
  'Action Plan',
  'Tanggal Laporan',
  'SLA (Hari Kerja)',
  'Target Penyelesaian',
  'Actual Penyelesaian',
  'Statusnya',
  'Ketepatan Penyelesaian',
  'Foto Perbaikan 1',
  'Foto Perbaikan 2'
];

let ssCache_ = null;
function getSs_() {
  if (ssCache_) return ssCache_;
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return (ssCache_ = active);
  } catch (e) {}
  return (ssCache_ = SpreadsheetApp.openById(SPREADSHEET_ID));
}

/**
 * Jalankan fungsi ini SEKALI di editor Apps Script (pilih "aktifkanIzinDrive" -> Run)
 * untuk memunculkan pop-up izin akses Google Sheets dan Google Drive.
 */
function aktifkanIzinDrive() {
  const ss = getSs_();
  const monSheet = getMonitoringSheet_(ss);
  const holSheet = getHolidaySheet_(ss, true);
  const folder = getOrCreateDriveFolder_(ss);

  const testFile = folder.createFile('test_izin_motorbox.txt', 'ok');
  try {
    testFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  testFile.setTrashed(true);

  const msg = 'OK! Spreadsheet: "' + ss.getName() +
    '" | Sheet Monitoring: "' + monSheet.getName() +
    '" | Sheet Libur: "' + holSheet.getName() +
    '" | Folder Drive: "' + folder.getName() + '" (' + folder.getId() + ')';
  Logger.log(msg);
  return msg;
}

/**
 * Jalankan fungsi ini di editor Apps Script untuk mengecek pemetaan kolom
 * pada sheet Monitoring Anda (baris header, kolom formula, dan jumlah data).
 */
function cekStrukturSheet() {
  const ss = getSs_();
  const sheet = getMonitoringSheet_(ss);
  const schema = detectMonitoringSchema_(sheet);
  const holidays = readHolidays_(ss);
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const items = readAllItems_(sheet, schema, holidays, tz);

  const info = {
    spreadsheetName: ss.getName(),
    monitoringSheetName: sheet.getName(),
    monitoringSheetGid: sheet.getSheetId(),
    headerRow: schema.headerRow,
    headers: schema.headers,
    colMap: schema.colMap,
    formulaCols: schema.formulaCols,
    arrayFormulaCols: schema.arrayFormulaCols,
    totalDataRows: items.length,
    totalHolidays: holidays.length
  };
  Logger.log(JSON.stringify(info, null, 2));
  return info;
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    let arg = null;
    if (e.parameter.arg) {
      try { arg = JSON.parse(e.parameter.arg); } catch (err) { arg = e.parameter.arg; }
    }
    return handleApiHttp_(e.parameter.action, arg);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Lestari Jaya Raya | Monitoring Perbaikan')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    return handleApiHttp_(body.action, body.arg);
  } catch (err) {
    return jsonOutput_({ ok: false, error: err.message || String(err) });
  }
}

/**
 * Entry point untuk google.script.run saat dijalankan langsung di Apps Script HtmlService.
 */
function apiDispatch(action, arg) {
  return dispatchAction_(action, arg);
}

function handleApiHttp_(action, arg) {
  try {
    const data = dispatchAction_(action, arg);
    return jsonOutput_({ ok: true, data: data });
  } catch (err) {
    return jsonOutput_({ ok: false, error: err.message || String(err) });
  }
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function dispatchAction_(action, arg) {
  switch (action) {
    case 'apiBootstrap':
      return apiBootstrap();
    case 'apiSaveIssue':
      return apiSaveIssue(arg);
    case 'apiDeleteIssue':
      return apiDeleteIssue(arg);
    case 'apiAddHoliday':
      return apiAddHoliday(arg);
    case 'apiDeleteHoliday':
      return apiDeleteHoliday(arg);
    default:
      throw new Error('Action tidak dikenal: ' + action);
  }
}

// ===== Spreadsheet & Drive Helpers =====

function getMonitoringSheet_(ss) {
  const sheets = ss.getSheets();
  let target = sheets.find(s => s.getSheetId() === TARGET_GID);
  if (!target) {
    target = sheets.find(s => /monitoring|motor\s*box|perbaikan|kerusakan/i.test(s.getName()));
  }
  if (!target) {
    target = ss.insertSheet(DEFAULT_MONITORING_SHEET_NAME);
  }
  if (target.getLastRow() === 0) {
    target.appendRow(STANDARD_HEADERS);
    target.setFrozenRows(1);
  }
  return target;
}

function getHolidaySheet_(ss, createIfMissing) {
  const sheets = ss.getSheets();
  let sheet = sheets.find(s => /^(hari\s*libur|libur(\s*nasional)?|holidays?)$/i.test(s.getName().trim()));
  if (!sheet) {
    sheet = sheets.find(s => /libur|holiday/i.test(s.getName()) && s.getSheetId() !== TARGET_GID);
  }
  if (!sheet && createIfMissing !== false) {
    sheet = ss.insertSheet(DEFAULT_HOLIDAY_SHEET_NAME);
    sheet.appendRow(['Tanggal', 'Keterangan']);
    sheet.getRange(2, 1, 2, 2).setValues([
      [new Date(2026, 11, 25), 'Natal'],
      [new Date(2027, 0, 1), 'Tahun Baru']
    ]);
    sheet.getRange(2, 1, 2, 1).setNumberFormat('yyyy-MM-dd');
    sheet.setFrozenRows(1);
  }
  return sheet || null;
}

function getOrCreateDriveFolder_(ss) {
  const manualId = String(DRIVE_FOLDER_ID || '').trim();
  if (manualId) {
    return DriveApp.getFolderById(manualId);
  }

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('AUTO_DRIVE_FOLDER_ID');
  if (savedId) {
    try {
      const existing = DriveApp.getFolderById(savedId);
      if (existing && !existing.isTrashed()) return existing;
    } catch (e) {}
  }

  // Cari di folder induk spreadsheet terlebih dahulu jika ada
  let parentFolder = null;
  try {
    const ssFile = DriveApp.getFileById(ss.getId());
    const parents = ssFile.getParents();
    if (parents.hasNext()) parentFolder = parents.next();
  } catch (e) {}

  const searchIter = parentFolder
    ? parentFolder.getFoldersByName(DRIVE_FOLDER_NAME)
    : DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);

  if (searchIter.hasNext()) {
    const found = searchIter.next();
    props.setProperty('AUTO_DRIVE_FOLDER_ID', found.getId());
    return found;
  }

  const created = parentFolder
    ? parentFolder.createFolder(DRIVE_FOLDER_NAME)
    : DriveApp.createFolder(DRIVE_FOLDER_NAME);
  props.setProperty('AUTO_DRIVE_FOLDER_ID', created.getId());
  return created;
}

function savePhotoToDrive_(fileObj, prefix) {
  if (!fileObj || !fileObj.dataBase64) return '';
  const ss = getSs_();
  const folder = getOrCreateDriveFolder_(ss);
  const bytes = Utilities.base64Decode(String(fileObj.dataBase64));
  const rawName = String(fileObj.name || 'foto.jpg').replace(/[\\/:*?"<>|]/g, '_');
  const fileName = (prefix ? prefix + '_' : '') + rawName;
  const mime = fileObj.mimeType || 'image/jpeg';
  const blob = Utilities.newBlob(bytes, mime, fileName);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return 'https://drive.google.com/file/d/' + file.getId() + '/view?usp=sharing';
}

// ===== Header Detection & Schema Mapping =====

function matchHeaderField_(rawHeader) {
  const h = String(rawHeader || '').trim().toLowerCase().replace(/\s+/g, ' ');
  if (!h) return '';

  if (/^(id|id\s*issue|kode|ticket\s*id)$/.test(h)) return 'id';
  if (/^(no\.?|nomor|num)$/.test(h)) return 'no';
  if (/cabang|branch|area|depo|site/.test(h)) return 'branch';
  if (/nopol|no\.?\s*pol(isi)?|nomor\s*polisi|plat(?!form)|plate/.test(h)) return 'plate';
  if (/issue|kerusakan|uraian\s*kerusakan|keluhan|masalah|kendala/.test(h)) return 'issue';
  if (/bukti\s*foto|foto\s*kerusakan|foto\s*bukti|bukti\s*kerusakan|evidence|^bukti$/.test(h)) return 'evidencePhoto';
  if (/action\s*plan|rencana(\s*tindakan)?|tindakan|follow\s*up/.test(h)) return 'actionPlan';
  if (/t(ang)?g(a)?l\.?\s*lapor(an)?|report\s*date|^tanggal$/.test(h)) return 'reportDate';
  if (/\bsla\b|hari\s*kerja|durasi\s*sla/.test(h)) return 'sla';
  if (/target(\s*penyelesaian|\s*selesai|\s*date)?/.test(h)) return 'targetDate';
  if (/actual|aktual|t(ang)?g(a)?l\.?\s*selesai|^selesai$|realisasi/.test(h)) return 'actualDate';
  if (/^status(nya)?$|status\s*pekerjaan|progres/.test(h)) return 'status';
  if (/ketepatan|evaluasi|timeliness|keterangan\s*sla/.test(h)) return 'timeliness';
  if (/foto(\s*hasil)?\s*perbaikan\s*1|perbaikan\s*1|repair\s*(photo\s*)?1|foto\s*sesudah\s*1/.test(h)) return 'repairPhoto1';
  if (/foto(\s*hasil)?\s*perbaikan\s*2|perbaikan\s*2|repair\s*(photo\s*)?2|foto\s*sesudah\s*2/.test(h)) return 'repairPhoto2';

  return '';
}

function detectMonitoringSchema_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const scanRows = Math.min(Math.max(lastRow, 1), 15);
  const grid = sheet.getRange(1, 1, scanRows, lastCol).getValues();
  const formulaGrid = sheet.getRange(1, 1, scanRows, lastCol).getFormulas();

  let bestRowIdx = 0;
  let bestScore = -1;
  let bestMap = {};

  for (let r = 0; r < grid.length; r++) {
    const row = grid[r];
    const map = {};
    let score = 0;
    for (let c = 0; c < row.length; c++) {
      const field = matchHeaderField_(row[c]);
      if (field && map[field] === undefined) {
        map[field] = c;
        score++;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
      bestMap = map;
    }
  }

  // Pass kedua untuk kolom foto yang penamaannya lebih generik
  const headerVals = grid[bestRowIdx] || [];
  const usedCols = new Set(Object.values(bestMap));
  for (let c = 0; c < headerVals.length; c++) {
    if (usedCols.has(c)) continue;
    const low = String(headerVals[c] || '').trim().toLowerCase();
    if (!low) continue;
    if (/perbaikan|hasil|sesudah/.test(low) && /foto|photo|gambar|img/.test(low)) {
      if (bestMap.repairPhoto1 === undefined) { bestMap.repairPhoto1 = c; usedCols.add(c); }
      else if (bestMap.repairPhoto2 === undefined) { bestMap.repairPhoto2 = c; usedCols.add(c); }
    } else if (/foto|photo|gambar|img/.test(low)) {
      if (bestMap.evidencePhoto === undefined) { bestMap.evidencePhoto = c; usedCols.add(c); }
      else if (bestMap.repairPhoto1 === undefined) { bestMap.repairPhoto1 = c; usedCols.add(c); }
      else if (bestMap.repairPhoto2 === undefined) { bestMap.repairPhoto2 = c; usedCols.add(c); }
    }
  }

  const headerRow = bestRowIdx + 1;
  const formulaCols = {};
  const arrayFormulaCols = {};

  // Cek ARRAYFORMULA di baris header atau baris data pertama
  const checkAfRows = [bestRowIdx];
  if (bestRowIdx + 1 < formulaGrid.length) checkAfRows.push(bestRowIdx + 1);
  checkAfRows.forEach(rIdx => {
    (formulaGrid[rIdx] || []).forEach((f, cIdx) => {
      if (f && /ARRAYFORMULA/i.test(f)) {
        arrayFormulaCols[cIdx] = true;
        formulaCols[cIdx] = true;
      }
    });
  });

  // Cek formula per baris pada data awal
  if (lastRow > headerRow) {
    const sampleCount = Math.min(10, lastRow - headerRow);
    const sampleFormulas = sheet.getRange(headerRow + 1, 1, sampleCount, lastCol).getFormulas();
    for (let r = 0; r < sampleFormulas.length; r++) {
      for (let c = 0; c < sampleFormulas[r].length; c++) {
        if (sampleFormulas[r][c]) {
          formulaCols[c] = true;
        }
      }
    }
  }

  return {
    headerRow: headerRow,
    lastCol: lastCol,
    headers: headerVals.map(h => String(h || '').trim()),
    colMap: bestMap,
    formulaCols: formulaCols,
    arrayFormulaCols: arrayFormulaCols
  };
}

// ===== Date & Working Days Helpers =====

function pad2_(n) {
  return n < 10 ? '0' + n : String(n);
}

function toIsoDate_(val, tz) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (!s) return '';

  // yyyy-MM-dd (atau yyyy-MM-dd HH:mm)
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) {
    return m[1] + '-' + pad2_(Number(m[2])) + '-' + pad2_(Number(m[3]));
  }

  // dd/MM/yyyy atau dd-MM-yyyy
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) {
    const a = Number(m[1]), b = Number(m[2]), y = Number(m[3]);
    const day = a > 12 ? a : (b > 12 ? b : a);
    const month = a > 12 ? b : (b > 12 ? a : b);
    return y + '-' + pad2_(month) + '-' + pad2_(day);
  }

  // dd MMM yyyy (Indonesia / Inggris)
  const months = {
    jan: 1, januari: 1, january: 1,
    feb: 2, februari: 2, february: 2,
    mar: 3, maret: 3, march: 3,
    apr: 4, april: 4,
    mei: 5, may: 5,
    jun: 6, juni: 6, june: 6,
    jul: 7, juli: 7, july: 7,
    agu: 8, agt: 8, agustus: 8, aug: 8, august: 8,
    sep: 9, sept: 9, september: 9,
    okt: 10, oktober: 10, oct: 10, october: 10,
    nov: 11, november: 11,
    des: 12, desember: 12, dec: 12, december: 12
  };
  m = s.toLowerCase().match(/^(\d{1,2})\s+([a-z]+)\s+(\d{4})$/);
  if (m && months[m[2]]) {
    return m[3] + '-' + pad2_(months[m[2]]) + '-' + pad2_(Number(m[1]));
  }

  return '';
}

function isoToSheetDate_(iso, tz) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return iso;
  return Utilities.parseDate(iso, tz, 'yyyy-MM-dd');
}

function addWorkingDays_(startIso, slaDays, holidays) {
  if (!startIso || slaDays === '' || slaDays === null || slaDays === undefined) return '';
  const nNum = Number(slaDays);
  if (isNaN(nNum)) return '';
  const n = Math.max(0, Math.floor(nNum));
  const m = String(startIso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  if (n === 0) return m[1] + '-' + m[2] + '-' + m[3];

  const off = {};
  (holidays || []).forEach(h => { if (h && h.date) off[h.date] = true; });

  let count = 0;
  let guard = 0;
  while (count < n && guard < 2000) {
    d.setDate(d.getDate() + 1);
    guard++;
    const day = d.getDay();
    const iso = d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate());
    if (day !== 0 && day !== 6 && !off[iso]) count++;
  }
  return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate());
}

function computeTimeliness_(item, targetIso, todayIso) {
  if (!item.issue) return '';
  if (!targetIso) return 'Target belum diatur';
  if (item.actualDate) return item.actualDate <= targetIso ? 'Tepat Waktu' : 'Terlambat';
  if (item.status === 'Done') return 'Tanggal selesai belum diisi';
  return todayIso > targetIso ? 'Lewat Target' : 'Belum Selesai';
}

function extractCellUrl_(val, formula, richText) {
  if (val && typeof val === 'object' && typeof val.getUrl === 'function') {
    try {
      const cellImgUrl = String(val.getUrl() || '').trim();
      if (cellImgUrl) return cellImgUrl;
    } catch (e) {}
  }
  if (formula) {
    const f = String(formula).trim();
    const imgMatch = f.match(/=\s*(?:IMAGE|HYPERLINK)\s*\(\s*"([^"]+)"/i);
    if (imgMatch && imgMatch[1]) return imgMatch[1].trim();
  }
  if (richText) {
    try {
      const topLink = richText.getLinkUrl();
      if (topLink) return String(topLink).trim();
      const runs = richText.getRuns();
      for (let i = 0; i < runs.length; i++) {
        const u = runs[i].getLinkUrl();
        if (u) return String(u).trim();
      }
    } catch (e) {}
  }
  const s = String(val === null || val === undefined ? '' : val).trim();
  if (/^#(VALUE|REF|NAME|N\/A|DIV\/0|NUM|ERROR|NULL)!?(\?)?$/i.test(s)) return '';
  return s;
}

// ===== Read Operations =====

function detectHolidaySchema_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 2);
  if (lastRow < 1) {
    return { headerRow: 1, lastCol: 2, dateCol: 0, nameCol: 1, noCol: -1 };
  }
  const scanRows = Math.min(lastRow, 10);
  const grid = sheet.getRange(1, 1, scanRows, lastCol).getValues();

  let bestRowIdx = -1;
  let bestScore = 0;
  let bestMap = { dateCol: 0, nameCol: 1, noCol: -1 };

  for (let r = 0; r < grid.length; r++) {
    const row = grid[r];
    let dCol = -1, nCol = -1, noCol = -1, score = 0;
    for (let c = 0; c < row.length; c++) {
      const h = String(row[c] || '').trim().toLowerCase().replace(/\s+/g, ' ');
      if (!h) continue;
      if (dCol === -1 && /^(tanggal|tgl|date)(\s+libur)?$/.test(h)) {
        dCol = c; score += 2;
      } else if (nCol === -1 && /keterangan|nama(\s+libur)?|uraian|deskripsi|event|acara|notes?/.test(h)) {
        nCol = c; score += 2;
      } else if (noCol === -1 && /^(no\.?|nomor)$/.test(h)) {
        noCol = c; score += 1;
      }
    }
    if (score > bestScore && (dCol !== -1 || nCol !== -1)) {
      bestScore = score;
      bestRowIdx = r;
      bestMap = {
        dateCol: dCol !== -1 ? dCol : 0,
        nameCol: nCol !== -1 ? nCol : (dCol === 0 ? 1 : 0),
        noCol: noCol
      };
    }
  }

  return {
    headerRow: bestRowIdx !== -1 ? bestRowIdx + 1 : 0,
    lastCol: lastCol,
    dateCol: bestMap.dateCol,
    nameCol: bestMap.nameCol,
    noCol: bestMap.noCol
  };
}

function readHolidays_(ss) {
  const sheet = getHolidaySheet_(ss, true);
  if (!sheet || sheet.getLastRow() < 1) return [];
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const schema = detectHolidaySchema_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow <= schema.headerRow) return [];

  const values = sheet.getRange(schema.headerRow + 1, 1, lastRow - schema.headerRow, schema.lastCol).getValues();
  const list = [];
  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    const iso = toIsoDate_(row[schema.dateCol], tz);
    if (!iso) continue;

    let rawName = row[schema.nameCol];
    let name = (rawName instanceof Date) ? '' : String(rawName === null || rawName === undefined ? '' : rawName).trim();

    // Jika kolom nameCol berisi Date (mis. kolom Hari =A5) atau kosong, cari kolom teks lain di baris tersebut
    if (!name) {
      for (let c = 0; c < row.length; c++) {
        if (c === schema.dateCol || c === schema.noCol) continue;
        const cellVal = row[c];
        if (cellVal instanceof Date || typeof cellVal === 'number') continue;
        const txt = String(cellVal === null || cellVal === undefined ? '' : cellVal).trim();
        if (txt && !toIsoDate_(txt, tz)) {
          name = txt;
          break;
        }
      }
    }

    list.push({ date: iso, name: name || 'Hari Libur', rowNumber: schema.headerRow + 1 + r });
  }
  return list.sort((a, b) => a.date.localeCompare(b.date));
}

function findTrueLastDataRow_(sheet, schema) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= schema.headerRow) return schema.headerRow;

  const numRows = lastRow - schema.headerRow;
  const values = sheet.getRange(schema.headerRow + 1, 1, numRows, schema.lastCol).getValues();
  const m = schema.colMap;
  const checkCols = ['branch', 'plate', 'issue', 'actionPlan', 'reportDate', 'actualDate', 'status']
    .map(k => m[k])
    .filter(c => c !== undefined);

  for (let r = values.length - 1; r >= 0; r--) {
    const row = values[r];
    const hasContent = checkCols.length
      ? checkCols.some(c => String(row[c] === null || row[c] === undefined ? '' : row[c]).trim() !== '')
      : row.some(v => String(v === null || v === undefined ? '' : v).trim() !== '');
    if (hasContent) return schema.headerRow + 1 + r;
  }
  return schema.headerRow;
}

function rowToItem_(rowVals, rowFormulas, rowRichTexts, rowNumber, schema, holidays, tz) {
  const m = schema.colMap;
  const getStr = key => {
    const c = m[key];
    if (c === undefined) return '';
    return String(rowVals[c] === null || rowVals[c] === undefined ? '' : rowVals[c]).trim();
  };
  const getPhoto = key => {
    const c = m[key];
    if (c === undefined) return '';
    return extractCellUrl_(rowVals[c], rowFormulas[c], rowRichTexts[c]);
  };
  const getDate = key => {
    const c = m[key];
    if (c === undefined) return '';
    return toIsoDate_(rowVals[c], tz);
  };

  const branch = getStr('branch');
  const plate = getStr('plate');
  const issue = getStr('issue');
  const actionPlan = getStr('actionPlan');
  const reportDate = getDate('reportDate');

  if (!branch && !plate && !issue && !actionPlan && !reportDate) {
    return null;
  }

  let sla = '';
  if (m.sla !== undefined) {
    const rawSla = rowVals[m.sla];
    if (rawSla !== '' && rawSla !== null && rawSla !== undefined && !isNaN(Number(rawSla))) {
      sla = Number(rawSla);
    }
  }

  const rawId = getStr('id');
  const rawNo = getStr('no');
  const id = rawId || (/^MB-/i.test(rawNo) ? rawNo : ('ROW-' + rowNumber));

  const sheetTarget = getDate('targetDate');
  const calcTarget = addWorkingDays_(reportDate, sla, holidays);
  const targetDate = sheetTarget || calcTarget;
  const actualDate = getDate('actualDate');
  const status = getStr('status') || 'Belum Diproses';
  const todayIso = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const sheetTimeliness = getStr('timeliness');

  return {
    id: id,
    rowNumber: rowNumber,
    rowNo: rawNo,
    branch: branch,
    plate: plate,
    issue: issue,
    evidencePhoto: getPhoto('evidencePhoto'),
    actionPlan: actionPlan,
    reportDate: reportDate,
    sla: sla,
    targetDate: targetDate,
    actualDate: actualDate,
    status: status,
    timeliness: sheetTimeliness || computeTimeliness_({ issue, actualDate, status }, targetDate, todayIso),
    repairPhoto1: getPhoto('repairPhoto1'),
    repairPhoto2: getPhoto('repairPhoto2')
  };
}

function readAllItems_(sheet, schema, holidays, tz) {
  const trueLast = findTrueLastDataRow_(sheet, schema);
  if (trueLast <= schema.headerRow) return [];

  const numRows = trueLast - schema.headerRow;
  const range = sheet.getRange(schema.headerRow + 1, 1, numRows, schema.lastCol);
  const values = range.getValues();
  const formulas = range.getFormulas();
  let richTexts;
  try {
    richTexts = range.getRichTextValues();
  } catch (e) {
    richTexts = values.map(r => r.map(() => null));
  }

  const items = [];
  for (let r = 0; r < values.length; r++) {
    const item = rowToItem_(values[r], formulas[r], richTexts[r], schema.headerRow + 1 + r, schema, holidays, tz);
    if (item) items.push(item);
  }
  return items;
}

// ===== Public API Endpoints =====

function apiBootstrap() {
  const ss = getSs_();
  const sheet = getMonitoringSheet_(ss);
  const schema = detectMonitoringSchema_(sheet);
  const holidays = readHolidays_(ss);
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const items = readAllItems_(sheet, schema, holidays, tz);

  let folderInfo = { id: DRIVE_FOLDER_ID || '', name: DRIVE_FOLDER_NAME };
  try {
    const f = getOrCreateDriveFolder_(ss);
    folderInfo = { id: f.getId(), name: f.getName() };
  } catch (e) {}

  return {
    items: items,
    holidays: holidays,
    meta: {
      spreadsheetId: ss.getId(),
      spreadsheetName: ss.getName(),
      monitoringSheetName: sheet.getName(),
      monitoringSheetGid: sheet.getSheetId(),
      headerRow: schema.headerRow,
      detectedColumns: Object.keys(schema.colMap),
      driveFolderId: folderInfo.id,
      driveFolderName: folderInfo.name,
      syncedAt: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss')
    }
  };
}

function nextIssueId_(items) {
  let maxNum = 0;
  items.forEach(item => {
    const m = String(item.id || '').match(/^MB-(\d+)$/i);
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  });
  return 'MB-' + String(maxNum + 1).padStart(3, '0');
}

function nextRowNo_(items) {
  let maxNo = 0;
  items.forEach(item => {
    const n = Number(item.rowNo);
    if (!isNaN(n) && isFinite(n)) maxNo = Math.max(maxNo, n);
  });
  return maxNo + 1;
}

function locateTargetRow_(sheet, schema, arg, holidays, tz) {
  const items = readAllItems_(sheet, schema, holidays, tz);
  const reqId = String(arg.id || '').trim();
  const reqRow = Number(arg.rowNumber || 0);

  if (reqId && !/^ROW-/i.test(reqId)) {
    const byId = items.find(x => String(x.id).trim() === reqId);
    if (byId) return { target: byId, items: items };
  }

  if (reqRow > schema.headerRow) {
    const byRow = items.find(x => x.rowNumber === reqRow);
    if (byRow) {
      const sig = arg.prevSignature;
      if (!sig || (byRow.plate === sig.plate && byRow.issue === sig.issue)) {
        return { target: byRow, items: items };
      }
    }
  }

  if (arg.prevSignature) {
    const sig = arg.prevSignature;
    const bySig = items.find(x =>
      x.plate === sig.plate &&
      x.issue === sig.issue &&
      (!sig.reportDate || x.reportDate === sig.reportDate)
    );
    if (bySig) return { target: bySig, items: items };
  }

  return { target: null, items: items };
}

function writeCellSafe_(sheet, rowNum, colIdx, value, isFormulaCol, isArrayFormulaCol) {
  if (colIdx === undefined || colIdx === -1) return;
  if (isArrayFormulaCol) return;
  const cell = sheet.getRange(rowNum, colIdx + 1);
  if (isFormulaCol && cell.getFormula()) return;
  cell.setValue(value);
}

function apiSaveIssue(arg) {
  if (!arg) throw new Error('Data issue tidak valid.');
  const branch = String(arg.branch || '').trim();
  const plate = String(arg.plate || '').trim();
  const issue = String(arg.issue || '').trim();
  const reportDate = String(arg.reportDate || '').trim();
  const slaVal = arg.sla;

  if (!branch || !plate || !issue || !reportDate) {
    throw new Error('Cabang, Nopol, Issue / Kerusakan, dan Tanggal Laporan wajib diisi.');
  }
  if (slaVal === '' || slaVal === null || slaVal === undefined || isNaN(Number(slaVal))) {
    throw new Error('SLA (Hari Kerja) wajib diisi dengan angka.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSs_();
    const sheet = getMonitoringSheet_(ss);
    const schema = detectMonitoringSchema_(sheet);
    const holidays = readHolidays_(ss);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const m = schema.colMap;

    const isUpdate = Boolean(arg.isEdit && (arg.id || arg.rowNumber));
    const located = locateTargetRow_(sheet, schema, arg, holidays, tz);
    let targetRow;
    let existingItem = null;
    let prevDataRow = schema.headerRow;

    if (isUpdate) {
      if (!located.target) {
        throw new Error('Baris data yang akan diubah tidak ditemukan di Spreadsheet (mungkin sudah dihapus atau dipindahkan).');
      }
      existingItem = located.target;
      targetRow = existingItem.rowNumber;
    } else {
      const trueLast = findTrueLastDataRow_(sheet, schema);
      prevDataRow = trueLast;
      targetRow = trueLast + 1;
      if (targetRow > sheet.getMaxRows()) {
        sheet.insertRowAfter(sheet.getMaxRows());
      }
    }

    const finalId = existingItem
      ? existingItem.id
      : (m.id !== undefined ? nextIssueId_(located.items) : ('ROW-' + targetRow));

    const dateStamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd_HHmmss');
    const safePlate = plate.replace(/[^a-zA-Z0-9]/g, '');
    const filePrefix = (m.id !== undefined ? finalId : ('ROW' + targetRow)) + (safePlate ? '_' + safePlate : '');

    // Upload foto baru ke Google Drive jika ada
    const resolvePhoto = (existingVal, newFile, manualUrl, removeFlag, tag) => {
      if (newFile && newFile.dataBase64) {
        return savePhotoToDrive_(newFile, filePrefix + '_' + tag + '_' + dateStamp);
      }
      if (removeFlag) return '';
      if (manualUrl !== undefined && manualUrl !== null) return String(manualUrl).trim();
      return existingVal || '';
    };

    const evidencePhoto = resolvePhoto(existingItem ? existingItem.evidencePhoto : '', arg.evidencePhotoFile, arg.evidencePhoto, arg.removeEvidencePhoto, 'bukti');
    const repairPhoto1 = resolvePhoto(existingItem ? existingItem.repairPhoto1 : '', arg.repairPhoto1File, arg.repairPhoto1, arg.removeRepairPhoto1, 'perbaikan1');
    const repairPhoto2 = resolvePhoto(existingItem ? existingItem.repairPhoto2 : '', arg.repairPhoto2File, arg.repairPhoto2, arg.removeRepairPhoto2, 'perbaikan2');

    const slaNum = Math.max(0, Math.floor(Number(slaVal)));
    const actualDate = String(arg.actualDate || '').trim();
    const status = String(arg.status || 'Belum Diproses').trim() || 'Belum Diproses';
    const actionPlan = String(arg.actionPlan || '').trim();
    const calcTargetIso = addWorkingDays_(reportDate, slaNum, holidays);
    const todayIso = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
    const calcTimeliness = computeTimeliness_({ issue: issue, actualDate: actualDate, status: status }, calcTargetIso, todayIso);

    // Salin formula pada baris baru jika baris data sebelumnya memakai formula (Target, Ketepatan, No.)
    if (!isUpdate && prevDataRow > schema.headerRow) {
      ['no', 'targetDate', 'timeliness'].forEach(key => {
        const colIdx = m[key];
        if (colIdx === undefined || schema.arrayFormulaCols[colIdx]) return;
        const prevCell = sheet.getRange(prevDataRow, colIdx + 1);
        const destCell = sheet.getRange(targetRow, colIdx + 1);
        if (prevCell.getFormula() && !destCell.getFormula()) {
          prevCell.copyTo(destCell, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
        }
      });
    }

    // Tulis kolom input
    if (m.id !== undefined) {
      writeCellSafe_(sheet, targetRow, m.id, finalId, schema.formulaCols[m.id], schema.arrayFormulaCols[m.id]);
    }
    if (!isUpdate && m.no !== undefined && !schema.formulaCols[m.no]) {
      const usesMbCodeInNo = m.id === undefined && located.items.some(x => /^MB-\d+$/i.test(String(x.rowNo || '')));
      const noVal = usesMbCodeInNo ? nextIssueId_(located.items) : nextRowNo_(located.items);
      writeCellSafe_(sheet, targetRow, m.no, noVal, false, false);
    }
    writeCellSafe_(sheet, targetRow, m.branch, branch, false, false);
    writeCellSafe_(sheet, targetRow, m.plate, plate, false, false);
    writeCellSafe_(sheet, targetRow, m.issue, issue, false, false);
    writeCellSafe_(sheet, targetRow, m.evidencePhoto, evidencePhoto, false, false);
    writeCellSafe_(sheet, targetRow, m.actionPlan, actionPlan, false, false);

    if (m.reportDate !== undefined) {
      const cell = sheet.getRange(targetRow, m.reportDate + 1);
      cell.setValue(isoToSheetDate_(reportDate, tz));
      cell.setNumberFormat('yyyy-mm-dd');
    }
    writeCellSafe_(sheet, targetRow, m.sla, slaNum, false, false);

    if (m.actualDate !== undefined) {
      const cell = sheet.getRange(targetRow, m.actualDate + 1);
      cell.setValue(actualDate ? isoToSheetDate_(actualDate, tz) : '');
      if (actualDate) cell.setNumberFormat('yyyy-mm-dd');
    }
    writeCellSafe_(sheet, targetRow, m.status, status, false, false);
    writeCellSafe_(sheet, targetRow, m.repairPhoto1, repairPhoto1, false, false);
    writeCellSafe_(sheet, targetRow, m.repairPhoto2, repairPhoto2, false, false);

    // Tulis kolom terhitung hanya jika kolom tersebut tidak memakai formula / ARRAYFORMULA
    if (m.targetDate !== undefined && !schema.formulaCols[m.targetDate]) {
      const cell = sheet.getRange(targetRow, m.targetDate + 1);
      if (!cell.getFormula()) {
        cell.setValue(calcTargetIso ? isoToSheetDate_(calcTargetIso, tz) : '');
        if (calcTargetIso) cell.setNumberFormat('yyyy-mm-dd');
      }
    }
    if (m.timeliness !== undefined && !schema.formulaCols[m.timeliness]) {
      writeCellSafe_(sheet, targetRow, m.timeliness, calcTimeliness, true, false);
    }

    SpreadsheetApp.flush();

    const updatedItems = readAllItems_(sheet, schema, holidays, tz);
    const savedItem = updatedItems.find(x => x.rowNumber === targetRow || x.id === finalId) || null;
    return {
      item: savedItem,
      items: updatedItems
    };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteIssue(arg) {
  if (!arg) throw new Error('Parameter hapus tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSs_();
    const sheet = getMonitoringSheet_(ss);
    const schema = detectMonitoringSchema_(sheet);
    const holidays = readHolidays_(ss);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();

    const located = locateTargetRow_(sheet, schema, arg, holidays, tz);
    if (!located.target) {
      throw new Error('Data issue tidak ditemukan di Spreadsheet.');
    }
    if (located.target.rowNumber <= schema.headerRow) {
      throw new Error('Baris header tidak dapat dihapus.');
    }

    sheet.deleteRow(located.target.rowNumber);
    SpreadsheetApp.flush();

    const updatedItems = readAllItems_(sheet, schema, holidays, tz);
    return {
      deletedId: located.target.id,
      items: updatedItems
    };
  } finally {
    lock.releaseLock();
  }
}

function apiAddHoliday(arg) {
  const date = String(arg && arg.date || '').trim();
  const name = String(arg && arg.name || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !name) {
    throw new Error('Tanggal (yyyy-mm-dd) dan keterangan hari libur wajib diisi.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSs_();
    const holSheet = getHolidaySheet_(ss, true);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const existing = readHolidays_(ss);
    if (existing.some(h => h.date === date)) {
      throw new Error('Tanggal tersebut sudah terdaftar di sheet Hari Libur.');
    }

    const schema = detectHolidaySchema_(holSheet);
    const lastRow = holSheet.getLastRow();
    let trueLast = schema.headerRow;
    if (lastRow > schema.headerRow) {
      const colVals = holSheet.getRange(schema.headerRow + 1, 1, lastRow - schema.headerRow, schema.lastCol).getValues();
      for (let r = colVals.length - 1; r >= 0; r--) {
        const hasDate = toIsoDate_(colVals[r][schema.dateCol], tz) !== '';
        const hasName = String(colVals[r][schema.nameCol] || '').trim() !== '';
        if (hasDate || hasName) {
          trueLast = schema.headerRow + 1 + r;
          break;
        }
      }
    }
    const nextRow = trueLast + 1;
    if (nextRow > holSheet.getMaxRows()) {
      holSheet.insertRowAfter(holSheet.getMaxRows());
    }

    // Salin formula pada kolom bantu (mis. kolom Hari / No.) jika ada di baris sebelumnya
    if (trueLast > schema.headerRow) {
      const prevFormulas = holSheet.getRange(trueLast, 1, 1, schema.lastCol).getFormulas()[0];
      for (let c = 0; c < prevFormulas.length; c++) {
        if (c === schema.dateCol || c === schema.nameCol) continue;
        if (prevFormulas[c] && !holSheet.getRange(nextRow, c + 1).getFormula()) {
          holSheet.getRange(trueLast, c + 1).copyTo(holSheet.getRange(nextRow, c + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
        }
      }
    }
    if (schema.noCol !== -1 && !holSheet.getRange(nextRow, schema.noCol + 1).getFormula()) {
      holSheet.getRange(nextRow, schema.noCol + 1).setValue(existing.length + 1);
    }

    holSheet.getRange(nextRow, schema.dateCol + 1).setValue(isoToSheetDate_(date, tz)).setNumberFormat('yyyy-mm-dd');
    holSheet.getRange(nextRow, schema.nameCol + 1).setValue(name);
    SpreadsheetApp.flush();

    const monSheet = getMonitoringSheet_(ss);
    const monSchema = detectMonitoringSchema_(monSheet);
    const holidays = readHolidays_(ss);
    const items = readAllItems_(monSheet, monSchema, holidays, tz);
    return { holidays: holidays, items: items };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteHoliday(arg) {
  const date = String(arg && arg.date || '').trim();
  if (!date) throw new Error('Tanggal hari libur wajib diisi.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSs_();
    const holSheet = getHolidaySheet_(ss, false);
    if (!holSheet) throw new Error('Sheet Hari Libur tidak ditemukan.');

    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const holidays = readHolidays_(ss);
    const target = holidays.find(h => h.date === date);
    if (!target) throw new Error('Tanggal libur tidak ditemukan di sheet.');

    holSheet.deleteRow(target.rowNumber);
    SpreadsheetApp.flush();

    const monSheet = getMonitoringSheet_(ss);
    const schema = detectMonitoringSchema_(monSheet);
    const updatedHolidays = readHolidays_(ss);
    const items = readAllItems_(monSheet, schema, updatedHolidays, tz);
    return { holidays: updatedHolidays, items: items };
  } finally {
    lock.releaseLock();
  }
}
