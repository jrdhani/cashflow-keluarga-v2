/**
 * Cashflow Keluarga v2 — Google Apps Script
 * 1) Buat Google Sheet kosong, lalu Extensions > Apps Script.
 * 2) Tempel kode ini. Isi SPREADSHEET_ID dengan ID spreadsheet.
 * 3) Deploy > New deployment > Web app; Execute as: Me.
 * 4) Pilih akses yang sesuai kebutuhan, deploy, lalu salin URL /exec ke aplikasi.
 *
 * Catatan: URL Web App yang dapat diakses publik berarti siapa pun yang memilikinya
 * dapat membaca/menulis data. Jangan gunakan untuk data sensitif tanpa kontrol akses.
 */
const SPREADSHEET_ID = 'GANTI_DENGAN_ID_GOOGLE_SHEETS';
const SHEETS = {
  transactions: ['id','date','kind','amount','category','note','recorder','createdAt'],
  budgets: ['id','category','limit','month','updatedAt'],
  installments: ['id','name','monthly','remaining','status','dueDay','updatedAt']
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  const data = readAll_();
  const result = { ok: true, data: data };
  if (p.callback) {
    // JSONP untuk pembacaan lintas-origin dari aplikasi static.
    const cb = String(p.callback).replace(/[^\w.$]/g, '');
    return ContentService.createTextOutput(cb + '(' + JSON.stringify(result) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(result);
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.action !== 'upsert') throw new Error('Action tidak dikenal.');
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      ['transactions','budgets','installments'].forEach(name => {
        (payload[name] || []).forEach(item => upsert_(name, item));
      });
    } finally {
      lock.releaseLock();
    }
    return json_({ok:true, message:'Data berhasil disimpan.'});
  } catch (err) {
    return json_({ok:false, error:String(err.message || err)});
  }
}

function readAll_() {
  const out = {};
  Object.keys(SHEETS).forEach(name => {
    const sheet = getSheet_(name);
    const values = sheet.getDataRange().getValues();
    out[name] = values.length < 2 ? [] : values.slice(1).filter(r => r[0] !== '').map(row => {
      const obj = {};
      SHEETS[name].forEach((key, i) => obj[key] = row[i]);
      // Kembalikan angka sebagai angka dan tanggal sebagai teks ISO.
      ['amount','limit','monthly','remaining','dueDay'].forEach(k => {
        if (obj[k] !== undefined && obj[k] !== '') obj[k] = Number(obj[k]);
      });
      if (obj.date instanceof Date) obj.date = Utilities.formatDate(obj.date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (obj.createdAt instanceof Date) obj.createdAt = obj.createdAt.toISOString();
      if (obj.updatedAt instanceof Date) obj.updatedAt = obj.updatedAt.toISOString();
      return obj;
    });
  });
  return out;
}

function upsert_(name, item) {
  if (!SHEETS[name] || !item || !item.id) throw new Error('Data atau ID tidak valid.');
  const sheet = getSheet_(name);
  const ids = sheet.getLastRow() > 1 ? sheet.getRange(2,1,sheet.getLastRow()-1,1).getValues().flat().map(String) : [];
  const index = ids.indexOf(String(item.id));
  const row = SHEETS[name].map(key => item[key] === undefined ? '' : item[key]);
  if (index >= 0) sheet.getRange(index + 2, 1, 1, row.length).setValues([row]);
  else sheet.appendRow(row);
}

function getSheet_(name) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(SHEETS[name]);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(SHEETS[name]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Jalankan sekali dari editor Apps Script untuk menyiapkan semua tab. */
function setupSheets() {
  Object.keys(SHEETS).forEach(getSheet_);
}
