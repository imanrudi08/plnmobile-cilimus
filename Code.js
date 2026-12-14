/*******************************************************************
 * APLIKASI INPUT DATA BILLER
 * Backend Google Apps Script
 *   - Database : Google Sheets  (tab "MASTER BILLER" & "DATA INPUT")
 *   - Foto     : Google Drive   (folder dibuat otomatis)
 *
 * PEMASANGAN SINGKAT
 *   1. Buka spreadsheet Anda > Extensions > Apps Script.
 *   2. Tempel file ini ke Code.gs, dan file Index.html sebagai file HTML bernama "Index".
 *   3. Jalankan fungsi setup() sekali (izinkan akses Sheets + Drive).
 *   4. Isi nama biller di tab "MASTER BILLER" kolom A.
 *   5. Deploy > New deployment > Web app.
 *******************************************************************/

var CFG = {
  // Biarkan kosong bila script ini terpasang DI DALAM spreadsheet (Extensions > Apps Script).
  // Isi ID spreadsheet (bagian URL antara /d/ dan /edit) bila script berdiri sendiri.
  SPREADSHEET_ID: '1HzUmWoWHyJ-8eFHUiX9xivWFJ-TTi42QyIFn5rg2r1Y',

  SHEET_MASTER: 'MASTER BILLER',
  SHEET_DATA: 'DATA INPUT',
  FOLDER_NAME: 'FOTO BILLER (Input Data)',

  MAX_FOTO_MB: 10,            // batas ukuran foto yang diterima server (setelah dikompres di browser)
  LIMIT_TABEL: 200,           // jumlah baris terbaru yang dikirim ke halaman (sisanya lewat "Muat lebih banyak")
  ALLOW_DUPLICATE: false,     // false = tolak IDPEL + biller + tanggal yang persis sama
  SHARE_FOTO_PUBLIK: true     // true = foto bisa dibuka lewat link (dibutuhkan untuk pratinjau di tabel)
};

var H_MASTER = ['NAMA BILLER'];
var H_DATA = ['TIMESTAMP', 'NAMA BILLER', 'IDPEL', 'TGL TRANSAKSI', 'FOTO'];


/* ================================================================
 *  WEB APP
 * ================================================================ */

function doGet() {
  try { ensureSetup_(); } catch (err) {}
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Input Data Biller')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Menu tambahan di spreadsheet (muncul saat spreadsheet dibuka ulang). */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Biller App')
      .addItem('Siapkan sheet & folder', 'setup')
      .addItem('Lihat URL web app', 'showUrl_')
      .addToUi();
  } catch (err) {}
}

/** Jalankan sekali dari editor (atau dari menu "Biller App"). */
function setup() {
  var ctx = ensureSetup_();
  var folder = getFolder_();
  var msg = 'Siap. Sheet "' + CFG.SHEET_MASTER + '" dan "' + CFG.SHEET_DATA + '" tersedia. ' +
            'Folder foto: "' + folder.getName() + '".';
  try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, 'Biller App', 8); } catch (e) {}
  return msg;
}

function showUrl_() {
  var url = ScriptApp.getService().getUrl() || 'Belum di-deploy. Pakai Deploy > New deployment > Web app.';
  SpreadsheetApp.getUi().alert('URL Web App', url, SpreadsheetApp.getUi().ButtonSet.OK);
}


/* ================================================================
 *  ENTRY POINT DARI HALAMAN (google.script.run)
 * ================================================================ */

/** Ambil seluruh data yang dibutuhkan halaman, sesuai filter aktif. */
function getDashboard(filter) {
  try {
    var ctx = ensureSetup_();
    return buildDashboard_(ctx, filter || {});
  } catch (e) {
    return err_(e && e.message ? e.message : String(e));
  }
}

/** Simpan satu data input (dipanggil dari tombol "Simpan Data"). */
function saveEntry(payload) {
  payload = payload || {};
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    var ctx = ensureSetup_();
    var tz = ctx.ss.getSpreadsheetTimeZone();

    /* --- validasi teks --- */
    var billers = readBillers_(ctx.master);
    var billerIn = norm_(payload.biller);
    if (!billerIn) return err_('NAMA BILLER wajib dipilih.');
    var biller = null;
    for (var i = 0; i < billers.length; i++) {
      if (billers[i].toUpperCase() === billerIn.toUpperCase()) { biller = billers[i]; break; }
    }
    if (!biller) {
      return err_('NAMA BILLER "' + billerIn + '" tidak ada di sheet ' + CFG.SHEET_MASTER +
                  '. Tambahkan dulu di sana, lalu muat ulang halaman ini.');
    }

    var idpel = norm_(payload.idpel).replace(/[\s\-\.]/g, '');
    if (!idpel) return err_('IDPEL wajib diisi.');
    if (!/^[0-9A-Za-z]{6,25}$/.test(idpel)) {
      return err_('IDPEL tidak valid — gunakan 6–25 angka/huruf tanpa spasi.');
    }

    var tglKey = norm_(payload.tanggal);
    var dm = tglKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!dm) return err_('TGL TRANSAKSI wajib diisi.');
    var y = Number(dm[1]), mo = Number(dm[2]), d = Number(dm[3]);
    // Jam 12 UTC supaya tanggal tidak bergeser oleh zona waktu mana pun (WIB/WITA/WIT).
    var tglDate = new Date(Date.UTC(y, mo - 1, d, 12, 0, 0));
    if (tglDate.getUTCFullYear() !== y || tglDate.getUTCMonth() !== mo - 1 || tglDate.getUTCDate() !== d) {
      return err_('TGL TRANSAKSI tidak valid.');
    }
    var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    if (tglKey > todayKey) return err_('TGL TRANSAKSI tidak boleh di masa depan.');

    /* --- validasi foto --- */
    var f = payload.foto || {};
    var dataUrl = String(f.dataUrl || '');
    var match = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+\-]+);base64,([\s\S]+)$/);
    if (!match) return err_('FOTO wajib diunggah (format gambar JPG/PNG/WEBP).');
    var mime = match[1].toLowerCase();
    var bytes = null;
    try { bytes = Utilities.base64Decode(match[2]); } catch (eBytes) { bytes = null; }
    if (!bytes || !bytes.length) return err_('FOTO tidak bisa dibaca — coba pilih ulang gambarnya.');
    if (bytes.length > CFG.MAX_FOTO_MB * 1024 * 1024) {
      return err_('Ukuran FOTO melebihi ' + CFG.MAX_FOTO_MB + ' MB.');
    }

    /* --- mulai bagian yang mengubah data --- */
    if (!lock.tryLock(30000)) {
      return err_('Server sedang sibuk, tunggu sebentar lalu klik Simpan sekali lagi.');
    }
    locked = true;

    // Baca ulang daftar biller & data di dalam lock supaya pemeriksaan duplikat akurat.
    billers = readBillers_(ctx.master);
    biller = null;
    for (var i2 = 0; i2 < billers.length; i2++) {
      if (billers[i2].toUpperCase() === billerIn.toUpperCase()) { biller = billers[i2]; break; }
    }
    if (!biller) return err_('NAMA BILLER "' + billerIn + '" tidak ada di sheet ' + CFG.SHEET_MASTER + '.');

    if (!CFG.ALLOW_DUPLICATE) {
      var existing = readData_(ctx.data, tz);
      for (var j = 0; j < existing.length; j++) {
        var e = existing[j];
        if (e.biller.toUpperCase() === biller.toUpperCase() &&
            e.idpel.toUpperCase() === idpel.toUpperCase() &&
            e.tglKey === tglKey) {
          return err_('Data sudah ada: IDPEL ' + idpel + ' untuk ' + biller + ' pada ' + e.tglText +
                      ' sudah diinput (' + e.ts + ').');
        }
      }
    }

    // Simpan foto ke folder Drive.
    var ext = mime === 'image/png' ? 'png'
            : mime === 'image/webp' ? 'webp'
            : mime === 'image/gif' ? 'gif' : 'jpg';
    var safeBiller = biller.replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 30) || 'BILLER';
    var stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss');
    var fname = 'FOTO_' + safeBiller + '_' + idpel + '_' + tglKey.replace(/-/g, '') + '_' + stamp + '.' + ext;

    var folder = getFolder_();
    var file = folder.createFile(Utilities.newBlob(bytes, mime, fname));
    if (CFG.SHARE_FOTO_PUBLIK) {
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (eShare) {}
    }
    var fotoUrl = file.getUrl();

    // Tulis baris ke sheet DATA INPUT.
    var sheet = ctx.data;
    var row = sheet.getLastRow() + 1;
    var rng = sheet.getRange(row, 1, 1, 5);
    rng.setNumberFormats([['dd/MM/yyyy HH:mm:ss', '@', '@', 'dd/MM/yyyy', '@']]);
    rng.setValues([[new Date(), biller, idpel, tglDate, fotoUrl]]);

    return {
      ok: true,
      saved: { biller: biller, idpel: idpel, tglText: Utilities.formatDate(tglDate, tz, 'dd/MM/yyyy') },
      dashboard: buildDashboard_(ctx, payload.filter || {})
    };
  } catch (e) {
    return err_(e && e.message ? e.message : String(e));
  } finally {
    if (locked && lock.hasLock()) { try { lock.releaseLock(); } catch (eRel) {} }
  }
}


/* ================================================================
 *  PENYIAPAN SHEET & FOLDER
 * ================================================================ */

function getSS_() {
  if (CFG.SPREADSHEET_ID) return SpreadsheetApp.openById(CFG.SPREADSHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet tidak ditemukan. Pasang script ini dari dalam spreadsheet ' +
                    '(Extensions > Apps Script), atau isi CFG.SPREADSHEET_ID di bagian atas Code.gs.');
  }
  return ss;
}

function ensureSetup_() {
  var ss = getSS_();
  var master = ss.getSheetByName(CFG.SHEET_MASTER);
  if (!master) master = ss.insertSheet(CFG.SHEET_MASTER);
  if (master.getLastRow() === 0) {
    master.getRange(1, 1, 1, H_MASTER.length).setValues([H_MASTER]);
    master.setFrozenRows(1);
    master.getRange(1, 1, 1, H_MASTER.length)
      .setFontWeight('bold').setBackground('#EDF8F2').setFontColor('#0A2A21');
    master.setColumnWidth(1, 260);
  }
  var data = ss.getSheetByName(CFG.SHEET_DATA);
  if (!data) data = ss.insertSheet(CFG.SHEET_DATA);
  if (data.getLastRow() === 0) {
    data.getRange(1, 1, 1, H_DATA.length).setValues([H_DATA]);
    data.setFrozenRows(1);
    data.getRange(1, 1, 1, H_DATA.length)
      .setFontWeight('bold').setBackground('#EDF8F2').setFontColor('#0A2A21');
    data.setColumnWidth(1, 150);
    data.setColumnWidth(2, 200);
    data.setColumnWidth(3, 150);
    data.setColumnWidth(4, 110);
    data.setColumnWidth(5, 320);
  }
  return { ss: ss, master: master, data: data };
}

function getFolder_() {
  var it = DriveApp.getFoldersByName(CFG.FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(CFG.FOLDER_NAME);
}


/* ================================================================
 *  BACA DATA
 * ================================================================ */

function norm_(v) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
}

function readBillers_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var vals = sheet.getRange(2, 1, last - 1, 1).getValues();
  var seen = {}, out = [];
  for (var i = 0; i < vals.length; i++) {
    var name = norm_(vals[i][0]);
    if (!name) continue;
    var key = name.toUpperCase();
    if (seen[key]) continue;
    seen[key] = true;
    out.push(name);
  }
  out.sort(function (a, b) { return a.localeCompare(b, 'id'); });
  return out;
}

function toDate_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  var s = norm_(v);
  if (!s) return null;
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12));
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) return new Date(Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12));
  return null;
}

function readData_(sheet, tz) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var vals = sheet.getRange(2, 1, last - 1, 5).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    var biller = norm_(r[1]), idpel = norm_(r[2]), foto = norm_(r[4]);
    if (!biller && !idpel && !foto) continue;
    var tglDate = toDate_(r[3]);
    out.push({
      row: i + 2,
      ts: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm') : norm_(r[0]),
      biller: biller,
      idpel: idpel,
      tglKey: tglDate ? Utilities.formatDate(tglDate, tz, 'yyyy-MM-dd') : '',
      tglText: tglDate ? Utilities.formatDate(tglDate, tz, 'dd/MM/yyyy') : norm_(r[3]),
      foto: foto
    });
  }
  return out;
}


/* ================================================================
 *  BANGUN DATA UNTUK HALAMAN
 * ================================================================ */

function buildDashboard_(ctx, filter) {
  var tz = ctx.ss.getSpreadsheetTimeZone();
  var billers = readBillers_(ctx.master);
  var all = readData_(ctx.data, tz);

  var fBiller = norm_(filter.biller).toUpperCase();
  var fFrom = norm_(filter.from);
  var fTo = norm_(filter.to);

  var matched = all.filter(function (r) {
    if (fBiller && r.biller.toUpperCase() !== fBiller) return false;
    if (fFrom && (!r.tglKey || r.tglKey < fFrom)) return false;
    if (fTo && (!r.tglKey || r.tglKey > fTo)) return false;
    return true;
  });

  // Ringkasan jumlah per biller (mengikuti filter yang aktif).
  var counts = {};
  if (fBiller) {
    var label = fBiller;
    for (var b = 0; b < billers.length; b++) {
      if (billers[b].toUpperCase() === fBiller) { label = billers[b]; break; }
    }
    counts[fBiller] = { biller: label, n: 0 };
  } else {
    for (var k = 0; k < billers.length; k++) counts[billers[k].toUpperCase()] = { biller: billers[k], n: 0 };
  }
  for (var m = 0; m < matched.length; m++) {
    var key = matched[m].biller.toUpperCase();
    if (!counts[key]) counts[key] = { biller: matched[m].biller, n: 0 };
    counts[key].n++;
  }
  var summary = Object.keys(counts).map(function (k2) { return counts[k2]; });
  summary.sort(function (a, b2) { return b2.n - a.n || a.biller.localeCompare(b2.biller, 'id'); });

  var limit = parseInt(filter.limit, 10);
  if (!limit || limit < 1) limit = CFG.LIMIT_TABEL;
  if (limit > 2000) limit = 2000;
  var rows = matched.slice().reverse().slice(0, limit);

  return {
    ok: true,
    billers: billers,
    rows: rows,
    total: matched.length,
    totalAll: all.length,
    shown: rows.length,
    limit: limit,
    summary: summary,
    spreadsheetUrl: ctx.ss.getUrl()
  };
}

function err_(msg) {
  return { ok: false, error: msg || 'Terjadi kesalahan.' };
}
