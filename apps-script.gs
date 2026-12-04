/**
 * Backend pendaftaran online - Klinik Pratama Paraqeis Medika
 * Dipasang di Google Apps Script yang terhubung ke Google Sheet.
 * Format nomor: [U/K]-[ddMM]-[P/S]-[urut 3 digit], contoh U-0512-P-007
 */
var CFG = { SHEET: 'Pendaftaran', MAX_PER_SESI: 30, TZ: 'Asia/Jakarta' }; // ubah kuota sesuai kebutuhan

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var d = JSON.parse(e.postData.contents);
    var L = { umum: 'U', kecantikan: 'K' }[d.layanan];
    var S = { pagi: 'P', sore: 'S' }[d.sesi];
    var today = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd');
    var nama = String(d.nama || '').trim();

    if (!L || !S || !/^\d{4}-\d{2}-\d{2}$/.test(d.tanggal) || nama.length < 3 || nama.length > 80 || !/^628\d{7,12}$/.test(String(d.hp))) {
      return out({ ok: false, error: 'Data tidak valid. Mohon periksa kembali isian Anda.' });
    }
    if (d.tanggal < today) return out({ ok: false, error: 'Tanggal kunjungan sudah lewat.' });
    if (new Date(d.tanggal + 'T00:00:00+07:00').getDay() === 0) return out({ ok: false, error: 'Klinik tidak beroperasi pada hari Minggu.' });

    var sh = getSheet();
    var rows = sh.getDataRange().getValues();
    var n = 0;
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][2]) === d.tanggal && rows[i][3] === d.sesi && rows[i][4] === d.layanan) n++;
    }
    if (n >= CFG.MAX_PER_SESI) return out({ ok: false, error: 'Kuota pendaftaran untuk sesi ini sudah penuh. Silakan pilih sesi atau tanggal lain.' });

    var nomor = L + '-' + d.tanggal.slice(8, 10) + d.tanggal.slice(5, 7) + '-' + S + '-' + ('00' + (n + 1)).slice(-3);
    sh.appendRow([new Date(), nomor, d.tanggal, d.sesi, d.layanan, safe(nama), String(d.hp), safe(String(d.keluhan || '').slice(0, 200))]);
    return out({ ok: true, nomor: nomor });
  } catch (err) {
    return out({ ok: false, error: 'Terjadi kendala pada server. Silakan coba lagi.' });
  } finally {
    lock.releaseLock();
  }
}

function getSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CFG.SHEET);
  if (!sh) {
    sh = ss.insertSheet(CFG.SHEET);
    sh.appendRow(['Waktu', 'Nomor', 'Tanggal', 'Sesi', 'Layanan', 'Nama', 'WhatsApp', 'Keluhan']);
    sh.getRange('C:C').setNumberFormat('@');
    sh.getRange('G:G').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Mencegah teks diawali = + - @ dibaca sebagai rumus di Google Sheets
function safe(t) { return /^[=+\-@]/.test(t) ? "'" + t : t; }

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
