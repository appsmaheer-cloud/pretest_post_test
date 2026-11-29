/**
 * ============================================================================
 * BACKEND API DATABASE TRAINING MULTI-KATEGORI (Google Apps Script)
 * ============================================================================
 * Front-End berjalan di GitHub Pages (TIDAK butuh file HTML di Apps Script!).
 *
 * Cara kerja otomatis berdasarkan field `kategori` (contoh: "DSP V2", "SIKD", "Power BI"):
 * 1. "Master_Training"        -> Database induk semua training & semua kategori
 * 2. "<Kategori> - Pre-Test"  -> Data Pre-Test khusus kategori tsb
 * 3. "<Kategori> - Post-Test" -> Data Post-Test khusus kategori tsb
 * 4. "<Kategori> - Rekap"     -> Perbandingan otomatis Pre-Test vs Post-Test + Status Lulus
 * 5. "Ringkasan_Kategori"     -> Dashboard rata-rata & jumlah peserta per kategori training
 */

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var info = {
    status: 'ok',
    service: 'Training Database API (Multi-Kategori)',
    spreadsheet: ss.getName(),
    sheets: ss.getSheets().map(function(s) { return s.getName(); }),
    timestamp: new Date().toISOString()
  };
  return ContentService
    .createTextOutput(JSON.stringify(info, null, 2))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    var res = simpanHasilKuis(payload);
    return ContentService
      .createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Fungsi opsional untuk dites langsung lewat tombol "Run" di editor Apps Script.
 * Tidak memasukkan data dummy — hanya menyiapkan struktur tab awal "DSP V2".
 */
function setupAwalDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureMasterSheet_(ss);
  ensureRingkasanSheet_(ss);
  ensureCategorySheets_(ss, 'DSP V2');
  Logger.log('✅ Struktur Database Training berhasil disiapkan di: ' + ss.getName());
}

function simpanHasilKuis(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Bersihkan nama kategori agar aman untuk nama tab Google Sheets (maks 25 karakter)
  var kategoriRaw = String(payload.kategori || 'DSP V2').trim();
  var kategori = kategoriRaw.replace(/[\[\]\*\?\/\\:]/g, '-').substring(0, 25) || 'DSP V2';
  var mode = (String(payload.mode || '').toLowerCase().indexOf('post') !== -1) ? 'Post-Test' : 'Pre-Test';

  var masterSheet = ensureMasterSheet_(ss);
  ensureRingkasanSheet_(ss);
  var catSheets = ensureCategorySheets_(ss, kategori);

  var jawaban = Array.isArray(payload.jawaban) ? payload.jawaban : [];
  while (jawaban.length < 10) jawaban.push('');
  var qCols = jawaban.slice(0, 10);

  var now = new Date();
  var nama = String(payload.nama || '-').trim();
  var nip = String(payload.nip || '-').trim();
  var unit = String(payload.unit || '-').trim();
  var skor = Number(payload.skor || 0);
  var benar = Number(payload.benar || 0);
  var total = Number(payload.total || 10);
  var durasi = Number(payload.durasi || 0);

  // 1. Simpan ke Master_Training (Database Induk semua kategori)
  masterSheet.appendRow([
    now, kategori, mode, nama, nip, unit, skor, benar, total, durasi
  ].concat(qCols));

  // 2. Simpan ke tab khusus kategori (<Kategori> - Pre-Test / Post-Test)
  var targetSheet = (mode === 'Post-Test') ? catSheets.post : catSheets.pre;
  targetSheet.appendRow([
    now, nama, nip, unit, skor, benar, total, durasi
  ].concat(qCols));

  return {
    status: 'ok',
    kategori: kategori,
    mode: mode,
    sheet: targetSheet.getName()
  };
}

function ensureMasterSheet_(ss) {
  var name = 'Master_Training';
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    var headers = [
      'Timestamp', 'Kategori Training', 'Mode', 'Nama Lengkap', 'NIP / Email',
      'Unit Kerja', 'Nilai (0-100)', 'Benar', 'Total Soal', 'Durasi (detik)',
      'Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', 'Q7', 'Q8', 'Q9', 'Q10'
    ];
    styleHeader_(sheet, headers, '#07172E');
  }
  return sheet;
}

function ensureRingkasanSheet_(ss) {
  var name = 'Ringkasan_Kategori';
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    var headers = [
      'Kategori Training', 'Jumlah Pre-Test', 'Rata-rata Pre-Test',
      'Jumlah Post-Test', 'Rata-rata Post-Test', 'Rata-rata Kenaikan (+/-)'
    ];
    styleHeader_(sheet, headers, '#0D9488');

    sheet.getRange('A2').setFormula(
      '=IFERROR(SORT(UNIQUE(FILTER(Master_Training!B2:B, Master_Training!B2:B<>""))), "")'
    );
    for (var r = 2; r <= 31; r++) {
      sheet.getRange(r, 2).setFormula(
        '=IF(A' + r + '="","",COUNTIFS(Master_Training!B:B,A' + r + ',Master_Training!C:C,"Pre-Test"))'
      );
      sheet.getRange(r, 3).setFormula(
        '=IF(A' + r + '="","",IFERROR(ROUND(AVERAGEIFS(Master_Training!G:G,Master_Training!B:B,A' + r + ',Master_Training!C:C,"Pre-Test"),1),"-"))'
      );
      sheet.getRange(r, 4).setFormula(
        '=IF(A' + r + '="","",COUNTIFS(Master_Training!B:B,A' + r + ',Master_Training!C:C,"Post-Test"))'
      );
      sheet.getRange(r, 5).setFormula(
        '=IF(A' + r + '="","",IFERROR(ROUND(AVERAGEIFS(Master_Training!G:G,Master_Training!B:B,A' + r + ',Master_Training!C:C,"Post-Test"),1),"-"))'
      );
      sheet.getRange(r, 6).setFormula(
        '=IF(AND(ISNUMBER(C' + r + '),ISNUMBER(E' + r + ')),ROUND(E' + r + '-C' + r + ',1),"-")'
      );
    }
  }
  return sheet;
}

function ensureCategorySheets_(ss, kategori) {
  var preName = kategori + ' - Pre-Test';
  var postName = kategori + ' - Post-Test';
  var rekapName = kategori + ' - Rekap';

  var quizHeaders = [
    'Timestamp', 'Nama Lengkap', 'NIP / Email', 'Unit Kerja',
    'Nilai (0-100)', 'Benar', 'Total Soal', 'Durasi (detik)',
    'Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', 'Q7', 'Q8', 'Q9', 'Q10'
  ];

  var pre = ss.getSheetByName(preName);
  if (!pre) {
    pre = ss.insertSheet(preName);
    styleHeader_(pre, quizHeaders, '#0B2241');
  }

  var post = ss.getSheetByName(postName);
  if (!post) {
    post = ss.insertSheet(postName);
    styleHeader_(post, quizHeaders, '#0F766E');
  }

  var rekap = ss.getSheetByName(rekapName);
  if (!rekap) {
    rekap = ss.insertSheet(rekapName);
    var rekapHeaders = [
      'Nama Lengkap', 'Unit Kerja', 'Nilai Pre-Test', 'Nilai Post-Test',
      'Kenaikan (+/-)', 'Status Post-Test'
    ];
    styleHeader_(rekap, rekapHeaders, '#D97706');

    var pQ = "'" + preName + "'";
    var poQ = "'" + postName + "'";

    rekap.getRange('A2').setFormula(
      '=IFERROR(SORT(UNIQUE(FILTER({' + pQ + '!B2:B;' + poQ + '!B2:B}, {' + pQ + '!B2:B;' + poQ + '!B2:B}<>""))), "")'
    );
    for (var r = 2; r <= 101; r++) {
      rekap.getRange(r, 2).setFormula(
        '=IF(A' + r + '="","",IFERROR(VLOOKUP(A' + r + ',' + poQ + '!B:D,3,FALSE),IFERROR(VLOOKUP(A' + r + ',' + pQ + '!B:D,3,FALSE),"-")))'
      );
      rekap.getRange(r, 3).setFormula(
        '=IF(A' + r + '="","",IFERROR(ROUND(AVERAGEIF(' + pQ + '!B:B,A' + r + ',' + pQ + '!E:E),1),"Belum"))'
      );
      rekap.getRange(r, 4).setFormula(
        '=IF(A' + r + '="","",IFERROR(ROUND(AVERAGEIF(' + poQ + '!B:B,A' + r + ',' + poQ + '!E:E),1),"Belum"))'
      );
      rekap.getRange(r, 5).setFormula(
        '=IF(AND(ISNUMBER(C' + r + '),ISNUMBER(D' + r + ')),ROUND(D' + r + '-C' + r + ',1),"-")'
      );
      rekap.getRange(r, 6).setFormula(
        '=IF(ISNUMBER(D' + r + '),IF(D' + r + '>=70,"LULUS","PERLU REVIEW"),"Menunggu Post-Test")'
      );
    }
  }

  return { pre: pre, post: post, rekap: rekap };
}

function styleHeader_(sheet, headers, bgHex) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground(bgHex)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
}
