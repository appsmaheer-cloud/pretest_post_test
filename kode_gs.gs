/**
 * File: kode_gs.gs (Paste ke file Code.gs / kode_gs di Google Apps Script)
 * Pasangan HTML: buat file HTML bernama "kode_google" (tanpa .html) lalu paste isi kode_google.html
 *
 * Fitur:
 * 1. Menampilkan Web App Kuis DSP V2 (Pre-Test & Post-Test) lewat URL Google Apps Script.
 * 2. Otomatis membuat 3 tab di Google Sheets: "Pre-Test", "Post-Test", dan "Rekap_Nilai".
 */

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('kode_google')
    .setTitle('Kuis DSP V2 · Synxchro x DJPK')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    simpanHasilKuis(payload);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function simpanHasilKuis(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = (payload.mode === 'Post-Test') ? 'Post-Test' : 'Pre-Test';

  var sheet = ensureQuizSheet_(ss, sheetName);
  ensureRekapSheet_(ss);

  var jawaban = Array.isArray(payload.jawaban) ? payload.jawaban : [];
  while (jawaban.length < 10) jawaban.push('');

  var row = [
    new Date(),
    payload.nama || '-',
    payload.nip || '-',
    payload.unit || '-',
    Number(payload.skor || 0),
    Number(payload.benar || 0),
    Number(payload.total || 10),
    Number(payload.durasi || 0)
  ].concat(jawaban.slice(0, 10));

  sheet.appendRow(row);
  return { status: 'ok', sheet: sheetName };
}

function ensureQuizSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    var headers = [
      'Timestamp', 'Nama Lengkap', 'NIP / Email', 'Unit Kerja',
      'Nilai (0-100)', 'Benar', 'Total Soal', 'Durasi (detik)',
      'Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', 'Q7', 'Q8', 'Q9', 'Q10'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#0B2241')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureRekapSheet_(ss) {
  var sheet = ss.getSheetByName('Rekap_Nilai');
  if (!sheet) {
    sheet = ss.insertSheet('Rekap_Nilai');
    var headers = [
      'Nama Lengkap', 'Unit Kerja', 'Nilai Pre-Test', 'Nilai Post-Test',
      'Kenaikan (+/-)', 'Status Post-Test'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#0D9488')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);

    // Rumus otomatis mengumpulkan nama unik dari Pre-Test & Post-Test
    sheet.getRange('A2').setFormula(
      '=IFERROR(SORT(UNIQUE(FILTER({\'Pre-Test\'!B2:B;\'Post-Test\'!B2:B}, {\'Pre-Test\'!B2:B;\'Post-Test\'!B2:B}<>""))), "")'
    );
    // Rumus tarik Unit Kerja, Nilai Pre-Test, Post-Test, Kenaikan, dan Status Lulus (>=70)
    for (var r = 2; r <= 101; r++) {
      sheet.getRange(r, 2).setFormula(
        '=IF(A' + r + '="","",IFERROR(VLOOKUP(A' + r + ',\'Post-Test\'!B:D,3,FALSE),IFERROR(VLOOKUP(A' + r + ',\'Pre-Test\'!B:D,3,FALSE),"-")))'
      );
      sheet.getRange(r, 3).setFormula(
        '=IF(A' + r + '="","",IFERROR(AVERAGEIF(\'Pre-Test\'!B:B,A' + r + ',\'Pre-Test\'!E:E),"Belum"))'
      );
      sheet.getRange(r, 4).setFormula(
        '=IF(A' + r + '="","",IFERROR(AVERAGEIF(\'Post-Test\'!B:B,A' + r + ',\'Post-Test\'!E:E),"Belum"))'
      );
      sheet.getRange(r, 5).setFormula(
        '=IF(AND(ISNUMBER(C' + r + '),ISNUMBER(D' + r + ')),D' + r + '-C' + r + ',"-")'
      );
      sheet.getRange(r, 6).setFormula(
        '=IF(ISNUMBER(D' + r + '),IF(D' + r + '>=70,"LULUS","PERLU REVIEW"),"Menunggu Post-Test")'
      );
    }
  }
  return sheet;
}
