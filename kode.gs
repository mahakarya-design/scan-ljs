// ================= Kode.gs (Google Apps Script) =================
// 1. Buka https://script.google.com -> Buat Proyek Baru
// 2. Tempelkan kode ini ke Kode.gs dan buat file HTML bernama "index" untuk UI
// 3. Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Scan LJK Anti-Double Answer')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Menerima data hasil scan dari frontend (POST)
function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    var savedCount = appendRecordsToSheet(payload.records || []);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', saved: savedCount }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Fungsi yang bisa dipanggil langsung via google.script.run dari index.html di GAS
function saveScanRecordsFromGas(records) {
  var saved = appendRecordsToSheet(records || []);
  return { status: 'ok', saved: saved };
}

function appendRecordsToSheet(records) {
  var ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('Rekap_Scan_LJK');
  var sheetName = 'Hasil_Scan_LJK';
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow([
      'Timestamp', 'Absen_NIS', 'Nama_Siswa', 'Benar',
      'Salah_Tunggal', 'Double_Ditolak', 'Kosong', 'Nilai', 'Detail_Jawaban'
    ]);
  }

  var count = 0;
  records.forEach(function(item) {
    // Validasi ulang di sisi server: double jawaban selalu ditolak (salah)
    var evaluated = reEvaluateOnServer(item.answerKey || [], item.studentSelections || []);
    sheet.appendRow([
      item.timestamp || new Date().toISOString(),
      item.studentNumber || '-',
      item.studentName || 'Tanpa Nama',
      evaluated.correct,
      evaluated.wrong,
      evaluated.doubleCount,
      evaluated.blank,
      evaluated.score,
      JSON.stringify(evaluated.audit)
    ]);
    count++;
  });

  return count;
}

function reEvaluateOnServer(answerKey, selections) {
  var correct = 0, wrong = 0, doubleCount = 0, blank = 0;
  var total = answerKey.length || 1;
  var audit = [];

  for (var i = 0; i < answerKey.length; i++) {
    var key = answerKey[i];
    var picked = Array.isArray(selections[i]) ? selections[i] : [];

    if (picked.length === 0) {
      blank++;
      audit.push({ q: i + 1, status: 'BLANK', picked: picked, key: key });
    } else if (picked.length > 1) {
      // Anti-kecoh: double jawaban selalu salah meski salah satu opsi adalah kunci
      doubleCount++;
      audit.push({ q: i + 1, status: 'DOUBLE_WRONG', picked: picked, key: key });
    } else if (picked[0] === key) {
      correct++;
      audit.push({ q: i + 1, status: 'CORRECT', picked: picked, key: key });
    } else {
      wrong++;
      audit.push({ q: i + 1, status: 'WRONG', picked: picked, key: key });
    }
  }

  var score = Number(((correct / total) * 100).toFixed(2));
  return { correct: correct, wrong: wrong, doubleCount: doubleCount, blank: blank, score: score, audit: audit };
}