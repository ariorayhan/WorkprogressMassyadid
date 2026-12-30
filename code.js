```javascript
/**
 * BACKEND GOOGLE APPS SCRIPT UNTUK KOMDIGI JATIMers WORKPLAN
 * Cara Pasang:
 * 1. Buat Google Sheets baru.
 * 2. Klik menu Ekstensi (Extensions) > Apps Script.
 * 3. Hapus kode lama, tempel (paste) seluruh kode ini, lalu klik Simpan.
 * 4. Klik Terapkan (Deploy) > Deployment baru (New deployment).
 * 5. Pilih jenis: Aplikasi Web (Web app).
 *    - Jalankan sebagai (Execute as): Saya (Me)
 *    - Siapa yang memiliki akses (Who has access): Siapa saja (Anyone)
 * 6. Klik Terapkan, izinkan akses, lalu SALIN URL Aplikasi Web yang muncul.
 */

const SHEET_NAME = 'Database';

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange('A1:C1').setValues([['Key', 'Value', 'UpdatedAt']]);
  }
  return sheet;
}

// Mengambil data dari Google Sheets (GET)
function doGet(e) {
  const sheet = getOrCreateSheet();
  const data = sheet.getDataRange().getValues();
  let payload = { title: 'KOMDIGI JATIMers WORKPLAN', pics: [], tasks: [] };

  for (let i = 1; i < data.length; i++) {
    const key = data[i][0];
    const val = data[i][1];
    if (key === 'workplan_json' && val) {
      try {
        payload = JSON.parse(val);
      } catch (err) {
        // Biarkan default jika gagal parse
      }
      break;
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', data: payload }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Menyimpan data ke Google Sheets (POST)
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const sheet = getOrCreateSheet();
    const now = new Date().toISOString();
    const jsonString = JSON.stringify(body);

    const data = sheet.getDataRange().getValues();
    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'workplan_json') {
        rowIdx = i + 1;
        break;
      }
    }

    if (rowIdx !== -1) {
      sheet.getRange(rowIdx, 2, 1, 2).setValues([[jsonString, now]]);
    } else {
      sheet.appendRow(['workplan_json', jsonString, now]);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', updatedAt: now }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
```
