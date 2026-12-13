/**
 * BACKEND - DOMPET KASBON (Google Apps Script)
 * File: kode.gs
 */

const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
const SHEET_TRANSAKSI = "Transaksi";
const SHEET_PENGATURAN = "Pengaturan";
const APP_PIN = "123456"; // Default PIN, in real-world you can pull this from Pengaturan sheet
const DEFAULT_FAVICON_URL = "https://cdn-icons-png.flaticon.com/128/584/584026.png";

/**
 * 1. Fungsi Wajib `doGet` untuk render HTML
 */
function doGet(e) {
  // Merender file index.html sebagai tampilan web
  const template = HtmlService.createTemplateFromFile('index');
  const savedFavicon = getFaviconUrl();
  const gasFavicon = /^https?:\/\//i.test(savedFavicon) ? savedFavicon : DEFAULT_FAVICON_URL;
  return template.evaluate()
    .setTitle('Dompet Kasbon')
    .setFaviconUrl(gasFavicon)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 2. Fungsi Setup Database Otomatis
 * JALANKAN FUNGSI INI SEKALI SAJA MELALUI EDITOR APPS SCRIPT!
 */
function setupDatabase() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  // Setup Sheet Transaksi
  let sheetTx = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sheetTx) {
    sheetTx = ss.insertSheet(SHEET_TRANSAKSI);
    sheetTx.appendRow(["ID_Transaksi", "Timestamp", "Tanggal", "Tipe", "Keterangan", "Nominal"]);
    // Style Header
    sheetTx.getRange("A1:F1").setFontWeight("bold").setBackground("#10b981").setFontColor("white");
    sheetTx.setFrozenRows(1);
  }
  
  // Setup Sheet Pengaturan
  let sheetSet = ss.getSheetByName(SHEET_PENGATURAN);
  if (!sheetSet) {
    sheetSet = ss.insertSheet(SHEET_PENGATURAN);
    sheetSet.appendRow(["Key", "Value"]);
    sheetSet.appendRow(["PIN_AKSES", "123456"]);
    sheetSet.getRange("A1:B1").setFontWeight("bold").setBackground("#374151").setFontColor("white");
  }
  
  return "Setup Database Berhasil! Sheet Transaksi dan Pengaturan telah dibuat.";
}

/**
 * 3. Fungsi Get Data Transaksi untuk Frontend
 * Dipanggil via google.script.run.getTransactions()
 */
function getTransactions() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_TRANSAKSI);
  const data = sheet.getDataRange().getValues();
  
  // Jika hanya ada header
  if (data.length <= 1) return []; 
  
  const rows = data.slice(1);
  
  const result = rows.map(row => {
    // Tangani error Date Serializer dengan mengubah objek Date menjadi String
    let rawTimestamp = row[1];
    let rawDate = row[2];
    
    if (rawTimestamp instanceof Date) rawTimestamp = rawTimestamp.toISOString();
    if (rawDate instanceof Date) rawDate = rawDate.toISOString();

    return {
      id: row[0],
      timestamp: rawTimestamp,
      date: rawDate,
      type: row[3],
      note: row[4],
      amount: row[5]
    };
  });
  
  return result;
}

/**
 * 4. Fungsi Simpan Transaksi (Create)
 * Dilengkapi dengan LockService agar aman saat multi-input (Race Condition)
 * Dipanggil via google.script.run.saveTransaction(type, date, note, amount)
 */
function saveTransaction(type, date, note, amount) {
  const lock = LockService.getScriptLock();
  // Tunggu maksimal 5 detik jika ada proses lain yg sedang menyimpan
  if (!lock.tryLock(5000)) {
    throw new Error("Sistem sedang sibuk memproses data lain. Coba lagi dalam beberapa detik.");
  }
  
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_TRANSAKSI);
    
    // Generate ID unik berdasar waktu
    const id = "TX" + new Date().getTime();
    const timestamp = new Date();
    
    // Append data ke baris terakhir
    sheet.appendRow([id, timestamp, date, type, note, amount]);
    
    return { status: "success", message: "Data berhasil disimpan" };
    
  } catch (error) {
    throw new Error("Gagal menyimpan data: " + error.toString());
  } finally {
    // Selalu lepaskan lock apapun yg terjadi
    lock.releaseLock();
  }
}

/**
 * 5. Fungsi Verifikasi PIN (Membaca dari Sheet Pengaturan)
 * Dipanggil via google.script.run.verifyPin(pin)
 */
function verifyPin(inputPin) {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_PENGATURAN);
  const data = sheet.getDataRange().getValues();
  
  let currentPin = "123456"; // Fallback default
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "PIN_AKSES") {
      currentPin = data[i][1].toString();
      break;
    }
  }
  return inputPin === currentPin;
}

/**
 * 6. Fungsi Ganti PIN
 * Dipanggil via google.script.run.changePin(oldPin, newPin)
 */
function changePin(oldPin, newPin) {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_PENGATURAN);
  const data = sheet.getDataRange().getValues();
  
  let pinRow = -1;
  let currentPin = "";
  
  // Cari baris yang menyimpan PIN_AKSES
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "PIN_AKSES") {
      currentPin = data[i][1].toString();
      pinRow = i + 1; // +1 karena array mulai dari 0, sedangkan baris Sheet mulai dari 1
      break;
    }
  }
  
  // Validasi PIN lama
  if (oldPin !== currentPin) {
    throw new Error("PIN lama yang Anda masukkan salah!");
  }
  
  // Simpan PIN baru
  if (pinRow !== -1) {
    sheet.getRange(pinRow, 2).setValue(newPin); // Update value di kolom B
  } else {
    sheet.appendRow(["PIN_AKSES", newPin]); // Buat baru jika belum ada
  }
  
  return { status: "success", message: "PIN berhasil diubah!" };
}

/**
 * 7. Pengaturan Favicon (Tersimpan di Sheet Pengaturan dengan key FAVICON_URL)
 */
function isValidFaviconUrl_(url) {
  if (url === "") return true;
  if (/^https?:\/\/\S+$/i.test(url) && url.length <= 2048) return true;
  if (/^data:image\/(png|jpeg|jpg|webp|x-icon|vnd\.microsoft\.icon|gif);base64,[A-Za-z0-9+/=]+$/i.test(url) && url.length <= 30000) {
    return true;
  }
  return false;
}

function getFaviconUrl() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_PENGATURAN);
  if (!sheet) return DEFAULT_FAVICON_URL;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "FAVICON_URL") {
      const val = String(data[i][1] || "").trim();
      return val || DEFAULT_FAVICON_URL;
    }
  }
  return DEFAULT_FAVICON_URL;
}

function updateFavicon(newUrl) {
  const val = String(newUrl || "").trim();
  if (!isValidFaviconUrl_(val)) {
    throw new Error("Format favicon tidak valid. Gunakan URL http(s) atau unggah gambar PNG/JPG/WebP/ICO.");
  }

  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_PENGATURAN);
  const data = sheet.getDataRange().getValues();
  let targetRow = -1;

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "FAVICON_URL") {
      targetRow = i + 1;
      break;
    }
  }

  if (targetRow !== -1) {
    sheet.getRange(targetRow, 2).setValue(val);
  } else {
    sheet.appendRow(["FAVICON_URL", val]);
  }

  return {
    status: "success",
    faviconUrl: val || DEFAULT_FAVICON_URL,
    message: "Favicon berhasil diperbarui!"
  };
}

/**
 * 8. HTTP JSON API untuk frontend eksternal (Vercel / web statis)
 * Memakai Content-Type text/plain dari browser agar tidak memicu CORS preflight
 */
function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = String(body.action || "");
    const pin = String(body.pin || "");

    if (action === "getFavicon") {
      return jsonResponse_({ ok: true, data: { faviconUrl: getFaviconUrl() } });
    }

    if (action === "verifyPin") {
      return jsonResponse_({ ok: true, data: verifyPin(pin) });
    }

    if (action === "getTransactions") {
      if (!verifyPin(pin)) {
        return jsonResponse_({ ok: false, error: "PIN tidak valid atau sesi berakhir." });
      }
      return jsonResponse_({ ok: true, data: getTransactions() });
    }

    if (action === "saveTransaction") {
      if (!verifyPin(pin)) {
        return jsonResponse_({ ok: false, error: "PIN tidak valid atau sesi berakhir." });
      }
      const type = String(body.type || "");
      const date = String(body.date || "").trim();
      const note = String(body.note || "").trim();
      const amount = Number(body.amount);

      if (type !== "MASUK" && type !== "KELUAR") {
        return jsonResponse_({ ok: false, error: "Tipe transaksi tidak valid." });
      }
      if (!date || !note || !isFinite(amount) || amount <= 0) {
        return jsonResponse_({ ok: false, error: "Data transaksi tidak lengkap atau nominal tidak valid." });
      }
      return jsonResponse_({ ok: true, data: saveTransaction(type, date, note, amount) });
    }

    if (action === "changePin") {
      const oldPin = String(body.oldPin || "");
      const newPin = String(body.newPin || "");
      if (!/^\d{6}$/.test(newPin)) {
        return jsonResponse_({ ok: false, error: "PIN baru harus terdiri dari 6 angka." });
      }
      return jsonResponse_({ ok: true, data: changePin(oldPin, newPin) });
    }

    if (action === "updateFavicon") {
      if (!verifyPin(pin)) {
        return jsonResponse_({ ok: false, error: "PIN tidak valid atau sesi berakhir." });
      }
      return jsonResponse_({ ok: true, data: updateFavicon(body.faviconUrl) });
    }

    return jsonResponse_({ ok: false, error: "Aksi tidak dikenali." });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}