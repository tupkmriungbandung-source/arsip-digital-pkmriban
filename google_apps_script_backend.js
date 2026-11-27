// Nama Sheet Database
var SHEET_NAME = "Data_Arsip";
var SHEET_USER = "Data_User";
var SHEET_SETTINGS = "Data_Pengaturan";

/**
 * Fungsi Utama HTTP GET untuk menampilkan aplikasi
 */
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Sistem Informasi Arsip Digital')
    .setXframeOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Fungsi Otomatisasi Setup Database di Google Sheets.
 * Jalankan fungsi ini 1x dari Editor Apps Script sebelum deploy.
 */
function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Setup Sheet Data_Arsip
  var sheetArsip = ss.getSheetByName(SHEET_NAME);
  if (!sheetArsip) {
    sheetArsip = ss.insertSheet(SHEET_NAME);
  }
  
  var headers = [
    "ID",
    "Nomor Arsip",
    "Nama Dokumen",
    "Kategori",
    "Nomor Surat/Ref",
    "Tanggal Dokumen",
    "Pengirim / Penerima",
    "Keterangan",
    "Tipe File",
    "URL / Data File",
    "Waktu Diunggah"
  ];
  
  if (sheetArsip.getLastRow() === 0) {
    sheetArsip.appendRow(headers);
    var headerRange = sheetArsip.getRange(1, 1, 1, headers.length);
    headerRange.setBackground("#1E3A8A");
    headerRange.setFontColor("#FFFFFF");
    headerRange.setFontWeight("bold");
    headerRange.setHorizontalAlignment("center");
    sheetArsip.setFrozenRows(1);
    
    // Sample Data
    var sampleData = [
      ["ID-1001", "ARS/202610/001", "Dokumen Pendirian Organisasi Purna", "Dokumen", "001/SK/PURNA/2026", "2026-01-15", "Sekretariat Utama", "Berkas legalitas resmi pembentukan lembaga.", "pdf", "https://www.w3.org/W3C/History/19920320-hypertext-spec.html", new Date().toISOString()],
      ["ID-1002", "ARS/202610/002", "Foto Kegiatan Rapat Kerja Anggota", "Foto", "FOTO-001/2026", "2026-02-10", "Humas & Dokumentasi", "Dokumentasi foto serah terima jabatan pengurus.", "image", "https://images.unsplash.com/photo-1517245386807-bb43f82c33c4?w=600", new Date().toISOString()]
    ];
    sampleData.forEach(function(row) { sheetArsip.appendRow(row); });
  }

  // 2. Setup Sheet Data_User
  var sheetUser = ss.getSheetByName(SHEET_USER);
  if (!sheetUser) {
    sheetUser = ss.insertSheet(SHEET_USER);
  }
  
  if (sheetUser.getLastRow() === 0) {
    var userHeaders = ["ID User", "Username", "Password", "Nama Lengkap", "Role", "Status", "Waktu Dibuat"];
    sheetUser.appendRow(userHeaders);
    
    var userHeaderRange = sheetUser.getRange(1, 1, 1, userHeaders.length);
    userHeaderRange.setBackground("#0F172A");
    userHeaderRange.setFontColor("#FFFFFF");
    userHeaderRange.setFontWeight("bold");
    sheetUser.setFrozenRows(1);
    
    // Akun Default (SuperAdmin & Operator)
    sheetUser.appendRow(["USR-1001", "SuperAdmin", "Purna112@", "Super Administrator", "SuperAdmin", "Aktif", new Date().toISOString()]);
    sheetUser.appendRow(["USR-1002", "Operator", "Purna123", "Operator Staff Arsip", "User", "Aktif", new Date().toISOString()]);
  }
  
  // 3. Setup Sheet Data_Pengaturan (UI Branding)
  var sheetSettings = ss.getSheetByName(SHEET_SETTINGS);
  if (!sheetSettings) {
    sheetSettings = ss.insertSheet(SHEET_SETTINGS);
  }
  
  if (sheetSettings.getLastRow() === 0) {
    sheetSettings.appendRow(["Key", "Value"]);
    var defaultSettings = [
      ["appName", "Sistem Informasi Arsip Digital"],
      ["appSubtitle", "Purna Management"],
      ["headerTitle", "Dashboard Informasi"]
    ];
    defaultSettings.forEach(function(row) { sheetSettings.appendRow(row); });
  }
  
  return "Setup Database Berhasil! Sheet Data_Arsip, Data_User, dan Data_Pengaturan siap digunakan.";
}

/**
 * Fungsi Authentifikasi Login (Mendukung Multi-User dari Google Sheets)
 */
function loginUser(username, password) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_USER);
    
    if (!sheet) {
      setupDatabase();
      sheet = ss.getSheetByName(SHEET_USER);
    }
    
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var uName = String(row[1]).trim();
      var uPass = String(row[2]).trim();
      var uStatus = String(row[5]).trim();
      
      if (uName === username && uPass === password) {
        if (uStatus === "Non-Aktif") {
          return { success: false, message: "Akun Anda saat ini dinonaktifkan oleh Administrator!" };
        }
        return {
          success: true,
          message: "Login Berhasil",
          user: {
            id: row[0],
            username: row[1],
            namaLengkap: row[3],
            role: row[4], // 'SuperAdmin' atau 'User'
            status: row[5]
          }
        };
      }
    }
    
    // Fallback jika database belum sinkron
    if (username === "SuperAdmin" && password === "Purna112@") {
      return {
        success: true,
        message: "Login Berhasil",
        user: { id: "USR-1001", username: "SuperAdmin", namaLengkap: "Super Administrator", role: "SuperAdmin", status: "Aktif" }
      };
    }
    
    return { success: false, message: "Username atau Password yang Anda masukkan salah!" };
  } catch (err) {
    return { success: false, message: "Error login: " + err.toString() };
  }
}

/**
 * Generate Nomor Arsip Otomatis (Format: ARS/YYYYMM/00X)
 */
function generateArchiveNumber() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  var lastRow = sheet ? sheet.getLastRow() : 1;
  var count = lastRow;
  
  var now = new Date();
  var year = now.getFullYear();
  var month = ("0" + (now.getMonth() + 1)).slice(-2);
  var numPadded = ("000" + count).slice(-3);
  
  return "ARS/" + year + month + "/" + numPadded;
}

/**
 * Mengambil Seluruh Data Arsip dari Google Sheet
 */
function getAllArchives() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  
  if (!sheet) {
    setupDatabase();
    sheet = ss.getSheetByName(SHEET_NAME);
  }
  
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  var archives = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    archives.push({
      rowIndex: i + 1,
      id: row[0],
      noArsip: row[1],
      namaDokumen: row[2],
      kategori: row[3],
      nomorSurat: row[4],
      tanggalDokumen: row[5] ? Utilities.formatDate(new Date(row[5]), ss.getSpreadsheetTimeZone(), "yyyy-MM-dd") : "",
      pengirimPenerima: row[6],
      keterangan: row[7],
      tipeFile: row[8],
      fileUrl: row[9],
      created_at: row[10]
    });
  }
  return archives.reverse();
}

/**
 * Menambahkan Arsip Baru ke Spreadsheet
 */
function addArchive(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      setupDatabase();
      sheet = ss.getSheetByName(SHEET_NAME);
    }
    
    var autoNoArsip = generateArchiveNumber();
    var uniqueId = "ID-" + new Date().getTime();
    var fileUrl = payload.fileUrl || "";
    
    if (payload.fileBase64 && payload.fileName) {
      fileUrl = saveFileToDrive(payload.fileBase64, payload.fileName, payload.mimeType);
    }
    
    var newRow = [
      uniqueId,
      autoNoArsip,
      payload.namaDokumen,
      payload.kategori,
      payload.nomorSurat || "-",
      payload.tanggalDokumen,
      payload.pengirimPenerima || "-",
      payload.keterangan || "-",
      payload.tipeFile || "dokumen",
      fileUrl,
      new Date().toISOString()
    ];
    
    sheet.appendRow(newRow);
    return { success: true, noArsip: autoNoArsip, message: "Arsip berhasil disimpan dengan Nomor: " + autoNoArsip };
  } catch (error) {
    return { success: false, message: "Gagal menyimpan data: " + error.toString() };
  }
}

/**
 * Menyimpan File Base64 ke Google Drive
 */
function saveFileToDrive(base64Data, fileName, mimeType) {
  try {
    var folderName = "Arsip_Digital_Uploads";
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    
    var contentBytes = base64Data.split(',')[1] || base64Data;
    var decoded = Utilities.base64Decode(contentBytes);
    var blob = Utilities.newBlob(decoded, mimeType, fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    Logger.log("Drive Upload Error: " + err.toString());
    return "https://via.placeholder.com/600x400?text=File+Drive+Gagal+Upload";
  }
}

/**
 * Menghapus Data Arsip Berdasarkan ID
 */
function deleteArchive(uniqueId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);
    var data = sheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === uniqueId) {
        sheet.deleteRow(i + 1);
        return { success: true, message: "Arsip berhasil dihapus." };
      }
    }
    return { success: false, message: "Arsip tidak ditemukan." };
  } catch (err) {
    return { success: false, message: "Gagal menghapus: " + err.toString() };
  }
}

/**
 * API Pengaturan User (Kelola User)
 */
function getAllUsers() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_USER);
  if (!sheet) return [];
  
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  var users = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    users.push({
      id: row[0],
      username: row[1],
      password: row[2],
      namaLengkap: row[3],
      role: row[4],
      status: row[5],
      created_at: row[6]
    });
  }
  return users;
}

function addUser(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_USER);
    if (!sheet) {
      setupDatabase();
      sheet = ss.getSheetByName(SHEET_USER);
    }
    
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]).toLowerCase() === String(payload.username).toLowerCase()) {
        return { success: false, message: "Username " + payload.username + " sudah digunakan!" };
      }
    }
    
    var newId = "USR-" + new Date().getTime().toString().slice(-4);
    var newRow = [
      newId,
      payload.username,
      payload.password,
      payload.namaLengkap,
      payload.role || "User",
      payload.status || "Aktif",
      new Date().toISOString()
    ];
    
    sheet.appendRow(newRow);
    return { success: true, message: "User baru " + payload.username + " berhasil ditambahkan!" };
  } catch (err) {
    return { success: false, message: "Gagal menambah user: " + err.toString() };
  }
}

function deleteUser(userId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_USER);
    var data = sheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === userId) {
        if (data[i][1] === "SuperAdmin") {
          return { success: false, message: "User SuperAdmin utama tidak dapat dihapus!" };
        }
        sheet.deleteRow(i + 1);
        return { success: true, message: "User berhasil dihapus." };
      }
    }
    return { success: false, message: "User tidak ditemukan." };
  } catch (err) {
    return { success: false, message: "Error hapus user: " + err.toString() };
  }
}

/**
 * API Pengaturan Database & UI Settings
 */
function getDatabaseStats() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetArsip = ss.getSheetByName(SHEET_NAME);
  var sheetUser = ss.getSheetByName(SHEET_USER);
  
  return {
    spreadsheetName: ss.getName(),
    totalArchives: sheetArsip ? Math.max(0, sheetArsip.getLastRow() - 1) : 0,
    totalUsers: sheetUser ? Math.max(0, sheetUser.getLastRow() - 1) : 0,
    spreadsheetUrl: ss.getUrl(),
    lastUpdated: new Date().toLocaleString("id-ID")
  };
}

function getAppSettings() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!sheet) return {};
  
  var data = sheet.getDataRange().getValues();
  var settings = {};
  for (var i = 1; i < data.length; i++) {
    settings[data[i][0]] = data[i][1];
  }
  return settings;
}

function saveAppSettings(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_SETTINGS);
    if (!sheet) {
      setupDatabase();
      sheet = ss.getSheetByName(SHEET_SETTINGS);
    }
    
    var data = sheet.getDataRange().getValues();
    var keysMap = {};
    for (var i = 1; i < data.length; i++) {
      keysMap[data[i][0]] = i + 1;
    }
    
    for (var key in payload) {
      if (keysMap[key]) {
        sheet.getRange(keysMap[key], 2).setValue(payload[key]);
      } else {
        sheet.appendRow([key, payload[key]]);
      }
    }
    return { success: true, message: "Pengaturan antarmuka berhasil disimpan!" };
  } catch (err) {
    return { success: false, message: "Gagal menyimpan pengaturan: " + err.toString() };
  }
}