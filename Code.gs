function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Buku Kas Pintar - Saint Lunatic')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ==========================================
// FUNGSI SETUP DATABASE (JALANKAN MANUAL SEKALI)
// ==========================================
// Petunjuk: Di editor Apps Script, pilih fungsi 'setupDatabase' dari dropdown di atas, lalu klik tombol "Run" / "Jalankan".
function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Setup Sheet "Users"
  var usersSheet = getOrCreateSheet(ss, 'Users');
  if (usersSheet.getLastRow() === 0) {
    usersSheet.appendRow(['Role', 'Username', 'Password']); // Header
    usersSheet.getRange('A1:C1').setFontWeight('bold').setBackground('#f3f3f3');
    usersSheet.appendRow(['admin', 'admin', 'admin']);
    usersSheet.appendRow(['member', 'member', 'member']);
  }

  // 2. Setup Sheet "Settings"
  var settingsSheet = getOrCreateSheet(ss, 'Settings');
  if (settingsSheet.getLastRow() === 0) {
    settingsSheet.appendRow(['Setting Key', 'Setting Value']); // Header
    settingsSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#f3f3f3');
    settingsSheet.appendRow(['appName', 'Buku Kas Pintar']);
    settingsSheet.appendRow(['helpText', 'Silakan hubungi Administrator sistem untuk permintaan reset password atau pemulihan akses akun Anda.']);
  }

  // 3. Setup Sheet "Credits"
  var creditsSheet = getOrCreateSheet(ss, 'Credits');
  if (creditsSheet.getLastRow() === 0) {
    creditsSheet.appendRow(['ID Kredit', 'Data JSON Lengkap']); // Header
    creditsSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#f3f3f3');
    creditsSheet.setColumnWidth(2, 500); // Perlebar kolom JSON
  }

  // 4. Setup Sheet "Debts"
  var debtsSheet = getOrCreateSheet(ss, 'Debts');
  if (debtsSheet.getLastRow() === 0) {
    debtsSheet.appendRow(['ID Kreditor', 'Data JSON Lengkap']); // Header
    debtsSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#f3f3f3');
    debtsSheet.setColumnWidth(2, 500); // Perlebar kolom JSON
  }

  // 5. Setup Sheet "Logs"
  var logsSheet = getOrCreateSheet(ss, 'Logs');
  if (logsSheet.getLastRow() === 0) {
    logsSheet.appendRow(['ID Log', 'Data JSON Lengkap']); // Header
    logsSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#f3f3f3');
    logsSheet.setColumnWidth(2, 500); // Perlebar kolom JSON
  }

  // Menghapus default "Sheet1" jika masih kosong
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1 && sheet1.getLastRow() === 0) {
    ss.deleteSheet(sheet1);
  }

  SpreadsheetApp.getUi().alert('Setup Database Selesai! Semua tabel dan header berhasil dibuat.');
}

// ==========================================
// CORE FUNCTIONS
// ==========================================

function getOrCreateSheet(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  return sheet;
}

// Inisialisasi otomatis jika dipanggil dari Web
function initDB(ss) {
  getOrCreateSheet(ss, 'Users');
  getOrCreateSheet(ss, 'Settings');
  getOrCreateSheet(ss, 'Credits');
  getOrCreateSheet(ss, 'Debts');
  getOrCreateSheet(ss, 'Logs');
}

// Membaca data dari Google Sheet ke Web
function getAppData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  initDB(ss);
  
  var usersData = { admin: { u: 'admin', p: 'admin' }, member: { u: 'member', p: 'member' } };
  var usersSheet = ss.getSheetByName('Users');
  if (usersSheet && usersSheet.getLastRow() > 1) { // >1 karena baris 1 adalah Header
    var usersVals = usersSheet.getDataRange().getValues();
    for (var i = 1; i < usersVals.length; i++) {
      if (usersVals[i][0] === 'admin') {
         usersData.admin = { u: usersVals[i][1], p: usersVals[i][2] };
      }
      if (usersVals[i][0] === 'member') {
         usersData.member = { u: usersVals[i][1], p: usersVals[i][2] };
      }
    }
  }
  
  var settingsData = { appName: 'Buku Kas Pintar', helpText: 'Silakan hubungi Administrator sistem untuk pemulihan akses Anda.' };
  var settingsSheet = ss.getSheetByName('Settings');
  if (settingsSheet && settingsSheet.getLastRow() > 1) { // >1 karena Header
    var sVals = settingsSheet.getDataRange().getValues();
    for (var i = 1; i < sVals.length; i++) {
      if (sVals[i][0] === 'appName') settingsData.appName = sVals[i][1];
      if (sVals[i][0] === 'helpText') settingsData.helpText = sVals[i][1];
    }
  }
  
  function parseSheetData(sheetName) {
    var sheet = ss.getSheetByName(sheetName);
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return []; // Hanya header atau kosong
    // Ambil data mulai dari baris ke-2 (mengabaikan header)
    var vals = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    return vals.map(function(row) {
      try { return JSON.parse(row[1]); } catch(e) { return null; }
    }).filter(function(d) { return d !== null; });
  }

  return { 
    users: usersData, 
    settings: settingsData,
    credits: parseSheetData('Credits'), 
    debts: parseSheetData('Debts'),
    logs: parseSheetData('Logs')
  };
}

// Menyimpan data dari Web kembali ke Google Sheet
function saveAppData(type, data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  if (type === 'users') {
    var sheet = ss.getSheetByName('Users');
    var rows = [
      ['Role', 'Username', 'Password'], // Pertahankan Header
      ['admin', data.admin.u, data.admin.p],
      ['member', data.member.u, data.member.p]
    ];
    sheet.clear();
    sheet.getRange(1, 1, rows.length, 3).setValues(rows);
    sheet.getRange('A1:C1').setFontWeight('bold').setBackground('#f3f3f3');
  } 
  else if (type === 'settings') {
    var sheet = ss.getSheetByName('Settings');
    sheet.clear();
    sheet.getRange(1, 1, 3, 2).setValues([
      ['Setting Key', 'Setting Value'], // Pertahankan Header
      ['appName', data.appName],
      ['helpText', data.helpText]
    ]);
    sheet.getRange('A1:B1').setFontWeight('bold').setBackground('#f3f3f3');
  }
  else if (type === 'credits' || type === 'debts' || type === 'logs') {
    var sheetName = type.charAt(0).toUpperCase() + type.slice(1);
    var sheet = ss.getSheetByName(sheetName);
    
    // Simpan judul kolom yang lama sebelum menghapus data
    var header1 = 'ID';
    var header2 = 'Data JSON Lengkap';
    if(sheet.getLastRow() > 0) {
       header1 = sheet.getRange('A1').getValue() || 'ID';
       header2 = sheet.getRange('B1').getValue() || 'Data JSON Lengkap';
    }

    sheet.clear();
    
    // Tulis ulang header
    sheet.getRange('A1:B1').setValues([[header1, header2]]);
    sheet.getRange('A1:B1').setFontWeight('bold').setBackground('#f3f3f3');

    // Tulis data mulai dari baris kedua
    if (data && data.length > 0) {
      var rows = data.map(function(d) { return [d.id, JSON.stringify(d)]; });
      sheet.getRange(2, 1, rows.length, 2).setValues(rows);
    }
  }
  return "Data tersimpan di Database!";
}

// Upload Bukti ke Google Drive
function uploadProof(base64Data, fileName) {
  try {
    var folderName = "BuktiPembayaran_BukuKas";
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    
    var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), MimeType.JPEG, fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    return { success: true, id: file.getId(), url: file.getUrl() };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

// Menghapus File Bukti di Google Drive
function deleteProof(fileId) {
  try {
    var file = DriveApp.getFileById(fileId);
    file.setTrashed(true);
    return { success: true };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}