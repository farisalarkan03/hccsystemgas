/**
 * HAPPY COUPLE CLASS (HCC) - SISTEM ADMIN
 * File: DatabaseInit.gs
 * Fungsi: Script untuk setup awal / inisialisasi database Spreadsheet.
 * 
 * CARA PENGGUNAAN:
 * 1. Pastikan CONFIG.SPREADSHEET_ID dan CONFIG.SECRET_KEY di Code.gs sudah diisi.
 * 2. Pilih fungsi `runSetup` di toolbar atas editor GAS.
 * 3. Klik tombol "Run" / "Jalankan".
 * 4. Beri izin akses jika diminta.
 */

const DB_SCHEMA = {
  Admins: [
    'AdminID', 'Nama', 'Email', 'PasswordHash', 'Role', 'Status', 'LastLogin'
  ],
  Events: [
    'EventID', 'NamaEvent', 'Slug', 'TanggalEvent', 'Lokasi', 'Status', 
    'SheetDataName', 'TicketTypesJSON', 'CustomFieldsJSON', 'LinkPublik', 
    'DibuatOleh', 'TanggalDibuat'
  ],
  Logs: [
    'Timestamp', 'Level', 'Action', 'Details'
  ],
  Settings: [
    'SettingKey', 'SettingValue', 'Description'
  ]
};

function runSetup() {
  try {
    if (!CONFIG.SPREADSHEET_ID || CONFIG.SPREADSHEET_ID === 'ISI_DENGAN_ID_SPREADSHEET_UTAMA') {
      throw new Error("Tolong isi CONFIG.SPREADSHEET_ID di Code.gs terlebih dahulu.");
    }
    
    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    
    // 1. Buat atau update semua sheet utama
    for (let sheetName in DB_SCHEMA) {
      setupSheet(db, sheetName, DB_SCHEMA[sheetName]);
    }
    
    // 2. Insert default Superadmin (Jika belum ada)
    seedSuperadmin(db);
    
    // 3. Insert default Settings (Jika belum ada)
    seedSettings(db);
    
    // 4. Hapus 'Sheet1' bawaan (jika ada dan tidak terpakai)
    const defaultSheet = db.getSheetByName('Sheet1');
    if (defaultSheet && db.getSheets().length > 1) {
      db.deleteSheet(defaultSheet);
    }
    
    Logger.log("Inisialisasi Database Berhasil! Cek Spreadsheet Anda.");
    logSystem('SETUP_DB', 'Database berhasil diinisialisasi', 'INFO');
    
  } catch (error) {
    Logger.log("GAGAL SETUP: " + error.message);
  }
}

function setupSheet(db, sheetName, headers) {
  let sheet = db.getSheetByName(sheetName);
  
  if (!sheet) {
    // Jika belum ada, buat baru
    sheet = db.insertSheet(sheetName);
    Logger.log(`Sheet '${sheetName}' dibuat.`);
  }
  
  // Set headers
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);
  
  // Formatting Header (Bold, Background Abu-abu, Freeze 1 baris)
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#f3f3f3");
  sheet.setFrozenRows(1);
  
  // Fitur auto-resize kolom
  try {
    sheet.autoResizeColumns(1, headers.length);
  } catch (e) {
    // Abaikan jika error saat auto-resize (kadangkala terjadi di sheet kosong)
  }
}

function seedSuperadmin(db) {
  const adminSheet = db.getSheetByName('Admins');
  const data = adminSheet.getDataRange().getValues();
  
  // Cek apakah sudah ada admin (lebih dari 1 baris yaitu header)
  if (data.length > 1) {
    Logger.log("Data Admin sudah ada. Melewati seed Superadmin.");
    return;
  }
  
  // Generate Superadmin Default
  const adminID = Utilities.getUuid();
  const nama = "Super Admin Default";
  const email = "admin@happycoupleclass.com";
  const defaultPassword = "adminhcc123"; // Ganti setelah login pertama kali
  const passwordHash = computeHash(defaultPassword); // Memanggil computeHash dari Code.gs
  const role = "superadmin";
  const status = "Aktif";
  
  adminSheet.appendRow([adminID, nama, email, passwordHash, role, status, '']);
  Logger.log(`Superadmin berhasil ditambahkan. Email: ${email} | Pass: ${defaultPassword}`);
}

function seedSettings(db) {
  const settingsSheet = db.getSheetByName('Settings');
  const data = settingsSheet.getDataRange().getValues();
  
  if (data.length > 1) {
    Logger.log("Data Settings sudah ada. Melewati seed Settings.");
    return;
  }
  
  // Pengaturan default yang disarankan di spesifikasi
  const defaultSettings = [
    ['BANK_ACCOUNT_NAME', 'Suhendra', 'Nama pemilik rekening pembayaran'],
    ['BANK_ACCOUNT_NUMBER', 'Mandiri - 1234567890', 'Nomor rekening dan Nama Bank'],
    ['CONTACT_WHATSAPP', '6281234567890', 'Nomor WA CS untuk bantuan pelanggan'],
    ['EMAIL_SENDER_NAME', 'Happy Couple Class', 'Nama pengirim untuk tiket email'],
    ['TEMPLATE_EMAIL_TICKET', 'Halo {{NAMA}},\n\nTerima kasih telah mendaftar di {{EVENT}}! Berikut adalah QR Code tiket Anda. Tunjukkan QR ini saat check-in pada hari H.\n\nSalam Hangat,\nTim HCC', 'Template isi email saat mengirim tiket QR']
  ];
  
  defaultSettings.forEach(setting => {
    settingsSheet.appendRow(setting);
  });
  
  Logger.log("Pengaturan dasar berhasil ditambahkan.");
}