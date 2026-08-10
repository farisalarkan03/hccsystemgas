/**
 * HAPPY COUPLE CLASS (HCC) - SISTEM ADMIN
 * File: Code.gs
 * Fungsi: Entry point (Router), Autentikasi, dan Utilities
 */

const CONFIG = {
  SPREADSHEET_ID: 'ISI_DENGAN_ID_SPREADSHEET_UTAMA', 
  SECRET_KEY: 'GANTI_DENGAN_RANDOM_STRING_UNTUK_HMAC', // Untuk hashing password dan generate QR
};

/**
 * ==========================================
 * 1. ROUTER SISI PUBLIK & ADMIN (Poin 1 & 8)
 * ==========================================
 */
function doGet(e) {
  const page = e.parameter.page || 'home';
  const slug = e.parameter.slug;

  try {
    if (page === 'admin') {
      // Sisi Admin: Render shell UI (Login / Dashboard)
      // Pengecekan token akan dilakukan oleh JS di sisi client setelah halaman dimuat
      return renderHTML('AdminApp', 'Admin Dashboard - HCC');
      
    } else if (page === 'event' && slug) {
      // Sisi Customer: Landing Page Event
      let template = HtmlService.createTemplateFromFile('PublicLanding');
      template.slug = slug; // Kirim slug ke frontend untuk load data event
      return template.evaluate()
        .setTitle('Registrasi Event - HCC')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
        
    } else if (page === 'qrchecker') {
       // Sisi Admin: Halaman khusus check-in hari H
       return renderHTML('QRChecker', 'QR Scanner - HCC');
       
    } else {
      // Halaman Default / 404
      return ContentService.createTextOutput("Halaman tidak ditemukan atau link tidak valid.");
    }
  } catch (error) {
    logSystem('doGet', error.message, 'ERROR');
    return ContentService.createTextOutput("Terjadi kesalahan sistem. Tim kami sedang menanganinya.");
  }
}

/**
 * Fungsi helper untuk render HTML dan include CSS/JS (Poin 8)
 */
function renderHTML(filename, title) {
  return HtmlService.createTemplateFromFile(filename)
    .evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * ==========================================
 * 2. AUTENTIKASI ADMIN (Poin 3)
 * ==========================================
 */

// Dipanggil dari sisi client via google.script.run
function loginAdmin(email, passwordPlain) {
  try {
    const passwordHash = computeHash(passwordPlain);
    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const adminSheet = db.getSheetByName('Admins');
    const data = adminSheet.getDataRange().getValues();
    
    // Mulai dari i=1 untuk skip header
    for (let i = 1; i < data.length; i++) {
      let [adminID, nama, emailDb, hashDb, role, status] = data[i];
      
      if (emailDb === email && hashDb === passwordHash) {
        if (status !== 'Aktif') {
          return { success: false, message: 'Akun Anda sedang dinonaktifkan.' };
        }
        
        // Generate Token Session
        const sessionToken = Utilities.getUuid();
        const cache = CacheService.getScriptCache();
        
        // Simpan token di cache selama 6 jam (21600 detik)
        const sessionData = { id: adminID, role: role, nama: nama };
        cache.put('HCC_SESSION_' + sessionToken, JSON.stringify(sessionData), 21600);
        
        // Update timestamp LastLogin
        adminSheet.getRange(i + 1, 7).setValue(new Date());
        
        return { success: true, token: sessionToken, user: sessionData };
      }
    }
    return { success: false, message: 'Email atau password tidak cocok.' };
  } catch (e) {
    logSystem('loginAdmin', e.message, 'ERROR');
    return { success: false, message: 'Terjadi kesalahan server saat login.' };
  }
}

// Wrapper untuk memvalidasi token di setiap fungsi admin backend
function validateAdminSession(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const sessionString = cache.get('HCC_SESSION_' + token);
  return sessionString ? JSON.parse(sessionString) : null;
}

/**
 * ==========================================
 * 3. STABILITAS & LOGGING (Poin 7)
 * ==========================================
 */

// Contoh implementasi LockService untuk registrasi publik
function submitRegistrationData(eventSlug, formData) {
  const lock = LockService.getScriptLock();
  
  try {
    // Tunggu maksimal 10 detik agar proses submit sebelumnya selesai
    if (!lock.tryLock(10000)) {
      return { success: false, message: 'Sistem sedang sibuk memproses pendaftar lain. Silakan coba beberapa detik lagi.' };
    }
    
    // TODO: 1. Validasi Kuota
    // TODO: 2. Simpan Bukti Transfer ke Drive
    // TODO: 3. Tulis data ke Sheet Event
    
    return { success: true, message: 'Pendaftaran berhasil.' };
  } catch (e) {
    logSystem('submitRegistrationData', e.message, 'ERROR');
    return { success: false, message: 'Gagal memproses pendaftaran.' };
  } finally {
    // Selalu lepaskan lock apapun yang terjadi
    lock.releaseLock();
  }
}

// Fungsi hashing (SHA-256) untuk password dan HMAC
function computeHash(text) {
  const rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text + CONFIG.SECRET_KEY);
  return rawHash.map(function(byte) {
    const v = (byte < 0) ? 256 + byte : byte;
    return ("0" + v.toString(16)).slice(-2);
  }).join("");
}

// Central error logging ke sheet
function logSystem(action, details, level = 'INFO') {
  try {
    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const logSheet = db.getSheetByName('Logs');
    if (logSheet) {
      logSheet.appendRow([new Date(), level, action, details]);
    }
  } catch (e) {
    console.error("Gagal menulis ke Logs: " + e.message);
  }
}