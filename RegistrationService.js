/**
 * HAPPY COUPLE CLASS (HCC) - SISTEM ADMIN
 * File: RegistrationService.gs
 * Fungsi: Memproses form pendaftaran customer, cek kuota, dan upload bukti transfer
 */

function submitRegistration(eventSlug, registrationData) {
  // Menggunakan LockService agar jika ada 2 orang submit bersamaan untuk tiket terakhir,
  // sistem akan memprosesnya satu per satu untuk mencegah overselling.
  const lock = LockService.getScriptLock();
  
  try {
    // Tunggu maksimal 15 detik untuk mendapatkan antrean lock
    if (!lock.tryLock(15000)) {
      return { success: false, message: 'Sistem sedang sibuk memproses pendaftar lain. Silakan coba beberapa detik lagi.' };
    }

    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const eventsSheet = db.getSheetByName('Events');
    const eventsData = eventsSheet.getDataRange().getValues();
    const eventHeaders = eventsData[0];
    
    let eventRowIndex = -1;
    let event = {};

    for (let i = 1; i < eventsData.length; i++) {
      if (eventsData[i][2] === eventSlug) { // Index 2 adalah Slug
        eventRowIndex = i;
        eventHeaders.forEach((header, index) => {
          event[header] = eventsData[i][index];
        });
        break;
      }
    }

    if (eventRowIndex === -1) throw new Error('Event tidak ditemukan.');
    if (event.Status !== 'Aktif') throw new Error('Pendaftaran untuk event ini ditutup/belum dibuka.');

    let ticketTypes = JSON.parse(event.TicketTypesJSON);
    let selectedTicketIndex = ticketTypes.findIndex(t => t.nama === registrationData.ticketType);
    
    if (selectedTicketIndex === -1) throw new Error('Tipe tiket tidak valid.');
    
    let selectedTicket = ticketTypes[selectedTicketIndex];
    if (selectedTicket.terjual >= selectedTicket.kuota) {
      throw new Error(`Maaf, kuota untuk tiket ${selectedTicket.nama} sudah habis.`);
    }

    let eventConfig = JSON.parse(event.CustomFieldsJSON);
    let driveFolderId = eventConfig.driveFolderId;
    let fileUrl = "";

    if (registrationData.fileBase64 && registrationData.fileName) {
      const folder = DriveApp.getFolderById(driveFolderId);
      const contentType = registrationData.fileBase64.substring(5, registrationData.fileBase64.indexOf(';'));
      const bytes = Utilities.base64Decode(registrationData.fileBase64.split(',')[1]);
      const blob = Utilities.newBlob(bytes, contentType, registrationData.fileName);
      
      const file = folder.createFile(blob);
      fileUrl = file.getUrl();
    } else {
      throw new Error('Bukti transfer wajib dilampirkan.');
    }

    const registrationId = Utilities.getUuid();
    const timestamp = new Date();
    const dataSheet = db.getSheetByName(event.SheetDataName);
    const dataHeaders = dataSheet.getRange(1, 1, 1, dataSheet.getLastColumn()).getValues()[0];
    
    let newRow = new Array(dataHeaders.length).fill('');
    
    // Set kolom standar awal
    newRow[dataHeaders.indexOf('RegistrationID')] = registrationId;
    newRow[dataHeaders.indexOf('Timestamp')] = timestamp;
    newRow[dataHeaders.indexOf('TicketType')] = registrationData.ticketType;
    
    // Set kolom dinamis berdasarkan custom fields
    eventConfig.fields.forEach(field => {
      let colIndex = dataHeaders.indexOf(field.label);
      if (colIndex !== -1 && registrationData.customData[field.label] !== undefined) {
        newRow[colIndex] = registrationData.customData[field.label];
      }
    });

    // Set kolom standar akhir
    newRow[dataHeaders.indexOf('BuktiTransferURL')] = fileUrl;
    newRow[dataHeaders.indexOf('StatusPembayaran')] = 'Pending';
    newRow[dataHeaders.indexOf('QRToken')] = '';
    newRow[dataHeaders.indexOf('QRTerkirim')] = 'N';
    newRow[dataHeaders.indexOf('StatusCheckIn')] = 'N';
    newRow[dataHeaders.indexOf('WaktuCheckIn')] = '';

    // 1. Simpan ke sheet pendaftar
    dataSheet.appendRow(newRow);

    // 2. Update kuota tiket di master Events sheet
    ticketTypes[selectedTicketIndex].terjual += 1;
    eventsSheet.getRange(eventRowIndex + 1, eventHeaders.indexOf('TicketTypesJSON') + 1).setValue(JSON.stringify(ticketTypes));

    logSystem('REGISTRATION_SUCCESS', `Pendaftar baru ${registrationId} untuk event ${eventSlug}`);

    return { success: true, message: 'Pendaftaran berhasil. Silakan cek status Anda secara berkala.' };

  } catch (error) {
    logSystem('REGISTRATION_ERROR', `Gagal daftar ${eventSlug}: ${error.message}`, 'ERROR');
    return { success: false, message: error.message };
  } finally {
    // Pastikan antrean selalu dilepas walau terjadi error
    lock.releaseLock();
  }
}