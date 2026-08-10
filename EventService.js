/**
 * HAPPY COUPLE CLASS (HCC) - SISTEM ADMIN
 * File: EventService.gs
 * Fungsi: Mengelola pembuatan Event, list event, otomatisasi pembuatan Sheet & Folder Drive
 */

// Helper untuk membuat slug URL (cth: "Wedding Class 5" -> "wedding-class-5")
function createSlug(text) {
  return text.toString().toLowerCase()
    .replace(/\s+/g, '-')           // Ganti spasi dengan -
    .replace(/[^\w\-]+/g, '')       // Hapus karakter non-word
    .replace(/\-\-+/g, '-')         // Ganti multiple - dengan single -
    .replace(/^-+/, '')             // Trim - dari awal teks
    .replace(/-+$/, '');            // Trim - dari akhir teks
}

function createNewEvent(adminToken, eventData) {
  const admin = validateAdminSession(adminToken);
  if (!admin) return { success: false, message: 'Sesi tidak valid atau telah berakhir.' };

  try {
    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const eventsSheet = db.getSheetByName('Events');
    
    // 1. Generate ID dan Slug
    const eventID = Utilities.getUuid();
    let slug = createSlug(eventData.namaEvent);
    
    // Cek apakah slug sudah ada, jika ya tambahkan random string
    const existingData = eventsSheet.getDataRange().getValues();
    const isSlugExists = existingData.some(row => row[2] === slug); // index 2 adalah Slug
    if (isSlugExists) {
      slug = `${slug}-${Math.floor(Math.random() * 1000)}`;
    }

    const sheetDataName = `DATA_${slug}`;
    const linkPublik = `${ScriptApp.getService().getUrl()}?page=event&slug=${slug}`;

    // 2. Buat Folder Drive untuk Bukti Transfer
    // Kita asumsikan ada folder master "HCC_Events" di root drive pembuat script
    let masterFolder;
    const folders = DriveApp.getFoldersByName("HCC_Events_Master");
    if (folders.hasNext()) {
      masterFolder = folders.next();
    } else {
      masterFolder = DriveApp.createFolder("HCC_Events_Master");
    }
    
    // Buat sub-folder untuk event ini dan set akses publik (anyone with link can view)
    // agar gambar bisa dirender di dashboard HTML Admin dengan mudah
    const eventFolder = masterFolder.createFolder(`BuktiTransfer_${slug}`);
    eventFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const folderId = eventFolder.getId();

    // 3. Susun Custom Fields (tambahkan folderId ke config)
    let customFields = eventData.customFields || [];
    let customFieldsConfig = {
      driveFolderId: folderId,
      fields: customFields
    };

    // 4. Buat Sheet Data Pendaftar Baru
    const newDataSheet = db.insertSheet(sheetDataName);
    
    // Susun Header Standar + Custom Fields
    let dynamicHeaders = customFields.map(f => f.label);
    let fullHeaders = [
      'RegistrationID', 'Timestamp', 'TicketType', 
      ...dynamicHeaders, 
      'BuktiTransferURL', 'StatusPembayaran', 'DiverifikasiOleh', 
      'TanggalVerifikasi', 'QRToken', 'QRTerkirim', 'StatusCheckIn', 'WaktuCheckIn'
    ];

    newDataSheet.appendRow(fullHeaders);
    
    // Formatting Header
    const headerRange = newDataSheet.getRange(1, 1, 1, fullHeaders.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#e8f4f8");
    newDataSheet.setFrozenRows(1);
    
    // 5. Simpan ke master sheet Events
    // Sesuai DB_SCHEMA: EventID, NamaEvent, Slug, TanggalEvent, Lokasi, Status, SheetDataName, TicketTypesJSON, CustomFieldsJSON, LinkPublik, DibuatOleh, TanggalDibuat
    eventsSheet.appendRow([
      eventID,
      eventData.namaEvent,
      slug,
      eventData.tanggalEvent,
      eventData.lokasi,
      'Aktif',
      sheetDataName,
      JSON.stringify(eventData.ticketTypes),
      JSON.stringify(customFieldsConfig),
      linkPublik,
      admin.nama,
      new Date()
    ]);

    logSystem('CREATE_EVENT', `Event ${slug} dibuat oleh ${admin.nama}`);

    return { 
      success: true, 
      message: 'Event berhasil dibuat beserta Sheet dan Folder Drive-nya.',
      link: linkPublik
    };

  } catch (error) {
    logSystem('CREATE_EVENT_ERROR', error.message, 'ERROR');
    return { success: false, message: `Gagal membuat event: ${error.message}` };
  }
}

function getEventsList(adminToken) {
  const admin = validateAdminSession(adminToken);
  if (!admin) return { success: false, message: 'Sesi tidak valid.' };

  try {
    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const eventsSheet = db.getSheetByName('Events');
    const data = eventsSheet.getDataRange().getValues();
    
    if (data.length <= 1) return { success: true, data: [] }; // Hanya ada header

    const headers = data[0];
    let events = [];

    for (let i = 1; i < data.length; i++) {
      let eventObj = {};
      headers.forEach((h, idx) => {
        eventObj[h] = data[i][idx];
      });
      events.push(eventObj);
    }
    
    // Urutkan dari yang terbaru dibuat
    events.sort((a, b) => new Date(b.TanggalDibuat) - new Date(a.TanggalDibuat));

    return { success: true, data: events };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function getEventRegistrations(adminToken, eventSlug) {
  const admin = validateAdminSession(adminToken);
  if (!admin) return { success: false, message: 'Sesi tidak valid.' };

  try {
    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const eventsSheet = db.getSheetByName('Events');
    const eventsData = eventsSheet.getDataRange().getValues();
    
    let sheetDataName = '';
    for (let i = 1; i < eventsData.length; i++) {
      if (eventsData[i][2] === eventSlug) { // index 2 = Slug
        sheetDataName = eventsData[i][6]; // index 6 = SheetDataName
        break;
      }
    }

    if (!sheetDataName) throw new Error('Event tidak ditemukan.');

    const dataSheet = db.getSheetByName(sheetDataName);
    const data = dataSheet.getDataRange().getValues();
    
    if (data.length <= 1) return { success: true, data: [], headers: data[0] || [] };

    const headers = data[0];
    let registrations = [];

    for (let i = 1; i < data.length; i++) {
      let regObj = {};
      headers.forEach((h, idx) => {
        regObj[h] = data[i][idx];
      });
      registrations.push(regObj);
    }

    return { success: true, data: registrations, headers: headers };

  } catch (error) {
    return { success: false, message: error.message };
  }
}