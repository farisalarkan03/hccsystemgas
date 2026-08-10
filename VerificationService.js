/**
 * HAPPY COUPLE CLASS (HCC) - SISTEM ADMIN
 * File: VerificationService.gs
 * Fungsi: Verifikasi pembayaran, generate QR Code, kirim Email, dan Check-In Hari-H
 */

function verifyPaymentAndSendQR(adminToken, eventSlug, registrationId) {
  const admin = validateAdminSession(adminToken);
  if (!admin) return { success: false, message: 'Sesi tidak valid.' };

  try {
    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    
    // Cari Event
    const eventsSheet = db.getSheetByName('Events');
    const eventsData = eventsSheet.getDataRange().getValues();
    let event = null;
    
    for (let i = 1; i < eventsData.length; i++) {
      if (eventsData[i][2] === eventSlug) {
        event = {
          name: eventsData[i][1],
          sheetDataName: eventsData[i][6],
          customFieldsJSON: eventsData[i][8]
        };
        break;
      }
    }
    
    if (!event) throw new Error('Event tidak ditemukan.');

    const dataSheet = db.getSheetByName(event.sheetDataName);
    const data = dataSheet.getDataRange().getValues();
    const headers = data[0];
    
    const regIdIndex = headers.indexOf('RegistrationID');
    const statusPayIndex = headers.indexOf('StatusPembayaran');
    let targetRowIndex = -1;
    let customerData = {};

    for (let i = 1; i < data.length; i++) {
      if (data[i][regIdIndex] === registrationId) {
        targetRowIndex = i;
        headers.forEach((h, idx) => customerData[h] = data[i][idx]);
        break;
      }
    }

    if (targetRowIndex === -1) throw new Error('Data pendaftaran tidak ditemukan.');
    if (customerData['StatusPembayaran'] === 'Verified') throw new Error('Pembayaran sudah diverifikasi sebelumnya.');

    // Format token unik menyertakan slug agar mudah diidentifikasi saat Check-In
    const rawHash = computeHash(registrationId); 
    const qrToken = `${eventSlug}::${rawHash.substring(0, 15)}`;
    
    // Generate QR via public API (Bisa diganti dengan library JS internal jika perlu)
    const qrApiUrl = `https://api.qrserver.com/v1/create-qr-code/?size=300x300&data=${encodeURIComponent(qrToken)}&margin=10`;
    const qrBlob = UrlFetchApp.fetch(qrApiUrl).getBlob().setName("HCC_Ticket_QR.png");

    // Cari field email dan nama customer dari custom fields
    let customerEmail = '';
    let customerName = 'Peserta';
    
    try {
      const config = JSON.parse(event.customFieldsJSON);
      const emailField = config.fields.find(f => f.type === 'email');
      const nameField = config.fields.find(f => f.label.toLowerCase().includes('nama'));
      
      if (emailField) customerEmail = customerData[emailField.label];
      if (nameField) customerName = customerData[nameField.label];
    } catch (e) { console.error(e); }

    if (!customerEmail) throw new Error('Tidak ada kolom email pada form ini untuk mengirim tiket.');

    // Ambil Template Email dari Settings
    const settingsSheet = db.getSheetByName('Settings');
    const setValues = settingsSheet.getDataRange().getValues();
    let templateText = '';
    let senderName = 'HCC Admin';
    
    setValues.forEach(row => {
      if (row[0] === 'TEMPLATE_EMAIL_TICKET') templateText = row[1];
      if (row[0] === 'EMAIL_SENDER_NAME') senderName = row[1];
    });

    let emailBody = templateText
      .replace(/{{NAMA}}/g, customerName)
      .replace(/{{EVENT}}/g, event.name);
      
    // Tambahkan HTML minimal agar gambar tampil inline
    let htmlBody = `
      <div style="font-family: sans-serif; color: #333; line-height: 1.5;">
        <p>${emailBody.replace(/\n/g, '<br>')}</p>
        <div style="margin-top: 20px; text-align: center;">
          <img src="cid:qrImage" alt="QR Code Tiket" style="border: 2px solid #ddd; border-radius: 8px; width: 200px;">
          <p style="font-size: 12px; color: #777;">Token: ${qrToken}</p>
        </div>
      </div>
    `;

    MailApp.sendEmail({
      to: customerEmail,
      subject: `E-Ticket Anda: ${event.name}`,
      htmlBody: htmlBody,
      name: senderName,
      inlineImages: { qrImage: qrBlob }
    });

    // Update baris: StatusPembayaran, DiverifikasiOleh, TanggalVerifikasi, QRToken, QRTerkirim
    dataSheet.getRange(targetRowIndex + 1, statusPayIndex + 1).setValue('Verified');
    dataSheet.getRange(targetRowIndex + 1, headers.indexOf('DiverifikasiOleh') + 1).setValue(admin.nama);
    dataSheet.getRange(targetRowIndex + 1, headers.indexOf('TanggalVerifikasi') + 1).setValue(new Date());
    dataSheet.getRange(targetRowIndex + 1, headers.indexOf('QRToken') + 1).setValue(qrToken);
    dataSheet.getRange(targetRowIndex + 1, headers.indexOf('QRTerkirim') + 1).setValue('Y');

    logSystem('VERIFY_PAYMENT', `RegID ${registrationId} diverifikasi oleh ${admin.nama}`);

    return { success: true, message: 'Verifikasi berhasil dan Email e-ticket telah terkirim.' };

  } catch (error) {
    logSystem('VERIFY_ERROR', error.message, 'ERROR');
    return { success: false, message: error.message };
  }
}

function processCheckIn(adminToken, scannedQR) {
  const admin = validateAdminSession(adminToken);
  if (!admin) return { success: false, message: 'Sesi tidak valid.' };

  try {
    // 1. Ekstrak Slug dari Token (Format: slug::hash)
    const parts = scannedQR.split('::');
    if (parts.length !== 2) return { success: false, message: 'Format QR Code tidak valid.' };
    const eventSlug = parts[0];

    const db = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    
    // 2. Cari nama sheet event tersebut
    const eventsSheet = db.getSheetByName('Events');
    const eventsData = eventsSheet.getDataRange().getValues();
    let sheetDataName = '';
    
    for (let i = 1; i < eventsData.length; i++) {
      if (eventsData[i][2] === eventSlug) {
        sheetDataName = eventsData[i][6];
        break;
      }
    }
    
    if (!sheetDataName) return { success: false, message: 'Event tidak ditemukan untuk tiket ini.' };

    const dataSheet = db.getSheetByName(sheetDataName);
    const data = dataSheet.getDataRange().getValues();
    const headers = data[0];
    
    const qrIndex = headers.indexOf('QRToken');
    const checkInIndex = headers.indexOf('StatusCheckIn');
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][qrIndex] === scannedQR) {
        
        // Cek Anti-Reuse
        if (data[i][checkInIndex] === 'Y') {
          return { 
            success: false, 
            message: 'TIKET SUDAH DIGUNAKAN!',
            isUsed: true,
            waktu: data[i][headers.indexOf('WaktuCheckIn')]
          };
        }

        // Lakukan Check-In
        dataSheet.getRange(i + 1, checkInIndex + 1).setValue('Y');
        dataSheet.getRange(i + 1, headers.indexOf('WaktuCheckIn') + 1).setValue(new Date());

        // Kumpulkan info peserta untuk dimunculkan di layar scanner
        let participantInfo = {};
        headers.forEach((h, idx) => {
          if (h !== 'RegistrationID' && h !== 'BuktiTransferURL' && h !== 'QRToken') {
             participantInfo[h] = data[i][idx];
          }
        });

        logSystem('CHECK_IN', `Check-In Berhasil via scanner oleh ${admin.nama} (Token: ${scannedQR})`);
        
        return { 
          success: true, 
          message: 'Check-In Berhasil!', 
          data: participantInfo 
        };
      }
    }

    return { success: false, message: 'QR Code tidak terdaftar di database.' };

  } catch (error) {
    return { success: false, message: `Error Scanner: ${error.message}` };
  }
}