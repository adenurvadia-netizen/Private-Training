function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle("Geoaccess | Private Training")
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** * Mencek apakah email dan nama terdaftar di Sheet1
 */
function cekEmailRegistrasi(emailUser, namaUser) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Sheet1"); 
  const data = sheet.getDataRange().getValues();
  
  const searchEmail = emailUser.toLowerCase().trim();
  const searchNama = namaUser.toLowerCase().trim();

  // Mencari dari data terbaru (paling bawah)
  for (let i = data.length - 1; i >= 1; i--) {
    const emailSheet = data[i][4] ? data[i][4].toString().toLowerCase().trim() : "";
    const namaSheet = data[i][3] ? data[i][3].toString().toLowerCase().trim() : "";
    
    if (emailSheet === searchEmail && namaSheet === searchNama) {
      return {
        nama: data[i][3],
        tutor: data[i][1]
      };
    }
  }
  return null; 
}

/**
 * Memproses pendaftaran ke database dan kalender
 */
function prosesPendaftaran(nama, email, namaTutor, jadwalGabungan, topik, software) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetLog = ss.getSheetByName("Sheet1");
  const sheetTutor = ss.getSheetByName("Data Tutor");

  // 1. Ambil Email Tutor dari sheet 'Data Tutor'
  const dataTutor = sheetTutor.getDataRange().getValues();
  let emailTutor = "";
  for (let i = 0; i < dataTutor.length; i++) {
    if (dataTutor[i][0] == namaTutor) {
      emailTutor = dataTutor[i][1];
      break;
    }
  }

  // 2. Update data di Sheet1 (Kolom Software, Jadwal, dan Topik)
  const dataLog = sheetLog.getDataRange().getValues();
  const searchEmail = email.toLowerCase().trim();
  for (let j = dataLog.length - 1; j >= 1; j--) {
    if (dataLog[j][4].toString().toLowerCase().trim() === searchEmail) {
      const row = j + 1;
      sheetLog.getRange(row, 8).setValue(software);   // Kolom H (Software)
      sheetLog.getRange(row, 10).setValue(jadwalGabungan); // Kolom J (Jadwal)
      sheetLog.getRange(row, 12).setValue(topik);    // Kolom L (Topik)
      break;
    }
  }

  // 3. Integrasi Google Calendar
  if (emailTutor) {
    try {
      const cal = CalendarApp.getDefaultCalendar();
      const arraySesi = jadwalGabungan.split(" | ");
      
      // FORMAT JUDUL EVENT SESUAI PERMINTAAN
      const eventTitle = "Private Training: " + nama + " (" + software + ")";

      arraySesi.forEach(sesi => {
        try {
          // Parsing string sesi: "2026-02-15 @ 08:00 (2 Jam)"
          const cleanSesi = sesi.split(" (")[0]; 
          const [tgl, jam] = cleanSesi.split(" @ ");
          const durasiMatch = sesi.match(/\((\d+)\s*Jam\)/i) || sesi.match(/\((\d+)\s*h\)/i);
          const durasi = durasiMatch ? parseInt(durasiMatch[1]) : 1;

          const startDateTime = new Date(tgl + "T" + jam + ":00");
          const endDateTime = new Date(startDateTime.getTime() + (durasi * 60 * 60 * 1000));

          const deskripsi = `Geoaccess Private Training\n\n` +
                            `👤 Peserta: ${nama}\n` +
                            `💻 Software: ${software}\n` +
                            `📚 Topik: ${topik}\n` +
                            `⏱️ Durasi: ${durasi} Jam`;

          // VALIDASI EMAIL UNTUK MENCEGAH MAIL DELIVERY SUBSYSTEM (SPAM)
          let guestList = [];
          if (email && email.includes("@")) guestList.push(email);
          if (emailTutor && emailTutor.includes("@")) guestList.push(emailTutor);

          const eventOptions = {
            description: deskripsi,
            sendInvites: true // Mengirim email sebagai penanda/undangan event
          };

          if (guestList.length > 0) {
            eventOptions.guests = guestList.join(",");
          }

          cal.createEvent(eventTitle, startDateTime, endDateTime, eventOptions);

        } catch (e) { Logger.log("Gagal membuat sesi: " + e.message); }
      });
    } catch (e) { Logger.log("Error Kalender: " + e.message); }
  }
  return "Sukses";
}