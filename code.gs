// ===================================================================
// 1. KONFIGURASI APLIKASI
// ===================================================================

// Ganti dengan ID Spreadsheet Anda
const SHEET_ID = 'UBAH DENGAN SPREADSHEET ID'; 
const SHEET_NAME = 'Pengaduan';
const SHEET_CONFIG = 'Kategori'; // Sheet untuk simpan Kategori & Password Admin

// Ganti dengan ID Folder Google Drive (Pastikan folder ini "Anyone with link" -> Viewer)
const FOLDER_ID = 'UBAH DENGAN FOLDER ID';

// Ganti dengan Email Admin Sekolah (Untuk menerima notifikasi laporan masuk)
const ADMIN_EMAIL = 'UBAH DENGAN EMAIL';

// ===================================================================
// 2. FUNGSI UTAMA (DO GET)
// ===================================================================

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Sistem Pengaduan Masyarakat Sekolah')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

// ===================================================================
// 3. FUNGSI DATABASE & HELPER
// ===================================================================

function setupInitialData() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // Header Kolom (Pastikan urutan ini jangan diubah)
    sheet.appendRow([
      'ID', 'Tanggal', 'Nama', 'Nomor HP', 'Kategori', 
      'Isi Pengaduan', 'Anonim', 'Status', 'Foto Bukti', 
      'Tanggapan Admin', 'Email Pelapor' 
    ]);
    sheet.getRange(1, 1, 1, 11).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getConfigSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_CONFIG);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_CONFIG);
    // Setup Default Config
    sheet.getRange('A1').setValue('Daftar Kategori').setFontWeight('bold');
    sheet.getRange('B1').setValue('Password Admin').setFontWeight('bold');
    // Default Data
    const defaultKategori = [['Sarana Prasarana'], ['Akademik'], ['Kesiswaan'], ['Layanan Publik'], ['Bullying/Kekerasan']];
    sheet.getRange(2, 1, defaultKategori.length, 1).setValues(defaultKategori);
    sheet.getRange('B2').setValue('admin123'); // Password Default
  }
  return sheet;
}

function generateId() {
  // Format: ADU-TIMESTAMP-ACAK (Contoh: ADU-1736-XYZ)
  const randomStr = Math.random().toString(36).substring(2, 5).toUpperCase();
  const timestamp = Date.now().toString().substring(6, 10); 
  return 'ADU-' + timestamp + randomStr;
}

function formatTanggal(dateObj) {
  if (!dateObj) return '-';
  // Format: DD/MM/YYYY HH:mm
  return Utilities.formatDate(new Date(dateObj), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
}

function kirimEmail(to, subject, htmlBody) {
  try {
    MailApp.sendEmail({
      to: to,
      subject: subject,
      htmlBody: htmlBody,
      name: "Sistem Pengaduan Sekolah"
    });
  } catch (e) {
    console.log("Gagal kirim email: " + e.toString());
  }
}

// ===================================================================
// 4. FUNGSI PUBLIK (FORM & LIST)
// ===================================================================

function getDaftarKategori() {
  const sheet = getConfigSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  return data.filter(String);
}

function simpanPengaduan(data) {
  try {
    // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
    const sheet = setupInitialData();
    const id = generateId(); // Membuat ID Unik
    const tanggal = new Date();
    let fotoUrl = '-';

    // ==========================================
    // 1. PROSES UPLOAD FOTO KE GOOGLE DRIVE
    // ==========================================
    if (data.fileData && data.fileName && data.mimeType) {
      try {
        // Decode data gambar dari Base64
        const decoded = Utilities.base64Decode(data.fileData);
        const blob = Utilities.newBlob(decoded, data.mimeType, "Foto_" + id);
        
        // Simpan ke Folder Drive
        const folder = DriveApp.getFolderById(FOLDER_ID);
        const file = folder.createFile(blob);
        
        // Atur izin file agar bisa dilihat publik (Anyone with link -> Viewer)
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

        // Menggunakan domain lh3.googleusercontent.com agar gambar bisa tampil di tag <img>
        fotoUrl = "https://lh3.googleusercontent.com/d/" + file.getId();

      } catch (e) {
        return { success: false, message: 'Gagal upload gambar (Cek ID Folder): ' + e.toString() };
      }
    }
    
    // ==========================================
    // 2. SIMPAN DATA KE GOOGLE SHEET
    // ==========================================
    sheet.appendRow([
      id,                                           // Kolom A: ID
      tanggal,                                      // Kolom B: Tanggal
      data.anonim === 'true' ? 'Anonim' : data.nama,// Kolom C: Nama
      data.anonim === 'true' ? '-' : data.nomorHp,  // Kolom D: No HP
      data.kategori,                                // Kolom E: Kategori
      data.isiPengaduan,                            // Kolom F: Isi
      data.anonim,                                  // Kolom G: Status Anonim
      'Belum Diproses',                             // Kolom H: Status Awal
      fotoUrl,                                      // Kolom I: Link Foto
      '',                                           // Kolom J: Tanggapan (Kosong dulu)
      data.email || '-'                             // Kolom K: Email Pelapor
    ]);

    // ==========================================
    // 3. KIRIM NOTIFIKASI EMAIL
    // ==========================================
    try {
      // A. Kirim Notifikasi ke Admin Sekolah
      const adminSubject = `[Laporan Baru] ${data.kategori} - ${id}`;
      const adminBody = `
        <h3>Laporan Baru Masuk</h3>
        <p><b>ID Tiket:</b> ${id}</p>
        <p><b>Kategori:</b> ${data.kategori}</p>
        <p><b>Pelapor:</b> ${data.anonim === 'true' ? 'Anonim' : data.nama}</p>
        <p><b>Isi Laporan:</b><br/>${data.isiPengaduan}</p>
        <p><a href="${fotoUrl}" target="_blank">Lihat Bukti Foto</a></p>
        <hr/>
        <p><i>Silakan login ke dashboard admin untuk menindaklanjuti.</i></p>
      `;
      kirimEmail(ADMIN_EMAIL, adminSubject, adminBody);

      // B. Kirim Auto-Reply ke Pelapor (Jika email diisi valid)
      if (data.email && data.email.includes('@')) {
         const pelaporSubject = `[Tanda Terima] Laporan Pengaduan ID: ${id}`;
         const pelaporBody = `
           <div style="font-family: Arial, sans-serif; padding: 20px; border: 1px solid #e5e7eb; border-radius: 8px; max-width: 600px;">
             <h2 style="color: #1e40af; margin-top: 0;">Laporan Diterima</h2>
             <p>Halo, laporan pengaduan Anda telah berhasil masuk ke sistem kami.</p>
             
             <div style="background-color: #f3f4f6; padding: 15px; border-radius: 6px; margin: 20px 0; border-left: 4px solid #3b82f6;">
               <p style="margin: 0; font-size: 0.9em; color: #4b5563;">ID Tiket Anda:</p>
               <h1 style="margin: 5px 0; color: #111827; letter-spacing: 1px;">${id}</h1>
             </div>

             <table style="width: 100%; border-collapse: collapse; font-size: 0.9em; margin-bottom: 20px;">
               <tr><td style="padding: 5px 0; color: #6b7280; width: 100px;">Tanggal</td><td>: ${formatTanggal(tanggal)}</td></tr>
               <tr><td style="padding: 5px 0; color: #6b7280;">Kategori</td><td>: ${data.kategori}</td></tr>
             </table>

             <p style="font-size: 0.9em; color: #b45309; background-color: #fffbeb; padding: 10px; border-radius: 4px;">
               <strong>PENTING:</strong> Simpan ID Tiket di atas. Anda dapat menggunakannya untuk melacak status/respon laporan melalui menu <b>Tracking</b> di website.
             </p>
             
             <hr style="border: 0; border-top: 1px solid #eee; margin: 20px 0;">
             <p style="font-size: 0.8em; color: #9ca3af; text-align: center;">Email ini dikirim otomatis oleh Sistem Pengaduan Sekolah.</p>
           </div>
         `;
         kirimEmail(data.email, pelaporSubject, pelaporBody);
      }
    } catch (emailError) {
      console.log("Gagal kirim email: " + emailError.toString());
    }

    // ==========================================
    // 4. KEMBALIKAN RESPONS SUKSES + ID
    // ==========================================
    return { 
      success: true, 
      message: 'Pengaduan berhasil disimpan!', 
      id: id 
    };

  } catch (error) {
    return { success: false, message: 'Error Server: ' + error.toString() };
  }
}

function getPengaduanPublik() {
  try {
    // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
    const sheet = setupInitialData();
    if (sheet.getLastRow() <= 1) return [];
    
    const data = sheet.getDataRange().getValues();
    const result = [];
    
    // Loop dari baris 2 (Data)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      // Ambil hanya data yang valid
      if(row[0] && row[5]) {
         result.push({
            id: row[0], // Untuk key
            tanggal: formatTanggal(row[1]),
            kategori: row[4],
            ringkasan: row[5].length > 100 ? row[5].substring(0, 100) + '...' : row[5],
            status: row[7],
            fotoUrl: row[8],
            tanggapan: row[9]
         });
      }
    }
    return result.reverse(); // Tampilkan yang terbaru di atas
  } catch (e) {
    return [];
  }
}

// ===================================================================
// 5. FUNGSI TRACKING (Cek Status)
// ===================================================================

function cariStatusPengaduan(idTiket) {
  try {
    // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
    const sheet = setupInitialData();
    const data = sheet.getDataRange().getValues();
    const searchId = idTiket.toString().trim().toUpperCase();
    
    for (let i = 1; i < data.length; i++) {
      // Kolom 0 adalah ID
      if (data[i][0].toString().trim().toUpperCase() === searchId) {
        const row = data[i];
        return {
          success: true,
          data: {
            id: row[0],
            tanggal: formatTanggal(row[1]),
            nama: row[6] === 'true' ? 'Anonim' : row[2],
            kategori: row[4],
            isi: row[5],
            status: row[7],
            foto: row[8],
            tanggapan: row[9] || 'Belum ada tanggapan.'
          }
        };
      }
    }
    return { success: false, message: 'ID Tiket tidak ditemukan.' };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}

// ===================================================================
// 6. FUNGSI ADMIN
// ===================================================================

function loginAdmin(password) {
  const sheet = getConfigSheet();
  const storedPass = sheet.getRange('B2').getValue().toString();
  if (password === storedPass) {
    return { success: true };
  } else {
    return { success: false, message: 'Password salah!' };
  }
}

function getPengaduanAdmin() {
  // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
  const sheet = setupInitialData();
  if (sheet.getLastRow() <= 1) return [];
  
  const data = sheet.getDataRange().getValues();
  const result = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    result.push({
      id: row[0],
      tanggal: formatTanggal(row[1]),
      nama: row[2],
      nomorHp: row[3],
      kategori: row[4],
      isiPengaduan: row[5],
      anonim: row[6],
      status: row[7],
      fotoUrl: row[8],
      tanggapan: row[9],
      email: row[10]
    });
  }
  return result.reverse();
}

function updateStatus(id) {
  // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
  const sheet = setupInitialData();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.getRange(i + 1, 8).setValue('Sudah Diproses');
      // Kirim Notifikasi Selesai ke Email Pelapor
      const emailPelapor = data[i][10];
      if (emailPelapor && emailPelapor.includes('@')) {
         const body = `
           <h3>Laporan Selesai</h3>
           <p>Laporan Anda dengan ID <b>${id}</b> telah ditandai <b>SELESAI</b>.</p>
           <p>Terima kasih telah membantu sekolah menjadi lebih baik.</p>
         `;
         kirimEmail(emailPelapor, `[Status Update] Tiket ${id} Selesai`, body);
      }
      return { success: true };
    }
  }
  return { success: false, message: 'Data tidak ditemukan' };
}

function hapusPengaduan(id) {
  // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
  const sheet = setupInitialData();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, message: 'Data tidak ditemukan' };
}

function simpanTanggapanAdmin(id, isiTanggapan) {
  try {
    // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
    const sheet = setupInitialData();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        // Simpan Tanggapan di Kolom J (Index 9)
        sheet.getRange(i + 1, 10).setValue(isiTanggapan);
        // Otomatis ubah status jadi Sudah Diproses
        sheet.getRange(i + 1, 8).setValue('Sudah Diproses');
        // Kirim Email Balasan ke Pelapor
        const emailPelapor = data[i][10];
        if (emailPelapor && emailPelapor.includes('@')) {
           const body = `
             <h3>Tanggapan Admin Sekolah</h3>
             <p>Laporan ID: <b>${id}</b></p>
             <div style="background-color: #f0fdf4; padding: 15px; border-left: 5px solid #16a34a;">
               <b>Respon:</b><br/>
               "${isiTanggapan}"
             </div>
           `;
           kirimEmail(emailPelapor, `[Tanggapan] Tiket ${id}`, body);
        }
        
        return { success: true };
      }
    }
    return { success: false, message: 'Data tidak ditemukan' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

// ===================================================================
// FITUR EKSPOR EXCEL
// ===================================================================

function generateExcelAdmin() {
  // Kita set default type 'laporan_pengaduan'
  return generateExcel('laporan_pengaduan', {});
}

function generateExcel(type, filters) {
  try {
    // 1. Membuat Spreadsheet baru sementara
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss');
    var fileName = "Export_" + type + "_" + timestamp;
    var ss = SpreadsheetApp.create(fileName);
    var sheet = ss.getActiveSheet();

    // 2. Mengambil data
    var data = getExportData(type, filters);
    var headers = [];

    // 3. Definisi Header Laporan Pengaduan
    if (type === 'laporan_pengaduan') {
      headers = [
        "No", 
        "ID Tiket", 
        "Tanggal Masuk", 
        "Nama Pelapor", 
        "Nomor HP", 
        "Email", 
        "Kategori", 
        "Isi Pengaduan", 
        "Status", 
        "Tanggapan Sekolah"
      ];
    }

    // 4. Menulis Header
    sheet.appendRow(headers);
    // Styling Header (Kuning, Bold, Border)
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold')
               .setBackground('#FFFF00')
               .setBorder(true, true, true, true, true, true)
               .setHorizontalAlignment('center')
               .setVerticalAlignment('middle');

    // 5. Menulis Data
    if (data && data.length > 0) {
      // Mulai tulis dari baris ke-2
      sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
      // Auto Resize Kolom
      sheet.autoResizeColumns(1, headers.length);
    }
    
    // 6. Atur Izin File (Agar bisa didownload script)
    var fileId = ss.getId();
    var file = DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // 7. Generate Link Download .xlsx
    var downloadUrl = "https://docs.google.com/spreadsheets/d/" + fileId + "/export?format=xlsx";

    return { 
      success: true, 
      url: downloadUrl,
      filename: fileName + ".xlsx"
    };

  } catch (e) {
    return { 
      success: false, 
      message: 'Gagal ekspor: ' + e.toString() 
    };
  }
}

function getExportData(type, filters) {
  var result = [];
  
  if (type === 'laporan_pengaduan') {
    // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
    var sheet = setupInitialData();
    var lastRow = sheet.getLastRow();
    
    if (lastRow > 1) {
      var data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
      
      // Loop data untuk diformat
      for (var i = 0; i < data.length; i++) {
        var row = data[i];
        
        var no = i + 1;
        var id = row[0];
        var tanggal = formatTanggal(row[1]); 
        var nama = row[6] === 'true' ? 'Anonim' : row[2]; 
        var hp = row[6] === 'true' ? '-' : row[3];
        var email = row[10] || '-';
        var kategori = row[4];
        var isi = row[5];
        var status = row[7];
        var tanggapan = row[9] || '-';

        // Push ke array hasil (Urutan harus sama dengan headers di generateExcel)
        result.push([
          no,
          id,
          tanggal,
          nama,
          "'" + hp, // Tambah kutip satu agar HP tidak jadi angka ilmiah di Excel
          email,
          kategori,
          isi,
          status,
          tanggapan
        ]);
      }
    }
  }
  return result;
}

// ===================================================================
// FUNGSI KHUSUS: MEMPERBAIKI LINK FOTO YANG RUSAK (EXPIRED)
// ===================================================================
function perbaikiLinkLama() {
  // REVISI: Menggunakan setupInitialData() menggantikan getSheet()
  const sheet = setupInitialData();
  const data = sheet.getDataRange().getValues();
  
  // Loop dari baris ke-2 (Data)
  for (let i = 1; i < data.length; i++) {
    const urlLama = data[i][8]; // Kolom I (Index 8) adalah Foto Bukti
    
    // Cek apakah url berisi format lama "uc?export=view"
    if (urlLama && urlLama.includes("drive.google.com/uc?export=view")) {
      try {
        const idFile = urlLama.split('id=')[1];
        if (idFile) {
          const urlBaru = "https://lh3.googleusercontent.com/d/" + idFile;
          sheet.getRange(i + 1, 9).setValue(urlBaru);
          console.log(`Baris ${i + 1} diperbarui: ${urlBaru}`);
        }
      } catch (e) {
        console.log(`Gagal update baris ${i + 1}: ${e.toString()}`);
      }
    }
  }
}