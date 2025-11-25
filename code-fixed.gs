// --- KONFIGURASI UTAMA ---
// Ganti ID Spreadsheet dan ID Folder di bawah ini dengan milik Anda sendiri
const SPREADSHEET_ID = '1bz-PL5rTpEZxcZb5liPhHa7TY_OI-2C7u4CHn5jgbRo'; 
const FOLDER_ID = '1sLJr-wZt_AM6tINwAhqaU_LBB48I6PgE';
const ADMIN_PASSWORD = 'SMKBisaHebat';
const SHEET_NAME = 'Documents';

// --- FUNGSI API (Jantung Aplikasi) ---

function doGet(e) {
  // Menangani permintaan data (GET)
  const action = e.parameter.action;
  
  if (action === 'getDocuments') {
    return sendJSON(getDocuments());
  }
  
  // Pesan default jika link dibuka langsung
  return ContentService.createTextOutput("✅ Backend Berjalan Normal. Silakan gunakan Frontend (HTML) untuk mengakses.");
}

function doPost(e) {
  // Menangani upload, login, hapus (POST)
  try {
    // Parsing data JSON yang dikirim sebagai text/plain
    const data = JSON.parse(e.postData.contents);
    const action = data.action;

    // 1. Fitur Login
    if (action === 'login') {
      if (data.password === ADMIN_PASSWORD) {
        return sendJSON({ success: true, message: "Login Berhasil" });
      } else {
        return sendJSON({ success: false, error: "Password Salah" });
      }
    }
    
    // 2. Fitur Upload
    if (action === 'upload') {
      if (data.password !== ADMIN_PASSWORD) return sendJSON({ success: false, error: "Akses Ditolak" });
      return sendJSON(uploadFile(data));
    }

    // 3. Fitur Hapus
    if (action === 'delete') {
      if (data.password !== ADMIN_PASSWORD) return sendJSON({ success: false, error: "Akses Ditolak" });
      return sendJSON(deleteDocument(data.id, data.fileUrl));
    }

    return sendJSON({ success: false, error: "Aksi tidak dikenal" });
    
  } catch (error) {
    return sendJSON({ success: false, error: "Error Server: " + error.toString() });
  }
}

// --- FUNGSI PEMBANTU (HELPER) ---

// Fungsi agar respon bisa dibaca oleh GitHub/HTML luar (Anti-Blokir CORS)
function sendJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON)
    .setHeader("Access-Control-Allow-Origin", "*");
}

function uploadFile(data) {
  try {
    const folder = DriveApp.getFolderById(FOLDER_ID);
    // Decode File dari Base64
    const blob = Utilities.newBlob(Utilities.base64Decode(data.fileData), data.fileType, data.fileName);
    const file = folder.createFile(blob);
    
    // Set agar bisa dilihat siapa saja (PENTING untuk Preview)
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // Simpan data ke Spreadsheet
    const sheet = getSheet();
    const newRow = [
      Utilities.getUuid(),           // ID Unik
      data.metadata.title,           // Judul
      data.metadata.description,     // Deskripsi
      data.metadata.category,        // Kategori
      data.metadata.year,            // Tahun
      file.getUrl(),                 // Link File
      data.fileName,                 // Nama File Asli
      'admin',                       // Uploader
      new Date().toLocaleString('id-ID', { timeZone: 'Asia/Makassar' }) // Waktu
    ];
    sheet.appendRow(newRow);

    return { success: true };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

function getDocuments() {
  try {
    const sheet = getSheet();
    const rows = sheet.getDataRange().getValues();
    if (rows.length <= 1) return []; // Hanya header

    const documents = [];
    // Loop dari baris kedua sampai akhir
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0]) { // Cek jika ada ID
        documents.push({
          id: rows[i][0],
          title: rows[i][1],
          description: rows[i][2],
          category: rows[i][3],
          year: rows[i][4],
          fileUrl: rows[i][5],
          fileName: rows[i][6],
          uploadedBy: rows[i][7],
          timestamp: rows[i][8]
        });
      }
    }
    // Balik urutan agar yang baru di atas
    return documents.reverse();
  } catch (e) {
    return [];
  }
}

function deleteDocument(id, fileUrl) {
  try {
    const sheet = getSheet();
    const data = sheet.getDataRange().getValues();
    
    // Hapus baris di Spreadsheet
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        sheet.deleteRow(i + 1);
        break;
      }
    }

    // Hapus File di Drive
    try {
      const fileId = fileUrl.match(/[-\w]{25,}/); 
      if (fileId) DriveApp.getFileById(fileId[0]).setTrashed(true);
    } catch (e) {
      // Abaikan jika file drive sudah hilang duluan
    }

    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['ID', 'Title', 'Description', 'Category', 'Year', 'FileURL', 'FileName', 'UploadedBy', 'Timestamp']);
  }
  return sheet;
}