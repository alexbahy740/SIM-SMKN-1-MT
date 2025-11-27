/**
 * CONFIGURATION
 * Masukkan ID Folder Drive dan ID Spreadsheet di sini
 */
const CONFIG = {
  FOLDER_ID: "1_W9zQ_v6sqoFQUbHm5OZbujDth2H--gt",
  SHEET_ID: "18rxBMO6mIJyDJ1XE84tygeDOLQFDXqhMyeqSFNkheNo",
  ADMIN_PASS: "SMKBisaHebat",
  SHEET_NAME: "Metadata_Dokumen"
};

/**
 * Setup Awal: Jalankan fungsi ini sekali untuk membuat Sheet header jika belum ada
 */
function setupSheet() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    // Header: ID, Nama File, Kategori, URL Download, Tanggal, Uploader, MIME Type
    sheet.appendRow(["ID", "Nama Dokumen", "Kategori", "Link Download", "Link View", "Tanggal Upload", "Uploader", "Type"]);
  }
}

/**
 * Handle GET Requests (Untuk mengambil data)
 */
function doGet(e) {
  return handleResponse(() => {
    const action = e.parameter.action || "getDocuments";
    
    if (action === "getDocuments") {
      return getDocuments();
    }
    return { status: "error", message: "Unknown action" };
  });
}

/**
 * Handle POST Requests (Untuk Upload, Hapus, Login)
 */
function doPost(e) {
  return handleResponse(() => {
    const data = JSON.parse(e.postData.contents);
    
    if (data.action === "login") {
      if (data.password === CONFIG.ADMIN_PASS) {
        return { status: "success", token: "valid_admin_token" };
      } else {
        throw new Error("Password salah!");
      }
    }

    if (data.action === "upload") {
      return uploadDocument(data);
    }

    if (data.action === "delete") {
      return deleteDocument(data);
    }
    
    return { status: "error", message: "Unknown action" };
  });
}

/**
 * Helper: Format Response JSON & CORS
 */
function handleResponse(callback) {
  try {
    const result = callback();
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Fungsi: Upload Dokumen
 */
function uploadDocument(data) {
  // Validasi sederhana (di real world gunakan token yang lebih aman)
  if (data.token !== "valid_admin_token") throw new Error("Unauthorized");

  const folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
  const contentType = data.mimeType || "application/pdf";
  const blob = Utilities.newBlob(Utilities.base64Decode(data.fileData), contentType, data.fileName);
  
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  const fileUrl = file.getDownloadUrl(); // Link direct download (kadang perlu tweak untuk PDF)
  const viewUrl = file.getUrl(); // Link preview Drive

  // Simpan Metadata ke Sheet
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  const timestamp = new Date();
  const fileId = file.getId();

  sheet.appendRow([
    fileId,
    data.fileName,
    data.category,
    fileUrl,
    viewUrl,
    Utilities.formatDate(timestamp, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
    data.uploader,
    contentType
  ]);

  return { status: "success", message: "File berhasil diupload", fileId: fileId };
}

/**
 * Fungsi: Hapus Dokumen
 */
function deleteDocument(data) {
  if (data.token !== "valid_admin_token") throw new Error("Unauthorized");

  // Hapus dari Drive
  try {
    const file = DriveApp.getFileById(data.fileId);
    file.setTrashed(true);
  } catch (e) {
    // Lanjut jika file drive sudah hilang, kita hanya perlu bersihkan sheet
  }

  // Hapus dari Sheet
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  const dataValues = sheet.getDataRange().getValues();
  
  // Find row index (loop backwards is safer for deletion)
  for (let i = dataValues.length - 1; i >= 0; i--) {
    if (dataValues[i][0] == data.fileId) {
      sheet.deleteRow(i + 1);
      return { status: "success", message: "Dokumen dihapus" };
    }
  }

  return { status: "error", message: "Data tidak ditemukan di database" };
}

/**
 * Fungsi: Ambil Daftar Dokumen
 */
function getDocuments() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  
  if (!sheet) {
    setupSheet();
    sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  }

  const data = sheet.getDataRange().getValues();
  const headers = data.shift(); // Hapus header
  
  // Format menjadi Array of Objects
  const formattedData = data.map(row => ({
    id: row[0],
    name: row[1],
    category: row[2],
    downloadUrl: row[3],
    viewUrl: row[4],
    date: row[5],
    uploader: row[6],
    type: row[7]
  }));

  return { status: "success", data: formattedData };
}