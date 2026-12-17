/**
 * ============================================================================
 * SISTEM INFORMASI & DATABASE IPM-P KOTA STUDI JAYAPURA (SIP-IPMP)
 * File: Code.gs (Backend Controller, Google Sheets & Google Drive Media)
 * Admin Master & System Architect: Roys Wanimbo
 * ============================================================================
 */

// Akun Singkat (Username & Password)
const ROLE_CREDENTIALS = {
  master: {
    pass: "roys",
    allowedKorwil: "ALL",
    canEditOrg: true,
    canManageMedia: true,
  },
  admin: {
    pass: "ipmp",
    allowedKorwil: "ALL",
    canEditOrg: true,
    canManageMedia: true,
  },
  ketua: {
    pass: "1111",
    allowedKorwil: null,
    canEditOrg: false,
    canManageMedia: false,
  },
  sekre: {
    pass: "2222",
    allowedKorwil: null,
    canEditOrg: false,
    canManageMedia: false,
  },
  k1: {
    pass: "k1",
    allowedKorwil: "Korwil 1: Abe - Kotaraja",
    canEditOrg: false,
    canManageMedia: false,
  },
  k2: {
    pass: "k2",
    allowedKorwil: "Korwil 2: Expo - Waena",
    canEditOrg: false,
    canManageMedia: false,
  },
  k3: {
    pass: "k3",
    allowedKorwil: "Korwil 3: Entrop",
    canEditOrg: false,
    canManageMedia: false,
  },
  k4: {
    pass: "k4",
    allowedKorwil: "Korwil 4: Sentani",
    canEditOrg: false,
    canManageMedia: false,
  },
};

const SHEET_MEMBERS = "Database_Anggota";
const SHEET_PROFILE = "Profil_Organisasi";
const SHEET_MEDIA = "Media_Publikasi";
const DRIVE_FOLDER_NAME = "SIP_IPMP_Jayapura_Media";

/**
 * Handler GET (Web App HTML & JSON API)
 */
function doGet(e) {
  setupSheetsIfNotExist();
  if (e && e.parameter && e.parameter.action === "getInitialData") {
    return ContentService.createTextOutput(
      JSON.stringify(getInitialData()),
    ).setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("IPM-P Jayapura | Portal Resmi & SIP-IPMP")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

/**
 * Handler POST (Akses dari luar iframe / Live Server / VS Code)
 */
function doPost(e) {
  setupSheetsIfNotExist();
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    let result = { success: false, message: "Aksi tidak dikenali." };

    if (action === "saveMemberToSheet") {
      result = saveMemberToSheet(body.payload, body.roleKey);
    } else if (action === "deleteMemberFromSheet") {
      result = deleteMemberFromSheet(body.memberId, body.roleKey);
    } else if (action === "saveOrgProfileToSheet") {
      result = saveOrgProfileToSheet(body.profileObj, body.roleKey);
    } else if (action === "saveMediaPostToSheet") {
      result = saveMediaPostToSheet(body.payload, body.roleKey);
    } else if (action === "deleteMediaPostFromSheet") {
      result = deleteMediaPostFromSheet(body.postId, body.roleKey);
    } else if (action === "uploadFileToDrive") {
      result = uploadFileToDrive(body.fileName, body.mimeType, body.base64Data);
    }

    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(
      ContentService.MimeType.JSON,
    );
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({
        success: false,
        message: "Error server: " + err.message,
      }),
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Inisialisasi Sheet & Folder Drive secara otomatis
 */
function setupSheetsIfNotExist() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Sheet Database_Anggota (termasuk kolom Foto)
  let memberSheet = ss.getSheetByName(SHEET_MEMBERS);
  if (!memberSheet) {
    memberSheet = ss.insertSheet(SHEET_MEMBERS);
    memberSheet.appendRow([
      "ID_Anggota",
      "Nama_Lengkap",
      "Kategori",
      "Wilayah_Korwil",
      "Jenjang_Profesi",
      "Kampus_Instansi",
      "Jurusan_Keahlian",
      "Angkatan",
      "No_WA",
      "Alamat_Domisili",
      "Foto_URL",
      "Terakhir_Update",
    ]);
    memberSheet
      .getRange("A1:L1")
      .setFontWeight("bold")
      .setBackground("#0A2540")
      .setFontColor("#ffffff");
    memberSheet.setFrozenRows(1);

    memberSheet.appendRow([
      "IPMP-2025-001",
      "Roys Wanimbo",
      "Senior / Intelektual",
      "Korwil 2: Expo - Waena",
      "Admin Master & System Architect",
      "Uningrat Papua",
      "Informatika",
      2022,
      "081248001122",
      "Perumnas 3 Waena, Jayapura",
      "",
      new Date(),
    ]);
  }

  // 2. Sheet Profil_Organisasi (Visi, Misi & Struktur + Foto Pengurus)
  let profileSheet = ss.getSheetByName(SHEET_PROFILE);
  if (!profileSheet) {
    profileSheet = ss.insertSheet(SHEET_PROFILE);
    profileSheet.appendRow(["Key", "JSON_Value", "Updated_At"]);
    profileSheet
      .getRange("A1:C1")
      .setFontWeight("bold")
      .setBackground("#0F172A")
      .setFontColor("#ffffff");

    const defaultProfile = {
      periode: "Periode Kepengurusan 2025 - 2027",
      visi: "Mewujudkan Pelajar dan Mahasiswa Pirime di Kota Studi Jayapura yang Cerdas, Berintegritas, serta Bersatu Membangun Daerah.",
      misi: [
        "Menghimpun dan mempererat persaudaraan pelajar dan mahasiswa Pirime di 4 wilayah Korwil Jayapura.",
        "Meningkatkan kapasitas akademik, kepemimpinan, dan literasi digital kader IPM-P.",
        "Membangun database keanggotaan yang akurat dari pendiri, senior, alumni, hingga anggota aktif.",
      ],
      struktur: [
        {
          jabatan: "Ketua Umum IPM-P",
          nama: "Ketua Terpilih IPM-P",
          korwil: "Pengurus Pusat",
          foto: "",
        },
        {
          jabatan: "Sekretaris Umum",
          nama: "Sekretaris IPM-P",
          korwil: "Pengurus Pusat",
          foto: "",
        },
        {
          jabatan: "Admin Master & IT",
          nama: "Roys Wanimbo",
          korwil: "System Developer",
          foto: "",
        },
      ],
    };
    profileSheet.appendRow([
      "ORG_PROFILE",
      JSON.stringify(defaultProfile),
      new Date(),
    ]);
  }

  // 3. Sheet Media_Publikasi (Gambar Kegiatan, Video Kegiatan, Berita & Artikel, Pengumuman)
  let mediaSheet = ss.getSheetByName(SHEET_MEDIA);
  if (!mediaSheet) {
    mediaSheet = ss.insertSheet(SHEET_MEDIA);
    mediaSheet.appendRow([
      "ID_Post",
      "Kategori",
      "Judul",
      "Penulis",
      "Tanggal",
      "Gambar_URL",
      "Video_Embed_URL",
      "Konten",
      "Terakhir_Update",
    ]);
    mediaSheet
      .getRange("A1:I1")
      .setFontWeight("bold")
      .setBackground("#0A2540")
      .setFontColor("#D4AF37");
    mediaSheet.setFrozenRows(1);

    mediaSheet.appendRow([
      "MEDIA-001",
      "Berita & Artikel",
      "Peluncuran Portal Resmi & Sistem Informasi IPM-P Kota Studi Jayapura",
      "Roys Wanimbo",
      Utilities.formatDate(
        new Date(),
        Session.getScriptTimeZone(),
        "yyyy-MM-dd",
      ),
      "https://placehold.co/800x450/0A2540/D4AF37?text=IPM-P+Kota+Studi+Jayapura",
      "",
      "Portal resmi Ikatan Pelajar Mahasiswa Pirime (IPM-P) Jayapura kini mendukung publikasi berita, artikel, pengumuman, galeri gambar kegiatan, video kegiatan, serta database anggota dan alumni.",
      new Date(),
    ]);
  }
}

/**
 * Mengambil seluruh data awal untuk Frontend
 */
function getInitialData() {
  setupSheetsIfNotExist();
  return {
    members: getAllMembers(),
    orgProfile: getOrgProfile(),
    mediaPosts: getAllMediaPosts(),
  };
}

/**
 * Membaca data anggota
 */
function getAllMembers() {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MEMBERS);
  const data = sheet.getDataRange().getValues();
  const list = [];

  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    list.push({
      id: String(data[i][0]),
      nama: String(data[i][1]),
      kategori: String(data[i][2]),
      korwil: String(data[i][3]),
      jenjang: String(data[i][4]),
      instansi: String(data[i][5]),
      jurusan: String(data[i][6]),
      angkatan: Number(data[i][7]) || 2024,
      wa: String(data[i][8] || ""),
      alamat: String(data[i][9] || ""),
      foto: String(data[i][10] || ""),
    });
  }
  return list.reverse();
}

/**
 * Membaca profil organisasi
 */
function getOrgProfile() {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PROFILE);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "ORG_PROFILE" && data[i][1]) {
      return JSON.parse(data[i][1]);
    }
  }
  return null;
}

/**
 * Membaca semua postingan media (Gambar Kegiatan, Video Kegiatan, Berita & Artikel, Pengumuman)
 */
function getAllMediaPosts() {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MEDIA);
  const data = sheet.getDataRange().getValues();
  const posts = [];

  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    let tgl = data[i][4];
    if (tgl instanceof Date) {
      tgl = Utilities.formatDate(
        tgl,
        Session.getScriptTimeZone(),
        "yyyy-MM-dd",
      );
    }
    posts.push({
      id: String(data[i][0]),
      kategori: String(data[i][1] || "Berita & Artikel"),
      judul: String(data[i][2] || ""),
      penulis: String(data[i][3] || "Admin IPM-P"),
      tanggal: String(tgl || ""),
      gambar: String(data[i][5] || ""),
      videoUrl: String(data[i][6] || ""),
      isi: String(data[i][7] || ""),
    });
  }
  return posts.reverse();
}

/**
 * Mendapatkan atau membuat folder penyimpanan media di Google Drive
 */
function getOrCreateMediaFolder() {
  const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

/**
 * Upload file (gambar/video) ke Google Drive & mengembalikan link preview/view
 */
function uploadFileToDrive(fileName, mimeType, base64Data) {
  try {
    if (!base64Data) {
      return { success: false, message: "Data file kosong." };
    }
    const cleanBase64 =
      base64Data.indexOf("base64,") > -1
        ? base64Data.split("base64,")[1]
        : base64Data;

    const bytes = Utilities.base64Decode(cleanBase64);
    const blob = Utilities.newBlob(
      bytes,
      mimeType || "application/octet-stream",
      fileName || "media_" + Date.now(),
    );
    const folder = getOrCreateMediaFolder();
    const file = folder.createFile(blob);

    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileId = file.getId();

    const isImage = (mimeType || "").indexOf("image/") === 0;
    const imageUrl = isImage
      ? "https://lh3.googleusercontent.com/d/" + fileId
      : "";
    const previewUrl = "https://drive.google.com/file/d/" + fileId + "/preview";

    return {
      success: true,
      fileId: fileId,
      imageUrl: imageUrl,
      previewUrl: previewUrl,
    };
  } catch (err) {
    return {
      success: false,
      message: "Gagal upload ke Google Drive: " + err.message,
    };
  }
}

/**
 * Simpan / Update Data Anggota / Alumni / Senior / Pendiri
 */
function saveMemberToSheet(payload, roleKey) {
  const cred = ROLE_CREDENTIALS[roleKey];
  if (!cred || !cred.allowedKorwil) {
    return {
      success: false,
      message: "Akses ditolak! Silakan login terlebih dahulu.",
    };
  }
  if (cred.allowedKorwil !== "ALL" && payload.korwil !== cred.allowedKorwil) {
    return {
      success: false,
      message: "Akses ditolak! Hanya boleh input wilayah " + cred.allowedKorwil,
    };
  }

  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MEMBERS);
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(payload.id)) {
      rowIndex = i + 1;
      break;
    }
  }

  const rowValues = [
    payload.id,
    payload.nama,
    payload.kategori,
    payload.korwil,
    payload.jenjang,
    payload.instansi,
    payload.jurusan,
    payload.angkatan,
    payload.wa,
    payload.alamat,
    payload.foto || "",
    new Date(),
  ];

  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  return {
    success: true,
    message: "Data " + payload.nama + " berhasil disimpan!",
    members: getAllMembers(),
  };
}

/**
 * Hapus Data Anggota (Admin / Master)
 */
function deleteMemberFromSheet(memberId, roleKey) {
  const cred = ROLE_CREDENTIALS[roleKey];
  if (!cred || cred.allowedKorwil !== "ALL") {
    return {
      success: false,
      message: "Hanya Admin Master / Admin Pusat yang dapat menghapus data.",
    };
  }

  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MEMBERS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(memberId)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }

  return { success: true, members: getAllMembers() };
}

/**
 * Simpan Visi-Misi & Struktur Kepengurusan
 */
function saveOrgProfileToSheet(profileObj, roleKey) {
  const cred = ROLE_CREDENTIALS[roleKey];
  if (roleKey && (!cred || !cred.canEditOrg)) {
    return {
      success: false,
      message: "Akses ditolak untuk mengubah profil organisasi.",
    };
  }

  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PROFILE);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "ORG_PROFILE") {
      sheet
        .getRange(i + 1, 2, 1, 2)
        .setValues([[JSON.stringify(profileObj), new Date()]]);
      return { success: true, orgProfile: profileObj };
    }
  }

  sheet.appendRow(["ORG_PROFILE", JSON.stringify(profileObj), new Date()]);
  return { success: true, orgProfile: profileObj };
}

/**
 * Simpan / Update Postingan (Gambar Kegiatan, Video Kegiatan, Berita & Artikel, Pengumuman)
 */
function saveMediaPostToSheet(payload, roleKey) {
  const cred = ROLE_CREDENTIALS[roleKey];
  if (roleKey && (!cred || !cred.canManageMedia)) {
    return {
      success: false,
      message:
        "Hanya Admin Master / Admin Pusat yang dapat mempublikasikan konten.",
    };
  }

  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MEDIA);
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(payload.id)) {
      rowIndex = i + 1;
      break;
    }
  }

  const rowValues = [
    payload.id,
    payload.kategori,
    payload.judul,
    payload.penulis,
    payload.tanggal,
    payload.gambar || "",
    payload.videoUrl || "",
    payload.isi || "",
    new Date(),
  ];

  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  return {
    success: true,
    message: "Konten (" + payload.kategori + ") berhasil dipublikasikan!",
    mediaPosts: getAllMediaPosts(),
  };
}

/**
 * Hapus Postingan Media / Berita / Pengumuman
 */
function deleteMediaPostFromSheet(postId, roleKey) {
  const cred = ROLE_CREDENTIALS[roleKey];
  if (roleKey && (!cred || !cred.canManageMedia)) {
    return {
      success: false,
      message: "Hanya Admin Master / Admin Pusat yang dapat menghapus konten.",
    };
  }

  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MEDIA);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(postId)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }

  return { success: true, mediaPosts: getAllMediaPosts() };
}
