// ============================================================================
// FILE: GS_Login.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Registrasi Tenant Terstruktur, Otentikasi, & Helper Drive Terpusat
// ============================================================================

const CENTRAL_SHEET_ID = "1r_yv25oMoOZkuVYTA9FvalBKvbQBWtKHNBKfe8b_L64";
const DEV_USER = "kaikai";
const DEV_PASS = "aga";

const ROOT_SYSTEM_FOLDER_NAME = "NAKA_PASS_SYSTEM";
const TENANTS_PARENT_FOLDER_NAME = "Tenants";
const ARCHIVE_FOLDER_NAME = "_Archive_Unused";

const TENANT_SUBFOLDERS = {
  LOGO: "01_Branding_Logo",
  MEDIA: "02_Media_Display",
  PHOTO: "03_Foto_Nasabah"
};

/**
 * Helper Internal: Cari atau buat folder di dalam parentFolder tertentu
 */
function getOrCreateFolderByName_(parentFolder, folderName) {
  const iter = parentFolder.getFoldersByName(folderName);
  if (iter.hasNext()) {
    return iter.next();
  }
  return parentFolder.createFolder(folderName);
}

/**
 * Helper Internal: Mendapatkan Folder Induk Utama NAKA_PASS_SYSTEM
 */
function getSystemRootFolder_() {
  return getOrCreateFolderByName_(DriveApp.getRootFolder(), ROOT_SYSTEM_FOLDER_NAME);
}

/**
 * Helper Internal: Mendapatkan Folder Induk Tenants (NAKA_PASS_SYSTEM/Tenants)
 */
function getTenantsParentFolder_() {
  const sysRoot = getSystemRootFolder_();
  return getOrCreateFolderByName_(sysRoot, TENANTS_PARENT_FOLDER_NAME);
}

/**
 * Helper Internal: Mendapatkan Subfolder Spesifik di Dalam Folder Akun Tenant
 */
function getTenantSubfolder_(tenantFolderId, subfolderName) {
  let parentFolder = null;
  if (tenantFolderId) {
    try {
      parentFolder = DriveApp.getFolderById(tenantFolderId);
    } catch (e) {
      parentFolder = null;
    }
  }
  if (!parentFolder) {
    parentFolder = getTenantsParentFolder_();
  }
  return getOrCreateFolderByName_(parentFolder, subfolderName);
}

/**
 * Helper Tunggal Global: Update atau Tambah Key di Sheet App_State (Dengan LockService)
 */
function updateTenantStateKey(ss, key, valueStr) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    let sheetState = ss.getSheetByName("App_State");
    if (!sheetState) {
      sheetState = ss.insertSheet("App_State");
      sheetState.appendRow(["Key", "Value"]);
    }
    const data = sheetState.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString() === key) {
        sheetState.getRange(i + 1, 2).setValue(valueStr);
        return;
      }
    }
    sheetState.appendRow([key, valueStr]);
  } catch (e) {
    // Abaikan jika lock timeout agar tidak memblokir UI
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

/**
 * Membuka atau membuat header Database Pusat
 */
function getCentralSheet() {
  try {
    const ss = SpreadsheetApp.openById(CENTRAL_SHEET_ID);
    let sheet = ss.getSheetByName("Sheet1");
    if (!sheet) {
      sheet = ss.insertSheet("Sheet1");
      sheet.appendRow([
        "ID Tenant", "Tanggal Daftar", "Username", "Password", "Nama Instansi / Bank",
        "Email", "Alamat", "URL Logo", "Folder Drive ID", "Spreadsheet DB ID",
        "Status Akun", "Terakhir Login", "Total Memori (MB)", "Masa Aktif", "Teks Watermark",
        "Show Copyright", "Teks Copyright", "Hide Copyright Until",
        "Show Developer", "Teks Developer", "Hide Developer Until"
      ]);
    }

    const maxCols = Math.max(sheet.getLastColumn(), 21);
    const headers = sheet.getRange(1, 1, 1, maxCols).getValues()[0];
    if (!headers[13]) sheet.getRange(1, 14).setValue("Masa Aktif");
    if (!headers[14]) sheet.getRange(1, 15).setValue("Teks Watermark");
    if (!headers[15]) sheet.getRange(1, 16).setValue("Show Copyright");
    if (!headers[16]) sheet.getRange(1, 17).setValue("Teks Copyright");
    if (!headers[17]) sheet.getRange(1, 18).setValue("Hide Copyright Until");
    if (!headers[18]) sheet.getRange(1, 19).setValue("Show Developer");
    if (!headers[19]) sheet.getRange(1, 20).setValue("Teks Developer");
    if (!headers[20]) sheet.getRange(1, 21).setValue("Hide Developer Until");

    return sheet;
  } catch (e) {
    return null;
  }
}

/**
 * Registrasi Akun Tenant Baru (Otomatis Masuk NAKA_PASS_SYSTEM/Tenants/)
 */
function registerTenantAccount(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const sheet = getCentralSheet();
    if (!sheet) return { success: false, message: "Gagal membuka Database Pusat." };

    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (values[i][2] && values[i][2].toString().toLowerCase() === data.username.toLowerCase()) {
        return { success: false, message: "Username sudah terdaftar! Gunakan username lain." };
      }
    }

    const tenantId = "TNT_" + new Date().getTime();
    const regDate = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd HH:mm:ss");

    const nextYear = new Date();
    nextYear.setFullYear(nextYear.getFullYear() + 1);
    const expiryDate = data.expiryDate || Utilities.formatDate(nextYear, "GMT+7", "yyyy-MM-dd");
    const watermarkText = data.watermarkText || "Masa aktif Anda perlu diperpanjang";

    // Buat Folder Tenant langsung di dalam NAKA_PASS_SYSTEM/Tenants/
    const tenantsParent = getTenantsParentFolder_();
    const safeBankName = (data.bankName || "BANK").toString().trim();
    const folder = tenantsParent.createFolder(`NAKA_PASS_${safeBankName}_${tenantId}`);
    const folderId = folder.getId();

    // Buat Subfolder Terstruktur di Dalam Folder Akun Tenant
    const logoFolder = getOrCreateFolderByName_(folder, TENANT_SUBFOLDERS.LOGO);
    getOrCreateFolderByName_(folder, TENANT_SUBFOLDERS.MEDIA);
    getOrCreateFolderByName_(folder, TENANT_SUBFOLDERS.PHOTO);

    // Buat Spreadsheet DB Tenant dan pindahkan ke Folder Akun Tenant
    const tenantSS = SpreadsheetApp.create(`DB_NAKA_PASS_${safeBankName}`);
    const tenantSSFile = DriveApp.getFileById(tenantSS.getId());
    tenantSSFile.moveTo(folder);
    const tenantSSId = tenantSS.getId();

    let sheetQueue = tenantSS.getSheetByName("Data_Antrian");
    if (!sheetQueue) {
      sheetQueue = tenantSS.insertSheet("Data_Antrian");
    }
    sheetQueue.clear();
    sheetQueue.appendRow(["ID Unik", "Tanggal", "Kode Antrian", "Kategori", "Nama Nasabah", "Status", "Loket Dilayani", "URL Foto Nasabah"]);

    let sheetState = tenantSS.getSheetByName("App_State");
    if (!sheetState) {
      sheetState = tenantSS.insertSheet("App_State");
    }
    sheetState.clear();
    sheetState.appendRow(["Key", "Value"]);
    sheetState.appendRow(["last_update", new Date().getTime().toString()]);
    sheetState.appendRow(["expiry_date", expiryDate]);
    sheetState.appendRow(["watermark_text", watermarkText]);
    sheetState.appendRow(["show_copyright", "Y"]);
    sheetState.appendRow(["copyright_text", "© 2026 NAKA-Pass. All Rights Reserved."]);
    sheetState.appendRow(["copyright_hide_until", ""]);
    sheetState.appendRow(["show_developer", "Y"]);
    sheetState.appendRow(["developer_text", "Developed by Ardinaka Digital"]);
    sheetState.appendRow(["developer_hide_until", ""]);

    const defaultConfig = {
      tellers: 3,
      sa: 2,
      pinTeller: "1",
      pinSA: "2",
      bankName: safeBankName || "BANK JATIM",
      branchDetail: "CABANG BATAM",
      theme: "merah",
      voiceGender: "female",
      bannerInterval: 5,
      mediaMode: "both",
      runningText: `Selamat datang di ${safeBankName}. Mengutamakan Kepuasan dan Kenyamanan Nasabah. Jam Operasional: 08:00 - 15:30 WIB.`,
      depositoData: [
        { tenor: "1 Bulan", rate: "3,25 %" },
        { tenor: "3 Bulan", rate: "3,25 %" },
        { tenor: "6 Bulan", rate: "3,25 %" },
        { tenor: "12 Bulan", rate: "3,50 %" },
        { tenor: "24 Bulan", rate: "3,75 %" }
      ],
      giroData: [
        { tier: "0 < 5 Jt", rate: "0 %" },
        { tier: "5 Jt - 25 Jt", rate: "0,5 %" },
        { tier: "25 Jt < 100 Jt", rate: "1,00 %" },
        { tier: "100 Jt - 1 M", rate: "1,5 %" },
        { tier: "> 1 M", rate: "2 %" }
      ],
      valasData: [
        { code: "USD", ttBeli: "15.420", ttJual: "15.580", bnBeli: "15.390", bnJual: "15.610" },
        { code: "SGD", ttBeli: "11.850", ttJual: "11.980", bnBeli: "11.820", bnJual: "12.010" },
        { code: "EUR", ttBeli: "16.950", ttJual: "17.150", bnBeli: "16.900", bnJual: "17.200" }
      ],
      valasUpdateText: "Update pada: " + Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy") + " 08:30 WIB",
      promoSlots: [
        { type: "image", url: "https://placehold.co/800x400/8B0000/FFFFFF?text=" + encodeURIComponent(safeBankName) },
        { type: "image", url: "https://placehold.co/800x400/004D40/FFFFFF?text=Layanan+Perbankan+Digital" },
        { type: "image", url: "https://placehold.co/800x400/0D47A1/FFFFFF?text=Prioritas+Kenyamanan+Nasabah" }
      ]
    };

    sheetState.appendRow(["app_config", JSON.stringify(defaultConfig)]);
    sheetState.appendRow(["media_promo_banner", JSON.stringify(defaultConfig.promoSlots)]);
    sheetState.appendRow(["call_state", JSON.stringify({ mainCall: null, counters: {} })]);

    let logoUrl = "";
    if (data.logoBase64 && data.logoBase64.startsWith("data:image")) {
      logoUrl = saveLogoToFolder(logoFolder, data.logoBase64, tenantId);
    }

    sheet.appendRow([
      tenantId, regDate, data.username, data.password, safeBankName,
      data.email, data.alamat, logoUrl, folderId, tenantSSId, "ACTIVE", "-", "0.10",
      expiryDate, watermarkText,
      "Y", "© 2026 NAKA-Pass. All Rights Reserved.", "",
      "Y", "Developed by Ardinaka Digital", ""
    ]);

    return { success: true, message: "Pendaftaran Akun Berhasil Diproses!" };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Otentikasi Login Tenant (Termasuk Sinkronisasi Footer Branding)
 */
function authenticateTenant(username, password) {
  try {
    if (username.toLowerCase() === DEV_USER && password === DEV_PASS) {
      return { success: true, isDev: true };
    }

    const sheet = getCentralSheet();
    if (!sheet) return { success: false, message: "Gagal terhubung ke Database Pusat." };

    const data = sheet.getDataRange().getValues();
    const todayStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");

    for (let i = 1; i < data.length; i++) {
      if (data[i][2] && data[i][2].toString().toLowerCase() === username.toLowerCase() && data[i][3].toString() === password) {
        if (data[i][10] !== "ACTIVE") {
          return { success: false, message: "Akun Anda telah dinonaktifkan oleh Developer!" };
        }

        const lastLogin = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd HH:mm:ss");
        sheet.getRange(i + 1, 12).setValue(lastLogin);

        const expiryDate = data[i][13] ? Utilities.formatDate(new Date(data[i][13]), "GMT+7", "yyyy-MM-dd") : "2099-12-31";
        const watermarkText = data[i][14] || "Masa aktif Anda perlu diperpanjang";
        const isExpired = todayStr > expiryDate;

        const showCopyright = (data[i][15] !== undefined && data[i][15] !== "") ? String(data[i][15]) : "Y";
        const copyrightText = data[i][16] ? String(data[i][16]) : "© 2026 NAKA-Pass. All Rights Reserved.";
        const copyrightHideUntil = (data[i][17] instanceof Date) ? Utilities.formatDate(data[i][17], "GMT+7", "yyyy-MM-dd") : (data[i][17] ? String(data[i][17]) : "");

        const showDeveloper = (data[i][18] !== undefined && data[i][18] !== "") ? String(data[i][18]) : "Y";
        const developerText = data[i][19] ? String(data[i][19]) : "Developed by Ardinaka Digital";
        const developerHideUntil = (data[i][20] instanceof Date) ? Utilities.formatDate(data[i][20], "GMT+7", "yyyy-MM-dd") : (data[i][20] ? String(data[i][20]) : "");

        return {
          success: true,
          isDev: false,
          tenant: {
            tenantId: data[i][0],
            username: data[i][2],
            bankName: data[i][4],
            email: data[i][5],
            alamat: data[i][6],
            logoUrl: data[i][7],
            folderId: data[i][8],
            spreadsheetId: data[i][9],
            expiryDate: expiryDate,
            watermarkText: watermarkText,
            isExpired: isExpired,
            showCopyright: showCopyright,
            copyrightText: copyrightText,
            copyrightHideUntil: copyrightHideUntil,
            showDeveloper: showDeveloper,
            developerText: developerText,
            developerHideUntil: developerHideUntil
          }
        };
      }
    }
    return { success: false, message: "Username atau Password Salah!" };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

function saveLogoToFolder(folder, base64Data, tenantId) {
  try {
    const splitData = base64Data.split(",");
    const contentType = splitData[0].match(/:(.*?);/)[1];
    const bytes = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(bytes, contentType, `Logo_${tenantId}_${new Date().getTime()}.png`);

    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return "https://lh3.googleusercontent.com/d/" + file.getId();
  } catch (e) {
    return "";
  }
}