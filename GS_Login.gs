/**
 * ============================================================================
 * FILE: GS_Login.gs
 * DESKRIPSI: Registrasi Fast-Tenant, Otentikasi Multi-Tenancy & Realtime Expiry Check
 * ============================================================================
 */

const CENTRAL_SHEET_ID = "1r_yv25oMoOZkuVYTA9FvalBKvbQBWtKHNBKfe8b_L64";
const DEV_USER = "kaikai";
const DEV_PASS = "aga";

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
        "Status Akun", "Terakhir Login", "Total Memori (MB)", "Masa Aktif", "Teks Watermark"
      ]);
    }
    
    // Pastikan Kolom 14 & 15 sudah ada header jika sheet lama
    const headers = sheet.getRange(1, 1, 1, 15).getValues()[0];
    if (!headers[13]) sheet.getRange(1, 14).setValue("Masa Aktif");
    if (!headers[14]) sheet.getRange(1, 15).setValue("Teks Watermark");

    return sheet;
  } catch (e) {
    return null;
  }
}

/**
 * Registrasi Akun Tenant Baru
 */
function registerTenantAccount(data) {
  try {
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

    // Default Masa Aktif: 1 Tahun dari Hari Ini
    const nextYear = new Date();
    nextYear.setFullYear(nextYear.getFullYear() + 1);
    const expiryDate = data.expiryDate || Utilities.formatDate(nextYear, "GMT+7", "yyyy-MM-dd");
    const watermarkText = data.watermarkText || "Masa aktif Anda perlu diperpanjang";

    const folder = DriveApp.createFolder(`NAKA_PASS_${data.bankName}_${tenantId}`);
    const folderId = folder.getId();

    const tenantSS = SpreadsheetApp.create(`DB_NAKA_PASS_${data.bankName}`);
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
    
    const defaultConfig = {
      tellers: 3,
      sa: 2,
      pinTeller: "1",
      pinSA: "2",
      bankName: data.bankName || "BANK JATIM",
      branchDetail: "CABANG BATAM",
      theme: "merah",
      voiceGender: "female",
      bannerInterval: 5,
      mediaMode: "both",
      runningText: `Selamat datang di ${data.bankName}. Mengutamakan Kepuasan dan Kenyamanan Nasabah. Jam Operasional: 08:00 - 15:30 WIB.`,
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
        { type: "image", url: "https://placehold.co/800x400/8B0000/FFFFFF?text=" + encodeURIComponent(data.bankName) },
        { type: "image", url: "https://placehold.co/800x400/004D40/FFFFFF?text=Layanan+Perbankan+Digital" },
        { type: "image", url: "https://placehold.co/800x400/0D47A1/FFFFFF?text=Prioritas+Kenyamanan+Nasabah" }
      ]
    };

    sheetState.appendRow(["app_config", JSON.stringify(defaultConfig)]);
    sheetState.appendRow(["media_promo_banner", JSON.stringify(defaultConfig.promoSlots)]);
    sheetState.appendRow(["call_state", JSON.stringify({ mainCall: null, counters: {} })]);

    let logoUrl = "";
    if (data.logoBase64 && data.logoBase64.startsWith("data:image")) {
      logoUrl = saveLogoToFolder(folder, data.logoBase64, tenantId);
    }

    sheet.appendRow([
      tenantId, regDate, data.username, data.password, data.bankName,
      data.email, data.alamat, logoUrl, folderId, tenantSSId, "ACTIVE", "-", "0.10",
      expiryDate, watermarkText
    ]);

    return { success: true, message: "Pendaftaran Akun Berhasil Diproses!" };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Otentikasi Login Tenant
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
            isExpired: isExpired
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
  } catch(e) {
    return "";
  }
}