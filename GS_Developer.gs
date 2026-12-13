/**
 ============================================================================
 FILE: GS_Developer.gs
 DESKRIPSI: Backend Developer Command Center + Management Tenant & Footer Branding
 ============================================================================
 */

// TEKS DEFAULT SYSTEM
const DEFAULT_COPYRIGHT_TEXT = "© 2026 NAKA-Pass. All Rights Reserved.";
const DEFAULT_DEVELOPER_TEXT = "Developed by Ardinaka Digital";

/**
 * Mengambil seluruh data tenant terdaftar dari Database Pusat untuk Developer Menu
 */
function getDeveloperTenants() {
  try {
    const sheet = getCentralSheet();
    if (!sheet) return { success: false, message: "Gagal membuka Database Pusat." };

    const data = sheet.getDataRange().getValues();
    const todayStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");
    const tenants = [];

    // Skip baris header (index 0)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue; // Skip jika Tenant ID kosong

      let regDateStr = "-";
      if (row[1]) {
        regDateStr = (row[1] instanceof Date) 
          ? Utilities.formatDate(row[1], "GMT+7", "yyyy-MM-dd HH:mm:ss") 
          : row[1].toString();
      }

      let lastLoginStr = "-";
      if (row[11]) {
        lastLoginStr = (row[11] instanceof Date) 
          ? Utilities.formatDate(row[11], "GMT+7", "yyyy-MM-dd HH:mm:ss") 
          : row[11].toString();
      }

      let expiryDateStr = "2099-12-31";
      if (row[13]) {
        expiryDateStr = (row[13] instanceof Date) 
          ? Utilities.formatDate(row[13], "GMT+7", "yyyy-MM-dd") 
          : row[13].toString().substring(0, 10);
      }

      const watermarkText = row[14] ? row[14].toString() : "Masa aktif Anda perlu diperpanjang";
      const isExpired = todayStr > expiryDateStr;

      // Konfigurasi Footer Branding (Kolom 16 - 21)
      const showCopyright = (row[15] !== undefined && row[15] !== "") ? String(row[15]) : "Y";
      const copyrightText = row[16] ? String(row[16]) : DEFAULT_COPYRIGHT_TEXT;
      let copyrightHideUntil = row[17] ? String(row[17]) : "";
      if (row[17] instanceof Date) {
        copyrightHideUntil = Utilities.formatDate(row[17], "GMT+7", "yyyy-MM-dd");
      }

      const showDeveloper = (row[18] !== undefined && row[18] !== "") ? String(row[18]) : "Y";
      const developerText = row[19] ? String(row[19]) : DEFAULT_DEVELOPER_TEXT;
      let developerHideUntil = row[20] ? String(row[20]) : "";
      if (row[20] instanceof Date) {
        developerHideUntil = Utilities.formatDate(row[20], "GMT+7", "yyyy-MM-dd");
      }

      tenants.push({
        rowIndex: i + 1,
        tenantId: row[0] ? row[0].toString() : "",
        regDate: regDateStr,
        username: row[2] ? row[2].toString() : "",
        bankName: row[4] ? row[4].toString() : "",
        email: row[5] ? row[5].toString() : "",
        alamat: row[6] ? row[6].toString() : "",
        logoUrl: row[7] ? row[7].toString() : "",
        folderId: row[8] ? row[8].toString() : "",
        spreadsheetId: row[9] ? row[9].toString() : "",
        status: row[10] ? row[10].toString() : "ACTIVE",
        lastLogin: lastLoginStr,
        memoryMb: row[12] ? row[12].toString() : "0.10",
        expiryDate: expiryDateStr,
        watermarkText: watermarkText,
        isExpired: isExpired,
        
        // Footer Settings
        showCopyright: showCopyright,
        copyrightText: copyrightText,
        copyrightHideUntil: copyrightHideUntil,
        showDeveloper: showDeveloper,
        developerText: developerText,
        developerHideUntil: developerHideUntil
      });
    }

    return { success: true, tenants: tenants };
  } catch (err) {
    return { success: false, message: "Error server: " + err.toString() };
  }
}

/**
 * Mengubah Status Akun Tenant (ACTIVE / INACTIVE)
 */
function updateTenantStatusByDev(tenantId, newStatus) {
  try {
    const sheet = getCentralSheet();
    if (!sheet) return { success: false, message: "Gagal membuka Database Pusat." };

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString() === tenantId) {
        sheet.getRange(i + 1, 11).setValue(newStatus);
        return { success: true, message: `Status tenant ${tenantId} berhasil diubah ke ${newStatus}!` };
      }
    }
    return { success: false, message: "Tenant tidak ditemukan." };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Memperbarui Masa Aktif & Teks Watermark Tenant
 */
function updateTenantExpiryByDev(tenantId, newExpiryDate, watermarkText) {
  try {
    const sheet = getCentralSheet();
    if (!sheet) return { success: false, message: "Gagal membuka Database Pusat." };

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString() === tenantId) {
        sheet.getRange(i + 1, 14).setValue(newExpiryDate);
        sheet.getRange(i + 1, 15).setValue(watermarkText || "Masa aktif Anda perlu diperpanjang");

        const tenantSSId = data[i][9];
        if (tenantSSId) {
          try {
            const tenantSS = SpreadsheetApp.openById(tenantSSId);
            updateTenantStateKey(tenantSS, "expiry_date", newExpiryDate);
            updateTenantStateKey(tenantSS, "watermark_text", watermarkText || "Masa aktif Anda perlu diperpanjang");
            updateTenantStateKey(tenantSS, "last_update", new Date().getTime().toString());
          } catch(e) {}
        }

        return { success: true, message: "Masa aktif tenant berhasil diperbarui!" };
      }
    }
    return { success: false, message: "Tenant tidak ditemukan." };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Memperbarui Konfigurasi Footer Branding Tenant
 */
function updateTenantFooterConfigByDev(tenantId, config) {
  try {
    const sheet = getCentralSheet();
    if (!sheet) return { success: false, message: "Gagal membuka Database Pusat." };

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString() === tenantId) {
        const row = i + 1;
        
        const showCopyright = config.showCopyright ? "Y" : "N";
        const copyrightText = config.copyrightText || DEFAULT_COPYRIGHT_TEXT;
        const copyrightHideUntil = config.copyrightHideUntil || "";

        const showDeveloper = config.showDeveloper ? "Y" : "N";
        const developerText = config.developerText || DEFAULT_DEVELOPER_TEXT;
        const developerHideUntil = config.developerHideUntil || "";

        // Simpan ke Sheet Pusat (Kolom 16 - 21)
        sheet.getRange(row, 16).setValue(showCopyright);
        sheet.getRange(row, 17).setValue(copyrightText);
        sheet.getRange(row, 18).setValue(copyrightHideUntil);
        sheet.getRange(row, 19).setValue(showDeveloper);
        sheet.getRange(row, 20).setValue(developerText);
        sheet.getRange(row, 21).setValue(developerHideUntil);

        // Sinkronkan langsung ke Spreadsheet Tenant
        const tenantSSId = data[i][9];
        if (tenantSSId) {
          try {
            const tenantSS = SpreadsheetApp.openById(tenantSSId);
            updateTenantStateKey(tenantSS, "show_copyright", showCopyright);
            updateTenantStateKey(tenantSS, "copyright_text", copyrightText);
            updateTenantStateKey(tenantSS, "copyright_hide_until", copyrightHideUntil);
            updateTenantStateKey(tenantSS, "show_developer", showDeveloper);
            updateTenantStateKey(tenantSS, "developer_text", developerText);
            updateTenantStateKey(tenantSS, "developer_hide_until", developerHideUntil);
            updateTenantStateKey(tenantSS, "last_update", new Date().getTime().toString());
          } catch(e) {}
        }

        return { success: true, message: `Pengaturan footer tenant ${tenantId} berhasil disimpan!` };
      }
    }
    return { success: false, message: "Tenant tidak ditemukan." };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}