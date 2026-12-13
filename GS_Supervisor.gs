/**
 * ============================================================================
 * FILE: GS_Supervisor.gs
 * DESKRIPSI: Backend Supervisor Modern (Google Drive Media & YouTube Integration)
 * ============================================================================
 */

/**
 * FUNGSI UTAMA: UPLOAD MEDIA GAMBAR LANGSUNG KE GOOGLE DRIVE
 * Mengembalikan URL Direct CDN Google Drive (lh3.googleusercontent.com)
 */
function uploadMediaToDrive(folderId, base64Data, filename) {
  try {
    if (!base64Data || !base64Data.startsWith("data:")) {
      return { success: false, message: "Format file gambar tidak valid." };
    }
    
    const parts = base64Data.split(",");
    const contentType = parts[0].match(/:(.*?);/)[1];
    const decoded = Utilities.base64Decode(parts[1]);
    const blob = Utilities.newBlob(decoded, contentType, filename || ("media_" + new Date().getTime()));
    
    let targetFolder = null;
    try {
      if (folderId) targetFolder = DriveApp.getFolderById(folderId);
    } catch (e) {
      targetFolder = DriveApp.getRootFolder();
    }
    if (!targetFolder) targetFolder = DriveApp.getRootFolder();

    const file = targetFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // Direct CDN Link untuk performa load super cepat di TV Display
    const directUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
    
    return { 
      success: true, 
      url: directUrl, 
      fileId: file.getId(),
      message: "File berhasil diunggah ke Google Drive!" 
    };
  } catch (err) {
    return { success: false, message: "Gagal upload ke Drive: " + err.toString() };
  }
}

/**
 * FUNGSI UTAMA: SIMPAN CONFIG SUPERVISOR, RATE & SLOT MEDIA (TANPA BASE64)
 */
function saveSupervisorConfig(tenantSSId, folderId, tenantId, configObj, newLogoBase64) {
  try {
    if (!tenantSSId) {
      return { success: false, message: "Spreadsheet ID Tenant tidak valid." };
    }
    const ss = SpreadsheetApp.openById(tenantSSId);
    
    // 1. UPDATE DATABASE PUSAT
    const centralSheet = getCentralSheet();
    if (centralSheet && tenantId) {
      const cValues = centralSheet.getDataRange().getValues();
      for (let i = 1; i < cValues.length; i++) {
        if (cValues[i][0] === tenantId) {
          if (configObj.bankName) centralSheet.getRange(i + 1, 5).setValue(configObj.bankName);
          if (configObj.branchAddress) centralSheet.getRange(i + 1, 7).setValue(configObj.branchAddress);
          break;
        }
      }
    }

    // 2. UPLOAD LOGO KE DRIVE JIKA ADA LOGO BARU
    if (newLogoBase64 && newLogoBase64.startsWith("data:image")) {
      const uploadLogoRes = uploadMediaToDrive(folderId, newLogoBase64, `logo_${tenantId || 'tenant'}_${new Date().getTime()}`);
      if (uploadLogoRes.success) {
        configObj.logoUrl = uploadLogoRes.url;
        if (centralSheet && tenantId) {
          const cValues = centralSheet.getDataRange().getValues();
          for (let i = 1; i < cValues.length; i++) {
            if (cValues[i][0] === tenantId) {
              centralSheet.getRange(i + 1, 8).setValue(uploadLogoRes.url);
              break;
            }
          }
        }
      }
    }

    let sheetState = ss.getSheetByName("App_State");
    if (!sheetState) {
      sheetState = ss.insertSheet("App_State");
      sheetState.appendRow(["Key", "Value"]);
    }

    const existingMap = getTenantStateMapObj(sheetState);
    let existingConfig = {};
    try { existingConfig = JSON.parse(existingMap["app_config"] || "{}"); } catch(e){}

    // 3. ENFORCE CLEAN SLOTS (BERSIHKAN DARI POTENSI SISA BASE64)
    let currentPromoSlots = Array.isArray(configObj.promoSlots) ? configObj.promoSlots : (existingConfig.promoSlots || []);

    currentPromoSlots = currentPromoSlots.map((slot) => {
      if (slot.type === 'image' && slot.url && slot.url.startsWith("data:image")) {
        // Fallback proteksi jika ada Base64 tak terduga
        const uploaded = uploadMediaToDrive(folderId, slot.url, "promo_img_" + new Date().getTime());
        return { type: 'image', url: uploaded.success ? uploaded.url : "https://placehold.co/800x400/8B0000/FFFFFF?text=Gagal+Upload+Drive" };
      }
      return slot;
    });

    const mergedConfig = Object.assign({}, existingConfig, configObj);
    mergedConfig.promoSlots = currentPromoSlots;

    // 4. SIMPAN MASING-MASING SUB-KEY KE SHEET APP_STATE
    updateTenantStateKey(ss, "cfg_branding", JSON.stringify({
      bankName: mergedConfig.bankName || "BANK JATIM",
      branchDetail: mergedConfig.branchDetail || "CABANG BATAM",
      branchAddress: mergedConfig.branchAddress || "",
      logoUrl: mergedConfig.logoUrl || existingConfig.logoUrl || ""
    }));

    updateTenantStateKey(ss, "cfg_theme", mergedConfig.theme || "merah");

    updateTenantStateKey(ss, "cfg_deposito", JSON.stringify({
      title: mergedConfig.depositoTitle || "Deposito",
      data: mergedConfig.depositoData || []
    }));

    updateTenantStateKey(ss, "cfg_giro", JSON.stringify({
      title: mergedConfig.giroTitle || "Giro Saldo",
      data: mergedConfig.giroData || []
    }));

    updateTenantStateKey(ss, "cfg_valas", JSON.stringify({
      title: mergedConfig.valasTitle || "KURS VALAS / FOREX",
      data: mergedConfig.valasData || [],
      updateText: mergedConfig.valasUpdateText || ""
    }));

    updateTenantStateKey(ss, "cfg_running", mergedConfig.runningText || "");

    updateTenantStateKey(ss, "cfg_queues", JSON.stringify({
      tellers: mergedConfig.tellers || 3,
      sa: mergedConfig.sa || 2,
      pinTeller: mergedConfig.pinTeller || "1",
      pinSA: mergedConfig.pinSA || "2"
    }));

    // SIMPAN MEDIA BANNER (GAMBAR DRIVE, TEKS, YOUTUBE)
    updateTenantStateKey(ss, "media_promo_banner", JSON.stringify(currentPromoSlots));

    // 5. SIMPAN MASTER APP_CONFIG & TIMESTAMP SYNC REALTIME
    updateTenantStateKey(ss, "app_config", JSON.stringify(mergedConfig));
    updateTenantStateKey(ss, "last_update", new Date().getTime().toString());

    return { 
      success: true, 
      message: "Pengaturan Supervisor & Media Promosi Berhasil Disimpan Realtime!",
      updatedPromoSlots: currentPromoSlots
    };
  } catch (err) {
    return { success: false, message: "Gagal menyimpan pengaturan: " + err.toString() };
  }
}

function getTenantStateMapObj(sheetState) {
  const data = sheetState.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) map[data[i][0].toString()] = data[i][1];
  }
  return map;
}

function updateTenantStateKey(ss, key, val) {
  let sheetState = ss.getSheetByName("App_State");
  if (!sheetState) {
    sheetState = ss.insertSheet("App_State");
    sheetState.appendRow(["Key", "Value"]);
  }
  const data = sheetState.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === key) {
      sheetState.getRange(i + 1, 2).setValue(val);
      return;
    }
  }
  sheetState.appendRow([key, val]);
}

function resetTenantDailyQueue(tenantSSId) {
  try {
    if (!tenantSSId) return { success: false, message: "Spreadsheet ID Tenant tidak valid." };
    const ss = SpreadsheetApp.openById(tenantSSId);
    let sheetLog = ss.getSheetByName("Data_Antrian") || ss.insertSheet("Data_Antrian");

    sheetLog.clear();
    sheetLog.appendRow(["ID Unik", "Tanggal", "Kode Antrian", "Kategori", "Nama Nasabah", "Status", "Loket Dilayani", "URL Foto Nasabah"]);

    updateTenantStateKey(ss, "call_state", JSON.stringify({ mainCall: null, counters: {} }));
    updateTenantStateKey(ss, "last_update", new Date().getTime().toString());

    return { success: true, message: "Seluruh antrian berhasil di-reset untuk hari baru!" };
  } catch (err) {
    return { success: false, message: "Gagal reset antrian: " + err.toString() };
  }
}