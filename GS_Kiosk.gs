// ============================================================================
// FILE: GS_Kiosk.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Backend Kios Cetak Tiket (LockService), Foto ke Subfolder, & Sync
// ============================================================================

/**
 * Menyimpan Tiket Antrian Baru dengan Proteksi LockService
 */
function saveQueueTicket(tenantSSId, folderId, data) {
  const lock = LockService.getScriptLock();
  try {
    if (!tenantSSId) return { success: false, error: "Spreadsheet ID Kosong" };
    lock.waitLock(10000);

    const ss = SpreadsheetApp.openById(tenantSSId);
    const sheet = ss.getSheetByName("Data_Antrian");
    if (!sheet) return { success: false, error: "Sheet Data_Antrian Tidak Ditemukan" };

    let photoUrl = "-";
    if (data.photoBase64 && data.photoBase64.startsWith("data:image")) {
      photoUrl = uploadCustomerPhoto(folderId, data.photoBase64, data.code);
    }

    const ticketId = "QT_" + new Date().getTime();
    const timeStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd HH:mm:ss");

    sheet.appendRow([ticketId, timeStr, data.code, data.category, data.customerName || "-", "WAITING", "-", photoUrl]);

    updateTenantStateKey(ss, "last_update", new Date().getTime().toString());
    return { success: true, code: data.code, photoUrl: photoUrl };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Upload Foto Nasabah Kiosk ke Subfolder 03_Foto_Nasabah Milik Akun
 */
function uploadCustomerPhoto(folderId, base64Data, ticketCode) {
  try {
    if (!folderId) return "-";
    const photoFolder = getTenantSubfolder_(folderId, TENANT_SUBFOLDERS.PHOTO);
    const splitData = base64Data.split(",");
    const contentType = splitData[0].match(/:(.*?);/)[1];
    const bytes = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(bytes, contentType, `Foto_${ticketCode}_${new Date().getTime()}.jpg`);

    const file = photoFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return "https://lh3.googleusercontent.com/d/" + file.getId();
  } catch (e) {
    return "-";
  }
}

/**
 * Menyimpan Pengaturan Margin Printer Thermal
 */
function savePrinterMargin(tenantSSId, marginMm) {
  try {
    if (!tenantSSId) return { success: false, error: "Spreadsheet ID Kosong" };
    const ss = SpreadsheetApp.openById(tenantSSId);
    updateTenantStateKey(ss, "printer_margin", marginMm.toString());
    updateTenantStateKey(ss, "last_update", new Date().getTime().toString());
    return { success: true, marginMm: marginMm };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * FUNGSI TUNGGAL SYNC REALTIME TENANT
 * Membaca data antrian, config granular, footer branding, & masa aktif
 */
function getTenantRealtimeSync(tenantSSId) {
  try {
    if (!tenantSSId) return { success: false, error: "Spreadsheet ID Kosong" };
    const ss = SpreadsheetApp.openById(tenantSSId);
    const sheetLog = ss.getSheetByName("Data_Antrian");
    const sheetState = ss.getSheetByName("App_State");

    const logValues = sheetLog ? sheetLog.getDataRange().getValues() : [];
    const stateValues = sheetState ? sheetState.getDataRange().getValues() : [];

    const stateMap = {};
    for (let i = 1; i < stateValues.length; i++) {
      if (stateValues[i][0]) {
        stateMap[stateValues[i][0].toString()] = stateValues[i][1];
      }
    }

    let expiryDate = stateMap["expiry_date"] || "2099-12-31";
    let watermarkText = stateMap["watermark_text"] || "Masa aktif Anda perlu diperpanjang";
    let isExpired = false;

    let showCopyright = (stateMap["show_copyright"] !== undefined && stateMap["show_copyright"] !== "") ? String(stateMap["show_copyright"]) : "Y";
    let copyrightText = stateMap["copyright_text"] ? String(stateMap["copyright_text"]) : "© 2026 NAKA-Pass. All Rights Reserved.";
    let copyrightHideUntil = stateMap["copyright_hide_until"] ? String(stateMap["copyright_hide_until"]) : "";

    let showDeveloper = (stateMap["show_developer"] !== undefined && stateMap["show_developer"] !== "") ? String(stateMap["show_developer"]) : "Y";
    let developerText = stateMap["developer_text"] ? String(stateMap["developer_text"]) : "Developed by Ardinaka Digital";
    let developerHideUntil = stateMap["developer_hide_until"] ? String(stateMap["developer_hide_until"]) : "";

    const centralSheet = getCentralSheet();
    if (centralSheet) {
      const centralData = centralSheet.getDataRange().getValues();
      const todayStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");
      for (let j = 1; j < centralData.length; j++) {
        if (centralData[j][9] === tenantSSId) {
          expiryDate = centralData[j][13] ? Utilities.formatDate(new Date(centralData[j][13]), "GMT+7", "yyyy-MM-dd") : expiryDate;
          watermarkText = centralData[j][14] || watermarkText;
          isExpired = todayStr > expiryDate;

          if (centralData[j][15] !== undefined && centralData[j][15] !== "") showCopyright = String(centralData[j][15]);
          if (centralData[j][16]) copyrightText = String(centralData[j][16]);
          if (centralData[j][17]) {
            copyrightHideUntil = (centralData[j][17] instanceof Date)
              ? Utilities.formatDate(centralData[j][17], "GMT+7", "yyyy-MM-dd")
              : String(centralData[j][17]);
          }

          if (centralData[j][18] !== undefined && centralData[j][18] !== "") showDeveloper = String(centralData[j][18]);
          if (centralData[j][19]) developerText = String(centralData[j][19]);
          if (centralData[j][20]) {
            developerHideUntil = (centralData[j][20] instanceof Date)
              ? Utilities.formatDate(centralData[j][20], "GMT+7", "yyyy-MM-dd")
              : String(centralData[j][20]);
          }
          break;
        }
      }
    }

    const queues = { Teller: [], SA: [] };
    let lastSeqNumbers = { Teller: 0, SA: 0 };
    let lastIssuedCodes = { Teller: "-", SA: "-" };

    const todayPrefix = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");

    for (let i = 1; i < logValues.length; i++) {
      const row = logValues[i];
      if (!row || (!row[0] && !row[2])) continue;

      let timeStr = "";
      if (row[1] instanceof Date) {
        timeStr = Utilities.formatDate(row[1], "GMT+7", "yyyy-MM-dd HH:mm:ss");
      } else {
        timeStr = (row[1] || "").toString();
      }

      let cat = (row[3] || "").toString().trim();
      const code = (row[2] || "").toString().trim();

      if (code.startsWith("A-")) cat = "Teller";
      else if (code.startsWith("B-")) cat = "SA";

      const isToday = timeStr.startsWith(todayPrefix) || timeStr.includes(todayPrefix);

      if (isToday) {
        if (code && code.includes("-")) {
          const parts = code.split("-");
          const numPart = parseInt(parts[1], 10);
          if (!isNaN(numPart) && cat && lastSeqNumbers.hasOwnProperty(cat)) {
            if (numPart > lastSeqNumbers[cat]) {
              lastSeqNumbers[cat] = numPart;
              lastIssuedCodes[cat] = code;
            }
          }
        }

        if (row[5] === "WAITING" && cat && queues.hasOwnProperty(cat)) {
          queues[cat].push({
            id: row[0],
            time: timeStr,
            code: row[2],
            category: cat,
            customerName: row[4],
            photoUrl: row[7]
          });
        }
      }
    }

    // 1. BASE CONFIG
    let parsedConfig = {};
    try { parsedConfig = JSON.parse(stateMap["app_config"] || "{}"); } catch (e) {}

    // 2. MERGE SUB-KEYS GRANULAR
    if (stateMap["cfg_branding"]) {
      try {
        const b = JSON.parse(stateMap["cfg_branding"]);
        if (b.bankName) parsedConfig.bankName = b.bankName;
        if (b.branchDetail) parsedConfig.branchDetail = b.branchDetail;
        if (b.branchAddress) parsedConfig.branchAddress = b.branchAddress;
        if (b.logoUrl) parsedConfig.logoUrl = b.logoUrl;
      } catch (e) {}
    }

    if (stateMap["cfg_theme"]) parsedConfig.theme = stateMap["cfg_theme"];

    if (stateMap["cfg_deposito"]) {
      try {
        const d = JSON.parse(stateMap["cfg_deposito"]);
        if (d.title) parsedConfig.depositoTitle = d.title;
        if (d.data) parsedConfig.depositoData = d.data;
      } catch (e) {}
    }

    if (stateMap["cfg_giro"]) {
      try {
        const g = JSON.parse(stateMap["cfg_giro"]);
        if (g.title) parsedConfig.giroTitle = g.title;
        if (g.data) parsedConfig.giroData = g.data;
      } catch (e) {}
    }

    if (stateMap["cfg_valas"]) {
      try {
        const v = JSON.parse(stateMap["cfg_valas"]);
        if (v.title) parsedConfig.valasTitle = v.title;
        if (v.data) parsedConfig.valasData = v.data;
        if (v.updateText) parsedConfig.valasUpdateText = v.updateText;
      } catch (e) {}
    }

    if (stateMap["cfg_running"]) parsedConfig.runningText = stateMap["cfg_running"];

    if (stateMap["cfg_queues"]) {
      try {
        const q = JSON.parse(stateMap["cfg_queues"]);
        if (q.tellers) parsedConfig.tellers = q.tellers;
        if (q.sa) parsedConfig.sa = q.sa;
        if (q.pinTeller) parsedConfig.pinTeller = q.pinTeller;
        if (q.pinSA) parsedConfig.pinSA = q.pinSA;
      } catch (e) {}
    }

    // 3. MEDIA BANNER SYNC
    let promoSlots = [];
    if (stateMap["media_promo_banner"]) {
      try { promoSlots = JSON.parse(stateMap["media_promo_banner"]); } catch (e) {}
    }
    if (!promoSlots || promoSlots.length === 0) {
      for (let key in stateMap) {
        if (key.indexOf("promo_slot_") === 0) {
          try { promoSlots.push(JSON.parse(stateMap[key])); } catch (e) {}
        }
      }
    }
    if ((!promoSlots || promoSlots.length === 0) && parsedConfig.promoSlots) {
      promoSlots = parsedConfig.promoSlots;
    }
    parsedConfig.promoSlots = promoSlots;

    let parsedCallState = {};
    try { parsedCallState = JSON.parse(stateMap["call_state"] || "{}"); } catch (e) {}

    return {
      success: true,
      lastUpdate: stateMap["last_update"] || "0",
      printerMargin: stateMap["printer_margin"] || "0",
      expiryDate: expiryDate,
      watermarkText: watermarkText,
      isExpired: isExpired,
      showCopyright: showCopyright,
      copyrightText: copyrightText,
      copyrightHideUntil: copyrightHideUntil,
      showDeveloper: showDeveloper,
      developerText: developerText,
      developerHideUntil: developerHideUntil,
      config: parsedConfig,
      callState: parsedCallState,
      queues: queues,
      lastSeqNumbers: lastSeqNumbers,
      lastIssuedCodes: lastIssuedCodes
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}
