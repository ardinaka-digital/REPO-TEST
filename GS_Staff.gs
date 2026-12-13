// ============================================================================
// FILE: GS_Staff.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Backend Operator Loket (Filter Tanggal WIB + LockService Anti-Bentrok)
// ============================================================================

function callNextTenantQueue(tenantSSId, counterName, category) {
  const lock = LockService.getScriptLock();
  try {
    if (!tenantSSId) return { success: false, message: "ID Spreadsheet tidak valid." };
    lock.waitLock(10000);

    const ss = SpreadsheetApp.openById(tenantSSId);
    const sheetLog = ss.getSheetByName("Data_Antrian");
    if (!sheetLog) return { success: false, message: "Sheet Data_Antrian tidak ditemukan." };

    const logValues = sheetLog.getDataRange().getValues();
    const todayPrefix = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");

    let targetRowIndex = -1;
    let targetData = null;

    const targetPrefix = (category === "Teller") ? "A-" : (category === "SA" || category === "Service Assistant") ? "B-" : "";

    for (let i = 1; i < logValues.length; i++) {
      // Filter Wajib Tanggal Hari Ini (WIB / GMT+7) agar antrian hari kemarin tidak terpanggil
      let timeStr = "";
      if (logValues[i][1] instanceof Date) {
        timeStr = Utilities.formatDate(logValues[i][1], "GMT+7", "yyyy-MM-dd HH:mm:ss");
      } else {
        timeStr = (logValues[i][1] || "").toString();
      }
      const isToday = timeStr.startsWith(todayPrefix) || timeStr.includes(todayPrefix);
      if (!isToday) continue;

      const rowCat = (logValues[i][3] || "").toString().trim();
      const rowStatus = (logValues[i][5] || "").toString().trim().toUpperCase();
      const rowCode = (logValues[i][2] || "").toString().trim();

      const matchesCat = (rowCat.toLowerCase() === category.toLowerCase()) ||
                         (category === "SA" && rowCat.toLowerCase() === "service assistant") ||
                         (category === "Service Assistant" && rowCat.toLowerCase() === "sa") ||
                         (targetPrefix && rowCode.startsWith(targetPrefix));

      if (matchesCat && rowStatus === "WAITING") {
        targetRowIndex = i + 1;
        targetData = logValues[i];
        break;
      }
    }

    if (targetRowIndex !== -1 && targetData) {
      sheetLog.getRange(targetRowIndex, 6).setValue("SERVING");
      sheetLog.getRange(targetRowIndex, 7).setValue(counterName);

      let sheetState = ss.getSheetByName("App_State");
      if (!sheetState) {
        sheetState = ss.insertSheet("App_State");
        sheetState.appendRow(["Key", "Value"]);
      }

      const stateValues = sheetState.getDataRange().getValues();
      let callStateObj = { mainCall: null, counters: {} };
      let stateRowIndex = -1;

      for (let i = 1; i < stateValues.length; i++) {
        if (stateValues[i][0] === "call_state") {
          try {
            callStateObj = JSON.parse(stateValues[i][1] || "{}");
          } catch (e) {
            callStateObj = { mainCall: null, counters: {} };
          }
          stateRowIndex = i + 1;
          break;
        }
      }

      const newCall = {
        code: targetData[2],
        counter: counterName,
        category: category,
        customerName: targetData[4] || "-",
        photoUrl: targetData[7] || "-",
        time: new Date().getTime()
      };

      callStateObj.mainCall = newCall;
      if (!callStateObj.counters) callStateObj.counters = {};
      callStateObj.counters[counterName] = newCall;

      if (stateRowIndex !== -1) {
        sheetState.getRange(stateRowIndex, 2).setValue(JSON.stringify(callStateObj));
      } else {
        sheetState.appendRow(["call_state", JSON.stringify(callStateObj)]);
      }

      updateTenantStateKey(ss, "last_update", new Date().getTime().toString());
      return { success: true, call: newCall };
    } else {
      return { success: false, message: "Tidak ada antrian menunggu hari ini." };
    }
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function finishTenantQueue(tenantSSId, counterName) {
  const lock = LockService.getScriptLock();
  try {
    if (!tenantSSId) return { success: false, message: "ID Spreadsheet tidak valid." };
    lock.waitLock(10000);

    const ss = SpreadsheetApp.openById(tenantSSId);
    const sheetLog = ss.getSheetByName("Data_Antrian");
    if (!sheetLog) return { success: false, message: "Sheet Data_Antrian tidak ditemukan." };

    const logValues = sheetLog.getDataRange().getValues();

    for (let i = 1; i < logValues.length; i++) {
      if ((logValues[i][6] || "").toString().trim() === counterName && (logValues[i][5] || "").toString().trim().toUpperCase() === "SERVING") {
        sheetLog.getRange(i + 1, 6).setValue("FINISHED");
      }
    }

    const sheetState = ss.getSheetByName("App_State");
    if (sheetState) {
      const stateValues = sheetState.getDataRange().getValues();
      let callStateObj = { mainCall: null, counters: {} };
      let stateRowIndex = -1;

      for (let i = 1; i < stateValues.length; i++) {
        if (stateValues[i][0] === "call_state") {
          try {
            callStateObj = JSON.parse(stateValues[i][1] || "{}");
          } catch (e) {}
          stateRowIndex = i + 1;
          break;
        }
      }

      if (callStateObj.counters && callStateObj.counters[counterName]) {
        delete callStateObj.counters[counterName];
      }

      if (callStateObj.mainCall && callStateObj.mainCall.counter === counterName) {
        callStateObj.mainCall = null;
      }

      if (stateRowIndex !== -1) {
        sheetState.getRange(stateRowIndex, 2).setValue(JSON.stringify(callStateObj));
      }
    }

    updateTenantStateKey(ss, "last_update", new Date().getTime().toString());
    return { success: true };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function recallTenantQueue(tenantSSId, counterName) {
  const lock = LockService.getScriptLock();
  try {
    if (!tenantSSId) return { success: false, message: "ID Spreadsheet tidak valid." };
    lock.waitLock(10000);

    const ss = SpreadsheetApp.openById(tenantSSId);
    const sheetState = ss.getSheetByName("App_State");
    if (!sheetState) return { success: false, message: "Sheet App_State tidak ditemukan." };

    const stateValues = sheetState.getDataRange().getValues();
    let callStateObj = { mainCall: null, counters: {} };
    let stateRowIndex = -1;

    for (let i = 1; i < stateValues.length; i++) {
      if (stateValues[i][0] === "call_state") {
        try {
          callStateObj = JSON.parse(stateValues[i][1] || "{}");
        } catch (e) {}
        stateRowIndex = i + 1;
        break;
      }
    }

    if (callStateObj.counters && callStateObj.counters[counterName]) {
      const currentCall = callStateObj.counters[counterName];
      currentCall.time = new Date().getTime();
      callStateObj.mainCall = currentCall;

      if (stateRowIndex !== -1) {
        sheetState.getRange(stateRowIndex, 2).setValue(JSON.stringify(callStateObj));
      }
      updateTenantStateKey(ss, "last_update", new Date().getTime().toString());
      return { success: true, call: currentCall };
    }
    return { success: false, message: "Tidak ada antrian aktif untuk dipanggil ulang." };
  } catch (err) {
    return { success: false, error: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
