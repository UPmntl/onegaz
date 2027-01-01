const DB_FILE_NAME = "Onegaz SCR";
const DB_SPREADSHEET_ID = "1I2214widw-0XIIIrIl6y5vP6MZt_SCa6QA22QTuAvg8";

function openDatabaseSpreadsheet() {
  try {
    if (DB_SPREADSHEET_ID) {
      return SpreadsheetApp.openById(DB_SPREADSHEET_ID);
    }
  } catch (e) {}
  const files = DriveApp.getFilesByName(DB_FILE_NAME);
  if (!files.hasNext()) throw new Error("Database file not found.");
  return SpreadsheetApp.openById(files.next().getId());
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Station Sales & Reconciliation')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function getAppData() {
  const ss = openDatabaseSpreadsheet();
  
  // 1. Fetch Dropdowns & Logo
  const dropdownSheet = ss.getSheetByName("Dropdowns");
  const ddValues = dropdownSheet.getDataRange().getValues();
  
  let unioilLubes = [];
  let beeFuelLubes = [];
  let shellLubes = [];
  let discounts = [];
  let rawLogo = ddValues[1] && ddValues[1][4] ? ddValues[1][4].toString().trim() : ""; 
  let finalLogoUrl = "";

  for (let i = 1; i < ddValues.length; i++) { 
    if (ddValues[i][0]) unioilLubes.push(ddValues[i][0]);
    if (ddValues[i][1]) beeFuelLubes.push(ddValues[i][1]);
    if (ddValues[i][2]) discounts.push(ddValues[i][2]);
    if (ddValues[i].length > 6 && ddValues[i][6]) shellLubes.push(ddValues[i][6]);
  }

  if (rawLogo) {
    if (rawLogo.startsWith("http")) {
      finalLogoUrl = rawLogo;
    } else {
      try {
        const logoFiles = DriveApp.getFilesByName(rawLogo);
        if (logoFiles.hasNext()) {
          const logoFile = logoFiles.next();
          const mimeType = logoFile.getMimeType();
          const base64 = Utilities.base64Encode(logoFile.getBlob().getBytes());
          finalLogoUrl = "data:" + mimeType + ";base64," + base64;
        }
      } catch (e) {}
    }
  }

  // 2. Fetch Logins
  const loginSheet = ss.getSheetByName("Login");
  const loginValues = loginSheet.getDataRange().getValues();
  let users = [];
  for (let i = 1; i < loginValues.length; i++) {
    const pw = loginValues[i][1] !== undefined && loginValues[i][1] !== null ? loginValues[i][1].toString().trim() : "";
    if (!pw) continue;
    users.push({
      username: loginValues[i][0] !== undefined && loginValues[i][0] !== null ? loginValues[i][0].toString().trim() : "",
      password: pw,
      role: loginValues[i][2] !== undefined && loginValues[i][2] !== null ? loginValues[i][2].toString().trim() : "",
      stations: loginValues[i][3] !== undefined && loginValues[i][3] !== null ? loginValues[i][3].toString().trim() : ""
    });
  }

  // 3. Fetch POS & Brand (Column C) data per station from "Filters" sheet
  const filtersSheet = ss.getSheetByName("Filters");
  const filterValues = filtersSheet ? filtersSheet.getDataRange().getValues() : [];
  let stationData = {};
  let stationBrands = {};
  if (filterValues.length > 0) {
    let headerRow = filterValues[0];
    let stationIdx = headerRow.indexOf("Stations");
    let posIdx = headerRow.indexOf("POS");
    let brandIdx = headerRow.indexOf("Brand");
    if (brandIdx === -1) brandIdx = 2; // Fallback to Column C

    for (let i = 1; i < filterValues.length; i++) {
      let stationName = stationIdx > -1 ? filterValues[i][stationIdx] : filterValues[i][4];
      if (!stationName) continue;
      let stClean = stationName.toString().trim();
      if (posIdx > -1 && filterValues[i][posIdx]) {
        stationData[stClean] = filterValues[i][posIdx].toString().trim();
      }
      if (brandIdx > -1 && filterValues[i][brandIdx]) {
        stationBrands[stClean] = filterValues[i][brandIdx].toString().trim();
      }
    }
  }

  // 4. Fetch Pumps Configuration dynamically per Station
  // Products are in Column B (index 1), Stations in Row 1 starting C1 (index 2 onwards), Pump locations in C2:AF26+
  const pumpsSheet = ss.getSheetByName("Pumps") || ss.getSheets().find(s => s.getName().trim().toLowerCase() === "pumps");
  let stationConfig = {};
  
  if (pumpsSheet) {
    const pumpsValues = pumpsSheet.getDataRange().getValues();
    if (pumpsValues.length > 0) {
      const headerRow = pumpsValues[0];
      let prodIdx = headerRow.findIndex(h => h !== undefined && h !== null && h.toString().trim().toUpperCase().startsWith("PRODUCT"));
      if (prodIdx < 0) prodIdx = 1; // Default to Column B
      const firstStationCol = prodIdx + 1; // Column C onwards (when prodIdx is 1)

      // Initialize config objects for all stations found in Row 1 (C1 onwards)
      for (let col = firstStationCol; col < headerRow.length; col++) {
        const stName = headerRow[col] !== undefined && headerRow[col] !== null ? headerRow[col].toString().trim() : "";
        if (stName) {
          stationConfig[stName] = { products: [], pumps: {} };
        }
      }

      // Map rows starting from Row 2 (index 1)
      for (let i = 1; i < pumpsValues.length; i++) {
        const rawProd = pumpsValues[i][prodIdx];
        if (rawProd === undefined || rawProd === null) continue;
        const product = rawProd.toString().trim();
        if (!product) continue;

        for (let col = firstStationCol; col < headerRow.length; col++) {
          const stName = headerRow[col] !== undefined && headerRow[col] !== null ? headerRow[col].toString().trim() : "";
          if (!stName || !stationConfig[stName]) continue;

          const rawPump = pumpsValues[i][col];
          if (rawPump === undefined || rawPump === null) continue;
          const pumpStr = rawPump.toString().trim();
          if (!pumpStr || pumpStr.toLowerCase() === "none") continue;
          const pumpNum = pumpStr.replace(/^pump\s*/i, "").trim() || pumpStr;

          if (!stationConfig[stName].products.includes(product)) {
            stationConfig[stName].products.push(product);
            stationConfig[stName].pumps[product] = [];
          }
          stationConfig[stName].pumps[product].push(pumpNum);
        }
      }
    }
  }

  // 4b. Fetch UGT Tank Capacities per Station & Product
  // Stations in Column B (index 1), Products in Row 1 starting C1 (index 2 onwards), Tank sizes in C2:I25+
  let ugtConfig = {};
  try {
    const ugtSheet = ss.getSheetByName("UGT") || ss.getSheets().find(s => s.getName().trim().toLowerCase() === "ugt");
    if (ugtSheet) {
      const ugtValues = ugtSheet.getDataRange().getValues();
      if (ugtValues.length > 1) {
        const ugtHeader = ugtValues[0];
        const stColIdx = 1; // Column B
        const firstProdCol = 2; // Column C onwards

        for (let i = 1; i < ugtValues.length; i++) {
          const rawSt = ugtValues[i][stColIdx];
          if (rawSt === undefined || rawSt === null) continue;
          const stName = rawSt.toString().trim();
          if (!stName) continue;

          if (!ugtConfig[stName]) ugtConfig[stName] = {};

          for (let col = firstProdCol; col < ugtHeader.length; col++) {
            const rawProd = ugtHeader[col];
            if (rawProd === undefined || rawProd === null) continue;
            const prodName = rawProd.toString().trim();
            if (!prodName) continue;

            const rawSize = ugtValues[i][col];
            if (rawSize === undefined || rawSize === null) continue;
            const sizeStr = rawSize.toString().trim();
            if (!sizeStr || sizeStr.toLowerCase() === "none") continue;

            const numericSize = parseFloat(sizeStr.replace(/,/g, ""));
            if (!isNaN(numericSize) && numericSize > 0) {
              const kSize = numericSize >= 1000 ? (numericSize / 1000) : numericSize;
              ugtConfig[stName][prodName] = String(kSize);
            } else {
              ugtConfig[stName][prodName] = sizeStr;
            }
          }
        }
      }
    }
  } catch (ugtErr) {
    Logger.log("UGT parse error: " + ugtErr);
  }

  // 5. Fetch Last 30 Days Shift Logs & Latest Carryover Readings (Meters, Totalizer, Dipstick) per Station
  let shiftLogs = [];
  let lastMeterReadings = {};
  let lastShiftCarryover = {};
  const logsSheet = ss.getSheetByName("Shift_Logs");
  if (logsSheet) {
    const logValues = logsSheet.getDataRange().getValues();
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Manila";
    const cutoff = new Date();
    cutoff.setDate(cutoff.getDate() - 30);
    cutoff.setHours(0, 0, 0, 0);

    const rowsByStation = {};

    for (let i = 0; i < logValues.length; i++) {
      const row = logValues[i];
      const col0 = row[0];
      const stName = row[1] !== undefined && row[1] !== null ? row[1].toString().trim() : "";
      const shift = row[2] !== undefined && row[2] !== null ? row[2].toString().trim() : "";

      // Skip header row if present
      if (i === 0 && (stName.toLowerCase() === "station" || (typeof col0 === "string" && col0.toLowerCase().includes("timestamp")))) {
        continue;
      }
      if (!stName) continue;

      const dateInfo = extractShiftDateInfo(row, tz);
      const shiftDateObj = dateInfo.dateObj;
      const shiftDateStr = dateInfo.dateStr;

      let parsedPayload = null;
      if (row.length > 9 && row[9]) {
        try {
          parsedPayload = JSON.parse(row[9].toString());
        } catch (e) {}
      }

      const elecClose = row.length > 7 && row[7] !== "" && row[7] !== null && row[7] !== undefined ? row[7].toString().trim() : "";
      const waterClose = row.length > 8 && row[8] !== "" && row[8] !== null && row[8] !== undefined ? row[8].toString().trim() : "";

      if (shiftDateObj && shiftDateObj >= cutoff && shift) {
        shiftLogs.push({
          rowIndex: i + 1,
          station: stName,
          date: shiftDateStr,
          shift: shift,
          payload: parsedPayload
        });
      }

      if (!rowsByStation[stName]) rowsByStation[stName] = [];
      rowsByStation[stName].push({
        rowIndex: i + 1,
        dateStr: shiftDateStr,
        shift: shift,
        sortKey: getShiftSortKey(shiftDateStr, shift),
        elecClose: elecClose,
        waterClose: waterClose,
        payload: parsedPayload
      });
    }

    // Chronologically sync each shift's Opening from the previous shift's Closing & build latest carryover per station
    const syncedPayloadByRow = {};
    Object.keys(rowsByStation).forEach(stName => {
      const sorted = rowsByStation[stName].slice().sort(function(a, b) {
        if (a.sortKey !== b.sortKey) return a.sortKey.localeCompare(b.sortKey);
        return a.rowIndex - b.rowIndex;
      });

      for (let k = 1; k < sorted.length; k++) {
        const prevRow = sorted[k - 1];
        const currRow = sorted[k];
        if (prevRow.payload && currRow.payload && isImmediatePreviousShift(prevRow.dateStr, prevRow.shift, currRow.dateStr, currRow.shift)) {
          syncOpeningFromPrevious(prevRow, currRow);
          syncedPayloadByRow[currRow.rowIndex] = currRow.payload;
        }
      }

      const co = buildStationCarryover(sorted);
      lastShiftCarryover[stName] = co;
      if (co.elecClose !== "" || co.waterClose !== "") {
        lastMeterReadings[stName] = { elecClose: co.elecClose, waterClose: co.waterClose };
      }
    });

    // Apply synced payloads back to shiftLogs so editing any shift immediately shows accurate Opening readings
    shiftLogs.forEach(function(logItem) {
      if (syncedPayloadByRow[logItem.rowIndex]) {
        logItem.payload = syncedPayloadByRow[logItem.rowIndex];
      }
    });
  }

  return {
    unioilLubes: unioilLubes,
    beeFuelLubes: beeFuelLubes,
    shellLubes: shellLubes,
    discounts: discounts,
    logoUrl: finalLogoUrl,
    users: users,
    stationData: stationData,
    stationBrands: stationBrands,
    stationConfig: stationConfig,
    ugtConfig: ugtConfig,
    shiftLogs: shiftLogs,
    lastMeterReadings: lastMeterReadings,
    lastShiftCarryover: lastShiftCarryover
  };
}

function syncOpeningFromPrevious(prevRow, nextRow) {
  let changed = false;
  if (!prevRow || !nextRow || !prevRow.payload || !nextRow.payload) return false;

  // Cascade Totalizer Closing -> Next Shift Totalizer Opening
  if (prevRow.payload.totalizer && nextRow.payload.totalizer) {
    Object.keys(prevRow.payload.totalizer).forEach(function(prod) {
      const prevPumps = prevRow.payload.totalizer[prod] || [];
      const nextPumps = nextRow.payload.totalizer[prod] || [];
      prevPumps.forEach(function(pp) {
        if (!pp || pp.close === undefined || pp.close === "") return;
        const matchNext = nextPumps.find(function(np) { return np && String(np.pump).trim() === String(pp.pump).trim(); });
        if (matchNext && matchNext.open !== pp.close) {
          matchNext.open = pp.close;
          changed = true;
        }
      });
    });
  }

  // Cascade Dipstick Closing -> Next Shift Dipstick Opening
  if (prevRow.payload.dipstick && nextRow.payload.dipstick) {
    Object.keys(prevRow.payload.dipstick).forEach(function(prod) {
      const pd = prevRow.payload.dipstick[prod];
      const nd = nextRow.payload.dipstick[prod];
      if (pd && nd && pd.close !== undefined && pd.close !== "" && nd.open !== pd.close) {
        nd.open = pd.close;
        changed = true;
      }
    });
  }

  // Cascade Electricity & Water Meter Closing -> Next Shift Meter Opening
  if (nextRow.payload.meters) {
    const prevElecClose = (prevRow.payload.meters && prevRow.payload.meters.elecClose) ? prevRow.payload.meters.elecClose : prevRow.elecClose;
    const prevWaterClose = (prevRow.payload.meters && prevRow.payload.meters.waterClose) ? prevRow.payload.meters.waterClose : prevRow.waterClose;
    if (prevElecClose !== "" && nextRow.payload.meters.elecOpen !== prevElecClose) {
      nextRow.payload.meters.elecOpen = prevElecClose;
      changed = true;
    }
    if (prevWaterClose !== "" && nextRow.payload.meters.waterOpen !== prevWaterClose) {
      nextRow.payload.meters.waterOpen = prevWaterClose;
      changed = true;
    }
  }

  return changed;
}

function getShiftRankNum(shiftStr) {
  const s = (shiftStr || "").toString().trim().toLowerCase();
  if (s.indexOf("1") === 0 || s.indexOf("first") > -1) return 1;
  if (s.indexOf("2") === 0 || s.indexOf("second") > -1) return 2;
  if (s.indexOf("3") === 0 || s.indexOf("third") > -1) return 3;
  return 0;
}

function getPreviousIsoDate(isoDate) {
  if (!isoDate || isoDate.length < 10) return "";
  const parts = isoDate.split("-");
  if (parts.length !== 3) return "";
  const d = new Date(Date.UTC(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10) - 1));
  const y = d.getUTCFullYear();
  const m = ("0" + (d.getUTCMonth() + 1)).slice(-2);
  const day = ("0" + d.getUTCDate()).slice(-2);
  return y + "-" + m + "-" + day;
}

function isImmediatePreviousShift(prevDate, prevShift, currDate, currShift) {
  if (!prevDate || !currDate) return false;
  const pRank = getShiftRankNum(prevShift);
  const cRank = getShiftRankNum(currShift);
  if (prevDate === currDate) {
    return cRank > 1 && pRank === (cRank - 1);
  }
  if (cRank === 1) {
    return prevDate === getPreviousIsoDate(currDate);
  }
  return false;
}

function getShiftSortKey(dateStr, shiftStr) {
  const s = (shiftStr || "").toString().trim().toLowerCase();
  let rank = "9";
  if (s.indexOf("1st") > -1 || s === "1") rank = "1";
  else if (s.indexOf("2nd") > -1 || s === "2") rank = "2";
  else if (s.indexOf("3rd") > -1 || s === "3") rank = "3";
  return (dateStr || "0000-00-00") + "|" + rank;
}

function buildStationCarryover(stationRows) {
  const sorted = stationRows.slice().sort(function(a, b) {
    if (a.sortKey !== b.sortKey) return a.sortKey.localeCompare(b.sortKey);
    return a.rowIndex - b.rowIndex;
  });

  const co = { elecClose: "", waterClose: "", totalizerClose: {}, dipstickClose: {} };
  sorted.forEach(function(item) {
    if (item.elecClose !== "") co.elecClose = item.elecClose;
    if (item.waterClose !== "") co.waterClose = item.waterClose;
    if (item.payload) {
      if (item.payload.totalizer) {
        Object.keys(item.payload.totalizer).forEach(function(prod) {
          const pumpsArr = item.payload.totalizer[prod];
          if (Array.isArray(pumpsArr)) {
            if (!co.totalizerClose[prod]) co.totalizerClose[prod] = {};
            pumpsArr.forEach(function(pItem) {
              if (pItem && pItem.pump !== undefined && pItem.close !== undefined && pItem.close !== "") {
                co.totalizerClose[prod][String(pItem.pump)] = pItem.close;
              }
            });
          }
        });
      }
      if (item.payload.dipstick) {
        Object.keys(item.payload.dipstick).forEach(function(prod) {
          const dItem = item.payload.dipstick[prod];
          if (dItem && dItem.close !== undefined && dItem.close !== "") {
            co.dipstickClose[prod] = dItem.close;
          }
        });
      }
    }
  });
  return co;
}

function extractShiftDateInfo(row, tz) {
  let dateObj = null;
  let dateStr = "";
  const col0 = row[0];
  const rawShiftDate = row.length > 6 ? row[6] : null;

  if (rawShiftDate instanceof Date && !isNaN(rawShiftDate.getTime())) {
    dateObj = rawShiftDate;
    dateStr = Utilities.formatDate(rawShiftDate, tz, "yyyy-MM-dd");
  } else if (rawShiftDate && rawShiftDate.toString().trim() !== "") {
    const rawStr = rawShiftDate.toString().trim();
    const parsed = new Date(rawStr);
    if (!isNaN(parsed.getTime())) {
      dateObj = parsed;
      dateStr = Utilities.formatDate(parsed, tz, "yyyy-MM-dd");
    } else {
      dateStr = rawStr;
    }
  } else if (col0 instanceof Date && !isNaN(col0.getTime())) {
    dateObj = col0;
    dateStr = Utilities.formatDate(col0, tz, "yyyy-MM-dd");
  } else if (col0 && col0.toString().trim() !== "") {
    const parsed = new Date(col0.toString().trim());
    if (!isNaN(parsed.getTime())) {
      dateObj = parsed;
      dateStr = Utilities.formatDate(parsed, tz, "yyyy-MM-dd");
    }
  }
  return { dateObj: dateObj, dateStr: dateStr };
}

function isFuelTransStationServer(ss, stationName) {
  if (!ss || !stationName) return false;
  const filtersSheet = ss.getSheetByName("Filters");
  if (!filtersSheet || filtersSheet.getLastRow() <= 1) return false;
  const vals = filtersSheet.getDataRange().getValues();
  const hdr = vals[0];
  let stIdx = hdr.indexOf("Stations");
  let posIdx = hdr.indexOf("POS");
  if (stIdx === -1) stIdx = 4; // Column E
  if (posIdx === -1) posIdx = 7; // Column H

  const norm = function(s) {
    return (s || "").toString().trim().toLowerCase().replace(/^(unioil|bee\s*fuel|bee\s*bay|onegaz)\s+/i, "").replace(/[\s\-_]+/g, " ");
  };
  const target = norm(stationName);
  for (let i = 1; i < vals.length; i++) {
    const st = norm(vals[i][stIdx]);
    if (st && (st === target || target.indexOf(st) > -1 || st.indexOf(target) > -1)) {
      const posType = (vals[i][posIdx] || "").toString().trim().toLowerCase();
      return posType === "fueltrans";
    }
  }
  return false;
}

function processShiftReport(formData) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    // Open spreadsheet & resolve station metadata BEFORE acquiring the global lock
    const ss = openDatabaseSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Manila";
    const isFuelTrans = isFuelTransStationServer(ss, formData.station);
    const savedShiftRank = getShiftRankNum(formData.shift);

    // Wait up to 30s cleanly; return a friendly busy message instead of throwing a raw lock exception
    lockAcquired = lock.tryLock(30000);
    if (!lockAcquired) {
      return {
        success: false,
        busy: true,
        message: "Server is currently busy saving reports from other stations. Please wait 5 seconds and click Submit again."
      };
    }
    
    let logsSheet = ss.getSheetByName("Shift_Logs");
    if (!logsSheet) {
      logsSheet = ss.insertSheet("Shift_Logs");
      logsSheet.appendRow([
        "Timestamp", "Station", "Shift", "Total Sales", "Total Difference",
        "Status", "Shift Date", "Electricity Closing", "Water Closing", "Form Data JSON"
      ]);
    }

    const editRowIndex = formData.editRowIndex ? parseInt(formData.editRowIndex, 10) : null;
    const targetStation = (formData.station || "").toString().trim().toLowerCase();
    const targetDate = (formData.date || "").toString().trim();
    const targetShift = (formData.shift || "").toString().trim().toLowerCase();

    // Reject duplicate entries for the same station, same date, and same shift
    const existingValues = logsSheet.getDataRange().getValues();
    for (let i = 0; i < existingValues.length; i++) {
      const sheetRowNum = i + 1;
      if (editRowIndex && sheetRowNum === editRowIndex) continue;

      const row = existingValues[i];
      const st = row[1] !== undefined && row[1] !== null ? row[1].toString().trim().toLowerCase() : "";
      const sh = row[2] !== undefined && row[2] !== null ? row[2].toString().trim().toLowerCase() : "";
      if (i === 0 && st === "station") continue;
      if (!st || !sh) continue;

      const rowDateStr = extractShiftDateInfo(row, tz).dateStr;
      if (st === targetStation && rowDateStr === targetDate && sh === targetShift) {
        return {
          success: false,
          duplicate: true,
          message: "Duplicate entry rejected: A report for " + formData.station + " on " + formData.date + " (" + formData.shift + ") already exists. Please use the Edit button in Last 30 Days Input if you want to modify it."
        };
      }
    }

    // Capture previous payload BEFORE overwriting on edit so we can highlight exact changes
    let prevPayloadObj = null;
    if (editRowIndex && editRowIndex >= 1 && editRowIndex <= existingValues.length) {
      const prevRow = existingValues[editRowIndex - 1];
      if (prevRow && prevRow.length > 9 && prevRow[9]) {
        try { prevPayloadObj = JSON.parse(prevRow[9].toString()); } catch (e) {}
      }
    }

    const nowTs = new Date();
    const payloadStr = formData.payload ? JSON.stringify(formData.payload) : "";
    const rowData = [
      nowTs,
      formData.station,
      formData.shift,
      formData.totalSales,
      formData.totalDifference,
      editRowIndex ? "Updated" : "Submitted",
      formData.date || "",
      formData.elecClose !== undefined && formData.elecClose !== null ? formData.elecClose : "",
      formData.waterClose !== undefined && formData.waterClose !== null ? formData.waterClose : "",
      payloadStr
    ];

    let savedRowIndex = null;
    if (editRowIndex && editRowIndex >= 1 && editRowIndex <= logsSheet.getLastRow()) {
      logsSheet.getRange(editRowIndex, 1, 1, rowData.length).setValues([rowData]);
      savedRowIndex = editRowIndex;
      existingValues[editRowIndex - 1] = rowData;
    } else {
      logsSheet.appendRow(rowData);
      savedRowIndex = logsSheet.getLastRow();
      existingValues.push(rowData);
    }

    // Record permanent audit trail in Input_Logs (preserves every submission, edit diff, and Gmail actor)
    try {
      const diffChanges = editRowIndex ? computeShiftPayloadDiff(prevPayloadObj, formData.payload) : [];
      appendInputLog(ss, nowTs, editRowIndex ? "Update" : "Submission", formData, diffChanges, savedRowIndex);
    } catch (auditErr) {
      Logger.log("appendInputLog error: " + auditErr);
    }

    // Reuse existingValues in memory (avoids a slow redundant full-sheet read)
    const stationRows = [];
    for (let i = 0; i < existingValues.length; i++) {
      const row = existingValues[i];
      const st = row[1] !== undefined && row[1] !== null ? row[1].toString().trim() : "";
      const sh = row[2] !== undefined && row[2] !== null ? row[2].toString().trim() : "";
      if (i === 0 && st.toLowerCase() === "station") continue;
      if (st.toLowerCase() !== targetStation) continue;

      const dStr = extractShiftDateInfo(row, tz).dateStr;
      let pObj = null;
      if (row.length > 9 && row[9]) {
        try { pObj = JSON.parse(row[9].toString()); } catch (e) {}
      }
      stationRows.push({
        rowIndex: i + 1,
        dateStr: dStr,
        shift: sh,
        sortKey: getShiftSortKey(dStr, sh),
        elecClose: row.length > 7 && row[7] !== "" && row[7] !== null && row[7] !== undefined ? row[7].toString().trim() : "",
        waterClose: row.length > 8 && row[8] !== "" && row[8] !== null && row[8] !== undefined ? row[8].toString().trim() : "",
        payload: pObj
      });
    }

    stationRows.sort(function(a, b) {
      if (a.sortKey !== b.sortKey) return a.sortKey.localeCompare(b.sortKey);
      return a.rowIndex - b.rowIndex;
    });

    const dirtyOptionBRows = [savedRowIndex];

    let updatedNextShift = null;
    const savedPos = stationRows.findIndex(function(r) { return r.rowIndex === savedRowIndex; });
    // Enforce authoritative Opening readings from immediate previous shift in Shift_Logs (prevents stale-browser double-counting)
    if (savedPos > 0) {
      const prevShiftRow = stationRows[savedPos - 1];
      const currShiftRow = stationRows[savedPos];
      if (isImmediatePreviousShift(prevShiftRow.dateStr, prevShiftRow.shift, currShiftRow.dateStr, currShiftRow.shift) && syncOpeningFromPrevious(prevShiftRow, currShiftRow)) {
        logsSheet.getRange(savedRowIndex, 10).setValue(JSON.stringify(currShiftRow.payload));
      }
    }
    if (savedPos > -1 && savedPos < stationRows.length - 1) {
      const prevRow = stationRows[savedPos];
      const nextRow = stationRows[savedPos + 1];
      if (isImmediatePreviousShift(prevRow.dateStr, prevRow.shift, nextRow.dateStr, nextRow.shift) && syncOpeningFromPrevious(prevRow, nextRow)) {
        logsSheet.getRange(nextRow.rowIndex, 10).setValue(JSON.stringify(nextRow.payload));
        updatedNextShift = {
          rowIndex: nextRow.rowIndex,
          payload: nextRow.payload
        };
        dirtyOptionBRows.push(nextRow.rowIndex);
      }
    }

    // FuelTrans same-day cascade: if 1st or 2nd shift was edited/saved, recalculate later shifts' POS from saved X-Reading
    const updatedSameDayShifts = [];
    if (isFuelTrans && targetDate && (savedShiftRank === 1 || savedShiftRank === 2)) {
      const sameDayRows = stationRows.filter(function(r) {
        return r.dateStr === targetDate && r.payload && r.payload.recon;
      });
      const cumPos = {};
      sameDayRows.forEach(function(r) {
        const rk = getShiftRankNum(r.shift);
        const rec = r.payload.recon;
        if (rk > savedShiftRank && (rk === 2 || rk === 3)) {
          let changed = false;
          let newTotalPos = 0;
          let newTotalActual = 0;
          Object.keys(rec).forEach(function(itemName) {
            const obj = rec[itemName];
            if (!obj) return;
            const normKey = itemName.replace(/Paymaya/g, "Maya");
            const priorSum = cumPos[normKey] || 0;
            let posVal = parseDashNum(obj.pos);
            if (obj.xReading !== undefined && obj.xReading !== null && obj.xReading.toString().trim() !== "") {
              const xNum = parseDashNum(obj.xReading);
              posVal = xNum - priorSum;
              const fmtPos = posVal.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
              if (obj.pos !== fmtPos) {
                obj.pos = fmtPos;
                changed = true;
              }
            }
            newTotalPos += posVal;
            newTotalActual += parseDashNum(obj.actual);
          });
          if (changed) {
            const newTotalDiff = newTotalActual - newTotalPos;
            logsSheet.getRange(r.rowIndex, 4).setValue(newTotalPos);
            logsSheet.getRange(r.rowIndex, 5).setValue(newTotalDiff);
            logsSheet.getRange(r.rowIndex, 10).setValue(JSON.stringify(r.payload));
            updatedSameDayShifts.push({
              rowIndex: r.rowIndex,
              payload: r.payload
            });
            dirtyOptionBRows.push(r.rowIndex);
          }
        }
        // Accumulate this shift's POS for subsequent shifts on the same day
        Object.keys(rec).forEach(function(itemName) {
          const obj = rec[itemName];
          if (!obj) return;
          const normKey = itemName.replace(/Paymaya/g, "Maya");
          cumPos[normKey] = (cumPos[normKey] || 0) + parseDashNum(obj.pos);
        });
      });
    }

    // Queue affected Shift_Logs rows for fast background Option B sync (Option 1: instant save!)
    try {
      enqueueOptionBDirtyRows(dirtyOptionBRows);
    } catch (qErr) {}

    // Release lock immediately once all sheet writes are finished
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (e) {}
      lockAcquired = false;
    }

    const latestCarryover = buildStationCarryover(stationRows);

    return {
      success: true,
      isEdit: !!editRowIndex,
      rowIndex: savedRowIndex,
      updatedNextShift: updatedNextShift,
      updatedSameDayShifts: updatedSameDayShifts,
      latestCarryover: latestCarryover,
      message: editRowIndex ? "Report successfully updated." : "Report successfully submitted."
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function parseDashNum(v) {
  if (v === undefined || v === null || v === "") return 0;
  if (typeof v === "number") return isNaN(v) ? 0 : v;
  const n = parseFloat(v.toString().replace(/,/g, ""));
  return isNaN(n) ? 0 : n;
}

function ensureHistoricalVolumeSheet(ss) {
  let sh = ss.getSheetByName("Historical_Volume");
  if (!sh) {
    sh = ss.insertSheet("Historical_Volume");
    const headers = [
      "Date", "Station", "Diesel", "Gas 91", "Gas 95", "Kero",
      "Cash", "Maya", "P.O.", "Consumables"
    ];
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground("#0b132b")
      .setFontColor("#ffffff")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 110);
    sh.setColumnWidth(2, 160);
    for (let c = 3; c <= headers.length; c++) {
      sh.setColumnWidth(c, 105);
    }
  }
  return sh;
}

function canonicalDashStation(rawName) {
  if (!rawName) return "";
  let s = rawName.toString().trim().replace(/\s+/g, " ");
  // Remove leading "Unioil" or "Bee Fuel" prefix (keep "Bee Bay" intact)
  s = s.replace(/^(unioil|bee\s+fuel)[\s\-]*/i, "").trim();
  const low = s.toLowerCase();
  if (low === "tanza" || low === "daang amaya" || low === "amaya") return "Amaya";
  return s || rawName.toString().trim();
}

function getDashboardData() {
  const ss = openDatabaseSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || "Asia/Manila";

  // Read historical daily volumes from "Historical Data" sheet
  const histSheet = ss.getSheetByName("Historical Data") ||
    ss.getSheets().find(function(s) { return s.getName().trim().toLowerCase() === "historical data"; });

  // Map keyed by "stationLower|YYYY-MM-DD"
  const dailyMap = {};
  const liveKeys = {};
  const stationSet = {};
  const balanceLogs = [];
  const liveBalanceKeys = {};
  const shiftVolMap = {};

  function normalizeBalanceTankKey(rawProd) {
    const up = (rawProd || "").toString().trim().toUpperCase().replace(/\s+/g, " ");
    if (up === "ADO 1" || up === "DIESEL" || up === "DIESEL 1") return "Diesel 1";
    if (up === "ADO 2" || up === "DIESEL 2") return "Diesel 2";
    if (up === "ADO 3" || up === "DIESEL 3") return "Diesel 3";
    if (up === "GAS 91" || up === "GAS91") return "GAS 91";
    if (up === "GAS 95" || up === "GAS95") return "GAS 95";
    if (up === "GAS 95 2" || up === "GAS95 2") return "GAS 95 2";
    if (up === "KERO" || up === "KEROSENE") return "KERO";
    return rawProd ? rawProd.toString().trim() : "";
  }

  function addToDaily(rawStName, dateStr, d, g91, g95, kero, cash, maya, po, cons, fleet, isLive) {
    const stName = canonicalDashStation(rawStName);
    if (!stName || !dateStr) return;
    const stLow = stName.toLowerCase();
    if (stLow === "all" || stLow === "all stations") return; // Ignore non-station "ALL" rows
    const key = stLow + "|" + dateStr;
    if (!isLive && liveKeys[key]) return; // Live Shift_Logs takes precedence over Historical Data

    if (!dailyMap[key]) {
      dailyMap[key] = {
        date: dateStr,
        station: stName,
        diesel: 0,
        gas91: 0,
        gas95: 0,
        kero: 0,
        total: 0,
        cash: 0,
        maya: 0,
        po: 0,
        consumables: 0,
        fleet: 0
      };
    }
    const rec = dailyMap[key];
    rec.diesel += d;
    rec.gas91 += g91;
    rec.gas95 += g95;
    rec.kero += kero;
    rec.total = rec.diesel + rec.gas91 + rec.gas95 + rec.kero;
    rec.cash += cash;
    rec.maya += maya;
    rec.po += po;
    rec.consumables += cons;
    rec.fleet += fleet;

    if (isLive) liveKeys[key] = true;
    stationSet[stName] = true;
  }

  // 1. Aggregate Live Shift_Logs
  const logsSheet = ss.getSheetByName("Shift_Logs");
  if (logsSheet && logsSheet.getLastRow() > 0) {
    const logValues = logsSheet.getDataRange().getValues();
    for (let i = 0; i < logValues.length; i++) {
      const row = logValues[i];
      const stName = row[1] !== undefined && row[1] !== null ? row[1].toString().trim() : "";
      if (i === 0 && stName.toLowerCase() === "station") continue;
      if (!stName) continue;

      const dateStr = extractShiftDateInfo(row, tz).dateStr;
      if (!dateStr || dateStr.length < 10) continue;

      let payload = null;
      if (row.length > 9 && row[9]) {
        try { payload = JSON.parse(row[9].toString()); } catch (e) {}
      }
      if (!payload) continue;

      let diesel = 0, gas91 = 0, gas95 = 0, kero = 0;
      if (payload.totalizer) {
        Object.keys(payload.totalizer).forEach(function(prod) {
          const up = prod.toString().trim().toUpperCase();
          let prodSold = 0;
          (payload.totalizer[prod] || []).forEach(function(p) {
            if (!p || p.close === undefined || p.close === "") return;
            const sold = (parseDashNum(p.close) - parseDashNum(p.calib)) - parseDashNum(p.open);
            prodSold += sold;
          });
          if (up === "ADO 1" || up === "ADO 2" || up.indexOf("DIESEL") > -1) diesel += prodSold;
          else if (up === "GAS 91") gas91 += prodSold;
          else if (up === "GAS 95") gas95 += prodSold;
          else if (up === "KERO" || up === "KEROSENE") kero += prodSold;
        });
      }

      let maya = 0, po = 0, cons = 0, fleet = 0;
      if (Array.isArray(payload.businessChannels)) {
        payload.businessChannels.forEach(function(bc) {
          if (!bc || !bc.channel) return;
          const ch = bc.channel.toString().trim().toLowerCase();
          const chTot = parseDashNum(bc.ado) + parseDashNum(bc.g91) + parseDashNum(bc.g95);
          if (ch === "credit card" || ch.indexOf("maya") > -1) maya += chTot;
          else if (ch === "p.o" || ch === "p.o." || ch.indexOf("local") > -1) po += chTot;
          else if (ch.indexOf("consumable") > -1) cons += chTot;
          else if (ch.indexOf("fleet") > -1) fleet += chTot;
        });
      }

      const totVol = diesel + gas91 + gas95 + kero;
      const cash = Math.max(0, totVol - (maya + po + cons + fleet));
      addToDaily(stName, dateStr, diesel, gas91, gas95, kero, cash, maya, po, cons, fleet, true);

      // Collect per-shift volumes for Dashboard "Shift Daily Volume" table (single station view)
      const canonSt = canonicalDashStation(stName);
      const canonLow = canonSt.toLowerCase();
      const shiftStr = row[2] !== undefined && row[2] !== null ? row[2].toString().trim() : "";
      const shiftRank = getShiftRankNum(shiftStr) || 1;
      if (canonSt && canonLow !== "all" && canonLow !== "all stations") {
        shiftVolMap[canonLow + "|" + dateStr + "|" + shiftRank] = {
          date: dateStr,
          station: canonSt,
          shift: shiftStr || (shiftRank === 1 ? "1st Shift" : (shiftRank === 2 ? "2nd Shift" : "3rd Shift")),
          shiftRank: shiftRank,
          diesel: Math.round(diesel * 100) / 100,
          gas91: Math.round(gas91 * 100) / 100,
          gas95: Math.round(gas95 * 100) / 100,
          kero: Math.round(kero * 100) / 100,
          total: Math.round(totVol * 100) / 100
        };
      }

      // Collect per-shift closing dipstick balances for Dashboard Balances card
      if (canonSt && canonLow !== "all" && canonLow !== "all stations" && payload.dipstick && typeof payload.dipstick === "object") {
        const dipObj = {};
        let hasAnyDip = false;
        Object.keys(payload.dipstick).forEach(function(prod) {
          const d = payload.dipstick[prod];
          if (d && d.close !== undefined && d.close !== null && d.close.toString().trim() !== "") {
            const tankKey = normalizeBalanceTankKey(prod);
            if (tankKey) {
              dipObj[tankKey] = Math.round(parseDashNum(d.close));
              hasAnyDip = true;
            }
          }
        });
        if (hasAnyDip) {
          balanceLogs.push({
            date: dateStr,
            station: canonSt,
            shift: shiftStr || "1st Shift",
            shiftRank: shiftRank || 1,
            isHistorical: false,
            dipstick: dipObj
          });
          liveBalanceKeys[canonLow + "|" + dateStr] = true;
        }
      }
    }
  }

  // 2. Merge "Historical Data" rows (skipped if same Station + Date already exists in Shift_Logs)
  if (histSheet && histSheet.getLastRow() > 1) {
    const hValues = histSheet.getDataRange().getValues();
    const normHdr = function(s) {
      return (s || "").toString().trim().toLowerCase().replace(/[^a-z0-9]/g, "");
    };
    const hdrMap = {};
    for (let c = 0; c < hValues[0].length; c++) {
      const k = normHdr(hValues[0][c]);
      if (k && hdrMap[k] === undefined) hdrMap[k] = c;
    }

    const idxDate = hdrMap["date"] !== undefined ? hdrMap["date"] : 0;
    const idxSt = hdrMap["stations"] !== undefined ? hdrMap["stations"] : (hdrMap["station"] !== undefined ? hdrMap["station"] : 1);
    const idxDiesel = hdrMap["diesel"] !== undefined ? hdrMap["diesel"] : 2;
    const idxGas91 = hdrMap["gas91"] !== undefined ? hdrMap["gas91"] : 3;
    const idxGas95 = hdrMap["gas95"] !== undefined ? hdrMap["gas95"] : 4;
    const idxKero = hdrMap["kero"] !== undefined ? hdrMap["kero"] : (hdrMap["kerosene"] !== undefined ? hdrMap["kerosene"] : 5);
    const idxCash = hdrMap["cashvolume"] !== undefined ? hdrMap["cashvolume"] : (hdrMap["cash"] !== undefined ? hdrMap["cash"] : -1);
    const idxFleet = hdrMap["fleetvolume"] !== undefined ? hdrMap["fleetvolume"] : (hdrMap["fleet"] !== undefined ? hdrMap["fleet"] : -1);
    const idxPo = hdrMap["povolume"] !== undefined ? hdrMap["povolume"] : (hdrMap["po"] !== undefined ? hdrMap["po"] : -1);
    const idxCons = hdrMap["consumablevolume"] !== undefined ? hdrMap["consumablevolume"] : (hdrMap["consumablesvolume"] !== undefined ? hdrMap["consumablesvolume"] : (hdrMap["consumables"] !== undefined ? hdrMap["consumables"] : -1));
    const idxCc = hdrMap["creditcardvolume"] !== undefined ? hdrMap["creditcardvolume"] : (hdrMap["mayavolume"] !== undefined ? hdrMap["mayavolume"] : (hdrMap["maya"] !== undefined ? hdrMap["maya"] : -1));
    const idxBalD1 = hdrMap["balancediesel1"] !== undefined ? hdrMap["balancediesel1"] : -1;
    const idxBalD2 = hdrMap["balancediesel2"] !== undefined ? hdrMap["balancediesel2"] : -1;
    const idxBalD3 = hdrMap["balancediesel3"] !== undefined ? hdrMap["balancediesel3"] : -1;
    const idxBalG91 = hdrMap["balancegas91"] !== undefined ? hdrMap["balancegas91"] : -1;
    const idxBalG95 = hdrMap["balancegas95"] !== undefined ? hdrMap["balancegas95"] : -1;
    const idxBalKero = hdrMap["balancekero"] !== undefined ? hdrMap["balancekero"] : (hdrMap["balancekerosene"] !== undefined ? hdrMap["balancekerosene"] : -1);

    for (let i = 1; i < hValues.length; i++) {
      const row = hValues[i];
      const rawDate = row[idxDate];
      const stName = row[idxSt] !== undefined && row[idxSt] !== null ? row[idxSt].toString().trim() : "";
      if (!rawDate || !stName) continue;

      let dateStr = "";
      if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
        dateStr = Utilities.formatDate(rawDate, tz, "yyyy-MM-dd");
      } else {
        const parsed = new Date(rawDate.toString().trim());
        if (!isNaN(parsed.getTime())) {
          dateStr = Utilities.formatDate(parsed, tz, "yyyy-MM-dd");
        }
      }
      if (!dateStr) continue;

      const diesel = parseDashNum(row[idxDiesel]);
      const gas91 = parseDashNum(row[idxGas91]);
      const gas95 = parseDashNum(row[idxGas95]);
      const kero = parseDashNum(row[idxKero]);
      const totVol = diesel + gas91 + gas95 + kero;
      const maya = idxCc > -1 ? parseDashNum(row[idxCc]) : 0;
      const po = idxPo > -1 ? parseDashNum(row[idxPo]) : 0;
      const cons = idxCons > -1 ? parseDashNum(row[idxCons]) : 0;
      const fleet = idxFleet > -1 ? parseDashNum(row[idxFleet]) : 0;
      const hasExplicitCash = idxCash > -1 && row[idxCash] !== undefined && row[idxCash] !== null && row[idxCash].toString().trim() !== "";
      const cash = hasExplicitCash ? parseDashNum(row[idxCash]) : Math.max(0, totVol - (maya + po + cons + fleet));

      addToDaily(stName, dateStr, diesel, gas91, gas95, kero, cash, maya, po, cons, fleet, false);

      // Historical Data balances (used only if live Shift_Logs has no dipstick entry for that station + date)
      const hCanonSt = canonicalDashStation(stName);
      const hCanonLow = hCanonSt.toLowerCase();
      if (hCanonSt && hCanonLow !== "all" && hCanonLow !== "all stations" && !liveBalanceKeys[hCanonLow + "|" + dateStr]) {
        const hDip = {};
        let hasHistDip = false;
        const addHistDip = function(colIdx, key) {
          if (colIdx > -1 && row[colIdx] !== undefined && row[colIdx] !== null && row[colIdx].toString().trim() !== "") {
            hDip[key] = Math.round(parseDashNum(row[colIdx]));
            hasHistDip = true;
          }
        };
        addHistDip(idxBalD1, "Diesel 1");
        addHistDip(idxBalD2, "Diesel 2");
        addHistDip(idxBalD3, "Diesel 3");
        addHistDip(idxBalG91, "GAS 91");
        addHistDip(idxBalG95, "GAS 95");
        addHistDip(idxBalKero, "KERO");
        if (hasHistDip) {
          balanceLogs.push({
            date: dateStr,
            station: hCanonSt,
            shift: "Last Shift",
            shiftRank: 9,
            isHistorical: true,
            dipstick: hDip
          });
        }
      }
    }
  }

  // 3. Read UGT capacities (thousands) from "UGT" sheet (B1:I29+)
  const ugtTanks = {};
  const ugtProducts = [];
  const ugtSheet = ss.getSheetByName("UGT") || ss.getSheets().find(function(s) { return s.getName().trim().toLowerCase() === "ugt"; });
  if (ugtSheet && ugtSheet.getLastRow() > 1) {
    const ugtVals = ugtSheet.getDataRange().getValues();
    const ugtHdr = ugtVals[0];
    const colTankKeys = [];
    for (let c = 2; c < ugtHdr.length; c++) {
      const tk = normalizeBalanceTankKey(ugtHdr[c]);
      colTankKeys.push({ col: c, key: tk });
    }
    const activeTankSet = {};
    for (let r = 1; r < ugtVals.length; r++) {
      const rawSt = ugtVals[r][1];
      if (!rawSt) continue;
      const cSt = canonicalDashStation(rawSt);
      if (!cSt) continue;
      if (!ugtTanks[cSt]) ugtTanks[cSt] = {};
      colTankKeys.forEach(function(item) {
        if (!item.key) return;
        const cellVal = ugtVals[r][item.col];
        if (cellVal === undefined || cellVal === null) return;
        const strVal = cellVal.toString().trim();
        if (!strVal || strVal.toLowerCase() === "none") return;
        const num = parseDashNum(strVal);
        if (num > 0) {
          const capK = num >= 1000 ? Math.round(num / 1000) : Math.round(num);
          ugtTanks[cSt][item.key] = capK;
          activeTankSet[item.key] = true;
        }
      });
    }
    colTankKeys.forEach(function(item) {
      if (item.key && activeTankSet[item.key] && ugtProducts.indexOf(item.key) === -1) {
        ugtProducts.push(item.key);
      }
    });
  }

  // 4. Read number of shifts, Brand (Col C), and Ownership (Col D) per station from "Filters"
  const stationMaxShifts = {};
  const stationMeta = {};
  const filtersSheet = ss.getSheetByName("Filters");
  if (filtersSheet && filtersSheet.getLastRow() > 1) {
    const fVals = filtersSheet.getDataRange().getValues();
    const fHdr = fVals[0];
    let brandIdx = fHdr.indexOf("Brand");
    let ownIdx = fHdr.indexOf("Ownership");
    let stIdx = fHdr.indexOf("Stations");
    let shIdx = fHdr.indexOf("SHIFTS");
    if (brandIdx === -1) brandIdx = 2; // Column C
    if (ownIdx === -1) ownIdx = 3;     // Column D
    if (stIdx === -1) stIdx = 4;       // Column E
    if (shIdx === -1) shIdx = 6;       // Column G
    for (let r = 1; r < fVals.length; r++) {
      const rawSt = fVals[r][stIdx];
      if (!rawSt) continue;
      const cSt = canonicalDashStation(rawSt);
      const maxSh = parseInt(fVals[r][shIdx], 10);
      if (cSt && (maxSh === 2 || maxSh === 3)) {
        stationMaxShifts[cSt] = maxSh;
      }
      if (cSt) {
        const bVal = fVals[r][brandIdx] ? fVals[r][brandIdx].toString().trim() : "";
        const oVal = fVals[r][ownIdx] ? fVals[r][ownIdx].toString().trim() : "";
        stationMeta[cSt] = { brand: bVal, ownership: oVal };
      }
    }
  }

  // Collect all known stations from Pumps sheet too so filter pills show all stations cleanly
  const pumpsSheet = ss.getSheetByName("Pumps") || ss.getSheets().find(s => s.getName().trim().toLowerCase() === "pumps");
  if (pumpsSheet && pumpsSheet.getLastRow() > 0) {
    const pHeader = pumpsSheet.getRange(1, 1, 1, pumpsSheet.getLastColumn()).getValues()[0];
    for (let col = 2; col < pHeader.length; col++) {
      const st = canonicalDashStation(pHeader[col]);
      if (st) stationSet[st] = true;
    }
  }

  const records = Object.keys(dailyMap).map(function(k) { return dailyMap[k]; });
  records.sort(function(a, b) { return a.date.localeCompare(b.date); });

  const stations = Object.keys(stationSet).sort();

  const shiftVolumeLogs = Object.keys(shiftVolMap).map(function(k) { return shiftVolMap[k]; });

  return {
    records: records,
    stations: stations,
    balanceLogs: balanceLogs,
    shiftVolumeLogs: shiftVolumeLogs,
    ugtTanks: ugtTanks,
    ugtProducts: ugtProducts,
    stationMaxShifts: stationMaxShifts,
    stationMeta: stationMeta,
    generatedAt: Utilities.formatDate(new Date(), tz, "MMM dd, yyyy hh:mm a")
  };
}

/* ================= OPTION B NORMALIZED CHILD TABLES ENGINE ================= */
const OPTION_B_SCHEMAS = {
  Shift_Recon: [
    "shift_id", "shift_date", "station", "shift",
    "item_name", "pos_amount", "actual_amount", "difference"
  ],
  Shift_Adjustments: [
    "shift_id", "shift_date", "station", "shift",
    "category", "sign", "description", "pos_amount", "actual_amount"
  ],
  Shift_Discounts: [
    "shift_id", "shift_date", "station", "shift",
    "discount_type", "amount"
  ],
  Shift_Lubes: [
    "shift_id", "shift_date", "station", "shift",
    "brand", "lube_type", "qty", "amount"
  ],
  Shift_Business_Channels: [
    "shift_id", "shift_date", "station", "shift",
    "channel", "tc", "ado_liters", "gas91_liters", "gas95_liters", "total_liters"
  ],
  Shift_Totalizer: [
    "shift_id", "shift_date", "station", "shift",
    "product", "pump", "opening", "calibration", "closing", "liters_sold"
  ],
  Shift_Dipstick: [
    "shift_id", "shift_date", "station", "shift",
    "product", "opening", "delivery", "closing", "ugt_release",
    "total_liters_sold", "variance", "water_finding_test", "pump_price", "fuel_sales"
  ],
  Shift_Attachments: [
    "shift_id", "shift_date", "station", "shift",
    "input_id", "category", "file_name", "mime_type", "drive_file_id", "drive_url", "uploaded_at"
  ]
};

function buildShiftId(station, dateStr, shift) {
  const clean = function(v) {
    return (v || "").toString().trim().toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_+|_+$/g, "");
  };
  return clean(station) + "__" + (dateStr || "").toString().trim() + "__" + clean(shift);
}

function ensureOptionBSheet(ss, sheetName, headers) {
  let sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sh.setFrozenRows(1);
  } else {
    const existingHdr = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    let mismatch = false;
    for (let i = 0; i < headers.length; i++) {
      if ((existingHdr[i] || "").toString().trim().toLowerCase() !== headers[i].toLowerCase()) {
        mismatch = true;
        break;
      }
    }
    if (mismatch) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    }
  }
  return sh;
}

function replaceOptionBShiftRows(sh, headers, shiftId, dateStr, station, shift, newRows) {
  const numCols = headers.length;
  const lastRow = sh.getLastRow();
  const targetStation = (station || "").toString().trim().toLowerCase();
  const targetShift = (shift || "").toString().trim().toLowerCase();
  const targetDate = (dateStr || "").toString().trim();

  const keptRows = [];
  if (lastRow > 1) {
    const existing = sh.getRange(2, 1, lastRow - 1, numCols).getValues();
    for (let i = 0; i < existing.length; i++) {
      const r = existing[i];
      const rId = (r[0] || "").toString().trim();
      const rDate = r[1] instanceof Date
        ? Utilities.formatDate(r[1], sh.getParent().getSpreadsheetTimeZone() || "Asia/Manila", "yyyy-MM-dd")
        : (r[1] || "").toString().trim();
      const rSt = (r[2] || "").toString().trim().toLowerCase();
      const rSh = (r[3] || "").toString().trim().toLowerCase();

      if (rId === shiftId) continue;
      if (targetDate && rDate === targetDate && rSt === targetStation && rSh === targetShift) continue;
      if (!rId && !rDate && !rSt && !rSh) continue;
      keptRows.push(r);
    }
  }

  const finalRows = keptRows.concat(newRows || []);
  if (finalRows.length > 0) {
    sh.getRange(2, 1, finalRows.length, numCols).setValues(finalRows);
  }
  const newLastRow = 1 + finalRows.length;
  if (lastRow > newLastRow) {
    sh.getRange(newLastRow + 1, 1, lastRow - newLastRow, numCols).clearContent();
  }
}

function writeOptionBShiftRows(ss, sheetName, headers, shiftId, dateStr, station, shift, newRows, isNewSubmit) {
  if (isNewSubmit) {
    if (!newRows || newRows.length === 0) return;
    let sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() === 0) {
      sh = ensureOptionBSheet(ss, sheetName, headers);
    }
    const startRow = Math.max(2, sh.getLastRow() + 1);
    sh.getRange(startRow, 1, newRows.length, headers.length).setValues(newRows);
    return;
  }
  replaceOptionBShiftRows(
    ensureOptionBSheet(ss, sheetName, headers),
    headers, shiftId, dateStr, station, shift, newRows
  );
}

function syncOptionBTables(ss, meta, payload, isNewSubmit) {
  if (!ss || !meta || !payload) return;
  const station = (meta.station || "").toString().trim();
  const dateStr = (meta.date || "").toString().trim();
  const shift = (meta.shift || "").toString().trim();
  if (!station || !dateStr || !shift) return;

  const shiftId = buildShiftId(station, dateStr, shift);

  // 1. Shift_Recon
  const reconRows = [];
  if (payload.recon && typeof payload.recon === "object") {
    Object.keys(payload.recon).forEach(function(itemName) {
      const obj = payload.recon[itemName] || {};
      const posVal = parseDashNum(obj.pos);
      const actVal = parseDashNum(obj.actual);
      if (obj.pos !== "" || obj.actual !== "") {
        reconRows.push([shiftId, dateStr, station, shift, itemName, posVal, actVal, actVal - posVal]);
      }
    });
  }
  writeOptionBShiftRows(ss, "Shift_Recon", OPTION_B_SCHEMAS.Shift_Recon, shiftId, dateStr, station, shift, reconRows, !!isNewSubmit);

  // 2. Shift_Adjustments (Cash + Local Accounts)
  const adjRows = [];
  (payload.cashAdj || []).forEach(function(a) {
    if (!a) return;
    const desc = (a.desc || "").toString().trim();
    const posVal = parseDashNum(a.pos);
    const actVal = parseDashNum(a.actual);
    if (desc || posVal !== 0 || actVal !== 0) {
      adjRows.push([shiftId, dateStr, station, shift, "Cash Deposit", a.sign || "add", desc, posVal, actVal]);
    }
  });
  (payload.localAdj || []).forEach(function(a) {
    if (!a) return;
    const desc = (a.desc || "").toString().trim();
    const posVal = parseDashNum(a.pos);
    const actVal = parseDashNum(a.actual);
    if (desc || posVal !== 0 || actVal !== 0) {
      adjRows.push([shiftId, dateStr, station, shift, "Local Accounts", a.sign || "less", desc, posVal, actVal]);
    }
  });
  writeOptionBShiftRows(ss, "Shift_Adjustments", OPTION_B_SCHEMAS.Shift_Adjustments, shiftId, dateStr, station, shift, adjRows, !!isNewSubmit);

  // 3. Shift_Discounts
  const discRows = [];
  (payload.discounts || []).forEach(function(d) {
    if (!d) return;
    const dtype = (d.type || "").toString().trim();
    const amt = parseDashNum(d.amt);
    if (dtype || amt !== 0) {
      discRows.push([shiftId, dateStr, station, shift, dtype, amt]);
    }
  });
  writeOptionBShiftRows(ss, "Shift_Discounts", OPTION_B_SCHEMAS.Shift_Discounts, shiftId, dateStr, station, shift, discRows, !!isNewSubmit);

  // 4. Shift_Lubes
  const lubeRows = [];
  (payload.lubes || []).forEach(function(l) {
    if (!l) return;
    const lube = (l.lube || "").toString().trim();
    const qty = parseDashNum(l.qty);
    const amt = parseDashNum(l.amt);
    if (lube || qty !== 0 || amt !== 0) {
      lubeRows.push([shiftId, dateStr, station, shift, (l.brand || "").toString().trim(), lube, qty, amt]);
    }
  });
  writeOptionBShiftRows(ss, "Shift_Lubes", OPTION_B_SCHEMAS.Shift_Lubes, shiftId, dateStr, station, shift, lubeRows, !!isNewSubmit);

  // 5. Shift_Business_Channels
  const bcRows = [];
  (payload.businessChannels || []).forEach(function(bc) {
    if (!bc) return;
    const tc = parseDashNum(bc.tc);
    const ado = parseDashNum(bc.ado);
    const g91 = parseDashNum(bc.g91);
    const g95 = parseDashNum(bc.g95);
    const tot = ado + g91 + g95;
    if (tc !== 0 || tot !== 0) {
      bcRows.push([shiftId, dateStr, station, shift, (bc.channel || "").toString().trim(), tc, ado, g91, g95, tot]);
    }
  });
  writeOptionBShiftRows(ss, "Shift_Business_Channels", OPTION_B_SCHEMAS.Shift_Business_Channels, shiftId, dateStr, station, shift, bcRows, !!isNewSubmit);

  // 6. Shift_Totalizer (and aggregate liters per product for Shift_Dipstick)
  const totRows = [];
  const prodLitersMap = {};
  if (payload.totalizer && typeof payload.totalizer === "object") {
    Object.keys(payload.totalizer).forEach(function(prod) {
      const pumps = payload.totalizer[prod] || [];
      let sumLiters = 0;
      pumps.forEach(function(p, idx) {
        if (!p) return;
        const hasAny = (p.open !== "" && p.open !== undefined) || (p.calib !== "" && p.calib !== undefined) || (p.close !== "" && p.close !== undefined);
        if (!hasAny) return;
        const op = parseDashNum(p.open);
        const ca = parseDashNum(p.calib);
        const cl = parseDashNum(p.close);
        const sold = (p.close !== "" && p.close !== undefined && p.close !== null) ? ((cl - ca) - op) : 0;
        sumLiters += sold;
        totRows.push([shiftId, dateStr, station, shift, prod, p.pump || String(idx + 1), op, ca, cl, sold]);
      });
      prodLitersMap[prod] = sumLiters;
    });
  }
  writeOptionBShiftRows(ss, "Shift_Totalizer", OPTION_B_SCHEMAS.Shift_Totalizer, shiftId, dateStr, station, shift, totRows, !!isNewSubmit);

  // 7. Shift_Dipstick
  const dipRows = [];
  const dipMap = payload.dipstick || {};
  const botMap = payload.wetstockBottom || {};
  const allProds = {};
  Object.keys(dipMap).forEach(function(p) { allProds[p] = true; });
  Object.keys(prodLitersMap).forEach(function(p) { allProds[p] = true; });
  Object.keys(allProds).forEach(function(prod) {
    const d = dipMap[prod] || {};
    const b = botMap[prod] || {};
    const op = parseDashNum(d.open);
    const del = parseDashNum(d.del);
    const cl = parseDashNum(d.close);
    const hasClose = d.close !== "" && d.close !== undefined && d.close !== null;
    const ugtRel = hasClose ? Math.round((op + del) - cl) : 0;
    const totSold = prodLitersMap[prod] || 0;
    const variance = totSold - ugtRel;
    const price = parseDashNum(b.price);
    const fuelSales = totSold * price;
    const waterTest = (b.waterTest || "").toString().trim();
    if (op !== 0 || del !== 0 || cl !== 0 || totSold !== 0 || price !== 0 || waterTest) {
      dipRows.push([
        shiftId, dateStr, station, shift, prod,
        op, del, cl, ugtRel, totSold, variance, waterTest, price, fuelSales
      ]);
    }
  });
  writeOptionBShiftRows(ss, "Shift_Dipstick", OPTION_B_SCHEMAS.Shift_Dipstick, shiftId, dateStr, station, shift, dipRows, !!isNewSubmit);

  // 8. Shift_Attachments
  const attRows = [];
  if (payload.attachments && typeof payload.attachments === "object") {
    Object.keys(payload.attachments).forEach(function(inputId) {
      const grp = payload.attachments[inputId];
      if (!grp || !Array.isArray(grp.items)) return;
      grp.items.forEach(function(it) {
        if (!it || (!it.driveFileId && !it.name)) return;
        attRows.push([
          shiftId, dateStr, station, shift,
          inputId, grp.label || "", it.name || it.displayName || "",
          it.type || "", it.driveFileId || "", it.driveUrl || "", it.uploadedAt || ""
        ]);
      });
    });
  }
  writeOptionBShiftRows(ss, "Shift_Attachments", OPTION_B_SCHEMAS.Shift_Attachments, shiftId, dateStr, station, shift, attRows, !!isNewSubmit);
}

/* ================= BACKGROUND OPTION B SYNC QUEUE (5-MIN TRIGGER) ================= */
function enqueueOptionBDirtyRows(rowIndices) {
  if (!Array.isArray(rowIndices) || rowIndices.length === 0) return;
  const props = PropertiesService.getScriptProperties();
  let queue = [];
  try {
    const raw = props.getProperty("OPTION_B_DIRTY_ROWS");
    if (raw) queue = JSON.parse(raw);
    if (!Array.isArray(queue)) queue = [];
  } catch (e) {
    queue = [];
  }
  const set = {};
  queue.forEach(function(n) { set[Number(n)] = true; });
  rowIndices.forEach(function(n) {
    const num = Number(n);
    if (num > 1) set[num] = true;
  });
  const merged = Object.keys(set).map(function(k) { return Number(k); }).sort(function(a, b) { return a - b; });
  props.setProperty("OPTION_B_DIRTY_ROWS", JSON.stringify(merged));
}

/**
 * Background worker called every 5 minutes by time-driven trigger.
 * Syncs queued Shift_Logs rows into the 8 normalized Option B child sheets.
 * IMPORTANT: Does NOT hold ScriptLock while writing child sheets so cashiers submitting to Shift_Logs are NEVER blocked!
 */
function syncPendingOptionBQueue() {
  const props = PropertiesService.getScriptProperties();

  // Prevent overlapping background trigger runs without blocking cashier submissions
  const nowMs = new Date().getTime();
  const runningAt = Number(props.getProperty("OPTION_B_SYNC_RUNNING_AT") || "0");
  if (runningAt && (nowMs - runningAt) < 240000) {
    return "Skipped: background sync already running.";
  }

  let queue = [];
  try {
    const raw = props.getProperty("OPTION_B_DIRTY_ROWS");
    if (raw) queue = JSON.parse(raw);
    if (!Array.isArray(queue) || queue.length === 0) return "No pending Option B rows.";
  } catch (e) {
    return "Queue parse error.";
  }

  props.setProperty("OPTION_B_SYNC_RUNNING_AT", String(nowMs));
  try {
    const ss = openDatabaseSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Manila";
    const logsSheet = ss.getSheetByName("Shift_Logs");
    if (!logsSheet || logsSheet.getLastRow() <= 1) {
      props.deleteProperty("OPTION_B_DIRTY_ROWS");
      return "Shift_Logs empty.";
    }

    // Briefly pop up to 5 rows from the queue (never holds ScriptLock during child-sheet writes)
    const batch = queue.slice(0, 5);
    const remaining = queue.slice(5);
    if (remaining.length > 0) {
      props.setProperty("OPTION_B_DIRTY_ROWS", JSON.stringify(remaining));
    } else {
      props.deleteProperty("OPTION_B_DIRTY_ROWS");
    }

    const lastRow = logsSheet.getLastRow();
    let synced = 0;

    batch.forEach(function(rowIdx) {
      if (rowIdx < 2 || rowIdx > lastRow) return;
      const row = logsSheet.getRange(rowIdx, 1, 1, 10).getValues()[0];
      const st = (row[1] || "").toString().trim();
      const sh = (row[2] || "").toString().trim();
      if (!st || !sh) return;
      const dateStr = extractShiftDateInfo(row, tz).dateStr;
      let payload = null;
      if (row[9]) {
        try { payload = JSON.parse(row[9].toString()); } catch (e) {}
      }
      if (!dateStr || !payload) return;
      syncOptionBTables(ss, { station: st, date: dateStr, shift: sh }, payload, false);
      synced++;
    });

    return "Synced " + synced + " row(s); remaining: " + remaining.length;
  } finally {
    try { props.deleteProperty("OPTION_B_SYNC_RUNNING_AT"); } catch (e) {}
  }
}

/**
 * Run ONCE from the Apps Script Editor toolbar to install the 5-minute background Option B sync trigger.
 */
function setupOptionBSyncTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "syncPendingOptionBQueue") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("syncPendingOptionBQueue")
    .timeBased()
    .everyMinutes(5)
    .create();
  return "Installed 5-minute background trigger for syncPendingOptionBQueue.";
}

/* ================= GOOGLE DRIVE ATTACHMENT STORAGE & PREVIEW ================= */
function getOrCreateDriveSubfolder(parentFolder, name) {
  const clean = (name || "General").toString().trim().replace(/[\\\/:*?"<>|]/g, "_") || "General";
  const it = parentFolder.getFoldersByName(clean);
  return it.hasNext() ? it.next() : parentFolder.createFolder(clean);
}

function getAttachmentsFolder(station, isoDate) {
  const rootName = "Onegaz SCR Attachments";
  const rootIt = DriveApp.getFoldersByName(rootName);
  const root = rootIt.hasNext() ? rootIt.next() : DriveApp.createFolder(rootName);
  const stFolder = getOrCreateDriveSubfolder(root, station || "Unknown Station");
  const ym = (isoDate && isoDate.length >= 7) ? isoDate.slice(0, 7) : Utilities.formatDate(new Date(), "Asia/Manila", "yyyy-MM");
  return getOrCreateDriveSubfolder(stFolder, ym);
}

function uploadShiftAttachment(req) {
  try {
    if (!req || !req.base64Data) {
      return { success: false, message: "Missing attachment data." };
    }
    const mimeType = req.mimeType || "image/jpeg";
    const fileName = req.fileName || ("attachment_" + new Date().getTime() + ".jpg");
    const folder = getAttachmentsFolder(req.station, req.date);
    const bytes = Utilities.base64Decode(req.base64Data);
    const blob = Utilities.newBlob(bytes, mimeType, fileName);
    const file = folder.createFile(blob);
    return {
      success: true,
      driveFileId: file.getId(),
      driveUrl: file.getUrl(),
      name: file.getName(),
      mimeType: mimeType,
      uploadedAt: Utilities.formatDate(new Date(), "Asia/Manila", "yyyy-MM-dd HH:mm:ss")
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function getAttachmentDataUrl(fileId) {
  try {
    if (!fileId) return { success: false, message: "Missing fileId." };
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    const mime = blob.getContentType() || "image/jpeg";
    const b64 = Utilities.base64Encode(blob.getBytes());
    return {
      success: true,
      dataUrl: "data:" + mime + ";base64," + b64,
      mimeType: mime,
      name: file.getName()
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * One-time utility: Run from Apps Script Editor to backfill all existing Shift_Logs rows
 * into the 8 normalized Option B tables cleanly (deduplicating any older UUID rows).
 */
function backfillOptionBFromShiftLogs() {
  const ss = openDatabaseSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Manila";
    const logsSheet = ss.getSheetByName("Shift_Logs");
    if (!logsSheet || logsSheet.getLastRow() <= 1) return "No Shift_Logs rows to backfill.";

    // Reset normalized tables cleanly before backfill so old stale UUID rows are removed
    Object.keys(OPTION_B_SCHEMAS).forEach(function(name) {
      const headers = OPTION_B_SCHEMAS[name];
      const sh = ensureOptionBSheet(ss, name, headers);
      if (sh.getLastRow() > 1) {
        sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), headers.length)).clearContent();
      }
    });

    const rows = logsSheet.getDataRange().getValues();
    let count = 0;
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      const st = (row[1] || "").toString().trim();
      const sh = (row[2] || "").toString().trim();
      if (!st || !sh) continue;
      const dateStr = extractShiftDateInfo(row, tz).dateStr;
      let payload = null;
      if (row.length > 9 && row[9]) {
        try { payload = JSON.parse(row[9].toString()); } catch (e) {}
      }
      if (!dateStr || !payload) continue;
      syncOptionBTables(ss, { station: st, date: dateStr, shift: sh }, payload, true);
      count++;
    }
    return "Backfilled " + count + " shift(s) into Option B tables.";
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function getActiveActorEmail(fallbackUser) {
  let email = "";
  try {
    email = Session.getActiveUser().getEmail() || "";
  } catch (e) {}
  if (email && email.trim() !== "") return email.trim();
  return (fallbackUser || "").toString().trim();
}

function normDiffVal(v) {
  if (v === undefined || v === null) return "";
  const s = v.toString().trim();
  if (s === "") return "";
  const cleaned = s.replace(/,/g, "");
  if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
    const n = parseFloat(cleaned);
    if (!isNaN(n)) return String(Number(n.toFixed(3)));
  }
  return s;
}

function computeShiftPayloadDiff(prevP, currP) {
  const changes = [];
  if (!prevP || !currP) return changes;

  function checkField(section, label, fieldKey, oldVal, newVal) {
    const oNorm = normDiffVal(oldVal);
    const nNorm = normDiffVal(newVal);
    if (oNorm !== nNorm) {
      changes.push({
        section: section,
        label: label,
        fieldKey: fieldKey,
        before: (oldVal === undefined || oldVal === null || oldVal === "") ? "(blank)" : oldVal.toString().trim(),
        after: (newVal === undefined || newVal === null || newVal === "") ? "(blank)" : newVal.toString().trim()
      });
    }
  }

  // Header, Others & Meters
  checkField("Shift Info", "Cashier", "header:cashier", prevP.cashier, currP.cashier);
  checkField("Shift Info", "Team Leader", "header:teamLeader", prevP.teamLeader, currP.teamLeader);
  const prevOth = prevP.others || {};
  const currOth = currP.others || {};
  checkField("Others", "Beginning S.I.", "others:begSi", prevOth.begSi, currOth.begSi);
  checkField("Others", "Ending S.I.", "others:endSi", prevOth.endSi, currOth.endSi);
  checkField("Others", "Zero Rated", "others:zeroRated", prevOth.zeroRated, currOth.zeroRated);
  checkField("Others", "Various 2307", "others:various2307", prevOth.various2307, currOth.various2307);
  const prevMet = prevP.meters || {};
  const currMet = currP.meters || {};
  checkField("Meters", "Electricity Closing", "meters:elecClose", prevMet.elecClose, currMet.elecClose);
  checkField("Meters", "Water Closing", "meters:waterClose", prevMet.waterClose, currMet.waterClose);
  checkField("Meters", "Remarks", "meters:remarks", prevP.remarks, currP.remarks);

  // A. Shift Sales Report (Recon)
  const prevRecon = prevP.recon || {};
  const currRecon = currP.recon || {};
  const reconKeys = {};
  Object.keys(prevRecon).forEach(function(k) { reconKeys[k] = true; });
  Object.keys(currRecon).forEach(function(k) { reconKeys[k] = true; });
  Object.keys(reconKeys).forEach(function(k) {
    const o = prevRecon[k] || {};
    const n = currRecon[k] || {};
    checkField("Sales Report", k + " (X-Reading)", "recon:" + k + ":xReading", o.xReading, n.xReading);
    checkField("Sales Report", k + " (POS)", "recon:" + k + ":pos", o.pos, n.pos);
    checkField("Sales Report", k + " (Actual)", "recon:" + k + ":actual", o.actual, n.actual);
  });

  // Cash Adjustments
  const prevCashAdj = Array.isArray(prevP.cashAdj) ? prevP.cashAdj : [];
  const currCashAdj = Array.isArray(currP.cashAdj) ? currP.cashAdj : [];
  const maxCashAdj = Math.max(prevCashAdj.length, currCashAdj.length);
  for (let i = 0; i < maxCashAdj; i++) {
    const o = prevCashAdj[i] || {};
    const n = currCashAdj[i] || {};
    checkField("Cash Adj", "Cash Adj #" + (i + 1) + " Desc", "cashAdj:" + i + ":desc", o.desc, n.desc);
    checkField("Cash Adj", "Cash Adj #" + (i + 1) + " POS", "cashAdj:" + i + ":pos", o.pos, n.pos);
    checkField("Cash Adj", "Cash Adj #" + (i + 1) + " Actual", "cashAdj:" + i + ":actual", o.actual, n.actual);
  }

  // Local Adjustments
  const prevLocalAdj = Array.isArray(prevP.localAdj) ? prevP.localAdj : [];
  const currLocalAdj = Array.isArray(currP.localAdj) ? currP.localAdj : [];
  const maxLocalAdj = Math.max(prevLocalAdj.length, currLocalAdj.length);
  for (let i = 0; i < maxLocalAdj; i++) {
    const o = prevLocalAdj[i] || {};
    const n = currLocalAdj[i] || {};
    checkField("Local Adj", "Local Adj #" + (i + 1) + " Desc", "localAdj:" + i + ":desc", o.desc, n.desc);
    checkField("Local Adj", "Local Adj #" + (i + 1) + " POS", "localAdj:" + i + ":pos", o.pos, n.pos);
    checkField("Local Adj", "Local Adj #" + (i + 1) + " Actual", "localAdj:" + i + ":actual", o.actual, n.actual);
  }

  // Discounts
  const prevDisc = Array.isArray(prevP.discounts) ? prevP.discounts : [];
  const currDisc = Array.isArray(currP.discounts) ? currP.discounts : [];
  const maxDisc = Math.max(prevDisc.length, currDisc.length);
  for (let i = 0; i < maxDisc; i++) {
    const o = prevDisc[i] || {};
    const n = currDisc[i] || {};
    const lbl = n.type || o.type || ("Discount #" + (i + 1));
    checkField("Discounts", lbl + " Type", "disc:" + i + ":type", o.type, n.type);
    checkField("Discounts", lbl + " Amount", "disc:" + i + ":amt", o.amt, n.amt);
  }

  // Lubes
  const prevLubes = Array.isArray(prevP.lubes) ? prevP.lubes : [];
  const currLubes = Array.isArray(currP.lubes) ? currP.lubes : [];
  const maxLubes = Math.max(prevLubes.length, currLubes.length);
  for (let i = 0; i < maxLubes; i++) {
    const o = prevLubes[i] || {};
    const n = currLubes[i] || {};
    const prod = n.lube || o.lube || ("Lube #" + (i + 1));
    checkField("Lubes", prod + " Qty", "lube:" + i + ":qty", o.qty, n.qty);
    checkField("Lubes", prod + " Amount", "lube:" + i + ":amt", o.amt, n.amt);
  }

  // Business Channels
  const prevBC = Array.isArray(prevP.businessChannels) ? prevP.businessChannels : [];
  const currBC = Array.isArray(currP.businessChannels) ? currP.businessChannels : [];
  const bcMapOld = {};
  const bcMapNew = {};
  const bcKeys = {};
  prevBC.forEach(function(item) {
    const ch = (item && item.channel) ? item.channel.toString().trim() : "";
    if (!ch) return;
    bcMapOld[ch] = item;
    bcKeys[ch] = true;
  });
  currBC.forEach(function(item) {
    const ch = (item && item.channel) ? item.channel.toString().trim() : "";
    if (!ch) return;
    bcMapNew[ch] = item;
    bcKeys[ch] = true;
  });
  Object.keys(bcKeys).forEach(function(ch) {
    const o = bcMapOld[ch] || {};
    const n = bcMapNew[ch] || {};
    checkField("Business Channels", ch + " TC", "bc:" + ch + ":tc", o.tc, n.tc);
    checkField("Business Channels", ch + " Diesel", "bc:" + ch + ":ado", o.ado, n.ado);
    checkField("Business Channels", ch + " Gas 91", "bc:" + ch + ":g91", o.g91, n.g91);
    checkField("Business Channels", ch + " Gas 95", "bc:" + ch + ":g95", o.g95, n.g95);
  });

  // Wet Stock Totalizer (object keyed by product -> array of { pump, open, calib, close })
  const prevTot = prevP.totalizer || {};
  const currTot = currP.totalizer || {};
  const totProds = {};
  Object.keys(prevTot).forEach(function(pr) { totProds[pr] = true; });
  Object.keys(currTot).forEach(function(pr) { totProds[pr] = true; });
  Object.keys(totProds).forEach(function(pr) {
    const oldList = Array.isArray(prevTot[pr]) ? prevTot[pr] : [];
    const newList = Array.isArray(currTot[pr]) ? currTot[pr] : [];
    const pOld = {};
    const pNew = {};
    const pKeys = {};
    oldList.forEach(function(x) { const k = String(x.pump || ""); pOld[k] = x; pKeys[k] = true; });
    newList.forEach(function(x) { const k = String(x.pump || ""); pNew[k] = x; pKeys[k] = true; });
    Object.keys(pKeys).forEach(function(pk) {
      const o = pOld[pk] || {};
      const n = pNew[pk] || {};
      const lbl = pr + " Pump " + pk;
      checkField("Totalizer", lbl + " Closing", "tot:" + pr + "|" + pk + ":close", o.close, n.close);
      checkField("Totalizer", lbl + " Calibration", "tot:" + pr + "|" + pk + ":calib", o.calib, n.calib);
    });
  });

  // Wet Stock Dipstick
  const prevDip = prevP.dipstick || {};
  const currDip = currP.dipstick || {};
  const dipKeys = {};
  Object.keys(prevDip).forEach(function(k) { dipKeys[k] = true; });
  Object.keys(currDip).forEach(function(k) { dipKeys[k] = true; });
  Object.keys(dipKeys).forEach(function(k) {
    const o = prevDip[k] || {};
    const n = currDip[k] || {};
    checkField("Dipstick", k + " Delivery", "dip:" + k + ":del", o.del, n.del);
    checkField("Dipstick", k + " Closing", "dip:" + k + ":close", o.close, n.close);
  });

  // Wetstock Bottom (Water Test & Price)
  const prevBot = prevP.wetstockBottom || {};
  const currBot = currP.wetstockBottom || {};
  const botKeys = {};
  Object.keys(prevBot).forEach(function(k) { botKeys[k] = true; });
  Object.keys(currBot).forEach(function(k) { botKeys[k] = true; });
  Object.keys(botKeys).forEach(function(k) {
    const o = prevBot[k] || {};
    const n = currBot[k] || {};
    checkField("Wet Stock", k + " Water Test", "wsBot:" + k + ":waterTest", o.waterTest, n.waterTest);
    checkField("Wet Stock", k + " Price", "wsBot:" + k + ":price", o.price, n.price);
  });

  return changes;
}

/**
 * Append an immutable submission/update/deletion record to the Input_Logs sheet.
 */
function appendInputLog(ss, timestampDate, entryType, formData, diffChanges, shiftRowIndex) {
  let sheet = ss.getSheetByName("Input_Logs");
  const expectedHeaders = [
    "Timestamp", "Entry", "Station", "Shift Date", "Shift",
    "Team Leader", "User", "Changes JSON", "Payload JSON", "Shift Row Index"
  ];
  if (!sheet) {
    sheet = ss.insertSheet("Input_Logs");
    sheet.appendRow(expectedHeaders);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight("bold");
  } else if (sheet.getLastColumn() < expectedHeaders.length) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]).setFontWeight("bold");
  }
  const entryLabel = (entryType === true) ? "Update" : (entryType === false ? "Submission" : (entryType || "Submission"));
  const tl = (formData && formData.payload && formData.payload.teamLeader) ? formData.payload.teamLeader.toString().trim() : "";
  const actor = getActiveActorEmail(formData && formData.submittedBy ? formData.submittedBy : "");
  const changesStr = (diffChanges && diffChanges.length) ? JSON.stringify(diffChanges) : "";
  const payloadStr = (formData && formData.payload) ? JSON.stringify(formData.payload) : "";
  sheet.appendRow([
    timestampDate || new Date(),
    entryLabel,
    (formData && formData.station) ? formData.station.toString().trim() : "",
    (formData && formData.date) ? formData.date.toString().trim() : "",
    (formData && formData.shift) ? formData.shift.toString().trim() : "",
    tl,
    actor,
    changesStr,
    payloadStr,
    shiftRowIndex || ""
  ]);
}

function formatInputLogDateTime(rawVal, tz) {
  let dt = null;
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    dt = rawVal;
  } else if (rawVal) {
    const parsed = new Date(rawVal);
    if (!isNaN(parsed.getTime())) dt = parsed;
  }
  if (!dt) return { tsMs: 0, label: "" };
  const formatted = Utilities.formatDate(dt, tz || "Asia/Manila", "MMM d ''yy - h:mma")
    .replace(/AM$/, "am")
    .replace(/PM$/, "pm");
  return { tsMs: dt.getTime(), label: formatted };
}

function formatShiftSubmittedLabel(shiftDateIso, shiftStr) {
  let datePart = shiftDateIso || "";
  if (shiftDateIso && /^\d{4}-\d{2}-\d{2}$/.test(shiftDateIso)) {
    const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const p = shiftDateIso.split("-");
    const mIdx = parseInt(p[1], 10) - 1;
    const dNum = parseInt(p[2], 10);
    datePart = (months[mIdx] || p[1]) + "." + dNum;
  }
  const shPart = (shiftStr || "").toString().trim().toLowerCase();
  if (datePart && shPart) return datePart + "- " + shPart;
  return datePart || shPart || "-";
}

/**
 * Returns chronological input logs (newest first) combining permanent Input_Logs
 * with historical Shift_Logs entries, including live row links & edit diffs.
 */
function getInputLogs() {
  try {
    const ss = openDatabaseSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Manila";
    const items = [];
    const seenKeys = {};

    // First build live Shift_Logs lookup by (station|shiftDate|shift)
    const liveShiftMap = {};
    const shiftSheet = ss.getSheetByName("Shift_Logs");
    const shiftRowsData = [];
    if (shiftSheet && shiftSheet.getLastRow() > 0) {
      const sRows = shiftSheet.getDataRange().getValues();
      for (let i = 0; i < sRows.length; i++) {
        const r = sRows[i];
        const st = (r[1] || "").toString().trim();
        const sh = (r[2] || "").toString().trim();
        if (i === 0 && st.toLowerCase() === "station") continue;
        if (!st || !sh) continue;
        const shiftDate = extractShiftDateInfo(r, tz).dateStr;
        let pObj = null;
        if (r.length > 9 && r[9]) {
          try { pObj = JSON.parse(r[9].toString()); } catch (e) {}
        }
        const liveKey = st.toLowerCase() + "|" + shiftDate + "|" + sh.toLowerCase();
        liveShiftMap[liveKey] = {
          rowIndex: i + 1,
          payload: pObj
        };
        shiftRowsData.push({ row: r, rowIndex: i + 1, st: st, sh: sh, shiftDate: shiftDate, payload: pObj });
      }
    }

    const inputSheet = ss.getSheetByName("Input_Logs");
    if (inputSheet && inputSheet.getLastRow() > 1) {
      const rows = inputSheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const dtInfo = formatInputLogDateTime(r[0], tz);
        if (!dtInfo.tsMs) continue;
        const rawEntry = (r[1] || "").toString().trim();
        const lowE = rawEntry.toLowerCase();
        const entry = lowE.indexOf("delet") !== -1
          ? "Deleted"
          : (lowE.indexOf("updat") !== -1 || lowE.indexOf("edit") !== -1 ? "Update" : "Submission");
        const station = (r[2] || "").toString().trim();
        const shiftDate = (r[3] instanceof Date)
          ? Utilities.formatDate(r[3], tz, "yyyy-MM-dd")
          : (r[3] || "").toString().trim();
        const shift = (r[4] || "").toString().trim();
        const teamLeader = (r[5] || "").toString().trim();
        const editedBy = (r[6] || "").toString().trim();

        let changes = [];
        if (r.length > 7 && r[7]) {
          try { changes = JSON.parse(r[7].toString()) || []; } catch (e) {}
        }
        let snapPayload = null;
        if (r.length > 8 && r[8]) {
          try { snapPayload = JSON.parse(r[8].toString()); } catch (e) {}
        }

        const liveKey = station.toLowerCase() + "|" + shiftDate + "|" + shift.toLowerCase();
        const liveInfo = liveShiftMap[liveKey] || null;

        const key = Math.floor(dtInfo.tsMs / 1000) + "|" + liveKey + "|" + entry.toLowerCase();
        seenKeys[key] = true;
        items.push({
          tsMs: dtInfo.tsMs,
          dateTimeLabel: dtInfo.label,
          entry: entry,
          station: station,
          shiftDate: shiftDate,
          shift: shift,
          shiftSubmittedLabel: formatShiftSubmittedLabel(shiftDate, shift),
          teamLeader: teamLeader,
          editedBy: editedBy,
          changes: changes,
          payload: snapPayload || (liveInfo ? liveInfo.payload : null),
          livePayload: liveInfo ? liveInfo.payload : null,
          liveRowIndex: liveInfo ? liveInfo.rowIndex : null
        });
      }
    }

    // Include historical entries from Shift_Logs not yet in Input_Logs
    for (let i = 0; i < shiftRowsData.length; i++) {
      const sObj = shiftRowsData[i];
      const dtInfo = formatInputLogDateTime(sObj.row[0], tz);
      if (!dtInfo.tsMs) continue;
      const statusStr = (sObj.row[5] || "").toString().trim().toLowerCase();
      const entry = (statusStr.indexOf("updat") !== -1 || statusStr.indexOf("edit") !== -1) ? "Update" : "Submission";
      const liveKey = sObj.st.toLowerCase() + "|" + sObj.shiftDate + "|" + sObj.sh.toLowerCase();
      const key = Math.floor(dtInfo.tsMs / 1000) + "|" + liveKey + "|" + entry.toLowerCase();
      if (seenKeys[key]) continue;
      seenKeys[key] = true;

      const tl = (sObj.payload && sObj.payload.teamLeader) ? sObj.payload.teamLeader.toString().trim() : "";
      items.push({
        tsMs: dtInfo.tsMs,
        dateTimeLabel: dtInfo.label,
        entry: entry,
        station: sObj.st,
        shiftDate: sObj.shiftDate,
        shift: sObj.sh,
        shiftSubmittedLabel: formatShiftSubmittedLabel(sObj.shiftDate, sObj.sh),
        teamLeader: tl,
        editedBy: "",
        changes: [],
        payload: sObj.payload,
        livePayload: sObj.payload,
        liveRowIndex: sObj.rowIndex
      });
    }

    items.sort(function(a, b) { return b.tsMs - a.tsMs; });
    return { success: true, logs: items };
  } catch (e) {
    return { success: false, message: e.toString(), logs: [] };
  }
}

/**
 * Deletes a shift report from Shift_Logs (and its normalized Option B rows),
 * then appends a "Deleted" audit entry to Input_Logs.
 */
function deleteShiftFromLog(station, shiftDate, shift, deletedBy) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    const ss = openDatabaseSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || "Asia/Manila";
    lockAcquired = lock.tryLock(30000);
    if (!lockAcquired) {
      return { success: false, message: "Server is currently busy. Please wait 5 seconds and try again." };
    }

    const logsSheet = ss.getSheetByName("Shift_Logs");
    if (!logsSheet || logsSheet.getLastRow() <= 0) {
      return { success: false, message: "Shift_Logs sheet is empty." };
    }

    const targetSt = (station || "").toString().trim().toLowerCase();
    const targetDate = (shiftDate || "").toString().trim();
    const targetSh = (shift || "").toString().trim().toLowerCase();

    const lastRow = logsSheet.getLastRow();
    const lastCol = Math.max(logsSheet.getLastColumn(), 10);
    const rows = logsSheet.getRange(1, 1, lastRow, lastCol).getValues();
    const matchingRowIndexes = [];
    let deletedPayload = null;
    for (let i = rows.length - 1; i >= 0; i--) {
      const r = rows[i];
      const st = (r[1] || "").toString().trim().toLowerCase();
      const sh = (r[2] || "").toString().trim().toLowerCase();
      if (i === 0 && (st === "station" || st === "date")) continue;
      if (st === targetSt && sh === targetSh) {
        const dStr = extractShiftDateInfo(r, tz).dateStr;
        if (dStr === targetDate) {
          matchingRowIndexes.push(i + 1);
          if (!deletedPayload && r.length > 9 && r[9]) {
            try { deletedPayload = JSON.parse(r[9].toString()); } catch (e) {}
          }
        }
      }
    }

    if (matchingRowIndexes.length === 0) {
      return { success: false, message: "Shift report was already deleted or not found in Shift_Logs." };
    }

    // Clear contents first (guaranteed removal even if a sheet filter/table resists deleteRow),
    // then delete each matching row from bottom to top.
    matchingRowIndexes.forEach(function(rowNum) {
      logsSheet.getRange(rowNum, 1, 1, lastCol).clearContent();
      try {
        logsSheet.deleteRow(rowNum);
      } catch (delErr) {
        Logger.log("Shift_Logs deleteRow fallback (row cleared): " + delErr);
      }
    });
    SpreadsheetApp.flush();

    // Verify deletion took effect in Shift_Logs
    let stillRemaining = 0;
    const verifyLastRow = logsSheet.getLastRow();
    if (verifyLastRow > 0) {
      const verifyRows = logsSheet.getRange(1, 1, verifyLastRow, Math.min(lastCol, 7)).getValues();
      for (let v = 0; v < verifyRows.length; v++) {
        const vr = verifyRows[v];
        const vst = (vr[1] || "").toString().trim().toLowerCase();
        const vsh = (vr[2] || "").toString().trim().toLowerCase();
        if (v === 0 && (vst === "station" || vst === "date")) continue;
        if (vst === targetSt && vsh === targetSh && extractShiftDateInfo(vr, tz).dateStr === targetDate) {
          stillRemaining++;
        }
      }
    }
    if (stillRemaining > 0) {
      return {
        success: false,
        message: "Could not remove row from Shift_Logs (" + stillRemaining + " matching row still present). Please check sheet protection or filter on Shift_Logs."
      };
    }

    // Clean up matching Option B normalized rows for this shift_id
    try {
      const shiftId = buildShiftId(station, targetDate, shift);
      Object.keys(OPTION_B_SCHEMAS).forEach(function(tblName) {
        const sh = ss.getSheetByName(tblName);
        if (!sh || sh.getLastRow() <= 1) return;
        const vals = sh.getDataRange().getValues();
        for (let r = vals.length - 1; r >= 1; r--) {
          if ((vals[r][0] || "").toString().trim() === shiftId) {
            sh.deleteRow(r + 1);
          }
        }
      });
    } catch (optErr) {
      Logger.log("Option B delete cleanup error: " + optErr);
    }

    // Record permanent deletion log entry
    try {
      appendInputLog(ss, new Date(), "Deleted", {
        station: station,
        date: targetDate,
        shift: shift,
        submittedBy: deletedBy || "",
        payload: deletedPayload
      }, [], "");
    } catch (auditErr) {
      Logger.log("Deletion audit log error: " + auditErr);
    }
    SpreadsheetApp.flush();

    return {
      success: true,
      deletedCount: matchingRowIndexes.length,
      message: "Deleted " + matchingRowIndexes.length + " entry" + (matchingRowIndexes.length === 1 ? "" : " entries")
        + " for " + station + " (" + formatShiftSubmittedLabel(targetDate, shift) + ") from Shift_Logs."
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}