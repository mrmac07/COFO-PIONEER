/**
 * Pioneer Change Over, Flush Out & Powder Inventory 2026 (v3)
 * Google Apps Script Backend API — Multi-User + LockService + Edit/Delete Reversal + Obsolete Lots
 */

const SHEET_INV = 'CO FO INVENTORY 2026';
const SHEET_FO  = 'FLUSH OUT 2026';
const SHEET_CO  = 'CHANGEOER 2026';
const YELLOW_BG = '#FFF176';

const DEFAULT_CONFIG = {
  woPrefix: 'PRD26-',
  lowStockThreshold: 20,
  pcoAgingDays: 14,
  supervisors: ['ANSON', 'BALAJI', 'CHI HUI', 'THALAPATHY', 'GIRI', 'PRABU'],
  qcList: ['MOHAN', 'KISHORE', 'KIRTHANA', 'VIDHYA', 'HANA', 'MANI'],
  rawShortcuts: ['SWP', 'DWP', 'SMP', 'WP'],
  outputSuffixes: ['+SMP', '+WPC', '+SF', '+MPF', '+WPC 34', '+WPC 35', '+NP']
};

function doGet(e) {
  try {
    const data = getFullState_();
    return jsonResponse_({ ok: true, ...data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    let result = {};

    if (action === 'stockIn') {
      result = handleStockIn_(body);
    } else if (action === 'editRawLot') {
      result = handleEditRawLot_(body);
    } else if (action === 'deleteRawLot') {
      result = handleDeleteRawLot_(body);
    } else if (action === 'addChangeOver') {
      result = handleAddChangeOver_(body);
    } else if (action === 'editChangeOver') {
      result = handleEditChangeOver_(body);
    } else if (action === 'deleteChangeOver') {
      result = handleDeleteChangeOver_(body);
    } else if (action === 'addFlushOut') {
      result = handleAddFlushOut_(body);
    } else if (action === 'editFlushOut') {
      result = handleEditFlushOut_(body);
    } else if (action === 'deleteFlushOut') {
      result = handleDeleteFlushOut_(body);
    } else if (action === 'setObsolete') {
      result = handleSetObsolete_(body);
    } else if (action === 'saveConfig') {
      result = handleSaveConfig_(body.config);
    } else {
      throw new Error('Unknown action: ' + action);
    }

    const freshState = getFullState_();
    return jsonResponse_({ ok: true, result, ...freshState });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ==================== PROPERTIES HELPERS ==================== */

function getLotShortcuts_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('LOT_SHORTCUTS');
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    return {};
  }
}

function saveLotShortcut_(lotNo, dateArrived, shortcut) {
  if (!lotNo) return;
  const map = getLotShortcuts_();
  const key = String(lotNo).trim().toUpperCase() + '|' + String(dateArrived || '').trim();
  const clean = String(shortcut || '').trim().toUpperCase();
  if (clean) {
    map[key] = clean;
    map[String(lotNo).trim().toUpperCase()] = clean;
  } else {
    delete map[key];
  }
  PropertiesService.getScriptProperties().setProperty('LOT_SHORTCUTS', JSON.stringify(map));
}

function resolveShortcut_(lotNo, dateArrived, desc, map) {
  const ln = String(lotNo || '').trim().toUpperCase();
  const key = ln + '|' + String(dateArrived || '').trim();
  if (map[key]) return map[key];
  if (map[ln]) return map[ln];
  const d = String(desc || '').toUpperCase();
  if (d.indexOf('SWEET WHEY') !== -1) return 'SWP';
  if (d.indexOf('DEMINERALIZED') !== -1 || d.indexOf('DEPROTEINIZED') !== -1) return 'DWP';
  if (d.indexOf('SKIM') !== -1) return 'SMP';
  return 'SWP';
}

function getObsoleteMap_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('OBSOLETE_LOTS');
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    return {};
  }
}

function saveObsoleteMap_(map) {
  PropertiesService.getScriptProperties().setProperty('OBSOLETE_LOTS', JSON.stringify(map));
}

function rawObsoleteKey_(lotNo, dateArrived) {
  return 'RAW|' + String(lotNo || '').trim().toUpperCase() + '|' + String(dateArrived || '').trim();
}

function pcoObsoleteKey_(pcoLot) {
  return 'PCO|' + String(pcoLot || '').trim().toUpperCase();
}

function handleSetObsolete_(body) {
  const type = String(body.type || '').toUpperCase();
  const isObs = !!body.obsolete;
  const reason = String(body.reason || '').trim();
  const map = getObsoleteMap_();

  if (type === 'RAW') {
    const key = rawObsoleteKey_(body.lotNo, body.dateArrived);
    if (isObs) {
      map[key] = { reason: reason || 'Marked Obsolete', date: formatDateDMY_(new Date()) };
    } else {
      delete map[key];
    }
    saveObsoleteMap_(map);
    return { key, obsolete: isObs };
  } else if (type === 'PCO') {
    const key = pcoObsoleteKey_(body.pcoLot);
    if (isObs) {
      map[key] = { reason: reason || 'Marked Obsolete', date: formatDateDMY_(new Date()) };
    } else {
      delete map[key];
    }
    saveObsoleteMap_(map);

    // Also update yellow highlight on CHANGEOER 2026 row
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const coSheet = ss.getSheetByName(SHEET_CO);
    const rowIdx = findRowByLot_(coSheet, 16, body.pcoLot, body.row);
    if (rowIdx) {
      const qtyLeft = parseNum_(coSheet.getRange(rowIdx, 18).getValue());
      const rowRange = coSheet.getRange(rowIdx, 1, 1, 19);
      rowRange.setBackground((!isObs && qtyLeft > 0) ? YELLOW_BG : null);
    }
    return { key, obsolete: isObs };
  }
  throw new Error('Invalid obsolete type: ' + type);
}

/* ==================== READ FULL STATE ==================== */

function getFullState_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const foSheet  = ss.getSheetByName(SHEET_FO);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  if (!invSheet || !foSheet || !coSheet) {
    throw new Error('Missing required sheets: ' + [SHEET_INV, SHEET_FO, SHEET_CO].join(', '));
  }

  const shortcutMap = getLotShortcuts_();
  const obsMap = getObsoleteMap_();

  const rawBlocks = parseInventoryBlocks_(invSheet, shortcutMap, obsMap);
  const activeRawLots = rawBlocks.filter(b => b.balance > 0 && !b.isObsolete).reverse();
  const obsoleteRawLots = rawBlocks.filter(b => b.isObsolete).reverse();
  const allRawLots = rawBlocks.slice().reverse();

  const coData = parseChangeOverSheet_(coSheet, obsMap);
  const foData = parseFlushOutSheet_(foSheet);

  const props = PropertiesService.getScriptProperties();
  let bubbleConfig = DEFAULT_CONFIG;
  try {
    const saved = props.getProperty('BUBBLE_CONFIG');
    if (saved) bubbleConfig = Object.assign({}, DEFAULT_CONFIG, JSON.parse(saved));
  } catch (e) {}

  return {
    activeRawLots: activeRawLots,
    obsoleteRawLots: obsoleteRawLots,
    allRawLots: allRawLots,
    availablePcoLots: coData.availablePcoLots,
    obsoletePcoLots: coData.obsoletePcoLots,
    coRecords: coData.allRecords,
    foRecords: foData.allRecords,
    nextPfo: 'PFO-' + (foData.maxPfoNum + 1),
    nextPco: 'PCO-' + (coData.maxPcoNum + 1),
    nextFoSn: foData.maxSn + 1,
    nextCoSn: coData.maxSn + 1,
    bubbleConfig: bubbleConfig,
    serverTime: new Date().toISOString()
  };
}

function parseInventoryBlocks_(sheet, shortcutMap, obsMap) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(1, 1, lastRow, 9).getValues();
  const blocks = [];
  let current = null;

  for (let i = 0; i < values.length; i++) {
    const r = i + 1;
    const row = values[i];
    const colA = row[0];
    const colB = String(row[1] || '').trim();
    const colC = String(row[2] || '').trim();
    const colD = row[3];
    const colE = row[4];
    const colF = row[5];
    const colG = row[6];
    const colH = row[7];
    const colI = String(row[8] || '').trim();

    const isHeader = String(colA || '').trim().toLowerCase().indexOf('date arrived') === 0;
    if (isHeader) { current = null; continue; }

    const isEmptyRow = row.every(v => v === '' || v === null || v === undefined);
    if (isEmptyRow) { current = null; continue; }

    if (colA !== '' && colA !== null && colC !== '') {
      const dateStr = formatDateDMY_(colA);
      const dateIso = formatDateISO_(colA);
      const bal = parseNum_(colG);
      const stockInNum = parseNum_(colD);
      const initialStock = stockInNum > 0 ? stockInNum : bal;
      const unitWt = parseNum_(colE) || 25;
      const obsInfo = obsMap ? obsMap[rawObsoleteKey_(colC, dateStr)] : null;
      current = {
        blockKey: colC + '|' + dateStr + '|' + r,
        headerRow: r,
        titleRow: (i > 0 && String(values[i - 1][0] || '').trim().toLowerCase().indexOf('date arrived') === 0) ? (r - 1) : r,
        lastRow: r,
        dateArrived: dateStr,
        dateIso: dateIso,
        description: colB,
        lotNo: colC,
        shortcut: resolveShortcut_(colC, dateStr, colB, shortcutMap || {}),
        initialStock: initialStock,
        unitWt: unitWt,
        balance: bal,
        isObsolete: !!obsInfo,
        obsoleteReason: obsInfo ? obsInfo.reason : '',
        obsoleteDate: obsInfo ? obsInfo.date : '',
        ledger: []
      };
      blocks.push(current);
    } else if (current && (colF !== '' || colG !== '')) {
      current.lastRow = r;
      const issueOut = parseNum_(colF);
      const newBal = (colG !== '' && colG !== null && !isNaN(Number(colG))) ? Number(colG) : current.balance;
      current.balance = newBal;
      if (issueOut > 0 || colI) {
        current.ledger.push({
          row: r,
          issueOut: issueOut,
          balance: newBal,
          dateUsed: formatDateDMY_(colH),
          usedFor: colI
        });
      }
    }
  }
  return blocks;
}

function parseChangeOverSheet_(sheet, obsMap) {
  const lastRow = sheet.getLastRow();
  const availablePcoLots = [];
  const obsoletePcoLots = [];
  const records = [];
  let maxSn = 0;
  let maxPcoNum = 1500;

  if (lastRow < 5) {
    return { availablePcoLots: [], obsoletePcoLots: [], allRecords: [], maxSn: 0, maxPcoNum };
  }

  const values = sheet.getRange(5, 1, lastRow - 4, 19).getValues();
  for (let i = 0; i < values.length; i++) {
    const r = i + 5;
    const row = values[i];
    const sn = parseNum_(row[0]);
    const pcoLot = String(row[15] || '').trim();
    if (!sn && !pcoLot) continue;

    if (sn > maxSn) maxSn = sn;
    const m = pcoLot.match(/PCO-(\d+)/i);
    if (m) {
      const num = parseInt(m[1], 10);
      if (num > maxPcoNum) maxPcoNum = num;
    }

    const qtyProd = parseNum_(row[12]);
    const qtyLeft = parseNum_(row[17]);
    const obsInfo = obsMap ? obsMap[pcoObsoleteKey_(pcoLot)] : null;
    const rec = {
      row: r,
      sn: sn,
      date: formatDateDMY_(row[1]),
      dateIso: formatDateISO_(row[1]),
      line: normalizeLine_(row[2]),
      powderUsed: String(row[3] || '').trim(),
      lotUsed: String(row[4] || '').trim(),
      dump25: parseNum_(row[5]),
      bulkBag: parseNum_(row[6]),
      bulkBin: parseNum_(row[7]),
      unitWtUsed: parseNum_(row[8]) || 25,
      fromWo: String(row[9] || '').trim(),
      toWo: String(row[10] || '').trim(),
      powderName: String(row[11] || '').trim(),
      qtyProd: qtyProd,
      unitWt: parseNum_(row[13]) || 25,
      supervisor: String(row[14] || '').trim(),
      pcoLot: pcoLot,
      remarks: String(row[16] || '').trim(),
      qtyLeft: qtyLeft,
      usageRemarks: String(row[18] || '').trim(),
      isObsolete: !!obsInfo,
      obsoleteReason: obsInfo ? obsInfo.reason : '',
      obsoleteDate: obsInfo ? obsInfo.date : ''
    };

    records.push(rec);
    if (pcoLot && rec.isObsolete) {
      obsoletePcoLots.push(rec);
    } else if (pcoLot && qtyLeft > 0) {
      availablePcoLots.push(rec);
    }
  }

  return {
    availablePcoLots: availablePcoLots.reverse(),
    obsoletePcoLots: obsoletePcoLots.reverse(),
    allRecords: records.reverse(),
    maxSn: maxSn,
    maxPcoNum: maxPcoNum
  };
}

function parseFlushOutSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  const records = [];
  let maxSn = 0;
  let maxPfoNum = 2800;

  if (lastRow < 5) {
    return { allRecords: [], maxSn: 0, maxPfoNum };
  }

  const values = sheet.getRange(5, 1, lastRow - 4, 19).getValues();
  for (let i = 0; i < values.length; i++) {
    const r = i + 5;
    const row = values[i];
    const sn = parseNum_(row[0]);
    const pfoLot = String(row[15] || '').trim();
    if (!sn && !pfoLot) continue;

    if (sn > maxSn) maxSn = sn;
    const m = pfoLot.match(/PFO-(\d+)/i);
    if (m) {
      const num = parseInt(m[1], 10);
      if (num > maxPfoNum) maxPfoNum = num;
    }

    records.push({
      row: r,
      sn: sn,
      date: formatDateDMY_(row[1]),
      dateIso: formatDateISO_(row[1]),
      prevWo: String(row[2] || '').trim(),
      nextWo: String(row[3] || '').trim(),
      powderUsed: String(row[4] || '').trim(),
      lotUsed: String(row[5] || '').trim(),
      dump25: parseNum_(row[6]),
      bulkBag: parseNum_(row[7]),
      bulkBin: parseNum_(row[8]),
      unitWtUsed: parseNum_(row[9]) || 25,
      foPowderName: String(row[10] || '').trim(),
      qtyProd: parseNum_(row[11]),
      unitWt: parseNum_(row[12]) || 25,
      supervisor: String(row[13] || '').trim(),
      qc: String(row[14] || '').trim(),
      pfoLot: pfoLot,
      remarks: String(row[16] || '').trim(),
      line: normalizeLine_(row[17]),
      extraRemarks: String(row[18] || '').trim()
    });
  }

  return {
    allRecords: records.reverse(),
    maxSn: maxSn,
    maxPfoNum: maxPfoNum
  };
}

/* ==================== RAW STOCK IN / EDIT / DELETE ==================== */

function handleStockIn_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);

  const dateObj = parseISODate_(body.dateArrived);
  const dateDMY = formatDateDMY_(dateObj);
  const desc = String(body.description || '').trim().toUpperCase();
  const lotNo = String(body.lotNo || '').trim().toUpperCase();
  const shortcut = String(body.shortcut || '').trim().toUpperCase();
  const stockIn = parseNum_(body.stockIn);
  const unitWt = parseNum_(body.unitWt) || 25;

  if (!lotNo || stockIn <= 0) {
    throw new Error('Lot Number and Stock In bags (> 0) are required.');
  }

  const lastRow = findLastNonEmptyRow_(invSheet, 9);
  const headerRow = lastRow + 2;
  const dataRow = headerRow + 1;

  const headers = [
    'Date Arrived', 'Powder Description ', 'Lot Number',
    'Stock In (BAG)', 'Weight (kg)', 'Issue Out (BAG)',
    'Balance (BAG)', 'Date used', 'Used for '
  ];
  invSheet.getRange(headerRow, 1, 1, 9).setValues([headers]).setFontWeight('bold');
  invSheet.getRange(dataRow, 1, 1, 9).setValues([[
    dateObj, desc, lotNo, stockIn, unitWt, '', stockIn, '', ''
  ]]);
  invSheet.getRange(dataRow, 1).setNumberFormat('dd.MM.yyyy');

  if (shortcut) {
    saveLotShortcut_(lotNo, dateDMY, shortcut);
  }
  return { lotNo, dataRow };
}

function handleEditRawLot_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const headerRow = parseInt(body.headerRow, 10);
  if (!headerRow || headerRow < 2) throw new Error('Invalid raw lot row.');

  const dateObj = parseISODate_(body.dateArrived);
  const dateDMY = formatDateDMY_(dateObj);
  const desc = String(body.description || '').trim().toUpperCase();
  const lotNo = String(body.lotNo || '').trim().toUpperCase();
  const shortcut = String(body.shortcut || '').trim().toUpperCase();
  const initialStock = parseNum_(body.initialStock);
  const unitWt = parseNum_(body.unitWt) || 25;

  invSheet.getRange(headerRow, 1).setValue(dateObj).setNumberFormat('dd.MM.yyyy');
  invSheet.getRange(headerRow, 2).setValue(desc);
  invSheet.getRange(headerRow, 3).setValue(lotNo);
  invSheet.getRange(headerRow, 4).setValue(initialStock);
  invSheet.getRange(headerRow, 5).setValue(unitWt);
  invSheet.getRange(headerRow, 7).setValue(initialStock);

  saveLotShortcut_(lotNo, dateDMY, shortcut);
  return { headerRow, lotNo };
}

function handleDeleteRawLot_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const headerRow = parseInt(body.headerRow, 10);
  const blocks = parseInventoryBlocks_(invSheet, {}, {});
  const target = blocks.find(b => b.headerRow === headerRow);
  if (!target) throw new Error('Raw lot block not found.');
  if (target.ledger.length > 0) {
    throw new Error('Cannot delete raw lot "' + target.lotNo + '" because it has ' + target.ledger.length + ' deduction(s). Delete linked PCO/PFO records first.');
  }

  const startRow = target.titleRow;
  const count = target.lastRow - startRow + 1;
  invSheet.deleteRows(startRow, count);
  return { deletedLot: target.lotNo };
}

/* ==================== CHANGE OVER (ADD / EDIT / DELETE) ==================== */

function handleAddChangeOver_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  const coState = parseChangeOverSheet_(coSheet, {});
  const sn = coState.maxSn + 1;
  const pcoLot = String(body.pcoLot || ('PCO-' + (coState.maxPcoNum + 1))).trim().toUpperCase();
  const dateObj = parseISODate_(body.date);
  const lotsUsed = body.lotsUsed || [];

  if (!lotsUsed.length) throw new Error('At least one raw powder lot is required.');

  lotsUsed.forEach(item => {
    deductRawLot_(invSheet, item.lotNo, item.dateArrived, parseNum_(item.qty), dateObj, pcoLot);
  });

  const lotDisplay = formatLotsDisplay_(lotsUsed);
  const targetRow = Math.max(5, findLastNonEmptyRow_(coSheet, 16) + 1);
  const coQty = parseNum_(body.coQty);

  const rowValues = [
    sn, dateObj, normalizeLine_(body.line),
    String(body.powderUsed || '').trim(), lotDisplay,
    locVal_(body.dump25), locVal_(body.bulkBag), locVal_(body.bulkBin),
    parseNum_(body.unitWtUsed) || 25,
    String(body.fromWo || '').trim().toUpperCase(),
    String(body.toWo || '').trim().toUpperCase(),
    String(body.coPowderName || '').trim(),
    coQty, parseNum_(body.coUnitWt) || 25,
    String(body.supervisor || '').trim().toUpperCase(),
    pcoLot, String(body.remarks || 'Can be used for next flush out').trim(),
    coQty, ''
  ];

  const range = coSheet.getRange(targetRow, 1, 1, 19);
  range.setValues([rowValues]);
  coSheet.getRange(targetRow, 2).setNumberFormat('dd-MMM-yyyy');
  if (coQty > 0) range.setBackground(YELLOW_BG);
  return { pcoLot, sn, row: targetRow };
}

function handleEditChangeOver_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  const rowIdx = findRowByLot_(coSheet, 16, body.originalPcoLot, body.row);
  if (!rowIdx) throw new Error('Change Over record not found: ' + body.originalPcoLot);

  const oldRow = coSheet.getRange(rowIdx, 1, 1, 19).getValues()[0];
  const oldPcoLot = String(oldRow[15] || '').trim().toUpperCase();
  const oldQtyProd = parseNum_(oldRow[12]);
  const oldQtyLeft = parseNum_(oldRow[17]);
  const consumedAlready = Math.max(0, oldQtyProd - oldQtyLeft);

  const newPcoLot = String(body.pcoLot || oldPcoLot).trim().toUpperCase();
  const newQtyProd = parseNum_(body.coQty);
  const newQtyLeft = Math.max(0, newQtyProd - consumedAlready);
  const dateObj = parseISODate_(body.date);

  let lotDisplay = String(oldRow[4] || '').trim();
  if (body.lotsUsed && body.lotsUsed.length > 0) {
    reverseRawDeductionsForEvent_(invSheet, oldPcoLot);
    body.lotsUsed.forEach(item => {
      deductRawLot_(invSheet, item.lotNo, item.dateArrived, parseNum_(item.qty), dateObj, newPcoLot);
    });
    lotDisplay = formatLotsDisplay_(body.lotsUsed);
  }

  const updatedRow = [
    oldRow[0], dateObj, normalizeLine_(body.line),
    String(body.powderUsed || '').trim(), lotDisplay,
    locVal_(body.dump25), locVal_(body.bulkBag), locVal_(body.bulkBin),
    parseNum_(body.unitWtUsed) || 25,
    String(body.fromWo || '').trim().toUpperCase(),
    String(body.toWo || '').trim().toUpperCase(),
    String(body.coPowderName || '').trim(),
    newQtyProd, parseNum_(body.coUnitWt) || 25,
    String(body.supervisor || '').trim().toUpperCase(),
    newPcoLot, String(body.remarks || '').trim(),
    newQtyLeft, oldRow[18]
  ];

  const obsMap = getObsoleteMap_();
  const isObs = !!obsMap[pcoObsoleteKey_(newPcoLot)];
  const range = coSheet.getRange(rowIdx, 1, 1, 19);
  range.setValues([updatedRow]);
  coSheet.getRange(rowIdx, 2).setNumberFormat('dd-MMM-yyyy');
  range.setBackground((!isObs && newQtyLeft > 0) ? YELLOW_BG : null);

  return { pcoLot: newPcoLot, row: rowIdx };
}

function handleDeleteChangeOver_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  const rowIdx = findRowByLot_(coSheet, 16, body.pcoLot, body.row);
  if (!rowIdx) throw new Error('Change Over record not found: ' + body.pcoLot);

  const rowVals = coSheet.getRange(rowIdx, 1, 1, 19).getValues()[0];
  const pcoLot = String(rowVals[15] || '').trim().toUpperCase();
  const qtyProd = parseNum_(rowVals[12]);
  const qtyLeft = parseNum_(rowVals[17]);

  if (qtyLeft < qtyProd) {
    throw new Error(pcoLot + ' has already been used in a Flush Out (' + (qtyProd - qtyLeft) + ' bags consumed). Delete the linked Flush Out record first.');
  }

  reverseRawDeductionsForEvent_(invSheet, pcoLot);
  coSheet.deleteRow(rowIdx);
  return { deleted: pcoLot };
}

/* ==================== FLUSH OUT (ADD / EDIT / DELETE) ==================== */

function handleAddFlushOut_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const foSheet  = ss.getSheetByName(SHEET_FO);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  const foState = parseFlushOutSheet_(foSheet);
  const sn = foState.maxSn + 1;
  const pfoLot = String(body.pfoLot || ('PFO-' + (foState.maxPfoNum + 1))).trim().toUpperCase();
  const dateObj = parseISODate_(body.date);
  const lotsUsed = body.lotsUsed || [];

  if (!lotsUsed.length) throw new Error('At least one powder lot is required.');

  const applied = applyFlushOutDeductions_(invSheet, coSheet, lotsUsed, dateObj, pfoLot);
  const lotDisplay = formatLotsDisplay_(lotsUsed);
  const targetRow = Math.max(5, findLastNonEmptyRow_(foSheet, 16) + 1);

  let baseRemark = cleanBaseRemark_(body.remarks || 'MICRO TEST');
  if (applied.pcoLeftNotes.length) baseRemark = baseRemark + ' | ' + applied.pcoLeftNotes.join(', ');
  const extraRemark = applied.pcoDrawnNotes.join(' | ');

  const rowValues = [
    sn, dateObj,
    String(body.prevWo || '').trim().toUpperCase(),
    String(body.nextWo || '').trim().toUpperCase(),
    String(body.powderUsed || '').trim(), lotDisplay,
    locVal_(body.dump25), locVal_(body.bulkBag), locVal_(body.bulkBin),
    parseNum_(body.unitWtUsed) || 25,
    String(body.foPowderName || '').trim(),
    parseNum_(body.foQty), parseNum_(body.foUnitWt) || 25,
    String(body.supervisor || '').trim().toUpperCase(),
    String(body.qc || '').trim().toUpperCase(),
    pfoLot, baseRemark, normalizeLine_(body.line), extraRemark
  ];

  foSheet.getRange(targetRow, 1, 1, 19).setValues([rowValues]);
  foSheet.getRange(targetRow, 2).setNumberFormat('dd-MMM-yyyy');
  return { pfoLot, sn, row: targetRow };
}

function handleEditFlushOut_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const foSheet  = ss.getSheetByName(SHEET_FO);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  const rowIdx = findRowByLot_(foSheet, 16, body.originalPfoLot, body.row);
  if (!rowIdx) throw new Error('Flush Out record not found: ' + body.originalPfoLot);

  const oldRow = foSheet.getRange(rowIdx, 1, 1, 19).getValues()[0];
  const oldPfoLot = String(oldRow[15] || '').trim().toUpperCase();
  const newPfoLot = String(body.pfoLot || oldPfoLot).trim().toUpperCase();
  const dateObj = parseISODate_(body.date);

  let lotDisplay = String(oldRow[5] || '').trim();
  let baseRemark = cleanBaseRemark_(body.remarks || 'MICRO TEST');
  let extraRemark = String(oldRow[18] || '').trim();

  if (body.lotsUsed && body.lotsUsed.length > 0) {
    reverseRawDeductionsForEvent_(invSheet, oldPfoLot);
    reversePcoDeductionsForPfo_(coSheet, oldPfoLot);

    const applied = applyFlushOutDeductions_(invSheet, coSheet, body.lotsUsed, dateObj, newPfoLot);
    lotDisplay = formatLotsDisplay_(body.lotsUsed);
    if (applied.pcoLeftNotes.length) baseRemark = baseRemark + ' | ' + applied.pcoLeftNotes.join(', ');
    extraRemark = applied.pcoDrawnNotes.join(' | ');
  }

  const updatedRow = [
    oldRow[0], dateObj,
    String(body.prevWo || '').trim().toUpperCase(),
    String(body.nextWo || '').trim().toUpperCase(),
    String(body.powderUsed || '').trim(), lotDisplay,
    locVal_(body.dump25), locVal_(body.bulkBag), locVal_(body.bulkBin),
    parseNum_(body.unitWtUsed) || 25,
    String(body.foPowderName || '').trim(),
    parseNum_(body.foQty), parseNum_(body.foUnitWt) || 25,
    String(body.supervisor || '').trim().toUpperCase(),
    String(body.qc || '').trim().toUpperCase(),
    newPfoLot, baseRemark, normalizeLine_(body.line), extraRemark
  ];

  foSheet.getRange(rowIdx, 1, 1, 19).setValues([updatedRow]);
  foSheet.getRange(rowIdx, 2).setNumberFormat('dd-MMM-yyyy');
  return { pfoLot: newPfoLot, row: rowIdx };
}

function handleDeleteFlushOut_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const foSheet  = ss.getSheetByName(SHEET_FO);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  const rowIdx = findRowByLot_(foSheet, 16, body.pfoLot, body.row);
  if (!rowIdx) throw new Error('Flush Out record not found: ' + body.pfoLot);

  const pfoLot = String(foSheet.getRange(rowIdx, 16).getValue() || '').trim().toUpperCase();
  reverseRawDeductionsForEvent_(invSheet, pfoLot);
  reversePcoDeductionsForPfo_(coSheet, pfoLot);
  foSheet.deleteRow(rowIdx);
  return { deleted: pfoLot };
}

function handleSaveConfig_(cfg) {
  if (!cfg) return {};
  const clean = {
    woPrefix: String(cfg.woPrefix || 'PRD26-').trim(),
    lowStockThreshold: parseNum_(cfg.lowStockThreshold) || 20,
    pcoAgingDays: parseNum_(cfg.pcoAgingDays) || 14,
    supervisors: Array.isArray(cfg.supervisors) ? cfg.supervisors : DEFAULT_CONFIG.supervisors,
    qcList: Array.isArray(cfg.qcList) ? cfg.qcList : DEFAULT_CONFIG.qcList,
    rawShortcuts: Array.isArray(cfg.rawShortcuts) ? cfg.rawShortcuts : DEFAULT_CONFIG.rawShortcuts,
    outputSuffixes: Array.isArray(cfg.outputSuffixes) ? cfg.outputSuffixes : DEFAULT_CONFIG.outputSuffixes
  };
  PropertiesService.getScriptProperties().setProperty('BUBBLE_CONFIG', JSON.stringify(clean));
  return clean;
}

/* ==================== STOCK DEDUCTION & REVERSAL ENGINE ==================== */

function applyFlushOutDeductions_(invSheet, coSheet, lotsUsed, dateObj, pfoLot) {
  const pcoLeftNotes = [];
  const pcoDrawnNotes = [];

  lotsUsed.forEach(item => {
    const qty = parseNum_(item.qty);
    if (qty <= 0) return;

    if (item.type === 'PCO') {
      const updated = deductPcoLot_(coSheet, item.lotNo, qty, pfoLot);
      pcoLeftNotes.push('Left in ' + item.lotNo + ': ' + updated.newLeft + ' bag');
      pcoDrawnNotes.push(qty + ' bags drawn from ' + item.lotNo);
    } else {
      deductRawLot_(invSheet, item.lotNo, item.dateArrived, qty, dateObj, pfoLot);
    }
  });
  return { pcoLeftNotes, pcoDrawnNotes };
}

function deductRawLot_(invSheet, lotNo, dateArrived, qty, dateUsedObj, usedFor) {
  const blocks = parseInventoryBlocks_(invSheet, {}, {});
  let target = blocks.find(b => b.lotNo === lotNo && b.dateArrived === dateArrived && b.balance > 0);
  if (!target) target = blocks.find(b => b.lotNo === lotNo && b.balance > 0);
  if (!target) throw new Error('Raw lot not found or zero balance: ' + lotNo + ' (' + dateArrived + ')');

  const insertAfter = target.lastRow;
  if (insertAfter < invSheet.getLastRow()) invSheet.insertRowAfter(insertAfter);
  const newRow = insertAfter + 1;

  invSheet.getRange(newRow, 6).setValue(qty);
  invSheet.getRange(newRow, 7).setFormula('=G' + insertAfter + '-F' + newRow);
  invSheet.getRange(newRow, 8).setValue(dateUsedObj).setNumberFormat('dd-MMM-yyyy');
  invSheet.getRange(newRow, 9).setValue(usedFor);
}

function reverseRawDeductionsForEvent_(invSheet, eventLotId) {
  const targetId = String(eventLotId || '').trim().toUpperCase();
  if (!targetId) return;

  const lastRow = invSheet.getLastRow();
  if (lastRow < 2) return;

  const colI = invSheet.getRange(1, 9, lastRow, 1).getValues();
  for (let i = colI.length - 1; i >= 1; i--) {
    if (String(colI[i][0] || '').trim().toUpperCase() === targetId) {
      const r = i + 1;
      let nextIsDeduction = false;
      if (r < invSheet.getLastRow()) {
        const nextRowVals = invSheet.getRange(r + 1, 1, 1, 9).getValues()[0];
        if ((nextRowVals[0] === '' || nextRowVals[0] === null) && (nextRowVals[5] !== '' && nextRowVals[5] !== null)) {
          nextIsDeduction = true;
        }
      }
      invSheet.deleteRow(r);
      if (nextIsDeduction) invSheet.getRange(r, 7).setFormula('=G' + (r - 1) + '-F' + r);
    }
  }
}

function deductPcoLot_(coSheet, pcoLot, qty, pfoLot) {
  const lastRow = coSheet.getLastRow();
  if (lastRow < 5) throw new Error('PCO lot not found: ' + pcoLot);

  const values = coSheet.getRange(5, 1, lastRow - 4, 19).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    const r = i + 5;
    if (String(values[i][15] || '').trim().toUpperCase() === String(pcoLot).trim().toUpperCase()) {
      const currentLeft = parseNum_(values[i][17]);
      const newLeft = Math.max(0, currentLeft - qty);
      const oldRem = String(values[i][18] || '').trim();
      const note = qty + ' bags used for ' + pfoLot;
      const newRem = oldRem ? (oldRem + ' | ' + note) : note;

      coSheet.getRange(r, 18).setValue(newLeft);
      coSheet.getRange(r, 19).setValue(newRem);
      coSheet.getRange(r, 1, 1, 19).setBackground(newLeft > 0 ? YELLOW_BG : null);
      return { row: r, newLeft: newLeft };
    }
  }
  throw new Error('PCO lot not found in ' + SHEET_CO + ': ' + pcoLot);
}

function reversePcoDeductionsForPfo_(coSheet, pfoLot) {
  const target = String(pfoLot || '').trim().toUpperCase();
  if (!target) return;

  const lastRow = coSheet.getLastRow();
  if (lastRow < 5) return;

  const obsMap = getObsoleteMap_();
  const values = coSheet.getRange(5, 1, lastRow - 4, 19).getValues();
  const rx = new RegExp('(\\d+(?:\\.\\d+)?)\\s*bags?\\s*used\\s*for\\s*' + escapeRegex_(target), 'ig');

  for (let i = 0; i < values.length; i++) {
    const r = i + 5;
    const rem = String(values[i][18] || '');
    if (rem.toUpperCase().indexOf(target) === -1) continue;

    let restoredQty = 0;
    let match;
    while ((match = rx.exec(rem)) !== null) {
      restoredQty += parseFloat(match[1]) || 0;
    }

    if (restoredQty > 0) {
      const pcoLot = String(values[i][15] || '').trim().toUpperCase();
      const isObs = !!obsMap[pcoObsoleteKey_(pcoLot)];
      const qtyProd = parseNum_(values[i][12]);
      const curLeft = parseNum_(values[i][17]);
      const newLeft = Math.min(qtyProd, curLeft + restoredQty);

      const cleanedRem = rem.split('|').map(s => s.trim())
        .filter(s => s && s.toUpperCase().indexOf(target) === -1).join(' | ');

      coSheet.getRange(r, 18).setValue(newLeft);
      coSheet.getRange(r, 19).setValue(cleanedRem);
      coSheet.getRange(r, 1, 1, 19).setBackground((!isObs && newLeft > 0) ? YELLOW_BG : null);
    }
  }
}

/* ==================== HELPERS ==================== */

function findRowByLot_(sheet, lotCol, lotNo, hintRow) {
  const target = String(lotNo || '').trim().toUpperCase();
  const lastRow = sheet.getLastRow();
  if (hintRow && hintRow >= 5 && hintRow <= lastRow) {
    if (String(sheet.getRange(hintRow, lotCol).getValue() || '').trim().toUpperCase() === target) return hintRow;
  }
  if (lastRow < 5) return 0;
  const colVals = sheet.getRange(5, lotCol, lastRow - 4, 1).getValues();
  for (let i = colVals.length - 1; i >= 0; i--) {
    if (String(colVals[i][0] || '').trim().toUpperCase() === target) return i + 5;
  }
  return 0;
}

function findLastNonEmptyRow_(sheet, checkCols) {
  const maxR = sheet.getLastRow();
  if (maxR === 0) return 0;
  const data = sheet.getRange(1, 1, maxR, checkCols).getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i].some(v => v !== '' && v !== null && v !== undefined)) return i + 1;
  }
  return 0;
}

function formatLotsDisplay_(lots) {
  if (lots.length === 1) return lots[0].lotNo;
  return lots.map(l => {
    const q = parseNum_(l.qty);
    return l.lotNo + ' - ' + q + (q === 1 ? ' Bag' : ' Bags');
  }).join('\n');
}

function cleanBaseRemark_(rem) {
  return String(rem || '').split('|')[0].trim() || 'MICRO TEST';
}

function normalizeLine_(v) {
  const s = String(v || '').trim().toUpperCase();
  if (s === '2' || s === '2.0' || s === 'L2' || s === 'LINE 2') return 'Line 2';
  return 'Line 1';
}

function locVal_(v) {
  const n = parseNum_(v);
  return n > 0 ? n : '-';
}

function parseNum_(v) {
  if (v === '' || v === null || v === undefined || v === '-' || v === 'NA') return 0;
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}

function parseISODate_(str) {
  if (!str) return new Date();
  const parts = String(str).split('-');
  if (parts.length === 3) return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  return new Date(str);
}

function formatDateDMY_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const d = ('0' + val.getDate()).slice(-2);
    const m = ('0' + (val.getMonth() + 1)).slice(-2);
    return d + '.' + m + '.' + val.getFullYear();
  }
  return String(val).trim();
}

function formatDateISO_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const d = ('0' + val.getDate()).slice(-2);
    const m = ('0' + (val.getMonth() + 1)).slice(-2);
    return val.getFullYear() + '-' + m + '-' + d;
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
  if (m) return m[3] + '-' + m[2] + '-' + m[1];
  return '';
}

function escapeRegex_(s) {
  return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
