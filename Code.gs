/**
 * Pioneer Change Over, Flush Out & Powder Inventory 2026
 * Google Apps Script Backend API (Multi-User + LockService)
 *
 * Setup:
 * 1. Upload your Excel file to Google Drive and open it as a Google Sheet (File -> Save as Google Sheets).
 * 2. In Google Sheets, go to Extensions -> Apps Script.
 * 3. Replace all code in Code.gs with this script and click Save.
 * 4. Click Deploy -> New deployment -> Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Authorize when prompted, then copy the Web App URL into the app's Settings (gear icon).
 */

const SHEET_INV = 'CO FO INVENTORY 2026';
const SHEET_FO  = 'FLUSH OUT 2026';
const SHEET_CO  = 'CHANGEOER 2026';
const YELLOW_BG = '#FFF176';

const DEFAULT_CONFIG = {
  supervisors: ['ANSON', 'BALAJI', 'CHI HUI', 'THALAPATHY', 'GIRI', 'PRABU'],
  qcList: ['MOHAN', 'KISHORE', 'KIRTHANA', 'VIDHYA', 'HANA', 'MANI'],
  lines: ['Line 1', 'Line 2'],
  powders: ['SWP', 'DWP', 'SWP+SMP', 'SWP+WPC', 'SWP+SF', 'SWP+MPF', 'SMP+DWP', 'DWP+WPC', 'DWP+SF']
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
    lock.waitLock(20000);
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    let result = {};

    if (action === 'stockIn') {
      result = handleStockIn_(body);
    } else if (action === 'addChangeOver') {
      result = handleAddChangeOver_(body);
    } else if (action === 'addFlushOut') {
      result = handleAddFlushOut_(body);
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

/* ==================== READ FULL STATE ==================== */

function getFullState_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const foSheet  = ss.getSheetByName(SHEET_FO);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  if (!invSheet || !foSheet || !coSheet) {
    throw new Error('Missing required sheets. Expected: ' + [SHEET_INV, SHEET_FO, SHEET_CO].join(', '));
  }

  const rawBlocks = parseInventoryBlocks_(invSheet);
  const activeRawLots = rawBlocks.filter(b => b.balance > 0);

  const coData = parseChangeOverSheet_(coSheet);
  const foData = parseFlushOutSheet_(foSheet);

  const props = PropertiesService.getScriptProperties();
  let bubbleConfig = DEFAULT_CONFIG;
  try {
    const saved = props.getProperty('BUBBLE_CONFIG');
    if (saved) bubbleConfig = Object.assign({}, DEFAULT_CONFIG, JSON.parse(saved));
  } catch (e) {}

  return {
    activeRawLots: activeRawLots,
    allRawLotsRecent: rawBlocks.slice(-15).reverse(),
    availablePcoLots: coData.availablePcoLots,
    coRecords: coData.recentRecords,
    foRecords: foData.recentRecords,
    nextPfo: 'PFO-' + (foData.maxPfoNum + 1),
    nextPco: 'PCO-' + (coData.maxPcoNum + 1),
    nextFoSn: foData.maxSn + 1,
    nextCoSn: coData.maxSn + 1,
    bubbleConfig: bubbleConfig,
    serverTime: new Date().toISOString()
  };
}

function parseInventoryBlocks_(sheet) {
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
    const colE = row[4];
    const colF = row[5];
    const colG = row[6];

    const isHeader = String(colA || '').trim().toLowerCase().indexOf('date arrived') === 0;
    if (isHeader) {
      current = null;
      continue;
    }

    const isEmptyRow = row.every(v => v === '' || v === null || v === undefined);
    if (isEmptyRow) {
      current = null;
      continue;
    }

    if (colA !== '' && colA !== null && colC !== '') {
      const dateStr = formatDateDMY_(colA);
      const bal = parseNum_(colG);
      const unitWt = parseNum_(colE) || 25;
      current = {
        blockKey: colC + '|' + dateStr + '|' + r,
        headerRow: r,
        lastRow: r,
        dateArrived: dateStr,
        description: colB,
        lotNo: colC,
        unitWt: unitWt,
        balance: bal
      };
      blocks.push(current);
    } else if (current && (colF !== '' || colG !== '')) {
      current.lastRow = r;
      if (colG !== '' && colG !== null && !isNaN(Number(colG))) {
        current.balance = Number(colG);
      }
    }
  }
  return blocks;
}

function parseChangeOverSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  const availablePcoLots = [];
  const records = [];
  let maxSn = 0;
  let maxPcoNum = 1500;

  if (lastRow < 5) {
    return { availablePcoLots, recentRecords: [], maxSn: 0, maxPcoNum };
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
    const rec = {
      row: r,
      sn: sn,
      date: formatDateDMY_(row[1]),
      line: String(row[2] || '').trim(),
      powderUsed: String(row[3] || '').trim(),
      lotUsed: String(row[4] || '').trim(),
      fromWo: String(row[9] || '').trim(),
      toWo: String(row[10] || '').trim(),
      powderName: String(row[11] || '').trim(),
      qtyProd: qtyProd,
      unitWt: parseNum_(row[13]) || 25,
      supervisor: String(row[14] || '').trim(),
      pcoLot: pcoLot,
      remarks: String(row[16] || '').trim(),
      qtyLeft: qtyLeft,
      usageRemarks: String(row[18] || '').trim()
    };

    records.push(rec);
    if (pcoLot && qtyLeft > 0) {
      availablePcoLots.push(rec);
    }
  }

  return {
    availablePcoLots: availablePcoLots.reverse(),
    recentRecords: records.slice(-40).reverse(),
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
    return { recentRecords: [], maxSn: 0, maxPfoNum };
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
      prevWo: String(row[2] || '').trim(),
      nextWo: String(row[3] || '').trim(),
      powderUsed: String(row[4] || '').trim(),
      lotUsed: String(row[5] || '').trim(),
      foPowderName: String(row[10] || '').trim(),
      qtyProd: parseNum_(row[11]),
      unitWt: parseNum_(row[12]) || 25,
      supervisor: String(row[13] || '').trim(),
      qc: String(row[14] || '').trim(),
      pfoLot: pfoLot,
      remarks: String(row[16] || '').trim(),
      line: String(row[17] || '').trim(),
      extraRemarks: String(row[18] || '').trim()
    });
  }

  return {
    recentRecords: records.slice(-40).reverse(),
    maxSn: maxSn,
    maxPfoNum: maxPfoNum
  };
}

/* ==================== WRITE HANDLERS ==================== */

function handleStockIn_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);

  const dateObj = parseISODate_(body.dateArrived);
  const desc = String(body.description || '').trim().toUpperCase();
  const lotNo = String(body.lotNo || '').trim().toUpperCase();
  const stockIn = parseNum_(body.stockIn);
  const unitWt = parseNum_(body.unitWt) || 25;

  if (!lotNo || stockIn <= 0) {
    throw new Error('Lot Number and Stock In bags (> 0) are required.');
  }

  const lastRow = findLastNonEmptyRow_(invSheet, 9);
  const headerRow = lastRow + 2; // leave 1 blank separator row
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

  return { lotNo, dataRow };
}

function handleAddChangeOver_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(SHEET_INV);
  const coSheet  = ss.getSheetByName(SHEET_CO);

  const coState = parseChangeOverSheet_(coSheet);
  const sn = coState.maxSn + 1;
  const pcoLot = String(body.pcoLot || ('PCO-' + (coState.maxPcoNum + 1))).trim().toUpperCase();
  const dateObj = parseISODate_(body.date);
  const lotsUsed = body.lotsUsed || [];

  if (!lotsUsed.length) throw new Error('At least one raw powder lot is required.');

  // Deduct each raw lot from CO FO INVENTORY 2026
  lotsUsed.forEach(item => {
    deductRawLot_(invSheet, item.lotNo, item.dateArrived, parseNum_(item.qty), dateObj, pcoLot);
  });

  const lotDisplay = formatLotsDisplay_(lotsUsed);
  const targetRow = Math.max(5, findLastNonEmptyRow_(coSheet, 16) + 1);
  const coQty = parseNum_(body.coQty);

  const rowValues = [
    sn,
    dateObj,
    body.line || 'Line 1',
    String(body.powderUsed || '').trim(),
    lotDisplay,
    locVal_(body.dump25),
    locVal_(body.bulkBag),
    locVal_(body.bulkBin),
    parseNum_(body.unitWtUsed) || 25,
    String(body.fromWo || '').trim().toUpperCase(),
    String(body.toWo || '').trim().toUpperCase(),
    String(body.coPowderName || '').trim(),
    coQty,
    parseNum_(body.coUnitWt) || 25,
    String(body.supervisor || '').trim().toUpperCase(),
    pcoLot,
    String(body.remarks || 'Can be used for next flush out').trim(),
    coQty, // Qty left starts equal to produced Qty
    ''
  ];

  const range = coSheet.getRange(targetRow, 1, 1, 19);
  range.setValues([rowValues]);
  coSheet.getRange(targetRow, 2).setNumberFormat('dd-MMM-yyyy');

  // Highlight new PCO row in yellow while Qty left > 0
  if (coQty > 0) {
    range.setBackground(YELLOW_BG);
  }

  return { pcoLot, sn, row: targetRow };
}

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

  const lotDisplay = formatLotsDisplay_(lotsUsed);
  const targetRow = Math.max(5, findLastNonEmptyRow_(foSheet, 16) + 1);

  let baseRemark = String(body.remarks || 'MICRO TEST').trim();
  if (pcoLeftNotes.length) {
    baseRemark = baseRemark + ' | ' + pcoLeftNotes.join(', ');
  }
  const extraRemark = pcoDrawnNotes.join(' | ');

  const rowValues = [
    sn,
    dateObj,
    String(body.prevWo || '').trim().toUpperCase(),
    String(body.nextWo || '').trim().toUpperCase(),
    String(body.powderUsed || '').trim(),
    lotDisplay,
    locVal_(body.dump25),
    locVal_(body.bulkBag),
    locVal_(body.bulkBin),
    parseNum_(body.unitWtUsed) || 25,
    String(body.foPowderName || '').trim(),
    parseNum_(body.foQty),
    parseNum_(body.foUnitWt) || 25,
    String(body.supervisor || '').trim().toUpperCase(),
    String(body.qc || '').trim().toUpperCase(),
    pfoLot,
    baseRemark,
    body.line || 'Line 1',
    extraRemark
  ];

  foSheet.getRange(targetRow, 1, 1, 19).setValues([rowValues]);
  foSheet.getRange(targetRow, 2).setNumberFormat('dd-MMM-yyyy');

  return { pfoLot, sn, row: targetRow };
}

function handleSaveConfig_(cfg) {
  if (!cfg) return {};
  const clean = {
    supervisors: Array.isArray(cfg.supervisors) ? cfg.supervisors : DEFAULT_CONFIG.supervisors,
    qcList: Array.isArray(cfg.qcList) ? cfg.qcList : DEFAULT_CONFIG.qcList,
    lines: Array.isArray(cfg.lines) ? cfg.lines : DEFAULT_CONFIG.lines,
    powders: Array.isArray(cfg.powders) ? cfg.powders : DEFAULT_CONFIG.powders
  };
  PropertiesService.getScriptProperties().setProperty('BUBBLE_CONFIG', JSON.stringify(clean));
  return clean;
}

/* ==================== INVENTORY & PCO DEDUCTION ==================== */

function deductRawLot_(invSheet, lotNo, dateArrived, qty, dateUsedObj, usedFor) {
  const blocks = parseInventoryBlocks_(invSheet);
  // Match by exact Lot No + Date Arrived (handles same lot number arriving on different dates!)
  let target = blocks.find(b => b.lotNo === lotNo && b.dateArrived === dateArrived && b.balance > 0);
  if (!target) {
    target = blocks.find(b => b.lotNo === lotNo && b.balance > 0);
  }
  if (!target) {
    throw new Error('Raw lot not found or zero balance: ' + lotNo + ' (' + dateArrived + ')');
  }

  const insertAfter = target.lastRow;
  const sheetLastRow = invSheet.getLastRow();

  // If another lot block exists below this block, insert a row so we don't overwrite it
  if (insertAfter < sheetLastRow) {
    invSheet.insertRowAfter(insertAfter);
  }
  const newRow = insertAfter + 1;

  invSheet.getRange(newRow, 6).setValue(qty);
  invSheet.getRange(newRow, 7).setFormula('=G' + insertAfter + '-F' + newRow);
  invSheet.getRange(newRow, 8).setValue(dateUsedObj).setNumberFormat('dd-MMM-yyyy');
  invSheet.getRange(newRow, 9).setValue(usedFor);
}

function deductPcoLot_(coSheet, pcoLot, qty, pfoLot) {
  const lastRow = coSheet.getLastRow();
  if (lastRow < 5) throw new Error('PCO lot not found: ' + pcoLot);

  const values = coSheet.getRange(5, 1, lastRow - 4, 19).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    const r = i + 5;
    const lotVal = String(values[i][15] || '').trim().toUpperCase();
    if (lotVal === String(pcoLot).trim().toUpperCase()) {
      const currentLeft = parseNum_(values[i][17]);
      const newLeft = Math.max(0, currentLeft - qty);
      const oldRem = String(values[i][18] || '').trim();
      const note = qty + ' bags used for ' + pfoLot;
      const newRem = oldRem ? (oldRem + ' | ' + note) : note;

      coSheet.getRange(r, 18).setValue(newLeft);
      coSheet.getRange(r, 19).setValue(newRem);

      // Remove yellow highlight ONLY when Qty left reaches 0; keep yellow if > 0
      const rowRange = coSheet.getRange(r, 1, 1, 19);
      if (newLeft <= 0) {
        rowRange.setBackground(null);
      } else {
        rowRange.setBackground(YELLOW_BG);
      }
      return { row: r, newLeft: newLeft };
    }
  }
  throw new Error('PCO lot not found in ' + SHEET_CO + ': ' + pcoLot);
}

/* ==================== HELPERS ==================== */

function findLastNonEmptyRow_(sheet, checkCols) {
  const maxR = sheet.getLastRow();
  if (maxR === 0) return 0;
  const data = sheet.getRange(1, 1, maxR, checkCols).getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i].some(v => v !== '' && v !== null && v !== undefined)) {
      return i + 1;
    }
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
  if (parts.length === 3) {
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  }
  return new Date(str);
}

function formatDateDMY_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const d = ('0' + val.getDate()).slice(-2);
    const m = ('0' + (val.getMonth() + 1)).slice(-2);
    const y = val.getFullYear();
    return d + '.' + m + '.' + y;
  }
  return String(val).trim();
}
