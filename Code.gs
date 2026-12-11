// ============================================================
// Google Apps Script - PO Manager Backend (Fixed & Upgraded)
// ============================================================
// SETUP INSTRUCTIONS:
// 1. Go to https://script.google.com and open/create your project
// 2. Paste this entire code into Code.gs
// 3. Replace SPREADSHEET_ID below with your Sheet ID (or bind directly to a Sheet)
// 4. Run "setupSheets" once to create/verify all required sheets
// 5. Deploy > Manage deployments > Edit (or New deployment) > Web app
//    - Execute as: Me
//    - Who has access: Anyone
// ============================================================

const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE';

// Sheet names
const SHEET_PO = 'PurchaseOrders';
const SHEET_VENDORS = 'Vendors';
const SHEET_ITEMS = 'Items';
const SHEET_USERS = 'Users';
const SHEET_SETTINGS = 'Settings';
const SHEET_AUDIT = 'AuditLog';

// Cached spreadsheet reference — avoids repeated openById() calls per request
function getSS_() {
  if (!getSS_._ss) {
    if (SPREADSHEET_ID && SPREADSHEET_ID !== 'YOUR_SPREADSHEET_ID_HERE') {
      getSS_._ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    } else {
      getSS_._ss = SpreadsheetApp.getActiveSpreadsheet();
    }
  }
  return getSS_._ss;
}

function getSheet_(name) {
  return getSS_().getSheetByName(name);
}

// ============================================================
// SETUP - Run this once to create sheets with headers
// ============================================================
function setupSheets() {
  const ss = getSS_();

  // Purchase Orders sheet
  let poSheet = ss.getSheetByName(SHEET_PO);
  if (!poSheet) {
    poSheet = ss.insertSheet(SHEET_PO);
    poSheet.appendRow([
      'po_id', 'po_no', 'po_date', 'vendor_name', 'vendor_address', 'vendor_gstin',
      'client_name', 'event_name', 'event_location', 'event_date',
      'items', 'transport', 'cgst_percent', 'sgst_percent',
      'terms', 'total', 'created_at'
    ]);
    poSheet.getRange(1, 1, 1, 17).setFontWeight('bold');
    poSheet.setFrozenRows(1);
  }

  // Vendors sheet
  let vendorSheet = ss.getSheetByName(SHEET_VENDORS);
  if (!vendorSheet) {
    vendorSheet = ss.insertSheet(SHEET_VENDORS);
    vendorSheet.appendRow(['name', 'address', 'gstin']);
    vendorSheet.getRange(1, 1, 1, 3).setFontWeight('bold');
    vendorSheet.setFrozenRows(1);
  }

  // Items sheet
  let itemSheet = ss.getSheetByName(SHEET_ITEMS);
  if (!itemSheet) {
    itemSheet = ss.insertSheet(SHEET_ITEMS);
    itemSheet.appendRow(['desc', 'uom', 'rate', 'default_qty']);
    itemSheet.getRange(1, 1, 1, 4).setFontWeight('bold');
    itemSheet.setFrozenRows(1);
  }

  // Users & Settings sheets
  getUsersSheet();
  getSettingsSheet_();
  getAuditSheet_();

  try {
    SpreadsheetApp.getUi().alert('All sheets created and verified successfully!');
  } catch (e) {
    Logger.log('All sheets created and verified successfully!');
  }
}

// ============================================================
// AUDIT LOG HELPER
// ============================================================
function getAuditSheet_() {
  const ss = getSS_();
  let sheet = ss.getSheetByName(SHEET_AUDIT);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_AUDIT);
    sheet.appendRow(['timestamp', 'action', 'target', 'details']);
    sheet.getRange(1, 1, 1, 4).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function logAudit_(action, target, details) {
  try {
    const sheet = getAuditSheet_();
    sheet.appendRow([new Date(), action || '', target || '', details || '']);
  } catch (e) {
    // Non-blocking audit log
  }
}

// ============================================================
// WEB APP ENTRY POINTS
// ============================================================
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  let result;

  try {
    switch (action) {
      case 'read':
        result = readPOs();
        break;
      case 'read_vendors':
        result = readVendors();
        break;
      case 'read_items':
        result = readItems();
        break;
      case 'read_users':
        result = readUsers();
        break;
      case 'read_all':
        result = {
          pos: readPOs(),
          vendors: readVendors(),
          items: readItems(),
          settings: readSettings()
        };
        break;
      case 'next_po_number':
        result = getNextPONumber();
        break;
      case 'read_settings':
        result = readSettings();
        break;
      case 'backup_all':
        result = {
          success: true,
          exported_at: new Date().toISOString(),
          pos: readPOs(),
          vendors: readVendors(),
          items: readItems(),
          settings: readSettings()
        };
        break;
      case 'ping':
        result = { success: true, status: 'ok', timestamp: new Date().toISOString() };
        break;
      default:
        result = { success: false, error: 'Unknown action: ' + action };
    }
  } catch (err) {
    result = { success: false, error: err.message };
  }

  return jsonResponse(result);
}

function doPost(e) {
  let body;
  try {
    const raw = (e && e.postData) ? e.postData.contents : '';
    body = JSON.parse(raw);
  } catch (err) {
    return jsonResponse({ success: false, error: 'Invalid JSON: ' + err.message });
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return jsonResponse({ success: false, error: 'Server is busy, please retry in a moment.' });
  }

  try {
    const action = body.action || '';
    let result;

    switch (action) {
      // --- PO ---
      case 'create':
        result = createPO(body);
        break;
      case 'update':
        result = updatePO(body);
        break;
      case 'delete':
        result = deletePO(body);
        break;
      case 'duplicate_po':
        result = duplicatePO(body);
        break;

      // --- VENDORS ---
      case 'add_vendor':
        result = addVendor(body);
        break;
      case 'update_vendor':
        result = updateVendor(body);
        break;
      case 'delete_vendor':
        result = deleteVendor(body);
        break;
      case 'bulk_upsert_vendors':
        result = bulkUpsertVendors(body.rows || []);
        break;

      // --- ITEMS ---
      case 'add_item':
        result = addItem(body);
        break;
      case 'update_item':
        result = updateItem(body);
        break;
      case 'delete_item':
        result = deleteItem(body);
        break;
      case 'bulk_upsert_items':
        result = bulkUpsertItems(body.rows || []);
        break;

      // --- BULK POs ---
      case 'bulk_upsert_pos':
        result = bulkUpsertPOs(body.rows || []);
        break;

      // --- USERS ---
      case 'save_users':
        result = saveUsers(body.users || []);
        break;

      // --- SETTINGS ---
      case 'save_setting':
        result = saveSetting(body.key, body.value);
        break;
      case 'save_settings_bulk':
        result = saveSettingsBulk(body.settings || {});
        break;

      default:
        result = { success: false, error: 'Unknown action: ' + action };
    }

    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ success: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// AUTO PO NUMBER GENERATION — Format: PREFIX/EO/001
// ============================================================
function getNextPONumber() {
  let poPrefix = 'RE';
  let startSeq = 1;
  try {
    const settings = readSettings();
    if (settings.po_prefix && String(settings.po_prefix).trim()) {
      poPrefix = String(settings.po_prefix).trim();
    }
    if (settings.po_start_seq !== undefined && settings.po_start_seq !== '') {
      const parsed = parseInt(String(settings.po_start_seq), 10);
      if (!isNaN(parsed) && parsed >= 1) startSeq = parsed;
    }
  } catch (e) {}

  const prefix = poPrefix + '/EO/';
  const sheet = getSheet_(SHEET_PO);
  let maxSeq = 0;

  if (sheet && sheet.getLastRow() > 1) {
    const poNos = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues();
    poNos.forEach(function(row) {
      const val = String(row[0] || '').trim();
      if (val.indexOf(prefix) === 0) {
        const seqStr = val.substring(prefix.length);
        const seq = parseInt(seqStr, 10);
        if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
      }
    });
  }

  const nextNum = Math.max(maxSeq + 1, startSeq);
  const nextSeq = String(nextNum).padStart(3, '0');
  return { success: true, po_no: prefix + nextSeq, seq: nextNum };
}

// ============================================================
// PURCHASE ORDERS
// ============================================================
function normalizeItems_(rawItems) {
  let list = [];
  if (Array.isArray(rawItems)) {
    list = rawItems;
  } else if (typeof rawItems === 'string' && rawItems.trim()) {
    try {
      const parsed = JSON.parse(rawItems);
      if (Array.isArray(parsed)) list = parsed;
    } catch (e) {
      list = [];
    }
  }
  return list.map(function(it) {
    const qty = parseFloat(it && it.qty) || 0;
    const rate = parseFloat(it && it.rate) || 0;
    const lineTotal = (it && it.total !== undefined && it.total !== '')
      ? (parseFloat(it.total) || 0)
      : Math.round(qty * rate * 100) / 100;
    return {
      desc: String((it && (it.desc || it.item_desc)) || '').trim(),
      uom: String((it && it.uom) || 'NOS').trim(),
      qty: qty,
      rate: rate,
      total: lineTotal
    };
  });
}

function calcGrandTotal_(items, transport, cgstPct, sgstPct) {
  const itemTotal = (items || []).reduce(function(sum, item) {
    return sum + (parseFloat(item.total) || 0);
  }, 0);
  const subtotal = itemTotal + (parseFloat(transport) || 0);
  const cgstAmt = Math.round(subtotal * (parseFloat(cgstPct) || 0) / 100);
  const sgstAmt = Math.round(subtotal * (parseFloat(sgstPct) || 0) / 100);
  return subtotal + cgstAmt + sgstAmt;
}

function readPOs() {
  const sheet = getSheet_(SHEET_PO);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const tz = Session.getScriptTimeZone();
  const headers = rows[0];
  const data = [];

  for (let i = 1; i < rows.length; i++) {
    const obj = {};
    headers.forEach(function(h, idx) {
      let val = rows[i][idx];
      if (h === 'items') {
        if (typeof val === 'string' && val.trim().startsWith('[')) {
          try { val = JSON.parse(val); } catch (e) { val = []; }
        } else if (!Array.isArray(val)) {
          val = [];
        }
      }
      if ((h === 'po_date' || h === 'event_date' || h === 'created_at') && val instanceof Date) {
        val = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
      }
      if ((h === 'po_no' || h === 'po_id') && val !== '' && val != null) {
        val = String(val).trim();
      }
      obj[h] = val;
    });
    if (obj.po_id || obj.po_no) {
      data.push(obj);
    }
  }
  return data;
}

function createPO(body) {
  const sheet = getSheet_(SHEET_PO);
  if (!sheet) return { success: false, error: 'PurchaseOrders sheet not found' };

  let poNo = String(body.po_no || '').trim();
  if (!poNo) {
    poNo = getNextPONumber().po_no;
  }

  // Prevent duplicate po_no
  const existing = sheet.getDataRange().getValues();
  const headers = existing[0] || [];
  const poNoCol = headers.indexOf('po_no');
  for (let i = 1; i < existing.length; i++) {
    if (String(existing[i][poNoCol] || '').trim().toLowerCase() === poNo.toLowerCase()) {
      return { success: false, error: 'PO Number "' + poNo + '" already exists' };
    }
  }

  const poId = Utilities.getUuid();
  const items = normalizeItems_(body.items);
  const transport = parseFloat(body.transport) || 0;
  const cgstPct = parseFloat(body.cgst_percent) || 0;
  const sgstPct = parseFloat(body.sgst_percent) || 0;
  const grandTotal = calcGrandTotal_(items, transport, cgstPct, sgstPct);

  sheet.appendRow([
    poId,
    poNo,
    String(body.po_date || '').trim(),
    String(body.vendor_name || '').trim(),
    String(body.vendor_address || '').trim(),
    String(body.vendor_gstin || '').trim(),
    String(body.client_name || '').trim(),
    String(body.event_name || '').trim(),
    String(body.event_location || '').trim(),
    String(body.event_date || '').trim(),
    JSON.stringify(items),
    transport,
    cgstPct,
    sgstPct,
    String(body.terms || '').trim(),
    grandTotal,
    new Date()
  ]);

  logAudit_('create_po', poNo, 'Vendor: ' + (body.vendor_name || '') + ', Total: ' + grandTotal);
  return { success: true, po_id: poId, po_no: poNo, total: grandTotal };
}

function updatePO(body) {
  const sheet = getSheet_(SHEET_PO);
  if (!sheet) return { success: false, error: 'PurchaseOrders sheet not found' };

  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const poIdCol = headers.indexOf('po_id');
  const poNoCol = headers.indexOf('po_no');

  let rowIndex = -1;
  for (let i = 1; i < rows.length; i++) {
    const rowId = String(rows[i][poIdCol] || '').trim();
    const rowNo = String(rows[i][poNoCol] || '').trim();
    if (
      (body.po_id && rowId === String(body.po_id).trim()) ||
      (!body.po_id && body.po_no && rowNo === String(body.po_no).trim())
    ) {
      rowIndex = i + 1;
      break;
    }
  }

  if (rowIndex === -1) return { success: false, error: 'PO not found' };

  const newPoNo = String(body.po_no || rows[rowIndex - 1][poNoCol] || '').trim();
  for (let i = 1; i < rows.length; i++) {
    if (i === rowIndex - 1) continue;
    if (String(rows[i][poNoCol] || '').trim().toLowerCase() === newPoNo.toLowerCase()) {
      return { success: false, error: 'Another PO already uses PO Number "' + newPoNo + '"' };
    }
  }

  const items = normalizeItems_(body.items);
  const transport = parseFloat(body.transport) || 0;
  const cgstPct = parseFloat(body.cgst_percent) || 0;
  const sgstPct = parseFloat(body.sgst_percent) || 0;
  const grandTotal = calcGrandTotal_(items, transport, cgstPct, sgstPct);

  const updatedRow = [
    rows[rowIndex - 1][poIdCol],
    newPoNo,
    String(body.po_date || '').trim(),
    String(body.vendor_name || '').trim(),
    String(body.vendor_address || '').trim(),
    String(body.vendor_gstin || '').trim(),
    String(body.client_name || '').trim(),
    String(body.event_name || '').trim(),
    String(body.event_location || '').trim(),
    String(body.event_date || '').trim(),
    JSON.stringify(items),
    transport,
    cgstPct,
    sgstPct,
    String(body.terms || '').trim(),
    grandTotal,
    rows[rowIndex - 1][headers.indexOf('created_at')]
  ];

  sheet.getRange(rowIndex, 1, 1, updatedRow.length).setValues([updatedRow]);
  logAudit_('update_po', newPoNo, 'Total: ' + grandTotal);
  return { success: true, po_no: newPoNo, total: grandTotal };
}

function duplicatePO(body) {
  const sheet = getSheet_(SHEET_PO);
  if (!sheet) return { success: false, error: 'PurchaseOrders sheet not found' };

  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const poIdCol = headers.indexOf('po_id');
  const poNoCol = headers.indexOf('po_no');

  let sourceRow = null;
  for (let i = 1; i < rows.length; i++) {
    const rowId = String(rows[i][poIdCol] || '').trim();
    const rowNo = String(rows[i][poNoCol] || '').trim();
    if (
      (body.po_id && rowId === String(body.po_id).trim()) ||
      (body.po_no && rowNo === String(body.po_no).trim())
    ) {
      sourceRow = rows[i].slice();
      break;
    }
  }

  if (!sourceRow) return { success: false, error: 'Source PO not found' };

  const newPoId = Utilities.getUuid();
  const newPoNo = getNextPONumber().po_no;
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  sourceRow[poIdCol] = newPoId;
  sourceRow[poNoCol] = newPoNo;
  sourceRow[headers.indexOf('po_date')] = todayStr;
  sourceRow[headers.indexOf('created_at')] = new Date();

  sheet.appendRow(sourceRow);
  logAudit_('duplicate_po', newPoNo, 'Cloned from ' + (body.po_no || body.po_id));
  return { success: true, po_id: newPoId, po_no: newPoNo };
}

function deletePO(body) {
  const sheet = getSheet_(SHEET_PO);
  if (!sheet) return { success: false, error: 'PurchaseOrders sheet not found' };

  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const poIdCol = headers.indexOf('po_id');
  const poNoCol = headers.indexOf('po_no');

  for (let i = 1; i < rows.length; i++) {
    const rowId = String(rows[i][poIdCol] || '').trim();
    const rowNo = String(rows[i][poNoCol] || '').trim();
    if (
      (body.po_id && rowId === String(body.po_id).trim()) ||
      (body.po_no && rowNo === String(body.po_no).trim())
    ) {
      sheet.deleteRow(i + 1);
      logAudit_('delete_po', rowNo || rowId, 'Deleted PO');
      return { success: true };
    }
  }
  return { success: false, error: 'PO not found' };
}

// ============================================================
// VENDORS
// ============================================================
function readVendors() {
  const sheet = getSheet_(SHEET_VENDORS);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const data = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0] && !rows[i][1] && !rows[i][2]) continue;
    data.push({
      name: String(rows[i][0] || '').trim(),
      address: String(rows[i][1] || '').trim(),
      gstin: String(rows[i][2] || '').trim()
    });
  }
  return data;
}

function addVendor(body) {
  const sheet = getSheet_(SHEET_VENDORS);
  if (!sheet) return { success: false, error: 'Vendors sheet not found' };

  const name = String(body.name || '').trim();
  if (!name) return { success: false, error: 'Vendor name is required' };

  const address = String(body.address || '').trim();
  const gstin = String(body.gstin || '').trim().toUpperCase();

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toLowerCase() === name.toLowerCase()) {
      return { success: false, error: 'Vendor already exists' };
    }
  }

  sheet.appendRow([name, address, gstin]);
  logAudit_('add_vendor', name, gstin);
  return { success: true };
}

function deleteVendor(body) {
  const sheet = getSheet_(SHEET_VENDORS);
  if (!sheet) return { success: false, error: 'Vendors sheet not found' };

  const idx = parseInt(body.idx, 10);
  if (isNaN(idx) || idx < 0) return { success: false, error: 'Invalid index' };

  const rowToDelete = idx + 2;
  if (rowToDelete > sheet.getLastRow()) return { success: false, error: 'Index out of range' };

  const deletedName = sheet.getRange(rowToDelete, 1).getValue();
  sheet.deleteRow(rowToDelete);
  logAudit_('delete_vendor', String(deletedName || idx), 'Deleted vendor');
  return { success: true };
}

function updateVendor(body) {
  const sheet = getSheet_(SHEET_VENDORS);
  if (!sheet) return { success: false, error: 'Vendors sheet not found' };

  const idx = parseInt(body.idx, 10);
  if (isNaN(idx) || idx < 0) return { success: false, error: 'Invalid index' };

  const name = String(body.name || '').trim();
  const address = String(body.address || '').trim();
  const gstin = String(body.gstin || '').trim().toUpperCase();
  if (!name) return { success: false, error: 'Vendor name is required' };

  const rowNum = idx + 2;
  if (rowNum > sheet.getLastRow()) return { success: false, error: 'Index out of range' };

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (i === idx + 1) continue;
    if (String(rows[i][0] || '').trim().toLowerCase() === name.toLowerCase()) {
      return { success: false, error: 'Another vendor already uses this name' };
    }
  }

  sheet.getRange(rowNum, 1, 1, 3).setValues([[name, address, gstin]]);
  logAudit_('update_vendor', name, gstin);
  return { success: true };
}

function bulkUpsertVendors(rows) {
  if (!Array.isArray(rows)) return { success: false, error: 'Invalid rows payload' };
  const sheet = getSheet_(SHEET_VENDORS);
  if (!sheet) return { success: false, error: 'Vendors sheet not found' };

  const existing = readVendors();
  const indexByName = {};
  existing.forEach(function(v, i) {
    const key = String(v.name || '').trim().toLowerCase();
    if (key) indexByName[key] = i;
  });

  const merged = existing.map(function(v) { return [v.name, v.address, v.gstin]; });
  let added = 0;
  let updated = 0;
  let skipped = 0;

  rows.forEach(function(r) {
    const name = String((r && r.name) || '').trim();
    if (!name) { skipped++; return; }
    const address = String((r && r.address) || '').trim();
    const gstin = String((r && r.gstin) || '').trim().toUpperCase();
    const key = name.toLowerCase();

    if (indexByName[key] !== undefined) {
      merged[indexByName[key]] = [name, address, gstin];
      updated++;
    } else {
      indexByName[key] = merged.length;
      merged.push([name, address, gstin]);
      added++;
    }
  });

  if (merged.length > 0) {
    sheet.getRange(2, 1, merged.length, 3).setValues(merged);
  }
  logAudit_('bulk_upsert_vendors', 'Vendors', 'Added: ' + added + ', Updated: ' + updated);
  return { success: true, added: added, updated: updated, skipped: skipped };
}

// ============================================================
// ITEMS
// ============================================================
function readItems() {
  const sheet = getSheet_(SHEET_ITEMS);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const data = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0] && !rows[i][1]) continue;
    data.push({
      desc: String(rows[i][0] || '').trim(),
      uom: String(rows[i][1] || '').trim(),
      rate: parseFloat(rows[i][2]) || 0,
      default_qty: parseFloat(rows[i][3]) || 1
    });
  }
  return data;
}

function addItem(body) {
  const sheet = getSheet_(SHEET_ITEMS);
  if (!sheet) return { success: false, error: 'Items sheet not found' };

  const desc = String(body.desc || '').trim();
  const uom = String(body.uom || '').trim();
  const rate = parseFloat(body.rate) || 0;
  const default_qty = parseFloat(body.default_qty) || 1;

  if (!desc || !uom) return { success: false, error: 'Description and UOM required' };

  sheet.appendRow([desc, uom, rate, default_qty]);
  logAudit_('add_item', desc, uom + ' @ ' + rate);
  return { success: true };
}

function deleteItem(body) {
  const sheet = getSheet_(SHEET_ITEMS);
  if (!sheet) return { success: false, error: 'Items sheet not found' };

  const idx = parseInt(body.idx, 10);
  if (isNaN(idx) || idx < 0) return { success: false, error: 'Invalid index' };

  const rowToDelete = idx + 2;
  if (rowToDelete > sheet.getLastRow()) return { success: false, error: 'Index out of range' };

  const deletedDesc = sheet.getRange(rowToDelete, 1).getValue();
  sheet.deleteRow(rowToDelete);
  logAudit_('delete_item', String(deletedDesc || idx), 'Deleted item');
  return { success: true };
}

function updateItem(body) {
  const sheet = getSheet_(SHEET_ITEMS);
  if (!sheet) return { success: false, error: 'Items sheet not found' };

  const idx = parseInt(body.idx, 10);
  if (isNaN(idx) || idx < 0) return { success: false, error: 'Invalid index' };

  const desc = String(body.desc || '').trim();
  const uom = String(body.uom || '').trim();
  const rate = parseFloat(body.rate) || 0;
  const default_qty = parseFloat(body.default_qty) || 1;
  if (!desc || !uom) return { success: false, error: 'Description and UOM required' };

  const rowNum = idx + 2;
  if (rowNum > sheet.getLastRow()) return { success: false, error: 'Index out of range' };

  sheet.getRange(rowNum, 1, 1, 4).setValues([[desc, uom, rate, default_qty]]);
  logAudit_('update_item', desc, uom + ' @ ' + rate);
  return { success: true };
}

function bulkUpsertItems(rows) {
  if (!Array.isArray(rows)) return { success: false, error: 'Invalid rows payload' };
  const sheet = getSheet_(SHEET_ITEMS);
  if (!sheet) return { success: false, error: 'Items sheet not found' };

  const existing = readItems();
  const indexByKey = {};
  existing.forEach(function(it, i) {
    const key = (String(it.desc || '').trim() + '|' + String(it.uom || '').trim()).toLowerCase();
    if (key !== '|') indexByKey[key] = i;
  });

  const merged = existing.map(function(it) { return [it.desc, it.uom, it.rate, it.default_qty]; });
  let added = 0;
  let updated = 0;
  let skipped = 0;

  rows.forEach(function(r) {
    const desc = String((r && r.desc) || '').trim();
    const uom = String((r && r.uom) || '').trim() || 'NOS';
    if (!desc) { skipped++; return; }

    const rate = parseFloat((r && r.rate) || 0) || 0;
    const defaultQty = parseFloat((r && r.default_qty) || 1) || 1;
    const key = (desc + '|' + uom).toLowerCase();

    if (indexByKey[key] !== undefined) {
      merged[indexByKey[key]] = [desc, uom, rate, defaultQty];
      updated++;
    } else {
      indexByKey[key] = merged.length;
      merged.push([desc, uom, rate, defaultQty]);
      added++;
    }
  });

  if (merged.length > 0) {
    sheet.getRange(2, 1, merged.length, 4).setValues(merged);
  }
  logAudit_('bulk_upsert_items', 'Items', 'Added: ' + added + ', Updated: ' + updated);
  return { success: true, added: added, updated: updated, skipped: skipped };
}

function bulkUpsertPOs(rows) {
  if (!Array.isArray(rows)) return { success: false, error: 'Invalid rows payload' };
  const sheet = getSheet_(SHEET_PO);
  if (!sheet) return { success: false, error: 'PurchaseOrders sheet not found' };

  const existingRows = sheet.getDataRange().getValues();
  if (existingRows.length === 0) return { success: false, error: 'PO sheet is not initialized' };

  const headers = existingRows[0];
  const poNoCol = headers.indexOf('po_no');
  const poIdCol = headers.indexOf('po_id');
  const createdAtCol = headers.indexOf('created_at');

  const dataRows = existingRows.slice(1);
  const indexByPoNo = {};
  for (let i = 0; i < dataRows.length; i++) {
    const poNo = String(dataRows[i][poNoCol] || '').trim();
    if (poNo) indexByPoNo[poNo.toLowerCase()] = i;
  }

  let added = 0;
  let updated = 0;
  let skipped = 0;

  rows.forEach(function(r) {
    const poNo = String((r && r.po_no) || '').trim();
    const poDate = String((r && r.po_date) || '').trim();
    const vendorName = String((r && r.vendor_name) || '').trim();
    if (!poNo || !poDate || !vendorName) { skipped++; return; }

    const items = normalizeItems_(r.items);
    const transport = parseFloat((r && r.transport) || 0) || 0;
    const cgstPct = parseFloat((r && r.cgst_percent) || 0) || 0;
    const sgstPct = parseFloat((r && r.sgst_percent) || 0) || 0;
    const total = (r && r.total !== undefined && r.total !== null && r.total !== '')
      ? (parseFloat(r.total) || 0)
      : calcGrandTotal_(items, transport, cgstPct, sgstPct);

    const key = poNo.toLowerCase();
    const targetIdx = indexByPoNo[key];

    let poId = Utilities.getUuid();
    let createdAt = new Date();
    if (targetIdx !== undefined) {
      poId = dataRows[targetIdx][poIdCol] || poId;
      createdAt = dataRows[targetIdx][createdAtCol] || createdAt;
    }

    const out = [
      poId,
      poNo,
      poDate,
      vendorName,
      String((r && r.vendor_address) || '').trim(),
      String((r && r.vendor_gstin) || '').trim(),
      String((r && r.client_name) || '').trim(),
      String((r && r.event_name) || '').trim(),
      String((r && r.event_location) || '').trim(),
      String((r && r.event_date) || '').trim(),
      JSON.stringify(items),
      transport,
      cgstPct,
      sgstPct,
      String((r && r.terms) || '').trim(),
      total,
      createdAt
    ];

    if (targetIdx !== undefined) {
      dataRows[targetIdx] = out;
      updated++;
    } else {
      indexByPoNo[key] = dataRows.length;
      dataRows.push(out);
      added++;
    }
  });

  if (dataRows.length > 0) {
    sheet.getRange(2, 1, dataRows.length, 17).setValues(dataRows);
  }
  logAudit_('bulk_upsert_pos', 'PurchaseOrders', 'Added: ' + added + ', Updated: ' + updated);
  return { success: true, added: added, updated: updated, skipped: skipped };
}

// ============================================================
// USERS
// ============================================================
function getUsersSheet() {
  const ss = getSS_();
  let sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_USERS);
    sheet.appendRow(['username', 'password', 'role']);
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.appendRow(['ranga', 'Ranga@7677', 'admin']);
  }
  return sheet;
}

function readUsers() {
  const sheet = getUsersSheet();
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const data = [];
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) {
      data.push({
        username: String(rows[i][0]).trim(),
        password: String(rows[i][1]).trim(),
        role: String(rows[i][2]).trim() || 'viewer'
      });
    }
  }
  return data;
}

function saveUsers(users) {
  if (!Array.isArray(users)) return { success: false, error: 'Users payload must be an array' };
  const cleanUsers = users.filter(function(u) {
    return u && String(u.username || '').trim();
  });
  if (!cleanUsers.length) {
    return { success: false, error: 'At least one user account must remain' };
  }

  const sheet = getUsersSheet();
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).clearContent();
  }
  const rows = cleanUsers.map(function(u) {
    return [
      String(u.username).trim(),
      String(u.password || '').trim(),
      String(u.role || 'viewer').trim() || 'viewer'
    ];
  });
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  logAudit_('save_users', 'Users', 'Count: ' + rows.length);
  return { success: true };
}

// ============================================================
// SETTINGS (key-value store)
// ============================================================
function getSettingsSheet_() {
  const ss = getSS_();
  let sheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SETTINGS);
    sheet.appendRow(['key', 'value']);
    sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readSettings() {
  const sheet = getSettingsSheet_();
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return {};

  const obj = {};
  for (