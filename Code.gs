// ═══════════════════════════════════════════════════════════
// המזווה שלנו — Google Apps Script Backend
// גרסה 1.0 | מחבר את האפליקציה ל-Google Sheets
// ═══════════════════════════════════════════════════════════

const SHEET_ID = '1xE4NJ8x2xcthYiY83WqCG3lL34dQI8lO7NlRXzvaELE';

const SHEETS = {
  inventory: 'מלאי',
  shopping:  'קניות',
  history:   'היסטוריה',
  log:       'יומן'
};

// ── Headers for each sheet ──
const HEADERS = {
  inventory: ['id','name','qty','minQty','unit','category','price','pricePaid','emoji','lastUpdated'],
  shopping:  ['id','inventoryId','name','emoji','qty','unit','price','checked','addedBy','addedByType','addedAt'],
  history:   ['id','date','month','store','items','amount','savedAmount'],
  log:       ['timestamp','action','itemName','member','details']
};

// ═══════════════════════════════════════════════════════════
// INIT — create sheets and headers if they don't exist
// ═══════════════════════════════════════════════════════════
function initSheets() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  Object.entries(SHEETS).forEach(([key, name]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    // Set headers if row 1 is empty
    if (sheet.getLastRow() === 0 || sheet.getRange(1,1).getValue() === '') {
      const headers = HEADERS[key];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#2d6a4f')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  });
}

// ═══════════════════════════════════════════════════════════
// HTTP ENTRY POINT
// ═══════════════════════════════════════════════════════════
function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  // CORS headers
  const output = ContentService.createTextOutput();
  output.setMimeType(ContentService.MimeType.JSON);

  try {
    initSheets();

    const params = e.parameter || {};
    const action = params.action || (e.postData ? JSON.parse(e.postData.contents).action : null);

    let body = {};
    if (e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }

    let result;
    switch (action) {
      case 'getAll':      result = getAll();                    break;
      case 'saveAll':     result = saveAll(body);               break;
      case 'updateItem':  result = updateItem(body);            break;
      case 'addShopItem': result = addShopItem(body);           break;
      case 'syncLog':     result = appendLog(body);             break;
      default:            result = { error: 'Unknown action' };
    }

    output.setContent(JSON.stringify({ ok: true, ...result }));
  } catch(err) {
    output.setContent(JSON.stringify({ ok: false, error: err.message }));
  }

  return output;
}

// ═══════════════════════════════════════════════════════════
// GET ALL — returns entire state
// ═══════════════════════════════════════════════════════════
function getAll() {
  const ss = SpreadsheetApp.openById(SHEET_ID);

  const inventory = sheetToObjects(ss.getSheetByName(SHEETS.inventory));
  const shopping  = sheetToObjects(ss.getSheetByName(SHEETS.shopping));
  const history   = sheetToObjects(ss.getSheetByName(SHEETS.history));

  // Parse numeric fields
  inventory.forEach(i => {
    i.qty      = parseFloat(i.qty)      || 0;
    i.minQty   = parseFloat(i.minQty)   || 1;
    i.price    = parseFloat(i.price)    || 0;
    i.pricePaid= parseFloat(i.pricePaid)|| 0;
  });
  shopping.forEach(i => {
    i.qty     = parseFloat(i.qty)  || 1;
    i.price   = parseFloat(i.price)|| 0;
    i.checked = i.checked === 'true' || i.checked === true;
  });
  history.forEach(h => {
    h.amount      = parseFloat(h.amount)      || 0;
    h.savedAmount = parseFloat(h.savedAmount) || 0;
    h.items       = parseInt(h.items)         || 0;
  });

  return { inventory, shopping, history };
}

// ═══════════════════════════════════════════════════════════
// SAVE ALL — full state sync (called on every save)
// ═══════════════════════════════════════════════════════════
function saveAll(body) {
  const ss = SpreadsheetApp.openById(SHEET_ID);

  if (Array.isArray(body.inventory)) {
    objectsToSheet(ss.getSheetByName(SHEETS.inventory), body.inventory, HEADERS.inventory);
  }
  if (Array.isArray(body.shopping)) {
    objectsToSheet(ss.getSheetByName(SHEETS.shopping), body.shopping, HEADERS.shopping);
  }
  if (Array.isArray(body.history)) {
    objectsToSheet(ss.getSheetByName(SHEETS.history), body.history, HEADERS.history);
  }

  // Log the sync
  appendLog({ action: 'saveAll', member: body.member || 'unknown', details: `מלאי: ${(body.inventory||[]).length}, קניות: ${(body.shopping||[]).length}` });

  return { saved: true, timestamp: new Date().toISOString() };
}

// ═══════════════════════════════════════════════════════════
// UPDATE SINGLE ITEM — quick qty update without full sync
// ═══════════════════════════════════════════════════════════
function updateItem(body) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.inventory);
  const data  = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('id');
  const qtyCol= headers.indexOf('qty');

  for (let r = 1; r < data.length; r++) {
    if (data[r][idCol] === body.id) {
      sheet.getRange(r + 1, qtyCol + 1).setValue(body.qty);
      appendLog({ action: 'updateQty', itemName: body.name, member: body.member || 'unknown', details: `כמות: ${body.qty}` });
      return { updated: true };
    }
  }
  return { updated: false, error: 'Item not found' };
}

// ═══════════════════════════════════════════════════════════
// ADD SHOPPING ITEM
// ═══════════════════════════════════════════════════════════
function addShopItem(body) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.shopping);
  const row   = HEADERS.shopping.map(h => body[h] !== undefined ? body[h] : '');
  sheet.appendRow(row);
  appendLog({ action: 'addToCart', itemName: body.name, member: body.addedBy || 'unknown', details: `כמות: ${body.qty}` });
  return { added: true };
}

// ═══════════════════════════════════════════════════════════
// LOG
// ═══════════════════════════════════════════════════════════
function appendLog(body) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEETS.log);
  sheet.appendRow([
    new Date().toLocaleString('he-IL'),
    body.action   || '',
    body.itemName || '',
    body.member   || '',
    body.details  || ''
  ]);
  return { logged: true };
}

// ═══════════════════════════════════════════════════════════
// HELPERS
// ═══════════════════════════════════════════════════════════
function sheetToObjects(sheet) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0].map(h => String(h));
  return data.slice(1)
    .filter(row => row[0] !== '' && row[0] !== null)
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i] !== undefined ? String(row[i]) : ''; });
      return obj;
    });
}

function objectsToSheet(sheet, objects, headers) {
  if (!sheet || !objects) return;
  // Clear existing data (keep header)
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
  }
  if (objects.length === 0) return;
  // Write new data
  const rows = objects.map(obj => headers.map(h => obj[h] !== undefined ? obj[h] : ''));
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}
