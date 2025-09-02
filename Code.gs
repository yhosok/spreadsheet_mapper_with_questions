/**
 * Google Apps Script for transforming EC order data into shipment import format.
 *
 * High-level:
 *  - Input sheet: configurable name (SHEET_NAME_INPUT)
 *  - Column mapping sheet: defines mappings & fixed values
 *  - Unified SKU mapping sheet (SHEET_NAME_SKU): multi-condition rules with ReturnID column
 *  - Output sheet recreated every run
 *  - Dynamic 質問N / 回答N pairing
 *  - Product columns can be auto-added or token-controlled via ColumnMapping
 */

// === Configurable Sheet Names ===
var SHEET_NAME_INPUT = 'InputData';
var SHEET_NAME_OUTPUT = 'OutputData';
var SHEET_NAME_COLUMN_MAPPING = 'ColumnMapping';
var SHEET_NAME_SKU = 'SKU_Mapping'; // Unified SKU rule sheet (with ReturnID column)

// === ColumnMapping Header Titles (row 1) ===
var CM_HEADER_INPUT = 'InputColumnName';
var CM_HEADER_OUTPUT = 'OutputColumnName';
var CM_HEADER_FIXED = 'FixedValue';

// === SKU Mapping Header Candidates ===
// Mandatory logical columns & their canonical names
var SKU_HEADER_RETURN_ID_CANDIDATES = ['ReturnID', 'リターンID'];
var SKU_HEADER_SKU = 'SKU';
var SKU_HEADER_PRODUCT_NAME_CANDIDATES = ['ProductName', '商品名'];
var SKU_HEADER_QUANTITY_CANDIDATES = ['Quantity', '数量'];

// === Input sheet ReturnID header candidates ===
var INPUT_RETURN_ID_HEADER_CANDIDATES = ['リターンID', 'ReturnID', 'リターンId'];

/**
 * Product related mapping tokens & default headers
 * Users can define rows in ColumnMapping where InputColumnName is one of the tokens:
 *   $SKU, $ProductName, $Quantity
 * and set desired OutputColumnName to control header name & order.
 * If none of these tokens are present, fallback headers 商品コード/商品名/数量 are appended.
 */
var PRODUCT_TOKENS = {
  '$SKU': function(p){ return p && p.sku; },
  '$ProductName': function(p){ return p && p.productName; },
  '$Quantity': function(p){ return p && p.quantity; }
};
var DEFAULT_PRODUCT_COLUMNS = ['商品コード', '商品名', '数量'];

/** Menu setup */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('データ変換')
    .addItem('データ変換実行', 'runTransformation')
    .addToUi();
}

/** Entry point */
function runTransformation() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var inputSheet = ss.getSheetByName(SHEET_NAME_INPUT);
  if (!inputSheet) {
    logError('Input sheet "' + SHEET_NAME_INPUT + '" が存在しません。');
    return;
  }
  var mappingSheet = ss.getSheetByName(SHEET_NAME_COLUMN_MAPPING);
  if (!mappingSheet) {
    logError('Mapping sheet "' + SHEET_NAME_COLUMN_MAPPING + '" が存在しません。');
    return;
  }

  // 1. Read mapping definitions
  var columnMappings = readColumnMapping_(mappingSheet); // array of objects
  if (columnMappings.length === 0) {
    logError('ColumnMapping シートに有効な設定がありません。');
    return;
  }

  // Early header read for validation
  var inputHeader = inputSheet.getRange(1,1,1,inputSheet.getLastColumn()).getValues()[0].map(function(h){return h.toString();});
  detectMisconfiguredProductColumns_(columnMappings, inputHeader);

    // 2. Build SKU mappings from all SKU_* sheets
  var skuMappings = buildSkuMappings_(ss); // { returnId: [ {conditions:[{q,a}...], sku, productName, quantity} ] }

  // 3. Prepare output sheet & header (place next to InputData)
  var outputSheet = prepareOutputSheet_(ss, columnMappings, inputSheet);

  // 4. Transform input rows
  transformRows_(inputSheet, outputSheet, columnMappings, skuMappings);

  logInfo('変換完了: 出力行数=' + (outputSheet.getLastRow() - 1));
}

/**
 * Reads ColumnMapping sheet.
 * Returns array of { input: string|null, output: string, fixed: string|null }
 * Skips rows where output is empty.
 */
function readColumnMapping_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  var results = [];
  values.forEach(function(row, idx) {
    var input = (row[0] || '').toString().trim();
    var output = (row[1] || '').toString().trim();
    var fixed = (row[2] || '').toString();
    if (!output) return; // skip invalid
    if (!input && !fixed) return; // Need either input or fixed value (unless later extended)
    results.push({ input: input || null, output: output, fixed: fixed || null });
  });
  return results;
}

/**
 * Builds SKU mapping rules scanning all SKU_* sheets.
 * New generalized structure allows multi-condition matching:
 *   { [returnId]: [ { conditions:[{q, a}, ...], sku, productName, quantity } ] }
 * Backward compatibility: legacy 5-column format (Question|Answer|SKU|ProductName|Quantity)
 * maps to a single-condition rule.
 */
function buildSkuMappings_(ss) {
  var sh = ss.getSheetByName(SHEET_NAME_SKU);
  var result = {};
  if (!sh) {
    logWarn('SKU マッピングシート "' + SHEET_NAME_SKU + '" が存在しません。SKU 解決は行われません。');
    return result;
  }
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 5) {
    logWarn('SKU マッピングシートに有効なデータ行がありません。');
    return result;
  }
  var header = sh.getRange(1,1,1,lastCol).getValues()[0].map(function(h){ return (h||'').toString().trim(); });
  // Locate required indices
  var returnIdIdx = findHeaderIndex_(header, SKU_HEADER_RETURN_ID_CANDIDATES);
  if (returnIdIdx === -1) {
    logWarn('SKU マッピングシート: ReturnID 列が見つかりません。');
    return result;
  }
  var skuIdx = header.findIndex(function(h){ return equalsIgnoreCase_(h, SKU_HEADER_SKU); });
  if (skuIdx === -1) {
    logWarn('SKU マッピングシート: SKU 列が見つかりません。');
    return result;
  }
  var productNameIdx = findHeaderIndex_(header, SKU_HEADER_PRODUCT_NAME_CANDIDATES);
  var quantityIdx = findHeaderIndex_(header, SKU_HEADER_QUANTITY_CANDIDATES);

  // Condition columns: all indices < skuIdx excluding returnIdIdx, paired sequentially
  var conditionCols = [];
  for (var i=0;i<skuIdx;i++) {
    if (i === returnIdIdx) continue;
    conditionCols.push(i);
  }
  var conditionPairs = [];
  for (var c=0;c<conditionCols.length;c+=2) {
    var qCol = conditionCols[c];
    var aCol = conditionCols[c+1];
    if (typeof aCol === 'undefined') break; // incomplete
    conditionPairs.push({qCol:qCol, aCol:aCol});
  }

  var body = sh.getRange(2,1,lastRow-1,lastCol).getValues();
  body.forEach(function(r){
    var returnId = toStringSafe_(r[returnIdIdx]);
    if (!returnId) return;
    var sku = toStringSafe_(r[skuIdx]);
    if (!sku) return;
    var productName = productNameIdx !== -1 ? toStringSafe_(r[productNameIdx]) : '';
    var qtyRaw = quantityIdx !== -1 ? r[quantityIdx] : '';
    var quantity = 1;
    if (!(qtyRaw === '' || qtyRaw === null || typeof qtyRaw === 'undefined')) quantity = Number(qtyRaw) || 1;
    var conditions = [];
    conditionPairs.forEach(function(p){
      var q = normalizeQA_(toStringSafe_(r[p.qCol]));
      var a = normalizeQA_(toStringSafe_(r[p.aCol]));
      if (q && a) conditions.push({q:q, a:a});
    });
    if (conditions.length === 0) return;
    if (!result[returnId]) result[returnId] = [];
    result[returnId].push({ conditions: conditions, sku: sku, productName: productName, quantity: quantity });
  });
  return result;
}

/**
 * Creates (or recreates) OutputData sheet and writes header.
 */
function prepareOutputSheet_(ss, columnMappings, inputSheet) {
  var existing = ss.getSheetByName(SHEET_NAME_OUTPUT);
  if (existing) ss.deleteSheet(existing);
  var sheet = ss.insertSheet(SHEET_NAME_OUTPUT); // create then reposition
  var header = columnMappings.map(function(m) { return m.output; });
  // Detect if any product tokens were defined by user
  var hasProductToken = columnMappings.some(function(m){ return isProductToken_(m.input); });
  if (!hasProductToken) {
    DEFAULT_PRODUCT_COLUMNS.forEach(function(h){ header.push(h); });
  }
  sheet.getRange(1, 1, 1, header.length).setValues([header]);
  if (inputSheet) {
    // Spreadsheet object has no getSheetIndex(); use Sheet.getIndex()
    var afterIndex = inputSheet.getIndex() + 1; // 1-based position
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(afterIndex);
    inputSheet.activate();
  }
  return sheet;
}

/** Main row transformation */
function transformRows_(inputSheet, outputSheet, columnMappings, skuMappings) {
  var lastRow = inputSheet.getLastRow();
  var lastCol = inputSheet.getLastColumn();
  if (lastRow < 2) {
    logInfo('InputData にデータ行がありません。');
    return;
  }
  var header = inputSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return h.toString(); });
  var data = inputSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  // Index map for quick lookup
  var headerIndex = {};
  header.forEach(function(h, i){ headerIndex[h] = i; });

  // Identify dynamic question/answer pairs numbers
  var qaPairs = []; // [{qColIndex, aColIndex, questionHeader, answerHeader}]
  header.forEach(function(h, idx){
    var m = h.match(/^質問(\d+)$/);
    if (m) {
      var num = m[1];
      var answerHeader = '回答' + num;
      if (headerIndex.hasOwnProperty(answerHeader)) {
        qaPairs.push({ qColIndex: idx, aColIndex: headerIndex[answerHeader], questionHeader: h, answerHeader: answerHeader });
      }
    }
  });

  if (qaPairs.length === 0) {
    logInfo('質問/回答 ペアがヘッダーに見つかりません。');
  }

  // Determine index of ReturnID column
  var returnIdColIndex = -1;
  for (var i=0;i<INPUT_RETURN_ID_HEADER_CANDIDATES.length;i++) {
    var cand = INPUT_RETURN_ID_HEADER_CANDIDATES[i];
    if (headerIndex.hasOwnProperty(cand)) { returnIdColIndex = headerIndex[cand]; break; }
  }
  if (returnIdColIndex === -1) {
    logError('リターンID を示す列が見つかりません。ヘッダー名: ' + JSON.stringify(header));
    return;
  }

  var outputRows = [];

  data.forEach(function(row, rowIdx){
    var returnId = (row[returnIdColIndex] || '').toString().trim();
    if (!returnId) {
      logWarn('Row ' + (rowIdx+2) + ': リターンID が空です。スキップします。');
      return;
    }

      // Step A: Base common data according to column mappings (exclude product tokens for now)
      var base = {}; // { outputColName: value }
      columnMappings.forEach(function(m){
        if (isProductToken_(m.input)) return; // defer until product row emission
        if (m.input) {
          // Guard: prevent 質問N/回答N from overwriting reserved product output columns
          if (/^(質問|回答)\d+$/.test(m.input) && isReservedProductOutput_(m.output)) {
            logWarn('Row ' + (rowIdx+2) + ': 質問/回答列 "' + m.input + '" を予約済み商品出力列 "' + m.output + '" へはマッピングしません (無視しました)。');
            return;
          }
          if (headerIndex.hasOwnProperty(m.input)) {
            base[m.output] = toStringSafe_(row[headerIndex[m.input]]);
          } else {
            if (m.input.charAt(0) === '$') {
              // Should not happen because product tokens handled above
              base[m.output] = '';
            } else {
              base[m.output] = '';
              logWarn('Row ' + (rowIdx+2) + ': 入力列 "' + m.input + '" が見つかりません。');
            }
          }
        } else if (m.fixed !== null) {
          base[m.output] = m.fixed;
        } else {
          base[m.output] = '';
        }
      });

    // Step B: Collect product info
    var productEntries = [];
    if (!skuMappings[returnId]) {
      logWarn('Row ' + (rowIdx+2) + ': SKU シート (SKU_' + returnId + ') が存在しないか空です。');
    } else {
      // Build map of question->answer from this row (normalized)
      var qaMap = {};
      qaPairs.forEach(function(pair){
        var qRaw = toStringSafe_(row[pair.qColIndex]);
        var aRaw = toStringSafe_(row[pair.aColIndex]);
        if (!qRaw && !aRaw) return;
        if (!qRaw || !aRaw) {
          logWarn('Row ' + (rowIdx+2) + ': 質問/回答 どちらかが空です -> ' + pair.questionHeader + '/' + pair.answerHeader);
          return;
        }
        qaMap[normalizeQA_(qRaw)] = normalizeQA_(aRaw);
      });
      var rules = skuMappings[returnId];
      rules.forEach(function(rule){
        var allMatch = rule.conditions.every(function(cond){
          return qaMap.hasOwnProperty(cond.q) && qaMap[cond.q] === cond.a;
        });
        if (allMatch) productEntries.push({ sku: rule.sku, productName: rule.productName, quantity: rule.quantity });
      });
    }

    // Step C: Emit output rows (one per product)
    if (productEntries.length === 0) return; // no products matched -> skip

    productEntries.forEach(function(p){
      var line = [];
      var hasProductToken = columnMappings.some(function(m){ return isProductToken_(m.input); });
      if (hasProductToken) {
        // Use columnMappings order; evaluate tokens dynamically
        columnMappings.forEach(function(m){
          if (isProductToken_(m.input)) {
            line.push(getProductTokenValue_(m.input, p));
          } else {
            line.push(base[m.output] || '');
          }
        });
      } else {
        // Legacy path: all mapping columns first, then default product columns
        columnMappings.forEach(function(m){ line.push(base[m.output] || ''); });
        line.push(p.sku);
        line.push(p.productName);
        line.push(p.quantity);
      }
      outputRows.push(line);
    });
  });

  if (outputRows.length > 0) {
    outputSheet.getRange(outputSheet.getLastRow() + 1, 1, outputRows.length, outputRows[0].length).setValues(outputRows);
  }
}

/** Safe string conversion */
function toStringSafe_(v) {
  if (v === null || typeof v === 'undefined') return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return v.toString().trim();
}

/** Logging helpers (can be replaced with better aggregation if needed) */
function logInfo(msg){ Logger.log('[INFO] ' + msg); }
function logWarn(msg){ Logger.log('[WARN] ' + msg); }
function logError(msg){ Logger.log('[ERROR] ' + msg); }

/** Normalize question/answer text: trim, remove surrounding quotes, normalize spaces */
function normalizeQA_(s){
  if (!s) return '';
  var t = s.trim();
  // Remove leading/trailing quote characters (single, double, Japanese quotes)
  t = t.replace(/^["'\u2018\u2019\u300C\u300E]+/, '').replace(/["'\u2018\u2019\u300D\u300F]+$/, '');
  // Normalize full-width spaces to half-width and trim again
  t = t.replace(/\u3000/g, ' ').trim();
  return t;
}

/** Warn if ColumnMapping maps a 質問N / 回答N 列 directly to product output columns */
function detectMisconfiguredProductColumns_(columnMappings, inputHeader){
  var productOutputNames = new Set(DEFAULT_PRODUCT_COLUMNS.concat(columnMappings.filter(function(m){return isProductToken_(m.input);}).map(function(m){return m.output;})));
  var questionHeaders = new Set();
  inputHeader.forEach(function(h){ if (/^質問\d+$/.test(h)) questionHeaders.add(h); });
  columnMappings.forEach(function(m){
    if (!m.input) return;
    if (questionHeaders.has(m.input) && productOutputNames.has(m.output)) {
      logWarn('ColumnMapping: 質問列 "' + m.input + '" を商品列 "' + m.output + '" に直接マッピングしています。SKU ルールによる決定が推奨。');
    }
  });
}

/** Returns true if name is a recognized product token */
function isProductToken_(name){
  return !!(name && PRODUCT_TOKENS.hasOwnProperty(name));
}

/** Retrieve value for product token */
function getProductTokenValue_(token, product){
  var fn = PRODUCT_TOKENS[token];
  if (!fn) return '';
  var v = fn(product);
  return (v === null || typeof v === 'undefined') ? '' : v;
}

/** Check if output column name is reserved product output */
function isReservedProductOutput_(name){
  if (!name) return false;
  if (DEFAULT_PRODUCT_COLUMNS.indexOf(name) !== -1) return true;
  // Also consider any ColumnMapping-defined product token outputs (handled at runtime by presence of product tokens)
  return false;
}

// === Utility: header index helpers ===
function findHeaderIndex_(headerArr, candidates) {
  for (var i=0;i<headerArr.length;i++) {
    for (var j=0;j<candidates.length;j++) {
      if (equalsIgnoreCase_(headerArr[i], candidates[j])) return i;
    }
  }
  return -1;
}
function equalsIgnoreCase_(a,b){ return a && b && a.toString().toLowerCase() === b.toString().toLowerCase(); }

/**
 * (Optional) Debug function to inspect current SKU mapping structure in logs.
 */
function debugPrintSkuMappings() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var skuMappings = buildSkuMappings_(ss);
  Logger.log(JSON.stringify(skuMappings, null, 2));
}
