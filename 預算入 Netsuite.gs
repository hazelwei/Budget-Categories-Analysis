const NETSUITE_CONTROL_SPREADSHEET_ID = '1lvnZTHLTh8eA4f7VoVwSj2bZ-y8tOYDw-KYmylJvZP0';
const NETSUITE_TARGET_SPREADSHEET_ID = '1pBqUM8Lg8GHKnm0vaEcOk5CLCT52Dx9isM54kqvJkzE';

const NETSUITE_TARGET_SHEET_NAME = '1_營收費用匯總表';

const EXPENSE_MAPPING_SHEET_NAME = '部門人事費用 Mapping 表';
const REVENUE_MAPPING_SHEET_NAME = '事業營收 Mapping 表';
const MAPPING_TARGET_ID_COLUMN = '目的地 Spreadsheet ID';

const EXPENSE_SOURCE_SHEET_BASE_NAME = '3.1_部門預算匯總_Netsuite會科';
const REVENUE_SOURCE_SHEET_BASE_NAME = '2_部門營收匯總_Netsuite會科';

function runRevenueAndExpenseSummary() {
  consolidateCombinedSummary_();
}

function consolidateCombinedSummary_() {
  const expenseRows = collectAlignedRows_({
    mappingSheetName: EXPENSE_MAPPING_SHEET_NAME,
    sourceSheetBaseName: EXPENSE_SOURCE_SHEET_BASE_NAME
  });
  const revenueRows = collectAlignedRows_({
    mappingSheetName: REVENUE_MAPPING_SHEET_NAME,
    sourceSheetBaseName: REVENUE_SOURCE_SHEET_BASE_NAME
  });

  const targetSpreadsheet = SpreadsheetApp.openById(NETSUITE_TARGET_SPREADSHEET_ID);
  const targetSheet = targetSpreadsheet.getSheetByName(NETSUITE_TARGET_SHEET_NAME);
  if (!targetSheet) {
    throw new Error(`找不到目標分頁：${NETSUITE_TARGET_SHEET_NAME}`);
  }

  const targetHeader = readTargetHeader_(targetSheet);
  const combinedRows = [];
  combinedRows.push(...expenseRows.rows);
  combinedRows.push(...revenueRows.rows);

  writeAlignedRowsToTarget_(targetSheet, targetHeader.length, combinedRows);
}

function collectAlignedRows_(options) {
  const mappingDataset = loadMappingDataset_(options.mappingSheetName);
  const sourceIds = extractDestinationIds_(mappingDataset);
  Logger.log('Mapping 分頁：%s', options.mappingSheetName);
  Logger.log('來源 Spreadsheet ID 數量：%s', sourceIds.length);
  Logger.log('來源 Spreadsheet ID 清單：%s', sourceIds.join(','));
  if (!sourceIds.length) {
    throw new Error(`Mapping 分頁缺少 ${MAPPING_TARGET_ID_COLUMN}`);
  }

  const targetSpreadsheet = SpreadsheetApp.openById(NETSUITE_TARGET_SPREADSHEET_ID);
  const targetSheet = targetSpreadsheet.getSheetByName(NETSUITE_TARGET_SHEET_NAME);
  if (!targetSheet) {
    throw new Error(`找不到目標分頁：${NETSUITE_TARGET_SHEET_NAME}`);
  }

  const targetHeader = readTargetHeader_(targetSheet);
  const targetHeaderMap = buildHeaderMap_(targetHeader);
  const aggregatedRows = [];

  sourceIds.forEach(spreadsheetId => {
    let sourceSheet = null;
    try {
      sourceSheet = findSheetByBaseName_(spreadsheetId, options.sourceSheetBaseName);
    } catch (error) {
      Logger.log('找不到來源分頁：%s（ID：%s）', options.sourceSheetBaseName, spreadsheetId);
      return;
    }

    const dataset = readSheetDataset_(sourceSheet);
    Logger.log('來源 ID：%s，分頁：%s，資料列數：%s', spreadsheetId, sourceSheet.getName(), dataset.rows.length);
    if (!dataset.header.length || !dataset.rows.length) return;

    const alignedRows = alignRowsToTargetHeader_(
      dataset.header,
      dataset.rows,
      targetHeaderMap,
      targetHeader.length
    );
    const nonEmptyRows = alignedRows.filter(row => !isRowEmpty_(row));
    Logger.log('來源 ID：%s，對齊後列數：%s', spreadsheetId, alignedRows.length);
    Logger.log('來源 ID：%s，過濾空白列後列數：%s', spreadsheetId, nonEmptyRows.length);
    if (nonEmptyRows.length) aggregatedRows.push(...nonEmptyRows);
  });

  return { rows: aggregatedRows };
}

function loadMappingDataset_(sheetName) {
  const controlSpreadsheet = SpreadsheetApp.openById(NETSUITE_CONTROL_SPREADSHEET_ID);
  const mappingSheet = controlSpreadsheet.getSheetByName(sheetName);
  if (!mappingSheet) {
    throw new Error(`找不到 Mapping 分頁：${sheetName}`);
  }

  const dataset = readSheetDataset_(mappingSheet);
  if (!dataset.header.length) {
    throw new Error(`Mapping 分頁缺少標題列：${sheetName}`);
  }
  return dataset;
}

function extractDestinationIds_(dataset) {
  const headerMap = buildHeaderMap_(dataset.header);
  const idIndex = headerMap[normalizeString_(MAPPING_TARGET_ID_COLUMN)];
  if (idIndex === undefined) return [];

  const ids = new Set();
  dataset.rows.forEach(row => {
    const spreadsheetId = normalizeString_(row[idIndex]);
    if (spreadsheetId) ids.add(spreadsheetId);
  });
  return Array.from(ids);
}

function findSheetByBaseName_(spreadsheetId, baseName) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const exactSheet = ss.getSheetByName(baseName);
  if (exactSheet) return exactSheet;

  const normalizedBase = normalizeString_(baseName);
  const matched = ss.getSheets().find(sheet => {
    const name = normalizeString_(sheet.getName());
    return name.slice(0, normalizedBase.length) === normalizedBase;
  });

  if (!matched) {
    throw new Error(`找不到來源分頁：${baseName}（試算表 ID：${spreadsheetId}）`);
  }
  return matched;
}

function readTargetHeader_(sheet) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) {
    throw new Error(`目標分頁缺少標題列：${sheet.getName()}`);
  }
  const header = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  if (!header.length) {
    throw new Error(`目標分頁缺少標題列：${sheet.getName()}`);
  }
  return header;
}

function alignRowsToTargetHeader_(sourceHeader, rows, targetHeaderMap, targetLength) {
  const sourceIndexMap = buildHeaderMap_(sourceHeader);
  const mappings = [];

  Object.keys(targetHeaderMap).forEach(key => {
    if (!Object.prototype.hasOwnProperty.call(sourceIndexMap, key)) return;
    mappings.push({
      targetIndex: targetHeaderMap[key],
      sourceIndex: sourceIndexMap[key]
    });
  });

  if (!mappings.length) return [];

  return rows.map(row => {
    const aligned = new Array(targetLength).fill('');
    mappings.forEach(({ targetIndex, sourceIndex }) => {
      aligned[targetIndex] = row[sourceIndex];
    });
    return aligned;
  });
}

function isRowEmpty_(row) {
  if (!row || !row.length) return true;
  return row.every(cell => {
    if (cell === null || cell === undefined) return true;
    if (typeof cell === 'string') return cell.trim() === '';
    return String(cell).trim() === '';
  });
}

function writeAlignedRowsToTarget_(sheet, headerLength, rows) {
  const requiredRows = rows.length + 1;
  ensureCapacity_(sheet, requiredRows, headerLength);

  if (sheet.getMaxRows() > 1) {
    const clearRange = sheet.getRange(2, 1, sheet.getMaxRows() - 1, headerLength);
    clearRange.clearDataValidations();
    clearRange.clearContent();
  }

  if (!rows.length) return;
  sheet.getRange(2, 1, rows.length, headerLength).setValues(rows);
}

function readSheetDataset_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) return { header: [], rows: [] };

  const header = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const rows = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues()
    : [];

  return { header, rows };
}

function ensureCapacity_(sheet, requiredRows, requiredColumns) {
  const currentMaxRows = sheet.getMaxRows();
  if (currentMaxRows < requiredRows) {
    sheet.insertRowsAfter(currentMaxRows, requiredRows - currentMaxRows);
  }

  const currentMaxColumns = sheet.getMaxColumns();
  if (currentMaxColumns < requiredColumns) {
    sheet.insertColumnsAfter(currentMaxColumns, requiredColumns - currentMaxColumns);
  }
}

function normalizeString_(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value.trim();
  return String(value).trim();
}

function buildHeaderMap_(header) {
  const map = Object.create(null);
  if (!Array.isArray(header)) return map;

  header.forEach((name, index) => {
    const key = normalizeString_(name);
    if (!key) return;
    if (!Object.prototype.hasOwnProperty.call(map, key)) {
      map[key] = index;
    }
  });

  return map;
}
