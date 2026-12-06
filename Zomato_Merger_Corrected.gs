/* CORRECTED ZOMATO HISTORICAL DATA MERGER - code.gs
 *
 * CORRECTIONS APPLIED:
 * 1. Fixed chart positioning in createDashboard() — charts now placed below data tables, no overlap
 * 2. Dynamic number-format ranges in createDashboard() (replaced hardcoded row 100)
 * 3. Installed onEdit trigger for external spreadsheets in createAnalysisSheet()
 * 4. Added try-catch error handling in onEdit()
 * 5. Skip number formatting when zero data rows in mergeFiles()
 * 6. Added Refresh Analysis KPIs menu item as manual fallback
 * 7. Added installAnalysisTrigger_() and cleanupAnalysisTriggers_() helpers
 * 8. Renamed readCsvFile -> readCsvData_ (now takes file object, avoids redundant DriveApp call)
 */


/* =====================================================
   1. CUSTOM MENU
   ===================================================== */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Zomato Merger')
    .addItem('Open Merger', 'showMerger')
    .addSeparator()
    .addItem('Create Data Quality Report', 'createDataQualityReport')
    .addItem('Create Dashboard', 'createDashboard')
    .addItem('Create Year-wise Analysis', 'createYearWiseAnalysis')
    .addItem('Create Analysis Sheet', 'createAnalysisSheet')
    .addItem('Create Restaurant Analysis', 'createRestaurantAnalysis')
    .addSeparator()
    .addItem('Refresh Analysis KPIs', 'updateAnalysisKPIs_')
    .addToUi();
}


/* =====================================================
   2. OPEN MERGER SIDEBAR
   ===================================================== */

function showMerger() {
  const html = HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Zomato Historical Data Merger');
  SpreadsheetApp.getUi().showSidebar(html);
}


/* =====================================================
   3. EXTRACT GOOGLE DRIVE FOLDER ID
   ===================================================== */

function extractFolderId(input) {
  if (!input) {
    throw new Error('Please enter a Google Drive folder link.');
  }
  input = String(input).trim();
  if (/^[a-zA-Z0-9_-]{20,}$/.test(input)) {
    return input;
  }
  let match = input.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (match) {
    return match[1];
  }
  match = input.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) {
    return match[1];
  }
  throw new Error('Unable to extract the Google Drive folder ID.');
}


/* =====================================================
   4. EXTRACT SPREADSHEET ID
   ===================================================== */

function extractSpreadsheetId(input) {
  if (!input) {
    throw new Error('Please enter a spreadsheet link.');
  }
  input = String(input).trim();
  if (/^[a-zA-Z0-9_-]{20,}$/.test(input)) {
    return input;
  }
  let match = input.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (match) {
    return match[1];
  }
  match = input.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) {
    return match[1];
  }
  throw new Error('Unable to extract the spreadsheet ID.');
}


/* =====================================================
   5. LIST FILES FROM GOOGLE DRIVE FOLDER
   ===================================================== */

function listFiles(folderInput) {
  const folderId = extractFolderId(folderInput);
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFiles();
  const output = [];
  while (files.hasNext()) {
    const file = files.next();
    const mimeType = file.getMimeType();
    const supported =
      mimeType === MimeType.CSV ||
      mimeType === MimeType.MICROSOFT_EXCEL ||
      mimeType === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
      mimeType === 'application/vnd.ms-excel' ||
      mimeType === MimeType.GOOGLE_SHEETS;
    if (!supported) {
      continue;
    }
    output.push({
      id: file.getId(),
      name: file.getName(),
      mimeType: mimeType,
      size: file.getSize(),
      lastUpdated: file.getLastUpdated().toISOString(),
      url: file.getUrl()
    });
  }
  output.sort(function(a, b) {
    return new Date(b.lastUpdated) - new Date(a.lastUpdated);
  });
  return output;
}


/* =====================================================
   6. GET FILE HEADERS
   ===================================================== */

function getFileHeaders(fileId) {
  const file = DriveApp.getFileById(fileId);
  const mimeType = file.getMimeType();
  if (mimeType === MimeType.CSV || file.getName().toLowerCase().endsWith('.csv')) {
    return readCsvHeaders_(file);
  }
  if (mimeType === MimeType.GOOGLE_SHEETS) {
    const spreadsheet = SpreadsheetApp.openById(fileId);
    const sheet = spreadsheet.getSheets()[0];
    const lastColumn = sheet.getLastColumn();
    if (lastColumn === 0) {
      return [];
    }
    return sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  }
  return getExcelHeaders(fileId);
}


/* =====================================================
   7. GET HEADERS FOR MULTIPLE FILES
   ===================================================== */

function getAllFileHeaders(fileIds) {
  if (!Array.isArray(fileIds)) {
    throw new Error('fileIds must be an array.');
  }
  const output = {};
  fileIds.forEach(function(fileId) {
    try {
      output[fileId] = getFileHeaders(fileId);
    } catch (error) {
      output[fileId] = { error: error.message };
    }
  });
  return output;
}


/* =====================================================
   8. READ CSV HEADERS
   ===================================================== */

function readCsvHeaders_(file) {
  const text = file.getBlob().getDataAsString('UTF-8');
  if (!text.trim()) {
    return [];
  }
  const rows = Utilities.parseCsv(text);
  if (!rows || rows.length === 0) {
    return [];
  }
  return rows[0];
}


/* =====================================================
   9. READ CSV DATA — FIX: takes file object directly
   ===================================================== */

function readCsvData_(file) {
  const text = file.getBlob().getDataAsString('UTF-8');
  if (!text.trim()) {
    return [];
  }
  return Utilities.parseCsv(text);
}


/* =====================================================
   10. GET EXCEL HEADERS
   ===================================================== */

function getExcelHeaders(fileId) {
  let convertedFileId = null;
  try {
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    const resource = {
      name: '__TEMP_ZOMATO_EXCEL_CONVERSION__',
      mimeType: 'application/vnd.google-apps.spreadsheet'
    };
    const converted = Drive.Files.create(resource, blob, { fields: 'id,name' });
    convertedFileId = converted.id;
    const spreadsheet = SpreadsheetApp.openById(convertedFileId);
    const sheet = spreadsheet.getSheets()[0];
    const lastColumn = sheet.getLastColumn();
    if (lastColumn === 0) {
      return [];
    }
    return sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  } catch (error) {
    throw new Error(
      'Unable to convert Excel file. Please make sure Google Drive API is enabled. Details: ' + error.message
    );
  } finally {
    if (convertedFileId) {
      try {
        Drive.Files.remove(convertedFileId);
      } catch (cleanupError) {
        console.log('Temporary conversion cleanup failed: ' + cleanupError.message);
      }
    }
  }
}


/* =====================================================
   11. READ FILE DATA — FIX: uses readCsvData_ with file object
   ===================================================== */

function readFileData(fileId) {
  const file = DriveApp.getFileById(fileId);
  const mimeType = file.getMimeType();
  if (mimeType === MimeType.CSV || file.getName().toLowerCase().endsWith('.csv')) {
    return readCsvData_(file);
  }
  if (mimeType === MimeType.GOOGLE_SHEETS) {
    const spreadsheet = SpreadsheetApp.openById(fileId);
    const sheet = spreadsheet.getSheets()[0];
    if (sheet.getLastRow() === 0) {
      return [];
    }
    return sheet.getDataRange().getValues();
  }
  return readExcelData(fileId);
}


/* =====================================================
   12. READ EXCEL DATA
   ===================================================== */

function readExcelData(fileId) {
  let convertedFileId = null;
  try {
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    const resource = {
      name: '__TEMP_ZOMATO_EXCEL_CONVERSION__',
      mimeType: 'application/vnd.google-apps.spreadsheet'
    };
    const converted = Drive.Files.create(resource, blob, { fields: 'id,name' });
    convertedFileId = converted.id;
    const spreadsheet = SpreadsheetApp.openById(convertedFileId);
    const sheet = spreadsheet.getSheets()[0];
    if (sheet.getLastRow() === 0) {
      return [];
    }
    return sheet.getDataRange().getValues();
  } catch (error) {
    throw new Error(
      'Unable to read Excel file. Please make sure Google Drive API is enabled. Details: ' + error.message
    );
  } finally {
    if (convertedFileId) {
      try {
        Drive.Files.remove(convertedFileId);
      } catch (cleanupError) {
        console.log('Temporary Excel file cleanup failed: ' + cleanupError.message);
      }
    }
  }
}


/* =====================================================
   13. NORMALIZE HEADER
   ===================================================== */

function normalizeHeader(header) {
  if (header === null || header === undefined) {
    return '';
  }
  return String(header).trim().replace(/\s+/g, ' ').toLowerCase();
}


/* =====================================================
   14. CLEAN HEADERS
   ===================================================== */

function cleanHeaders(headers) {
  return headers.map(function(header) {
    return String(header || '').trim();
  });
}


/* =====================================================
   15. BUILD HEADER MAP
   ===================================================== */

function buildHeaderMap(headers) {
  const map = {};
  headers.forEach(function(header, index) {
    const normalized = normalizeHeader(header);
    if (normalized) {
      if (map[normalized] === undefined) {
        map[normalized] = index;
      }
    }
  });
  return map;
}


/* =====================================================
   16. VALIDATE SOURCE FILES
   ===================================================== */

function validateSourceFiles(config) {
  if (!config || !Array.isArray(config.fileIds)) {
    throw new Error('No source files were selected.');
  }
  if (!config.selectedColumns || !Array.isArray(config.selectedColumns) || config.selectedColumns.length === 0) {
    throw new Error('Please select at least one column.');
  }
  const results = [];
  config.fileIds.forEach(function(fileId) {
    const file = DriveApp.getFileById(fileId);
    const result = {
      fileId: fileId,
      fileName: file.getName(),
      errors: [],
      warnings: [],
      duplicates: [],
      foundColumns: [],
      missingColumns: [],
      rowCount: 0,
      columnCount: 0,
      ready: true
    };
    try {
      const data = readFileData(fileId);
      if (!data || data.length === 0) {
        result.errors.push('The file is empty.');
        result.ready = false;
      } else {
        const headers = cleanHeaders(data[0] || []);
        result.columnCount = headers.length;
        result.rowCount = Math.max(0, data.length - 1);
        const normalizedSeen = {};
        headers.forEach(function(header) {
          const normalized = normalizeHeader(header);
          if (!normalized) {
            return;
          }
          if (normalizedSeen[normalized]) {
            result.duplicates.push({ header: header });
          } else {
            normalizedSeen[normalized] = true;
          }
        });
        if (result.duplicates.length > 0) {
          result.errors.push(
            'Duplicate column header found: ' +
            result.duplicates.map(function(item) { return item.header; }).join(', ')
          );
          result.ready = false;
        }
        const headerMap = buildHeaderMap(headers);
        config.selectedColumns.forEach(function(column) {
          const normalized = normalizeHeader(column);
          if (headerMap[normalized] !== undefined) {
            result.foundColumns.push(column);
          } else {
            result.missingColumns.push(column);
          }
        });
        if (result.missingColumns.length > 0) {
          result.warnings.push(
            'Missing ' + result.missingColumns.length + ' selected column(s). Blank values will be used for them.'
          );
        }
      }
    } catch (error) {
      result.errors.push(error.message);
      result.ready = false;
    }
    results.push(result);
  });
  const blockingErrors = results.filter(function(result) { return !result.ready; }).length;
  return { valid: blockingErrors === 0, results: results };
}


/* =====================================================
   17. VALIDATE DESTINATION
   ===================================================== */

function validateDestination(config) {
  if (!config || !config.destinationType) {
    throw new Error('Destination type is required.');
  }
  if (config.destinationType === 'NEW') {
    if (!config.newSpreadsheetName || !String(config.newSpreadsheetName).trim()) {
      throw new Error('Please enter a new spreadsheet name.');
    }
    if (!config.newTabName || !String(config.newTabName).trim()) {
      throw new Error('Please enter a destination tab name.');
    }
    return { valid: true };
  }
  if (config.destinationType === 'EXISTING') {
    if (!config.destinationSpreadsheet) {
      throw new Error('Please select an existing spreadsheet.');
    }
    if (!config.destinationTab || !String(config.destinationTab).trim()) {
      throw new Error('Please select a destination tab.');
    }
    return { valid: true };
  }
  throw new Error('Invalid destination type.');
}


/* =====================================================
   18. GET DESTINATION TABS
   ===================================================== */

function getDestinationTabs(spreadsheetInput) {
  const spreadsheetId = extractSpreadsheetId(spreadsheetInput);
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  return spreadsheet.getSheets().map(function(sheet) { return sheet.getName(); });
}


/* =====================================================
   19. MERGE FILES — FIX: skip number formatting when 0 data rows
   ===================================================== */

function mergeFiles(config) {
  if (!config) {
    throw new Error('Merge configuration is missing.');
  }
  validateSourceFiles(config);
  validateDestination(config);

  if (!config.fileIds || config.fileIds.length === 0) {
    throw new Error('No source files selected.');
  }
  if (!config.selectedColumns || config.selectedColumns.length === 0) {
    throw new Error('No columns selected.');
  }

  let destinationSpreadsheet;
  let destinationSheet;

  if (config.destinationType === 'NEW') {
    destinationSpreadsheet = SpreadsheetApp.create(String(config.newSpreadsheetName).trim());
    destinationSheet = destinationSpreadsheet.getSheets()[0];
    destinationSheet.setName(String(config.newTabName).trim());
  } else {
    const spreadsheetId = extractSpreadsheetId(config.destinationSpreadsheet);
    destinationSpreadsheet = SpreadsheetApp.openById(spreadsheetId);
    destinationSheet = destinationSpreadsheet.getSheetByName(config.destinationTab);
    if (!destinationSheet) {
      throw new Error('Destination tab not found: ' + config.destinationTab);
    }
  }

  destinationSheet.clear();
  destinationSheet.clearFormats();
  destinationSheet.clearConditionalFormatRules();

  const outputHeaders = config.selectedColumns.slice();
  outputHeaders.push('Source File');

  const outputRows = [];
  const fileSummaries = [];

  config.fileIds.forEach(function(fileId) {
    const file = DriveApp.getFileById(fileId);
    const fileName = file.getName();
    const data = readFileData(fileId);
    if (!data || data.length === 0) {
      fileSummaries.push({ fileName: fileName, rowsProcessed: 0, status: 'Empty' });
      return;
    }
    const headers = cleanHeaders(data[0]);
    const headerMap = buildHeaderMap(headers);
    let rowsProcessed = 0;
    for (let r = 1; r < data.length; r++) {
      const sourceRow = data[r];
      if (isEmptyRow(sourceRow)) {
        continue;
      }
      const outputRow = config.selectedColumns.map(function(column) {
        const normalized = normalizeHeader(column);
        const sourceIndex = headerMap[normalized];
        if (sourceIndex === undefined) {
          return '';
        }
        return sourceRow[sourceIndex];
      });
      outputRow.push(fileName);
      outputRows.push(outputRow);
      rowsProcessed++;
    }
    fileSummaries.push({ fileName: fileName, rowsProcessed: rowsProcessed, status: 'Processed' });
  });

  const allRows = [outputHeaders].concat(outputRows);

  if (allRows.length > 0) {
    destinationSheet.getRange(1, 1, allRows.length, outputHeaders.length).setValues(allRows);
  }

  destinationSheet
    .getRange(1, 1, 1, outputHeaders.length)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  destinationSheet.setFrozenRows(1);

  if (destinationSheet.getFilter()) {
    destinationSheet.getFilter().remove();
  }
  if (allRows.length > 1) {
    destinationSheet.getRange(1, 1, allRows.length, outputHeaders.length).createFilter();
  }

  // FIX: only apply number formats when there are actual data rows
  if (outputRows.length > 0) {
    var dateColumn = getHeaderIndex_(outputHeaders, 'Order Placed at');
    if (dateColumn !== -1) {
      destinationSheet.getRange(2, dateColumn + 1, outputRows.length, 1).setNumberFormat('dd-mmm-yyyy hh:mm');
    }
    var totalColumn = getHeaderIndex_(outputHeaders, 'Total');
    if (totalColumn !== -1) {
      destinationSheet.getRange(2, totalColumn + 1, outputRows.length, 1).setNumberFormat('#,##0.00');
    }
    var subtotalColumn = getHeaderIndex_(outputHeaders, 'Bill Subtotal');
    if (subtotalColumn !== -1) {
      destinationSheet.getRange(2, subtotalColumn + 1, outputRows.length, 1).setNumberFormat('#,##0.00');
    }
  }

  destinationSheet.autoResizeColumns(1, outputHeaders.length);

  return {
    success: true,
    destinationSpreadsheetId: destinationSpreadsheet.getId(),
    destinationSpreadsheetUrl: destinationSpreadsheet.getUrl(),
    destinationSpreadsheetName: destinationSpreadsheet.getName(),
    destinationTab: destinationSheet.getName(),
    filesProcessed: fileSummaries.filter(function(item) { return item.status === 'Processed'; }).length,
    rowsMerged: outputRows.length,
    columnsMerged: outputHeaders.length,
    sourceTrackingEnabled: true,
    sourceTrackingColumn: 'Source File',
    fileSummaries: fileSummaries
  };
}


/* =====================================================
   20. EMPTY ROW CHECK
   ===================================================== */

function isEmptyRow(row) {
  if (!row || row.length === 0) {
    return true;
  }
  return row.every(function(value) {
    return value === '' || value === null || value === undefined;
  });
}


/* =====================================================
   21. GET MERGED DATA SHEET
   ===================================================== */

function getMergedDataSheetFromPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Merged Data Spreadsheet',
    'Paste the Google Spreadsheet URL or ID containing the Merged Data sheet:',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) {
    return null;
  }
  const input = response.getResponseText().trim();
  if (!input) {
    ui.alert('Please provide a spreadsheet URL or ID.');
    return null;
  }
  try {
    const spreadsheetId = extractSpreadsheetId(input);
    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    const sheet = spreadsheet.getSheetByName('Merged Data');
    if (!sheet) {
      ui.alert('The spreadsheet does not contain a tab named "Merged Data".');
      return null;
    }
    return { spreadsheet: spreadsheet, sheet: sheet };
  } catch (error) {
    ui.alert('Unable to open spreadsheet:\n\n' + error.message);
    return null;
  }
}


/* =====================================================
   22. GET HEADER INDEX
   ===================================================== */

function getHeaderIndex_(headers, headerName) {
  const target = normalizeHeader(headerName);
  for (let i = 0; i < headers.length; i++) {
    if (normalizeHeader(headers[i]) === target) {
      return i;
    }
  }
  return -1;
}


/* =====================================================
   23. CONVERT NUMBER
   ===================================================== */

function toNumber_(value) {
  if (value === null || value === undefined || value === '') {
    return NaN;
  }
  if (typeof value === 'number') {
    return value;
  }
  const cleaned = String(value).replace(/,/g, '').replace(/[\u20b9$\u20ac\u00a3]/g, '').trim();
  return Number(cleaned);
}


/* =====================================================
   24. CONVERT DATE
   ===================================================== */

function toDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return value;
  }
  if (value === null || value === undefined || value === '') {
    return null;
  }
  const date = new Date(value);
  if (isNaN(date.getTime())) {
    return null;
  }
  return date;
}


/* =====================================================
   25. DATA QUALITY REPORT
   ===================================================== */

function createDataQualityReport() {
  const merged = getMergedDataSheetFromPrompt_();
  if (!merged) { return; }
  const spreadsheet = merged.spreadsheet;
  const sheet = merged.sheet;
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert('Data Quality Report', 'The Merged Data sheet does not contain enough data.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  const headers = data[0];
  const report = recreateSheet_(spreadsheet, 'Data Quality Report');
  report.setHiddenGridlines(true);
  report.getRange('A1:H1').merge().setValue('ZOMATO DATA QUALITY REPORT').setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  report.getRange('A3:H3').setValues([['Column','Total Rows','Non-Empty','Empty','Empty %','Unique Values','Duplicate Values','Data Type']]).setFontWeight('bold');
  const totalRows = data.length - 1;
  const reportRows = [];
  headers.forEach(function(header, colIndex) {
    const values = data.slice(1).map(function(row) { return row[colIndex]; });
    var nonEmpty = 0, empty = 0;
    var unique = {};
    var numberCount = 0, dateCount = 0, textCount = 0;
    values.forEach(function(value) {
      if (value === '' || value === null || value === undefined) { empty++; return; }
      nonEmpty++;
      var key = String(value);
      unique[key] = true;
      if (value instanceof Date) { dateCount++; }
      else if (typeof value === 'number') { numberCount++; }
      else { textCount++; }
    });
    var uniqueCount = Object.keys(unique).length;
    var duplicateCount = Math.max(0, nonEmpty - uniqueCount);
    var type = 'Text';
    if (dateCount > numberCount && dateCount > textCount) { type = 'Date'; }
    else if (numberCount > textCount) { type = 'Number'; }
    var emptyPercentage = totalRows > 0 ? empty / totalRows : 0;
    reportRows.push([header, totalRows, nonEmpty, empty, emptyPercentage, uniqueCount, duplicateCount, type]);
  });
  if (reportRows.length > 0) {
    report.getRange(4, 1, reportRows.length, 8).setValues(reportRows);
  }
  report.getRange(4, 5, Math.max(1, reportRows.length), 1).setNumberFormat('0.00%');
  report.autoResizeColumns(1, 8);
  report.setFrozenRows(3);
  SpreadsheetApp.getUi().alert('Data Quality Report', 'The Data Quality Report has been created successfully.', SpreadsheetApp.getUi().ButtonSet.OK);
}


/* =====================================================
   26. MANAGEMENT DASHBOARD — FIX: charts below data, dynamic formats
   ===================================================== */

function createDashboard() {
  const mergedSpreadsheet = getMergedDataSheetFromPrompt_();
  if (!mergedSpreadsheet) { return; }
  const mergedSheet = mergedSpreadsheet.sheet;
  const sourceSpreadsheet = mergedSpreadsheet.spreadsheet;
  const data = mergedSheet.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert('Dashboard', 'The Merged Data sheet does not contain enough data.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  const headers = data[0];
  var idx = {};
  headers.forEach(function(header, i) { idx[normalizeHeader(header)] = i; });
  var requiredColumns = ['Order ID','Order Placed at','Order Status','City','Total','Rating','Restaurant ID','Source File'];
  var missing = requiredColumns.filter(function(header) { return idx[normalizeHeader(header)] === undefined; });
  if (missing.length > 0) {
    SpreadsheetApp.getUi().alert('Dashboard', 'The following required columns are missing:\n\n' + missing.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  var orderIdCol = idx[normalizeHeader('Order ID')];
  var dateCol = idx[normalizeHeader('Order Placed at')];
  var statusCol = idx[normalizeHeader('Order Status')];
  var cityCol = idx[normalizeHeader('City')];
  var totalCol = idx[normalizeHeader('Total')];
  var ratingCol = idx[normalizeHeader('Rating')];
  var restaurantCol = idx[normalizeHeader('Restaurant ID')];
  var sourceCol = idx[normalizeHeader('Source File')];

  var totalOrders = 0, totalRevenue = 0, ratingSum = 0, ratingCount = 0;
  var yearStats = {}, statusStats = {}, cityStats = {}, restaurantStats = {}, sourceStats = {};

  data.slice(1).forEach(function(row) {
    var orderId = row[orderIdCol];
    if (orderId === '' || orderId === null || orderId === undefined) { return; }
    totalOrders++;
    var total = toNumber_(row[totalCol]);
    if (!isNaN(total)) { totalRevenue += total; }
    var rating = toNumber_(row[ratingCol]);
    if (!isNaN(rating) && rating > 0) { ratingSum += rating; ratingCount++; }
    var date = toDate_(row[dateCol]);
    var year = date ? String(date.getFullYear()) : 'Unknown';
    if (!yearStats[year]) { yearStats[year] = { orders: 0, revenue: 0 }; }
    yearStats[year].orders++;
    if (!isNaN(total)) { yearStats[year].revenue += total; }
    var status = String(row[statusCol] || 'Unknown').trim() || 'Unknown';
    if (!statusStats[status]) { statusStats[status] = 0; }
    statusStats[status]++;
    var city = String(row[cityCol] || 'Unknown').trim() || 'Unknown';
    if (!cityStats[city]) { cityStats[city] = { orders: 0, revenue: 0 }; }
    cityStats[city].orders++;
    if (!isNaN(total)) { cityStats[city].revenue += total; }
    var restaurant = String(row[restaurantCol] || 'Unknown').trim() || 'Unknown';
    if (!restaurantStats[restaurant]) { restaurantStats[restaurant] = { orders: 0, revenue: 0 }; }
    restaurantStats[restaurant].orders++;
    if (!isNaN(total)) { restaurantStats[restaurant].revenue += total; }
    var source = String(row[sourceCol] || 'Unknown').trim() || 'Unknown';
    if (!sourceStats[source]) { sourceStats[source] = 0; }
    sourceStats[source]++;
  });

  var averageOrderValue = totalOrders > 0 ? totalRevenue / totalOrders : 0;
  var averageRating = ratingCount > 0 ? ratingSum / ratingCount : 0;
  var cancelledRejected = 0;
  Object.keys(statusStats).forEach(function(status) {
    var normalized = status.toLowerCase();
    if (normalized.includes('cancel') || normalized.includes('reject')) {
      cancelledRejected += statusStats[status];
    }
  });
  var cancellationRate = totalOrders > 0 ? cancelledRejected / totalOrders : 0;

  var dashboard = recreateSheet_(sourceSpreadsheet, 'Dashboard');
  dashboard.setHiddenGridlines(true);
  dashboard.getRange('A1:H1').merge().setValue('ZOMATO HISTORICAL DATA MANAGEMENT DASHBOARD').setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  dashboard.setRowHeight(1, 38);
  dashboard.getRange('A2:H2').merge().setValue('Historical performance overview generated from the merged Zomato dataset').setHorizontalAlignment('center').setFontStyle('italic');

  // KPIs
  dashboard.getRange('A4:B4').merge().setValue('TOTAL ORDERS').setFontWeight('bold').setHorizontalAlignment('center');
  dashboard.getRange('A5:B6').merge().setValue(totalOrders).setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('#,##0');
  dashboard.getRange('C4:D4').merge().setValue('TOTAL REVENUE').setFontWeight('bold').setHorizontalAlignment('center');
  dashboard.getRange('C5:D6').merge().setValue(totalRevenue).setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('#,##0.00');
  dashboard.getRange('E4:F4').merge().setValue('AVERAGE ORDER VALUE').setFontWeight('bold').setHorizontalAlignment('center');
  dashboard.getRange('E5:F6').merge().setValue(averageOrderValue).setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('#,##0.00');
  dashboard.getRange('G4:H4').merge().setValue('AVERAGE RATING').setFontWeight('bold').setHorizontalAlignment('center');
  dashboard.getRange('G5:H6').merge().setValue(averageRating).setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('0.00');
  dashboard.getRange('A8:B8').merge().setValue('CANCELLATION / REJECTION RATE').setFontWeight('bold').setHorizontalAlignment('center');
  dashboard.getRange('A9:B10').merge().setValue(cancellationRate).setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setNumberFormat('0.00%');

  // TABLES (row 13+)
  dashboard.getRange('A13:C13').setValues([['Year','Orders','Revenue']]).setFontWeight('bold');
  var years = Object.keys(yearStats).sort(function(a, b) {
    if (a === 'Unknown') { return 1; }
    if (b === 'Unknown') { return -1; }
    return Number(a) - Number(b);
  });
  var yearRows = years.map(function(year) { return [year, yearStats[year].orders, yearStats[year].revenue]; });
  if (yearRows.length > 0) { dashboard.getRange(14, 1, yearRows.length, 3).setValues(yearRows); }

  dashboard.getRange('E13:F13').setValues([['Order Status','Orders']]).setFontWeight('bold');
  var statusRows = Object.keys(statusStats).sort().map(function(status) { return [status, statusStats[status]]; });
  if (statusRows.length > 0) { dashboard.getRange(14, 5, statusRows.length, 2).setValues(statusRows); }

  dashboard.getRange('H13:J13').setValues([['City','Orders','Revenue']]).setFontWeight('bold');
  var cityRows = Object.keys(cityStats).sort(function(a, b) { return cityStats[b].revenue - cityStats[a].revenue; }).map(function(city) { return [city, cityStats[city].orders, cityStats[city].revenue]; });
  if (cityRows.length > 0) { dashboard.getRange(14, 8, cityRows.length, 3).setValues(cityRows); }

  dashboard.getRange('L13:N13').setValues([['Restaurant ID','Orders','Revenue']]).setFontWeight('bold');
  var restaurantRows = Object.keys(restaurantStats).sort(function(a, b) { return restaurantStats[b].revenue - restaurantStats[a].revenue; }).slice(0, 10).map(function(restaurant) { return [restaurant, restaurantStats[restaurant].orders, restaurantStats[restaurant].revenue]; });
  if (restaurantRows.length > 0) { dashboard.getRange(14, 12, restaurantRows.length, 3).setValues(restaurantRows); }

  dashboard.getRange('P13:Q13').setValues([['Source File','Orders']]).setFontWeight('bold');
  var sourceRows = Object.keys(sourceStats).sort().map(function(source) { return [source, sourceStats[source]]; });
  if (sourceRows.length > 0) { dashboard.getRange(14, 16, sourceRows.length, 2).setValues(sourceRows); }

  // FIX: dynamic number-format ranges (was hardcoded to row 100)
  var maxDataRows = Math.max(yearRows.length, statusRows.length, cityRows.length, restaurantRows.length, sourceRows.length);
  if (maxDataRows > 0) {
    dashboard.getRange(14, 3, maxDataRows, 1).setNumberFormat('#,##0.00');
    dashboard.getRange(14, 10, maxDataRows, 1).setNumberFormat('#,##0.00');
    dashboard.getRange(14, 14, maxDataRows, 1).setNumberFormat('#,##0.00');
  }

  // Remove old charts
  dashboard.getCharts().forEach(function(chart) { dashboard.removeChart(chart); });

  // FIX: position charts BELOW all data tables (was overlapping at row 12)
  var chartStartRow = 13 + maxDataRows + 2;
  var chartRow = chartStartRow;
  var rowSpacing = 17;

  if (yearRows.length > 0) {
    var chart1 = dashboard.newChart().setChartType(Charts.ChartType.COLUMN)
      .addRange(dashboard.getRange(13, 1, yearRows.length + 1, 2))
      .setPosition(chartRow, 1, 0, 0)
      .setOption('title', 'Orders by Year').setOption('legend', { position: 'none' })
      .setOption('height', 300).setOption('width', 500).build();
    dashboard.insertChart(chart1);
  }
  if (yearRows.length > 0) {
    var chart2 = dashboard.newChart().setChartType(Charts.ChartType.COLUMN)
      .addRange(dashboard.getRange(13, 1, yearRows.length + 1, 1))
      .addRange(dashboard.getRange(13, 3, yearRows.length + 1, 1))
      .setPosition(chartRow, 8, 0, 0)
      .setOption('title', 'Revenue by Year').setOption('legend', { position: 'none' })
      .setOption('height', 300).setOption('width', 500).build();
    dashboard.insertChart(chart2);
  }
  chartRow += rowSpacing;

  if (statusRows.length > 0) {
    var chart3 = dashboard.newChart().setChartType(Charts.ChartType.PIE)
      .addRange(dashboard.getRange(13, 5, statusRows.length + 1, 2))
      .setPosition(chartRow, 1, 0, 0)
      .setOption('title', 'Orders by Order Status')
      .setOption('height', 300).setOption('width', 500).build();
    dashboard.insertChart(chart3);
  }
  if (cityRows.length > 0) {
    var cityChartRows = Math.min(cityRows.length + 1, 11);
    var chart4 = dashboard.newChart().setChartType(Charts.ChartType.BAR)
      .addRange(dashboard.getRange(13, 8, cityChartRows, 3))
      .setPosition(chartRow, 8, 0, 0)
      .setOption('title', 'Revenue by City')
      .setOption('height', 300).setOption('width', 500).build();
    dashboard.insertChart(chart4);
  }
  chartRow += rowSpacing;

  if (restaurantRows.length > 0) {
    var chart5 = dashboard.newChart().setChartType(Charts.ChartType.BAR)
      .addRange(dashboard.getRange(13, 12, restaurantRows.length + 1, 3))
      .setPosition(chartRow, 1, 0, 0)
      .setOption('title', 'Top 10 Restaurants by Revenue')
      .setOption('height', 350).setOption('width', 500).build();
    dashboard.insertChart(chart5);
  }
  if (sourceRows.length > 0) {
    var chart6 = dashboard.newChart().setChartType(Charts.ChartType.COLUMN)
      .addRange(dashboard.getRange(13, 16, sourceRows.length + 1, 2))
      .setPosition(chartRow, 8, 0, 0)
      .setOption('title', 'Orders by Source File').setOption('legend', { position: 'none' })
      .setOption('height', 350).setOption('width', 500).build();
    dashboard.insertChart(chart6);
  }

  dashboard.setFrozenRows(2);
  dashboard.setColumnWidths(1, 17, 120);
  dashboard.setColumnWidth(16, 220);

  SpreadsheetApp.getUi().alert('Dashboard Created', 'The Management Dashboard has been created successfully.', SpreadsheetApp.getUi().ButtonSet.OK);
}


/* =====================================================
   27. YEAR-WISE ANALYSIS
   ===================================================== */

function createYearWiseAnalysis() {
  const merged = getMergedDataSheetFromPrompt_();
  if (!merged) { return; }
  const spreadsheet = merged.spreadsheet;
  const sheet = merged.sheet;
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert('Year-wise Analysis', 'The Merged Data sheet does not contain enough data.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  const headers = data[0];
  var dateIndex = getHeaderIndex_(headers, 'Order Placed at');
  var totalIndex = getHeaderIndex_(headers, 'Total');
  var statusIndex = getHeaderIndex_(headers, 'Order Status');
  if (dateIndex === -1 || totalIndex === -1) {
    SpreadsheetApp.getUi().alert('Year-wise Analysis', 'Required columns are missing.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  var stats = {};
  data.slice(1).forEach(function(row) {
    var date = toDate_(row[dateIndex]);
    if (!date) { return; }
    var year = date.getFullYear();
    if (!stats[year]) { stats[year] = { orders: 0, revenue: 0, ratings: 0, ratingCount: 0, cancelled: 0 }; }
    stats[year].orders++;
    var total = toNumber_(row[totalIndex]);
    if (!isNaN(total)) { stats[year].revenue += total; }
    if (statusIndex !== -1) {
      var status = String(row[statusIndex] || '').toLowerCase();
      if (status.includes('cancel') || status.includes('reject')) { stats[year].cancelled++; }
    }
  });
  var years = Object.keys(stats).sort(function(a, b) { return Number(a) - Number(b); });
  var output = years.map(function(year) {
    var item = stats[year];
    var aov = item.orders > 0 ? item.revenue / item.orders : 0;
    var cancellationRate = item.orders > 0 ? item.cancelled / item.orders : 0;
    return [Number(year), item.orders, item.revenue, aov, item.cancelled, cancellationRate];
  });
  var resultSheet = recreateSheet_(spreadsheet, 'Year-wise Analysis');
  resultSheet.setHiddenGridlines(true);
  resultSheet.getRange('A1:F1').merge().setValue('ZOMATO YEAR-WISE ANALYSIS').setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  resultSheet.getRange('A3:F3').setValues([['Year','Orders','Revenue','Average Order Value','Cancelled / Rejected','Cancellation / Rejection Rate']]).setFontWeight('bold');
  if (output.length > 0) { resultSheet.getRange(4, 1, output.length, 6).setValues(output); }
  resultSheet.getRange(4, 3, Math.max(1, output.length), 2).setNumberFormat('#,##0.00');
  resultSheet.getRange(4, 6, Math.max(1, output.length), 1).setNumberFormat('0.00%');
  resultSheet.autoResizeColumns(1, 6);
  resultSheet.setFrozenRows(3);
  SpreadsheetApp.getUi().alert('Year-wise Analysis', 'Year-wise Analysis has been created successfully.', SpreadsheetApp.getUi().ButtonSet.OK);
}


/* =====================================================
   28. INTERACTIVE ANALYSIS — FIX: install onEdit trigger for external spreadsheets
   ===================================================== */

function createAnalysisSheet() {
  const merged = getMergedDataSheetFromPrompt_();
  if (!merged) { return; }
  const spreadsheet = merged.spreadsheet;
  const sheet = merged.sheet;
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert('Analysis', 'The Merged Data sheet does not contain enough data.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  const headers = data[0];
  var dateIndex = getHeaderIndex_(headers, 'Order Placed at');
  var cityIndex = getHeaderIndex_(headers, 'City');
  var statusIndex = getHeaderIndex_(headers, 'Order Status');
  var sourceIndex = getHeaderIndex_(headers, 'Source File');
  if (dateIndex === -1 || cityIndex === -1 || statusIndex === -1 || sourceIndex === -1) {
    SpreadsheetApp.getUi().alert('Analysis', 'One or more required columns are missing from Merged Data.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  var years = {}, cities = {}, statuses = {}, sources = {};
  data.slice(1).forEach(function(row) {
    var date = toDate_(row[dateIndex]);
    if (date) { years[date.getFullYear()] = true; }
    var city = String(row[cityIndex] || '').trim();
    if (city) { cities[city] = true; }
    var status = String(row[statusIndex] || '').trim();
    if (status) { statuses[status] = true; }
    var source = String(row[sourceIndex] || '').trim();
    if (source) { sources[source] = true; }
  });

  var analysis = recreateSheet_(spreadsheet, 'Analysis');
  analysis.setHiddenGridlines(true);
  analysis.getRange('A1:H1').merge().setValue('ZOMATO INTERACTIVE ANALYSIS').setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  analysis.getRange('A3:H3').merge().setValue('Use the filters below to update the performance KPIs.').setHorizontalAlignment('center');

  analysis.getRange('A5').setValue('Year');
  analysis.getRange('C5').setValue('City');
  analysis.getRange('E5').setValue('Order Status');
  analysis.getRange('G5').setValue('Source File');
  analysis.getRange('A6').setValue('All');
  analysis.getRange('C6').setValue('All');
  analysis.getRange('E6').setValue('All');
  analysis.getRange('G6').setValue('All');

  var yearValues = ['All'].concat(Object.keys(years).sort(function(a, b) { return Number(a) - Number(b); }));
  var cityValues = ['All'].concat(Object.keys(cities).sort());
  var statusValues = ['All'].concat(Object.keys(statuses).sort());
  var sourceValues = ['All'].concat(Object.keys(sources).sort());

  analysis.getRange(1, 10, 1, 2).setValues([[spreadsheet.getId(), sheet.getSheetId()]]).setFontColor('#ffffff');
  analysis.hideColumns(10, 2);

  analysis.getRange('A6').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(yearValues, true).setAllowInvalid(false).build());
  analysis.getRange('C6').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(cityValues, true).setAllowInvalid(false).build());
  analysis.getRange('E6').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(statusValues, true).setAllowInvalid(false).build());
  analysis.getRange('G6').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(sourceValues, true).setAllowInvalid(false).build());

  analysis.getRange('A8:H8').merge().setValue('FILTERED PERFORMANCE').setFontWeight('bold').setHorizontalAlignment('center');
  analysis.getRange('A10').setValue('Total Orders').setFontWeight('bold');
  analysis.getRange('C10').setValue('Total Revenue').setFontWeight('bold');
  analysis.getRange('E10').setValue('Average Order Value').setFontWeight('bold');
  analysis.getRange('G10').setValue('Average Rating').setFontWeight('bold');
  analysis.getRange('A11').setValue(0);
  analysis.getRange('C11').setValue(0);
  analysis.getRange('E11').setValue(0);
  analysis.getRange('G11').setValue(0);
  analysis.getRange('A11').setFontSize(16).setFontWeight('bold');
  analysis.getRange('C11').setFontSize(16).setFontWeight('bold').setNumberFormat('#,##0.00');
  analysis.getRange('E11').setFontSize(16).setFontWeight('bold').setNumberFormat('#,##0.00');
  analysis.getRange('G11').setFontSize(16).setFontWeight('bold').setNumberFormat('0.00');
  analysis.setColumnWidths(1, 8, 130);
  analysis.setFrozenRows(3);

  // FIX: Install an onEdit trigger for the target spreadsheet if it differs from the bound one
  installAnalysisTrigger_(spreadsheet);

  updateAnalysisKPIs_();
}


/* =====================================================
   29. UPDATE ANALYSIS KPIs
   ===================================================== */

function updateAnalysisKPIs_() {
  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var analysis = activeSpreadsheet.getSheetByName('Analysis');
  if (!analysis) { return; }
  var spreadsheetId = analysis.getRange('J1').getValue();
  var sheetId = analysis.getRange('K1').getValue();
  if (!spreadsheetId || !sheetId) { return; }
  var spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  var sheets = spreadsheet.getSheets();
  var mergedSheet = null;
  sheets.forEach(function(sheet) {
    if (String(sheet.getSheetId()) === String(sheetId)) { mergedSheet = sheet; }
  });
  if (!mergedSheet) { return; }
  var data = mergedSheet.getDataRange().getValues();
  if (data.length < 2) {
    analysis.getRange('A11:G11').setValues([[0, '', 0, '', 0, '', 0]]);
    return;
  }
  var headers = data[0];
  var yearIndex = getHeaderIndex_(headers, 'Order Placed at');
  var cityIndex = getHeaderIndex_(headers, 'City');
  var statusIndex = getHeaderIndex_(headers, 'Order Status');
  var sourceIndex = getHeaderIndex_(headers, 'Source File');
  var orderIdIndex = getHeaderIndex_(headers, 'Order ID');
  var totalIndex = getHeaderIndex_(headers, 'Total');
  var ratingIndex = getHeaderIndex_(headers, 'Rating');
  if (orderIdIndex === -1 || totalIndex === -1 || ratingIndex === -1) { return; }
  var selectedYear = String(analysis.getRange('A6').getValue());
  var selectedCity = String(analysis.getRange('C6').getValue());
  var selectedStatus = String(analysis.getRange('E6').getValue());
  var selectedSource = String(analysis.getRange('G6').getValue());
  var totalOrders = 0, totalRevenue = 0, ratingSum = 0, ratingCount = 0;
  data.slice(1).forEach(function(row) {
    var orderId = row[orderIdIndex];
    if (orderId === '' || orderId === null || orderId === undefined) { return; }
    if (selectedYear !== 'All') {
      var date = toDate_(row[yearIndex]);
      if (!date || String(date.getFullYear()) !== selectedYear) { return; }
    }
    if (selectedCity !== 'All' && String(row[cityIndex] || '') !== selectedCity) { return; }
    if (selectedStatus !== 'All' && String(row[statusIndex] || '') !== selectedStatus) { return; }
    if (selectedSource !== 'All' && String(row[sourceIndex] || '') !== selectedSource) { return; }
    totalOrders++;
    var total = toNumber_(row[totalIndex]);
    if (!isNaN(total)) { totalRevenue += total; }
    var rating = toNumber_(row[ratingIndex]);
    if (!isNaN(rating) && rating > 0) { ratingSum += rating; ratingCount++; }
  });
  var averageOrderValue = totalOrders > 0 ? totalRevenue / totalOrders : 0;
  var averageRating = ratingCount > 0 ? ratingSum / ratingCount : 0;
  analysis.getRange('A11').setValue(totalOrders);
  analysis.getRange('C11').setValue(totalRevenue);
  analysis.getRange('E11').setValue(averageOrderValue);
  analysis.getRange('G11').setValue(averageRating);
  analysis.getRange('C11:E11').setNumberFormat('#,##0.00');
  analysis.getRange('G11').setNumberFormat('0.00');
}


/* =====================================================
   30. ON EDIT — FIX: try-catch + works with installed trigger
   ===================================================== */

function onEdit(e) {
  if (!e || !e.range) { return; }
  try {
    var sheet = e.range.getSheet();
    if (sheet.getName() !== 'Analysis') { return; }
    var cell = e.range.getA1Notation();
    if (cell === 'A6' || cell === 'C6' || cell === 'E6' || cell === 'G6') {
      updateAnalysisKPIs_();
    }
  } catch (error) {
    console.log('onEdit error: ' + error.message);
  }
}


/* =====================================================
   31. RESTAURANT ANALYSIS
   ===================================================== */

function createRestaurantAnalysis() {
  const merged = getMergedDataSheetFromPrompt_();
  if (!merged) { return; }
  const spreadsheet = merged.spreadsheet;
  const sheet = merged.sheet;
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert('Restaurant Analysis', 'The Merged Data sheet does not contain enough data.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  const headers = data[0];
  var restaurantIndex = getHeaderIndex_(headers, 'Restaurant ID');
  var totalIndex = getHeaderIndex_(headers, 'Total');
  var ratingIndex = getHeaderIndex_(headers, 'Rating');
  var statusIndex = getHeaderIndex_(headers, 'Order Status');
  var cancellationReasonIndex = getHeaderIndex_(headers, 'Cancellation / Rejection Reason');
  if (restaurantIndex === -1 || totalIndex === -1 || ratingIndex === -1 || statusIndex === -1) {
    SpreadsheetApp.getUi().alert('Restaurant Analysis', 'Required restaurant analysis columns are missing.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  var restaurants = {};
  data.slice(1).forEach(function(row) {
    var restaurant = String(row[restaurantIndex] || '').trim();
    if (!restaurant) { return; }
    if (!restaurants[restaurant]) { restaurants[restaurant] = { orders: 0, revenue: 0, ratingSum: 0, ratingCount: 0, cancelled: 0 }; }
    var item = restaurants[restaurant];
    item.orders++;
    var total = toNumber_(row[totalIndex]);
    if (!isNaN(total)) { item.revenue += total; }
    var rating = toNumber_(row[ratingIndex]);
    if (!isNaN(rating) && rating > 0) { item.ratingSum += rating; item.ratingCount++; }
    var status = String(row[statusIndex] || '').toLowerCase();
    var cancellationReason = cancellationReasonIndex !== -1 ? String(row[cancellationReasonIndex] || '').trim() : '';
    if (status.includes('cancel') || status.includes('reject') || cancellationReason) { item.cancelled++; }
  });
  var output = Object.keys(restaurants).map(function(restaurant) {
    var item = restaurants[restaurant];
    var aov = item.orders > 0 ? item.revenue / item.orders : 0;
    var averageRating = item.ratingCount > 0 ? item.ratingSum / item.ratingCount : 0;
    var cancellationRate = item.orders > 0 ? item.cancelled / item.orders : 0;
    return [restaurant, item.orders, item.revenue, aov, averageRating, item.cancelled, cancellationRate];
  }).sort(function(a, b) { return b[2] - a[2]; });
  var result = recreateSheet_(spreadsheet, 'Restaurant Analysis');
  result.setHiddenGridlines(true);
  result.getRange('A1:G1').merge().setValue('ZOMATO RESTAURANT-LEVEL ANALYSIS').setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  result.getRange('A3:G3').setValues([['Restaurant ID','Orders','Total Revenue','Average Order Value','Average Rating','Cancelled / Rejected Orders','Cancellation / Rejection Rate']]).setFontWeight('bold');
  if (output.length > 0) { result.getRange(4, 1, output.length, 7).setValues(output); }
  result.getRange(4, 3, Math.max(1, output.length), 2).setNumberFormat('#,##0.00');
  result.getRange(4, 5, Math.max(1, output.length), 1).setNumberFormat('0.00');
  result.getRange(4, 7, Math.max(1, output.length), 1).setNumberFormat('0.00%');
  if (output.length > 0) { result.getRange(3, 1, output.length + 1, 7).createFilter(); }
  result.autoResizeColumns(1, 7);
  result.setFrozenRows(3);
  SpreadsheetApp.getUi().alert('Restaurant Analysis', 'Restaurant Analysis has been created successfully.', SpreadsheetApp.getUi().ButtonSet.OK);
}


/* =====================================================
   32. RECREATE SHEET
   ===================================================== */

function recreateSheet_(spreadsheet, sheetName) {
  var sheet = spreadsheet.getSheetByName(sheetName);
  if (sheet) { spreadsheet.deleteSheet(sheet); }
  sheet = spreadsheet.insertSheet(sheetName);
  return sheet;
}


/* =====================================================
   33. INSTALL ANALYSIS TRIGGER — NEW
   Installs an onEdit trigger for the target spreadsheet
   so interactive analysis works even when the Merged Data
   sheet lives in a different spreadsheet from the bound script.
   ===================================================== */

function installAnalysisTrigger_(targetSpreadsheet) {
  var targetId = targetSpreadsheet.getId();
  var boundId = SpreadsheetApp.getActiveSpreadsheet().getId();

  // Clean up any existing onEdit triggers we created
  cleanupAnalysisTriggers_();

  // If the target IS the bound spreadsheet, the simple onEdit trigger already works
  if (targetId === boundId) {
    return;
  }

  // Install an onEdit trigger for the external spreadsheet
  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(targetSpreadsheet)
    .onEdit()
    .create();
}


/* =====================================================
   34. CLEANUP ANALYSIS TRIGGERS — NEW
   Removes all installable onEdit triggers pointing to onEdit
   to prevent duplicates from multiple createAnalysisSheet calls.
   ===================================================== */

function cleanupAnalysisTriggers_() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'onEdit') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}


/* =====================================================
   35. TEST FUNCTION
   ===================================================== */

function testCode() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets().map(function(sheet) { return sheet.getName(); });
  console.log('Spreadsheet: ' + ss.getName());
  console.log('Sheets: ' + sheets.join(', '));
  SpreadsheetApp.getUi().alert(
    'Test Successful',
    'The Apps Script project is running correctly.\n\nSpreadsheet: ' + ss.getName(),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}
