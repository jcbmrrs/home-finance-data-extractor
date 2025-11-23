/**
 * Constants for column indices to improve maintainability
 */
var COLUMNS = {
  DATE: 1,
  MONTH: 2,
  REFERENCE: 3,
  DESCRIPTION: 4,
  AMOUNT: 5
};

/**
 * Active spreadsheet (e.g., 2016 Joint Finances)
 */
var activesheet = SpreadsheetApp.getActiveSpreadsheet();

/**
 * Gets files from the Monthly_Statements folder
 * @returns {FileIterator} Iterator of files in the folder
 */
function getMonthlyStatementFiles() {
  var folders = DriveApp.getFoldersByName("Monthly_Statements");
  if (folders.hasNext()) {
    var folder = folders.next();
    return folder.getFiles();
  }
  return null;
}

/**
 * Cleans all monthly statement files in the Monthly_Statements folder
 */
function cleanMonthlyStatements() {
  var files = getMonthlyStatementFiles();
  if (!files) {
    Logger.log("Monthly_Statements folder not found");
    return;
  }

  while (files.hasNext()) {
    var file = files.next();
    try {
      cleanStatements(file);
      Logger.log("Successfully cleaned: " + file.getName());
    } catch (e) {
      Logger.log("Error cleaning " + file.getName() + ": " + e.message);
    }
  }
}

/**
 * Ingests all cleaned statement files into the active spreadsheet
 */
function ingestCleanStatements() {
  var files = getMonthlyStatementFiles();
  if (!files) {
    Logger.log("Monthly_Statements folder not found");
    return;
  }

  while (files.hasNext()) {
    var file = files.next();
    try {
      ingestStatements(file);
      Logger.log("Successfully ingested: " + file.getName());
    } catch (e) {
      Logger.log("Error ingesting " + file.getName() + ": " + e.message);
    }
  }
}

/**
 * Ingests cleaned statement data into the active spreadsheet
 * @param {File} file - The Google Drive file to process
 */
function ingestStatements(file) {
  var ss = SpreadsheetApp.open(file);
  var sheetNames = ["becu", "alaska"];

  sheetNames.forEach(function(sheetName) {
    if (ss.getSheetByName(sheetName)) {
      moveData(ss, sheetName);
    }
  });

  /**
   * Moves data from source sheet to destination sheet
   * @param {Spreadsheet} sourceSpreadsheet - Source spreadsheet
   * @param {string} sheetName - Name of the sheet to process
   */
  function moveData(sourceSpreadsheet, sheetName) {
    Logger.log("Processing sheet: " + sheetName + " from " + sourceSpreadsheet.getName());

    var destinationSheet = activesheet.getSheetByName(sheetName);
    var sourceSheet = sourceSpreadsheet.getSheetByName(sheetName);

    if (!destinationSheet || !sourceSheet) {
      Logger.log("Sheet not found: " + sheetName);
      return;
    }

    var destHeight = destinationSheet.getDataRange().getHeight();
    var sourceRange = sourceSheet.getDataRange();
    var sourceHeight = sourceRange.getHeight();
    var sourceWidth = sourceRange.getWidth();

    // Copy data to destination sheet
    var destCopyRange = destinationSheet.getRange(destHeight + 1, 1, sourceHeight, sourceWidth);
    destCopyRange.setValues(sourceRange.getValues());

    Logger.log("Moved " + sourceHeight + " rows from " + sheetName);
  }
}

/**
 * Cleans and formats raw statement files
 * @param {File} file - The Google Drive file containing the raw statement
 */
function cleanStatements(file) {
  var ss = SpreadsheetApp.open(file);
  var sheet = ss.getSheets()[0];
  var headerCell = sheet.getRange(1, 1);
  var headerValue = headerCell.getValue();

  // Process Alaska Airlines credit card statement
  if (headerValue == "Posted Date") {
    processAlaskaStatement(sheet, file);
  }
  // Process BECU checking account statement
  else if (headerValue == "Date") {
    processBECUStatement(sheet, file);
  }
}

/**
 * Processes Alaska Airlines credit card statement
 * @param {Sheet} sheet - The sheet to process
 * @param {File} file - The source file
 */
function processAlaskaStatement(sheet, file) {
  Logger.log("Processing Alaska credit card statement");

  // Insert month column after date
  sheet.insertColumnAfter(1);
  var range = sheet.getDataRange();
  var width = range.getWidth();

  for (var i = 2; i <= range.getHeight(); i++) {
    var amountColumn = String.fromCharCode(65 + width - 1); // Original amount column

    // Create debit column (negative amounts)
    var debitRange = sheet.getRange(i, width + 1);
    var debitFormula = '=IF(' + amountColumn + i + '<0,' + amountColumn + i + ',"")';
    debitRange.setValue(debitFormula);

    // Create credit column (positive amounts)
    var creditRange = sheet.getRange(i, width + 2);
    var creditFormula = '=IF(' + amountColumn + i + '>0,' + amountColumn + i + ',"")';
    creditRange.setValue(creditFormula);

    // Add month extraction formula
    var monthRange = sheet.getRange(i, 2);
    monthRange.setValue('=MONTH(A' + i + ')').setNumberFormat("0");

    // Clean description and merchant fields (columns 5 and 4)
    cleanCellValue(sheet, i, 5);
    cleanCellValue(sheet, i, 4);
  }

  range.sort({column: 1, ascending: false});
  sheet.deleteRow(1); // Remove header row
  sheet.setName("alaska");
  updateFileName(file, "alaska");
}

/**
 * Processes BECU checking account statement
 * @param {Sheet} sheet - The sheet to process
 * @param {File} file - The source file
 */
function processBECUStatement(sheet, file) {
  Logger.log("Processing BECU checking statement");

  // Insert columns for month and balance
  sheet.insertColumnAfter(3);
  sheet.insertColumnAfter(1);
  var range = sheet.getDataRange();

  for (var i = 2; i <= range.getHeight(); i++) {
    // Create balance formula (sum of withdrawals and deposits)
    var balanceRange = sheet.getRange(i, 5);
    balanceRange.setValue('=F' + i + '+G' + i);

    // Add month extraction formula
    var monthRange = sheet.getRange(i, 2);
    monthRange.setValue('=MONTH(A' + i + ')').setNumberFormat("0");

    // Clean description field
    var descValue = sheet.getRange(i, 4).getValue().toString();
    descValue = descValue.replace("POS Withdrawal - ", "")
                         .replace(/ - Card Ending In ([0-9])\w+/g, "")
                         .replace("External Withdrawal - ", "")
                         .replace(/\s+/g, ' ')
                         .trim();
    sheet.getRange(i, 4).setValue(descValue);
  }

  range.sort({column: 1, ascending: false});
  sheet.deleteRow(1); // Remove header row
  sheet.setName("becu");
  updateFileName(file, "becu");
}

/**
 * Cleans whitespace from a cell value
 * @param {Sheet} sheet - The sheet containing the cell
 * @param {number} row - Row index
 * @param {number} col - Column index
 */
function cleanCellValue(sheet, row, col) {
  var cellValue = sheet.getRange(row, col).getValue().toString();
  var cleanedValue = cellValue.replace(/\s+/g, ' ').trim();
  sheet.getRange(row, col).setValue(cleanedValue);
}

/**
 * Updates the filename based on the statement type and date
 * @param {File} file - The Google Drive file to rename
 * @param {string} type - The statement type ("alaska" or "becu")
 */
function updateFileName(file, type) {
  var ss = SpreadsheetApp.open(file);
  var sheet = ss.getSheets()[0];
  var firstDate = sheet.getRange(1, 1).getValue();
  var dateObj = new Date(firstDate);
  var formattedDate = (dateObj.getMonth() + 1) + "-" + dateObj.getDate() + "-" + dateObj.getFullYear();

  var fileName;
  if (type == "alaska") {
    fileName = "alaska_cc_" + formattedDate + ".csv";
  } else if (type == "becu") {
    fileName = "becu_checking_" + formattedDate + ".csv";
  }

  file.setName(fileName);
  Logger.log("Renamed file to: " + fileName);
}
