// File: 3. Utils

/**
 * Extracts the Drive ID from a full Google Drive URL.
 */
function extractDriveId(url) {
  if (!url) return null;
  // Shared Drive IDs are typically ~19 chars, standard folders ~33 chars.
  // We lower the threshold to 15 to safely capture both.
  const match = url.match(/[-\w]{15,}/);
  return match ? match[0] : null;
}

/**
 * Appends a log entry to the LOG_SHEET.
 */
function logAction(userEmail, message) {
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  let logSheet = ss.getSheetByName(LOG_SHEET);
  
  // Create log sheet if it doesn't exist
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET);
    logSheet.appendRow(['Timestamp', 'User', 'Action/Message']);
    logSheet.getRange("A1:C1").setFontWeight("bold");
    logSheet.setFrozenRows(1);
  }
  
  logSheet.appendRow([new Date(), userEmail, message]);
}