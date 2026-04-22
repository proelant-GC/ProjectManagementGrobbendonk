// File: 1. Main

/**
 * Entry point for the Web App.
 * Evaluates the user's email against the allowlist before serving the UI.
 */
function doGet(e) {
  const userEmail = Session.getActiveUser().getEmail();
  
  if (!isUserAllowed(userEmail)) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family: sans-serif; padding: 20px; text-align: center;">' +
      '<h2>Access Denied</h2><p>You do not have permission to access this application.</p></div>'
    ).setTitle('Access Denied');
  }

  // Convert to Template so we can pass server-side variables to the HTML
  const template = HtmlService.createTemplateFromFile('4. Index');
  template.templatesInFolders = TEMPLATES_IN_FOLDERS;
  template.teamOptions = getTeamOptions();

  return template.evaluate()
      .setTitle('Project Generator')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Checks if the current user is in the USER_SHEET allowlist.
 */
function isUserAllowed(email) {
  if (!email) return false; // Fail-safe for anonymous access
  
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const sheet = ss.getSheetByName(USER_SHEET);
  
  if (!sheet) return false;
  
  const data = sheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString().toLowerCase() === email.toLowerCase()) {
      return true;
    }
  }
  return false;
}

/**
 * Fetches dropdown options for the "Verantwoordelijk team" from the Master Sheet.
 */
function getTeamOptions() {
  try {
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const sheet = ss.getSheetByName('Dropdowns');
    if (!sheet) return [];
    
    // Get values from column B starting at row 2
    const data = sheet.getRange('B2:B').getValues();
    // Flatten array and filter out empty values
    return data.map(r => r[0]).filter(v => v !== '');
  } catch (e) {
    console.error("Error fetching team options:", e);
    return [];
  }
}