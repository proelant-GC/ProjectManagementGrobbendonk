// File: 0. Parameters

// 🚨 REPLACE THIS WITH THE ID OF YOUR SPREADSHEET 🚨
const MASTER_SHEET_ID = '1Ud320vOFj4OqtpVDhf4NYCo14vlTJo6wvpmd-xxpgcM'; 

const PARAMETER_SHEET = 'Parameters'; // Name of the sheet with URLs (from your screenshot)
const LOG_SHEET = 'Logs';             // Name of the sheet for logging
const USER_SHEET = 'Users';           // Name of the sheet with allowed email addresses in Column A

// Global Configuration
const TEMPLATES_IN_FOLDERS = true;    // Set to TRUE to copy files from within the structure, FALSE to use the separate templates folder
const AUTO_MOVE_PROJECTS = true;      // NIEUW: Set to TRUE om projectmappen automatisch te verplaatsen op basis van status, FALSE om uit te schakelen
const CLOSED_PROJECTS = ["Afgerond", "Stopgezet"]; // Statussen die niet meer geüpdatet hoeven te worden

// Performance & Safety Limits
const MAX_RUNTIME_MS = 25 * 60 * 1000; // 25 min limit to prevent execution timeouts

/**
 * Voegt een menu toe aan de Master Sheet om de triggers te beheren.
 * Refresh je Google Sheet na het opslaan om het menu "⚙️ Project Automatisatie" te zien verschijnen.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙️ Project Automatisatie')
    .addItem('Start 2-uurlijkse Status Update', 'createUpdateTrigger')
    .addItem('Stop Status Update', 'stopTriggerFromMenu')
    .addItem('Manuele sync projectfiches','updateDashboardStatuses')
    .addToUi();
}

/**
 * Maakt de trigger aan om het dashboard elke 2 uur bij te werken.
 */
function createUpdateTrigger() {
  deleteUpdateTrigger(); // Voorkom dubbele triggers
  ScriptApp.newTrigger('updateDashboardStatuses')
    .timeBased()
    .everyHours(2)
    .create();
  SpreadsheetApp.getUi().alert('✅ Trigger succesvol ingesteld! Het overzicht wordt nu elke 2 uur bijgewerkt.');
}

/**
 * Verwijdert de trigger via het menu.
 */
function stopTriggerFromMenu() {
  deleteUpdateTrigger();
  SpreadsheetApp.getUi().alert('🛑 Trigger is verwijderd. Het overzicht wordt niet meer automatisch bijgewerkt.');
}

/**
 * Achterliggende functie om triggers op te schonen.
 */
function deleteUpdateTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'updateDashboardStatuses') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}