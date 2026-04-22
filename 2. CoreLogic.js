// File: 2. CoreLogic

/**
 * Triggered by the front-end to create the project.
 * @param {object} formData Object containing all form inputs.
 * @param {string} taskId Unique ID from the client to track status.
 */
function processProjectCreation(formData, taskId) {
  const { projectName: rawProjectName, projectType, team, leader, sponsor } = formData;
  
  // 1. Determine the correct prefix based on the project type
  const prefix = projectType === 'Mini-project' ? 'MPR' : 'PR';
  
  // 2. Generate a safe, unique 7-digit follow-up number using Lock & Properties Services
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // Wait up to 10 seconds if another project is being created right now
  let followNum;
  try {
    const props = PropertiesService.getScriptProperties();
    let currentNum = parseInt(props.getProperty('PROJECT_COUNTER')) || 0;
    currentNum += 1;
    props.setProperty('PROJECT_COUNTER', currentNum.toString());
    followNum = currentNum.toString().padStart(7, '0');
  } finally {
    lock.releaseLock();
  }
  
  // 3. Construct the final project name
  const projectName = `${prefix}-${followNum}-${rawProjectName}`;

  console.log(`[START] processProjectCreation triggered for project: ${projectName}`);
  const START_TIME = new Date().getTime();
  const userEmail = Session.getActiveUser().getEmail();
  console.log(`[INFO] Executing as user: ${userEmail}`);
  
  const updateStatus = (msg) => {
    if (taskId) CacheService.getScriptCache().put(taskId, msg, 600); // Cache for 10 mins
  };

  updateStatus("Gebruikersrechten verifiëren...");

  // Secondary security check
  if (!isUserAllowed(userEmail)) {
    console.error(`[SECURITY] Unauthorized execution attempt by: ${userEmail}`);
    throw new Error("Ongeautoriseerd verzoek.");
  }

  try {
    updateStatus("Configuratieparameters ophalen...");
    console.log(`[INFO] Fetching parameters from Master Sheet ID: ${MASTER_SHEET_ID}`);
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const paramSheet = ss.getSheetByName(PARAMETER_SHEET);
    const paramsData = paramSheet.getDataRange().getValues();
    
    let structUrl = "", templateUrl = "", driveUrl = "";
    let paramFicheUrl, paramProjectnaam, paramTeam, paramLeader, paramSponsor, paramProjectType;
    let paramMijlpalenCell, paramRamingCell;
    
    // Variabelen voor het Overzicht Dashboard
    let overzichtUrl, colVolgnummer, colType, colNaam, colTeam, colLeider, colSponsor, colMap, colStatus;
    
    // Dynamically map parameters based on keywords from your screenshot
    for (let i = 0; i < paramsData.length; i++) {
      const key = paramsData[i][0].toString().trim().toLowerCase();
      if (key.includes("structuur")) structUrl = paramsData[i][1];
      if (key.includes("templates")) templateUrl = paramsData[i][1];
      if (key.includes("shared drive")) driveUrl = paramsData[i][1];
      
      if (key.includes("projectfiche")) paramFicheUrl = paramsData[i][1];
      if (key === "projectnaam") paramProjectnaam = paramsData[i][1];
      if (key === "verantwoordelijk team") paramTeam = paramsData[i][1];
      if (key === "projectleider") paramLeader = paramsData[i][1];
      if (key === "projectsponsor") paramSponsor = paramsData[i][1];
      if (key === "project type" || key === "projecttype") paramProjectType = paramsData[i][1];
      if (key === "mijlpalenplanning") paramMijlpalenCell = paramsData[i][1];
      if (key === "raming") paramRamingCell = paramsData[i][1];
      
      // Dashboard mappings
      if (key === "overzicht url") overzichtUrl = paramsData[i][1];
      if (key === "overzicht : volgnummer project") colVolgnummer = paramsData[i][1];
      if (key === "overzicht : project of mini-project") colType = paramsData[i][1];
      if (key === "overzicht : projectnaam") colNaam = paramsData[i][1];
      if (key === "overzicht : team") colTeam = paramsData[i][1];
      if (key === "overzicht : projectleider / eindverantwoordelijke") colLeider = paramsData[i][1];
      if (key === "overzicht : projectsponsor") colSponsor = paramsData[i][1];
      if (key === "overzicht : projectmap") colMap = paramsData[i][1];
      if (key === "overzicht : status project") colStatus = paramsData[i][1];
    }

    const structId = extractDriveId(structUrl);
    const templateId = extractDriveId(templateUrl);
    const driveId = extractDriveId(driveUrl);

    console.log(`[INFO] Extracted Drive IDs -> Struct: ${structId}, Template: ${templateId}, SharedDrive: ${driveId}`);

    // Adjusted validation: Template ID is only required if TEMPLATES_IN_FOLDERS is false
    if (!structId || (!TEMPLATES_IN_FOLDERS && !templateId) || !driveId) {
      throw new Error("Eén of meerdere map-URL's in het parameterblad zijn ongeldig of ontbreken.");
    }

    // 1. Create main project folder in Shared Drive
    updateStatus(`Hoofdmap aanmaken: ${projectName}`);
    console.log(`[INFO] Creating main project folder '${projectName}' in Shared Drive...`);
    const sharedDriveFolder = DriveApp.getFolderById(driveId);
    const projectFolder = sharedDriveFolder.createFolder(projectName);
    console.log(`[SUCCESS] Main project folder created with ID: ${projectFolder.getId()}`);
    
    // Setup ID capture for the Projectfiche
    let ficheMasterName = "";
    if (paramFicheUrl) {
      ficheMasterName = DriveApp.getFileById(extractDriveId(paramFicheUrl)).getName();
    }
    
    let counts = { folders: 0, files: 0, ficheCopiedId: null, ficheMasterName: ficheMasterName, mijlpalenUrl: null, ramingUrl: null };

    // 2. Recursively Copy Folder Structure
    updateStatus("Mappenstructuur kopiëren...");
    console.log(`[INFO] Starting recursive folder structure copy from ID: ${structId}...`);
    const sourceStructFolder = DriveApp.getFolderById(structId);
    
    // If TEMPLATES_IN_FOLDERS is true, also copy files inside the root struct folder
    if (TEMPLATES_IN_FOLDERS) {
      const rootFiles = sourceStructFolder.getFiles();
      while (rootFiles.hasNext()) {
        if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) {
          throw new Error("Uitvoeringstijdslimiet bereikt. Gedeeltelijke structuur aangemaakt.");
        }
        const file = rootFiles.next();
        const newName = `${projectName} - ${file.getName()}`;
        updateStatus(`Sjabloon kopiëren: ${newName}`);
        console.log(`[INFO] Copying root structure file: ${file.getName()} -> ${newName}`);
        
        const copiedFile = file.makeCopy(newName, projectFolder);
        counts.files++;
        
        const originalNameLower = file.getName().toLowerCase();
        if (counts.ficheMasterName && file.getName() === counts.ficheMasterName) counts.ficheCopiedId = copiedFile.getId();
        if (originalNameLower.includes('mijlpalenplanning')) counts.mijlpalenUrl = copiedFile.getUrl();
        if (originalNameLower.includes('raming')) counts.ramingUrl = copiedFile.getUrl();
      }
    }

    copyFolderStructure(sourceStructFolder, projectFolder, START_TIME, projectName, updateStatus, counts);
    console.log(`[INFO] Folder structure copy complete. Created ${counts.folders} subfolders and ${counts.files} files.`);

    // 3. Copy and Rename Templates (Only if TEMPLATES_IN_FOLDERS is false)
    if (!TEMPLATES_IN_FOLDERS) {
      updateStatus("Sjabloonbestanden kopiëren...");
      console.log(`[INFO] Starting template copy from ID: ${templateId}...`);
      const sourceTemplateFolder = DriveApp.getFolderById(templateId);
      const templates = sourceTemplateFolder.getFiles();
      
      while (templates.hasNext()) {
        // Check execution time limit to prevent silent failures
        if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) {
          console.warn(`[WARNING] Execution timeout approaching! Halting template copy.`);
          logAction(userEmail, `Partial Creation (Timeout): Project "${projectName}". Folders: ${counts.folders}, Files: ${counts.files}`);
          throw new Error("Uitvoeringstijdslimiet bereikt. Gedeeltelijke structuur aangemaakt.");
        }
        
        const file = templates.next();
        const newName = `${projectName} - ${file.getName()}`;
        updateStatus(`Sjabloon kopiëren: ${newName}`);
        console.log(`[INFO] Copying template: ${file.getName()} -> ${newName}`);
        
        const copiedFile = file.makeCopy(newName, projectFolder);
        counts.files++;
        
        const originalNameLower = file.getName().toLowerCase();
        if (counts.ficheMasterName && file.getName() === counts.ficheMasterName) counts.ficheCopiedId = copiedFile.getId();
        if (originalNameLower.includes('mijlpalenplanning')) counts.mijlpalenUrl = copiedFile.getUrl();
        if (originalNameLower.includes('raming')) counts.ramingUrl = copiedFile.getUrl();
      }
    }

    // 4. Update the copied Projectfiche with form data
    if (counts.ficheCopiedId) {
      updateStatus("Projectfiche bijwerken met formulier data...");
      console.log(`[INFO] Updating Projectfiche: ${counts.ficheCopiedId}`);
      try {
        const ssFiche = SpreadsheetApp.openById(counts.ficheCopiedId);
        const sheetFiche = ssFiche.getSheets()[0]; // Assumes target cells are on the first sheet
        
        if (paramProjectnaam) sheetFiche.getRange(paramProjectnaam).setValue(projectName);
        if (paramTeam) sheetFiche.getRange(paramTeam).setValue(team);
        if (paramLeader) sheetFiche.getRange(paramLeader).setValue(leader);
        if (paramSponsor) sheetFiche.getRange(paramSponsor).setValue(sponsor);
        if (paramProjectType && projectType) sheetFiche.getRange(paramProjectType).setValue(projectType);
        
        // Gebruik RichTextValue om mooie hyperlinks te maken met behoud van de bestaande tekst
        if (paramMijlpalenCell && counts.mijlpalenUrl) {
          const range = sheetFiche.getRange(paramMijlpalenCell);
          const text = range.getDisplayValue() || "Mijlpalenplanning";
          const richText = SpreadsheetApp.newRichTextValue()
            .setText(text)
            .setLinkUrl(counts.mijlpalenUrl)
            .build();
          range.setRichTextValue(richText);
        }
        
        if (paramRamingCell && counts.ramingUrl) {
          const range = sheetFiche.getRange(paramRamingCell);
          const text = range.getDisplayValue() || "Raming";
          const richText = SpreadsheetApp.newRichTextValue()
            .setText(text)
            .setLinkUrl(counts.ramingUrl)
            .build();
          range.setRichTextValue(richText);
        }
        
        console.log(`[SUCCESS] Projectfiche updated.`);
      } catch (ficheErr) {
        console.error(`[ERROR] Failed to update Projectfiche:`, ficheErr);
      }
    }

    // 5. Update Overzicht Dashboard
    if (overzichtUrl) {
      updateStatus("Overzicht dashboard bijwerken...");
      console.log(`[INFO] Updating Dashboard: ${overzichtUrl}`);
      try {
        const ssOverzicht = SpreadsheetApp.openByUrl(overzichtUrl);
        const sheetOverzicht = ssOverzicht.getSheets()[0]; // Gaat ervan uit dat het dashboard de eerste tab is
        const newRow = sheetOverzicht.getLastRow() + 1;
        
        // Helper functie om veilig naar een specifieke kolom te schrijven
        const setVal = (colLetter, val) => {
          if (colLetter && val !== undefined && val !== "") {
            sheetOverzicht.getRange(`${colLetter}${newRow}`).setValue(val);
          }
        };

        setVal(colVolgnummer, followNum);
        setVal(colType, projectType);
        setVal(colNaam, projectName); // Volledige naam (inclusief PR-0000000-)
        setVal(colTeam, team);
        setVal(colLeider, leader);
        setVal(colSponsor, sponsor);
        
        // Specifiek de klikbare hyperlink 'link' instellen voor de projectmap
        if (colMap) {
          const mapRange = sheetOverzicht.getRange(`${colMap}${newRow}`);
          const richTextMap = SpreadsheetApp.newRichTextValue()
            .setText("link")
            .setLinkUrl(projectFolder.getUrl())
            .build();
          mapRange.setRichTextValue(richTextMap);
        }
        
        // Standaard status toevoegen bij creatie
        setVal(colStatus, "In voorbereiding");
        
        console.log(`[SUCCESS] Dashboard updated op rij ${newRow}.`);
      } catch (dbErr) {
        console.error(`[ERROR] Failed to update Dashboard:`, dbErr);
      }
    }

    // 6. Log bundled success
    updateStatus("Project afronden...");
    console.log(`[SUCCESS] Project creation complete. Folders: ${counts.folders}, Templates: ${counts.files}`);
    logAction(userEmail, `Success: Created project "${projectName}". Copied ${counts.folders} folders and ${counts.files} templates.`);
    
    return { success: true, url: projectFolder.getUrl() };

  } catch (error) {
    // Catch, log, and throw back to UI
    updateStatus(`Error: ${error.message}`);
    console.error(`[ERROR] Failed to create project "${projectName}":`, error);
    logAction(userEmail, `Error: Failed to create project "${projectName}". Reason: ${error.message}`);
    throw new Error(error.message); 
  }
}

/**
 * Recursively copies a folder structure (and files if TEMPLATES_IN_FOLDERS is true).
 */
function copyFolderStructure(sourceFolder, destinationFolder, startTime, projectName, updateStatus, counts) {
  const folders = sourceFolder.getFolders();
  
  while (folders.hasNext()) {
    // Check execution limit
    if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) return; 
    
    const subFolder = folders.next();
    console.log(`[INFO] Creating subfolder: ${subFolder.getName()}`);
    const newFolder = destinationFolder.createFolder(subFolder.getName());
    counts.folders++;
    
    // If TEMPLATES_IN_FOLDERS is true, copy files inside this subfolder
    if (TEMPLATES_IN_FOLDERS) {
      const files = subFolder.getFiles();
      while (files.hasNext()) {
        if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) return;
        const file = files.next();
        const newName = `${projectName} - ${file.getName()}`;
        updateStatus(`Sjabloon kopiëren: ${newName}`);
        console.log(`[INFO] Copying file: ${file.getName()} -> ${newName}`);
        
        const copiedFile = file.makeCopy(newName, newFolder);
        counts.files++;
        
        const originalNameLower = file.getName().toLowerCase();
        if (counts.ficheMasterName && file.getName() === counts.ficheMasterName) counts.ficheCopiedId = copiedFile.getId();
        if (originalNameLower.includes('mijlpalenplanning')) counts.mijlpalenUrl = copiedFile.getUrl();
        if (originalNameLower.includes('raming')) counts.ramingUrl = copiedFile.getUrl();
      }
    }

    // Recursive call for nested folders
    copyFolderStructure(subFolder, newFolder, startTime, projectName, updateStatus, counts); 
  }
}

/**
 * Helper to get task status from CacheService.
 * Polled by the client UI.
 */
function getTaskStatus(taskId) {
  if (!taskId) return "";
  return CacheService.getScriptCache().get(taskId) || "";
}

/**
 * Loopt over het overzicht en updatet de projectstatussen vanuit de Projectfiches.
 * Deze functie wordt aangeroepen door de 8-uurlijkse trigger.
 */
function updateDashboardStatuses() {
  const START_TIME = new Date().getTime();
  const lock = LockService.getScriptLock();
  
  // Voorkom dat de update dubbel loopt als hij toevallig getriggerd wordt tijdens een andere executie
  if (!lock.tryLock(5000)) {
    console.warn("[WARNING] Update is al bezig in een ander proces.");
    return;
  }

  try {
    console.log("[INFO] Starten met updaten van dashboard statussen...");
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const paramSheet = ss.getSheetByName(PARAMETER_SHEET);
    const paramsData = paramSheet.getDataRange().getValues();

    let overzichtUrl, colStatusLetter, colMapLetter, paramStatusCell, paramFicheUrl;

    for (let i = 0; i < paramsData.length; i++) {
      const key = paramsData[i][0].toString().trim().toLowerCase();
      if (key === "overzicht url") overzichtUrl = paramsData[i][1];
      if (key === "overzicht : status project") colStatusLetter = paramsData[i][1];
      if (key === "overzicht : projectmap") colMapLetter = paramsData[i][1];
      if (key === "status project cel") paramStatusCell = paramsData[i][1]; // Zorg dat dit in je parameters staat!
      if (key.includes("projectfiche")) paramFicheUrl = paramsData[i][1];
    }

    if (!overzichtUrl || !colStatusLetter || !colMapLetter || !paramStatusCell) {
      console.error("[ERROR] Dashboard parameters of 'Status project cel' ontbreken in de instellingen.");
      return;
    }

    let ficheMasterName = "";
    if (paramFicheUrl) {
      ficheMasterName = DriveApp.getFileById(extractDriveId(paramFicheUrl)).getName();
    }

    const dashSS = SpreadsheetApp.openByUrl(overzichtUrl);
    const dashSheet = dashSS.getSheets()[0];
    const lastRow = dashSheet.getLastRow();
    if (lastRow < 2) return; // Leeg dashboard

    const colStatusIdx = letterToColumn(colStatusLetter);
    const colMapIdx = letterToColumn(colMapLetter);

    // Haal alle huidige statussen en map-links in 1x op (efficiënt)
    const statusRange = dashSheet.getRange(2, colStatusIdx, lastRow - 1, 1);
    const statusValues = statusRange.getValues();

    const mapRange = dashSheet.getRange(2, colMapIdx, lastRow - 1, 1);
    const mapRichTexts = mapRange.getRichTextValues();

    let updatedCount = 0;

    for (let i = 0; i < statusValues.length; i++) {
      if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) {
         console.warn("[WARNING] Tijdslimiet bereikt tijdens bulk update.");
         break;
      }

      const currentStatus = statusValues[i][0].toString().trim();

      // Sla over als de status al in CLOSED_PROJECTS staat of het veld helemaal leeg is
      if (!currentStatus || CLOSED_PROJECTS.includes(currentStatus)) {
        continue;
      }

      // Zoek de folder link in de 'Projectmap' kolom
      const folderLink = mapRichTexts[i][0].getLinkUrl();
      if (!folderLink) continue;

      const folderId = extractDriveId(folderLink);
      if (!folderId) continue;

      try {
        const folder = DriveApp.getFolderById(folderId);
        const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
        let ficheFile = null;
        
        // Zoek naar het Projectfiche-bestand in die projectmap
        while (files.hasNext()) {
          const f = files.next();
          if (ficheMasterName && f.getName().includes(ficheMasterName)) {
            ficheFile = f;
            break;
          } else if (f.getName().toLowerCase().includes("projectfiche")) { // Fallback
            ficheFile = f;
            break;
          }
        }

        if (ficheFile) {
          const ficheSS = SpreadsheetApp.openById(ficheFile.getId());
          const ficheSheet = ficheSS.getSheets()[0];
          const realStatus = ficheSheet.getRange(paramStatusCell).getValue();

          // Vervang in het geheugen als de status is gewijzigd in de bron
          if (realStatus && realStatus !== currentStatus) {
            statusValues[i][0] = realStatus;
            updatedCount++;
            console.log(`[INFO] Status geüpdatet voor project op rij ${i + 2}: ${currentStatus} -> ${realStatus}`);
          }
        }
      } catch (e) {
        console.error(`[ERROR] Fout bij updaten rij ${i+2}: ${e.message}`);
      }
    }

    // Schrijf alle geüpdatete statussen in 1 API-call terug (veel sneller)
    if (updatedCount > 0) {
      statusRange.setValues(statusValues);
      console.log(`[SUCCESS] ${updatedCount} statussen succesvol bijgewerkt.`);
    } else {
      console.log(`[INFO] Geen statussen hoefden bijgewerkt te worden.`);
    }

  } catch (error) {
    console.error(`[ERROR] updateDashboardStatuses gefaald:`, error);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper functie: converteert een kolomletter (bijv. 'C' of 'AA') naar een getalindex.
 */
function letterToColumn(letter) {
  if (!letter) return 1;
  letter = letter.toString().toUpperCase();
  let column = 0, length = letter.length;
  for (let i = 0; i < length; i++) {
    column += (letter.charCodeAt(i) - 64) * Math.pow(26, length - i - 1);
  }
  return column;
}

/**
 * TEST FUNCTION: Run this from the Apps Script IDE to test the core logic without the Web App UI.
 * IMPORTANT: Ensure your email is in the USER_SHEET allowlist before running, or it will throw an Unauthorized error.
 */
function test_processProjectCreation() {
  console.log("=== STARTING TEST ===");
  const testProjectName = "TEST-PRJ-" + new Date().getTime(); // Unique name to avoid conflicts
  
  const mockFormData = {
    projectName: testProjectName,
    projectType: "Project",
    team: "Test Team",
    leader: "Jane Doe",
    sponsor: "John Smith"
  };
  
  try {
    const result = processProjectCreation(mockFormData, null);
    console.log("=== TEST SUCCESS ===");
    console.log("Project URL:", result.url);
  } catch (e) {
    console.error("=== TEST FAILED ===");
    console.error(e.stack || e.message);
  }
}