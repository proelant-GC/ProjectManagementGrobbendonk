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
  
  // 2. Generate a safe, unique 7-digit follow-up number using Lock Service and Parameter Sheet
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); 
  let followNum;
  
  try {
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const paramSheet = ss.getSheetByName(PARAMETER_SHEET);
    const paramsData = paramSheet.getDataRange().getValues();
    let counterRow = -1;
    let currentNum = 0;
    
    for (let i = 0; i < paramsData.length; i++) {
      if (paramsData[i][0].toString().trim().toLowerCase() === 'project counter') {
        currentNum = parseInt(paramsData[i][1]) || 0;
        counterRow = i + 1; 
        break;
      }
    }
    
    if (counterRow === -1) {
      throw new Error("'Project Counter' parameter ontbreekt in het parameterblad.");
    }
    
    currentNum += 1;
    paramSheet.getRange(counterRow, 2).setValue(currentNum);
    followNum = currentNum.toString().padStart(7, '0');
  } finally {
    lock.releaseLock();
  }
  
  // 3. Construct the final project name
  const projectName = `${prefix}-${followNum}-${rawProjectName}`;

  console.log(`[START] processProjectCreation triggered for project: ${projectName}`);
  const START_TIME = new Date().getTime();
  const userEmail = Session.getActiveUser().getEmail();
  
  const updateStatus = (msg) => {
    if (taskId) CacheService.getScriptCache().put(taskId, msg, 600);
  };

  updateStatus("Gebruikersrechten verifiëren...");

  if (!isUserAllowed(userEmail)) {
    throw new Error("Ongeautoriseerd verzoek.");
  }

  try {
    updateStatus("Configuratieparameters ophalen...");
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const paramSheet = ss.getSheetByName(PARAMETER_SHEET);
    const paramsData = paramSheet.getDataRange().getValues();
    
    let structUrl = "", templateUrl = "", driveUrl = "";
    let paramFicheUrl, paramProjectnaam, paramTeam, paramLeader, paramSponsor, paramProjectType;
    let paramMijlpalenCell, paramRamingCell;
    
    let paramMijlpalenMasterUrl, paramMijlpalenCelNaam, paramMijlpalenCelFiche;
    let paramKostenRamingMasterUrl, paramKostenRamingCelNaam, paramKostenRamingCelFiche;
    let paramStandaardStatus = "In voorbereiding";
    
    let overzichtUrl, colVolgnummer, colType, colNaam, colTeam, colLeider, colSponsor, colMap, colStatus;
    
    for (let i = 0; i < paramsData.length; i++) {
      // FIX: .replace(/\s+/g, ' ') haalt dubbele spaties eruit zodat we altijd een exacte match hebben!
      const key = paramsData[i][0].toString().trim().toLowerCase().replace(/\s+/g, ' ');
      
      if (key.includes("structuur")) structUrl = paramsData[i][1];
      if (key.includes("templates")) templateUrl = paramsData[i][1];
      if (key.includes("shared drive")) driveUrl = paramsData[i][1];
      
      if (key === "projectfiche") paramFicheUrl = paramsData[i][1]; 
      
      if (key === "projectnaam") paramProjectnaam = paramsData[i][1];
      if (key === "verantwoordelijk team") paramTeam = paramsData[i][1];
      if (key === "projectleider") paramLeader = paramsData[i][1];
      if (key === "projectsponsor") paramSponsor = paramsData[i][1];
      if (key === "project type" || key === "projecttype") paramProjectType = paramsData[i][1];
      
      if (key === "mijlpalenplanning") paramMijlpalenCell = paramsData[i][1];
      if (key === "raming") paramRamingCell = paramsData[i][1];

      if (key === "mijlpalenplanning bestand") paramMijlpalenMasterUrl = paramsData[i][1];
      if (key === "mijlpalenplanning cel projectnaam") paramMijlpalenCelNaam = paramsData[i][1];
      if (key === "mijlpalenplanning cel projectfiche") paramMijlpalenCelFiche = paramsData[i][1];

      if (key === "kostenraming bestand") paramKostenRamingMasterUrl = paramsData[i][1];
      if (key === "kostenraming cel projectnaam") paramKostenRamingCelNaam = paramsData[i][1];
      if (key === "kostenraming cel projectfiche") paramKostenRamingCelFiche = paramsData[i][1];

      if (key === "standaard status") paramStandaardStatus = paramsData[i][1];
      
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

    if (!structId || (!TEMPLATES_IN_FOLDERS && !templateId) || !driveId) {
      throw new Error("Eén of meerdere map-URL's in het parameterblad zijn ongeldig of ontbreken.");
    }

    // 1. Create main project folder
    updateStatus(`Hoofdmap aanmaken: ${projectName}`);
    const sharedDriveFolder = DriveApp.getFolderById(driveId);
    const projectFolder = sharedDriveFolder.createFolder(projectName);
    
    // Setup ID capture variables
    let ficheMasterName = "";
    if (paramFicheUrl) {
      const ficheId = extractDriveId(paramFicheUrl);
      if (ficheId) ficheMasterName = DriveApp.getFileById(ficheId).getName();
    }
    
    let counts = { 
      folders: 0, 
      files: 0, 
      ficheCopiedId: null, 
      ficheCopiedUrl: null,
      ficheMasterName: ficheMasterName, 
      mijlpalenCopiedId: null,
      mijlpalenUrl: null, 
      mijlpalenMasterId: paramMijlpalenMasterUrl ? extractDriveId(paramMijlpalenMasterUrl) : null,
      ramingCopiedId: null,
      ramingUrl: null,
      ramingMasterId: paramKostenRamingMasterUrl ? extractDriveId(paramKostenRamingMasterUrl) : null
    };

    // 2. Recursively Copy Folder Structure
    updateStatus("Mappenstructuur kopiëren...");
    const sourceStructFolder = DriveApp.getFolderById(structId);
    
    if (TEMPLATES_IN_FOLDERS) {
      const rootFiles = sourceStructFolder.getFiles();
      while (rootFiles.hasNext()) {
        if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) {
          throw new Error("Uitvoeringstijdslimiet bereikt. Gedeeltelijke structuur aangemaakt.");
        }
        const file = rootFiles.next();
        const newName = `${projectName} - ${file.getName()}`;
        const copiedFile = file.makeCopy(newName, projectFolder);
        counts.files++;
        trackCopiedFiles(file, copiedFile, counts);
      }
    }

    copyFolderStructure(sourceStructFolder, projectFolder, START_TIME, projectName, updateStatus, counts);

    // 3. Copy and Rename Templates (If separate folder)
    if (!TEMPLATES_IN_FOLDERS) {
      updateStatus("Sjabloonbestanden kopiëren...");
      const sourceTemplateFolder = DriveApp.getFolderById(templateId);
      const templates = sourceTemplateFolder.getFiles();
      
      while (templates.hasNext()) {
        if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) {
          throw new Error("Uitvoeringstijdslimiet bereikt. Gedeeltelijke structuur aangemaakt.");
        }
        
        const file = templates.next();
        const newName = `${projectName} - ${file.getName()}`;
        const copiedFile = file.makeCopy(newName, projectFolder);
        counts.files++;
        trackCopiedFiles(file, copiedFile, counts);
      }
    }

    // 4a. Update the copied Projectfiche
    if (counts.ficheCopiedId) {
      updateStatus("Projectfiche bijwerken...");
      try {
        const ssFiche = SpreadsheetApp.openById(counts.ficheCopiedId);
        const sheetFiche = ssFiche.getSheets()[0]; 
        
        if (paramProjectnaam) sheetFiche.getRange(paramProjectnaam).setValue(projectName);
        if (paramTeam) sheetFiche.getRange(paramTeam).setValue(team);
        if (paramLeader) sheetFiche.getRange(paramLeader).setValue(leader);
        if (paramSponsor) sheetFiche.getRange(paramSponsor).setValue(sponsor);
        if (paramProjectType && projectType) sheetFiche.getRange(paramProjectType).setValue(projectType);
        
        if (paramMijlpalenCell && counts.mijlpalenUrl) {
          const range = sheetFiche.getRange(paramMijlpalenCell);
          const text = range.getDisplayValue() || "Mijlpalenplanning";
          const richText = SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(counts.mijlpalenUrl).build();
          range.setRichTextValue(richText);
        }
        
        if (paramRamingCell && counts.ramingUrl) {
          const range = sheetFiche.getRange(paramRamingCell);
          const text = range.getDisplayValue() || "Raming";
          const richText = SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(counts.ramingUrl).build();
          range.setRichTextValue(richText);
        }
      } catch (ficheErr) {
        console.error(`[ERROR] Failed to update Projectfiche:`, ficheErr);
      }
    }

    // 4b. Update Mijlpalenplanning
    if (counts.mijlpalenCopiedId) {
      updateStatus("Mijlpalenplanning bijwerken...");
      try {
        const ssMijl = SpreadsheetApp.openById(counts.mijlpalenCopiedId);
        const sheetMijl = ssMijl.getSheets()[0];
        
        if (paramMijlpalenCelNaam) sheetMijl.getRange(paramMijlpalenCelNaam).setValue(projectName);
        
        if (paramMijlpalenCelFiche && counts.ficheCopiedUrl) {
          const range = sheetMijl.getRange(paramMijlpalenCelFiche);
          const text = range.getDisplayValue() || "Link naar Projectfiche";
          const richText = SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(counts.ficheCopiedUrl).build();
          range.setRichTextValue(richText);
        }
      } catch (e) {
        console.error("[ERROR] Failed to update Mijlpalenplanning:", e);
      }
    }

    // 4c. Update KostenRaming (NU VOOR ALLE TABBLADEN)
    if (counts.ramingCopiedId) {
      updateStatus("Kostenraming bijwerken...");
      try {
        const ssRaming = SpreadsheetApp.openById(counts.ramingCopiedId);
        const alleTabbladen = ssRaming.getSheets(); // Haalt alle sheets/tabbladen op
        
        // Loop door elk individueel tabblad heen
        for (let s = 0; s < alleTabbladen.length; s++) {
          const sheetRaming = alleTabbladen[s];
          
          if (paramKostenRamingCelNaam) {
            sheetRaming.getRange(paramKostenRamingCelNaam).setValue(projectName);
          }
          
          if (paramKostenRamingCelFiche && counts.ficheCopiedUrl) {
            const range = sheetRaming.getRange(paramKostenRamingCelFiche);
            const text = range.getDisplayValue() || "Link naar Projectfiche";
            const richText = SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(counts.ficheCopiedUrl).build();
            range.setRichTextValue(richText);
          }
        }
      } catch (e) {
        console.error("[ERROR] Failed to update Kostenraming:", e);
      }
    }

    // 5. Update Overzicht Dashboard
    if (overzichtUrl) {
      updateStatus("Overzicht dashboard bijwerken...");
      try {
        const ssOverzicht = SpreadsheetApp.openByUrl(overzichtUrl);
        const sheetOverzicht = ssOverzicht.getSheets()[0]; 
        const newRow = sheetOverzicht.getLastRow() + 1;
        
        const setVal = (colLetter, val) => {
          if (colLetter && val !== undefined && val !== "") {
            sheetOverzicht.getRange(`${colLetter}${newRow}`).setValue(val);
          }
        };

        setVal(colVolgnummer, followNum);
        setVal(colType, projectType);
        setVal(colNaam, projectName); 
        setVal(colTeam, team);
        setVal(colLeider, leader);
        setVal(colSponsor, sponsor);
        
        if (colMap) {
          const mapRange = sheetOverzicht.getRange(`${colMap}${newRow}`);
          const richTextMap = SpreadsheetApp.newRichTextValue()
            .setText("link")
            .setLinkUrl(projectFolder.getUrl())
            .build();
          mapRange.setRichTextValue(richTextMap);
        }
        
        setVal(colStatus, paramStandaardStatus);
        
      } catch (dbErr) {
        console.error(`[ERROR] Failed to update Dashboard:`, dbErr);
      }
    }

    // 6. Log bundled success
    updateStatus("Project afronden...");
    logAction(userEmail, `Success: Created project "${projectName}". Copied ${counts.folders} folders and ${counts.files} templates.`);
    
    return { success: true, url: projectFolder.getUrl() };

  } catch (error) {
    updateStatus(`Error: ${error.message}`);
    logAction(userEmail, `Error: Failed to create project "${projectName}". Reason: ${error.message}`);
    throw new Error(error.message); 
  }
}

/**
 * Helper to identify and capture the ID/URLs of special files during copying.
 */
function trackCopiedFiles(originalFile, copiedFile, counts) {
  const originalNameLower = originalFile.getName().toLowerCase();
  const originalId = originalFile.getId();
  
  if (counts.ficheMasterName && originalFile.getName() === counts.ficheMasterName) {
    counts.ficheCopiedId = copiedFile.getId();
    counts.ficheCopiedUrl = copiedFile.getUrl();
  }
  if ((counts.mijlpalenMasterId && originalId === counts.mijlpalenMasterId) || originalNameLower.includes('mijlpalenplanning')) {
    counts.mijlpalenCopiedId = copiedFile.getId();
    counts.mijlpalenUrl = copiedFile.getUrl();
  }
  if ((counts.ramingMasterId && originalId === counts.ramingMasterId) || originalNameLower.includes('raming') || originalNameLower.includes('kostenraming')) {
    counts.ramingCopiedId = copiedFile.getId();
    counts.ramingUrl = copiedFile.getUrl();
  }
}

/**
 * Recursively copies a folder structure.
 */
function copyFolderStructure(sourceFolder, destinationFolder, startTime, projectName, updateStatus, counts) {
  const folders = sourceFolder.getFolders();
  
  while (folders.hasNext()) {
    if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) return; 
    
    const subFolder = folders.next();
    const newFolder = destinationFolder.createFolder(subFolder.getName());
    counts.folders++;
    
    if (TEMPLATES_IN_FOLDERS) {
      const files = subFolder.getFiles();
      while (files.hasNext()) {
        if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) return;
        const file = files.next();
        const newName = `${projectName} - ${file.getName()}`;
        
        const copiedFile = file.makeCopy(newName, newFolder);
        counts.files++;
        trackCopiedFiles(file, copiedFile, counts);
      }
    }

    copyFolderStructure(subFolder, newFolder, startTime, projectName, updateStatus, counts); 
  }
}

/**
 * Helper to get task status from CacheService.
 */
function getTaskStatus(taskId) {
  if (!taskId) return "";
  return CacheService.getScriptCache().get(taskId) || "";
}

/**
 * Loopt over het overzicht en updatet de projectstatussen vanuit de Projectfiches.
 */
function updateDashboardStatuses() {
  const START_TIME = new Date().getTime();
  const lock = LockService.getScriptLock();
  
  if (!lock.tryLock(5000)) return;

  try {
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const paramSheet = ss.getSheetByName(PARAMETER_SHEET);
    const paramsData = paramSheet.getDataRange().getValues();

    let overzichtUrl, colStatusLetter, colMapLetter, paramStatusCell, paramFicheUrl;

    for (let i = 0; i < paramsData.length; i++) {
      const key = paramsData[i][0].toString().trim().toLowerCase().replace(/\s+/g, ' ');
      if (key === "overzicht url") overzichtUrl = paramsData[i][1];
      if (key === "overzicht : status project") colStatusLetter = paramsData[i][1];
      if (key === "overzicht : projectmap") colMapLetter = paramsData[i][1];
      if (key === "status project cel") paramStatusCell = paramsData[i][1]; 
      if (key === "projectfiche") paramFicheUrl = paramsData[i][1]; 
    }

    if (!overzichtUrl || !colStatusLetter || !colMapLetter || !paramStatusCell) return;

    let ficheMasterName = "";
    if (paramFicheUrl) {
      const id = extractDriveId(paramFicheUrl);
      if (id) ficheMasterName = DriveApp.getFileById(id).getName();
    }

    const dashSS = SpreadsheetApp.openByUrl(overzichtUrl);
    const dashSheet = dashSS.getSheets()[0];
    const lastRow = dashSheet.getLastRow();
    if (lastRow < 2) return; 

    const colStatusIdx = letterToColumn(colStatusLetter);
    const colMapIdx = letterToColumn(colMapLetter);

    const statusRange = dashSheet.getRange(2, colStatusIdx, lastRow - 1, 1);
    const statusValues = statusRange.getValues();

    const mapRange = dashSheet.getRange(2, colMapIdx, lastRow - 1, 1);
    const mapRichTexts = mapRange.getRichTextValues();

    let updatedCount = 0;

    for (let i = 0; i < statusValues.length; i++) {
      if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) break;

      const currentStatus = statusValues[i][0].toString().trim();
      if (!currentStatus || CLOSED_PROJECTS.includes(currentStatus)) continue;

      const folderLink = mapRichTexts[i][0].getLinkUrl();
      if (!folderLink) continue;

      const folderId = extractDriveId(folderLink);
      if (!folderId) continue;

      try {
        const folder = DriveApp.getFolderById(folderId);
        const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
        let ficheFile = null;
        
        while (files.hasNext()) {
          const f = files.next();
          if (ficheMasterName && f.getName().includes(ficheMasterName)) {
            ficheFile = f;
            break;
          } else if (f.getName().toLowerCase().includes("projectfiche")) { 
            ficheFile = f;
            break;
          }
        }

        if (ficheFile) {
          const ficheSS = SpreadsheetApp.openById(ficheFile.getId());
          const ficheSheet = ficheSS.getSheets()[0];
          const realStatus = ficheSheet.getRange(paramStatusCell).getValue();

          if (realStatus && realStatus !== currentStatus) {
            statusValues[i][0] = realStatus;
            updatedCount++;
          }
        }
      } catch (e) {
        console.error(`[ERROR] Fout bij updaten rij ${i+2}: ${e.message}`);
      }
    }

    if (updatedCount > 0) {
      statusRange.setValues(statusValues);
    }

  } catch (error) {
    console.error(`[ERROR] updateDashboardStatuses gefaald:`, error);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper functie: converteert een kolomletter (bijv. 'C') naar een getalindex.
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