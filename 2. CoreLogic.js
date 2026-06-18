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
    let paramStandaardStatus = "Voorstel"; // Fallback
    
    let overzichtUrl, colVolgnummer, colType, colNaam, colTeam, colLeider, colSponsor, colMap, colStatus;
    
    for (let i = 0; i < paramsData.length; i++) {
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

    // Ophalen van de status -> folder ID mapping uit de Dropdowns tab
    const statusMapping = getStatusFolderMapping();

    // 1. Create main project folder (in subfolder gebaseerd op status of in root)
    updateStatus(`Hoofdmap aanmaken: ${projectName}`);
    
    let targetParentFolder;
    
    // Alleen in specifieke map plaatsen als AUTO_MOVE_PROJECTS aanstaat en de mapping bestaat
    if (AUTO_MOVE_PROJECTS && statusMapping[paramStandaardStatus]) {
      targetParentFolder = DriveApp.getFolderById(statusMapping[paramStandaardStatus]);
      console.log(`[INFO] AUTO_MOVE aan: Project wordt direct geplaatst in folder ID verbonden aan: '${paramStandaardStatus}'`);
    } else {
      targetParentFolder = DriveApp.getFolderById(driveId); // Fallback naar Gedeelde Drive hoofdmap
      console.log(`[INFO] AUTO_MOVE uit of geen Dropdown-mapping gevonden voor '${paramStandaardStatus}'. Project in root geplaatst.`);
    }
    
    const projectFolder = targetParentFolder.createFolder(projectName);
    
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

    // 4c. Update KostenRaming
    if (counts.ramingCopiedId) {
      updateStatus("Kostenraming bijwerken...");
      try {
        const ssRaming = SpreadsheetApp.openById(counts.ramingCopiedId);
        const alleTabbladen = ssRaming.getSheets(); 
        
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
 * Leest de Dropdowns tabblad in en retourneert een { "StatusNaam": "FolderID" } object.
 */
function getStatusFolderMapping() {
  try {
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const sheet = ss.getSheetByName('Dropdowns');
    if (!sheet) return {};
    
    // Lees kolommen C en D (vanaf rij 2)
    const data = sheet.getRange(2, 3, sheet.getLastRow(), 2).getValues();
    let mapping = {};
    
    for (let i = 0; i < data.length; i++) {
      const status = data[i][0].toString().trim();
      const url = data[i][1].toString().trim();
      
      if (status && url) {
        const folderId = extractDriveId(url);
        if (folderId) {
          mapping[status] = folderId;
        }
      }
    }
    return mapping;
  } catch (e) {
    console.error("[ERROR] Kon Dropdown folder mappings niet ophalen:", e);
    return {};
  }
}

/**
 * Loopt over het overzicht en updatet de projectstatussen EN Team, Leider, Sponsor velden
 * vanuit de Projectfiches. Verplaatst tevens de projectmappen op basis van de status.
 */
function updateDashboardStatuses() {
  const START_TIME = new Date().getTime();
  const lock = LockService.getScriptLock();
  
  if (!lock.tryLock(5000)) return;

  try {
    console.log("[START] updateDashboardStatuses script gestart.");
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const paramSheet = ss.getSheetByName(PARAMETER_SHEET);
    const paramsData = paramSheet.getDataRange().getValues();

    let overzichtUrl, colStatusLetter, colMapLetter, paramStatusCell, paramFicheUrl;
    let colTeamLetter, colLeiderLetter, colSponsorLetter;
    let paramTeamCell, paramLeaderCell, paramSponsorCell;

    for (let i = 0; i < paramsData.length; i++) {
      const key = paramsData[i][0].toString().trim().toLowerCase().replace(/\s+/g, ' ');
      
      if (key === "overzicht url") overzichtUrl = paramsData[i][1];
      if (key === "overzicht : status project") colStatusLetter = paramsData[i][1];
      if (key === "overzicht : projectmap") colMapLetter = paramsData[i][1];
      if (key === "status project cel") paramStatusCell = paramsData[i][1]; 
      if (key === "projectfiche") paramFicheUrl = paramsData[i][1]; 
      
      // Velden voor Overzicht Update
      if (key === "overzicht : team") colTeamLetter = paramsData[i][1];
      if (key === "overzicht : projectleider / eindverantwoordelijke") colLeiderLetter = paramsData[i][1];
      if (key === "overzicht : projectsponsor") colSponsorLetter = paramsData[i][1];
      
      // Velden uit Projectfiche
      if (key === "verantwoordelijk team") paramTeamCell = paramsData[i][1];
      if (key === "projectleider") paramLeaderCell = paramsData[i][1];
      if (key === "projectsponsor") paramSponsorCell = paramsData[i][1];
    }

    if (!overzichtUrl || !colStatusLetter || !colMapLetter || !paramStatusCell) {
      console.warn("[WARNING] Kan essentiële parameters voor updateDashboardStatuses niet vinden.");
      return;
    }

    let ficheMasterName = "";
    if (paramFicheUrl) {
      const id = extractDriveId(paramFicheUrl);
      if (id) ficheMasterName = DriveApp.getFileById(id).getName();
    }
    
    const statusMapping = getStatusFolderMapping();

    const dashSS = SpreadsheetApp.openByUrl(overzichtUrl);
    const dashSheet = dashSS.getSheets()[0];
    const lastRow = dashSheet.getLastRow();
    if (lastRow < 2) {
      console.log("[INFO] Dashboard is leeg. Niets om bij te werken.");
      return;
    }

    // Haal alle huidige arrays en waarden in 1x op voor snelheid
    const numRows = lastRow - 1;
    
    const statusRange = dashSheet.getRange(2, letterToColumn(colStatusLetter), numRows, 1);
    const statusValues = statusRange.getValues();

    const mapRange = dashSheet.getRange(2, letterToColumn(colMapLetter), numRows, 1);
    const mapRichTexts = mapRange.getRichTextValues();

    const teamRange = colTeamLetter ? dashSheet.getRange(2, letterToColumn(colTeamLetter), numRows, 1) : null;
    const teamValues = teamRange ? teamRange.getValues() : null;
    
    const leiderRange = colLeiderLetter ? dashSheet.getRange(2, letterToColumn(colLeiderLetter), numRows, 1) : null;
    const leiderValues = leiderRange ? leiderRange.getValues() : null;
    
    const sponsorRange = colSponsorLetter ? dashSheet.getRange(2, letterToColumn(colSponsorLetter), numRows, 1) : null;
    const sponsorValues = sponsorRange ? sponsorRange.getValues() : null;

    let updatedCount = 0;

    // Loop door elke projectrij in het dashboard (Rijen starten vanaf 2, dus i=0 correspondeert met rij 2)
    for (let i = 0; i < statusValues.length; i++) {
      const rowNum = i + 2;

      if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) {
        console.warn("[WARNING] Script nadert de uitvoeringstijdslimiet. Process gestopt.");
        break;
      }

      const currentStatus = statusValues[i][0].toString().trim();
      
      if (!currentStatus) {
        console.log(`[TRACE] Rij ${rowNum}: Skipped (Statusveld is leeg).`);
        continue;
      }
      
      if (CLOSED_PROJECTS.includes(currentStatus)) {
        console.log(`[TRACE] Rij ${rowNum}: Skipped (Project heeft status '${currentStatus}').`);
        continue;
      }

      const folderLink = mapRichTexts[i][0].getLinkUrl();
      if (!folderLink) {
        console.log(`[TRACE] Rij ${rowNum}: Skipped (Geen projectmap link gevonden).`);
        continue;
      }

      const folderId = extractDriveId(folderLink);
      if (!folderId) {
        console.log(`[TRACE] Rij ${rowNum}: Skipped (Kan geen geldige Drive ID uit map-link halen).`);
        continue;
      }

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
          const realTeam = paramTeamCell ? ficheSheet.getRange(paramTeamCell).getValue() : null;
          const realLeader = paramLeaderCell ? ficheSheet.getRange(paramLeaderCell).getValue() : null;
          const realSponsor = paramSponsorCell ? ficheSheet.getRange(paramSponsorCell).getValue() : null;

          let rowChanged = false;
          let changes = []; // Houdt bij wat er exact op deze rij is gewijzigd

          // 1. Controleer wijziging STATUS & Mapverplaatsing
          if (realStatus && realStatus !== currentStatus) {
            statusValues[i][0] = realStatus;
            rowChanged = true;
            changes.push(`Status ('${currentStatus}' -> '${realStatus}')`);

            if (AUTO_MOVE_PROJECTS) {
              const targetFolderId = statusMapping[realStatus];
              if (targetFolderId) {
                moveProjectFolderById(folder, realStatus, targetFolderId, rowNum);
              } else {
                console.warn(`[WARNING] Rij ${rowNum}: Kon map niet verplaatsen. Geen Folder URL in Dropdowns tab voor '${realStatus}'.`);
              }
            } else {
               changes.push(`(Map NIET verplaatst wegens AUTO_MOVE_PROJECTS = false)`);
            }
          }

          // 2. Controleer wijziging TEAM
          if (teamValues && realTeam !== "" && realTeam !== teamValues[i][0]) {
            changes.push(`Team ('${teamValues[i][0]}' -> '${realTeam}')`);
            teamValues[i][0] = realTeam;
            rowChanged = true;
          }

          // 3. Controleer wijziging LEIDER
          if (leiderValues && realLeader !== "" && realLeader !== leiderValues[i][0]) {
            changes.push(`Leider ('${leiderValues[i][0]}' -> '${realLeader}')`);
            leiderValues[i][0] = realLeader;
            rowChanged = true;
          }

          // 4. Controleer wijziging SPONSOR
          if (sponsorValues && realSponsor !== "" && realSponsor !== sponsorValues[i][0]) {
            changes.push(`Sponsor ('${sponsorValues[i][0]}' -> '${realSponsor}')`);
            sponsorValues[i][0] = realSponsor;
            rowChanged = true;
          }

          // Eindoordeel voor deze rij loggen
          if (rowChanged) {
            updatedCount++;
            console.log(`[TRACE] Rij ${rowNum}: AANGEPAST -> ${changes.join(', ')}.`);
          } else {
            console.log(`[TRACE] Rij ${rowNum}: Geen aanpassingen nodig.`);
          }
          
        } else {
           console.log(`[TRACE] Rij ${rowNum}: Skipped (Projectfiche niet gevonden in map '${folder.getName()}').`);
        }
      } catch (e) {
        console.error(`[ERROR] Rij ${rowNum}: Fout bij verwerken (Folder ID: ${folderId}): ${e.message}`);
      }
    }

    // Alleen terugschrijven naar de Google Sheet als er daadwerkelijk rijen zijn aangepast
    if (updatedCount > 0) {
      statusRange.setValues(statusValues);
      if (teamRange) teamRange.setValues(teamValues);
      if (leiderRange) leiderRange.setValues(leiderValues);
      if (sponsorRange) sponsorRange.setValues(sponsorValues);
      console.log(`[SUCCESS] Totaal ${updatedCount} project(en) met wijzigingen succesvol weggeschreven naar dashboard.`);
    } else {
      console.log(`[INFO] Script succesvol afgerond, er hoefden in totaal geen projecten geüpdatet te worden.`);
    }

  } catch (error) {
    console.error(`[ERROR] updateDashboardStatuses gefaald:`, error);
  } finally {
    lock.releaseLock();
    console.log("[EINDE] updateDashboardStatuses script afgerond.");
  }
}

/**
 * Helper functie om een projectmap te verplaatsen naar een specifieke folder ID
 */
function moveProjectFolderById(projectFolder, statusName, targetFolderId, rowNum) {
  try {
    const targetFolder = DriveApp.getFolderById(targetFolderId);
    
    // Controleer of de map niet toevallig al in de juiste map staat
    const parents = projectFolder.getParents();
    let alInJuisteMap = false;
    while (parents.hasNext()) {
      if (parents.next().getId() === targetFolderId) {
        alInJuisteMap = true;
        break;
      }
    }
    
    if (!alInJuisteMap) {
      projectFolder.moveTo(targetFolder);
      console.log(`[TRACE] Rij ${rowNum}: Projectmap '${projectFolder.getName()}' verplaatst naar statusmap '${statusName}'.`);
    } else {
      console.log(`[TRACE] Rij ${rowNum}: Projectmap '${projectFolder.getName()}' stond al in de map '${statusName}'.`);
    }
  } catch (e) {
    console.error(`[ERROR] Rij ${rowNum}: Fout tijdens het verplaatsen van projectmap '${projectFolder.getName()}': ${e.message}`);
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