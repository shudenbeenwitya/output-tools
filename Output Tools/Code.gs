// --- REGION PROFILES & DEFAULTS ---
const regionProfiles = {
  "NEU":["GB","IE","DK","SE","NO","FI","IS"],
  "EEU":["PL","RO","HU","CZ","SK","GR","HR","RS","TR","BG"],
  "AME":["MX","EC","CO","CA","US","PR"],
  "CEU":["NL","AT","CH","DE","SL"],
  "SEU":["PT","ES","IT","FR","BE","LU","TR"],
  "SHE":["CL","PE","UY","ZA","AU","NZ"],
  "NEA":["JP","KR","CN","HK","MO","TW"],
  "SAS":["SG","VN","MY","PH","IN","KW","AE","EG","BH","JO","OM","QA","SA","MA","ID","TH","KH","PA","CR","GT","IL"]
};
const defaultIncluded = {};
Object.keys(regionProfiles).forEach(r=>{
  defaultIncluded[r] = regionProfiles[r].slice();
});

// --- 1) Add menu on open ---
function onOpen(e) {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu("OutputTools")
      .addItem("Open Menu", "showCustomMenu")
      .addToUi();
  } catch (err) {
    // silently fail if UI isn't available
    console.warn("UI not available in this context:", err);
  }
}




// --- 2) Main pop-up dialog ---
function showCustomMenu() {
  const props         = PropertiesService.getDocumentProperties();
  const cachedCampaign= props.getProperty("campaignCode") || "";
  const cachedRegion  = props.getProperty("region")       || "";
  const cachedIncluded= props.getProperty("included")     || "";
  const html          = HtmlService
    .createTemplateFromFile("OutputTools");
  
  html.cachedCampaign = cachedCampaign;
  html.cachedRegion   = cachedRegion;
  html.cachedIncluded = cachedIncluded;
  html.regionProfiles = JSON.stringify(regionProfiles);
  html.defaultIncluded= JSON.stringify(defaultIncluded);

  SpreadsheetApp.getUi()
    .showModelessDialog(
      html.evaluate()
          .setWidth(650)
          .setHeight(750),
      "OutputTools"
    );
}

// --- 3) Cache helper ---
function setCachedProperty(k,v) {
  PropertiesService.getDocumentProperties().setProperty(k,v);
}

// --- RUN ACTION ---
function runOutputTools(action, campaignCode, region, included){
  if(!campaignCode || !region || !regionProfiles[region]){
    SpreadsheetApp.getUi().alert("Enter valid Campaign Code & Region!");
    return;
  }

  PropertiesService.getDocumentProperties().setProperties({campaignCode, region, included});
  const codesArray = included.split(',').map(c=>c.trim().toUpperCase()).filter(c=>c);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const baseSheetName = campaignCode + "_Output_WorkingSheet";
  const baseSheet = ss.getSheetByName(baseSheetName);

  if(!baseSheet){
    SpreadsheetApp.getUi().alert("Sheet not found: " + baseSheetName);
    return;
  }

  switch(action){
    case 'duplicatePopulate':
      duplicateSheetWithCountryCodes(ss, baseSheet, codesArray);
      populateDeliverableNumbers(ss, baseSheetName);
      break;
    case 'export':
      exportDuplicatedSheetsAsCSV(ss, baseSheetName, codesArray);
      clearStatus();
      break;
    case 'all':
      duplicateSheetWithCountryCodes(ss, baseSheet, codesArray);
      populateDeliverableNumbers(ss, baseSheetName);
      exportDuplicatedSheetsAsCSV(ss, baseSheetName, codesArray);
      clearStatus();
      break;
  }
}

// --- DUPLICATE SHEETS WITH FORMULAS ---
function duplicateSheetWithCountryCodes(ss, src, countryCodes){
  const baseName = src.getName();
  countryCodes.forEach(code => {
    const newName = baseName + "_" + code;
    const existing = ss.getSheetByName(newName);
    if(existing) ss.deleteSheet(existing);

    const copy = src.copyTo(ss).setName(newName);
    ss.setActiveSheet(copy);
    ss.moveActiveSheet(src.getIndex()+1); // keep copies together
  });
  SpreadsheetApp.flush();
}

// --- POPULATE DELIVERABLE NUMBERS ---
function populateDeliverableNumbers(ss, baseSheetName){
  const prod = ss.getSheetByName("Prod_Data");
  if(!prod) throw new Error("Prod_Data sheet not found!");

  const data = prod.getDataRange().getValues().slice(1); // skip header
  const map = {};

  data.forEach(([num,,code])=>{
    if(num && code){
      (map[code]||(map[code]=[])).push(num);
    }
  });

  Object.keys(map).forEach(k => map[k].sort((a,b)=>a-b));

  Object.keys(map).forEach(code => {
    const sheet = ss.getSheetByName(baseSheetName + "_" + code);
    if(!sheet) return;

    const header = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    const col = header.indexOf("Deliverable num")+1;
    if(!col) return;

    if(sheet.getLastRow()>1) sheet.getRange(2,col,sheet.getLastRow()-1,1).clearContent();

    if(map[code].length){
      sheet.getRange(2,col,map[code].length,1).setValues(map[code].map(n=>[n]));
    }
  });
}

function duplicateSRTTemplate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("SRT");
  if (!sheet) return "SRT sheet not found.";

  const props = PropertiesService.getDocumentProperties();
  const included = (props.getProperty("included") || "")
    .split(",")
    .map(s => s.trim())
    .filter(Boolean);
  if (!included.length) return "No countries included.";

  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  const backgrounds = dataRange.getBackgrounds();

  // Find template rows where column A === "EX"
  const templateRows = [];
  const templateColors = [];
  for (let i = 0; i < values.length; i++) {
    if ((values[i][0] || "").toString().trim() === "EX") {
      templateRows.push(values[i]);
      templateColors.push(backgrounds[i]);
    }
  }
  if (!templateRows.length) return "No EX template rows found.";

  let insertRow = sheet.getLastRow() + 2;
  const allValues = [];
  const allColors = [];

  included.forEach(country => {
    templateRows.forEach((row, idx) => {
      const newRow = [...row];
      newRow[0] = country; // replace EX with country
      if (row[2]) newRow[2] = row[2].replace(/EX/g, country); // replace in col C if needed
      allValues.push(newRow);
      allColors.push(templateColors[idx]);
    });
    // optional spacer
    allValues.push(new Array(templateRows[0].length).fill(""));
    allColors.push(new Array(templateRows[0].length).fill("#ffffff"));
  });

  sheet.insertRows(insertRow, allValues.length);
  sheet.getRange(insertRow, 1, allValues.length, allValues[0].length)
       .setValues(allValues)
       .setBackgrounds(allColors);

  return `SRT template duplicated for ${included.length} country(ies).`;
}

// --- CLEAR STATUS AT BOTTOM OF MENU ---
// --- CLEAR STATUS AFTER FEW SECONDS ---
function clearStatus(delaySeconds = 2){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  //ss.toast("✅ Export completed", "Status", delaySeconds);

  // Wait then clear
  //Utilities.sleep(delaySeconds * 1000);
  //ss.toast("", "Status", 1);
}





function exportDuplicatedSheetsAsCSV(ss, prefix, codes) {
  if (!codes || !codes.length) {
    SpreadsheetApp.getUi().alert("No countries selected for export.");
    return;
  }

  // Normalize codes
  const normalizedCodes = codes.map(c => c.trim().toUpperCase());
  const exportedFiles = [];

  // Generate CSV files in Drive
  ss.getSheets().forEach(sheet => {
    const sheetName = sheet.getName().trim();
    normalizedCodes.forEach(code => {
      const pattern = new RegExp("[_-]" + code + "$", "i");
      if (pattern.test(sheetName)) {
        const csv = sheet.getDataRange().getValues()
          .map(row => row.map(v => {
            if (typeof v === "string" && /[",\n]/.test(v)) return '"' + v.replace(/"/g, '""') + '"';
            return v;
          }).join(","))
          .join("\n");
        const fileName = sheetName + ".csv";
        const file = DriveApp.createFile(fileName, csv, MimeType.PLAIN_TEXT);
        exportedFiles.push({ id: file.getId(), name: fileName });
      }
    });
  });

  // Prepare HTML template
  const template = HtmlService.createTemplateFromFile("exportCSV");
  template.files = exportedFiles;

  SpreadsheetApp.getUi().showModelessDialog(
    template.evaluate().setWidth(650).setHeight(700),
    "Export CSV"
  );
}

function downloadCSV(fileId) {
  const file = DriveApp.getFileById(fileId);
  const content = file.getBlob().getDataAsString();
  const name = file.getName();
  return { content, name };
}



// --- 5) Translation picker ---
function importTranslations() {
  const props = PropertiesService.getDocumentProperties();
  openTranslationPicker(
    props.getProperty("region"),
    props.getProperty("included")
  );
}
function openTranslationPicker(region, includedCsv) {
  const template = HtmlService.createTemplateFromFile("translationPicker");
  template.region = region || "";
  template.includedCountries = (includedCsv || "")
    .split(",")
    .map(c=>c.trim())
    .filter(c=>c);
  const folderInfo = getOrCreateFolder("translations");
  template.folderId   = folderInfo.id;
  template.folderName = folderInfo.name;

  SpreadsheetApp.getUi()
    .showModelessDialog(
      template.evaluate().setWidth(800).setHeight(650),
      "Translation Upload"
    );
}
function getOrCreateFolder(type) {
  const props = PropertiesService.getDocumentProperties();
  const campaignCode = props.getProperty("campaignCode") || "Unknown";
  const region       = props.getProperty("region")       || "Unknown";
  const name = `${campaignCode}_${region}_${type}`;
  const it   = DriveApp.getFoldersByName(name);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(name);
  return { id: folder.getId(), name: folder.getName() };
}

/**
 * Uploads a CSV file to the translations folder and imports it into the
 * "Translations" sheet (overwriting the sheet contents).
 */
function uploadTranslationFile(folderId, content, fileName) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    folder.createFile(fileName, content, MimeType.CSV);

    const rows = Utilities.parseCsv(content);
    const ss   = SpreadsheetApp.getActiveSpreadsheet();
    let sheet  = ss.getSheetByName("Translations");
    if (!sheet) sheet = ss.insertSheet("Translations");
    sheet.clear();
    if (rows.length) {
      sheet.getRange(1,1,rows.length, rows[0].length)
           .setValues(rows);
    }
    return `${fileName} uploaded & ${rows.length} rows imported.`;
  } catch (e) {
    Logger.log("uploadTranslationFile error: " + e.toString());
    return `ERROR: ${e.message || e.toString()}`;
  }
}

function getTranslationFiles(folderId) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const files = folder.getFiles();
    const result = [];

    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName();
      const ext = name.split('.').pop().toLowerCase();
      if (ext === "csv" || ext === "xlsx") {
        result.push({
          id: file.getId(),
          name: name,
          url: file.getUrl()
        });
      }
    }

    return result;
  } catch (e) {
    Logger.log("getTranslationFiles error: " + e.toString());
    return [];
  }
}

function deleteTranslationFilesByIds(ids) {
  try {
    ids.forEach(id => DriveApp.getFileById(id).setTrashed(true));
    return `Deleted ${ids.length} files.`;
  } catch (e) {
    Logger.log("deleteTranslationFilesByIds error: " + e.toString());
    return `ERROR: ${e.message || e.toString()}`;
  }
}

/**
 * Duplicate template rows (starting where column A === "EX") from the
 * Translations sheet for the included countries and preserve background colors.
 */
function duplicateTranslationTemplateForCountries() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Translations");
  if (!sheet) return "Translations sheet not found.";

  const props = PropertiesService.getDocumentProperties();
  const included = (props.getProperty("included") || "")
    .split(",")
    .map(s => s.trim())
    .filter(Boolean);
  if (!included.length) return "No countries included.";

  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  const backgrounds = dataRange.getBackgrounds();

  const templateRows = [];
  const templateColors = [];

  for (let i = 2; i < values.length; i++) {
    if ((values[i][0] || "").toString().trim() === "EX") {
      templateRows.push(values[i]);
      templateColors.push(backgrounds[i]);
    } else {
      break;
    }
  }

  if (!templateRows.length || !templateRows[0].length) return "No EX template rows found.";

  let insertRow = sheet.getLastRow() + 2;
  const allValues = [];
  const allColors = [];

  included.forEach(country => {
    const filledValues = templateRows.map(row => {
      const newRow = [...row];
      newRow[0] = country;
      newRow[2] = row[2] ? row[2].replace(/EX/g, country) : "";
      return newRow;
    });

    allValues.push(...filledValues);
    allColors.push(...templateColors);
    allValues.push(new Array(filledValues[0].length).fill("")); // spacer
    allColors.push(new Array(filledValues[0].length).fill("#ffffff"));
  });

  sheet.insertRows(insertRow, allValues.length);
  const range = sheet.getRange(insertRow, 1, allValues.length, allValues[0].length);
  range.setValues(allValues);
  range.setBackgrounds(allColors);

  return `Translation templates duplicated for ${included.length} countries with formatting preserved.`;
}


// --- 6) SRT picker ---
function importSRTFiles() {
  const props = PropertiesService.getDocumentProperties();
  openSRTPicker(props.getProperty("region"));
}
function openSRTPicker(region) {
  const tmpl = HtmlService.createTemplateFromFile("srtPicker");
  const folderInfo = getOrCreateFolder("srt");

  tmpl.folderId       = folderInfo.id;
  tmpl.folderName     = folderInfo.name;
  tmpl.region         = region || "";
  tmpl.regionProfiles = JSON.stringify(regionProfiles);

  SpreadsheetApp.getUi()
    .showModelessDialog(
      tmpl.evaluate().setWidth(800).setHeight(700),
      "SRT Upload"
    );
}

function uploadSRTFile(folderId, content, fileName) {
  try {
    DriveApp.getFolderById(folderId)
            .createFile(fileName, content, MimeType.PLAIN_TEXT);
    return `${fileName} uploaded.`;
  } catch (e) {
    Logger.log("uploadSRTFile error: " + e.toString());
    return `ERROR: ${e.message || e.toString()}`;
  }
}
function getSRTFiles(folderId) {
  const fdr = DriveApp.getFolderById(folderId);
  const out = [];
  const it  = fdr.getFiles();
  while(it.hasNext()) {
    const f = it.next();
    out.push({ id:f.getId(), name:f.getName(), url:f.getUrl() });
  }
  return out;
}

function deleteSRTFilesByIds(ids) {
  ids.forEach(id => DriveApp.getFileById(id).setTrashed(true));
  return `Deleted ${ids.length} files.`;
}

/**
 * Process selected SRTs and try to populate matching rows in SRT sheet.
 * (keeps original behavior)
 */
function processSelectedSRTs(ids) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("SRT");
  if (!sheet) return "SRT sheet not found.";

  const data = sheet.getDataRange().getValues();
  const props = PropertiesService.getDocumentProperties();
  const includedCountries = (props.getProperty("included") || "")
    .split(",")
    .map(c => c.trim().toUpperCase())
    .filter(Boolean);

  const updates = [];

  ids.forEach(id => {
    const file = DriveApp.getFileById(id);
    const name = file.getName();
    const raw = file.getBlob().getDataAsString();

    // --- Clean SRT lines ---
    const lines = raw.split(/\r?\n/);
    const cleaned = [];
    let firstBlock = true;

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i].trim();
      if (/^\d+$/.test(line)) continue; // skip index numbers
      if (line === "") continue;        // skip blank lines
      if (/^\d{2}:\d{2}:\d{2},\d{3} -->/.test(line)) {
        if (!firstBlock) cleaned.push(""); // blank line before new block
        cleaned.push(line);
        firstBlock = false;
      } else {
        cleaned.push(line);
      }
    }

    const formatted = cleaned.join("\n").trim();

    // --- Extract country and type ---
    const baseName = name.replace(/\.[^.]+$/, ""); // remove extension
    const parts = baseName.split(/[_\s]+/);        // only split on _ or space

    let country = null, type = null;

    parts.forEach(part => {
      if (/^[a-z]{2}(-[a-z]{2})?$/i.test(part)) {
        country = part.toUpperCase();
      }
      if (/^\d{1,2}[A-Za-z]$/i.test(part)) {
        const match = part.match(/^(\d{1,2})([A-Za-z])$/);
        if (match) type = `${match[1]}_${match[2].toUpperCase()}`;
      }
    });

    if (!country || !type) {
      Logger.log(`Skipping file "${name}" — could not extract country/type`);
      return;
    }

    // --- Skip if country not in included list ---
    if (!includedCountries.includes(country)) return;

    // --- Match row in SRT sheet ---
    for (let r = 0; r < data.length; r++) {
      const rowCountry = (data[r][0] || "").toString().trim().toUpperCase();
      const rowType = (data[r][1] || "").toString().trim().toUpperCase();
      if (rowCountry === country && rowType === type) {
        sheet.getRange(r + 1, 4).setValue(formatted); // Column D
        updates.push(name);
        break;
      }
    }
  });

  return `Processed ${updates.length} SRT file${updates.length === 1 ? "" : "s"}.`;
}










/**
 * Accepts CSV content and saves to Drive (plain text) - used by client uploadCSV().
 */
function uploadCSVToDrive(folderId, csvContent, csvName) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const file = folder.createFile(csvName, csvContent, MimeType.PLAIN_TEXT);
    return `${csvName} uploaded successfully.`;
  } catch (e) {
    Logger.log("uploadCSVToDrive error: " + e.toString());
    return `ERROR: ${e.message || e.toString()}`;
  }
}

/**
 * Process CSVs in the translations folder, extracting product entries and
 * writing matches into the Translations sheet. (Clean single implementation)
 */





function processSelectedTranslationCSVs(ids) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Translations");
  const data = sheet.getDataRange().getValues();

  let processedCount = 0;

  ids.forEach(id => {
    const file = DriveApp.getFileById(id);
    const content = file.getBlob().getDataAsString();
    const rows = Utilities.parseCsv(content);

    const headerRow = rows[1]; // row 2 in CSV
    const countryCols = {};

    headerRow.forEach((val, i) => {
  if (/^[a-z]{2}-[A-Z]{2}$/.test(val)) {
    const shortCode = val.split("-")[1]; // Region, e.g. PL, CH

    if (countryCols[shortCode]) {
      // Already exists → store full code instead
      countryCols[val] = i;   // e.g. "de-CH"
    } else {
      countryCols[shortCode] = i;
    }
  }
});



    Object.entries(countryCols).forEach(([countryCode, colIndex]) => {
      const productMap = {}; // key: code → { name, price }

      for (let r = 2; r < rows.length - 5; r += 6) {
        const anchorCell = rows[r][colIndex];
        const matches = anchorCell && [...anchorCell.matchAll(/\b(\d{10})\b/g)];
        if (!matches.length) continue;

        const name = rows[r + 4]?.[colIndex] || "";
        let price = rows[r + 5]?.[colIndex] || "";
        price = price.replace(/[A-Za-z]/g, "").trim();

        matches.forEach(m => {
          productMap[m[1]] = { name, price };
        });
      }

      for (let t = 0; t < data.length; t++) {
        const rowCountry = (data[t][0] || "").toUpperCase();
        if (rowCountry !== countryCode) continue;

        const code1 = (data[t][9] || "").toString().match(/\b(\d{10})\b/); // column J
        const code2 = (data[t][10] || "").toString().match(/\b(\d{10})\b/); // column K

        if (code1 && productMap[code1[1]]) {
          sheet.getRange(t + 1, 5).setValue(productMap[code1[1]].name);  // Product → E
          sheet.getRange(t + 1, 6).setValue(productMap[code1[1]].price); // Price → F
          processedCount++;
        }

        if (code2 && productMap[code2[1]]) {
          sheet.getRange(t + 1, 7).setValue(productMap[code2[1]].name);  // Product2 → G
          sheet.getRange(t + 1, 8).setValue(productMap[code2[1]].price); // Price2 → H
          processedCount++;
        }
      }
    });
  });

  return `Processed ${processedCount} product entr${processedCount === 1 ? "y" : "ies"} from CSV file${processedCount === 1 ? "" : "s"}.`;
}












function uploadAndConvertXLSX(folderId, base64Data, originalName) {
  try {
    const decoded = Utilities.base64Decode(base64Data.split(',')[1]);
    const blob = Utilities.newBlob(decoded, MimeType.MICROSOFT_EXCEL, originalName);
    const folder = DriveApp.getFolderById(folderId);
    folder.createFile(blob); // ✅ this alone confirms upload
    return `${originalName} uploaded successfully.`;
  } catch (e) {
    Logger.log("uploadAndConvertXLSX error: " + e.toString());
    return `ERROR: ${e.message || e.toString()}`;
  }
}

function testFolderAccess() {
  const folder = DriveApp.getFolderById('1a2b3cYourActualFolderIDHere');
  Logger.log("Folder name: " + folder.getName());
}
