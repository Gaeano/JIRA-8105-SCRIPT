const PROPS = PropertiesService.getScriptProperties().getProperties();

const SPREADSHEET_ID = "1lyuhh9mCiHX1L0rkB4JjLD3lnssbAf6mTlcc2clMm50";

const SHEETS = {
  PARENT: "parent item",
  LAPTOP: "machine details",
  ADDONS: "add-ons"
}

const METADATA_KEYS = new Set([
  "doc_generated",
  "doc_generated_at",
  "generated_doc_url",
  "subtasks_ready",
  "last_synced_at",
  "sync_error",
  "row_hash"
])

const DOC_CONFIG = {
  FONT: 'Times New Roman',
  DESC_SIZE: 6.5,
  BATCH_GAP_PT: 6,
  MAX_ITEMS_PT: 160,    
  SN_LABEL: 'S/N:',
  KEEP_CENTAVOS_WHEN_ZERO: false,
  TIMEZONE: 'Asia/Manila'
};

// Jira field that receives the generated Google Doc link (looked up by name, not ID)
const JIRA_DOC_LINK_FIELD_NAME = "Generated Doc Link";

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);

    if (payload.token !== PROPS.WEBHOOK_SECRET) return jsonResponse({ status: 'error', message: 'unauthorized'});
    
    const issueKey = payload.issueKey;
    if (!issueKey) return jsonResponse({ status: 'error', message: 'missing issue key'});

    console.log('Webhook received for issueKey:', issueKey);

    const issue = fetchJiraIssue(issueKey);
    const sheetName = sheetNameForIssue(issue);
    populateSheetWithIssueData(issue, sheetName);

    let docUrl = "";

   if (sheetName === SHEETS.PARENT) {
      const subtasks = issue.fields?.subtasks || [];
      const laptopIssues = [];
      const addonIssues = [];

      subtasks.forEach(sub => {
        const fullSub = fetchJiraIssue(sub.key);
        const subSheet = sheetNameForIssue(fullSub);
        populateSheetWithIssueData(fullSub, subSheet);

        if (subSheet === SHEETS.LAPTOP) laptopIssues.push(fullSub);
        if (subSheet === SHEETS.ADDONS) addonIssues.push(fullSub);
      });

      // 3. Check if a permit Doc was already generated for this parent to prevent duplicates
      const parentRowIndex = findRowByIssueKey(SHEETS.PARENT, issue.key);
      const parentRow = getSheetData(SHEETS.PARENT)[parentRowIndex];
      const alreadyGenerated = parentRow[8] === true || parentRow[8] === "TRUE";

      if (!alreadyGenerated) {
        // Resolve columns before creating the doc, so a missing header can't leave an unrecorded doc
        const docGeneratedCol = findColumnByHeader_(SHEETS.PARENT, "doc_generated");
        const docUrlCol = findColumnByHeader_(SHEETS.PARENT, "generated_doc_url");

        const newDocFile = generatePermitFromTemplate(issue.key);
        populatePermitDoc(newDocFile.getId(), issue, laptopIssues, addonIssues);

        docUrl = newDocFile.getUrl();
        // Record in the sheet first: if the Jira update fails, a retry won't create a duplicate doc
        writeToCell(SHEETS.PARENT, parentRowIndex, docGeneratedCol, true);
        writeToCell(SHEETS.PARENT, parentRowIndex, 9, new Date()); // doc_generated_at
        writeToCell(SHEETS.PARENT, parentRowIndex, docUrlCol, docUrl);
        writeDocUrlToJira(issue.key, docUrl);
        console.log(`[${SHEETS.PARENT}] Generated and populated PEZA Permit for ${issue.key}: ${docUrl}`);
      } else {
        docUrl = parentRow[10] || null;
        console.log(`[${SHEETS.PARENT}] Doc already generated for ${issue.key}. Skipping doc creation.`);
      }
    }

    return jsonResponse({ status: 'success', issueKey, sheet: sheetName, docUrl });

  } catch (err) {
    console.error('doPost error:', err);
    return jsonResponse({ status: 'error', message: err instanceof Error ? err.message : String(err) });
  }
}

// Jira issue type name (lowercase) -> sheet tab.
// Invoice and Peza Permit both land in the parent sheet.
// An unrecognised type throws an error that includes the actual name.
const ISSUE_TYPE_TO_SHEET = {
  "invoice":     SHEETS.PARENT,
  "peza permit": SHEETS.PARENT,
  "machine details":      SHEETS.LAPTOP,
  "add-on":      SHEETS.ADDONS,
  "add-ons":     SHEETS.ADDONS
};

function sheetNameForIssue(issue) {
  const typeName = issue.fields?.issuetype?.name;
  const sheetName = ISSUE_TYPE_TO_SHEET[String(typeName || "").trim().toLowerCase()];
  if (!sheetName) throw new Error(`No sheet mapped for issue type "${typeName}" (issue ${issue.key})`);
  return sheetName;
}

function fetchJiraIssue(issueKey) {
  const url = `${PROPS.JIRA_DOMAIN}/rest/api/3/issue/${encodeURIComponent(issueKey)}`;
  const authHeader = `Basic ` + Utilities.base64Encode(`${PROPS.JIRA_EMAIL}:${PROPS.JIRA_API_TOKEN}`);

  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: {
      'Authorization': authHeader,
      'Accept': 'application/json'
    },
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  if (code !== 200) {
    throw new Error(`Jira fetch failed for ${issueKey}: HTTP ${code} - ${response.getContentText()}`);
  }
  return JSON.parse(response.getContentText());
}

// Jira rich-text (ADF) fields arrive as objects; plain text fields as strings.
// Returns plain text either way so callers can safely split/trim.
function toPlainText(val) {
  if (val === null || val === undefined) return "";
  if (typeof val === 'string') return val;
  if (Array.isArray(val)) return val.map(toPlainText).join(", ");
  if (typeof val === 'object') {
    if (val.type === 'text') return val.text || "";
    if (val.type === 'hardBreak') return "\n";
    const inner = (val.content || []).map(toPlainText).join("");
    // separate block nodes (paragraphs, list items) with newlines
    return ['paragraph', 'listItem', 'heading'].includes(val.type) ? inner + "\n" : inner;
  }
  return String(val);
}

//inside the parent function it should have an if else function of what issue type in order to populate the correct sheet tab
function populateSheetWithIssueData(issueData, sheetName) {
  const sheet = getSheet(sheetName);
  const existingRowIndex = findRowByIssueKey(sheetName, issueData.key);

  // Match sheetName ("parent item") back to its key in SHEETS ("PARENT")
  const mapKey = Object.keys(SHEETS).find(k => SHEETS[k] === sheetName);
  const fieldMap = FIELD_MAPS[mapKey];
  if (!fieldMap) throw new Error(`No field map found for sheet: ${sheetName}`);

  // 2. Build the row array in exact column order using each field's extract() function
  const rowData = [];
  const coreValues = [];
  let hashColIndex = -1;
  let summaryColIndex = -1; // [ADDED] Track summary column to preserve leading zeros

  fieldMap.forEach(field => {
    if (field.key === "row_hash") {
      hashColIndex = field.col;
      rowData[field.col] = ""; // Placeholder for now; will compute after core values are collected
      return;
    }

    if (field.key === "summary") {
      summaryColIndex = field.col; // [ADDED]
    }

    let val = field.extract(issueData);

    // handle arrays with multiple select options
    if (Array.isArray(val)) {
      val = val
        .map(item => (item && typeof item === 'object' ? (item.value ?? item.name ?? JSON.stringify(item)) : item))
        .filter(Boolean)
        .join(', ');
    } 
    // 2. Handle Single Objects (e.g., Jira Single-Select or User/Asset objects)
    else if (val && typeof val === 'object' && !(val instanceof Date)) {
      val = val.value ?? val.name ?? JSON.stringify(val);
    }

    // [ADDED] Keep summary strictly as a string so leading zeros are never dropped
    if (field.key === "summary" && val !== null && val !== undefined) {
      val = String(val).trim();
    }

    rowData[field.col] = val ?? "";

    //get the columns that are not inside the metaData set
    if (!METADATA_KEYS.has(field.key)) {
      coreValues.push(rowData[field.col]);
    }
  });

  // Compute the row hash based on core values and store it in the designated column
  const newHash = computeRowHash(coreValues);
  if (hashColIndex !== -1) {
    rowData[hashColIndex] = newHash;
  }

  // 3. Insert if new, or overwrite the existing row in one batch write
  if (existingRowIndex === -1) {
    
    const targetRow = sheet.getLastRow() + 1;
    if (summaryColIndex !== -1) {
      sheet.getRange(targetRow, summaryColIndex + 1).setNumberFormat("@");
    }
    sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    console.log(`[${sheetName}] Appended new row for ${issueData.key}`);
    return;
  } 
  
  //get existing rowhash
  const existingRow = getSheetData(sheetName)[existingRowIndex];
  const existingHash = hashColIndex !== -1 ? existingRow[hashColIndex] : "";

  //compare the newly computed hash and the existing hash to see if there are any changes
  if (existingHash === newHash) {
    console.log(`[${sheetName}] No changes for ${issueData.key} (hash unchanged). Skipping.`);
    return;
  }

  if (sheetName === SHEETS.PARENT) {
    rowData[8] = existingRow[8];   // doc_generated
    rowData[9] = existingRow[9];   // doc_generated_at
    rowData[10] = existingRow[10]; // generated_doc_url
    rowData[11] = existingRow[11]; // subtasks_ready
  }

  // [ADDED] Format summary cell as Plain Text before overwriting so leading zeros stay intact
  if (summaryColIndex !== -1) {
    sheet.getRange(existingRowIndex + 1, summaryColIndex + 1).setNumberFormat("@");
  }
  sheet.getRange(existingRowIndex + 1, 1, 1, rowData.length).setValues([rowData]);
  console.log(`[${sheetName}] Updated row for ${issueData.key} (new hash: ${newHash})`);
}


function generatePermitFromTemplate(parentIssueKey){
  const templateID = PROPS.TEMPLATE_DOC_ID;
  const outputFolderId = PROPS.OUTPUT_FOLDER_ID;

  const templateFile = DriveApp.getFileById(templateID);
  const outputFolder = DriveApp.getFolderById(outputFolderId);

  return templateFile.makeCopy(`${parentIssueKey}`, outputFolder);

}

function populatePermitDoc(docId, parentIssue, laptopIssues = [], addonIssues = []) {
  const doc = DocumentApp.openById(docId);
  const body = doc.getBody();

  // Helper to unwrap Jira dropdowns, arrays, and rich-text (ADF) objects
  const formatField = (val) => {
    if (val === null || val === undefined) return "";
    if (Array.isArray(val)) {
      return val
        .map(item => (item && typeof item === 'object' ? (item.value ?? item.name ?? toPlainText(item)) : item))
        .filter(Boolean)
        .join(', ');
    }
    if (typeof val === 'object') {
      return val.value ?? val.name ?? toPlainText(val).trim();
    }
    return String(val).trim();
  };

  const toNum = (val, fallback = 0) => {
    const n = parseFloat(String(val ?? '').replace(/,/g, ''));
    return isNaN(n) ? fallback : n;
  };

  const items = [];
  let computedTotal = 0;

  laptopIssues.forEach(laptop => {
    const l = extractByFieldMap_(laptop, 'LAPTOP');
    const qty = toNum(l.quantity, 1);
    const unitPrice = toNum(l.unit_price, 0);
    const amount = Math.round ((qty * unitPrice + Number.EPSILON) * 100) / 100;
    computedTotal += amount;

    const lines = [formatField(l.summary).toUpperCase()].filter(Boolean);
    const specs = [
      formatField(l.processor),
      formatField(l.ram),
      formatField(l.storage),
      formatField(l.graphics),
      formatField(l.display),
      formatField(l.os),
      formatField(l["Computer Peripherals"]),
    ].filter(Boolean);

    specs.forEach(s => lines.push(s.toUpperCase()));

    const serials = formatField(l.serial_numbers);
    if (serials) lines.push(`${DOC_CONFIG.SN_LABEL} ${serials}`);

    items.push({
      lines,
      qty: String(qty),
      unit: formatField(l.item_type).toUpperCase(),
      price: formatPeso_(unitPrice),
      amt: formatPeso_(amount),
    });
  });

  addonIssues.forEach(addon => {
    const a = extractByFieldMap_(addon, 'ADDONS');
    const qty = toNum(a.quantity, 1);
    const unitPrice = toNum(a.unit_price, 0);
    const amount = Math.round((qty * unitPrice + Number.EPSILON) * 100) / 100;
    computedTotal += amount;

    items.push({
      lines: [formatField(a.summary).toUpperCase()],
      qty: String(qty),
      unit: formatField(a.item_type).toUpperCase(),
      price: formatPeso_(unitPrice),
      amt: formatPeso_(amount)
    });
  });

  const table = findTableWith_(body, '{{ITEM_DESC}}');
  const tIdx = findRowIndex_(table, '{{ITEM_DESC}}');
  const tmplRow = table.getRow(tIdx).copy();

  items.forEach((_, i) => table.insertTableRow(tIdx + i, tmplRow.copy()));
  table.removeRow(tIdx + items.length);

  items.forEach((it, i) => {
    const row = table.getRow(tIdx + i);
    writeCell_(row.getCell(1), it.lines, DOC_CONFIG.DESC_SIZE, DOC_CONFIG.BATCH_GAP_PT);
    writeCell_(row.getCell(2), [it.qty], 10, 0);
    writeCell_(row.getCell(3), [it.unit], 8, 0);
    writeCell_(row.getCell(4), [it.price], 8, 0);
    writeCell_(row.getCell(5), [it.amt], 7.5, 0);
  });

  let usedPt = 0;
  items.forEach(it => {
    const wrappedLines = it.lines.reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / 45)), 0);
    usedPt += (wrappedLines * DOC_CONFIG.DESC_SIZE * 1.2) + DOC_CONFIG.BATCH_GAP_PT;
  });

  const spacerIdx = findRowIndex_(table, '{{SPACER}}');
  const spacerRow = table.getRow(spacerIdx);
  spacerRow.replaceText('\\{\\{SPACER\\}\\}', '');
  spacerRow.setMinimumHeight(Math.max(0, Math.round(DOC_CONFIG.MAX_ITEMS_PT - usedPt)));

  // Parent fields
  const p = extractByFieldMap_(parentIssue, 'PARENT');
  const totalVal = (p.total_price !== null && p.total_price !== undefined && p.total_price !== "")
    ? toNum(p.total_price, computedTotal)
    : computedTotal;

  const supplierText = [
    formatField(p.supplier_name),
    formatField(p.supplier_address)
  ].filter(Boolean).join(', ').toUpperCase();

  const receivedIso = p.date_received ? String(p.date_received).slice(0, 10) : '';
  const dateText = /^\d{4}-\d{2}-\d{2}$/.test(receivedIso) ? formatLongDate_(receivedIso) : '';

  replacePlaceholder_(body, 'TOTAL', formatPeso_(totalVal));
  replacePlaceholder_(body, 'SI_NO', formatField(p.summary));
  replacePlaceholder_(body, 'LATE_FILING', p.is_late_filing ? 'LATE FILING' : '');
  replacePlaceholder_(body, 'SUPPLIER', supplierText);
  replacePlaceholder_(body, 'DATE', dateText);  

  doc.saveAndClose();
}

/** HELPERS */
function jsonResponse(obj){ return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

function isLateFiling(dateReceived){
  if (!dateReceived) return false;
  const receivedYear = Number(String(dateReceived).slice(0, 4));
  const currentYear = Number(Utilities.formatDate(new Date(), "Asia/Manila", "yyyy"));
  return receivedYear < currentYear;
}

// ============ ROW HASHING
function computeRowHash(values) {
  const normalized = values
    .map(val => {
      if (val === null || val === undefined) return "";
      if (val instanceof Date) return val.toISOString();
      return String(val).trim();
    })
    .join("|");

  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, normalized);
  return digest
    .map(byte => (byte < 0 ? byte + 256 : byte).toString(16).padStart(2, "0"))
    .join("");
}

// ============ FOR SHEETS

//get sheets
function getSheet(sheetName){
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
  if(!sheet) throw new Error(`Sheet not found "${sheetName}"`);
  return sheet;
}

//get the data of the sheet 
function getSheetData(sheetName){
  return getSheet(sheetName).getDataRange().getValues();
}

//find the row using the issue key to pull data
function findRowByIssueKey(sheetName, issueKey){
  const data = getSheetData(sheetName);
  return data.findIndex(row => row[0] === issueKey);
}

function writeToCell(sheetName, rowIndex, colIndex, value){
  getSheet(sheetName).getRange(rowIndex + 1, colIndex + 1).setValue(value);
}

// 0-based column index of a header in row 1 (ignores case, and treats spaces like underscores)
function findColumnByHeader_(sheetName, headerName){
  const normalize = h => String(h).trim().toLowerCase().replace(/\s+/g, "_");
  const index = getSheetData(sheetName)[0].map(normalize).indexOf(normalize(headerName));
  if (index === -1) throw new Error(`Header "${headerName}" not found in sheet "${sheetName}"`);
  return index;
}

// ============ FOR JIRA WRITE-BACK
function writeDocUrlToJira(issueKey, docUrl){
  if (!issueKey) throw new Error(`writeDocUrlToJira called without an issue key (got "${issueKey}")`);
  const domain = String(PROPS.JIRA_DOMAIN || "").trim().replace(/^https?:\/\//i, "").replace(/\/+$/, "");
  if (!domain || !PROPS.JIRA_EMAIL || !PROPS.JIRA_API_TOKEN) {
    throw new Error("Missing JIRA_DOMAIN, JIRA_EMAIL or JIRA_API_TOKEN script property");
  }

  const issueUrl = `https://${domain}/rest/api/2/issue/${encodeURIComponent(issueKey)}`;
  const headers = {
    'Authorization': 'Basic ' + Utilities.base64Encode(`${PROPS.JIRA_EMAIL}:${PROPS.JIRA_API_TOKEN}`),
    'Accept': 'application/json'
  };

  const metaResponse = UrlFetchApp.fetch(`${issueUrl}/editmeta`, {
    method: 'get',
    headers,
    muteHttpExceptions: true
  });
  const metaCode = metaResponse.getResponseCode();
  if (metaCode !== 200) {
    throw new Error(`Jira editmeta failed for ${issueKey}: HTTP ${metaCode} - ${metaResponse.getContentText()}`);
  }

  const fields = JSON.parse(metaResponse.getContentText()).fields || {};
  const target = JIRA_DOC_LINK_FIELD_NAME.toLowerCase();
  const fieldId = Object.keys(fields).find(id => String(fields[id].name || "").trim().toLowerCase() === target);
  if (!fieldId) {
    throw new Error(`Field "${JIRA_DOC_LINK_FIELD_NAME}" not found on ${issueKey}: HTTP ${metaCode} - ${metaResponse.getContentText()}`);
  }

  const putResponse = UrlFetchApp.fetch(issueUrl, {
    method: 'put',
    headers,
    contentType: 'application/json',
    payload: JSON.stringify({ fields: { [fieldId]: docUrl } }),
    muteHttpExceptions: true
  });
  const putCode = putResponse.getResponseCode();
  if (putCode !== 204) {
    throw new Error(`Jira update failed for ${issueKey}: HTTP ${putCode} - ${putResponse.getContentText()}`);
  }
}

// Manual test: replace the placeholder with a real invoice issue key before running.
// This overwrites that issue's "Generated Doc Link" with the dummy URL.
function testDocLink(){
  const issueKey = 'SI-0';
  writeDocUrlToJira(issueKey, 'https://docs.google.com/document/d/DUMMY_DOC_ID/edit');
  console.log(`Doc link written to ${issueKey}`);
}

// Run once from the editor to install the edit trigger (safe to run again).
function setupDocUrlTrigger(){
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'onDocUrlEdit')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onDocUrlEdit').forSpreadsheet(SPREADSHEET_ID).onEdit().create();
}

// Pushes manually edited or pasted generated_doc_url cells to Jira.
// Script writes don't fire edit triggers; doPost calls writeDocUrlToJira itself.
function onDocUrlEdit(e){
  const range = e.range;
  if (range.getSheet().getName() !== SHEETS.PARENT) return;

  const urlCol = findColumnByHeader_(SHEETS.PARENT, "generated_doc_url");
  if (urlCol + 1 < range.getColumn() || urlCol + 1 > range.getLastColumn()) return;

  const keyCol = findColumnByHeader_(SHEETS.PARENT, "jira_issue_key");
  const data = getSheetData(SHEETS.PARENT);
  const errors = [];

  // A paste can cover several rows; rowIndex 0 is the header
  // Sheet row r is data[r - 1]; getLastRow() is inclusive, so the loop must run to getLastRow() - 1
  for (let rowIndex = Math.max(1, range.getRow() - 1); rowIndex <= range.getLastRow() - 1; rowIndex++) {
    const issueKey = String(data[rowIndex]?.[keyCol] ?? "").trim();
    const docUrl = String(data[rowIndex]?.[urlCol] ?? "").trim();
    if (!issueKey || !docUrl.startsWith("https://")) continue;

    try {
      writeDocUrlToJira(issueKey, docUrl);
      console.log(`Doc link written to ${issueKey}`);
    } catch (err) {
      errors.push(err);
    }
  }

  if (errors.length) throw new Error(errors.join("\n"));
}

function extractByFieldMap_(issue, mapKey) {
  const data = {};
  FIELD_MAPS[mapKey].forEach(field => {
    data[field.key] = field.extract(issue);
  });
  return data;
}

function formatPeso_(n) {
  const neg = n < 0;
  let s = Math.abs(n).toFixed(2);
  if (!DOC_CONFIG.KEEP_CENTAVOS_WHEN_ZERO && /\.00$/.test(s)) s = s.slice(0, -3);
  const parts = s.split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (neg ? '-' : '') + 'P' + parts.join('.');
}

function replacePlaceholder_(container, key, value) {
  const safe = String(value ?? '').replace(/[\\$]/g, '\\$&');
  container.replaceText('\\{\\{' + key + '\\}\\}', safe);
}

function findTableWith_(body, marker) {
  const tables = body.getTables();
  for (let i = 0; i < tables.length; i++) {
    if (tables[i].getText().indexOf(marker) !== -1) return tables[i];
  }
  return null;
}

function findRowIndex_(table, marker) {
  for (let r = 0; r < table.getNumRows(); r++) {
    if (table.getRow(r).getText().indexOf(marker) !== -1) return r;
  }
  throw new Error('Template row not found: ' + marker);
}

function writeCell_(cell, lines, size, gapAfterLast) {
  cell.clear();
  cell.setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(0).setPaddingRight(0);
  lines.forEach((line, i) => {
    const p = i === 0 ? cell.getChild(0).asParagraph() : cell.appendParagraph('');
    p.setText(line);
    p.setFontFamily(DOC_CONFIG.FONT).setFontSize(size).setBold(true).setLineSpacing(1)
      .setSpacingBefore(0).setSpacingAfter(i === lines.length - 1 ? gapAfterLast : 0)
      .setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  });
}

function formatLongDate_(iso) {
  const M = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];
  const p = iso.split('-').map(Number);
  return `${M[p[1] - 1]} ${String(p[2]).padStart(2, '0')}, ${p[0]}`;
}

function testLocal() {
  const issueKey = 'SI-17';
  const issue = fetchJiraIssue(issueKey);
  console.log('Connection OK (200)');

  populateSheetWithIssueData(issue, sheetNameForIssue(issue));
}