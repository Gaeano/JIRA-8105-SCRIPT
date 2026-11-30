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
    generatePermitFromTemplate(issueKey);

    return jsonResponse({ status: 'success', issueKey, sheet: sheetName});

  } catch(err) {
    console.error('doPost error:', err);
    return jsonResponse({ status: 'error', message: err instanceof Error ? err.message : String(err)});
  }
}

// Jira issue type name (lowercase) -> sheet tab.
// Invoice and Peza Permit both land in the parent sheet.
// An unrecognised type throws an error that includes the actual name.
const ISSUE_TYPE_TO_SHEET = {
  "invoice":     SHEETS.PARENT,
  "peza permit": SHEETS.PARENT,
  "laptop":      SHEETS.LAPTOP,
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
  fieldMap.forEach(field => {
    if (field.key === "row_hash") {
      hashColIndex = field.col;
      rowData[field.col] = ""; // Placeholder for now; will compute after core values are collected
      return;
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
    appendRow(sheetName, rowData);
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

  sheet.getRange(existingRowIndex + 1, 1, 1, rowData.length).setValues([rowData]);
  console.log(`[${sheetName}] Updated row for ${issueData.key} (new hash: ${newHash})`);
}


function generatePermitFromTemplate(parentIssueKey){
  const templateID = PROPS.TEMPLATE_DOC_ID;
  const outputFolderId = PROPS.OUTPUT_FOLDER_ID;

  const templateFile = DriveApp.getFileById(templateID);
  const outputFolder = DriveApp.getFolderById(outputFolderId);
  const newFile = templateFile.makeCopy(`Peza Permit - ${parentIssueKey}`, outputFolder);

  const doc = DocumentApp.openById(newFile.getId());
  const body = doc.getBody(); 

  body.replaceText("{{item_name}}", "jules gay");

  doc.saveAndClose();

}

/** HELPERS */
function jsonResponse(obj){ return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

// Late filing = Date Received falls in a year before the current year (Manila time).
// Jira date fields arrive as "YYYY-MM-DD", so the year is read from the string
// directly to avoid timezone shifts. Empty dates are not flagged.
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

function appendRow(sheetName, rowData){
  getSheet(sheetName).appendRow(rowData);
}

function writeToCell(sheetName, rowIndex, colIndex, value){
  getSheet(sheetName).getRange(rowIndex + 1, colIndex + 1).setValue(value);
}

function testLocal() {
  const issueKey = 'SI-17';
  const issue = fetchJiraIssue(issueKey);
  console.log('Connection OK (200)');

  populateSheetWithIssueData(issue, sheetNameForIssue(issue));

}