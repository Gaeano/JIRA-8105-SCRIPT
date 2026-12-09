const PROPS = PropertiesService.getScriptProperties().getProperties();

const SPREADSHEET_ID = "1lyuhh9mCiHX1L0rkB4JjLD3lnssbAf6mTlcc2clMm50";

const SHEETS = {
  PARENT: "parent item",
  LAPTOP: "machine details",
  ADDONS: "add-ons"
}

const PARENT_COLS = {
  IS_LATE_FILING: 7,
  DOC_GENERATED: 8,
  DOC_GENERATED_AT: 9,
  GENERATED_DOC_URL: 10,
  SUBTASKS_READY: 11,
  LAST_SYNCED_AT: 12,
  SYNC_ERROR: 13,
  ROW_HASH: 14,
  VERSION: 15
};

const METADATA_KEYS = new Set([
  "doc_generated",
  "doc_generated_at",
  "generated_doc_url",
  "subtasks_ready",
  "last_synced_at",
  "sync_error",
  "row_hash",
  "version"
])

const DOC_CONFIG = {
  TABLE_FONT: 'Arial',
  TABLE_SIZE: 6.5,
  OUTSIDE_FONT: 'Times New Roman',
  SUPPLIER_SIZE: 8,
  DATE_SIZE: 9,
  GROUP_GAP_PT: 7.5, 
  COMPACT_GAP_PT: 3, 
  FIXED_BOX_HEIGHT_PT: null,
  MAX_LINES: 23,
  EST_CHARS_PER_LINE: 60,
  ITEMS_ANCHOR: '{{ITEMS_ANCHOR}}',
  SN_LABEL: 'Serial Number:',
  KEEP_CENTAVOS_WHEN_ZERO: false,
  HIDE_BORDERS: true, 
  STRICT_SN_VALIDATION: false,
  TIMEZONE: 'Asia/Manila'
};

const ISSUE_TYPE_TO_SHEET = {
  "invoice":     SHEETS.PARENT,
  "peza permit": SHEETS.PARENT,
  "machine details":      SHEETS.LAPTOP,
  "add-on":      SHEETS.ADDONS,
  "add-ons":     SHEETS.ADDONS
};

let cachedSpreadsheet_ = null;

const LOCK_TIMEOUT_MS = 4 * 60 * 1000;

const JIRA_DOC_LINK_FIELD_NAME = "Generated Doc Link";

// how long an issue must go without a new webhook before its doc is generated (set to 1 for testing)
const DEBOUNCE_MINUTES = 2;
const PENDING_PREFIX = "PENDING_";
const FULFILLED_STATUS = "Fulfilled";
// stop picking up new entries after this long so one run stays under the 6-minute limit
const QUEUE_RUN_BUDGET_MS = 4 * 60 * 1000;

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents); //fetches the entire thing and does not hold the details needed (tells us what specific issue to look at)

    if (payload.token !== PROPS.WEBHOOK_SECRET) return jsonResponse({ status: 'error', message: 'unauthorized'});

    const rawIssueKey = payload.parentKey
      || payload.issue?.fields?.parent?.key
      || payload.issueKey
      || payload.issue?.key;
    const issueKey = String(rawIssueKey || '').trim();

    if (!issueKey) {
      console.error('doPost rejected: missing issue key. Top-level payload keys:', Object.keys(payload));
      return jsonResponse({ status: 'error', message: 'missing issue key' });
    }

    console.log('Webhook received for issueKey:', issueKey);
    // queue it; processQueue generates once the issue has been quiet for DEBOUNCE_MINUTES
    PropertiesService.getScriptProperties().setProperty(PENDING_PREFIX + issueKey, String(Date.now()));

    return jsonResponse({ status: 'success', issueKey, queued: true });

  } catch (err) {
    console.error('doPost error:', err);
    return jsonResponse({ status: 'error', message: err instanceof Error ? err.message : String(err) });
  }
}

// one run at a time, so overlapping webhooks can't duplicate rows, docs or versions
function processIssue(issueKey) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    throw new Error(`Timed out waiting for another sync to finish; ${issueKey} was not processed`);
  }

  try {
    return processIssueLocked_(issueKey);
  } finally {
    // commit pending sheet writes before the next run reads them
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

function processQueue() {
  const startedAt = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    console.warn('processQueue: another run holds the lock; will retry on the next trigger');
    return;
  }

  try {
    const props = PropertiesService.getScriptProperties();
    const cutoff = Date.now() - DEBOUNCE_MINUTES * 60 * 1000;
    const all = props.getProperties();

    const due = Object.keys(all)
      .filter(name => name.startsWith(PENDING_PREFIX) && Number(all[name]) <= cutoff)
      .sort((a, b) => Number(all[a]) - Number(all[b]));

    const processedTargets = new Set();

    for (const name of due) {
      if (Date.now() - startedAt > QUEUE_RUN_BUDGET_MS) {
        console.log('processQueue: time budget used; remaining entries wait for the next run');
        break;
      }

      const issueKey = name.slice(PENDING_PREFIX.length);
      const queuedAt = all[name];

      try {
        let issue = fetchJiraIssue(issueKey);
        let targetKey = issueKey;

        const parentKey = String(issue.fields?.parent?.key || "").trim();
        if (parentKey) {
          console.log(`processQueue: ${issueKey} is a subtask of ${parentKey}; resolving to parent`);
          targetKey = parentKey;
          if (!processedTargets.has(targetKey)) {
            issue = fetchJiraIssue(targetKey);
          }
        }

        if (processedTargets.has(targetKey)) {
          console.log(`processQueue: ${targetKey} already processed in this batch; skipping duplicate`);
          continue;
        }

        const status = String(issue.fields?.status?.name || "").trim();

        if (status.toLowerCase() === FULFILLED_STATUS.toLowerCase()) {
          const result = processIssueLocked_(targetKey);
          SpreadsheetApp.flush();
          processedTargets.add(targetKey);
          console.log(`processQueue: generated for ${targetKey}:`, JSON.stringify(result));
        } else {
          console.log(`processQueue: ${targetKey} is "${status}", not ${FULFILLED_STATUS}; dropping it`);
        }
      } catch (err) {
        console.error(`processQueue: failed for ${issueKey}:`, err);
      } finally {
        if (props.getProperty(name) === queuedAt) props.deleteProperty(name);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function setupQueueTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processQueue')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(1).create();
}

function processIssueLocked_(issueKey) {
  const issue = fetchJiraIssue(issueKey);
  const sheetName = sheetNameForIssue(issue);
  const parentResult = populateSheetWithIssueData(issue, sheetName);

  let docUrl = "";
  let versionLabel = "";
  let warnings = [];

  if (sheetName !== SHEETS.PARENT) {
    return { sheet: sheetName, docUrl, version: versionLabel, warning: "" };
  }

  const subtasks = (issue.fields?.subtasks || []).slice().sort((a, b) => a.key.localeCompare(b.key));
  const laptopIssues = [];
  const addonIssues = [];
  let anySubtaskChanged = false;

  subtasks.forEach(sub => {
    const fullSub = fetchJiraIssue(sub.key);
    const subSheet = sheetNameForIssue(fullSub);
    const subResult = populateSheetWithIssueData(fullSub, subSheet);

    if (subResult.changed) anySubtaskChanged = true;
    if (subSheet === SHEETS.LAPTOP) laptopIssues.push(fullSub);
    if (subSheet === SHEETS.ADDONS) addonIssues.push(fullSub);
  });

  const parentSheet = getSheet(SHEETS.PARENT);
  const parentRowIndex = parentResult.rowIndex;
  const parentColCount = Math.max(FIELD_MAPS.PARENT.length, PARENT_COLS.VERSION + 1);
  const parentRow = parentSheet.getRange(parentRowIndex + 1, 1, 1, parentColCount).getValues()[0];

  const alreadyGenerated = isTrue_(parentRow[PARENT_COLS.DOC_GENERATED]);
  const currentVersion = parseInt(String(parentRow[PARENT_COLS.VERSION] || "0").replace(/^v/i, ""), 10) || 0;
  const shouldGenerate = !alreadyGenerated || parentResult.changed || anySubtaskChanged;

  if (!shouldGenerate) {
    docUrl = parentRow[PARENT_COLS.GENERATED_DOC_URL] || "";
    versionLabel = parentRow[PARENT_COLS.VERSION] || `v${currentVersion}`;
    console.log(`[${SHEETS.PARENT}] No changes detected for ${issue.key} (${versionLabel}). Skipping doc creation.`);
    return { sheet: sheetName, docUrl, version: versionLabel, warning: "" };
  }

  // validate quantity by comparing to count of S/N
  const validationIssues = validateSubtasks_(laptopIssues);
  if (validationIssues.length > 0) {
    if (DOC_CONFIG.STRICT_SN_VALIDATION) {
      const abortMsg = `Aborted: ${validationIssues.join(' | ')}`;
      parentSheet.getRange(parentRowIndex + 1, PARENT_COLS.SYNC_ERROR + 1).setValue(abortMsg);
      SpreadsheetApp.flush();
      throw new Error(abortMsg);
    }
    warnings.push(...validationIssues);
  }

  const nextVersion = currentVersion + 1;
  versionLabel = `v${nextVersion}`;

  let docFile;
  let popResult;
  const existingDocUrl = String(parentRow[PARENT_COLS.GENERATED_DOC_URL] || "").trim();

  try {
    const siNumber = formatSiNumber_(issue.fields?.summary, issue.key);
    docFile = generatePermitFromTemplate(siNumber);
    const isLate = isTrue_(parentRow[PARENT_COLS.IS_LATE_FILING]);
    popResult = populatePermitDoc(docFile.getId(), issue, laptopIssues, addonIssues, isLate);
  } catch (docErr) {
    const errMsg = docErr instanceof Error ? docErr.message : String(docErr);
    parentSheet.getRange(parentRowIndex + 1, PARENT_COLS.SYNC_ERROR + 1).setValue(`Doc error: ${errMsg}`);
    SpreadsheetApp.flush();
    throw docErr;
  }

  docUrl = docFile.getUrl();
  if (popResult.overflowWarning) warnings.push(popResult.overflowWarning);

  const combinedWarning = warnings.join(' | ');
  const now = new Date();

  parentSheet.getRange(parentRowIndex + 1, PARENT_COLS.DOC_GENERATED + 1, 1, 8).setValues([[
    true,
    now,
    docUrl,
    subtasks.length > 0,
    now,
    combinedWarning,
    parentRow[PARENT_COLS.ROW_HASH],
    versionLabel
  ]]);
  SpreadsheetApp.flush();

  trashPreviousPermitDoc_(existingDocUrl, docFile.getId());

  try {
    writeDocUrlToJira(issue.key, docUrl);
  } catch (jiraErr) {
    const errMsg = jiraErr instanceof Error ? jiraErr.message : String(jiraErr);
    parentSheet.getRange(parentRowIndex + 1, PARENT_COLS.SYNC_ERROR + 1).setValue(`Jira write-back error: ${errMsg}`);
    SpreadsheetApp.flush();
    throw jiraErr;
  }

  console.log(`[${SHEETS.PARENT}] Generated ${versionLabel} for ${issue.key}: ${docUrl}`);
  if (combinedWarning) console.warn(`[${SHEETS.PARENT}] ${combinedWarning}`);

  return { sheet: sheetName, docUrl, version: versionLabel, warning: combinedWarning };
}

function sheetNameForIssue(issue) {
  const typeName = issue.fields?.issuetype?.name;
  const sheetName = ISSUE_TYPE_TO_SHEET[String(typeName || "").trim().toLowerCase()];
  if (!sheetName) throw new Error(`No sheet mapped for issue type "${typeName}" (issue ${issue.key})`);
  return sheetName;
}

function normalizeJiraBaseUrl_() {
  const domain = String(PROPS.JIRA_DOMAIN || "").trim().replace(/^https?:\/\//i, "").replace(/\/+$/, "");
  if (!domain || !PROPS.JIRA_EMAIL || !PROPS.JIRA_API_TOKEN) {
    throw new Error("Missing JIRA_DOMAIN, JIRA_EMAIL, or JIRA_API_TOKEN script property");
  }
  return `https://${domain}`;
}

function jiraAuthHeaders_() {
  return {
    'Authorization': 'Basic ' + Utilities.base64Encode(`${PROPS.JIRA_EMAIL}:${PROPS.JIRA_API_TOKEN}`),
    'Accept': 'application/json'
  };
}

function fetchJiraIssue(issueKey) {
  const url = `${normalizeJiraBaseUrl_()}/rest/api/3/issue/${encodeURIComponent(issueKey)}`;
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: jiraAuthHeaders_(),
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  if (code !== 200) {
    throw new Error(`Jira fetch failed for ${issueKey}: HTTP ${code} - ${response.getContentText()}`);
  }
  return JSON.parse(response.getContentText());
}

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

function formatField_(val) {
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
}

function populateSheetWithIssueData(issueData, sheetName) {
  const sheet = getSheet(sheetName);
  const existingRowIndex = findRowByIssueKey(sheetName, issueData.key);

  const mapKey = Object.keys(SHEETS).find(k => SHEETS[k] === sheetName); //converts the sheets object to an array to loop and correctly find the correct key map to use 
  const fieldMap = FIELD_MAPS[mapKey]; //initialize the correct field map to use
  if (!fieldMap) throw new Error(`No field map found for sheet: ${sheetName}`);

  const rowData = new Array(fieldMap.length).fill(""); // create empty array and use correct field map length
  const coreValues = []; //define empty core values to include in hashing computation
  const colByKey = {};
  let hashColIndex = -1;
  let summaryColIndex = -1; 

  const existingRow = existingRowIndex === -1
    ? null
    : sheet.getRange(existingRowIndex + 1, 1, 1, rowData.length).getValues()[0];
  const alreadyFiled = sheetName === SHEETS.PARENT && existingRow !== null
    && isTrue_(existingRow[PARENT_COLS.DOC_GENERATED]);

  fieldMap.forEach(field => {
    colByKey[field.key] = field.col;

    if (field.key === "row_hash") {
      hashColIndex = field.col;
      return;
    }

    if (field.key === "summary") {
      summaryColIndex = field.col; 
    }

    // lateness is decided at first filing; later edits or re-syncs keep it
    let val = field.key === "is_late_filing" && alreadyFiled
      ? isTrue_(existingRow[field.col])
      : field.extract(issueData);

    // handle arrays with multiple select options
    if (Array.isArray(val)) {
      val = val
        .map(item => (item && typeof item === 'object' ? (item.value ?? item.name ?? toPlainText(item)) : item))
        .filter(Boolean)
        .join(', ');
    } 
    // handle Single Objects (e.g., Jira Single-Select or User/Asset objects)
    else if (val && typeof val === 'object' && !(val instanceof Date)) {
      val = val.value ?? val.name ?? toPlainText(val).trim();
    }

    if (field.key === "summary" && val !== null && val !== undefined) {
      val = String(val).trim();
    }

    rowData[field.col] = val ?? "";

    //get the columns that are not inside the metaData set
    if (!METADATA_KEYS.has(field.key)) {
      coreValues.push(rowData[field.col]);
    }
  });

  if (sheetName === SHEETS.PARENT) {
    const subKeys = (issueData.fields?.subtasks || []).map(s => s.key).sort();
    coreValues.push(subKeys);
  }

  // Compute the row hash based on core values and store it in the designated column
  const newHash = computeRowHash(coreValues);
  if (hashColIndex !== -1) {
    rowData[hashColIndex] = newHash;
  }

  // i nsert if new, or overwrite the existing row in one batch write
  if (existingRowIndex === -1) {
    
    const targetRow = sheet.getLastRow() + 1;
    if (summaryColIndex !== -1) {
      sheet.getRange(targetRow, summaryColIndex + 1).setNumberFormat("@");
    }
    sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    console.log(`[${sheetName}] Appended new row for ${issueData.key}`);
    return { changed: true, rowIndex: targetRow - 1 };
  } 
  
  //get existing rowhash
  const existingHash = hashColIndex !== -1 ? existingRow[hashColIndex] : "";

  //compare the newly computed hash and the existing hash to see if there are any changes
  if (existingHash === newHash) {
    console.log(`[${sheetName}] No changes for ${issueData.key} (hash unchanged). Skipping.`);
    return { changed: false, rowIndex: existingRowIndex };
  }

  if (sheetName === SHEETS.PARENT) {
    ["doc_generated", "doc_generated_at", "generated_doc_url", "subtasks_ready", "version"].forEach(key => {
      const col = colByKey[key];
      if (col !== undefined) rowData[col] = existingRow[col];
    });
  }

  if (summaryColIndex !== -1) {
    sheet.getRange(existingRowIndex + 1, summaryColIndex + 1).setNumberFormat("@");
  }
  sheet.getRange(existingRowIndex + 1, 1, 1, rowData.length).setValues([rowData]);
  console.log(`[${sheetName}] Updated row for ${issueData.key} (new hash: ${newHash})`);
  return { changed: true, rowIndex: existingRowIndex };
}

function validateSubtasks_(laptopIssues) {
  const issues = [];
  laptopIssues.forEach(laptop => {
    const l = extractByFieldMap_(laptop, 'LAPTOP');
    const qty = toNum_(l.quantity, 0);
    const snCount = parseList_(l.serial_numbers).length;
    if (qty > 0 && snCount !== qty) {
      issues.push(`${laptop.key}: Qty=${qty} but found ${snCount} S/N(s)`);
    }
  });
  return issues;
}

function generatePermitFromTemplate(rawSi){
  const templateFile = DriveApp.getFileById(PROPS.TEMPLATE_DOC_ID);
  const outputFolder = DriveApp.getFolderById(PROPS.OUTPUT_FOLDER_ID);
  const safeSi = toSafeSi(rawSi);
  const fileName = `SI-${safeSi}_PEZA8105`;

  return templateFile.makeCopy(fileName, outputFolder);
}

function populatePermitDoc(docId, parentIssue, laptopIssues = [], addonIssues = [], isLate = false) {
  const doc = DocumentApp.openById(docId);
  const body = doc.getBody();

  const p = extractByFieldMap_(parentIssue, 'PARENT');
  const rowConfigs = [];

  laptopIssues.forEach(laptop => {
    const l = extractByFieldMap_(laptop, 'LAPTOP');
    const qty = toNum_(l.quantity, 1);
    const unitPrice = toNum_(l.unit_price, 0);
    const amount = Math.round((qty * unitPrice + Number.EPSILON) * 100) / 100;

    const specParts = [
      formatField_(l.summary),
      formatField_(l.processor),
      formatField_(l.ram),
      formatField_(l.storage),
      formatField_(l.graphics),
      formatField_(l.display),
      formatField_(l.os),
      formatField_(l["Computer Peripherals"])
    ].filter(Boolean).map(s => s.toUpperCase());

    const descParagraphs = [];
    if (specParts.length > 0) {
      descParagraphs.push({ text: specParts.join(', '), bold: false });
    }

    const serialList = parseList_(l.serial_numbers);
    if (serialList.length > 0) {
      descParagraphs.push({
        text: `${DOC_CONFIG.SN_LABEL} ${serialList.join(', ')}`,
        bold: true
      });
    }

    rowConfigs.push({
      descParagraphs,
      qty: String(qty),
      unit: formatField_(l.item_type).toUpperCase() || 'PC',
      price: formatPeso_(unitPrice),
      amt: formatPeso_(amount),
      gapAfter: DOC_CONFIG.GROUP_GAP_PT,
      vAlign: DocumentApp.VerticalAlignment.TOP
    });
  });

  addonIssues.forEach((addon, idx) => {
    const a = extractByFieldMap_(addon, 'ADDONS');
    const qty = toNum_(a.quantity, 1);
    const unitPrice = toNum_(a.unit_price, 0);
    const amount = Math.round((qty * unitPrice + Number.EPSILON) * 100) / 100;

    const isLastAddon = idx === addonIssues.length - 1;

    rowConfigs.push({
      descParagraphs: [{ text: formatField_(a.summary).toUpperCase(), bold: false }],
      qty: String(qty),
      unit: formatField_(a.item_type).toUpperCase(),
      price: formatPeso_(unitPrice),
      amt: formatPeso_(amount),
      gapAfter: isLastAddon ? DOC_CONFIG.GROUP_GAP_PT : 0,
      vAlign: DocumentApp.VerticalAlignment.TOP
    });
  });

  const rawTotal = formatField_(p.total_price);
  const totalText = rawTotal !== '' ? formatPeso_(toNum_(rawTotal, 0)) : '';
  const siText = formatSiNumber_(p.summary, p.jira_issue_key);
  const footerParagraphs = [{ text: siText, bold: true }];

  if (isLate) {
    footerParagraphs.push({ text: 'LATE FILING', bold: true });
  }

  rowConfigs.push({
    descParagraphs: footerParagraphs,
    qty: '',
    unit: '',
    price: 'Total:',
    amt: totalText,
    gapAfter: 0,
    vAlign: DocumentApp.VerticalAlignment.BOTTOM
  });
  const { outerTable, outerRow, outerCell, innerTable } = findNestedItemsTable_(body, DOC_CONFIG.ITEMS_ANCHOR);

  const templateOuterHeight = outerRow.getMinimumHeight();
  if (DOC_CONFIG.FIXED_BOX_HEIGHT_PT) {
    outerRow.setMinimumHeight(DOC_CONFIG.FIXED_BOX_HEIGHT_PT);
  }
  outerCell.setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(0).setPaddingRight(0);
  outerCell.setVerticalAlignment(DocumentApp.VerticalAlignment.TOP);

  cleanOuterCellParagraphs_(outerCell);

  const effectiveLines = estimateLines_(rowConfigs) + Math.ceil(rowConfigs.length * 0.3);
  if (effectiveLines >= DOC_CONFIG.MAX_LINES - 3) {
    rowConfigs.forEach(cfg => {
      if (cfg.gapAfter > 0) cfg.gapAfter = DOC_CONFIG.COMPACT_GAP_PT;
    });
  }

  const tIdx = findRowIndex_(innerTable, DOC_CONFIG.ITEMS_ANCHOR);
  const tmplRow = innerTable.getRow(tIdx).copy();

  rowConfigs.forEach((_, i) => innerTable.insertTableRow(tIdx + i, tmplRow.copy()));
  innerTable.removeRow(tIdx + rowConfigs.length);

  rowConfigs.forEach((cfg, i) => {
    const row = innerTable.getRow(tIdx + i);
    row.setMinimumHeight(0);

    clearCell_(row.getCell(0));
    writeStyledCell_(row.getCell(1), cfg.descParagraphs, cfg.gapAfter, cfg.vAlign);
    writeStyledCell_(row.getCell(2), cfg.qty   ? [{ text: cfg.qty,   bold: true }] : [], 0, cfg.vAlign);
    writeStyledCell_(row.getCell(3), cfg.unit  ? [{ text: cfg.unit,  bold: true }] : [], 0, cfg.vAlign);
    writeStyledCell_(row.getCell(4), cfg.price ? [{ text: cfg.price, bold: true }] : [], 0, cfg.vAlign);
    writeStyledCell_(row.getCell(5), cfg.amt   ? [{ text: cfg.amt,   bold: true }] : [], 0, cfg.vAlign);
  });

  if (DOC_CONFIG.HIDE_BORDERS) {
    outerTable.setBorderWidth(0);
    innerTable.setBorderWidth(0);
  }

  const estLines = estimateLines_(rowConfigs);
  console.log('Layout debug:', JSON.stringify({
    templateOuterHeightPt: templateOuterHeight,
    innerRowCount: rowConfigs.length,
    estimatedLines: estLines
  }));

  const supplierText = [
    formatField_(p.supplier_name),
    formatField_(p.supplier_address)
  ].filter(Boolean).join(', ').toUpperCase();

  const receivedIso = p.date_received ? String(p.date_received).slice(0, 10) : '';
  const dateText = /^\d{4}-\d{2}-\d{2}$/.test(receivedIso) ? formatLongDate_(receivedIso) : '';

  replacePlaceholderWithStyle_(body, 'SUPPLIER', supplierText, DOC_CONFIG.OUTSIDE_FONT, DOC_CONFIG.SUPPLIER_SIZE);
  replacePlaceholderWithStyle_(body, 'DATE',     dateText,     DOC_CONFIG.OUTSIDE_FONT, DOC_CONFIG.DATE_SIZE);

  doc.saveAndClose();

  const overflowWarning = estLines > DOC_CONFIG.MAX_LINES
    ? `Warning: Estimated ~${estLines} lines (exceeds ${DOC_CONFIG.MAX_LINES}-line box). Check alignment before printing.`
    : '';

  return { estimatedLines: estLines, overflowWarning };
}

// ============================================================================
// HELPERS HELPERS HELPERS HELPERS HELPERS HELPERSHELPERS HELPERS HELPERS
// ============================================================================

// ============ ROW HASHING
function computeRowHash(values) {
  const normalized = values.map(val => {
    if (val === null || val === undefined) return "";
    if (val instanceof Date) return val.toISOString();
    if (Array.isArray(val)) return val;
    return String(val).trim();
  });

  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    JSON.stringify(normalized),
    Utilities.Charset.UTF_8
  );

  return digest
    .map(byte => (byte < 0 ? byte + 256 : byte).toString(16).padStart(2, "0"))
    .join("");
}

function toSafeSi(rawSi){
  return String (rawSi ?? '')
    .trim()
.replace(/^SI[#\-\s]*/i, '')
    .replace(/[^a-zA-Z0-9-_]/g, '_');
}

// overwriting helpers

function extractDriveFileId(url){
  if (!url ) return null;
  const str = String(url);
  const match = str.match(/\/d\/([a-zA-Z0-9-_]+)/) || str.match(/[?&]id=([a-zA-Z0-9-_]+)/);
  return match ? match[1] : null; 
}

function trashPreviousPermitDoc_(existingDocUrl, newDocId) {
  const existingId = extractDriveFileId(existingDocUrl);
  if (!existingId || existingId === newDocId || existingId === PROPS.TEMPLATE_DOC_ID) {
    return;
  }

  try {
    const oldFile = DriveApp.getFileById(existingId);
    if (!oldFile.isTrashed()) {
      oldFile.setTrashed(true);
    }
  } catch (err) {
    console.warn(`Could not trash previous doc ID ${existingId}: ${err}`);
  }
}

// function getOrResetPermitDoc(rawSi, existingDocUrl){
//   const safeSi = toSafeSi(rawSi);
//   const fileName = `SI-${safeSi}_PEZA8105`;

//   const existingId = extractDriveFileId(existingDocUrl);
//   if (existingId){
//     try{
//       const existingFile = DriveApp.getFileById(existingId);
//       if (!existingFile.isTrashed()) {
//         if (existingFile.getName() !== fileName) {
//           existingFile.setName(fileName);
//         }
//         resetDocFromTemplate(existingId);
//         return existingFile;
//       }
//     } catch (err){
//       console.warn(`Failed to access existing doc ID ${existingId}: ${err}. Will create a new doc.`);
//     }
//   }
  





//   return generatePermitFromTemplate(rawSi);

// }


// function resetDocFromTemplate(docId) {
//   const templateDoc = DocumentApp.openById(PROPS.TEMPLATE_DOC_ID);
//   const targetDoc = DocumentApp.openById(docId);

//   const srcBody = templateDoc.getBody();
//   const dstBody = targetDoc.getBody();

//   dstBody.clear();

//   const pageWidth = srcBody.getPageWidth();
//   const pageHeight = srcBody.getPageHeight();
//   if (pageWidth !== null && pageWidth > 0) dstBody.setPageWidth(pageWidth);
//   if (pageHeight !== null && pageHeight > 0) dstBody.setPageHeight(pageHeight);

//   const top = srcBody.getMarginTop();
//   const bottom = srcBody.getMarginBottom();
//   const left = srcBody.getMarginLeft();
//   const right = srcBody.getMarginRight();
//   if (top !== null) dstBody.setMarginTop(top);
//   if (bottom !== null) dstBody.setMarginBottom(bottom);
//   if (left !== null) dstBody.setMarginLeft(left);
//   if (right !== null) dstBody.setMarginRight(right);

//   const childCount = srcBody.getNumChildren();
//   for (let i = 0; i < childCount; i++) {
//     const srcChild = srcBody.getChild(i);
//     const copy = srcChild.copy();
//     const type = srcChild.getType();

//     if (type === DocumentApp.ElementType.PARAGRAPH) {
//       const dstP = dstBody.appendParagraph(copy.asParagraph());
//       copyParagraphStyle(srcChild.asParagraph(), dstP);
//     } else if (type === DocumentApp.ElementType.TABLE) {
//       const dstTable = dstBody.appendTable(copy.asTable());
//       copyTableLayout(srcChild.asTable(), dstTable);
//     } else if (type === DocumentApp.ElementType.LIST_ITEM) {
//       const dstLi = dstBody.appendListItem(copy.asListItem());
//       copyParagraphStyle(srcChild.asListItem(), dstLi);
//     } else if (type === DocumentApp.ElementType.HORIZONTAL_RULE) {
//       dstBody.appendHorizontalRule();
//     } else if (type === DocumentApp.ElementType.PAGE_BREAK) {
//       dstBody.appendPageBreak();
//     }
//   }

//   if (dstBody.getNumChildren() > 1) {
//     dstBody.removeChild(dstBody.getChild(0));
//   }

//   targetDoc.saveAndClose();
// }


// function copyParagraphStyle(srcP, dstP){
//   const layoutKeys = [
//     DocumentApp.Attribute.LINE_SPACING,
//     DocumentApp.Attribute.SPACING_BEFORE,
//     DocumentApp.Attribute.SPACING_AFTER,
//     DocumentApp.Attribute.HORIZONTAL_ALIGNMENT,
//     DocumentApp.Attribute.INDENT_FIRST_LINE,
//     DocumentApp.Attribute.INDENT_START,
//     DocumentApp.Attribute.INDENT_END,
//   ];

//   const srcAttrs = srcP.getAttributes();
//   const dstAttrs = {}; 
//   layoutKeys.forEach(k =>{
//     if (srcAttrs[k] !== null && srcAttrs[k] !== undefined){
//       dstAttrs[k] = srcAttrs[k];
//     }
//   });

//   if(srcP.getText() === ''){
//     const srcText = srcP.editAsText();  
//     const fontFamily = srcAttrs[DocumentApp.Attribute.FONT_FAMILY] || srcText.getFontFamily();
//     const fontSize = srcAttrs[DocumentApp.Attribute.FONT_SIZE] || srcText.getFontSize();

//     if(fontFamily) dstAttrs[DocumentApp.Attribute.FONT_FAMILY] = fontFamily;
//     if(fontSize) dstAttrs[DocumentApp.Attribute.FONT_SIZE] = fontSize;

//     if(Object.keys(dstAttrs).length > 0) dstP.setAttributes(dstAttrs);
//     const dstText = dstP.editAsText();
//     if(fontFamily) dstText.setFontFamily(fontFamily);
//     if(fontSize) dstText.setFontSize(fontSize);
//   } else if (Object.keys(dstAttrs).length > 0){
//     dstP.setAttributes(dstAttrs);
//   }
// }

// function copyTableLayout(srcTable, dstTable){
//   const bw = srcTable.getBorderWidth();
//   if (bw !== null ) dstTable.setBorderWidth(bw);
//   const bc = srcTable.getBorderColor();
//   if (bc !== null) dstTable.setBorderColor(bc);

//   const numRows = Math.min(srcTable.getNumRows(), dstTable.getNumRows());
//   for(let r = 0; r < numRows; r++){
//     const srcRow = srcTable.getRow(r);
//     const dstRow = dstTable.getRow(r);

//     const minH = srcRow.getMinimumHeight();
//     if (minH !== null) dstRow.setMinimumHeight(minH);

//     const numCells = Math.min(srcRow.getNumCells(), dstRow.getNumCells());
//     for(let c = 0; c < numCells; c++){
//       if (r === 0) {
//         const colW = srcTable.getColumnWidth(c);
//         if (colW !== null) dstTable.setColumnWidth(c, colW);
//       }

//       const srcCell = srcRow.getCell(c);
//       const dstCell = dstRow.getCell(c);

//       const cellW = srcCell.getWidth();
//       if (cellW !== null) dstCell.setWidth(cellW);
//       const vAlign = srcCell.getVerticalAlignment();
//       if (vAlign !== null) dstCell.setVerticalAlignment(vAlign);

//       const pTop = srcCell.getPaddingTop();
//       const pBot = srcCell.getPaddingBottom();
//       const pLeft = srcCell.getPaddingLeft();
//       const pRight = srcCell.getPaddingRight();
//       if (pTop !== null) dstCell.setPaddingTop(pTop);
//       if (pBot !== null) dstCell.setPaddingBottom(pBot);
//       if (pLeft !== null) dstCell.setPaddingLeft(pLeft);
//       if (pRight !== null) dstCell.setPaddingRight(pRight);

//       const childCount = Math.min(srcCell.getNumChildren(), dstCell.getNumChildren());
//       for (let k = 0; k < childCount; k++) {
//         const sChild = srcCell.getChild(k);
//         const dChild = dstCell.getChild(k);
//         if (sChild.getType() === DocumentApp.ElementType.PARAGRAPH){
//           copyParagraphStyle(sChild.asParagraph(), dChild.asParagraph());
//         } else if (sChild.getType() === DocumentApp.ElementType.TABLE){
//           copyTableLayout(sChild.asTable(), dChild.asTable());
//         }
//       }
//     }
//   }
// }
// ============ FOR SHEETS

function getSpreadsheet_() {
  if (!cachedSpreadsheet_) {
    cachedSpreadsheet_ = SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return cachedSpreadsheet_;
}

//get sheets
function getSheet(sheetName){
  const sheet = getSpreadsheet_().getSheetByName(sheetName);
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

// function writeToCell(sheetName, rowIndex, colIndex, value){
//   getSheet(sheetName).getRange(rowIndex + 1, colIndex + 1).setValue(value);
// }

function findColumnByHeader_(sheetName, headerName){
  const normalize = h => String(h).trim().toLowerCase().replace(/\s+/g, "_");
  const index = getSheetData(sheetName)[0].map(normalize).indexOf(normalize(headerName));
  if (index === -1) throw new Error(`Header "${headerName}" not found in sheet "${sheetName}"`);
  return index;
}

function extractByFieldMap_(issue, mapKey) {
  const data = {};
  FIELD_MAPS[mapKey].forEach(field => {
    data[field.key] = field.extract(issue);
  });
  return data;
}

// ============ FOR JIRA WRITE-BACK
function writeDocUrlToJira(issueKey, docUrl){
  const issueUrl = `${normalizeJiraBaseUrl_()}/rest/api/2/issue/${encodeURIComponent(issueKey)}`;
  const headers = jiraAuthHeaders_();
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
    throw new Error(`Field "${JIRA_DOC_LINK_FIELD_NAME}" not found on ${issueKey}`);
  }

  const putResponse = UrlFetchApp.fetch(issueUrl, {
    method: 'put',
    headers,
    contentType: 'application/json',
    payload: JSON.stringify({ fields: { [fieldId]: docUrl } }),
    muteHttpExceptions: true
  });
  const putCode = putResponse.getResponseCode();
  if (putCode < 200 || putCode >= 300) {
    throw new Error(`Jira update failed for ${issueKey}: HTTP ${putCode} - ${putResponse.getContentText()}`);
  }
}

function setupDocUrlTrigger(){
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'onDocUrlEdit')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onDocUrlEdit').forSpreadsheet(SPREADSHEET_ID).onEdit().create();
}

function onDocUrlEdit(e){
  const range = e.range;
  if (range.getSheet().getName() !== SHEETS.PARENT) return;

  const urlCol = findColumnByHeader_(SHEETS.PARENT, "generated_doc_url");
  if (urlCol + 1 < range.getColumn() || urlCol + 1 > range.getLastColumn()) return;

  const keyCol = findColumnByHeader_(SHEETS.PARENT, "jira_issue_key");
  const data = getSheetData(SHEETS.PARENT);
  const errors = [];

  for (let rowIndex = Math.max(1, range.getRow() - 1); rowIndex < range.getLastRow(); rowIndex++) {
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

function findRowIndex_(table, marker) {
  for (let r = 0; r < table.getNumRows(); r++) {
    if (table.getRow(r).getText().indexOf(marker) !== -1) return r;
  }
  throw new Error('Template row not found: ' + marker);
}

// ============ FOR DOCS
function findNestedItemsTable_(body, marker) {
  const tables = body.getTables();
  for (let t = 0; t < tables.length; t++) {
    const outerTable = tables[t];
    for (let r = 0; r < outerTable.getNumRows(); r++) {
      const outerRow = outerTable.getRow(r);
      for (let c = 0; c < outerRow.getNumCells(); c++) {
        const outerCell = outerRow.getCell(c);
        for (let k = 0; k < outerCell.getNumChildren(); k++) {
          const child = outerCell.getChild(k);
          if (child.getType() === DocumentApp.ElementType.TABLE) {
            const innerTable = child.asTable();
            if (innerTable.getText().indexOf(marker) !== -1) {
              return { outerTable, outerRow, outerCell, innerTable };
            }
          }
        }
      }
    }
  }
  throw new Error(`Nested table containing "${marker}" not found. Check template setup.`);
}

function shrinkEmptyParagraph_(p, fontSize = 1) {
  const attrs = {};
  attrs[DocumentApp.Attribute.FONT_FAMILY] = DOC_CONFIG.TABLE_FONT;
  attrs[DocumentApp.Attribute.FONT_SIZE] = fontSize;
  attrs[DocumentApp.Attribute.LINE_SPACING] = 1;
  attrs[DocumentApp.Attribute.SPACING_BEFORE] = 0;
  attrs[DocumentApp.Attribute.SPACING_AFTER] = 0;
  p.setAttributes(attrs);
  p.editAsText().setFontSize(fontSize);
}

function cleanOuterCellParagraphs_(cell) {
  for (let i = cell.getNumChildren() - 1; i >= 0; i--) {
    const child = cell.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) continue;

    const p = child.asParagraph();
    if (p.getText().trim() !== '') continue;

    if (i < cell.getNumChildren() - 1) {
      cell.removeChild(p);
    } else {
      shrinkEmptyParagraph_(p, 1);
    }
  }
}

function clearCell_(cell) {
  cell.clear();
  cell.setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(0).setPaddingRight(0);
  shrinkEmptyParagraph_(cell.getChild(0).asParagraph(), 1);
}

function writeStyledCell_(cell, paragraphs, gapAfterLast, vAlign) {
  cell.clear();
  cell.setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(0).setPaddingRight(0);
  cell.setVerticalAlignment(vAlign);

  if (!paragraphs.length) {
    shrinkEmptyParagraph_(cell.getChild(0).asParagraph(), 1);
    return;
  }

  paragraphs.forEach((item, i) => {
    const p = i === 0 ? cell.getChild(0).asParagraph() : cell.appendParagraph('');
    p.setText(item.text);
    p.setFontFamily(DOC_CONFIG.TABLE_FONT)
      .setFontSize(DOC_CONFIG.TABLE_SIZE)
      .setBold(Boolean(item.bold))
      .setForegroundColor('#000000')
      .setLineSpacing(1)
      .setSpacingBefore(0)
      .setSpacingAfter(i === paragraphs.length - 1 ? gapAfterLast : 0)
      .setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  });
}

function replacePlaceholderWithStyle_(container, key, value, fontFamily, fontSize, isBold = null) {
  const pattern = '\\{\\{' + key + '\\}\\}';
  const safeVal = String(value ?? '');
  let found;

  while ((found = container.findText(pattern)) !== null) {
    const textEl = found.getElement().asText();
    const start = found.getStartOffset();
    const end = found.getEndOffsetInclusive();

    const sampleIdx = Math.min(start + 2, end);
    const shouldBold = typeof isBold === 'boolean' ? isBold : textEl.isBold(sampleIdx);

    textEl.deleteText(start, end);
    if (safeVal.length > 0) {
      const endIdx = start + safeVal.length - 1;
      textEl.insertText(start, safeVal);
      textEl.setFontFamily(start, endIdx, fontFamily);
      textEl.setFontSize(start, endIdx, fontSize);
      textEl.setForegroundColor(start, endIdx, '#000000');
      if (typeof shouldBold === 'boolean') textEl.setBold(start, endIdx, shouldBold);
    }
  }
}

function estimateLines_(rowConfigs) {
  let lines = 0;
  rowConfigs.forEach(cfg => {
    cfg.descParagraphs.forEach(p => {
      lines += Math.max(1, Math.ceil(p.text.length / DOC_CONFIG.EST_CHARS_PER_LINE));
    });
    if (cfg.gapAfter > 0) lines += 1;
  });
  return lines;
}

function formatSiNumber_(summary, fallbackKey) {
  const raw = formatField_(summary) || String(fallbackKey || '');
  const stripped = raw.replace(/^SI[#\-\s]*/i, '');
  return `SI#${stripped}`;
}

function parseList_(val) {
  return toPlainText(val)
    .split(/[\r\n,]+/)
    .map(s => s.trim())
    .filter(Boolean);
}

function toNum_(val, fallback = 0) {
  const n = parseFloat(String(val ?? '').replace(/[₱P,\s]/gi, ''));
  return isNaN(n) ? fallback : n;
}

function jsonResponse(obj){ return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

function isTrue_(val){
  return val === true || val === "TRUE";
}

function isLateFiling(dateReceived){
  if (!dateReceived) return false;
  const receivedYear = Number(String(dateReceived).slice(0, 4));
  const currentYear = Number(Utilities.formatDate(new Date(), DOC_CONFIG.TIMEZONE, "yyyy"));
  return receivedYear < currentYear;
}

function formatLongDate_(iso) {
  const M = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];
  const p = iso.split('-').map(Number);
  return `${M[p[1] - 1]} ${String(p[2]).padStart(2, '0')}, ${p[0]}`;
}


function formatPeso_(n) {
  const neg = n < 0;
  let s = Math.abs(n).toFixed(2);
  if (!DOC_CONFIG.KEEP_CENTAVOS_WHEN_ZERO && /\.00$/.test(s)) s = s.slice(0, -3);
  const parts = s.split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (neg ? '-' : '') + '₱' + parts.join('.');
}

function testLocal() {
  const result = processIssue('SI-17');
  console.log('Test result:', JSON.stringify(result));
}