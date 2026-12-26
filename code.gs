// ============================================================================
// 1. RESUMABLE BULK CLIENT FOLDER GENERATOR (FY + Services + Deliverables)
// ============================================================================
const FOLDER_GEN_CONFIG = Object.freeze({
  PARENT_FOLDER_ID: '1np63FeqV6ogmHcekSIwNKbHcpe7jELva', // Active Clients (Shared Drive)
  CLIENT_SHEET_NAME: '_client_master_',
  WORK_SHEET_NAME: '_nature_of_work_',
  FY_FOLDERS: ['2025-26', '2026-27', '2027-28', 'Archived'],
  CLIENTS_PER_RUN: 8,          // Tune down to 5 if you have 150+ deliverables/client
  BATCH_SIZE: 20,              // Concurrent Drive API v3 calls per chunk
  MAX_RETRIES: 3,
  PROP_NEXT_ROW: 'FOLDER_GEN_NEXT_ROW',
  DRIVE_API_BASE: 'https://www.googleapis.com/drive/v3/files'
});

function resetFolderGenCheckpoint() {
  PropertiesService.getDocumentProperties().deleteProperty(FOLDER_GEN_CONFIG.PROP_NEXT_ROW);
  SpreadsheetApp.getUi().alert('Checkpoint reset. Next run will start from row 2.');
}

function createClientFolderStructure() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const clientSheet = ss.getSheetByName(FOLDER_GEN_CONFIG.CLIENT_SHEET_NAME);
  const workSheet = ss.getSheetByName(FOLDER_GEN_CONFIG.WORK_SHEET_NAME);

  if (!clientSheet || !workSheet) {
    ui.alert('Missing required tab(s): "_client_master_" and "_nature_of_work_".');
    return;
  }

  const folderTree = buildDynamicFolderTree_(workSheet);
  if (!folderTree.length) {
    ui.alert('No services or deliverables found in ' + FOLDER_GEN_CONFIG.WORK_SHEET_NAME + '.');
    return;
  }

  const lastRow = clientSheet.getLastRow();
  if (lastRow < 2) {
    ui.alert('No client rows found starting at row 2.');
    return;
  }

  const props = PropertiesService.getDocumentProperties();
  let startRow = Number(props.getProperty(FOLDER_GEN_CONFIG.PROP_NEXT_ROW) || 2);
  if (startRow < 2) startRow = 2;

  if (startRow > lastRow) {
    props.deleteProperty(FOLDER_GEN_CONFIG.PROP_NEXT_ROW);
    ui.alert('All clients in _client_master_ are already processed.');
    return;
  }

  const endRow = Math.min(lastRow, startRow + FOLDER_GEN_CONFIG.CLIENTS_PER_RUN - 1);
  const numRows = endRow - startRow + 1;

  const token = ScriptApp.getOAuthToken();
  const parentId = FOLDER_GEN_CONFIG.PARENT_FOLDER_ID.trim();
  const parentMeta = assertFolderAccessible_(parentId, token);

  const range = clientSheet.getRange(startRow, 1, numRows, 4);
  const rows = range.getValues();
  const existingRootMap = listChildFolderMap_(parentId, token);

  const batchClients = [];
  for (let i = 0; i < rows.length; i++) {
    const rawName = String(rows[i][0] || '').trim();
    if (!rawName) continue;

    const url = String(rows[i][2] || '').trim();
    const status = String(rows[i][3] || '').trim();
    const safeName = formatUnderscoreFolderName_(rawName) || rawName;
    const isFresh = status !== 'Created' || !url;

    batchClients.push({
      rowOffset: i,
      rawName: rawName,
      safeName: safeName,
      url: url,
      status: status,
      isFresh: isFresh,
      id: isFresh ? '' : extractDriveId_(url)
    });
  }

  if (!batchClients.length) {
    advanceCheckpoint_(props, endRow, lastRow, ui, 'Rows ' + startRow + '-' + endRow + ' had no client names.');
    return;
  }

  // Level 1: Client root folders
  const needRoot = batchClients.filter(c => !c.id);
  if (needRoot.length) {
    const rootTasks = needRoot.map(c => ({
      name: existingRootMap[c.safeName.toLowerCase()] ? c.rawName : c.safeName,
      parentId: parentId,
      existingId: existingRootMap[c.safeName.toLowerCase()] || ''
    }));
    const createdIds = resolveOrCreateLevel_(rootTasks, token);
    needRoot.forEach((c, idx) => { c.id = createdIds[idx]; });
  }

  // Level 2: FY folders (2025-26, 2026-27, 2027-28, Archived)
  const fyTasks = [];
  const fyOwners = [];
  batchClients.forEach(c => {
    const existingFy = c.isFresh ? {} : listChildFolderMap_(c.id, token);
    FOLDER_GEN_CONFIG.FY_FOLDERS.forEach(fy => {
      fyTasks.push({
        name: fy,
        parentId: c.id,
        existingId: existingFy[fy.toLowerCase()] || ''
      });
      fyOwners.push(c);
    });
  });
  const fyIds = resolveOrCreateLevel_(fyTasks, token);

  // Level 3: Service folders under each FY folder
  const svcTasks = [];
  const svcDeliverables = [];
  fyIds.forEach((fyId, idx) => {
    const isFreshClient = fyOwners[idx].isFresh;
    const existingSvc = isFreshClient ? {} : listChildFolderMap_(fyId, token);
    folderTree.forEach(svc => {
      svcTasks.push({
        name: svc.folderName,
        parentId: fyId,
        existingId: existingSvc[svc.folderName.toLowerCase()] || ''
      });
      svcDeliverables.push({ deliverables: svc.deliverables, isFreshClient: isFreshClient });
    });
  });
  const svcIds = resolveOrCreateLevel_(svcTasks, token);

  // Level 4: Deliverable folders under each Service folder
  const delivTasks = [];
  svcIds.forEach((svcId, idx) => {
    const info = svcDeliverables[idx];
    if (!info.deliverables.length) return;
    const existingDeliv = info.isFreshClient ? {} : listChildFolderMap_(svcId, token);
    info.deliverables.forEach(deliv => {
      if (!existingDeliv[deliv.toLowerCase()]) {
        delivTasks.push({ name: deliv, parentId: svcId, existingId: '' });
      }
    });
  });
  const createdDelivCount = delivTasks.length ? resolveOrCreateLevel_(delivTasks, token).length : 0;

  // Write URL & Status back for this batch only
  batchClients.forEach(c => {
    if (!c.id) return;
    rows[c.rowOffset][2] = 'https://drive.google.com/drive/folders/' + c.id;
    rows[c.rowOffset][3] = 'Created';
  });
  range.setValues(rows);
  SpreadsheetApp.flush();

  const summary =
    'Batch rows ' + startRow + '-' + endRow + ' complete in "' + parentMeta.name + '".\n' +
    'New roots: ' + needRoot.length +
    ' | FY nodes: ' + fyIds.length +
    ' | Service nodes: ' + svcIds.length +
    ' | Deliverables created: ' + createdDelivCount;

  advanceCheckpoint_(props, endRow, lastRow, ui, summary);
}

function advanceCheckpoint_(props, endRow, lastRow, ui, message) {
  if (endRow >= lastRow) {
    props.deleteProperty(FOLDER_GEN_CONFIG.PROP_NEXT_ROW);
    ui.alert(message + '\n\nAll rows finished!');
  } else {
    props.setProperty(FOLDER_GEN_CONFIG.PROP_NEXT_ROW, String(endRow + 1));
    ui.alert(message + '\n\nNext run starts at row ' + (endRow + 1) + '.');
  }
}

function resolveOrCreateLevel_(tasks, token) {
  const results = new Array(tasks.length);
  const toCreateIndices = [];

  tasks.forEach((t, idx) => {
    if (t.existingId) {
      results[idx] = t.existingId;
    } else {
      toCreateIndices.push(idx);
    }
  });

  if (!toCreateIndices.length) return results;

  const chunkSize = FOLDER_GEN_CONFIG.BATCH_SIZE;
  const endpoint = FOLDER_GEN_CONFIG.DRIVE_API_BASE + '?fields=id&supportsAllDrives=true';

  for (let i = 0; i < toCreateIndices.length; i += chunkSize) {
    const chunkIdx = toCreateIndices.slice(i, i + chunkSize);
    let pending = chunkIdx.slice();
    let attempt = 0;

    while (pending.length) {
      const reqs = pending.map(taskIdx => ({
        url: endpoint,
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + token },
        payload: JSON.stringify({
          name: tasks[taskIdx].name,
          mimeType: 'application/vnd.google-apps.folder',
          parents: [tasks[taskIdx].parentId]
        }),
        muteHttpExceptions: true
      }));

      const responses = UrlFetchApp.fetchAll(reqs);
      const retry = [];

      responses.forEach((res, rIdx) => {
        const taskIdx = pending[rIdx];
        const code = res.getResponseCode();
        if (code >= 200 && code < 300) {
          results[taskIdx] = JSON.parse(res.getContentText()).id;
        } else if ((code === 403 || code === 429 || code >= 500) && attempt < FOLDER_GEN_CONFIG.MAX_RETRIES) {
          retry.push(taskIdx);
        } else {
          throw new Error('Drive API (' + code + ') creating "' + tasks[taskIdx].name + '": ' + res.getContentText());
        }
      });

      if (retry.length) {
        attempt++;
        Utilities.sleep(600 * attempt);
      }
      pending = retry;
    }
  }

  return results;
}

function assertFolderAccessible_(folderId, token) {
  const url = FOLDER_GEN_CONFIG.DRIVE_API_BASE + '/' + encodeURIComponent(folderId) +
    '?fields=id,name,trashed,driveId&supportsAllDrives=true';
  const res = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('Parent folder check failed (' + res.getResponseCode() + '): ' + res.getContentText());
  }
  const meta = JSON.parse(res.getContentText());
  if (meta.trashed) throw new Error('Parent folder "' + meta.name + '" is in Trash.');
  return meta;
}

function listChildFolderMap_(parentId, token) {
  const map = {};
  let pageToken = '';
  const qBase = "'" + parentId + "' in parents and mimeType='application/vnd.google-apps.folder' and trashed=false";

  do {
    const url = FOLDER_GEN_CONFIG.DRIVE_API_BASE +
      '?q=' + encodeURIComponent(qBase) +
      '&fields=nextPageToken,files(id,name)' +
      '&pageSize=1000&includeItemsFromAllDrives=true&supportsAllDrives=true' +
      (pageToken ? '&pageToken=' + encodeURIComponent(pageToken) : '');

    const res = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) break;

    const body = JSON.parse(res.getContentText());
    (body.files || []).forEach(f => { map[String(f.name || '').toLowerCase()] = f.id; });
    pageToken = body.nextPageToken || '';
  } while (pageToken);

  return map;
}

function buildDynamicFolderTree_(workSheet) {
  const lastRow = workSheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = workSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const order = [];
  const map = {};

  rows.forEach(r => {
    const svc = String(r[0] || '').trim();
    const deliv = String(r[1] || '').trim();
    if (!svc) return;
    if (!map[svc]) {
      map[svc] = { deliverables: [], seen: new Set() };
      order.push(svc);
    }
    if (deliv) {
      const k = deliv.toLowerCase();
      if (!map[svc].seen.has(k)) {
        map[svc].seen.add(k);
        map[svc].deliverables.push(deliv);
      }
    }
  });

  const svcPad = order.length >= 100 ? 3 : 2;
  return order.map((svc, sIdx) => {
    const delivs = map[svc].deliverables;
    const delivPad = delivs.length >= 100 ? 3 : 2;
    return {
      folderName: String(sIdx + 1).padStart(svcPad, '0') + '_' + formatUnderscoreFolderName_(svc),
      deliverables: delivs.map((d, dIdx) =>
        String(dIdx + 1).padStart(delivPad, '0') + '_' + formatUnderscoreFolderName_(d)
      )
    };
  });
}

function formatUnderscoreFolderName_(label) {
  return String(label || '')
    .trim()
    .replace(/[\/\\:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function extractDriveId_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  return m ? m[0] : '';
}

// ============================================================================
// 2. TAMPER-PROOF AUTOMATED TIME TRACKING (Excl. Under Review & Waiting on Client)
// ============================================================================
const TIME_TRACKER_CONFIG = {
  SHEET_NAME: 'OpsCentral',
  LOG_SHEET_NAME: '_timer_log_',
  START_ROW: 2,
  END_DATE_COL: 16,      // Col P
  TASK_STATUS_COL: 20,   // Col T
  HOURS_SPENT_COL: 22,   // Col V
  STARTED_AT_COL: 28,    // Col AB (Start Timestamp)
  COMPLETED_AT_COL: 29,  // Col AC (End Timestamp)
  WORK_START_HOUR: 10,   // 10:00 AM
  WORK_END_HOUR: 19,     // 7:00 PM (19:00)
  ACTIVE_STATUSES: new Set(['In Progress']),
  PAUSED_STATUSES: new Set(['Under Review', 'Waiting on Client']),
  TERMINAL_STATUSES: new Set(['Completed'])
};

function setupTimeTrackingColumns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TIME_TRACKER_CONFIG.SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Error: Sheet "' + TIME_TRACKER_CONFIG.SHEET_NAME + '" not found.');
    return;
  }

  sheet.getRange(1, TIME_TRACKER_CONFIG.STARTED_AT_COL).setValue('_Started_At');
  sheet.getRange(1, TIME_TRACKER_CONFIG.COMPLETED_AT_COL).setValue('_Completed_At');

  const maxRows = sheet.getMaxRows();
  if (maxRows > 1) {
    sheet.getRange(2, TIME_TRACKER_CONFIG.STARTED_AT_COL, maxRows - 1, 2)
      .setNumberFormat('dd-mm-yyyy hh:mm:ss');
    sheet.getRange(2, TIME_TRACKER_CONFIG.HOURS_SPENT_COL, maxRows - 1, 1)
      .setNumberFormat('0.00');
  }
}

function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== TIME_TRACKER_CONFIG.SHEET_NAME) return;

  if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < TIME_TRACKER_CONFIG.START_ROW || col !== TIME_TRACKER_CONFIG.TASK_STATUS_COL) return;

  const newStatus = String(e.value || '').trim();
  const oldStatus = String(e.oldValue || '').trim();
  if (!newStatus || newStatus === oldStatus) return;

  const now = new Date();
  const taskId = String(sheet.getRange(row, 1).getValue() || '').trim();
  const startTsCell = sheet.getRange(row, TIME_TRACKER_CONFIG.STARTED_AT_COL);
  const endTsCell = sheet.getRange(row, TIME_TRACKER_CONFIG.COMPLETED_AT_COL);
  const endDateCell = sheet.getRange(row, TIME_TRACKER_CONFIG.END_DATE_COL);

  const prevStartTs = parseValidDate_(startTsCell.getValue());
  const prevEndTs = parseValidDate_(endTsCell.getValue());

  // Close & log prior active ("In Progress") segment
  if (TIME_TRACKER_CONFIG.ACTIVE_STATUSES.has(oldStatus) && prevStartTs) {
    appendTimerLog_(taskId, row, oldStatus, 'ACTIVE', prevStartTs, now);
  }

  // Close & log prior paused ("Under Review" or "Waiting on Client") segment
  if (TIME_TRACKER_CONFIG.PAUSED_STATUSES.has(oldStatus)) {
    const pauseStart = prevEndTs || now;
    appendTimerLog_(taskId, row, oldStatus, 'PAUSED', pauseStart, now);
  }

  // 1. Pause status ("Under Review" or "Waiting on Client") -> stop timer & record end timestamp
  if (TIME_TRACKER_CONFIG.PAUSED_STATUSES.has(newStatus)) {
    startTsCell.clearContent();
    endTsCell.setValue(now);
    recalculateTaskHours_(sheet, row, now);
    return;
  }

  // 2. Resuming work ("In Progress") -> start new active timestamp & clear end timestamp
  if (TIME_TRACKER_CONFIG.ACTIVE_STATUSES.has(newStatus)) {
    startTsCell.setValue(now);
    endTsCell.clearContent();
    return;
  }

  // 3. Completed -> stop timer, finalize active hours, and set End Date (Col P) if blank
  if (TIME_TRACKER_CONFIG.TERMINAL_STATUSES.has(newStatus)) {
    startTsCell.clearContent();
    endTsCell.setValue(now);
    recalculateTaskHours_(sheet, row, now);

    if (!endDateCell.getValue()) {
      endDateCell.setValue(new Date(now.getFullYear(), now.getMonth(), now.getDate()));
    }
  }
}

/**
 * Recalculates Hours Spent (Col V) across OpsCentral using only ACTIVE ("In Progress")
 * intervals and strictly excluding "Under Review" and "Waiting on Client" time.
 */
function recalculateExistingHoursSpent() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TIME_TRACKER_CONFIG.SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Error: Sheet "' + TIME_TRACKER_CONFIG.SHEET_NAME + '" not found.');
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < TIME_TRACKER_CONFIG.START_ROW) return;

  const now = new Date();
  let updatedRows = 0;

  for (let row = TIME_TRACKER_CONFIG.START_ROW; row <= lastRow; row++) {
    const clientName = String(sheet.getRange(row, 2).getValue() || '').trim();
    const taskId = String(sheet.getRange(row, 1).getValue() || '').trim();
    if (!clientName && !taskId) continue;

    recalculateTaskHours_(sheet, row, now);
    updatedRows++;
  }

  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert(
    'Recalculated Hours Spent (Col V) for ' + updatedRows +
    ' tasks (excluding "Under Review" and "Waiting on Client").'
  );
}

function recalculateTaskHours_(sheet, row, referenceNow) {
  const now = referenceNow || new Date();
  const taskId = String(sheet.getRange(row, 1).getValue() || '').trim();
  const currentStatus = String(sheet.getRange(row, TIME_TRACKER_CONFIG.TASK_STATUS_COL).getValue() || '').trim();
  const openStartTs = parseValidDate_(sheet.getRange(row, TIME_TRACKER_CONFIG.STARTED_AT_COL).getValue());
  const hoursCell = sheet.getRange(row, TIME_TRACKER_CONFIG.HOURS_SPENT_COL);

  // Sum logged ACTIVE intervals (Mon-Sat, 10:00 AM - 7:00 PM), excluding PAUSED statuses
  let totalBusinessHours = getLoggedActiveBusinessHours_(taskId, row);

  // Add currently running segment ONLY if status is actively "In Progress" (never if paused/completed)
  if (
    TIME_TRACKER_CONFIG.ACTIVE_STATUSES.has(currentStatus) &&
    !TIME_TRACKER_CONFIG.PAUSED_STATUSES.has(currentStatus) &&
    openStartTs &&
    now > openStartTs
  ) {
    totalBusinessHours += calculateBusinessHours_(openStartTs, now);
  }

  hoursCell.setValue(Math.round(totalBusinessHours * 100) / 100);
}

function appendTimerLog_(taskId, row, status, bucket, startDate, endDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName(TIME_TRACKER_CONFIG.LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(TIME_TRACKER_CONFIG.LOG_SHEET_NAME);
    logSheet.appendRow([
      'Logged At', 'TaskID', 'OpsRow', 'Status', 'Bucket',
      'Start Time', 'End Time', 'Business Hours'
    ]);
    logSheet.hideSheet();
  }

  const bizHours = calculateBusinessHours_(startDate, endDate);
  logSheet.appendRow([
    new Date(),
    taskId,
    row,
    status,
    bucket,
    startDate,
    endDate,
    Math.round(bizHours * 10000) / 10000
  ]);
}

function getLoggedActiveBusinessHours_(taskId, row) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(TIME_TRACKER_CONFIG.LOG_SHEET_NAME);
  if (!logSheet || logSheet.getLastRow() < 2) return 0;

  const rows = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 8).getValues();
  let totalHours = 0;

  for (let i = 0; i < rows.length; i++) {
    const [ , loggedTaskId, loggedRow, loggedStatus, bucket, startVal, endVal ] = rows[i];
    const matchesTask = (taskId && String(loggedTaskId).trim() === taskId) || Number(loggedRow) === Number(row);
    if (!matchesTask) continue;

    // Strictly skip PAUSED statuses ("Under Review" & "Waiting on Client") and non-ACTIVE buckets
    const cleanStatus = String(loggedStatus || '').trim();
    if (bucket !== 'ACTIVE' || TIME_TRACKER_CONFIG.PAUSED_STATUSES.has(cleanStatus)) {
      continue;
    }

    const startDt = parseValidDate_(startVal);
    const endDt = parseValidDate_(endVal);
    if (startDt && endDt && endDt > startDt) {
      totalHours += calculateBusinessHours_(startDt, endDt);
    }
  }

  return totalHours;
}

/**
 * Calculates elapsed hours strictly within Mon-Sat, 10:00 AM - 7:00 PM
 */
function calculateBusinessHours_(startDate, endDate) {
  if (!startDate || !endDate || endDate <= startDate) return 0;

  let totalMs = 0;
  const cursor = new Date(startDate.getFullYear(), startDate.getMonth(), startDate.getDate());
  const endDay = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate());

  while (cursor <= endDay) {
    // 0 = Sunday -> skip completely
    if (cursor.getDay() !== 0) {
      const workStart = new Date(
        cursor.getFullYear(),
        cursor.getMonth(),
        cursor.getDate(),
        TIME_TRACKER_CONFIG.WORK_START_HOUR,
        0, 0, 0
      );
      const workEnd = new Date(
        cursor.getFullYear(),
        cursor.getMonth(),
        cursor.getDate(),
        TIME_TRACKER_CONFIG.WORK_END_HOUR,
        0, 0, 0
      );

      const effectiveStart = startDate > workStart ? startDate : workStart;
      const effectiveEnd = endDate < workEnd ? endDate : workEnd;

      if (effectiveEnd > effectiveStart) {
        totalMs += (effectiveEnd.getTime() - effectiveStart.getTime());
      }
    }
    cursor.setDate(cursor.getDate() + 1);
  }

  return totalMs / (1000 * 60 * 60);
}

function parseValidDate_(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  const parsed = new Date(val);
  return isNaN(parsed.getTime()) ? null : parsed;
}


// ============================================================================
// 3. AUTOMATED EMAIL ALERTS (Assignment & Review)
// ============================================================================
const EMAIL_ALERT_CONFIG = {
  TRACKER_SHEET_NAME: 'OpsCentral',
  EMPLOYEE_SHEET_NAME: '_employee_master_',
  DEFAULT_REVIEWER_NAME: 'Kundan Kumar',
  FALLBACK_REVIEWER_EMAIL: 'pcskundan@cskundan.com',
  COLS: {
    TASK_ID: 1,        // Col A
    CLIENT_NAME: 2,    // Col B
    COMPANY_POC: 3,    // Col C
    SERVICE: 4,        // Col D
    DELIVERABLE: 5,    // Col E
    NOTES: 6,          // Col F
    ASSIGNED_TO: 7,    // Col G
    ASSIST: 8,         // Col H
    REVIEWER: 9,       // Col I
    REVIEW_STATUS: 10, // Col J (Checkbox)
    DUE_DATE: 17,      // Col Q
    TASK_STATUS: 20,   // Col T
    PROJECT_LINK: 21   // Col U
  }
};

function handleEmailAlertsEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== EMAIL_ALERT_CONFIG.TRACKER_SHEET_NAME) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < 2 || e.range.getNumRows() > 1) return;

  const c = EMAIL_ALERT_CONFIG.COLS;
  const rowVals = sheet.getRange(row, 1, 1, c.PROJECT_LINK).getValues()[0];
  const richLink = sheet.getRange(row, c.PROJECT_LINK).getRichTextValue();
  const projectUrl = (richLink && richLink.getLinkUrl())
    ? richLink.getLinkUrl()
    : (rowVals[c.PROJECT_LINK - 1] || '').toString().trim();

  let reviewer = (rowVals[c.REVIEWER - 1] || '').toString().trim();
  const hasTaskContext =
    rowVals[c.CLIENT_NAME - 1] ||
    rowVals[c.SERVICE - 1] ||
    rowVals[c.DELIVERABLE - 1] ||
    rowVals[c.ASSIGNED_TO - 1];

  if (!reviewer && hasTaskContext && col !== c.REVIEWER) {
    reviewer = EMAIL_ALERT_CONFIG.DEFAULT_REVIEWER_NAME;
    sheet.getRange(row, c.REVIEWER).setValue(reviewer);
  }

  const taskId = rowVals[c.TASK_ID - 1] || ('Row ' + row);
  const clientName = rowVals[c.CLIENT_NAME - 1] || 'Unspecified Client';
  const poc = rowVals[c.COMPANY_POC - 1] || '-';
  const service = rowVals[c.SERVICE - 1] || '-';
  const deliverable = rowVals[c.DELIVERABLE - 1] || '-';
  const notes = (rowVals[c.NOTES - 1] || '').toString().trim();
  const assignedTo = (rowVals[c.ASSIGNED_TO - 1] || '').toString().trim();
  const assist = (rowVals[c.ASSIST - 1] || '').toString().trim();
  const dueDate = formatAlertDate_(rowVals[c.DUE_DATE - 1]);

  const empMap = getActiveEmployeeEmailMap_();
  const newVal = (e.value || '').toString().trim();

  if ((col === c.ASSIGNED_TO || col === c.ASSIST) && newVal) {
    const targetEmail = empMap[newVal.toLowerCase()];
    if (targetEmail) {
      const roleTitle = col === c.ASSIGNED_TO ? 'Primary Assignee' : 'Supporting (Assist)';
      const subject = `[Task Assigned - ${roleTitle}] ${taskId} | ${clientName}`;
      const body =
        `Hi ${newVal},\n\n` +
        `You have been assigned as ${roleTitle} on the following task:\n\n` +
        `• Task ID: ${taskId}\n` +
        `• Client Name: ${clientName}\n` +
        `• Company POC: ${poc}\n` +
        `• Service: ${service}\n` +
        `• Deliverable: ${deliverable}\n` +
        (notes ? `• Notes: ${notes}\n` : '') +
        `• Assigned To: ${assignedTo || '-'}\n` +
        `• Assist: ${assist || '-'}\n` +
        `• Reviewer: ${reviewer || EMAIL_ALERT_CONFIG.DEFAULT_REVIEWER_NAME}\n` +
        `• Due Date: ${dueDate}\n` +
        (projectUrl ? `• Project Folder: ${projectUrl}\n` : '') +
        `\nPlease update Task Status to "In Progress" when you start.\n\n` +
        `Regards,\nKundan & Associates Automation`;

      safeSendAlertEmail_(targetEmail, subject, body);
    }
  }

  if (col === c.TASK_STATUS && newVal === 'Under Review') {
    const effectiveReviewer = reviewer || EMAIL_ALERT_CONFIG.DEFAULT_REVIEWER_NAME;
    const reviewerEmail =
      empMap[effectiveReviewer.toLowerCase()] ||
      empMap[EMAIL_ALERT_CONFIG.DEFAULT_REVIEWER_NAME.toLowerCase()] ||
      EMAIL_ALERT_CONFIG.FALLBACK_REVIEWER_EMAIL;

    const subject = `[Under Review] ${taskId} | ${clientName} — ${deliverable}`;
    const body =
      `Hi ${effectiveReviewer},\n\n` +
      `The following task has been marked "Under Review" and is awaiting review:\n\n` +
      `• Task ID: ${taskId}\n` +
      `• Client Name: ${clientName}\n` +
      `• Company POC: ${poc}\n` +
      `• Service: ${service}\n` +
      `• Deliverable: ${deliverable}\n` +
      (notes ? `• Notes: ${notes}\n` : '') +
      `• Assigned To: ${assignedTo || '-'}\n` +
      `• Assist: ${assist || '-'}\n` +
      `• Due Date: ${dueDate}\n` +
      (projectUrl ? `• Project Folder: ${projectUrl}\n` : '') +
      `\nOnce reviewed, please tick Review Status (Col J) as TRUE.\n\n` +
      `Regards,\nKundan & Associates Automation`;

    safeSendAlertEmail_(reviewerEmail, subject, body);
  }

  const isCheckedTrue = e.value === 'TRUE' || e.value === true;
  if (col === c.REVIEW_STATUS && isCheckedTrue) {
    const effectiveReviewer = reviewer || EMAIL_ALERT_CONFIG.DEFAULT_REVIEWER_NAME;
    const assigneeEmail = assignedTo ? empMap[assignedTo.toLowerCase()] : '';
    const assistEmail = assist ? empMap[assist.toLowerCase()] : '';

    if (assigneeEmail) {
      const subject = `[Review Approved - Ready for Delivery] ${taskId} | ${clientName}`;
      const body =
        `Hi ${assignedTo},\n\n` +
        `Good news — ${effectiveReviewer} has reviewed and marked Review Status as done for the task below.\n` +
        `You can now deliver it to the client and update Task Status to "Completed".\n\n` +
        `• Task ID: ${taskId}\n` +
        `• Client Name: ${clientName}\n` +
        `• Company POC: ${poc}\n` +
        `• Service: ${service}\n` +
        `• Deliverable: ${deliverable}\n` +
        (notes ? `• Notes: ${notes}\n` : '') +
        `• Reviewed By: ${effectiveReviewer}\n` +
        `• Assist: ${assist || '-'}\n` +
        `• Due Date: ${dueDate}\n` +
        (projectUrl ? `• Project Folder: ${projectUrl}\n` : '') +
        `\nRegards,\nKundan & Associates Automation`;

      safeSendAlertEmail_(assigneeEmail, subject, body, assistEmail || '');
    }
  }
}

function getActiveEmployeeEmailMap_() {
  const map = {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const empSheet = ss.getSheetByName(EMAIL_ALERT_CONFIG.EMPLOYEE_SHEET_NAME);
  if (!empSheet) return map;

  const lastRow = empSheet.getLastRow();
  if (lastRow < 2) return map;

  const rows = empSheet.getRange(2, 1, lastRow - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    const name = (rows[i][0] || '').toString().trim().toLowerCase();
    const email = (rows[i][1] || '').toString().trim();
    const status = (rows[i][2] || 'Active').toString().trim().toLowerCase();

    if (name && email && email.includes('@') && status === 'active') {
      map[name] = email;
    }
  }
  return map;
}

function safeSendAlertEmail_(recipient, subject, body, ccEmail) {
  try {
    const options = { to: recipient, subject: subject, body: body };
    if (ccEmail && ccEmail !== recipient) {
      options.cc = ccEmail;
    }
    MailApp.sendEmail(options);
  } catch (err) {
    Logger.log('Alert email error (' + recipient + '): ' + err.message);
  }
}

function formatAlertDate_(val) {
  if (!val) return 'Not set';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val)) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'dd-MM-yyyy');
  }
  return val.toString();
}


// ============================================================================
// 4. 1-CLICK SORT ACTIVE QUEUE FUNNEL (Strictly scoped to _active_queue_)
// Order: Not Started -> In Progress -> Under Review -> Waiting on Client -> Completed
// ============================================================================
function sortActiveTasksToTop() {
  const QUEUE_SHEET_NAME = '_active_queue_';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(QUEUE_SHEET_NAME);

  if (!sheet) {
    SpreadsheetApp.getUi().alert('Error: Sheet "' + QUEUE_SHEET_NAME + '" not found.');
    return;
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return;

  const fullRange = sheet.getRange(2, 1, lastRow - 1, lastCol);
  const values = fullRange.getValues();

  // Locate last populated row in _active_queue_ (Client Name col index 1 or Deliverable col index 4)
  let activeDataRowCount = 0;
  for (let i = values.length - 1; i >= 0; i--) {
    const clientName = String(values[i][1] || '').trim();
    const deliverable = String(values[i][4] || '').trim();
    if (clientName || deliverable) {
      activeDataRowCount = i + 1;
      break;
    }
  }

  if (activeDataRowCount < 2) {
    SpreadsheetApp.getUi().alert('Not enough populated task rows to sort in ' + QUEUE_SHEET_NAME + '.');
    return;
  }

  // Locate "Task Status" and "Due Date" dynamically by header name in _active_queue_,
  // falling back to 0-based indices 15 (Col P) and 12 (Col M) if headers differ
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const statusHeaderIdx = headers.indexOf('Task Status');
  const dueHeaderIdx = headers.indexOf('Due Date');
  const statusIdx = statusHeaderIdx >= 0 ? statusHeaderIdx : 15;
  const dueIdx = dueHeaderIdx >= 0 ? dueHeaderIdx : 12;

  const statusWeight = {
    'Not Started': 1,
    'In Progress': 2,
    'Under Review': 3,
    'Waiting on Client': 4,
    '': 5,
    'Completed': 6
  };

  const helperCol = lastCol + 1;
  const sortKeys = [];

  for (let i = 0; i < activeDataRowCount; i++) {
    const status = String(values[i][statusIdx] || '').trim();
    const dueDate = values[i][dueIdx];
    const weight = Object.prototype.hasOwnProperty.call(statusWeight, status) ? statusWeight[status] : 5;

    const parsedDue = parseValidDate_(dueDate);
    const dueMs = parsedDue ? parsedDue.getTime() : 9999999999999;

    const compositeKey = `${weight}_${String(dueMs).padStart(15, '0')}`;
    sortKeys.push([compositeKey]);
  }

  sheet.getRange(2, helperCol, activeDataRowCount, 1).setValues(sortKeys);

  const sortRange = sheet.getRange(2, 1, activeDataRowCount, helperCol);
  sortRange.sort({ column: helperCol, ascending: true });

  sheet.getRange(2, helperCol, activeDataRowCount, 1).clearContent();

  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert(
    'Sorted ' + QUEUE_SHEET_NAME + ': Not Started → In Progress → Under Review → Waiting on Client → Completed.'
  );
}


// ============================================================================
// WEEKLY DASHBOARD A4 PDF SNAPSHOT & EMAIL AUTOMATION (SATURDAYS, 8:00 PM IST)
// ============================================================================
const SNAPSHOT_CONFIG = {
  SHEET_NAME: 'Dashboard & Analytics',
  DRIVE_FOLDER_ID: '11P4pa63GHmta012lTRt2fEb9_-sdNSiZ',
  RECIPIENT_EMAIL: 'pcskundan@cskundan.com',
  TIMEZONE: 'Asia/Kolkata',
  CELLS: {
    MONTH: 'B6',
    WEEK: 'D6',
    COMPARISON: 'F6',
    CUSTOM_START: 'H6',
    CUSTOM_END: 'L6',
    CLIENT: 'N6',
    SERVICE: 'B8',
    DELIVERABLE: 'E8',
    ASSIGNED_TO: 'H8',
    ASSIST: 'M8'
  },
  DEFAULTS: {
    MONTH: 'Current Month',   // Resolves dynamically to Dec 2026 (and future months automatically)
    WEEK: 'All Weeks',
    COMPARISON: 'MoM',
    CLIENT: 'All Clients',
    SERVICE: 'All Services',
    DELIVERABLE: 'All Deliverables',
    ASSIGNED_TO: 'All Staff',
    ASSIST: 'All Assist'
  }
};

/**
 * Trigger entry point (keeps existing function name so your Saturday trigger works).
 * Runs ONLY on Saturdays in IST for that week (Monday–Saturday).
 */
function sendDailyDashboardSnapshot() {
  runWeeklyDashboardSnapshot_(false);
}

/**
 * Manual test entry point (generates weekly PDF on any day from the menu/editor).
 */
function sendWeeklyDashboardSnapshotManual() {
  runWeeklyDashboardSnapshot_(true);
}

/**
 * Core weekly snapshot runner:
 * 1. Sets Comparison = Custom, Custom Start = Monday, Custom End = Saturday (of current week)
 * 2. Exports "Dashboard & Analytics" as an A4 PDF and saves to Drive
 * 3. Emails PDF as a physical attachment to pcskundan@cskundan.com
 * 4. Restores dashboard filters (including clearing H6 & L6) in `finally`
 */
function runWeeklyDashboardSnapshot_(ignoreDayCheck) {
  const tz = SNAPSHOT_CONFIG.TIMEZONE;
  const now = new Date();

  const dayName = Utilities.formatDate(now, tz, 'EEE'); // 'Sat' on Saturdays
  if (!ignoreDayCheck && dayName !== 'Sat') {
    Logger.log('Skipping weekly dashboard PDF snapshot on ' + dayName + ' (runs Saturdays only).');
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dashSheet = ss.getSheetByName(SNAPSHOT_CONFIG.SHEET_NAME);
  if (!dashSheet) {
    throw new Error('Sheet "' + SNAPSHOT_CONFIG.SHEET_NAME + '" not found.');
  }

  // Compute Monday (start) -> Saturday (end) of the current week in IST
  const isoDayNum = Number(Utilities.formatDate(now, tz, 'u')); // Mon=1 ... Sat=6, Sun=7
  const daysSinceMonday = isoDayNum === 7 ? 6 : isoDayNum - 1;
  const weekStartDate = new Date(now.getTime() - daysSinceMonday * 86400000);
  const weekEndDate = now;

  const weekStartStr = Utilities.formatDate(weekStartDate, tz, 'yyyy-MM-dd');
  const weekEndStr = Utilities.formatDate(weekEndDate, tz, 'yyyy-MM-dd');
  const displayStart = Utilities.formatDate(weekStartDate, tz, 'dd MMM yyyy');
  const displayEnd = Utilities.formatDate(weekEndDate, tz, 'dd MMM yyyy');

  const c = SNAPSHOT_CONFIG.CELLS;
  const d = SNAPSHOT_CONFIG.DEFAULTS;

  try {
    // 1. Apply clean Custom Week filter state (Monday to Saturday)
    dashSheet.getRange(c.MONTH).setValue('All Months');
    dashSheet.getRange(c.WEEK).setValue(d.WEEK);
    dashSheet.getRange(c.CLIENT).setValue(d.CLIENT);
    dashSheet.getRange(c.SERVICE).setValue(d.SERVICE);
    dashSheet.getRange(c.DELIVERABLE).setValue(d.DELIVERABLE);
    dashSheet.getRange(c.ASSIGNED_TO).setValue(d.ASSIGNED_TO);
    dashSheet.getRange(c.ASSIST).setValue(d.ASSIST);

    dashSheet.getRange(c.COMPARISON).setValue('Custom');
    dashSheet.getRange(c.CUSTOM_START).setNumberFormat('@').setValue(weekStartStr);
    dashSheet.getRange(c.CUSTOM_END).setNumberFormat('@').setValue(weekEndStr);

    // Flush & wait so formulas and charts finish recalculating before export
    SpreadsheetApp.flush();
    Utilities.sleep(6000);

    // 2. Export "Dashboard & Analytics" tab as A4 Landscape PDF
    const pdfName = `Kundan_Associates_Weekly_Dashboard_${weekStartStr}_to_${weekEndStr}.pdf`;
    const pdfBlob = exportSheetAsA4Pdf_(ss, dashSheet, pdfName);

    // 3. Save physical PDF copy to target Google Drive folder
    const folder = DriveApp.getFolderById(SNAPSHOT_CONFIG.DRIVE_FOLDER_ID);
    const savedFile = folder.createFile(pdfBlob);

    // 4. Send email with physical PDF attachment
    const subject = `Kundan & Associates • Weekly Delivery & Analytics Snapshot (${displayStart} – ${displayEnd})`;
    const body =
      `Hi Team,\n\n` +
      `Please find attached the weekly A4 PDF snapshot of the Executive Delivery & Analytics Dashboard for the week of ${displayStart} to ${displayEnd} (Comparison: Custom | ${weekStartStr} to ${weekEndStr}).\n\n` +
      `• Drive Archive Copy: ${savedFile.getUrl()}\n\n` +
      `Regards,\nKundan & Associates Automation`;

    MailApp.sendEmail({
      to: SNAPSHOT_CONFIG.RECIPIENT_EMAIL,
      subject: subject,
      body: body,
      attachments: [savedFile.getAs(MimeType.PDF)]
    });
  } finally {
    // 5. Restore dashboard filters back to defaults (and clear Custom Start/End)
    resetDashboardFiltersToDefault_(dashSheet);
  }
}

/**
 * Resets all Dashboard & Analytics filter controls back to default state
 */
function resetDashboardFiltersToDefault_(dashSheet) {
  const c = SNAPSHOT_CONFIG.CELLS;
  const d = SNAPSHOT_CONFIG.DEFAULTS;

  dashSheet.getRange(c.MONTH).setValue(d.MONTH);
  dashSheet.getRange(c.WEEK).setValue(d.WEEK);
  dashSheet.getRange(c.COMPARISON).setValue(d.COMPARISON);
  dashSheet.getRange(c.CUSTOM_START).clearContent();
  dashSheet.getRange(c.CUSTOM_END).clearContent();
  dashSheet.getRange(c.CLIENT).setValue(d.CLIENT);
  dashSheet.getRange(c.SERVICE).setValue(d.SERVICE);
  dashSheet.getRange(c.DELIVERABLE).setValue(d.DELIVERABLE);
  dashSheet.getRange(c.ASSIGNED_TO).setValue(d.ASSIGNED_TO);
  dashSheet.getRange(c.ASSIST).setValue(d.ASSIST);

  SpreadsheetApp.flush();
}

/**
 * Exports a single worksheet as an A4 Landscape PDF fitted cleanly to page width
 */
function exportSheetAsA4Pdf_(ss, sheet, fileName) {
  const ssId = ss.getId();
  const sheetId = sheet.getSheetId();

  const exportUrl =
    'https://docs.google.com/spreadsheets/d/' + ssId + '/export?' +
    'format=pdf' +
    '&gid=' + sheetId +
    '&size=A4' +              // A4 paper size
    '&portrait=false' +       // Landscape orientation so wide dashboard columns fit cleanly
    '&fitw=true' +            // Fit all dashboard columns onto 1 page width
    '&sheetnames=false' +
    '&printtitle=false' +
    '&pagenumbers=false' +
    '&gridlines=false' +
    '&fzr=false' +
    '&top_margin=0.35' +
    '&bottom_margin=0.35' +
    '&left_margin=0.35' +
    '&right_margin=0.35';

  const response = UrlFetchApp.fetch(exportUrl, {
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
    },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error('PDF export failed (HTTP ' + response.getResponseCode() + '): ' + response.getContentText());
  }

  return response.getBlob().setName(fileName);
}

/**
 * Run once (from menu or Apps Script editor) to schedule weekly execution every Saturday at 8:00 PM IST
 */
function createDaily8PMTrigger() {
  // Remove any existing snapshot triggers to prevent duplicates
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendDailyDashboardSnapshot') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // Schedule weekly run every Saturday between 8:00 PM and 9:00 PM IST
  ScriptApp.newTrigger('sendDailyDashboardSnapshot')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SATURDAY)
    .atHour(20)
    .inTimezone(SNAPSHOT_CONFIG.TIMEZONE)
    .create();

  SpreadsheetApp.getUi().alert('Scheduled! Weekly dashboard PDF snapshot will run every Saturday at 8:00 PM IST.');
}


// ============================================================================
// KUNDAN & ASSOCIATES — VALUE-ADD AUTOMATION SUITE (POINTS 1, 4 & 5)
// ============================================================================
const KUNDAN_OPS_CONFIG = {
  OPS_SHEET: 'OpsCentral',
  EMP_SHEET: '_employee_master_',
  CLIENT_SHEET: '_client_master_',
  WORK_SHEET: '_nature_of_work_',
  AUDIT_SHEET: '_hygiene_audit_',
  ADMIN_EMAIL: 'admin@cskundan.com',
  TIMEZONE: 'Asia/Kolkata',
  DUE_SOON_DAYS: 3,
  // 1-based column indices in OpsCentral
  COL: {
    TASK_ID: 1,         // A
    CLIENT_NAME: 2,     // B
    COMPANY_POC: 3,     // C
    SERVICE: 4,         // D
    DELIVERABLE: 5,     // E
    NOTES: 6,           // F
    ASSIGNED_TO: 7,     // G
    ASSIST: 8,          // H
    REVIEWER: 9,        // I
    REVIEW_STATUS: 10,  // J
    FEES_QUOTE: 11,     // K
    FEE_STATUS: 12,     // L
    CHALLAN_FEES: 13,   // M
    INVOICE_NO: 14,     // N
    START_DATE: 15,     // O
    END_DATE: 16,       // P
    DUE_DATE: 17,       // Q
    DAYS_ELAPSED: 18,   // R
    PRIORITY: 19,       // S
    TASK_STATUS: 20,    // T
    DRIVE_LOC: 21,      // U
    HOURS_SPENT: 22,    // V
    KEY_ACHIEVE: 23,    // W
    BLOCKERS: 24,       // X
    STD_HOURS: 27,      // AA
    START_TS: 28,       // AB
    END_TS: 29          // AC
  }
};

/**
 * Single merged Automation menu
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('⚡ Automation⚡')
    .addItem('1. Generate Client Folders (Next Batch)', 'createClientFolderStructure')
    .addItem('1b. Reset Folder Batch Checkpoint', 'resetFolderGenCheckpoint')
    .addSeparator()
    .addItem('2. Send Weekly Dashboard PDF Now (Sat Guard)', 'sendDailyDashboardSnapshot')
    .addItem('2b. Test Weekly Dashboard PDF Now (Any Day)', 'sendWeeklyDashboardSnapshotManual')
    .addItem('2c. Setup Saturday 8:00 PM IST PDF Trigger', 'createDaily8PMTrigger')
    .addSeparator()
    .addItem('3. Send Due-Date & Missing-Deadline Alerts Now', 'sendDueDateEscalationDigest')
    .addItem('3b. Setup 9:00 AM IST Due-Date Alert Trigger', 'createDaily9AMDueDateTrigger')
    .addSeparator()
    .addItem('4. Generate Client Delivery Summary Drafts (Gmail)', 'createClientDeliverySummaryDrafts')
    .addItem('5. Run Data Hygiene & Guardrail Audit', 'runDataHygieneAudit')
    .addItem('6. Sort Active Tasks to Top', 'sortActiveTasksToTop')
    .addToUi();
}

// ============================================================================
// POINT 1: AUTOMATED DUE-DATE & MISSING-DEADLINE ESCALATION ALERTS (9:00 AM IST)
// ============================================================================
function sendDueDateEscalationDigest() {
  const tz = KUNDAN_OPS_CONFIG.TIMEZONE;
  const now = new Date();
  if (Utilities.formatDate(now, tz, 'EEE') === 'Sun') {
    Logger.log('Skipping due-date alert digest on Sunday.');
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const opsSheet = ss.getSheetByName(KUNDAN_OPS_CONFIG.OPS_SHEET);
  const empMap = getEmployeeEmailMap_(ss);
  const C = KUNDAN_OPS_CONFIG.COL;

  const lastRow = opsSheet.getLastRow();
  if (lastRow < 2) return;
  const data = opsSheet.getRange(2, 1, lastRow - 1, 29).getValues();

  const todayMidnight = parseLocalMidnight_(Utilities.formatDate(now, tz, 'yyyy-MM-dd'));
  const soonCutoff = new Date(todayMidnight.getTime() + KUNDAN_OPS_CONFIG.DUE_SOON_DAYS * 86400000);

  const overdue = [];
  const dueSoon = [];
  const missingDue = [];
  const byEmployee = {};

  data.forEach(row => {
    const taskId = String(row[C.TASK_ID - 1] || '').trim();
    const client = String(row[C.CLIENT_NAME - 1] || '').trim();
    const status = String(row[C.TASK_STATUS - 1] || '').trim();
    if (!taskId || !client || status === 'Completed') return;

    const item = {
      taskId: taskId,
      client: client,
      service: String(row[C.SERVICE - 1] || '').trim(),
      deliverable: String(row[C.DELIVERABLE - 1] || '').trim(),
      assignedTo: String(row[C.ASSIGNED_TO - 1] || 'Unassigned').trim(),
      priority: String(row[C.PRIORITY - 1] || 'Medium').trim(),
      status: status || 'Not Started',
      dueRaw: row[C.DUE_DATE - 1]
    };

    let bucket = null;
    if (!item.dueRaw || String(item.dueRaw).trim() === '') {
      item.dueLabel = 'Missing';
      missingDue.push(item);
      bucket = 'Missing Deadline';
    } else {
      const dueDate = parseSheetDate_(item.dueRaw);
      if (!dueDate) {
        item.dueLabel = String(item.dueRaw);
        missingDue.push(item);
        bucket = 'Invalid / Missing Deadline';
      } else {
        item.dueLabel = Utilities.formatDate(dueDate, tz, 'dd MMM yyyy');
        if (dueDate < todayMidnight) {
          overdue.push(item);
          bucket = 'OVERDUE';
        } else if (dueDate <= soonCutoff) {
          dueSoon.push(item);
          bucket = 'Due Within 3 Days';
        }
      }
    }

    if (bucket) {
      item.bucket = bucket;
      if (!byEmployee[item.assignedTo]) byEmployee[item.assignedTo] = [];
      byEmployee[item.assignedTo].push(item);
    }
  });

  if (overdue.length === 0 && dueSoon.length === 0 && missingDue.length === 0) {
    Logger.log('All open tasks have valid future due dates. No alert needed.');
    return;
  }

  const displayDate = Utilities.formatDate(now, tz, 'dd MMM yyyy');

  // 1. Send full executive digest to Admin
  const adminHtml = buildEscalationHtml_(
    `Kundan & Associates • Daily Deadline & Compliance Watchlist (${displayDate})`,
    overdue,
    dueSoon,
    missingDue
  );
  MailApp.sendEmail({
    to: KUNDAN_OPS_CONFIG.ADMIN_EMAIL,
    subject: `⚠️ Compliance Watchlist (${displayDate}): ${overdue.length} Overdue | ${dueSoon.length} Due Soon | ${missingDue.length} Missing Due Date`,
    htmlBody: adminHtml
  });

  // 2. Send personalized task alerts to each active staff member
  Object.keys(byEmployee).forEach(empName => {
    const email = empMap[empName.toLowerCase()];
    if (!email || email.toLowerCase() === KUNDAN_OPS_CONFIG.ADMIN_EMAIL.toLowerCase()) return;

    const items = byEmployee[empName];
    const empOverdue = items.filter(i => i.bucket === 'OVERDUE');
    const empSoon = items.filter(i => i.bucket === 'Due Within 3 Days');
    const empMissing = items.filter(i => i.bucket.indexOf('Missing') !== -1);

    const empHtml = buildEscalationHtml_(
      `Hi ${empName} • Your Task Deadlines & Missing Due Dates (${displayDate})`,
      empOverdue,
      empSoon,
      empMissing
    );
    MailApp.sendEmail({
      to: email,
      subject: `📌 Action Required (${displayDate}): ${items.length} Task(s) Need Deadline Attention`,
      htmlBody: empHtml
    });
  });
}

function createDaily9AMDueDateTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sendDueDateEscalationDigest') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('sendDueDateEscalationDigest')
    .timeBased()
    .atHour(9)
    .everyDays(1)
    .inTimezone(KUNDAN_OPS_CONFIG.TIMEZONE)
    .create();

  SpreadsheetApp.getUi().alert('Scheduled! Daily deadline escalation alerts will run every day at 9:00 AM IST (excluding Sundays).');
}

// ============================================================================
// POINT 4: CLIENT DELIVERY SUMMARY DRAFTS IN GMAIL
// ============================================================================
function createClientDeliverySummaryDrafts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const opsSheet = ss.getSheetByName(KUNDAN_OPS_CONFIG.OPS_SHEET);
  const clientMap = getClientMasterMap_(ss);
  const C = KUNDAN_OPS_CONFIG.COL;
  const tz = KUNDAN_OPS_CONFIG.TIMEZONE;
  const displayDate = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy');

  const lastRow = opsSheet.getLastRow();
  if (lastRow < 2) return;
  const data = opsSheet.getRange(2, 1, lastRow - 1, 24).getValues();

  const grouped = {};
  data.forEach(row => {
    const taskId = String(row[C.TASK_ID - 1] || '').trim();
    const client = String(row[C.CLIENT_NAME - 1] || '').trim();
    const status = String(row[C.TASK_STATUS - 1] || '').trim();
    if (!taskId || !client || !status) return;

    if (!grouped[client]) {
      grouped[client] = { completed: [], active: [], waiting: [] };
    }
    const entry = {
      taskId: taskId,
      service: String(row[C.SERVICE - 1] || '').trim(),
      deliverable: String(row[C.DELIVERABLE - 1] || '').trim(),
      status: status,
      dueRaw: row[C.DUE_DATE - 1],
      notes: String(row[C.NOTES - 1] || '').trim()
    };

    if (status === 'Completed') grouped[client].completed.push(entry);
    else if (status === 'Waiting on Client') grouped[client].waiting.push(entry);
    else grouped[client].active.push(entry);
  });

  let draftsCreated = 0;
  let skippedNoEmail = 0;

  Object.keys(grouped).forEach(client => {
    const info = clientMap[client.toLowerCase()];
    if (!info || !info.email) {
      skippedNoEmail++;
      return;
    }

    const g = grouped[client];
    if (g.completed.length === 0 && g.active.length === 0 && g.waiting.length === 0) return;

    const pocName = info.poc || 'Sir/Madam';
    const subject = `Status Update: Compliance & Secretarial Deliverables – ${client} (${displayDate})`;

    const formatList = (arr) =>
      arr.length === 0
        ? '  • None at this time\n'
        : arr.map(t => {
            const due = t.dueRaw ? ` | Due: ${formatAnyDate_(t.dueRaw, tz)}` : '';
            return `  • [${t.taskId}] ${t.deliverable} (${t.service}) — ${t.status}${due}`;
          }).join('\n') + '\n';

    const body =
      `Dear ${pocName},\n\n` +
      `Greetings from Kundan & Associates.\n\n` +
      `Please find below the current status summary of ongoing and completed assignments for ${client} as of ${displayDate}:\n\n` +
      `1. ACTION / INFORMATION AWAITED FROM YOUR END (${g.waiting.length})\n` +
      formatList(g.waiting) + `\n` +
      `2. WORK IN PROGRESS / UNDER REVIEW (${g.active.length})\n` +
      formatList(g.active) + `\n` +
      `3. COMPLETED DELIVERABLES (${g.completed.length})\n` +
      formatList(g.completed) + `\n` +
      `Kindly share any pending documents/confirmations listed under Section 1 so we can ensure timely statutory filings.\n\n` +
      `Warm regards,\n` +
      `Kundan & Associates\n`;

    GmailApp.createDraft(info.email, subject, body, {
      cc: KUNDAN_OPS_CONFIG.ADMIN_EMAIL
    });
    draftsCreated++;
  });

  SpreadsheetApp.getUi().alert(
    `Client Summary Drafts Complete!\n\n` +
    `• Gmail Drafts Created: ${draftsCreated}\n` +
    `• Clients Skipped (No SPOC Email in _client_master_): ${skippedNoEmail}\n\n` +
    `Open Gmail → Drafts to review and send.`
  );
}

// ============================================================================
// POINT 5: DATA HYGIENE & INPUT GUARDRAIL VALIDATOR
// ============================================================================
function runDataHygieneAudit() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const opsSheet = ss.getSheetByName(KUNDAN_OPS_CONFIG.OPS_SHEET);
  const validPairs = getValidServiceDeliverableSet_(ss);
  const C = KUNDAN_OPS_CONFIG.COL;

  const lastRow = opsSheet.getLastRow();
  if (lastRow < 2) return;
  const data = opsSheet.getRange(2, 1, lastRow - 1, 29).getValues();

  const findings = [];

  data.forEach((row, idx) => {
    const rowNum = idx + 2;
    const taskId = String(row[C.TASK_ID - 1] || '').trim();
    const client = String(row[C.CLIENT_NAME - 1] || '').trim();
    const service = String(row[C.SERVICE - 1] || '').trim();
    const deliverable = String(row[C.DELIVERABLE - 1] || '').trim();
    const assigned = String(row[C.ASSIGNED_TO - 1] || '').trim();
    const startDate = row[C.START_DATE - 1];
    const endDate = row[C.END_DATE - 1];
    const dueDate = row[C.DUE_DATE - 1];
    const status = String(row[C.TASK_STATUS - 1] || '').trim();
    const hours = Number(row[C.HOURS_SPENT - 1] || 0);
    const startTs = row[C.START_TS - 1];

    // Skip completely empty template rows
    if (!client && !service && !deliverable && !status) return;

    const issues = [];
    if (!client) issues.push('Missing Client Name');
    if (!assigned) issues.push('Unassigned Task (Missing Assigned To)');
    if (service && deliverable && validPairs.size > 0) {
      const key = `${service.toLowerCase()}||${deliverable.toLowerCase()}`;
      if (!validPairs.has(key)) {
        issues.push(`Deliverable "${deliverable}" does not match Service "${service}"`);
      }
    }
    if (status && status !== 'Completed' && (!dueDate || String(dueDate).trim() === '')) {
      issues.push('Open Task Missing Due Date');
    }
    if (status === 'Completed' && !endDate) {
      issues.push('Completed Task Missing End Date');
    }
    if (hours > 0 && !startDate && !startTs) {
      issues.push('Hours Logged Without Start Date/Timestamp');
    }

    if (issues.length > 0) {
      findings.push([rowNum, taskId || `Row ${rowNum}`, client || '—', assigned || 'Unassigned', status || 'Blank', issues.join('; ')]);
    }
  });

  // Write audit report to _hygiene_audit_ sheet
  let auditSheet = ss.getSheetByName(KUNDAN_OPS_CONFIG.AUDIT_SHEET);
  if (!auditSheet) {
    auditSheet = ss.insertSheet(KUNDAN_OPS_CONFIG.AUDIT_SHEET);
  }
  auditSheet.clear();
  const headers = ['OpsCentral Row', 'TaskID', 'Client Name', 'Assigned To', 'Task Status', 'Hygiene Issues Found'];
  auditSheet.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setBackground('#143264')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  auditSheet.setFrozenRows(1);

  if (findings.length > 0) {
    auditSheet.getRange(2, 1, findings.length, headers.length).setValues(findings);
    auditSheet.autoResizeColumns(1, headers.length);
  }

  SpreadsheetApp.getUi().alert(
    `Data Hygiene Audit Complete!\n\n` +
    `• Rows with Input/Completeness Issues: ${findings.length}\n` +
    `• Full row-by-row report saved in tab: "${KUNDAN_OPS_CONFIG.AUDIT_SHEET}"`
  );
}

// ============================================================================
// INTERNAL HELPERS
// ============================================================================
function getEmployeeEmailMap_(ss) {
  const sheet = ss.getSheetByName(KUNDAN_OPS_CONFIG.EMP_SHEET);
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  rows.forEach(r => {
    const name = String(r[0] || '').trim();
    const email = String(r[1] || '').trim();
    const status = String(r[2] || '').trim();
    if (name && email && status.toLowerCase() === 'active') {
      map[name.toLowerCase()] = email;
    }
  });
  return map;
}

function getClientMasterMap_(ss) {
  const sheet = ss.getSheetByName(KUNDAN_OPS_CONFIG.CLIENT_SHEET);
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
  rows.forEach(r => {
    const name = String(r[0] || '').trim();
    const email = String(r[1] || '').trim();
    const poc = String(r[4] || '').trim();
    if (name) {
      map[name.toLowerCase()] = { email: email, poc: poc };
    }
  });
  return map;
}

function getValidServiceDeliverableSet_(ss) {
  const sheet = ss.getSheetByName(KUNDAN_OPS_CONFIG.WORK_SHEET);
  const set = new Set();
  if (!sheet || sheet.getLastRow() < 2) return set;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  rows.forEach(r => {
    const s = String(r[0] || '').trim().toLowerCase();
    const d = String(r[1] || '').trim().toLowerCase();
    if (s && d) set.add(`${s}||${d}`);
  });
  return set;
}

function parseLocalMidnight_(yyyyMmDd) {
  const p = yyyyMmDd.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2], 0, 0, 0, 0);
}

function parseSheetDate_(val) {
  if (val instanceof Date && !isNaN(val)) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate(), 0, 0, 0, 0);
  }
  const str = String(val).trim();
  const iso = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]), 0, 0, 0, 0);
  const parsed = new Date(str);
  return isNaN(parsed) ? null : new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate(), 0, 0, 0, 0);
}

function formatAnyDate_(val, tz) {
  const d = parseSheetDate_(val);
  return d ? Utilities.formatDate(d, tz, 'dd MMM yyyy') : String(val);
}

function buildEscalationHtml_(heading, overdue, dueSoon, missingDue) {
  const renderSection = (title, badgeColor, list) => {
    if (list.length === 0) return '';
    const rows = list.map(i =>
      `<tr>
        <td style="padding:6px 10px;border:1px solid #e2e8f0;"><b>${i.taskId}</b></td>
        <td style="padding:6px 10px;border:1px solid #e2e8f0;">${i.client}</td>
        <td style="padding:6px 10px;border:1px solid #e2e8f0;">${i.deliverable}</td>
        <td style="padding:6px 10px;border:1px solid #e2e8f0;">${i.assignedTo}</td>
        <td style="padding:6px 10px;border:1px solid #e2e8f0;">${i.status}</td>
        <td style="padding:6px 10px;border:1px solid #e2e8f0;color:${badgeColor};font-weight:bold;">${i.dueLabel}</td>
      </tr>`
    ).join('');

    return `
      <h3 style="color:#143264;margin:18px 0 8px 0;border-left:4px solid ${badgeColor};padding-left:8px;">
        ${title} (${list.length})
      </h3>
      <table style="border-collapse:collapse;width:100%;font-size:13px;">
        <thead>
          <tr style="background:#143264;color:#ffffff;text-align:left;">
            <th style="padding:7px 10px;border:1px solid #143264;">TaskID</th>
            <th style="padding:7px 10px;border:1px solid #143264;">Client</th>
            <th style="padding:7px 10px;border:1px solid #143264;">Deliverable</th>
            <th style="padding:7px 10px;border:1px solid #143264;">Assigned To</th>
            <th style="padding:7px 10px;border:1px solid #143264;">Status</th>
            <th style="padding:7px 10px;border:1px solid #143264;">Due Date</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>`;
  };

  return `
    <div style="font-family:Arial,sans-serif;color:#1e293b;max-width:820px;">
      <div style="background:#143264;color:#ffffff;padding:14px 18px;border-bottom:4px solid #78b833;">
        <h2 style="margin:0;font-size:16px;">${heading}</h2>
      </div>
      ${renderSection('Overdue Tasks (Immediate Action)', '#dc2626', overdue)}
      ${renderSection('Due Within Next 3 Days', '#d97706', dueSoon)}
      ${renderSection('Open Tasks Missing Due Date', '#475569', missingDue)}
      <p style="font-size:12px;color:#64748b;margin-top:18px;">
        Automated Compliance Watchlist • Kundan & Associates Delivery Tracker
      </p>
    </div>`;
}
