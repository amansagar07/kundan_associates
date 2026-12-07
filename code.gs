// ============================================================================
// 1. 1-CLICK BULK CLIENT FOLDER GENERATOR (50 Clients x 9 Services)
// ============================================================================
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('⚡ Automation⚡')
    .addItem('1. Generate Client Folders', 'createClientFolderStructure')
    .addSeparator()
    .addItem('2. Sort Active Tasks to Top', 'sortActiveTasksToTop')
    .addSeparator()
    .addItem('3. Recalculate Hours Spent (Excl. Paused)', 'recalculateExistingHoursSpent')
    .addToUi();
}

function createClientFolderStructure() {
  const PARENT_FOLDER_ID = '1np63FeqV6ogmHcekSIwNKbHcpe7jELva'.trim();

  const SERVICE_FOLDERS = [
    '01_Companies_Act_Related_Work',
    '02_Accounting_&_Finance',
    '03_GST',
    '04_Income_Tax',
    '05_Labour_Law_Compliances',
    '06_MSME_DPIIT_FSSAI',
    '07_Trademark_Registrations',
    '08_Digital_Signature_Certificate',
    '09_Miscellaneous_Registration'
  ];

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('_client_master_');

  if (!sheet) {
    SpreadsheetApp.getUi().alert('Error: Please create a tab named "_client_master_" first.');
    return;
  }

  let parentFolder;
  try {
    parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);
  } catch (e) {
    SpreadsheetApp.getUi().alert(
      'Cannot access folder.\n\n' +
      'Active User: ' + Session.getActiveUser().getEmail() + '\n' +
      'Technical Details: ' + e.message
    );
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('No client names found starting at row 2 in _client_master_.');
    return;
  }

  const dataRange = sheet.getRange(2, 1, lastRow - 1, 4);
  const data = dataRange.getValues();
  let processedCount = 0;

  for (let i = 0; i < data.length; i++) {
    const clientName = data[i][0].toString().trim();
    const spocEmail = data[i][1].toString().trim();
    const existingUrl = data[i][2].toString().trim();
    const status = data[i][3].toString().trim();

    if (!clientName) continue;

    let clientFolder;
    let clientFolderUrl = existingUrl;

    if (status !== 'Created') {
      clientFolder = parentFolder.createFolder(clientName);
      clientFolderUrl = clientFolder.getUrl();

      for (let j = 0; j < SERVICE_FOLDERS.length; j++) {
        clientFolder.createFolder(SERVICE_FOLDERS[j]);
      }

      sheet.getRange(i + 2, 3).setValue(clientFolderUrl);
      sheet.getRange(i + 2, 4).setValue('Created');
    } else if (existingUrl) {
      const match = existingUrl.match(/[-\w]{25,}/);
      if (match) {
        clientFolder = DriveApp.getFolderById(match[0]);
      }
    }

    /*
    // Optional SPOC sharing disabled by preference
    if (clientFolder && spocEmail && spocEmail.includes('@')) {
      try {
        Drive.Permissions.insert(
          { role: 'reader', type: 'user', value: spocEmail },
          clientFolder.getId(),
          { supportsAllDrives: true, sendNotificationEmails: false }
        );
      } catch (permErr) {
        try {
          clientFolder.addViewer(spocEmail);
        } catch (fallbackErr) {
          SpreadsheetApp.getUi().alert(
            'Folder created for ' + clientName + ', but could not share with ' + spocEmail + '.\n' +
            'Reason: ' + fallbackErr.message
          );
        }
      }
    }
    */

    SpreadsheetApp.flush();
    processedCount++;
  }

  SpreadsheetApp.getUi().alert('Done! Processed folders for ' + processedCount + ' clients.');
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
