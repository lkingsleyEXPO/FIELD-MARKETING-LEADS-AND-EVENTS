/**
 * ============================================================
 * EXPO HOME IMPROVEMENT - FIELD MARKETING LEAD CAPTURE
 * Google Apps Script Backend
 * ============================================================
 *
 * SETUP INSTRUCTIONS:
 * 1. Go to https://sheets.google.com and create a new spreadsheet
 * 2. Name it "Expo Field Marketing Leads"
 * 3. Go to Extensions > Apps Script
 * 4. Delete the default code and paste this entire file
 * 5. Click "Deploy" > "New deployment"
 * 6. Select type: "Web app"
 * 7. Execute as: "Me"
 * 8. Who has access: "Anyone"
 * 9. Click "Deploy" and copy the Web App URL
 * 10. Paste that URL into the Settings tab of your lead capture form
 *
 * SHEETS CREATED AUTOMATICALLY:
 * - "Leads" - All raw lead submissions
 * - "Dashboard" - Summary formulas and pivot data
 * - "Rep Summary" - Totals by rep, market, source
 * - "Roster" - Active headcount
 * - "Source Config" - Source types and names
 * - "Events" - Master event list
 * - "Event Signups" - Event volunteer sign-up records
 * - "Shift Assignments" - Admin-assigned shifts
 * ============================================================
 */

// Sheet names
const LEADS_SHEET = 'Leads';
const DASHBOARD_SHEET = 'Dashboard';
const REP_SUMMARY_SHEET = 'Rep Summary';
const ROSTER_SHEET = 'Roster';
const SOURCE_CONFIG_SHEET = 'Source Config';
const EVENTS_SHEET = 'Events';
const EVENT_SIGNUPS_SHEET = 'Event Signups';
const SHIFT_ASSIGNMENTS_SHEET = 'Shift Assignments';

// Email recipients for event sign-up notifications
const EVENT_NOTIFICATION_EMAILS = 'fieldmarketing@expohome.com,lkingsley@expohome.com,m.dean@expohome.com';

/**
 * Runs on first open - creates sheets if they don't exist
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Expo Leads')
    .addItem('Initialize Sheets', 'initializeSheets')
    .addItem('Refresh Dashboard', 'refreshDashboard')
    .addItem('Export for Salesforce', 'exportForSalesforce')
    .addSeparator()
    .addItem('Send Daily Report', 'sendDailyReport')
    .addToUi();
}

/**
 * Initialize all sheets with proper headers and formatting
 */
function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // === LEADS SHEET ===
  let leadsSheet = ss.getSheetByName(LEADS_SHEET);
  if (!leadsSheet) {
    leadsSheet = ss.insertSheet(LEADS_SHEET);
  }

  const leadsHeaders = [
    'Lead ID', 'Timestamp', 'Date', 'Time',
    'Rep Name', 'Department', 'Market',
    'Source Type', 'Source Name', 'Sub-Source', 'Event Name',
    'First Name', 'Last Name', 'Full Name', 'Spouse Name',
    'Phone', 'Email', 'Street Address', 'City', 'State', 'Zip',
    'Products', 'Unit Count', 'LOB',
    'Appointment Date', 'Appointment Time', 'Lead Grade',
    'Notes', 'Age Range', 'Home Ownership',
    'Salesforce Synced', 'Created By'
  ];

  leadsSheet.getRange(1, 1, 1, leadsHeaders.length).setValues([leadsHeaders]);
  leadsSheet.getRange(1, 1, 1, leadsHeaders.length)
    .setBackground('#142D48')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(10);
  leadsSheet.setFrozenRows(1);

  // Set column widths
  leadsSheet.setColumnWidth(1, 160);  // Lead ID
  leadsSheet.setColumnWidth(2, 160);  // Timestamp
  leadsSheet.setColumnWidth(5, 150);  // Rep Name
  leadsSheet.setColumnWidth(14, 180); // Full Name
  leadsSheet.setColumnWidth(16, 140); // Phone
  leadsSheet.setColumnWidth(18, 200); // Address
  leadsSheet.setColumnWidth(28, 300); // Notes

  // === DASHBOARD SHEET ===
  let dashSheet = ss.getSheetByName(DASHBOARD_SHEET);
  if (!dashSheet) {
    dashSheet = ss.insertSheet(DASHBOARD_SHEET);
  }

  // Dashboard header
  dashSheet.getRange('A1').setValue('EXPO HOME IMPROVEMENT - LEAD DASHBOARD')
    .setFontSize(16).setFontWeight('bold').setFontColor('#142D48');
  dashSheet.getRange('A2').setValue('Auto-refreshes with each new submission')
    .setFontSize(10).setFontColor('#5A7A99');

  // KPI Cards
  dashSheet.getRange('A4').setValue('TOTAL LEADS').setFontWeight('bold').setBackground('#F4F7FA');
  dashSheet.getRange('B4').setFormula('=COUNTA(Leads!A:A)-1');
  dashSheet.getRange('C4').setValue('TODAY\'S LEADS').setFontWeight('bold').setBackground('#F4F7FA');
  dashSheet.getRange('D4').setFormula('=COUNTIF(Leads!C:C,TODAY())');
  dashSheet.getRange('E4').setValue('THIS WEEK').setFontWeight('bold').setBackground('#F4F7FA');
  dashSheet.getRange('F4').setFormula('=COUNTIFS(Leads!C:C,">="&(TODAY()-WEEKDAY(TODAY(),2)+1),Leads!C:C,"<="&TODAY())');

  // Leads by Market
  dashSheet.getRange('A7').setValue('LEADS BY MARKET').setFontWeight('bold').setFontSize(12).setFontColor('#142D48');
  const markets = ['NTX', 'HTX', 'CTX', 'STX', 'ETX'];
  dashSheet.getRange('A8').setValue('Market').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  dashSheet.getRange('B8').setValue('Total').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  dashSheet.getRange('C8').setValue('Today').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  dashSheet.getRange('D8').setValue('This Week').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');

  markets.forEach((m, i) => {
    const row = 9 + i;
    dashSheet.getRange('A' + row).setValue(m);
    dashSheet.getRange('B' + row).setFormula(`=COUNTIF(Leads!G:G,"${m}")`);
    dashSheet.getRange('C' + row).setFormula(`=COUNTIFS(Leads!G:G,"${m}",Leads!C:C,TODAY())`);
    dashSheet.getRange('D' + row).setFormula(`=COUNTIFS(Leads!G:G,"${m}",Leads!C:C,">="&(TODAY()-WEEKDAY(TODAY(),2)+1),Leads!C:C,"<="&TODAY())`);
  });

  // Leads by Source Type
  dashSheet.getRange('A16').setValue('LEADS BY SOURCE TYPE').setFontWeight('bold').setFontSize(12).setFontColor('#142D48');
  const sources = ['Show or Event', 'Costco', 'Retail/Store', 'Door-to-Door', 'Referral', 'Phone Call', 'Internet', 'Website'];
  dashSheet.getRange('A17').setValue('Source Type').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  dashSheet.getRange('B17').setValue('Total').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  dashSheet.getRange('C17').setValue('Today').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');

  sources.forEach((s, i) => {
    const row = 18 + i;
    dashSheet.getRange('A' + row).setValue(s);
    dashSheet.getRange('B' + row).setFormula(`=COUNTIF(Leads!H:H,"${s}")`);
    dashSheet.getRange('C' + row).setFormula(`=COUNTIFS(Leads!H:H,"${s}",Leads!C:C,TODAY())`);
  });

  // Leads by Product
  dashSheet.getRange('A28').setValue('LEADS BY PRODUCT').setFontWeight('bold').setFontSize(12).setFontColor('#142D48');
  const products = ['Window Replacement', 'Bathroom Remodeling', 'Kitchen Remodeling', 'Door Replacement'];
  dashSheet.getRange('A29').setValue('Product').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  dashSheet.getRange('B29').setValue('Total').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');

  products.forEach((p, i) => {
    const row = 30 + i;
    dashSheet.getRange('A' + row).setValue(p);
    dashSheet.getRange('B' + row).setFormula(`=COUNTIF(Leads!V:V,"*${p}*")`);
  });

  // === REP SUMMARY SHEET ===
  let repSheet = ss.getSheetByName(REP_SUMMARY_SHEET);
  if (!repSheet) {
    repSheet = ss.insertSheet(REP_SUMMARY_SHEET);
  }

  repSheet.getRange('A1').setValue('REP PERFORMANCE SUMMARY')
    .setFontSize(14).setFontWeight('bold').setFontColor('#142D48');
  repSheet.getRange('A2').setValue('Use filters to drill into any rep, market, or date range')
    .setFontSize(10).setFontColor('#5A7A99');

  const repHeaders = ['Rep Name', 'Market', 'Department', 'Total Leads', 'Today', 'This Week', 'This Month',
                       'Windows', 'Bath', 'Kitchen', 'Doors', 'Grade A', 'Grade B', 'Grade C'];
  repSheet.getRange(4, 1, 1, repHeaders.length).setValues([repHeaders]);
  repSheet.getRange(4, 1, 1, repHeaders.length)
    .setBackground('#142D48').setFontColor('#fff').setFontWeight('bold');
  repSheet.setFrozenRows(4);

  // === ROSTER SHEET ===
  let rosterSheet = ss.getSheetByName(ROSTER_SHEET);
  if (!rosterSheet) {
    rosterSheet = ss.insertSheet(ROSTER_SHEET);
  }

  const rosterHeaders = ['Employee Id', 'Last Name', 'First Name', 'Department', 'Status',
                          'Hire Date', 'Supervisor', 'Position', 'Employment Type', 'Market'];
  rosterSheet.getRange(1, 1, 1, rosterHeaders.length).setValues([rosterHeaders]);
  rosterSheet.getRange(1, 1, 1, rosterHeaders.length)
    .setBackground('#142D48').setFontColor('#fff').setFontWeight('bold');
  rosterSheet.setFrozenRows(1);

  // === SOURCE CONFIG SHEET ===
  let sourceSheet = ss.getSheetByName(SOURCE_CONFIG_SHEET);
  if (!sourceSheet) {
    sourceSheet = ss.insertSheet(SOURCE_CONFIG_SHEET);
  }

  sourceSheet.getRange('A1').setValue('Source Type').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  sourceSheet.getRange('B1').setValue('Source Name').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');
  sourceSheet.getRange('C1').setValue('Active').setFontWeight('bold').setBackground('#142D48').setFontColor('#fff');

  // === EVENTS SHEET ===
  let eventsSheet = ss.getSheetByName(EVENTS_SHEET);
  if (!eventsSheet) {
    eventsSheet = ss.insertSheet(EVENTS_SHEET);
  }

  const eventsHeaders = [
    'Event ID', 'Market', 'Event Name', 'Venue', 'Start Date', 'End Date',
    'Hours', 'Cost', 'Status', 'Staff Needed', 'Arrival Instructions',
    'Shift Times', 'Description', 'Created Date', 'Last Updated'
  ];
  eventsSheet.getRange(1, 1, 1, eventsHeaders.length).setValues([eventsHeaders]);
  eventsSheet.getRange(1, 1, 1, eventsHeaders.length)
    .setBackground('#142D48').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10);
  eventsSheet.setFrozenRows(1);

  // === EVENT SIGNUPS SHEET ===
  let signupsSheet = ss.getSheetByName(EVENT_SIGNUPS_SHEET);
  if (!signupsSheet) {
    signupsSheet = ss.insertSheet(EVENT_SIGNUPS_SHEET);
  }

  const signupHeaders = [
    'Signup ID', 'Timestamp', 'Event ID', 'Event Name', 'Full Name', 'Manager',
    'Market', 'Department', 'Cell Phone', 'Work Email', 'Shift', 'Arrival Time',
    'Total Hours', 'Full Shift Commitment', 'Comments', 'Status'
  ];
  signupsSheet.getRange(1, 1, 1, signupHeaders.length).setValues([signupHeaders]);
  signupsSheet.getRange(1, 1, 1, signupHeaders.length)
    .setBackground('#142D48').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10);
  signupsSheet.setFrozenRows(1);

  // === SHIFT ASSIGNMENTS SHEET ===
  let assignmentsSheet = ss.getSheetByName(SHIFT_ASSIGNMENTS_SHEET);
  if (!assignmentsSheet) {
    assignmentsSheet = ss.insertSheet(SHIFT_ASSIGNMENTS_SHEET);
  }

  const assignmentHeaders = [
    'Assignment ID', 'Timestamp', 'Event ID', 'Event Name', 'Date', 'Shift Time',
    'Assigned Person', 'Market', 'Department', 'Assigned By', 'Notes'
  ];
  assignmentsSheet.getRange(1, 1, 1, assignmentHeaders.length).setValues([assignmentHeaders]);
  assignmentsSheet.getRange(1, 1, 1, assignmentHeaders.length)
    .setBackground('#142D48').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10);
  assignmentsSheet.setFrozenRows(1);

  SpreadsheetApp.getActiveSpreadsheet().toast('All sheets initialized successfully!', 'Expo Leads', 5);
}

/**
 * Handle POST requests from the lead capture form
 */
function doPost(e) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);

    const data = JSON.parse(e.postData.contents);
    const action = data.action || 'submitLead';

    let result;
    switch (action) {
      case 'submitEventSignup':
        result = handleEventSignup(data);
        break;
      case 'saveShiftAssignment':
        result = handleShiftAssignment(data);
        break;
      case 'addEvent':
        result = handleAddEvent(data);
        break;
      case 'updateEvent':
        result = handleUpdateEvent(data);
        break;
      case 'deleteEvent':
        result = handleDeleteEvent(data);
        break;
      case 'deleteSignup':
        result = handleDeleteSignup(data);
        break;
      default:
        result = handleLeadSubmission(data);
    }

    lock.releaseLock();
    return ContentService.createTextOutput(
      JSON.stringify(result)
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: 'error', message: error.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handle lead submission (original doPost logic)
 */
function handleLeadSubmission(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LEADS_SHEET);

  if (!sheet) {
    initializeSheets();
    sheet = ss.getSheetByName(LEADS_SHEET);
  }

  const timestamp = new Date();
  const dateStr = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const timeStr = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'HH:mm:ss');

  const row = [
    data.id || Utilities.getUuid(),
    timestamp, dateStr, timeStr,
    data.repName || '', data.department || '', data.market || '',
    data.sourceType || '', data.sourceName || '', data.subSource || '', data.eventName || '',
    data.hoFirstName || '', data.hoLastName || '',
    (data.hoFirstName || '') + ' ' + (data.hoLastName || ''),
    data.spouseName || '', data.phone || '', data.email || '',
    data.address || '', data.city || '', data.state || '', data.zip || '',
    data.products || '', data.unitCount || '', data.lob || '',
    data.apptDate || '', data.apptTime || '', data.leadGrade || '',
    data.notes || '', data.ageRange || '', data.homeOwnership || '',
    'No', 'Field Form'
  ];

  sheet.appendRow(row);
  updateRepSummary();

  return { status: 'success', leadId: row[0] };
}

/**
 * Handle event sign-up submission + email notification
 */
function handleEventSignup(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(EVENT_SIGNUPS_SHEET);
  if (!sheet) {
    initializeSheets();
    sheet = ss.getSheetByName(EVENT_SIGNUPS_SHEET);
  }

  // Duplicate check: same person + same event
  if (sheet.getLastRow() > 1) {
    const existing = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    const isDuplicate = existing.some(row =>
      row[2] == data.eventId && row[4].toString().toLowerCase() === (data.fullName || '').toLowerCase()
    );
    if (isDuplicate) {
      return { status: 'duplicate', message: 'You are already signed up for this event.' };
    }
  }

  const timestamp = new Date();
  const signupId = 'SU-' + Utilities.getUuid().substring(0, 8);

  const row = [
    signupId, timestamp, data.eventId || '', data.eventName || '',
    data.fullName || '', data.manager || '', data.market || '', data.department || '',
    data.cellPhone || '', data.workEmail || '', data.shift || '', data.arrivalTime || '',
    data.totalHours || '', data.fullShiftCommitment ? 'Yes' : 'No',
    data.comments || '', 'Confirmed'
  ];

  sheet.appendRow(row);

  // Send email notification
  try {
    sendSignupNotification(data);
  } catch (emailErr) {
    // Don't fail the signup if email fails
    Logger.log('Email notification failed: ' + emailErr.toString());
  }

  return { status: 'success', signupId: signupId };
}

/**
 * Send email notification when someone signs up for an event
 */
function sendSignupNotification(data) {
  const subject = 'New Event Sign-Up: ' + (data.eventName || 'Unknown Event') + ' - ' + (data.fullName || 'Unknown');

  let body = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;">';
  body += '<div style="background:#142D48;color:white;padding:20px;text-align:center;">';
  body += '<h2 style="margin:0;">Expo Home Improvement</h2>';
  body += '<p style="margin:5px 0 0;opacity:0.9;">Event Sign-Up Notification</p></div>';
  body += '<div style="padding:20px;background:#f9f9f9;">';
  body += '<h3 style="color:#142D48;margin-top:0;">New Sign-Up Details</h3>';
  body += '<table style="width:100%;border-collapse:collapse;">';

  const fields = [
    ['Event', data.eventName], ['Name', data.fullName], ['Manager', data.manager],
    ['Market', data.market], ['Department', data.department],
    ['Cell Phone', data.cellPhone], ['Work Email', data.workEmail],
    ['Shift', data.shift], ['Arrival Time', data.arrivalTime],
    ['Hours Available', data.totalHours],
    ['Full Shift Commitment', data.fullShiftCommitment ? 'Yes' : 'No'],
    ['Comments', data.comments]
  ];

  fields.forEach(function(f) {
    if (f[1]) {
      body += '<tr><td style="padding:8px;border-bottom:1px solid #eee;font-weight:bold;width:35%;color:#333;">' + f[0] + '</td>';
      body += '<td style="padding:8px;border-bottom:1px solid #eee;color:#555;">' + f[1] + '</td></tr>';
    }
  });

  body += '</table></div>';
  body += '<div style="padding:15px;text-align:center;background:#eee;font-size:12px;color:#666;">';
  body += 'This is an automated notification from the Expo Events & Staffing System</div></div>';

  MailApp.sendEmail({
    to: EVENT_NOTIFICATION_EMAILS,
    subject: subject,
    htmlBody: body
  });
}

/**
 * Handle admin shift assignment
 */
function handleShiftAssignment(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHIFT_ASSIGNMENTS_SHEET);
  if (!sheet) {
    initializeSheets();
    sheet = ss.getSheetByName(SHIFT_ASSIGNMENTS_SHEET);
  }

  const timestamp = new Date();
  const assignId = 'AS-' + Utilities.getUuid().substring(0, 8);

  const row = [
    assignId, timestamp, data.eventId || '', data.eventName || '',
    data.date || '', data.shiftTime || '', data.assignedPerson || '',
    data.market || '', data.department || '', data.assignedBy || '', data.notes || ''
  ];

  sheet.appendRow(row);
  return { status: 'success', assignmentId: assignId };
}

/**
 * Handle adding a new event (admin)
 */
function handleAddEvent(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(EVENTS_SHEET);
  if (!sheet) {
    initializeSheets();
    sheet = ss.getSheetByName(EVENTS_SHEET);
  }

  const timestamp = new Date();
  const eventId = data.id || ('EV-' + Utilities.getUuid().substring(0, 8));

  const row = [
    eventId, data.market || '', data.eventName || '', data.venue || '',
    data.startDate || '', data.endDate || '', data.hours || '', data.cost || '',
    data.status || 'Pending', data.staffNeeded || 4, data.arrivalInstructions || '',
    data.shiftTimes || '', data.description || '', timestamp, timestamp
  ];

  sheet.appendRow(row);
  return { status: 'success', eventId: eventId };
}

/**
 * Handle updating an existing event (admin)
 */
function handleUpdateEvent(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVENTS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return { status: 'error', message: 'No events found' };

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][0] == data.eventId) {
      const rowNum = i + 2;
      if (data.market) sheet.getRange(rowNum, 2).setValue(data.market);
      if (data.eventName) sheet.getRange(rowNum, 3).setValue(data.eventName);
      if (data.venue) sheet.getRange(rowNum, 4).setValue(data.venue);
      if (data.startDate) sheet.getRange(rowNum, 5).setValue(data.startDate);
      if (data.endDate) sheet.getRange(rowNum, 6).setValue(data.endDate);
      if (data.hours) sheet.getRange(rowNum, 7).setValue(data.hours);
      if (data.cost) sheet.getRange(rowNum, 8).setValue(data.cost);
      if (data.status) sheet.getRange(rowNum, 9).setValue(data.status);
      if (data.staffNeeded !== undefined) sheet.getRange(rowNum, 10).setValue(data.staffNeeded);
      if (data.arrivalInstructions) sheet.getRange(rowNum, 11).setValue(data.arrivalInstructions);
      if (data.shiftTimes) sheet.getRange(rowNum, 12).setValue(data.shiftTimes);
      if (data.description) sheet.getRange(rowNum, 13).setValue(data.description);
      sheet.getRange(rowNum, 15).setValue(new Date()); // Last Updated
      return { status: 'success', eventId: data.eventId };
    }
  }
  return { status: 'error', message: 'Event not found' };
}

/**
 * Handle deleting an event (admin)
 */
function handleDeleteEvent(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVENTS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return { status: 'error', message: 'No events found' };

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][0] == data.eventId) {
      sheet.deleteRow(i + 2);
      return { status: 'success' };
    }
  }
  return { status: 'error', message: 'Event not found' };
}

/**
 * Handle deleting a signup (admin only)
 */
function handleDeleteSignup(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVENT_SIGNUPS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return { status: 'error', message: 'No signups found' };

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][0] == data.signupId) {
      sheet.deleteRow(i + 2);
      return { status: 'success' };
    }
  }
  return { status: 'error', message: 'Signup not found' };
}

/**
 * Handle GET requests (for testing connection)
 */
function doGet(e) {
  if (e.parameter.test) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: 'connected', timestamp: new Date().toISOString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  // Return all leads as JSON (for dashboard sync)
  if (e.parameter.action === 'getLeads') {
    return getLeadsAsJSON(e.parameter);
  }

  if (e.parameter.action === 'getRoster') {
    return getRosterAsJSON();
  }

  if (e.parameter.action === 'getEvents') {
    return getEventsAsJSON();
  }

  if (e.parameter.action === 'getEventSignups') {
    return getEventSignupsAsJSON(e.parameter);
  }

  if (e.parameter.action === 'getShiftAssignments') {
    return getShiftAssignmentsAsJSON(e.parameter);
  }

  return ContentService.createTextOutput(
    JSON.stringify({ status: 'ok', message: 'Expo Lead Capture & Events API' })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Get all events as JSON
 */
function getEventsAsJSON() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVENTS_SHEET);

  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService.createTextOutput(
      JSON.stringify({ events: [], count: 0 })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  const events = data.map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });

  return ContentService.createTextOutput(
    JSON.stringify({ events: events, count: events.length })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Get event signups as JSON, optionally filtered by eventId
 */
function getEventSignupsAsJSON(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVENT_SIGNUPS_SHEET);

  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService.createTextOutput(
      JSON.stringify({ signups: [], count: 0 })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  let signups = data.map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });

  if (params.eventId) {
    signups = signups.filter(s => s['Event ID'] == params.eventId);
  }

  return ContentService.createTextOutput(
    JSON.stringify({ signups: signups, count: signups.length })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Get shift assignments as JSON, optionally filtered by eventId
 */
function getShiftAssignmentsAsJSON(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHIFT_ASSIGNMENTS_SHEET);

  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService.createTextOutput(
      JSON.stringify({ assignments: [], count: 0 })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  let assignments = data.map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });

  if (params.eventId) {
    assignments = assignments.filter(a => a['Event ID'] == params.eventId);
  }

  return ContentService.createTextOutput(
    JSON.stringify({ assignments: assignments, count: assignments.length })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Get leads as JSON with optional filters
 */
function getLeadsAsJSON(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LEADS_SHEET);

  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService.createTextOutput(
      JSON.stringify({ leads: [], count: 0 })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  let leads = data.map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });

  // Apply filters
  if (params.market) leads = leads.filter(l => l['Market'] === params.market);
  if (params.rep) leads = leads.filter(l => l['Rep Name'] === params.rep);
  if (params.source) leads = leads.filter(l => l['Source Type'] === params.source);
  if (params.dateFrom) leads = leads.filter(l => l['Date'] >= params.dateFrom);
  if (params.dateTo) leads = leads.filter(l => l['Date'] <= params.dateTo);

  return ContentService.createTextOutput(
    JSON.stringify({ leads: leads, count: leads.length })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Get roster as JSON
 */
function getRosterAsJSON() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ROSTER_SHEET);

  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService.createTextOutput(
      JSON.stringify({ roster: [], count: 0 })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  const roster = data.map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });

  return ContentService.createTextOutput(
    JSON.stringify({ roster: roster, count: roster.length })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Update the Rep Summary sheet with current data
 */
function updateRepSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadsSheet = ss.getSheetByName(LEADS_SHEET);
  let repSheet = ss.getSheetByName(REP_SUMMARY_SHEET);

  if (!leadsSheet || leadsSheet.getLastRow() < 2) return;
  if (!repSheet) return;

  const data = leadsSheet.getRange(2, 1, leadsSheet.getLastRow() - 1, leadsSheet.getLastColumn()).getValues();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const weekStart = getWeekStart();
  const monthStart = Utilities.formatDate(new Date(new Date().getFullYear(), new Date().getMonth(), 1), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const repMap = {};

  data.forEach(row => {
    const rep = row[4]; // Rep Name
    const market = row[6]; // Market
    const dept = row[5]; // Department
    const date = row[2]; // Date
    const products = (row[21] || '').toString(); // Products
    const grade = row[26]; // Lead Grade

    if (!rep) return;

    if (!repMap[rep]) {
      repMap[rep] = {
        name: rep, market: market, dept: dept,
        total: 0, today: 0, week: 0, month: 0,
        windows: 0, bath: 0, kitchen: 0, doors: 0,
        gradeA: 0, gradeB: 0, gradeC: 0
      };
    }

    repMap[rep].total++;
    if (date === today) repMap[rep].today++;
    if (date >= weekStart) repMap[rep].week++;
    if (date >= monthStart) repMap[rep].month++;
    if (products.includes('Window')) repMap[rep].windows++;
    if (products.includes('Bathroom')) repMap[rep].bath++;
    if (products.includes('Kitchen')) repMap[rep].kitchen++;
    if (products.includes('Door')) repMap[rep].doors++;
    if (grade === 'A') repMap[rep].gradeA++;
    if (grade === 'B') repMap[rep].gradeB++;
    if (grade === 'C') repMap[rep].gradeC++;
  });

  // Clear existing data (keep headers)
  if (repSheet.getLastRow() > 4) {
    repSheet.getRange(5, 1, repSheet.getLastRow() - 4, 14).clearContent();
  }

  // Write sorted data
  const sorted = Object.values(repMap).sort((a, b) => b.total - a.total);
  sorted.forEach((r, i) => {
    const row = i + 5;
    repSheet.getRange(row, 1, 1, 14).setValues([[
      r.name, r.market, r.dept, r.total, r.today, r.week, r.month,
      r.windows, r.bath, r.kitchen, r.doors, r.gradeA, r.gradeB, r.gradeC
    ]]);
  });

  // Apply alternating colors
  sorted.forEach((r, i) => {
    const row = i + 5;
    if (i % 2 === 0) {
      repSheet.getRange(row, 1, 1, 14).setBackground('#F4F7FA');
    }
  });
}

/**
 * Get the start of the current week (Monday)
 */
function getWeekStart() {
  const now = new Date();
  const day = now.getDay();
  const diff = now.getDate() - day + (day === 0 ? -6 : 1);
  const monday = new Date(now.setDate(diff));
  return Utilities.formatDate(monday, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/**
 * Refresh the dashboard manually
 */
function refreshDashboard() {
  updateRepSummary();
  SpreadsheetApp.getActiveSpreadsheet().toast('Dashboard refreshed!', 'Expo Leads', 3);
}

/**
 * Export leads in Salesforce-ready CSV format
 */
function exportForSalesforce() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LEADS_SHEET);

  if (!sheet || sheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('No leads to export.');
    return;
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();

  // Salesforce field mapping
  const sfHeaders = [
    'FirstName', 'LastName', 'Phone', 'Email', 'Street', 'City', 'State', 'PostalCode',
    'LeadSource', 'Description', 'Company', 'Status'
  ];

  const rows = data.map(row => [
    row[11], // First Name
    row[12], // Last Name
    row[15], // Phone
    row[16], // Email
    row[17], // Street
    row[18], // City
    row[19], // State
    row[20], // Zip
    row[7] + ' - ' + row[8], // LeadSource
    'Products: ' + row[21] + ' | Units: ' + row[22] + ' | Appt: ' + row[24] + ' ' + row[25] + ' | Rep: ' + row[4] + ' | Notes: ' + row[27],
    'Expo Home Improvement',
    'New'
  ]);

  // Create export sheet
  let exportSheet = ss.getSheetByName('SF Export');
  if (exportSheet) ss.deleteSheet(exportSheet);
  exportSheet = ss.insertSheet('SF Export');

  exportSheet.getRange(1, 1, 1, sfHeaders.length).setValues([sfHeaders])
    .setBackground('#142D48').setFontColor('#fff').setFontWeight('bold');
  exportSheet.getRange(2, 1, rows.length, sfHeaders.length).setValues(rows);

  SpreadsheetApp.getActiveSpreadsheet().toast(
    rows.length + ' leads exported to "SF Export" sheet. Download as CSV for Salesforce import.',
    'Salesforce Export', 5
  );
}

/**
 * Send daily lead summary email
 */
function sendDailyReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LEADS_SHEET);

  if (!sheet || sheet.getLastRow() < 2) return;

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const todayLeads = data.filter(row => row[2] === today);

  if (todayLeads.length === 0) return;

  const repCounts = {};
  todayLeads.forEach(row => {
    const rep = row[4];
    repCounts[rep] = (repCounts[rep] || 0) + 1;
  });

  let body = '<h2 style="color:#142D48;">Expo Home Improvement - Daily Lead Report</h2>';
  body += '<p>Date: ' + today + '</p>';
  body += '<p><strong>Total Leads Today: ' + todayLeads.length + '</strong></p>';
  body += '<h3>By Rep:</h3><ul>';
  Object.entries(repCounts).sort((a,b) => b[1] - a[1]).forEach(([rep, count]) => {
    body += '<li>' + rep + ': ' + count + ' leads</li>';
  });
  body += '</ul>';

  // You can customize the recipient email
  // MailApp.sendEmail({
  //   to: 'lkingsley@conversionosiq.com',
  //   subject: 'Expo Field Marketing Daily Report - ' + today + ' (' + todayLeads.length + ' leads)',
  //   htmlBody: body
  // });

  SpreadsheetApp.getActiveSpreadsheet().toast('Daily report ready! Uncomment email line to auto-send.', 'Report', 5);
}

/**
 * Time-based trigger to auto-refresh dashboard every hour
 * Run this once to set up: createTriggers()
 */
function createTriggers() {
  // Delete existing triggers
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  // Refresh dashboard every hour
  ScriptApp.newTrigger('updateRepSummary')
    .timeBased()
    .everyHours(1)
    .create();

  // Daily report at 8 PM
  ScriptApp.newTrigger('sendDailyReport')
    .timeBased()
    .atHour(20)
    .everyDays(1)
    .create();
}
