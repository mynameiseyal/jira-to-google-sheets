/**
 * Sheet Setup and Protection
 * Handles creating tabs, headers, dropdowns, and protection
 */

// Column definitions for Workplan sheet
const WORKPLAN_COLUMNS = [
  { name: 'Jira Key', editable: false, width: 100 },
  { name: 'Issue Type', editable: false, width: 80 },
  { name: 'Summary', editable: false, width: 300 },
  { name: 'Status', editable: false, width: 100 },
  { name: 'Assignee', editable: false, width: 150 },
  { name: 'Story Points', editable: false, width: 80 },
  { name: 'Current Sprint', editable: false, width: 150 },
  { name: 'Target Sprint', editable: true, width: 150 },
  { name: 'Readiness', editable: true, width: 100 },
  { name: 'Decision', editable: true, width: 80 },
  { name: 'Requested Status', editable: true, width: 120 },
  { name: 'Meeting Note', editable: true, width: 250 },
  { name: 'Start Date', editable: true, width: 100 },
  { name: 'End Date', editable: true, width: 100 },
  { name: 'Last Synced At', editable: false, width: 150 },
  { name: 'Last Apply Result', editable: false, width: 150 }
];

// Change Log columns
const CHANGELOG_COLUMNS = [
  'Timestamp',
  'Jira Key',
  'Field',
  'Old Value',
  'New Value',
  'Changed By',
  'Source',
  'Result',
  'Error Message'
];

// Config keys and defaults (emails populated dynamically)
function getConfigRows(): Array<[string, string]> {
  const currentUserEmail = Session.getActiveUser().getEmail() || '';
  return [
    ['JIRA_BASE_URL', 'https://your-domain.atlassian.net'],
    ['JIRA_EMAIL', currentUserEmail],
    ['JIRA_API_TOKEN', ''],  // Must be set manually or via Script Properties
    ['JQL_QUERY', 'project = YOUR_PROJECT AND issuetype in (Epic, Story, Task)'],
    ['BOARD_ID', ''],
    ['JIRA_SPRINT_FIELD_ID', ''],
    ['JIRA_STORY_POINTS_FIELD_ID', ''],
    ['MEETING_MODE', 'FALSE'],
    ['ALLOWED_EDITORS', currentUserEmail],
    ['STATUS_TRANSITIONS_ENABLED', 'TRUE'],
    ['SYNC_INTERVAL_MINUTES', '30']
  ];
}

// Dropdown values
const READINESS_VALUES = ['', 'Ready', 'Not Ready', 'Blocked'];
const DECISION_VALUES = ['', 'Keep', 'Move', 'Drop'];
// Matches actual Jira workflow statuses
const STATUS_VALUES = ['', 'Open', 'To Do', 'In Progress', 'On Hold', 'Blocked', 'Done'];

/**
 * Initialize the spreadsheet with all required tabs and structure
 * WARNING: This will clear existing data in Workplan, Change_Log, and Config sheets
 */
function setupSpreadsheet(): void {
  const ui = SpreadsheetApp.getUi();
  
  // Confirm destructive action
  const response = ui.alert(
    '⚠️ Warning',
    'This will reset Workplan, Change_Log, and Config sheets.\n\nExisting data will be LOST.\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  
  if (response !== ui.Button.YES) {
    ui.alert('Setup cancelled.');
    return;
  }
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Create or get sheets
    const workplanSheet = getOrCreateSheet(ss, 'Workplan');
    const changeLogSheet = getOrCreateSheet(ss, 'Change_Log');
    const configSheet = getOrCreateSheet(ss, 'Config');
    const readmeSheet = getOrCreateSheet(ss, 'Readme');
    
    // Setup each sheet
    setupWorkplanSheet(workplanSheet);
    setupChangeLogSheet(changeLogSheet);
    setupConfigSheet(configSheet);
    setupReadmeSheet(readmeSheet);
    
    // Setup Sprint Matrix
    setupSprintMatrixSheet();
    
    // Move Readme to first position
    ss.setActiveSheet(readmeSheet);
    ss.moveActiveSheet(1);
    
    // Apply dropdown validations
    applyDropdownValidations();
    
    // Apply protections
    applyProtections();
    
    ui.alert('✅ Setup Complete', 'Spreadsheet setup complete!\n\nNext steps:\n1. Update Config sheet with your Jira credentials\n2. Set JIRA_API_TOKEN in Script Properties\n3. Run "Sync from Jira"', ui.ButtonSet.OK);
  } catch (e) {
    Logger.log('Setup failed: ' + e);
    ui.alert('❌ Setup Failed', 'Error during setup: ' + e, ui.ButtonSet.OK);
  }
}

/**
 * Get or create a sheet by name
 */
function getOrCreateSheet(ss: GoogleAppsScript.Spreadsheet.Spreadsheet, name: string): GoogleAppsScript.Spreadsheet.Sheet {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

/**
 * Setup Workplan sheet with headers and formatting
 */
function setupWorkplanSheet(sheet: GoogleAppsScript.Spreadsheet.Sheet): void {
  // Clear existing content and remove banding
  const bandings = sheet.getBandings();
  bandings.forEach(b => b.remove());
  sheet.clear();
  
  // Set headers
  const headers = WORKPLAN_COLUMNS.map(c => c.name);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // Format header row
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange
    .setBackground('#4a86e8')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  // Set column widths
  WORKPLAN_COLUMNS.forEach((col, index) => {
    sheet.setColumnWidth(index + 1, col.width);
  });
  
  // Freeze header row
  sheet.setFrozenRows(1);
  
  // Add alternating row colors (will expand automatically with data)
  const maxRows = sheet.getMaxRows();
  const bandingRange = sheet.getRange(2, 1, Math.max(maxRows - 1, 1), headers.length);
  bandingRange.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY);
}

/**
 * Setup Change_Log sheet
 */
function setupChangeLogSheet(sheet: GoogleAppsScript.Spreadsheet.Sheet): void {
  // Clear existing content
  sheet.clear();
  
  // Set headers
  sheet.getRange(1, 1, 1, CHANGELOG_COLUMNS.length).setValues([CHANGELOG_COLUMNS]);
  
  // Format header row
  const headerRange = sheet.getRange(1, 1, 1, CHANGELOG_COLUMNS.length);
  headerRange
    .setBackground('#f4b400')
    .setFontColor('#000000')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  // Set column widths
  sheet.setColumnWidth(1, 150); // Timestamp
  sheet.setColumnWidth(2, 100); // Jira Key
  sheet.setColumnWidth(3, 100); // Field
  sheet.setColumnWidth(4, 150); // Old Value
  sheet.setColumnWidth(5, 150); // New Value
  sheet.setColumnWidth(6, 150); // Changed By
  sheet.setColumnWidth(7, 100); // Source
  sheet.setColumnWidth(8, 80);  // Result
  sheet.setColumnWidth(9, 250); // Error Message
  
  // Freeze header row
  sheet.setFrozenRows(1);
}

/**
 * Setup Config sheet
 */
function setupConfigSheet(sheet: GoogleAppsScript.Spreadsheet.Sheet): void {
  // Clear existing content
  sheet.clear();
  
  // Set headers
  sheet.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]);
  
  // Format header row
  sheet.getRange(1, 1, 1, 2)
    .setBackground('#0f9d58')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  
  // Set config values (dynamically populated with current user)
  const configValues = getConfigRows();
  sheet.getRange(2, 1, configValues.length, 2).setValues(configValues);
  
  // Set column widths
  sheet.setColumnWidth(1, 250);
  sheet.setColumnWidth(2, 500);
  
  // Freeze header row
  sheet.setFrozenRows(1);
}

/**
 * Apply dropdown validations to Workplan sheet
 */
function applyDropdownValidations(): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Workplan');
  if (!sheet) return;
  
  const lastRow = Math.max(sheet.getLastRow(), 100);
  const numDataRows = lastRow - 1;
  if (numDataRows < 1) return;
  
  // Get column indices dynamically
  const targetSprintCol = getColumnIndex('Target Sprint');
  const readinessCol = getColumnIndex('Readiness');
  const decisionCol = getColumnIndex('Decision');
  const requestedStatusCol = getColumnIndex('Requested Status');
  const startDateCol = getColumnIndex('Start Date');
  const endDateCol = getColumnIndex('End Date');
  
  // Target Sprint dropdown - get sprint names from Jira
  let sprintNames: string[];
  try {
    sprintNames = getSprintDropdownValues();
  } catch (e) {
    // If Jira not connected, use empty list (user can refresh later)
    sprintNames = ['Backlog'];
    Logger.log('Could not fetch sprints from Jira: ' + e);
  }
  
  if (targetSprintCol > 0) {
    const sprintValidation = SpreadsheetApp.newDataValidation()
      .requireValueInList(sprintNames, true)
      .setAllowInvalid(true)  // Allow existing values that may not be in list
      .build();
    sheet.getRange(2, targetSprintCol, numDataRows, 1).setDataValidation(sprintValidation);
  }
  
  // Readiness dropdown
  if (readinessCol > 0) {
    const readinessValidation = SpreadsheetApp.newDataValidation()
      .requireValueInList(READINESS_VALUES, true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, readinessCol, numDataRows, 1).setDataValidation(readinessValidation);
  }
  
  // Decision dropdown
  if (decisionCol > 0) {
    const decisionValidation = SpreadsheetApp.newDataValidation()
      .requireValueInList(DECISION_VALUES, true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, decisionCol, numDataRows, 1).setDataValidation(decisionValidation);
  }
  
  // Requested Status dropdown
  if (requestedStatusCol > 0) {
    const statusValidation = SpreadsheetApp.newDataValidation()
      .requireValueInList(STATUS_VALUES, true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, requestedStatusCol, numDataRows, 1).setDataValidation(statusValidation);
  }
  
  // Date validation for Start Date and End Date
  const dateValidation = SpreadsheetApp.newDataValidation()
    .requireDate()
    .setAllowInvalid(true)
    .build();
  
  if (startDateCol > 0) {
    sheet.getRange(2, startDateCol, numDataRows, 1).setDataValidation(dateValidation);
  }
  if (endDateCol > 0) {
    sheet.getRange(2, endDateCol, numDataRows, 1).setDataValidation(dateValidation);
  }
  
  Logger.log('Dropdown validations applied');
}

/**
 * Apply sheet protections based on meeting mode
 */
function applyProtections(): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const workplanSheet = ss.getSheetByName('Workplan');
  const changeLogSheet = ss.getSheetByName('Change_Log');
  const configSheet = ss.getSheetByName('Config');
  const sprintMatrixSheet = ss.getSheetByName('Sprint Matrix');
  
  const meetingMode = isMeetingMode();
  const allowedEditors = getAllowedEditors();
  
  // Remove existing protections from managed sheets only
  if (workplanSheet) {
    removeSheetProtections(workplanSheet);
    protectWorkplanSheet(workplanSheet, meetingMode, allowedEditors);
  }
  
  if (sprintMatrixSheet) {
    removeSheetProtections(sprintMatrixSheet);
    protectSprintMatrixSheet(sprintMatrixSheet, meetingMode, allowedEditors);
  }
  
  if (changeLogSheet) {
    removeSheetProtections(changeLogSheet);
    // Fully protect Change_Log - read-only for everyone
    const protection = changeLogSheet.protect();
    protection.setDescription('Change_Log is read-only');
    protection.setWarningOnly(false);
    clearProtectionEditors(protection);
  }
  
  if (configSheet) {
    removeSheetProtections(configSheet);
    // Protect Config sheet but allow allowed editors
    const protection = configSheet.protect();
    protection.setDescription('Config - Restricted Access');
    protection.setWarningOnly(false);
    
    try {
      protection.addEditors(allowedEditors);
    } catch (e) {
      Logger.log('Could not add editors to Config protection: ' + e);
    }
  }
}

/**
 * Protect Sprint Matrix sheet based on meeting mode
 */
function protectSprintMatrixSheet(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  meetingMode: boolean,
  _allowedEditors: string[]
): void {
  if (!meetingMode) {
    // Full sheet protection when not in meeting mode
    const protection = sheet.protect();
    protection.setDescription('Sprint Matrix - Meeting Mode OFF (read-only)');
    protection.setWarningOnly(false);
    clearProtectionEditors(protection);
    
    Logger.log('Sprint Matrix protected - Meeting Mode OFF');
  } else {
    // In meeting mode: protect only header row and engineer column
    const lastRow = Math.max(sheet.getLastRow(), 100);
    const lastCol = Math.max(sheet.getLastColumn(), 10);
    
    // Protect header row
    const headerProtection = sheet.getRange(1, 1, 1, lastCol).protect();
    headerProtection.setDescription('Sprint Matrix - Header row (read-only)');
    headerProtection.setWarningOnly(false);
    clearProtectionEditors(headerProtection);
    
    // Protect engineer column (column A)
    const engineerProtection = sheet.getRange(1, 1, lastRow, 1).protect();
    engineerProtection.setDescription('Sprint Matrix - Engineer column (read-only)');
    engineerProtection.setWarningOnly(false);
    clearProtectionEditors(engineerProtection);
    
    Logger.log('Sprint Matrix editable in Meeting Mode (except header and engineer column)');
  }
}

/**
 * Remove protections from a specific sheet
 */
function removeSheetProtections(sheet: GoogleAppsScript.Spreadsheet.Sheet): void {
  const sheetProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  sheetProtections.forEach(p => p.remove());
  
  const rangeProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  rangeProtections.forEach(p => p.remove());
}

/**
 * Clear all editors from a protection and disable domain edit
 */
function clearProtectionEditors(protection: GoogleAppsScript.Spreadsheet.Protection): void {
  const editors = protection.getEditors();
  protection.removeEditors(editors);
  if (protection.canDomainEdit()) {
    protection.setDomainEdit(false);
  }
}

/**
 * Protect Workplan sheet based on meeting mode
 */
function protectWorkplanSheet(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  meetingMode: boolean,
  _allowedEditors: string[]
): void {
  const lastRow = Math.max(sheet.getLastRow(), 100);
  
  if (!meetingMode) {
    // Full sheet protection when not in meeting mode
    const protection = sheet.protect();
    protection.setDescription('Workplan - Meeting Mode OFF (read-only)');
    protection.setWarningOnly(false);
    clearProtectionEditors(protection);
    
    Logger.log('Workplan protected - Meeting Mode OFF');
  } else {
    // Protect only read-only columns during meeting mode
    WORKPLAN_COLUMNS.forEach((col, index) => {
      if (!col.editable) {
        const colNum = index + 1;
        const range = sheet.getRange(1, colNum, lastRow, 1);
        const protection = range.protect();
        protection.setDescription(`Read-only: ${col.name}`);
        protection.setWarningOnly(false);
        clearProtectionEditors(protection);
      }
    });
    
    Logger.log('Workplan editable columns unlocked in Meeting Mode');
  }
}

/**
 * Refresh sprint dropdown values
 */
function refreshSprintDropdowns(): void {
  try {
    const sprintNames = getSprintDropdownValues();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Workplan');
    if (!sheet) return;
    
    const targetSprintCol = getColumnIndex('Target Sprint');
    if (targetSprintCol < 1) {
      Logger.log('Target Sprint column not found');
      return;
    }
    
    const lastRow = Math.max(sheet.getLastRow(), 100);
    
    const sprintValidation = SpreadsheetApp.newDataValidation()
      .requireValueInList(sprintNames, true)
      .setAllowInvalid(true)  // Allow existing values that may not be in list
      .build();
    
    sheet.getRange(2, targetSprintCol, lastRow - 1, 1).setDataValidation(sprintValidation);
    
    Logger.log('Sprint dropdowns refreshed with: ' + sprintNames.join(', '));
  } catch (e) {
    Logger.log('Error refreshing sprint dropdowns: ' + e);
  }
}

/**
 * Get column index by name (1-based)
 * Returns -1 if column not found
 */
function getColumnIndex(columnName: string): number {
  const index = WORKPLAN_COLUMNS.findIndex(c => c.name === columnName);
  return index >= 0 ? index + 1 : -1;
}

/**
 * Setup Readme sheet with documentation
 */
function setupReadmeSheet(sheet: GoogleAppsScript.Spreadsheet.Sheet): void {
  sheet.clear();
  
  // Title
  sheet.getRange('A1').setValue('📋 Workplan - User Guide');
  sheet.getRange('A1').setFontSize(18).setFontWeight('bold');
  
  let row = 3;
  
  // Overview section
  sheet.getRange(`A${row}`).setValue('📖 Overview').setFontSize(14).setFontWeight('bold');
  row++;
  sheet.getRange(`A${row}`).setValue('This spreadsheet syncs with Jira to help manage sprint planning and track issues.');
  row += 2;
  
  // Tabs section
  sheet.getRange(`A${row}`).setValue('📑 Tabs').setFontSize(14).setFontWeight('bold');
  row++;
  const tabs = [
    ['Workplan', 'Main issue list synced from Jira. Edit Target Sprint, Readiness, Decision, and Notes.'],
    ['Sprint Matrix', 'Visual matrix view: Engineers (rows) × Sprints (columns). Drag issues between sprints.'],
    ['Change_Log', 'Audit trail of all changes made through this sheet.'],
    ['Config', 'Configuration settings (Jira URL, credentials, JQL query, etc.)'],
  ];
  tabs.forEach(([name, desc]) => {
    sheet.getRange(`A${row}`).setValue(name).setFontWeight('bold');
    sheet.getRange(`B${row}`).setValue(desc);
    row++;
  });
  row++;
  
  // Status Emoji Legend
  sheet.getRange(`A${row}`).setValue('🎨 Status Emoji Legend (Sprint Matrix)').setFontSize(14).setFontWeight('bold');
  row++;
  const statusEmojis = [
    ['⚪', 'Open / To Do'],
    ['🔵', 'In Progress'],
    ['🟡', 'On Hold'],
    ['🔴', 'Blocked'],
    ['🟢', 'Done'],
  ];
  statusEmojis.forEach(([emoji, status]) => {
    sheet.getRange(`A${row}`).setValue(emoji).setHorizontalAlignment('center');
    sheet.getRange(`B${row}`).setValue(status);
    row++;
  });
  row++;
  
  // Issue Type Colors
  sheet.getRange(`A${row}`).setValue('🏷️ Issue Type Colors (Sprint Matrix)').setFontSize(14).setFontWeight('bold');
  row++;
  const issueColors: Array<[string, string, string]> = [
    ['Epic', '#e1bee7', 'Light purple'],
    ['Story', '#bbdefb', 'Light blue'],
    ['Task', '#c8e6c9', 'Light green'],
    ['Bug', '#ffcdd2', 'Light red'],
    ['Sub-task', '#fff9c4', 'Light yellow'],
  ];
  issueColors.forEach(([type, color, name]) => {
    sheet.getRange(`A${row}`).setValue(type).setBackground(color);
    sheet.getRange(`B${row}`).setValue(name);
    row++;
  });
  row++;
  
  // How to Use
  sheet.getRange(`A${row}`).setValue('🚀 How to Use').setFontSize(14).setFontWeight('bold');
  row++;
  const howTo = [
    ['Sync from Jira', 'Menu: 📋 Workplan → 🔄 Sync from Jira'],
    ['Refresh Sprint Matrix', 'Menu: 📋 Workplan → 📊 Refresh Sprint Matrix'],
    ['Move issue to sprint', 'In Sprint Matrix: Copy-paste the issue cell to a different sprint column'],
    ['Change issue status', 'In Sprint Matrix: Edit the emoji on the last line of the cell'],
    ['Enable editing', 'Menu: 📋 Workplan → 🔓 Toggle Meeting Mode (ON to edit)'],
    ['Apply changes to Jira', 'Menu: 📋 Workplan → ✅ Apply Changes'],
  ];
  howTo.forEach(([action, how]) => {
    sheet.getRange(`A${row}`).setValue(action).setFontWeight('bold');
    sheet.getRange(`B${row}`).setValue(how);
    row++;
  });
  row++;
  
  // Meeting Mode
  sheet.getRange(`A${row}`).setValue('🔒 Meeting Mode').setFontSize(14).setFontWeight('bold');
  row++;
  sheet.getRange(`A${row}`).setValue('OFF: Sheet is read-only (protections active)');
  row++;
  sheet.getRange(`A${row}`).setValue('ON: Editable columns unlocked for planning meetings');
  row += 2;
  
  // Setup Instructions
  sheet.getRange(`A${row}`).setValue('⚙️ Initial Setup').setFontSize(14).setFontWeight('bold');
  row++;
  const setup = [
    '1. Go to Config tab and update JIRA_BASE_URL with your Atlassian domain',
    '2. Update JIRA_EMAIL with your Jira email',
    '3. Go to Script Editor → Project Settings → Script Properties',
    '4. Add JIRA_API_TOKEN with your Jira API token (generate at id.atlassian.com)',
    '5. Update JQL_QUERY to match your project filter',
    '6. Update BOARD_ID with your Jira board ID',
    '7. Run "Sync from Jira" from the menu',
  ];
  setup.forEach(step => {
    sheet.getRange(`A${row}`).setValue(step);
    row++;
  });
  
  // Column widths
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 500);
  
  // Freeze title
  sheet.setFrozenRows(1);
  
  Logger.log('Readme sheet setup complete');
}
