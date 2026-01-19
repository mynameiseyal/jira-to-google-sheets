/**
 * Jira → Sheet Sync
 * Handles syncing issues from Jira to the Workplan sheet
 */

/**
 * Sync all issues from Jira to the Workplan sheet
 */
function syncFromJira(): void {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // Test connection first
    if (!testJiraConnection()) {
      ui.alert('Error', 'Could not connect to Jira. Please check your API token in Script Properties.', ui.ButtonSet.OK);
      return;
    }
    
    // Get all issues from Jira
    const issues = getAllIssues();
    Logger.log(`Fetched ${issues.length} issues from Jira`);
    
    // Get the Workplan sheet
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Workplan');
    if (!sheet) {
      ui.alert('Error', 'Workplan sheet not found. Please run Setup first.', ui.ButtonSet.OK);
      return;
    }
    
    // Get existing data to preserve meeting columns
    const existingData = getExistingWorkplanData(sheet);
    
    // Convert issues to rows
    const now = new Date();
    const rows = issues.map(issue => issueToRow(issue, existingData, now));
    
    // Log sample row for debugging
    if (rows.length > 0) {
      Logger.log('Sample row data: ' + JSON.stringify(rows[0]));
    }
    
    // Clear existing data (except header)
    const lastRow = sheet.getLastRow();
    Logger.log('Clearing from row 2, lastRow was: ' + lastRow);
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).clear();
    }
    
    // Write new data
    Logger.log('Writing ' + rows.length + ' rows with ' + WORKPLAN_COLUMNS.length + ' columns');
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, WORKPLAN_COLUMNS.length).setValues(rows);
      Logger.log('Data written successfully');
    }
    
    // Refresh dropdowns with latest sprints
    applyDropdownValidations();
    
    // Re-apply protections
    applyProtections();
    
    // Refresh Sprint Matrix if it exists
    refreshSprintMatrixSilent();
    
    ui.alert('Sync Complete', `Synced ${issues.length} issues from Jira.`, ui.ButtonSet.OK);
    
  } catch (e) {
    Logger.log('Sync error: ' + e);
    ui.alert('Sync Error', 'Error syncing from Jira: ' + e, ui.ButtonSet.OK);
  }
}

/**
 * Silent sync (for triggers, no UI alerts)
 */
function syncFromJiraSilent(): void {
  try {
    if (!testJiraConnection()) {
      Logger.log('Jira connection failed during silent sync');
      return;
    }
    
    const issues = getAllIssues();
    Logger.log(`Silent sync: Fetched ${issues.length} issues from Jira`);
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Workplan');
    if (!sheet) {
      Logger.log('Workplan sheet not found');
      return;
    }
    
    const existingData = getExistingWorkplanData(sheet);
    const now = new Date();
    const rows = issues.map(issue => issueToRow(issue, existingData, now));
    
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).clear();
    }
    
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, WORKPLAN_COLUMNS.length).setValues(rows);
    }
    
    applyDropdownValidations();
    applyProtections();
    
    // Refresh Sprint Matrix if it exists
    refreshSprintMatrixSilent();
    
    Logger.log(`Silent sync complete: ${issues.length} issues`);
    
  } catch (e) {
    Logger.log('Silent sync error: ' + e);
  }
}

/**
 * Get existing Workplan data as a map by Jira Key
 */
function getExistingWorkplanData(sheet: GoogleAppsScript.Spreadsheet.Sheet): Map<string, WorkplanRow> {
  const data = new Map<string, WorkplanRow>();
  const lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) {
    return data;
  }
  
  const values = sheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).getValues();
  
  values.forEach(row => {
    const jiraKey = String(row[0]).trim();
    if (jiraKey) {
      data.set(jiraKey, {
        jiraKey: jiraKey,
        issueType: String(row[1]),
        summary: String(row[2]),
        status: String(row[3]),
        assignee: String(row[4]),
        storyPoints: row[5],
        currentSprint: String(row[6]),
        targetSprint: String(row[7]),
        readiness: String(row[8]),
        decision: String(row[9]),
        requestedStatus: String(row[10]),
        meetingNote: String(row[11]),
        startDate: formatDateValue(row[12]),
        endDate: formatDateValue(row[13]),
        lastSyncedAt: String(row[14]),
        lastApplyResult: String(row[15])
      });
    }
  });
  
  return data;
}

/**
 * Format date value for storage
 */
function formatDateValue(value: unknown): string {
  if (!value) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(value);
}

/**
 * Convert Jira issue to spreadsheet row
 * Preserves meeting control columns from existing data
 */
function issueToRow(
  issue: JiraIssue,
  existingData: Map<string, WorkplanRow>,
  syncTime: Date
): unknown[] {
  const existing = existingData.get(issue.key);
  
  // Safely access fields (handle different API response formats)
  const fields = issue.fields || {};
  
  // Extract data from Jira issue with defensive checks
  const issueType = fields.issuetype?.name || '';
  const summary = fields.summary || '';
  const status = fields.status?.name || '';
  const assignee = fields.assignee?.displayName || '';
  const storyPoints = extractStoryPoints(issue);
  const currentSprint = extractSprintName(issue);
  
  // Preserve meeting control columns if they exist
  const targetSprint = existing?.targetSprint || '';
  const readiness = existing?.readiness || '';
  const decision = existing?.decision || '';
  const requestedStatus = existing?.requestedStatus || '';
  const meetingNote = existing?.meetingNote || '';
  const startDate = existing?.startDate || '';
  const endDate = existing?.endDate || '';
  const lastApplyResult = existing?.lastApplyResult || '';
  
  // Format sync time
  const lastSyncedAt = Utilities.formatDate(
    syncTime,
    Session.getScriptTimeZone(),
    'yyyy-MM-dd HH:mm:ss'
  );
  
  return [
    issue.key,           // Jira Key
    issueType,           // Issue Type
    summary,             // Summary
    status,              // Status
    assignee,            // Assignee
    storyPoints,         // Story Points
    currentSprint,       // Current Sprint
    targetSprint,        // Target Sprint (preserved)
    readiness,           // Readiness (preserved)
    decision,            // Decision (preserved)
    requestedStatus,     // Requested Status (preserved)
    meetingNote,         // Meeting Note (preserved)
    startDate,           // Start Date (preserved)
    endDate,             // End Date (preserved)
    lastSyncedAt,        // Last Synced At
    lastApplyResult      // Last Apply Result (preserved)
  ];
}

/**
 * Get a single row's data by Jira Key
 */
function getRowByJiraKey(sheet: GoogleAppsScript.Spreadsheet.Sheet, jiraKey: string): { rowIndex: number; data: WorkplanRow } | null {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  
  const values = sheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).getValues();
  
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === jiraKey) {
      return {
        rowIndex: i + 2, // +2 because 0-indexed and header row
        data: {
          jiraKey: String(values[i][0]),
          issueType: String(values[i][1]),
          summary: String(values[i][2]),
          status: String(values[i][3]),
          assignee: String(values[i][4]),
          storyPoints: values[i][5],
          currentSprint: String(values[i][6]),
          targetSprint: String(values[i][7]),
          readiness: String(values[i][8]),
          decision: String(values[i][9]),
          requestedStatus: String(values[i][10]),
          meetingNote: String(values[i][11]),
          startDate: formatDateValue(values[i][12]),
          endDate: formatDateValue(values[i][13]),
          lastSyncedAt: String(values[i][14]),
          lastApplyResult: String(values[i][15])
        }
      };
    }
  }
  
  return null;
}

/**
 * Update a specific cell in a row
 */
function updateRowCell(sheet: GoogleAppsScript.Spreadsheet.Sheet, rowIndex: number, columnName: string, value: unknown): void {
  const colIndex = getColumnIndex(columnName);
  if (colIndex > 0) {
    sheet.getRange(rowIndex, colIndex).setValue(value);
  }
}

/**
 * Get all rows with pending decisions
 */
function getRowsWithDecisions(sheet: GoogleAppsScript.Spreadsheet.Sheet): Array<{ rowIndex: number; data: WorkplanRow }> {
  const results: Array<{ rowIndex: number; data: WorkplanRow }> = [];
  const lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) return results;
  
  const values = sheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).getValues();
  
  for (let i = 0; i < values.length; i++) {
    const decision = String(values[i][9]).trim();
    const requestedStatus = String(values[i][10]).trim();
    
    // Include row if it has a decision or requested status
    if (decision || requestedStatus) {
      results.push({
        rowIndex: i + 2,
        data: {
          jiraKey: String(values[i][0]),
          issueType: String(values[i][1]),
          summary: String(values[i][2]),
          status: String(values[i][3]),
          assignee: String(values[i][4]),
          storyPoints: values[i][5],
          currentSprint: String(values[i][6]),
          targetSprint: String(values[i][7]),
          readiness: String(values[i][8]),
          decision: decision,
          requestedStatus: requestedStatus,
          meetingNote: String(values[i][11]),
          startDate: formatDateValue(values[i][12]),
          endDate: formatDateValue(values[i][13]),
          lastSyncedAt: String(values[i][14]),
          lastApplyResult: String(values[i][15])
        }
      });
    }
  }
  
  return results;
}
