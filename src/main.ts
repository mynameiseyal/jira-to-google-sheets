/**
 * Jira Workplan Sync - Main Entry Point
 * Custom menu, triggers, and orchestration
 */

/**
 * onOpen trigger - creates custom menu
 */
function onOpen(): void {
  const ui = SpreadsheetApp.getUi();
  const meetingMode = isMeetingMode();
  const modeLabel = meetingMode ? '🔓 Meeting Mode: ON' : '🔒 Meeting Mode: OFF';
  
  ui.createMenu('📋 Workplan')
    .addItem('🔄 Sync Now', 'syncFromJira')
    .addItem('📊 Refresh Sprint Matrix', 'refreshSprintMatrix')
    .addSeparator()
    .addItem(meetingMode ? '🔒 Exit Meeting Mode' : '🔓 Enter Meeting Mode', 'toggleMeetingModeUI')
    .addItem('✅ Apply Changes to Jira', 'applyChanges')
    .addSeparator()
    .addSubMenu(ui.createMenu('⚙️ Settings')
      .addItem('🛠️ Initial Setup', 'setupSpreadsheet')
      .addItem('🔄 Refresh Sprint Dropdowns', 'refreshSprintDropdowns')
      .addItem('🔐 Reapply Protections', 'applyProtections')
      .addItem('⏰ Setup Auto-Sync Trigger', 'setupAutoSyncTrigger')
      .addItem('❌ Remove Auto-Sync Trigger', 'removeAutoSyncTrigger')
      .addItem('🧪 Test Jira Connection', 'testJiraConnectionUI'))
    .addSeparator()
    .addItem(modeLabel, 'showMeetingModeStatus')
    .addToUi();
}

/**
 * Show current meeting mode status
 */
function showMeetingModeStatus(): void {
  const ui = SpreadsheetApp.getUi();
  const meetingMode = isMeetingMode();
  
  if (meetingMode) {
    ui.alert(
      'Meeting Mode: ON',
      'The spreadsheet is in Meeting Mode.\n\n' +
      '• Editable columns: Target Sprint, Readiness, Decision, Requested Status, Meeting Note, Start Date, End Date\n' +
      '• Other columns are protected\n\n' +
      'Use "Apply Changes to Jira" when ready to push decisions.',
      ui.ButtonSet.OK
    );
  } else {
    ui.alert(
      'Meeting Mode: OFF',
      'The spreadsheet is in View-Only mode.\n\n' +
      '• All columns are protected\n' +
      '• Enter Meeting Mode to make changes\n\n' +
      'Use "Enter Meeting Mode" from the Workplan menu.',
      ui.ButtonSet.OK
    );
  }
}

/**
 * Toggle meeting mode with UI feedback
 */
function toggleMeetingModeUI(): void {
  const ui = SpreadsheetApp.getUi();
  
  // Check if user is allowed to toggle
  if (!isAllowedEditor()) {
    ui.alert('Access Denied', 'You are not authorized to change meeting mode.', ui.ButtonSet.OK);
    return;
  }
  
  const newMode = toggleMeetingMode();
  
  // Reapply protections based on new mode
  applyProtections();
  
  // Refresh menu to show new status
  onOpen();
  
  if (newMode) {
    ui.alert(
      'Meeting Mode Enabled',
      'You can now edit:\n' +
      '• Target Sprint\n' +
      '• Readiness\n' +
      '• Decision\n' +
      '• Requested Status\n' +
      '• Meeting Note\n' +
      '• Start Date\n' +
      '• End Date\n\n' +
      'Remember to use "Apply Changes to Jira" when done!',
      ui.ButtonSet.OK
    );
  } else {
    ui.alert(
      'Meeting Mode Disabled',
      'The spreadsheet is now in view-only mode.\n' +
      'All editable columns are locked.',
      ui.ButtonSet.OK
    );
  }
}

/**
 * Test Jira connection with UI feedback
 */
function testJiraConnectionUI(): void {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const connected = testJiraConnection();
    
    if (connected) {
      // Also try to fetch some data
      const sprints = getAvailableSprints();
      const issues = getAllIssues();
      
      ui.alert(
        'Connection Successful',
        '✅ Successfully connected to Jira!\n\n' +
        `Found ${sprints.length} active/future sprints\n` +
        `Found ${issues.length} issues matching JQL query`,
        ui.ButtonSet.OK
      );
    } else {
      ui.alert(
        'Connection Failed',
        '❌ Could not connect to Jira.\n\n' +
        'Please check:\n' +
        '1. JIRA_API_TOKEN is set in Script Properties\n' +
        '2. Email and URL are correct in Config tab\n' +
        '3. The API token has proper permissions',
        ui.ButtonSet.OK
      );
    }
  } catch (e) {
    ui.alert('Connection Error', 'Error testing connection: ' + e, ui.ButtonSet.OK);
  }
}

/**
 * Setup auto-sync trigger
 */
function setupAutoSyncTrigger(): void {
  const ui = SpreadsheetApp.getUi();
  
  // Remove existing triggers first
  removeAutoSyncTrigger();
  
  const intervalMinutes = parseInt(getConfig('SYNC_INTERVAL_MINUTES'), 10) || 30;
  
  ScriptApp.newTrigger('syncFromJiraSilent')
    .timeBased()
    .everyMinutes(intervalMinutes)
    .create();
  
  ui.alert(
    'Trigger Created',
    `Auto-sync will run every ${intervalMinutes} minutes.`,
    ui.ButtonSet.OK
  );
}

/**
 * Remove auto-sync trigger
 */
function removeAutoSyncTrigger(): void {
  const triggers = ScriptApp.getProjectTriggers();
  
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'syncFromJiraSilent') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

/**
 * Manual trigger to remove auto-sync with confirmation
 */
function removeAutoSyncTriggerUI(): void {
  const ui = SpreadsheetApp.getUi();
  
  const confirm = ui.alert(
    'Remove Auto-Sync',
    'Are you sure you want to remove the auto-sync trigger?',
    ui.ButtonSet.YES_NO
  );
  
  if (confirm === ui.Button.YES) {
    removeAutoSyncTrigger();
    ui.alert('Trigger Removed', 'Auto-sync trigger has been removed.', ui.ButtonSet.OK);
  }
}

/**
 * Simple onEdit trigger - limited permissions, no external calls
 * This runs automatically but cannot call Jira APIs
 */
function onEdit(e: GoogleAppsScript.Events.SheetsOnEdit): void {
  const range = e.range;
  const sheet = range.getSheet();
  
  // Sprint Matrix edits need the installable trigger (onEditInstalled)
  // Simple trigger can't make external API calls
  if (sheet.getName() === 'Sprint Matrix') {
    return; // Handled by onEditInstalled
  }
  
  // Only process Workplan sheet edits
  if (sheet.getName() !== 'Workplan') {
    return;
  }
  
  const col = range.getColumn();
  const row = range.getRow();
  
  // Ignore header row
  if (row === 1) {
    return;
  }
  
  // Get column info
  const columnDef = WORKPLAN_COLUMNS[col - 1];
  
  if (!columnDef) {
    return;
  }
  
  // Log the edit for debugging
  Logger.log(`Edit: Row ${row}, Column ${columnDef.name}, Value: ${e.value}`);
}

/**
 * Installable onEdit trigger - full permissions, can call Jira APIs
 * Must be installed via installTriggers()
 */
function onEditInstalled(e: GoogleAppsScript.Events.SheetsOnEdit): void {
  const range = e.range;
  const sheet = range.getSheet();
  
  // Handle Sprint Matrix edits (move issues between sprints)
  if (sheet.getName() === 'Sprint Matrix') {
    onEditSprintMatrix(e);
    return;
  }
}

/**
 * Install onOpen and onEditInstalled triggers
 * onEditInstalled has full permissions (can call Jira APIs)
 */
function installTriggers(): void {
  // Remove existing triggers
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    const handler = trigger.getHandlerFunction();
    if (handler === 'onOpen' || handler === 'onEdit' || handler === 'onEditInstalled') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  // Install onOpen trigger
  ScriptApp.newTrigger('onOpen')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onOpen()
    .create();
  
  // Install onEditInstalled trigger (has permission to call Jira)
  ScriptApp.newTrigger('onEditInstalled')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();
  
  Logger.log('Triggers installed: onOpen, onEditInstalled');
}

/**
 * Quick setup function that runs all initialization
 */
function quickSetup(): void {
  setupSpreadsheet();
  applyDropdownValidations();
  applyProtections();
  installTriggers();
  
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'Quick Setup Complete',
    'The Workplan system has been set up!\n\n' +
    'Next steps:\n' +
    '1. Set JIRA_API_TOKEN in Script Properties (File > Project Properties > Script Properties)\n' +
    '2. Use "Test Jira Connection" to verify\n' +
    '3. Use "Sync Now" to fetch issues\n' +
    '4. Set up auto-sync if desired',
    ui.ButtonSet.OK
  );
}

/**
 * Set the Jira API token in Script Properties
 * This function can be run from the script editor
 */
function setJiraToken(token: string): void {
  if (!token) {
    throw new Error('Token is required');
  }
  PropertiesService.getScriptProperties().setProperty('JIRA_API_TOKEN', token);
  Logger.log('Jira API token has been set in Script Properties');
}

/**
 * Utility to clear all decisions (useful for testing)
 */
function clearAllDecisions(): void {
  const ui = SpreadsheetApp.getUi();
  
  const confirm = ui.alert(
    'Clear All Decisions',
    'This will clear all Decision and Requested Status values. Continue?',
    ui.ButtonSet.YES_NO
  );
  
  if (confirm !== ui.Button.YES) {
    return;
  }
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Workplan');
  if (!sheet) return;
  
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  
  // Clear Decision column (10) and Requested Status column (11)
  sheet.getRange(2, 10, lastRow - 1, 1).setValue('');
  sheet.getRange(2, 11, lastRow - 1, 1).setValue('');
  
  ui.alert('Done', 'All decisions have been cleared.', ui.ButtonSet.OK);
}

/**
 * Quick test - fetch 1 issue and write directly to sheet
 * Run this from the editor - check Execution Log for results
 */
function testOneIssue(): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Workplan');
  
  if (!sheet) {
    Logger.log('ERROR: Workplan sheet not found');
    return;
  }
  
  const jql = getConfig('JQL_QUERY');
  const baseUrl = getConfig('JIRA_BASE_URL');
  const url = `${baseUrl}/rest/api/3/search/jql`;
  
  const payload = {
    jql: jql,
    maxResults: 1,
    fields: ['key', 'summary', 'issuetype', 'status', 'assignee']
  };
  
  Logger.log('Fetching: ' + url);
  Logger.log('Payload: ' + JSON.stringify(payload));
  
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: {
      'Authorization': `Basic ${getJiraAuthHeader()}`,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  
  const code = response.getResponseCode();
  Logger.log('Response code: ' + code);
  
  if (code >= 400) {
    Logger.log('ERROR: ' + response.getContentText());
    return;
  }
  
  const data = JSON.parse(response.getContentText());
  Logger.log('Response keys: ' + Object.keys(data).join(', '));
  Logger.log('Issues count: ' + (data.issues ? data.issues.length : 'NO ISSUES KEY'));
  
  if (data.issues && data.issues.length > 0) {
    const issue = data.issues[0];
    Logger.log('Issue keys: ' + Object.keys(issue).join(', '));
    Logger.log('issue.key = ' + issue.key);
    Logger.log('Has fields? ' + (issue.fields ? 'YES' : 'NO'));
    
    if (issue.fields) {
      Logger.log('fields.summary = ' + issue.fields.summary);
      Logger.log('fields.issuetype = ' + JSON.stringify(issue.fields.issuetype));
    }
    
    // Write ONE row directly
    const row = [
      issue.key || 'NO KEY',
      issue.fields?.issuetype?.name || 'NO TYPE',
      issue.fields?.summary || 'NO SUMMARY',
      issue.fields?.status?.name || '',
      issue.fields?.assignee?.displayName || '',
      '', '', '', '', '', '', '', '', '', '', ''
    ];
    
    sheet.getRange(2, 1, 1, 16).setValues([row]);
    Logger.log('SUCCESS: Wrote row to sheet');
  } else {
    Logger.log('No issues found in response');
  }
}

/**
 * FORCE update BOARD_ID to QATST board (85)
 */
function forceUpdateBoardId(): void {
  const NEW_BOARD_ID = '85';
  
  // Update Config sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName('Config');
  
  if (configSheet) {
    const data = configSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'BOARD_ID') {
        const oldValue = data[i][1];
        Logger.log('OLD BOARD_ID: ' + oldValue);
        configSheet.getRange(i + 1, 2).setValue(NEW_BOARD_ID);
        Logger.log('NEW BOARD_ID: ' + NEW_BOARD_ID);
        break;
      }
    }
  }
  
  // Also set in Script Properties
  PropertiesService.getScriptProperties().setProperty('BOARD_ID', NEW_BOARD_ID);
  Logger.log('BOARD_ID updated to ' + NEW_BOARD_ID + ' (QATST board)');
  
  // Verify
  const currentBoardId = getConfig('BOARD_ID');
  Logger.log('getConfig now returns BOARD_ID: ' + currentBoardId);
}

/**
 * List all Jira boards - run from editor to find correct Board ID
 */
function listAllBoards(): void {
  const baseUrl = getConfig('JIRA_BASE_URL');
  const url = `${baseUrl}/rest/agile/1.0/board`;
  
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: {
      'Authorization': `Basic ${getJiraAuthHeader()}`,
      'Content-Type': 'application/json'
    },
    muteHttpExceptions: true
  });
  
  const data = JSON.parse(response.getContentText());
  
  if (data.values) {
    Logger.log('=== ALL BOARDS ===');
    data.values.forEach((board: {id: number, name: string, type: string}) => {
      Logger.log(`ID: ${board.id} | Name: ${board.name} | Type: ${board.type}`);
    });
    Logger.log('==================');
    Logger.log('Find your board above and update BOARD_ID in Config tab');
  } else {
    Logger.log('Could not fetch boards: ' + response.getContentText());
  }
}

/**
 * FORCE update JQL query - run this from editor!
 */
function forceUpdateJQL(): void {
  const NEW_JQL = 'project = YOUR_PROJECT AND issuetype in (Epic, Story, Task)';
  
  // Update Config sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName('Config');
  
  if (configSheet) {
    const data = configSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === 'JQL_QUERY') {
        const oldValue = data[i][1];
        Logger.log('OLD JQL: ' + oldValue);
        configSheet.getRange(i + 1, 2).setValue(NEW_JQL);
        Logger.log('NEW JQL: ' + NEW_JQL);
        Logger.log('Config sheet updated at row ' + (i + 1));
        break;
      }
    }
  } else {
    Logger.log('ERROR: Config sheet not found!');
  }
  
  // Also set in Script Properties to be sure
  PropertiesService.getScriptProperties().setProperty('JQL_QUERY', NEW_JQL);
  Logger.log('Script Properties updated');
  
  // Verify what getConfig returns now
  const currentJQL = getConfig('JQL_QUERY');
  Logger.log('getConfig now returns: ' + currentJQL);
}

/**
 * Debug: Check sprint data in issues
 */
function debugSprintData(): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Workplan');
  
  if (!sheet) {
    Logger.log('Workplan sheet not found');
    return;
  }
  
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    Logger.log('No data');
    return;
  }
  
  // Get Jira Key (col 1) and Current Sprint (col 7)
  const data = sheet.getRange(2, 1, Math.min(lastRow - 1, 10), 7).getValues();
  
  Logger.log('=== SPRINT DATA IN WORKPLAN ===');
  data.forEach((row, i) => {
    const jiraKey = row[0];
    const currentSprint = row[6];
    Logger.log(`${jiraKey}: Sprint = "${currentSprint}"`);
  });
  Logger.log('===============================');
  
  // Also fetch one issue directly from Jira to see raw sprint data
  Logger.log('');
  Logger.log('=== RAW JIRA SPRINT FIELD ===');
  
  const jql = getConfig('JQL_QUERY');
  const baseUrl = getConfig('JIRA_BASE_URL');
  
  // Detect sprint field
  const sprintFieldId = detectSprintFieldId();
  Logger.log('Sprint Field ID: ' + sprintFieldId);
  
  const url = `${baseUrl}/rest/api/3/search/jql?jql=${encodeURIComponent(jql)}&maxResults=1&fields=key,${sprintFieldId}`;
  
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: {
      'Authorization': `Basic ${getJiraAuthHeader()}`,
      'Content-Type': 'application/json'
    },
    muteHttpExceptions: true
  });
  
  const result = JSON.parse(response.getContentText());
  if (result.issues && result.issues.length > 0) {
    const issue = result.issues[0];
    Logger.log('Issue: ' + issue.key);
    Logger.log('Sprint field value: ' + JSON.stringify(issue.fields[sprintFieldId]));
  }
}

/**
 * Debug: Log workplan stats to execution log (run from editor)
 */
function debugWorkplanStats(): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Workplan');
  
  if (!sheet) {
    Logger.log('ERROR: Workplan sheet not found');
    return;
  }
  
  const lastRow = sheet.getLastRow();
  Logger.log('Total rows in Workplan (including header): ' + lastRow);
  
  if (lastRow <= 1) {
    Logger.log('No data rows in Workplan');
    return;
  }
  
  const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  Logger.log('Data rows: ' + data.length);
  
  // Log first few rows
  data.slice(0, 10).forEach((row, i) => {
    Logger.log(`Row ${i + 2}: Key=${row[0]}, Type=${row[1]}, Assignee=${row[4]}, Sprint=${row[6]}`);
  });
  
  // Count unique values
  const assignees = new Set(data.map(r => String(r[4]).trim() || 'Unassigned'));
  const sprints = new Set(data.map(r => String(r[6]).trim() || 'Backlog'));
  
  Logger.log('Unique assignees: ' + Array.from(assignees).join(', '));
  Logger.log('Unique sprints: ' + Array.from(sprints).join(', '));
}

/**
 * Get summary statistics for the current workplan
 */
function getWorkplanStats(): void {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Workplan');
  
  if (!sheet) {
    ui.alert('Error', 'Workplan sheet not found.', ui.ButtonSet.OK);
    return;
  }
  
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    ui.alert('Stats', 'No issues in workplan.', ui.ButtonSet.OK);
    return;
  }
  
  const data = sheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).getValues();
  
  const stats = {
    total: data.length,
    byStatus: {} as Record<string, number>,
    byDecision: {} as Record<string, number>,
    pendingChanges: 0,
    totalStoryPoints: 0
  };
  
  data.forEach(row => {
    const status = String(row[3]);
    const decision = String(row[9]);
    const storyPoints = parseFloat(row[5]) || 0;
    
    stats.byStatus[status] = (stats.byStatus[status] || 0) + 1;
    
    if (decision) {
      stats.byDecision[decision] = (stats.byDecision[decision] || 0) + 1;
      stats.pendingChanges++;
    }
    
    stats.totalStoryPoints += storyPoints;
  });
  
  let message = `Total Issues: ${stats.total}\n`;
  message += `Total Story Points: ${stats.totalStoryPoints}\n`;
  message += `Pending Changes: ${stats.pendingChanges}\n\n`;
  
  message += 'By Status:\n';
  Object.entries(stats.byStatus).forEach(([status, count]) => {
    message += `  ${status}: ${count}\n`;
  });
  
  if (stats.pendingChanges > 0) {
    message += '\nBy Decision:\n';
    Object.entries(stats.byDecision).forEach(([decision, count]) => {
      message += `  ${decision}: ${count}\n`;
    });
  }
  
  ui.alert('Workplan Statistics', message, ui.ButtonSet.OK);
}
