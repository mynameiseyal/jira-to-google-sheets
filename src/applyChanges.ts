/**
 * Apply Changes - Sheet → Jira
 * Processes decisions and updates Jira accordingly
 */

/**
 * Apply all pending changes to Jira
 */
function applyChanges(): void {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // Check if user is allowed
    if (!isAllowedEditor()) {
      ui.alert('Access Denied', 'You are not authorized to apply changes.', ui.ButtonSet.OK);
      return;
    }
    
    // Test connection
    if (!testJiraConnection()) {
      ui.alert('Error', 'Could not connect to Jira. Please check your credentials.', ui.ButtonSet.OK);
      return;
    }
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const workplanSheet = ss.getSheetByName('Workplan');
    const changeLogSheet = ss.getSheetByName('Change_Log');
    
    if (!workplanSheet || !changeLogSheet) {
      ui.alert('Error', 'Required sheets not found. Please run Setup first.', ui.ButtonSet.OK);
      return;
    }
    
    // Get rows with pending decisions
    const pendingRows = getRowsWithDecisions(workplanSheet);
    
    if (pendingRows.length === 0) {
      ui.alert('No Changes', 'No pending decisions to apply.', ui.ButtonSet.OK);
      return;
    }
    
    // Confirm with user
    const confirm = ui.alert(
      'Confirm Apply Changes',
      `Found ${pendingRows.length} rows with pending changes. Apply to Jira?`,
      ui.ButtonSet.YES_NO
    );
    
    if (confirm !== ui.Button.YES) {
      return;
    }
    
    // Process each row
    const results = {
      success: 0,
      failed: 0,
      skipped: 0
    };
    
    const currentUser = Session.getActiveUser().getEmail();
    
    for (const row of pendingRows) {
      const result = processRowChange(row, workplanSheet, changeLogSheet, currentUser);
      if (result === 'success') {
        results.success++;
      } else if (result === 'failed') {
        results.failed++;
      } else {
        results.skipped++;
      }
    }
    
    // Show results
    ui.alert(
      'Apply Changes Complete',
      `Results:\n- Success: ${results.success}\n- Failed: ${results.failed}\n- Skipped: ${results.skipped}`,
      ui.ButtonSet.OK
    );
    
    // Trigger a sync to refresh data
    syncFromJiraSilent();
    
  } catch (e) {
    Logger.log('Apply changes error: ' + e);
    ui.alert('Error', 'Error applying changes: ' + e, ui.ButtonSet.OK);
  }
}

/**
 * Process a single row change
 */
function processRowChange(
  row: { rowIndex: number; data: WorkplanRow },
  workplanSheet: GoogleAppsScript.Spreadsheet.Sheet,
  changeLogSheet: GoogleAppsScript.Spreadsheet.Sheet,
  currentUser: string
): 'success' | 'failed' | 'skipped' {
  const { rowIndex, data } = row;
  const decision = data.decision;
  const requestedStatus = data.requestedStatus;
  
  let hasChanges = false;
  let allSuccess = true;
  const errors: string[] = [];
  
  try {
    // Process Decision
    if (decision) {
      const decisionResult = processDecision(data, changeLogSheet, currentUser);
      hasChanges = true;
      if (!decisionResult.success) {
        allSuccess = false;
        errors.push(decisionResult.error || 'Decision failed');
      }
    }
    
    // Process Requested Status (only if decision allows or no decision)
    if (requestedStatus && requestedStatus !== '' && decision !== 'Drop') {
      const statusEnabled = getConfig('STATUS_TRANSITIONS_ENABLED').toUpperCase() === 'TRUE';
      if (statusEnabled) {
        const statusResult = processStatusChange(data, changeLogSheet, currentUser);
        hasChanges = true;
        if (!statusResult.success) {
          allSuccess = false;
          errors.push(statusResult.error || 'Status change failed');
        }
      }
    }
    
    // Process Date Changes (if any)
    if (data.startDate || data.endDate) {
      const dateResult = processDateChanges(data, changeLogSheet, currentUser);
      if (dateResult.changed) {
        hasChanges = true;
        if (!dateResult.success) {
          allSuccess = false;
          errors.push(dateResult.error || 'Date update failed');
        }
      }
    }
    
    if (!hasChanges) {
      updateRowCell(workplanSheet, rowIndex, 'Last Apply Result', 'Skipped - No actionable changes');
      return 'skipped';
    }
    
    // Clear decision columns after processing
    if (allSuccess) {
      updateRowCell(workplanSheet, rowIndex, 'Decision', '');
      updateRowCell(workplanSheet, rowIndex, 'Requested Status', '');
      updateRowCell(workplanSheet, rowIndex, 'Last Apply Result', 'OK - ' + new Date().toISOString());
      return 'success';
    } else {
      updateRowCell(workplanSheet, rowIndex, 'Last Apply Result', 'ERROR: ' + errors.join('; '));
      return 'failed';
    }
    
  } catch (e) {
    Logger.log(`Error processing row ${rowIndex}: ${e}`);
    updateRowCell(workplanSheet, rowIndex, 'Last Apply Result', 'ERROR: ' + e);
    
    // Log the error
    logChange(changeLogSheet, {
      timestamp: new Date(),
      jiraKey: data.jiraKey,
      field: 'Processing',
      oldValue: '',
      newValue: '',
      changedBy: currentUser,
      source: 'ApplyChanges',
      result: 'ERROR',
      errorMessage: String(e)
    });
    
    return 'failed';
  }
}

/**
 * Process a Decision (Keep/Move/Drop)
 */
function processDecision(
  data: WorkplanRow,
  changeLogSheet: GoogleAppsScript.Spreadsheet.Sheet,
  currentUser: string
): { success: boolean; error?: string } {
  const decision = data.decision;
  const jiraKey = data.jiraKey;
  
  switch (decision) {
    case 'Keep':
      // No sprint change, just log
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Decision',
        oldValue: data.currentSprint,
        newValue: 'Keep in current sprint',
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'OK',
        errorMessage: ''
      });
      return { success: true };
      
    case 'Move':
      return processMoveDecision(data, changeLogSheet, currentUser);
      
    case 'Drop':
      return processDropDecision(data, changeLogSheet, currentUser);
      
    default:
      return { success: true };
  }
}

/**
 * Process a Move decision - move issue to target sprint
 */
function processMoveDecision(
  data: WorkplanRow,
  changeLogSheet: GoogleAppsScript.Spreadsheet.Sheet,
  currentUser: string
): { success: boolean; error?: string } {
  const jiraKey = data.jiraKey;
  const targetSprintName = data.targetSprint;
  
  if (!targetSprintName || targetSprintName === '') {
    const error = 'Target Sprint is required for Move decision';
    logChange(changeLogSheet, {
      timestamp: new Date(),
      jiraKey,
      field: 'Sprint',
      oldValue: data.currentSprint,
      newValue: targetSprintName,
      changedBy: currentUser,
      source: 'ApplyChanges',
      result: 'ERROR',
      errorMessage: error
    });
    return { success: false, error };
  }
  
  try {
    let success: boolean;
    
    if (targetSprintName === 'Backlog') {
      // Move to backlog
      success = moveIssueToBacklog(jiraKey);
    } else {
      // Find sprint by name
      const sprint = getSprintByName(targetSprintName);
      if (!sprint) {
        const error = `Sprint "${targetSprintName}" not found`;
        logChange(changeLogSheet, {
          timestamp: new Date(),
          jiraKey,
          field: 'Sprint',
          oldValue: data.currentSprint,
          newValue: targetSprintName,
          changedBy: currentUser,
          source: 'ApplyChanges',
          result: 'ERROR',
          errorMessage: error
        });
        return { success: false, error };
      }
      success = moveIssueToSprint(jiraKey, sprint.id);
    }
    
    if (success) {
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Sprint',
        oldValue: data.currentSprint,
        newValue: targetSprintName,
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'OK',
        errorMessage: ''
      });
      return { success: true };
    } else {
      const error = 'Jira API returned failure';
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Sprint',
        oldValue: data.currentSprint,
        newValue: targetSprintName,
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'ERROR',
        errorMessage: error
      });
      return { success: false, error };
    }
    
  } catch (e) {
    const error = String(e);
    logChange(changeLogSheet, {
      timestamp: new Date(),
      jiraKey,
      field: 'Sprint',
      oldValue: data.currentSprint,
      newValue: targetSprintName,
      changedBy: currentUser,
      source: 'ApplyChanges',
      result: 'ERROR',
      errorMessage: error
    });
    return { success: false, error };
  }
}

/**
 * Process a Drop decision - move issue to backlog
 */
function processDropDecision(
  data: WorkplanRow,
  changeLogSheet: GoogleAppsScript.Spreadsheet.Sheet,
  currentUser: string
): { success: boolean; error?: string } {
  const jiraKey = data.jiraKey;
  
  try {
    const success = moveIssueToBacklog(jiraKey);
    
    if (success) {
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Sprint',
        oldValue: data.currentSprint,
        newValue: 'Backlog (Dropped)',
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'OK',
        errorMessage: ''
      });
      return { success: true };
    } else {
      const error = 'Failed to move to backlog';
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Sprint',
        oldValue: data.currentSprint,
        newValue: 'Backlog (Dropped)',
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'ERROR',
        errorMessage: error
      });
      return { success: false, error };
    }
    
  } catch (e) {
    const error = String(e);
    logChange(changeLogSheet, {
      timestamp: new Date(),
      jiraKey,
      field: 'Sprint',
      oldValue: data.currentSprint,
      newValue: 'Backlog (Dropped)',
      changedBy: currentUser,
      source: 'ApplyChanges',
      result: 'ERROR',
      errorMessage: error
    });
    return { success: false, error };
  }
}

/**
 * Process a status change request
 */
function processStatusChange(
  data: WorkplanRow,
  changeLogSheet: GoogleAppsScript.Spreadsheet.Sheet,
  currentUser: string
): { success: boolean; error?: string } {
  const jiraKey = data.jiraKey;
  const currentStatus = data.status;
  const requestedStatus = data.requestedStatus;
  
  if (currentStatus === requestedStatus) {
    // Already in requested status
    logChange(changeLogSheet, {
      timestamp: new Date(),
      jiraKey,
      field: 'Status',
      oldValue: currentStatus,
      newValue: requestedStatus,
      changedBy: currentUser,
      source: 'ApplyChanges',
      result: 'OK',
      errorMessage: 'Already in requested status'
    });
    return { success: true };
  }
  
  try {
    // Find transition to target status
    const transitionId = findTransitionToStatus(jiraKey, requestedStatus);
    
    if (!transitionId) {
      const error = `No valid transition from "${currentStatus}" to "${requestedStatus}"`;
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Status',
        oldValue: currentStatus,
        newValue: requestedStatus,
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'ERROR',
        errorMessage: error
      });
      return { success: false, error };
    }
    
    // Execute transition
    const success = transitionIssue(jiraKey, transitionId);
    
    if (success) {
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Status',
        oldValue: currentStatus,
        newValue: requestedStatus,
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'OK',
        errorMessage: ''
      });
      return { success: true };
    } else {
      const error = 'Transition failed';
      logChange(changeLogSheet, {
        timestamp: new Date(),
        jiraKey,
        field: 'Status',
        oldValue: currentStatus,
        newValue: requestedStatus,
        changedBy: currentUser,
        source: 'ApplyChanges',
        result: 'ERROR',
        errorMessage: error
      });
      return { success: false, error };
    }
    
  } catch (e) {
    const error = String(e);
    logChange(changeLogSheet, {
      timestamp: new Date(),
      jiraKey,
      field: 'Status',
      oldValue: currentStatus,
      newValue: requestedStatus,
      changedBy: currentUser,
      source: 'ApplyChanges',
      result: 'ERROR',
      errorMessage: error
    });
    return { success: false, error };
  }
}

/**
 * Process date changes (Start Date and End Date)
 */
function processDateChanges(
  data: WorkplanRow,
  changeLogSheet: GoogleAppsScript.Spreadsheet.Sheet,
  currentUser: string
): { success: boolean; changed: boolean; error?: string } {
  const jiraKey = data.jiraKey;
  
  // For now, we'll track dates in the sheet but not push to Jira
  // This can be enhanced later with proper field mapping
  if (data.startDate || data.endDate) {
    logChange(changeLogSheet, {
      timestamp: new Date(),
      jiraKey,
      field: 'Dates',
      oldValue: '',
      newValue: `Start: ${data.startDate}, End: ${data.endDate}`,
      changedBy: currentUser,
      source: 'ApplyChanges',
      result: 'OK',
      errorMessage: 'Dates tracked in sheet (Jira update not implemented)'
    });
    return { success: true, changed: true };
  }
  
  return { success: true, changed: false };
}

/**
 * Log a change to the Change_Log sheet
 */
function logChange(sheet: GoogleAppsScript.Spreadsheet.Sheet, entry: ChangeLogEntry): void {
  const row = [
    Utilities.formatDate(entry.timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
    entry.jiraKey,
    entry.field,
    entry.oldValue,
    entry.newValue,
    entry.changedBy,
    entry.source,
    entry.result,
    entry.errorMessage
  ];
  
  sheet.appendRow(row);
}
