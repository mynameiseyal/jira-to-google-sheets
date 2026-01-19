/**
 * Sprint Matrix View
 * Creates a time-based matrix view: Engineers (rows) × Sprints (columns)
 */

// Color palette for issue types
const ISSUE_TYPE_COLORS: Record<string, string> = {
  'Epic': '#e1bee7',      // Light purple
  'Story': '#bbdefb',     // Light blue
  'Task': '#c8e6c9',      // Light green
  'Bug': '#ffcdd2',       // Light red
  'Sub-task': '#fff9c4',  // Light yellow
  'default': '#f5f5f5'    // Light gray
};

// Status to emoji mapping
const STATUS_EMOJI: Record<string, string> = {
  'Open': '⚪',
  'To Do': '⚪',
  'In Progress': '🔵',
  'On Hold': '🟡',
  'Blocked': '🔴',
  'Done': '🟢',
  'default': '⚪'
};

// Emoji to status mapping (reverse lookup)
const EMOJI_STATUS: Record<string, string> = {
  '⚪': 'Open',
  '🔵': 'In Progress',
  '🟡': 'On Hold',
  '🔴': 'Blocked',
  '🟢': 'Done'
};

/**
 * Get emoji for a status
 */
function getStatusEmoji(status: string): string {
  return STATUS_EMOJI[status] || STATUS_EMOJI['default'];
}

/**
 * Get status from emoji
 */
function getStatusFromEmoji(emoji: string): string | null {
  return EMOJI_STATUS[emoji] || null;
}

// Sprint header colors (alternating for distinction)
const SPRINT_HEADER_COLORS = [
  '#a5d6a7',  // Green
  '#e0e0e0',  // Gray
  '#ffcc80',  // Orange
  '#e0e0e0',  // Gray
  '#80deea',  // Cyan
  '#e0e0e0'   // Gray
];

/**
 * Setup the Sprint Matrix sheet
 */
function setupSprintMatrixSheet(): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, 'Sprint Matrix');
  
  // Clear and setup basic structure
  sheet.clear();
  
  // Set header row styling
  const headerRow = sheet.getRange(1, 1, 1, 1);
  headerRow
    .setValue('Engineer / Sprint')
    .setBackground('#4a86e8')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  
  // Set first column width
  sheet.setColumnWidth(1, 180);
  
  // Freeze first row and column
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  
  Logger.log('Sprint Matrix sheet created');
}

// Sprint info with dates for header display
interface SprintInfo {
  name: string;
  startDate?: string;
  endDate?: string;
}

/**
 * Format sprint dates for header display (MM/DD - MM/DD)
 */
function formatSprintDates(sprint: SprintInfo): string {
  if (!sprint.startDate || !sprint.endDate) {
    return sprint.name;
  }
  
  try {
    const start = new Date(sprint.startDate);
    const end = new Date(sprint.endDate);
    
    const formatDate = (d: Date) => {
      const month = d.getMonth() + 1;
      const day = d.getDate();
      return `${month}/${day}`;
    };
    
    return `${sprint.name}\n${formatDate(start)} - ${formatDate(end)}`;
  } catch (e) {
    return sprint.name;
  }
}

/**
 * Core logic for refreshing Sprint Matrix
 * @param showUI - Whether to show UI alerts (false when called from triggers/editor)
 * @returns Object with engineer and sprint counts, or null if failed
 */
function refreshSprintMatrixCore(showUI: boolean): { engineers: number; sprints: number } | null {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const workplanSheet = ss.getSheetByName('Workplan');
    let matrixSheet = ss.getSheetByName('Sprint Matrix');
    
    if (!workplanSheet) {
      if (showUI) {
        SpreadsheetApp.getUi().alert('Error', 'Workplan sheet not found. Please run Setup first.', SpreadsheetApp.getUi().ButtonSet.OK);
      } else {
        Logger.log('Workplan sheet not found');
      }
      return null;
    }
    
    if (!matrixSheet) {
      matrixSheet = ss.insertSheet('Sprint Matrix');
    }
    
    const lastRow = workplanSheet.getLastRow();
    if (lastRow <= 1) {
      if (showUI) {
        SpreadsheetApp.getUi().alert('Info', 'No data in Workplan sheet. Please sync from Jira first.', SpreadsheetApp.getUi().ButtonSet.OK);
      } else {
        Logger.log('No data in Workplan');
      }
      return null;
    }
    
    const data = workplanSheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).getValues();
    
    // Fetch sprints from Jira board (with date info)
    let boardSprints: SprintInfo[] = [];
    try {
      const sprints = getAvailableSprints();
      boardSprints = sprints.map(s => ({
        name: s.name,
        startDate: s.startDate,
        endDate: s.endDate
      }));
      Logger.log('Fetched sprints from board: ' + boardSprints.map(s => s.name).join(', '));
    } catch (e) {
      Logger.log('Could not fetch sprints from board: ' + e);
    }
    
    const allSprints: SprintInfo[] = [{ name: 'Backlog' }, ...boardSprints];
    
    // Extract unique engineers and build issue map
    const engineers = new Set<string>();
    const issueMap: Map<string, Array<{ summary: string; jiraKey: string; issueType: string; status: string }>> = new Map();
    
    data.forEach(row => {
      const assignee = String(row[4]).trim() || 'Unassigned';
      const sprint = String(row[6]).trim() || 'Backlog';
      const jiraKey = String(row[0]).trim();
      const summary = String(row[2]).trim();
      const issueType = String(row[1]).trim();
      const status = String(row[3]).trim() || '';
      
      if (jiraKey) {
        engineers.add(assignee);
        
        const key = `${assignee}|||${sprint}`;
        if (!issueMap.has(key)) {
          issueMap.set(key, []);
        }
        issueMap.get(key)!.push({ summary, jiraKey, issueType, status });
      }
    });
    
    // Sort engineers alphabetically (but put 'Unassigned' last)
    const sortedEngineers = Array.from(engineers).sort((a, b) => {
      if (a === 'Unassigned') return 1;
      if (b === 'Unassigned') return -1;
      return a.localeCompare(b);
    });
    
    buildMatrix(matrixSheet, sortedEngineers, allSprints, issueMap);
    
    Logger.log(`Sprint Matrix updated: ${sortedEngineers.length} engineers, ${allSprints.length} sprints`);
    
    return { engineers: sortedEngineers.length, sprints: allSprints.length };
    
  } catch (e) {
    Logger.log('Error refreshing Sprint Matrix: ' + e);
    return null;
  }
}

/**
 * Refresh the Sprint Matrix from Workplan data (with UI alerts)
 */
function refreshSprintMatrix(): void {
  const result = refreshSprintMatrixCore(true);
  if (result) {
    try {
      SpreadsheetApp.getUi().alert(
        'Success',
        `Sprint Matrix updated with ${result.engineers} engineers and ${result.sprints} sprint columns.`,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (e) {
      // UI not available - that's OK
    }
  }
}

/**
 * Build the matrix in the sheet
 * Rows = Engineers (with one row per issue)
 * Columns = Sprints
 * Each issue gets its own row under its engineer
 */
function buildMatrix(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  engineers: string[],
  sprints: SprintInfo[],
  issueMap: Map<string, Array<{ summary: string; jiraKey: string; issueType: string; status: string }>>
): void {
  // Clear existing content
  sheet.clear();
  
  // Create sprint name lookup for matching
  const sprintNames = sprints.map(s => s.name);
  
  // Collect all issues grouped by engineer
  const issuesByEngineer: Map<string, Array<{
    jiraKey: string;
    summary: string;
    issueType: string;
    status: string;
    sprint: string;
  }>> = new Map();
  
  // Initialize engineers
  engineers.forEach(eng => issuesByEngineer.set(eng, []));
  
  // Populate issues
  issueMap.forEach((issues, key) => {
    const [assignee, sprint] = key.split('|||');
    issues.forEach(issue => {
      if (!issuesByEngineer.has(assignee)) {
        issuesByEngineer.set(assignee, []);
      }
      issuesByEngineer.get(assignee)!.push({
        jiraKey: issue.jiraKey,
        summary: issue.summary,
        issueType: issue.issueType,
        status: issue.status,
        sprint: sprint
      });
    });
  });
  
  const numCols = sprints.length + 1;
  
  // Create header row with sprint names and dates
  const headerRow = ['Engineer / Sprint', ...sprints.map(s => formatSprintDates(s))];
  sheet.getRange(1, 1, 1, numCols).setValues([headerRow]);
  
  // Style header row
  const headerRange = sheet.getRange(1, 1, 1, numCols);
  headerRange
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  
  // Set header row height to accommodate 2 lines
  sheet.setRowHeight(1, 50);
  
  // Color first cell
  sheet.getRange(1, 1).setBackground('#4a86e8').setFontColor('#ffffff');
  
  // Color sprint headers with alternating colors
  sprints.forEach((_, index) => {
    const colorIndex = index % SPRINT_HEADER_COLORS.length;
    sheet.getRange(1, index + 2).setBackground(SPRINT_HEADER_COLORS[colorIndex]);
  });
  
  // Build data rows - one row per issue, grouped by engineer
  const dataRows: string[][] = [];
  const rowColors: Array<{ row: number; col: number; color: string }> = [];
  let currentRow = 2;
  
  engineers.forEach(engineer => {
    const issues = issuesByEngineer.get(engineer) || [];
    
    if (issues.length === 0) {
      // Engineer with no issues - still show them
      const row: string[] = [engineer];
      sprints.forEach(() => row.push(''));
      dataRows.push(row);
      currentRow++;
    } else {
      // One row per issue
      issues.forEach((issue, issueIndex) => {
        const row: string[] = [];
        
        // Show engineer name only on first row, empty for subsequent rows
        row.push(issueIndex === 0 ? engineer : '');
        
        // Add sprint columns - match by sprint name
        // Cell format: [KEY] Summary\n🔵 (emoji on new line)
        sprints.forEach((sprint, colIndex) => {
          if (issue.sprint === sprint.name) {
            const statusEmoji = getStatusEmoji(issue.status);
            const cellContent = `[${issue.jiraKey}] ${issue.summary}\n${statusEmoji}`;
            row.push(cellContent);
            rowColors.push({
              row: currentRow,
              col: colIndex + 2,
              color: getIssueTypeColor(issue.issueType)
            });
          } else {
            row.push('');
          }
        });
        
        dataRows.push(row);
        currentRow++;
      });
    }
  });
  
  const numRows = dataRows.length + 1;
  
  // Write data
  if (dataRows.length > 0) {
    sheet.getRange(2, 1, dataRows.length, numCols).setValues(dataRows);
    
    // Apply colors
    rowColors.forEach(({ row, col, color }) => {
      sheet.getRange(row, col).setBackground(color);
    });
    
    // Style engineer column (bold where there's a name)
    for (let i = 0; i < dataRows.length; i++) {
      if (dataRows[i][0]) {
        sheet.getRange(i + 2, 1)
          .setFontWeight('bold')
          .setBackground('#e3f2fd');
      }
    }
  }
  
  // Set column widths
  sheet.setColumnWidth(1, 180); // Engineer column
  for (let i = 2; i <= numCols; i++) {
    sheet.setColumnWidth(i, 250); // Sprint columns
  }
  
  // Set row heights (taller to accommodate 2 lines: issue + emoji)
  for (let i = 2; i <= numRows; i++) {
    sheet.setRowHeight(i, 50);
  }
  
  // Enable text wrapping
  sheet.getRange(2, 2, Math.max(1, dataRows.length), Math.max(1, sprints.length))
    .setWrap(true)
    .setVerticalAlignment('middle');
  
  // Freeze header row and engineer column
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  
  // Add borders
  sheet.getRange(1, 1, numRows, numCols)
    .setBorder(true, true, true, true, true, true, '#cccccc', SpreadsheetApp.BorderStyle.SOLID);
}

/**
 * Get color for issue type
 */
function getIssueTypeColor(issueType: string): string {
  return ISSUE_TYPE_COLORS[issueType] || ISSUE_TYPE_COLORS['default'];
}

/**
 * Silent version - no UI alerts (for triggers and editor)
 */
function refreshSprintMatrixSilent(): void {
  refreshSprintMatrixCore(false);
}

/**
 * Parse cell content format: [KEY] Summary\n🔵
 */
function parseCellContent(cellValue: string): { jiraKey: string; summary: string; emoji: string } | null {
  const keyMatch = String(cellValue).match(/\[([A-Z]+-\d+)\]/);
  if (!keyMatch) {
    return null;
  }
  
  const jiraKey = keyMatch[1];
  const lines = cellValue.split('\n');
  
  // First line has the key and summary
  const firstLine = lines[0];
  const summary = firstLine.substring(firstLine.indexOf(']') + 1).trim();
  
  // Last line should have the emoji
  const lastLine = lines[lines.length - 1].trim();
  const emoji = lastLine.match(/[⚪🔵🟡🔴🟢]/)?.[0] || '';
  
  return { jiraKey, summary, emoji };
}

/**
 * Handle edits on the Sprint Matrix sheet
 * - When a cell with a Jira key is pasted into a sprint column, move the issue to that sprint
 * - When the emoji is changed, update status in Jira
 */
function handleSprintMatrixEdit(e: GoogleAppsScript.Events.SheetsOnEdit): void {
  Logger.log('=== handleSprintMatrixEdit START ===');
  
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  
  // Only process Sprint Matrix sheet
  if (sheetName !== 'Sprint Matrix') {
    return;
  }
  
  const row = e.range.getRow();
  const col = e.range.getColumn();
  
  // Ignore header row and engineer column
  if (row === 1 || col === 1) {
    return;
  }
  
  const newValue = String(e.range.getValue() || '');
  const oldValue = String(e.oldValue || '');
  
  Logger.log(`Edit at Row ${row}, Col ${col}`);
  Logger.log(`Old value: ${oldValue.substring(0, 50)}...`);
  Logger.log(`New value: ${newValue.substring(0, 50)}...`);
  
  if (!newValue) {
    Logger.log('Empty new value, exiting');
    return;
  }
  
  // Parse new cell content
  const parsedNew = parseCellContent(newValue);
  if (!parsedNew) {
    Logger.log('Could not parse new cell content, exiting');
    return;
  }
  
  const { jiraKey, emoji: newEmoji } = parsedNew;
  Logger.log(`Jira key: ${jiraKey}, New emoji: ${newEmoji}`);
  
  // Get sprint name from header
  const headerValue = String(sheet.getRange(1, col).getValue());
  const targetSprintName = headerValue.split('\n')[0].trim();
  
  if (!targetSprintName) {
    Logger.log('No sprint name in header, exiting');
    return;
  }
  
  // Parse old cell content to get old emoji (avoids race condition)
  const parsedOld = parseCellContent(oldValue);
  const oldEmoji = parsedOld?.emoji || '';
  
  // Get current sprint from Workplan (needed for sprint change detection)
  const currentSprintName = getIssueCurrentSprint(jiraKey);
  
  Logger.log(`Current sprint: ${currentSprintName}, Target sprint: ${targetSprintName}`);
  Logger.log(`Old emoji: ${oldEmoji}, New emoji: ${newEmoji}`);
  
  let sprintChanged = false;
  let statusChanged = false;
  
  // Check if sprint changed (issue moved to different column)
  if (currentSprintName !== targetSprintName) {
    Logger.log(`Sprint change detected: ${currentSprintName} -> ${targetSprintName}`);
    sprintChanged = true;
    
    try {
      let success: boolean;
      if (targetSprintName === 'Backlog') {
        success = moveIssueToBacklog(jiraKey);
      } else {
        const sprint = getSprintByName(targetSprintName);
        if (!sprint) {
          Logger.log(`Sprint "${targetSprintName}" not found in Jira`);
          logSprintMatrixChange(jiraKey, currentSprintName, targetSprintName, false, 'Sprint not found');
          return;
        }
        Logger.log(`Found sprint: ${JSON.stringify(sprint)}`);
        success = moveIssueToSprint(jiraKey, sprint.id);
      }
      
      Logger.log(`Sprint move result: ${success}`);
      logSprintMatrixChange(jiraKey, currentSprintName, targetSprintName, success);
    } catch (err) {
      Logger.log(`Error moving sprint: ${err}`);
      logSprintMatrixChange(jiraKey, currentSprintName, targetSprintName, false, String(err));
    }
  }
  
  // Check if emoji actually changed (avoids false positives from same-emoji statuses)
  if (newEmoji && oldEmoji && newEmoji !== oldEmoji) {
    const oldStatus = getStatusFromEmoji(oldEmoji) || 'Unknown';
    const newStatus = getStatusFromEmoji(newEmoji);
    
    if (newStatus) {
      Logger.log(`Status change detected via emoji: ${oldEmoji}(${oldStatus}) -> ${newEmoji}(${newStatus})`);
      statusChanged = true;
      
      try {
        const transitionId = findTransitionToStatus(jiraKey, newStatus);
        if (transitionId) {
          const success = transitionIssue(jiraKey, transitionId);
          Logger.log(`Status transition result: ${success}`);
          logSprintMatrixStatusChange(jiraKey, oldStatus, newStatus, success);
        } else {
          Logger.log(`No valid transition found to "${newStatus}"`);
          logSprintMatrixStatusChange(jiraKey, oldStatus, newStatus, false, `No transition available to "${newStatus}"`);
        }
      } catch (err) {
        Logger.log(`Error transitioning status: ${err}`);
        logSprintMatrixStatusChange(jiraKey, oldStatus, newStatus, false, String(err));
      }
    }
  }
  
  if (!sprintChanged && !statusChanged) {
    Logger.log('No changes detected');
  }
  
  Logger.log('=== handleSprintMatrixEdit END ===');
}

/**
 * Get an issue's current sprint from the Workplan sheet
 */
function getIssueCurrentSprint(jiraKey: string): string {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const workplanSheet = ss.getSheetByName('Workplan');
  
  if (!workplanSheet) {
    return 'Unknown';
  }
  
  const lastRow = workplanSheet.getLastRow();
  if (lastRow <= 1) {
    return 'Unknown';
  }
  
  // Get Jira Key (col 1) and Current Sprint (col 7)
  const data = workplanSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  
  for (const row of data) {
    if (String(row[0]).trim() === jiraKey) {
      return String(row[6]).trim() || 'Backlog';
    }
  }
  
  return 'Unknown';
}

/**
 * Log a Sprint Matrix sprint change to the Change_Log sheet
 */
function logSprintMatrixChange(jiraKey: string, oldSprint: string, newSprint: string, success: boolean, errorMsg: string = ''): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const changeLogSheet = ss.getSheetByName('Change_Log');
  
  if (!changeLogSheet) {
    Logger.log('Change_Log sheet not found, skipping log');
    return;
  }
  
  const currentUser = Session.getActiveUser().getEmail() || 'Unknown';
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  
  const row = [
    timestamp,
    jiraKey,
    'Sprint',
    oldSprint,
    newSprint,
    currentUser,
    'Sprint Matrix',
    success ? 'OK' : 'ERROR',
    success ? '' : (errorMsg || 'Failed to move issue in Jira')
  ];
  
  changeLogSheet.appendRow(row);
  Logger.log(`Logged sprint change: ${jiraKey} ${oldSprint} -> ${newSprint}`);
}

/**
 * Log a Sprint Matrix status change to the Change_Log sheet
 */
function logSprintMatrixStatusChange(jiraKey: string, oldStatus: string, newStatus: string, success: boolean, errorMsg: string = ''): void {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const changeLogSheet = ss.getSheetByName('Change_Log');
  
  if (!changeLogSheet) {
    Logger.log('Change_Log sheet not found, skipping log');
    return;
  }
  
  const currentUser = Session.getActiveUser().getEmail() || 'Unknown';
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  
  const row = [
    timestamp,
    jiraKey,
    'Status',
    oldStatus,
    newStatus,
    currentUser,
    'Sprint Matrix',
    success ? 'OK' : 'ERROR',
    success ? '' : (errorMsg || 'Failed to transition issue in Jira')
  ];
  
  changeLogSheet.appendRow(row);
  Logger.log(`Logged status change: ${jiraKey} ${oldStatus} -> ${newStatus}`);
}

/**
 * Extended onEdit handler that includes Sprint Matrix
 * Call this from the main onEdit function
 */
function onEditSprintMatrix(e: GoogleAppsScript.Events.SheetsOnEdit): void {
  handleSprintMatrixEdit(e);
}
