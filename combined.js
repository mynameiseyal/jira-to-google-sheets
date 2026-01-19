"use strict";
/**
 * Apply Changes - Sheet → Jira
 * Processes decisions and updates Jira accordingly
 */
/**
 * Apply all pending changes to Jira
 */
function applyChanges() {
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
        const confirm = ui.alert('Confirm Apply Changes', `Found ${pendingRows.length} rows with pending changes. Apply to Jira?`, ui.ButtonSet.YES_NO);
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
            }
            else if (result === 'failed') {
                results.failed++;
            }
            else {
                results.skipped++;
            }
        }
        // Show results
        ui.alert('Apply Changes Complete', `Results:\n- Success: ${results.success}\n- Failed: ${results.failed}\n- Skipped: ${results.skipped}`, ui.ButtonSet.OK);
        // Trigger a sync to refresh data
        syncFromJiraSilent();
    }
    catch (e) {
        Logger.log('Apply changes error: ' + e);
        ui.alert('Error', 'Error applying changes: ' + e, ui.ButtonSet.OK);
    }
}
/**
 * Process a single row change
 */
function processRowChange(row, workplanSheet, changeLogSheet, currentUser) {
    const { rowIndex, data } = row;
    const decision = data.decision;
    const requestedStatus = data.requestedStatus;
    let hasChanges = false;
    let allSuccess = true;
    const errors = [];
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
        }
        else {
            updateRowCell(workplanSheet, rowIndex, 'Last Apply Result', 'ERROR: ' + errors.join('; '));
            return 'failed';
        }
    }
    catch (e) {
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
function processDecision(data, changeLogSheet, currentUser) {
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
function processMoveDecision(data, changeLogSheet, currentUser) {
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
        let success;
        if (targetSprintName === 'Backlog') {
            // Move to backlog
            success = moveIssueToBacklog(jiraKey);
        }
        else {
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
        }
        else {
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
    }
    catch (e) {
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
function processDropDecision(data, changeLogSheet, currentUser) {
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
        }
        else {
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
    }
    catch (e) {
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
function processStatusChange(data, changeLogSheet, currentUser) {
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
        }
        else {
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
    }
    catch (e) {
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
function processDateChanges(data, changeLogSheet, currentUser) {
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
function logChange(sheet, entry) {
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
"use strict";
/**
 * Configuration management using Script Properties
 */
const CONFIG_DEFAULTS = {
    JIRA_BASE_URL: 'https://your-domain.atlassian.net',
    JIRA_EMAIL: '',
    JIRA_API_TOKEN: '', // Must be set via Script Properties
    JQL_QUERY: 'project = YOUR_PROJECT AND issuetype in (Epic, Story, Task)',
    BOARD_ID: '85',
    JIRA_SPRINT_FIELD_ID: '', // Auto-detected
    JIRA_STORY_POINTS_FIELD_ID: '', // Auto-detected
    MEETING_MODE: 'FALSE',
    ALLOWED_EDITORS: '',
    STATUS_TRANSITIONS_ENABLED: 'TRUE',
    SYNC_INTERVAL_MINUTES: '30'
};
/**
 * Get a config value from Script Properties or Config sheet
 */
function getConfig(key) {
    // First try Script Properties (for secrets)
    const props = PropertiesService.getScriptProperties();
    const propValue = props.getProperty(key);
    if (propValue) {
        return propValue;
    }
    // Then try Config sheet
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configSheet = ss.getSheetByName('Config');
    if (configSheet) {
        const data = configSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === key) {
                return String(data[i][1] || '');
            }
        }
    }
    // Fall back to defaults
    return CONFIG_DEFAULTS[key] || '';
}
/**
 * Set a config value in Script Properties
 */
function setConfig(key, value) {
    const props = PropertiesService.getScriptProperties();
    props.setProperty(key, value);
}
/**
 * Check if meeting mode is enabled
 */
function isMeetingMode() {
    return getConfig('MEETING_MODE').toUpperCase() === 'TRUE';
}
/**
 * Toggle meeting mode
 */
function toggleMeetingMode() {
    const current = isMeetingMode();
    const newValue = current ? 'FALSE' : 'TRUE';
    // Update Config sheet
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configSheet = ss.getSheetByName('Config');
    if (configSheet) {
        const data = configSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === 'MEETING_MODE') {
                configSheet.getRange(i + 1, 2).setValue(newValue);
                break;
            }
        }
    }
    return !current;
}
/**
 * Get allowed editors as array
 */
function getAllowedEditors() {
    const editors = getConfig('ALLOWED_EDITORS');
    return editors.split(',').map(e => e.trim().toLowerCase());
}
/**
 * Check if current user is allowed to edit
 */
function isAllowedEditor() {
    const currentUser = Session.getActiveUser().getEmail().toLowerCase();
    const allowed = getAllowedEditors();
    return allowed.includes(currentUser);
}
/**
 * Get Jira auth header
 */
function getJiraAuthHeader() {
    const email = getConfig('JIRA_EMAIL');
    const token = getConfig('JIRA_API_TOKEN');
    if (!token) {
        throw new Error('JIRA_API_TOKEN not configured. Please set it in Script Properties.');
    }
    return Utilities.base64Encode(`${email}:${token}`);
}
"use strict";
/**
 * Jira REST API Client
 * Handles authentication and all Jira API calls
 */
/**
 * Make an authenticated request to Jira API
 */
function jiraRequest(endpoint, method = 'get', payload) {
    const baseUrl = getConfig('JIRA_BASE_URL');
    const url = `${baseUrl}${endpoint}`;
    const options = {
        method: method,
        headers: {
            'Authorization': `Basic ${getJiraAuthHeader()}`,
            'Content-Type': 'application/json',
            'Accept': 'application/json'
        },
        muteHttpExceptions: true
    };
    if (payload) {
        options.payload = JSON.stringify(payload);
    }
    return UrlFetchApp.fetch(url, options);
}
/**
 * Parse Jira API response
 */
function parseJiraResponse(response) {
    const code = response.getResponseCode();
    const content = response.getContentText();
    if (code >= 400) {
        throw new Error(`Jira API error (${code}): ${content}`);
    }
    if (!content) {
        return {};
    }
    return JSON.parse(content);
}
/**
 * Search issues using JQL (GET to v3 search/jql with query params)
 */
function searchIssues(jql, startAt = 0, maxResults = 100) {
    // Include sprint and story points custom fields
    const sprintFieldId = getConfig('JIRA_SPRINT_FIELD_ID') || 'customfield_10020';
    const storyPointsFieldId = getConfig('JIRA_STORY_POINTS_FIELD_ID') || 'customfield_10016';
    const fields = `key,summary,issuetype,status,assignee,${sprintFieldId},${storyPointsFieldId}`;
    const endpoint = `/rest/api/3/search/jql?jql=${encodeURIComponent(jql)}&startAt=${startAt}&maxResults=${maxResults}&fields=${fields}`;
    const response = jiraRequest(endpoint, 'get');
    return parseJiraResponse(response);
}
/**
 * Get all issues matching JQL (handles pagination)
 * Limited to 500 issues max to prevent timeout
 */
function getAllIssues() {
    const jql = getConfig('JQL_QUERY');
    const allIssues = [];
    const seenKeys = new Set();
    let startAt = 0;
    const maxResults = 100;
    const maxTotal = 500; // Limit to prevent timeout
    do {
        const response = searchIssues(jql, startAt, maxResults);
        // Check if we got any issues
        if (!response.issues || response.issues.length === 0) {
            Logger.log('No more issues returned, stopping pagination');
            break;
        }
        // Deduplicate - only add issues we haven't seen
        let newIssuesCount = 0;
        for (const issue of response.issues) {
            if (issue.key && !seenKeys.has(issue.key)) {
                seenKeys.add(issue.key);
                allIssues.push(issue);
                newIssuesCount++;
            }
        }
        Logger.log(`Fetched ${response.issues.length} issues, ${newIssuesCount} new (total: ${allIssues.length}/${response.total})`);
        // If we got no new issues, the API is returning duplicates - stop
        if (newIssuesCount === 0) {
            Logger.log('API returning duplicates, stopping pagination');
            break;
        }
        startAt += response.issues.length;
        // Stop if we've reached the total or hit our limit
        if (startAt >= response.total || allIssues.length >= maxTotal) {
            break;
        }
    } while (true);
    Logger.log(`Total unique issues fetched: ${allIssues.length}`);
    return allIssues;
}
/**
 * Get sprints for a board
 */
function getBoardSprints(boardId, state) {
    const allSprints = [];
    let startAt = 0;
    const maxResults = 50;
    do {
        let endpoint = `/rest/agile/1.0/board/${boardId}/sprint?startAt=${startAt}&maxResults=${maxResults}`;
        if (state) {
            endpoint += `&state=${state}`;
        }
        const response = jiraRequest(endpoint);
        const data = parseJiraResponse(response);
        allSprints.push(...data.values);
        if (data.isLast) {
            break;
        }
        startAt += data.values.length;
    } while (true);
    return allSprints;
}
/**
 * Get active and future sprints for dropdown
 */
function getAvailableSprints() {
    const boardId = parseInt(getConfig('BOARD_ID'), 10);
    const active = getBoardSprints(boardId, 'active');
    const future = getBoardSprints(boardId, 'future');
    return [...active, ...future];
}
/**
 * Get sprint names for dropdown (including Backlog)
 */
function getSprintDropdownValues() {
    const sprints = getAvailableSprints();
    const names = sprints.map(s => s.name);
    return ['Backlog', ...names];
}
/**
 * Get available transitions for an issue
 */
function getIssueTransitions(issueKey) {
    const endpoint = `/rest/api/3/issue/${issueKey}/transitions`;
    const response = jiraRequest(endpoint);
    const data = parseJiraResponse(response);
    return data.transitions || [];
}
/**
 * Execute a transition on an issue
 */
function transitionIssue(issueKey, transitionId) {
    const endpoint = `/rest/api/3/issue/${issueKey}/transitions`;
    const payload = { transition: { id: transitionId } };
    const response = jiraRequest(endpoint, 'post', payload);
    return response.getResponseCode() === 204;
}
/**
 * Find transition ID for a target status
 */
function findTransitionToStatus(issueKey, targetStatus) {
    const transitions = getIssueTransitions(issueKey);
    const match = transitions.find(t => t.to.name.toLowerCase() === targetStatus.toLowerCase() ||
        t.name.toLowerCase() === targetStatus.toLowerCase());
    return match ? match.id : null;
}
/**
 * Move issue to a sprint
 */
function moveIssueToSprint(issueKey, sprintId) {
    const endpoint = `/rest/agile/1.0/sprint/${sprintId}/issue`;
    const payload = { issues: [issueKey] };
    const response = jiraRequest(endpoint, 'post', payload);
    return response.getResponseCode() === 204;
}
/**
 * Remove issue from sprint (move to backlog)
 */
function moveIssueToBacklog(issueKey) {
    const boardId = parseInt(getConfig('BOARD_ID'), 10);
    const endpoint = `/rest/agile/1.0/backlog/issue`;
    const payload = { issues: [issueKey] };
    const response = jiraRequest(endpoint, 'post', payload);
    return response.getResponseCode() === 204;
}
/**
 * Update issue dates (Start Date and End Date)
 */
function updateIssueDates(issueKey, startDate, endDate) {
    const fields = {};
    // Standard Jira fields for dates
    if (startDate !== undefined) {
        fields['customfield_10015'] = startDate || null; // Start date - may need adjustment
    }
    if (endDate !== undefined) {
        fields['duedate'] = endDate || null; // Due date is standard field
    }
    if (Object.keys(fields).length === 0) {
        return true;
    }
    const endpoint = `/rest/api/3/issue/${issueKey}`;
    const payload = { fields };
    const response = jiraRequest(endpoint, 'put', payload);
    return response.getResponseCode() === 204;
}
/**
 * Get sprint by name
 */
function getSprintByName(sprintName) {
    const sprints = getAvailableSprints();
    return sprints.find(s => s.name === sprintName) || null;
}
/**
 * Auto-detect Sprint custom field ID
 */
function detectSprintFieldId() {
    // Try to get field info from Jira
    const endpoint = '/rest/api/3/field';
    const response = jiraRequest(endpoint);
    const fields = parseJiraResponse(response);
    const sprintField = fields.find(f => f.name.toLowerCase() === 'sprint');
    if (sprintField) {
        return sprintField.id;
    }
    // Common default
    return 'customfield_10020';
}
/**
 * Auto-detect Story Points custom field ID
 */
function detectStoryPointsFieldId() {
    const endpoint = '/rest/api/3/field';
    const response = jiraRequest(endpoint);
    const fields = parseJiraResponse(response);
    const spField = fields.find(f => f.name.toLowerCase() === 'story points' ||
        f.name.toLowerCase() === 'story point estimate');
    if (spField) {
        return spField.id;
    }
    // Common default
    return 'customfield_10016';
}
/**
 * Extract sprint name from issue
 */
function extractSprintName(issue) {
    if (!issue.fields)
        return '';
    let sprintFieldId = getConfig('JIRA_SPRINT_FIELD_ID');
    if (!sprintFieldId) {
        sprintFieldId = detectSprintFieldId();
        setConfig('JIRA_SPRINT_FIELD_ID', sprintFieldId);
    }
    const sprintData = issue.fields[sprintFieldId];
    if (!sprintData)
        return '';
    // Sprint field can be an array of sprint objects
    if (Array.isArray(sprintData) && sprintData.length > 0) {
        // Get the most recent active/future sprint
        const activeSprint = sprintData.find((s) => s.state === 'active');
        if (activeSprint)
            return String(activeSprint.name || '');
        const futureSprint = sprintData.find((s) => s.state === 'future');
        if (futureSprint)
            return String(futureSprint.name || '');
        // Return first sprint name if no active/future
        return String(sprintData[0].name || '');
    }
    return '';
}
/**
 * Extract story points from issue
 */
function extractStoryPoints(issue) {
    if (!issue.fields)
        return '';
    let spFieldId = getConfig('JIRA_STORY_POINTS_FIELD_ID');
    if (!spFieldId) {
        spFieldId = detectStoryPointsFieldId();
        setConfig('JIRA_STORY_POINTS_FIELD_ID', spFieldId);
    }
    const points = issue.fields[spFieldId];
    if (points === null || points === undefined)
        return '';
    return typeof points === 'number' ? points : '';
}
/**
 * Test Jira connection
 */
function testJiraConnection() {
    try {
        const endpoint = '/rest/api/3/myself';
        const response = jiraRequest(endpoint);
        return response.getResponseCode() === 200;
    }
    catch (e) {
        Logger.log('Jira connection test failed: ' + e);
        return false;
    }
}
"use strict";
/**
 * Jira Workplan Sync - Main Entry Point
 * Custom menu, triggers, and orchestration
 */
/**
 * onOpen trigger - creates custom menu
 */
function onOpen() {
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
function showMeetingModeStatus() {
    const ui = SpreadsheetApp.getUi();
    const meetingMode = isMeetingMode();
    if (meetingMode) {
        ui.alert('Meeting Mode: ON', 'The spreadsheet is in Meeting Mode.\n\n' +
            '• Editable columns: Target Sprint, Readiness, Decision, Requested Status, Meeting Note, Start Date, End Date\n' +
            '• Other columns are protected\n\n' +
            'Use "Apply Changes to Jira" when ready to push decisions.', ui.ButtonSet.OK);
    }
    else {
        ui.alert('Meeting Mode: OFF', 'The spreadsheet is in View-Only mode.\n\n' +
            '• All columns are protected\n' +
            '• Enter Meeting Mode to make changes\n\n' +
            'Use "Enter Meeting Mode" from the Workplan menu.', ui.ButtonSet.OK);
    }
}
/**
 * Toggle meeting mode with UI feedback
 */
function toggleMeetingModeUI() {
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
        ui.alert('Meeting Mode Enabled', 'You can now edit:\n' +
            '• Target Sprint\n' +
            '• Readiness\n' +
            '• Decision\n' +
            '• Requested Status\n' +
            '• Meeting Note\n' +
            '• Start Date\n' +
            '• End Date\n\n' +
            'Remember to use "Apply Changes to Jira" when done!', ui.ButtonSet.OK);
    }
    else {
        ui.alert('Meeting Mode Disabled', 'The spreadsheet is now in view-only mode.\n' +
            'All editable columns are locked.', ui.ButtonSet.OK);
    }
}
/**
 * Test Jira connection with UI feedback
 */
function testJiraConnectionUI() {
    const ui = SpreadsheetApp.getUi();
    try {
        const connected = testJiraConnection();
        if (connected) {
            // Also try to fetch some data
            const sprints = getAvailableSprints();
            const issues = getAllIssues();
            ui.alert('Connection Successful', '✅ Successfully connected to Jira!\n\n' +
                `Found ${sprints.length} active/future sprints\n` +
                `Found ${issues.length} issues matching JQL query`, ui.ButtonSet.OK);
        }
        else {
            ui.alert('Connection Failed', '❌ Could not connect to Jira.\n\n' +
                'Please check:\n' +
                '1. JIRA_API_TOKEN is set in Script Properties\n' +
                '2. Email and URL are correct in Config tab\n' +
                '3. The API token has proper permissions', ui.ButtonSet.OK);
        }
    }
    catch (e) {
        ui.alert('Connection Error', 'Error testing connection: ' + e, ui.ButtonSet.OK);
    }
}
/**
 * Setup auto-sync trigger
 */
function setupAutoSyncTrigger() {
    const ui = SpreadsheetApp.getUi();
    // Remove existing triggers first
    removeAutoSyncTrigger();
    const intervalMinutes = parseInt(getConfig('SYNC_INTERVAL_MINUTES'), 10) || 30;
    ScriptApp.newTrigger('syncFromJiraSilent')
        .timeBased()
        .everyMinutes(intervalMinutes)
        .create();
    ui.alert('Trigger Created', `Auto-sync will run every ${intervalMinutes} minutes.`, ui.ButtonSet.OK);
}
/**
 * Remove auto-sync trigger
 */
function removeAutoSyncTrigger() {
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
function removeAutoSyncTriggerUI() {
    const ui = SpreadsheetApp.getUi();
    const confirm = ui.alert('Remove Auto-Sync', 'Are you sure you want to remove the auto-sync trigger?', ui.ButtonSet.YES_NO);
    if (confirm === ui.Button.YES) {
        removeAutoSyncTrigger();
        ui.alert('Trigger Removed', 'Auto-sync trigger has been removed.', ui.ButtonSet.OK);
    }
}
/**
 * Simple onEdit trigger - limited permissions, no external calls
 * This runs automatically but cannot call Jira APIs
 */
function onEdit(e) {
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
function onEditInstalled(e) {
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
function installTriggers() {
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
function quickSetup() {
    setupSpreadsheet();
    applyDropdownValidations();
    applyProtections();
    installTriggers();
    const ui = SpreadsheetApp.getUi();
    ui.alert('Quick Setup Complete', 'The Workplan system has been set up!\n\n' +
        'Next steps:\n' +
        '1. Set JIRA_API_TOKEN in Script Properties (File > Project Properties > Script Properties)\n' +
        '2. Use "Test Jira Connection" to verify\n' +
        '3. Use "Sync Now" to fetch issues\n' +
        '4. Set up auto-sync if desired', ui.ButtonSet.OK);
}
/**
 * Set the Jira API token in Script Properties
 * This function can be run from the script editor
 */
function setJiraToken(token) {
    if (!token) {
        throw new Error('Token is required');
    }
    PropertiesService.getScriptProperties().setProperty('JIRA_API_TOKEN', token);
    Logger.log('Jira API token has been set in Script Properties');
}
/**
 * Utility to clear all decisions (useful for testing)
 */
function clearAllDecisions() {
    const ui = SpreadsheetApp.getUi();
    const confirm = ui.alert('Clear All Decisions', 'This will clear all Decision and Requested Status values. Continue?', ui.ButtonSet.YES_NO);
    if (confirm !== ui.Button.YES) {
        return;
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Workplan');
    if (!sheet)
        return;
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1)
        return;
    // Clear Decision column (10) and Requested Status column (11)
    sheet.getRange(2, 10, lastRow - 1, 1).setValue('');
    sheet.getRange(2, 11, lastRow - 1, 1).setValue('');
    ui.alert('Done', 'All decisions have been cleared.', ui.ButtonSet.OK);
}
/**
 * Quick test - fetch 1 issue and write directly to sheet
 * Run this from the editor - check Execution Log for results
 */
function testOneIssue() {
    var _a, _b, _c, _d, _e, _f, _g;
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
            ((_b = (_a = issue.fields) === null || _a === void 0 ? void 0 : _a.issuetype) === null || _b === void 0 ? void 0 : _b.name) || 'NO TYPE',
            ((_c = issue.fields) === null || _c === void 0 ? void 0 : _c.summary) || 'NO SUMMARY',
            ((_e = (_d = issue.fields) === null || _d === void 0 ? void 0 : _d.status) === null || _e === void 0 ? void 0 : _e.name) || '',
            ((_g = (_f = issue.fields) === null || _f === void 0 ? void 0 : _f.assignee) === null || _g === void 0 ? void 0 : _g.displayName) || '',
            '', '', '', '', '', '', '', '', '', '', ''
        ];
        sheet.getRange(2, 1, 1, 16).setValues([row]);
        Logger.log('SUCCESS: Wrote row to sheet');
    }
    else {
        Logger.log('No issues found in response');
    }
}
/**
 * FORCE update BOARD_ID to QATST board (85)
 */
function forceUpdateBoardId() {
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
function listAllBoards() {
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
        data.values.forEach((board) => {
            Logger.log(`ID: ${board.id} | Name: ${board.name} | Type: ${board.type}`);
        });
        Logger.log('==================');
        Logger.log('Find your board above and update BOARD_ID in Config tab');
    }
    else {
        Logger.log('Could not fetch boards: ' + response.getContentText());
    }
}
/**
 * FORCE update JQL query - run this from editor!
 */
function forceUpdateJQL() {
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
    }
    else {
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
function debugSprintData() {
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
function debugWorkplanStats() {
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
function getWorkplanStats() {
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
        byStatus: {},
        byDecision: {},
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
"use strict";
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
function getConfigRows() {
    const currentUserEmail = Session.getActiveUser().getEmail() || '';
    return [
        ['JIRA_BASE_URL', 'https://your-domain.atlassian.net'],
        ['JIRA_EMAIL', currentUserEmail],
        ['JIRA_API_TOKEN', ''], // Must be set manually or via Script Properties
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
function setupSpreadsheet() {
    const ui = SpreadsheetApp.getUi();
    // Confirm destructive action
    const response = ui.alert('⚠️ Warning', 'This will reset Workplan, Change_Log, and Config sheets.\n\nExisting data will be LOST.\n\nContinue?', ui.ButtonSet.YES_NO);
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
    }
    catch (e) {
        Logger.log('Setup failed: ' + e);
        ui.alert('❌ Setup Failed', 'Error during setup: ' + e, ui.ButtonSet.OK);
    }
}
/**
 * Get or create a sheet by name
 */
function getOrCreateSheet(ss, name) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
        sheet = ss.insertSheet(name);
    }
    return sheet;
}
/**
 * Setup Workplan sheet with headers and formatting
 */
function setupWorkplanSheet(sheet) {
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
function setupChangeLogSheet(sheet) {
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
    sheet.setColumnWidth(8, 80); // Result
    sheet.setColumnWidth(9, 250); // Error Message
    // Freeze header row
    sheet.setFrozenRows(1);
}
/**
 * Setup Config sheet
 */
function setupConfigSheet(sheet) {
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
function applyDropdownValidations() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Workplan');
    if (!sheet)
        return;
    const lastRow = Math.max(sheet.getLastRow(), 100);
    const numDataRows = lastRow - 1;
    if (numDataRows < 1)
        return;
    // Get column indices dynamically
    const targetSprintCol = getColumnIndex('Target Sprint');
    const readinessCol = getColumnIndex('Readiness');
    const decisionCol = getColumnIndex('Decision');
    const requestedStatusCol = getColumnIndex('Requested Status');
    const startDateCol = getColumnIndex('Start Date');
    const endDateCol = getColumnIndex('End Date');
    // Target Sprint dropdown - get sprint names from Jira
    let sprintNames;
    try {
        sprintNames = getSprintDropdownValues();
    }
    catch (e) {
        // If Jira not connected, use empty list (user can refresh later)
        sprintNames = ['Backlog'];
        Logger.log('Could not fetch sprints from Jira: ' + e);
    }
    if (targetSprintCol > 0) {
        const sprintValidation = SpreadsheetApp.newDataValidation()
            .requireValueInList(sprintNames, true)
            .setAllowInvalid(true) // Allow existing values that may not be in list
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
function applyProtections() {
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
        }
        catch (e) {
            Logger.log('Could not add editors to Config protection: ' + e);
        }
    }
}
/**
 * Protect Sprint Matrix sheet based on meeting mode
 */
function protectSprintMatrixSheet(sheet, meetingMode, _allowedEditors) {
    if (!meetingMode) {
        // Full sheet protection when not in meeting mode
        const protection = sheet.protect();
        protection.setDescription('Sprint Matrix - Meeting Mode OFF (read-only)');
        protection.setWarningOnly(false);
        clearProtectionEditors(protection);
        Logger.log('Sprint Matrix protected - Meeting Mode OFF');
    }
    else {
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
function removeSheetProtections(sheet) {
    const sheetProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    sheetProtections.forEach(p => p.remove());
    const rangeProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    rangeProtections.forEach(p => p.remove());
}
/**
 * Clear all editors from a protection and disable domain edit
 */
function clearProtectionEditors(protection) {
    const editors = protection.getEditors();
    protection.removeEditors(editors);
    if (protection.canDomainEdit()) {
        protection.setDomainEdit(false);
    }
}
/**
 * Protect Workplan sheet based on meeting mode
 */
function protectWorkplanSheet(sheet, meetingMode, _allowedEditors) {
    const lastRow = Math.max(sheet.getLastRow(), 100);
    if (!meetingMode) {
        // Full sheet protection when not in meeting mode
        const protection = sheet.protect();
        protection.setDescription('Workplan - Meeting Mode OFF (read-only)');
        protection.setWarningOnly(false);
        clearProtectionEditors(protection);
        Logger.log('Workplan protected - Meeting Mode OFF');
    }
    else {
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
function refreshSprintDropdowns() {
    try {
        const sprintNames = getSprintDropdownValues();
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName('Workplan');
        if (!sheet)
            return;
        const targetSprintCol = getColumnIndex('Target Sprint');
        if (targetSprintCol < 1) {
            Logger.log('Target Sprint column not found');
            return;
        }
        const lastRow = Math.max(sheet.getLastRow(), 100);
        const sprintValidation = SpreadsheetApp.newDataValidation()
            .requireValueInList(sprintNames, true)
            .setAllowInvalid(true) // Allow existing values that may not be in list
            .build();
        sheet.getRange(2, targetSprintCol, lastRow - 1, 1).setDataValidation(sprintValidation);
        Logger.log('Sprint dropdowns refreshed with: ' + sprintNames.join(', '));
    }
    catch (e) {
        Logger.log('Error refreshing sprint dropdowns: ' + e);
    }
}
/**
 * Get column index by name (1-based)
 * Returns -1 if column not found
 */
function getColumnIndex(columnName) {
    const index = WORKPLAN_COLUMNS.findIndex(c => c.name === columnName);
    return index >= 0 ? index + 1 : -1;
}
/**
 * Setup Readme sheet with documentation
 */
function setupReadmeSheet(sheet) {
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
    const issueColors = [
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
"use strict";
/**
 * Sprint Matrix View
 * Creates a time-based matrix view: Engineers (rows) × Sprints (columns)
 */
// Color palette for issue types
const ISSUE_TYPE_COLORS = {
    'Epic': '#e1bee7', // Light purple
    'Story': '#bbdefb', // Light blue
    'Task': '#c8e6c9', // Light green
    'Bug': '#ffcdd2', // Light red
    'Sub-task': '#fff9c4', // Light yellow
    'default': '#f5f5f5' // Light gray
};
// Status to emoji mapping
const STATUS_EMOJI = {
    'Open': '⚪',
    'To Do': '⚪',
    'In Progress': '🔵',
    'On Hold': '🟡',
    'Blocked': '🔴',
    'Done': '🟢',
    'default': '⚪'
};
// Emoji to status mapping (reverse lookup)
const EMOJI_STATUS = {
    '⚪': 'Open',
    '🔵': 'In Progress',
    '🟡': 'On Hold',
    '🔴': 'Blocked',
    '🟢': 'Done'
};
/**
 * Get emoji for a status
 */
function getStatusEmoji(status) {
    return STATUS_EMOJI[status] || STATUS_EMOJI['default'];
}
/**
 * Get status from emoji
 */
function getStatusFromEmoji(emoji) {
    return EMOJI_STATUS[emoji] || null;
}
// Sprint header colors (alternating for distinction)
const SPRINT_HEADER_COLORS = [
    '#a5d6a7', // Green
    '#e0e0e0', // Gray
    '#ffcc80', // Orange
    '#e0e0e0', // Gray
    '#80deea', // Cyan
    '#e0e0e0' // Gray
];
/**
 * Setup the Sprint Matrix sheet
 */
function setupSprintMatrixSheet() {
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
/**
 * Format sprint dates for header display (MM/DD - MM/DD)
 */
function formatSprintDates(sprint) {
    if (!sprint.startDate || !sprint.endDate) {
        return sprint.name;
    }
    try {
        const start = new Date(sprint.startDate);
        const end = new Date(sprint.endDate);
        const formatDate = (d) => {
            const month = d.getMonth() + 1;
            const day = d.getDate();
            return `${month}/${day}`;
        };
        return `${sprint.name}\n${formatDate(start)} - ${formatDate(end)}`;
    }
    catch (e) {
        return sprint.name;
    }
}
/**
 * Core logic for refreshing Sprint Matrix
 * @param showUI - Whether to show UI alerts (false when called from triggers/editor)
 * @returns Object with engineer and sprint counts, or null if failed
 */
function refreshSprintMatrixCore(showUI) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const workplanSheet = ss.getSheetByName('Workplan');
        let matrixSheet = ss.getSheetByName('Sprint Matrix');
        if (!workplanSheet) {
            if (showUI) {
                SpreadsheetApp.getUi().alert('Error', 'Workplan sheet not found. Please run Setup first.', SpreadsheetApp.getUi().ButtonSet.OK);
            }
            else {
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
            }
            else {
                Logger.log('No data in Workplan');
            }
            return null;
        }
        const data = workplanSheet.getRange(2, 1, lastRow - 1, WORKPLAN_COLUMNS.length).getValues();
        // Fetch sprints from Jira board (with date info)
        let boardSprints = [];
        try {
            const sprints = getAvailableSprints();
            boardSprints = sprints.map(s => ({
                name: s.name,
                startDate: s.startDate,
                endDate: s.endDate
            }));
            Logger.log('Fetched sprints from board: ' + boardSprints.map(s => s.name).join(', '));
        }
        catch (e) {
            Logger.log('Could not fetch sprints from board: ' + e);
        }
        const allSprints = [{ name: 'Backlog' }, ...boardSprints];
        // Extract unique engineers and build issue map
        const engineers = new Set();
        const issueMap = new Map();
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
                issueMap.get(key).push({ summary, jiraKey, issueType, status });
            }
        });
        // Sort engineers alphabetically (but put 'Unassigned' last)
        const sortedEngineers = Array.from(engineers).sort((a, b) => {
            if (a === 'Unassigned')
                return 1;
            if (b === 'Unassigned')
                return -1;
            return a.localeCompare(b);
        });
        buildMatrix(matrixSheet, sortedEngineers, allSprints, issueMap);
        Logger.log(`Sprint Matrix updated: ${sortedEngineers.length} engineers, ${allSprints.length} sprints`);
        return { engineers: sortedEngineers.length, sprints: allSprints.length };
    }
    catch (e) {
        Logger.log('Error refreshing Sprint Matrix: ' + e);
        return null;
    }
}
/**
 * Refresh the Sprint Matrix from Workplan data (with UI alerts)
 */
function refreshSprintMatrix() {
    const result = refreshSprintMatrixCore(true);
    if (result) {
        try {
            SpreadsheetApp.getUi().alert('Success', `Sprint Matrix updated with ${result.engineers} engineers and ${result.sprints} sprint columns.`, SpreadsheetApp.getUi().ButtonSet.OK);
        }
        catch (e) {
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
function buildMatrix(sheet, engineers, sprints, issueMap) {
    // Clear existing content
    sheet.clear();
    // Create sprint name lookup for matching
    const sprintNames = sprints.map(s => s.name);
    // Collect all issues grouped by engineer
    const issuesByEngineer = new Map();
    // Initialize engineers
    engineers.forEach(eng => issuesByEngineer.set(eng, []));
    // Populate issues
    issueMap.forEach((issues, key) => {
        const [assignee, sprint] = key.split('|||');
        issues.forEach(issue => {
            if (!issuesByEngineer.has(assignee)) {
                issuesByEngineer.set(assignee, []);
            }
            issuesByEngineer.get(assignee).push({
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
    const dataRows = [];
    const rowColors = [];
    let currentRow = 2;
    engineers.forEach(engineer => {
        const issues = issuesByEngineer.get(engineer) || [];
        if (issues.length === 0) {
            // Engineer with no issues - still show them
            const row = [engineer];
            sprints.forEach(() => row.push(''));
            dataRows.push(row);
            currentRow++;
        }
        else {
            // One row per issue
            issues.forEach((issue, issueIndex) => {
                const row = [];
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
                    }
                    else {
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
function getIssueTypeColor(issueType) {
    return ISSUE_TYPE_COLORS[issueType] || ISSUE_TYPE_COLORS['default'];
}
/**
 * Silent version - no UI alerts (for triggers and editor)
 */
function refreshSprintMatrixSilent() {
    refreshSprintMatrixCore(false);
}
/**
 * Parse cell content format: [KEY] Summary\n🔵
 */
function parseCellContent(cellValue) {
    var _a;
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
    const emoji = ((_a = lastLine.match(/[⚪🔵🟡🔴🟢]/)) === null || _a === void 0 ? void 0 : _a[0]) || '';
    return { jiraKey, summary, emoji };
}
/**
 * Handle edits on the Sprint Matrix sheet
 * - When a cell with a Jira key is pasted into a sprint column, move the issue to that sprint
 * - When the emoji is changed, update status in Jira
 */
function handleSprintMatrixEdit(e) {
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
    const oldEmoji = (parsedOld === null || parsedOld === void 0 ? void 0 : parsedOld.emoji) || '';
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
            let success;
            if (targetSprintName === 'Backlog') {
                success = moveIssueToBacklog(jiraKey);
            }
            else {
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
        }
        catch (err) {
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
                }
                else {
                    Logger.log(`No valid transition found to "${newStatus}"`);
                    logSprintMatrixStatusChange(jiraKey, oldStatus, newStatus, false, `No transition available to "${newStatus}"`);
                }
            }
            catch (err) {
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
function getIssueCurrentSprint(jiraKey) {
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
function logSprintMatrixChange(jiraKey, oldSprint, newSprint, success, errorMsg = '') {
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
function logSprintMatrixStatusChange(jiraKey, oldStatus, newStatus, success, errorMsg = '') {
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
function onEditSprintMatrix(e) {
    handleSprintMatrixEdit(e);
}
"use strict";
/**
 * Jira → Sheet Sync
 * Handles syncing issues from Jira to the Workplan sheet
 */
/**
 * Sync all issues from Jira to the Workplan sheet
 */
function syncFromJira() {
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
    }
    catch (e) {
        Logger.log('Sync error: ' + e);
        ui.alert('Sync Error', 'Error syncing from Jira: ' + e, ui.ButtonSet.OK);
    }
}
/**
 * Silent sync (for triggers, no UI alerts)
 */
function syncFromJiraSilent() {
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
    }
    catch (e) {
        Logger.log('Silent sync error: ' + e);
    }
}
/**
 * Get existing Workplan data as a map by Jira Key
 */
function getExistingWorkplanData(sheet) {
    const data = new Map();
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
function formatDateValue(value) {
    if (!value)
        return '';
    if (value instanceof Date) {
        return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
    return String(value);
}
/**
 * Convert Jira issue to spreadsheet row
 * Preserves meeting control columns from existing data
 */
function issueToRow(issue, existingData, syncTime) {
    var _a, _b, _c;
    const existing = existingData.get(issue.key);
    // Safely access fields (handle different API response formats)
    const fields = issue.fields || {};
    // Extract data from Jira issue with defensive checks
    const issueType = ((_a = fields.issuetype) === null || _a === void 0 ? void 0 : _a.name) || '';
    const summary = fields.summary || '';
    const status = ((_b = fields.status) === null || _b === void 0 ? void 0 : _b.name) || '';
    const assignee = ((_c = fields.assignee) === null || _c === void 0 ? void 0 : _c.displayName) || '';
    const storyPoints = extractStoryPoints(issue);
    const currentSprint = extractSprintName(issue);
    // Preserve meeting control columns if they exist
    const targetSprint = (existing === null || existing === void 0 ? void 0 : existing.targetSprint) || '';
    const readiness = (existing === null || existing === void 0 ? void 0 : existing.readiness) || '';
    const decision = (existing === null || existing === void 0 ? void 0 : existing.decision) || '';
    const requestedStatus = (existing === null || existing === void 0 ? void 0 : existing.requestedStatus) || '';
    const meetingNote = (existing === null || existing === void 0 ? void 0 : existing.meetingNote) || '';
    const startDate = (existing === null || existing === void 0 ? void 0 : existing.startDate) || '';
    const endDate = (existing === null || existing === void 0 ? void 0 : existing.endDate) || '';
    const lastApplyResult = (existing === null || existing === void 0 ? void 0 : existing.lastApplyResult) || '';
    // Format sync time
    const lastSyncedAt = Utilities.formatDate(syncTime, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    return [
        issue.key, // Jira Key
        issueType, // Issue Type
        summary, // Summary
        status, // Status
        assignee, // Assignee
        storyPoints, // Story Points
        currentSprint, // Current Sprint
        targetSprint, // Target Sprint (preserved)
        readiness, // Readiness (preserved)
        decision, // Decision (preserved)
        requestedStatus, // Requested Status (preserved)
        meetingNote, // Meeting Note (preserved)
        startDate, // Start Date (preserved)
        endDate, // End Date (preserved)
        lastSyncedAt, // Last Synced At
        lastApplyResult // Last Apply Result (preserved)
    ];
}
/**
 * Get a single row's data by Jira Key
 */
function getRowByJiraKey(sheet, jiraKey) {
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1)
        return null;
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
function updateRowCell(sheet, rowIndex, columnName, value) {
    const colIndex = getColumnIndex(columnName);
    if (colIndex > 0) {
        sheet.getRange(rowIndex, colIndex).setValue(value);
    }
}
/**
 * Get all rows with pending decisions
 */
function getRowsWithDecisions(sheet) {
    const results = [];
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1)
        return results;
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
"use strict";
/**
 * Type definitions for the Workplan system
 */
