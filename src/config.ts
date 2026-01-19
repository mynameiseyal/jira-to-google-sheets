/**
 * Configuration management using Script Properties
 */

const CONFIG_DEFAULTS: Record<ConfigKey, string> = {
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
function getConfig(key: ConfigKey): string {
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
function setConfig(key: ConfigKey, value: string): void {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(key, value);
}

/**
 * Check if meeting mode is enabled
 */
function isMeetingMode(): boolean {
  return getConfig('MEETING_MODE').toUpperCase() === 'TRUE';
}

/**
 * Toggle meeting mode
 */
function toggleMeetingMode(): boolean {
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
function getAllowedEditors(): string[] {
  const editors = getConfig('ALLOWED_EDITORS');
  return editors.split(',').map(e => e.trim().toLowerCase());
}

/**
 * Check if current user is allowed to edit
 */
function isAllowedEditor(): boolean {
  const currentUser = Session.getActiveUser().getEmail().toLowerCase();
  const allowed = getAllowedEditors();
  return allowed.includes(currentUser);
}

/**
 * Get Jira auth header
 */
function getJiraAuthHeader(): string {
  const email = getConfig('JIRA_EMAIL');
  const token = getConfig('JIRA_API_TOKEN');
  if (!token) {
    throw new Error('JIRA_API_TOKEN not configured. Please set it in Script Properties.');
  }
  return Utilities.base64Encode(`${email}:${token}`);
}
