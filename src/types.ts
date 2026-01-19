/**
 * Type definitions for the Workplan system
 */

// Jira API types
interface JiraIssue {
  id: string;
  key: string;
  fields: {
    issuetype: { name: string };
    summary: string;
    status: { name: string };
    assignee: { displayName: string; emailAddress: string } | null;
    [key: string]: unknown; // For custom fields like story points, sprint
  };
}

interface JiraSearchResponse {
  issues: JiraIssue[];
  total: number;
  maxResults: number;
  startAt: number;
}

interface JiraSprint {
  id: number;
  name: string;
  state: string; // 'active', 'future', 'closed'
  boardId: number;
  startDate?: string;
  endDate?: string;
}

interface JiraSprintResponse {
  values: JiraSprint[];
  isLast: boolean;
  maxResults: number;
  startAt: number;
}

interface JiraTransition {
  id: string;
  name: string;
  to: { name: string };
}

interface JiraTransitionsResponse {
  transitions: JiraTransition[];
}

// Workplan row types
interface WorkplanRow {
  jiraKey: string;
  issueType: string;
  summary: string;
  status: string;
  assignee: string;
  storyPoints: number | string;
  currentSprint: string;
  targetSprint: string;
  readiness: string;
  decision: string;
  requestedStatus: string;
  meetingNote: string;
  startDate: string;
  endDate: string;
  lastSyncedAt: string;
  lastApplyResult: string;
}

// Change log entry
interface ChangeLogEntry {
  timestamp: Date;
  jiraKey: string;
  field: string;
  oldValue: string;
  newValue: string;
  changedBy: string;
  source: string;
  result: string;
  errorMessage: string;
}

// Config keys
type ConfigKey =
  | 'JIRA_BASE_URL'
  | 'JIRA_EMAIL'
  | 'JIRA_API_TOKEN'
  | 'JQL_QUERY'
  | 'BOARD_ID'
  | 'JIRA_SPRINT_FIELD_ID'
  | 'JIRA_STORY_POINTS_FIELD_ID'
  | 'MEETING_MODE'
  | 'ALLOWED_EDITORS'
  | 'STATUS_TRANSITIONS_ENABLED'
  | 'SYNC_INTERVAL_MINUTES';

// Decision values
type Decision = '' | 'Keep' | 'Move' | 'Drop';

// Readiness values (signal only)
type Readiness = '' | 'Open' | 'Missing Info' | 'Ready for Work' | 'On Hold';

// Status values
type JiraStatus = 
  | 'Open'
  | 'Missing Info'
  | 'Ready for Work'
  | 'In Progress'
  | 'On Hold'
  | 'In Review'
  | 'Rollout'
  | 'Cancelled'
  | 'Done';
