/**
 * Jira REST API Client
 * Handles authentication and all Jira API calls
 */

/**
 * Make an authenticated request to Jira API
 */
function jiraRequest(
  endpoint: string,
  method: GoogleAppsScript.URL_Fetch.HttpMethod = 'get',
  payload?: object
): GoogleAppsScript.URL_Fetch.HTTPResponse {
  const baseUrl = getConfig('JIRA_BASE_URL');
  const url = `${baseUrl}${endpoint}`;
  
  const options: GoogleAppsScript.URL_Fetch.URLFetchRequestOptions = {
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
function parseJiraResponse<T>(response: GoogleAppsScript.URL_Fetch.HTTPResponse): T {
  const code = response.getResponseCode();
  const content = response.getContentText();
  
  if (code >= 400) {
    throw new Error(`Jira API error (${code}): ${content}`);
  }
  
  if (!content) {
    return {} as T;
  }
  
  return JSON.parse(content) as T;
}

/**
 * Search issues using JQL (GET to v3 search/jql with query params)
 */
function searchIssues(jql: string, startAt: number = 0, maxResults: number = 100): JiraSearchResponse {
  // Include sprint and story points custom fields
  const sprintFieldId = getConfig('JIRA_SPRINT_FIELD_ID') || 'customfield_10020';
  const storyPointsFieldId = getConfig('JIRA_STORY_POINTS_FIELD_ID') || 'customfield_10016';
  const fields = `key,summary,issuetype,status,assignee,${sprintFieldId},${storyPointsFieldId}`;
  const endpoint = `/rest/api/3/search/jql?jql=${encodeURIComponent(jql)}&startAt=${startAt}&maxResults=${maxResults}&fields=${fields}`;
  const response = jiraRequest(endpoint, 'get');
  return parseJiraResponse<JiraSearchResponse>(response);
}

/**
 * Get all issues matching JQL (handles pagination)
 * Limited to 500 issues max to prevent timeout
 */
function getAllIssues(): JiraIssue[] {
  const jql = getConfig('JQL_QUERY');
  const allIssues: JiraIssue[] = [];
  const seenKeys = new Set<string>();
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
function getBoardSprints(boardId: number, state?: string): JiraSprint[] {
  const allSprints: JiraSprint[] = [];
  let startAt = 0;
  const maxResults = 50;
  
  do {
    let endpoint = `/rest/agile/1.0/board/${boardId}/sprint?startAt=${startAt}&maxResults=${maxResults}`;
    if (state) {
      endpoint += `&state=${state}`;
    }
    
    const response = jiraRequest(endpoint);
    const data = parseJiraResponse<JiraSprintResponse>(response);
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
function getAvailableSprints(): JiraSprint[] {
  const boardId = parseInt(getConfig('BOARD_ID'), 10);
  const active = getBoardSprints(boardId, 'active');
  const future = getBoardSprints(boardId, 'future');
  return [...active, ...future];
}

/**
 * Get sprint names for dropdown (including Backlog)
 */
function getSprintDropdownValues(): string[] {
  const sprints = getAvailableSprints();
  const names = sprints.map(s => s.name);
  return ['Backlog', ...names];
}

/**
 * Get available transitions for an issue
 */
function getIssueTransitions(issueKey: string): JiraTransition[] {
  const endpoint = `/rest/api/3/issue/${issueKey}/transitions`;
  const response = jiraRequest(endpoint);
  const data = parseJiraResponse<JiraTransitionsResponse>(response);
  return data.transitions || [];
}

/**
 * Execute a transition on an issue
 */
function transitionIssue(issueKey: string, transitionId: string): boolean {
  const endpoint = `/rest/api/3/issue/${issueKey}/transitions`;
  const payload = { transition: { id: transitionId } };
  const response = jiraRequest(endpoint, 'post', payload);
  return response.getResponseCode() === 204;
}

/**
 * Find transition ID for a target status
 */
function findTransitionToStatus(issueKey: string, targetStatus: string): string | null {
  const transitions = getIssueTransitions(issueKey);
  const match = transitions.find(t => 
    t.to.name.toLowerCase() === targetStatus.toLowerCase() ||
    t.name.toLowerCase() === targetStatus.toLowerCase()
  );
  return match ? match.id : null;
}

/**
 * Move issue to a sprint
 */
function moveIssueToSprint(issueKey: string, sprintId: number): boolean {
  const endpoint = `/rest/agile/1.0/sprint/${sprintId}/issue`;
  const payload = { issues: [issueKey] };
  const response = jiraRequest(endpoint, 'post', payload);
  return response.getResponseCode() === 204;
}

/**
 * Remove issue from sprint (move to backlog)
 */
function moveIssueToBacklog(issueKey: string): boolean {
  const boardId = parseInt(getConfig('BOARD_ID'), 10);
  const endpoint = `/rest/agile/1.0/backlog/issue`;
  const payload = { issues: [issueKey] };
  const response = jiraRequest(endpoint, 'post', payload);
  return response.getResponseCode() === 204;
}

/**
 * Update issue dates (Start Date and End Date)
 */
function updateIssueDates(issueKey: string, startDate?: string, endDate?: string): boolean {
  const fields: Record<string, unknown> = {};
  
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
function getSprintByName(sprintName: string): JiraSprint | null {
  const sprints = getAvailableSprints();
  return sprints.find(s => s.name === sprintName) || null;
}

/**
 * Auto-detect Sprint custom field ID
 */
function detectSprintFieldId(): string {
  // Try to get field info from Jira
  const endpoint = '/rest/api/3/field';
  const response = jiraRequest(endpoint);
  const fields = parseJiraResponse<Array<{id: string; name: string; custom: boolean}>>(response);
  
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
function detectStoryPointsFieldId(): string {
  const endpoint = '/rest/api/3/field';
  const response = jiraRequest(endpoint);
  const fields = parseJiraResponse<Array<{id: string; name: string; custom: boolean}>>(response);
  
  const spField = fields.find(f => 
    f.name.toLowerCase() === 'story points' || 
    f.name.toLowerCase() === 'story point estimate'
  );
  if (spField) {
    return spField.id;
  }
  
  // Common default
  return 'customfield_10016';
}

/**
 * Extract sprint name from issue
 */
function extractSprintName(issue: JiraIssue): string {
  if (!issue.fields) return '';
  
  let sprintFieldId = getConfig('JIRA_SPRINT_FIELD_ID');
  if (!sprintFieldId) {
    sprintFieldId = detectSprintFieldId();
    setConfig('JIRA_SPRINT_FIELD_ID', sprintFieldId);
  }
  
  const sprintData = issue.fields[sprintFieldId];
  if (!sprintData) return '';
  
  // Sprint field can be an array of sprint objects
  if (Array.isArray(sprintData) && sprintData.length > 0) {
    // Get the most recent active/future sprint
    const activeSprint = sprintData.find((s: Record<string, unknown>) => s.state === 'active');
    if (activeSprint) return String(activeSprint.name || '');
    
    const futureSprint = sprintData.find((s: Record<string, unknown>) => s.state === 'future');
    if (futureSprint) return String(futureSprint.name || '');
    
    // Return first sprint name if no active/future
    return String(sprintData[0].name || '');
  }
  
  return '';
}

/**
 * Extract story points from issue
 */
function extractStoryPoints(issue: JiraIssue): number | string {
  if (!issue.fields) return '';
  
  let spFieldId = getConfig('JIRA_STORY_POINTS_FIELD_ID');
  if (!spFieldId) {
    spFieldId = detectStoryPointsFieldId();
    setConfig('JIRA_STORY_POINTS_FIELD_ID', spFieldId);
  }
  
  const points = issue.fields[spFieldId];
  if (points === null || points === undefined) return '';
  return typeof points === 'number' ? points : '';
}

/**
 * Test Jira connection
 */
function testJiraConnection(): boolean {
  try {
    const endpoint = '/rest/api/3/myself';
    const response = jiraRequest(endpoint);
    return response.getResponseCode() === 200;
  } catch (e) {
    Logger.log('Jira connection test failed: ' + e);
    return false;
  }
}
