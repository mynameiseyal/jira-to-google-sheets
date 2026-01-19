# Jira Workplan Sync

A Google Apps Script-based sprint planning system that syncs Jira issues into a Google Spreadsheet for collaborative meeting-based planning.

## 🎯 Overview

This system creates a **locked Google Spreadsheet** that:
- Syncs issues from Jira Cloud
- Allows controlled edits during planning meetings
- Captures planning decisions (Keep/Move/Drop, status changes)
- Applies changes back to Jira only when explicitly triggered
- Maintains a full audit trail of all changes

### Key Principles

1. **Jira is the source of truth** - Sheet reflects Jira state
2. **Sheet is a planning layer** - Edits express intent, not direct changes
3. **Locked by default** - Sheet is read-only outside meeting mode
4. **Explicit sync** - Changes are applied to Jira only via "Apply Changes"
5. **Audit everything** - All applied changes are logged

---

## 🚀 Quick Start

### Step 1: Create a Google Spreadsheet

1. Create a new Google Spreadsheet
2. Go to **Extensions → Apps Script**
3. Delete the existing `Code.gs` content
4. Copy the contents of `combined.js` from this project and paste it
5. Click **Save** (Ctrl+S)

### Step 2: Set API Token

1. In Apps Script, go to **Project Settings** (gear icon)
2. Scroll to **Script Properties**
3. Click **Add script property**
4. Add: `JIRA_API_TOKEN` = your Jira API token

To generate a token: https://id.atlassian.com/manage-profile/security/api-tokens

### Step 3: Run Initial Setup

1. Go back to the spreadsheet and refresh the page
2. Click **📋 Workplan → ⚙️ Settings → 🛠️ Initial Setup**
3. Authorize the script when prompted
4. Update the **Config** tab with your Jira details:
   - `JIRA_BASE_URL`: Your Atlassian URL (e.g., `https://yourcompany.atlassian.net`)
   - `JIRA_EMAIL`: Your Jira email
   - `JQL_QUERY`: Filter for issues to sync
   - `BOARD_ID`: Your Jira board ID

### Step 4: Sync

1. Click **📋 Workplan → 🔄 Sync from Jira**
2. Issues will populate the Workplan sheet

---

## 📊 Spreadsheet Structure

### Tab: Readme
Documentation and color legends.

### Tab: Workplan (Main Planning View)

| Column | Editable | Description |
|--------|----------|-------------|
| Jira Key | ❌ | Issue key (e.g., PROJ-123) |
| Issue Type | ❌ | Epic, Story, or Task |
| Summary | ❌ | Issue title |
| Status | ❌ | Current Jira status |
| Assignee | ❌ | Current assignee |
| Story Points | ❌ | Estimated points |
| Current Sprint | ❌ | Sprint from Jira |
| **Target Sprint** | ✅ | Dropdown: Where to move the issue |
| **Readiness** | ✅ | Ready, Not Ready, Blocked |
| **Decision** | ✅ | Keep, Move, or Drop |
| **Requested Status** | ✅ | Dropdown: Desired status transition |
| **Meeting Note** | ✅ | Free-text notes |
| **Start Date** | ✅ | Planning date |
| **End Date** | ✅ | Planning date |
| Last Synced At | ❌ | Timestamp of last sync |
| Last Apply Result | ❌ | Result of Apply Changes |

### Tab: Sprint Matrix

Visual matrix view:
- **Rows** = Engineers (assignees)
- **Columns** = Sprints
- **Cells** = Issues with status emoji

Status emojis: ⚪ Open/To Do | 🔵 In Progress | 🟡 On Hold | 🔴 Blocked | 🟢 Done

### Tab: Change_Log (Audit Trail)

Read-only log of all applied changes with:
- Timestamp, Jira Key, Field, Old/New Values
- Who made the change, Result (OK/ERROR), Error messages

### Tab: Config

| Key | Description |
|-----|-------------|
| JIRA_BASE_URL | Your Jira instance URL |
| JIRA_EMAIL | Your Jira email |
| JQL_QUERY | JQL query for issues to sync |
| BOARD_ID | Jira board ID (for sprints) |
| MEETING_MODE | Enable/disable edit mode |
| ALLOWED_EDITORS | Comma-separated emails |
| STATUS_TRANSITIONS_ENABLED | Allow status changes |
| SYNC_INTERVAL_MINUTES | Auto-sync interval |

---

## 🔐 Meeting Mode

### How It Works

The sheet is **locked by default** to prevent accidental edits. During planning meetings:

1. **Enter Meeting Mode:** Click **📋 Workplan → 🔓 Toggle Meeting Mode**
   - Unlocks editable columns

2. **Make Planning Decisions:**
   - Set **Decision** for each issue: Keep, Move, or Drop
   - Optionally set **Target Sprint** (required for "Move")
   - Optionally set **Requested Status** for status transitions
   - Add **Meeting Notes** as needed

3. **Apply Changes:** Click **📋 Workplan → ✅ Apply Changes**
   - Applies changes to Jira
   - Logs results to Change_Log

4. **Exit Meeting Mode:** Toggle off to lock the sheet again

### Decision Rules

| Decision | Action |
|----------|--------|
| *(empty)* | No changes to Jira |
| **Keep** | Issue stays in current sprint |
| **Move** | Moves issue to Target Sprint |
| **Drop** | Moves issue to Backlog |

---

## 🔧 Development

### Project Structure

```
workplan/
├── src/
│   ├── types.ts           # TypeScript type definitions
│   ├── config.ts          # Configuration management
│   ├── jiraClient.ts      # Jira REST API client
│   ├── sheetSetup.ts      # Sheet creation and protection
│   ├── sprintMatrix.ts    # Sprint Matrix view
│   ├── sync.ts            # Jira → Sheet sync
│   ├── applyChanges.ts    # Sheet → Jira changes
│   └── main.ts            # Entry point, menu, triggers
├── dist/                  # Compiled JavaScript
├── combined.js            # All files concatenated (paste to Apps Script)
├── package.json
├── tsconfig.json
└── README.md
```

### Build Commands

```bash
# Install dependencies
npm install

# Build TypeScript
npm run build

# Build and copy to clipboard
npm run build && cat dist/*.js > combined.js && cat combined.js | pbcopy
```

---

## 🛡️ Security

### Best Practices

1. **Never commit API tokens** - Use Script Properties only
2. **Restrict allowed editors** - Set `ALLOWED_EDITORS` in Config
3. **Review Change_Log** - Audit trail of all changes

### Permissions Required

The script needs these OAuth scopes:
- `spreadsheets` - Read/write spreadsheet
- `script.scriptapp` - Manage triggers
- `script.external_request` - Call Jira API
- `userinfo.email` - Identify current user

---

## 🐛 Troubleshooting

### "Could not connect to Jira"

1. Check `JIRA_API_TOKEN` in Script Properties
2. Verify `JIRA_EMAIL` and `JIRA_BASE_URL` in Config tab

### "No valid transition from X to Y"

Jira workflows may not allow direct transitions. Check available transitions in Jira.

### "Access Denied"

Your email is not in `ALLOWED_EDITORS`. Add it to the Config tab.

### Dropdowns not showing sprints

1. Click **⚙️ Settings → 🔄 Refresh Sprint Dropdowns**
2. Verify `BOARD_ID` is correct

---

## 📝 License

MIT License

---

Built for sprint planning efficiency.
