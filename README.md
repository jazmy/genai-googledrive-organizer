# Google Drive AI File Organizer

A Google Apps Script that uses AI (OpenAI or Google Gemini) to automatically analyze, rename, and organize your Google Drive files. The script scans your Drive, extracts content from Google Docs, Sheets, and Slides, and suggests improved filenames based on the content.

**Read our full blog article for more details:** [GenAI Secret Sauce for Google Drive File Organization](https://genaisecretsauce.com/genai-secret-sauce-for-google-drive-file-organization)

## Features

- **AI-Powered Analysis**: Uses OpenAI GPT or Google Gemini to analyze file content and suggest descriptive names
- **Batch Processing**: Processes files in parallel batches for improved performance
- **Review Workflow**: Creates a spreadsheet for reviewing and approving suggested changes before applying them
- **Smart Naming**: Applies consistent naming conventions with type prefixes (e.g., "Report - ", "Sheet - ", "Meeting Notes - ")
- **Empty File Detection**: Automatically flags empty files for deletion
- **Error Recovery**: Includes retry logic and the ability to reprocess failed files
- **Caching**: Caches AI responses to reduce API costs on re-runs
- **Form Detection**: Identifies Google Form response sheets and suggests coordinated naming

## Supported File Types

- Google Docs
- Google Sheets
- Google Slides

## How It Works

```
┌─────────────────┐     ┌──────────────────┐     ┌─────────────────┐
│  1. Scan Drive  │ ──► │ 2. Extract       │ ──► │ 3. AI Analysis  │
│     Files       │     │    Content       │     │    (GPT/Gemini) │
└─────────────────┘     └──────────────────┘     └─────────────────┘
                                                          │
                                                          ▼
┌─────────────────┐     ┌──────────────────┐     ┌─────────────────┐
│ 6. Apply        │ ◄── │ 5. User Reviews  │ ◄── │ 4. Write to     │
│    Changes      │     │    & Approves    │     │    Spreadsheet  │
└─────────────────┘     └──────────────────┘     └─────────────────┘
```

1. **Scan**: The script searches your Google Drive for supported file types
2. **Extract**: Content is extracted from each file (text from Docs, data samples from Sheets, slide text from Presentations)
3. **Analyze**: AI analyzes the content and suggests an improved filename with consistent prefixes
4. **Record**: Results are written to a "Drive Organization Review" spreadsheet
5. **Review**: You review the suggestions and check the "Approve" checkbox for changes you want to apply
6. **Apply**: The script renames approved files (or deletes files flagged for deletion)

## Setup Instructions

### Step 1: Create the Apps Script Project

1. Go to [Google Apps Script](https://script.google.com)
2. Click **New Project**
3. Delete the default code in `Code.gs`
4. Copy and paste the contents of `Code.gs` from this repository
5. Click **File > Save** and name your project (e.g., "Drive Organizer")

### Step 2: Add the Settings HTML File

1. In the Apps Script editor, click **+** next to "Files"
2. Select **HTML**
3. Name it `settings` (without the .html extension)
4. Delete the default content and paste the contents of `settings.html`
5. Save the file

### Step 3: Configure the Manifest (appsscript.json)

The manifest file defines the script's permissions and settings. To view and edit it:

1. In the Apps Script editor, click the **gear icon** (Project Settings) in the left sidebar
2. Check the box **"Show 'appsscript.json' manifest file in editor"**
3. Click back to the **Editor** view (code icon)
4. You'll now see `appsscript.json` in the file list
5. Replace its contents with:

```json
{
  "timeZone": "America/Los_Angeles",
  "dependencies": {},
  "exceptionLogging": "STACKDRIVER",
  "runtimeVersion": "V8",
  "oauthScopes": [
    "https://www.googleapis.com/auth/script.container.ui",
    "https://www.googleapis.com/auth/script.scriptapp",
    "https://www.googleapis.com/auth/script.storage",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/documents",
    "https://www.googleapis.com/auth/presentations",
    "https://www.googleapis.com/auth/script.external_request",
    "https://www.googleapis.com/auth/userinfo.email"
  ]
}
```

6. Adjust the `timeZone` to your location if needed (e.g., `"America/New_York"`, `"Europe/London"`)
7. Save the file

> **Note**: These OAuth scopes grant the script permission to access your Drive, Sheets, Docs, Slides, and make external API requests to the AI provider.

### Step 4: Get an API Key

#### Option A: OpenAI (Recommended)
1. Go to [OpenAI API Keys](https://platform.openai.com/api-keys)
2. Create a new API key
3. Copy the key (you'll need it in Step 6)

#### Option B: Google Gemini
1. Go to [Google AI Studio](https://aistudio.google.com/app/apikey)
2. Create a new API key
3. Copy the key (you'll need it in Step 6)

### Step 5: Choose How to Run the Script

You have two options for running the script:

#### Option A: Standalone (from Apps Script Editor) - Easiest!

Run the script directly from the Apps Script editor without attaching it to any document:

**Step 1: Edit DEFAULT_CONFIG** (around line 78 in Code.gs)
```javascript
const DEFAULT_CONFIG = {
  AI_PROVIDER: 'openai',  // or 'gemini'
  OPENAI_API_KEY: 'sk-your-api-key-here',
  GEMINI_API_KEY: '',
  SCAN_FOLDER_NAME: 'MyFolder',  // folder to scan (leave empty for all files)
  SCAN_ROOT_ONLY: false,
  // ... other settings
};
```

**Step 2: Run `quickStart`**
1. Select `quickStart` from the function dropdown
2. Click **Run** (▶)
3. Done! It clears old settings, loads your config, and starts scanning automatically

**Step 3: Review & Apply**
1. Open the "Drive Organization Review" spreadsheet in your Google Drive
2. Check the **"Approve New Name?"** checkbox for files you want to rename
3. Go back to Apps Script editor
4. Select `applyApprovedChanges` from the dropdown and click **Run** (▶)

> **Note**: In standalone mode, all status messages appear in the **Execution log** panel. The script automatically finds the review spreadsheet by name.

#### Option B: Bound to a Google Sheet (Recommended)

For easier access with a menu interface, bind the script to a Google Sheet:

1. Create a new Google Sheet
2. Go to **Extensions > Apps Script**
3. Replace the code with the contents of `Code.gs` and `settings.html`
4. Also update the `appsscript.json` manifest (see Step 3)
5. Save and refresh the Google Sheet
6. A new menu **"Drive Organizer"** will appear in the menu bar

### Step 6: Configure the Script

**If using a bound script:**
1. Click **Drive Organizer > 1. Setup Configuration**
2. In the sidebar that appears:
   - Select your AI provider (OpenAI or Gemini)
   - Enter your API key
   - Optionally configure:
     - **Folder to Scan**: Limit scanning to a specific folder (scans subfolders too)
     - **Scan Root Only**: Only scan files in the root of My Drive
     - **Output Folder ID**: Where to create the review spreadsheet
     - **Test Mode**: Preview changes without applying them
3. Click **Save Configuration**

**If running standalone:**
- Edit `DEFAULT_CONFIG` in Code.gs and run `quickStart` (see Step 5, Option A)

### Step 7: Authorize the Script

The first time you run the script, you'll need to authorize it:

1. Click **Drive Organizer > 2. Scan Drive Files**
2. Click **Review Permissions**
3. Select your Google account
4. Click **Advanced > Go to [Project Name]**
5. Click **Allow**

## Usage Guide

### Scanning Files

**If using a bound script:**
1. Click **Drive Organizer > 2. Scan Drive Files**

**If running standalone:**
1. Run `quickStart` (recommended - it loads your config and starts scanning in one step)
2. Or run `startFileOrganization` if you've already configured settings

The script will begin processing your files in batches. Progress is saved automatically, so you can close the editor/sheet and return later. When complete, you'll see a message in the execution log (standalone) or an alert (bound script).

### Reviewing Suggestions

Open the "Drive Organization Review" spreadsheet (created automatically). It contains two sheets:

#### Review Sheet Columns
| Column | Description |
|--------|-------------|
| Row ID | Unique identifier for each row |
| File ID | Google Drive file ID |
| Current Name | The file's current name |
| File Type | document, spreadsheet, or presentation |
| File Link | Direct link to the file |
| Last Modified | When the file was last changed |
| Size (KB) | File size in kilobytes |
| Content Summary | AI-generated summary of the content |
| Suggested Name | AI-suggested new filename |
| Confidence Score | AI's confidence in the suggestion (0-1) |
| AI Core Subject | The main topic identified by AI |
| Is Shared | Whether the file is shared with others |
| Status | Pending, Renamed, Deleted, or Error |
| Error Message | Details if processing failed |
| Approve New Name? | **Checkbox to approve the rename** |
| User Notes | Space for your notes |
| Flagged for Deletion | Check to delete instead of rename |

#### Debug Sheet
Contains additional AI reasoning and the exact prompts sent, useful for troubleshooting.

### Applying Changes

1. Review the suggestions in the spreadsheet
2. Check the **"Approve New Name?"** checkbox for files you want to rename
3. Optionally check **"Flagged for Deletion"** for files you want to delete
4. Apply the changes:
   - **Bound script**: Click **Drive Organizer > 3. Apply Approved Changes**
   - **Standalone**: Run the `applyApprovedChanges` function

### Additional Functions

These can be accessed via the **Drive Organizer** menu (bound script) or by running the function directly (standalone):

| Function | Description |
|-----------|-------------|
| `quickStart` | **Recommended for standalone** - Loads DEFAULT_CONFIG and starts scanning |
| `configureOpenAI(apiKey)` | *Standalone only* - Configure OpenAI API key without editing code |
| `configureGemini(apiKey)` | *Standalone only* - Configure Gemini API key without editing code |
| `setScanFolder(folderName)` | *Standalone only* - Change which folder to scan |
| `testAIConfiguration` | Test your AI API connection |
| `debugShowSavedConfig` | Shows current saved configuration (useful for debugging) |
| **Delete Flagged Files** / `deleteFlaggedFiles` | Deletes all files marked for deletion (moves to trash) |
| **Reprocess Error Rows** / `reprocessErrorRows` | Retries AI analysis for files that failed |
| **Reset Processing Queue** / `resetProcessingQueue` | Clears the current processing queue (keeps settings) |
| **Reset Script State (Full)** / `resetScriptState` | Clears all settings and cache (start fresh) |

## Naming Convention

The AI applies consistent prefixes based on file type and content:

### Document Prefixes
- `Prompt -` for AI prompts
- `Report -` for reports
- `Meeting Notes -` for meeting notes
- `Memo -` for memos
- `Strategy -` for strategy documents
- `PRD -` for product requirement documents
- `Guide -` for guides/instructions
- `Template -` for templates
- `Draft -` for draft documents
- `Quick Note -` for brief notes
- And more...

### Spreadsheet Prefix
- `Sheet -` for all Google Sheets

### Presentation Prefix
- `Slides -` for all Google Slides

### Example Transformations
| Before | After |
|--------|-------|
| `Untitled document` | `Meeting Notes - Q4 Planning Session (2024-12-15)` |
| `Copy of Budget` | `Sheet - Department Budget Tracker (2024 Q1)` |
| `presentation` | `Slides - Product Launch Strategy Overview` |

## Configuration Options

| Setting | Default | Description |
|---------|---------|-------------|
| `AI_PROVIDER` | `openai` | AI provider (`openai` or `gemini`) |
| `OPENAI_MODEL` | `gpt-4.1-mini` | OpenAI model to use |
| `GEMINI_MODEL` | `gemini-2.5-flash` | Gemini model to use |
| `SCAN_FOLDER_NAME` | (empty) | Specific folder to scan |
| `SCAN_ROOT_ONLY` | `false` | Only scan root folder |
| `OUTPUT_FOLDER_ID` | (empty) | Folder ID for review spreadsheet |
| `ENABLE_TEST_MODE` | `true` | Preview mode (no changes applied) |
| `ENABLE_CACHING` | `true` | Cache AI responses |
| `MAX_FILES_PER_RUN` | `50` | Files to process per batch |

## Troubleshooting

### "API Key not found" Error
- **Bound script**: Open the configuration sidebar and verify your API key is entered correctly
- **Standalone**: Check that your API key is set in `DEFAULT_CONFIG` and run `quickStart` to reload settings

### Folder Scanning Not Working (Standalone)
- Run `debugShowSavedConfig` to see what settings are actually saved
- Run `quickStart` to clear old settings and reload from `DEFAULT_CONFIG`
- Make sure the folder name in `SCAN_FOLDER_NAME` matches exactly (case-sensitive)

### Files Not Being Processed
- Check if the file type is supported (Docs, Sheets, Slides only)
- Verify you own the files (the script only processes files you own)
- Check if the file was already processed (look in the review spreadsheet)

### AI Analysis Failing
- Run `reprocessErrorRows` to retry failed files
- Check the Error Message column for details
- Verify your API key has sufficient credits/quota

### Script Timing Out
- The script automatically handles long-running operations by creating triggers
- If processing stops, run `quickStart` or `startFileOrganization` again to continue

### Reset Everything
- Run `resetScriptState` to clear all settings
- Delete the "Drive Organization Review" spreadsheet to start fresh

## API Costs

- **OpenAI**: Uses `gpt-4.1-mini` by default (~$0.10 per 1M input tokens)
- **Gemini**: Uses `gemini-2.5-flash` by default (free tier available, 1M token context)

The script caches responses to minimize repeated API calls. Typical usage processes 50-100 files per dollar with OpenAI.

## Privacy & Security

- Your files are processed locally within Google's infrastructure
- Only file content excerpts are sent to the AI API for analysis
- API keys are stored in Google Apps Script's secure Properties Service
- The script only accesses files you own

## License

This project is provided as-is for personal use. Modify and adapt as needed for your workflow.

## Contributing

Feel free to fork and improve! Common enhancements:
- Support for additional file types (PDFs, images)
- Custom naming schemas
- Integration with Google Drive labels
- Folder reorganization suggestions
