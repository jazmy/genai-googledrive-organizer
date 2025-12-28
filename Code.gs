/**
 * Google Drive AI File Organizer
 * 
 * This script uses AI (OpenAI or Google Gemini) to analyze and rename your Google Drive files.
 * 
 * =============================================
 * HOW TO RUN THIS SCRIPT (Standalone Mode)
 * =============================================
 * 
 * EASIEST METHOD - Just 2 steps:
 * 
 * STEP 1: Edit DEFAULT_CONFIG below (around line 93)
 *   - Add your API key to OPENAI_API_KEY or GEMINI_API_KEY
 *   - Set SCAN_FOLDER_NAME to limit scanning (or leave empty for all files)
 *   - Save the file
 * 
 * STEP 2: Run `quickStart`
 *   - Select `quickStart` from the function dropdown
 *   - Click Run (▶)
 *   - Done! It loads your config and starts scanning automatically.
 * 
 * STEP 3: Review & Apply
 *   - Open the "Drive Organization Review" spreadsheet in your Drive
 *   - Check "Approve New Name?" for files you want to rename
 *   - Run `applyApprovedChanges`
 * 
 * OTHER USEFUL FUNCTIONS:
 *   - `quickStart` - Loads DEFAULT_CONFIG and starts scanning (recommended!)
 *   - `configureOpenAI(apiKey)` - Set up OpenAI without editing code
 *   - `configureGemini(apiKey)` - Set up Gemini without editing code
 *   - `setScanFolder(name)` - Change which folder to scan
 *   - `testAIConfiguration` - Tests your AI API connection
 *   - `deleteFlaggedFiles` - Deletes files marked for deletion
 *   - `reprocessErrorRows` - Retries failed AI analysis
 *   - `resetProcessingQueue` - Clears the queue (keeps settings)
 *   - `resetScriptState` - Full reset (clears all settings)
 * 
 * =============================================
 * 
 * @OnlyCurrentDoc
 */

// ---------------------
// SECTION: CONSTANTS & CONFIGURATION
// Defines the core settings and parameters for the script's operation.
// ---------------------

/**
 * @const {object} EXECUTION_LIMITS - Defines runtime constraints to prevent exceeding Google Apps Script quotas.
 * @property {number} MAX_RUNTIME_MS - Maximum execution time for a single run (e.g., 5 minutes).
 * @property {number} SAFETY_BUFFER_MS - A buffer to ensure the script stops before hitting the hard limit.
 * @property {number} BATCH_SIZE - Number of files to process in a single batch (not currently used in this version).
 * @property {number} MAX_FILES_PER_RUN - The maximum number of files to fetch and process in one execution.
 */
const EXECUTION_LIMITS = {
  MAX_RUNTIME_MS: 5 * 60 * 1000, // 5 minutes, leaving a 1-minute buffer from the 6-minute limit.
  SAFETY_BUFFER_MS: 30 * 1000,   // 30-second buffer to save state and set up a trigger.
  BATCH_SIZE: 50,                 // Increased from 20 to 50 for better throughput
};

/**
 * @const {object} MEMORY_LIMITS - Defines limits on how much content to extract from files for AI analysis.
 * @property {number} MAX_CONTENT_LENGTH - The maximum number of characters to send to the AI API.
 * @property {number} MAX_SHEET_ROWS_SAMPLE - The number of rows to sample from Google Sheets.
 * @property {number} MAX_SHEET_COLS_SAMPLE - The number of columns to sample from Google Sheets.
 * @property {number} MAX_SLIDES_SAMPLE - The number of slides to sample from Google Slides presentations.
 */
const MEMORY_LIMITS = {
  MAX_CONTENT_LENGTH: 25000,      // Keeps payload size reasonable for UrlFetch and AI model context limits.
  MAX_SHEET_ROWS_SAMPLE: 20,      // Samples the top 20 rows of a sheet.
  MAX_SHEET_COLS_SAMPLE: 10,      // Samples the first 10 columns.
  MAX_SLIDES_SAMPLE: 5            // Samples the first 5 slides.
};

/**
 * @const {object} DEFAULT_CONFIG - Default configuration values. These are stored in Script Properties and can be overridden by the user via the settings sidebar.
 */
const DEFAULT_CONFIG = {
  // AI Provider Settings
  AI_PROVIDER: 'openai', // Can be 'openai' or 'gemini'
  OPENAI_API_KEY: '', // Add your OpenAI API key here
  OPENAI_MODEL: 'gpt-4.1-mini',
  GEMINI_API_KEY: '', // Add your Gemini API key here
  GEMINI_MODEL: 'gemini-2.5-flash',

  // File & Folder Settings
  SCAN_FOLDER_NAME: '', // If set, script only scans this folder. If empty, scans all of 'My Drive'.
  SCAN_ROOT_ONLY: false, // If true, only scans the root 'My Drive' folder, ignoring subfolders.
  OUTPUT_FOLDER_ID: '', // If set, the review spreadsheet is created here. If empty, it's created in the root 'My Drive'.
  OUTPUT_SPREADSHEET_NAME: 'Drive Organization Review',
  FILE_TYPES: ['Google Docs', 'Google Sheets', 'Google Slides'], // Supported file types for processing.
  MAX_FILENAME_LENGTH: 100, // Max length for AI-suggested filenames.

  // Script & Processing Settings
  MAX_FILES_PER_RUN: 50,
  ENABLE_CACHING: true,
  CACHE_DURATION_SECONDS: 3600, // 1 hour
  ENABLE_TEST_MODE: true, // Default to true to prevent accidental changes.
  LOG_LEVEL: 'INFO',
  
  // AI Response Validation Settings
  AI_RESPONSE_MAX_RETRIES: 3, // Number of times to retry if AI response is invalid or missing required fields
  AI_RESPONSE_RETRY_DELAY_MS: 1500 // Delay between retries in milliseconds
};

/**
 * @const {object} TAGGING_SCHEMA - A predefined structure for the AI to use when suggesting tags.
 */
const TAGGING_SCHEMA = {
  Departments: ['Engineering', 'Product', 'Marketing', 'Sales', 'Finance', 'HR', 'Legal', 'Operations'],
  DocumentTypes: ['Report', 'Presentation', 'Analysis', 'Notes', 'Template', 'Proposal', 'Budget', 'Meeting'],
  Projects: ['Q1-Planning', 'Q2-Planning', 'Q3-Planning', 'Q4-Planning', 'Annual-Review', 'Strategy', 'Research'],
  Status: ['Draft', 'Review', 'Final', 'Archive']
};

/**
 * @type {object} CONFIG - A global variable to hold the loaded configuration. Initialized as an empty object.
 */
const CONFIG = {};

// ---------------------
// SECTION: SCRIPT LIFECYCLE & SETUP
// Functions that run automatically (e.g., onOpen) or handle initial setup.
// ---------------------

/**
 * Creates the add-on menu in the Google Sheet UI when the sheet is opened.
 * This is a special function that runs automatically (only works when bound to a spreadsheet).
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Drive Organizer')
      .addItem('1. Setup Configuration', 'showConfigurationSidebar')
      .addItem('2. Scan Drive Files', 'startFileOrganization')
      .addItem('3. Apply Approved Changes', 'applyApprovedChanges')
      .addSeparator()
      .addItem('Delete Flagged Files', 'deleteFlaggedFiles')
      .addItem('Reprocess Error Rows', 'reprocessErrorRows')
      .addSeparator()
      .addItem('Reset Processing Queue', 'resetProcessingQueue')
      .addItem('Reset Script State (Full)', 'resetScriptState')
      .addToUi();
  } catch (e) {
    // Running in standalone mode - menu won't be created
    Logger.log('Running in standalone mode - menu not available');
  }
}

/**
 * Helper function to show alerts that works in both standalone and bound modes.
 * In standalone mode, it logs the message instead of showing a UI alert.
 * @param {string} message The message to display
 * @param {string} title Optional title for the alert
 */
function showAlert(message, title) {
  try {
    if (title) {
      SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
    } else {
      SpreadsheetApp.getUi().alert(message);
    }
  } catch (e) {
    // Standalone mode - log instead
    Logger.log(`[ALERT] ${title ? title + ': ' : ''}${message}`);
  }
}

/**
 * Helper function to show a Yes/No confirmation dialog.
 * In standalone mode, it returns true (auto-confirms) and logs the message.
 * @param {string} message The message to display
 * @param {string} title The title for the dialog
 * @returns {boolean} True if user clicked Yes (or in standalone mode), false if No
 */
function showConfirmation(message, title) {
  try {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(title, message, ui.ButtonSet.YES_NO);
    return response === ui.Button.YES;
  } catch (e) {
    // Standalone mode - auto-confirm and log
    Logger.log(`[CONFIRM - AUTO YES] ${title}: ${message}`);
    return true;
  }
}

/**
 * Loads the configuration from `PropertiesService` (persistent storage) into the global CONFIG variable.
 * If no configuration is saved, it uses and saves the DEFAULT_CONFIG.
 */
function loadConfiguration() {
  try {
    const scriptProperties = PropertiesService.getScriptProperties();
    const savedConfig = scriptProperties.getProperty('CONFIG');
    if (savedConfig) {
      Object.assign(CONFIG, JSON.parse(savedConfig));
    } else {
      Object.assign(CONFIG, DEFAULT_CONFIG);
      // Save the defaults if no config is found.
      scriptProperties.setProperty('CONFIG', JSON.stringify(CONFIG));
    }
    Logger.log('Configuration loaded.');
  } catch (e) {
    Logger.log(`Error loading configuration: ${e.toString()}. Using defaults.`);
    Object.assign(CONFIG, DEFAULT_CONFIG);
  }
}

/**
 * A utility function to clear all saved settings and cache. Useful for debugging or starting fresh.
 */
function resetScriptState() {
  Logger.log('--- Resetting Script State ---');
  PropertiesService.getScriptProperties().deleteAllProperties();
  CacheService.getScriptCache().removeAll(['state', 'fileIndex']);
  showAlert('Script configuration has been reset. To re-scan all files, please delete the "Drive Organization Review" sheet.');
  loadConfiguration(); // Reload the default configuration.
  Logger.log('--- Finished Resetting Script State ---');
}

/**
 * Resets only the processing queue and related triggers, preserving user configuration.
 * This allows you to restart file processing without losing your settings.
 */
function resetProcessingQueue() {
  Logger.log('--- Resetting Processing Queue Only ---');
  
  const properties = PropertiesService.getScriptProperties();
  
  // Remove only queue-related properties, preserve CONFIG
  properties.deleteProperty('fileQueue');
  
  // Clear any queue-related cache entries
  const cache = CacheService.getScriptCache();
  cache.removeAll(['state', 'fileIndex']);
  
  // Delete all existing triggers to stop any ongoing processing
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'processFileQueue') {
      ScriptApp.deleteTrigger(trigger);
      Logger.log('Deleted processing trigger');
    }
  });
  
  // Show confirmation to user
  showAlert(
    'Processing Queue Reset Complete!\n\n' +
    '• File processing queue has been cleared\n' +
    '• All processing triggers have been stopped\n' +
    '• Your configuration settings are preserved\n\n' +
    'You can now start a fresh scan using "Scan Drive Files".'
  );
  
  Logger.log('--- Finished Resetting Processing Queue ---');
}

/**
 * Reprocesses all rows in the spreadsheet that have ERROR status.
 * This allows users to retry failed AI analysis attempts.
 */
function reprocessErrorRows() {
  Logger.log('--- Starting Reprocess Error Rows ---');
  loadConfiguration();
  
  const sheet = getOrCreateReviewSheet();
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) {
    showAlert('No data found in the review sheet.');
    return;
  }
  
  // Get all data from the sheet
  const range = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());
  const values = range.getValues();
  
  // Find error rows (Status column is index 16 - 'ERROR')
  const errorRows = [];
  values.forEach((row, index) => {
    if (row[16] === 'ERROR') { // Status column
      errorRows.push({
        rowIndex: index + 2, // +2 because we start from row 2 and index is 0-based
        fileId: row[1], // File ID column
        fileName: row[2], // Current Name column
        errorType: row[15] // Tags column contains error type
      });
    }
  });
  
  if (errorRows.length === 0) {
    showAlert('No error rows found to reprocess.');
    return;
  }
  
  const confirmed = showConfirmation(
    `Found ${errorRows.length} error rows to reprocess. This will attempt to retry AI analysis for failed files.\n\nContinue?`,
    'Reprocess Error Rows'
  );
  
  if (!confirmed) {
    return;
  }
  
  Logger.log(`Found ${errorRows.length} error rows to reprocess`);
  let successCount = 0;
  let failCount = 0;
  
  errorRows.forEach((errorRow, index) => {
    try {
      Logger.log(`Reprocessing ${index + 1}/${errorRows.length}: ${errorRow.fileName} (${errorRow.fileId})`);
      
      // Get the file by ID
      const file = DriveApp.getFileById(errorRow.fileId);
      
      // Only reprocess AI_ANALYSIS_FAILED and CONTENT_EXTRACTION_FAILED errors
      if (errorRow.errorType === 'AI_ANALYSIS_FAILED' || errorRow.errorType === 'CONTENT_EXTRACTION_FAILED') {
        // Delete the error row first
        sheet.deleteRow(errorRow.rowIndex);
        
        // Reprocess the file
        processFile(file, sheet);
        successCount++;
        
        // Adjust row indices for subsequent deletions
        errorRows.slice(index + 1).forEach(laterRow => {
          if (laterRow.rowIndex > errorRow.rowIndex) {
            laterRow.rowIndex--;
          }
        });
      } else {
        Logger.log(`Skipping ${errorRow.fileName} - error type ${errorRow.errorType} cannot be retried`);
        failCount++;
      }
      
      // Add small delay to prevent overwhelming the API
      Utilities.sleep(500);
      
    } catch (e) {
      Logger.log(`Failed to reprocess ${errorRow.fileName}: ${e.toString()}`);
      failCount++;
    }
  });
  
  const message = `Reprocessing complete!\n\nSuccessfully reprocessed: ${successCount}\nSkipped/Failed: ${failCount}`;
  showAlert(message);
  Logger.log('--- Finished Reprocess Error Rows ---');
}

// ---------------------
// SECTION: UI & INTERACTION
// Functions for managing the user interface, like the settings sidebar.
// ---------------------

/**
 * Displays the settings sidebar. It loads an HTML template and passes the current configuration to it.
 * Works in both standalone mode (shows as modal dialog) and bound script mode (shows as sidebar).
 */
function showConfigurationSidebar() {
  Logger.log('--- Showing Configuration Sidebar ---');
  loadConfiguration(); // Ensure the latest config is loaded.
  const template = HtmlService.createTemplateFromFile('settings');
  template.config = CONFIG; // Pass the config object to the HTML template.
  const html = template.evaluate()
    .setTitle('Drive Organizer Settings')
    .setWidth(400)
    .setHeight(500);
  
  // Try to show as sidebar (bound script), fall back to modal dialog (standalone)
  try {
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (e) {
    // Running in standalone mode - show as modal dialog instead
    Logger.log('Running in standalone mode - showing as modal dialog');
    const ui = HtmlService.createHtmlOutput(
      '<p><strong>Standalone Mode Instructions:</strong></p>' +
      '<p>Since you are running this script standalone (not bound to a spreadsheet), ' +
      'you need to configure settings directly in the code.</p>' +
      '<p><strong>To configure your API key:</strong></p>' +
      '<ol>' +
      '<li>Run the function <code>setApiKey</code> after editing it with your key, OR</li>' +
      '<li>Run <code>configureOpenAI("your-api-key-here")</code> from the editor</li>' +
      '</ol>' +
      '<p>See the helper functions below for quick setup.</p>'
    ).setTitle('Standalone Mode');
    Logger.log('Cannot show UI in standalone mode. Use configureOpenAI() or configureGemini() functions instead.');
    Logger.log('Example: Run configureOpenAI("sk-your-api-key") or configureGemini("your-gemini-key")');
  }
  Logger.log('--- Finished Showing Configuration Sidebar ---');
}

/**
 * Quick configuration function for OpenAI - run this directly from the editor.
 * @param {string} apiKey Your OpenAI API key
 * @param {string} model Optional model name (defaults to gpt-4.1-mini)
 */
function configureOpenAI(apiKey, model) {
  if (!apiKey) {
    Logger.log('ERROR: Please provide an API key. Example: configureOpenAI("sk-your-key-here")');
    return;
  }
  loadConfiguration();
  CONFIG.AI_PROVIDER = 'openai';
  CONFIG.OPENAI_API_KEY = apiKey;
  if (model) CONFIG.OPENAI_MODEL = model;
  PropertiesService.getScriptProperties().setProperty('CONFIG', JSON.stringify(CONFIG));
  Logger.log('✓ OpenAI configuration saved successfully!');
  Logger.log(`  Provider: OpenAI`);
  Logger.log(`  Model: ${CONFIG.OPENAI_MODEL}`);
  Logger.log('  You can now run startFileOrganization()');
}

/**
 * Quick configuration function for Gemini - run this directly from the editor.
 * @param {string} apiKey Your Gemini API key
 * @param {string} model Optional model name (defaults to gemini-2.5-flash)
 */
function configureGemini(apiKey, model) {
  if (!apiKey) {
    Logger.log('ERROR: Please provide an API key. Example: configureGemini("your-gemini-key")');
    return;
  }
  loadConfiguration();
  CONFIG.AI_PROVIDER = 'gemini';
  CONFIG.GEMINI_API_KEY = apiKey;
  if (model) CONFIG.GEMINI_MODEL = model;
  PropertiesService.getScriptProperties().setProperty('CONFIG', JSON.stringify(CONFIG));
  Logger.log('✓ Gemini configuration saved successfully!');
  Logger.log(`  Provider: Gemini`);
  Logger.log(`  Model: ${CONFIG.GEMINI_MODEL}`);
  Logger.log('  You can now run startFileOrganization()');
}

/**
 * Debug function - shows what's currently saved in PropertiesService
 * Run this to see why your settings aren't being applied
 */
function debugShowSavedConfig() {
  const saved = PropertiesService.getScriptProperties().getProperty('CONFIG');
  if (saved) {
    const config = JSON.parse(saved);
    Logger.log('=== SAVED CONFIG (from PropertiesService) ===');
    Logger.log(`AI_PROVIDER: ${config.AI_PROVIDER}`);
    Logger.log(`SCAN_FOLDER_NAME: "${config.SCAN_FOLDER_NAME}"`);
    Logger.log(`SCAN_ROOT_ONLY: ${config.SCAN_ROOT_ONLY}`);
    Logger.log('Full config: ' + saved);
  } else {
    Logger.log('No saved config found - will use DEFAULT_CONFIG');
  }
}

/**
 * ============================================
 * QUICK START - Run this function first!
 * ============================================
 * This function loads all settings from DEFAULT_CONFIG and starts scanning.
 * Edit DEFAULT_CONFIG above with your API key and folder settings, then run this.
 */
function quickStart() {
  Logger.log('=== QUICK START ===');
  
  // FORCE clear ALL saved properties to ensure DEFAULT_CONFIG is used
  const props = PropertiesService.getScriptProperties();
  props.deleteAllProperties();
  Logger.log('Cleared all saved properties (including any existing file queue)');
  
  // Also delete any existing triggers
  ScriptApp.getProjectTriggers().forEach(trigger => ScriptApp.deleteTrigger(trigger));
  Logger.log('Deleted all existing triggers');
  
  // Now load from DEFAULT_CONFIG - this copies DEFAULT_CONFIG into CONFIG
  Object.assign(CONFIG, DEFAULT_CONFIG);
  props.setProperty('CONFIG', JSON.stringify(CONFIG));
  Logger.log('Loaded and saved DEFAULT_CONFIG');
  
  // Log current settings with emphasis
  Logger.log('');
  Logger.log('========== CURRENT SETTINGS ==========');
  Logger.log(`AI Provider: ${CONFIG.AI_PROVIDER}`);
  Logger.log(`OpenAI Key: ${CONFIG.OPENAI_API_KEY ? '✓ Set (' + CONFIG.OPENAI_API_KEY.substring(0, 10) + '...)' : '✗ Not set'}`);
  Logger.log(`Gemini Key: ${CONFIG.GEMINI_API_KEY ? '✓ Set' : '✗ Not set'}`);
  Logger.log(`>>> SCAN_FOLDER_NAME: "${CONFIG.SCAN_FOLDER_NAME}" <<<`);
  Logger.log(`>>> SCAN_ROOT_ONLY: ${CONFIG.SCAN_ROOT_ONLY} <<<`);
  Logger.log(`Test Mode: ${CONFIG.ENABLE_TEST_MODE}`);
  Logger.log('=======================================');
  Logger.log('');
  
  // Check for API key
  const { provider, apiKey } = getAiConfig();
  if (!apiKey) {
    Logger.log('');
    Logger.log('ERROR: No API key found!');
    Logger.log('Please edit DEFAULT_CONFIG (around line 93) and add your API key.');
    return;
  }
  
  Logger.log('✓ Configuration ready! Starting file scan...');
  Logger.log('');
  
  // Start the scan
  startFileOrganization();
}

/**
 * Sets the folder to scan. Run this to update your scan settings.
 * @param {string} folderName The name of the folder to scan (e.g., 'Example'). Leave empty to scan all of My Drive.
 * @param {boolean} scanRootOnly If true, only scans root level files (ignores subfolders)
 */
function setScanFolder(folderName, scanRootOnly) {
  loadConfiguration();
  CONFIG.SCAN_FOLDER_NAME = folderName || '';
  CONFIG.SCAN_ROOT_ONLY = scanRootOnly || false;
  PropertiesService.getScriptProperties().setProperty('CONFIG', JSON.stringify(CONFIG));
  Logger.log('✓ Scan settings updated!');
  Logger.log(`  SCAN_FOLDER_NAME: "${CONFIG.SCAN_FOLDER_NAME}"`);
  Logger.log(`  SCAN_ROOT_ONLY: ${CONFIG.SCAN_ROOT_ONLY}`);
  if (CONFIG.SCAN_FOLDER_NAME) {
    Logger.log(`  Will scan folder: ${CONFIG.SCAN_FOLDER_NAME}`);
  } else if (CONFIG.SCAN_ROOT_ONLY) {
    Logger.log('  Will scan root drive only');
  } else {
    Logger.log('  Will scan entire My Drive');
  }
}

/**
 * Saves the configuration object received from the settings sidebar to `PropertiesService`.
 * This function is called from the client-side JavaScript in the sidebar.
 * @param {Object} formObject The complete configuration object from the HTML form.
 */
function saveConfiguration(formObject) {
  Logger.log('--- Saving Configuration ---');
  
  // Validate input
  if (!formObject || typeof formObject !== 'object') {
    Logger.log('Invalid configuration object received');
    showAlert('Error: Invalid configuration data received.');
    return;
  }
  
  try {
    // The formObject is a complete configuration object, thanks to Object.assign on the client-side.
    PropertiesService.getScriptProperties().setProperty('CONFIG', JSON.stringify(formObject));
    showAlert('Configuration saved!');
    Logger.log('--- Finished Saving Configuration ---');
  } catch (e) {
    Logger.log(`Error saving configuration: ${e.toString()}`);
    showAlert('Error saving configuration. Please try again.');
  }
}


// ---------------------
// SECTION: CORE PROCESSING LOGIC
// The main functions that drive the file scanning and analysis workflow.
// ---------------------

/**
 * The main entry point for starting the file organization process.
 * Triggered by the 'Scan Drive Files' menu item.
 */
function startFileOrganization() {
  loadConfiguration();
  const properties = PropertiesService.getScriptProperties();
  const { provider, apiKey } = getAiConfig();

  // Check for API key first. This is critical for any run.
  if (!apiKey) {
    const keyName = provider === 'gemini' ? 'Gemini API Key' : 'OpenAI API Key';
    showAlert(`Please set your ${keyName} first.\n\nIn standalone mode, run: configure${provider === 'gemini' ? 'Gemini' : 'OpenAI'}("your-api-key")`, 'Configuration Error');
    return;
  }

  // Check if a processing queue already exists.
  const queue = properties.getProperty('fileQueue');

  // If no queue exists, this is a new, manual run. Create the queue and show an alert.
  if (!queue) {
    Logger.log('--- Creating New File Processing Queue ---');
    const files = getFilesToProcess();
    if (files.length === 0) {
      showAlert('No new files to process in the specified location.');
      return;
    }
    const fileIds = files.map(file => file.getId());
    properties.setProperty('fileQueue', JSON.stringify(fileIds));
    Logger.log(`Created queue with ${fileIds.length} files.`);

    // Alert the user that the process has started.
    showAlert('File organization process has started. This may take a while. You will be notified upon completion.');
  }

  // Whether the queue was just created or already existed, process the next batch.
  processFileQueue();
}

/**
 * Processes files in parallel batches for improved performance.
 * Uses async/await to handle multiple files simultaneously.
 */
async function processFileQueue() {
  const properties = PropertiesService.getScriptProperties();
  const queueData = properties.getProperty('fileQueue');
  if (!queueData) {
    Logger.log('Processing queue is empty. Nothing to do.');
    return;
  }

  let fileIds;
  try {
    fileIds = JSON.parse(queueData);
    if (!Array.isArray(fileIds)) {
      throw new Error('Queue data is not an array');
    }
  } catch (e) {
    Logger.log(`Error parsing queue data: ${e.toString()}`);
    properties.deleteProperty('fileQueue');
    return;
  }

  const sheet = getOrCreateReviewSheet();
  const BATCH_SIZE = EXECUTION_LIMITS.BATCH_SIZE; // Use the constant from configuration
  const filesToProcess = fileIds.slice(0, BATCH_SIZE);

  Logger.log(`--- Processing Batch of ${filesToProcess.length} Files. ${fileIds.length} remaining in queue. ---`);

  // Process files in true parallel batches using UrlFetchApp.fetchAll for AI calls
  const PARALLEL_BATCH_SIZE = 5;
  const parallelBatches = [];
  
  for (let i = 0; i < filesToProcess.length; i += PARALLEL_BATCH_SIZE) {
    const batch = filesToProcess.slice(i, i + PARALLEL_BATCH_SIZE);
    parallelBatches.push(batch);
  }
  
  // Process each parallel batch with true parallel AI calls
  for (const batch of parallelBatches) {
    Logger.log(`Processing parallel batch of ${batch.length} files with simultaneous AI calls...`);
    await processFilesInParallel(batch, sheet);
  }

  // Update the queue by removing the processed files.
  fileIds = fileIds.slice(filesToProcess.length);
  properties.setProperty('fileQueue', JSON.stringify(fileIds));

  // If there are more files, set a trigger to continue.
  if (fileIds.length > 0) {
    createTrigger();
  } else {
    // Otherwise, clean up.
    Logger.log('--- All Files Processed. Cleaning up. ---');
    properties.deleteProperty('fileQueue');
    ScriptApp.getProjectTriggers().forEach(trigger => ScriptApp.deleteTrigger(trigger));
    showAlert('File organization process is complete!');
  }
}

/**
 * Gathers the files to be processed based on the user's configuration.
 * It can scan the entire 'My Drive' or a specific folder.
 * @returns {Array<File>} An array of File objects to be processed.
 */
function getFilesToProcess() {
  Logger.log('--- Getting initial list of files to process ---');
  const processedIds = getProcessedFileIds(); // Get the set of already processed files.
  const userEmail = Session.getEffectiveUser().getEmail();
  const newFiles = [];
  let totalFilesFound = 0;
  let alreadyProcessedCount = 0;
  let skippedReviewSheetCount = 0;

  // Only process Google Docs, Sheets, and Slides
  const supportedMimeTypes = [
    'application/vnd.google-apps.document',    // Google Docs
    'application/vnd.google-apps.spreadsheet', // Google Sheets
    'application/vnd.google-apps.presentation' // Google Slides
  ];
  
  let query = `trashed = false and '${userEmail}' in owners and (mimeType = '${supportedMimeTypes.join("' or mimeType = '")}')`;
  Logger.log(`Search query: ${query}`);

  // Determine which folder(s) to scan
  let targetFolderIds = null;
  
  if (CONFIG.SCAN_ROOT_ONLY) {
    Logger.log('Scanning root drive only');
    query += ` and 'root' in parents`;
  } else if (CONFIG.SCAN_FOLDER_NAME) {
    const folders = DriveApp.getFoldersByName(CONFIG.SCAN_FOLDER_NAME);
    if (folders.hasNext()) {
      const targetFolder = folders.next();
      Logger.log(`Scanning folder: ${CONFIG.SCAN_FOLDER_NAME} (ID: ${targetFolder.getId()})`);
      // Get all folder IDs including subfolders for recursive scanning
      targetFolderIds = getAllFolderIds(targetFolder);
      Logger.log(`Found ${targetFolderIds.length} folders (including subfolders) to scan`);
    } else {
      Logger.log(`ERROR: Folder '${CONFIG.SCAN_FOLDER_NAME}' not found!`);
      Logger.log('Please check the folder name is exact (case-sensitive).');
      return []; // Return empty array instead of scanning everything
    }
  } else {
    Logger.log('Scanning entire My Drive');
  }

  // If scanning specific folders, we need to search each folder
  let driveFiles;
  if (targetFolderIds && targetFolderIds.length > 0) {
    // Build query with all folder IDs
    const folderQueries = targetFolderIds.map(id => `'${id}' in parents`).join(' or ');
    query += ` and (${folderQueries})`;
    Logger.log(`Searching in ${targetFolderIds.length} folders...`);
  }
  
  driveFiles = DriveApp.searchFiles(query);

  while (driveFiles.hasNext()) {
    const file = driveFiles.next();
    const fileId = file.getId();
    totalFilesFound++;

    // Skip the review sheet
    if (file.getName() === CONFIG.OUTPUT_SPREADSHEET_NAME) {
      skippedReviewSheetCount++;
      continue;
    }

    // Check if file has already been processed
    if (processedIds.has(fileId)) {
      alreadyProcessedCount++;
      continue;
    }

    // Add to new files queue
    newFiles.push(file);
  }

  // Detailed logging
  Logger.log('=== FILE PROCESSING STATISTICS ===');
  Logger.log(`Total files found in Drive: ${totalFilesFound}`);
  Logger.log(`Files already in spreadsheet: ${processedIds.size}`);
  Logger.log(`Files skipped (already processed): ${alreadyProcessedCount}`);
  Logger.log(`Review sheets skipped: ${skippedReviewSheetCount}`);
  Logger.log(`New files added to queue: ${newFiles.length}`);
  Logger.log(`Expected calculation: ${totalFilesFound} - ${alreadyProcessedCount} - ${skippedReviewSheetCount} = ${newFiles.length}`);
  Logger.log('===================================');

  return newFiles;
}

/**
 * Processes multiple files in parallel using simultaneous AI API calls.
 * This is the key function that enables true parallel processing.
 * @param {Array<string>} fileIds Array of file IDs to process in parallel
 * @param {Sheet} sheet The Google Sheet for writing results
 */
async function processFilesInParallel(fileIds, sheet) {
  Logger.log(`Starting parallel processing of ${fileIds.length} files...`);
  
  // Step 1: Extract content from all files (can be done in parallel)
  const fileData = [];
  for (const fileId of fileIds) {
    try {
      const file = DriveApp.getFileById(fileId);
      const fileType = file.getMimeType();
      let content = '';
      
      // Extract content based on file type
      switch (fileType) {
        case MimeType.GOOGLE_DOCS:
          content = extractDocContent(fileId);
          break;
        case MimeType.GOOGLE_SHEETS:
          content = extractSheetContent(fileId);
          break;
        case MimeType.GOOGLE_SLIDES:
          content = extractSlidesContent(fileId);
          break;
        default:
          Logger.log(`Skipping unsupported file type: ${fileType} for file: ${file.getName()}`);
          writeErrorToSheet(file, `File type ${fileType} is not supported for AI analysis`, sheet, 'UNSUPPORTED_FILE_TYPE');
          continue;
      }
      
      if (!content) {
        Logger.log(`No content extracted from file ${file.getName()} - flagging for deletion`);
        writeEmptyFileToSheet(file, 'Content extraction returned empty or failed - flagged for deletion', sheet);
        continue;
      }
      
      fileData.push({
        file: file,
        fileId: fileId,
        fileType: fileType,
        content: content,
        prompt: generateAIPrompt(file.getName(), fileType, content)
      });
      
    } catch (e) {
      Logger.log(`Error preparing file ${fileId}: ${e.toString()}`);
      try {
        const file = DriveApp.getFileById(fileId);
        writeErrorToSheet(file, `File preparation error: ${e.toString()}`, sheet, 'PROCESSING_ERROR');
      } catch (fileError) {
        Logger.log(`Could not write error for file ${fileId}: ${fileError.toString()}`);
      }
    }
  }
  
  if (fileData.length === 0) {
    Logger.log('No files to process in this batch');
    return;
  }
  
  // Step 2: Make parallel AI API calls using UrlFetchApp.fetchAll()
  Logger.log(`Making ${fileData.length} parallel AI API calls...`);
  const aiRequests = fileData.map(data => createAIRequest(data.prompt, data.fileId));
  
  try {
    const responses = UrlFetchApp.fetchAll(aiRequests);
    
    // Step 3: Process responses and write to sheet
    for (let i = 0; i < responses.length; i++) {
      const response = responses[i];
      const data = fileData[i];
      
      try {
        const aiResponse = parseAIResponse(response, data.fileId);
        
        if (aiResponse) {
          Logger.log(`AI response for ${data.file.getName()}: Suggested Name='${aiResponse.suggestedName}'`);
          writeToSheet(data.file, aiResponse, sheet, data.prompt);
        } else {
          Logger.log(`AI call failed for ${data.file.getName()}, writing error record`);
          writeErrorToSheet(data.file, 'AI analysis failed after retries', sheet, 'AI_ANALYSIS_FAILED');
        }
      } catch (e) {
        Logger.log(`Error processing AI response for ${data.file.getName()}: ${e.toString()}`);
        writeErrorToSheet(data.file, `AI response processing error: ${e.toString()}`, sheet, 'PROCESSING_ERROR');
      }
    }
    
    Logger.log(`Completed parallel processing of ${fileData.length} files`);
    
  } catch (e) {
    Logger.log(`Error in parallel AI calls: ${e.toString()}`);
    // Fallback to sequential processing for this batch
    for (const data of fileData) {
      try {
        processFile(data.file, sheet);
      } catch (fileError) {
        Logger.log(`Fallback processing failed for ${data.file.getName()}: ${fileError.toString()}`);
      }
    }
  }
}

/**
 * Processes a single file: extracts its content, sends it to the AI for analysis,
 * and records the results in the spreadsheet.
 * @param {File} file The Google Drive File object to process.
 * @param {Sheet} sheet The Google Sheet for writing results.
 */
function processFile(file, sheet) {
  Logger.log(`--- Processing File: ${file.getName()} (ID: ${file.getId()}) ---`);
  try {
    const fileId = file.getId();
    const fileType = file.getMimeType();
    let content = '';

    // Extract content based on the file's MIME type.
    switch (fileType) {
      case MimeType.GOOGLE_DOCS:
        content = extractDocContent(fileId);
        break;
      case MimeType.GOOGLE_SHEETS:
        content = extractSheetContent(fileId);
        break;
      case MimeType.GOOGLE_SLIDES:
        content = extractSlidesContent(fileId);
        break;
      default:
        Logger.log(`Skipping unsupported file type: ${fileType} for file: ${file.getName()}`);
        writeErrorToSheet(file, `File type ${fileType} is not supported for AI analysis`, sheet, 'UNSUPPORTED_FILE_TYPE');
        return; // Skip files that are not supported.
    }

    if (!content) {
      Logger.log(`No content extracted from file ${file.getName()}. Writing error record.`);
      writeErrorToSheet(file, 'Content extraction returned empty or failed', sheet, 'CONTENT_EXTRACTION_FAILED');
      return; // Skip if content extraction failed or returned empty.
    }

    const prompt = generateAIPrompt(file.getName(), fileType, content);
    const aiResponse = callAIWithValidation(prompt, fileId);

    // If the AI provides a valid response, write it to the review sheet.
    if (aiResponse) {
      Logger.log(`AI response for ${file.getName()}: Suggested Name='${aiResponse.suggestedName}'`);
      writeToSheet(file, aiResponse, sheet, prompt);
    } else {
      Logger.log(`AI call failed for ${file.getName()}, writing error record to spreadsheet`);
      // Write failed AI call to spreadsheet for user visibility
      writeErrorToSheet(file, 'AI analysis failed after retries', sheet, 'AI_ANALYSIS_FAILED');
    }
  } catch (e) {
    Logger.log(`Error processing file ${file.getName()}: ${e.toString()}`);
    // Write processing error to spreadsheet for user visibility
    writeErrorToSheet(file, `Processing error: ${e.toString()}`, sheet, 'PROCESSING_ERROR');
  }
  Logger.log(`--- Finished Processing File: ${file.getName()} ---`);
}


// ---------------------
// SECTION: SPREADSHEET OPERATIONS
// Functions for creating and interacting with the review spreadsheet.
// ---------------------

/**
 * Gets the review spreadsheet by name, or creates it if it doesn't exist.
 * If creating, it also sets up the headers.
 * @returns {Sheet} The 'Review' sheet object.
 */
function getOrCreateReviewSheet() {
  Logger.log('--- Getting or Creating Review Sheet ---');
  // Fallback to a default name to prevent errors if the config value is missing.
  const ssName = CONFIG.OUTPUT_SPREADSHEET_NAME || 'Drive Organization Review';
  let spreadsheet;
  const files = DriveApp.getFilesByName(ssName);

  if (files.hasNext()) {
    // If the sheet already exists, open it.
    spreadsheet = SpreadsheetApp.open(files.next());
  } else {
    // If it doesn't exist, create it.
    spreadsheet = SpreadsheetApp.create(ssName);
    // If a specific output folder is defined, move the new sheet there.
    if (CONFIG.OUTPUT_FOLDER_ID) {
      try {
        const outputFolder = DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID);
        const file = DriveApp.getFileById(spreadsheet.getId());
        outputFolder.addFile(file); // Add to new folder
        DriveApp.getRootFolder().removeFile(file); // Remove from root
        Logger.log(`Created review sheet in folder: ${outputFolder.getName()}`);
      } catch (e) {
        Logger.log(`Could not find or access output folder with ID ${CONFIG.OUTPUT_FOLDER_ID}. Sheet created in root. Error: ${e.toString()}`);
        showAlert(`Could not find the specified output folder. The review sheet was created in your main 'My Drive' instead.`);
      }
    }
  }

  // Get the specific 'Review' tab, or create it if it doesn't exist.
  let sheet = spreadsheet.getSheetByName('Review');
  if (!sheet) {
    sheet = spreadsheet.insertSheet('Review');
    const headers = [
      'Row ID', 'File ID', 'Current Name', 'File Type', 'File Link', 'Last Modified',
      'Size (KB)', 'Content Summary', 'Suggested Name',
      'Confidence Score', 'AI Core Subject', 'Is Shared', 'Status',
      'Error Message', 'Process Time (ms)', 'Processing Date/Time', 'Approve New Name?', 'User Notes', 'Flagged for Deletion'
    ];
    sheet.appendRow(headers);
    sheet.getRange('A1:S1').setFontWeight('bold'); // Make headers bold for main review tab (now includes Flagged for Deletion).
  }
  
  // Get the specific 'Debug' tab, or create it if it doesn't exist.
  let debugSheet = spreadsheet.getSheetByName('Debug');
  if (!debugSheet) {
    debugSheet = spreadsheet.insertSheet('Debug');
    const debugHeaders = [
      'Row ID', 'File ID', 'Current Name', 'Content Summary', 'Suggested Name', 'AI Thinking Process', 'Debug Prompt'
    ];
    debugSheet.appendRow(debugHeaders);
    debugSheet.getRange('A1:G1').setFontWeight('bold'); // Make headers bold for debug tab.
  }
  Logger.log('--- Finished Getting or Creating Review Sheet ---');
  return sheet;
}

/**
 * Writes a single row of AI analysis results to both the review and debug spreadsheets.
 * @param {File} file The processed file object.
 * @param {object} aiResponse The parsed JSON response from the AI.
 * @param {Sheet} sheet The 'Review' sheet object.
 * @param {string} debugPrompt The exact prompt sent to the AI model for debugging.
 */
function writeToSheet(file, aiResponse, sheet, debugPrompt = '') {
  Logger.log(`--- Writing to Review and Debug Sheets for File: ${file.getName()} ---`);
  
  // Validate AI response and provide defaults for missing fields
  if (!aiResponse || typeof aiResponse !== 'object') {
    Logger.log(`ERROR: Invalid AI response for ${file.getName()}: ${JSON.stringify(aiResponse)}`);
    writeErrorToSheet(file, 'Invalid AI response structure', sheet, 'AI_RESPONSE_INVALID');
    return;
  }
  
  // Provide safe defaults for missing fields
  const safeResponse = {
    summary: aiResponse.summary || 'No summary provided',
    suggestedName: aiResponse.suggestedName || file.getName(), // Fallback to original name
    confidence: aiResponse.confidence || 0,
    coreSubject: aiResponse.coreSubject || 'Unknown',
    thinkingProcess: aiResponse.thinkingProcess || 'No thinking process provided'
  };
  
  // Log any missing fields for debugging
  const missingFields = [];
  if (!aiResponse.suggestedName) missingFields.push('suggestedName');
  if (!aiResponse.summary) missingFields.push('summary');
  if (!aiResponse.coreSubject) missingFields.push('coreSubject');
  if (!aiResponse.thinkingProcess) missingFields.push('thinkingProcess');
  
  if (missingFields.length > 0) {
    Logger.log(`WARNING: AI response missing fields for ${file.getName()}: ${missingFields.join(', ')}`);
    Logger.log(`Full AI response: ${JSON.stringify(aiResponse)}`);
  }
  
  // NOTE: The check for duplicates is now handled in getFilesToProcess, so we don't need it here.
  const isShared = isFileShared(file);
  const processingTimestamp = new Date().toLocaleString();
  const rowId = sheet.getLastRow() + 1;
  
  // Apply year-prefixing logic for files older than 1 year
  let finalSuggestedName = safeResponse.suggestedName;
  const fileLastUpdated = file.getLastUpdated();
  const currentDate = new Date();
  const oneYearAgo = new Date(currentDate.getFullYear() - 1, currentDate.getMonth(), currentDate.getDate());
  
  if (fileLastUpdated < oneYearAgo) {
    const fileYear = fileLastUpdated.getFullYear();
    // Only add year prefix if it's not already there
    if (!finalSuggestedName.startsWith(fileYear.toString())) {
      finalSuggestedName = `${fileYear} - ${finalSuggestedName}`;
      Logger.log(`Added year prefix to old file: ${file.getName()} -> ${finalSuggestedName}`);
    }
  }
  
  // Write main data to Review tab (without AI Thinking Process and Debug Prompt)
  const reviewRowData = [
    rowId, // Row ID
    file.getId(),
    file.getName(),
    file.getMimeType().split('.').pop(), // e.g., 'document' from 'application/vnd.google-apps.document'
    file.getUrl(),
    file.getLastUpdated(),
    Math.round(file.getSize() / 1024), // Size in KB
    safeResponse.summary,
    finalSuggestedName, // Use the year-prefixed name if applicable
    safeResponse.confidence,
    safeResponse.coreSubject,
    isShared,
    'Pending', // Initial status
    '', // Placeholder for Error Message
    '', // Placeholder for Process Time
    processingTimestamp, // Processing Date/Time
    false, // 'Approve New Name?' checkbox, unchecked by default
    '', // Placeholder for User Notes
    false // Flagged for Deletion (false by default for normal files)
  ];
  sheet.appendRow(reviewRowData);
  
  // Write debug data to Debug tab
  const debugSheet = sheet.getParent().getSheetByName('Debug');
  if (debugSheet) {
    const debugRowData = [
      rowId, // Row ID (same as Review tab for cross-reference)
      file.getId(),
      file.getName(),
      safeResponse.summary,
      safeResponse.suggestedName,
      safeResponse.thinkingProcess,
      debugPrompt
    ];
    debugSheet.appendRow(debugRowData);
  }
  
  Logger.log(`--- Finished Writing to Review and Debug Sheets for File: ${file.getName()} ---`);
}

/**
 * Writes an empty file record to the spreadsheet and flags it for deletion.
 * @param {File} file The processed file object.
 * @param {string} message The message to record.
 * @param {Sheet} sheet The 'Review' sheet object.
 */
function writeEmptyFileToSheet(file, message, sheet) {
  Logger.log(`--- Writing Empty File Record for: ${file.getName()} (Flagged for Deletion) ---`);
  try {
    const isShared = file.getSharingAccess() !== DriveApp.Access.PRIVATE;
    const processingTimestamp = new Date().toLocaleString();
    const rowId = sheet.getLastRow() + 1;
    
    // Write empty file data to Review tab with deletion flag set to TRUE
    const reviewRowData = [
      rowId, // Row ID
      file.getId(),
      file.getName(),
      file.getMimeType().split('.').pop(), // e.g., 'document' from 'application/vnd.google-apps.document'
      file.getUrl(),
      file.getLastUpdated(),
      Math.round(file.getSize() / 1024), // Size in KB
      'EMPTY FILE - No content found', // Content Summary
      '', // Suggested Name (empty for empty files)
      0, // Confidence Score (0 for empty files)
      '', // AI Core Subject (empty for empty files)
      isShared,
      'EMPTY', // Status
      message, // Error Message with timestamp
      '', // Process Time
      processingTimestamp, // Processing Date/Time
      false, // 'Approve New Name?' checkbox
      'Empty file automatically flagged for deletion', // User Notes
      true // Flagged for Deletion (TRUE for empty files)
    ];
    sheet.appendRow(reviewRowData);
    
    // Write empty file data to Debug tab
    const debugSheet = sheet.getParent().getSheetByName('Debug');
    if (debugSheet) {
      const debugRowData = [
        rowId, // Row ID (same as Review tab for cross-reference)
        file.getId(),
        file.getName(),
        'EMPTY FILE - No content found', // Content Summary
        '', // Suggested Name (empty for empty files)
        '', // AI Thinking Process (empty for empty files)
        '' // Debug Prompt (empty for empty files)
      ];
      debugSheet.appendRow(debugRowData);
    }
    
    Logger.log(`--- Finished Writing Empty File Record for: ${file.getName()} (Flagged for Deletion) ---`);
  } catch (e) {
    Logger.log(`Failed to write empty file record for ${file.getName()}: ${e.toString()}`);
  }
}

/**
 * Writes an error record to both the review and debug spreadsheets for files that failed processing.
 * @param {File} file The processed file object.
 * @param {string} errorMessage The error message to record.
 * @param {Sheet} sheet The 'Review' sheet object.
 * @param {string} errorType Optional error type categorization.
 */
function writeErrorToSheet(file, errorMessage, sheet, errorType = 'PROCESSING_ERROR') {
  Logger.log(`--- Writing Error to Review and Debug Sheets for File: ${file.getName()} ---`);
  try {
    const isShared = file.getSharingAccess() !== DriveApp.Access.PRIVATE;
    const timestamp = new Date().toISOString();
    
    // Enhanced error categorization
    let detailedErrorMsg = errorMessage;
    if (errorType === 'AI_ANALYSIS_FAILED') {
      detailedErrorMsg = `AI Analysis Failed: ${errorMessage} [${timestamp}]`;
    } else if (errorType === 'CONTENT_EXTRACTION_FAILED') {
      detailedErrorMsg = `Content Extraction Failed: ${errorMessage} [${timestamp}]`;
    } else if (errorType === 'UNSUPPORTED_FILE_TYPE') {
      detailedErrorMsg = `Unsupported File Type: ${file.getMimeType()} [${timestamp}]`;
    } else {
      detailedErrorMsg = `${errorMessage} [${timestamp}]`;
    }
    
    const processingTimestamp = new Date().toLocaleString();
    const rowId = sheet.getLastRow() + 1;
    
    // Write error data to Review tab (without AI Thinking Process and Debug Prompt)
    const reviewRowData = [
      rowId, // Row ID
      file.getId(),
      file.getName(),
      file.getMimeType().split('.').pop(), // e.g., 'document' from 'application/vnd.google-apps.document'
      file.getUrl(),
      file.getLastUpdated(),
      Math.round(file.getSize() / 1024), // Size in KB
      `Error during processing (${errorType})`, // Content Summary with error type
      '', // Suggested Name (empty for errors)
      0, // Confidence Score (0 for errors)
      '', // AI Core Subject (empty for errors)
      isShared,
      'ERROR', // Status
      detailedErrorMsg, // Enhanced Error Message with timestamp
      '', // Process Time
      processingTimestamp, // Processing Date/Time
      false, // 'Approve New Name?' checkbox
      `Retry available - use 'Reprocess Error Rows' function`, // User Notes with helpful info
      false // Flagged for Deletion (false by default for error files)
    ];
    sheet.appendRow(reviewRowData);
    
    // Write error data to Debug tab
    const debugSheet = sheet.getParent().getSheetByName('Debug');
    if (debugSheet) {
      const debugRowData = [
        rowId, // Row ID (same as Review tab for cross-reference)
        file.getId(),
        file.getName(),
        `Error during processing (${errorType})`, // Content Summary with error type
        '', // Suggested Name (empty for errors)
        '', // AI Thinking Process (empty for errors)
        '' // Debug Prompt (empty for errors)
      ];
      debugSheet.appendRow(debugRowData);
    }
    
    Logger.log(`--- Finished Writing Error to Review and Debug Sheets for File: ${file.getName()} (${errorType}) ---`);
  } catch (e) {
    Logger.log(`Failed to write error record for ${file.getName()}: ${e.toString()}`);
  }
}

/**
 * Deletes all files that are flagged for deletion and updates their status to DELETED.
 */
function deleteFlaggedFiles() {
  Logger.log('--- Starting Deletion of Flagged Files ---');
  const sheet = getOrCreateReviewSheet();
  const dataRange = sheet.getDataRange();
  const data = dataRange.getValues();
  const headers = data.shift(); // Remove header row

  const flaggedForDeletionCol = headers.indexOf('Flagged for Deletion');
  const statusCol = headers.indexOf('Status');
  const fileIdCol = headers.indexOf('File ID');
  const currentNameCol = headers.indexOf('Current Name');

  if (flaggedForDeletionCol === -1) {
    showAlert('Error: Could not find the "Flagged for Deletion" column.');
    return;
  }

  // Find all files flagged for deletion
  const filesToDelete = [];
  data.forEach((row, index) => {
    const flaggedForDeletion = row[flaggedForDeletionCol];
    const currentStatus = row[statusCol];
    const fileId = row[fileIdCol];
    const fileName = row[currentNameCol];

    // Only process rows that are flagged for deletion AND not already deleted
    if (flaggedForDeletion === true && currentStatus !== 'DELETED') {
      filesToDelete.push({
        rowIndex: index + 2, // +2 because we removed header and index is 0-based
        fileId: fileId,
        fileName: fileName
      });
    }
  });

  if (filesToDelete.length === 0) {
    showAlert('No files are currently flagged for deletion');
    return;
  }

  // Confirm deletion with user
  const fileList = filesToDelete.slice(0, 5).map(f => f.fileName).join('\n');
  const moreFiles = filesToDelete.length > 5 ? `\n...and ${filesToDelete.length - 5} more` : '';
  const confirmed = showConfirmation(
    `Found ${filesToDelete.length} files flagged for deletion. This action cannot be undone.\n\nFiles to delete:\n${fileList}${moreFiles}\n\nContinue with deletion?`,
    'Delete Flagged Files'
  );

  if (!confirmed) {
    Logger.log('User cancelled file deletion');
    return;
  }

  Logger.log(`Proceeding to delete ${filesToDelete.length} flagged files`);
  let successCount = 0;
  let failCount = 0;

  filesToDelete.forEach((fileInfo, index) => {
    try {
      Logger.log(`Deleting ${index + 1}/${filesToDelete.length}: ${fileInfo.fileName} (${fileInfo.fileId})`);
      
      // Delete the file from Google Drive
      const file = DriveApp.getFileById(fileInfo.fileId);
      file.setTrashed(true); // Move to trash instead of permanent deletion
      
      // Update the status in the spreadsheet
      sheet.getRange(fileInfo.rowIndex, statusCol + 1).setValue('DELETED');
      
      successCount++;
      Logger.log(`Successfully deleted: ${fileInfo.fileName}`);
      
    } catch (e) {
      Logger.log(`Failed to delete ${fileInfo.fileName}: ${e.toString()}`);
      // Update status to show deletion failed
      try {
        sheet.getRange(fileInfo.rowIndex, statusCol + 1).setValue(`DELETE_FAILED: ${e.message}`);
      } catch (sheetError) {
        Logger.log(`Could not update status for ${fileInfo.fileName}: ${sheetError.toString()}`);
      }
      failCount++;
    }
    
    // Add small delay to prevent overwhelming the API
    Utilities.sleep(200);
  });

  const message = `File deletion complete!\n\nSuccessfully deleted: ${successCount}\nFailed to delete: ${failCount}\n\nDeleted files have been moved to your Google Drive trash.`;
  showAlert(message);
  Logger.log('--- Finished Deletion of Flagged Files ---');
}

/**
 * Reprocesses the 'Shared' column for all files in the Review sheet.
 * This updates the sharing status using the improved isFileShared() function
 * without affecting any other data in the spreadsheet.
 */
function reprocessSharedColumn() {
  // Load configuration to ensure we have the correct settings
  loadConfiguration();
  
  // Get the target spreadsheet name from configuration
  const targetSpreadsheetName = CONFIG.OUTPUT_SPREADSHEET_NAME || 'Drive Organization Review';
  
  // Find the specific spreadsheet by name
  const files = DriveApp.getFilesByName(targetSpreadsheetName);
  if (!files.hasNext()) {
    showAlert(`Error: Could not find spreadsheet named "${targetSpreadsheetName}". Please make sure the spreadsheet exists.`);
    return;
  }
  
  // Open the target spreadsheet
  const spreadsheet = SpreadsheetApp.open(files.next());
  const sheet = spreadsheet.getSheetByName('Review');
  
  if (!sheet) {
    showAlert(`Error: Could not find 'Review' sheet in spreadsheet "${targetSpreadsheetName}".`);
    return;
  }
  
  // Show info about which spreadsheet will be processed
  const spreadsheetUrl = spreadsheet.getUrl();
  const infoMessage = `Reprocessing Started\n\nReady to reprocess the 'Shared' column in:\n\nSpreadsheet: ${targetSpreadsheetName}\nSheet: Review\nURL: ${spreadsheetUrl}\n\nProcessing will begin now...`;
  
  showAlert(infoMessage);
  Logger.log(`Starting reprocessing of shared column in: ${targetSpreadsheetName}`);
  Logger.log(`Spreadsheet URL: ${spreadsheetUrl}`);
  
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) {
    showAlert('No data found in the Review sheet to reprocess.');
    return;
  }
  
  // Get headers to find the correct columns
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const fileIdCol = headers.indexOf('File ID');
  const sharedCol = headers.indexOf('Is Shared');
  const currentNameCol = headers.indexOf('Current Name');
  
  if (fileIdCol === -1 || sharedCol === -1) {
    showAlert(`Error: Could not find required columns. Found headers: ${headers.join(', ')}`);
    return;
  }
  
  // Get all data
  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  
  let processedCount = 0;
  let errorCount = 0;
  const errors = [];
  
  Logger.log(`Starting to reprocess shared column for ${data.length} files...`);
  
  data.forEach((row, index) => {
    const fileId = row[fileIdCol];
    const currentName = row[currentNameCol] || 'Unknown';
    
    if (!fileId) {
      Logger.log(`Skipping row ${index + 2}: No File ID`);
      return;
    }
    
    try {
      const file = DriveApp.getFileById(fileId);
      const isShared = isFileShared(file);
      
      // Update the shared column (add 1 because arrays are 0-indexed but sheets are 1-indexed)
      sheet.getRange(index + 2, sharedCol + 1).setValue(isShared);
      
      processedCount++;
      Logger.log(`Updated row ${index + 2}: ${currentName} - Shared: ${isShared}`);
      
    } catch (error) {
      errorCount++;
      const errorMsg = `Row ${index + 2} (${currentName}): ${error.toString()}`;
      errors.push(errorMsg);
      Logger.log(`ERROR: ${errorMsg}`);
    }
  });
  
  // Show completion message
  let message = `Reprocessing complete!\n\n`;
  message += `Successfully updated: ${processedCount} files\n`;
  if (errorCount > 0) {
    message += `Errors encountered: ${errorCount} files\n\n`;
    message += `First few errors:\n${errors.slice(0, 3).join('\n')}`;
    if (errors.length > 3) {
      message += `\n... and ${errors.length - 3} more errors (check logs for details)`;
    }
  }
  
  showAlert(message);
  Logger.log(`Reprocessing summary: ${processedCount} updated, ${errorCount} errors`);
}

/**
 * Scans the 'Review' sheet and applies any changes that have been approved by the user
 * (i.e., where the 'Approve New Name?' checkbox is ticked).
 * Smart logic: If both 'Approve New Name?' and 'Flagged for Deletion' are true,
 * the file will be deleted instead of renamed.
 */
function applyApprovedChanges() {
  Logger.log('--- Applying Approved Changes ---');
  const sheet = getOrCreateReviewSheet();
  const dataRange = sheet.getDataRange();
  const data = dataRange.getValues();
  const headers = data.shift(); // Remove header row

  const approveNameCol = headers.indexOf('Approve New Name?');
  const statusCol = headers.indexOf('Status');
  const flaggedForDeletionCol = headers.indexOf('Flagged for Deletion');

  if (approveNameCol === -1) {
    showAlert('Error: Could not find the "Approve New Name?" column.');
    return;
  }

  data.forEach((row, index) => {
    const approveName = row[approveNameCol];
    const currentStatus = row[statusCol];
    const flaggedForDeletion = row[flaggedForDeletionCol];

    // Process rows that are approved AND either:
    // 1. Have status 'Pending' (normal case)
    // 2. Are flagged for deletion and not already deleted (handles EMPTY files)
    const shouldProcess = approveName && (
      currentStatus === 'Pending' || 
      (flaggedForDeletion === true && currentStatus !== 'DELETED' && !currentStatus.startsWith('DELETE_FAILED'))
    );
    
    if (shouldProcess) {
      const fileId = row[headers.indexOf('File ID')];
      const currentName = row[headers.indexOf('Current Name')];
      const suggestedName = row[headers.indexOf('Suggested Name')];

      try {
        Logger.log(`Applying changes for row ${index + 2}: ${currentName}`);
        const file = DriveApp.getFileById(fileId);

        // Smart logic: If both approved for rename AND flagged for deletion, delete instead of rename
        if (flaggedForDeletion === true) {
          Logger.log(`File ${currentName} is flagged for deletion - deleting instead of renaming`);
          file.setTrashed(true); // Move to trash
          sheet.getRange(index + 2, statusCol + 1).setValue('DELETED');
        } else if (suggestedName && suggestedName !== currentName) {
          // Only rename if not flagged for deletion
          file.setName(suggestedName);
          sheet.getRange(index + 2, statusCol + 1).setValue('Renamed');
        }

      } catch (e) {
        Logger.log(`Error applying changes for ${currentName}: ${e.toString()}`);
        sheet.getRange(index + 2, statusCol + 1).setValue(`Error: ${e.message}`);
      }
    }
  });

  Logger.log('--- Finished Applying Approved Changes ---');
}



// SECTION: CONTENT EXTRACTION
// Functions to get text content from different Google file types.
// ---------------------

/** Extracts text from a Google Doc. */
function extractDocContent(fileId) {
  try {
    const doc = DocumentApp.openById(fileId);
    const content = doc.getBody().getText();
    return content.substring(0, MEMORY_LIMITS.MAX_CONTENT_LENGTH);
  } catch (e) {
    Logger.log(`Error extracting content from doc ${fileId}: ${e.toString()}`);
    return ''; // Return empty string instead of undefined
  }
}

/** Extracts a sample of data from a Google Sheet. */
function extractSheetContent(fileId) {
  try {
    const spreadsheet = SpreadsheetApp.openById(fileId);
    const sheets = spreadsheet.getSheets();
    if (sheets.length === 0) {
      Logger.log(`No sheets found in spreadsheet ${fileId}`);
      return '';
    }
    const sheet = sheets[0]; // Sample from the first sheet only.
    const range = sheet.getDataRange();
    if (range.getNumRows() === 0) {
      Logger.log(`No data found in sheet ${fileId}`);
      return '';
    }
    const values = range.getValues();
    // Convert the sample data to a JSON string to preserve structure.
    return JSON.stringify(values.slice(0, MEMORY_LIMITS.MAX_SHEET_ROWS_SAMPLE))
               .substring(0, MEMORY_LIMITS.MAX_CONTENT_LENGTH);
  } catch (e) {
    Logger.log(`Error extracting sheet content for ${fileId}: ${e.toString()}`);
    return ''; // Return empty string instead of null
  }
}

/** Extracts text from a Google Slides presentation. */
function extractSlidesContent(fileId) {
  try {
    const presentation = SlidesApp.openById(fileId);
    const slides = presentation.getSlides();
    if (slides.length === 0) {
      Logger.log(`No slides found in presentation ${fileId}`);
      return '';
    }
    let fullText = '';
    slides.slice(0, MEMORY_LIMITS.MAX_SLIDES_SAMPLE).forEach(slide => {
      slide.getShapes().forEach(shape => {
        if (shape.getText()) {
          fullText += shape.getText().asString() + '\n';
        }
      });
    });
    return fullText.substring(0, MEMORY_LIMITS.MAX_CONTENT_LENGTH);
  } catch (e) {
    Logger.log(`Error extracting slides content for ${fileId}: ${e.toString()}`);
    return ''; // Return empty string instead of null
  }
}


// ---------------------
// SECTION: AI INTEGRATION
// Functions for interacting with the OpenAI API.
// ---------------------

/**
 * Generates the prompt to be sent to the AI, including the file content and organization schema.
 * @param {string} fileName The name of the file.
 * @param {string} fileType The MIME type of the file.
 * @param {string} content The extracted text content of the file.
 * @returns {string} The formatted prompt string.
 */
function generateAIPrompt(fileName, fileType, content) {
  const fileTypePrefixes = [
    'Prompt', 'Shared Context Doc', 'Book', 'Feedback', 'Template', 'Guide', 'Newsletter', 'Training', 'Announcement', 'Deep Research',
    'Memo', 'Strategy', 'PRD', 'Meeting Notes', 'Report', 'Plan', 'Proposal', 'Draft', 'Transcript', 'Quick Note',
    'Sheet', 'Misc'
  ];

  // Define the JSON structure as a JavaScript object to avoid syntax errors.
  const jsonFormat = {
    thinkingProcess: "First, I identified the core subject. Then, I extracted all descriptive metadata from the original title into the preservedMetadata array. Finally, I combined the file type, subject, and all metadata to form the new suggestedName.",
    coreSubject: "The main topic of the file, e.g., 'GenAI Ready'",
    preservedMetadata: ["List", "of", "all", "descriptive", "details"],
    suggestedName: "Type - Core Subject (All, Metadata, Included)",
    confidence: 0.9,
    isQuickNote: false,
    summary: "A brief summary of the file's content, up to 200 characters.",
    isFormLinked: false,
    formCoordinationNote: "Not applicable"
  };

  // Check if this might be a Google Form response sheet
  const isLikelyFormSheet = detectFormLinkedSheet(fileName, content);
  const formContext = isLikelyFormSheet ? getFormContext(fileName, content) : null;
  
  let prompt = `You are an expert file renaming assistant. Analyze the following file and suggest an improved filename.

File Details:
- Current Name: "${fileName}"
- File Type: ${fileType}
- Content Preview: ${content.substring(0, 1000)}...`;

  // Add Form-specific context if detected
  if (isLikelyFormSheet && formContext) {
    prompt += `

🔗 GOOGLE FORM DETECTION:
This appears to be a Google Form response sheet.
- Form Context: ${formContext.context}
- Response Pattern: ${formContext.pattern}
- Suggested Coordination: Keep naming consistent with associated form`;
  }

  prompt += `

🚨 CRITICAL FILE NAMING REQUIREMENTS 🚨

**🚫 ABSOLUTELY FORBIDDEN PREFIXES - NEVER USE THESE:**
• "DOCUMENT - " ❌ FORBIDDEN!
• "Document - " ❌ FORBIDDEN!
• "Doc - " ❌ FORBIDDEN!
• "Spreadsheet - " ❌ FORBIDDEN!
• "Excel - " ❌ FORBIDDEN!
• "Data - " ❌ FORBIDDEN!
• "Table - " ❌ FORBIDDEN!

**STEP 1 - MANDATORY PREFIX SELECTION:**
You MUST start every filename with EXACTLY ONE of these prefixes followed by " - " (space-hyphen-space):

📄 DOCUMENT TYPES:
• "Prompt - " (for AI prompts)
• "Shared Context Doc - " (for shared documentation - only use if contained in original file name)
• "Book - " (for books/long-form content)
• "Feedback - " (for feedback documents)
• "Template - " (for templates)
• "Guide - " (for guides/instructions)
• "Newsletter - " (for newsletters)
• "Training - " (for training materials)
• "Announcement - " (for announcements)
• "Deep Research - " (for research documents)
• "Memo - " (for memos)
• "Strategy - " (for strategy documents)
• "PRD - " (for product requirement documents)
• "Meeting Notes - " (for meeting notes)
• "Report - " (for reports)
• "Plan - " (for plans)
• "Proposal - " (for proposals)
• "Draft - " (for draft documents)
• "Transcript - " (for transcripts)
• "Quick Note - " (for quick notes, use for random notes that do not have much context, like a post-it or an area to paste text temporarily)

📊 SPREADSHEET TYPES:
• "Sheet - " (for ALL Google Sheets/spreadsheets - NO EXCEPTIONS)

🚫 FORBIDDEN FOR SPREADSHEETS:
• NEVER use "Spreadsheet - " (THIS IS WRONG!)
• NEVER use "Excel - " (THIS IS WRONG!)
• NEVER use "Data - " (THIS IS WRONG!)
• NEVER use "Table - " (THIS IS WRONG!)
• ONLY "Sheet - " is allowed for spreadsheets!

CRITICAL: If original filename is "Untitled Document" do not include "Document" in the suggest Name.

🎯 PRESENTATION TYPES:
• "Slides - " (for Google Slides/presentations)

📋 FORM TYPES:
• "Form - " (for Google Forms)

❓ OTHER:
• "Misc - " (only if no other category fits)

**🚨 ABSOLUTE CRITICAL RULES 🚨**
1. 🚫 NEVER EVER use "DOCUMENT - ", "Document - ", or "Doc - " as prefixes! These are FORBIDDEN!
2. ⚠️ SPREADSHEET RULE: If fileType contains "spreadsheet" or "sheet", you MUST use "Sheet - " prefix. NEVER "Spreadsheet - "!
3. ⚠️ DOCUMENT RULE: If fileType contains "document" or "doc", you MUST use one of the specific document type prefixes (Prompt, Report, Memo, etc.). NEVER generic document prefixes!
4. You cannot create new prefixes - only use the ones from the approved list above
5. The format is always: [APPROVED PREFIX] - [CORE SUBJECT] [METADATA]
6. Before finalizing your response, double-check: Does your suggestedName start with an APPROVED prefix (NOT a forbidden one)?
7. Examples:
   - ✅ "Sheet - College Expenses Budget Tracker (2024 Q1)" (CORRECT for spreadsheets)
   - ✅ "Report - AI Tools and Integrations Examples" (CORRECT for documents)
   - ❌ "Spreadsheet - Budget" (WRONG! Use "Sheet - " instead)
   - ❌ "DOCUMENT - AI Tools and Integrations Examples" (ABSOLUTELY FORBIDDEN!)
   - ❌ "Document - GenAI Platform Integration" (ABSOLUTELY FORBIDDEN!)
   - ❌ "Budget Tracker Sheet" (WRONG! Missing prefix format)

**STEP 2 - CONTENT ANALYSIS:**
Analyze the file content and original name to:
1. Identify the core subject/topic
2. Extract ALL descriptive metadata (dates, versions, status, etc.)
3. Preserve every important detail from the original filename

**STEP 3 - FILENAME CONSTRUCTION:**
Combine: [REQUIRED PREFIX] - [CORE SUBJECT] [ALL METADATA]

Naming Guidelines:
- Keep names under ${CONFIG.MAX_FILENAME_LENGTH} characters
- Use clear, descriptive names
- Include key metadata (dates, versions, etc.)
- Follow consistent naming patterns
- Avoid special characters except hyphens and underscores

**🔍 FINAL VALIDATION CHECKLIST:**
Before providing your JSON response, verify:
1. ✅ Is this a spreadsheet? If YES, does suggestedName start with "Sheet - "?
2. ✅ Is this a document? If YES, does suggestedName start with a specific document type prefix (NOT "DOCUMENT - " or "Document - ")?
3. ✅ Does the prefix match EXACTLY one from the approved list?
4. ✅ Is the format: [PREFIX] - [CORE SUBJECT] [METADATA]?
5. ✅ Are all JSON fields filled out correctly?

**If any check fails, fix it before responding!**

Please provide a JSON response with the following structure:
${JSON.stringify(jsonFormat, null, 2)}

`;

  // Add Form-specific naming guidelines
  if (isLikelyFormSheet) {
    prompt += `

📋 FORM-LINKED SHEET GUIDELINES:
- Include "Responses" or "Data" in the name to indicate it's form-linked
- Consider adding form creation date or purpose
- Maintain naming consistency for easy identification
- Example: "Sheet - Customer Feedback Responses (2024)" for a customer feedback form`;
  }
  
  return prompt;
}

/**
 * Detects if a Google Sheet is likely linked to a Google Form based on filename and content patterns.
 * @param {string} fileName - The name of the file
 * @param {string} content - The content of the sheet
 * @returns {boolean} True if likely a form response sheet
 */
function detectFormLinkedSheet(fileName, content) {
  // Common indicators in filename
  const formKeywords = [
    'response', 'responses', 'form response', 'form data',
    'survey', 'feedback', 'registration', 'sign up', 'signup',
    'application', 'questionnaire', 'poll', 'quiz'
  ];
  
  const fileNameLower = fileName.toLowerCase();
  const hasFormKeyword = formKeywords.some(keyword => fileNameLower.includes(keyword));
  
  // Common indicators in content (first few rows typically contain form headers)
  const contentLower = content.toLowerCase();
  const formContentIndicators = [
    'timestamp', 'email address', 'submitted at', 'response id',
    'form response', 'google forms', 'respondent', 'submission'
  ];
  
  const hasFormContent = formContentIndicators.some(indicator => contentLower.includes(indicator));
  
  // Check for typical form response patterns (timestamp + email columns)
  const hasTimestampPattern = /timestamp|submitted|date.*time/i.test(content);
  const hasEmailPattern = /email.*address|respondent.*email/i.test(content);
  
  return hasFormKeyword || hasFormContent || (hasTimestampPattern && hasEmailPattern);
}

/**
 * Provides context about a detected Google Form-linked sheet.
 * @param {string} fileName - The name of the file
 * @param {string} content - The content of the sheet
 * @returns {Object} Context information about the form
 */
function getFormContext(fileName, content) {
  const context = {
    context: '',
    pattern: '',
    coordinationAdvice: ''
  };
  
  // Analyze filename for context
  const fileNameLower = fileName.toLowerCase();
  
  if (fileNameLower.includes('survey')) {
    context.context = 'Survey/Research Data Collection';
    context.coordinationAdvice = 'Consider naming both form and sheet with "Survey" prefix and same topic identifier';
  } else if (fileNameLower.includes('feedback')) {
    context.context = 'Feedback Collection';
    context.coordinationAdvice = 'Use "Feedback" in both form and sheet names with consistent subject matter';
  } else if (fileNameLower.includes('registration') || fileNameLower.includes('signup')) {
    context.context = 'Registration/Sign-up Process';
    context.coordinationAdvice = 'Include event/service name in both form and sheet for clarity';
  } else if (fileNameLower.includes('application')) {
    context.context = 'Application Process';
    context.coordinationAdvice = 'Use consistent naming with application type and period/year';
  } else {
    context.context = 'Form Response Collection';
    context.coordinationAdvice = 'Maintain consistent naming between form and response sheet';
  }
  
  // Analyze content patterns
  const contentLower = content.toLowerCase();
  if (contentLower.includes('timestamp')) {
    context.pattern = 'Standard form with timestamp tracking';
  } else if (contentLower.includes('email')) {
    context.pattern = 'Form collecting contact information';
  } else {
    context.pattern = 'Custom form structure';
  }
  
  return context;
}

/**
// SECTION: AI CALLING FUNCTIONS
// Handles all interactions with external AI APIs.
// ---------------------

/**
 * Diagnostic function to test AI configuration and connection.
 * Call this from the Apps Script editor to troubleshoot AI issues.
 */
function testAIConfiguration() {
  Logger.log('=== AI CONFIGURATION DIAGNOSTIC ===');
  
  try {
    // Test configuration loading
    const config = getAiConfig();
    Logger.log(`Provider: ${config.provider}`);
    Logger.log(`Model: ${config.model}`);
    Logger.log(`API Key present: ${config.apiKey ? 'Yes (length: ' + config.apiKey.length + ')' : 'No'}`);
    
    if (!config.apiKey) {
      Logger.log('ERROR: No API key found. Please check your configuration.');
      return;
    }
    
    // Test simple AI call
    Logger.log('Testing simple AI call...');
    const testPrompt = 'Please respond with a simple JSON object: {"test": "success", "message": "AI connection working"}';
    
    let response;
    if (config.provider === 'gemini') {
      response = _callGemini(testPrompt);
    } else {
      response = _callOpenAI(testPrompt);
    }
    
    if (response) {
      Logger.log('SUCCESS: AI connection test passed');
      Logger.log(`Response: ${JSON.stringify(response)}`);
    } else {
      Logger.log('ERROR: AI connection test failed - no response received');
    }
    
  } catch (error) {
    Logger.log(`ERROR: AI diagnostic failed: ${error.toString()}`);
    Logger.log(`Error details: ${JSON.stringify(error)}`);
  }
  
  Logger.log('=== END DIAGNOSTIC ===');
}

/**
 * Gets the active AI configuration based on the provider specified in the settings.
 * @returns {{apiKey: string, model: string, provider: string}}
 */
function getAiConfig() {
  // Ensure configuration is loaded before accessing CONFIG
  if (Object.keys(CONFIG).length === 0) {
    loadConfiguration();
  }
  
  const provider = CONFIG.AI_PROVIDER;
  if (provider === 'gemini') {
    return {
      apiKey: CONFIG.GEMINI_API_KEY,
      model: CONFIG.GEMINI_MODEL,
      provider: 'gemini'
    };
  }
  // Default to OpenAI
  return {
    apiKey: CONFIG.OPENAI_API_KEY,
    model: CONFIG.OPENAI_MODEL,
    provider: 'openai'
  };
}

/**
 * Validates that an AI response contains all required fields.
 * @param {object} aiResponse - The AI response to validate.
 * @returns {object} Object with isValid boolean and missingFields array.
 */
function validateAIResponse(aiResponse) {
  const requiredFields = ['suggestedName', 'summary', 'confidence', 'coreSubject', 'thinkingProcess'];
  const missingFields = [];
  
  if (!aiResponse || typeof aiResponse !== 'object') {
    return { isValid: false, missingFields: ['entire response'], error: 'Response is not a valid object' };
  }
  
  for (const field of requiredFields) {
    if (!aiResponse[field] || aiResponse[field] === 'undefined' || aiResponse[field] === undefined) {
      missingFields.push(field);
    }
  }
  
  // Special validation for suggestedName - it's the most critical field
  if (!aiResponse.suggestedName || aiResponse.suggestedName === 'undefined' || aiResponse.suggestedName.trim() === '') {
    if (!missingFields.includes('suggestedName')) {
      missingFields.push('suggestedName');
    }
  }
  
  return {
    isValid: missingFields.length === 0,
    missingFields: missingFields,
    error: missingFields.length > 0 ? `Missing required fields: ${missingFields.join(', ')}` : null
  };
}

/**
 * Calls AI with validation and retry logic for malformed responses.
 * @param {string} prompt - The prompt to send to the AI.
 * @param {string} fileId - The ID of the file being processed, used for caching.
 * @param {number} validationRetryCount - Current validation retry attempt.
 * @returns {object|null} The validated AI response or null on failure.
 */
function callAIWithValidation(prompt, fileId, validationRetryCount = 0) {
  const maxRetries = CONFIG.AI_RESPONSE_MAX_RETRIES || 3;
  const retryDelay = CONFIG.AI_RESPONSE_RETRY_DELAY_MS || 1500;
  
  Logger.log(`--- Calling AI with validation for ${fileId} (validation attempt ${validationRetryCount + 1}/${maxRetries + 1}) ---`);
  
  // Call the base AI function
  const aiResponse = callAI(prompt, fileId);
  
  if (!aiResponse) {
    Logger.log(`AI call failed completely for ${fileId}`);
    return null;
  }
  
  // Validate the response
  const validation = validateAIResponse(aiResponse);
  
  if (validation.isValid) {
    Logger.log(`AI response validation passed for ${fileId}`);
    return aiResponse;
  }
  
  // Response is invalid - log details and retry if attempts remain
  Logger.log(`AI response validation failed for ${fileId}: ${validation.error}`);
  Logger.log(`Full AI response: ${JSON.stringify(aiResponse)}`);
  
  if (validationRetryCount < maxRetries) {
    Logger.log(`Retrying AI call due to validation failure (attempt ${validationRetryCount + 1}/${maxRetries + 1})`);
    
    // Add delay between retries
    Utilities.sleep(retryDelay);
    
    // Clear cache for this file to force a fresh AI call
    const cache = CacheService.getScriptCache();
    const cacheKey = `ai_${CONFIG.AI_PROVIDER}_${fileId}`;
    cache.remove(cacheKey);
    
    // Retry with incremented counter
    return callAIWithValidation(prompt, fileId, validationRetryCount + 1);
  }
  
  // All validation retries exhausted
  Logger.log(`AI response validation failed permanently for ${fileId} after ${maxRetries + 1} attempts`);
  return null;
}

/**
 * Routes the AI call to the appropriate provider (OpenAI or Gemini) with retry mechanism and rate limiting.
 * @param {string} prompt - The prompt to send to the AI.
 * @param {string} fileId - The ID of the file being processed, used for caching.
 * @param {number} retryCount - Current retry attempt (internal use).
 * @returns {object|null} The parsed JSON response from the AI or null on failure.
 */
function callAI(prompt, fileId, retryCount = 0) {
  // Validate inputs
  if (!prompt || typeof prompt !== 'string' || prompt.trim().length === 0) {
    Logger.log('Invalid prompt provided to callAI');
    return null;
  }
  
  const MAX_RETRIES = 3;
  const RETRY_DELAY_MS = 2000; // 2 seconds between retries
  const RATE_LIMIT_DELAY_MS = 100; // Reduced from 1000ms to 100ms for better throughput
  const cache = CacheService.getScriptCache();
  // Add provider to cache key to avoid conflicts if user switches providers
  const cacheKey = `ai_${CONFIG.AI_PROVIDER}_${fileId}`;
  if (CONFIG.ENABLE_CACHING) {
    const cached = cache.get(cacheKey);
    if (cached) {
      Logger.log(`Using cached AI response for ${fileId}`);
      return JSON.parse(cached);
    }
  }

  // Rate limiting - add delay between API calls
  if (retryCount === 0) {
    Utilities.sleep(RATE_LIMIT_DELAY_MS);
  }

  const { provider } = getAiConfig();
  let aiResponse;
  let lastError = null;

  try {
    if (provider === 'gemini') {
      aiResponse = _callGemini(prompt);
    } else {
      aiResponse = _callOpenAI(prompt);
    }

    if (aiResponse) {
      if (CONFIG.ENABLE_CACHING) {
        cache.put(cacheKey, JSON.stringify(aiResponse), CONFIG.CACHE_DURATION_SECONDS);
      }
      if (retryCount > 0) {
        Logger.log(`AI call succeeded on retry ${retryCount} for fileId: ${fileId}`);
      }
      return aiResponse;
    }
  } catch (error) {
    lastError = error;
    Logger.log(`AI call attempt ${retryCount + 1} failed for fileId: ${fileId}: ${error.toString()}`);
    Logger.log(`Error details - Provider: ${provider}, Prompt length: ${prompt.length}, Error type: ${error.name}`);
    
    // Log specific error details for debugging
    if (error.toString().includes('API key')) {
      Logger.log('ERROR: API key issue detected. Check your API key configuration.');
    } else if (error.toString().includes('quota') || error.toString().includes('rate')) {
      Logger.log('ERROR: Rate limiting or quota exceeded. Consider reducing batch size or adding delays.');
    } else if (error.toString().includes('timeout')) {
      Logger.log('ERROR: Request timeout. Network or API response time issue.');
    } else if (error.toString().includes('JSON') || error.toString().includes('parse')) {
      Logger.log('ERROR: JSON parsing issue. AI returned malformed response.');
    }
  }

  // If we reach here, the AI call failed
  if (retryCount < MAX_RETRIES) {
    Logger.log(`Retrying AI call for fileId: ${fileId} (attempt ${retryCount + 1}/${MAX_RETRIES + 1})`);
    Utilities.sleep(RETRY_DELAY_MS * (retryCount + 1)); // Exponential backoff
    return callAI(prompt, fileId, retryCount + 1);
  }

  // All retries exhausted
  const errorMsg = lastError ? lastError.toString() : 'Unknown error';
  Logger.log(`AI call failed permanently for fileId: ${fileId} using provider: ${provider} after ${MAX_RETRIES + 1} attempts. Last error: ${errorMsg}`);
  return null;
}

/**
 * Creates an AI API request object for use with UrlFetchApp.fetchAll()
 * @param {string} prompt - The prompt to send to the AI
 * @param {string} fileId - The file ID for caching purposes
 * @returns {object} Request object for UrlFetchApp.fetchAll()
 */
function createAIRequest(prompt, fileId) {
  const { apiKey, model, provider } = getAiConfig();
  
  if (provider === 'gemini') {
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;
    const payload = {
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        response_mime_type: "application/json",
        temperature: 0.3,
        maxOutputTokens: 24000
      }
    };
    
    return {
      url: endpoint,
      method: 'post',
      headers: {
        'x-goog-api-key': apiKey,
        'Content-Type': 'application/json'
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
  } else {
    // OpenAI
    const endpoint = 'https://api.openai.com/v1/chat/completions';
    const payload = {
      model: model,
      messages: [
        { role: 'system', content: 'You are a file organization assistant. Always respond with valid JSON.' },
        { role: 'user', content: prompt }
      ],
      temperature: 0.3,
      max_tokens: 500,
      response_format: { type: "json_object" }
    };
    
    return {
      url: endpoint,
      method: 'post',
      headers: {
        'Authorization': 'Bearer ' + apiKey,
        'Content-Type': 'application/json'
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
  }
}

/**
 * Parses an AI API response from UrlFetchApp.fetchAll()
 * @param {HTTPResponse} response - The HTTP response from the AI API
 * @param {string} fileId - The file ID for logging purposes
 * @returns {object|null} The parsed AI response or null on failure
 */
function parseAIResponse(response, fileId) {
  try {
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();
    
    if (responseCode !== 200) {
      Logger.log(`AI API error for ${fileId}: ${responseCode} - ${responseText}`);
      return null;
    }
    
    const result = JSON.parse(responseText);
    const { provider } = getAiConfig();
    
    if (provider === 'gemini') {
      // Parse Gemini response
      if (!result.candidates || !result.candidates.length > 0 || 
          !result.candidates[0].content || !result.candidates[0].content.parts || 
          !result.candidates[0].content.parts.length > 0) {
        Logger.log(`Invalid Gemini response structure for ${fileId}: ${responseText}`);
        return null;
      }
      
      const aiResponseText = result.candidates[0].content.parts[0].text;
      
      // Clean and parse the JSON response
      let cleanedText = aiResponseText.replace(/```json\s*|```\s*$/g, '').trim();
      const jsonStart = cleanedText.indexOf('{');
      const jsonEnd = cleanedText.lastIndexOf('}');
      
      if (jsonStart !== -1 && jsonEnd !== -1 && jsonEnd > jsonStart) {
        cleanedText = cleanedText.substring(jsonStart, jsonEnd + 1);
      }
      
      return JSON.parse(cleanedText);
    } else {
      // Parse OpenAI response
      return JSON.parse(result.choices[0].message.content);
    }
  } catch (e) {
    Logger.log(`Error parsing AI response for ${fileId}: ${e.toString()}`);
    return null;
  }
}

/**
 * Makes an API call to OpenAI.
 * @private
 * @param {string} prompt - The prompt to send.
 * @returns {object|null} The parsed JSON response or null on failure.
 */
function _callOpenAI(prompt) {
  const { apiKey, model } = getAiConfig();
  const endpoint = 'https://api.openai.com/v1/chat/completions';
  
  try {
    const response = UrlFetchApp.fetch(endpoint, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + apiKey, 'Content-Type': 'application/json' },
      payload: JSON.stringify({
        model: model,
        messages: [{ role: 'system', content: 'You are a file organization assistant. Always respond with valid JSON.' }, { role: 'user', content: prompt }],
        temperature: 0.3,
        max_tokens: 500,
        response_format: { type: "json_object" }
      }),
      muteHttpExceptions: true
    });

    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode === 200) {
      const result = JSON.parse(responseText);
      return JSON.parse(result.choices[0].message.content);
    } else {
      Logger.log(`OpenAI API error: ${responseCode} - ${responseText}`);
      return null;
    }
  } catch (e) {
    Logger.log(`OpenAI call failed: ${e.toString()}`);
    return null;
  }
}

/**
 * Makes an API call to Google Gemini.
 * @private
 * @param {string} prompt - The prompt to send.
 * @returns {object|null} The parsed JSON response or null on failure.
 */
function _callGemini(prompt) {
  const { apiKey, model } = getAiConfig();
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;
  
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      response_mime_type: "application/json",
      temperature: 0.3,
      maxOutputTokens: 24000
    }
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-goog-api-key': apiKey
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(endpoint, options);

    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode === 200) {
      const result = JSON.parse(responseText);

      // Safety check: Ensure the response has the expected structure before parsing.
      if (!result.candidates || !result.candidates.length > 0 || !result.candidates[0].content || !result.candidates[0].content.parts || !result.candidates[0].content.parts.length > 0) {
        Logger.log(`Invalid response structure from Gemini: ${responseText}`);
        return null;
      }

      // Gemini returns the JSON string in a different place than OpenAI
      const aiResponseText = result.candidates[0].content.parts[0].text;
      
      // Clean and validate the JSON response before parsing
      try {
        // Remove any potential markdown code block markers
        let cleanedText = aiResponseText.replace(/```json\s*|```\s*$/g, '').trim();
        
        // Try to find valid JSON within the response if it contains extra text
        const jsonStart = cleanedText.indexOf('{');
        const jsonEnd = cleanedText.lastIndexOf('}');
        
        if (jsonStart !== -1 && jsonEnd !== -1 && jsonEnd > jsonStart) {
          cleanedText = cleanedText.substring(jsonStart, jsonEnd + 1);
        }
        
        // Fix common JSON escape issues
        cleanedText = cleanedText
          .replace(/\\'/g, "'")  // Fix escaped single quotes
          .replace(/\\\\n/g, '\\n')  // Fix double-escaped newlines
          .replace(/\\\\t/g, '\\t')  // Fix double-escaped tabs
          .replace(/\\\\r/g, '\\r')  // Fix double-escaped carriage returns
          .replace(/\\\\'/g, "\\'")  // Fix double-escaped single quotes
          .replace(/\\\\"/g, '\\"')  // Fix double-escaped double quotes
          .replace(/\\\\\//g, '\\/')  // Fix double-escaped forward slashes
          .replace(/[\u0000-\u001F\u007F-\u009F]/g, '')  // Remove control characters
          .replace(/\\u([0-9a-fA-F]{4})/g, (match, hex) => {
            // Handle Unicode escape sequences properly
            try {
              return String.fromCharCode(parseInt(hex, 16));
            } catch (e) {
              return match; // Keep original if conversion fails
            }
          });
        
        // Try parsing the cleaned JSON
        let parsedResponse;
        try {
          parsedResponse = JSON.parse(cleanedText);
        } catch (firstParseError) {
          // If first parse fails, try more aggressive cleaning
          Logger.log(`First JSON parse failed, trying aggressive cleaning: ${firstParseError.toString()}`);
          
          // More aggressive cleaning - remove problematic escape sequences
          cleanedText = cleanedText
            .replace(/\\(?!["\\/bfnrt]|u[0-9a-fA-F]{4})/g, '') // Remove invalid escapes
            .replace(/[\x00-\x1F\x7F]/g, '') // Remove control characters
            .replace(/\\\\+/g, '\\'); // Fix multiple backslashes
          
          try {
            parsedResponse = JSON.parse(cleanedText);
          } catch (secondParseError) {
            Logger.log(`Second JSON parse also failed: ${secondParseError.toString()}`);
            Logger.log(`Cleaned text that failed: ${cleanedText.substring(0, 500)}...`);
            return null;
          }
        }
        
        // Validate that the response has the expected structure
        if (parsedResponse && typeof parsedResponse === 'object') {
          return parsedResponse;
        } else {
          Logger.log(`Gemini response is not a valid object: ${cleanedText}`);
          return null;
        }
      } catch (parseError) {
        Logger.log(`Failed to parse Gemini JSON response: ${parseError.toString()}`);
        Logger.log(`Raw response text: ${aiResponseText}`);
        return null;
      }
    } else {
      Logger.log(`Gemini API error: ${responseCode} - ${responseText}`);
      return null;
    }
  } catch (e) {
    Logger.log(`Gemini call failed: ${e.toString()}`);
    return null;
  }
}


// ---------------------
// SECTION: HELPER FUNCTIONS
// General utility functions used throughout the script.
// ---------------------

/**
 * Determines if a file is shared in any way (publicly, with domain, or with specific individuals).
 * This is more comprehensive than just checking getSharingAccess() which misses individual sharing.
 * @param {File} file The Google Drive File object to check.
 * @returns {boolean} True if the file is shared in any way, false if completely private.
 */
function isFileShared(file) {
  try {
    const fileName = file.getName();
    
    // First check the general sharing access
    const sharingAccess = file.getSharingAccess();
    Logger.log(`${fileName}: sharingAccess = ${sharingAccess}`);
    
    // If it's not private at the general level, it's definitely shared
    if (sharingAccess !== DriveApp.Access.PRIVATE) {
      Logger.log(`${fileName}: Shared via general access (${sharingAccess})`);
      return true;
    }
    
    // For files with private general access, check if they have individual sharing
    // by counting viewers and editors
    try {
      const viewers = file.getViewers();
      const editors = file.getEditors();
      const owner = file.getOwner();
      
      Logger.log(`${fileName}: viewers count = ${viewers.length}, editors count = ${editors.length}`);
      
      // Count total unique users with access (excluding the owner)
      const allUsers = [...viewers, ...editors];
      const uniqueUsers = new Set(allUsers.map(u => u.getEmail()));
      
      if (owner) {
        uniqueUsers.delete(owner.getEmail());
        Logger.log(`${fileName}: owner = ${owner.getEmail()}, unique users after removing owner = ${uniqueUsers.size}`);
      }
      
      // If there are users other than the owner, the file is shared
      const isShared = uniqueUsers.size > 0;
      Logger.log(`${fileName}: Final result = ${isShared}`);
      return isShared;
      
    } catch (permissionError) {
      Logger.log(`${fileName}: Could not check viewers/editors: ${permissionError.toString()}`);
      // If we can't get viewers/editors, assume it's not shared (conservative approach)
      return false;
    }
    
  } catch (error) {
    Logger.log(`Error checking sharing status for ${file.getName()}: ${error.toString()}`);
    // If we can't determine sharing status, default to false (not shared)
    return false;
  }
}

/**
 * Recursively gets all folder IDs within a parent folder (including the parent itself).
 * Used for scanning a folder and all its subfolders.
 * @param {Folder} folder The parent folder to scan
 * @returns {Array<string>} Array of folder IDs
 */
function getAllFolderIds(folder) {
  const folderIds = [folder.getId()];
  const subfolders = folder.getFolders();
  
  while (subfolders.hasNext()) {
    const subfolder = subfolders.next();
    // Recursively get subfolder IDs
    const subfolderIds = getAllFolderIds(subfolder);
    folderIds.push(...subfolderIds);
  }
  
  return folderIds;
}

/**
 * Reads the review sheet to get a set of all file IDs that have already been processed.
 * This prevents redundant processing and saves on API costs.
 * @returns {Set<string>} A Set of file IDs.
 */
function getProcessedFileIds() {
  const sheet = getOrCreateReviewSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { // Only headers or empty
    return new Set();
  }
  // File ID is in column B (index 2) - 'Row ID', 'File ID', 'Current Name'...
  const range = sheet.getRange(2, 2, lastRow - 1, 1);
  const values = range.getValues();
  const processedIds = new Set(values.flat().filter(id => id)); // .flat() to convert 2D array to 1D, filter out empty cells
  Logger.log(`Found ${processedIds.size} previously processed file IDs in the review sheet.`);
  return processedIds;
}

/**
 * Creates a time-driven trigger to continue the processing queue.
 * This allows the script to handle a large number of files by running in multiple, short executions.
 */
function createTrigger() {
  // Delete existing triggers first to prevent duplicates
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'processFileQueue') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  // Create new trigger
  ScriptApp.newTrigger('processFileQueue')
    .timeBased()
    .after(30 * 1000) // Reduced from 2 minutes to 30 seconds for faster processing
    .create();
  Logger.log('Created trigger for continued processing.');
}


