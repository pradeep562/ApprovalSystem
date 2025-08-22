/**
 * Google Sheets Approval Workflow System
 * Complete implementation in a single file
 * 
 * Features:
 * - Approval/Rejection workflow for spreadsheet rows
 * - User authorization and permissions
 * - Email notifications
 * - Data validation and protection
 * - Menu-driven interface
 */

// =============================================================================
// CONSTANTS & CONFIGURATION
// =============================================================================

const APPROVERS = ['pradeep@mechtaindustries.com', 'sayyad@mechtaindustries.com'];
const ADMIN_EDITORS = ['pradeep@mechtaindustries.com'];

// =============================================================================
// MAIN FUNCTIONS (Public API)
// =============================================================================

/**
 * Creates the custom menu when the spreadsheet opens
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Approval Tool')
    .addItem('Approve Selected Request', 'approveSelected')
    .addItem('Reject Selected Request', 'rejectSelected')
    .addSeparator()
    .addItem('Setup Validations', 'setupValidations')
    .addItem('Setup Protections', 'setupProtections')
    .addToUi();
}

/**
 * Approves the currently selected request
 */
function approveSelected() {
  processSelectedRow('Approved');
}

/**
 * Rejects the currently selected request
 */
function rejectSelected() {
  processSelectedRow('Rejected');
}

/**
 * Sets up data validations for the spreadsheet
 */
function setupValidations() {
  setDateColumnValidation();
  setRequesterEmailDropdown();
}

/**
 * Sets up sheet protections
 */
function setupProtections() {
  protectUsersSheet();
  protectCompletedRequestsSheet();
  protectApproversSheet();
}

// =============================================================================
// CORE WORKFLOW LOGIC
// =============================================================================

/**
 * Processes the selected row with the given decision
 * @param {string} decision - 'Approved' or 'Rejected'
 */
function processSelectedRow(decision) {
  try {
    // 1. Validate tabs exist
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const requiredTabs = ['Approval Requests', 'Completed Requests', 'Approvers'];
    
    for (const tabName of requiredTabs) {
      if (!spreadsheet.getSheetByName(tabName)) {
        uiAlert_(`Required tab '${tabName}' not found. Please ensure all required tabs exist.`);
        return;
      }
    }
    
    // 2. Authorize current user
    const currentUser = getUserEmail_();
    const approversSheet = spreadsheet.getSheetByName('Approvers');
    const approvers = listFromCol_(approversSheet, 2, 1);
    
    if (!approvers.includes(currentUser)) {
      uiAlert_(`You are not authorized to approve/reject requests. Contact an administrator.`);
      return;
    }
    
    // 3. Resolve active row in Approval Requests
    const approvalSheet = spreadsheet.getSheetByName('Approval Requests');
    const activeRange = spreadsheet.getActiveRange();
    
    if (!activeRange || activeRange.getSheet().getName() !== 'Approval Requests') {
      uiAlert_('Please select a row in the Approval Requests tab.');
      return;
    }
    
    const rowIndex = activeRange.getRow();
    if (rowIndex === 1) {
      uiAlert_('Please select a data row, not the header row.');
      return;
    }
    
    // 4. Get headers and validate required columns
    const headers = getHeaders_(approvalSheet);
    const requiredHeaders = ['request id', 'requester email', 'status'];
    
    for (const header of requiredHeaders) {
      if (!(header in headers)) {
        uiAlert_(`Required column '${header}' not found. Please check your spreadsheet structure.`);
        return;
      }
    }
    
    // 5. Check status and get row data
    const statusCol = headers['status'];
    const currentStatus = approvalSheet.getRange(rowIndex, statusCol).getValue().toString().toLowerCase();
    
    if (currentStatus !== 'pending') {
      uiAlert_(`Request cannot be processed. Current status is '${currentStatus}', expected 'pending'.`);
      return;
    }
    
    // Get entire row data
    const rowData = approvalSheet.getRange(rowIndex, 1, 1, approvalSheet.getLastColumn()).getValues()[0];
    
    // 6. Update the status in the row data before copying
    rowData[statusCol - 1] = decision;
    
    // Add approval timestamp if there's a Date column
    if ('date' in headers) {
      const dateCol = headers['date'];
      rowData[dateCol - 1] = new Date(); // Current timestamp
    }
    
    // 7. Append to Completed Requests with updated status
    const completedSheet = spreadsheet.getSheetByName('Completed Requests');
    completedSheet.appendRow(rowData);
    
    // 8. Send email notification
    const requesterEmail = rowData[headers['requester email'] - 1];
    const requestId = rowData[headers['request id'] - 1];
    
    if (requesterEmail && requestId) {
      const subject = `Your Request ${requestId} has been ${decision}`;
      const body = `Your request ${requestId} has been ${decision}.\n\nApprover: ${currentUser}\nDate: ${new Date().toLocaleDateString()}`;
      
      try {
        MailApp.sendEmail(requesterEmail, subject, body);
      } catch (emailError) {
        console.error('Failed to send email:', emailError);
        // Continue processing even if email fails
      }
    }
    
    // 9. Show status change briefly before deleting
    approvalSheet.getRange(rowIndex, statusCol).setValue(decision);
    
    // 10. Delete the processed row
    approvalSheet.deleteRow(rowIndex);
    
    // 11. Re-apply protections
    setupProtections();
    
    // 12. Success confirmation
    uiAlert_(`Request ${requestId} has been ${decision} successfully. Email notification sent to ${requesterEmail}.`);
    
  } catch (error) {
    console.error('Error processing request:', error);
    uiAlert_(`An error occurred: ${error.message}`);
  }
}

// =============================================================================
// VALIDATION FUNCTIONS
// =============================================================================

/**
 * Sets date validation for the Date column
 */
function setDateColumnValidation() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const approvalSheet = spreadsheet.getSheetByName('Approval Requests');
    
    if (!approvalSheet) {
      uiAlert_('Approval Requests tab not found.');
      return;
    }
    
    const headers = getHeaders_(approvalSheet);
    if (!('date' in headers)) {
      uiAlert_('Date column not found. Please add a Date column to your Approval Requests tab.');
      return;
    }
    
    const dateCol = headers['date'];
    const lastRow = approvalSheet.getLastRow();
    
    if (lastRow > 1) {
      const dateRange = approvalSheet.getRange(2, dateCol, lastRow - 1, 1);
      
      // Create date validation rule
      const dateValidation = SpreadsheetApp.newDataValidation()
        .requireDate()
        .setAllowInvalid(false)
        .setHelpText('Please enter a valid date')
        .build();
      
      dateRange.setDataValidation(dateValidation);
      
      // Format date column
      dateRange.setNumberFormat('dd-MMM-yyyy');
      
      uiAlert_('Date validation applied successfully.');
    }
  } catch (error) {
    console.error('Error setting date validation:', error);
    uiAlert_(`Error setting date validation: ${error.message}`);
  }
}

/**
 * Sets dropdown validation for Requester Email column
 */
function setRequesterEmailDropdown() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const approvalSheet = spreadsheet.getSheetByName('Approval Requests');
    const usersSheet = spreadsheet.getSheetByName('Users');
    
    if (!approvalSheet) {
      uiAlert_('Approval Requests tab not found.');
      return;
    }
    
    if (!usersSheet) {
      uiAlert_('Users tab not found. Dropdown will not be applied.');
      return;
    }
    
    const headers = getHeaders_(approvalSheet);
    if (!('requester email' in headers)) {
      uiAlert_('Requester Email column not found.');
      return;
    }
    
    const emailCol = headers['requester email'];
    const lastRow = approvalSheet.getLastRow();
    
    if (lastRow > 1) {
      // Get user emails from Users tab
      const userEmails = listFromCol_(usersSheet, 2, 1);
      
      if (userEmails.length > 0) {
        const emailRange = approvalSheet.getRange(2, emailCol, lastRow - 1, 1);
        
        // Create dropdown validation rule
        const dropdownValidation = SpreadsheetApp.newDataValidation()
          .requireValueInList(userEmails, true)
          .setAllowInvalid(false)
          .setHelpText('Please select a valid user email')
          .build();
        
        emailRange.setDataValidation(dropdownValidation);
        
        uiAlert_('Requester Email dropdown applied successfully.');
      } else {
        uiAlert_('No user emails found in Users tab.');
      }
    }
  } catch (error) {
    console.error('Error setting email dropdown:', error);
    uiAlert_(`Error setting email dropdown: ${error.message}`);
  }
}

// =============================================================================
// PROTECTION FUNCTIONS
// =============================================================================

/**
 * Protects the Users sheet (owner-only edit)
 */
function protectUsersSheet() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const usersSheet = spreadsheet.getSheetByName('Users');
    
    if (!usersSheet) {
      return; // Users tab is optional
    }
    
    // Remove existing protections
    const existingProtections = usersSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    existingProtections.forEach(protection => protection.remove());
    
    // Create new protection
    const protection = usersSheet.protect();
    protection.setDescription('Users sheet protection');
    protection.setWarningOnly(false);
    
    // Only owner can edit
    const owner = spreadsheet.getOwner();
    protection.addEditor(owner);
    protection.removeEditors(protection.getEditors());
    
    console.log('Users sheet protected successfully.');
  } catch (error) {
    console.error('Error protecting Users sheet:', error);
  }
}

/**
 * Protects the Completed Requests sheet (approvers only)
 */
function protectCompletedRequestsSheet() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const completedSheet = spreadsheet.getSheetByName('Completed Requests');
    
    if (!completedSheet) {
      return;
    }
    
    // Remove existing protections
    const existingProtections = completedSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    existingProtections.forEach(protection => protection.remove());
    
    // Create new protection
    const protection = completedSheet.protect();
    protection.setDescription('Completed Requests protection');
    protection.setWarningOnly(false);
    
    // Add approvers as editors
    APPROVERS.forEach(approver => {
      try {
        protection.addEditor(approver);
      } catch (e) {
        console.warn(`Could not add ${approver} as editor:`, e);
      }
    });
    
    // Remove other editors
    const currentEditors = protection.getEditors();
    currentEditors.forEach(editor => {
      if (!APPROVERS.includes(editor.getEmail())) {
        protection.removeEditor(editor);
      }
    });
    
    console.log('Completed Requests sheet protected successfully.');
  } catch (error) {
    console.error('Error protecting Completed Requests sheet:', error);
  }
}

/**
 * Protects the Approvers sheet (admin editors only)
 */
function protectApproversSheet() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const approversSheet = spreadsheet.getSheetByName('Approvers');
    
    if (!approversSheet) {
      return;
    }
    
    // Remove existing protections
    const existingProtections = approversSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    existingProtections.forEach(protection => protection.remove());
    
    // Create new protection
    const protection = approversSheet.protect();
    protection.setDescription('Approvers protection');
    protection.setWarningOnly(false);
    
    // Add admin editors
    ADMIN_EDITORS.forEach(admin => {
      try {
        protection.addEditor(admin);
      } catch (e) {
        console.warn(`Could not add ${admin} as editor:`, e);
      }
    });
    
    // Remove other editors
    const currentEditors = protection.getEditors();
    currentEditors.forEach(editor => {
      if (!ADMIN_EDITORS.includes(editor.getEmail())) {
        protection.removeEditor(editor);
      }
    });
    
    console.log('Approvers sheet protected successfully.');
  } catch (error) {
    console.error('Error protecting Approvers sheet:', error);
  }
}

// =============================================================================
// UTILITY FUNCTIONS
// =============================================================================

/**
 * Gets headers from a sheet and returns a map of lowercase header names to column indices
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet to get headers from
 * @returns {Object} Map of header names to column indices (1-based)
 */
function getHeaders_(sheet) {
  const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const headers = {};
  
  headerRow.forEach((header, index) => {
    if (header && header.toString().trim()) {
      const cleanHeader = header.toString().toLowerCase().trim();
      headers[cleanHeader] = index + 1; // Convert to 1-based index
    }
  });
  
  return headers;
}

/**
 * Gets the current user's email address
 * @returns {string} Current user's email
 */
function getUserEmail_() {
  return Session.getActiveUser().getEmail();
}

/**
 * Shows a UI alert with the given message
 * @param {string} msg - Message to display
 */
function uiAlert_(msg) {
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * Gets a list of values from a column in a sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet to read from
 * @param {number} startRow - Starting row (1-based)
 * @param {number} col - Column number (1-based)
 * @returns {Array} Array of values from the column
 */
function listFromCol_(sheet, startRow, col) {
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) {
    return [];
  }
  
  const range = sheet.getRange(startRow, col, lastRow - startRow + 1, 1);
  const values = range.getValues();
  
  return values
    .map(row => row[0])
    .filter(value => value && value.toString().trim() !== '')
    .map(value => value.toString().trim());
}

// =============================================================================
// INITIALIZATION FUNCTION
// =============================================================================

/**
 * Initializes the approval workflow system
 * Run this function once after setting up your spreadsheet
 */
function initializeApprovalWorkflow() {
  try {
    uiAlert_('Initializing Approval Workflow System...');
    
    // Setup validations
    setupValidations();
    
    // Setup protections
    setupProtections();
    
    uiAlert_('Approval Workflow System initialized successfully!\n\n' +
             'Features enabled:\n' +
             '• Date validation on Date column\n' +
             '• Email dropdown on Requester Email column\n' +
             '• Sheet protections\n' +
             '• Approval Tool menu\n\n' +
             'Please refresh your spreadsheet to see the new menu.');
    
  } catch (error) {
    console.error('Error initializing approval workflow:', error);
    uiAlert_(`Error during initialization: ${error.message}`);
  }
}
