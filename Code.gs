// Google Apps Script for CBRE Attendance Tracking
// Deploy as web app: Anyone > Execute as your Google account

// Configuration
const SHEET_ID = 'YOUR_SPREADSHEET_ID'; // Replace with your Google Sheet ID
const SHEET_NAME = 'Log'; // Name of the sheet tab

/**
 * Main HTTP handler for POST requests from the attendance form
 */
function doPost(e) {
  try {
    // Parse the incoming JSON payload
    const payload = JSON.parse(e.postData.contents);

    // Validate required fields
    if (!payload.fullName || !payload.badgeId || !payload.team || !payload.action || !payload.latitude || !payload.longitude) {
      return createResponse(false, 'Missing required fields');
    }

    // Append data to Google Sheet
    const result = appendToSheet(payload);

    if (result.success) {
      return createResponse(true, 'Attendance recorded successfully', { rowNumber: result.rowNumber });
    } else {
      return createResponse(false, result.error);
    }

  } catch (error) {
    Logger.log('Error in doPost: ' + error.toString());
    return createResponse(false, 'Server error: ' + error.toString());
  }
}

/**
 * Append attendance data to Google Sheet
 */
function appendToSheet(payload) {
  try {
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);

    if (!sheet) {
      return { success: false, error: 'Sheet "' + SHEET_NAME + '" not found' };
    }

    // Format location string
    const locationString = formatLocation(payload.latitude, payload.longitude);

    // Create Maps link
    const mapsLink = `https://www.google.com/maps?q=${payload.latitude},${payload.longitude}`;

    // Prepare the row to append
    const newRow = [
      new Date(payload.timestamp), // A: Timestamp
      payload.fullName,             // B: Employee Name
      payload.badgeId,              // C: Badge ID
      payload.team,                 // D: Team
      payload.action,               // E: Action (Clock In / Clock Out)
      locationString,               // F: Location (Lat, Long)
      mapsLink                      // G: Maps Link
    ];

    // Append the row to the sheet
    sheet.appendRow(newRow);

    // Get the last row number for confirmation
    const lastRow = sheet.getLastRow();

    Logger.log('Row ' + lastRow + ' appended for ' + payload.fullName);

    return { success: true, rowNumber: lastRow };

  } catch (error) {
    Logger.log('Error in appendToSheet: ' + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Format latitude and longitude to required string format
 */
function formatLocation(latitude, longitude) {
  const lat = parseFloat(latitude).toFixed(5);
  const lng = parseFloat(longitude).toFixed(5);
  return lat + ', ' + lng;
}

/**
 * Create a JSON response object
 */
function createResponse(success, message, data = {}) {
  const response = {
    success: success,
    message: message,
    timestamp: new Date().toISOString(),
    ...data
  };

  return ContentService
    .createTextOutput(JSON.stringify(response))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Initialize the Google Sheet with headers (run once)
 * Call this function manually from the Apps Script editor to set up the sheet
 */
function initializeSheet() {
  try {
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);

    // Create sheet if it doesn't exist
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
    }

    // Add headers
    const headers = [
      'Timestamp',
      'Employee Name',
      'Badge ID',
      'Team',
      'Action',
      'Location (Lat, Long)',
      'Maps Link'
    ];

    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    // Format headers
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#667eea');
    headerRange.setFontColor('white');

    // Set column widths
    sheet.setColumnWidth(1, 200); // Timestamp
    sheet.setColumnWidth(2, 150); // Employee Name
    sheet.setColumnWidth(3, 120); // Badge ID
    sheet.setColumnWidth(4, 120); // Team
    sheet.setColumnWidth(5, 100); // Action
    sheet.setColumnWidth(6, 150); // Location
    sheet.setColumnWidth(7, 250); // Maps Link

    // Format timestamp column as date-time
    const dataRange = sheet.getRange('A:A');
    dataRange.setNumberFormat('yyyy-MM-dd HH:mm:ss');

    Logger.log('Sheet initialized successfully');
    return 'Sheet initialized with headers';

  } catch (error) {
    Logger.log('Error in initializeSheet: ' + error.toString());
    return 'Error: ' + error.toString();
  }
}

/**
 * Test function to verify setup
 * Call this from the Apps Script editor to test connectivity
 */
function testSetup() {
  try {
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);

    if (!sheet) {
      return 'ERROR: Sheet "' + SHEET_NAME + '" not found. Run initializeSheet() first.';
    }

    const lastRow = sheet.getLastRow();
    Logger.log('Test successful. Sheet has ' + lastRow + ' row(s)');
    return 'Test passed. Script is properly configured.';

  } catch (error) {
    return 'ERROR: ' + error.toString();
  }
}

/**
 * Deploy instructions log
 */
function deploymentInstructions() {
  Logger.log('=== DEPLOYMENT INSTRUCTIONS ===');
  Logger.log('1. Replace YOUR_SPREADSHEET_ID with your actual Google Sheet ID');
  Logger.log('2. Ensure the "Log" sheet exists or run initializeSheet()');
  Logger.log('3. Go to Deploy > New Deployment');
  Logger.log('4. Select type: Web app');
  Logger.log('5. Set "Execute as" to your Google account');
  Logger.log('6. Set "Who has access" to "Anyone"');
  Logger.log('7. Copy the deployment URL');
  Logger.log('8. Replace GOOGLE_APPS_SCRIPT_URL in index.html with the deployment URL');
  Logger.log('9. Host index.html on an HTTPS server');
  Logger.log('10. Test with the attendance form');
}
