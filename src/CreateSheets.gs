/**
 * Simple Setup Script
 * Creates the 3 simplified sheets needed
 */

function createSimpleSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Create Enrollment sheet (combines Parents + Kid Attendance)
  let enrollmentSheet = ss.getSheetByName('Enrollment');
  if (!enrollmentSheet) {
    enrollmentSheet = ss.insertSheet('Enrollment');
    // Parent Name, Email, Kid Name, Days Per Week, Mon, Tue, Wed, Thu, Fri
    enrollmentSheet.getRange(1, 1, 1, 9).setValues([['Parent Name', 'Email', 'Kid Name', 'Days Per Week', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri']]);
    enrollmentSheet.getRange(1, 1, 1, 9).setFontWeight('bold');
    enrollmentSheet.getRange(1, 1, 1, 9).setBackground('#e6e6e6');
    
    // Set up data validation for Mon-Fri (allow X, x, TRUE, checkbox)
    const dayColumns = [5, 6, 7, 8, 9]; // Mon, Tue, Wed, Thu, Fri
    const validation = SpreadsheetApp.newDataValidation()
      .requireValueInList(['X', 'x', ''], true)
      .setAllowInvalid(false)
      .build();
    
    // Apply conditional formatting for Days Per Week validation
    // This will be done by a script since complex formulas need custom functions
    
    Logger.log('Created Enrollment sheet');
  } else {
    // Sheet exists - check if it has all columns
    const headers = enrollmentSheet.getRange(1, 1, 1, enrollmentSheet.getLastColumn()).getValues()[0];
    if (!headers.includes('Mon') || !headers.includes('Tue')) {
      // Add missing day columns if they don't exist
      const lastCol = enrollmentSheet.getLastColumn();
      if (lastCol < 9) {
        enrollmentSheet.getRange(1, lastCol + 1, 1, 9 - lastCol).setValues([['Mon', 'Tue', 'Wed', 'Thu', 'Fri'].slice(0, 9 - lastCol)]);
        enrollmentSheet.getRange(1, lastCol + 1, 1, 9 - lastCol).setFontWeight('bold');
        enrollmentSheet.getRange(1, lastCol + 1, 1, 9 - lastCol).setBackground('#e6e6e6');
      }
    }
  }
  
  // Set up conditional formatting for Days Per Week validation
  setupEnrollmentValidation();
  
  // Create Schedule sheet
  let scheduleSheet = ss.getSheetByName('Schedule');
  if (!scheduleSheet) {
    scheduleSheet = ss.insertSheet('Schedule');
    scheduleSheet.getRange(1, 1, 1, 6).setValues([['Date', 'Parent Email', 'Parent Name', 'Kid Name', 'Status', 'Calendar Event ID']]);
    scheduleSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    scheduleSheet.getRange(1, 1, 1, 6).setBackground('#e6e6e6');
    Logger.log('Created Schedule sheet');
  } else {
    // Sheet exists - check if Calendar Event ID column exists
    const headers = scheduleSheet.getRange(1, 1, 1, scheduleSheet.getLastColumn()).getValues()[0];
    const eventIdIdx = headers.indexOf('Calendar Event ID');
    
    if (eventIdIdx === -1) {
      // Column doesn't exist, add it
      const lastCol = scheduleSheet.getLastColumn();
      scheduleSheet.getRange(1, lastCol + 1).setValue('Calendar Event ID');
      scheduleSheet.getRange(1, lastCol + 1).setFontWeight('bold');
      scheduleSheet.getRange(1, lastCol + 1).setBackground('#e6e6e6');
      Logger.log('Added Calendar Event ID column to existing Schedule sheet');
    }
  }
  
  // Set up conditional formatting for Status column
  setupScheduleStatusFormatting();
  
  // Create Settings sheet
  let settingsSheet = ss.getSheetByName('Settings');
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet('Settings');
    settingsSheet.getRange(1, 1, 1, 2).setValues([['Setting Name', 'Value']]);
    settingsSheet.getRange(1, 1, 1, 2).setFontWeight('bold');
    settingsSheet.getRange(1, 1, 1, 2).setBackground('#e6e6e6');
    
    // Add default settings
    const defaultSettings = [
      ['Calendar ID', ''],
      ['Slack Webhook URL', '']
    ];
    
    settingsSheet.getRange(2, 1, defaultSettings.length, 2).setValues(defaultSettings);
    Logger.log('Created Settings sheet with defaults');
  }
  
  // Try to show alert if UI context is available, otherwise log
  const successMsg = 'All sheets created successfully!\n\nNext steps:\n1. Add parents to the Enrollment sheet\n2. Mark which days each kid attends (Mon-Fri) with X\n3. Days Per Week should match the number of X\'s (will highlight red/yellow if not)\n4. Generate schedule!';
  try {
    SpreadsheetApp.getUi().alert(successMsg);
  } catch (e) {
    Logger.log(successMsg);
    ss.toast('All sheets created successfully! See execution log for details.', 'Setup Complete', 5);
  }
}

/**
 * Set up validation and conditional formatting for Enrollment sheet
 * @param {boolean} showAlerts - Whether to show UI alerts (only works when called from menu)
 */
function setupEnrollmentValidation(showAlerts = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const enrollmentSheet = ss.getSheetByName('Enrollment');
  
  if (!enrollmentSheet) {
    const msg = 'Enrollment sheet not found! Run createSimpleSheets first.';
    if (showAlerts) {
      try {
        ss.toast(msg, 'Error', 5);
      } catch (e) {
        Logger.log(msg);
      }
    } else {
      Logger.log(msg);
    }
    return;
  }
  
  const headers = enrollmentSheet.getRange(1, 1, 1, enrollmentSheet.getLastColumn()).getValues()[0];
  const daysPerWeekIdx = headers.indexOf('Days Per Week');
  const monIdx = headers.indexOf('Mon');
  
  if (daysPerWeekIdx === -1 || monIdx === -1) {
    const msg = 'Enrollment sheet missing required columns! Make sure it has "Days Per Week" and "Mon" columns.';
    if (showAlerts) {
      try {
        ss.toast(msg, 'Error', 5);
      } catch (e) {
        Logger.log(msg);
      }
    } else {
      Logger.log(msg);
    }
    return;
  }
  
  // Get actual column letters (handles columns beyond Z)
  function getColumnLetter(colIndex) {
    let letter = '';
    while (colIndex >= 0) {
      letter = String.fromCharCode(65 + (colIndex % 26)) + letter;
      colIndex = Math.floor(colIndex / 26) - 1;
    }
    return letter;
  }
  
  const daysPerWeekCol = getColumnLetter(daysPerWeekIdx);
  const monCol = getColumnLetter(monIdx);
  
  // Find all day columns (Mon through Fri)
  const dayCols = [];
  const dayHeaders = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'];
  dayHeaders.forEach(day => {
    const idx = headers.indexOf(day);
    if (idx !== -1) {
      dayCols.push(getColumnLetter(idx));
    }
  });
  
  if (dayCols.length === 0) {
    const msg = 'Could not find day columns (Mon-Fri) in Enrollment sheet!';
    if (showAlerts) {
      try {
        ss.toast(msg, 'Error', 5);
      } catch (e) {
        Logger.log(msg);
      }
    } else {
      Logger.log(msg);
    }
    return;
  }
  
  // Build range for day columns (e.g., "E2:I2")
  const dayRange = `${dayCols[0]}2:${dayCols[dayCols.length - 1]}2`;
  
  // Apply to all rows (row 2 to 1000)
  const daysPerWeekRange = enrollmentSheet.getRange(2, daysPerWeekIdx + 1, 1000, 1);
  
  // Count X's formula (case insensitive)
  const xCountFormula = `SUMPRODUCT(--(UPPER(${dayRange})="X"))`;
  
  // Rule 1: RED - Conditions that should be red:
  // - Days Per Week is 0/empty but X's exist
  // - More X's than Days Per Week (X count > Days Per Week)
  const redFormula = `=OR(AND(OR(${daysPerWeekCol}2="", ${daysPerWeekCol}2=0), ${xCountFormula}>0), AND(${daysPerWeekCol}2<>"", ${daysPerWeekCol}2<>0, ${xCountFormula}>${daysPerWeekCol}2))`;
  
  // Rule 2: YELLOW - Days Per Week is greater than X count (fewer X's than the number)
  // Only when Days Per Week > X count (and not 0/empty)
  const yellowFormula = `=AND(${daysPerWeekCol}2<>"", ${daysPerWeekCol}2<>0, ${daysPerWeekCol}2>${xCountFormula})`;
  
  Logger.log('Days Per Week column: ' + daysPerWeekCol);
  Logger.log('Day range: ' + dayRange);
  Logger.log('X count formula: ' + xCountFormula);
  Logger.log('Red formula: ' + redFormula);
  Logger.log('Yellow formula: ' + yellowFormula);
  
  const redRule = SpreadsheetApp.newConditionalFormatRule()
    .setRanges([daysPerWeekRange])
    .whenFormulaSatisfied(redFormula)
    .setBackground('#ffcccc') // Light red
    .build();
  
  const yellowRule = SpreadsheetApp.newConditionalFormatRule()
    .setRanges([daysPerWeekRange])
    .whenFormulaSatisfied(yellowFormula)
    .setBackground('#fff9cc') // Light yellow
    .build();
  
  // Apply both rules - red should be last so it takes precedence if both match
  enrollmentSheet.setConditionalFormatRules([yellowRule, redRule]);
  
  const successMsg = 'Validation formatting applied!\n\nDays Per Week will turn red if it doesn\'t match the number of X\'s in Mon-Fri columns.';
  if (showAlerts) {
    try {
      // Use toast instead of alert to avoid "Working" indicator
      ss.toast(successMsg, 'Validation Complete', 5);
      
      // Also check and report on parents found
      const parents = getParents();
      if (parents.length === 0) {
        ss.toast('Warning: No parents found in Enrollment sheet. Make sure rows have Email addresses.', 'No Parents Found', 5);
      } else {
        ss.toast(`Found ${parents.length} parent(s) in Enrollment sheet.`, 'Parents Found', 3);
      }
    } catch (e) {
      Logger.log(successMsg);
      Logger.log('Error showing alert: ' + e.toString());
    }
  } else {
    Logger.log(successMsg);
  }
  Logger.log('Applied validation formatting to Enrollment sheet - Days Per Week column');
}

/**
 * Set up conditional formatting for Status column in Schedule sheet
 * - Light yellow for "Rescheduled" status
 * - Light red for "Needs Coverage" status
 */
function setupScheduleStatusFormatting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName('Schedule');
  
  if (!scheduleSheet) {
    Logger.log('Schedule sheet not found - skipping status formatting');
    return;
  }
  
  const headers = scheduleSheet.getRange(1, 1, 1, scheduleSheet.getLastColumn()).getValues()[0];
  const statusIdx = headers.indexOf('Status');
  
  if (statusIdx === -1) {
    Logger.log('Status column not found - skipping status formatting');
    return;
  }
  
  // Get column letter for Status column
  function getColumnLetter(colIndex) {
    let letter = '';
    while (colIndex >= 0) {
      letter = String.fromCharCode(65 + (colIndex % 26)) + letter;
      colIndex = Math.floor(colIndex / 26) - 1;
    }
    return letter;
  }
  
  const statusCol = getColumnLetter(statusIdx);
  
  // Apply to all rows (row 2 to 1000)
  const statusRange = scheduleSheet.getRange(2, statusIdx + 1, 1000, 1);
  
  // Rule 1: YELLOW - Rescheduled status (contains "Rescheduled")
  const yellowFormula = `=REGEXMATCH(${statusCol}2, "(?i)rescheduled")`;
  
  // Rule 2: RED - Needs Coverage status
  const redFormula = `=${statusCol}2="Needs Coverage"`;
  
  const yellowRule = SpreadsheetApp.newConditionalFormatRule()
    .setRanges([statusRange])
    .whenFormulaSatisfied(yellowFormula)
    .setBackground('#fff9cc') // Light yellow
    .build();
  
  const redRule = SpreadsheetApp.newConditionalFormatRule()
    .setRanges([statusRange])
    .whenFormulaSatisfied(redFormula)
    .setBackground('#ffcccc') // Light red
    .build();
  
  // Apply both rules - red should be last so it takes precedence if both match
  scheduleSheet.setConditionalFormatRules([yellowRule, redRule]);
  
  Logger.log('Applied conditional formatting to Schedule sheet - Status column');
}

