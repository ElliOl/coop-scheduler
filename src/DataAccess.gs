/**
 * DataAccess - Functions for reading and writing data to sheets
 */

/**
 * Helper function to normalize email for comparison (handles numbers and strings)
 */
function normalizeEmail(email) {
  if (email === null || email === undefined) return '';
  return String(email).toLowerCase().trim();
}

/**
 * Get all parents from Enrollment sheet
 */
function getParents() {
  Logger.log('=== getParents() called ===');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const enrollmentSheet = ss.getSheetByName(SHEETS.ENROLLMENT);
  
  if (!enrollmentSheet) {
    Logger.log('ERROR: Enrollment sheet not found!');
    return [];
  }
  
  Logger.log('Enrollment sheet found, getting data...');
  const data = enrollmentSheet.getDataRange().getValues();
  Logger.log('Data rows (including header): ' + data.length);
  
  if (data.length < 2) {
    Logger.log('ERROR: No data rows in Enrollment sheet (only header row found)');
    return []; // No data rows
  }
  
  const headers = data[0];
  Logger.log('Enrollment sheet headers: ' + headers.join(', '));
  
  // Check for duplicate headers
  const headerCounts = {};
  headers.forEach((h, idx) => {
    if (h) {
      const headerKey = String(h).trim();
      if (!headerCounts[headerKey]) {
        headerCounts[headerKey] = [];
      }
      headerCounts[headerKey].push(idx);
    }
  });
  
  // Warn about duplicate headers
  Object.keys(headerCounts).forEach(header => {
    if (headerCounts[header].length > 1) {
      Logger.log(`WARNING: Duplicate header "${header}" found at columns: ${headerCounts[header].join(', ')}. Using first occurrence.`);
    }
  });
  
  const nameIdx = headers.indexOf('Parent Name') !== -1 ? headers.indexOf('Parent Name') : headers.indexOf('Name'); // Support both 'Parent Name' and 'Name'
  const emailIdx = headers.indexOf('Email');
  const kidIdx = headers.indexOf('Kid Name');
  const daysPerWeekIdx = headers.indexOf('Days Per Week');
  const monIdx = headers.indexOf('Mon');
  const tueIdx = headers.indexOf('Tue');
  const wedIdx = headers.indexOf('Wed');
  const thuIdx = headers.indexOf('Thu');
  const friIdx = headers.indexOf('Fri');
  
  Logger.log('Column indices - Name: ' + nameIdx + ', Email: ' + emailIdx + ', Kid Name: ' + kidIdx);
  
  if (nameIdx === -1 || emailIdx === -1) {
    Logger.log('ERROR: Missing required columns. Name index: ' + nameIdx + ', Email index: ' + emailIdx);
    Logger.log('Available headers: ' + headers.join(', '));
    Logger.log('Looking for "Parent Name" or "Name" for parent name column');
    Logger.log('Looking for "Email" for email column');
    return [];
  }
  
  const parents = [];
  let skippedRows = 0;
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    // Check if email field has any value (accepts numbers, text, etc.)
    const emailValue = row[emailIdx];
    if (emailValue === null || emailValue === undefined || emailValue === '') {
      skippedRows++;
      Logger.log(`Skipping row ${i + 1}: empty email field`);
      continue; // Skip rows without email
    }
    
    // Convert to string for consistency (handles numbers like 1, 2, 3, etc.)
    const emailStr = String(emailValue).trim();
    if (!emailStr) {
      skippedRows++;
      Logger.log(`Skipping row ${i + 1}: email field is empty after trimming`);
      continue;
    }
    
    // Count X's in Mon-Fri columns to get kid's attendance days
    const kidDays = [];
    if (monIdx !== -1 && (row[monIdx] === 'X' || row[monIdx] === 'x')) kidDays.push(1);
    if (tueIdx !== -1 && (row[tueIdx] === 'X' || row[tueIdx] === 'x')) kidDays.push(2);
    if (wedIdx !== -1 && (row[wedIdx] === 'X' || row[wedIdx] === 'x')) kidDays.push(3);
    if (thuIdx !== -1 && (row[thuIdx] === 'X' || row[thuIdx] === 'x')) kidDays.push(4);
    if (friIdx !== -1 && (row[friIdx] === 'X' || row[friIdx] === 'x')) kidDays.push(5);
    
    const daysPerWeek = daysPerWeekIdx !== -1 ? (row[daysPerWeekIdx] || kidDays.length) : kidDays.length;
    
    parents.push({
      name: row[nameIdx] || '',
      email: emailStr, // Use the trimmed string version
      kidName: row[kidIdx] || '',
      kidDays: kidDays, // Array of day numbers [1,3,5] for Mon,Wed,Fri
      daysPerWeek: daysPerWeek,
      monthlyRequirement: daysPerWeek // Same as days per week
    });
    
    Logger.log(`Added parent: ${row[nameIdx] || '(no name)'}, email: ${emailStr}, kid: ${row[kidIdx] || '(no kid name)'}`);
  }
  
  Logger.log('=== getParents() complete ===');
  Logger.log('Found ' + parents.length + ' parents (skipped ' + skippedRows + ' rows without email)');
  if (parents.length > 0) {
    Logger.log('Parent emails found: ' + parents.map(p => p.email).join(', '));
  }
  return parents;
}

/**
 * Test function to debug parent retrieval
 * Run this from the Apps Script editor to see detailed logs
 */
function testGetParents() {
  Logger.log('=== Testing getParents() ===');
  const parents = getParents();
  Logger.log('Result: ' + parents.length + ' parents found');
  parents.forEach((p, idx) => {
    Logger.log(`Parent ${idx + 1}: ${p.name} (${p.email}) - Kid: ${p.kidName}, Days: ${p.daysPerWeek}`);
  });
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast(`Found ${parents.length} parent(s). Check execution log for details.`, 'Test Complete', 5);
  return parents;
}

/**
 * Get parent's assignments by email
 */
function getParentSchedule(email) {
  Logger.log('=== getParentSchedule() called with email: ' + email);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) {
    Logger.log('ERROR: Schedule sheet not found');
    return [];
  }
  
  const data = scheduleSheet.getDataRange().getValues();
  Logger.log('Schedule sheet has ' + data.length + ' rows (including header)');
  
  if (data.length < 2) {
    Logger.log('No schedule data found - schedule sheet is empty');
    return [];
  }
  
  const headers = data[0];
  Logger.log('Schedule headers: ' + headers.join(', '));
  
  const dateIdx = headers.indexOf('Date');
  const emailIdx = headers.indexOf('Parent Email');
  const nameIdx = headers.indexOf('Parent Name');
  const kidIdx = headers.indexOf('Kid Name');
  const statusIdx = headers.indexOf('Status');
  
  Logger.log('Column indices - Date: ' + dateIdx + ', Email: ' + emailIdx + ', Name: ' + nameIdx);
  
  if (dateIdx === -1 || emailIdx === -1) {
    Logger.log('ERROR: Missing required columns in Schedule sheet');
    return [];
  }
  
  const normalizedSearchEmail = normalizeEmail(email);
  Logger.log('Searching for normalized email: ' + normalizedSearchEmail);
  
  const assignments = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowEmail = row[emailIdx];
    const normalizedRowEmail = normalizeEmail(rowEmail);
    
    Logger.log(`Row ${i + 1}: email="${rowEmail}" (type: ${typeof rowEmail}, normalized: "${normalizedRowEmail}")`);
    Logger.log(`  Comparing: "${normalizedRowEmail}" === "${normalizedSearchEmail}" ? ${normalizedRowEmail === normalizedSearchEmail}`);
    
    if (rowEmail && normalizedRowEmail === normalizedSearchEmail) {
      Logger.log(`Match found! Adding assignment for row ${i + 1}`);
      try {
        const dateValue = row[dateIdx];
        Logger.log(`  Date value: ${dateValue} (type: ${typeof dateValue})`);
        const assignmentDate = new Date(dateValue);
        Logger.log(`  Parsed date: ${assignmentDate.toISOString()}`);
        
        assignments.push({
          date: assignmentDate.toISOString(), // Convert to ISO string for serialization
          parentName: row[nameIdx] || '',
          kidName: row[kidIdx] || '',
          status: row[statusIdx] || 'Scheduled'
        });
        Logger.log(`  Successfully added assignment`);
      } catch (e) {
        Logger.log(`  ERROR parsing date for row ${i + 1}: ${e.toString()}`);
      }
    }
  }
  
  Logger.log('Found ' + assignments.length + ' assignments for email: ' + email);
  
  if (assignments.length === 0) {
    Logger.log('WARNING: No assignments found. Checking first few rows...');
    for (let i = 1; i < Math.min(6, data.length); i++) {
      const row = data[i];
      const rowEmail = row[emailIdx];
      Logger.log(`Sample row ${i}: email="${rowEmail}" (type: ${typeof rowEmail})`);
    }
  }
  
  // Sort by date (comparing ISO strings)
  assignments.sort((a, b) => a.date.localeCompare(b.date));
  
  Logger.log('Returning ' + assignments.length + ' assignments');
  return assignments;
}

/**
 * Test function to debug schedule lookup
 * Run this from Apps Script editor: testGetParentSchedule('7')
 */
function testGetParentSchedule(email) {
  Logger.log('=== Testing getParentSchedule with email: ' + email + ' ===');
  const assignments = getParentSchedule(email);
  Logger.log('Result: ' + assignments.length + ' assignments found');
  assignments.forEach((a, idx) => {
    Logger.log(`Assignment ${idx + 1}: ${a.date.toLocaleDateString()} - ${a.parentName} (${a.kidName})`);
  });
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast(`Found ${assignments.length} assignment(s) for email "${email}". Check execution log.`, 'Test Complete', 5);
  return assignments;
}

/**
 * Get schedule for specific date
 */
function getScheduleForDate(date) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) return [];
  
  const data = scheduleSheet.getDataRange().getValues();
  if (data.length < 2) return [];
  
  const headers = data[0];
  const dateIdx = headers.indexOf('Date');
  const emailIdx = headers.indexOf('Parent Email');
  const nameIdx = headers.indexOf('Parent Name');
  
  const assignments = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowDate = new Date(row[dateIdx]);
    if (sameDate(rowDate, date)) {
      assignments.push({
        date: rowDate,
        parentEmail: row[emailIdx],
        parentName: row[nameIdx]
      });
    }
  }
  
  return assignments;
}

/**
 * Get schedule for month
 */
function getScheduleForMonth(month, year) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) return [];
  
  const data = scheduleSheet.getDataRange().getValues();
  if (data.length < 2) return [];
  
  const headers = data[0];
  const dateIdx = headers.indexOf('Date');
  const emailIdx = headers.indexOf('Parent Email');
  const nameIdx = headers.indexOf('Parent Name');
  const statusIdx = headers.indexOf('Status');
  
  const assignments = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[dateIdx]) {
      const date = new Date(row[dateIdx]);
      if (date.getMonth() + 1 === month && date.getFullYear() === year) {
        assignments.push({
          date: date,
          parentEmail: row[emailIdx],
          parentName: row[nameIdx],
          status: row[statusIdx] || 'Scheduled'
        });
      }
    }
  }
  
  return assignments;
}

/**
 * Clear schedule for a specific month
 */
function clearMonthSchedule(month, year) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) return;
  
  const data = scheduleSheet.getDataRange().getValues();
  if (data.length < 2) return;
  
  const headers = data[0];
  const dateIdx = headers.indexOf('Date');
  if (dateIdx === -1) return;
  
  // Find rows to delete (from bottom to top)
  const rowsToDelete = [];
  for (let i = data.length - 1; i >= 1; i--) {
    const row = data[i];
    const dateValue = row[dateIdx];
    if (dateValue) {
      const date = new Date(dateValue);
      if (date.getMonth() + 1 === month && date.getFullYear() === year) {
        rowsToDelete.push(i + 1);
      }
    }
  }
  
  rowsToDelete.forEach(rowNum => scheduleSheet.deleteRow(rowNum));
}

/**
 * Save assignments to Schedule sheet
 */
function saveAssignments(assignments) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) {
    scheduleSheet = ss.insertSheet(SHEETS.SCHEDULE);
    scheduleSheet.getRange(1, 1, 1, 6).setValues([['Date', 'Parent Email', 'Parent Name', 'Kid Name', 'Status', 'Calendar Event ID']]);
    scheduleSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  }
  
  const rows = assignments.map(a => [
    a.date,
    a.parentEmail,
    a.parentName,
    a.kidName,
    a.status,
    '' // Calendar Event ID (empty for new assignments)
  ]);
  
  if (rows.length > 0) {
    scheduleSheet.getRange(scheduleSheet.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
  }
}

