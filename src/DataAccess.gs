/**
 * DataAccess - Functions for reading and writing data to sheets
 */

/**
 * Get all parents from Enrollment sheet
 */
function getParents() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const enrollmentSheet = ss.getSheetByName(SHEETS.ENROLLMENT);
  
  if (!enrollmentSheet) return [];
  
  const data = enrollmentSheet.getDataRange().getValues();
  if (data.length < 2) return []; // No data rows
  
  const headers = data[0];
  const nameIdx = headers.indexOf('Name');
  const emailIdx = headers.indexOf('Email');
  const kidIdx = headers.indexOf('Kid Name');
  const daysPerWeekIdx = headers.indexOf('Days Per Week');
  const monIdx = headers.indexOf('Mon');
  const tueIdx = headers.indexOf('Tue');
  const wedIdx = headers.indexOf('Wed');
  const thuIdx = headers.indexOf('Thu');
  const friIdx = headers.indexOf('Fri');
  
  if (nameIdx === -1 || emailIdx === -1) return [];
  
  const parents = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[emailIdx]) continue; // Skip rows without email
    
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
      email: row[emailIdx],
      kidName: row[kidIdx] || '',
      kidDays: kidDays, // Array of day numbers [1,3,5] for Mon,Wed,Fri
      daysPerWeek: daysPerWeek,
      monthlyRequirement: daysPerWeek // Same as days per week
    });
  }
  
  return parents;
}

/**
 * Get parent's assignments by email
 */
function getParentSchedule(email) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) return [];
  
  const data = scheduleSheet.getDataRange().getValues();
  if (data.length < 2) return [];
  
  const headers = data[0];
  const dateIdx = headers.indexOf('Date');
  const emailIdx = headers.indexOf('Parent Email');
  const nameIdx = headers.indexOf('Parent Name');
  const kidIdx = headers.indexOf('Kid Name');
  const statusIdx = headers.indexOf('Status');
  
  const assignments = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[emailIdx] && row[emailIdx].toLowerCase() === email.toLowerCase()) {
      assignments.push({
        date: new Date(row[dateIdx]),
        parentName: row[nameIdx] || '',
        kidName: row[kidIdx] || '',
        status: row[statusIdx] || 'Scheduled'
      });
    }
  }
  
  return assignments.sort((a, b) => a.date - b.date);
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

