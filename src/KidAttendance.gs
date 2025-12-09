/**
 * Kid Attendance Functions
 * Manages which days each kid attends (independent of parent scheduling)
 */

/**
 * Sync kid names from Parents sheet to Kid Attendance sheet
 */
function syncKidNamesFromParents() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const parentsSheet = ss.getSheetByName(SHEETS.PARENTS);
  const attendanceSheet = ss.getSheetByName(SHEETS.KID_ATTENDANCE);
  
  if (!parentsSheet) {
    SpreadsheetApp.getUi().alert('Parents sheet not found!');
    return;
  }
  
  if (!attendanceSheet) {
    SpreadsheetApp.getUi().alert('Kid Attendance sheet not found! Run createSimpleSheets first.');
    return;
  }
  
  // Get all kid names from Parents sheet
  const parentsData = parentsSheet.getDataRange().getValues();
  if (parentsData.length < 2) return;
  
  const parentsHeaders = parentsData[0];
  const kidNameIdx = parentsHeaders.indexOf('Kid Name');
  if (kidNameIdx === -1) return;
  
  const kidNames = new Set();
  for (let i = 1; i < parentsData.length; i++) {
    const kidName = parentsData[i][kidNameIdx];
    if (kidName && kidName.trim()) {
      kidNames.add(kidName.trim());
    }
  }
  
  // Get existing kid names from Attendance sheet
  const attendanceData = attendanceSheet.getDataRange().getValues();
  const attendanceHeaders = attendanceData[0];
  const attendanceKidNameIdx = attendanceHeaders.indexOf('Kid Name');
  if (attendanceKidNameIdx === -1) return;
  
  const existingKids = new Set();
  for (let i = 1; i < attendanceData.length; i++) {
    const existingKid = attendanceData[i][attendanceKidNameIdx];
    if (existingKid && existingKid.trim()) {
      existingKids.add(existingKid.trim());
    }
  }
  
  // Add missing kids
  let added = 0;
  for (const kidName of kidNames) {
    if (!existingKids.has(kidName)) {
      // Add new row for this kid
      const newRow = [kidName, '', '', '', '', '']; // Kid Name, Mon, Tue, Wed, Thu, Fri
      attendanceSheet.appendRow(newRow);
      added++;
    }
  }
  
  // Remove kids that are no longer in Parents sheet (optional - might want to keep for history)
  // Uncomment if you want to remove kids not in Parents sheet:
  /*
  for (let i = attendanceData.length - 1; i >= 1; i--) {
    const existingKid = attendanceData[i][attendanceKidNameIdx];
    if (existingKid && !kidNames.has(existingKid.trim())) {
      attendanceSheet.deleteRow(i + 1);
    }
  }
  */
  
  if (added > 0) {
    ss.toast(`Added ${added} kid(s) to attendance sheet`, 'Sync Complete', 3);
  } else {
    ss.toast('All kids are already in attendance sheet', 'Sync Complete', 3);
  }
}

/**
 * Get kid attendance data from Enrollment sheet
 * Returns array of {kidName, days: [1,2,3,4,5]} where 1=Mon, 5=Fri
 */
function getKidAttendance() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const enrollmentSheet = ss.getSheetByName(SHEETS.ENROLLMENT);
  
  if (!enrollmentSheet) return [];
  
  const data = enrollmentSheet.getDataRange().getValues();
  if (data.length < 2) return [];
  
  const headers = data[0];
  const kidNameIdx = headers.indexOf('Kid Name');
  const monIdx = headers.indexOf('Mon');
  const tueIdx = headers.indexOf('Tue');
  const wedIdx = headers.indexOf('Wed');
  const thuIdx = headers.indexOf('Thu');
  const friIdx = headers.indexOf('Fri');
  
  if (kidNameIdx === -1) return [];
  
  const attendance = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const kidName = row[kidNameIdx];
    if (!kidName) continue;
    
    const days = [];
    if (monIdx !== -1 && (row[monIdx] === 'X' || row[monIdx] === 'x')) days.push(1);
    if (tueIdx !== -1 && (row[tueIdx] === 'X' || row[tueIdx] === 'x')) days.push(2);
    if (wedIdx !== -1 && (row[wedIdx] === 'X' || row[wedIdx] === 'x')) days.push(3);
    if (thuIdx !== -1 && (row[thuIdx] === 'X' || row[thuIdx] === 'x')) days.push(4);
    if (friIdx !== -1 && (row[friIdx] === 'X' || row[friIdx] === 'x')) days.push(5);
    
    attendance.push({
      kidName: kidName,
      days: days
    });
  }
  
  return attendance;
}

/**
 * Get which kids attend on a specific day
 * dayOfWeek: 0=Sun, 1=Mon, 2=Tue, etc.
 */
function getKidsAttendingOnDay(dayOfWeek) {
  const attendance = getKidAttendance();
  return attendance.filter(kid => kid.days.includes(dayOfWeek));
}

/**
 * Generate attendance report for a month
 */
function generateAttendanceReport(month, year) {
  const attendance = getKidAttendance();
  // School days are always Mon-Fri (5 days per week)
  const schoolDays = generateSchoolDaysForMonth(month, year);
  
  // Create report
  const report = {
    month: month,
    year: year,
    totalSchoolDays: schoolDays.length,
    kids: []
  };
  
  attendance.forEach(kid => {
    const daysAttending = kid.days.length;
    const expectedDays = schoolDays.filter(day => kid.days.includes(day.getDay())).length;
    
    report.kids.push({
      name: kid.kidName,
      daysPerWeek: daysAttending,
      expectedDaysThisMonth: expectedDays
    });
  });
  
  return report;
}

