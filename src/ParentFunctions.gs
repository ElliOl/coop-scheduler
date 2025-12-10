/**
 * ParentFunctions - Functions for parent interactions
 */

/**
 * Helper function to normalize email for comparison (handles numbers and strings)
 */
function normalizeEmail(email) {
  if (email === null || email === undefined) return '';
  return String(email).toLowerCase().trim();
}

/**
 * Mark assignment as unavailable and auto-reschedule
 */
function markUnavailable(email, dateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) {
    return { success: false, message: 'Schedule sheet not found' };
  }
  
  // Parse the date string (format: "YYYY-MM-DD") and normalize to local date
  // Split the ISO string to avoid timezone issues
  const dateParts = dateStr.split('T')[0].split('-');
  const targetDate = new Date(parseInt(dateParts[0]), parseInt(dateParts[1]) - 1, parseInt(dateParts[2]));
  
  Logger.log('=== markUnavailable called ===');
  Logger.log('Email: ' + email + ', Date string: ' + dateStr);
  Logger.log('Parsed target date: ' + targetDate.toISOString());
  
  const data = scheduleSheet.getDataRange().getValues();
  const headers = data[0];
  const dateIdx = headers.indexOf('Date');
  const emailIdx = headers.indexOf('Parent Email');
  const statusIdx = headers.indexOf('Status');
  
  // Find the assignment
  let foundRow = -1;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowDate = new Date(row[dateIdx]);
    const rowEmail = row[emailIdx];
    
    Logger.log(`Row ${i + 1}: date=${rowDate.toISOString()}, email="${rowEmail}"`);
    Logger.log(`  sameDate check: ${sameDate(rowDate, targetDate)}`);
    Logger.log(`  email match: ${rowEmail && normalizeEmail(rowEmail) === normalizeEmail(email)}`);
    
    if (sameDate(rowDate, targetDate) && rowEmail && normalizeEmail(rowEmail) === normalizeEmail(email)) {
      foundRow = i + 1;
      Logger.log(`  MATCH FOUND at row ${foundRow}`);
      break;
    }
  }
  
  if (foundRow === -1) {
    Logger.log('ERROR: Assignment not found');
    return { success: false, message: 'Assignment not found' };
  }
  
  // Get the original parent name before rescheduling (foundRow is 1-based, data is 0-based)
  const originalRow = data[foundRow - 1];
  const nameIdx = headers.indexOf('Parent Name');
  const originalParentName = originalRow[nameIdx] || '';
  
  // Try to find a replacement
  const replacement = findReplacement(targetDate, email);
  
  if (replacement) {
    // Update assignment to new parent
    scheduleSheet.getRange(foundRow, emailIdx + 1).setValue(replacement.email);
    scheduleSheet.getRange(foundRow, headers.indexOf('Parent Name') + 1).setValue(replacement.name);
    // Set status with original parent name in parentheses
    const statusText = originalParentName ? `Rescheduled (from ${originalParentName})` : 'Rescheduled';
    scheduleSheet.getRange(foundRow, statusIdx + 1).setValue(statusText);
    
    Logger.log(`Rescheduled to ${replacement.name} from ${originalParentName}`);
    return { success: true, message: `Rescheduled to ${replacement.name}`, rescheduled: true };
  } else {
    // Mark as needs coverage
    scheduleSheet.getRange(foundRow, statusIdx + 1).setValue('Needs Coverage');
    Logger.log('No replacement found, marked as Needs Coverage');
    return { success: true, message: 'Marked as unavailable. No automatic replacement found.', rescheduled: false };
  }
}

/**
 * Find replacement parent for a date
 */
function findReplacement(targetDate, excludeEmail) {
  const parents = getParents();
  const currentSchedule = getScheduleForDate(targetDate);
  
  // Get emails already assigned this date
  const assignedEmails = currentSchedule.map(a => normalizeEmail(a.parentEmail));
  assignedEmails.push(normalizeEmail(excludeEmail));
  
  // Find parent with fewest assignments this month
  const month = targetDate.getMonth() + 1;
  const year = targetDate.getFullYear();
  const monthSchedule = getScheduleForMonth(month, year);
  
  const assignmentCounts = {};
  parents.forEach(p => assignmentCounts[p.email] = 0);
  
  monthSchedule.forEach(assign => {
    if (assign.parentEmail && assign.status !== 'Needs Coverage') {
      assignmentCounts[assign.parentEmail] = (assignmentCounts[assign.parentEmail] || 0) + 1;
    }
  });
  
  // Find parent not assigned this date, with fewest assignments
  let bestParent = null;
  let minAssignments = Infinity;
  
  parents.forEach(parent => {
    if (!assignedEmails.includes(normalizeEmail(parent.email))) {
      const count = assignmentCounts[parent.email] || 0;
      if (count < minAssignments && count < parent.monthlyRequirement) {
        minAssignments = count;
        bestParent = parent;
      }
    }
  });
  
  return bestParent ? { email: bestParent.email, name: bestParent.name } : null;
}

