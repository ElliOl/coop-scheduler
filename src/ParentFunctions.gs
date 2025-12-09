/**
 * ParentFunctions - Functions for parent interactions
 */

/**
 * Mark assignment as unavailable and auto-reschedule
 */
function markUnavailable(email, dateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
  
  if (!scheduleSheet) {
    return { success: false, message: 'Schedule sheet not found' };
  }
  
  const date = new Date(dateStr);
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
    
    if (sameDate(rowDate, date) && rowEmail && rowEmail.toLowerCase() === email.toLowerCase()) {
      foundRow = i + 1;
      break;
    }
  }
  
  if (foundRow === -1) {
    return { success: false, message: 'Assignment not found' };
  }
  
  // Try to find a replacement
  const replacement = findReplacement(date, email);
  
  if (replacement) {
    // Update assignment to new parent
    scheduleSheet.getRange(foundRow, emailIdx + 1).setValue(replacement.email);
    scheduleSheet.getRange(foundRow, headers.indexOf('Parent Name') + 1).setValue(replacement.name);
    scheduleSheet.getRange(foundRow, statusIdx + 1).setValue('Rescheduled');
    
    return { success: true, message: `Rescheduled to ${replacement.name}`, rescheduled: true };
  } else {
    // Mark as needs coverage
    scheduleSheet.getRange(foundRow, statusIdx + 1).setValue('Needs Coverage');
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
  const assignedEmails = currentSchedule.map(a => a.parentEmail.toLowerCase());
  assignedEmails.push(excludeEmail.toLowerCase());
  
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
    if (!assignedEmails.includes(parent.email.toLowerCase())) {
      const count = assignmentCounts[parent.email] || 0;
      if (count < minAssignments && count < parent.monthlyRequirement) {
        minAssignments = count;
        bestParent = parent;
      }
    }
  });
  
  return bestParent ? { email: bestParent.email, name: bestParent.name } : null;
}

