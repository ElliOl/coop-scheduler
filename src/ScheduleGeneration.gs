/**
 * ScheduleGeneration - Functions for generating schedules
 */

/**
 * Generate schedule for a month
 * Auto-generates school days based on pattern, distributes assignments
 */
function generateScheduleForMonth(month = null, year = null) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();
    const targetMonth = month || (now.getMonth() + 1);
    const targetYear = year || now.getFullYear();
    
    // Get parents
    const parents = getParents();
    if (parents.length === 0) {
      const msg = 'No parents found! Make sure:\n1. Enrollment sheet exists\n2. Column headers include "Parent Name" (or "Name") and "Email"\n3. Rows have email addresses filled in\n\nCheck the execution log for details.';
      ss.toast('No parents found! Check logs for details.', 'Error', 5);
      Logger.log('ERROR: No parents found. Check Enrollment sheet structure.');
      return;
    }
    
    // Auto-generate school days for the month (Mon-Fri, 5 days per week)
    const schoolDays = generateSchoolDaysForMonth(targetMonth, targetYear);
    
    Logger.log(`Generated ${schoolDays.length} school days for ${targetMonth}/${targetYear}`);
    Logger.log('First 5 school days: ' + schoolDays.slice(0, 5).map(d => d.toLocaleDateString() + ' (' + ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][d.getDay()] + ')').join(', '));
    
    if (schoolDays.length === 0) {
      ss.toast('No school days found for this month!', 'Error', 5);
      return;
    }
    
    // Clear existing schedule for this month
    clearMonthSchedule(targetMonth, targetYear);
    
    // Generate assignments
    const assignments = distributeAssignments(parents, schoolDays);
    
    // Save to schedule sheet
    saveAssignments(assignments);
    
    // Apply status column formatting
    setupScheduleStatusFormatting();
    
    Logger.log(`Generated ${assignments.length} assignments`);
    
    // Show initial success message (before sync)
    ss.toast(`Generating ${assignments.length} assignments for ${targetMonth}/${targetYear}. Syncing to calendar...`, 'Schedule Generator', 3);
    
    // Automatically sync to calendar
    syncScheduleToCalendar();
  } catch (e) {
    Logger.log('Error in generateScheduleForMonth: ' + e.toString());
    ss.toast('Error generating schedule: ' + e.toString(), 'Error', 5);
  }
}

/**
 * Auto-generate school days for the month
 * Always Monday through Friday (5 days per week)
 */
function generateSchoolDaysForMonth(month, year) {
  const schoolDays = [];
  const lastDay = new Date(year, month, 0);
  
  // School days are Monday (1) through Friday (5)
  // 0=Sunday, 1=Monday, 2=Tuesday, 3=Wednesday, 4=Thursday, 5=Friday, 6=Saturday
  const schoolDayNumbers = [1, 2, 3, 4, 5]; // Mon, Tue, Wed, Thu, Fri
  
  // Iterate through all days in month
  for (let d = 1; d <= lastDay.getDate(); d++) {
    const date = new Date(year, month - 1, d);
    const dayOfWeek = date.getDay(); // 0=Sunday, 1=Monday, etc.
    
    // Check if this day is a school day (Mon-Fri)
    if (schoolDayNumbers.includes(dayOfWeek)) {
      schoolDays.push(date);
    }
  }
  
  // Verify we got 5 days per week (log day names for first week)
  const dayNames = schoolDays.slice(0, 5).map(d => ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][d.getDay()]);
  Logger.log(`Generated ${schoolDays.length} school days (Mon-Fri). First week: ${dayNames.join(', ')}`);
  
  return schoolDays;
}

/**
 * Distribute assignments evenly across parents
 * Parents can be assigned any school day (not limited to their kid's days)
 */
function distributeAssignments(parents, schoolDays) {
  const assignments = [];
  
  // Calculate total assignments needed (sum of all parent requirements)
  const totalNeeded = parents.reduce((sum, p) => sum + p.monthlyRequirement, 0);
  
  // Shuffle for fairness
  const shuffledParents = [...parents].sort(() => Math.random() - 0.5);
  const shuffledDays = [...schoolDays].sort(() => Math.random() - 0.5);
  
  // Track assignments per parent
  const parentAssignments = {};
  parents.forEach(p => parentAssignments[p.email] = 0);
  
  // First pass: assign each parent up to their requirement
  let dayIndex = 0;
  for (const parent of shuffledParents) {
    let assigned = 0;
    const target = parent.monthlyRequirement;
    
    while (assigned < target && dayIndex < shuffledDays.length) {
      const day = shuffledDays[dayIndex];
      dayIndex++;
      
      assignments.push({
        date: day,
        parentEmail: parent.email,
        parentName: parent.name,
        kidName: parent.kidName,
        status: 'Scheduled'
      });
      
      parentAssignments[parent.email]++;
      assigned++;
    }
  }
  
  // Second pass: distribute remaining days evenly among all parents
  while (dayIndex < shuffledDays.length) {
    // Find parent with fewest assignments relative to their requirement
    let bestParent = shuffledParents[0];
    let bestRatio = (parentAssignments[bestParent.email] || 0) / (bestParent.monthlyRequirement || 1);
    
    for (const p of shuffledParents) {
      const ratio = (parentAssignments[p.email] || 0) / (p.monthlyRequirement || 1);
      if (ratio < bestRatio) {
        bestParent = p;
        bestRatio = ratio;
      }
    }
    
    const day = shuffledDays[dayIndex];
    dayIndex++;
    
    assignments.push({
      date: day,
      parentEmail: bestParent.email,
      parentName: bestParent.name,
      kidName: bestParent.kidName,
      status: 'Scheduled'
    });
    
    parentAssignments[bestParent.email]++;
  }
  
  return assignments;
}

