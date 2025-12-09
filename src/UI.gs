/**
 * UI - User interface functions (menus, dialogs, reports)
 */

/**
 * Initialize menu
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Co-op Scheduler')
    .addItem('Generate Schedule', 'generateScheduleForMonth')
    .addItem('Parent View', 'showParentView')
    .addItem('Admin Settings', 'showAdminView')
    .addSeparator()
    .addItem('Sync to Calendar', 'syncScheduleToCalendar')
    .addSeparator()
    .addItem('Kid Attendance Report', 'showAttendanceReport')
    .addItem('Validate Enrollment', 'validateEnrollmentFromMenu')
    .addToUi();
}

/**
 * Show attendance report
 */
function showAttendanceReport() {
  const now = new Date();
  const month = now.getMonth() + 1;
  const year = now.getFullYear();
  
  const report = generateAttendanceReport(month, year);
  
  let message = `Attendance Report - ${month}/${year}\n\n`;
  message += `Total School Days: ${report.totalSchoolDays}\n\n`;
  
  report.kids.forEach(kid => {
    message += `${kid.name}: ${kid.daysPerWeek} days/week, ${kid.expectedDaysThisMonth} days this month\n`;
  });
  
  SpreadsheetApp.getUi().alert(message);
}

/**
 * Show simple parent view
 */
function showParentView() {
  const html = HtmlService.createHtmlOutputFromFile('ParentView')
    .setWidth(800)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'My Co-op Schedule');
}

/**
 * Show admin view
 */
function showAdminView() {
  const html = HtmlService.createHtmlOutputFromFile('AdminView')
    .setWidth(900)
    .setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, 'Admin Settings');
}

/**
 * Wrapper for setupEnrollmentValidation when called from menu (has UI context)
 */
function validateEnrollmentFromMenu() {
  setupEnrollmentValidation(true);
}

