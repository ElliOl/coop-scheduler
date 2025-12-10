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
    .addItem('Format Schedule Status', 'setupScheduleStatusFormatting')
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
  
  // Build HTML content
  let html = `
    <!DOCTYPE html>
    <html>
    <head>
      <base target="_top">
      <style>
        body {
          font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Arial, sans-serif;
          padding: 20px;
          margin: 0;
        }
        h2 {
          margin-top: 0;
          color: #333;
        }
        .report-info {
          background: #f5f5f5;
          padding: 10px;
          border-radius: 4px;
          margin-bottom: 20px;
        }
        .kid-item {
          padding: 8px 0;
          border-bottom: 1px solid #eee;
        }
        .kid-item:last-child {
          border-bottom: none;
        }
        .kid-name {
          font-weight: 600;
          color: #333;
        }
        .kid-details {
          color: #666;
          font-size: 14px;
          margin-top: 4px;
        }
      </style>
    </head>
    <body>
      <h2>Attendance Report - ${month}/${year}</h2>
      <div class="report-info">
        <strong>Total School Days:</strong> ${report.totalSchoolDays}
      </div>
      <div>
  `;
  
  report.kids.forEach(kid => {
    html += `
        <div class="kid-item">
          <div class="kid-name">${kid.name}</div>
          <div class="kid-details">${kid.daysPerWeek} days/week, ${kid.expectedDaysThisMonth} days this month</div>
        </div>
    `;
  });
  
  html += `
      </div>
    </body>
    </html>
  `;
  
  const htmlOutput = HtmlService.createHtmlOutput(html)
    .setWidth(500)
    .setHeight(400);
  
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'Kid Attendance Report');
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

