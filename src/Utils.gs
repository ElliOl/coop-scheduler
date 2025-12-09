/**
 * Utils - Utility functions
 */

/**
 * Check if two dates are the same day
 */
function sameDate(date1, date2) {
  return date1.getFullYear() === date2.getFullYear() &&
         date1.getMonth() === date2.getMonth() &&
         date1.getDate() === date2.getDate();
}

/**
 * Get settings from Settings sheet
 */
function getSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  
  if (!settingsSheet) return {};
  
  const data = settingsSheet.getDataRange().getValues();
  const settings = {};
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][1]) {
      settings[data[i][0]] = data[i][1];
    }
  }
  
  return {
    calendarId: settings['Calendar ID'] || '',
    slackWebhook: settings['Slack Webhook URL'] || ''
  };
}

