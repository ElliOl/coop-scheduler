/**
 * CalendarSync - Functions for syncing with Google Calendar
 */

/**
 * Sync schedule to Google Calendar
 */
function syncScheduleToCalendar() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = getSettings();
    if (!settings.calendarId) {
      ss.toast('Calendar ID not set in Settings!', 'Calendar Sync Error', 5);
      return;
    }
    
    const calendar = CalendarApp.getCalendarById(settings.calendarId);
    if (!calendar) {
      ss.toast('Calendar not found! Check Calendar ID.', 'Calendar Sync Error', 5);
      return;
    }
    
    const scheduleSheet = ss.getSheetByName(SHEETS.SCHEDULE);
    if (!scheduleSheet) {
      ss.toast('Schedule sheet not found!', 'Calendar Sync Error', 5);
      return;
    }
    
    const data = scheduleSheet.getDataRange().getValues();
    if (data.length < 2) {
      ss.toast('No schedule data found to sync.', 'Calendar Sync', 3);
      return;
    }
    
    const headers = data[0];
    const dateIdx = headers.indexOf('Date');
    const emailIdx = headers.indexOf('Parent Email');
    const nameIdx = headers.indexOf('Parent Name');
    const kidIdx = headers.indexOf('Kid Name');
    const statusIdx = headers.indexOf('Status');
    const eventIdIdx = headers.indexOf('Calendar Event ID');
    
    if (dateIdx === -1 || nameIdx === -1) {
      ss.toast('Schedule sheet missing required columns!', 'Calendar Sync Error', 5);
      return;
    }
    
    let deleted = 0;
    let created = 0;
    let skipped = 0;
    
    // Collect all dates that will have events (to determine date range for deletion)
    const scheduleDates = new Set();
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[dateIdx]) {
        const date = new Date(row[dateIdx]);
        if (!isNaN(date.getTime())) {
          scheduleDates.add(date.getTime());
        }
      }
    }
    
    // Determine date range for deletion (from earliest to latest schedule date, plus buffer)
    let minDate = null;
    let maxDate = null;
    if (scheduleDates.size > 0) {
      const dates = Array.from(scheduleDates).map(t => new Date(t));
      minDate = new Date(Math.min(...dates));
      maxDate = new Date(Math.max(...dates));
      // Add buffer: start 1 day before, end 1 day after
      minDate.setDate(minDate.getDate() - 1);
      maxDate.setDate(maxDate.getDate() + 1);
    } else {
      // If no dates, use a safe range
      const now = new Date();
      minDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
      maxDate = new Date(now.getFullYear() + 1, now.getMonth(), 31);
    }
    
    // First pass: Delete ALL "Co-op Day" events in the date range
    // This ensures we delete old events even if Event IDs are missing
    try {
      const events = calendar.getEvents(minDate, maxDate);
      
      for (const event of events) {
        const eventTitle = event.getTitle();
        if (eventTitle.startsWith('Co-op Day -')) {
          try {
            event.deleteEvent();
            deleted++;
          } catch (e) {
            Logger.log('Error deleting event: ' + e.toString());
          }
        }
      }
      
      Logger.log(`Deleted ${deleted} old "Co-op Day" events in date range`);
    } catch (e) {
      Logger.log('Error deleting old events: ' + e.toString());
      // Continue even if deletion fails
    }
    
    // Clear all event IDs from the sheet after deletion
    if (eventIdIdx !== -1) {
      const eventIdColumnRange = scheduleSheet.getRange(2, eventIdIdx + 1, scheduleSheet.getLastRow() - 1, 1);
      eventIdColumnRange.clearContent();
    }
    
    // Second pass: Create new calendar events and store their IDs
    const eventIdUpdates = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[dateIdx]) {
        eventIdUpdates.push(['']); // Keep empty for blank rows
        continue;
      }
      
      const date = new Date(row[dateIdx]);
      const parentName = row[nameIdx] || 'TBD';
      const kidName = row[kidIdx] || '';
      const status = row[statusIdx] || 'Scheduled';
      
      if (isNaN(date.getTime()) || status === 'Needs Coverage' || status === 'Cancelled') {
        skipped++;
        eventIdUpdates.push(['']); // Keep empty for skipped rows
        continue;
      }
      
      const title = `Co-op Day - ${parentName}${kidName ? ' (' + kidName + ')' : ''}`;
      const startTime = new Date(date);
      startTime.setHours(9, 0, 0, 0);
      const endTime = new Date(date);
      endTime.setHours(15, 0, 0, 0);
      
      try {
        const event = calendar.createEvent(title, startTime, endTime);
        const newEventId = event.getId();
        eventIdUpdates.push([newEventId]);
        created++;
      } catch (e) {
        Logger.log('Error creating event for ' + date + ': ' + e.toString());
        skipped++;
        eventIdUpdates.push(['']); // Keep empty on error
      }
    }
    
    // Batch update event IDs in the sheet
    if (eventIdIdx !== -1 && eventIdUpdates.length > 0) {
      scheduleSheet.getRange(2, eventIdIdx + 1, eventIdUpdates.length, 1).setValues(eventIdUpdates);
    }
    
    // Use toast instead of alert to avoid "Working" indicator
    let message = '';
    if (deleted > 0) {
      message += `Deleted ${deleted} old events. `;
    }
    if (created > 0) {
      message += `Created ${created} new events`;
      if (skipped > 0) {
        message += ` (${skipped} skipped)`;
      }
    } else {
      message = 'No events created. Check schedule data.';
    }
    
    ss.toast(message, 'Calendar Sync Complete', 5);
  } catch (e) {
    Logger.log('Error in syncScheduleToCalendar: ' + e.toString());
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ss.toast('Error syncing to calendar: ' + e.toString(), 'Calendar Sync Error', 5);
  }
}

