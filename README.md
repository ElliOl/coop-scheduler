# Co-op Preschool Scheduler

Simple email-based co-op scheduling for Google Sheets.

## Setup

1. Install clasp: `npm install -g @google/clasp`
2. Login: `clasp login`
3. Push code: `clasp push`
4. Open spreadsheet (check `.clasp.json` for the URL)

## Usage

1. Run `createSimpleSheets` in Apps Script to create sheets
2. Add parents: Name, Email, Kid Name, Days/Week
3. Set school days pattern in Settings (e.g., "Monday,Wednesday,Friday")
4. Generate schedule from menu
5. Sync to calendar

## Commands

- `clasp push` - Deploy code
- `clasp open-script` - Open Apps Script editor
