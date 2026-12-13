# Tzila camp registration

Google Apps Script snippets for an event signup sheet (not a standalone server). A later copy of the form loader is in `2025 event/`.

## Run

Paste each `.js` file into the Apps Script project bound to the Google Sheet, and use `form_code.html` as the form UI. `intialSetup` in `load_to sheet.js` stores the spreadsheet id. Drive folder ids and the Slides template id are constants at the top of the scripts.

## Algorithm

1. The HTML form posts to `doPost` (`load_to sheet.js`). The script locks, appends a row on `Sheet1`, and can upload a file into the Drive folder.
2. `transferFalseData` copies rows that are not approved onto the sheet `Approve payment`.
3. `saveChanges` writes the approval column from `Approve payment` back onto `Sheet1` by serial number.
4. `generateTicketsInSlides` skips rows that already have a PDF link, copies the Slides template, and stores the ticket link.
5. `sendWhatsAppLinks` skips rows with no ticket link or with a WhatsApp link already filled, then sends the ticket.

## Stack

- Google Apps Script, Google Sheets, Drive, Slides
- Bootstrap form HTML
