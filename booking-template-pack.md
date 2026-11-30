# Booking automation template pack

Free download. Paid setup help: $19 USD through https://link.mercadopago.com.mx/ecosystem (enter 19 USD).

This pack contains a Google Sheets booking layout, conflict checks, reminder logic, and the Apps Script needed to install both triggers. No account creation, no subscription, no testimonials, no income claim. Drafted with AI assistance and reviewed before publication.

## What you get

- Bookings columns for name, email, date, start, end, status, conflict, reminders, and reasons.
- Settings cells for reminder hours, slot length, owner email, opening time, and closing time.
- Helper formulas that normalize dates and times and detect confirmed booking conflicts.
- Apps Script that installs an edit trigger and an hourly reminder trigger.
- Test cases for conflicts, cancellations, non-breaking spaces, reminders, and duplicate email prevention.

## Google Sheets template specification

### Bookings columns

A Created
B Name
C Email
D Date
E Start
F End
G Status
H Conflict
I ReminderSent
J Reason
K ConflictEmailSent
L NormDate
M NormStart
N NormEnd

### Settings cells

B1 Reminder hours, default 24
B2 Slot minutes, default 30
B3 Owner email
B4 Business open
B5 Business close

### Helper formulas

L2:

=IF($D2="","",IF(ISNUMBER($D2),INT($D2),IFERROR(DATEVALUE(TRIM(SUBSTITUTE($D2,CHAR(160)," "))),"")))

M2:

=IF($E2="","",IF(ISNUMBER($E2),$E2-INT($E2),IFERROR(TIMEVALUE(TRIM(SUBSTITUTE($E2,CHAR(160)," "))),"")))

N2:

=IF($F2="","",IF(ISNUMBER($F2),$F2-INT($F2),IFERROR(TIMEVALUE(TRIM(SUBSTITUTE($F2,CHAR(160)," "))),"")))

H2:

=IF(OR($L2="",$M2="",$N2=""),"CHECK INPUT",IF($G2<>"Confirmed","OK",IF(SUMPRODUCT(($L$2:$L$1000=$L2)*($G$2:$G$1000="Confirmed")*($M$2:$M$1000<$N2)*($N$2:$N$1000>$M2)*(ROW($M$2:$M$1000)<>ROW($M2)))>0,"CONFLICT","OK")))

Fill L2:N2 and H2 down to row 1000.

### Data validation

G2:G1000 dropdown: Requested, Confirmed, Cancelled.
D2:F1000 reject invalid input only after helper formula reveals CHECK INPUT.

### Conditional formatting

H2:H1000: red if CONFLICT or CHECK INPUT; green if OK.

## Apps Script setup

1. Extensions → Apps Script.
2. Paste `apps-script.gs` below.
3. Set Settings B3 to the owner email.
4. Run `install` once and authorize.
5. Test with one confirmed row, one overlapping paste, and one reminder due.

## Test cases

- Confirmed 14:00–15:00 plus confirmed 14:30–15:30 → CONFLICT.
- Cancelled 14:30–15:30 → no conflict.
- Pasted date with non-breaking space → normalized or CHECK INPUT, never silently blank.
- Reminder due → one email, ReminderSent = sent, reason written.
- Hourly trigger re-run → no duplicate email.

## apps-script.gs

```javascript
const BOOKINGS = 'Bookings';
const SETTINGS = 'Settings';
const FIRST_ROW = 2;

function install() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('hourlyCheck').timeBased().everyHours(1).create();
}

function onEditInstalled(event) {
  const range = event && event.range;
  if (!range || range.getSheet().getName() !== BOOKINGS) return;
  if (range.getRow() < FIRST_ROW) return;
  checkRow(range.getRow());
}

function normalizedDate(value) {
  if (value instanceof Date) return new Date(value.getTime());
  if (typeof value === 'number') {
    const date = new Date(1899, 11, 30);
    date.setDate(date.getDate() + Math.floor(value));
    return date;
  }
  const text = String(value || '').replace(String.fromCharCode(160), ' ').trim();
  if (!text) return null;
  const isoDate = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (isoDate) return new Date(Number(isoDate[1]), Number(isoDate[2]) - 1, Number(isoDate[3]));
  const parsed = new Date(text);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function normalizedTime(value) {
  if (value instanceof Date) return new Date(value.getTime());
  if (typeof value === 'number') {
    const date = new Date(1899, 11, 30);
    const minutes = Math.round((value - Math.floor(value)) * 1440);
    date.setHours(0, minutes, 0, 0);
    return date;
  }
  const text = String(value || '').replace(String.fromCharCode(160), ' ').trim();
  if (!text) return null;
  const parsed = new Date('1970-01-01 ' + text);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function mergeDateTime(dateValue, timeValue) {
  const date = normalizedDate(dateValue);
  const time = normalizedTime(timeValue);
  if (!date || !time) return null;
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), time.getHours(), time.getMinutes(), 0, 0);
}

function ownerEmail(ss) {
  const email = String(ss.getSheetByName(SETTINGS).getRange('B3').getValue() || '').trim();
  return email || Session.getActiveUser().getEmail();
}

function checkRow(row) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(BOOKINGS);
  const values = sheet.getRange(row, 1, 1, 14).getValues()[0];
  if (values[6] !== 'Confirmed') return;
  const start = mergeDateTime(values[11], values[12]);
  const end = mergeDateTime(values[11], values[13]);
  if (!start || !end || end <= start) {
    sheet.getRange(row, 8).setValue('CHECK INPUT');
    return;
  }
  const all = sheet.getRange(FIRST_ROW, 1, Math.max(1, sheet.getLastRow() - FIRST_ROW + 1), 14).getValues();
  let conflictRow = 0;
  for (let i = 0; i < all.length; i++) {
    const currentRow = FIRST_ROW + i;
    if (currentRow === row || all[i][6] !== 'Confirmed') continue;
    const otherStart = mergeDateTime(all[i][11], all[i][12]);
    const otherEnd = mergeDateTime(all[i][11], all[i][13]);
    if (!otherStart || !otherEnd) continue;
    if (start < otherEnd && end > otherStart) {
      conflictRow = currentRow;
      break;
    }
  }
  if (!conflictRow) {
    sheet.getRange(row, 8).setValue('OK');
    return;
  }
  sheet.getRange(row, 8).setValue('CONFLICT row ' + conflictRow);
  if (values[10] === 'sent') return;
  const subject = 'Booking conflict: ' + values[1];
  const body = 'Row ' + row + ' conflicts with row ' + conflictRow + '.\nName: ' + values[1] + '\nDate: ' + values[3] + '\nStart: ' + values[4] + '\nEnd: ' + values[5];
  MailApp.sendEmail(ownerEmail(ss), subject, body);
  if (values[2]) MailApp.sendEmail(String(values[2]), subject, body);
  sheet.getRange(row, 11).setValue('sent');
  sheet.getRange(row, 10).setValue('conflict row ' + conflictRow + ' ' + new Date().toISOString());
}

function hourlyCheck() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = ss.getSheetByName(SETTINGS);
  const hours = Number(settings.getRange('B1').getValue()) || 24;
  const sheet = ss.getSheetByName(BOOKINGS);
  const last = sheet.getLastRow();
  if (last < FIRST_ROW) return;
  const values = sheet.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, 14).getValues();
  const now = new Date();
  const limit = new Date(now.getTime() + hours * 60 * 60 * 1000);
  for (let i = 0; i < values.length; i++) {
    const row = FIRST_ROW + i;
    const value = values[i];
    if (value[6] !== 'Confirmed' || value[8] === 'sent' || String(value[7]).indexOf('CONFLICT') === 0) continue;
    const start = mergeDateTime(value[11], value[12]);
    if (!start || start < now || start > limit) continue;
    const subject = 'Reminder: ' + value[1] + ' at ' + value[4];
    const body = 'Reminder for row ' + row + '.\nName: ' + value[1] + '\nDate: ' + value[3] + '\nStart: ' + value[4] + '\nEnd: ' + value[5];
    MailApp.sendEmail(ownerEmail(ss), subject, body);
    if (value[2]) MailApp.sendEmail(String(value[2]), subject, body);
    sheet.getRange(row, 9).setValue('sent');
    sheet.getRange(row, 10).setValue('reminder ' + new Date().toISOString());
  }
}
```
