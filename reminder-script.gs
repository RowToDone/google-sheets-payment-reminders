// Automatic reminder emails for unpaid invoices in Google Sheets.
// Works alone, or as a second file next to the invoice script.

const REMINDER = {
  testMode: true,                // true = every email goes to YOU, and the sheet is not changed
  business: 'Your Business',
  currency: '$',
  tab: 'Invoices',
  hour: 9,                       // daily run, between 9 and 10 am
  // days: negative = before the due date, positive = after it. Keep them in order.
  steps: [
    { days: -3, subject: 'Invoice {number} is due on {due}',
      text: 'A quick note that invoice {number} for {total} is due on {due}.' },
    { days: 1, subject: 'Invoice {number} was due on {due}',
      text: 'Invoice {number} for {total} was due on {due}, and I have not seen the payment yet.' },
    { days: 7, subject: 'Invoice {number} is overdue',
      text: 'Invoice {number} for {total} is still unpaid. It was due on {due}. When can I expect the payment?' },
    { days: 14, subject: 'Please reply about invoice {number}',
      text: 'Invoice {number} for {total} was due on {due} and is still unpaid. Please pay it this week, or reply so we can sort it out.' },
  ],
};

// Run this once from the Apps Script editor
function setUpReminders() {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(REMINDER.tab);
  if (!sheet) {
    sheet = ss.insertSheet(REMINDER.tab);
    sheet.getRange(1, 1, 1, 6).setValues([['Name', 'Email', 'Due Date', 'Status', 'Invoice #', 'Total']]);
    sheet.setFrozenRows(1);
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  ['Last Reminder', 'Reminder #'].forEach(title => {
    if (!headers.includes(title)) {
      headers.push(title);
      sheet.getRange(1, headers.length).setValue(title);
    }
  });

  removeReminderTriggers('reminderMenu');
  ScriptApp.newTrigger('reminderMenu').forSpreadsheet(ss).onOpen().create();
}

function reminderMenu() {
  SpreadsheetApp.getUi()
    .createMenu('Reminders')
    .addItem('Send reminders now', 'sendRemindersNow')
    .addItem('Turn on daily reminders', 'turnOnDailyReminders')
    .addItem('Turn off daily reminders', 'turnOffDailyReminders')
    .addToUi();
}

function sendRemindersNow() {
  const ui = SpreadsheetApp.getUi();
  if (!REMINDER.testMode) {
    const answer = ui.alert('Send real reminders to customers now?', ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;
  }
  const report = runReminders();
  ui.alert(report.length ? report.join('\n') : 'Nobody needs a reminder today.');
}

function turnOnDailyReminders() {
  removeReminderTriggers('dailyReminders');
  ScriptApp.newTrigger('dailyReminders').timeBased().everyDays(1).atHour(REMINDER.hour).create();
  SpreadsheetApp.getUi().alert(REMINDER.testMode
    ? 'Daily reminders are on, but test mode is still on too. Customers will not get anything.'
    : 'Daily reminders are on.');
}

function turnOffDailyReminders() {
  removeReminderTriggers('dailyReminders');
  SpreadsheetApp.getUi().alert('Daily reminders are off.');
}

// The daily run. You get a short summary, but only when something happened.
function dailyReminders() {
  const report = runReminders();
  if (!report.length) return;
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: 'Payment reminders: today\'s summary',
    body: report.join('\n'),
  });
}

function runReminders() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return ['Reminders are already being sent.'];
  try {
    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName(REMINDER.tab);
    if (!sheet) throw new Error('No tab named "' + REMINDER.tab + '"');
    const [headers, ...rows] = sheet.getDataRange().getValues();
    ['Name', 'Email', 'Due Date', 'Status', 'Invoice #', 'Total', 'Last Reminder', 'Reminder #'].forEach(title => {
      if (!headers.includes(title)) throw new Error('Column "' + title + '" is missing');
    });

    const report = [];
    rows.forEach((values, i) => {
      const invoice = {};
      headers.forEach((title, c) => { invoice[title] = values[c]; });
      if (invoice['Status'] !== 'Sent') return;
      try {
        const line = remindOne(ss.getSpreadsheetTimeZone(), sheet, headers, invoice, i + 2);
        if (line) report.push(line);
      } catch (e) {
        report.push('Row ' + (i + 2) + ' NOT sent: ' + e.message);
      }
    });
    return report;
  } finally {
    lock.releaseLock();
  }
}

function remindOne(zone, sheet, headers, invoice, row) {
  const due = invoice['Due Date'];
  if (!(due instanceof Date)) throw new Error('due date is not a real date');

  // Only the latest step that is due, so an old invoice never gets several emails at once
  const now = new Date();
  const late = dayNumber(now, zone) - dayNumber(due, zone);
  const step = REMINDER.steps.filter(s => late >= s.days).length;
  if (step <= (Number(invoice['Reminder #']) || 0)) return '';

  if (!invoice['Email']) throw new Error('email is missing');
  if (typeof invoice['Total'] !== 'number') throw new Error('total is not a number');

  const details = {
    number: invoice['Invoice #'],
    due: Utilities.formatDate(due, zone, 'MMMM d, yyyy'),
    total: REMINDER.currency + invoice['Total'].toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','),
  };
  const write = text => text.replace(/\{(number|due|total)\}/g, (_, key) => details[key]);
  const message = REMINDER.steps[step - 1];

  // Attach the PDF made by the invoice script, if there is one
  const file = String(invoice['PDF'] || '').match(/[-\w]{25,}/);
  MailApp.sendEmail({
    to: REMINDER.testMode ? Session.getEffectiveUser().getEmail() : invoice['Email'],
    name: REMINDER.business,
    subject: write(message.subject),
    body:
      'Hi ' + invoice['Name'] + ',\n\n' +
      write(message.text) + '\n\n' +
      'If you have already paid, thank you, and please ignore this email.\n\n' +
      'Thanks,\n' + REMINDER.business,
    attachments: file ? [DriveApp.getFileById(file[0]).getBlob()] : [],
  });

  if (!REMINDER.testMode) {
    sheet.getRange(row, headers.indexOf('Last Reminder') + 1).setValue(now);
    sheet.getRange(row, headers.indexOf('Reminder #') + 1).setValue(step);
    SpreadsheetApp.flush();
  }

  const isLast = step === REMINDER.steps.length;
  return invoice['Name'] + ': reminder ' + step + ' for ' + details.total +
    (REMINDER.testMode ? ' (test, sent to you)' : ' sent') +
    (isLast ? '. That was the last one, so give them a call.' : '');
}

function dayNumber(date, zone) {
  const [y, m, d] = Utilities.formatDate(date, zone, 'yyyy-MM-dd').split('-').map(Number);
  return Date.UTC(y, m - 1, d) / 86400000;
}

function removeReminderTriggers(name) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === name)
    .forEach(t => ScriptApp.deleteTrigger(t));
}
