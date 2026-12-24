const SHEET_NAME = 'Sheet1';   // tab that holds the tickets
const USERS_TAB  = 'Users';    // optional tab: column A = name, column B = email

// Column numbers
const COL = { DATE: 1, TICKET: 2, SUBJECT: 3, PRIORITY: 4, RAISER: 5,
              REASON: 6, STAKEHOLDER: 7, CC: 8, COMMENT: 9, STATUS: 10 };

// Run this ONCE from the Apps Script editor
function setup() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEET_NAME);

  // Status drop-down in column J, taken from the list in K2:K10
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(sheet.getRange('K2:K10'), true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.STATUS, sheet.getMaxRows() - 1).setDataValidation(rule);

  // Remove old copies of the trigger, then create one
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'handleEdit')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
}

function handleEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== SHEET_NAME) return;

  // 1. Date and time in column A, once D, E, F and G are filled
  const first = Math.max(range.getRow(), 2);
  for (let row = first; row <= range.getLastRow(); row++) {
    const v = sheet.getRange(row, 1, 1, COL.STATUS).getValues()[0];
    const filled = [COL.PRIORITY, COL.RAISER, COL.REASON, COL.STAKEHOLDER]
      .every(c => v[c - 1] !== '');
    if (filled && v[COL.DATE - 1] === '') {
      sheet.getRange(row, COL.DATE)
        .setValue(new Date())
        .setNumberFormat('dd/mm/yyyy hh:mm');
    }
  }

  // 2. Email when a single status cell changes
  if (range.getRow() < 2 || range.getColumn() !== COL.STATUS ||
      range.getNumRows() > 1 || range.getNumColumns() > 1) return;
  if (!e.value || e.value === e.oldValue) return;

  sendStatusMail(sheet, range.getRow(), e.oldValue);
}

function sendStatusMail(sheet, row, oldStatus) {
  const ss = sheet.getParent();
  const v = sheet.getRange(row, 1, 1, COL.STATUS).getDisplayValues()[0];
  const get = c => v[c - 1];

  const to = unique(toEmails(ss, get(COL.STAKEHOLDER))
    .concat(toEmails(ss, get(COL.RAISER))));
  const cc = unique(toEmails(ss, get(COL.CC))).filter(x => !to.includes(x));

  if (to.length === 0) {
    ss.toast('No valid email found in column E or G. Mail not sent.');
    return;
  }

  const subject = `[Ticket ${get(COL.TICKET)}] ${get(COL.SUBJECT)} - ${get(COL.STATUS)}`;
  const body = [
    'Hello,',
    '',
    'The status of the ticket below has been updated.',
    '',
    `Ticket no: ${get(COL.TICKET)}`,
    `Subject: ${get(COL.SUBJECT)}`,
    `Priority: ${get(COL.PRIORITY)}`,
    `Raised by: ${get(COL.RAISER)}`,
    `Raised on: ${get(COL.DATE)}`,
    `Reason: ${get(COL.REASON)}`,
    `Status: ${oldStatus || '-'} -> ${get(COL.STATUS)}`,
    `Comment: ${get(COL.COMMENT) || '-'}`,
    '',
    `Sheet: ${ss.getUrl()}`,
    '',
    'Regards'
  ].join('\n');

  MailApp.sendEmail({ to: to.join(','), cc: cc.join(','), subject: subject, body: body });
  ss.toast('Status mail sent to ' + to.join(', '));
}

// Accepts emails, or names listed in the Users tab (comma separated)
function toEmails(ss, text) {
  const users = ss.getSheetByName(USERS_TAB);
  const list = users ? users.getDataRange().getValues() : [];
  return String(text).split(/[,;]/).map(s => s.trim()).filter(s => s)
    .map(s => {
      if (s.includes('@')) return s;
      const match = list.find(r => String(r[0]).trim().toLowerCase() === s.toLowerCase());
      return match ? String(match[1]).trim() : '';
    })
    .filter(s => s.includes('@'));
}

function unique(arr) {
  return Array.from(new Set(arr));
}
