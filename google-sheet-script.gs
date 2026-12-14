/**
 * Studio 145 website enquiries -> Google Sheet
 *
 * 1. Create a Google Sheet (e.g. "Studio 145 - Website enquiries").
 * 2. In the sheet: Extensions > Apps Script. Delete what is there and paste this file.
 * 3. Click Deploy > New deployment > type "Web app".
 *      Execute as: Me      Who has access: Anyone
 *    Approve the permissions Google asks for.
 * 4. Copy the Web app URL (ends in /exec) and send it to Claude; it goes into contact.html.
 */

const NOTIFY = 'info@studio145.in';   // who gets an email for each enquiry; leave '' to switch off
const FIELDS = ['name', 'company', 'email', 'phone', 'type', 'city', 'message', 'page'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    const p = (e && e.parameter) || {};
    if (p.website) return ok_();                      // spam trap filled in: ignore quietly
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Received', 'Name', 'Company', 'Email', 'Phone', 'Project type', 'City', 'Message', 'Page']);
      sheet.setFrozenRows(1);
    }
    const clean = v => String(v || '').slice(0, 5000).replace(/^[=+\-@]/, "'$&");   // stop formulas being injected
    sheet.appendRow([new Date()].concat(FIELDS.map(k => clean(p[k]))));
    if (NOTIFY) {
      MailApp.sendEmail({
        to: NOTIFY,
        replyTo: p.email || NOTIFY,
        subject: 'New website enquiry: ' + (p.name || 'no name') + (p.type ? ' (' + p.type + ')' : ''),
        body: FIELDS.map(k => k + ': ' + (p[k] || '')).join('\n')
      });
    }
    return ok_();
  } finally {
    lock.releaseLock();
  }
}

function ok_() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}
