/**
 * Studio 145 website enquiries -> Google Sheet "website leads"
 * Deployed as a web app (Execute as: Me, Who has access: Anyone); the contact form posts to its /exec URL.
 */
const SHEET_ID = '10OezqoxRKf191Cy8WekKr7cHcJddrpPq5vs6aVgtbpg';

const NOTIFY = 'info@studio145.in';   // who gets an email for each enquiry; leave '' to switch off
const FIELDS = ['name', 'company', 'email', 'phone', 'type', 'city', 'message', 'page'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    const p = (e && e.parameter) || {};
    if (p.website) return ok_();                      // spam trap filled in: ignore quietly
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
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
