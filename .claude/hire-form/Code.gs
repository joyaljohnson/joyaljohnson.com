/**
 * joyaljohnson.com "Send a message" form > Google Sheet + automatic reply from Gmail.
 *
 * Install: open the Google Sheet that should collect messages, go to
 * Extensions > Apps Script, paste this whole file over the default code, save,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Paste the Web app URL into FORM_ENDPOINT at the bottom of hire.html.
 *
 * Your email address is never written in this file: the reply uses the address
 * of the Google account the script runs as. To get new-message alerts in a
 * different inbox, add a Script Property NOTIFY_EMAIL (Project Settings) with
 * that address; otherwise alerts go to the account the script runs as.
 */

var SHEET_NAME = 'Messages';
var DAILY_REPLY_LIMIT = 40;        // stop auto-replies after this many in one day
var SAME_ADDRESS_HOURS = 24;       // one auto-reply per address in this window
var SITE = 'https://joyaljohnson.com';

function doPost(e) {
  try {
    var p = (e && e.parameter) || {};
    // Bots fill the hidden field; pretend success and do nothing.
    if (p._gotcha) return json_({ ok: true });

    var name = clean_(p.name, 80);
    var email = clean_(p.email, 120).toLowerCase();
    var company = clean_(p.company, 120);
    var message = String(p.message || '').trim().slice(0, 4000);

    if (!name || !message || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) {
      return json_({ ok: false, error: 'invalid' });
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var sheet = sheet_();
      var replied = shouldReply_(sheet, email);
      sheet.appendRow([new Date(), safe_(name), safe_(email), safe_(company), safe_(message), replied ? 'Sent' : 'Skipped']);

      var me = Session.getEffectiveUser().getEmail();
      if (replied) sendReply_(name, email, me);
      var notifyTo = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL') || me;
      notifyMe_(notifyTo, name, email, company, message, replied);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  }
}

/** Opening the URL in a browser just confirms the script is live. */
function doGet() {
  return json_({ ok: true, status: 'Form endpoint is running.' });
}

function sendReply_(name, email, me) {
  var first = name.split(' ')[0];
  var body =
    'Hi ' + first + ',\n\n' +
    'Thanks for getting in touch through ' + SITE.replace('https://', '') + '. ' +
    'You can reach me directly at ' + me + ', and I\'ll reply to your message personally soon.\n\n' +
    'CV: ' + SITE + '/assets/joyal-johnson-cv.pdf\n' +
    'Case studies: ' + SITE + '/#builds\n' +
    'LinkedIn: https://www.linkedin.com/in/jo11/\n\n' +
    'Best wishes,\nJoyal Johnson';
  // The visitor's own message is deliberately not repeated here, so the form
  // can't be used to send someone else's text from this Gmail account.
  MailApp.sendEmail({
    to: email,
    subject: 'Thanks for getting in touch, from Joyal Johnson',
    body: body,
    name: 'Joyal Johnson',
    replyTo: me
  });
}

function notifyMe_(me, name, email, company, message, replied) {
  MailApp.sendEmail({
    to: me,
    subject: 'New message from joyaljohnson.com: ' + name + (company ? ' (' + company + ')' : ''),
    body: 'Name: ' + name + '\nEmail: ' + email + '\nCompany: ' + (company || '-') +
          '\nAuto-reply: ' + (replied ? 'sent' : 'skipped (limit reached or repeat address)') +
          '\n\n' + message,
    replyTo: email
  });
}

/** Skip the auto-reply if this address was answered recently or today's limit is used up. */
function shouldReply_(sheet, email) {
  if (MailApp.getRemainingDailyQuota() < 5) return false;
  var rows = sheet.getLastRow() - 1;
  if (rows < 1) return true;
  var data = sheet.getRange(2, 1, rows, 6).getValues();
  var now = Date.now(), dayStart = new Date(); dayStart.setHours(0, 0, 0, 0);
  var today = 0;
  for (var i = 0; i < data.length; i++) {
    var when = new Date(data[i][0]).getTime(), sent = data[i][5] === 'Sent';
    if (!sent) continue;
    if (when >= dayStart.getTime()) today++;
    if (String(data[i][2]).replace(/^'/, '').toLowerCase() === email && now - when < SAME_ADDRESS_HOURS * 3600e3) return false;
  }
  return today < DAILY_REPLY_LIMIT;
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['Received', 'Name', 'Email', 'Company', 'Message', 'Auto-reply']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function clean_(v, max) {
  return String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
}

/** Stop a submission starting with = + - @ from running as a spreadsheet formula. */
function safe_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor (select testSetup, then Run) to approve access and create the sheet tab. */
function testSetup() {
  sheet_();
  Logger.log('Sheet ready. Replies will come from ' + Session.getEffectiveUser().getEmail());
}
