/**
 * The Frost Fair Steam list: saves sign-ups in this Google Sheet and sends the confirmation email.
 * @OnlyCurrentDoc
 */
const FROM = 'hello@olmibytes.se';            // must be a "Send mail as" address in this Gmail account
const SITE = 'https://frostfair.olmibytes.se';
const HEAD = ['Email', 'Signed up', 'Confirmed', 'Last email', 'Emails sent', 'Token'];
const DAY = 86400000;
const KEEP_UNCONFIRMED = 30;                  // days, promised on the privacy page
const AT_MOST = 3;                            // emails to one address, so nobody can flood a stranger's inbox
const NEW_PER_DAY = 1000;                     // sign-ups a day, so a robot cannot fill the sheet
const LEAVE = 20;                             // of Google's 100 emails a day, kept for Oleg

/** Run this once by hand. It prepares the sheet, starts the hourly round and says if the sender is ready. */
function setup() {
  const s = sheet_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();
  console.log(canSend_() ? 'Ready. Emails go out from ' + FROM : 'The sheet is ready, but NO emails will go out: add ' + FROM + ' in Gmail under Settings, Accounts, "Send mail as". Then run setup again.');
}

function doPost(e) {
  const p = e.parameter, lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return say_(false, p);
  try {
    if (p.yes) return say_(confirm_(p.yes, new Date()), p);
    if (p.no) { leave_(p.no); return say_(true, p); }
    if (p.website) return say_(true, p);      // the hidden field: only robots fill it in
    return say_(join_(p.email, new Date()), p);
  } finally { lock.releaseLock(); }
}

/** Every hour: write to those still waiting, delete those who never confirmed. */
function hourly() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return;
  try {
    const now = new Date(), people = rows_();
    for (let i = people.length - 1; i >= 0; i--) {   // from the bottom, because deleting moves the rows below
      const p = people[i];
      if (p.confirmed) continue;
      if (now - (p.last || p.asked || now) > KEEP_UNCONFIRMED * DAY) sheet_().deleteRow(p.row);
    }
    rows_().filter(p => !p.confirmed && !p.sent && p.token).forEach(p => write_(p, now));
  } finally { lock.releaseLock(); }
}

function join_(text, now) {
  const email = String(text || '').trim().toLowerCase();
  if (email.length > 254 || !/^[a-z0-9_][^\s@<>"',;:\\\/()]*@[a-z0-9.-]+\.[a-z]{2,}$/.test(email)) return false;
  const people = rows_();
  let p = people.find(x => x.email === email);
  if (!p) {
    if (people.filter(x => now - x.asked < DAY).length >= NEW_PER_DAY) return false;
    const token = Utilities.getUuid().replace(/-/g, '');
    sheet_().appendRow([email, now, '', '', 0, token]);
    p = rows_().find(x => x.token === token);
  }
  if (!p.confirmed && p.sent < AT_MOST && now - (p.last || 0) >= DAY) write_(p, now);
  return true;                                // the same answer whether or not the address was here
}

function confirm_(token, now) {
  const p = byToken_(token);
  if (p && !p.confirmed) sheet_().getRange(p.row, 3).setValue(now);
  return !!p;
}

function leave_(token) {
  const p = byToken_(token);
  if (p) sheet_().deleteRow(p.row);
}

function write_(p, now) {
  if (!canSend_() || MailApp.getRemainingDailyQuota() <= LEAVE) return;   // the hourly round tries again
  const yes = SITE + '/confirm.html#yes=' + p.token, no = SITE + '/confirm.html#no=' + p.token;
  const text = `Hello,

You joined the waiting list for Frost Fair. Please confirm that this is your address:
${yes}

After that we write three times: when you can wishlist it on Steam, when the demo is out, and when early access starts.

If it was not you, do nothing. We delete your address within about a month.
To be taken off the list at any time: ${no}

Olmi Bytes AB, Sweden
${FROM}`;
  const html = `<div style="background:#0a1228;padding:32px 16px"><div style="max-width:480px;margin:0 auto;color:#fff6e4;font:17px/1.6 Georgia,serif">
<p style="font-size:26px;font-weight:bold;margin:0 0 16px;color:#ffd9a0">Frost Fair</p>
<p>You joined the waiting list for Frost Fair. Please confirm that this is your address.</p>
<p style="margin:24px 0"><a href="${yes}" style="background:#ffb057;color:#0a1228;font-weight:bold;text-decoration:none;padding:12px 22px;border-radius:10px;display:inline-block">Yes, put me on the list</a></p>
<p>After that we write three times: when you can wishlist it on Steam, when the demo is out, and when early access starts.</p>
<p style="font-size:14px;color:#c9d3e6">If it was not you, do nothing. We delete your address within about a month.<br><a href="${no}" style="color:#c9d3e6">Take me off the list</a></p>
<p style="font-size:14px;color:#c9d3e6">Olmi Bytes AB, Sweden · ${FROM}</p>
</div></div>`;
  // counted before it is sent: if something breaks in between, nobody gets the same email every hour
  sheet_().getRange(p.row, 4, 1, 2).setValues([[now, p.sent + 1]]);
  try {
    GmailApp.sendEmail(p.email, 'One click, and you are on the Frost Fair list', text, { from: FROM, name: 'Frost Fair', htmlBody: html });
  } catch (error) { console.error('One email was not sent: ' + error.message); }
}

function canSend_() { return GmailApp.getAliases().indexOf(FROM) >= 0; }

function sheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName('Steam list');
  if (!s) {
    s = book.insertSheet('Steam list', 0);
    s.getRange('A:A').setNumberFormat('@');   // plain text, so an address can never act as a formula
    s.getRange('F:F').setNumberFormat('@');
    s.getRange('B:D').setNumberFormat('yyyy-mm-dd hh:mm');
    s.appendRow(HEAD);
    s.setFrozenRows(1);
  }
  return s;
}

function rows_() {
  const s = sheet_(), n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, HEAD.length).getValues().map((v, i) => ({ row: i + 2, email: String(v[0]).trim().toLowerCase(), asked: v[1], confirmed: v[2], last: v[3], sent: Number(v[4]) || 0, token: String(v[5]) }));
}

function byToken_(token) { return /^[0-9a-f]{32}$/.test(token) && rows_().find(p => p.token === token); }

function say_(ok, p) {
  if (p.plain) return ContentService.createTextOutput(ok ? 'Thank you. We have sent you an email, please click the link in it. It can take a while.' : 'That did not go through. Please go back and try again.');
  return ContentService.createTextOutput(JSON.stringify({ ok })).setMimeType(ContentService.MimeType.JSON);
}
