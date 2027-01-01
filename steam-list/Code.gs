/**
 * The Frost Fair Steam list: saves sign-ups in this Google Sheet, sends the confirmation email,
 * and sends the three news emails when someone writes YES in the tab "Emails to send".
 * @OnlyCurrentDoc
 */
const FROM = 'hello@olmibytes.se';            // must be a "Send mail as" address in this Gmail account
const SITE = 'https://frostfair.olmibytes.se';
const HEAD = ['Email', 'Signed up', 'Confirmed', 'Last email', 'Emails sent', 'Token', 'Steam page', 'Demo', 'Early access'];   // the last three: when that email went out
const DAY = 86400000;
const KEEP_UNCONFIRMED = 30;                  // days, promised on the privacy page
const AT_MOST = 3;                            // emails to one address, so nobody can flood a stranger's inbox
const NEW_PER_DAY = 1000;                     // sign-ups a day, so a robot cannot fill the sheet
const STEAM = /^https:\/\/store\.steampowered\.com\/app\/\d+(\/\S*)?$/, STEAM_OR_ITCH = /^https:\/\/(store\.steampowered\.com\/app\/\d+(\/\S*)?|[a-z0-9-]+\.itch\.io\/\S+)$/;
const NEWS = [                                // only the first version: after setup, change subject and text in the tab
  { name: 'Steam page', button: 'Open the Steam page', link: STEAM, subject: 'You can wishlist Frost Fair on Steam now',
    text: 'The Steam page for Frost Fair is open.\n\nIf you want to play it, put it on your wishlist. Steam then tells you when it is out, and it helps a small studio like ours a lot.' },
  { name: 'Demo', button: 'Play the demo', link: STEAM_OR_ITCH, subject: 'The Frost Fair demo is out',
    text: 'You can play the Frost Fair demo now. It is free, for PC and Mac.\n\nWe would love to hear how your fair went. Just answer this email.' },
  { name: 'Early access', button: 'See it on Steam', link: STEAM, subject: 'Frost Fair is out in early access',
    text: 'Early access has started: you can buy Frost Fair on Steam and play it now.\n\nThis is the last email on this list. We delete your address within a month. Thank you for waiting with us.' },
];
const NEWS_HEAD = ['Email', 'Subject', 'Text', 'Link', 'Send? (TEST or YES)', 'Status'];
const NEWS_LEAVE = 40;                        // news stops here, so new sign-ups still get their confirmation the same day
const LEAVE = 20;                             // of Google's 100 emails a day, kept for Oleg

/** Run this once by hand. It prepares the sheet, starts the hourly round and says if the sender is ready. */
function setup() {
  sheet_().getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  newsSheet_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('news').timeBased().everyMinutes(10).create();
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

/** Every ten minutes: look in the tab "Emails to send". TEST sends one to ourselves, YES sends to everyone confirmed. */
function news() {
  const until = Date.now() + 4 * 60000;       // Google stops a script after six minutes
  NEWS.forEach((kind, k) => {
    const n = news_(k);
    if (!n || !n.word || n.word === 'DONE') return;
    const wrong = !canSend_() ? 'The sender ' + FROM + ' is missing in Gmail.' : !n.subject || !n.text ? 'Subject or text is empty.' : !kind.link.test(n.link) ? 'The link is missing or looks wrong.' : '';
    if (wrong) return n.write('', 'Nothing was sent. ' + wrong);
    if (n.word === 'TEST') {
      n.write('', 'Sending the test…');
      try { mailNews_(kind, n, FROM, 'test'); } catch (error) { return n.write('', 'The test was not sent: ' + error.message); }
      PropertiesService.getScriptProperties().setProperty('tested' + k, n.print);
      return n.write('', 'Test sent to ' + FROM + '. If it looks right, write YES.');
    }
    if (n.word !== 'YES') return n.write(null, 'Write TEST or YES.');
    if (!tested_(k, n)) return n.write('', 'Nothing was sent. Write TEST first: this subject, text and link have not been tested.');
    sendNews_(kind, k, until);
  });
}

function sendNews_(kind, k, until) {
  const lock = LockService.getScriptLock(), col = HEAD.indexOf(kind.name) + 1;
  let failed = 0;
  while (Date.now() < until) {
    if (!lock.tryLock(25000)) return;
    let n, p;
    try {                                     // the lock is let go before each email, so sign-ups never wait for this
      n = news_(k);
      if (!n || n.word !== 'YES') return;     // emptied: stop
      if (!tested_(k, n)) return n.write('', 'Stopped: something was changed while it was going out. Write TEST, then YES, to go on. Nobody gets it twice.');
      const people = rows_().filter(p => isDate_(p.confirmed) && p.token), waiting = people.filter(p => !p.news[k]);
      const count = people.filter(p => isDate_(p.news[k])).length, lost = people.length - count - waiting.length;
      if (!waiting.length) {
        const last = k === NEWS.length - 1 ? ' Delete the list before ' + new Date(Date.now() + 30 * DAY).toISOString().slice(0, 10) + ', as promised.' : '';
        return n.write('DONE', 'Sent to ' + count + '.' + (lost ? ' Failed: ' + lost + ', marked in the list.' : '') + last);
      }
      if (MailApp.getRemainingDailyQuota() <= NEWS_LEAVE) return n.write(null, 'Sent to ' + count + ' so far, ' + waiting.length + ' left. Goes on by itself when Google allows more emails, within a day. Empty the YES to stop.');
      n.write(null, 'Sending: ' + count + ' so far, ' + waiting.length + ' left. Empty the YES to stop.');
      p = waiting[0];
      sheet_().getRange(p.row, col).setValue(new Date());   // noted before it is sent, so nobody can get it twice
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
    try { mailNews_(kind, n, p.email, p.token); failed = 0; } catch (error) {
      console.error('One news email was not sent: ' + error.message);
      if (!lock.tryLock(25000)) return;
      try {
        const now = byToken_(p.token);
        if (now) sheet_().getRange(now.row, col).setValue('failed');
        if (++failed === 3) return n.write('', 'Stopped after three errors in a row: ' + error.message);
      } finally { lock.releaseLock(); }
    }
  }
}

function mailNews_(kind, n, to, token) {
  const no = SITE + '/confirm.html#no=' + token, parts = n.text.split(/\n\s*\n/).map(x => x.trim()).filter(Boolean);
  const text = parts.join('\n\n') + `\n\n${kind.button}: ${n.link}\n\nYou get this because you joined the waiting list for Frost Fair.\nTo be taken off the list: ${no}\n\nOlmi Bytes AB, Sweden\n${FROM}`;
  const html = page_(parts.map(x => '<p>' + safe_(x).replace(/\n/g, '<br>') + '</p>').join('\n') + `
${button_(safe_(n.link), kind.button)}
<p style="font-size:14px;color:#c9d3e6">You get this because you joined the waiting list for Frost Fair.<br><a href="${no}" style="color:#c9d3e6">Take me off the list</a></p>`);
  GmailApp.sendEmail(to, n.subject, text, { from: FROM, name: 'Frost Fair', htmlBody: html });
}

/** One row of the tab "Emails to send", found by its name. */
function news_(k) {
  const s = newsSheet_(), all = s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), NEWS_HEAD.length).getValues();
  const i = all.findIndex(v => String(v[0]).trim() === NEWS[k].name);
  if (i < 0) return null;
  const [, subject, text, link, word] = all[i].map(x => String(x).trim());
  return { subject, text, link, word: word.toUpperCase(), print: JSON.stringify([subject, text, link]),
    write: (send, status) => { if (send !== null) s.getRange(i + 2, 5).setValue(send); s.getRange(i + 2, 6).setValue(status); SpreadsheetApp.flush(); } };
}

function tested_(k, n) { return PropertiesService.getScriptProperties().getProperty('tested' + k) === n.print; }
function isDate_(x) { return Object.prototype.toString.call(x) === '[object Date]'; }
function safe_(x) { return x.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

function newsSheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName('Emails to send');
  if (!s) {
    s = book.insertSheet('Emails to send', 1);
    s.getRange('A:F').setNumberFormat('@').setWrap(true).setVerticalAlignment('top');
    s.setColumnWidths(2, 5, 220);
    s.appendRow(NEWS_HEAD);
    NEWS.forEach(n => s.appendRow([n.name, n.subject, n.text, '', '', 'Not sent. Put in the link, then write TEST.']));
    s.setFrozenRows(1);
  }
  return s;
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
  const html = page_(`<p>You joined the waiting list for Frost Fair. Please confirm that this is your address.</p>
${button_(yes, 'Yes, put me on the list')}
<p>After that we write three times: when you can wishlist it on Steam, when the demo is out, and when early access starts.</p>
<p style="font-size:14px;color:#c9d3e6">If it was not you, do nothing. We delete your address within about a month.<br><a href="${no}" style="color:#c9d3e6">Take me off the list</a></p>`);
  // counted before it is sent: if something breaks in between, nobody gets the same email every hour
  sheet_().getRange(p.row, 4, 1, 2).setValues([[now, p.sent + 1]]);
  try {
    GmailApp.sendEmail(p.email, 'One click, and you are on the Frost Fair list', text, { from: FROM, name: 'Frost Fair', htmlBody: html });
  } catch (error) { console.error('One email was not sent: ' + error.message); }
}

function page_(inside) {
  return `<div style="background:#0a1228;padding:32px 16px"><div style="max-width:480px;margin:0 auto;color:#fff6e4;font:17px/1.6 Georgia,serif">
<p style="font-size:26px;font-weight:bold;margin:0 0 16px;color:#ffd9a0">Frost Fair</p>
${inside}
<p style="font-size:14px;color:#c9d3e6">Olmi Bytes AB, Sweden · ${FROM}</p>
</div></div>`;
}

function button_(link, words) { return `<p style="margin:24px 0"><a href="${link}" style="background:#ffb057;color:#0a1228;font-weight:bold;text-decoration:none;padding:12px 22px;border-radius:10px;display:inline-block">${words}</a></p>`; }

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
  return s.getRange(2, 1, n, HEAD.length).getValues().map((v, i) => ({ row: i + 2, email: String(v[0]).trim().toLowerCase(), asked: v[1], confirmed: v[2], last: v[3], sent: Number(v[4]) || 0, token: String(v[5]), news: v.slice(6) }));
}

function byToken_(token) { return /^[0-9a-f]{32}$/.test(token) && rows_().find(p => p.token === token); }

function say_(ok, p) {
  if (p.plain) return ContentService.createTextOutput(ok ? 'Thank you. We have sent you an email, please click the link in it. It can take a while.' : 'That did not go through. Please go back and try again.');
  return ContentService.createTextOutput(JSON.stringify({ ok })).setMimeType(ContentService.MimeType.JSON);
}
