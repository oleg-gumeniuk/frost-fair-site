// node --test steam-list/test.mjs : runs Code.gs against a small stand-in for Google's services.
import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";
const code = readFileSync(new URL("Code.gs", import.meta.url), "utf8"), DAY = 86400000, LINK = "https://store.steampowered.com/app/123/Frost_Fair/";
function world({ aliases = ["hello@olmibytes.se"], quota = 100 } = {}) {
  const w = { mail: [], quota, aliases, now: Date.UTC(2027, 0, 5, 12), tabs: {}, props: {}, locked: false, fail: () => false, triggers: 0, log: [] };
  class Clock extends Date { constructor(...a) { a.length ? super(...a) : super(w.now); } static now() { return w.now; } }
  const tab = name => ({
    getLastRow: () => w.tabs[name].length, appendRow: r => w.tabs[name].push([...r]), deleteRow: r => w.tabs[name].splice(r - 1, 1), setFrozenRows() {}, setColumnWidths() {},
    getRange: (r, c, h = 1, n = 1) => { const t = w.tabs[name], look = { setNumberFormat: () => look, setWrap: () => look, setVerticalAlignment: () => look }; return typeof r === "string" ? look : { getValues: () => Array.from({ length: h }, (_, i) => Array.from({ length: n }, (_, j) => t[r - 1 + i]?.[c - 1 + j] ?? "")), setValue: v => { t[r - 1][c - 1] = v; }, setValues: v => v.forEach((x, i) => x.forEach((y, j) => { t[r - 1 + i][c - 1 + j] = y; })) }; } });
  let id = 0;
  const g = vm.createContext({ Date: Clock, console: { log: x => w.log.push(x), error: x => w.log.push(x) },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: n => w.tabs[n] && tab(n), insertSheet: n => { w.tabs[n] = []; return tab(n); } }), flush() {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => w.props[k] ?? null, setProperty: (k, v) => { w.props[k] = v; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => !w.locked && (w.locked = true), releaseLock() { w.locked = false; } }) },
    Utilities: { getUuid: () => (++id).toString(16).padStart(32, "0").replace(/^(.{8})(.{4})(.{4})(.{4})/, "$1-$2-$3-$4-") },
    MailApp: { getRemainingDailyQuota: () => w.quota }, GmailApp: { getAliases: () => w.aliases, sendEmail: (to, subject, text, o) => { w.onMail?.(to); if (w.fail(to)) throw new Error("no"); w.quota--; w.now += 4000; w.mail.push({ to, subject, text, ...o }); } },
    ScriptApp: { getProjectTriggers: () => [], newTrigger: () => ({ timeBased: () => ({ everyHours: () => ({ create: () => w.triggers++ }), everyMinutes: () => ({ create: () => w.triggers++ }) }) }) },
    ContentService: { MimeType: { JSON: 1 }, createTextOutput: t => ({ t, setMimeType() { return this; } }) } });
  vm.runInContext(code, g);
  w.post = p => { const t = g.doPost({ parameter: p }).t; return p.plain ? t : JSON.parse(t).ok; };
  w.hour = () => g.hourly(); w.setup = () => g.setup(); w.people = () => (w.tabs["Steam list"] ?? []).slice(1);
  w.news = () => g.news(); w.row = k => w.tabs["Emails to send"][k + 1];
  w.join = n => { for (let i = 0; i < n; i++) { w.quota = 100; w.post({ email: `p${i}@b.se` }); w.post({ yes: w.mail.at(-1).text.match(/#yes=(\w+)/)[1] }); } w.mail.length = 0; w.quota = 100; };
  w.ready = k => { w.row(k)[3] = LINK; w.row(k)[4] = "test"; w.news(); w.mail.length = 0; w.quota = 100; };
  return w;
}
test("sign up, confirm, leave", () => {
  const w = world(); w.setup(); assert.equal(w.triggers, 2); assert.match(w.log[0], /^Ready/);
  assert.equal(w.post({ email: " A@b.se " }), true);
  assert.equal(w.mail.length, 1); assert.equal(w.mail[0].to, "a@b.se"); assert.equal(w.mail[0].from, "hello@olmibytes.se");
  const token = w.mail[0].text.match(/#yes=([0-9a-f]{32})/)[1];
  assert.equal(w.people()[0][2], ""); assert.equal(w.post({ yes: token }), true); assert.ok(w.people()[0][2]);
  w.now += 5 * DAY; w.post({ email: "a@b.se" }); assert.equal(w.mail.length, 1); assert.equal(w.people().length, 1);
  assert.equal(w.post({ no: token }), true); assert.equal(w.people().length, 0); assert.equal(w.post({ yes: token }), false);
});
test("nobody can be flooded", () => { const w = world({ quota: 1e4 }); for (let i = 0; i < 240; i++) { w.post({ email: "a@b.se" }); w.hour(); w.now += 3600000; } assert.equal(w.mail.length, 3); });
test("no sender yet: the address waits, never a mail from another address", () => {
  const w = world({ aliases: ["oleg@olmibytes.se"] }); w.setup(); assert.match(w.log[0], /NO emails/);
  assert.equal(w.post({ email: "a@b.se" }), true); assert.equal(w.mail.length, 0);
  w.aliases.push("hello@olmibytes.se"); w.hour(); w.hour(); assert.equal(w.mail.length, 1);
});
test("Google's limit: the rest go the next day", () => { const w = world(); for (let i = 0; i < 90; i++) w.post({ email: `a${i}@b.se` }); assert.equal(w.mail.length, 80); w.hour(); assert.equal(w.mail.length, 80); w.quota = 100; w.hour(); assert.equal(w.mail.length, 90); assert.equal(new Set(w.mail.map(m => m.to)).size, 90); });
test("unconfirmed go after 30 days, confirmed stay", () => {
  const w = world(); for (const e of ["a@b.se", "c@d.se", "e@f.se"]) w.post({ email: e });
  w.post({ yes: w.mail[1].text.match(/#yes=(\w+)/)[1] }); w.now += 29 * DAY; w.hour(); assert.equal(w.people().length, 3);
  w.now += 2 * DAY; w.hour(); assert.deepEqual(w.people().map(r => r[0]), ["c@d.se"]);
});
test("robots, bad addresses, formulas", () => {
  const w = world(); assert.equal(w.post({ email: "x@y.se", website: "spam" }), true); w.setup(); assert.equal(w.people().length, 0);
  for (const email of [undefined, "", "a", "a@b", "a b@c.se", "a@b.se,c@d.se", "x<a@b.se>", "=1+1@b.se", "+a@b.se"]) assert.equal(w.post({ email }), false, email);
  assert.equal(w.post({ email: "first.last+frost@mail.example.com" }), true); assert.match(w.post({ email: "q@b.se", plain: "1" }), /^Thank you/);
  for (let i = 0; i < 1100; i++) w.post({ email: `r${i}@b.se` }); assert.equal(w.people().length, 1000);
});
test("news: nothing goes out without a link, a test and YES", () => {
  const w = world(); w.setup(); w.join(3); w.post({ email: "unsure@b.se" }); w.mail.length = 0;
  w.news(); w.row(0)[4] = "YES"; w.news(); assert.match(w.row(0)[5], /link/); assert.equal(w.row(0)[4], "");
  w.row(0)[3] = "https://evil.example/app/1"; w.row(0)[4] = "TEST"; w.news(); assert.match(w.row(0)[5], /link/);
  w.row(0)[3] = LINK; w.row(0)[4] = "YES"; w.news(); assert.match(w.row(0)[5], /TEST first/); assert.equal(w.mail.length, 0);
  w.row(0)[4] = "Test "; w.news(); w.news(); assert.deepEqual(w.mail.map(m => m.to), ["hello@olmibytes.se"]); assert.match(w.row(0)[5], /Test sent/);
  w.row(0)[2] += " More."; w.row(0)[4] = "YES"; w.news(); assert.equal(w.mail.length, 1); assert.match(w.row(0)[5], /TEST first/);
  w.row(0)[4] = "TEST"; w.news(); w.row(0)[4] = "yes"; w.mail.length = 0; w.news(); w.news();
  assert.deepEqual(w.mail.map(m => m.to), ["p0@b.se", "p1@b.se", "p2@b.se"]); assert.equal(w.row(0)[4], "DONE"); assert.match(w.row(0)[5], /^Sent to 3\.$/);
  assert.ok(w.mail[0].text.includes(LINK)); assert.ok(w.mail[0].text.includes("#no=" + w.people()[0][5])); assert.equal(w.mail[0].from, "hello@olmibytes.se");
  w.ready(2); w.row(2)[4] = "YES"; w.news(); assert.equal(w.mail.length, 3); assert.match(w.row(2)[5], /Delete the list before 2027-02/);
});
test("news: over several days, people leave, sign-ups go on, nobody twice", () => {
  const w = world(); w.setup(); w.join(150); w.ready(1); w.row(1)[4] = "YES";
  let other = 0; w.onMail = to => { if (to === "p5@b.se" && !other++) { assert.equal(w.post({ no: w.people()[2][5] }), true); assert.equal(w.post({ email: "new@b.se" }), true); } };
  w.news(); assert.equal(w.quota, 40); assert.match(w.row(1)[5], /left/); w.news(); assert.equal(w.quota, 40);
  for (let d = 0; d < 3; d++) { w.quota = 100; w.news(); }
  const sent = w.mail.filter(m => /demo/.test(m.subject)).map(m => m.to); assert.equal(sent.length, 150); assert.equal(new Set(sent).size, 150); assert.equal(w.row(1)[4], "DONE"); assert.ok(!sent.includes("new@b.se"));
});
test("news: stop by emptying the cell, by a change, and after errors", () => {
  const w = world(); w.setup(); w.join(9); w.ready(0); w.row(0)[4] = "YES"; w.onMail = to => { if (to === "p1@b.se") w.row(0)[4] = ""; }; w.news(); assert.equal(w.mail.length, 2);
  w.row(0)[4] = "YES"; w.onMail = to => { if (to === "p3@b.se") w.row(0)[1] = "Other"; }; w.news(); assert.equal(w.mail.length, 4); assert.match(w.row(0)[5], /^Stopped/);
  w.onMail = null; w.ready(0); w.row(0)[4] = "YES"; w.fail = to => to === "p4@b.se"; w.news(); assert.equal(w.mail.length, 4); assert.match(w.row(0)[5], /Sent to 8\. Failed: 1/);
  const v = world(); v.setup(); v.join(9); v.ready(0); v.row(0)[4] = "YES"; v.fail = () => true; v.news(); assert.equal(v.row(0)[4], ""); assert.match(v.row(0)[5], /three errors/); assert.equal(v.people().filter(p => p[6] === "failed").length, 3);
});
test("news: an older sheet gets the new columns, its people stay, strange rows are left out", () => {
  const w = world(); w.tabs["Steam list"] = [["Email", "Signed up", "Confirmed", "Last email", "Emails sent", "Token"], ["a@b.se", new Date(), new Date(w.now), new Date(), 1, "a".repeat(32)], Array(14).fill("x@y.se")];
  w.setup(); assert.equal(w.tabs["Steam list"][0][8], "Early access"); w.setup(); assert.equal(w.tabs["Emails to send"].length, 4);
  w.ready(0); w.row(0)[4] = "YES"; w.news(); assert.deepEqual(w.mail.map(m => m.to), ["a@b.se"]);
});
