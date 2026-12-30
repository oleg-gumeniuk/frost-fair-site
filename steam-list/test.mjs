// node --test steam-list/test.mjs : runs Code.gs against a small stand-in for Google's services.
import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";
const code = readFileSync(new URL("Code.gs", import.meta.url), "utf8"), DAY = 86400000;
function world({ aliases = ["hello@olmibytes.se"], quota = 100 } = {}) {
  const w = { mail: [], quota, aliases, now: Date.UTC(2027, 0, 5, 12), rows: null, triggers: 0, log: [] };
  class Clock extends Date { constructor(...a) { a.length ? super(...a) : super(w.now); } }
  const s = {
    getLastRow: () => w.rows.length, appendRow: r => w.rows.push([...r]), deleteRow: r => w.rows.splice(r - 1, 1), setFrozenRows() {},
    getRange: (r, c, h = 1, n = 1) => typeof r === "string" ? { setNumberFormat() {} } : { getValues: () => w.rows.slice(r - 1, r - 1 + h).map(x => x.slice(c - 1, c - 1 + n)), setValue: v => { w.rows[r - 1][c - 1] = v; }, setValues: v => v.forEach((x, i) => x.forEach((y, j) => { w.rows[r - 1 + i][c - 1 + j] = y; })) } };
  let id = 0;
  const g = vm.createContext({ Date: Clock, console: { log: x => w.log.push(x), error: x => w.log.push(x) },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: () => w.rows && s, insertSheet: () => { w.rows = []; return s; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    Utilities: { getUuid: () => (++id).toString(16).padStart(32, "0").replace(/^(.{8})(.{4})(.{4})(.{4})/, "$1-$2-$3-$4-") },
    MailApp: { getRemainingDailyQuota: () => w.quota }, GmailApp: { getAliases: () => w.aliases, sendEmail: (to, subject, text, o) => { w.quota--; w.mail.push({ to, text, ...o }); } },
    ScriptApp: { getProjectTriggers: () => [], newTrigger: () => ({ timeBased: () => ({ everyHours: () => ({ create: () => w.triggers++ }) }) }) },
    ContentService: { MimeType: { JSON: 1 }, createTextOutput: t => ({ t, setMimeType() { return this; } }) } });
  vm.runInContext(code, g);
  w.post = p => { const t = g.doPost({ parameter: p }).t; return p.plain ? t : JSON.parse(t).ok; };
  w.hour = () => g.hourly(); w.setup = () => g.setup(); w.people = () => (w.rows ?? []).slice(1);
  return w;
}
test("sign up, confirm, leave", () => {
  const w = world(); w.setup(); assert.equal(w.triggers, 1); assert.match(w.log[0], /^Ready/);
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
