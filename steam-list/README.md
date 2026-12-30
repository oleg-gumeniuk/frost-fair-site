# The Steam list

The sign-up on the website saves addresses in a private Google Sheet. `Code.gs` is the sheet's script: it saves, sends the confirmation email, confirms, removes, and every hour writes to those still waiting and deletes those who never confirmed within 30 days.

- Only rows with a time under "Confirmed" may get the Steam emails.
- Delete a row in the sheet to take someone off. Sorting is fine. Leave the columns in their order.
- Google sends at most 100 emails a day from a private account. The script stops at 80; the rest go the next day.
- After a change to `Code.gs`: paste it in the sheet (Extensions, Apps Script), then Deploy, Manage deployments, Edit, New version. The address stays the same.
- The web app's address is in `index.html` (twice) and `confirm.html` (once).
- Test: `node --test steam-list/test.mjs`
