# The Steam list

The sign-up on the website saves addresses in a private Google Sheet. `Code.gs` is the sheet's script: it saves, sends the confirmation email, confirms, removes, and every hour writes to those still waiting and deletes those who never confirmed within 30 days.

## Sending the three emails

The tab "Emails to send" has one row each for the Steam page, the demo and early access. It works from a phone.

1. Put in the link, and change the subject or text if needed.
2. Write TEST under "Send?". Within about ten minutes one email comes to hello@olmibytes.se.
3. If it looks right, write YES. It goes to everyone confirmed who has not had it, at most about 60 a day, and goes on by itself the next day. Empty the cell to stop.

After any change to subject, text or link, a new TEST is needed. Each person's row says when each email went out, so nobody gets one twice. This runs the saved code: after a change to it, save and run `setup` once. Only what the website calls (`doPost`) needs a new deployment.

## Good to know

- Only rows with a time under "Confirmed" may get the Steam emails.
- Delete a row in the sheet to take someone off. Sorting is fine. Leave the columns in their order.
- Google sends at most 100 emails a day from a private account. The script stops at 80; the rest go the next day.
- After a change to `Code.gs`: paste it in the sheet (Extensions, Apps Script), then Deploy, Manage deployments, Edit, New version. The address stays the same.
- The web app's address is in `index.html` (twice) and `confirm.html` (once).
- Test: `node --test steam-list/test.mjs`
