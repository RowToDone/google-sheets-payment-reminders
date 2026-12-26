# Google Sheets payment reminder script

A free Google Apps Script that emails customers before and after an invoice is due. It stops when you mark the invoice `Paid`.

## Set it up

1. Open a blank Google Sheet. Go to **Extensions > Apps Script**, delete what's there, and paste in [`reminder-script.gs`](reminder-script.gs).
2. Change `business` and `currency` at the top. Leave `testMode` on `true`. Save.
3. Choose `setUpReminders` next to the Run button, click **Run**, and allow the permissions.
4. Refresh the sheet. In the **Invoices** tab, add one row per invoice and set its status to `Sent`. Leave the last two columns empty.
5. Choose **Reminders > Send reminders now**. In test mode every email comes to you and the sheet doesn't change.
6. When it looks right, mark anyone who has paid as `Paid`, change `testMode` to `false` and save. Then choose **Reminders > Turn on daily reminders**.

Already using the [invoice script](https://github.com/RowToDone/google-sheets-invoices)? Keep it, and paste this one into a second script file. Both use the same tab, and reminders include the PDF invoice.

## Before you use it

- The script asks for access to email, Google Sheets and Google Drive. Sheets and Drive access cover all your files, not just invoices. Read the code before you agree.
- It runs in your own Google account and has no code that sends your data to any other service.
- It can't see your bank account. It keeps sending until you mark an invoice `Paid` or the fourth email has gone out.
- Google limits how many emails a script can send each day. [See the current limits](https://developers.google.com/apps-script/guides/services/quotas).

Made by Row to Done. Free to use and change for your own business. It comes with no warranty.
