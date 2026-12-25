# Gsheet-MailMerge

Turn one Gmail draft into personalised emails from Google Sheets. Preview each message, catch duplicate addresses, then **send now**, **schedule delivery** or **create Gmail drafts**.

**v2.2.2** · [Try the demo](#try-the-demo) · [Install](#install) · [Google Apps Script](./mailmerge.gs) · [Full-size preview](./assets/mail-merge-preview.png)

![Mail merge demo showing a switch from Aisha at Northstar to Rohan at Fieldwork, selection of two rows, a Cc and attachment check, and simulated draft creation.](./assets/mail-merge-demo.gif)

## Try the demo

Open [demo.html](./demo.html) on GitHub, click **Download raw file**, then open the downloaded file in your browser. The demo works offline with sample data. It needs no Google account and sends nothing.

1. Click the right arrow in **Email preview**. Watch the name, company and subject change.
2. Choose **Selected · 2** → **Create drafts** → **Review merge**.
3. Check the shared Cc and attachment, then click **Create 2 drafts**. Use **Reset demo** to start again.

## Install

The entire tool, including the interface, fits in [mailmerge.gs](./mailmerge.gs).

1. Open your Google Sheet and choose **Extensions → Apps Script**.
2. Copy all of `mailmerge.gs` into the editor. In a new project, replace the sample `myFunction`. Keep any unrelated code.
3. Save the project and reload the spreadsheet.
4. Choose **Mail Merge → Open mail merge**. Review the requested permissions and authorise the account you want to send from.

### Practise in Sheets

Choose **Mail Merge → Add practice tab**. Open Mail Merge again and select **All rows → Write here → Example → Create drafts**.

You should see **2 Ready**, **1 Needs a fix** and **1 Skipped**. Click a count to see why. Kabir’s address is invalid, and Aarav appears twice.

You can stop at the preview. Confirming creates **two real Gmail drafts**. The practice addresses are blocked for sending and scheduling.

## Personalise your emails

Put unique headings in row 1. Use one row per recipient and replace the sample addresses before sending.

| NAME | EMAIL | COMPANY |
| --- | --- | --- |
| Aisha | aisha@example.com | Northstar |
| Rohan | rohan@example.com | Fieldwork |

Save a Gmail draft with the subject `Demo Day with {{COMPANY}}` and a message like this.

```text
Hi {{NAME}},

Could someone from {{COMPANY}} mentor our student founders at Campus Demo Day?
Would you have ten minutes to talk this week?

Thanks,
Manish Kumar
```

For the first row, the subject becomes **Demo Day with Northstar** and the greeting becomes **Hi Aisha,**.

- **Merge fields** use column headings. Keep each `{{FIELD}}` together in ordinary text. Missing values are flagged.
- **Gmail draft** preserves formatting, inline images and attachments. The preview lists file names and sizes. Outgoing emails include the full files. Use **Write here** for plain text.
- **Custom subjects** come from the optional `SUBJECT` column when enabled. Blank cells use the template subject.
- **Reload** refreshes the sheet, Gmail drafts, quota and preview. Save and close any edited draft first.

## Review and deliver

> [!IMPORTANT]
> **The Gmail draft’s Cc receives a copy of every merged email by default.** Turn this off under **Sender & copy options** if needed. The script ignores the draft’s To and Bcc. Use the sheet for recipients and optional `CC` and `BCC` columns for per-row copies.

1. Select the rows you need before opening Mail Merge. **All rows** includes hidden and filtered rows.
2. Check the row counts. Repeated To addresses and rows already marked in either tracking column are skipped.
3. Use **Send test to me** to check the current message and attachments in your own inbox. Tests omit Cc and Bcc and leave sheet tracking unchanged.
4. Choose a mode, click **Review merge**, then confirm.

| Mode | What happens |
| --- | --- |
| **Send now** | Sends one email per ready row. Keep the window open until the job finishes. |
| **Schedule** | Uses the spreadsheet’s time zone. You can close Sheets after confirmation. The timer checks every minute, so delivery can be late. |
| **Create drafts** | Saves one draft per ready row in Gmail for manual review. Nothing is sent. |

The green counter estimates how many emails fit your quota. Every To, Cc and Bcc address counts. With 94 recipient slots, one To and one Cc per message, you can send **47 emails**.

## Track a merge

The script adds `STATUS` and `DRAFT DATE` when needed. Keep both columns editable. Open **Activity** to check schedules, cancel pending work or resume an interrupted immediate merge.

- Leave reviewed rows and the Gmail template unchanged while a job is pending. Changes can stop delivery.
- If a row says **Check Gmail**, check **Sent** and **Drafts** before retrying.
- For a new campaign, use a fresh tab with empty tracking columns.

<details>
<summary><strong>Troubleshooting and updates</strong></summary>

- **Missing menu** — Save the script from **Extensions → Apps Script** in the target sheet, then reload the sheet.
- **Wrong account** — Open a private window and sign in only to the intended Google account.
- **Missing timer** — Open **Activity** and click **Reload**. Check pending jobs before choosing **Restart scheduler**. Overdue jobs may run immediately.
- **Updates** — The dialog checks [updates.json](https://github.com/ManishAttry/Gsheet-MailMerge/blob/main/updates.json) for version notices and tips. The request excludes sheet and email content. Linked images in drafts may contact their hosts. Code upgrades are manual.
- **Upgrading** — Let active jobs finish first. For v2.0 schedules, check Sent, cancel the old jobs and schedule only the remaining rows again. From v1, remove only the old `runScheduledAllEmails` and `runScheduledSelectedEmails` triggers.

</details>

## Support

[Report an issue](https://github.com/ManishAttry/Gsheet-MailMerge/issues) with your version and steps to reproduce it. Remove personal data from screenshots. If the tool saved you time, consider starring the repository.

Created by [Manish Kumar](https://github.com/ManishAttry) · [MIT License](https://github.com/ManishAttry/Gsheet-MailMerge/blob/main/LICENSE)
