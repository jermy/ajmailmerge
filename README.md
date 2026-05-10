# Mail Merge for Gmail & Google Sheets

A Google Apps Script for sending personalised emails from a Google Spreadsheet using Gmail drafts as templates.

## Features

- **Template drafts** — compose a Gmail draft with no recipients and use `{{column name}}` placeholders to personalise content
- **Send Test Email** — send a single test email to a chosen address using data from a specific spreadsheet row, with a `[TEST]` subject prefix
- **Create Drafts** — generate individual Gmail drafts for each recipient for review before sending
- **Send Emails** — send emails directly to all pending recipients
- **Multiple recipients per row** — supports comma, semicolon, or whitespace-separated email addresses in a single cell
- **Email validation** — checks that all recipient addresses look valid before sending
- **Placeholder validation** — verifies that all `{{placeholders}}` in the template have matching spreadsheet columns
- **Configurable column names** — set which columns contain recipient addresses and send status via the Settings menu, stored per-spreadsheet
- **Inline images and attachments** — preserved from the template draft
- **Sender name** — uses the name from the draft's From field
- **Confirmation dialogs** — shows how many emails will be sent/drafted before proceeding, and a summary afterwards

## Setup

1. Open a Google Spreadsheet with your mail merge data. Ensure it has columns for recipient email addresses and a status column (defaults: "Recipient" and "Email Sent").

2. Open **Extensions > Apps Script** in the spreadsheet menu.

3. Replace the contents of `Code.gs` with the contents of [`Code.gs`](Code.gs) from this repository.

4. Update `appsscript.json` to match [`appsscript.json`](appsscript.json) (you may need to enable "Show manifest file" in the Apps Script editor settings).

5. Save the script and reload the spreadsheet. A **Mail Merge** menu will appear.

6. If your spreadsheet uses different column names, go to **Mail Merge > Settings** to configure them.

7. Compose a Gmail draft to use as your template:
   - Leave the **To** field empty (this is how the script identifies template drafts)
   - Use `{{column name}}` syntax in the subject and body to insert data from the spreadsheet

8. Use the Mail Merge menu to send a test email, create drafts, or send emails.

## How it works

When you select a mode from the menu, the script:

1. Lists your recent Gmail drafts that have no recipients (template drafts) and asks you to pick one
2. Reads the active sheet and matches `{{placeholder}}` markers in the template against column headers
3. For each row without a value in the status column, fills in the template and sends/drafts the email
4. Records the result (timestamp or error message) in the status column

## License

Based on the [Google Apps Script mail merge sample](https://developers.google.com/apps-script/samples/automations/mail-merge) by Martin Hawksey.

Copyright 2022 Martin Hawksey

Licensed under the Apache License, Version 2.0. See the [template source](https://github.com/googleworkspace/apps-script-samples) and [LICENSE](https://www.apache.org/licenses/LICENSE-2.0) for details.

Code and documentation developed using Claude Opus 4.6
