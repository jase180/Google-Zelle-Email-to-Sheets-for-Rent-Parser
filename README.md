# Google Zelle Email to Sheets Rent Parser

A small Google Apps Script for tracking rent payments from Gmail alerts into Google Sheets.

This script is intended for a simple landlord workflow:

- Gmail receives Zelle payment alert emails.
- Gmail filters apply a `Rent` label to those emails.
- Apps Script reads unprocessed `Rent` emails.
- The script parses payment details, matches the sender to a tenant, appends a row to a Google Sheet, and labels the Gmail thread as `Rent Processed`.

## Spreadsheet Tabs

The script uses two sheets and creates them if they do not already exist.

### `Tenants`

| Tenant | Unit | SenderPatterns | Active | NeedsReview |
|---|---|---|---|---|

`SenderPatterns` should contain the uppercase sender names or aliases that may appear in bank emails. Multiple patterns can be separated with commas, semicolons, or new lines.

### `Payments`

| ReceivedAt | Bank | Sender | Amount | MatchedTenant | Unit | Memo | EmailSubject | GmailMessageId | Status |
|---|---|---|---|---|---|---|---|---|---|

`GmailMessageId` is used to avoid duplicate processing.

## Gmail Labels

Create these Gmail labels:

- `Rent`
- `Rent Processed`

Your Gmail filters should apply `Rent` to incoming Zelle payment emails.

The processor searches Gmail with:

```text
label:Rent -label:"Rent Processed" newer_than:90d
```

## Setup

1. Create or open the Google Sheet where rent payments should be tracked.
2. Open **Extensions > Apps Script**.
3. Paste the contents of `script.js` into the Apps Script editor.
4. Save the project.
5. Run `runRentProcessor`.
6. Approve the requested Google permissions.

The script uses:

- `GmailApp` to search messages and apply labels.
- `SpreadsheetApp` to create tabs and append rows.
- `Logger.log` for debugging.

## Main Functions

### `runRentProcessor()`

Processes matching Gmail threads and appends payment rows.

### `diagnoseRentProcessor()`

Logs basic setup information:

- active spreadsheet
- label existence
- number of matching Gmail threads
- parse result for the first matching message

### `inspectLatestRentEmails()`

Logs the latest Rent emails and their `getPlainBody()` output. This is useful when bank email formats change.

Important: this function can log private email contents. Do not share Apps Script execution logs after running it.

## Dry Run Mode

Set this near the top of `script.js`:

```js
var DRY_RUN = true;
```

When enabled, the script logs the rows it would create but does not write to the sheet and does not apply the `Rent Processed` Gmail label.

Set it back to `false` for normal processing.

## Supported Email Parsing

Currently supported:

- Chase Zelle payment emails
- U.S. Bank Zelle payment emails

For older U.S. Bank emails that do not identify the payer, the script keeps the sender as `UNKNOWN` instead of incorrectly using the recipient name.

## Reprocessing Failed Emails

If an email was already processed incorrectly:

1. Delete the bad row from `Payments`.
2. Remove the `Rent Processed` label from that Gmail thread.
3. Run `runRentProcessor()` again.

The script skips messages whose `GmailMessageId` already appears in `Payments`.

## Privacy Notes

This repository should not contain tenant names, email bodies, account numbers, Gmail message IDs, credentials, or spreadsheet URLs.

Before committing, avoid adding:

- copied Gmail email bodies
- payment rows from your real sheet
- Apps Script logs
- OAuth credentials or token files
- account numbers or bank details

## Local Syntax Check

If Node.js is installed, you can run:

```powershell
node --check script.js
```

This catches JavaScript syntax errors, but it does not run Google Apps Script APIs locally.
