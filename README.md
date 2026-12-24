# Tax viewer

A private Google Apps Script web app over yearly tax tabs in a Google Sheet:

- **Prepare**: creates next year's tab with the same layout and formulas, then asks for every figure with last year's value beside it. Answers save to the sheet.
- **Compare**: year-over-year figures for each person and rental.
- **Checks**: automatic review of the tab being prepared, including rent of zero with no reason and receipts dated in the wrong year. Filed tabs are reference only.
- **Copy for Claude**: all years, checks and unanswered questions as text. Access codes are left out.

This repository holds code only. **Never commit tax data here.**

## Set up

1. Open the spreadsheet, then **Extensions > Apps Script**.
2. Replace the contents of `Code.gs` with [Code.gs](Code.gs).
3. Click **+ > HTML**, name it `Index`, and paste in [Index.html](Index.html). Save.
4. Click **Deploy > New deployment**, choose type **Web app**, and set:
   - Execute as: **Me**
   - Who has access: **Only myself**
5. Click **Deploy**, approve the permission request, and bookmark the web app URL.

Google asks for permission to view and manage spreadsheets. The app only writes to the newest tab, and only until its Refund Summary has a result. Make a copy of the spreadsheet before first use.

After changing the code, use **Deploy > Manage deployments > Edit > New version**. Changes to the sheet need no redeploy; reload the page.

## Tab naming

A tab called `Tax N` is the return filed in year N, covering calendar year N-1. New tabs named this way appear automatically. Keep the section headings in column A (such as "Rent Months" and "Income Summary"), because the app finds sections by them.

## Test

`node test/run.js` runs the parser and checks against made-up data.
