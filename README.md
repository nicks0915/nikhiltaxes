# Tax viewer

A private, read-only Google Apps Script web app that shows yearly tax tabs from a Google Sheet: a year-over-year comparison, every section of each tab, automatic checks, and a text export to paste into Claude.

This repository holds code only. **Never commit tax data here.**

## Set up

1. Open the spreadsheet, then **Extensions > Apps Script**.
2. Replace the contents of `Code.gs` with [Code.gs](Code.gs).
3. Click **+ > HTML**, name it `Index`, and paste in [Index.html](Index.html). Save.
4. Click **Deploy > New deployment**, choose type **Web app**, and set:
   - Execute as: **Me**
   - Who has access: **Only myself**
5. Click **Deploy**, approve the permission request, and bookmark the web app URL.

Google asks for permission to view and manage spreadsheets because that is the standard scope for this service. The code only reads.

After changing the code, use **Deploy > Manage deployments > Edit > New version**. Changes to the sheet need no redeploy; reload the page.

## Tab naming

A tab called `Tax N` is the return filed in year N, covering calendar year N-1. New tabs named this way appear automatically. Keep the section headings in column A (such as "Rent Months" and "Income Summary"), because the app finds sections by them.

## Test

`node test/run.js` runs the parser and checks against made-up data.
