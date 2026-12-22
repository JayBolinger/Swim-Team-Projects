# Test Set Importer

A Google Apps Script that keeps a team's test-set workbook up to date. You put a CSV of test-set averages into a Drive folder, and every 5 minutes the script writes them into the right tab of a Google Sheet and logs what it did.

## What it does

- **Writes each test as a new date column** on its stroke tab (for example `10x100 FREE Kick`), matching swimmers by name.
- **Colors every time** as a first swim, a drop, an add, an exact tie or a DQ, using the colors already in the sheet.
- **Keeps the Best column**, replacing a Best only when a time is faster.
- **Adds new swimmers** above the Past Swimmers row, in their age group's color. The color is read from the group key in the sheet.
- **Copies each test to the MASTER tab** (Kick MASTER or Swim MASTER) as m:ss.s times, and updates that tab's stroke Bests.
- **Sorts the tabs it changed, fastest first.** Stroke tabs sort by Best and MASTER tabs by Best AVE. Current swimmers and Past Swimmers sort separately, and whole rows move, so colors and formulas stay with each swimmer.
- **Logs every file** to a separate log sheet with OK, CHECK, INFO or ERROR and a plain-language detail line.

It only reads CSV files owned by the configured account, and it never reads the same file twice.

## CSV formats

The header row decides what kind of file it is.

| Header | Use |
| --- | --- |
| `tab,date,name,seconds,new_swimmer` | Test results. `seconds` is the average in seconds (`92.7`), or `DQ 1:23.0`. Put `yes` in `new_swimmer` to add a swimmer who isn't on the tab yet. |
| `rename_from,rename_to[,tab]` | Renames a swimmer on every tab, or on one tab only. |
| `sync_tab,date` | Copies one stroke tab's date column to its MASTER tab again. |
| `fix,tab,date,name,group` | Repairs the formatting of earlier work. `group` sets a swimmer's color everywhere. `row`, `column` and `master` restyle a row, a date column or a MASTER column. |

Example:

```csv
tab,date,name,seconds,new_swimmer
10x100 FREE Kick,2026-12-16,Sam K,96.0,
10x100 FREE Kick,2026-12-16,Alex R,102.3,yes
```

## Setup

1. Create a standalone Apps Script project and paste `Code.gs` into it.
2. In `CONFIG` at the top, fill in these four values:
    - `SPREADSHEET_ID`: the test-set workbook
    - `INBOX_FOLDER_ID`: the Drive folder that CSVs are dropped into
    - `LOG_SPREADSHEET_ID`: the log sheet
    - `OWNER_EMAIL`: the only account whose files get imported
3. Run `installImportTrigger` once and allow access. After that, `runTestSetImport` runs every 5 minutes.
4. `removeImportTrigger` stops the automatic runs. `repairTimeFormats` turns any time that shows as a long number back into m:ss.s, and is safe to run at any time.

## What the workbook needs

- **Stroke tabs:** `Best` in A1 and `Name` in B1, then one test date per column.
- **MASTER tabs:** the names in column A, the Best columns, then dates with the stroke in row 2.
- **Past Swimmers:** a row labeled Past Swimmers splits current swimmers from past ones.
- **Group key:** a key on the MASTER tabs (AGE, AG 1 through AG 4) gives the group colors.

The script reads all of this from the sheet itself rather than hard-coding it.
