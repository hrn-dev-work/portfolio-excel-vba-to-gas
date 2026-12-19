# Sample app: move an Excel VBA macro (daily report summary) to GAS and confirm the results match before and after

[![日本語](https://img.shields.io/badge/%E6%97%A5%E6%9C%AC%E8%AA%9E-57606a?style=for-the-badge)](./README.md) [![English](https://img.shields.io/badge/English-0969da?style=for-the-badge)](./README.en.md)

## What it is

A sample that moves a "daily report summary" Excel macro (VBA) to a program that runs in Google Sheets (Google Apps Script, GAS).
It is not just a rewrite. It shows the approach: **read a macro someone else wrote, turn it into a written procedure, and migrate it while checking cell by cell that the same input gives the same result**.
Compared on 54 rows of fictional data, **there were 0 differences**.

| Source macro (VBA) | Before/after difference check |
|---|---|
| ![VBA code](docs/screenshots/1-vba.png) | ![Difference check result](docs/screenshots/3-diff-check.png) |

| GAS version: "日報" (Daily report) menu | GAS version result (by staff) |
|---|---|
| ![GAS menu](docs/screenshots/2-gas-menu.png) | ![Summary by staff](docs/screenshots/2-gas-result.png) |

The "集計" (Detail) sheet produced in Google Sheets:

![Detail sheet](docs/screenshots/2-gas-detail.png)

## Who it is for

- Companies that moved from Excel to Google Sheets and can no longer use their macros
- People who are unsure about migrating a macro built by a former colleague

## What you can do

- Collect the rows for a chosen month from three staff members' daily report sheets into a "Detail" sheet
- Show days, total hours, count, and daily average per staff member, sorted by total hours
- Put the result into a **Gmail draft**
- Use menu "日報" (Daily report) → "差分チェック" (difference check) to compare the expected result with the GAS result and list any differing cells

## What it deliberately does not do

- **It does not send email.** It only creates a draft (the original macro presumably sent it immediately).
- It does not remove password protection from macros. The client removes it.
- **All data is fictional.** Staff and clients do not exist.

## How the migration is done

1. **Read**: read the macro top to bottom and confirm what it moves, from which sheet, to where, in what order
2. **Write the procedure**: write it down in plain language in the [procedure](docs/en/procedure.md), including findings
3. **Build the expected result**: build it from the procedure with a small program separate from the GAS version (`tools/make_expected.py`)
4. **Migrate**: rewrite in GAS. Split the calculations into functions and test them in Node.js
5. **Check the differences**: with the same input, compare the expected result and the GAS result cell by cell (0 differences)

The expected result is **built from the procedure**. In this sample, the macro was not run in Excel. In a real project, the result of running the macro in the client's Excel becomes the expected result.

## Findings while reading

These are points where results easily change during migration. All are covered by tests.

| Finding | How the GAS version handles it |
|---|---|
| VBA's `Round` rounds half to even, so 7.25 becomes 7.2. JavaScript's `Math.round` gives 7.3 | A function `vbaRound` with the same rounding. In the fictional data, 佐藤's average is exactly 7.25 hours, so this difference shows up |
| VBA adds an empty cell as 0, but JavaScript concatenates it as a string | Convert to a number before adding |
| Reading stops at an empty date row, so rows below a blank row are not counted | Same behavior to get the same result. Reported to the client as a point to confirm |
| The original macro presumably sent the mail immediately | Changed to a Gmail draft |

## VBA to GAS mapping

| Task | VBA | GAS |
|---|---|---|
| Get a sheet | `ThisWorkbook.Sheets("集計")` | `SpreadsheetApp.getActive().getSheetByName('集計')` |
| Read values | One cell at a time, `ws.Cells(r, 1).Value` | All at once, `getRange(2, 1, n, 5).getValues()` |
| Write values | One cell at a time, `.Cells(r, c).Value = ...` | All at once, `setValues(rows)` |
| Clear a sheet | `Cells.Clear` | `clearContents()` |
| Sort | `Range.Sort Key1:=..., Key2:=...` | Array `sort()` (sort before writing) |
| Year and month | `Year(d)` / `Month(d)` | `d.getFullYear()` / `d.getMonth() + 1` |
| Rounding | `Round(x, 1)` (half to even) | `vbaRound(x, 1)` (custom) |
| Split a string | `Split(s, ",")` | `s.split(',')` |
| Mail | `CreateObject("Outlook.Application")` | `GmailApp.createDraft(...)` |
| Message | `MsgBox` | `SpreadsheetApp.getUi().alert` |
| Button or menu | Assign the macro to a button | Add a "日報" menu in `onOpen` |

## What cannot be migrated, and alternatives

| Cannot migrate | Alternative |
|---|---|
| Code that drives Windows apps such as Outlook or Word | Rebuild with Gmail or Google Docs |
| Code that opens files on the PC (`C:\...`) | Put the files on Google Drive and open them with `DriveApp` |
| Long processing (GAS stops after 6 minutes per run) | Split the work, or make it resume from where it stopped |
| User forms (input screens) | Rebuild as a sidebar or dialog (HTML) |
| When it must stay in Excel | Move to Office Scripts in Microsoft 365 |

## Safety measures

| Measure | Reason |
|---|---|
| Mail is only created as a draft | Wrong content is not delivered right after migration |
| Reads and writes are done in bulk (`getValues` / `setValues`) | Cell-by-cell access is slow and gets close to the 6-minute limit |
| Only the permissions needed (this spreadsheet, UI, Gmail drafts) | Scopes are narrowed in `appsscript.json` |
| Macros and files received are deleted after the work | No client information stays on my side |
| Password protection is never removed by me | The client removes it |

## Tests

[![test](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/test.yml/badge.svg)](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/test.yml) [![secret-audit](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/secret-audit.yml/badge.svg)](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/secret-audit.yml)

```bash
npm test
```

Runs 11 tests (half-to-even rounding, empty cells, stopping at a blank row, sorting, mail body, and the difference check itself) plus the difference check against the expected result (detail 54 rows × 7 columns, by staff 3 rows × 5 columns, mail body). GitHub Actions also checks that the expected result can be rebuilt from the procedure.

## Getting started

**Try it in Google Sheets**
1. Create a new Google Spreadsheet, and set the time zone to "(GMT+09:00) Tokyo" under "File" → "Settings"
2. Open "Extensions" → "Apps Script", paste `src/Code.gs` and `src/SampleData.gs` as files with the same names, and save
3. Reload the spreadsheet. A "日報" (Daily report) menu appears
4. "日報" → "サンプルデータを入れる" (load sample data). The first run asks for permission
5. "日報" → "集計を実行" (run summary). The Detail and By staff sheets are created, and a Gmail draft is created
6. "日報" → "差分チェック" (difference check) → "差分：0件" (0 differences)

**Try the source macro in Excel (Windows, optional)**
1. Open `excel/daily-report-input.xlsx` and save it again as ".xlsm"
2. Press Alt+F11 → "File" → "Import File" and import `excel/DailyReport_import.bas` (saved in Shift_JIS so Excel can read it)
3. Run "日報集計" (it only opens an Outlook mail window and does not send)

**Developing with clasp**
```bash
npm install -g @google/clasp
clasp login
cp .clasp.json.example .clasp.json   # replace scriptId
clasp push
```

## Technologies used

Excel VBA (source) / Google Apps Script (SpreadsheetApp, GmailApp) / clasp / Node.js (tests) / Python (expected result and fictional data) / GitHub Actions

## Main files

| File | Role |
|---|---|
| `src-vba/DailyReport.bas` | Source macro (UTF-8 for readability) |
| `docs/en/procedure.md` | The macro's procedure and findings |
| `src/Code.gs` | GAS version |
| `expected/*.csv`, `expected/mail.txt` | Expected result |
| `tools/make_expected.py` | Builds the expected result from the procedure |
| `test/run.js` | Tests and difference check |
| `data/input/*.csv` | Fictional daily report data |

Notes for agents (AI) are in English only (`CONTEXT.md`, `docs/agents/`).

---

Author: HRN (portfolio sample)
