# Daily report macro: procedure

A plain description of what the source macro (`src-vba/DailyReport.bas`) does, written after reading it.
The GAS version and the expected results (`tools/make_expected.py`) are both built from this procedure.

## Sheets

| Sheet | Contents |
|---|---|
| 設定 (Settings) | B1 = month to summarize, B2 = mail recipient |
| 佐藤 / 鈴木 / 高橋 (staff) | One daily report sheet per staff member. A date, B client, C task, D hours, E count. Row 1 is the header |
| 集計 (Detail) | This month's rows. The macro rebuilds it every run |
| 担当者別 (By staff) | Totals per staff member. The macro rebuilds it every run |

## Steps

1. Clear the Detail sheet and write the header (date, staff no., staff, client, task, hours, count).
2. Read each staff sheet from row 2 down, in the order 佐藤 → 鈴木 → 高橋. **Stop reading that sheet at the first row whose column A (date) is empty.**
3. Copy only rows whose year and month match Settings B1 to the Detail sheet. Staff no. is 佐藤=1, 鈴木=2, 高橋=3. **An empty count cell is treated as 0 when added.**
4. Sort the Detail sheet by date (oldest first), then by staff no.
5. On the By staff sheet, write each staff member's days (row count), total hours, total count, and average hours (total hours ÷ days, **rounded to 1 decimal with VBA's Round**).
6. Sort the By staff sheet by total hours, largest first.
7. Create an Outlook mail with the subject "yyyy年m月の日報集計" (daily report summary for the month) and one line per staff member in the body.

## Findings while reading (to confirm before migrating)

| Finding | How the migration handles it |
|---|---|
| Reading stops at an empty date row, so reports below a blank row are not counted | The GAS version keeps the same behavior to produce the same result. Whether to fix it is the client's call |
| VBA's `Round` rounds half to even (7.25 → 7.2). JavaScript's `Math.round` gives 7.3 | The GAS version has a function with the same rounding |
| VBA adds an empty cell as 0, but JavaScript concatenates it as a string | Convert to a number before adding |
| The previous owner presumably sent the mail immediately (`.Send`) | The GAS version only creates a Gmail draft |
