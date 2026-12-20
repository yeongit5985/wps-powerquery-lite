# Power Query Lite for WPS Spreadsheets

A WPS JS add-in that works like Excel's Power Query.

You build a **query**: a list of steps that turns tables on your sheets into a new result table. The query is saved inside the workbook, so you can **Refresh** it any time the source data changes.

## What it can do

| Step | What it does |
|---|---|
| **Source** | Import data from a sheet / range, a Table (ListObject), a named range, another query, a **CSV / text file**, or **another workbook** (.xlsx / .xls / .et: a sheet, table or named range in it) |
| **Append tables** | Stack other tables under this one, even when their columns differ. **Match columns**: *Smart* (same or similar names: `Qty` = `QTY ` = `Quantity`, `PODIUM (Qty)` = `PODIUM`↵`(Qty)`), *Same names only*, or *By position*. The **Column matching** table shows where each column goes; change any line (another column, a new column, or leave it out). You can add a "Source" column that shows where each row came from |
| **Merge (join)** | Join another table by one or more key columns (the key names may differ; a likely key pair is picked for you). Join kinds: left, inner, right, full outer, left anti, right anti. You pick which columns to bring in |
| **Custom column** | A new column from a formula, e.g. `=[Qty]*[Price]` |
| **Sum across columns** | Total of several columns in each row (Sum, Average, Min, Max, Count, Product), e.g. PODIUM + FACILITIES + TOWER. Written as a live `=SUM(...)` formula |
| **Pivot column** | Each value of one column becomes a new column, filled with Sum / Count / Count distinct / Average / Min / Max / First / Join text |
| **Unpivot columns** | Turn columns into rows (Attribute + Value). Two modes: *unpivot selected columns* or *unpivot other columns* |
| **Use first row as headers** / **Use headers as first row** | Promote or demote the header row, like Power Query |
| **Group by** | One row per group (e.g. per Area) with Sum / Count rows / Count values / Count distinct / Average / Min / Max / First / Join text. **Many at once**: tick many columns and add e.g. Sum of each in one click. **Also keep** other columns (first value in each group) |
| **If / then column** | A new column from rules, without a formula: *If Section contains "Tower" then "T", else if Qty > 100 then "Big", else "Other"*. Values or other columns can be used |
| **Remove / replace errors** | Remove rows with `#N/A`, `#VALUE!`, `#DIV/0!`, `#REF!`…, or put a value in their place |
| **Transpose** | Rows become columns. By default the column names are kept (they become the first column) |
| Remove top rows | Delete title rows above the real headers |
| **Keep rows** | Keep the first N rows, the last N rows or a range, or remove the last N rows (e.g. a TOTAL row) |
| **Remove blank rows** | Delete empty rows (whole row, or only the ticked columns) |
| **Fill down / up** | Copy the value above (or below) into empty cells, e.g. a section name written only once |
| Choose columns | Keep, remove or reorder columns |
| **Remove columns** | Delete the ticked columns (new columns in the source are kept) |
| **Split column** | Cut a column by a delimiter (`,` `-` space, line break, any text) or by number of characters, into columns or rows |
| **Merge columns** | Join columns into one text column with a separator |
| **Index column** | Add 1, 2, 3, … numbering |
| **Replace values** | Change one value to another (whole cell or text inside), or fill blank cells |
| **Format text** | Trim, Clean (line breaks), UPPER, lower, Capitalize Each Word, add text at the start / end |
| **Change type** | Make a column a decimal number, whole number, text or date. Understands `1,200`, `RM 50`, `(150)`, `12%`, `31/12/2024`, `31-Dec-2024` |
| **Format cells** | Number format of the ticked columns, like the Number tab of WPS Format Cells: General, Number (decimals, 1,000 separator, negative style), Currency (RM, $, …), Accounting, Date, Time, Percentage, Fraction, Scientific, Text, Special (leading zeros) or a Custom code. Shows a sample, and the preview shows the formatted values |
| **Extract text** | First / last characters, characters from a position, text before / after / between delimiters, length |
| **Round / number math** | Round, round up, round down (any decimals, also -2 for hundreds), add, subtract, multiply, divide, absolute value |
| **Compare tables** | What changed between two versions of a table (e.g. BQ revision 1 and 2): Added / Removed / Changed / Same, with old, new and difference columns. Keys are guessed; numbers can have a tolerance |
| **Running total / rank** | Running total, running count, % of total, % of group, cumulative %, rank, change from the row above, previous / next value, moving average. Can start again for each group (e.g. each Section) |
| **Check rules** | Rules without formulas: must not be blank, must not repeat, must be a number, between, one of a list, **A × B = C** (Qty × Rate = Amount), columns add up to a total. Writes what is wrong in an "Issues" column |
| **Clean column names** | Line breaks, extra spaces, symbols and letter case of all column names in one step |
| **Filter rows** | Excel-like **tick list** (is one of / is not one of), equals, greater / less, **between**, contains, begins / ends with (and "does not"), blank / not blank. **And / Or** conditions, "any column", dates typed as you see them |
| **Sort** | By one or many columns in one step. Numbers before text, blanks last |
| Rename, Remove duplicates | Small clean-up steps |

### BQ page: a Report like a printed Bill of Quantities
In **Load…** choose **Report**, then **BQ page**. You get the page of a printed bill in one click: Item, Description, Unit, one quantity column for each area, Total, Rate and Amount; the section titles and headings above their items; **To Collection** at the end of each section and a **SUMMARY** at the end. The add-in finds your columns by their names; change any of them in the list on the left. Totals and amounts are real formulas. **My own report** switches to the free Rows / Columns / Values report below.

### Report: our own pivot

In **Load…** choose **Report**. It is a grouped summary made by Power Query Lite itself and written as normal formatted cells, so it is not held back by the WPS PivotTable:

- Pick fields for **Rows**, **Columns** and **Values**: click a field, drag it into a box, or use "+ Add a field". **Start for me** / **BQ report** build one for you. The window shows the result at once.
- Values can be text: **Same value** (Unit, Rate), **Join text**, First / Last, besides Sum, Count, Average, Min, Max, Count distinct.
- **Show as** % of grand total, % of parent group, % of column total, running total, rank, difference from the previous column.
- Subtotals per level, grand total top / bottom, **Top N** + "Others", any order, zero as `-`, totals as real formulas, your saved styles.
- **A layout for each row field, in any mix** (like Excel's field settings, but freer): click **Compact**, **Outline** or **Tabular** on a field in Rows.
  - *Compact*: a heading row above its items; the next field goes in the same column, indented.
  - *Outline*: a heading row above its items; the next field goes in the next column.
  - *Tabular*: no heading row; the name is on the first row of its items; the next field goes in the next column.
  - For example Area tabular, Section outline, Description in its own column. The **Layout** list sets all fields at once (Compact / Outline / Tabular) or says *Mixed*.
  - Each field can also **Repeat** its name on every row and get a **Blank line** after each group. **+/- to fold groups** puts the sheet's + / - buttons on the left so you can fold the groups.
- It is rebuilt on every Refresh and never writes over your own cells.

### Health check

The **Health** chip above the preview gives the table a score (0 to 100). Click it to see what is wrong in plain words (numbers stored as text, total rows inside the data, blank rows, values written in different ways, rows where Amount ≠ Qty × Rate …). **Show rows** shows them, each finding has a **one-click fix**, and **Fix all safe** adds every fix that cannot lose data. Fixes are normal steps, so Undo works. Plain rules only: no AI, nothing leaves your computer.

Other features:
- **Steps in words** (⋯ menu): the query as a numbered list in plain English. **Share query** (⋯ menu): copy a query as text and paste it into another workbook.
- The steps list shows what each step did ("300 → 288 rows"). The preview marks the cells a step changed and shows the first and the last rows of a long table.
- Live preview of the data after **every** step (click a step to see it).
- **Column profile** under each preview header: a filled / blank / error bar, number of blanks and errors, distinct values, min – max (hover for details). Turn it on / off with **Profile**.
- **Right-click a column header** (or its ▾) for Sort, Filter, Rename, Remove, Change type, Group by, Clean (trim, replace, fill down, split, remove blanks / errors / duplicates) and If / then. **Right-click a cell** to keep or remove rows with that value.
- **Undo / redo** with Ctrl+Z / Ctrl+Y (or ↶ ↷ above the steps). Deleting a step shows an Undo button too.
- **Clear error help**: when a step fails you see the reason in plain words and fix buttons, e.g. *Use "Section"* when a column was renamed, *Turn this step off*, or *Choose the source again*.
- Turn a step **off** (●/○ in the steps list) to try the query without it.
- **Step templates**: in **+ Add step → Templates**, save the steps of a query and add them to any other query.
- **Copy** a query in the Queries panel to try changes safely.
- Light and dark look (◐ Theme in the ⋯ menu, or press T); it follows Windows by default.
- Move steps up / down, delete them, insert new steps in the middle.
- "Connection only" queries: not written to a sheet, but other queries can use them.
- Number formats (dates, money) are copied from the source.
- Text codes like `007` keep their leading zeros.

## Install

You need **WPS Office for Windows or Linux** (a version that supports JS add-ins, WPS 2019 or newer).

### Option A: no Node.js (simple)

**Windows**
1. Copy this whole folder to your PC.
2. Double-click `install\install-windows.bat`.
3. Close **all** WPS windows (check Task Manager: no "WPS Office" tasks left), then open WPS Spreadsheets.
4. **Turn the add-in on:** go to **Tools → WPS Add-ins**, click **PowerQueryLite**, click **Enable**, then **OK**. WPS keeps new add-ins off ("Disable status") until you allow them.
5. You should see a new ribbon tab: **Power Query Lite**. If not, restart WPS once more.

To remove it: `install\uninstall-windows.bat`.

**Easy updates with Git (recommended)**

One time only:
1. Install **Git for Windows**: https://git-scm.com/download/win (click Next on every screen).
2. Open **Command Prompt** and run:
   ```
   cd %USERPROFILE%\Documents
   git clone https://github.com/yeongit5985/wps-powerquery-lite.git
   ```
   The first time, a GitHub sign-in window opens. Sign in.

Every update after that: **save your work**, then double-click
`Documents\wps-powerquery-lite\install\update-windows.bat`.
It downloads the latest version, closes WPS (it asks first) and installs it.
Then open WPS → **Tools → WPS Add-ins → PowerQueryLite → Enable → OK**, and restart WPS.

**Linux**
```bash
./install/install-linux.sh
```
To remove it: `./install/install-linux.sh --uninstall`

The installer copies the add-in to the WPS add-in folder (`%APPDATA%\kingsoft\wps\jsaddons` on Windows, `~/.local/share/Kingsoft/wps/jsaddons` on Linux) and adds one line to `publish.xml` in that folder. Other add-ins are not touched.

### Option B: developer mode (with Node.js)

```bash
npm install
```
```bash
npx wpsjs debug
```
WPS opens with the add-in loaded. Press **F12** in the panel or editor to open the developer tools. To make an installer: `npx wpsjs build`.

## How to use

1. Open `demo/PQLite-Demo.xlsx` to try it (it has sample sheets and a "Read me" sheet with steps to try).
2. Click **Power Query Lite → New Query** (or select a table and click **From Selection**).
3. In the editor:
   - **Source** (step •): pick where the data comes from. Leave the range empty to use all data on the sheet. Empty rows above the header are skipped. If the headers are still wrong, add **Remove top rows** and/or **Use first row as headers**.
   - Click **+ Add step** to add Append, Merge, Custom column, Pivot, Unpivot, and others.
   - The new step goes **after the selected step**.
   - The preview at the bottom shows the data after the selected step. New columns have a green header.
   - The step settings are on the right. Drag the **line between the preview and the settings** to make either bigger. Double-click the line for big / normal.
4. Set the **query name**.
5. Click **Load…** and choose how to see the result:
   - **Table**: a WPS table with filter buttons and banded rows (the default).
   - **PivotTable**: a PivotTable that reads the result. Drag fields in the PivotTable panel; your layout stays after Refresh. The data behind it is kept on a very hidden sheet `_PQLite_D_...`.
   - **Plain range**: plain cells with a coloured header row.
   - **Connection only**: not written to a sheet. Other queries can still use it as a source.

   For a PivotTable you can also set the **PivotTable layout**: Compact / Outline / Tabular for the whole table, and per field (e.g. Section and BQ Description compact as headings above the items, Description / Unit / Rate in tabular columns), repeat item labels, subtotals and grand totals. **Use "BQ report" layout** sets this up in one click.

   Below that, **PivotTable style** lets you design the look yourself (instead of a WPS template): colours and bold / italic / underline for the header, each row-field level, item rows (with a band colour), subtotals, grand total and values; font, size, borders, wrap text and column widths; zero as "-". Start from a ready-made style or your own saved one.

   Also choose the output sheet and the top-left cell. The sheet is created if it does not exist. The choice is saved with the query and used by **Refresh** and **Refresh all**. Click the blue "Load to" text at the top to change it later.
   - **Save** keeps the query without loading it.
   - **— Minimise** closes the window but keeps your unsaved work. Click **Continue editing** in the Queries panel to come back (or **Discard**).
6. Click **Power Query Lite → Queries** to open the side panel. There you can **Refresh**, **Load…** (change Table / PivotTable / Plain range / Connection only without opening the editor), **Edit**, **Go to**, **Copy** or **Delete** each query (Delete can be undone), or **Refresh all**.

## Custom column formulas

Write a normal WPS formula. Use `[Column Name]` to mean "the value of this column in the same row".

| You type | Meaning |
|---|---|
| `=[Qty]*[Price]` | Qty times Price |
| `=IF([Qty]>10,"Big","Small")` | Any WPS function works |
| `=[First]&" "&[Last]` | Join text |
| `=VLOOKUP([ID],Prices!A:B,2,FALSE)` | You can also use other sheets |
| `=TEXT([Date],"yyyy-mm")` | Month from a date |
| `=[Total]*1.1` | Use an earlier custom column |

- Click a column chip under the formula box to insert `[Column]`.
- "Row 2 becomes" shows the real formula that goes into the sheet, e.g. `=D2*G2`.
- `[@Column]` also works. Text inside quotes is not changed.

**Live formulas or values?**
- Custom columns at the **end** of the query are written as **real, live formulas** on the output sheet (filled down every row).
- If other steps come **after** a custom column (for example a filter or a merge), that column is calculated by WPS and written as **values**. Move it to the end if you want live formulas.
- Tick **Write values only** to always write values.

## Pivot and unpivot

**Pivot column.** Example: Sales has `Region | Month | Sales`.
Pivot column = `Month`, Values column = `Sales`, Summary = `Sum`:

| Region | Jan | Feb | Mar |
|---|---|---|---|
| East | 220 | 120 | |

- Tick **Add a Total column** to get the row total of the new columns (like a PivotTable "Grand Total").
- By default, rows are grouped by **all other columns** (like Power Query). Untick that to choose the group columns yourself.
- To make a summary with fewer columns, add a **Choose columns** step before the pivot.

**Unpivot.** Example: Budget has `Region | Jan | Feb | Mar`.
Mode = *Unpivot OTHER columns*, keep `Region`:

| Region | Attribute | Value |
|---|---|---|
| East | Jan | 100 |
| East | Feb | 120 |

- Rename `Attribute` / `Value` in the step (e.g. `Month` / `Amount`).
- "Skip blank cells" leaves out empty cells (on by default, like Power Query).

## Cleaning a BQ sheet (example)

A typical BQ sheet has a section name only on its first row, extra spaces and line breaks, quantities typed as text, and a TOTAL row at the end. These steps clean it:

1. **Keep rows** → *Remove the last rows*, 1 (drops the TOTAL row).
2. **Remove blank rows** (tick nothing = rows where every cell is empty).
3. **Fill down** → tick `Section`.
4. **Format text** → *Clean*, then **Format text** → *Trim* on the text columns.
5. **Change type** → *Decimal number* on the quantity columns ("1,200" becomes 1200).
6. **Group by** → group by `Section`, Sum of each quantity column.

Notes:
- Split, Extract and Replace turn text that looks like a plain number (`22`) into a number, but codes with leading zeros (`007`) stay text.
- Change type: choose what happens to values that cannot be changed (keep them, or make the cell blank). The editor shows how many there are.
- Group by and Sum: a group with no numbers gives a blank cell (like Power Query).

## Where things are saved

- Queries are saved as JSON in a **very hidden sheet** called `_PQLite_Queries` in the workbook. Save the workbook as `.xlsx` or `.et` to keep them.
- A second very hidden sheet `_PQLite_Temp` is used to calculate formulas. It is always emptied after use.
- A query loaded as a PivotTable keeps its data on a very hidden sheet `_PQLite_D_<name>`. It is removed when you change the load type or delete the query.
- When you refresh, only the old result area is cleared, so other cells on the output sheet are safe.

## Limits

- The first non-empty row of a source is used as the header row. Use the header steps to change that.
- The output sheet cannot be the same sheet as a source of that query.
- CSV files and other workbooks are read again on every Refresh (the other workbook is opened read-only in the background and closed). Databases and web sources are not included.
- Column names with `]` in them cannot be used in `[Column]` formula references.
- A Report shows at most 200,000 cells and 500 columns.
- Very large tables (100,000+ rows) work but the preview and refresh will be slower.

## Files

```
manifest.xml, ribbon.xml, index.html, main.js   WPS add-in entry files
js/engine.js     the steps (append, merge, pivot, ...). Pure logic, no WPS calls
js/report.js     the Report (our own pivot). Pure logic
js/bqpage.js     the BQ page (Report like a printed bill). Pure logic
js/health.js     the health check rules. Pure logic
js/wpsio.js      reading / writing the workbook, hidden storage, formulas
js/runner.js     runs, saves and refreshes queries
js/ribbon.js     ribbon buttons
ui/editor.*      the query editor window (reportui.js = Report builder, insight.js = Health check / Steps in words / Share)
ui/panel.*       the Queries side panel
install/         installers for Windows and Linux
demo/            demo workbook
test/            tests (with a fake WPS object model)
```

## Tests

```bash
npm test
```
runs all logic tests in Node (engine, runner, fixes, new steps, report, health). No install needed.

```bash
npm run test:ui
```
opens the real editor pages in a browser with a fake WPS (needs Playwright).
