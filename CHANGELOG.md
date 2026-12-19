# Changelog

## 2.3.0
**Report: our own pivot with a layout for each field** (Load… → Report → My own report)
- Every field in Rows has three buttons: **Compact**, **Outline**, **Tabular**. Mix them in any order, for example Area tabular → Section outline → Description, or Section compact → Item tabular. The WPS PivotTable is not used.
  - Compact: a heading row, the next field in the same column (indented). Outline: a heading row, the next field in the next column. Tabular: no heading row, the name on the first row of its items.
- The **Layout** list sets all fields at once (Compact / Outline / Tabular) or shows *Mixed* when the fields differ.
- New for each field: **Repeat** (its name on every row) and **Blank line** (an empty row after each group). A tabular field has its subtotal below (it has no heading row).
- New option **+/- to fold groups**: the report gets the sheet's row outline, so you can fold and unfold the groups with + / - on the left.
- Indents now work in every label column (not only the first), on the sheet and in the preview.
- Reports saved with 2.1 / 2.2 look the same as before (Outline = all compact, Heading / Column = compact / tabular).

## 2.2.0
**BQ page: the Report laid out like a printed Bill of Quantities** (Load… → Report → **BQ page**)
- One click gives the page of a printed bill: `Item | Description | Unit | one quantity column for each area | Total | Rate | Amount`, with "Quantity" and "Contract" above the columns.
- Section title in bold and underlined, with its letter in the Item column: "A) STAIR FINISHES (Labour and Material)" becomes `A | STAIR FINISHES` and *(Labour and Material)* on the next line. The heading text (BQ Description) is underlined above its items. Items are numbered 1, 2, 3 … under their section ("A.1" is written as 1).
- **To Collection** at the end of every section, and a **SUMMARY** of all sections with the TOTAL at the end.
- The add-in finds the columns by their names (Section, BQ Description, Item, Description, Unit, Area, Qty, Total Qty, Rate, Amount). You can change each one in a list. It works with one row for each area (after Unpivot) and with one quantity column for each area.
- Areas like "Unallocated" get no column of their own but still count in Total. Tick an area to show it.
- **Real formulas**: Total `=SUM(areas)`, Amount `=ROUND(Total*Rate,2)`, To Collection and the Summary add up. A number in your data that does not agree is written as it is, and the window tells you how many.
- On the sheet: Arial 9, column widths like the printed page, wrapped descriptions, lines between the columns, the header repeated on every printed page, one page wide. Optional title lines above the table.
- A table that looks like a bill starts as a BQ page. **My own report** switches to Rows / Columns / Values.

**Drag in the Report builder**
- Drag a field into Rows, Columns or Values. Drag an item up or down to change the order, or into another box. A green line shows where it will go.
- This is now done with the mouse directly, so it also works inside WPS (the browser's own drag and drop did not).

## 2.1.1
Two fixes from real use in WPS.

**PivotTable layout and style now really show**
- Before, the layout and the style were put on only at Load and Refresh. At Load the PivotTable is still empty (you drag the fields in afterwards), so nothing was left to see and the PivotTable kept the plain WPS look.
- Now the add-in looks at its PivotTables on the sheet in front every 1.5 seconds. When one changed (a field dragged in or out, a group folded, new data), the layout, the number formats and the style are put on again by themselves. No Refresh needed.
- A PivotTable loaded with an older version gets its layout the first time you open its sheet.
- If WPS refuses a setting, the query card in the Queries panel says which one ("WPS did not accept: …"). The other settings are still applied.

**Window size**
- The editor window is never bigger than the screen (on a 1366 × 768 laptop the Load button was cut off).
- **⋯ → Window size**: Small, Medium, Large, Fit screen. Or **drag the corner** at the bottom right (double-click it: fit the screen). The size is remembered.
- WPS gives its windows a fixed size, so the editor closes and opens again in the new size. Your unsaved work is kept (the same way as Minimise).

## 2.1.0
Things Excel Power Query does not have, plus speed and fixes from a hard test with messy made-up BQ tables (up to 50,000 rows).

**Report: our own pivot** (Load… → **Report**)
- A grouped summary made by Power Query Lite itself, written as normal formatted cells. It does not use the WPS PivotTable, so it has none of its limits.
- Pick fields for **Rows / Columns / Values** (click a field, drag it, or use the list). **Start for me** and **BQ report** make a sensible report in one click. You see the result at once in the window.
- Values can be **text** too: *Same value* (shows the Unit or Rate when it is the same in the group), *Join text*, First / Last, besides Sum, Count, Average, Min, Max, Count distinct.
- **Show as**: % of grand total, % of parent group, % of column total, running total, rank, difference from the previous column.
- Subtotal for every level (below, or on the heading row), grand total at the top or bottom, **Top N** with an "Others" row, order by the data, A → Z or by a value, zero shown as 0 / - / empty, hide zero rows, one line per data row, totals as real `=SUBTOTAL` / `=SUM` formulas.
- Layouts: Outline, Tabular, Mixed (some fields as heading rows, the rest as columns: the classic BQ page).
- Uses the same styles as the PivotTable style (ready-made and your saved ones). Rebuilt on every Refresh. It never writes over your own cells.

**Health check** (the **Health** chip above the preview)
- A score from 0 to 100 for the table at the selected step, and a list of what is wrong in plain words: numbers stored as text, total rows inside the data, cell errors, blank rows, blank cells under a heading (fill down), dates stored as text, extra spaces, the same value written in different ways (M2 / m2), repeated rows, header rows inside the data, rows where Amount is not Qty × Rate, and more.
- **Show rows** shows the rows of a finding in the preview. Each finding has a **one-click fix** that adds normal steps. **Fix all safe** adds all fixes that cannot lose data, in the right order. One Undo takes it back.
- Plain rules only. No AI, nothing leaves your computer.

**New steps**
- **Compare tables**: what changed between two versions of a table (BQ revision 1 and 2): Added / Removed / Changed / Same, with old, new and difference columns. Keys are guessed, numbers can have a tolerance, case and spaces can be ignored.
- **Running total / rank**: running total, running count, % of total, % of group, cumulative %, rank, difference and % change from the row above, previous / next value, moving average. Can start again for each group.
- **Check rules**: rules without formulas (must not be blank, must not repeat, must be a number, between, one of a list, A × B = C, columns add up to a total). Writes what is wrong in an "Issues" column, or keeps only the bad or the good rows.
- **Clean column names**: line breaks, extra spaces, symbols, letter case, for all columns in one step.
- **Filter rows** is much stronger: an Excel-like **tick list** ("is one of" / "is not one of"), between, does not begin / end with, **And / Or** conditions, "any column", and dates typed as you see them.
- **Sort** by many columns in one step. Numbers sort before text, blanks are always last.
- Column menu: **Calculate** (running total, % of total, rank, change, row number) and **Check rule…**.

**Easier**
- **Steps in words** (⋯ menu): the whole query as a numbered list in plain English, ready to copy into an e-mail or a method note.
- **Share query** (⋯ menu): copy a query as text and paste it into another workbook or send it to a colleague.
- The steps list shows what each step did ("300 → 288 rows", "+1 column").
- The preview shows the first 150 and the last 50 rows, marks the **cells a step changed**, and scrolls to the new column.
- **Reload** button; the preview also notices when the source sheet changed while you were away.
- Add-step search finds steps by other words (vlookup, countif, trim, dedupe…), best match first.
- Keyboard: the steps list, the Load window (Tab stays inside, Esc closes) and the menus work without a mouse.
- Error help can jump to the earlier step that removed the column.

**Faster**
- The editor keeps the result of the steps that did not change. On 50,000 rows a change now recalculates in under 0.1 s (before: 4 to 5 s).

**Fixed** (found by the test)
- Sums and group totals no longer skip numbers typed as text ("1,200.50", "RM 50", "(150)") and no longer show tiny float errors.
- `[PODIUM (Qty)]` finds a header written on two lines. Header names with line breaks are shown on one line.
- Refresh never writes over your own cells or another table next to the output; it stops with a clear message.
- Changing how a query is loaded puts the old settings back when the new ones fail.
- A renamed output sheet or table is found again on refresh.
- Text that looks like a date or a fraction ("1/2", "3-4") is kept as text when written.
- CSV: the delimiter is found correctly when values in quotes have commas.
- Deleting a query that other queries use, queries that use each other in a loop, and an empty source now give clear messages.
- Undo still works after Minimise → Continue editing.
- Many smaller fixes in Change type ("Show these rows" for cells that cannot be changed), If / then on dates, Malay month names, Group by "Ignore upper / lower case".

## 2.0.0
Bigger update: more power, easier to use, and a new look.

**Power**
- **Append tables with different columns**: new *Match columns* setting (Smart / Same names only / By position). *Smart* matches names that are the same after cleaning (spaces, line breaks, case, brackets), common short forms (Qty = Quantity, Desc = Description, No = Number, UOM = Unit, Rate = Unit Price …) and small typing mistakes (Sectoin = Section). The **Column matching** table shows where each column goes, and you can change any line (another column, a new column, or leave it out). Old queries keep matching by same name.
- **Merge** picks a likely key pair for you (the names may differ, e.g. `Item No` = `item_no`).
- New step **Remove / replace errors** (`#N/A`, `#VALUE!`, `#DIV/0!`, `#REF!` …). Cell errors from WPS are now shown as these texts.
- **Group by → Many at once**: tick many columns and add the same summary (Sum, Average, …) for all of them in one click.
- **Import from files**: the Source (and Append / Merge) can be a **CSV / text file** (delimiter auto-detected, quotes handled, codes like 007 kept) or **another workbook** (.xlsx / .xls / .et; pick a sheet, table or named range). **Browse…** opens the WPS file window, or paste the path. Files are read again on every Refresh; another workbook is opened read-only and closed again.
- New step **If / then column**: build a conditional column from rules, no formula needed.

**Easier**
- **Column profile** under the preview headers: filled / blank / error bar, blanks, errors, distinct count, min – max. One-click "Remove errors" when a column has errors.
- **Right-click a column header** (or ▾): Sort, Filter, Rename, Remove, Change type, Group by, Clean …, If / then. **Right-click a cell**: keep / remove rows with that value.
- **Undo / redo** (Ctrl+Z / Ctrl+Y, or ↶ ↷). Deleting a step, a template or a query shows **Undo** instead of "Are you sure?".
- **Clear error help**: plain-words reason plus one-click fixes (use the closest column name, turn the step off, choose the source again, use a free column name).
- Turn steps **off / on** without deleting them.
- **Step templates** (in + Add step): save a query's steps and add them to other queries. A built-in "Tidy table" template.
- **Copy** button in the Queries panel duplicates a query.

**New look ("Soft")**
- Warm paper background, white rounded cards, one green accent, IBM Plex Sans font (included, works offline), light and dark theme (◐ Theme in the ⋯ menu, or press T; follows Windows by default).
- Editor: one-line top bar with a save chip (● Not saved / ✓ Saved 8:31 PM), one green **Load…** button, Minimise / Close / Theme in the ⋯ menu; steps on the left, preview in the centre, step settings on the right (drag the line; double-click = big / normal); a status line with key hints at the bottom.
- Small pop-up messages (toasts) instead of message boxes.

## 1.7.0
- **PivotTable style** in the Load window (under the PivotTable layout): make your own look instead of a fixed WPS template.
  - Start from the WPS style, or from plain (no WPS style).
  - Fill colour, font colour, bold / italic / underline for: the header row, the 1st / 2nd / 3rd row field (e.g. Section, BQ Description, Description), item rows, a band colour for every 2nd item row, subtotal rows, the grand total row and the value cells.
  - Whole table: font and size, borders (all thin lines / outside only / none), wrap text, fit column width, width of the label column.
  - Value cells: show zero as "-".
  - A **Sample** shows the look before you load.
  - Ready-made styles (BQ report, Clean grey, Plain black & white), and **Save style** to keep your own by name and use it in other queries (kept on this computer).
  - Applied again after every Load / Refresh, and after you drag a field (where WPS allows).

## 1.6.0
- **PivotTable layout** in the Load window (shown when you pick PivotTable):
  - Whole table: Compact / Outline / Tabular form, repeat item labels or not, subtotals on / off, grand totals, blank rows.
  - **Each field** can have its own layout (Compact = the next field goes under it in the same column; Outline; Tabular), its own "repeat item labels" and its own subtotal. So you can mix: headings (Section, BQ Description) compact above the items, and the item columns (Description, Unit, Rate) tabular.
  - **Use "BQ report" layout** fills this in one click (Section / BQ Description compact, other fields tabular, no subtotals).
  - "(as set in WPS)" leaves a setting alone. The layout is saved with the query and applied on every Load / Refresh, and right after you drag a field (where WPS supports it).

## 1.5.1
- PivotTable: the value fields (Sum of Qty, Sum of Contract Amount …) now get the number format of their column in the query. Before, they showed plain numbers like 9612.6.
  - Done on every Load / Refresh, and right after you drag a field into Values (where WPS supports that event; otherwise click Refresh once).
  - If you change a value field's format yourself (Value Field Settings → Number Format), your format is kept.
- Tip: to choose the format, add a **Format cells** step (or the number format of a Custom column) in the query.

## 1.5.0
- New step **Format cells** (in "Change values"): set the number format of the ticked columns, like the Number tab of the WPS Format Cells window. Categories: General, Number (decimal places, 1,000 separator, negative numbers as -1,234.10 / red / (1,234.10)), Currency (RM, $, S$, €, £, … or your own), Accounting, Date, Time, Percentage, Fraction, Scientific, Text, Special (leading zeros, e.g. 00123) and Custom (any format code).
  - A **Sample** box shows how the first value will look.
  - Numbers stored as text ("1,200") become numbers, and text dates (31/12/2024) become real dates, so the format can show them. **Text** turns the values into text.
- The preview now shows numbers with their number format (e.g. `RM 1,234.50`, `25%`, `31-Dec-24`), close to how they look on the sheet.

## 1.4.2
- Queries panel: new **Load…** button on each query. Choose Table, PivotTable, Plain range or Connection only, and the sheet and cell, then click Load. No need to open the editor.

## 1.4.1
- **Group by**: new **Also keep** list. Tick other columns (for example Description, Unit, Contract Rate) to keep them in the result, with the value from the first row of each group (blank cells are skipped). They keep their place in the table; the summaries come at the end.

## 1.4.0
- New **Load…** button with a **Load to** window: load the result as a **Table** (WPS table with filter buttons, the default for new queries), a **PivotTable**, a **Plain range** (as before) or **Connection only**. The choice is saved with the query and used by Refresh and Refresh all.
  - PivotTable: the data is kept on a very hidden sheet and the PivotTable reads it, so your field layout stays after Refresh.
  - Changing the load type, sheet or cell cleans up the old table / PivotTable.
- New **— Minimise** button: closes the editor but keeps your unsaved work. The Queries panel shows **Continue editing** / **Discard**.
- New **drag line** between the step settings and the preview: drag it to change their sizes (remembered); double-click to reset.
- Queries panel: each query shows how it is loaded (Table, PivotTable, Plain range, Connection only).

## 1.3.2
- "+ Add step" menu: the groups (Combine tables, Table shape, Rows, Columns, Change values) open and close with a click, and start closed, so the menu is short. The editor remembers which groups you opened.
- New search box at the top of the menu: type part of a name (e.g. "split", "sum", "date") to see matching steps from all groups; Enter adds the first one, Esc closes the menu.
- New `install\update-windows.bat`: with a `git clone` of this project, one double-click gets the latest version, closes WPS (asks first) and installs it.

## 1.3.1
- Query editor: the **Applied steps** list can be hidden ("« Hide", open again with "»"), and the **step settings** above the preview can be hidden ("▲ Hide step settings"), so the preview gets more room. The editor remembers your choice. Adding a new step shows the settings again.

## 1.3.0
- 14 new transform steps, like the Power Query "Transform" tab:
  - **Group by**: one row per group with Sum / Count rows / Count values / Count distinct / Average / Min / Max / First / Join text.
  - **Replace values**: whole cell or text inside the cell; leave "Find" empty to fill blank cells.
  - **Fill down / up**: copy the value above (or below) into empty cells.
  - **Split column**: by a delimiter (each / first / last) or by number of characters; into new columns or new rows.
  - **Merge columns**: join columns into one with a separator.
  - **Format text**: trim, clean (line breaks), UPPER, lower, Capitalize Each Word, add text at the start / end.
  - **Change type**: decimal number, whole number, text, date (understands "1,200", "RM 50", "(150)", "12%", 31/12/2024, 31-Dec-2024 …).
  - **Extract text**: first / last characters, a range, text before / after / between delimiters, length.
  - **Round / number math**: round, round up, round down, add, subtract, multiply, divide, absolute value.
  - **Remove columns**, **Remove blank rows**, **Keep rows** (first N, last N, a range, remove the last N), **Transpose**, **Index column**.
- The "+ Add step" menu is now grouped: Combine tables, Table shape, Rows, Columns, Change values.

## 1.2.0
- New step **Sum across columns** (Sum / Average / Min / Max / Count / Product per row), written as a live `=SUM(...)` formula.
- Pivot step: **Add a Total column** option (row grand total).
- Fix: the step form did not redraw when you typed right after ticking a box.
- Clearer message for empty column pickers.

## 1.1.0
- New steps: **Use first row as headers**, **Use headers as first row**, **Remove top rows**.
- Empty rows above the header are skipped automatically.
- Version number shown in the editor and panel; new install folder per version (avoids WPS cache).

## 1.0.0
- First version: import (sheet / range / table / named range / query), append, merge (6 join kinds), custom formula columns (live formulas), pivot, unpivot, choose / rename / filter / sort / remove duplicates.
- Queries saved inside the workbook, Refresh and Refresh All, Queries side panel.
- Windows and Linux installers.
