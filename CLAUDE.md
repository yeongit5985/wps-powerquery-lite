# Power Query Lite for WPS – notes for Claude

A WPS Spreadsheets **JS add-in** (wpsjs, plain JS, no framework, no bundling) that works like Excel Power Query.
User guide: `README.md`. History: `CHANGELOG.md`. Current version: **2.3.0**.

## How the user likes to work
- Use **simple English**.
- **Restate the request in short and confirm** before starting bigger work.
- The user uses WPS on Windows and sends screenshots. They may not be able to download single files from chat; a zip or the GitHub "Download ZIP" works.

## Code layout
- `js/engine.js` – all steps, pure logic, no WPS calls (testable in Node). Table = `{columns, rows, formats}`.
  Steps: append, merge (6 join kinds), custom (formula), rowcalc (sum across columns), pivot (+ addTotal), unpivot,
  promote, demote, skiptop, select, rename, filter, sort, dedupe; v1.3.0 transform steps: groupby, replace, fill, split,
  combine (merge columns), text, changetype, extract, math, removecols, removeblank, keeprows, transpose, index;
  v1.5.0: numformat ("Format cells": number formats, `numFormatCode` + `formatSample` for the sample box and the preview).
  v2.0.0: errors (remove / replace cell errors), conditional (If / then column); append `matchBy` ('name' default for old
  queries / 'smart' / 'position') + `maps[k]` hand fixes (`matchColumns`, `appendPlan`, `nameSimilarity`); `profileTable`;
  `parseCSV`; `explainError` + `replaceColumnRefs` (one-click fixes; errors carry `code:'nocolumn'`, `suggest`).
  Sources `{type:'csv', path, delimiter}` and `{type:'file', path, item:{type,sheet,address,name}}` are read in wpsio
  (`readFileSource`: `wps.FileSystem.ReadFile` if present, else `Workbooks.Open` read-only + Close; 30 s cache in the editor).
  v2.1.0: compare (two versions of a table; `stepInfo(resultTable)` gives the counts), window ("Running total / rank", `WINDOW_OPS`),
  validate ("Check rules", `VALIDATE_KINDS`), cleannames; sort `more:[{column, desc}]` + `sortCompare`; filter ops `in` / `notin` (`values`),
  `between`, `notbegins`, `notends`, `more:[{join, op, value}]`, `column:'*'` (`FILTER_OPS_ALL`).
  To add a step: STEP_LABELS + stepSummary + newStep + applyStep in engine.js; STEP_HELP + MENU_GROUPS + a form in editor.js.
  `runSteps(..., {liveTail:true})` keeps formula steps at the END as live sheet formulas; formula steps elsewhere are calculated on a hidden scratch sheet.
- PivotTable output (wpsio.js `writePivot`): `applyPivotFormats` (value field number formats), `applyPivotLayout` (`q.pivotLayout`),
  `applyPivotStyle` (`q.pivotStyle`, v1.7.0; direct cell formatting re-applied on refresh + `SheetPivotTableUpdate` in ribbon.js).
- `js/report.js` – the **Report** (our own pivot, load kind `report`, spec `q.report`): `buildReport(table, spec)` gives a block of cells
  (`cells, rowKinds, numFormats, formulas…`), `stylePlan`, `defaultReport`, `bqReport`. Pure logic. Written by wpsio `writeReport` (normal cells,
  never over user cells), builder UI in `ui/reportui.js` (inside the Load window, draft in `S.reportDraft`).
- v2.3.0 Report field layouts: `q.report.form` ('compact' | 'outline' | 'tabular' | 'mixed') + `fieldForm {field: form}` (any order), `repeat {field: bool}`,
  `blankAfter {field: true}`, `groupRows` (+/- = sheet row outline, `rep.groups`, wpsio `EntireRow.Group`, `lastOutput.folds`). `fieldForms(sp)` / `fieldPlaces(forms)`:
  after a compact field the next one shares its column (indent +1), else next column. `rep.labelIndents[r][c]` = indent per label cell, `rep.colField[c]` = innermost field of a column.
  Old specs (layout outline / tabular / mixed + fieldLayout heading / column) are converted in `normalizeSpec` (heading = compact, column = tabular, no indent) – same output.
- `js/bqpage.js` – **BQ page** (v2.2.0): the Report laid out like a printed bill, `q.report = { layout: 'bq', bq: {section, headings, item, desc, unit, area, qty, qtyCols, total, rate, amount, hideAreas, title, …} }`.
  `build(table, bq)` gives the same block as `buildReport` plus `rep.bq`; `look(rep)` = boxes / borders / merges / widths (used by wpsio `bqDress` and the preview);
  `guess(table)` finds the columns by name. `buildReport` hands over when `layout === 'bq'`. Target = the user's PDF "P63C-03B-BQ" (fixture `test/bq-pdf.js`).
  Report builder drag = own mouse drag (`dragStart` / `dropInto` in `ui/reportui.js`), NOT HTML5 drag and drop (does not work in the WPS dialog).
- `js/health.js` – **Health check**: `checkTable(table)` gives `{score, findings:[{id, level, title, detail, rows, safe, fix:{label, steps}}]}`,
  `fixAllSafe(table)`. Plain rules, no AI. UI in `ui/insight.js` (Health chip + card, "Steps in words", "Share query" = text starting `PQLITE-QUERY v1`).
- `js/wpsio.js` – WPS object model: read sources (skips empty rows above the header), write output, evaluate formulas
  on `_PQLite_Temp`, store queries as JSON in very hidden sheet `_PQLite_Queries`.
  v2.1.1: a PivotTable is EMPTY at Load (the user drags fields later), so layout / style must be put on again when it changes:
  `dressPivot(pt, layout, formats, style)` gives `{sig, notes}` (`pivotSig` = shape text, `notes` = what WPS refused), `lastOutput.sig`;
  watcher `pqTick` / `pqCheckPivots` in `js/util.js` (timer in the ribbon page every 1.5 s, the panel takes over if that page is silent: `pq_tick`).
  Editor window size: `pqWinSize()` (localStorage `pq_win`, never bigger than the screen); WPS dialogs have a fixed size, so the editor
  keeps a draft and asks for a new window (PluginStorage `pq_reopen`, picked up by `pqCheckReopen`).
- `js/runner.js` – resolve sources, preview, save / refresh / delete queries.
- `js/ribbon.js`, `ribbon.xml`, `index.html`, `main.js` – add-in entry + ribbon tab "Power Query Lite".
- `ui/editor.*` – query editor dialog (`Application.ShowDialog`). `ui/panel.*` – Queries task pane.
  `ui/shell.js` – theme (light/dark, `pq_theme`), toasts (`PQ.shell.toast`), ⋯ menu. UI design = "Soft" style (palette in
  CSS variables in `ui/style.css`, IBM Plex Sans in `ui/fonts/`). Editor: undo history (`S.hist`, snapshot of source+steps),
  column menu (`colMenu`), profile row, templates (localStorage `pq_templates`), error help (`errorHelp`/`applyFix`).
- `install/` – Windows (PowerShell) / Linux installers, `check-windows.ps1` diagnostic.
  Add-ons use `window.PQEditor` (API at the end of editor.js: `state, addSteps, showRows, selectStep, changed, undo, onPreview, h…`).
  Preview cache: `R.makeCache()` / `R.preview(wb, q, queries, cache)` re-runs only from the first changed step (`S.cache`; Reload drops it).
- `test/` – `mock-wps.js` (fake WPS object model); Node: `engine`, `runner`, `fixes`, `steps21`, `report`, `health`, `watch`, `bqpage` `.test.js` (`npm test`);
  Playwright: `ui.check.js`, `ui.fixes.js`, `ui.steps21.js`, `ui.report.js`, `ui.pivotforms.js`, `ui.health.js`, `ui.window.js`, `ui.bqpage.js` (`npm run test:ui`), helpers `ui-lib.js`, `make-bq.js` (messy BQ maker).

## Rules when changing code
- Run `npm test` (Node, no install needed) and `npm run test:ui` (needs Playwright) before saying it works.
- Avoid very new JS syntax (no `?.`, `??`, object spread): WPS uses an older embedded Chromium.
- **When releasing a new version, bump the version everywhere** (`PQ_VERSION` in `js/util.js`, every `?v=` in
  `main.js`, `index.html`, `ui/*.html`, `package.json`, `install/install-windows.ps1`, `install/install-linux.sh`).
  WPS caches add-in files; a new version = new install folder `PowerQueryLite_<ver>` = no stale cache.
- Add a CHANGELOG entry.

## Facts learned on the user's PC (Nov 2026)
- WPS Office **12.1.0.29681**, English, per-user install in `%LOCALAPPDATA%\Kingsoft\WPS Office\...`.
- Add-ins are read from `%APPDATA%\kingsoft\wps\jsaddons\publish.xml` (offline `<jsplugin ... url="PowerQueryLite_<ver>">`).
- **New add-ins start disabled.** After every install/upgrade: **Tools → WPS Add-ins → PowerQueryLite → Enable → OK**
  (state kept in `jsaddons\authaddin.json`). Fully stop WPS before installing (wps.exe / wpscloudsvr keep running).
- Real data: BQ sheet "BQ Details" has an empty row 1, headers in row 2, header names with line breaks
  (e.g. `PODIUM\n(Qty)`), area columns PODIUM / FACILITIES / TOWER / Unallocated.

## Not done yet / ideas
- Not tested end-to-end inside real WPS beyond: install, enable, editor opens, source preview (v1.0.0).
  v1.1.0 / v1.2.0 / v1.3.0 features were tested only with the mock – ask the user for screenshots.
- No GitHub Release / tag yet (the cloud session was not allowed to create them) – the user can create `v1.3.0` in the GitHub UI.
- v2.0.0 not yet tested in real WPS: file dialog (`Application.FileDialog(3)` / `GetOpenFilename`), `Workbooks.Open` while the
  editor dialog is open, `wps.FileSystem.ReadFile` (else CSV is opened by WPS itself), the new layout / fonts / dark theme.
- v2.1.0 not yet tested in real WPS: Report on the sheet (IndentLevel, borders, column widths, =SUBTOTAL formulas), drag and drop of
  fields in the Report builder, clipboard copy in "Steps in words" / "Share query" (falls back to select + Ctrl+C).
- v2.1.1 not yet tested in real WPS: the timer in the hidden ribbon page, per-field PivotTable layout (`LayoutForm`, `LayoutCompactRow`, `RepeatLabels`, `Subtotals`), re-opening the editor in a new size.
- v2.2.0 not yet tested in real WPS: BQ page on the sheet (merged header cells, borders, `PageSetup.PrintTitleRows`, row AutoFit with wrapped text), mouse drag in the Report builder.
- v2.3.0 not yet tested in real WPS: per-field layouts on the sheet, IndentLevel in label columns other than the first, `Rows.Group` / `Outline.SummaryRow` (+/- folds).
- Possible next features: database / web sources, charts from a Report, report filters (slicers), scheduled refresh.
