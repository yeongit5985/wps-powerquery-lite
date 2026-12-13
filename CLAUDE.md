# Power Query Lite for WPS – notes for Claude

A WPS Spreadsheets **JS add-in** (wpsjs, plain JS, no framework, no bundling) that works like Excel Power Query.
User guide: `README.md`. History: `CHANGELOG.md`. Current version: **2.0.0**.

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
  To add a step: STEP_LABELS + stepSummary + newStep + applyStep in engine.js; STEP_HELP + MENU_GROUPS + a form in editor.js.
  `runSteps(..., {liveTail:true})` keeps formula steps at the END as live sheet formulas; formula steps elsewhere are calculated on a hidden scratch sheet.
- PivotTable output (wpsio.js `writePivot`): `applyPivotFormats` (value field number formats), `applyPivotLayout` (`q.pivotLayout`),
  `applyPivotStyle` (`q.pivotStyle`, v1.7.0; direct cell formatting re-applied on refresh + `SheetPivotTableUpdate` in ribbon.js).
- `js/wpsio.js` – WPS object model: read sources (skips empty rows above the header), write output, evaluate formulas
  on `_PQLite_Temp`, store queries as JSON in very hidden sheet `_PQLite_Queries`.
- `js/runner.js` – resolve sources, preview, save / refresh / delete queries.
- `js/ribbon.js`, `ribbon.xml`, `index.html`, `main.js` – add-in entry + ribbon tab "Power Query Lite".
- `ui/editor.*` – query editor dialog (`Application.ShowDialog`). `ui/panel.*` – Queries task pane.
  `ui/shell.js` – theme (light/dark, `pq_theme`), toasts (`PQ.shell.toast`), ⋯ menu. UI design = "Soft" style (palette in
  CSS variables in `ui/style.css`, IBM Plex Sans in `ui/fonts/`). Editor: undo history (`S.hist`, snapshot of source+steps),
  column menu (`colMenu`), profile row, templates (localStorage `pq_templates`), error help (`errorHelp`/`applyFix`).
- `install/` – Windows (PowerShell) / Linux installers, `check-windows.ps1` diagnostic.
- `test/` – `mock-wps.js` (fake WPS object model), `engine.test.js`, `runner.test.js`, `ui.check.js` (Playwright).

## Rules when changing code
- Run `npm test` (Node, no install needed) and `node test/ui.check.js` (needs Playwright) before saying it works.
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
- Possible next features: multi-column sort in one step, "does not end with" filter, "clean column names" step,
  Excel-like value-list filter in the column menu, database / web sources.
