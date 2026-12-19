/*
 * Power Query Lite - WPS workbook layer.
 * Everything that talks to the WPS Spreadsheet object model lives here.
 */
(function (root) {
    'use strict'
    const PQ = root.PQ = root.PQ || {}
    const E = PQ.engine || (typeof require !== 'undefined' ? require('./engine.js') : null)

    const STORE_SHEET = '_PQLite_Queries'
    const SCRATCH_SHEET = '_PQLite_Temp'
    const CHUNK = 8000          // characters of JSON per storage cell
    const WRITE_ROWS = 2000     // rows per write call
    const HEADER_COLOR = 16247773 // RGB(221,235,247) as BGR

    function app() { return root.Application || (root.wps && root.wps.Application) }

    function isInternalSheet(name) { return /^_PQLite_/i.test(String(name)) }

    // ---------- small object-model helpers ----------

    function count(coll) { try { return coll ? coll.Count : 0 } catch (e) { return 0 } }
    function item(coll, i) { return coll.Item(i) }

    function getAddress(rng) {
        try {
            if (typeof rng.Address === 'function') return String(rng.Address(false, false))
            return String(rng.Address).replace(/\$/g, '')
        } catch (e) { return '' }
    }

    function to2D(v, rows, cols) {
        if (Array.isArray(v)) {
            if (v.length && !Array.isArray(v[0])) return [v] // 1 row came back flat
            return v
        }
        if (v && typeof v.toArray === 'function') { // VBArray style (old engines)
            const flat = v.toArray()
            const out = []
            for (let r = 0; r < rows; r++) {
                const row = []
                for (let c = 0; c < cols; c++) row.push(flat[c * rows + r])
                out.push(row)
            }
            return out
        }
        return [[v === undefined ? null : v]]
    }

    // Read a range as a 2D array of raw values (dates come back as serial numbers).
    function readValues(rng) {
        const rows = rng.Rows.Count, cols = rng.Columns.Count
        const data = to2D(rng.Value2, rows, cols)
        // cell errors can come back as COM error codes: show them as #N/A, #DIV/0! ...
        for (let r = 0; r < data.length; r++) {
            const row = data[r]
            for (let c = 0; c < row.length; c++) if (typeof row[c] === 'number' && row[c] < -2146826000 && row[c] > -2146827000) {
                const t = E.errorText(row[c])
                if (t) row[c] = t
            }
        }
        return data
    }

    function workbook(name) {
        const a = app()
        if (!a) throw new Error('WPS Application object is not available')
        if (name) {
            try {
                const wb = a.Workbooks.Item(name)
                if (wb) return wb
            } catch (e) { /* fall through */ }
            const n = count(a.Workbooks)
            for (let i = 1; i <= n; i++) {
                const wb = item(a.Workbooks, i)
                if (wb.Name === name) return wb
            }
        }
        const wb = a.ActiveWorkbook
        if (!wb) throw new Error('Please open a workbook first')
        return wb
    }

    function findSheet(wb, name) {
        if (!name) return null
        const low = String(name).toLowerCase()
        const n = count(wb.Worksheets)
        for (let i = 1; i <= n; i++) {
            const ws = item(wb.Worksheets, i)
            if (String(ws.Name).toLowerCase() === low) return ws
        }
        return null
    }

    function cleanSheetName(name) {
        let s = String(name || 'Query').replace(/[\[\]:*?\/\\]/g, '_').replace(/^'+|'+$/g, '').trim()
        if (!s) s = 'Query'
        return s.slice(0, 31)
    }

    function withScreenOff(fn) {
        const a = app()
        let old = true
        try { old = a.ScreenUpdating; a.ScreenUpdating = false } catch (e) { /* ignore */ }
        try { return fn() } finally {
            try { a.ScreenUpdating = old === undefined ? true : old } catch (e) { /* ignore */ }
        }
    }

    function addSheet(wb, name, hidden) {
        let prev = null
        try { prev = wb.ActiveSheet } catch (e) { /* ignore */ }
        const n = count(wb.Worksheets)
        let ws
        try { ws = wb.Worksheets.Add(null, item(wb.Worksheets, n)) } catch (e) { ws = wb.Worksheets.Add() }
        ws.Name = name
        if (hidden) {
            try { ws.Visible = WPS_ENUM_VERYHIDDEN() } catch (e) { /* ignore */ }
            try { if (prev) prev.Activate() } catch (e) { /* ignore */ }
        }
        return ws
    }

    function WPS_ENUM_VERYHIDDEN() {
        const a = app()
        if (a && a.Enum && a.Enum.xlSheetVeryHidden !== undefined) return a.Enum.xlSheetVeryHidden
        return 2
    }

    function rangeAddr(c1, r1, c2, r2) { return E.colLetter(c1) + r1 + ':' + E.colLetter(c2) + r2 }

    function parseCell(cell) {
        const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(cell || 'A1').trim())
        if (!m) throw new Error('Output cell "' + cell + '" is not valid (example: A1)')
        return { col: E.colNumber(m[1]), row: parseInt(m[2], 10) }
    }

    // ---------- listing what is in the workbook ----------

    function listSheets(wb) {
        const out = []
        const n = count(wb.Worksheets)
        for (let i = 1; i <= n; i++) {
            const ws = item(wb.Worksheets, i)
            if (!isInternalSheet(ws.Name)) out.push(String(ws.Name))
        }
        return out
    }

    function listTables(wb) {
        const out = []
        const n = count(wb.Worksheets)
        for (let i = 1; i <= n; i++) {
            const ws = item(wb.Worksheets, i)
            if (isInternalSheet(ws.Name)) continue
            let lo
            try { lo = ws.ListObjects } catch (e) { continue }
            const k = count(lo)
            for (let j = 1; j <= k; j++) {
                try { out.push({ name: String(item(lo, j).Name), sheet: String(ws.Name) }) } catch (e) { /* ignore */ }
            }
        }
        return out
    }

    function listNames(wb) {
        const out = []
        let names
        try { names = wb.Names } catch (e) { return out }
        const n = count(names)
        for (let i = 1; i <= n; i++) {
            try {
                const nm = item(names, i)
                const name = String(nm.Name)
                if (/^_xlnm\.|_FilterDatabase|Print_Area|Print_Titles/i.test(name)) continue
                if (nm.Visible === false) continue
                let ok = false
                try { ok = !!nm.RefersToRange } catch (e) { ok = false }
                if (ok) out.push(name)
            } catch (e) { /* ignore */ }
        }
        return out
    }

    function selectionInfo() {
        const a = app()
        try {
            const sel = a.Selection
            if (!sel || sel.Rows === undefined) return null
            const ws = sel.Worksheet
            return { sheet: String(ws.Name), address: getAddress(sel), workbook: String(ws.Parent.Name) }
        } catch (e) { return null }
    }

    // ---------- reading sources ----------

    function findTable(wb, name) {
        const n = count(wb.Worksheets)
        for (let i = 1; i <= n; i++) {
            const ws = item(wb.Worksheets, i)
            let lo
            try { lo = ws.ListObjects } catch (e) { continue }
            const k = count(lo)
            for (let j = 1; j <= k; j++) {
                const t = item(lo, j)
                if (String(t.Name).toLowerCase() === String(name).toLowerCase()) return t
            }
        }
        return null
    }

    function sourceRange(wb, spec) {
        if (!spec) throw new Error('No source picked')
        switch (spec.type) {
            case 'range': {
                if (!spec.sheet) throw new Error('Pick a sheet')
                const ws = findSheet(wb, spec.sheet)
                if (!ws) throw new Error('Sheet "' + spec.sheet + '" not found')
                const addr = String(spec.address || '').trim()
                return addr ? ws.Range(addr) : ws.UsedRange
            }
            case 'table': {
                if (!spec.name) throw new Error('Pick a table')
                const t = findTable(wb, spec.name)
                if (!t) throw new Error('Table "' + spec.name + '" not found')
                return t.Range
            }
            case 'name': {
                if (!spec.name) throw new Error('Pick a named range')
                let rng = null
                try { rng = wb.Names.Item(spec.name).RefersToRange } catch (e) { rng = null }
                if (!rng) throw new Error('Named range "' + spec.name + '" not found')
                return rng
            }
        }
        throw new Error('Unknown source type: ' + spec.type)
    }

    // ---------- files: CSV and other workbooks ----------

    function fsApi() {
        const g = typeof window !== 'undefined' ? window : globalThis
        return (g.wps && g.wps.FileSystem) || null
    }
    function baseName(path) { return String(path || '').replace(/^.*[\\\/]/, '') }
    function isCsvPath(path) { return /\.(csv|txt|tsv)$/i.test(String(path || '')) }

    // Text of a file, or null when this WPS cannot read files directly.
    function readTextFile(path) {
        const fs = fsApi()
        if (!fs) return null
        const names = ['ReadFile', 'readFileString', 'readFile', 'ReadFileString']
        for (let i = 0; i < names.length; i++) {
            if (typeof fs[names[i]] !== 'function') continue
            try {
                const r = fs[names[i]](path)
                if (typeof r === 'string') return r
            } catch (e) { /* try the next one */ }
        }
        return null
    }

    // Ask the user for a file. kind: 'csv' | 'book' | 'any'. Returns the path or null (null also when WPS has no file dialog).
    function pickFile(kind) {
        const a = app()
        const filters = {
            csv: [['CSV / text files', '*.csv;*.txt;*.tsv']],
            book: [['Workbooks', '*.xlsx;*.xlsm;*.xls;*.et;*.ett']],
            any: [['Data files', '*.csv;*.txt;*.tsv;*.xlsx;*.xlsm;*.xls;*.et'], ['All files', '*.*']]
        }[kind || 'any']
        try {
            const fd = a.FileDialog(3) // msoFileDialogFilePicker
            try { fd.Filters.Clear(); filters.forEach(f => fd.Filters.Add(f[0], f[1])) } catch (e) { /* filters are optional */ }
            try { fd.AllowMultiSelect = false; fd.Title = 'Choose a data file' } catch (e) { /* ignore */ }
            const r = fd.Show() // -1 (or true) = OK, 0 = Cancel
            if (!r) return null
            if (count(fd.SelectedItems) < 1) return null
            return String(fd.SelectedItems.Item(1))
        } catch (e) { /* no FileDialog: try GetOpenFilename */ }
        try {
            const r = a.GetOpenFilename(filters.map(f => f[0] + ',' + f[1]).join(','))
            return r && r !== 'False' && r !== false ? String(r) : null
        } catch (e) { return null }
    }

    function openedBook(path) {
        const a = app()
        const low = String(path).toLowerCase(), base = baseName(path).toLowerCase()
        const n = count(a.Workbooks)
        for (let i = 1; i <= n; i++) {
            const b = item(a.Workbooks, i)
            let full = ''
            try { full = String(b.FullName || '') } catch (e) { full = '' }
            if (full.toLowerCase() === low) return b
            if (!/[\\\/]/.test(full) && String(b.Name).toLowerCase() === base) return b
        }
        return null
    }

    // Run fn(workbook) on another workbook file. It is opened read-only and closed again (unless it was open already).
    function withBook(path, fn) {
        if (!path) throw new Error('Pick a file')
        const a = app()
        let wb = openedBook(path)
        if (wb) return fn(wb)
        let prev = null
        try { prev = a.ActiveWorkbook } catch (e) { prev = null }
        let oldAlerts = true
        try { oldAlerts = a.DisplayAlerts; a.DisplayAlerts = false } catch (e) { /* ignore */ }
        return withScreenOff(() => {
            try {
                try { wb = a.Workbooks.Open(path, 0, true) } catch (e) {
                    throw new Error('File "' + path + '" cannot be opened (' + (e.message || e) + '). Check that it exists and is not open in another program.')
                }
                if (!wb) throw new Error('File "' + path + '" cannot be opened')
                return fn(wb)
            } finally {
                try { if (wb) wb.Close(false) } catch (e) { /* ignore */ }
                try { if (prev) prev.Activate() } catch (e) { /* ignore */ }
                try { a.DisplayAlerts = oldAlerts === undefined ? true : oldAlerts } catch (e) { /* ignore */ }
            }
        })
    }

    // What is inside another workbook (for the source picker).
    function listFileItems(path) {
        return withBook(path, wb => ({ sheets: listSheets(wb), tables: listTables(wb).map(t => t.name), names: listNames(wb) }))
    }

    function readCsv(spec) {
        const text = readTextFile(spec.path)
        if (text !== null) return E.tableFrom2D(E.parseCSV(text, spec.delimiter || 'auto'))
        // no file API in this WPS: let WPS open the CSV as a workbook
        return withBook(spec.path, wb => E.tableFrom2D(readValues(item(wb.Worksheets, 1).UsedRange)))
    }

    // While the editor is open, a file is read at most once per 30 s (the preview runs on every change).
    const fileCache = { on: false, map: {} }
    function setFileCache(on) { fileCache.on = !!on; fileCache.map = {} }

    function readFileSource(spec) {
        if (!spec.path) throw new Error('Pick a file')
        if (!fileCache.on) return readFileNow(spec)
        const key = JSON.stringify(spec), hit = fileCache.map[key], now = Date.now()
        if (hit && now - hit.at < 30000) return E.cloneTable(hit.table)
        const t = readFileNow(spec)
        fileCache.map[key] = { at: now, table: E.cloneTable(t) }
        return t
    }

    function readFileNow(spec) {
        if (spec.type === 'csv') return readCsv(spec)
        return withBook(spec.path, wb => {
            const it = spec.item || {}
            if (it.type === 'table' || it.type === 'name') return readSource(wb, it)
            let sheet = it.sheet
            if (!sheet) sheet = listSheets(wb)[0]
            if (!findSheet(wb, sheet)) throw new Error('Sheet "' + sheet + '" not found in ' + baseName(spec.path))
            return readSource(wb, { type: 'range', sheet: sheet, address: it.address || '' })
        })
    }

    // Read a sheet range / table / named range / file into a table (first row = headers).
    function readSource(wb, spec) {
        if (spec && (spec.type === 'csv' || spec.type === 'file')) return readFileSource(spec)
        const rng = sourceRange(wb, spec)
        const all = readValues(rng)
        const skip = E.leadingBlankRows(all)   // empty rows above the header
        const data = all.slice(skip)
        if (!data.length) return E.emptyTable()
        // number formats, so dates and money look right in the output: of the first filled cell of each column
        // (looked for in the first 20 data rows; the first data row when they are all blank)
        const formats = []
        try {
            if (data.length > 1) {
                const ws = rng.Worksheet
                const r0 = rng.Row + skip + 1, c0 = rng.Column
                const look = Math.min(20, data.length - 1)
                for (let j = 0; j < data[0].length; j++) {
                    let k = 1
                    while (k <= look && E.isBlank((data[k] || [])[j])) k++
                    const r = r0 + (k > look ? 0 : k - 1)
                    let f = null
                    try { f = ws.Range(E.colLetter(c0 + j) + r).NumberFormat } catch (e) { f = null }
                    formats.push(f && f !== 'General' && f !== 'G/通用格式' ? String(f) : null)
                }
            }
        } catch (e) { /* formats are optional */ }
        return E.tableFrom2D(data, formats)
    }

    // ---------- writing ----------

    // Strings that the sheet would turn into numbers, dates, booleans or formulas get a ' prefix.
    function safeValue(v) {
        if (v === null || v === undefined) return ''
        if (typeof v !== 'string') return v
        if (v === '') return ''
        if (/^[=+\-@]/.test(v)) return "'" + v
        if (/^(true|false)$/i.test(v.trim())) return "'" + v
        if (/\d/.test(v) && /^[\s\d.,:\/\-+%$()eE]+$/.test(v)) return "'" + v
        if (looksAutoDate(v)) return "'" + v
        return v
    }

    // Text the sheet would turn into a date or a time when typed in: "31-Dec-2024", "Dec 2024", "1-Jan", "3 PM".
    const MONTH_RE = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]{0,6}$/i
    function looksAutoDate(v) {
        const s = v.trim()
        if (s.length > 30 || !/\d/.test(s)) return false
        if (/^\d{1,2}(:\d{1,2}){0,2}\s*[ap]\.?m?\.?$/i.test(s)) return true // 3 PM, 10:30 am
        let m = /^(\d{1,4})[-\/ .]+([A-Za-z]{3,9})\.?(?:[-\/ .,]+(\d{1,4}))?(\s+\d{1,2}:\d{2}.*)?$/.exec(s) // 31-Dec-2024, 1 Jan
        if (m) return MONTH_RE.test(m[2])
        m = /^([A-Za-z]{3,9})\.?[-\/ .,]+(\d{1,4})(?:[-\/ .,]+(\d{1,4}))?(\s+\d{1,2}:\d{2}.*)?$/.exec(s) // Dec 31, 2024; Jan-24
        if (m) return MONTH_RE.test(m[1])
        return false
    }

    function writeBlock(ws, c1, r1, rows, width) {
        for (let start = 0; start < rows.length; start += WRITE_ROWS) {
            const part = rows.slice(start, start + WRITE_ROWS).map(r => {
                const o = new Array(width)
                for (let c = 0; c < width; c++) o[c] = safeValue(r[c])
                return o
            })
            const top = r1 + start
            ws.Range(rangeAddr(c1, top, c1 + width - 1, top + part.length - 1)).Value2 = part
        }
    }

    // Put one formula down a whole column. The sheet adjusts relative refs row by row.
    function fillFormula(ws, col, r1, r2, formula, makeForRow) {
        const addr = rangeAddr(col, r1, col, r2)
        const rng = ws.Range(addr)
        rng.Formula = formula
        if (r2 > r1) {
            // check the sheet really shifted the refs; if not, write each row ourselves
            let second = ''
            try { second = String(ws.Range(E.colLetter(col) + (r1 + 1)).Formula) } catch (e) { second = '' }
            const expect = makeForRow(r1 + 1)
            if (second !== expect && second.replace(/\s/g, '').toUpperCase() !== expect.replace(/\s/g, '').toUpperCase()) {
                for (let r = r1; r <= r2; r++) ws.Range(E.colLetter(col) + r).Formula = makeForRow(r)
            }
        }
    }

    /*
     * The columns (indexes) a formula needs on the scratch sheet, or null = all of them.
     * Only when the formula uses nothing but [Column] names: with a cell address (A2), a range (A:C), a table reference
     * or a function that finds cells by position (OFFSET, INDIRECT, ROW ...) every column is written, as before.
     */
    function formulaNeeds(formula, columns) {
        const f = String(formula === null || formula === undefined ? '' : formula)
        const need = []
        let rest = '', i = 0
        while (i < f.length) {
            const ch = f[i]
            if (ch === '"' || ch === "'") {
                let j = i + 1
                while (j < f.length) {
                    if (f[j] === ch) { if (f[j + 1] === ch) { j += 2; continue } break }
                    j++
                }
                if (ch === "'") return null // 'Sheet name'!A1
                rest += ' '
                i = j + 1
                continue
            }
            if (ch === '[') {
                if (/[A-Za-z0-9_.\]]/.test(rest.length ? rest[rest.length - 1] : '')) return null // Table1[Column]
                const j = f.indexOf(']', i + 1)
                if (j < 0) return null
                let name = f.slice(i + 1, j).trim()
                if (name[0] === '@') name = name.slice(1).trim()
                const idx = E.findColumn(columns, name)
                if (idx < 0) return null
                if (need.indexOf(idx) < 0) need.push(idx)
                rest += ' 0 '
                i = j + 1
                continue
            }
            rest += ch
            i++
        }
        if (/[A-Za-z$]\$?\d|[:!\]]|\b(INDIRECT|OFFSET|INDEX|ROWS?|COLUMNS?|CELL|ADDRESS|AREAS|EVALUATE|FORMULATEXT)\s*\(/i.test(rest)) return null
        return need.sort((a, b) => a - b)
    }

    // Write only some columns of the rows (each run of neighbour columns is one block).
    function writeColumns(ws, r1, rows, need) {
        const runs = []
        need.forEach(c => {
            const last = runs[runs.length - 1]
            if (last && last[1] === c - 1) last[1] = c; else runs.push([c, c])
        })
        for (let start = 0; start < rows.length; start += WRITE_ROWS) {
            const end = Math.min(rows.length, start + WRITE_ROWS)
            runs.forEach(run => {
                const part = []
                for (let k = start; k < end; k++) {
                    const o = []
                    for (let c = run[0]; c <= run[1]; c++) o.push(safeValue(rows[k][c]))
                    part.push(o)
                }
                ws.Range(rangeAddr(run[0] + 1, r1 + start, run[1] + 1, r1 + end - 1)).Value2 = part
            })
        }
    }

    // Calculate a formula for every row of a table, using a hidden scratch sheet.
    // This lets custom columns use any WPS function, even in the middle of a query.
    function evalFormula(wb, table, formula) {
        const n = table.rows.length
        if (!n) return []
        const width = table.columns.length
        const first = E.translateFormula(formula, table.columns, 1, 2) // validates names
        return withScreenOff(() => {
            let ws = findSheet(wb, SCRATCH_SHEET)
            if (!ws) ws = addSheet(wb, SCRATCH_SHEET, true)
            try { ws.Cells.Clear() } catch (e) { /* ignore */ }
            try {
                if (width) {
                    ws.Range(rangeAddr(1, 1, width, 1)).Value2 = [table.columns.slice()]
                    const need = formulaNeeds(formula, table.columns) // the other columns stay empty: much less to write
                    if (need) writeColumns(ws, 2, table.rows, need)
                    else writeBlock(ws, 1, 2, table.rows, width)
                }
                const col = width + 1
                fillFormula(ws, col, 2, n + 1, first, r => E.translateFormula(formula, table.columns, 1, r))
                try { app().Calculate() } catch (e) { /* auto calc */ }
                const vals = readValues(ws.Range(rangeAddr(col, 2, col, n + 1)))
                return vals.map(r => (r[0] === undefined ? null : r[0]))
            } finally {
                try { ws.Cells.Clear() } catch (e) { /* ignore */ }
            }
        })
    }

    /*
     * Write a result table to the output sheet.
     *   live - custom-column steps that become real formulas
     * Returns { sheet, address } of what was written.
     */
    function writeOutput(wb, table, live, output, lastOutput, opts) {
        live = live || []
        opts = opts || {}
        const asTable = opts.style === 'table'
        const sheetName = cleanSheetName(output && output.sheet)
        const start = parseCell(output && output.cell)
        return withScreenOff(() => {
            let ws = findSheet(wb, sheetName)
            // nothing is cleared or written when the result would cover the user's own cells or another table
            if (ws && !isInternalSheet(ws.Name)) checkTarget(ws, table, live, start, lastOutput, asTable)
            if (!ws) ws = addSheet(wb, sheetName, false)
            let keptName = null // the name the user gave our output table: it keeps that name
            if (lastOutput && lastOutput.address && String(lastOutput.sheet).toLowerCase() === String(ws.Name).toLowerCase()) {
                if (lastOutput.table) keptName = unlistOwn(ws, lastOutput)
                try { ws.Range(lastOutput.address).Clear() } catch (e) { /* ignore */ }
            }
            const allCols = table.columns.concat(live.map(s => String(s.name).trim()))
            const width = allCols.length
            const n = table.rows.length
            const c1 = start.col, r1 = start.row, cEnd = c1 + Math.max(width, 1) - 1
            const rEnd = r1 + n
            if (!width) return { sheet: String(ws.Name), address: E.colLetter(c1) + r1 }

            // number formats first (text columns must be text before values go in)
            if (n) {
                table.formats.forEach((f, j) => {
                    if (f) try { ws.Range(rangeAddr(c1 + j, r1 + 1, c1 + j, rEnd)).NumberFormat = f } catch (e) { /* ignore */ }
                })
                live.forEach((s, k) => {
                    const c = c1 + table.columns.length + k
                    try { ws.Range(rangeAddr(c, r1 + 1, c, rEnd)).NumberFormat = s.format ? s.format : 'General' } catch (e) { /* ignore */ }
                })
            }
            ws.Range(rangeAddr(c1, r1, cEnd, r1)).Value2 = [allCols.map(safeValue)]
            if (n && table.columns.length) writeBlock(ws, c1, r1 + 1, table.rows, table.columns.length)

            // live formula columns
            live.forEach((s, k) => {
                if (!n) return
                const idx = table.columns.length + k
                // a column may use any column on its left, and later ones may use earlier custom columns
                const cols = allCols.map((c, j) => (j === idx ? '\u0000self' : c))
                const make = r => E.translateFormula(s.formula, cols, c1, r)
                fillFormula(ws, c1 + idx, r1 + 1, rEnd, make(r1 + 1), make)
            })

            const address = rangeAddr(c1, r1, cEnd, Math.max(rEnd, asTable ? r1 + 1 : rEnd))
            let tableName = null
            if (asTable) {
                // a real WPS table (ListObject): filter buttons, banded rows, style
                tableName = makeTable(wb, ws, address, keptName || opts.tableName || 'PQ_Table')
            } else {
                try {
                    const head = ws.Range(rangeAddr(c1, r1, cEnd, r1))
                    head.Font.Bold = true
                    head.Interior.Color = HEADER_COLOR
                } catch (e) { /* ignore */ }
            }
            try { ws.Range(E.colLetter(c1) + ':' + E.colLetter(cEnd)).Columns.AutoFit() } catch (e) { /* ignore */ }
            const res = { sheet: String(ws.Name), address: address, kind: asTable ? 'table' : 'range' }
            if (tableName) res.table = tableName
            return res
        })
    }

    // ---------- is the place for the result free? ----------

    function rectOfAddr(addr) {
        const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(addr || '').trim())
        if (!m) return null
        const c1 = E.colNumber(m[1]), r1 = +m[2], c2 = m[3] ? E.colNumber(m[3]) : c1, r2 = m[4] ? +m[4] : r1
        return { c1: Math.min(c1, c2), r1: Math.min(r1, r2), c2: Math.max(c1, c2), r2: Math.max(r1, r2) }
    }
    function rectOfRange(rng) {
        try { return { c1: rng.Column, r1: rng.Row, c2: rng.Column + rng.Columns.Count - 1, r2: rng.Row + rng.Rows.Count - 1 } } catch (e) { return null }
    }
    function rectsTouch(a, b) { return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2 }
    // the parts of rect a that are not inside rect b (up to 4 blocks)
    function rectMinus(a, b) {
        if (!b || !rectsTouch(a, b)) return [a]
        const out = []
        if (a.r1 < b.r1) out.push({ c1: a.c1, r1: a.r1, c2: a.c2, r2: b.r1 - 1 })
        if (a.r2 > b.r2) out.push({ c1: a.c1, r1: b.r2 + 1, c2: a.c2, r2: a.r2 })
        const top = Math.max(a.r1, b.r1), bottom = Math.min(a.r2, b.r2)
        if (a.c1 < b.c1) out.push({ c1: a.c1, r1: top, c2: b.c1 - 1, r2: bottom })
        if (a.c2 > b.c2) out.push({ c1: b.c2 + 1, r1: top, c2: a.c2, r2: bottom })
        return out
    }

    // Is this table on the sheet the one we made last time? By its name, or (when the user renamed it) by its top-left cell.
    function isOwnTable(lo, loRect, lastOutput, own) {
        if (!lastOutput || !own) return false
        if (lastOutput.table && String(lo.Name).toLowerCase() === String(lastOutput.table).toLowerCase()) return true
        return !!lastOutput.table && !!loRect && loRect.c1 === own.c1 && loRect.r1 === own.r1
    }

    /*
     * Throws when the result would not fit: a cell outside our own last output that is not empty,
     * or a table that is not our own last output table. Nothing is changed on the sheet.
     */
    function checkTarget(ws, table, live, start, lastOutput, asTable) {
        const width = table.columns.length + (live || []).length
        if (!width) return
        const n = table.rows.length
        const rect = { c1: start.col, r1: start.row, c2: start.col + width - 1, r2: Math.max(start.row + n, asTable ? start.row + 1 : start.row + n) }
        const sameSheet = lastOutput && lastOutput.address && String(lastOutput.sheet).toLowerCase() === String(ws.Name).toLowerCase()
        const own = sameSheet ? rectOfAddr(lastOutput.address) : null
        const where = 'The result (' + rangeAddr(rect.c1, rect.r1, rect.c2, rect.r2) + ') does not fit on sheet "' + ws.Name + '": '
        const tail = ' Nothing was written. Move or clear those cells, or load the query to another sheet or cell.'
        let lists = null
        try { lists = ws.ListObjects } catch (e) { lists = null }
        if (lists) eachItem(lists, lo => {
            let r = null
            try { r = rectOfRange(lo.Range) } catch (e) { r = null }
            if (!r || !rectsTouch(r, rect) || isOwnTable(lo, r, lastOutput, own)) return
            throw new Error(where + 'it would cover the table "' + lo.Name + '" (' + rangeAddr(r.c1, r.r1, r.c2, r.r2) + ').' + tail)
        })
        // only cells inside the used part of the sheet can have something in them
        const used = rectOfRange(ws.UsedRange)
        rectMinus(rect, own).forEach(part => {
            if (used) {
                if (!rectsTouch(part, used)) return
                part = { c1: Math.max(part.c1, used.c1), r1: Math.max(part.r1, used.r1), c2: Math.min(part.c2, used.c2), r2: Math.min(part.r2, used.r2) }
            }
            let vals
            try { vals = to2D(ws.Range(rangeAddr(part.c1, part.r1, part.c2, part.r2)).Value2, part.r2 - part.r1 + 1, part.c2 - part.c1 + 1) } catch (e) { return }
            for (let r = 0; r < vals.length; r++) {
                const row = vals[r] || []
                for (let c = 0; c < row.length; c++) {
                    if (E.isBlank(row[c])) continue
                    const txt = String(row[c])
                    throw new Error(where + 'cell ' + E.colLetter(part.c1 + c) + (part.r1 + r) + ' already has something in it ("' +
                        (txt.length > 30 ? txt.slice(0, 28) + '…' : txt) + '").' + tail)
                }
            }
        })
    }

    // The same check as writeOutput does, without writing (the runner calls it before it removes an old result).
    function checkOutput(wb, table, live, output, lastOutput, opts) {
        const ws = findSheet(wb, cleanSheetName(output && output.sheet))
        if (ws && !isInternalSheet(ws.Name)) checkTarget(ws, table, live || [], parseCell(output && output.cell), lastOutput, !!opts && opts.style === 'table')
    }

    /*
     * Where the last output is now. The user may have renamed the output sheet: a table or PivotTable we made
     * is then found by its name on another sheet. Returns lastOutput, or a copy with the new sheet (and address).
     */
    function locateOutput(wb, lastOutput) {
        if (!lastOutput) return lastOutput
        const isPivot = lastOutput.kind === 'pivot'
        const name = isPivot ? lastOutput.pivot : lastOutput.table
        if (!name) return lastOutput
        const here = findSheet(wb, lastOutput.sheet)
        const has = ws => (isPivot ? findPivot(ws, name) : findListObject(ws, name))
        if (here && has(here)) return lastOutput
        let found = null
        eachItem(wb.Worksheets, ws => { if (!isInternalSheet(ws.Name) && has(ws)) { found = ws; return false } })
        if (!found) return lastOutput
        const moved = JSON.parse(JSON.stringify(lastOutput))
        moved.sheet = String(found.Name)
        if (!isPivot) {
            const r = rectOfRange(has(found).Range)
            if (r) moved.address = rangeAddr(r.c1, r.r1, r.c2, r.r2)
        }
        return moved
    }

    // The sheet a range / table / named range source sits on ('' when it cannot be found, or for files and queries).
    function sourceSheetName(wb, spec) {
        if (!spec || (spec.type !== 'range' && spec.type !== 'table' && spec.type !== 'name')) return ''
        try { return String(sourceRange(wb, spec).Worksheet.Name) } catch (e) { return '' }
    }

    function activateSheet(wb, name) {
        const ws = findSheet(wb, name)
        if (ws) try { ws.Activate() } catch (e) { /* ignore */ }
    }

    // ---------- tables (ListObjects) and PivotTables ----------

    // Some WPS collections are methods in one version and properties in another.
    function coll(obj, name) {
        const v = obj[name]
        return typeof v === 'function' ? v.call(obj) : v
    }

    function eachItem(c, fn) {
        const n = count(c)
        for (let i = 1; i <= n; i++) { let x = null; try { x = c.Item(i) } catch (e) { x = null } if (x && fn(x) === false) return }
    }

    function safeObjName(s, prefix) {
        let n = String(s || '').replace(/[^A-Za-z0-9_\u00C0-\uFFFF]/g, '_')
        return (prefix + n).slice(0, 200)
    }

    function allTableNames(wb) {
        const out = []
        eachItem(wb.Worksheets, ws => { try { eachItem(ws.ListObjects, lo => { out.push(String(lo.Name).toLowerCase()) }) } catch (e) { /* ignore */ } })
        return out
    }

    function findListObject(ws, name) {
        let found = null
        try { eachItem(ws.ListObjects, lo => { if (String(lo.Name).toLowerCase() === String(name).toLowerCase()) { found = lo; return false } }) } catch (e) { /* ignore */ }
        return found
    }

    // Turn an old output table back into plain cells, so it can be cleared and written again.
    function unlistTable(ws, name) {
        const lo = findListObject(ws, name)
        if (lo) try { lo.Unlist() } catch (e) { try { lo.Delete() } catch (e2) { /* ignore */ } }
    }

    // Unlist our own last output table. When the user renamed it, it is found by its top-left cell: its name is returned.
    function unlistOwn(ws, lastOutput) {
        if (findListObject(ws, lastOutput.table)) { unlistTable(ws, lastOutput.table); return null }
        const own = rectOfAddr(lastOutput.address)
        let mine = null
        try { eachItem(ws.ListObjects, lo => { if (isOwnTable(lo, rectOfRange(lo.Range), lastOutput, own)) { mine = lo; return false } }) } catch (e) { mine = null }
        if (!mine) return null
        const name = String(mine.Name)
        try { mine.Unlist() } catch (e) { try { mine.Delete() } catch (e2) { /* ignore */ } }
        return name
    }

    function makeTable(wb, ws, address, wanted) {
        const used = allTableNames(wb)
        let name = wanted, k = 2
        while (used.indexOf(name.toLowerCase()) >= 0) name = wanted + '_' + (k++)
        const lo = ws.ListObjects.Add(1 /* xlSrcRange */, ws.Range(address), undefined, 1 /* xlYes: has headers */)
        try { lo.Name = name } catch (e) { name = String(lo.Name) }
        try { lo.TableStyle = 'TableStyleMedium2' } catch (e) { /* ignore */ }
        return String(lo.Name)
    }

    function findPivot(ws, name) {
        if (!ws) return null
        let found = null
        try { eachItem(coll(ws, 'PivotTables'), pt => { if (String(pt.Name).toLowerCase() === String(name).toLowerCase()) { found = pt; return false } }) } catch (e) { /* ignore */ }
        return found
    }

    function r1c1(sheetName, address) {
        const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(address)
        const ref = m ? 'R' + m[2] + 'C' + E.colNumber(m[1]) + ':R' + m[4] + 'C' + E.colNumber(m[3]) : address
        return "'" + String(sheetName).replace(/'/g, "''") + "'!" + ref
    }

    function newPivotCache(wb, ds, address) {
        const caches = coll(wb, 'PivotCaches')
        try { return caches.Create(1 /* xlDatabase */, ds.Range(address)) } catch (e) {
            return caches.Create(1, r1c1(ds.Name, address))
        }
    }

    /*
     * Load as a PivotTable: the result goes to a hidden data sheet, and a PivotTable on the
     * output sheet reads it. On refresh the same PivotTable is pointed at the new data,
     * so the fields you arranged stay as they are.
     */
    function writePivot(wb, table, live, output, lastOutput, opts) {
        if (!table.rows.length) throw new Error('A PivotTable needs at least one row of data. The query result is empty.')
        const prev = lastOutput && lastOutput.kind === 'pivot' ? lastOutput : null
        const dataName = (prev && prev.dataSheet) || uniqueDataSheet(wb, opts.queryName)
        let ds = findSheet(wb, dataName)
        if (!ds) ds = addSheet(wb, dataName, true)
        const d = writeOutput(wb, table, live, { sheet: dataName, cell: 'A1' },
            prev && prev.dataAddress ? { sheet: dataName, address: prev.dataAddress } : null)
        return withScreenOff(() => {
            const sheetName = cleanSheetName(output && output.sheet)
            const start = parseCell(output && output.cell)
            let ws = findSheet(wb, sheetName)
            if (!ws) ws = addSheet(wb, sheetName, false)
            const cellAddr = E.colLetter(start.col) + start.row
            let pt = prev ? findPivot(ws, prev.pivot) : null
            let name
            if (pt) {
                let ok = false
                try { pt.ChangePivotCache(newPivotCache(wb, ds, d.address)); ok = true } catch (e) { ok = false }
                if (!ok) try { pt.SourceData = r1c1(dataName, d.address); ok = true } catch (e) { ok = false }
                try { pt.RefreshTable() } catch (e) { /* ignore */ }
                if (!ok) throw new Error('Could not update the PivotTable. Delete it and load again.')
                name = String(pt.Name)
            } else {
                name = opts.pivotName || 'PQ_Pivot'
                const pc = newPivotCache(wb, ds, d.address)
                pt = pc.CreatePivotTable(ws.Range(cellAddr), name)
                try { name = String(pt.Name) } catch (e) { /* ignore */ }
            }
            const formats = pivotFormats(table, live)
            const dressed = dressPivot(pt, opts.layout, formats, opts.style)
            return { sheet: String(ws.Name), address: cellAddr, kind: 'pivot', pivot: name, dataSheet: dataName, dataAddress: d.address, formats: formats,
                sig: dressed.sig, notes: dressed.notes }
        })
    }

    // ---------- PivotTable layout (whole table + each row field) ----------
    // layout = { form, repeat, subtotals, grand, blank, fields: { "<column>": { form, repeat, subtotal } } }
    // Every setting can be 'keep' (or missing): then the add-in leaves what you set in WPS alone.
    const ROW_AXIS = { compact: 0, tabular: 1, outline: 2 }
    let layoutBusy = false

    // What WPS refused while the layout / style was applied (short texts, shown after Load and in the panel).
    let pivotNotes = []
    function note(what) { if (pivotNotes.indexOf(what) < 0 && pivotNotes.length < 12) pivotNotes.push(what) }

    // Set a property only when it is different. what (optional) = a name for the note when WPS refuses it.
    function setIf(obj, prop, val, what) {
        let cur
        try { cur = obj[prop] } catch (e) { cur = undefined }
        if (cur === val) return false
        try { obj[prop] = val; return true } catch (e) { if (what) note(what); return false }
    }

    function setSubtotals(pf, on, what) {
        const arr = []
        for (let i = 0; i < 12; i++) arr.push(i === 0 ? !!on : false)
        try { pf.Subtotals = arr; return } catch (e) { /* try the next way */ }
        try { pf.Subtotals(1, !!on); return } catch (e) { /* try the next way */ }
        try { pf.SetSubtotals(1, !!on) } catch (e) { if (what) note(what) }
    }

    function setFieldForm(pf, form, what) {
        if (form === 'compact') { setIf(pf, 'LayoutForm', 1, what); setIf(pf, 'LayoutCompactRow', true, what) }
        else if (form === 'outline') { setIf(pf, 'LayoutForm', 1, what); setIf(pf, 'LayoutCompactRow', false, what) }
        else if (form === 'tabular') { setIf(pf, 'LayoutCompactRow', false); setIf(pf, 'LayoutForm', 0, what) }
    }

    // A short text that changes when the PivotTable changes shape (fields dragged, items folded, new size).
    // The add-in compares it to know when the layout and the style must be put on again.
    function pivotSig(pt) {
        const parts = []
        try { parts.push(getAddress(pt.TableRange1)) } catch (e) { parts.push('?') }
        ;['RowFields', 'ColumnFields', 'DataFields', 'PageFields'].forEach(k => {
            const names = []
            try { eachItem(coll(pt, k), pf => { let nm = ''; try { nm = String(pf.Name) } catch (e) { nm = '' } names.push(nm) }) } catch (e) { /* this kind is not there */ }
            parts.push(names.join(','))
        })
        return parts.join('|')
    }

    // Put the number formats, the layout and the style on a PivotTable. Gives { sig, notes }.
    function dressPivot(pt, layout, formats, style) {
        pivotNotes = []
        if (!pt) return { sig: '', notes: [] }
        try { if (formats) applyPivotFormats(pt, formats) } catch (e) { note('number formats') }
        try { if (layout) applyPivotLayout(pt, layout) } catch (e) { note('layout') }
        try { if (style) applyPivotStyle(pt, style) } catch (e) { note('style') }
        return { sig: pivotSig(pt), notes: pivotNotes.slice() }
    }

    const isSet = v => v && v !== 'keep'

    function applyPivotLayout(pt, layout) {
        if (!pt || !layout || layoutBusy) return 0
        layoutBusy = true
        let n = 0
        try {
            try { pt.ManualUpdate = true } catch (e) { /* ignore */ }
            if (isSet(layout.form) && ROW_AXIS[layout.form] !== undefined) { try { pt.RowAxisLayout(ROW_AXIS[layout.form]); n++ } catch (e) { note('Report layout') } }
            if (isSet(layout.repeat)) { try { pt.RepeatAllLabels(layout.repeat === 'yes' ? 2 : 1); n++ } catch (e) { note('Item labels') } }
            if (isSet(layout.grand)) {
                if (setIf(pt, 'RowGrand', layout.grand === 'both' || layout.grand === 'rows', 'Grand totals')) n++
                if (setIf(pt, 'ColumnGrand', layout.grand === 'both' || layout.grand === 'cols', 'Grand totals')) n++
            }
            const fields = layout.fields || {}
            const byName = {}
            Object.keys(fields).forEach(k => { byName[normField(k)] = fields[k] })
            let rows = null
            try { rows = coll(pt, 'RowFields') } catch (e) { rows = null }
            if (rows) eachItem(rows, pf => {
                let nm = ''
                try { nm = pf.SourceName || pf.Name } catch (e) { nm = '' }
                const f = byName[normField(nm)] || {}
                const form = isSet(f.form) ? f.form : layout.form
                const repeat = isSet(f.repeat) ? f.repeat : layout.repeat
                const sub = isSet(f.subtotal) ? f.subtotal : layout.subtotals
                if (isSet(form)) { setFieldForm(pf, form, 'Layout of "' + nm + '"'); n++ }
                if (isSet(repeat)) { if (setIf(pf, 'RepeatLabels', repeat === 'yes', 'Item labels of "' + nm + '"')) n++ }
                if (isSet(sub)) { setSubtotals(pf, sub === 'on', 'Subtotal of "' + nm + '"'); n++ }
                if (isSet(layout.blank)) setIf(pf, 'LayoutBlankLine', layout.blank === 'yes', 'Blank rows')
            })
        } finally {
            try { pt.ManualUpdate = false } catch (e) { /* ignore */ }
            layoutBusy = false
        }
        return n
    }

    // ---------- PivotTable style (your own look instead of a WPS template) ----------
    // style = { base: 'keep'|'none', font, size, border: 'keep'|'none'|'thin'|'outside', wrap: 'keep'|'yes'|'no',
    //           widths: 'keep'|'auto', labelWidth,
    //           header, levels: [l1, l2, l3], items, band, subtotal, grand, values }
    // a part = { fill: '#rrggbb', color: '#rrggbb', bold, italic, underline } (missing = leave it)
    function hexToBgr(hex) {
        const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || '').trim())
        if (!m) return null
        const n = parseInt(m[1], 16)
        return ((n >> 16) & 255) + ((n >> 8) & 255) * 256 + (n & 255) * 65536
    }

    function fmtPart(rng, p) {
        if (!rng || !p) return 0
        let n = 0
        const fill = hexToBgr(p.fill), col = hexToBgr(p.color)
        if (fill !== null) { try { rng.Interior.Color = fill; n++ } catch (e) { /* ignore */ } }
        if (col !== null) { try { rng.Font.Color = col; n++ } catch (e) { /* ignore */ } }
        if (p.bold) { try { rng.Font.Bold = true; n++ } catch (e) { /* ignore */ } }
        if (p.italic) { try { rng.Font.Italic = true; n++ } catch (e) { /* ignore */ } }
        if (p.underline) { try { rng.Font.Underline = 2; n++ } catch (e) { /* ignore */ } }
        return n
    }

    function setBorders(rng, mode) {
        if (!rng || !mode || mode === 'keep') return
        // 7..12 = left, top, bottom, right, inside vertical, inside horizontal
        const all = [7, 8, 9, 10, 11, 12]
        all.forEach(i => {
            let b = null
            try { b = rng.Borders.Item(i) } catch (e) { try { b = rng.Borders(i) } catch (e2) { b = null } }
            if (!b) return
            const on = mode === 'thin' || (mode === 'outside' && i <= 10)
            try { b.LineStyle = on ? 1 : -4142 } catch (e) { /* ignore */ }
            if (on) try { b.Weight = 2 } catch (e) { /* ignore */ }
        })
    }

    const pick = (p, k) => p && p[k] !== undefined && p[k] !== '' && p[k] !== false

    function hasStyle(st) {
        if (!st) return false
        if (isSet(st.base) || isSet(st.border) || isSet(st.wrap) || isSet(st.widths) || st.font || st.size || st.labelWidth) return true
        const parts = [st.header, st.items, st.band, st.subtotal, st.grand, st.values].concat(st.levels || [])
        return parts.some(p => p && Object.keys(p).some(k => pick(p, k)))
    }

    // Zero shown as "-": add a zero section to a number format.
    function zeroDashFormat(f) {
        f = String(f || 'General')
        if (/^general$/i.test(f)) f = '#,##0.##'
        const parts = f.split(';')
        if (parts.length >= 3) return f
        const pos = parts[0], neg = parts[1] || '-' + pos
        return pos + ';' + neg + ';"-"'
    }

    function applyPivotStyle(pt, st, formats) {
        if (!pt || !hasStyle(st)) return 0
        let tr = null
        try { tr = pt.TableRange1 } catch (e) { tr = null }
        if (!tr) return 0
        const ws = tr.Worksheet
        const r1 = tr.Row, c1 = tr.Column
        const r2 = r1 + tr.Rows.Count - 1, c2 = c1 + tr.Columns.Count - 1
        let db = null
        try { db = pt.DataBodyRange } catch (e) { db = null }
        const dTop = db ? db.Row : Math.min(r1 + 1, r2)
        const dLeft = db ? db.Column : Math.min(c1 + 1, c2)
        const R = (ra, ca, rb, cb) => ws.Range(rangeAddr(ca, ra, cb, rb))
        const whole = R(r1, c1, r2, c2)
        let n = 0
        if (st.base === 'none') {
            try { pt.TableStyle2 = '' } catch (e) { /* ignore */ }
            try { whole.Interior.ColorIndex = -4142 } catch (e) { /* ignore */ }
            try { whole.Font.ColorIndex = -4105 } catch (e) { /* ignore */ }
            try { whole.Font.Bold = false; whole.Font.Italic = false; whole.Font.Underline = -4142 } catch (e) { /* ignore */ }
        }
        if (st.font) { try { whole.Font.Name = String(st.font); n++ } catch (e) { /* ignore */ } }
        const sz = parseFloat(st.size)
        if (sz > 0) { try { whole.Font.Size = sz; n++ } catch (e) { /* ignore */ } }
        if (isSet(st.wrap)) { try { whole.WrapText = st.wrap === 'yes'; whole.VerticalAlignment = -4160; n++ } catch (e) { /* ignore */ } }
        if (isSet(st.border)) { setBorders(whole, st.border); n++ }

        // sort the body rows: grand total, subtotal or an item row (by the label text)
        const kinds = []
        if (dTop <= r2) {
            let labels = []
            try { labels = readValues(R(dTop, c1, r2, Math.max(c1, dLeft - 1))) } catch (e) { labels = [] }
            labels.forEach((row, i) => {
                const txt = row.map(v => (v === null || v === undefined ? '' : String(v))).join(' ').trim()
                kinds.push(/grand total/i.test(txt) ? 'grand' : (/\stotal$/i.test(txt) || /^total\b/i.test(txt) ? 'sub' : 'item'))
                void i
            })
        }
        // bands on item rows (whole row)
        if (pick(st.items, 'fill') || pick(st.band, 'fill') || pick(st.items, 'color')) {
            let k = 0
            kinds.forEach((kind, i) => {
                if (kind !== 'item') return
                n += fmtPart(R(dTop + i, c1, dTop + i, c2), (k++ % 2 === 1 && pick(st.band, 'fill')) ? Object.assign({}, st.items, st.band) : st.items)
            })
        }
        // label levels: the cells of each row field
        let rf = null
        try { rf = coll(pt, 'RowFields') } catch (e) { rf = null }
        const lv = st.levels || []
        if (rf) {
            let i = 0
            eachItem(rf, pf => {
                const p = lv[Math.min(i, lv.length - 1)]
                i++
                if (!p) return
                let dr = null
                try { dr = pf.DataRange } catch (e) { dr = null }
                n += fmtPart(dr, p)
            })
        }
        // value cells
        if (db && st.values) n += fmtPart(db, { color: st.values.color, bold: st.values.bold, fill: st.values.fill })
        if (st.values && st.values.zeroDash) {
            let df = null
            try { df = coll(pt, 'DataFields') } catch (e) { df = null }
            if (df) eachItem(df, f => {
                let cur = ''
                try { cur = String(f.NumberFormat || '') } catch (e) { cur = '' }
                const nf = zeroDashFormat(cur)
                if (nf !== cur) try { f.NumberFormat = nf; n++ } catch (e) { /* ignore */ }
            })
        }
        // subtotal and grand total rows
        kinds.forEach((kind, i) => {
            if (kind === 'sub') n += fmtPart(R(dTop + i, c1, dTop + i, c2), st.subtotal)
            if (kind === 'grand') n += fmtPart(R(dTop + i, c1, dTop + i, c2), st.grand)
        })
        // header rows (above the data)
        if (dTop > r1) n += fmtPart(R(r1, c1, dTop - 1, c2), st.header)
        // column widths
        if (st.widths === 'auto') { try { whole.Columns.AutoFit(); n++ } catch (e) { /* ignore */ } }
        const lw = parseFloat(st.labelWidth)
        if (lw > 0 && dLeft > c1) { try { R(r1, c1, r2, dLeft - 1).ColumnWidth = lw; n++ } catch (e) { /* ignore */ } }
        void formats
        return n
    }

    // Number format of each result column (only the ones that have one), for the PivotTable value fields.
    function pivotFormats(table, live) {
        const out = {}
        table.columns.forEach((c, j) => { const f = table.formats[j]; if (f && !/^general$/i.test(f)) out[String(c)] = f })
        ;(live || []).forEach(s => { if (s.format && !/^general$/i.test(s.format)) out[String(s.name).trim()] = s.format })
        return out
    }

    const normField = s => String(s === undefined || s === null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase()

    // A PivotTable does not take the number format of its source cells: give each value field
    // (Sum of Qty, Sum of Amount ...) the format of its column. A format the user set is kept.
    function applyPivotFormats(pt, formats) {
        if (!pt || !formats) return 0
        const byName = {}
        Object.keys(formats).forEach(k => { byName[normField(k)] = formats[k] })
        let n = 0
        let fields = null
        try { fields = coll(pt, 'DataFields') } catch (e) { fields = null }
        if (!fields) return 0
        eachItem(fields, df => {
            let src = ''
            try { src = df.SourceName } catch (e) { src = '' }
            if (!src) { try { src = String(df.Name).replace(/^(sum|count|average|max|min|product)\s+of\s+/i, '') } catch (e) { src = '' } }
            const f = byName[normField(src)]
            if (!f) return
            let cur = ''
            try { cur = String(df.NumberFormat || '') } catch (e) { cur = '' }
            if (cur && !/^general$/i.test(cur) && cur !== f) return // the user changed it: keep theirs
            if (cur === f) return
            try { df.NumberFormat = f; n++ } catch (e) { /* ignore */ }
        })
        return n
    }

    function uniqueDataSheet(wb, queryName) {
        const base = ('_PQLite_D_' + String(queryName || 'Query').replace(/[\[\]:*?\/\\']/g, '_')).slice(0, 28)
        let name = base, k = 2
        while (findSheet(wb, name)) name = base.slice(0, 26) + '_' + (k++)
        return name
    }

    function deleteSheet(wb, name) {
        const ws = findSheet(wb, name)
        if (!ws) return
        const a = app()
        let alerts
        try { alerts = a.DisplayAlerts; a.DisplayAlerts = false } catch (e) { /* ignore */ }
        try { ws.Visible = -1 } catch (e) { /* ignore */ }
        try { ws.Delete() } catch (e) { /* ignore */ }
        try { a.DisplayAlerts = alerts === undefined ? true : alerts } catch (e) { /* ignore */ }
    }

    // Remove what a query wrote last time (range, table or PivotTable + its data sheet).
    function clearOutput(wb, lastOutput) {
        if (!lastOutput) return
        const ws = findSheet(wb, lastOutput.sheet)
        if (lastOutput.kind === 'pivot') {
            const pt = findPivot(ws, lastOutput.pivot)
            if (pt) try { pt.TableRange2.Clear() } catch (e) { /* ignore */ }
            if (lastOutput.dataSheet) deleteSheet(wb, lastOutput.dataSheet)
            return
        }
        if (!ws || !lastOutput.address) return
        if (lastOutput.table) unlistOwn(ws, lastOutput)
        if (lastOutput.kind === 'report') try { ws.Range(lastOutput.address).UnMerge() } catch (e) { /* no merged cells, or not supported */ }
        try { ws.Range(lastOutput.address).Clear() } catch (e) { /* ignore */ }
    }

    // ---------- Report: our own pivot, written as normal formatted cells ----------

    function reportLib() { return PQ.report || require('./report.js') }

    // "B2:N9" or "B2" -> { c1, r1, c2, r2 } (null when it is not a plain block)
    function parseBlock(address) {
        const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(address || '').trim())
        if (!m) return null
        const a = { c1: E.colNumber(m[1]), r1: parseInt(m[2], 10) }
        a.c2 = m[3] ? E.colNumber(m[3]) : a.c1
        a.r2 = m[4] ? parseInt(m[4], 10) : a.r1
        return a
    }

    // The cells this query filled last time on this sheet (null when it wrote to another sheet, or nothing).
    function reportOldArea(ws, lastOutput) {
        if (!lastOutput || String(lastOutput.sheet).toLowerCase() !== String(ws.Name).toLowerCase()) return null
        if (lastOutput.kind === 'pivot') {
            let a = ''
            try { const pt = findPivot(ws, lastOutput.pivot); if (pt) a = getAddress(pt.TableRange2) } catch (e) { a = '' }
            return parseBlock(a) || parseBlock(lastOutput.address)
        }
        return parseBlock(lastOutput.address)
    }

    // The report never writes over the user's cells: every cell of the new block (outside the old output) must be empty.
    function reportAreaFree(ws, block, old, address) {
        let data
        try { data = readValues(ws.Range(address)) } catch (e) { return }
        for (let r = 0; r < data.length; r++) {
            const row = data[r] || []
            for (let c = 0; c < row.length; c++) {
                const v = row[c]
                if (v === null || v === undefined || v === '') continue
                const rr = block.r1 + r, cc = block.c1 + c
                if (old && rr >= old.r1 && rr <= old.r2 && cc >= old.c1 && cc <= old.c2) continue
                let txt = String(v).replace(/\s+/g, ' ')
                if (txt.length > 24) txt = txt.slice(0, 24) + '…'
                const e = new Error('Report: cell ' + E.colLetter(cc) + rr + ' on sheet "' + ws.Name + '" is not empty ("' + txt + '"). The report needs ' + address +
                    '. Nothing was written. Move or delete your cells there, or pick another sheet or cell in Load….')
                e.code = 'notfree'
                throw e
            }
        }
    }

    /*
     * Load as a Report: the grouped summary made by PQ.report.buildReport goes to the sheet as normal cells
     * with number formats and the style (q.pivotStyle, by row kind). It is rebuilt on every refresh.
     * Returns { sheet, address, kind: 'report' }.
     */
    // The look of a BQ page: font, column widths, wrapped descriptions, bold / underlined titles, lines between the columns,
    // the header on every printed page, one page wide.
    function bqDress(ws, rep, R, whole, c1, c2, r1, userStyle) {
        const BQP = PQ.bqpage || require('./bqpage.js')
        const lk = BQP.look(rep)
        const b = rep.bq, lastR = rep.rows - 1, lastC = rep.cols - 1
        const font = userStyle && userStyle.font ? String(userStyle.font) : 'Arial'
        const size = userStyle && parseFloat(userStyle.size) > 0 ? parseFloat(userStyle.size) : 9
        try { whole.Font.Name = font } catch (e) { /* ignore */ }
        try { whole.Font.Size = size } catch (e) { /* ignore */ }
        try { whole.VerticalAlignment = -4160 } catch (e) { /* ignore */ }          // top
        lk.widths.forEach((w, c) => { try { R(0, c, lastR, c).ColumnWidth = w } catch (e) { /* ignore */ } })
        if (lastR >= rep.headRows) { try { R(rep.headRows, lk.wrapCol, lastR, lk.wrapCol).WrapText = true } catch (e) { /* ignore */ } }
        try { R(b.headTop, 0, rep.headRows - 1, lastC).WrapText = true; R(b.headTop, 0, rep.headRows - 1, lastC).VerticalAlignment = -4108 } catch (e) { /* ignore */ }
        const H = { left: -4131, center: -4108, right: -4152 }
        lk.boxes.forEach(x => {
            const rng = R(x.r1, x.c1, x.r2, x.c2)
            if (x.part) fmtPart(rng, x.part)
            if (x.align) try { rng.HorizontalAlignment = H[x.align] } catch (e) { /* ignore */ }
        })
        lk.merges.forEach(m => { try { R(m.r1, m.c1, m.r2, m.c2).Merge() } catch (e) { /* ignore */ } })
        const line = (rng, i, on) => {
            let bd = null
            try { bd = rng.Borders.Item(i) } catch (e) { try { bd = rng.Borders(i) } catch (e2) { bd = null } }
            if (!bd) return
            try { bd.LineStyle = on ? 1 : -4142 } catch (e) { /* ignore */ }
            if (on) try { bd.Weight = 2 } catch (e) { /* ignore */ }
        }
        lk.borders.forEach(x => {
            const rng = R(x.r1, x.c1, x.r2, x.c2)
            if (x.kind === 'grid') setBorders(rng, 'thin')
            else if (x.kind === 'cols') { [7, 8, 9, 10, 11].forEach(i => line(rng, i, true)); line(rng, 12, false) }
            else if (x.kind === 'topbottom') { line(rng, 8, true); line(rng, 9, true) }
        })
        try { whole.EntireRow.AutoFit() } catch (e) { /* ignore */ }
        // printing: the header on every page, one page wide
        try {
            const ps = ws.PageSetup
            try { ps.PrintTitleRows = '$' + (r1 + b.headTop) + ':$' + (r1 + rep.headRows - 1) } catch (e) { /* ignore */ }
            try { ps.PrintArea = '$' + E.colLetter(c1) + '$' + r1 + ':$' + E.colLetter(c2) + '$' + (r1 + lastR) } catch (e) { /* ignore */ }
            try { ps.Zoom = false; ps.FitToPagesWide = 1; ps.FitToPagesTall = false } catch (e) { /* ignore */ }
        } catch (e) { /* no page setup here */ }
    }

    function writeReport(wb, query, table, lastOutput, output) {
        const RP = reportLib()
        if (!query || !query.report) throw new Error('Report: no report is set up for this query yet. Open the query (Edit), click Load… and choose the fields.')
        const style = RP.styleFor(query.pivotStyle)
        const rep = RP.buildReport(table, query.report, { style: style })
        output = output || query.output || {}
        const sheetName = cleanSheetName(output.sheet || query.name)
        const start = parseCell(output.cell)
        const c1 = start.col, r1 = start.row, c2 = c1 + rep.cols - 1, r2 = r1 + rep.rows - 1
        if (c2 > 16384 || r2 > 1048576) throw new Error('Report: the report (' + rep.rows + ' rows × ' + rep.cols + ' columns) does not fit on the sheet from cell ' + E.colLetter(c1) + r1 + '. Pick a cell nearer to A1.')
        const address = rangeAddr(c1, r1, c2, r2)
        const L = rep.labelCols, HR = rep.headRows
        return withScreenOff(() => {
            let ws = findSheet(wb, sheetName)
            const old = ws ? reportOldArea(ws, lastOutput) : null
            if (ws) reportAreaFree(ws, { c1: c1, r1: r1, c2: c2, r2: r2 }, old, address)
            clearOutput(wb, lastOutput)
            if (!ws) ws = addSheet(wb, sheetName, false)
            const R = (ra, ca, rb, cb) => ws.Range(rangeAddr(c1 + ca, r1 + ra, c1 + cb, r1 + rb))
            const whole = ws.Range(address)
            try { whole.UnMerge() } catch (e) { /* ignore */ }
            try { whole.Clear() } catch (e) { /* ignore */ }

            // folds (+/-) from an earlier Load go first (only when the report made them, so the user's own folds stay)
            if (lastOutput && lastOutput.folds && old) { try { ws.Range(rangeAddr(old.c1, old.r1, old.c2, old.r2)).EntireRow.ClearOutline() } catch (e) { /* ignore */ } }
            let folds = false
            // indent of a label cell (row r, label column c); the BQ page only has indents in the first column
            const indentAt = (r, c) => (rep.labelIndents ? (rep.labelIndents[r] ? rep.labelIndents[r][c] || 0 : 0) : (c === 0 ? rep.indents[r] || 0 : 0))
            // indent: the cell property when this WPS has it, else spaces in front of the label
            let useIndent = false
            if (rep.indents.some(k => k > 0) || (rep.labelIndents && rep.labelIndents.some(a => !!a))) {
                const probe = E.colLetter(c1) + r1
                try { ws.Range(probe).IndentLevel = 1; useIndent = ws.Range(probe).IndentLevel === 1; ws.Range(probe).IndentLevel = 0 } catch (e) { useIndent = false }
            }
            // number formats first (so text and dates go in right), body rows only
            if (rep.rows > HR) {
                rep.numFormats.forEach((f, c) => {
                    if (f) try { R(HR, c, rep.rows - 1, c).NumberFormat = f } catch (e) { /* ignore */ }
                })
            }
            // values, in blocks
            const safe = v => (typeof v === 'string' && E.isErrorValue(v) ? "'" + v : safeValue(v))
            for (let at = 0; at < rep.rows; at += WRITE_ROWS) {
                const part = []
                for (let r = at; r < Math.min(rep.rows, at + WRITE_ROWS); r++) {
                    const src = rep.cells[r], o = new Array(rep.cols)
                    for (let c = 0; c < rep.cols; c++) o[c] = safe(src[c])
                    if (!useIndent) {
                        for (let c = 0; c < L; c++) {
                            const k = indentAt(r, c)
                            if (k > 0 && typeof src[c] === 'string') o[c] = safe(new Array(k * 3 + 1).join(' ') + src[c])
                        }
                    }
                    part.push(o)
                }
                R(at, 0, at + part.length - 1, rep.cols - 1).Value2 = part
            }
            // totals as real formulas (the value stays when a formula cannot be set)
            rep.formulas.forEach(f => {
                try { R(f.r, f.c, f.r, f.c).Formula = RP.formulaText(f, r1, c1) } catch (e) { /* ignore */ }
            })

            if (rep.bq) { // the BQ page has its own look (like the printed bill)
                bqDress(ws, rep, R, whole, c1, c2, r1, query.pivotStyle)
                return { sheet: String(ws.Name), address: address, kind: 'report' }
            }
            // style
            if (style.font) { try { whole.Font.Name = String(style.font) } catch (e) { /* ignore */ } }
            const sz = parseFloat(style.size)
            if (sz > 0) { try { whole.Font.Size = sz } catch (e) { /* ignore */ } }
            RP.stylePlan(rep, style).forEach(b => { fmtPart(R(b.r1, b.c1, b.r2, b.c2), b.part) })
            if (style.border === 'thin' || style.border === 'outside') setBorders(whole, style.border)
            if (rep.cols > L) { try { R(0, L, HR - 1, rep.cols - 1).HorizontalAlignment = -4152 } catch (e) { /* ignore */ } } // value headers: right
            rep.headSpans.forEach(sp => { try { R(sp.r, sp.c, sp.r, sp.c + sp.span - 1).HorizontalAlignment = 7 } catch (e) { /* ignore */ } }) // centre across
            if (useIndent) {
                for (let c = 0; c < L; c++) {
                    let from = -1, lvl = 0
                    for (let r = 0; r <= rep.rows; r++) {
                        const k = r < rep.rows ? indentAt(r, c) : -1
                        if (k !== lvl) {
                            if (lvl > 0) try { R(from, c, r - 1, c).IndentLevel = lvl } catch (e) { /* ignore */ }
                            from = r; lvl = k
                        }
                    }
                }
            }
            // +/- buttons to fold the groups (the sheet's row outline)
            if (rep.groupRows && rep.groups && rep.groups.length) {
                try { ws.Outline.SummaryRow = rep.groups.some(g => g.above) ? 0 : 1 } catch (e) { /* ignore */ }
                rep.groups.forEach(g => { try { R(g.r1, 0, g.r2, 0).EntireRow.Group(); folds = true } catch (e) { /* ignore */ } })
            }
            if (style.wrap === 'yes') { try { whole.WrapText = true; whole.VerticalAlignment = -4160 } catch (e) { /* ignore */ } }

            // column widths: fit to the text, but a label column is never wider than the label width (then it wraps)
            const sameSpot = !!old && lastOutput.kind === 'report' && old.c1 === c1
            if (!(style.widths === 'keep' && sameSpot)) {
                try { ws.Range(E.colLetter(c1) + ':' + E.colLetter(c2)).Columns.AutoFit() } catch (e) { /* ignore */ }
                const cap = parseFloat(style.labelWidth) > 0 ? parseFloat(style.labelWidth) : 60
                for (let c = 0; c < L; c++) {
                    let w = 0
                    try { w = Number(R(0, c, 0, c).ColumnWidth) } catch (e) { w = 0 }
                    if (w > cap) {
                        try { R(0, c, rep.rows - 1, c).ColumnWidth = cap } catch (e) { /* ignore */ }
                        if (style.wrap !== 'no') try { R(0, c, rep.rows - 1, c).WrapText = true; whole.VerticalAlignment = -4160 } catch (e) { /* ignore */ }
                    }
                }
                try { whole.EntireRow.AutoFit() } catch (e) { /* ignore */ }
            }
            const done = { sheet: String(ws.Name), address: address, kind: 'report' }
            if (folds) done.folds = true
            return done
        })
    }

    // ---------- saving queries inside the workbook ----------

    function loadQueries(wb) {
        const ws = findSheet(wb, STORE_SHEET)
        if (!ws) return []
        let data
        try { data = readValues(ws.UsedRange) } catch (e) { return [] }
        const out = []
        for (let r = 1; r < data.length; r++) {
            const row = data[r]
            if (!row || E.isBlank(row[0])) continue
            let json = ''
            for (let c = 2; c < row.length; c++) {
                if (typeof row[c] === 'string' && row[c][0] === '~') json += row[c].slice(1)
            }
            try {
                const q = JSON.parse(json)
                if (q && q.name) out.push(q)
            } catch (e) { /* skip broken row */ }
        }
        return out
    }

    function saveQueries(wb, list) {
        withScreenOff(() => {
            let ws = findSheet(wb, STORE_SHEET)
            if (!ws) ws = addSheet(wb, STORE_SHEET, true)
            try { ws.Cells.Clear() } catch (e) { /* ignore */ }
            const rows = [['Power Query Lite storage. Do not edit.', 'saved', 'data']]
            list.forEach(q => {
                const json = JSON.stringify(q)
                const row = [q.name, new Date().toISOString()]
                for (let i = 0; i < json.length; i += CHUNK) row.push('~' + json.slice(i, i + CHUNK))
                if (row.length === 2) row.push('~')
                rows.push(row)
            })
            let width = 3
            rows.forEach(r => { if (r.length > width) width = r.length })
            rows.forEach(r => { while (r.length < width) r.push('') })
            const addr = rangeAddr(1, 1, width, rows.length)
            try { ws.Range(addr).NumberFormat = '@' } catch (e) { /* ignore */ }
            ws.Range(addr).Value2 = rows
        })
    }

    PQ.io = {
        STORE_SHEET, SCRATCH_SHEET, app, workbook, findSheet, listSheets, listTables, listNames,
        selectionInfo, readSource, readValues, evalFormula, writeOutput, writePivot, applyPivotFormats, applyPivotLayout, applyPivotStyle, dressPivot, pivotSig, hasPivotStyle: hasStyle, clearOutput, activateSheet, safeObjName, findPivot, findListObject,
        loadQueries, saveQueries, cleanSheetName, parseCell, safeValue, isInternalSheet,
        pickFile, readTextFile, listFileItems, setFileCache, withBook, baseName, isCsvPath,
        checkOutput, locateOutput, sourceSheetName, formulaNeeds
    }
    PQ.io.writeReport = writeReport
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.io
})(typeof window !== 'undefined' ? window : globalThis)
