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
        return to2D(rng.Value2, rows, cols)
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

    // Read a sheet range / table / named range into a table (first row = headers).
    function readSource(wb, spec) {
        const rng = sourceRange(wb, spec)
        const all = readValues(rng)
        const skip = E.leadingBlankRows(all)   // empty rows above the header
        const data = all.slice(skip)
        if (!data.length) return E.emptyTable()
        // number formats of the first data row, so dates and money look right in the output
        const formats = []
        try {
            if (data.length > 1) {
                const ws = rng.Worksheet
                const r = rng.Row + skip + 1, c0 = rng.Column
                for (let j = 0; j < data[0].length; j++) {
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
        return v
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
                    writeBlock(ws, 1, 2, table.rows, width)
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
    function writeOutput(wb, table, live, output, lastOutput) {
        live = live || []
        const sheetName = cleanSheetName(output && output.sheet)
        const start = parseCell(output && output.cell)
        return withScreenOff(() => {
            let ws = findSheet(wb, sheetName)
            if (!ws) ws = addSheet(wb, sheetName, false)
            if (lastOutput && lastOutput.address && String(lastOutput.sheet).toLowerCase() === String(ws.Name).toLowerCase()) {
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

            // header style
            try {
                const head = ws.Range(rangeAddr(c1, r1, cEnd, r1))
                head.Font.Bold = true
                head.Interior.Color = HEADER_COLOR
            } catch (e) { /* ignore */ }
            try { ws.Range(E.colLetter(c1) + ':' + E.colLetter(cEnd)).Columns.AutoFit() } catch (e) { /* ignore */ }
            return { sheet: String(ws.Name), address: rangeAddr(c1, r1, cEnd, rEnd) }
        })
    }

    function activateSheet(wb, name) {
        const ws = findSheet(wb, name)
        if (ws) try { ws.Activate() } catch (e) { /* ignore */ }
    }

    function clearOutput(wb, lastOutput) {
        if (!lastOutput || !lastOutput.address) return
        const ws = findSheet(wb, lastOutput.sheet)
        if (ws) try { ws.Range(lastOutput.address).Clear() } catch (e) { /* ignore */ }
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
        selectionInfo, readSource, readValues, evalFormula, writeOutput, clearOutput, activateSheet,
        loadQueries, saveQueries, cleanSheetName, parseCell, safeValue, isInternalSheet
    }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.io
})(typeof window !== 'undefined' ? window : globalThis)
