/*
 * A small fake of the WPS Spreadsheet object model, for tests only.
 * It copies the behaviour that matters: Value2 reads/writes, typed-in text
 * turning into numbers, ' prefix, relative formula fill, very hidden sheets.
 */
(function (root) {
    'use strict'
    function colNum(l) { let n = 0; for (const ch of l.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n }
    function colLet(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26) } return s }

    function parseAddr(a) {
        a = String(a).replace(/\$/g, '')
        const parts = a.split(':')
        const p = s => {
            const m = /^([A-Z]+)?(\d+)?$/i.exec(s)
            if (!m) throw new Error('bad address ' + a)
            return { c: m[1] ? colNum(m[1]) : null, r: m[2] ? +m[2] : null }
        }
        const x = p(parts[0]), y = parts[1] ? p(parts[1]) : x
        return { r1: x.r || 1, c1: x.c || 1, r2: y.r || 1048576, c2: y.c || 16384 }
    }

    // what typing a value into a cell does
    function typed(v) {
        if (typeof v !== 'string') return { v: v === undefined ? null : v }
        if (v === '') return { v: null }
        if (v[0] === "'") return { v: v.slice(1) }
        if (v[0] === '=') return { f: v }
        if (/^\s*[-+]?(\d+\.?\d*|\.\d+)\s*$/.test(v)) return { v: Number(v) }
        if (/^(true|false)$/i.test(v)) return { v: v.toLowerCase() === 'true' }
        return { v }
    }

    function shiftFormula(f, dr, dc) {
        return f.replace(/("(?:[^"]|"")*")|(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z])/g, (m, str, ca, c, ra, r) => {
            if (str) return str
            const nc = ca ? c : colLet(colNum(c) + dc)
            const nr = ra ? r : String(+r + dr)
            return ca + nc + ra + nr
        })
    }

    function Book(app, name) {
        this.app = app
        this.Name = name
        this.FullName = name
        this.Close = function () {
            const i = app.books.indexOf(this)
            if (i >= 0) app.books.splice(i, 1)
            if (app.ActiveWorkbook === this) app.ActiveWorkbook = app.books[0] || null
            app.closed = (app.closed || 0) + 1
        }
        this.Activate = function () { app.ActiveWorkbook = this }
        this.sheets = []
        const self = this
        this.Worksheets = {
            get Count() { return self.sheets.length },
            Item(i) {
                if (typeof i === 'number') { const s = self.sheets[i - 1]; if (!s) throw new Error('no sheet ' + i); return s }
                const s = self.sheets.find(x => x.Name.toLowerCase() === String(i).toLowerCase()); if (!s) throw new Error('no sheet ' + i); return s
            },
            Add(before, after) {
                let n = 1
                while (self.sheets.some(s => s.Name === 'Sheet' + n)) n++
                const ws = new Sheet(self, 'Sheet' + n)
                const idx = after ? self.sheets.indexOf(after) + 1 : self.sheets.length
                self.sheets.splice(idx, 0, ws)
                self.ActiveSheet = ws
                return ws
            }
        }
        this.names = []
        this.Names = {
            get Count() { return self.names.length },
            Item(i) {
                const n = typeof i === 'number' ? self.names[i - 1] : self.names.find(x => x.Name.toLowerCase() === String(i).toLowerCase())
                if (!n) throw new Error('no name ' + i)
                return n
            }
        }
        this.ActiveSheet = null
        this.PivotCaches = function () { return { Create(type, src) { if (type !== 1) throw new Error('fake: xlDatabase only'); return new PivotCache(src) } } }
    }
    Book.prototype.addSheet = function (name, data) {
        const ws = this.Worksheets.Add(null, this.sheets[this.sheets.length - 1])
        ws.Name = name
        if (data) ws.Range('A1:' + colLet(data[0].length) + data.length).Value2 = data
        return ws
    }
    Book.prototype.addName = function (name, sheet, addr) {
        const ws = this.Worksheets.Item(sheet)
        this.names.push({ Name: name, Visible: true, get RefersToRange() { return ws.Range(addr) } })
    }

    function Sheet(book, name) {
        this.book = book
        this.Name = name
        this.Visible = -1
        this.cells = new Map()
        this.tables = []
        const self = this
        this.Cells = { Clear() { self.cells.clear() } }
        this.ListObjects = {
            get Count() { return self.tables.length },
            Item(i) { return self.tables[i - 1] },
            Add(type, rng, link, hasHeaders) { // like Excel: a table over a range
                const addr = rng.Address()
                const lo = {
                    Name: 'Table' + (++book.app.tableSeq), TableStyle: '', hasHeaders: hasHeaders, addr: addr,
                    get Range() { return self.Range(addr) },
                    Unlist() { self.tables.splice(self.tables.indexOf(lo), 1) },
                    Delete() { self.Range(addr).Clear(); self.tables.splice(self.tables.indexOf(lo), 1) }
                }
                for (const t of self.tables) if (rangesOverlap(parseAddr(t.addr || 'A1'), parseAddr(addr))) throw new Error('A table cannot overlap another table')
                self.tables.push(lo)
                return lo
            }
        }
        this.pivots = []
        this.widths = {}
        this.borders = []
        this.outline = {}                  // row number -> fold level (Rows.Group)
        this.Outline = { SummaryRow: 1 }
        this.PivotTables = function () {
            return { get Count() { return self.pivots.length }, Item(i) { return typeof i === 'number' ? self.pivots[i - 1] : self.pivots.find(p => p.Name === i) } }
        }
    }
    function rangesOverlap(a, b) { return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2 }
    Sheet.prototype.Delete = function () {
        if (this.Visible === 2) throw new Error('cannot delete a very hidden sheet')
        this.book.sheets.splice(this.book.sheets.indexOf(this), 1)
    }

    // PivotCache / PivotTable: enough to check what the add-in asks for.
    // The fake PivotTable writes "PivotTable <name>" and the source size at its top-left cell.
    function PivotCache(src) {
        if (typeof src === 'string') throw new Error('fake: pass a Range')
        this.src = src
    }
    PivotCache.prototype.CreatePivotTable = function (dest, name) {
        const ws = dest.Worksheet
        if (ws.pivots.some(p => p.Name === name)) throw new Error('PivotTable name already used')
        const pt = new PivotTable(ws, dest.Address(), name, this)
        ws.pivots.push(pt)
        pt.RefreshTable()
        return pt
    }
    function PivotTable(ws, addr, name, cache) {
        this.ws = ws; this.addr = addr; this.Name = name; this.cache = cache; this.refreshes = 0
        this.dataFields = []
    }
    // a value field the user dragged in: { SourceName, Name, NumberFormat }
    PivotTable.prototype.addDataField = function (src, fn) { const f = { SourceName: src, Name: (fn || 'Sum') + ' of ' + src, NumberFormat: 'General' }; this.dataFields.push(f); return f }
    // row fields the user dragged in, with the Excel-like layout properties
    PivotTable.prototype.addRowField = function (src) {
        const f = { SourceName: src, Name: src, LayoutForm: 1, LayoutCompactRow: true, RepeatLabels: false, LayoutBlankLine: false, subtotals: true, sets: 0 }
        Object.defineProperty(f, 'Subtotals', { get() { return [f.subtotals] }, set(a) { f.subtotals = !!a[0] } })
        this.rowFields = this.rowFields || []
        this.rowFields.push(f)
        return f
    }
    Object.defineProperty(PivotTable.prototype, 'RowFields', {
        get() { const a = this.rowFields || []; return { get Count() { return a.length }, Item(i) { return a[i - 1] } } }
    })
    PivotTable.prototype.RowAxisLayout = function (k) { this.rowAxis = k; (this.rowFields || []).forEach(f => { f.LayoutForm = k === 1 ? 0 : 1; f.LayoutCompactRow = k === 0 }) }
    PivotTable.prototype.RepeatAllLabels = function (k) { this.repeatAll = k; (this.rowFields || []).forEach(f => { f.RepeatLabels = k === 2 }) }
    PivotTable.prototype.RowGrand = true
    PivotTable.prototype.ColumnGrand = true
    Object.defineProperty(PivotTable.prototype, 'DataFields', {
        get() { const a = this.dataFields; return { get Count() { return a.length }, Item(i) { return a[i - 1] } } }
    })
    // where the fake PivotTable sits: the test sets pt.box = { table: 'A3:F12', body: 'C5:F12' }
    Object.defineProperty(PivotTable.prototype, 'TableRange1', { get() { return this.box ? this.ws.Range(this.box.table) : this.ws.Range(this.addr) } })
    Object.defineProperty(PivotTable.prototype, 'DataBodyRange', { get() { if (!this.box) throw new Error('no data'); return this.ws.Range(this.box.body) } })
    PivotTable.prototype.TableStyle2 = 'PivotStyleLight16'
    PivotTable.prototype.ChangePivotCache = function (pc) { this.cache = pc }
    PivotTable.prototype.RefreshTable = function () {
        this.refreshes++
        const src = this.cache.src
        const rows = src.r2 - src.r1, cols = src.c2 - src.c1 + 1
        this.ws.Range(this.addr).Value2 = "'PivotTable " + this.Name + ' ' + rows + 'x' + cols
        return true
    }
    Object.defineProperty(PivotTable.prototype, 'TableRange2', {
        get() {
            const pt = this
            return { Clear() { pt.ws.Range(pt.addr).Clear(); pt.ws.pivots.splice(pt.ws.pivots.indexOf(pt), 1) } }
        }
    })
    Object.defineProperty(Sheet.prototype, 'Parent', { get() { return this.book } })
    Sheet.prototype.Range = function (addr) { return new Rng(this, parseAddr(addr)) }
    Sheet.prototype.Activate = function () { this.book.ActiveSheet = this }
    Sheet.prototype.addTable = function (name, addr) { const ws = this; this.tables.push({ Name: name, get Range() { return ws.Range(addr) } }) }
    Object.defineProperty(Sheet.prototype, 'UsedRange', {
        get() {
            let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0
            for (const [k, cell] of this.cells) {
                if ((cell.v === null || cell.v === undefined) && !cell.f) continue
                const [r, c] = k.split(',').map(Number)
                r1 = Math.min(r1, r); c1 = Math.min(c1, c); r2 = Math.max(r2, r); c2 = Math.max(c2, c)
            }
            if (!r2) return new Rng(this, { r1: 1, c1: 1, r2: 1, c2: 1 })
            return new Rng(this, { r1, c1, r2, c2 })
        }
    })
    Sheet.prototype.cell = function (r, c) {
        const k = r + ',' + c
        let x = this.cells.get(k)
        if (!x) { x = { v: null, f: null, fmt: 'General' }; this.cells.set(k, x) }
        return x
    }
    Sheet.prototype.valueAt = function (r, c, depth) {
        const x = this.cells.get(r + ',' + c)
        if (!x) return null
        if (x.f) return evalFormula(this, x.f, depth || 0)
        return x.v
    }

    function evalFormula(ws, f, depth) {
        if (depth > 50) return '#REF!'
        const agg = evalSubtotal(ws, f, depth)   // =SUBTOTAL(9,A1:A9), used by the Report totals
        if (agg !== undefined) return agg
        let body = f.slice(1)
        const strs = []
        body = body.replace(/"((?:[^"]|"")*)"/g, (m, s) => { strs.push(s.replace(/""/g, '"')); return '\u0000' + (strs.length - 1) + '\u0000' })
        body = body.replace(/(?:('[^']+'|[A-Za-z_]\w*)!)?\$?([A-Z]{1,3})\$?(\d+)(?![\w(])/g, (m, sh, c, r) => {
            let target = ws
            if (sh) target = ws.book.Worksheets.Item(sh.replace(/^'|'$/g, ''))
            const v = target.valueAt(+r, colNum(c), depth + 1)
            return v === null ? '0' : JSON.stringify(v)
        })
        body = body.replace(/<>/g, '!=').replace(/([^<>!=])=/g, '$1==').replace(/&/g, '+""+')
            .replace(/\bIF\(/g, '__IF(').replace(/\bROUND\(/g, '__ROUND(').replace(/\bUPPER\(/g, '__UPPER(').replace(/\bSUM\(/g, '__SUM(')
        body = body.replace(/\u0000(\d+)\u0000/g, (m, i) => JSON.stringify(strs[+i]))
        try {
            // eslint-disable-next-line no-new-func
            return Function('__IF', '__ROUND', '__UPPER', '__SUM', 'return (' + body + ')')(
                (a, b, c) => (a ? b : c), (a, n) => Math.round(a * Math.pow(10, n || 0)) / Math.pow(10, n || 0), s => String(s).toUpperCase(),
                (...a) => a.reduce((x, y) => x + (typeof y === 'number' ? y : 0), 0))
        } catch (e) { return '#VALUE!' }
    }

    // =SUBTOTAL(9,B2:B9): sum of the numbers, cells that are SUBTOTAL formulas themselves are left out (like the real one)
    function evalSubtotal(ws, f, depth) {
        const m = /^=SUBTOTAL\(9,\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\)$/.exec(String(f))
        if (!m) return undefined
        let sum = 0
        for (let r = +m[2]; r <= +m[4]; r++) for (let c = colNum(m[1]); c <= colNum(m[3]); c++) {
            const x = ws.cells.get(r + ',' + c)
            if (!x || (x.f && /SUBTOTAL\(/i.test(x.f))) continue
            const v = x.f ? evalFormula(ws, x.f, depth + 1) : x.v
            if (typeof v === 'number') sum += v
        }
        return Math.round(sum * 1e9) / 1e9
    }

    function Rng(ws, a) { this.ws = ws; Object.assign(this, a) }
    Object.defineProperties(Rng.prototype, {
        Worksheet: { get() { return this.ws } },
        Row: { get() { return this.r1 } },
        Column: { get() { return this.c1 } },
        Rows: { get() { return { Count: this.r2 - this.r1 + 1 } } },
        // whole rows: fit the height, fold (+/-) with Group, take all folds away with ClearOutline
        EntireRow: { get() {
            const rng = this, o = rng.ws.outline
            return {
                AutoFit() {},
                Group() { for (let r = rng.r1; r <= rng.r2; r++) { o[r] = (o[r] || 0) + 1; if (o[r] > 8) throw new Error('more than 8 fold levels') } },
                ClearOutline() { for (let r = rng.r1; r <= rng.r2; r++) delete o[r] }
            }
        } },
        Columns: { get() { return { Count: this.c2 - this.c1 + 1, AutoFit() {} } } },
        // formatting is kept per cell in cell.st so the tests can check it
        Font: { get() { return styleProxy(this, ['Bold', 'Italic', 'Underline', 'Color', 'ColorIndex', 'Name', 'Size'], 'font') } },
        Interior: { get() { return styleProxy(this, ['Color', 'ColorIndex', 'Pattern'], 'fill') } },
        WrapText: { set(v) { this.eachCell(c => { c.st = c.st || {}; c.st.wrap = v }) }, get() { const c = this.ws.cells.get(this.r1 + ',' + this.c1); return !!(c && c.st && c.st.wrap) } },
        VerticalAlignment: { set(v) { /* ignore */ }, get() { return -4160 } },
        ColumnWidth: { set(v) { for (let c = this.c1; c <= this.c2; c++) this.ws.widths[c] = v }, get() { return this.ws.widths[this.c1] || 8.43 } },
        Borders: { get() { const rng = this; const item = i => { const b = {}; Object.defineProperty(b, 'LineStyle', { set(v) { rng.ws.borders.push([rng.Address(), i, v]) } }); b.Weight = 2; return b }; return { Item: item } } },
        Value2: {
            get() {
                const out = []
                for (let r = this.r1; r <= this.r2; r++) {
                    const row = []
                    for (let c = this.c1; c <= this.c2; c++) row.push(this.ws.valueAt(r, c))
                    out.push(row)
                }
                return out.length === 1 && out[0].length === 1 ? out[0][0] : out
            },
            set(v) {
                for (let r = this.r1; r <= this.r2; r++) for (let c = this.c1; c <= this.c2; c++) {
                    let val = Array.isArray(v) ? (v[r - this.r1] || [])[c - this.c1] : v
                    const cell = this.ws.cell(r, c)
                    const t = cell.fmt === '@' && typeof val === 'string' && val[0] !== "'" ? { v: val } : typed(val)
                    cell.v = t.v === undefined ? null : t.v
                    cell.f = t.f || null
                }
            }
        },
        Formula: {
            get() { const x = this.ws.cells.get(this.r1 + ',' + this.c1); return x ? (x.f || (x.v === null ? '' : String(x.v))) : '' },
            set(f) {
                for (let r = this.r1; r <= this.r2; r++) for (let c = this.c1; c <= this.c2; c++) {
                    const cell = this.ws.cell(r, c)
                    const ff = shiftFormula(String(f), r - this.r1, c - this.c1)
                    if (ff[0] === '=' && cell.fmt !== '@') { cell.f = ff; cell.v = null } else { cell.f = null; cell.v = ff }
                }
            }
        },
        NumberFormat: {
            get() { const x = this.ws.cells.get(this.r1 + ',' + this.c1); return x ? x.fmt : 'General' },
            set(v) { for (let r = this.r1; r <= Math.min(this.r2, this.r1 + 100000); r++) for (let c = this.c1; c <= this.c2; c++) this.ws.cell(r, c).fmt = v }
        }
    })
    // more cell formatting the Report writer uses, kept in cell.st (indent, hAlign)
    Object.defineProperties(Rng.prototype, {
        IndentLevel: { set(v) { this.eachCell(c => { c.st = c.st || {}; c.st.indent = v }) }, get() { return this.styleOf().indent || 0 } },
        HorizontalAlignment: { set(v) { this.eachCell(c => { c.st = c.st || {}; c.st.hAlign = v }) }, get() { return this.styleOf().hAlign } }
    })
    Rng.prototype.eachCell = function (fn) { for (let r = this.r1; r <= this.r2; r++) for (let c = this.c1; c <= this.c2; c++) fn(this.ws.cell(r, c)) }
    // a cell style as the fake stores it: { fill, color, bold, italic, underline, font, size, wrap }
    Rng.prototype.styleOf = function () { const c = this.ws.cells.get(this.r1 + ',' + this.c1); return (c && c.st) || {} }
    function styleProxy(rng, props, kind) {
        const o = {}
        props.forEach(p => Object.defineProperty(o, p, {
            get() { const st = rng.styleOf(); return st[kind + p] },
            set(v) {
                rng.eachCell(c => {
                    c.st = c.st || {}
                    c.st[kind + p] = v
                    // simple names for the tests
                    if (kind === 'fill' && p === 'Color') c.st.fill = v
                    if (kind === 'fill' && p === 'ColorIndex' && v === -4142) delete c.st.fill
                    if (kind === 'font' && p === 'Color') c.st.color = v
                    if (kind === 'font' && p === 'ColorIndex' && v === -4105) delete c.st.color
                    if (kind === 'font' && p === 'Bold') c.st.bold = v
                    if (kind === 'font' && p === 'Italic') c.st.italic = v
                    if (kind === 'font' && p === 'Underline') c.st.underline = v === 2
                })
            }
        }))
        return o
    }
    Rng.prototype.Clear = function () {
        for (const k of Array.from(this.ws.cells.keys())) {
            const [r, c] = k.split(',').map(Number)
            if (r >= this.r1 && r <= this.r2 && c >= this.c1 && c <= this.c2) this.ws.cells.delete(k)
        }
    }
    Rng.prototype.Address = function () {
        const a = colLet(this.c1) + this.r1, b = colLet(this.c2) + this.r2
        return a === b ? a : a + ':' + b
    }

    function createApp() {
        const store = {}
        const app = {
            books: [],
            ScreenUpdating: true,
            DisplayAlerts: true,
            tableSeq: 0,
            Enum: { xlSheetVeryHidden: 2, msoCTPDockPositionRight: 2 },
            PluginStorage: { getItem: k => (k in store ? store[k] : null), setItem: (k, v) => { store[k] = v } },
            Calculate() {},
            ShowDialog(url) { app.lastDialog = url },
            CreateTaskPane(url) { return { ID: 'tp1', Visible: false, url } },
            Selection: null,
            addBook(name) { const b = new Book(app, name); app.books.push(b); app.ActiveWorkbook = b; return b }
        }
        app.Workbooks = {
            get Count() { return app.books.length },
            Item(i) { const b = typeof i === 'number' ? app.books[i - 1] : app.books.find(x => x.Name === i); if (!b) throw new Error('no book'); return b },
            // files on the fake disk: app.files[path] = { sheets: { name: 2D array } } or { text: 'csv text' }
            Open(path, updateLinks, readOnly) {
                const f = app.files[path]
                if (!f) throw new Error('file not found')
                const prev = app.ActiveWorkbook
                const b = app.addBook(String(path).replace(/^.*[\\\/]/, ''))
                b.FullName = path
                b.ReadOnly = !!readOnly
                if (f.text !== undefined) b.addSheet(b.Name.replace(/\.[^.]*$/, ''), require2D(f.text))
                else Object.keys(f.sheets).forEach(n => b.addSheet(n, f.sheets[n]))
                app.opened = (app.opened || 0) + 1
                void prev
                return b
            }
        }
        // a CSV opened as a workbook: very simple split, no quotes
        function require2D(text) { return String(text).split(/\r?\n/).filter(l => l !== '').map(l => l.split(',').map(v => (v !== '' && !isNaN(+v) ? +v : v))) }
        app.files = {}
        app.FileDialog = function (kind) {
            return { Filters: { Clear() {}, Add() {} }, AllowMultiSelect: false, Title: '',
                Show() { return app.nextPick ? -1 : 0 }, SelectedItems: { Item() { const p = app.nextPick; app.nextPick = null; return p }, get Count() { return 1 } } }
        }
        return app
    }

    // A demo workbook used by the tests and the UI check.
    function demoBook(app) {
        const wb = app.addBook('Demo.xlsx')
        wb.addSheet('Sales', [
            ['OrderID', 'Date', 'ProductID', 'Qty', 'Region'],
            [1001, 45292, 'P01', 3, 'East'],
            [1002, 45293, 'P02', 1, 'West'],
            [1003, 45293, 'P01', 5, 'West'],
            [1004, 45294, 'P03', 2, 'East'],
            [1005, 45295, 'P09', 4, 'North']
        ])
        wb.Worksheets.Item('Sales').Range('B2:B6').NumberFormat = 'yyyy-mm-dd'
        wb.addSheet('Sales2', [
            ['OrderID', 'Date', 'ProductID', 'Qty', 'Region', 'Rep'],
            [2001, 45300, 'P02', 7, 'East', 'Ann'],
            [2002, 45301, 'P03', 1, 'North', 'Bo']
        ])
        const prod = wb.addSheet('Products', [
            ['ProductID', 'Name', 'Price', 'Code'],
            ['P01', 'Pen', 1.5, "'007"],
            ['P02', 'Book', 12, "'010"],
            ['P03', 'Bag', 30, "'123"]
        ])
        prod.Range('D2:D4').NumberFormat = '@'
        wb.addSheet('Budget', [
            ['Region', 'Jan', 'Feb', 'Mar'],
            ['East', 100, 120, null],
            ['West', 90, 95, 99]
        ])
        wb.Worksheets.Item('Products').addTable('tblProducts', 'A1:D4')
        wb.addName('rngBudget', 'Budget', 'A1:D3')
        wb.sheets[0].Activate()
        return wb
    }

    const api = { createApp, demoBook, colLet, colNum }
    if (typeof module !== 'undefined' && module.exports) module.exports = api
    root.PQMock = api
})(typeof window !== 'undefined' ? window : globalThis)
