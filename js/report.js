/*
 * Power Query Lite - Report: our own pivot.
 * Pure logic, no WPS calls (testable in Node). The query result (a table) becomes a grouped
 * summary: a plain description of a block of cells. The sheet writer (wpsio.js writeReport)
 * and the HTML preview in the editor both use the same description.
 *
 * Report spec, saved on the query as q.report:
 * {
 *   rows:   ['Section', 'BQ Description', 'Description'],   1..5 row fields, outer to inner
 *   cols:   ['Area'],                                       0..2 column fields
 *   values: [{ column, op, name, show, totals, perColumn }],  op: see OPS, show: see SHOWS,
 *       totals: true / false = also on subtotal and grand total rows
 *       perColumn: true / false = one column for each column group, or only one column on the left (when there are column fields)
 *       (default for both: yes for numbers and counts, no for first / last / join / same)
 *   form: 'compact' | 'outline' | 'tabular' | 'mixed',     how the row fields are laid out (v2.3.0), like the Excel field layout:
 *       compact = a heading row above its items, the next field in the SAME column (indented)
 *       outline = a heading row above its items, the next field in the NEXT column
 *       tabular = no heading row: the label is on the first row of its items, the next field in the NEXT column
 *   fieldForm: { '<row field>': 'compact' | 'outline' | 'tabular' },  used by form 'mixed' (any order, any mix)
 *   repeat: { '<row field>': true | false },               repeat this field's label on every row (else repeatLabels)
 *   blankAfter: { '<row field>': true },                   an empty row after each group of this field
 *   groupRows: false,                                      +/- buttons on the sheet to fold the groups (sheet row outline)
 *   layout: 'pivot' | 'bq',                                 'bq' = the BQ page (js/bqpage.js).
 *       Older reports have layout 'outline' | 'tabular' | 'mixed' + fieldLayout { field: 'heading' | 'column' }:
 *       normalizeSpec turns them into form / fieldForm (outline = compact, heading = compact, column = tabular).
 *   repeatLabels: false,                                    labels of outline / tabular fields on every row
 *   subtotals: { '<row field>': 'none' | 'top' | 'bottom' },
 *   grandTotal: { rows: 'bottom' | 'top' | 'none', cols: true },
 *   order: { '<field>': 'source' | 'az' | 'za' | 'asc:<value index>' | 'desc:<value index>' },
 *   topN:  { '<row field>': { n: 5, others: true } },
 *   blanks: '(blank)', zeroAs: '0' | '-' | '', hideZeroRows: false,
 *   detail: false, totalsAsFormulas: false, indent: (optional) true | false
 * }
 */
(function (root) {
    'use strict'
    const PQ = root.PQ = root.PQ || {}
    const E = PQ.engine || require('./engine.js')

    const MAX_CELLS = 200000
    const MAX_COLS = 500
    const MAX_ROW_FIELDS = 5
    const MAX_COL_FIELDS = 2
    const MAX_SUM_ARGS = 250

    const OPS = {
        sum: 'Sum', rows: 'Count rows', count: 'Count values', distinct: 'Count distinct', avg: 'Average',
        min: 'Minimum', max: 'Maximum', first: 'First value', last: 'Last value',
        join: 'Join text (a, b, c)', same: 'Same value (else blank)'
    }
    const OP_HELP = {
        sum: 'Add the numbers. Text numbers like "1,200.50", "RM 50" and "(150)" are read as numbers.',
        rows: 'How many rows are in the group.',
        count: 'How many cells are not empty.',
        distinct: 'How many different values.',
        avg: 'Average of the numbers.',
        min: 'Smallest number.',
        max: 'Largest number.',
        first: 'The first value that is not empty.',
        last: 'The last value that is not empty.',
        join: 'All different values, joined with commas.',
        same: 'Shows the value when every row of the group has the same value. Good for Unit and Rate.'
    }
    const SHOWS = {
        value: 'Value', pctGrand: '% of grand total', pctParent: '% of parent group', pctCol: '% of column total',
        running: 'Running total', rank: 'Rank', diff: 'Difference from the previous column'
    }
    // the layout of the whole report (form) and of one row field (fieldForm)
    const LAYOUTS = {
        compact: 'Compact: all fields in one column, indented',
        outline: 'Outline: one column for each field, a heading row above its items',
        tabular: 'Tabular: one column for each field, all on one row',
        mixed: 'Mixed: choose for each field'
    }
    const FORMS = {
        compact: 'Compact',
        outline: 'Outline',
        tabular: 'Tabular'
    }
    const FORM_HELP = {
        compact: 'A heading row above its items. The next field goes in the same column, indented.',
        outline: 'A heading row above its items. The next field goes in the next column.',
        tabular: 'No heading row: the name is on the first row of its items. The next field goes in the next column.'
    }
    const NUMERIC_OPS = { sum: 1, avg: 1, min: 1, max: 1 }
    const COUNT_OPS = { rows: 1, count: 1, distinct: 1 }
    const TEXT_OPS = { first: 1, last: 1, join: 1, same: 1 }   // not shown on total rows unless asked
    // field names that are usually headings in a BQ (same list as the PivotTable layout preset in the editor)
    const HEADING_RE = /section|bq\s*desc|heading|trade|element|bill|^group/i

    function err(msg, code, field) {
        const e = new Error(msg)
        if (code) e.code = code
        if (field !== undefined) e.field = field
        return e
    }

    function cleanNum(x) { return x === 0 ? 0 : Number(x.toPrecision(15)) }
    function isNum(x) { return typeof x === 'number' && isFinite(x) }
    function oneLine(s) { return String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim() }
    function thousands(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',') }

    // ---------- spec ----------

    function valueLabel(v) {
        v = v || {}
        const nm = String(v.name || '').trim()
        if (nm) return nm
        const col = oneLine(v.column) || '?'
        const op = v.op || 'sum'
        let base
        switch (op) {
            case 'rows': base = 'Count'; break
            case 'count': base = 'Count of ' + col; break
            case 'distinct': base = 'Distinct ' + col; break
            case 'avg': base = 'Average of ' + col; break
            case 'min': base = 'Min of ' + col; break
            case 'max': base = 'Max of ' + col; break
            case 'first': base = 'First ' + col; break
            case 'last': base = 'Last ' + col; break
            default: base = col // sum, same, join: the column name itself reads best
        }
        switch (v.show || 'value') {
            case 'pctGrand': case 'pctParent': case 'pctCol': return base + ' %'
            case 'running': return base + ' (running)'
            case 'rank': return base + ' (rank)'
            case 'diff': return base + ' (change)'
        }
        return base
    }

    // A full spec with every default filled in. Does not look at the table.
    function normalizeSpec(spec) {
        spec = spec || {}
        const list = a => (Array.isArray(a) ? a : []).map(x => String(x === null || x === undefined ? '' : x)).filter(x => x.trim() !== '')
        const gt = spec.grandTotal
        let gRows = 'bottom', gCols = true
        if (gt === false) { gRows = 'none'; gCols = false }
        else if (gt && typeof gt === 'object') {
            if (gt.rows === false || gt.rows === 'none') gRows = 'none'
            else if (gt.rows === 'top') gRows = 'top'
            if (gt.cols === false) gCols = false
        }
        const out = {
            rows: list(spec.rows),
            cols: list(spec.cols),
            values: (Array.isArray(spec.values) ? spec.values : []).filter(v => v && typeof v === 'object').map(v => ({
                column: v.column === null || v.column === undefined ? '' : String(v.column),
                op: v.op === 'countdistinct' ? 'distinct' : (v.op || 'sum'),
                name: String(v.name || ''),
                show: v.show || 'value',
                totals: v.totals === true || v.totals === false ? v.totals : undefined,
                perColumn: v.perColumn === true || v.perColumn === false ? v.perColumn : undefined
            })),
            layout: spec.layout === 'bq' ? 'bq' : 'pivot',
            form: 'compact',
            fieldForm: {},
            fieldLayout: spec.fieldLayout && typeof spec.fieldLayout === 'object' ? spec.fieldLayout : {},
            repeatLabels: !!spec.repeatLabels,
            repeat: spec.repeat && typeof spec.repeat === 'object' ? spec.repeat : {},
            blankAfter: spec.blankAfter && typeof spec.blankAfter === 'object' ? spec.blankAfter : {},
            groupRows: !!spec.groupRows,
            subtotals: spec.subtotals && typeof spec.subtotals === 'object' ? spec.subtotals : {},
            grandTotal: { rows: gRows, cols: gCols },
            order: spec.order && typeof spec.order === 'object' ? spec.order : {},
            topN: spec.topN && typeof spec.topN === 'object' ? spec.topN : {},
            blanks: spec.blanks === undefined || spec.blanks === null ? '(blank)' : String(spec.blanks),
            zeroAs: spec.zeroAs === '-' || spec.zeroAs === '' ? spec.zeroAs : '0',
            hideZeroRows: !!spec.hideZeroRows,
            detail: !!spec.detail,
            totalsAsFormulas: !!spec.totalsAsFormulas
        }
        if (spec.indent === true || spec.indent === false) out.indent = spec.indent
        if (LAYOUTS[spec.form]) {
            out.form = spec.form
            const ff = spec.fieldForm && typeof spec.fieldForm === 'object' ? spec.fieldForm : {}
            Object.keys(ff).forEach(f => { if (FORMS[ff[f]]) out.fieldForm[f] = ff[f] })
        } else if (spec.layout === 'tabular') out.form = 'tabular'
        else if (spec.layout === 'mixed') {
            // a report from v2.1 / v2.2: the leading "heading" fields are compact, the rest are tabular columns
            out.form = 'mixed'
            let H = 0
            while (H < out.rows.length && out.fieldLayout[out.rows[H]] === 'heading') H++
            out.rows.forEach((f, k) => { out.fieldForm[f] = k < H ? 'compact' : 'tabular' })
            if (H < out.rows.length && out.indent === undefined) out.indent = false   // it had no indent
        }
        if (out.layout === 'bq') out.bq = bqLib().normalize(spec.bq)                // the BQ page (js/bqpage.js) has its own settings
        else if (spec.bq && typeof spec.bq === 'object') out.bq = spec.bq          // kept, so switching back and forth loses nothing
        return out
    }

    // The layout of each row field (outer to inner): 'compact' | 'outline' | 'tabular'. Takes a normalized spec.
    function fieldForms(sp) {
        const R = sp.rows.length
        return sp.rows.map((f, k) => {
            if (sp.form !== 'mixed') return sp.form
            const x = sp.fieldForm[f]
            return FORMS[x] ? x : (k < R - 1 ? 'compact' : 'tabular')
        })
    }

    // Where each row field goes: its label column and its indent in that column.
    // A field after a compact field shares that field's column (one step more indent); after outline / tabular: the next column.
    function fieldPlaces(forms) {
        const col = [], depth = []
        forms.forEach((fm, k) => {
            if (!k) { col.push(0); depth.push(0) } else if (forms[k - 1] === 'compact') { col.push(col[k - 1]); depth.push(depth[k - 1] + 1) } else { col.push(col[k - 1] + 1); depth.push(0) }
        })
        return { col: col, depth: depth, labelCols: col.length ? col[col.length - 1] + 1 : 1 }
    }

    // How many row fields (not the innermost) get a heading row of their own.
    function headingCount(sp) {
        sp = sp && sp.form ? sp : normalizeSpec(sp)
        const fm = fieldForms(sp)
        let H = 0
        for (let k = 0; k < fm.length - 1; k++) if (fm[k] !== 'tabular') H++
        return H
    }

    // ---------- number formats ----------

    // Zero shown as "-" or as nothing: add a zero section to a number format.
    function zeroFormat(f, as) {
        f = String(f || 'General')
        const parts = f.split(';')
        if (parts.length >= 3) return f
        const pos = parts[0], neg = parts[1] || '-' + pos
        return pos + ';' + neg + ';' + (as === '-' ? '"-"' : '')
    }

    // A value as the sheet would show it with this number format (for the preview).
    function formatValue(v, fmt) {
        if (E.isBlank(v)) return ''
        if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
        if (typeof v !== 'number') return String(v)
        if (!fmt || /^general$/i.test(fmt)) return E.textOf(v, null)
        if (/general/i.test(fmt)) {
            const secs = String(fmt).split(';')
            let sec
            if (v > 0) sec = secs[0]
            else if (v < 0) sec = secs.length > 1 ? secs[1] : '-' + secs[0]
            else sec = secs.length > 2 ? secs[2] : secs[0]
            return sec.replace(/"([^"]*)"/g, '$1').replace(/general/i, E.textOf(Math.abs(v), null))
        }
        return String(E.formatSample(v, fmt)).replace(/ \(red\)$/, '')
    }

    // ---------- the report ----------

    function fieldError(name, where, columns) {
        const close = E.closestColumns ? E.closestColumns(columns, name, 3) : []
        const e = err('Report: the field "' + oneLine(name) + '" (in ' + where + ') is not in the query result any more. ' +
            'Open Load… and remove it or pick another field.' + (close.length ? ' Did you mean "' + oneLine(close[0]) + '"?' : ''), 'nofield', String(name))
        e.where = where
        e.suggest = close
        return e
    }

    function bqLib() { return PQ.bqpage || require('./bqpage.js') }

    function buildReport(table, spec, opts) {
        opts = opts || {}
        const sp = normalizeSpec(spec)
        if (sp.layout === 'bq') return bqLib().build(table, sp.bq)
        if (opts.style && opts.style.values && opts.style.values.zeroDash && sp.zeroAs === '0') sp.zeroAs = '-'
        const warnings = []
        const columns = table.columns, data = table.rows, n = data.length
        const fmts = table.formats || []
        const R = sp.rows.length, C = sp.cols.length, V = sp.values.length
        if (!R) throw err('Report: add at least one field to Rows')
        if (!V) throw err('Report: add at least one field to Values')
        if (R > MAX_ROW_FIELDS) throw err('Report: at most ' + MAX_ROW_FIELDS + ' row fields. Remove one from Rows.')
        if (C > MAX_COL_FIELDS) throw err('Report: at most ' + MAX_COL_FIELDS + ' column fields. Remove one from Columns.')
        const seen = {}
        const fieldIndex = (name, where) => {
            const i = E.findColumn(columns, name)
            if (i < 0) throw fieldError(name, where, columns)
            return i
        }
        const ri = sp.rows.map(f => {
            const i = fieldIndex(f, 'Rows')
            if (seen[i]) throw err('Report: the field "' + oneLine(f) + '" is used twice in Rows / Columns. Remove one.')
            seen[i] = 1
            return i
        })
        const cix = sp.cols.map(f => {
            const i = fieldIndex(f, 'Columns')
            if (seen[i]) throw err('Report: the field "' + oneLine(f) + '" is used twice in Rows / Columns. Remove one.')
            seen[i] = 1
            return i
        })
        const vals = sp.values.map((v, k) => {
            if (!OPS[v.op]) throw err('Report: value ' + (k + 1) + ' has an unknown operation "' + v.op + '"')
            if (!SHOWS[v.show]) throw err('Report: value ' + (k + 1) + ' has an unknown "show as" setting "' + v.show + '"')
            const ci = v.op === 'rows' && String(v.column).trim() === '' ? -1 : fieldIndex(v.column, 'Values')
            const onTotals = v.totals === undefined ? !TEXT_OPS[v.op] : v.totals
            const per = C > 0 && (v.perColumn === undefined ? !TEXT_OPS[v.op] : v.perColumn)
            return { op: v.op, show: v.show, ci: ci, label: valueLabel(v), fmt: ci >= 0 ? (fmts[ci] || null) : null, onTotals: onTotals, per: per }
        })
        const forms = fieldForms(sp)
        const place = fieldPlaces(forms)
        const fcol = place.col, depth = place.depth
        const L = place.labelCols
        const owner = []                // the innermost row field in each label column
        const inCol = []                // the row fields in each label column
        for (let c = 0; c < L; c++) inCol.push([])
        forms.forEach((fm, k) => { owner[fcol[k]] = k; inCol[fcol[k]].push(k) })
        const allCompact = c => inCol[c].every(k => forms[k] === 'compact')
        const H = headingCount(sp)
        const repeatOf = k => (sp.repeat[sp.rows[k]] === true || sp.repeat[sp.rows[k]] === false ? sp.repeat[sp.rows[k]] : sp.repeatLabels)

        // ---- column groups ----
        const labelText = (v, fmt) => {
            if (E.isBlank(v) || (typeof v === 'string' && v.trim() === '')) return sp.blanks
            if (typeof v === 'number') return fmt && !/^general$/i.test(fmt) ? formatValue(v, fmt) : E.textOf(v, null)
            if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
            return String(v).trim()
        }
        const sortNodes = (nodes, how, valIndexOk) => {
            how = String(how || 'source')
            if (how === 'source') return nodes
            let cmp = null
            if (how === 'az') cmp = (a, b) => E.compare(a.raw, b.raw)
            else if (how === 'za') cmp = (a, b) => (E.isBlank(a.raw) || E.isBlank(b.raw) ? E.compare(a.raw, b.raw) : -E.compare(a.raw, b.raw))
            else if (valIndexOk) {
                const m = /^(asc|desc):(\d+)$/.exec(how)
                const vi = m ? parseInt(m[2], 10) : -1
                if (!m || vi >= V) return nodes
                const slot = (NG - 1) * V + vi, sign = m[1] === 'desc' ? -1 : 1
                cmp = (a, b) => {
                    const x = a.vals[slot], y = b.vals[slot]
                    const xb = E.isBlank(x), yb = E.isBlank(y)
                    if (xb || yb) return xb && yb ? 0 : (xb ? 1 : -1) // blanks last, both ways
                    return sign * E.compare(x, y)
                }
            }
            if (!cmp) return nodes
            const dec = nodes.map((nd, i) => ({ nd: nd, i: i }))
            dec.sort((a, b) => cmp(a.nd, b.nd) || a.i - b.i)
            return dec.map(d => d.nd)
        }

        let G = 0                       // number of column groups
        let cg = null                   // column group of each source row
        let colGroups = []              // [{ labels: [outer, inner], first: true when a new outer group starts, span }]
        if (C) {
            const outer = [], outerMap = new Map()
            const k0 = new Array(n), k1 = C > 1 ? new Array(n) : null
            for (let i = 0; i < n; i++) {
                const r = data[i]
                const a = E.normKey(r[cix[0]], false)
                let og = outerMap.get(a)
                if (!og) { og = { raw: r[cix[0]], label: labelText(r[cix[0]], fmts[cix[0]]), inner: [], map: new Map(), index: -1 }; outerMap.set(a, og); outer.push(og) }
                k0[i] = og
                if (C > 1) {
                    const b = E.normKey(r[cix[1]], false)
                    let ig = og.map.get(b)
                    if (!ig) { ig = { raw: r[cix[1]], label: labelText(r[cix[1]], fmts[cix[1]]), index: -1 }; og.map.set(b, ig); og.inner.push(ig) }
                    k1[i] = ig
                }
            }
            const o2 = sortNodes(outer, sp.order[sp.cols[0]], false)
            o2.forEach(og => {
                if (C === 1) { og.index = colGroups.length; colGroups.push({ labels: [og.label], first: true, span: 1 }) } else {
                    const inner = sortNodes(og.inner, sp.order[sp.cols[1]], false)
                    inner.forEach((ig, j) => { ig.index = colGroups.length; colGroups.push({ labels: [og.label, ig.label], first: j === 0, span: j === 0 ? inner.length : 0 }) })
                }
            })
            G = colGroups.length
            cg = new Int32Array(n)
            for (let i = 0; i < n; i++) cg[i] = C > 1 ? k1[i].index : k0[i].index
        }
        const NG = G + 1                // slot G = all rows (the total)
        const totalCol = C > 0 && sp.grandTotal.cols
        // value columns: first the values shown once (all rows), then one set for each column group, then the Total set
        const onceVals = [], perVals = []
        vals.forEach((v, k) => { (v.per ? perVals : onceVals).push(k) })
        const VP = perVals.length
        const colDefs = []              // [{ slot, v, kind }] after the label columns
        onceVals.forEach(k => colDefs.push({ slot: G, v: k, kind: 'value' }))
        const groupStart = L + onceVals.length
        if (C) {
            for (let g = 0; g < G; g++) perVals.forEach(k => colDefs.push({ slot: g, v: k, kind: 'value' }))
            if (totalCol) perVals.forEach(k => colDefs.push({ slot: G, v: k, kind: 'total' }))
            if (!VP) warnings.push('No value is shown for each column group, so the Columns field has no effect. Tick "For each column" on a value.')
        }
        const totalCols = L + colDefs.length
        if (totalCols > MAX_COLS) {
            throw err('Report: the report would have ' + thousands(totalCols) + ' columns (the limit is ' + MAX_COLS + '). ' +
                (C ? 'The field "' + oneLine(sp.cols[C - 1]) + '" in Columns has too many different values (' + thousands(G) + ' column groups).' : 'Use fewer values.') +
                ' Pick another field or filter the query first.', 'toobig')
        }
        const headRows = C ? C + (VP > 1 ? 1 : 0) : 1
        const tooBig = rows => err('Report: the report would have about ' + thousands(rows) + ' rows × ' + thousands(totalCols) + ' columns (' + thousands(rows * totalCols) +
            ' cells). The limit is ' + thousands(MAX_CELLS) + ' cells. Use fewer row fields' + (sp.detail ? ', turn off "Detail rows"' : '') + ', or filter the query first.', 'toobig')

        // ---- row keys ----
        const rk = ri.map(ci => {
            const a = new Array(n)
            for (let i = 0; i < n; i++) a[i] = E.normKey(data[i][ci], false)
            return a
        })
        const anyTopN = sp.rows.some(f => sp.topN[f] && parseInt(sp.topN[f].n, 10) > 0)
        if (!anyTopN && !sp.hideZeroRows) { // quick size check before the heavy work
            let items = n
            if (!sp.detail) {
                const set = new Set()
                for (let i = 0; i < n; i++) {
                    let k = rk[0][i]
                    for (let l = 1; l < R; l++) k += '\u0001' + rk[l][i]
                    set.add(k)
                }
                items = set.size
            }
            if ((items + headRows) * totalCols > MAX_CELLS) throw tooBig(items + headRows)
        }

        // ---- aggregation ----
        const numCache = {}
        const numsOf = ci => {
            if (numCache[ci]) return numCache[ci]
            const a = new Float64Array(n)
            let text = 0, errs = 0, sample = ''
            for (let i = 0; i < n; i++) {
                const v = data[i][ci]
                if (typeof v === 'number') { a[i] = isFinite(v) ? v : NaN; continue }
                a[i] = NaN
                if (E.isBlank(v) || typeof v === 'boolean') continue
                if (E.isErrorValue(v)) { errs++; continue }
                const x = E.parseNumberLoose(v)
                if (x === null) {
                    if (!/^[\s\-–—.]*$/.test(String(v))) { text++; if (!sample) sample = oneLine(v) }
                } else a[i] = x
            }
            return (numCache[ci] = { a: a, text: text, errs: errs, sample: sample })
        }
        const told = {}
        vals.forEach(v => {
            if (!NUMERIC_OPS[v.op]) return
            v.nums = numsOf(v.ci)
            if (told[v.ci]) return
            told[v.ci] = 1
            const nm = oneLine(columns[v.ci])
            if (v.nums.text) warnings.push(nm + ': ' + thousands(v.nums.text) + (v.nums.text === 1 ? ' cell is' : ' cells are') + ' text, not a number (for example "' +
                (v.nums.sample.length > 30 ? v.nums.sample.slice(0, 30) + '…' : v.nums.sample) + '"). ' + (v.nums.text === 1 ? 'It was' : 'They were') + ' left out of the totals.')
            if (v.nums.errs) warnings.push(nm + ': ' + thousands(v.nums.errs) + (v.nums.errs === 1 ? ' cell has an error' : ' cells have errors') + ' (#N/A, #DIV/0! …). ' +
                (v.nums.errs === 1 ? 'It was' : 'They were') + ' left out of the totals.')
        })
        const MIXED = {}
        const usable = v => !E.isBlank(v) && !(typeof v === 'string' && (v.trim() === '' || E.isErrorValue(v)))

        function agg(idx) {
            const out = new Array(NG * V)
            const m = idx.length
            for (let v = 0; v < V; v++) {
                const pl = vals[v], op = pl.op, ci = pl.ci
                let k, i, g, x
                if (op === 'rows') {
                    const c = new Int32Array(NG)
                    for (k = 0; k < m; k++) { c[G]++; if (C) c[cg[idx[k]]]++ }
                    for (g = 0; g < NG; g++) out[g * V + v] = c[g] || (g === G ? 0 : null)
                } else if (NUMERIC_OPS[op]) {
                    const a = pl.nums.a
                    const s = new Float64Array(NG), c = new Int32Array(NG)
                    let lo = null, hi = null
                    if (op === 'min' || op === 'max') { lo = new Float64Array(NG); hi = new Float64Array(NG) }
                    for (k = 0; k < m; k++) {
                        i = idx[k]; x = a[i]
                        if (x !== x) continue
                        if (lo) {
                            if (!c[G] || x < lo[G]) lo[G] = x
                            if (!c[G] || x > hi[G]) hi[G] = x
                        }
                        s[G] += x; c[G]++
                        if (C) {
                            g = cg[i]
                            if (lo) {
                                if (!c[g] || x < lo[g]) lo[g] = x
                                if (!c[g] || x > hi[g]) hi[g] = x
                            }
                            s[g] += x; c[g]++
                        }
                    }
                    for (g = 0; g < NG; g++) {
                        if (!c[g]) { out[g * V + v] = null; continue }
                        out[g * V + v] = op === 'sum' ? cleanNum(s[g]) : op === 'avg' ? cleanNum(s[g] / c[g]) : op === 'min' ? lo[g] : hi[g]
                    }
                } else if (op === 'count') {
                    const c = new Int32Array(NG)
                    for (k = 0; k < m; k++) {
                        i = idx[k]
                        if (!usable(data[i][ci])) continue
                        c[G]++; if (C) c[cg[i]]++
                    }
                    for (g = 0; g < NG; g++) out[g * V + v] = c[g] || (g === G ? 0 : null)
                } else if (op === 'distinct') {
                    const sets = new Array(NG)
                    for (k = 0; k < m; k++) {
                        i = idx[k]; x = data[i][ci]
                        if (!usable(x)) continue
                        const key = E.normKey(x, false)
                        ;(sets[G] || (sets[G] = new Set())).add(key)
                        if (C) { g = cg[i]; (sets[g] || (sets[g] = new Set())).add(key) }
                    }
                    for (g = 0; g < NG; g++) out[g * V + v] = sets[g] ? sets[g].size : (g === G ? 0 : null)
                } else if (op === 'first' || op === 'last') {
                    const got = new Array(NG)
                    for (k = 0; k < m; k++) {
                        i = idx[k]; x = data[i][ci]
                        if (!usable(x)) continue
                        if (op === 'last' || got[G] === undefined) got[G] = x
                        if (C) { g = cg[i]; if (op === 'last' || got[g] === undefined) got[g] = x }
                    }
                    for (g = 0; g < NG; g++) out[g * V + v] = got[g] === undefined ? null : (typeof got[g] === 'string' ? got[g].trim() : got[g])
                } else if (op === 'join') {
                    const lists = new Array(NG)
                    const put = (slot, key, txt) => {
                        const l = lists[slot] || (lists[slot] = { set: new Set(), arr: [] })
                        if (!l.set.has(key)) { l.set.add(key); l.arr.push(txt) }
                    }
                    for (k = 0; k < m; k++) {
                        i = idx[k]; x = data[i][ci]
                        if (!usable(x)) continue
                        const key = E.normKey(x, false), txt = oneLine(E.textOf(x, pl.fmt))
                        put(G, key, txt)
                        if (C) put(cg[i], key, txt)
                    }
                    for (g = 0; g < NG; g++) {
                        if (!lists[g]) { out[g * V + v] = null; continue }
                        let s = lists[g].arr.join(', ')
                        if (s.length > 2000) s = s.slice(0, 2000) + ' …'
                        out[g * V + v] = s
                    }
                } else { // same
                    const keys = new Array(NG), got = new Array(NG)
                    const put = (slot, key, raw) => {
                        if (keys[slot] === undefined) { keys[slot] = key; got[slot] = raw } else if (keys[slot] !== key) got[slot] = MIXED
                    }
                    for (k = 0; k < m; k++) {
                        i = idx[k]; x = data[i][ci]
                        if (!usable(x)) continue
                        const key = typeof x === 'string' ? oneLine(x).toLowerCase() : E.normKey(x, false) // "M2" and "m2 " are the same
                        put(G, key, x)
                        if (C) put(cg[i], key, x)
                    }
                    for (g = 0; g < NG; g++) out[g * V + v] = got[g] === undefined || got[g] === MIXED ? null : (typeof got[g] === 'string' ? got[g].trim() : got[g])
                }
            }
            return out
        }

        const isZeroRow = a => {
            for (let k = 0; k < a.length; k++) { const x = a[k]; if (!(x === null || x === undefined || x === 0 || x === '')) return false }
            return true
        }
        // all source rows of a list of groups, in source order
        const gather = nodes => {
            const a = []
            nodes.forEach(nd => { const rr = nd.rows; for (let k = 0; k < rr.length; k++) a.push(rr[k]) })
            a.sort((x, y) => x - y)
            return a
        }

        // ---- the tree of row groups ----
        function buildLevel(idx, level) {
            const last = level === R - 1
            const ci = ri[level], fmt = fmts[ci]
            let nodes = []
            let changed = false
            if (last && sp.detail) {
                for (let k = 0; k < idx.length; k++) {
                    const raw = data[idx[k]][ci]
                    nodes.push({ level: level, raw: raw, label: labelText(raw, fmt), rows: [idx[k]], detail: true })
                }
            } else {
                const map = new Map(), keys = rk[level]
                for (let k = 0; k < idx.length; k++) {
                    const i = idx[k], key = keys[i]
                    let nd = map.get(key)
                    if (!nd) { const raw = data[i][ci]; nd = { level: level, raw: raw, label: labelText(raw, fmt), rows: [] }; map.set(key, nd); nodes.push(nd) }
                    nd.rows.push(i)
                }
            }
            if (!last) {
                nodes.forEach(nd => {
                    const res = buildLevel(nd.rows, level + 1)
                    nd.children = res.nodes
                    if (res.changed) { nd.rows = res.kept; changed = true }
                })
                const before = nodes.length
                nodes = nodes.filter(nd => nd.children.length)
                if (nodes.length !== before) changed = true
            }
            nodes.forEach(nd => { nd.vals = agg(nd.rows) })
            if (last && sp.hideZeroRows) {
                const before = nodes.length
                nodes = nodes.filter(nd => !isZeroRow(nd.vals))
                if (nodes.length !== before) changed = true
            }
            nodes = sortNodes(nodes, sp.order[sp.rows[level]], true)
            const tn = sp.topN[sp.rows[level]]
            const keep = tn ? parseInt(tn.n, 10) : 0
            if (keep > 0 && nodes.length > keep) {
                // Top N = the N groups with the largest value (tn.by = which value, the first number value when not given).
                // The groups that stay keep the order they are shown in. With no number value: the first N.
                let rest
                let by = parseInt(tn.by, 10)
                if (!(by >= 0 && by < V)) { by = -1; for (let v = 0; v < V && by < 0; v++) if (!TEXT_OPS[sp.values[v].op]) by = v }
                if (by >= 0) {
                    const slot = (NG - 1) * V + by
                    const rank = nodes.map((nd, i) => ({ nd: nd, i: i, x: isNum(nd.vals[slot]) ? nd.vals[slot] : -Infinity }))
                    rank.sort((a, b) => (b.x - a.x) || (a.i - b.i))
                    const stay = new Set(rank.slice(0, keep).map(d => d.nd))
                    rest = nodes.filter(nd => !stay.has(nd))
                    nodes = nodes.filter(nd => stay.has(nd))
                } else {
                    rest = nodes.slice(keep)
                    nodes = nodes.slice(0, keep)
                }
                if (tn.others) {
                    const all = gather(rest)
                    const o = { level: level, raw: 'Others', label: 'Others', rows: all, others: true }
                    if (!last) { const res = buildLevel(all, level + 1); o.children = res.nodes; if (res.changed) o.rows = res.kept }
                    o.vals = agg(o.rows)
                    if (last || o.children.length) nodes.push(o)
                    changed = true
                } else changed = true
            }
            let kept = idx
            if (changed) kept = gather(nodes)
            return { nodes: nodes, kept: kept, changed: changed }
        }
        const all = new Array(n)
        for (let i = 0; i < n; i++) all[i] = i
        const top = buildLevel(all, 0)
        const grand = { level: -1, label: 'Grand total', rows: top.kept, children: top.nodes }
        grand.vals = agg(grand.rows)

        // ---- "show as" ----
        const anyShow = vals.some(v => v.show !== 'value')
        if (vals.some(v => v.show === 'diff') && !C) warnings.push('"Difference from the previous column" needs a field in Columns. The plain value is shown.')
        const grandSlot = G * V
        function showPass(nodes, parent) {
            if (anyShow) {
                nodes.forEach(nd => { nd.disp = nd.vals.slice() })
                for (let v = 0; v < V; v++) {
                    const show = vals[v].show
                    if (show === 'value') continue
                    for (let s = 0; s < NG; s++) {
                        const at = s * V + v
                        if (show === 'pctGrand' || show === 'pctCol' || show === 'pctParent') {
                            const base = show === 'pctGrand' ? grand.vals[grandSlot + v] : show === 'pctCol' ? grand.vals[at] : parent.vals[at]
                            nodes.forEach(nd => { const x = nd.vals[at]; nd.disp[at] = isNum(x) && isNum(base) && base !== 0 ? cleanNum(x / base) : null })
                        } else if (show === 'running') {
                            let acc = 0, started = false
                            nodes.forEach(nd => {
                                const x = nd.vals[at]
                                if (isNum(x)) { acc += x; started = true }
                                nd.disp[at] = started ? cleanNum(acc) : null
                            })
                        } else if (show === 'rank') {
                            const nums = []
                            nodes.forEach(nd => { if (isNum(nd.vals[at])) nums.push(nd.vals[at]) })
                            nums.sort((a, b) => b - a)
                            nodes.forEach(nd => { const x = nd.vals[at]; nd.disp[at] = isNum(x) ? nums.indexOf(x) + 1 : null })
                        } else if (show === 'diff' && C) {
                            nodes.forEach(nd => { nd.disp[at] = diffAt(nd.vals, s, v) })
                        }
                    }
                }
            } else nodes.forEach(nd => { nd.disp = nd.vals })
            nodes.forEach(nd => { if (nd.children) showPass(nd.children, nd) })
        }
        function diffAt(a, s, v) {
            if (s >= G) return null                               // the Total column
            if (colGroups[s].first) return null                   // nothing before it
            const x = a[s * V + v], p = a[(s - 1) * V + v]
            if (!isNum(x) && !isNum(p)) return null
            return cleanNum((isNum(x) ? x : 0) - (isNum(p) ? p : 0))
        }
        showPass(grand.children, grand)
        grand.disp = grand.vals
        if (anyShow) {
            grand.disp = grand.vals.slice()
            for (let v = 0; v < V; v++) {
                const show = vals[v].show
                for (let s = 0; s < NG; s++) {
                    const at = s * V + v, x = grand.vals[at]
                    if (show === 'pctGrand') { const base = grand.vals[grandSlot + v]; grand.disp[at] = isNum(x) && isNum(base) && base !== 0 ? cleanNum(x / base) : null }
                    else if (show === 'pctCol' || show === 'pctParent') grand.disp[at] = isNum(x) && x !== 0 ? 1 : null
                    else if (show === 'rank') grand.disp[at] = null
                    else if (show === 'diff' && C) grand.disp[at] = diffAt(grand.vals, s, v)
                }
            }
        }

        // ---- columns of the block ----
        const colKinds = [], colValue = [], colSlot = []
        for (let c = 0; c < L; c++) { colKinds.push('label'); colValue.push(-1); colSlot.push(-1) }
        colDefs.forEach(d => { colKinds.push(d.kind); colValue.push(d.v); colSlot.push(d.slot) })
        const fracMemo = {}
        const hasFraction = ci => {
            if (fracMemo[ci] === undefined) {
                let any = false
                for (let i = 0; i < n && !any; i++) { const x = data[i][ci]; if (typeof x === 'number' && x % 1 !== 0) any = true }
                fracMemo[ci] = any
            }
            return fracMemo[ci]
        }
        const numFormats = []
        for (let c = 0; c < L; c++) numFormats.push(allCompact(c) ? null : (fmts[ri[owner[c]]] || null))
        colDefs.forEach(d => {
            const v = vals[d.v]
            let f
            if (v.show === 'pctGrand' || v.show === 'pctParent' || v.show === 'pctCol') f = '0.0%'
            else if (v.show === 'rank' || COUNT_OPS[v.op]) f = '0'
            else if (v.op === 'join') f = null
            else f = v.fmt && !/^general$/i.test(v.fmt) ? v.fmt : null
            // a number with no format of its own: thousands separators, 2 decimals when the data has decimals
            if (!f && NUMERIC_OPS[v.op] && v.ci >= 0) f = v.op === 'avg' || hasFraction(v.ci) ? '#,##0.00' : '#,##0'
            if (sp.zeroAs !== '0' && !TEXT_OPS[v.op]) f = zeroFormat(f, sp.zeroAs)
            numFormats.push(f)
        })
        const sumCol = v => vals[v].op === 'sum' && vals[v].show === 'value' && vals[v].onTotals

        // ---- header rows ----
        const cells = [], rowKinds = [], rowLevels = [], labelIndents = [], formulas = [], headSpans = [], groups = []
        const blankRow = () => { const a = new Array(totalCols); for (let c = 0; c < totalCols; c++) a[c] = null; return a }
        const push = (row, kind, level) => { cells.push(row); rowKinds.push(kind); rowLevels.push(level); labelIndents.push(null); return cells.length - 1 }
        for (let r = 0; r < headRows; r++) push(blankRow(), 'head', 0)
        const lastHead = cells[headRows - 1]
        for (let c = 0; c < L; c++) {
            // a column with an outline / tabular field is named after it; a column of compact fields after all of them
            const ks = allCompact(c) ? inCol[c] : inCol[c].filter(k => forms[k] !== 'compact')
            lastHead[c] = ks.map(k => oneLine(sp.rows[k])).join(' / ')
        }
        onceVals.forEach((k, j) => { lastHead[L + j] = vals[k].label })
        if (C && VP) {
            for (let r = 0; r < headRows - 1; r++) if (r < C) cells[r][0] = oneLine(sp.cols[r])
            const sets = G + (totalCol ? 1 : 0)
            for (let si = 0; si < sets; si++) {
                const c0 = groupStart + si * VP
                if (si === G) {
                    cells[C - 1][c0] = 'Total'
                    if (VP > 1) headSpans.push({ r: C - 1, c: c0, span: VP })
                } else {
                    const cgp = colGroups[si]
                    if (C === 1) { cells[0][c0] = cgp.labels[0]; if (VP > 1) headSpans.push({ r: 0, c: c0, span: VP }) } else {
                        if (cgp.first) { cells[0][c0] = cgp.labels[0]; if (cgp.span * VP > 1) headSpans.push({ r: 0, c: c0, span: cgp.span * VP }) }
                        cells[1][c0] = cgp.labels[1]
                        if (VP > 1) headSpans.push({ r: 1, c: c0, span: VP })
                    }
                }
                if (VP > 1) perVals.forEach((k, j) => { cells[headRows - 1][c0 + j] = vals[k].label })
            }
        }

        // ---- body rows ----
        const indentOn = sp.indent === undefined ? true : sp.indent
        const ind = k => (indentOn ? depth[k] : 0)
        const cur = new Array(L), pending = new Array(L)
        function putValues(row, r, nd, isItem) {
            for (let c = L; c < totalCols; c++) {
                const s = colSlot[c], v = colValue[c]
                let x = nd.disp[s * V + v]
                if (x === undefined) x = null
                if (!isItem && !vals[v].onTotals) x = null
                if (isItem && nd.detail && x === null && NUMERIC_OPS[vals[v].op] && vals[v].show === 'value') {
                    // a detail row lists the cell as it is: text that is not a number stays visible
                    const i = nd.rows[0], raw = data[i][vals[v].ci]
                    if (usable(raw) && typeof raw !== 'number' && (colKinds[c] !== 'total') && (s === G || s === cg[i])) x = String(raw).trim()
                }
                row[c] = x
                if (sp.totalsAsFormulas && isItem && colKinds[c] === 'total' && x !== null && sumCol(v) && G <= MAX_SUM_ARGS && G > 0) {
                    const at = perVals.indexOf(v), cols = []
                    for (let g = 0; g < G; g++) cols.push(groupStart + g * VP + at)
                    formulas.push({ r: r, c: c, fn: 'sum', cols: cols })
                }
            }
        }
        function totalFormulas(r, r1, r2) {
            if (!sp.totalsAsFormulas || r2 < r1) return
            // (a cell with no data stays empty, like in the report without formulas)
            for (let c = L; c < totalCols; c++) if (sumCol(colValue[c]) && cells[r][c] !== null) formulas.push({ r: r, c: c, fn: 'subtotal', r1: r1, r2: r2 })
        }
        function setLabel(row, r, c, text, n) {
            row[c] = text
            if (n > 0 && text !== null && text !== undefined && text !== '') {
                if (!labelIndents[r]) labelIndents[r] = new Array(L).fill(0)
                labelIndents[r][c] = n
            }
        }
        // the label of row field k on row r: the columns on its left get the labels of the outer outline / tabular fields
        // (on the first row after they start, or on every row when they repeat)
        function putLabel(row, r, k, text, isTotal) {
            const at = fcol[k]
            for (let j = 0; j < at; j++) {
                const o = owner[j]
                const x = repeatOf(o) ? cur[j] : pending[j]
                if (x !== undefined && x !== null) setLabel(row, r, j, x, ind(o))
                if (!isTotal) pending[j] = undefined
            }
            setLabel(row, r, at, text, ind(k))
        }
        const itemText = (nd, k) => (forms[k] !== 'compact' && !nd.others && typeof nd.raw === 'number' ? nd.raw : nd.label)
        function emit(nodes, level) {
            const last = level === R - 1
            const field = sp.rows[level], form = forms[level], c = fcol[level]
            const sub = last ? 'none' : (sp.subtotals[field] === 'top' || sp.subtotals[field] === 'bottom' ? sp.subtotals[field] : 'none')
            const heading = form !== 'tabular'
            const blank = !last && sp.blankAfter[field] === true
            nodes.forEach(nd => {
                if (cells.length * totalCols > MAX_CELLS) throw tooBig(cells.length)
                if (last) {
                    const row = blankRow()
                    const r = push(row, 'item', level)
                    putLabel(row, r, level, itemText(nd, level), false)
                    putValues(row, r, nd, true)
                    return
                }
                let headRow = -1
                if (heading) {
                    const row = blankRow()
                    headRow = push(row, 'group' + (level + 1), level)
                    putLabel(row, headRow, level, nd.label, false)
                    if (sub === 'top') putValues(row, headRow, nd, false)
                    if (form === 'outline') { cur[c] = nd.label; pending[c] = undefined }
                } else {
                    const text = itemText(nd, level)
                    cur[c] = text; pending[c] = text
                }
                const start = cells.length
                emit(nd.children, level + 1)
                const end = cells.length - 1
                if (heading && sub === 'top') totalFormulas(headRow, start, end)
                let subRow = -1
                if (sub === 'bottom' || (!heading && sub === 'top')) {
                    const row = blankRow()
                    subRow = push(row, 'sub' + (level + 1), level)
                    putLabel(row, subRow, level, 'Total ' + nd.label, true)
                    putValues(row, subRow, nd, false)
                    totalFormulas(subRow, start, end)
                }
                // rows that +/- can fold: the items under a heading row, or above a subtotal row
                if (end >= start && (heading || subRow >= 0)) groups.push({ r1: start, r2: end, level: level, above: heading })
                if (blank) push(blankRow(), 'blank', level)
            })
        }
        let grandRow = -1
        const putGrand = () => {
            const row = blankRow()
            row[0] = 'Grand total'
            grandRow = push(row, 'grand', 0)
            putValues(row, grandRow, grand, false)
        }
        if (sp.grandTotal.rows === 'top') putGrand()
        const bodyStart = cells.length
        emit(grand.children, 0)
        const bodyEnd = cells.length - 1
        if (sp.grandTotal.rows === 'bottom') putGrand()
        if (grandRow >= 0) totalFormulas(grandRow, bodyStart, bodyEnd)
        if (cells.length * totalCols > MAX_CELLS) throw tooBig(cells.length)
        if (!n) warnings.push('The query result has no rows, so the report is empty.')
        else if (bodyEnd < bodyStart) warnings.push('Every row is hidden (zero rows are hidden, or Top N is too small).')

        return {
            cells: cells, numFormats: numFormats, rowKinds: rowKinds, rowLevels: rowLevels,
            indents: labelIndents.map(a => (a ? a[0] : 0)), labelIndents: labelIndents,
            colKinds: colKinds, colValue: colValue, colSlot: colSlot, forms: forms, colField: owner,
            groups: groups, groupRows: sp.groupRows,
            headRows: headRows, labelCols: L, headings: H, rowFields: R, rows: cells.length, cols: totalCols,
            headSpans: headSpans, formulas: formulas, warnings: warnings, valueNames: vals.map(v => v.label),
            sourceRows: n, itemRows: rowKinds.filter(k => k === 'item').length
        }
    }

    // The text of a total formula for a report whose top-left cell is at (top, left), both 1-based.
    function formulaText(f, top, left) {
        const col = c => E.colLetter(left + c)
        if (f.fn === 'sumh') return '=SUM(' + col(f.c1) + (top + f.r) + ':' + col(f.c2) + (top + f.r) + ')'
        if (f.fn === 'mul') return '=ROUND(' + col(f.a) + (top + f.r) + '*' + col(f.b) + (top + f.r) + ',2)'
        if (f.fn === 'range') return '=SUM(' + col(f.c) + (top + f.r1) + ':' + col(f.c) + (top + f.r2) + ')'
        if (f.fn === 'ref') return '=' + col(f.c) + (top + f.r1)
        if (f.fn === 'subtotal') return '=SUBTOTAL(9,' + col(f.c) + (top + f.r1) + ':' + col(f.c) + (top + f.r2) + ')'
        return '=SUM(' + f.cols.map(c => col(c) + (top + f.r)).join(',') + ')'
    }

    // ---------- style (shared with the PivotTable style object, q.pivotStyle) ----------

    const DEFAULT_STYLE = {
        base: 'none', font: '', size: '', border: 'thin', wrap: 'keep', widths: 'auto', labelWidth: '',
        header: { fill: '#DDEBF7', bold: true }, levels: [{ bold: true }, { bold: true }, {}],
        items: {}, band: {}, subtotal: { bold: true }, grand: { fill: '#DDEBF7', bold: true }, values: {}
    }
    const partSet = p => !!p && ['fill', 'color', 'bold', 'italic', 'underline'].some(k => p[k] !== undefined && p[k] !== '' && p[k] !== false)
    const isSet = v => !!v && v !== 'keep'

    function hasStyle(st) {
        if (!st) return false
        if (isSet(st.base) || isSet(st.border) || isSet(st.wrap) || isSet(st.widths) || st.font || st.size || st.labelWidth) return true
        const parts = [st.header, st.items, st.band, st.subtotal, st.grand, st.values].concat(st.levels || [])
        return parts.some(p => partSet(p) || (p && p.zeroDash))
    }

    // The style to use for a report: the query's own style, or a quiet default look.
    function styleFor(st) { return hasStyle(st) ? st : DEFAULT_STYLE }

    /*
     * Which cells get which part of the style: a list of boxes { r1, r2, c1, c2, part }
     * (0-based, inside the block), in the order to apply them. Later boxes win.
     */
    function stylePlan(rep, style) {
        const st = styleFor(style)
        const out = []
        const lastC = rep.cols - 1, L = rep.labelCols, n = rep.rows
        const lv = st.levels || []
        // the quiet default look: headings are bold, the innermost row field (the items) is plain
        const level = k => (st === DEFAULT_STYLE && k >= rep.rowFields - 1 && rep.rowFields > 1 ? null : lv[Math.min(k, lv.length - 1)])
        const kinds = rep.rowKinds
        // runs of rows with the same part
        const runs = (partOf, c1, c2) => {
            let start = -1, part = null
            for (let r = rep.headRows; r <= n; r++) {
                const p = r < n ? partOf(r) : null
                if (p !== part) {
                    if (part && partSet(part)) out.push({ r1: start, r2: r - 1, c1: c1, c2: c2, part: part })
                    start = r; part = p
                }
            }
        }
        // 1. item rows, every 2nd one banded
        const band = st.band && st.band.fill ? Object.assign({}, st.items || {}, { fill: st.band.fill }) : null
        const itemNo = []
        let k = 0
        for (let r = 0; r < n; r++) itemNo.push(kinds[r] === 'item' ? k++ : -1)
        runs(r => (itemNo[r] < 0 ? null : (band && itemNo[r] % 2 === 1 ? band : (st.items || null))), 0, lastC)
        // 2. the label cells of item rows: the style of their row field
        for (let c = 0; c < L; c++) {
            const p = level(rep.colField ? rep.colField[c] : (rep.headings === rep.rowFields ? rep.rowFields - 1 : rep.headings + c))
            if (partSet(p)) runs(r => (kinds[r] === 'item' ? p : null), c, c)
        }
        // 3. value cells
        if (st.values && L <= lastC) {
            const p = { fill: st.values.fill, color: st.values.color, bold: st.values.bold }
            if (partSet(p)) runs(r => (kinds[r] === 'item' || /^group/.test(kinds[r]) ? p : null), L, lastC)
        }
        // 4. heading rows, 5. subtotal and grand total rows
        runs(r => { const m = /^group(\d)$/.exec(kinds[r]); return m ? (level(+m[1] - 1) || null) : null }, 0, lastC)
        runs(r => (/^sub/.test(kinds[r]) ? (st.subtotal || null) : null), 0, lastC)
        runs(r => (kinds[r] === 'grand' ? (st.grand || null) : null), 0, lastC)
        // 6. header rows
        if (rep.headRows && partSet(st.header)) out.push({ r1: 0, r2: rep.headRows - 1, c1: 0, c2: lastC, part: st.header })
        return out
    }

    // ---------- a sensible start ----------

    function profile(table, i) {
        const fmt = (table.formats || [])[i]
        let filled = 0, nums = 0, codes = 0, ints = 0
        const set = new Set()
        const rows = table.rows, n = rows.length
        for (let r = 0; r < n; r++) {
            const v = rows[r][i]
            if (E.isBlank(v) || (typeof v === 'string' && v.trim() === '')) continue
            if (E.isErrorValue(v)) continue
            filled++
            if (set.size < 5000) set.add(E.normKey(v, false))
            if (typeof v === 'string' && /^\s*[-+]?0\d/.test(v)) { codes++; continue }
            const x = typeof v === 'boolean' ? null : E.parseNumberLoose(v)
            if (x !== null) { nums++; if (x === Math.floor(x)) ints++ }
        }
        return { filled: filled, nums: nums, codes: codes, ints: ints, distinct: set.size, date: E.looksDateFormat(fmt), numeric: filled > 0 && codes === 0 && nums >= filled * 0.8 }
    }

    const ID_RE = /(^|[^a-z])(id|no|nr|num|number|code|ref|item|index|key|year|month|week|day|date|level|floor|tel|phone|postcode|zip)\.?([^a-z]|$)/i
    const RATE_RE = /rate|price|unit\s*cost|harga|kadar/i
    const UNIT_RE = /^(unit|uom|units?\s*of\s*measure.*|unit\s*\(.*\))$/i
    const ITEM_RE = /desc|particular|butiran|item\s*name|^name$|product|work|material/i

    function defaultReport(table) {
        const cols = table.columns
        const n = table.rows.length
        const info = cols.map((c, i) => Object.assign({ name: c, short: oneLine(c), i: i }, profile(table, i)))
        const rows = [], values = [], fieldLayout = {}
        const used = {}
        const take = (list, f) => { if (!used[f.i]) { used[f.i] = 1; list.push(f.name) } }
        const texty = f => f.filled > 0 && !f.numeric && !f.date
        // 1. heading-like fields (Section, BQ Description, Trade ...), in the table's order
        const heads = info.filter(f => texty(f) && HEADING_RE.test(f.short)).slice(0, 3)
        heads.forEach(f => { take(rows, f); fieldLayout[f.name] = 'heading' })
        // 2. the item field: Description / Name ...
        const item = info.filter(f => !used[f.i] && texty(f) && ITEM_RE.test(f.short) && !UNIT_RE.test(f.short))[0]
        if (item) { take(rows, item); fieldLayout[item.name] = 'column' }
        // 3. no hint in the names: text fields with few different values, fewest first
        if (!rows.length) {
            const few = info.filter(f => texty(f) && f.distinct >= 1 && f.distinct <= Math.max(2, Math.min(50, Math.ceil(n / 2))) && !UNIT_RE.test(f.short))
                .sort((a, b) => a.distinct - b.distinct || a.i - b.i).slice(0, 3)
            few.forEach(f => take(rows, f))
        }
        if (!rows.length) {
            const any = info.filter(f => texty(f))[0] || info.filter(f => f.filled > 0 && (f.date || ID_RE.test(f.short)))[0] || info[0]
            if (any) take(rows, any)
        }
        // values: Unit and Rate as "same value", number fields as sums
        const unit = info.filter(f => !used[f.i] && texty(f) && UNIT_RE.test(f.short))[0]
        if (unit && rows.length) { used[unit.i] = 1; values.push({ column: unit.name, op: 'same', name: '', show: 'value' }) }
        info.forEach(f => {
            if (used[f.i] || !f.numeric || f.date || values.length >= 8) return
            if (RATE_RE.test(f.short)) { values.push({ column: f.name, op: 'same', name: '', show: 'value' }); return }
            if (ID_RE.test(f.short) && f.ints === f.nums) return // item numbers, codes, years: not for adding up
            values.push({ column: f.name, op: 'sum', name: '', show: 'value' })
        })
        if (!values.some(v => v.op === 'sum')) values.push({ column: '', op: 'rows', name: 'Count', show: 'value' })
        const subtotals = {}
        if (rows.length > 1) subtotals[rows[0]] = 'bottom'
        const mixed = heads.length > 0 && rows.length > heads.length
        return {
            rows: rows, cols: [], values: values,
            layout: mixed ? 'mixed' : 'outline',
            fieldLayout: mixed ? fieldLayout : {},
            repeatLabels: false, subtotals: subtotals, grandTotal: { rows: 'bottom', cols: true },
            order: {}, topN: {}, blanks: '(blank)', zeroAs: '0', hideZeroRows: false, detail: false, totalsAsFormulas: false
        }
    }

    // The operation a field gets when it is dropped into Values: numbers are added up, text (and rates) show "same value".
    function guessOp(table, column) {
        const i = E.findColumn(table.columns, column)
        if (i < 0) return 'sum'
        const f = profile(table, i)
        if (!f.numeric || f.date) return 'same'
        return RATE_RE.test(oneLine(column)) ? 'same' : 'sum'
    }

    // Does the table look like a Bill of Quantities (has Section / BQ Description / Trade ... fields)?
    function looksLikeBQ(columns) { return (columns || []).some(c => HEADING_RE.test(oneLine(c))) }

    // A BQ page (like the printed bill) with the columns found by their names.
    function bqPageReport(table) { return { layout: 'bq', bq: bqLib().guess(table), rows: [], cols: [], values: [] } }
    // Is this table a bill? It has a description, a quantity and a section or an item number.
    function isBill(table) {
        const g = bqLib().guess(table)
        return !!(g.desc && (g.qty || g.qtyCols.length || g.total) && (g.section || g.item))
    }

    // The classic BQ report: Section and BQ Description as headings, Description / Unit / Rate / Qty / Amount in columns.
    function bqReport(table) {
        const sp = defaultReport(table)
        const heads = sp.rows.filter(f => HEADING_RE.test(oneLine(f)))
        sp.fieldLayout = {}
        heads.forEach(f => { sp.fieldLayout[f] = 'heading' })
        sp.rows.forEach(f => { if (!sp.fieldLayout[f]) sp.fieldLayout[f] = 'column' })
        sp.layout = heads.length && heads.length < sp.rows.length ? 'mixed' : 'outline'
        sp.subtotals = {}
        if (sp.rows.length > 1) sp.subtotals[sp.rows[0]] = 'bottom'
        sp.grandTotal = { rows: 'bottom', cols: true }
        sp.order = {}
        sp.zeroAs = '-'
        return sp
    }

    // Drop settings of fields that are not in the spec any more (keeps the saved JSON small and tidy).
    function tidySpec(spec) {
        const sp = normalizeSpec(spec)
        const keep = {}
        sp.rows.concat(sp.cols).forEach(f => { keep[f] = 1 })
        ;['fieldLayout', 'fieldForm', 'repeat', 'blankAfter', 'subtotals', 'order', 'topN'].forEach(k => {
            const o = {}
            Object.keys(sp[k]).forEach(f => { if (keep[f] && sp[k][f] !== undefined && sp[k][f] !== null && sp[k][f] !== '') o[f] = sp[k][f] })
            sp[k] = o
        })
        return sp
    }

    PQ.report = {
        OPS, OP_HELP, SHOWS, LAYOUTS, FORMS, FORM_HELP, HEADING_RE, MAX_CELLS, MAX_COLS, MAX_ROW_FIELDS, MAX_COL_FIELDS, DEFAULT_STYLE,
        buildReport, normalizeSpec, tidySpec, valueLabel, headingCount, fieldForms, fieldPlaces, formulaText, formatValue, zeroFormat,
        stylePlan, styleFor, hasStyle, defaultReport, bqReport, bqPageReport, isBill, looksLikeBQ, guessOp
    }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.report
})(typeof window !== 'undefined' ? window : globalThis)
