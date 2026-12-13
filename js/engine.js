/*
 * Power Query Lite - core engine.
 * Pure data logic. No WPS calls here, so it can be tested in Node.
 *
 * A "table" is: { columns: [names], rows: [[values]], formats: [numberFormat or null] }
 */
(function (root) {
    'use strict'
    const PQ = root.PQ = root.PQ || {}

    // ---------- basic helpers ----------

    function colLetter(n) { // 1 -> A, 27 -> AA
        let s = ''
        while (n > 0) {
            const m = (n - 1) % 26
            s = String.fromCharCode(65 + m) + s
            n = Math.floor((n - 1) / 26)
        }
        return s
    }

    function colNumber(letters) { // A -> 1
        let n = 0
        letters = String(letters).toUpperCase()
        for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64)
        return n
    }

    function isBlank(v) { return v === null || v === undefined || v === '' }

    function err(msg) { return new Error(msg) }

    function cloneTable(t) {
        return { columns: t.columns.slice(), rows: t.rows.map(r => r.slice()), formats: t.formats.slice() }
    }

    function emptyTable() { return { columns: [], rows: [], formats: [] } }

    function findColumn(columns, name, exact) {
        if (name === null || name === undefined) return -1
        const n = String(name).trim()
        let i = columns.indexOf(n)
        if (i >= 0) return i
        const low = n.toLowerCase()
        for (i = 0; i < columns.length; i++) if (String(columns[i]).toLowerCase() === low) return i
        if (exact) return -1 // column matching in Append and new column names: as before
        // "PODIUM (Qty)" typed with a space also finds "PODIUM\n(Qty)": every run of white space counts as one space
        const flat = low.replace(/\s+/g, ' ')
        for (i = 0; i < columns.length; i++) if (String(columns[i]).trim().toLowerCase().replace(/\s+/g, ' ') === flat) return i
        return -1
    }

    function mustColumn(table, name, where) {
        if (isBlank(name) || String(name).trim() === '') throw err((where ? where + ': ' : '') + 'pick a column')
        const i = findColumn(table.columns, name)
        if (i < 0) throw noColumn(table.columns, name, (where ? where + ': ' : '') + 'column "' + name + '" not found')
        return i
    }

    // "column not found" error that knows the closest existing names (for the one-click fix)
    function noColumn(columns, name, msg) {
        const e = err(msg)
        e.code = 'nocolumn'
        e.column = String(name)
        e.suggest = closestColumns(columns, name, 3)
        return e
    }

    // ---------- column name matching (append / merge / error help) ----------

    // "PODIUM\n(Qty)" -> "podiumqty"
    function colKey(name) {
        return String(name === null || name === undefined ? '' : name).toLowerCase().replace(/[\s_\-.,:;()\[\]{}\/\\#'"`]+/g, '')
    }
    const SYNONYMS = [
        ['qty', 'quantity', 'quan', 'qnty', 'qtty'], ['desc', 'description', 'descr', 'details'], ['amt', 'amount'],
        ['no', 'number', 'num', 'nos', 'nbr'], ['uom', 'unit', 'units', 'unitofmeasure'], ['rate', 'unitrate', 'unitprice', 'price'],
        ['ref', 'reference', 'refno'], ['loc', 'location'], ['dept', 'department'], ['cat', 'category'], ['dt', 'date'],
        ['remark', 'remarks', 'note', 'notes', 'comment', 'comments'], ['id', 'code', 'itemcode', 'itemid'],
        ['item', 'itemno', 'itemnumber', 'itemnum', 'itemnbr'],
        ['total', 'sum', 'grandtotal'], ['name', 'title'], ['sect', 'section'], ['lvl', 'level', 'floor']
    ]
    function canonKey(key) {
        // word-level synonyms: replace each known word inside the key ("itemqty" -> "itemqty", "qty" -> "qty")
        for (let g = 0; g < SYNONYMS.length; g++) if (SYNONYMS[g].indexOf(key) >= 0) return SYNONYMS[g][0]
        if (key.length > 3 && /s$/.test(key)) return canonKey(key.slice(0, -1)) // plural
        return key
    }
    function editDistance(a, b) {
        if (a === b) return 0
        const m = a.length, n = b.length
        if (!m) return n
        if (!n) return m
        // with swapped neighbour letters as one edit ("Sectoin" -> "Section")
        let pp = null, prev = []
        for (let j = 0; j <= n; j++) prev.push(j)
        for (let i = 1; i <= m; i++) {
            const cur = [i]
            for (let j = 1; j <= n; j++) {
                let v = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1))
                if (pp && i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) v = Math.min(v, pp[j - 2] + 1)
                cur.push(v)
            }
            pp = prev
            prev = cur
        }
        return prev[n]
    }
    // "Item No" -> ['item', 'no']
    function nameWords(name) {
        return String(name === null || name === undefined ? '' : name).toLowerCase().split(/[^a-z0-9\u00c0-\uffff]+/).filter(Boolean)
    }
    const NUMBER_WORDS = ['no', 'number', 'num', 'nos', 'nbr']
    // "Item" and "Item No" (the same words, plus only a word like No / Number) are the same thing
    function sharedWords(a, b) {
        let wa = nameWords(a), wb = nameWords(b)
        if (wa.length > wb.length) { const x = wa; wa = wb; wb = x }
        if (!wa.length || wb.length !== wa.length + 1) return false
        const rest = wb.slice()
        for (let i = 0; i < wa.length; i++) {
            const k = rest.indexOf(wa[i])
            if (k < 0) return false
            rest.splice(k, 1)
        }
        return NUMBER_WORDS.indexOf(rest[0]) >= 0
    }
    // 0..1, 1 = same name after cleaning
    function nameSimilarity(a, b) {
        const ka = colKey(a), kb = colKey(b)
        if (!ka || !kb) return 0
        if (ka === kb) return 1
        if (sharedWords(a, b)) return 0.97 // a shared word beats a synonym ("item no" goes to "Item", not to "Code")
        if (canonKey(ka) === canonKey(kb)) return 0.95
        // small typing differences only ("Sectoin" = "Section"); short names must match exactly or by synonym
        if (Math.min(ka.length, kb.length) < 5) return 0
        const d = editDistance(ka, kb)
        const sim = 1 - d / Math.max(ka.length, kb.length)
        return sim >= 0.8 ? sim : sim * 0.5
    }
    function closestColumns(columns, name, n) { // looser than matching: only used to offer fixes
        return columns.map(c => {
            const a = colKey(c), b = colKey(name)
            const raw = a && b ? 1 - editDistance(a, b) / Math.max(a.length, b.length) : 0
            return { c: c, s: Math.max(raw, nameSimilarity(c, name)) }
        })
            .filter(x => x.s >= 0.5).sort((a, b) => b.s - a.s).slice(0, n || 3).map(x => x.c)
    }
    /*
     * For each column of "other", which column of "base" it should go into.
     * Returns [{ from, to, how }]: how = 'same' (same name), 'similar' (looks alike), 'position', 'new' (to = null).
     */
    function matchColumns(baseCols, otherCols, by) {
        const used = {}
        const res = otherCols.map(c => ({ from: c, to: null, how: 'new' }))
        if (by === 'position') {
            res.forEach((r, i) => { if (i < baseCols.length) { r.to = baseCols[i]; r.how = colKey(baseCols[i]) === colKey(r.from) ? 'same' : 'position' } })
            return res
        }
        res.forEach(r => {
            const i = findColumn(baseCols, r.from, true)
            if (i >= 0) { r.to = baseCols[i]; r.how = 'same'; used[i] = true }
        })
        if (by === 'name') return res
        // best similar pairs first
        const pairs = []
        res.forEach((r, k) => {
            if (r.to !== null) return
            baseCols.forEach((b, i) => {
                if (used[i]) return
                const sim = nameSimilarity(b, r.from)
                if (sim >= 0.8) pairs.push({ k: k, i: i, sim: sim })
            })
        })
        pairs.sort((a, b) => b.sim - a.sim)
        pairs.forEach(p => {
            if (used[p.i] || res[p.k].to !== null) return
            used[p.i] = true
            res[p.k].to = baseCols[p.i]
            res[p.k].how = 'similar'
        })
        return res
    }
    // Best guess for merge keys: a pair of matching column names, preferring id / code / no columns.
    function suggestJoinKeys(leftCols, rightCols) {
        let best = null
        leftCols.forEach(l => rightCols.forEach(r => {
            let sim = nameSimilarity(l, r)
            if (sim < 0.8) return
            if (/(^|[^a-z])(id|code|no|key|ref)([^a-z]|$)|id$|code$|no$/i.test(String(l))) sim += 0.5
            if (!best || sim > best.sim) best = { left: l, right: r, sim: sim }
        }))
        return best ? { left: best.left, right: best.right } : null
    }

    function uniqueName(existing, wanted) {
        let name = wanted, k = 2
        while (findColumn(existing, name, true) >= 0) name = wanted + '_' + (k++)
        return name
    }

    // Turn the first row into clean, unique header names.
    function makeHeaders(raw) {
        const out = []
        for (let i = 0; i < raw.length; i++) {
            let h = isBlank(raw[i]) ? 'Column' + (i + 1) : String(raw[i]).trim()
            if (h === '') h = 'Column' + (i + 1)
            out.push(uniqueName(out, h))
        }
        return out
    }

    // Build a table from a 2D array whose first row is the header row.
    function leadingBlankRows(data) {
        let k = 0
        while (k < data.length && (data[k] || []).every(isBlank)) k++
        return k
    }

    function tableFrom2D(data, formats) {
        if (!data || !data.length) return emptyTable()
        data = data.slice(leadingBlankRows(data)) // empty rows above the header are skipped
        if (!data.length) return emptyTable()
        let width = 0
        for (let r = 0; r < data.length; r++) if (data[r].length > width) width = data[r].length
        const rows = []
        for (let r = 1; r < data.length; r++) {
            const row = data[r].slice()
            while (row.length < width) row.push(null)
            for (let c = 0; c < width; c++) if (row[c] === undefined) row[c] = null
            rows.push(row)
        }
        // drop empty rows at the end
        while (rows.length && rows[rows.length - 1].every(isBlank)) rows.pop()
        const head = data[0].slice()
        while (head.length < width) head.push(null)
        // drop columns that have no header and no data
        const keep = []
        for (let c = 0; c < width; c++) {
            if (!isBlank(head[c])) { keep.push(c); continue }
            if (rows.some(r => !isBlank(r[c]))) keep.push(c)
        }
        const fm = formats || []
        return {
            columns: makeHeaders(keep.map(c => head[c])),
            rows: rows.map(r => keep.map(c => r[c])),
            formats: keep.map(c => fm[c] || null)
        }
    }

    // ---------- values: compare, keys, numbers ----------

    function toNum(v) {
        if (typeof v === 'number') return isFinite(v) ? v : null
        if (typeof v === 'boolean') return null
        if (typeof v === 'string') {
            const s = v.trim()
            if (s === '' || !/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return null
            return Number(s)
        }
        return null
    }

    // "2024-03-31" -> spreadsheet date serial number (so filters on date columns work)
    function isoDateToSerial(s) {
        const m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(String(s).trim())
        if (!m) return null
        const ms = Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)
        return Math.round(ms / 86400000)
    }

    function compare(a, b) {
        const ab = isBlank(a), bb = isBlank(b)
        if (ab && bb) return 0
        if (ab) return 1   // blanks go last
        if (bb) return -1
        const na = toNum(a), nb = toNum(b)
        if (na !== null && nb !== null) return na - nb
        const sa = String(a).toLowerCase(), sb = String(b).toLowerCase()
        return sa < sb ? -1 : sa > sb ? 1 : 0
    }

    function normKey(v, ignoreCase) {
        if (isBlank(v)) return ''
        let s = typeof v === 'number' ? String(v) : String(v).trim()
        const n = toNum(s)
        if (n !== null) s = String(n)          // "001" and 1 do not match, but "1.0" and 1 do
        if (typeof v === 'string' && /^0\d/.test(v.trim())) s = v.trim() // keep codes like 007 as text
        if (ignoreCase) s = s.toLowerCase()
        return s
    }

    function rowKey(row, idxs, ignoreCase) {
        let k = ''
        for (let i = 0; i < idxs.length; i++) k += (i ? '\u0001' : '') + normKey(row[idxs[i]], ignoreCase)
        return k
    }

    // ---------- formulas ----------

    // Skip a balanced [...] block starting at i (for structured refs like Table1[[#This Row],[A]]).
    function skipBrackets(f, i) {
        let depth = 0
        for (let j = i; j < f.length; j++) {
            if (f[j] === '[') depth++
            else if (f[j] === ']') { depth--; if (depth === 0) return j }
        }
        throw err('Formula has a "[" without a matching "]"')
    }

    /*
     * Replace [Column Name] (or [@Column Name]) with a cell reference such as C2.
     *   columns  - column names in the order they sit on the sheet
     *   startCol - sheet column number of the first table column (1 = A)
     *   row      - sheet row number to point at (the first data row)
     * Text inside "..." and '...' is left alone. Name[...] (structured refs) is left alone.
     */
    function translateFormula(formula, columns, startCol, row) {
        let f = String(formula === null || formula === undefined ? '' : formula).trim()
        if (!f || /^=\s*$/.test(f)) throw err('Formula is empty')
        if (f[0] !== '=') f = '=' + f
        let out = ''
        const used = []
        let i = 0
        while (i < f.length) {
            const ch = f[i]
            if (ch === '"' || ch === "'") {
                let j = i + 1
                while (j < f.length) {
                    if (f[j] === ch) { if (f[j + 1] === ch) { j += 2; continue } break }
                    j++
                }
                if (j >= f.length) throw err('Formula has an unclosed ' + ch)
                out += f.slice(i, j + 1)
                i = j + 1
                continue
            }
            if (ch === '[') {
                const prev = out.length ? out[out.length - 1] : ''
                if (/[A-Za-z0-9_.\]]/.test(prev)) { // structured / external reference: keep as typed
                    const j = skipBrackets(f, i)
                    out += f.slice(i, j + 1)
                    i = j + 1
                    continue
                }
                const j = f.indexOf(']', i + 1)
                if (j < 0) throw err('Formula has a "[" without a matching "]"')
                let name = f.slice(i + 1, j).trim()
                if (name[0] === '@') name = name.slice(1).trim()
                const idx = findColumn(columns, name)
                if (idx < 0) throw noColumn(columns, name, 'Unknown column [' + name + '] in formula')
                if (used.indexOf(columns[idx]) < 0) used.push(columns[idx])
                out += colLetter(startCol + idx) + row
                i = j + 1
                continue
            }
            out += ch
            i++
        }
        return out
    }

    // Column names a formula refers to (for checks and help text).
    function formulaColumns(formula, columns) {
        const res = []
        const re = /(^|[^A-Za-z0-9_.\]])\[@?([^\]]+)\]/g
        let m
        const f = String(formula || '').replace(/"(?:[^"]|"")*"/g, '""')
        while ((m = re.exec(f))) {
            const i = findColumn(columns, m[2].trim())
            if (i >= 0 && res.indexOf(columns[i]) < 0) res.push(columns[i])
        }
        return res
    }

    // ---------- source labels ----------

    function sourceLabel(spec) {
        if (!spec) return '(none)'
        switch (spec.type) {
            case 'range': return (spec.sheet || '?') + (spec.address ? '!' + spec.address : '')
            case 'table': return spec.name || '?'
            case 'name': return spec.name || '?'
            case 'query': return 'Query: ' + (spec.name || '?')
            case 'csv': return 'CSV: ' + (fileBase(spec.path) || '?')
            case 'file': {
                const it = spec.item || {}
                const inner = it.type === 'table' || it.type === 'name' ? it.name : (it.sheet ? it.sheet + (it.address ? '!' + it.address : '') : '')
                return 'File: ' + (fileBase(spec.path) || '?') + (inner ? ' > ' + inner : '')
            }
        }
        return '?'
    }

    function fileBase(path) { return String(path || '').replace(/^.*[\\\/]/, '') }

    function sourceShortName(spec) {
        if (!spec) return 'Table'
        if (spec.type === 'csv' || spec.type === 'file') return fileBase(spec.path).replace(/\.[^.]*$/, '') || 'File'
        if (spec.type === 'range') return spec.sheet || 'Table'
        return spec.name || 'Table'
    }

    // ---------- steps ----------

    const STEP_LABELS = {
        append: 'Append tables',
        merge: 'Merge (join)',
        compare: 'Compare tables', window: 'Running total / rank', validate: 'Check rules', cleannames: 'Clean column names',
        custom: 'Custom column',
        select: 'Choose columns',
        rename: 'Rename column',
        filter: 'Filter rows',
        sort: 'Sort rows',
        dedupe: 'Remove duplicates',
        pivot: 'Pivot column',
        unpivot: 'Unpivot columns',
        promote: 'Use first row as headers',
        demote: 'Use headers as first row',
        skiptop: 'Remove top rows',
        rowcalc: 'Sum across columns',
        groupby: 'Group by',
        replace: 'Replace values',
        fill: 'Fill down / up',
        split: 'Split column',
        combine: 'Merge columns',
        text: 'Format text',
        changetype: 'Change type',
        extract: 'Extract text',
        math: 'Round / number math',
        removecols: 'Remove columns',
        removeblank: 'Remove blank rows',
        keeprows: 'Keep rows',
        transpose: 'Transpose',
        index: 'Index column',
        numformat: 'Format cells',
        errors: 'Remove / replace errors',
        conditional: 'If / then column'
    }

    // "Sum across columns" operations -> spreadsheet function
    const ROW_OPS = { sum: 'SUM', average: 'AVERAGE', min: 'MIN', max: 'MAX', count: 'COUNT', product: 'PRODUCT' }
    const ROW_OP_LABELS = { sum: 'Sum', average: 'Average', min: 'Minimum', max: 'Maximum', count: 'Count numbers', product: 'Multiply (product)' }

    const AGGS = {
        sum: 'Sum', count: 'Count (non-blank)', countdistinct: 'Count distinct', avg: 'Average',
        min: 'Minimum', max: 'Maximum', first: 'First value (no math)', join: 'Join text (a, b, c)'
    }

    const JOIN_KINDS = {
        left: 'Left outer (all from first, matching from second)',
        inner: 'Inner (only matching rows)',
        right: 'Right outer (all from second, matching from first)',
        full: 'Full outer (all rows from both)',
        leftanti: 'Left anti (rows only in first)',
        rightanti: 'Right anti (rows only in second)'
    }

    const FILTER_OPS = {
        eq: 'equals', ne: 'does not equal', gt: 'is greater than', ge: 'is greater than or equal to',
        lt: 'is less than', le: 'is less than or equal to', contains: 'contains', notcontains: 'does not contain',
        begins: 'begins with', notbegins: 'does not begin with', ends: 'ends with', notends: 'does not end with', blank: 'is blank', notblank: 'is not blank'
    }

    function stepSummary(step) {
        const s = step || {}
        switch (s.type) {
            case 'append': return 'Append ' + ((s.sources || []).map(sourceShortName).join(', ') || '(nothing yet)')
            case 'merge': return 'Merge with ' + sourceShortName(s.source) + ' (' + (s.kind || 'left') + ')'
            case 'compare': case 'window': case 'validate': case 'cleannames': return stepSummary21(s)
            case 'custom': return 'Add "' + (s.name || '?') + '" ' + (s.formula || '')
            case 'select': return 'Keep ' + (s.columns || []).length + ' column(s)'
            case 'rename': return 'Rename "' + (s.from || '?') + '" to "' + (s.to || '?') + '"'
            case 'filter': return filterSummary(s)
            case 'sort': return sortSummary(s)
            case 'dedupe': return 'Remove duplicates' + ((s.columns || []).length ? ' by ' + s.columns.join(', ') : '')
            case 'pivot': return 'Values of ' + (s.column || '?') + ' become columns, ' + (AGGS[s.agg] || s.agg || 'Sum') + ' of ' + (s.values || '?')
            case 'promote': return 'Row 1 becomes the column names'
            case 'demote': return 'Column names go back into row 1'
            case 'rowcalc': return '"' + (s.name || '?') + '" = ' + (ROW_OP_LABELS[s.op] || 'Sum') + ' of ' + ((s.columns || []).join(', ') || '(no columns)')
            case 'skiptop': return 'Remove the first ' + (s.count || 0) + ' row(s)'
            case 'unpivot': return (s.mode === 'other' ? 'Keep ' : 'Unpivot ') + ((s.columns || []).join(', ') || '(no columns)') +
                (s.mode === 'other' ? ', unpivot the rest' : '')
            case 'groupby': return 'By ' + ((s.groupBy || []).join(', ') || '(whole table)') + ': ' +
                ((s.aggs || []).map(a => String(a.name || '').trim() || groupAggName(a)).join(', ') || '(nothing)') +
                ((s.keep || []).length ? ', keep ' + s.keep.length + ' other column(s)' : '')
            case 'replace': return (s.match === 'part' ? 'Replace text ' : 'Replace ') +
                (isBlank(s.find) || s.find === '' ? 'blanks' : JSON.stringify(String(s.find))) + ' with ' +
                (isBlank(s.replace) || s.replace === '' ? 'blank' : JSON.stringify(String(s.replace))) + ' in ' + listShort(s.columns)
            case 'fill': return 'Fill ' + (s.direction === 'up' ? 'up' : 'down') + ' ' + listShort(s.columns)
            case 'split': {
                const n = s.chars === undefined || s.chars === '' ? '?' : s.chars
                const how = s.by === 'chars' ?
                    (s.at === 'first' ? ' after the first ' + n + ' characters' : s.at === 'last' ? ' before the last ' + n + ' characters' : ' every ' + n + ' characters') :
                    (s.at === 'first' ? ' at the first ' : s.at === 'last' ? ' at the last ' : ' by ') + delimLabel(s.delimiter)
                return 'Split ' + (s.column || '?') + how + (s.into === 'rows' ? ' into rows' : '')
            }
            case 'combine': return 'Merge ' + listShort(s.columns) + ' into "' + (s.name || 'Merged') + '"'
            case 'text': return (TEXT_OPS[s.op] || s.op || '?').replace(/ \(.*\)$/, '') +
                (s.op === 'prefix' || s.op === 'suffix' ? ' "' + (s.value || '') + '"' : '') + ': ' + listShort(s.columns)
            case 'changetype': return listShort(s.columns) + ' to ' + (TYPES[s.to] || '?')
            case 'extract': return (EXTRACT_OPS[s.op] || '?') + ' of ' + (s.column || '?') +
                (s.newColumn === false ? '' : ' as "' + (s.name || 'Extracted') + '"')
            case 'math': return (MATH_OPS[s.op] || '?').replace(/ \(.*\)$/, '') + (s.op === 'abs' ? '' : ' ' + (isBlank(s.value) ? '' : s.value)) +
                (s.op === 'round' || s.op === 'roundup' || s.op === 'rounddown' ? ' decimals' : '') + ': ' + listShort(s.columns)
            case 'removecols': return 'Remove ' + listShort(s.columns)
            case 'removeblank': return 'Remove rows where ' + ((s.columns || []).length ? listShort(s.columns) + ' are' : 'all cells are') + ' blank'
            case 'keeprows': return (KEEP_MODES[s.mode] || '?') + ': ' + (s.mode === 'range' ? (s.count || 0) + ' from row ' + (s.start || '?') : (s.count || 0))
            case 'transpose': return s.useNames === false ? 'Rows become columns' : 'Rows become columns (keep names)'
            case 'numformat': return listShort(s.columns) + ' as ' + (NUM_CATS[s.category || 'general'] || '?') +
                ((s.category || 'general') === 'general' ? '' : ' (' + (function () { try { return numFormatCode(s) } catch (e) { return '?' } })() + ')')
            case 'errors': return (s.mode === 'replace' ? 'Replace errors with ' + JSON.stringify(isBlank(s.value) ? '' : String(s.value)) : 'Remove rows with errors') +
                ' in ' + ((s.columns || []).length ? listShort(s.columns) : 'any column')
            case 'conditional': {
                const r0 = (s.rules || [])[0] || {}
                return '"' + (s.name || '?') + '" = if ' + (r0.column || '?') + ' ' + (FILTER_OPS[r0.op] || r0.op || '') +
                    (r0.op === 'blank' || r0.op === 'notblank' ? '' : ' ' + (r0.valueCol ? '[' + (r0.value || '?') + ']' : JSON.stringify(isBlank(r0.value) ? '' : String(r0.value)))) +
                    ' then ' + (r0.outputCol ? '[' + (r0.output || '?') + ']' : JSON.stringify(isBlank(r0.output) ? '' : String(r0.output))) +
                    ((s.rules || []).length > 1 ? ' (+' + (s.rules.length - 1) + ' more)' : '') + ' else ' +
                    (s.elseCol ? '[' + (s.elseValue || '?') + ']' : JSON.stringify(isBlank(s.elseValue) ? '' : String(s.elseValue)))
            }
            case 'index': return '"' + (s.name || 'Index') + '" = ' + (s.start === undefined || s.start === '' ? 1 : s.start) + ', ' +
                (s.step === undefined || s.step === '' ? 1 : s.step) + '…'
        }
        return s.type || '?'
    }

    function listShort(cols) {
        cols = cols || []
        if (!cols.length) return '(no columns)'
        return cols.length > 3 ? cols.slice(0, 3).join(', ') + ' +' + (cols.length - 3) : cols.join(', ')
    }

    function delimLabel(d) {
        if (d === '\n') return 'line break'
        if (d === '\t') return 'tab'
        if (d === ' ') return 'space'
        return JSON.stringify(isBlank(d) ? '' : String(d))
    }

    function newStep(type) {
        switch (type) {
            case 'append': return { type: 'append', sources: [], sourceColumn: '', matchBy: 'smart', maps: [] }
            case 'merge': return { type: 'merge', source: null, kind: 'left', leftKeys: [''], rightKeys: [''], columns: null, prefix: '', ignoreCase: false }
            case 'compare': case 'window': case 'validate': case 'cleannames': return newStep21(type)
            case 'custom': return { type: 'custom', name: 'Custom', formula: '=', format: '', asValues: false }
            case 'select': return { type: 'select', columns: null }
            case 'rename': return { type: 'rename', from: '', to: '' }
            case 'filter': return { type: 'filter', column: '', op: 'eq', value: '' }
            case 'sort': return { type: 'sort', column: '', desc: false }
            case 'dedupe': return { type: 'dedupe', columns: [] }
            case 'pivot': return { type: 'pivot', column: '', values: '', agg: 'sum', groupBy: null }
            case 'promote': return { type: 'promote' }
            case 'demote': return { type: 'demote' }
            case 'skiptop': return { type: 'skiptop', count: 1 }
            case 'rowcalc': return { type: 'rowcalc', name: 'Total', op: 'sum', columns: [], format: '', asValues: false }
            case 'unpivot': return { type: 'unpivot', mode: 'other', columns: [], attrName: 'Attribute', valueName: 'Value', skipBlank: true }
            case 'groupby': return { type: 'groupby', groupBy: [], aggs: [{ name: '', op: 'sum', column: '' }] }
            case 'replace': return { type: 'replace', columns: [], find: '', replace: '', match: 'whole', ignoreCase: false }
            case 'fill': return { type: 'fill', columns: [], direction: 'down' }
            case 'split': return { type: 'split', column: '', by: 'delimiter', delimiter: ',', at: 'each', chars: 3, into: 'columns', trim: true }
            case 'combine': return { type: 'combine', columns: [], separator: ' ', name: 'Merged', keepOriginal: false, skipBlank: true }
            case 'text': return { type: 'text', columns: [], op: 'trim', value: '' }
            case 'changetype': return { type: 'changetype', columns: [], to: 'number', dateOrder: 'dmy', onError: 'keep' }
            case 'extract': return { type: 'extract', column: '', op: 'first', count: 3, start: 1, delimiter: '-', delimiter2: '', lastMatch: false, newColumn: true, name: 'Extracted' }
            case 'math': return { type: 'math', columns: [], op: 'round', value: '2' }
            case 'removecols': return { type: 'removecols', columns: [] }
            case 'removeblank': return { type: 'removeblank', columns: [] }
            case 'keeprows': return { type: 'keeprows', mode: 'top', count: 10, start: 1 }
            case 'transpose': return { type: 'transpose', useNames: true }
            case 'errors': return { type: 'errors', columns: [], mode: 'remove', value: '' }
            case 'conditional': return { type: 'conditional', name: 'Result', rules: [{ column: '', op: 'eq', value: '', valueCol: false, output: '', outputCol: false }], elseValue: '', elseCol: false }
            case 'index': return { type: 'index', name: 'Index', start: 1, step: 1, position: 'first' }
            case 'numformat': return { type: 'numformat', columns: [], category: 'number', decimals: 2, thousands: true, negative: 'minus', symbol: 'RM', code: '', digits: 5, custom: '', dateOrder: 'dmy' }
        }
        throw err('Unknown step type: ' + type)
    }

    /*
     * Append: rows of other tables go under this one.
     *   s.matchBy: 'name' (same names only) | 'smart' (also names that look alike: "Qty" = "QTY " = "Quantity") | 'position'
     *   s.maps[k]: [{ from, to, skip }] fixes chosen by hand for source k (to '' = add as a new column)
     */
    function appendPlan(baseCols, otherCols, by, fixes) {
        const plan = matchColumns(baseCols, otherCols, by || 'name')
        ;(fixes || []).forEach(f => {
            if (!f) return
            const k = findColumn(otherCols, f.from)
            if (k < 0) return
            if (f.skip) { plan[k].to = null; plan[k].how = 'skip'; return }
            const to = isBlank(f.to) ? '' : String(f.to).trim()
            if (!to) { plan[k].to = null; plan[k].how = 'new'; return }
            plan[k].to = to
            plan[k].how = 'hand'
        })
        return plan
    }

    function stepAppend(t, s, ctx) {
        const sources = s.sources || []
        if (!sources.length) throw err('Append: pick at least one table to add')
        const out = cloneTable(t)
        const tagCol = s.sourceColumn ? String(s.sourceColumn).trim() : ''
        const parts = [{ table: t, label: s.baseLabel || 'Base' }]
        sources.forEach(spec => parts.push({ table: ctx.resolveSource(spec), label: sourceShortName(spec) }))
        const maps = []
        for (let p = 1; p < parts.length; p++) {
            const pt = parts[p].table
            const plan = appendPlan(out.columns.slice(), pt.columns, s.matchBy, (s.maps || [])[p - 1])
            maps.push(plan.map((m, i) => {
                if (m.how === 'skip') return -1
                let k = m.to === null ? -1 : findColumn(out.columns, m.to)
                if (k < 0) { // a new column
                    k = out.columns.length
                    out.columns.push(m.to === null ? uniqueName(out.columns, pt.columns[i]) : m.to)
                    out.formats.push(pt.formats[i] || null)
                    out.rows.forEach(r => r.push(null))
                } else if (!out.formats[k] && pt.formats[i]) out.formats[k] = pt.formats[i]
                return k
            }))
        }
        for (let p = 1; p < parts.length; p++) {
            const target = maps[p - 1]
            parts[p].table.rows.forEach(r => {
                const row = out.columns.map(() => null)
                target.forEach((k, i) => { if (k >= 0 && (row[k] === null || isBlank(row[k]))) row[k] = r[i] === undefined ? null : r[i] })
                out.rows.push(row)
            })
        }
        if (tagCol) {
            const name = uniqueName(out.columns, tagCol)
            out.columns.push(name)
            out.formats.push(null)
            let r = 0
            parts.forEach(p => { for (let k = 0; k < p.table.rows.length; k++) out.rows[r++].push(p.label) })
        }
        return out
    }

    function stepMerge(left, s, ctx) {
        if (!s.source) throw err('Merge: pick the second table')
        const right = ctx.resolveSource(s.source)
        const lk = (s.leftKeys || []).filter(k => !isBlank(k))
        const rk = (s.rightKeys || []).filter(k => !isBlank(k))
        if (!lk.length || lk.length !== rk.length) throw err('Merge: pick matching key columns for both tables')
        const li = lk.map(k => mustColumn(left, k, 'Merge (first table)'))
        const ri = rk.map(k => mustColumn(right, k, 'Merge (second table)'))
        const kind = s.kind || 'left'
        if (!JOIN_KINDS[kind]) throw err('Merge: unknown join kind ' + kind)

        // which columns of the second table to bring in
        let pick
        if (kind === 'leftanti') pick = []
        else if (Array.isArray(s.columns)) pick = s.columns.map(c => mustColumn(right, c, 'Merge (second table)'))
        else pick = right.columns.map((c, i) => i).filter(i => ri.indexOf(i) < 0)

        const prefix = s.prefix ? String(s.prefix) : ''
        const columns = left.columns.slice()
        const fallback = sourceShortName(s.source) + '.'
        pick.forEach(i => {
            let name = prefix + right.columns[i]
            if (!prefix && findColumn(columns, name) >= 0) name = fallback + right.columns[i]
            columns.push(uniqueName(columns, name))
        })
        const formats = left.formats.concat(pick.map(i => right.formats[i] || null))
        const blankRight = pick.map(() => null)
        const ic = !!s.ignoreCase
        const rows = []

        function leftFromRight(rrow) { // blank left row with key columns filled from the right row
            const row = left.columns.map(() => null)
            li.forEach((L, k) => { row[L] = rrow[ri[k]] })
            return row
        }
        function rightPart(rrow) { return pick.map(i => rrow[i]) }

        if (kind === 'right' || kind === 'rightanti') {
            const lmap = new Map()
            left.rows.forEach(r => {
                const k = rowKey(r, li, ic)
                if (!lmap.has(k)) lmap.set(k, [])
                lmap.get(k).push(r)
            })
            right.rows.forEach(rr => {
                const m = lmap.get(rowKey(rr, ri, ic))
                if (m) { if (kind === 'right') m.forEach(lr => rows.push(lr.concat(rightPart(rr)))) }
                else rows.push(leftFromRight(rr).concat(rightPart(rr)))
            })
        } else {
            const rmap = new Map()
            right.rows.forEach((r, idx) => {
                const k = rowKey(r, ri, ic)
                if (!rmap.has(k)) rmap.set(k, [])
                rmap.get(k).push(idx)
            })
            const used = new Set()
            left.rows.forEach(lr => {
                const m = rmap.get(rowKey(lr, li, ic))
                if (m) {
                    if (kind === 'leftanti') return
                    m.forEach(idx => { used.add(idx); rows.push(lr.concat(rightPart(right.rows[idx]))) })
                } else if (kind !== 'inner') {
                    rows.push(lr.concat(blankRight))
                }
            })
            if (kind === 'full') {
                right.rows.forEach((rr, idx) => { if (!used.has(idx)) rows.push(leftFromRight(rr).concat(rightPart(rr))) })
            }
        }
        return { columns, rows, formats }
    }

    function checkCustom(t, s) {
        const name = String(s.name || '').trim()
        if (!name) throw err('Custom column: give the new column a name')
        if (findColumn(t.columns, name) >= 0) throw err('Custom column: a column named "' + name + '" already exists')
        translateFormula(s.formula, t.columns, 1, 2) // throws on bad column names
        return name
    }

    function stepCustom(t, s, ctx) {
        const name = checkCustom(t, s)
        const values = t.rows.length ? ctx.evalFormula(t, s.formula) : []
        const out = cloneTable(t)
        out.columns.push(name)
        out.formats.push(s.format || null)
        out.rows.forEach((r, i) => r.push(values[i] === undefined ? null : values[i]))
        return out
    }

    function stepSelect(t, s) {
        if (!Array.isArray(s.columns)) return cloneTable(t)
        if (!s.columns.length) throw err('Choose columns: keep at least one column')
        const idx = s.columns.map(c => mustColumn(t, c, 'Choose columns'))
        return {
            columns: idx.map(i => t.columns[i]),
            rows: t.rows.map(r => idx.map(i => r[i])),
            formats: idx.map(i => t.formats[i])
        }
    }

    function stepRename(t, s) {
        const i = mustColumn(t, s.from, 'Rename')
        const to = String(s.to || '').trim()
        if (!to) throw err('Rename: type the new name')
        const j = findColumn(t.columns, to)
        if (j >= 0 && j !== i) throw err('Rename: a column named "' + to + '" already exists')
        const out = cloneTable(t)
        out.columns[i] = to
        return out
    }

    // "Filter rows" has more conditions than "If / then": a list of values, and two values
    const FILTER_OPS_ALL = {}
    ;['eq', 'ne', 'in', 'notin', 'gt', 'ge', 'lt', 'le', 'between', 'contains', 'notcontains', 'begins', 'notbegins', 'ends', 'notends', 'blank', 'notblank']
        .forEach(k => { FILTER_OPS_ALL[k] = FILTER_OPS[k] || { in: 'is one of', notin: 'is not one of', between: 'is between' }[k] })
    // conditions that say "not": with "any column" they must hold for every column
    const FILTER_NEG = { ne: 1, notin: 1, notcontains: 1, notbegins: 1, notends: 1, notblank: 1 }

    // How a value is matched in a list ("is one of"), the same way as "equals": case ignored, numbers by value, blank = ''.
    function listKey(v) {
        if (isBlank(v)) return 'b'
        const n = toNum(v)
        return n !== null ? 'n:' + n : 's:' + String(v).toLowerCase()
    }

    /*
     * One condition as a function of a cell value.
     *   fmt   - number format of the column: on a date column a typed date (31/12/2024, 31-Dec-2024, 2024-12-31) is understood
     *   extra - { value2 } for "between", { values } for "is one of"
     */
    function makeFilterTest(op, target, fmt, extra) {
        extra = extra || {}
        op = op || 'eq'
        if (op === 'blank') return v => isBlank(v)
        if (op === 'notblank') return v => !isBlank(v)
        const dateCol = looksDateFormat(fmt)
        if (op === 'in' || op === 'notin') {
            const set = new Set()
            ;(Array.isArray(extra.values) ? extra.values : []).forEach(x => {
                set.add(listKey(x))
                if (dateCol && typeof x === 'string' && toNum(x) === null) { const d = parseDate(x, 'dmy'); if (d !== null) set.add('n:' + d) }
            })
            const want = op === 'in'
            return v => set.has(listKey(v)) === want
        }
        if (op === 'between') {
            const none = x => isBlank(x) || String(x).trim() === ''
            const lo = none(target) ? null : makeFilterTest('ge', target, fmt), hi = none(extra.value2) ? null : makeFilterTest('le', extra.value2, fmt)
            return v => !isBlank(v) && (!lo || lo(v)) && (!hi || hi(v))
        }
        const st = isBlank(target) ? '' : String(target).toLowerCase()
        const low = v => (isBlank(v) ? '' : String(v).toLowerCase())
        const ends = v => { const sv = low(v); return st.length <= sv.length && sv.slice(sv.length - st.length) === st }
        switch (op) {
            case 'contains': return v => low(v).indexOf(st) >= 0
            case 'notcontains': return v => low(v).indexOf(st) < 0
            case 'begins': return v => low(v).indexOf(st) === 0
            case 'notbegins': return v => low(v).indexOf(st) !== 0
            case 'ends': return ends
            case 'notends': return v => !ends(v)
        }
        if (!{ eq: 1, ne: 1, gt: 1, ge: 1, lt: 1, le: 1 }[op]) throw err('Filter: unknown condition ' + op)
        const tBlank = isBlank(target)
        // a typed date: any usual way on a date column (day first), yyyy-mm-dd on other number columns
        let ser = null
        if (!tBlank && toNum(target) === null) ser = dateCol ? parseDate(target, 'dmy') : isoDateToSerial(target)
        return v => {
            const vb = isBlank(v)
            let c
            if (vb || tBlank) c = (vb && tBlank) ? 0 : (vb ? -1 : 1)
            else {
                let vv = v, tv = target
                if (ser !== null) {
                    if (typeof v === 'number') { tv = ser; if (dateCol) vv = Math.floor(v) } // a time of day is ignored
                    else if (dateCol && typeof v === 'string') { const pv = parseDate(v, 'dmy'); if (pv !== null) { vv = pv; tv = ser } }
                }
                c = compare(vv, tv)
            }
            switch (op) {
                case 'eq': return c === 0
                case 'ne': return c !== 0
                case 'gt': return !vb && c > 0
                case 'ge': return !vb && c >= 0
                case 'lt': return !vb && c < 0
            }
            return !vb && c <= 0
        }
    }

    function filterTest(v, op, target, fmt, extra) { return makeFilterTest(op, target, fmt, extra)(v) }

    /*
     * Filter: { column, op, value, value2, values, more: [{ join: 'and' | 'or', op, value, value2, values }] }
     *   column '*' = any column (a "not" condition must then hold for every column).
     *   More conditions are added from the top: (first AND / OR second) AND / OR third.
     */
    function stepFilter(t, s) {
        const any = s.column === '*'
        const idx = any ? t.columns.map((c, i) => i) : [mustColumn(t, s.column, 'Filter')]
        const conds = [s].concat((s.more || []).filter(m => m && m.op))
        const tests = conds.map((c, k) => {
            const op = c.op || 'eq'
            const fns = idx.map(i => makeFilterTest(op, c.value, t.formats[i], c))
            const neg = !!FILTER_NEG[op], i0 = idx[0], f0 = fns[0]
            return {
                or: k > 0 && c.join === 'or',
                fn: !any ? r => f0(r[i0]) : r => {
                    for (let j = 0; j < fns.length; j++) { const ok = fns[j](r[idx[j]]); if (neg ? !ok : ok) return !neg }
                    return neg
                }
            }
        })
        const rows = []
        t.rows.forEach(r => {
            let ok = tests[0].fn(r)
            for (let k = 1; k < tests.length; k++) ok = tests[k].or ? (ok || tests[k].fn(r)) : (ok && tests[k].fn(r))
            if (ok) rows.push(r.slice())
        })
        return { columns: t.columns.slice(), rows: rows, formats: t.formats.slice() }
    }

    function filterCondText(c) {
        const op = c.op || 'eq', label = FILTER_OPS_ALL[op] || op
        const q = v => JSON.stringify(v === undefined || v === null ? '' : v)
        if (op === 'blank' || op === 'notblank') return label
        if (op === 'in' || op === 'notin') {
            const vals = (Array.isArray(c.values) ? c.values : []).map(v => (isBlank(v) ? '(blank)' : String(v)))
            return label + ' ' + (vals.length > 3 ? vals.slice(0, 3).join(', ') + ' +' + (vals.length - 3) : vals.join(', ') || '(nothing ticked)')
        }
        if (op === 'between') return label + ' ' + q(c.value) + ' and ' + q(c.value2)
        return label + ' ' + q(c.value)
    }
    function filterSummary(s) {
        return 'Keep rows where ' + (s.column === '*' ? 'any column' : (s.column || '?')) + ' ' + filterCondText(s) +
            (s.more || []).filter(m => m && m.op).map(m => (m.join === 'or' ? ' or ' : ' and ') + filterCondText(m)).join('')
    }

    // The different values of a column with how many rows have each (for the tick list of "is one of"). Sorted, blank first.
    function distinctValues(t, col, max) {
        const i = findColumn(t.columns, col)
        const map = new Map()
        if (i < 0) return { values: [], total: 0 }
        t.rows.forEach(r => {
            const k = listKey(r[i])
            const e = map.get(k)
            if (e) e.count++; else map.set(k, { value: isBlank(r[i]) ? '' : r[i], count: 1 })
        })
        const list = Array.from(map.values())
        list.sort((a, b) => (isBlank(a.value) ? (isBlank(b.value) ? 0 : -1) : isBlank(b.value) ? 1 : sortCompare(a.value, b.value)))
        return { values: max && list.length > max ? list.slice(0, max) : list, total: list.length }
    }

    /*
     * Sort order for cells of mixed kinds: numbers and numeric text first (smallest to largest), then text (A-Z, case ignored),
     * then FALSE / TRUE; blank cells are always last (also for Z-A). "compare" above is kept for filters and merges.
     */
    function sortClass(v) {
        if (isBlank(v)) return 3
        if (typeof v === 'boolean') return 2
        return toNum(v) !== null ? 0 : 1
    }
    function sortValue(v, cls) { return cls === 0 ? toNum(v) : cls === 2 ? (v ? 1 : 0) : cls === 1 ? String(v).toLowerCase() : 0 }
    function sortCompare(a, b, desc) {
        const ca = sortClass(a), cb = sortClass(b)
        if (ca === 3 || cb === 3) return ca === cb ? 0 : (ca === 3 ? 1 : -1)
        let c = ca - cb
        if (!c) { const x = sortValue(a, ca), y = sortValue(b, cb); c = x < y ? -1 : x > y ? 1 : 0 }
        return desc ? -c : c
    }

    // Sort: { column, desc, more: [{ column, desc }] } - "more" are the 2nd, 3rd ... sort levels. Rows that are equal keep their order.
    function stepSort(t, s) {
        const levels = [{ column: s.column, desc: s.desc }].concat((s.more || []).filter(m => m && !isBlank(m.column)))
        const plan = levels.map((l, k) => {
            const i = mustColumn(t, l.column, k ? 'Sort (level ' + (k + 1) + ')' : 'Sort')
            const cls = new Array(t.rows.length), key = new Array(t.rows.length)
            t.rows.forEach((r, n) => { cls[n] = sortClass(r[i]); key[n] = sortValue(r[i], cls[n]) })
            return { cls: cls, key: key, desc: !!l.desc }
        })
        const idx = t.rows.map((r, k) => k)
        idx.sort((a, b) => {
            for (let k = 0; k < plan.length; k++) {
                const p = plan[k], ca = p.cls[a], cb = p.cls[b]
                if (ca === 3 || cb === 3) { if (ca === cb) continue; return ca === 3 ? 1 : -1 } // blanks always last
                let c = ca - cb
                if (!c) { const x = p.key[a], y = p.key[b]; c = x < y ? -1 : x > y ? 1 : 0 }
                if (c) return p.desc ? -c : c
            }
            return a - b
        })
        return { columns: t.columns.slice(), rows: idx.map(k => t.rows[k].slice()), formats: t.formats.slice() }
    }

    function sortSummary(s) {
        const one = l => (l.column || '?') + (l.desc ? ' (Z-A)' : ' (A-Z)')
        return 'Sort by ' + [s].concat((s.more || []).filter(m => m && !isBlank(m.column))).map(one).join(', then ')
    }

    function stepDedupe(t, s) {
        const cols = (s.columns || []).length ? s.columns : t.columns
        const idx = cols.map(c => mustColumn(t, c, 'Remove duplicates'))
        const seen = new Set()
        const out = cloneTable(t)
        out.rows = out.rows.filter(r => {
            const k = rowKey(r, idx, false)
            if (seen.has(k)) return false
            seen.add(k)
            return true
        })
        return out
    }

    function sumOf(nums) {
        let s = 0
        for (let i = 0; i < nums.length; i++) s += nums[i]
        return s
    }

    function aggregate(list, agg) {
        const vals = list.filter(v => !isBlank(v))
        switch (agg) {
            case 'count': return vals.length
            case 'countdistinct': return new Set(vals.map(v => normKey(v, false))).size
            case 'first': return vals.length ? vals[0] : null
            case 'join': return vals.length ? vals.map(String).join(', ') : null
        }
        // text numbers count too ("1,200.50", "RM 50"); TRUE / FALSE, errors and other text do not
        const nums = []
        for (let i = 0; i < vals.length; i++) {
            const n = typeof vals[i] === 'boolean' ? null : parseNumberLoose(vals[i])
            if (n !== null) nums.push(n)
        }
        if (!nums.length) return null
        switch (agg) {
            case 'sum': return cleanNum(sumOf(nums))
            case 'avg': return cleanNum(sumOf(nums)) / nums.length
            case 'min': return nums.reduce((a, b) => (b < a ? b : a), nums[0])
            case 'max': return nums.reduce((a, b) => (b > a ? b : a), nums[0])
        }
        throw err('Pivot: unknown summary ' + agg)
    }

    /*
     * Pivot: the values of one column become new column headers.
     * Rows are grouped by the "group by" columns (default: all other columns).
     */
    function stepPivot(t, s) {
        const pi = mustColumn(t, s.column, 'Pivot (column to pivot)')
        const vi = mustColumn(t, s.values, 'Pivot (values column)')
        if (pi === vi) throw err('Pivot: the pivot column and the values column must be different')
        const agg = s.agg || 'sum'
        if (!AGGS[agg]) throw err('Pivot: unknown summary ' + agg)
        let gi
        if (Array.isArray(s.groupBy)) gi = s.groupBy.map(c => mustColumn(t, c, 'Pivot (group by)'))
        else gi = t.columns.map((c, i) => i).filter(i => i !== pi && i !== vi)
        if (gi.indexOf(pi) >= 0 || gi.indexOf(vi) >= 0) throw err('Pivot: group-by columns cannot include the pivot or values column')

        // new headers, in the order they first appear
        const heads = [], headIdx = new Map()
        t.rows.forEach(r => {
            const k = normKey(r[pi], false)
            if (!headIdx.has(k)) { headIdx.set(k, heads.length); heads.push(isBlank(r[pi]) ? '(blank)' : (textOf(r[pi], t.formats[pi]).trim() || '(blank)')) }
        })
        if (heads.length > 2000) throw err('Pivot: too many new columns (' + heads.length + '). Pick a column with fewer different values.')

        const groups = [], groupIdx = new Map()
        t.rows.forEach(r => {
            const gk = rowKey(r, gi, false)
            let g = groupIdx.get(gk)
            if (g === undefined) {
                g = groups.length
                groupIdx.set(gk, g)
                groups.push({ keys: gi.map(i => r[i]), cells: heads.map(() => []) })
            }
            // a header can appear later than the group, so grow the cell list
            const h = headIdx.get(normKey(r[pi], false))
            groups[g].cells[h].push(r[vi])
        })
        const columns = gi.map(i => t.columns[i])
        heads.forEach(h => columns.push(uniqueName(columns, h)))
        const vf = agg === 'count' || agg === 'countdistinct' || agg === 'join' ? null : t.formats[vi]
        const rows = groups.map(g => g.keys.concat(g.cells.map(list => {
            if (!list.length) return (agg === 'count' || agg === 'countdistinct') ? 0 : null
            return aggregate(list, agg)
        })))
        const formats = gi.map(i => t.formats[i]).concat(heads.map(() => vf))
        if (s.addTotal) { // row total of the new columns, like a PivotTable "Grand Total"
            columns.push(uniqueName(columns, String(s.totalName || 'Total').trim() || 'Total'))
            formats.push(agg === 'join' ? null : vf)
            rows.forEach(r => {
                const nums = r.slice(gi.length).map(toNum).filter(n => n !== null)
                r.push(nums.length ? cleanNum(sumOf(nums)) : null)
            })
        }
        return { columns, rows, formats }
    }

    /*
     * Unpivot: turn columns into rows (Attribute = old column name, Value = cell value).
     *   mode 'selected': unpivot the listed columns
     *   mode 'other'   : keep the listed columns, unpivot all the others
     */
    function stepUnpivot(t, s) {
        const listed = (s.columns || []).map(c => mustColumn(t, c, 'Unpivot'))
        let un
        if (s.mode === 'other') un = t.columns.map((c, i) => i).filter(i => listed.indexOf(i) < 0)
        else un = listed
        if (!un.length) throw err(s.mode === 'other' ? 'Unpivot: all columns are kept, nothing left to unpivot' : 'Unpivot: pick the columns to unpivot')
        const keep = t.columns.map((c, i) => i).filter(i => un.indexOf(i) < 0)
        const columns = keep.map(i => t.columns[i])
        const attr = uniqueName(columns, String(s.attrName || 'Attribute').trim() || 'Attribute')
        columns.push(attr)
        const valName = uniqueName(columns, String(s.valueName || 'Value').trim() || 'Value')
        columns.push(valName)
        const skip = s.skipBlank !== false
        const rows = []
        t.rows.forEach(r => {
            const base = keep.map(i => r[i])
            un.forEach(i => {
                if (skip && isBlank(r[i])) return
                rows.push(base.concat([t.columns[i], r[i]]))
            })
        })
        const fset = un.map(i => t.formats[i] || null)
        const vf = fset.every(f => f === fset[0]) ? fset[0] : null
        return { columns, rows, formats: keep.map(i => t.formats[i]).concat([null, vf]) }
    }

    // First data row becomes the header row.
    function stepPromote(t) {
        if (!t.rows.length) return cloneTable(t) // nothing to use: the table stays empty (no error, so later steps still open)
        const first = t.rows[0].map((v, i) => (typeof v === 'number' || typeof v === 'boolean' ? textOf(v, t.formats[i]) : v))
        const out = cloneTable(t)
        out.columns = makeHeaders(first)
        out.rows = out.rows.slice(1)
        return out
    }

    // Header row goes back into the data; columns become Column1, Column2, ...
    function stepDemote(t) {
        const out = cloneTable(t)
        out.rows.unshift(t.columns.slice())
        out.columns = t.columns.map((c, i) => 'Column' + (i + 1))
        return out
    }

    function stepSkipTop(t, s) {
        const n = parseInt(s.count, 10)
        if (!(n >= 0)) throw err('Remove top rows: type how many rows to remove')
        const out = cloneTable(t)
        out.rows = out.rows.slice(n)
        return out
    }

    // ---------- transform steps (v1.3.0) ----------

    // Number -> short text without float noise (0.1+0.2 -> "0.3").
    function numText(n) { return String(Math.round(n * 1e10) / 1e10) }

    function serialToISO(n) {
        const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n * 86400000))
        const p = x => (x < 10 ? '0' : '') + x
        return d.getUTCFullYear() + '-' + p(d.getUTCMonth() + 1) + '-' + p(d.getUTCDate())
    }

    // Does a number format show a date? ("yyyy-mm-dd", "dd/mm/yyyy", "d-mmm-yy" ...)
    function looksDateFormat(fmt) {
        if (!fmt) return false
        const f = String(fmt).replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '')
        return /[yd]/i.test(f) && /m/i.test(f) && !/^[#0.,%]+$/.test(f)
    }

    // A cell as text, the way a person reads it (dates as yyyy-mm-dd).
    function textOf(v, fmt) {
        if (isBlank(v)) return ''
        if (typeof v === 'number') return looksDateFormat(fmt) ? serialToISO(v) : numText(v)
        if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
        return String(v)
    }

    // Text that looks like a plain number becomes a number. Codes like "007" stay text.
    function autoType(s) {
        if (s === null || s === undefined) return null
        if (typeof s !== 'string') return s
        if (s === '') return null
        const n = toNum(s)
        if (n === null) return s
        const tr = s.trim()
        if (/^[-+]?0\d/.test(tr) || tr !== s) return s // leading zeros or spaces: keep as typed
        return n
    }

    // Round away float noise: 0.30000000000000004 -> 0.3
    function cleanNum(x) { return x === 0 ? 0 : Number(x.toPrecision(15)) }

    // "1,234.50" "RM 1,200" "(150)" "12%" -> numbers. Returns null when it is not a number.
    function parseNumberLoose(v) {
        if (typeof v === 'number') return isFinite(v) ? v : null
        if (typeof v === 'boolean') return v ? 1 : 0
        if (isBlank(v)) return null
        let s = String(v).replace(/ /g, ' ').trim()
        let neg = false, pct = false, sign = ''
        if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1).trim() }
        if (/%$/.test(s)) { pct = true; s = s.slice(0, -1).trim() }
        let m = /^([-+])\s*/.exec(s) // a sign may come before the currency ("-RM 50") ...
        if (m) { sign = m[1]; s = s.slice(m[0].length) }
        m = /^(RM|MYR|USD|SGD|EUR|GBP|US\$|S\$|\$|€|£|¥|₹)\s*(?=[-+]?\s*[\d.])/i.exec(s) // currency in front
        if (m) s = s.slice(m[0].length)
        if (!sign && (m = /^([-+])\s*/.exec(s))) { sign = m[1]; s = s.slice(m[0].length) } // ... or after it ("RM -50")
        if (/\s/.test(s)) {
            // spaces inside the digits: only as a 1 000 separator. "+60 12" is a phone number, not 6012
            if (!/^\d{1,3}( \d{3})+(\.\d*)?$/.test(s)) return null
            s = s.replace(/ /g, '')
        }
        if (/^\d{1,3}(,\d{3})+(\.\d*)?$/.test(s)) s = s.replace(/,/g, '')
        if (/^[-+]/.test(s)) return null
        let n = toNum(sign + s)
        if (n === null) return null
        if (neg) n = -n
        if (pct) n = cleanNum(n / 100)
        return n
    }

    const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
        mac: 3, mei: 5, ogo: 8, okt: 10, dis: 12 } // Malay: Mac, Mei, Ogos, Oktober, Disember (looked up by the first 3 letters)

    // 20241231 -> date serial (only for 1900-01-01 .. 2099-12-31, so real serial numbers are never taken for this)
    function ymdSerial(n) {
        if (!(n >= 19000101 && n <= 20991231) || n !== Math.floor(n)) return null
        return dateSerial(Math.floor(n / 10000), Math.floor(n / 100) % 100, n % 100)
    }

    function dateSerial(y, m, d) {
        if (y < 100) y += y < 50 ? 2000 : 1900
        if (!(m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null
        const ms = Date.UTC(y, m - 1, d)
        const dt = new Date(ms)
        if (dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null // 31/02 is not a date
        return Math.round((ms - Date.UTC(1899, 11, 30)) / 86400000)
    }

    /*
     * Text or number -> date serial number (the way spreadsheets store dates).
     *   order: 'dmy' (31/12/2024) or 'mdy' (12/31/2024) for dates written with numbers only.
     * Understands 2024-12-31, 31/12/2024, 31.12.24, 31-Dec-2024, 31 December 2024, Dec 31, 2024.
     */
    function parseDate(v, order) {
        if (typeof v === 'number') {
            if (v >= 19000101 && v <= 20991231) return ymdSerial(v) // a date typed as the number 20241231
            return isFinite(v) && v > 0 ? Math.floor(v) : null
        }
        if (isBlank(v) || typeof v !== 'string') return null
        const s = v.trim().replace(/\s+\d{1,2}:\d{2}(:\d{2})?(\s*[ap]m)?$/i, '') // a time part is ignored
        if (/^\d{8}$/.test(s)) return ymdSerial(+s)
        let m = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/.exec(s)
        if (m) return dateSerial(+m[1], +m[2], +m[3])
        m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2}|\d{4})$/.exec(s)
        if (m) return order === 'mdy' ? dateSerial(+m[3], +m[1], +m[2]) : dateSerial(+m[3], +m[2], +m[1])
        m = /^(\d{1,2})[-\s\/.]*([A-Za-z]{3,9})\.?[-\s\/.,]*(\d{2}|\d{4})$/.exec(s)
        if (m) {
            const mo = MONTHS[m[2].toLowerCase().slice(0, 3)]
            return mo ? dateSerial(+m[3], mo, +m[1]) : null
        }
        m = /^([A-Za-z]{3,9})\.?[-\s\/.]*(\d{1,2})(st|nd|rd|th)?[-\s\/.,]+(\d{2}|\d{4})$/.exec(s)
        if (m) {
            const mo = MONTHS[m[1].toLowerCase().slice(0, 3)]
            return mo ? dateSerial(+m[4], mo, +m[2]) : null
        }
        return null
    }

    // Ticked columns -> indexes. Throws when none are ticked.
    function mustColumns(t, cols, where) {
        if (!cols || !cols.length) throw err(where + ': tick at least one column')
        return cols.map(c => mustColumn(t, c, where))
    }

    function intOf(v) {
        const n = toNum(isBlank(v) ? null : String(v))
        return n === null ? null : Math.trunc(n)
    }

    // --- Group By ---

    const GROUP_OPS = {
        sum: 'Sum', rows: 'Count rows', count: 'Count values (non-blank)', countdistinct: 'Count distinct',
        avg: 'Average', min: 'Minimum', max: 'Maximum', first: 'First value', join: 'Join text (a, b, c)'
    }
    const GROUP_SHORT = { sum: 'Sum', rows: 'Count', count: 'Count', countdistinct: 'Distinct', avg: 'Average', min: 'Min', max: 'Max', first: 'First', join: 'All' }

    function groupAggName(a) {
        a = a || {}
        const op = a.op || 'sum'
        if (op === 'rows') return 'Count'
        return (GROUP_SHORT[op] || op) + ' of ' + (a.column || '?')
    }

    function firstValue(rows, i) {
        for (let k = 0; k < rows.length; k++) if (!isBlank(rows[k][i])) return rows[k][i]
        return null
    }

    function stepGroupBy(t, s) {
        const gi = (s.groupBy || []).map(c => mustColumn(t, c, 'Group by'))
        const aggs = s.aggs || []
        if (!aggs.length) throw err('Group by: add at least one new column (for example Sum of Qty)')
        const plan = aggs.map((a, k) => {
            const op = a.op || 'sum'
            if (!GROUP_OPS[op]) throw err('Group by: unknown operation ' + op)
            const ci = op === 'rows' ? -1 : mustColumn(t, a.column, 'Group by (new column ' + (k + 1) + ')')
            return { op, ci, name: String(a.name || '').trim() || groupAggName({ op: op, column: ci >= 0 ? t.columns[ci] : '' }) }
        })
        const groups = [], index = new Map()
        t.rows.forEach(r => {
            const k = rowKey(r, gi, !!s.ignoreCase) // ignoreCase: "M2" and "m2" are one group (shown as the first one found)
            let g = index.get(k)
            if (g === undefined) { g = groups.length; index.set(k, g); groups.push({ keys: gi.map(i => r[i]), rows: [] }) }
            groups[g].rows.push(r)
        })
        if (!gi.length && !groups.length) groups.push({ keys: [], rows: [] }) // one total row, even for an empty table
        // other columns to keep: the first value in each group, in the table's own column order
        const ki = []
        ;(s.keep || []).forEach(c => {
            const i = findColumn(t.columns, c)
            if (i >= 0 && gi.indexOf(i) < 0 && ki.indexOf(i) < 0) ki.push(i)
        })
        const front = ki.length ? gi.concat(ki).sort((a, b) => a - b) : gi
        const columns = front.map(i => t.columns[i])
        plan.forEach(p => {
            if (findColumn(columns, p.name) >= 0) throw err('Group by: two columns are named "' + p.name + '". Give the new column another name.')
            columns.push(p.name)
        })
        const rows = groups.map(g => front.map(i => gi.indexOf(i) >= 0 ? g.keys[gi.indexOf(i)] : firstValue(g.rows, i)).concat(plan.map(p => {
            if (p.op === 'rows') return g.rows.length
            return aggregate(g.rows.map(r => r[p.ci]), p.op)
        })))
        const noFmt = { rows: 1, count: 1, countdistinct: 1, join: 1 }
        const formats = front.map(i => t.formats[i]).concat(plan.map(p => (noFmt[p.op] ? null : t.formats[p.ci] || null)))
        return { columns, rows, formats }
    }

    // --- Replace values ---

    function escapeRegExp(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') }

    function stepReplace(t, s) {
        const idx = mustColumns(t, s.columns, 'Replace values')
        const whole = s.match !== 'part'
        const find = isBlank(s.find) ? '' : String(s.find)
        const rep = isBlank(s.replace) ? '' : String(s.replace)
        const ic = !!s.ignoreCase
        if (!whole && find === '') throw err('Replace values: type the text to find')
        const out = cloneTable(t)
        if (whole) {
            const key = normKey(find, ic)
            const val = rep === '' ? null : autoType(rep)
            out.rows.forEach(r => idx.forEach(i => { if (normKey(r[i], ic) === key) r[i] = val }))
        } else {
            const re = new RegExp(escapeRegExp(find), 'g' + (ic ? 'i' : ''))
            out.rows.forEach(r => idx.forEach(i => {
                const v = r[i]
                if (isBlank(v)) return
                const txt = textOf(v, t.formats[i])
                if (!re.test(txt)) return
                re.lastIndex = 0
                const nv = txt.replace(re, () => rep)
                r[i] = nv === '' ? null : (typeof v === 'string' ? nv : autoType(nv))
            }))
        }
        return out
    }

    // --- Fill down / up ---

    function stepFill(t, s) {
        const idx = mustColumns(t, s.columns, 'Fill')
        const up = s.direction === 'up'
        const out = cloneTable(t)
        const n = out.rows.length
        idx.forEach(i => {
            let last = null
            for (let k = 0; k < n; k++) {
                const r = out.rows[up ? n - 1 - k : k]
                if (isBlank(r[i])) { if (last !== null) r[i] = last } else last = r[i]
            }
        })
        return out
    }

    // --- Split column ---

    function splitParts(str, s) {
        const at = s.at || 'each'
        if (s.by === 'chars') {
            const n = intOf(s.chars)
            if (!(n > 0)) throw err('Split column: type how many characters')
            if (at === 'first') return str.length > n ? [str.slice(0, n), str.slice(n)] : [str]
            if (at === 'last') return str.length > n ? [str.slice(0, str.length - n), str.slice(str.length - n)] : [str]
            const parts = []
            for (let i = 0; i < str.length; i += n) parts.push(str.slice(i, i + n))
            return parts.length ? parts : ['']
        }
        const d = isBlank(s.delimiter) ? '' : String(s.delimiter)
        if (d === '') throw err('Split column: type the delimiter')
        if (at === 'first' || at === 'last') {
            const i = at === 'first' ? str.indexOf(d) : str.lastIndexOf(d)
            return i < 0 ? [str] : [str.slice(0, i), str.slice(i + d.length)]
        }
        return str.split(d)
    }

    function stepSplit(t, s) {
        const ci = mustColumn(t, s.column, 'Split column')
        const trim = s.trim !== false
        splitParts('', s) // checks the settings, even on an empty table
        const cellParts = t.rows.map(r => {
            if (isBlank(r[ci])) return []
            let p = splitParts(textOf(r[ci], t.formats[ci]), s)
            if (trim) p = p.map(x => x.trim())
            return p.map(x => (x === '' ? null : autoType(x)))
        })
        if (s.into === 'rows') {
            const rows = []
            t.rows.forEach((r, k) => {
                const parts = cellParts[k].length ? cellParts[k] : [null]
                parts.forEach(p => { const nr = r.slice(); nr[ci] = p; rows.push(nr) })
            })
            const formats = t.formats.slice()
            formats[ci] = null
            return { columns: t.columns.slice(), rows, formats }
        }
        let count = 1
        cellParts.forEach(p => { if (p.length > count) count = p.length })
        if (count > 200) throw err('Split column: this makes ' + count + ' columns. Check the delimiter, or split into rows.')
        const before = t.columns.slice(0, ci), after = t.columns.slice(ci + 1)
        const others = before.concat(after)
        const names = []
        for (let k = 0; k < count; k++) names.push(uniqueName(others.concat(names), t.columns[ci] + '.' + (k + 1)))
        const rows = t.rows.map((r, k) => {
            const p = cellParts[k]
            const mid = []
            for (let j = 0; j < count; j++) mid.push(j < p.length ? p[j] : null)
            return r.slice(0, ci).concat(mid, r.slice(ci + 1))
        })
        return {
            columns: before.concat(names, after),
            rows,
            formats: t.formats.slice(0, ci).concat(names.map(() => null), t.formats.slice(ci + 1))
        }
    }

    // --- Merge columns ---

    function stepCombine(t, s) {
        const cols = s.columns || []
        if (cols.length < 2) throw err('Merge columns: tick at least two columns')
        const idx = cols.map(c => mustColumn(t, c, 'Merge columns'))
        const sep = isBlank(s.separator) ? '' : String(s.separator)
        const skip = s.skipBlank !== false
        const values = t.rows.map(r => {
            let parts = idx.map(i => (isBlank(r[i]) ? null : textOf(r[i], t.formats[i])))
            parts = skip ? parts.filter(p => p !== null) : parts.map(p => (p === null ? '' : p))
            const v = parts.join(sep)
            return v === '' ? null : v
        })
        const name = String(s.name || '').trim() || 'Merged'
        if (s.keepOriginal) {
            if (findColumn(t.columns, name) >= 0) throw err('Merge columns: a column named "' + name + '" already exists')
            const out = cloneTable(t)
            out.columns.push(name)
            out.formats.push(null)
            out.rows.forEach((r, k) => r.push(values[k]))
            return out
        }
        // replace the merged columns with one new column, where the first of them was
        const pos = Math.min.apply(null, idx)
        const keep = t.columns.map((c, i) => i).filter(i => idx.indexOf(i) < 0)
        if (findColumn(keep.map(i => t.columns[i]), name) >= 0) throw err('Merge columns: a column named "' + name + '" already exists')
        const at = keep.filter(i => i < pos).length
        const columns = keep.map(i => t.columns[i]), formats = keep.map(i => t.formats[i])
        columns.splice(at, 0, name)
        formats.splice(at, 0, null)
        const rows = t.rows.map((r, k) => {
            const nr = keep.map(i => r[i])
            nr.splice(at, 0, values[k])
            return nr
        })
        return { columns, rows, formats }
    }

    // --- Format text ---

    const TEXT_OPS = {
        trim: 'Trim (remove extra spaces)', clean: 'Clean (line breaks become spaces, remove hidden characters)',
        upper: 'UPPER CASE', lower: 'lower case', proper: 'Capitalize Each Word',
        prefix: 'Add text at the start', suffix: 'Add text at the end'
    }

    function textOp(str, op, val) {
        switch (op) {
            case 'trim': return str.replace(/[ \t ]+/g, ' ').replace(/^\s+|\s+$/g, '')
            case 'clean': return str.replace(/\r\n|\r|\n/g, ' ').replace(/[\u0000-\u001f\u007f​﻿]/g, '').replace(/^\s+|\s+$/g, '')
            case 'upper': return str.toUpperCase()
            case 'lower': return str.toLowerCase()
            case 'proper': return str.toLowerCase().replace(/(^|[^A-Za-z0-9'À-ɏ])([a-zà-ɏ])/g, (m, a, b) => a + b.toUpperCase())
            case 'prefix': return val + str
            case 'suffix': return str + val
        }
        throw err('Format text: unknown operation ' + op)
    }

    function stepText(t, s) {
        const idx = mustColumns(t, s.columns, 'Format text')
        const op = s.op || 'trim'
        if (!TEXT_OPS[op]) throw err('Format text: unknown operation ' + op)
        const val = isBlank(s.value) ? '' : String(s.value)
        const addsText = op === 'prefix' || op === 'suffix'
        const out = cloneTable(t)
        out.rows.forEach(r => idx.forEach(i => {
            const v = r[i]
            if (isBlank(v)) return
            if (typeof v !== 'string' && !addsText) return // numbers and dates are left alone
            const nv = textOp(textOf(v, t.formats[i]), op, val)
            r[i] = nv === '' ? null : nv
        }))
        if (addsText) idx.forEach(i => { out.formats[i] = null })
        return out
    }

    // --- Change type ---

    const TYPES = { number: 'Decimal number', integer: 'Whole number', text: 'Text', date: 'Date' }

    function convertValue(v, fmt, s) {
        switch (s.to) {
            case 'number': return parseNumberLoose(v)
            case 'integer': {
                const n = parseNumberLoose(v)
                return n === null ? null : (n < 0 ? -Math.round(-n) : Math.round(n))
            }
            case 'text': return textOf(v, fmt)
            case 'date': return parseDate(v, s.dateOrder)
        }
        throw err('Change type: unknown type ' + s.to)
    }

    // How many filled cells cannot be changed (shown in the editor).
    function changeTypeFailures(t, s) {
        let bad = 0
        if (!t || !TYPES[s.to]) return 0
        ;(s.columns || []).forEach(c => {
            const i = findColumn(t.columns, c)
            if (i < 0) return
            t.rows.forEach(r => { if (!isBlank(r[i]) && convertValue(r[i], t.formats[i], s) === null) bad++ })
        })
        return bad
    }

    // The filled cells that cannot be changed, as [row index, column index] (at most "max"), for "Show these rows".
    function changeTypeBadCells(t, s, max) {
        const out = []
        if (!t || !TYPES[s.to]) return out
        const idx = []
        ;(s.columns || []).forEach(c => { const i = findColumn(t.columns, c); if (i >= 0 && idx.indexOf(i) < 0) idx.push(i) })
        for (let k = 0; k < t.rows.length; k++) {
            const r = t.rows[k]
            for (let j = 0; j < idx.length; j++) {
                const i = idx[j]
                if (!isBlank(r[i]) && convertValue(r[i], t.formats[i], s) === null) {
                    out.push([k, i])
                    if (max && out.length >= max) return out
                }
            }
        }
        return out
    }

    function stepChangeType(t, s) {
        const idx = mustColumns(t, s.columns, 'Change type')
        if (!TYPES[s.to]) throw err('Change type: pick a type')
        const keepBad = s.onError !== 'blank'
        const out = cloneTable(t)
        idx.forEach(i => {
            const fmt = t.formats[i]
            out.rows.forEach(r => {
                const v = r[i]
                if (isBlank(v)) return
                const nv = convertValue(v, fmt, s)
                r[i] = nv === null || nv === '' ? (keepBad ? v : null) : nv
            })
            if (s.to === 'text') out.formats[i] = null
            else if (s.to === 'date') out.formats[i] = looksDateFormat(fmt) ? fmt : (s.format || 'dd/mm/yyyy')
            else out.formats[i] = looksDateFormat(fmt) ? null : fmt
        })
        return out
    }

    // --- Format cells (number format) ---

    const NUM_CATS = {
        general: 'General', number: 'Number', currency: 'Currency', accounting: 'Accounting', date: 'Date', time: 'Time',
        percent: 'Percentage', fraction: 'Fraction', scientific: 'Scientific', text: 'Text', special: 'Special (leading zeros)', custom: 'Custom'
    }
    const NUM_CAT_HELP = {
        general: 'No special number format.',
        number: 'Plain numbers. Choose the decimal places, the 1,000 separator and how negative numbers look.',
        currency: 'Money with a currency symbol in front.',
        accounting: 'Money with the currency symbol and the decimal points lined up in the column. Zero shows as "-".',
        date: 'Shows date values as a date. Dates typed as text (31/12/2024) are changed to real dates first.',
        time: 'Shows time values (parts of a day) as a time.',
        percent: 'Multiplies by 100 and shows a % sign (0.25 shows as 25%).',
        fraction: 'Shows numbers as fractions (1.25 shows as 1 1/4).',
        scientific: 'Shows numbers as 1.23E+05.',
        text: 'Cells become text: they are shown exactly as written. Numbers become text too.',
        special: 'Whole numbers with leading zeros, for codes like 00123.',
        custom: 'Type any WPS / Excel number format code, for example #,##0.00 "kg" or 0.0%;[Red]-0.0%.'
    }
    const DATE_FORMATS = ['dd/mm/yyyy', 'd/m/yyyy', 'dd-mmm-yyyy', 'd-mmm-yy', 'd mmmm yyyy', 'yyyy-mm-dd', 'mmm-yy', 'mmmm yyyy', 'dddd, d mmmm yyyy', 'dd/mm/yyyy h:mm']
    const TIME_FORMATS = ['h:mm', 'h:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', '[h]:mm', 'mm:ss']
    const FRACTION_FORMATS = {
        '# ?/?': 'Up to one digit (1/4)', '# ??/??': 'Up to two digits (21/25)', '# ???/???': 'Up to three digits (312/943)',
        '# ?/2': 'As halves (1/2)', '# ?/4': 'As quarters (2/4)', '# ?/8': 'As eighths (4/8)', '# ??/16': 'As sixteenths (8/16)',
        '# ?/10': 'As tenths (3/10)', '# ??/100': 'As hundredths (30/100)'
    }
    const NEGATIVES = { minus: '-1,234.10', red: '1,234.10 (red)', paren: '(1,234.10)', redparen: '(1,234.10) (red)' }

    function decOf(s) {
        const d = parseInt(s.decimals, 10)
        return isNaN(d) ? 2 : Math.max(0, Math.min(15, d))
    }

    function withNegative(pos, neg) {
        switch (neg) {
            case 'red': return pos + ';[Red]' + pos
            case 'paren': return pos + '_);(' + pos + ')'
            case 'redparen': return pos + '_);[Red](' + pos + ')'
        }
        return pos
    }

    function quoteSym(sym) {
        sym = String(sym === undefined || sym === null ? 'RM' : sym)
        if (!sym) return ''
        return '"' + sym.replace(/"/g, '') + '"' + (/[A-Za-z]$/.test(sym) ? ' ' : '')
    }

    // The number format code for a "Format cells" step.
    function numFormatCode(s) {
        const dec = decOf(s)
        const frac = dec ? '.' + new Array(dec + 1).join('0') : ''
        switch (s.category || 'general') {
            case 'general': return 'General'
            case 'number': return withNegative((s.thousands !== false ? '#,##0' : '0') + frac, s.negative)
            case 'currency': return withNegative(quoteSym(s.symbol) + '#,##0' + frac, s.negative)
            case 'accounting': {
                const sym = String(s.symbol === undefined || s.symbol === null ? 'RM' : s.symbol).replace(/"/g, '')
                const q = sym ? '"' + sym + '"' : ''
                const n = '#,##0' + frac, dash = '"-"' + new Array(dec + 1).join('?')
                return '_-' + q + '* ' + n + '_-;-' + q + '* ' + n + '_-;_-' + q + '* ' + dash + '_-;_-@_-'
            }
            case 'date': return String(s.code || DATE_FORMATS[0])
            case 'time': return String(s.code || TIME_FORMATS[0])
            case 'percent': return '0' + frac + '%'
            case 'fraction': return FRACTION_FORMATS[s.code] ? s.code : '# ?/?'
            case 'scientific': return '0' + frac + 'E+00'
            case 'text': return '@'
            case 'special': {
                const n = Math.max(1, Math.min(20, parseInt(s.digits, 10) || 5))
                return new Array(n + 1).join('0')
            }
            case 'custom': {
                const c = String(s.custom || '').trim()
                if (!c) throw err('Format cells: type a custom format code')
                return c
            }
        }
        throw err('Format cells: unknown category ' + s.category)
    }

    function stepNumFormat(t, s) {
        const idx = mustColumns(t, s.columns, 'Format cells')
        const code = numFormatCode(s)
        const cat = s.category || 'general'
        const numeric = { number: 1, currency: 1, accounting: 1, percent: 1, fraction: 1, scientific: 1, special: 1 }
        const out = cloneTable(t)
        idx.forEach(i => {
            const fmt = t.formats[i]
            out.rows.forEach(r => {
                const v = r[i]
                if (isBlank(v)) return
                if (cat === 'text') r[i] = textOf(v, fmt)
                else if (typeof v === 'string') {
                    // text that is really a number / date becomes one, so the format can show it
                    const nv = cat === 'date' ? parseDate(v, s.dateOrder || 'dmy') : (numeric[cat] ? parseNumberLoose(v) : null)
                    if (nv !== null && nv !== undefined) r[i] = nv
                }
            })
            out.formats[i] = code
        })
        return out
    }

    // An approximate preview of a value in a number format (for the "Sample" box only).
    const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
    const DAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

    function groupThousands(s) { return s.replace(/\B(?=(\d{3})+(?!\d))/g, ',') }

    function fmtDateTime(v, f) {
        const ms = Math.round(v * 86400000)
        const d = new Date(Date.UTC(1899, 11, 30) + ms)
        const p = x => (x < 10 ? '0' : '') + x
        const ampm = /AM\/PM/i.test(f)
        let H = d.getUTCHours()
        const hh = ampm ? (H % 12 || 12) : H
        const toks = f.match(/\[h+\]|yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|"[^"]*"|\\.|./gi) || []
        let prevH = false
        return toks.map((tk, k) => {
            const lo = tk.toLowerCase()
            if (/^\[h+\]$/.test(lo)) { prevH = true; return String(Math.floor(v * 24)) }
            if (lo === 'yyyy') return String(d.getUTCFullYear())
            if (lo === 'yy') return p(d.getUTCFullYear() % 100)
            if (lo === 'mmmm') return MONTH_NAMES[d.getUTCMonth()]
            if (lo === 'mmm') return MONTH_NAMES[d.getUTCMonth()].slice(0, 3)
            if (lo === 'mm' || lo === 'm') {
                // minutes after an hour or before seconds
                const next = toks.slice(k + 1).join('').toLowerCase().replace(/[^a-z]/g, '')
                const mins = prevH || next.indexOf('s') === 0
                if (mins) { prevH = false; return lo === 'mm' ? p(d.getUTCMinutes()) : String(d.getUTCMinutes()) }
                return lo === 'mm' ? p(d.getUTCMonth() + 1) : String(d.getUTCMonth() + 1)
            }
            if (lo === 'dddd') return DAY_NAMES[d.getUTCDay()]
            if (lo === 'ddd') return DAY_NAMES[d.getUTCDay()].slice(0, 3)
            if (lo === 'dd') return p(d.getUTCDate())
            if (lo === 'd') return String(d.getUTCDate())
            if (lo === 'hh') { prevH = true; return p(hh) }
            if (lo === 'h') { prevH = true; return String(hh) }
            if (lo === 'ss') return p(d.getUTCSeconds())
            if (lo === 's') return String(d.getUTCSeconds())
            if (lo === 'am/pm') return H < 12 ? 'AM' : 'PM'
            if (tk.charAt(0) === '"') return tk.slice(1, -1)
            if (tk.charAt(0) === '\\') return tk.slice(1)
            return tk
        }).join('')
    }

    function fmtFraction(v, f) {
        const m = f.match(/(\?+)\/(\?+|\d+)/)
        const neg = v < 0, a = Math.abs(v)
        let whole = Math.floor(a), rest = a - whole, num = 0, den = 1
        if (m && /^\d+$/.test(m[2])) { den = parseInt(m[2], 10); num = Math.round(rest * den) }
        else {
            const maxDen = Math.pow(10, m ? m[2].length : 1) - 1
            let best = 1e9
            for (let q = 1; q <= maxDen; q++) { const pnum = Math.round(rest * q); const e = Math.abs(rest - pnum / q); if (e < best - 1e-12) { best = e; num = pnum; den = q } }
        }
        if (num === den) { whole++; num = 0 }
        const fr = num ? num + '/' + den : ''
        return (neg ? '-' : '') + (whole || !fr ? String(whole) : '') + (whole && fr ? ' ' : '') + fr
    }

    function formatSample(v, code) {
        if (isBlank(v)) return ''
        code = String(code || 'General')
        if (/^general$/i.test(code)) return textOf(v, null)
        if (code === '@' || typeof v !== 'number') return String(v)
        const secs = code.split(';')
        let f = secs[0], neg = false
        if (v < 0 && secs.length > 1) { f = secs[1]; neg = true }
        else if (v === 0 && secs.length > 2) f = secs[2]
        const red = /\[Red\]/i.test(f)
        f = f.replace(/\[[^\]]*\]/g, function (x) { return /^\[h+\]$/i.test(x) ? x : '' })
        const av = neg ? Math.abs(v) : v
        let out
        const bare = f.replace(/"[^"]*"/g, '')
        if (looksDateFormat(f) || /[hs]/i.test(bare)) out = fmtDateTime(av, f)
        else if (/\?\/[\d?]/.test(f)) out = fmtFraction(av, f)
        else {
            // literals around the number
            let pre = '', post = '', body = ''
            const toks = f.match(/"[^"]*"|_.|\*.|\\.|[#0?,.%Ee+\-]+|./g) || []
            let seen = false
            toks.forEach(tk => {
                let txt
                if (tk.charAt(0) === '"') txt = tk.slice(1, -1)
                else if (tk.charAt(0) === '_') txt = ' '
                else if (tk.charAt(0) === '*') txt = ' '
                else if (tk.charAt(0) === '\\') txt = tk.slice(1)
                else if (/[#0?]/.test(tk)) { body += tk; seen = true; return }
                else if (tk === '%' || tk === ',' || tk === '.') { if (seen && tk !== '%') { body += tk; return } txt = tk; if (tk === '%') body += '%' }
                else txt = tk
                if (txt === undefined || (tk === '%')) return
                if (seen) post += txt; else pre += txt
            })
            const pct = body.indexOf('%') >= 0 || /%/.test(post)
            let x = pct ? av * 100 : av
            const sci = /E[+-]/i.test(body)
            const dm = body.replace(/E[+-]0+/i, '').match(/\.([0#?]*)/)
            const dec = dm ? dm[1].length : 0
            if (sci) {
                const e = x.toExponential(dec).split('e')
                const ex = parseInt(e[1], 10)
                out = e[0] + 'E' + (ex < 0 ? '-' : '+') + (Math.abs(ex) < 10 ? '0' : '') + Math.abs(ex)
            } else {
                const intPart = body.split('.')[0]
                let s2 = Math.abs(x).toFixed(dec)
                if (/,/.test(intPart)) { const ps = s2.split('.'); ps[0] = groupThousands(ps[0]); s2 = ps.join('.') }
                const zeros = (intPart.match(/0/g) || []).length
                const ip = s2.split('.')
                while (ip[0].length < zeros) ip[0] = '0' + ip[0]
                if (zeros === 0 && ip[0] === '0' && dec) ip[0] = ''
                s2 = ip.join('.')
                if (!/[0#]/.test(body)) s2 = ''          // "?" only: an empty slot (accounting zero "-")
                const minus = x < 0 && /[1-9]/.test(s2)
                out = s2 + (pct ? '%' : '')
                if (minus) { out = pre.trim() ? '-' + pre + out : pre + '-' + out; pre = '' }
            }
            out = pre + out + post.replace('%', '')
        }
        return out.trim() + (red ? ' (red)' : '')
    }

    // --- Extract text ---

    const EXTRACT_OPS = {
        first: 'First characters', last: 'Last characters', range: 'Characters from a position',
        before: 'Text before a delimiter', after: 'Text after a delimiter', between: 'Text between two delimiters',
        length: 'Length (number of characters)'
    }

    function extractOne(str, s) {
        const op = s.op || 'first'
        const d1 = isBlank(s.delimiter) ? '' : String(s.delimiter)
        const d2 = isBlank(s.delimiter2) ? '' : String(s.delimiter2)
        switch (op) {
            case 'length': return str.length
            case 'first': return str.slice(0, intOf(s.count))
            case 'last': { const n = intOf(s.count); return n > 0 ? str.slice(-n) : '' }
            case 'range': { const st = intOf(s.start) - 1; return str.substr(st, intOf(s.count)) }
            case 'before': {
                const i = s.lastMatch ? str.lastIndexOf(d1) : str.indexOf(d1)
                return i < 0 ? null : str.slice(0, i)
            }
            case 'after': {
                const i = s.lastMatch ? str.lastIndexOf(d1) : str.indexOf(d1)
                return i < 0 ? null : str.slice(i + d1.length)
            }
            case 'between': {
                const i = s.lastMatch ? str.lastIndexOf(d1) : str.indexOf(d1)
                if (i < 0) return null
                const j = str.indexOf(d2, i + d1.length)
                return j < 0 ? null : str.slice(i + d1.length, j)
            }
        }
        throw err('Extract: unknown operation ' + op)
    }

    function stepExtract(t, s) {
        const ci = mustColumn(t, s.column, 'Extract')
        const op = s.op || 'first'
        if (!EXTRACT_OPS[op]) throw err('Extract: unknown operation ' + op)
        if (op === 'first' || op === 'last' || op === 'range') {
            if (!(intOf(s.count) >= 0) || isBlank(s.count)) throw err('Extract: type how many characters')
        }
        if (op === 'range' && !(intOf(s.start) >= 1)) throw err('Extract: the start position must be 1 or more')
        if ((op === 'before' || op === 'after' || op === 'between') && isBlank(s.delimiter)) throw err('Extract: type the delimiter')
        if (op === 'between' && isBlank(s.delimiter2)) throw err('Extract: type the end delimiter')
        const values = t.rows.map(r => {
            if (isBlank(r[ci])) return op === 'length' ? 0 : null
            const v = extractOne(textOf(r[ci], t.formats[ci]), s)
            return typeof v === 'string' ? (v === '' ? null : autoType(v)) : v
        })
        const out = cloneTable(t)
        if (s.newColumn === false) {
            out.rows.forEach((r, k) => { r[ci] = values[k] })
            out.formats[ci] = null
            return out
        }
        const name = String(s.name || '').trim() || 'Extracted'
        if (findColumn(t.columns, name) >= 0) throw err('Extract: a column named "' + name + '" already exists')
        out.columns.push(name)
        out.formats.push(null)
        out.rows.forEach((r, k) => r.push(values[k]))
        return out
    }

    // --- Round / number math ---

    const MATH_OPS = {
        round: 'Round', roundup: 'Round up', rounddown: 'Round down',
        add: 'Add', subtract: 'Subtract', multiply: 'Multiply by', divide: 'Divide by', abs: 'Absolute value (remove the minus sign)'
    }

    function roundTo(x, d, mode) {
        const f = Math.pow(10, d)
        const y = Number((Math.abs(x) * f).toPrecision(15))
        const r = mode === 'roundup' ? Math.ceil(y) : mode === 'rounddown' ? Math.floor(y) : Math.round(y)
        return cleanNum((x < 0 ? -r : r) / f)
    }

    function stepMath(t, s) {
        const idx = mustColumns(t, s.columns, 'Number math')
        const op = s.op || 'round'
        if (!MATH_OPS[op]) throw err('Number math: unknown operation ' + op)
        const isRound = op === 'round' || op === 'roundup' || op === 'rounddown'
        let val = 0
        if (isRound) {
            val = isBlank(s.value) || String(s.value).trim() === '' ? 0 : intOf(s.value)
            if (val === null || val > 15 || val < -15) throw err('Number math: decimal places must be a whole number like 0, 2 or -2')
        } else if (op !== 'abs') {
            val = toNum(isBlank(s.value) ? null : String(s.value))
            if (val === null) throw err('Number math: type a number')
            if (op === 'divide' && val === 0) throw err('Number math: cannot divide by 0')
        }
        const out = cloneTable(t)
        out.rows.forEach(r => idx.forEach(i => {
            const n = toNum(r[i])
            if (n === null) return // text and blanks are left as they are
            let x
            switch (op) {
                case 'add': x = n + val; break
                case 'subtract': x = n - val; break
                case 'multiply': x = n * val; break
                case 'divide': x = n / val; break
                case 'abs': x = Math.abs(n); break
                default: x = roundTo(n, val, op)
            }
            r[i] = cleanNum(x)
        }))
        return out
    }

    // --- Remove columns / blank rows, keep rows ---

    function stepRemoveCols(t, s) {
        const drop = mustColumns(t, s.columns, 'Remove columns')
        const keep = t.columns.map((c, i) => i).filter(i => drop.indexOf(i) < 0)
        if (!keep.length) throw err('Remove columns: you cannot remove every column')
        return { columns: keep.map(i => t.columns[i]), rows: t.rows.map(r => keep.map(i => r[i])), formats: keep.map(i => t.formats[i]) }
    }

    function blankish(v) { return isBlank(v) || (typeof v === 'string' && v.trim() === '') }

    function stepRemoveBlank(t, s) {
        const idx = (s.columns || []).length ? s.columns.map(c => mustColumn(t, c, 'Remove blank rows')) : t.columns.map((c, i) => i)
        const out = cloneTable(t)
        out.rows = out.rows.filter(r => !idx.every(i => blankish(r[i])))
        return out
    }

    const KEEP_MODES = { top: 'Keep the first rows', bottom: 'Keep the last rows', range: 'Keep a range of rows', removebottom: 'Remove the last rows' }

    function stepKeepRows(t, s) {
        const mode = s.mode || 'top'
        if (!KEEP_MODES[mode]) throw err('Keep rows: unknown option ' + mode)
        const n = intOf(s.count)
        if (n === null || n < 0) throw err('Keep rows: type how many rows')
        const out = cloneTable(t)
        const len = out.rows.length
        if (mode === 'top') out.rows = out.rows.slice(0, n)
        else if (mode === 'bottom') out.rows = n ? out.rows.slice(Math.max(0, len - n)) : []
        else if (mode === 'removebottom') out.rows = out.rows.slice(0, Math.max(0, len - n))
        else {
            const st = intOf(s.start)
            if (!(st >= 1)) throw err('Keep rows: the first row must be 1 or more')
            out.rows = out.rows.slice(st - 1, st - 1 + n)
        }
        return out
    }

    // --- Transpose ---

    function headerText(v, fmt) { return typeof v === 'number' || typeof v === 'boolean' ? textOf(v, fmt) : v }

    function stepTranspose(t, s) {
        if (!t.columns.length) return cloneTable(t)
        let columns, rows
        if (s.useNames !== false) {
            // like: headers to first row -> transpose -> first row to headers
            if (t.rows.length > 5000) throw err('Transpose: too many rows (' + t.rows.length + ') to become columns')
            columns = makeHeaders([t.columns[0]].concat(t.rows.map(r => headerText(r[0], t.formats[0]))))
            rows = t.columns.slice(1).map((c, j) => [c].concat(t.rows.map(r => r[j + 1])))
        } else {
            if (t.rows.length > 5000) throw err('Transpose: too many rows (' + t.rows.length + ') to become columns')
            columns = t.rows.map((r, i) => 'Column' + (i + 1))
            rows = t.columns.map((c, j) => t.rows.map(r => r[j]))
            if (!columns.length) { columns = ['Column1']; rows = rows.map(() => [null]) }
        }
        return { columns, rows, formats: columns.map(() => null) }
    }

    // --- Index column ---

    function stepIndex(t, s) {
        const name = String(s.name || '').trim() || 'Index'
        if (findColumn(t.columns, name) >= 0) throw err('Index column: a column named "' + name + '" already exists')
        const start = isBlank(s.start) || String(s.start).trim() === '' ? 1 : toNum(String(s.start))
        const inc = isBlank(s.step) || String(s.step).trim() === '' ? 1 : toNum(String(s.step))
        if (start === null || inc === null) throw err('Index column: start and step must be numbers')
        const out = cloneTable(t)
        const first = s.position !== 'last'
        if (first) { out.columns.unshift(name); out.formats.unshift(null) } else { out.columns.push(name); out.formats.push(null) }
        out.rows.forEach((r, k) => { const v = cleanNum(start + k * inc); if (first) r.unshift(v); else r.push(v) })
        return out
    }

    // "Sum across columns" is a custom column with a generated formula, e.g. =SUM([A],[B],[C])
    function asCustom(s) {
        if (s.type !== 'rowcalc') return s
        const cols = s.columns || []
        if (!cols.length) throw err('Sum across columns: tick at least one column')
        const fn = ROW_OPS[s.op || 'sum']
        if (!fn) throw err('Sum across columns: unknown operation ' + s.op)
        cols.forEach(c => { if (String(c).indexOf(']') >= 0) throw err('Sum across columns: column names with "]" are not supported') })
        return { type: 'custom', name: s.name, formula: '=' + fn + '(' + cols.map(c => '[' + c + ']').join(',') + ')', format: s.format, asValues: s.asValues }
    }

    function isFormulaStep(s) { return !!s && (s.type === 'custom' || s.type === 'rowcalc') && !s.asValues }

    // ---------- errors in cells ----------

    const ERROR_RE = /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!|SPILL!|CALC!|FIELD!|GETTING_DATA|BLOCKED!|CONNECT!|UNKNOWN!)$/
    // Excel / WPS COM error codes (CVErr) as Value2 may return them
    const CVERR = { '-2146826281': '#DIV/0!', '-2146826246': '#N/A', '-2146826259': '#NAME?', '-2146826288': '#NULL!',
        '-2146826252': '#NUM!', '-2146826265': '#REF!', '-2146826273': '#VALUE!' }
    function isErrorValue(v) { return typeof v === 'string' && ERROR_RE.test(v) }
    function errorText(v) { // cell value -> '#N/A' etc. when it is an error code, else null
        if (typeof v === 'number' && CVERR[String(v)]) return CVERR[String(v)]
        if (isErrorValue(v)) return v
        return null
    }

    function stepErrors(t, s) {
        const idx = (s.columns || []).length ? s.columns.map(c => mustColumn(t, c, 'Errors')) : t.columns.map((c, i) => i)
        const out = cloneTable(t)
        if (s.mode === 'replace') {
            const v = autoType(isBlank(s.value) ? '' : String(s.value))
            out.rows.forEach(r => idx.forEach(i => { if (isErrorValue(r[i])) r[i] = v }))
        } else out.rows = out.rows.filter(r => !idx.some(i => isErrorValue(r[i])))
        return out
    }

    // ---------- If / then column (no formula) ----------

    function stepConditional(t, s) {
        const name = String(s.name || '').trim()
        if (!name) throw err('If / then column: give the new column a name')
        if (findColumn(t.columns, name) >= 0) throw err('If / then column: a column named "' + name + '" already exists')
        const rules = (s.rules || []).filter(r => r && !isBlank(r.column))
        if (!rules.length) throw err('If / then column: pick a column in the first "If" row')
        const plan = rules.map((r, k) => {
            const where = 'If / then column (rule ' + (k + 1) + ')'
            if (!FILTER_OPS[r.op || 'eq']) throw err(where + ': unknown condition ' + r.op)
            return {
                col: mustColumn(t, r.column, where), op: r.op || 'eq',
                valCol: r.valueCol ? mustColumn(t, r.value, where) : -1, value: r.value,
                outCol: r.outputCol ? mustColumn(t, r.output, where) : -1, output: autoType(isBlank(r.output) ? '' : String(r.output))
            }
        })
        const elseCol = s.elseCol ? mustColumn(t, s.elseValue, 'If / then column (else)') : -1
        const elseVal = autoType(isBlank(s.elseValue) ? '' : String(s.elseValue))
        const out = cloneTable(t)
        out.columns.push(name)
        out.formats.push(null)
        out.rows.forEach(r => {
            let v = elseCol >= 0 ? r[elseCol] : elseVal
            for (let k = 0; k < plan.length; k++) {
                const p = plan[k]
                if (filterTest(r[p.col], p.op, p.valCol >= 0 ? r[p.valCol] : p.value, t.formats[p.col])) { v = p.outCol >= 0 ? r[p.outCol] : p.output; break }
            }
            r.push(v === undefined ? null : v)
        })
        // a copied column keeps its number format when every rule copies the same column
        // (results typed as a value must be blank: a typed number or text has no date / money format)
        const copied = plan.map(p => p.outCol).concat([elseCol]).filter(c => c >= 0)
        const typedBlank = plan.every(p => p.outCol >= 0 || isBlank(p.output)) && (elseCol >= 0 || isBlank(elseVal))
        if (copied.length && copied.every(c => c === copied[0]) && typedBlank) out.formats[out.columns.length - 1] = t.formats[copied[0]] || null
        return out
    }

    // ---------- 2.1: compare tables, running total / rank, check rules, clean column names ----------

    // Numbers for the count line of a form ("12 changed · 3 added"), kept beside the result table. Not saved, not copied.
    const STEP_INFO = new WeakMap()
    function stepInfo(table) { return (table && STEP_INFO.get(table)) || null }

    function squash(s) { return String(s).replace(/\s+/g, ' ').replace(/^ | $/g, '') }

    // A cell as a number: real numbers and text numbers ("1,200.50", "RM 50", "(150)", "12%"). TRUE / FALSE, errors, other text: null.
    function cellNum(v) {
        if (typeof v === 'number') return isFinite(v) ? v : null
        return typeof v === 'string' ? parseNumberLoose(v) : null
    }

    // 1250 -> "1,250.00" (for messages)
    function numWords(n, dec) {
        const txt = Math.abs(n).toFixed(dec === undefined ? 2 : dec), p = txt.split('.')
        p[0] = groupThousands(p[0])
        return (n < 0 && /[1-9]/.test(txt) ? '-' : '') + p.join('.')
    }
    // 1250.5 -> "1,250.5" (only the decimals it needs, at most 4)
    function numPlain(n) {
        const txt = String(Math.round(Math.abs(n) * 1e4) / 1e4)
        if (/e/i.test(txt)) return String(n)
        const p = txt.split('.')
        p[0] = groupThousands(p[0])
        return (n < 0 && /[1-9]/.test(txt) ? '-' : '') + p.join('.')
    }
    // A cell as a person reads it, with its number format ("1,250.00", "31/12/2024")
    function showText(v, fmt) {
        if (isBlank(v)) return '(blank)'
        if (typeof v === 'number' && fmt && !/^general$/i.test(fmt)) {
            try { return formatSample(v, fmt).replace(/ \(red\)$/, '') } catch (e) { /* plain text below */ }
        }
        return textOf(v, fmt)
    }
    function tolOf(v, dflt, where) {
        if (isBlank(v) || String(v).trim() === '') return dflt
        const n = cellNum(v)
        if (n === null || n < 0) throw err(where + ': the tolerance must be a number, 0 or more')
        return n
    }

    function newStep21(type) {
        switch (type) {
            case 'compare': return { type: 'compare', source: null, leftKeys: [''], rightKeys: [''], side: 'new', columns: null,
                ignoreCase: false, ignoreSpaces: false, tolerance: 0.005, show: 'changes', layout: 'side', statusName: 'Status' }
            case 'window': return { type: 'window', op: 'runtotal', column: '', groupBy: [], name: '', n: 3 }
            case 'validate': return { type: 'validate', name: 'Issues', only: 'all', rules: [{ kind: 'notblank', columns: [] }] }
        }
        return { type: 'cleannames', spaces: true, lineBreaks: true, symbols: false, case: 'keep' }
    }

    function stepSummary21(s) {
        switch (s.type) {
            case 'compare': {
                const keys = (s.leftKeys || []).filter(k => !isBlank(k)).map(squash)
                return 'Compare with ' + sourceShortName(s.source) + (keys.length ? ' by ' + listShort(keys) : '') +
                    (s.show === 'all' ? ', all rows' : ', changes only')
            }
            case 'window': return '"' + (String(s.name || '').trim() || windowName(s)) + '"' +
                ((s.groupBy || []).length ? ', restart for each ' + listShort(s.groupBy.map(squash)) : '')
            case 'validate': {
                const rules = (s.rules || []).filter(Boolean)
                return '"' + (s.name || 'Issues') + '": ' + (rules.map(validateRuleText).join('; ') || '(no rules yet)') +
                    (s.only === 'bad' ? ' · only rows with a problem' : s.only === 'good' ? ' · only rows without a problem' : '')
            }
        }
        const parts = []
        if (s.lineBreaks !== false) parts.push('line breaks')
        if (s.spaces !== false) parts.push('extra spaces')
        if (s.symbols) parts.push('symbols')
        return 'All column names: ' + (parts.length ? 'remove ' + parts.join(', ') : 'no cleaning') +
            (s.case === 'upper' ? ', UPPER CASE' : s.case === 'lower' ? ', lower case' : s.case === 'proper' ? ', Capitalize Each Word' : '')
    }

    // --- Compare tables ---

    const COMPARE_WORDS = { added: 'Added', removed: 'Removed', changed: 'Changed', same: 'Same' }

    // For Compare a code with leading zeros ("007") is text, not the number 7
    function compareNum(v) {
        if (typeof v === 'number') return isFinite(v) ? v : null
        if (typeof v !== 'string' || !/\d/.test(v) || /^\s*[-+]?0\d/.test(v)) return null
        return parseNumberLoose(v)
    }

    // Which column of the second table goes with each non-key column of this table (other: null = no such column there).
    function comparePairs(leftCols, rightCols, leftKeys, rightKeys) {
        const li = (leftKeys || []).map(k => findColumn(leftCols, k)), ri = (rightKeys || []).map(k => findColumn(rightCols, k))
        const lrest = leftCols.filter((c, i) => li.indexOf(i) < 0), rrest = rightCols.filter((c, i) => ri.indexOf(i) < 0)
        return matchColumns(rrest, lrest, 'smart').map(m => ({ column: m.from, other: m.to, how: m.how }))
    }

    /*
     * Compare this table with another one by key columns.
     *   s.side: this table is the 'new' (default) or the 'old' version.
     *   Rows with the same key are paired in order (1st with 1st, 2nd with 2nd); extra ones are Added / Removed.
     *   Rows come out in the order of the new table. A removed row is placed after the row that was above it in the
     *   old table (so a removed item stays inside its section); removed rows from the very top come first.
     */
    function stepCompare(t, s, ctx) {
        if (!s.source) throw err('Compare tables: pick the second table')
        const other = ctx.resolveSource(s.source)
        const li = [], ri = []
        const nk = Math.max((s.leftKeys || []).length, (s.rightKeys || []).length)
        for (let k = 0; k < nk; k++) {
            const a = (s.leftKeys || [])[k], b = (s.rightKeys || [])[k]
            if (isBlank(a) && isBlank(b)) continue
            if (isBlank(a) || isBlank(b)) throw err('Compare tables: pick matching key columns for both tables')
            li.push(mustColumn(t, a, 'Compare (this table)'))
            ri.push(mustColumn(other, b, 'Compare (second table)'))
        }
        if (!li.length) throw err('Compare tables: pick matching key columns for both tables')
        const W = t.columns.length
        const mate = {} // column of this table -> column of the second table
        comparePairs(t.columns, other.columns, li.map(i => t.columns[i]), ri.map(i => other.columns[i])).forEach(p => {
            if (p.other !== null) mate[t.columns.indexOf(p.column)] = other.columns.indexOf(p.other)
        })
        li.forEach((i, k) => { mate[i] = ri[k] })
        let cmp
        if (Array.isArray(s.columns)) {
            cmp = []
            s.columns.forEach(c => {
                const i = mustColumn(t, c, 'Compare (this table)')
                if (li.indexOf(i) >= 0 || cmp.indexOf(i) >= 0) return
                if (mate[i] === undefined) throw err('Compare tables: the second table has no column like "' + squash(t.columns[i]) + '". Untick it under "Columns to compare".')
                cmp.push(i)
            })
            cmp.sort((a, b) => a - b)
        } else cmp = t.columns.map((c, i) => i).filter(i => li.indexOf(i) < 0 && mate[i] !== undefined)
        const tol = tolOf(s.tolerance, 0.005, 'Compare tables')
        const ic = !!s.ignoreCase, isp = !!s.ignoreSpaces
        const layout = s.layout === 'text' ? 'text' : 'side'
        const thisNew = s.side !== 'old'
        const N = thisNew ? t : other, O = thisNew ? other : t
        // where each column of this table sits in a row of the new / the old table (-1 = not there)
        const nAt = [], oAt = []
        for (let i = 0; i < W; i++) {
            const m = mate[i] === undefined ? -1 : mate[i]
            nAt.push(thisNew ? i : m)
            oAt.push(thisNew ? m : i)
        }
        const keyOf = (row, at) => {
            let k = ''
            for (let j = 0; j < li.length; j++) {
                let x = normKey(row[at[li[j]]], ic)
                if (isp) x = squash(x)
                k += (j ? '\u0001' : '') + x
            }
            return k
        }
        const keyText = (row, at) => li.map(i => (isBlank(row[at[i]]) ? '(blank)' : textOf(row[at[i]], t.formats[i]))).join(' / ')

        // pair the rows: a Map on the keys of the old table, used up in order
        const oldQ = new Map(), dups = new Set()
        let dupExample = null
        O.rows.forEach((r, j) => {
            const k = keyOf(r, oAt), q = oldQ.get(k)
            if (q) { q.list.push(j); if (!dups.has(k)) { dups.add(k); dupExample = dupExample || keyText(r, oAt) } }
            else oldQ.set(k, { list: [j], pos: 0 })
        })
        const pair = new Array(N.rows.length), usedBy = new Array(O.rows.length)
        for (let j = 0; j < usedBy.length; j++) usedBy[j] = -1
        const seenNew = new Set()
        N.rows.forEach((r, i) => {
            const k = keyOf(r, nAt)
            if (seenNew.has(k)) { if (!dups.has(k)) { dups.add(k); dupExample = dupExample || keyText(r, nAt) } } else seenNew.add(k)
            const q = oldQ.get(k)
            if (q && q.pos < q.list.length) { const j = q.list[q.pos++]; pair[i] = j; usedBy[j] = i } else pair[i] = -1
        })

        // number columns get a "(diff)" column (dates and mostly-text columns do not)
        const isNum = {}
        if (layout === 'side') cmp.forEach(i => {
            if (looksDateFormat(t.formats[i]) || looksDateFormat(other.formats[mate[i]])) return
            let nums = 0, filled = 0
            const scan = (rows, at) => {
                for (let k = 0; k < rows.length; k++) {
                    const v = rows[k][at]
                    if (isBlank(v)) continue
                    filled++
                    if (compareNum(v) !== null) nums++
                }
            }
            scan(N.rows, nAt[i])
            scan(O.rows, oAt[i])
            isNum[i] = nums > 0 && nums * 2 >= filled
        })

        // the new columns never take the name of a column of this table
        const names = t.columns.slice()
        const take = wanted => { const n = uniqueName(names, wanted); names.push(n); return n }
        const columns = [take(String(s.statusName || '').trim() || 'Status'), take('Changed columns')]
        const formats = [null, null]
        const parts = []
        const isCmp = {}
        cmp.forEach(i => { isCmp[i] = true })
        for (let i = 0; i < W; i++) {
            const fmt = t.formats[i] || (mate[i] !== undefined ? other.formats[mate[i]] : null) || null
            if (!isCmp[i] || layout === 'text') {
                columns.push(t.columns[i]); formats.push(fmt); parts.push({ kind: isCmp[i] ? 'text' : 'plain', i: i, fmt: fmt })
                continue
            }
            columns.push(take(t.columns[i] + ' (old)')); formats.push(fmt); parts.push({ kind: 'old', i: i })
            columns.push(take(t.columns[i] + ' (new)')); formats.push(fmt); parts.push({ kind: 'new', i: i })
            if (isNum[i]) { columns.push(take(t.columns[i] + ' (diff)')); formats.push(fmt); parts.push({ kind: 'diff', i: i }) }
        }

        const sameCell = (a, b) => {
            const ab = isp ? blankish(a) : isBlank(a), bb = isp ? blankish(b) : isBlank(b)
            if (ab || bb) return ab && bb
            if (a === b) return true
            const na = compareNum(a), nb = compareNum(b)
            if (na !== null && nb !== null) return Math.abs(na - nb) <= tol + 1e-9
            let sa = typeof a === 'string' ? a : textOf(a, null), sb = typeof b === 'string' ? b : textOf(b, null)
            if (isp) { sa = squash(sa); sb = squash(sb) }
            if (ic) { sa = sa.toLowerCase(); sb = sb.toLowerCase() }
            return sa === sb
        }
        const counts = { changed: 0, added: 0, removed: 0, same: 0 }
        const showAll = s.show === 'all'
        const rows = [], chg = new Array(W)
        const emit = (nr, or) => {
            let status
            if (nr && or) {
                let any = false
                for (let c = 0; c < cmp.length; c++) {
                    const i = cmp[c]
                    chg[i] = !sameCell(or[oAt[i]], nr[nAt[i]])
                    if (chg[i]) any = true
                }
                status = any ? 'changed' : 'same'
            } else status = nr ? 'added' : 'removed'
            counts[status]++
            if (status === 'same' && !showAll) return
            const row = [COMPARE_WORDS[status], status === 'changed' ? cmp.filter(i => chg[i]).map(i => squash(t.columns[i])).join(', ') : null]
            for (let p = 0; p < parts.length; p++) {
                const part = parts[p], i = part.i
                const nv = nr && nAt[i] >= 0 ? nr[nAt[i]] : undefined, ov = or && oAt[i] >= 0 ? or[oAt[i]] : undefined
                let v
                switch (part.kind) {
                    case 'old': v = ov; break
                    case 'new': v = nv; break
                    case 'diff': {
                        const a = compareNum(ov), b = compareNum(nv)
                        v = a === null && b === null ? null : cleanNum((b || 0) - (a || 0)) // a missing side counts as 0, so the column adds up
                        break
                    }
                    case 'text':
                        if (status === 'changed' && chg[i]) { v = showText(ov, part.fmt) + ' → ' + showText(nv, part.fmt); break }
                    // falls through
                    default: v = nv !== undefined ? nv : ov
                }
                row.push(v === undefined ? null : v)
            }
            rows.push(row)
        }
        const after = new Array(N.rows.length), top = []
        let last = -1
        for (let j = 0; j < O.rows.length; j++) {
            if (usedBy[j] >= 0) { last = usedBy[j]; continue }
            if (last < 0) top.push(j); else (after[last] || (after[last] = [])).push(j)
        }
        top.forEach(j => emit(null, O.rows[j]))
        N.rows.forEach((r, i) => {
            emit(r, pair[i] >= 0 ? O.rows[pair[i]] : null)
            if (after[i]) after[i].forEach(j => emit(null, O.rows[j]))
        })
        const out = { columns: columns, rows: rows, formats: formats }
        STEP_INFO.set(out, {
            changed: counts.changed, added: counts.added, removed: counts.removed, same: counts.same,
            dupKeys: dups.size, dupExample: dupExample, compared: cmp.map(i => t.columns[i])
        })
        return out
    }

    // --- Running total / rank ---

    const WINDOW_OPS = {
        runtotal: 'Running total', runcount: 'Running count (1, 2, 3…)', pcttotal: '% of total', pctgroup: '% of group total',
        cumpct: 'Cumulative %', rankdesc: 'Rank (largest = 1)', rankasc: 'Rank (smallest = 1)',
        diff: 'Difference from the previous row', pctchange: '% change from the previous row',
        prev: 'Previous value', next: 'Next value', movavg: 'Moving average of N rows'
    }
    const WINDOW_SHORT = {
        runtotal: 'Running total', pcttotal: '% of total', pctgroup: '% of group', cumpct: 'Cumulative %', rankdesc: 'Rank', rankasc: 'Rank',
        diff: 'Change', pctchange: '% change', prev: 'Previous', next: 'Next', movavg: 'Moving average'
    }
    // The name the new column gets when the name box is empty
    function windowName(s) {
        s = s || {}
        const op = s.op || 'runtotal'
        if (op === 'runcount') return 'Running count'
        return (WINDOW_SHORT[op] || op) + ' of ' + (isBlank(s.column) ? '?' : squash(s.column))
    }

    /*
     * A new column calculated down the rows, in the row order as it is. s.groupBy: start again for each group.
     * Text numbers count as numbers. Blank cells count as 0 for totals, and stay blank for rank, % and previous / next.
     */
    function stepWindow(t, s) {
        const where = 'Running total / rank'
        const op = s.op || 'runtotal'
        if (!WINDOW_OPS[op]) throw err(where + ': unknown calculation ' + op)
        const ci = op === 'runcount' ? -1 : mustColumn(t, s.column, where)
        const gi = (s.groupBy || []).filter(c => !isBlank(c)).map(c => mustColumn(t, c, where + ' (restart for each)'))
        let name = String(s.name || '').trim()
        if (name) { if (findColumn(t.columns, name) >= 0) throw err(where + ': a column named "' + name + '" already exists') }
        else name = uniqueName(t.columns, windowName({ op: op, column: ci >= 0 ? t.columns[ci] : '' }))
        let n = 0
        if (op === 'movavg') {
            n = intOf(s.n)
            if (!(n >= 1)) throw err(where + ': type how many rows the moving average uses (1 or more)')
        }
        const rows = t.rows, len = rows.length
        const gid = new Array(len), num = new Array(len), res = new Array(len)
        let groups = 1
        if (gi.length) {
            const index = new Map()
            groups = 0
            for (let k = 0; k < len; k++) {
                const key = rowKey(rows[k], gi, false)
                let g = index.get(key)
                if (g === undefined) { g = groups++; index.set(key, g) }
                gid[k] = g
            }
        } else for (let k = 0; k < len; k++) gid[k] = 0
        for (let k = 0; k < len; k++) { num[k] = ci >= 0 ? cellNum(rows[k][ci]) : null; res[k] = null }
        const perGroup = v => { const a = new Array(groups); for (let g = 0; g < groups; g++) a[g] = v; return a }
        switch (op) {
            case 'runtotal': {
                const acc = perGroup(0)
                for (let k = 0; k < len; k++) { acc[gid[k]] += num[k] || 0; res[k] = cleanNum(acc[gid[k]]) }
                break
            }
            case 'runcount': {
                const acc = perGroup(0)
                for (let k = 0; k < len; k++) res[k] = ++acc[gid[k]]
                break
            }
            case 'pcttotal': case 'pctgroup': case 'cumpct': {
                const tot = perGroup(0), acc = perGroup(0)
                let all = 0
                for (let k = 0; k < len; k++) { tot[gid[k]] += num[k] || 0; all += num[k] || 0 }
                for (let k = 0; k < len; k++) {
                    const g = gid[k], d = op === 'pcttotal' ? all : tot[g]
                    if (op === 'cumpct') { acc[g] += num[k] || 0; res[k] = d ? cleanNum(acc[g] / d) : null }
                    else res[k] = num[k] === null || !d ? null : cleanNum(num[k] / d)
                }
                break
            }
            case 'rankdesc': case 'rankasc': {
                const lists = perGroup(null).map(() => [])
                for (let k = 0; k < len; k++) if (num[k] !== null) lists[gid[k]].push(k)
                const dir = op === 'rankdesc' ? -1 : 1
                lists.forEach(list => {
                    list.sort((a, b) => ((num[a] - num[b]) * dir) || (a - b))
                    let rank = 0
                    list.forEach((k, pos) => { if (pos === 0 || num[k] !== num[list[pos - 1]]) rank = pos + 1; res[k] = rank }) // ties share a rank: 1, 1, 3
                })
                break
            }
            case 'diff': case 'pctchange': case 'prev': case 'next': {
                const lastAt = perGroup(-1), back = op === 'next'
                for (let j = 0; j < len; j++) {
                    const k = back ? len - 1 - j : j
                    const p = lastAt[gid[k]]
                    lastAt[gid[k]] = k
                    if (p < 0) continue
                    if (op === 'prev' || op === 'next') res[k] = rows[p][ci]
                    else if (num[k] === null || num[p] === null) res[k] = null
                    else if (op === 'diff') res[k] = cleanNum(num[k] - num[p])
                    else res[k] = num[p] === 0 ? null : cleanNum((num[k] - num[p]) / Math.abs(num[p]))
                }
                break
            }
            case 'movavg': {
                const mem = perGroup(null).map(() => ({ q: [], sum: 0, cnt: 0 }))
                for (let k = 0; k < len; k++) {
                    const m = mem[gid[k]], v = num[k]
                    m.q.push(v)
                    if (v !== null) { m.sum += v; m.cnt++ }
                    if (m.q.length > n) { const old = m.q.shift(); if (old !== null) { m.sum -= old; m.cnt-- } }
                    if (!m.cnt) m.sum = 0
                    res[k] = m.cnt ? cleanNum(m.sum / m.cnt) : null
                }
                break
            }
        }
        const cf = ci >= 0 ? (t.formats[ci] || null) : null
        let fmt = cf
        if (op === 'pcttotal' || op === 'pctgroup' || op === 'cumpct' || op === 'pctchange') fmt = '0.0%'
        else if (op === 'runcount' || op === 'rankdesc' || op === 'rankasc') fmt = null
        else if (op !== 'prev' && op !== 'next' && looksDateFormat(cf)) fmt = null
        const out = cloneTable(t)
        out.columns.push(name)
        out.formats.push(fmt)
        out.rows.forEach((r, k) => r.push(res[k] === undefined ? null : res[k]))
        return out
    }

    // --- Check rules ---

    const VALIDATE_KINDS = {
        notblank: 'Must not be blank', unique: 'Must not repeat', number: 'Must be a number', range: 'Must be between',
        oneof: 'Must be one of a list', product: 'A × B must equal a column', sum: 'Columns must add up to a column'
    }

    function validateRuleText(r) {
        const cols = (r.columns || []).map(squash), c = isBlank(r.column) ? '?' : squash(r.column)
        const has = v => !isBlank(v) && String(v).trim() !== ''
        switch (r.kind) {
            case 'notblank': return listShort(cols) + ' not blank'
            case 'unique': return (cols.join(' + ') || '(no columns)') + ' not repeated'
            case 'number': return listShort(cols) + ' is a number'
            case 'range': return c + (has(r.min) && has(r.max) ? ' between ' + r.min + ' and ' + r.max : has(r.min) ? ' at least ' + r.min : has(r.max) ? ' at most ' + r.max : ' in a range')
            case 'oneof': return c + ' one of ' + (r.values || []).length + ' value(s)'
            case 'product': return squash(r.result || '?') + ' = ' + squash(r.a || '?') + ' × ' + squash(r.b || '?')
            case 'sum': return squash(r.result || '?') + ' = sum of ' + listShort(cols)
        }
        return String(r.kind || '?')
    }

    /*
     * Adds a column that says what is wrong in each row (blank = the row is fine; several problems are joined with "; ").
     *   { type: 'validate', name: 'Issues', only: 'all' | 'bad' | 'good', rules: [...] }   rules that are not filled in yet are skipped.
     * Row numbers in the messages ("also in row 12") are the row numbers before this step.
     */
    function stepValidate(t, s) {
        const W = 'Check rules'
        const name = String(s.name || '').trim() || 'Issues'
        if (findColumn(t.columns, name) >= 0) throw err(W + ': a column named "' + name + '" already exists')
        const rows = t.rows, len = rows.length
        const issues = new Array(len)
        const say = (k, msg) => { const a = issues[k]; if (!a) issues[k] = [msg]; else if (a.indexOf(msg) < 0) a.push(msg) }
        const label = i => squash(t.columns[i])
        const short = v => { const x = squash(textOf(v, null)); return x.length > 30 ? x.slice(0, 28) + '…' : x }
        const has = v => !isBlank(v) && String(v).trim() !== ''
        let used = 0
        ;(s.rules || []).forEach((r, n) => {
            if (!r) return
            const where = W + ' (rule ' + (n + 1) + ')'
            const cols = (r.columns || []).filter(has)
            switch (r.kind) {
                case 'notblank': {
                    if (!cols.length) return
                    const idx = cols.map(c => mustColumn(t, c, where))
                    for (let k = 0; k < len; k++) idx.forEach(i => { if (blankish(rows[k][i])) say(k, label(i) + ' is blank') })
                    break
                }
                case 'unique': {
                    if (!cols.length) return
                    const idx = cols.map(c => mustColumn(t, c, where))
                    const seen = new Map()
                    for (let k = 0; k < len; k++) {
                        const row = rows[k]
                        if (idx.every(i => blankish(row[i]))) continue // blank is not a repeat: use "must not be blank" for that
                        let key = ''
                        for (let j = 0; j < idx.length; j++) key += (j ? '\u0001' : '') + squash(normKey(row[idx[j]], true))
                        const list = seen.get(key)
                        if (list) list.push(k); else seen.set(key, [k])
                    }
                    const what = idx.map(label).join(' + ')
                    seen.forEach(list => {
                        if (list.length < 2) return
                        const more = list.length > 2 ? ' and ' + (list.length - 2) + ' more' : ''
                        list.forEach((k, j) => say(k, what + ' ' + idx.map(i => (blankish(rows[k][i]) ? '(blank)' : short(rows[k][i]))).join(' / ') +
                            ' is repeated (also in row ' + ((j === 0 ? list[1] : list[0]) + 1) + more + ')'))
                    })
                    break
                }
                case 'number': {
                    if (!cols.length) return
                    const idx = cols.map(c => mustColumn(t, c, where))
                    for (let k = 0; k < len; k++) idx.forEach(i => {
                        const v = rows[k][i]
                        if (blankish(v) || typeof v === 'number') return
                        if (isErrorValue(v)) say(k, label(i) + ' has an error (' + v + ')')
                        else if (cellNum(v) === null) say(k, label(i) + ' is not a number ("' + short(v) + '")')
                    })
                    break
                }
                case 'range': {
                    if (!has(r.column) || (!has(r.min) && !has(r.max))) return
                    const i = mustColumn(t, r.column, where), fmt = t.formats[i], isDate = looksDateFormat(fmt)
                    const bound = (x, word) => {
                        if (!has(x)) return null
                        let b = cellNum(x)
                        if (b === null && isDate) b = parseDate(String(x), 'dmy')
                        if (b === null) throw err(where + ': the ' + word + ' must be a number' + (isDate ? ' or a date' : ''))
                        return b
                    }
                    const min = bound(r.min, 'minimum'), max = bound(r.max, 'maximum')
                    const show = x => (isDate ? showText(x, fmt) : numPlain(x))
                    for (let k = 0; k < len; k++) {
                        const x = cellNum(rows[k][i])
                        if (x === null) continue // blank or text: the other rules say so
                        if (min !== null && x < min - 1e-9) say(k, label(i) + ' is ' + show(x) + ' but must be ' + show(min) + ' or more')
                        else if (max !== null && x > max + 1e-9) say(k, label(i) + ' is ' + show(x) + ' but must be ' + show(max) + ' or less')
                    }
                    break
                }
                case 'oneof': {
                    const vals = (Array.isArray(r.values) ? r.values : []).filter(has)
                    if (!has(r.column) || !vals.length) return
                    const i = mustColumn(t, r.column, where)
                    const key = v => { const x = toNum(v); return x !== null ? 'n:' + x : 's:' + String(v).toLowerCase().replace(/\s+/g, '') } // case and spaces ignored
                    const ok = new Set(vals.map(key))
                    const listed = vals.slice(0, 6).map(v => squash(String(v))).join(', ') + (vals.length > 6 ? ', …' : '')
                    for (let k = 0; k < len; k++) {
                        const v = rows[k][i]
                        if (blankish(v) || ok.has(key(v))) continue
                        say(k, label(i) + ' is "' + short(v) + '", not one of: ' + listed)
                    }
                    break
                }
                case 'product': {
                    if (!has(r.a) || !has(r.b) || !has(r.result)) return
                    const ai = mustColumn(t, r.a, where), bi = mustColumn(t, r.b, where), ri = mustColumn(t, r.result, where)
                    const tol = tolOf(r.tolerance, 0.01, where)
                    for (let k = 0; k < len; k++) {
                        const a = cellNum(rows[k][ai]), b = cellNum(rows[k][bi]), c = cellNum(rows[k][ri])
                        if (a === null || b === null || c === null) continue // a blank (or text) in any of the three: skipped
                        const p = cleanNum(a * b)
                        if (Math.abs(c - p) > tol + 1e-9) say(k, label(ri) + ' is ' + numWords(c) + ' but ' + label(ai) + ' × ' + label(bi) + ' = ' + numWords(p) +
                            ' (difference ' + numWords(cleanNum(c - p)) + ')')
                    }
                    break
                }
                case 'sum': {
                    if (!cols.length || !has(r.result)) return
                    const idx = cols.map(c => mustColumn(t, c, where)), ri = mustColumn(t, r.result, where)
                    const tol = tolOf(r.tolerance, 0.01, where)
                    const what = idx.length > 4 ? 'the ' + idx.length + ' columns add up to ' : idx.map(label).join(' + ') + ' = '
                    for (let k = 0; k < len; k++) {
                        const c = cellNum(rows[k][ri])
                        if (c === null) continue
                        let sum = 0
                        for (let j = 0; j < idx.length; j++) sum += cellNum(rows[k][idx[j]]) || 0
                        sum = cleanNum(sum)
                        if (Math.abs(c - sum) > tol + 1e-9) say(k, label(ri) + ' is ' + numWords(c) + ' but ' + what + numWords(sum) +
                            ' (difference ' + numWords(cleanNum(c - sum)) + ')')
                    }
                    break
                }
                default: throw err(where + ': unknown kind of rule "' + r.kind + '"')
            }
            used++
        })
        if (!used) throw err(W + ': pick a column in the first rule')
        const only = s.only === 'bad' || s.only === 'good' ? s.only : 'all'
        const out = { columns: t.columns.concat([name]), rows: [], formats: t.formats.concat([null]) }
        const samples = []
        let bad = 0
        for (let k = 0; k < len; k++) {
            const text = issues[k] ? issues[k].join('; ') : null
            if (text) { bad++; if (samples.length < 5) samples.push({ row: k + 1, text: text }) }
            if (only === 'all' || (only === 'bad') === !!text) out.rows.push(rows[k].concat([text]))
        }
        STEP_INFO.set(out, { bad: bad, total: len, samples: samples })
        return out
    }

    // --- Clean column names ---

    // everything that is not a letter, a digit, a space or one of _ - ( ) % /
    const NAME_SYMBOLS = /[!"#$&'*+,.:;<=>?@\[\\\]^`{|}~¡-©«-±´¶-¸»-¿×÷‐-‧‰-⁞₠-⃏℀-⅏←-⯿、-〃〈-】〔-〟！-／：-＠［-｀｛-･]/g

    // { type: 'cleannames', spaces, lineBreaks, symbols, case } -> the new names, still unique
    function cleanColumnNames(columns, s) {
        s = s || {}
        const out = []
        columns.forEach((c, i) => {
            let x = String(c === null || c === undefined ? '' : c)
            if (s.lineBreaks !== false) x = x.replace(/[ \t]*[\r\n]+[ \t]*/g, ' ')
            if (s.symbols) x = x.replace(NAME_SYMBOLS, '')
            if (s.spaces !== false) x = x.replace(/[​﻿]/g, '').replace(/[ \t ]+/g, ' ').replace(/^\s+|\s+$/g, '')
            if (s.case === 'upper' || s.case === 'lower' || s.case === 'proper') x = textOp(x, s.case)
            if (x.trim() === '') x = 'Column' + (i + 1)
            out.push(uniqueName(out, x))
        })
        return out
    }

    function stepCleanNames(t, s) {
        const out = cloneTable(t)
        out.columns = cleanColumnNames(t.columns, s)
        return out
    }


    // ---------- column profile (shown above the preview) ----------

    function profileColumn(t, i) {
        let blanks = 0, errors = 0, nums = 0, min = null, max = null, nmin = null, nmax = null
        // numbers and other values are counted apart (the number 1 and the text "1" are two values)
        const seenNum = new Set(), seenOther = new Set()
        const rows = t.rows
        for (let k = 0; k < rows.length; k++) {
            const v = rows[k][i]
            if (v === null || v === undefined || v === '') { blanks++; continue }
            if (typeof v === 'number') {
                seenNum.add(v)
                nums++
                if (nmin === null || v < nmin) nmin = v
                if (nmax === null || v > nmax) nmax = v
                continue
            }
            if (typeof v === 'string') {
                if (v.charCodeAt(0) <= 32 && v.trim() === '') { blanks++; continue }
                if (v.charCodeAt(0) === 35 && isErrorValue(v)) { errors++; continue }
            }
            seenOther.add(v)
        }
        // smallest / largest text: each different value is compared once, in the order it was first seen
        seenOther.forEach(v => {
            if (min === null || compare(v, min) < 0) min = v
            if (max === null || compare(v, max) > 0) max = v
        })
        const seen = { size: seenNum.size + seenOther.size }
        const filled = t.rows.length - blanks - errors
        const numeric = filled > 0 && nums === filled
        return {
            rows: t.rows.length, blanks: blanks, errors: errors, distinct: seen.size, unique: seen.size === filled && filled > 0,
            numeric: numeric, min: numeric ? nmin : (nums && !min ? nmin : min), max: numeric ? nmax : (nums && !max ? nmax : max)
        }
    }
    function profileTable(t) { return t.columns.map((c, i) => profileColumn(t, i)) }

    // ---------- CSV text -> 2D array ----------

    function detectDelimiter(text) {
        const line = String(text).split(/\r?\n/).filter(l => l.trim() !== '').slice(0, 5)
        let best = ',', bestScore = 0
        ;[',', ';', '\t', '|'].forEach(d => {
            // delimiters inside "quotes" do not count
            const counts = line.map(l => {
                let n = 0, q = false
                for (let i = 0; i < l.length; i++) {
                    if (l[i] === '"') q = !q
                    else if (!q && l[i] === d) n++
                }
                return n
            })
            if (!counts.length || !counts[0]) return
            const same = counts.every(c => c === counts[0])
            const score = counts[0] * (same ? 2 : 1)
            if (score > bestScore) { bestScore = score; best = d }
        })
        return best
    }
    function parseCSV(text, delimiter) {
        text = String(text === null || text === undefined ? '' : text)
        if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1)
        const d = delimiter && delimiter !== 'auto' ? (delimiter === 'TAB' ? '\t' : delimiter) : detectDelimiter(text)
        const rows = []
        let row = [], cell = '', q = false, quoted = false, i = 0
        // a number with spaces around it (" 12") is still a number; quoted cells stay text
        const unquoted = c => { const n = autoType(c.trim()); return typeof n === 'number' ? n : autoType(c) }
        const pushCell = () => { row.push(quoted ? cell : unquoted(cell)); cell = ''; quoted = false }
        while (i < text.length) {
            const ch = text[i]
            if (q) {
                if (ch === '"') {
                    if (text[i + 1] === '"') { cell += '"'; i += 2; continue }
                    q = false; i++; continue
                }
                cell += ch; i++; continue
            }
            if (ch === '"' && cell.trim() === '') { cell = ''; q = true; quoted = true; i++; continue }
            if (ch === d) { pushCell(); i++; continue }
            if (ch === '\r' || ch === '\n') {
                pushCell(); rows.push(row); row = []
                if (ch === '\r' && text[i + 1] === '\n') i++
                i++; continue
            }
            cell += ch; i++
        }
        if (cell !== '' || quoted || row.length) { pushCell(); rows.push(row) }
        // quoted cells stay text; blank quoted cells are blank; empty lines are skipped
        return rows.filter(r => !(r.length === 1 && (r[0] === '' || r[0] === null))).map(r => r.map(v => (v === '' ? null : v)))
    }

    // ---------- plain-words error help + one-click fixes ----------

    // Keys of a step that refer to columns of the step's input table
    const REF_KEYS = ['column', 'columns', 'groupBy', 'keep', 'values']
    /*
     * Change every reference to column "from" inside a step into "to". Returns how many were changed.
     * Merge: side 'right' changes the second table's key / column list, otherwise this table's keys.
     */
    function replaceColumnRefs(step, from, to, side) {
        let n = 0
        const same = v => typeof v === 'string' && v.trim().toLowerCase() === String(from).trim().toLowerCase()
        const fixKey = (o, k) => {
            const v = o[k]
            if (same(v)) { o[k] = to; n++ } else if (Array.isArray(v)) v.forEach((x, i) => { if (same(x)) { v[i] = to; n++ } })
        }
        if (!step || typeof step !== 'object') return 0
        if (step.type === 'merge') {
            if (side === 'right') { fixKey(step, 'rightKeys'); fixKey(step, 'columns') } else fixKey(step, 'leftKeys')
            return n
        }
        if (step.type === 'compare') { // keys like Merge; the columns to compare are names of this table
            if (side === 'right') fixKey(step, 'rightKeys'); else { fixKey(step, 'leftKeys'); fixKey(step, 'columns') }
            return n
        }
        if (step.type === 'rename') { fixKey(step, 'from'); return n }
        REF_KEYS.forEach(k => { if (!(k === 'values' && step.type === 'filter')) fixKey(step, k) }) // a filter's values are cell values, not columns
        ;(step.more || []).forEach(m => { if (m && step.type === 'sort') fixKey(m, 'column') })
        ;(step.aggs || []).forEach(a => { if (a) fixKey(a, 'column') })
        ;(step.rules || []).forEach(r => {
            if (!r) return
            fixKey(r, 'column')
            if (step.type === 'validate') ['columns', 'a', 'b', 'result'].forEach(k => fixKey(r, k))
            if (r.valueCol) fixKey(r, 'value')
            if (r.outputCol) fixKey(r, 'output')
        })
        if (step.type === 'conditional' && step.elseCol) fixKey(step, 'elseValue')
        if (typeof step.formula === 'string') {
            const nv = replaceFormulaRefs(step.formula, from, to)
            if (nv !== step.formula) { step.formula = nv; n++ }
        }
        return n
    }

    // [from] -> [to] in a formula, read the same way as translateFormula: text in quotes and Name[...] are left alone.
    function replaceFormulaRefs(f, from, to) {
        const want = String(from).trim().toLowerCase().replace(/\s+/g, ' ')
        let out = '', i = 0
        f = String(f)
        while (i < f.length) {
            const ch = f[i]
            if (ch === '"' || ch === "'") {
                let j = i + 1
                while (j < f.length) {
                    if (f[j] === ch) { if (f[j + 1] === ch) { j += 2; continue } break }
                    j++
                }
                out += f.slice(i, j + 1)
                i = j + 1
                continue
            }
            if (ch === '[') {
                const prev = out.length ? out[out.length - 1] : ''
                let j = -1
                if (/[A-Za-z0-9_.\]]/.test(prev)) { try { j = skipBrackets(f, i) } catch (e) { j = -1 } } // structured reference: keep
                else {
                    j = f.indexOf(']', i + 1)
                    if (j >= 0) {
                        let name = f.slice(i + 1, j).trim(), at = ''
                        if (name[0] === '@') { at = '@'; name = name.slice(1).trim() }
                        if (name.toLowerCase().replace(/\s+/g, ' ') === want) { out += '[' + at + to + ']'; i = j + 1; continue }
                    }
                }
                if (j < 0) { out += f.slice(i); break } // broken brackets: leave the rest as typed
                out += f.slice(i, j + 1)
                i = j + 1
                continue
            }
            out += ch
            i++
        }
        return out
    }

    /*
     * Turn an error into plain words and fixes the editor can apply with one click.
     *   fixes: { label, kind: 'column', from, to } | { kind: 'source' } | { kind: 'rename', key, value } | { kind: 'form' } | { kind: 'disable' }
     */
    function explainError(e, step) {
        const msg = String(e && e.message ? e.message : e || '')
        const res = { reason: msg, fixes: [] }
        let m
        if ((e && e.code === 'nocolumn') || (m = /column "(.*)" not found|Unknown column \[(.*)\]/.exec(msg))) {
            const col = e && e.column ? e.column : (m[1] || m[2])
            const sug = (e && e.suggest) || []
            res.reason = 'This step uses the column "' + col + '", but the data here has no column with that name. ' +
                'It was probably renamed, removed by an earlier step, or the source changed.'
            const side = /second table/.test(msg) ? 'right' : undefined
            sug.forEach(c => { const f = { label: 'Use "' + c + '"', kind: 'column', from: col, to: c }; if (side) f.side = side; res.fixes.push(f) })
            res.fixes.push({ label: 'Pick another column', kind: 'form' })
        } else if ((m = /^(Sheet|Table|Named range|File|Workbook) "(.*)" (not found|cannot be opened|could not be read)/i.exec(msg))) {
            res.reason = 'The source ' + m[1].toLowerCase() + ' "' + m[2] + '" cannot be found. It was renamed, moved or deleted.'
            res.fixes.push({ label: 'Choose the source again', kind: 'source' })
        } else if ((m = /a column named "(.*)" already exists/.exec(msg))) {
            res.reason = 'The new column name "' + m[1] + '" is already used. Two columns cannot have the same name.'
            const key = step && step.type === 'rename' ? 'to' : 'name'
            res.fixes.push({ label: 'Call it "' + m[1] + ' 2"', kind: 'rename', key: key, value: m[1] + ' 2' })
        } else if (/^Pick a (sheet|table|named range|query|file)$/.test(msg)) {
            res.reason = 'The source is not chosen yet: ' + msg.charAt(0).toLowerCase() + msg.slice(1) + '.'
            res.fixes.push({ label: 'Choose the source', kind: 'source' })
        } else if (/(^|: )(pick a column|tick at least|pick the second table|pick at least one|pick matching key|pick a type|pick the columns|type the new name|give the new column a name)/.test(msg) || /^Formula is empty$/.test(msg)) {
            // (only at the start of the message: "Pivot: too many new columns. Pick a column with fewer…" is not this)
            res.reason = 'This step is not finished yet: ' + (/^Formula is empty$/.test(msg) ? 'type a formula' : msg.replace(/^[^:]*:\s*/, '')) + '.'
            res.fixes.push({ label: 'Open the step settings', kind: 'form' })
        } else if (/formula/i.test(msg)) {
            res.reason = 'The formula has a mistake: ' + msg + '. Check the brackets and quotes, and use [Column Name] for columns.'
            res.fixes.push({ label: 'Edit the formula', kind: 'form' })
        } else if (/query .*(loop|itself|circular)/i.test(msg)) {
            res.reason = 'Queries use each other in a circle, so none of them can finish. ' + msg
            res.fixes.push({ label: 'Choose another source', kind: 'source' })
        }
        if (step) res.fixes.push({ label: 'Turn this step off', kind: 'disable' })
        return res
    }

    function applyStep(t, s, ctx) {
        if (!s || s.disabled) return t
        switch (s.type) {
            case 'append': return stepAppend(t, s, ctx)
            case 'merge': return stepMerge(t, s, ctx)
            case 'compare': return stepCompare(t, s, ctx)
            case 'window': return stepWindow(t, s)
            case 'validate': return stepValidate(t, s)
            case 'cleannames': return stepCleanNames(t, s)
            case 'custom': return stepCustom(t, s, ctx)
            case 'rowcalc': return stepCustom(t, asCustom(s), ctx)
            case 'select': return stepSelect(t, s)
            case 'rename': return stepRename(t, s)
            case 'filter': return stepFilter(t, s)
            case 'sort': return stepSort(t, s)
            case 'dedupe': return stepDedupe(t, s)
            case 'pivot': return stepPivot(t, s)
            case 'unpivot': return stepUnpivot(t, s)
            case 'promote': return stepPromote(t)
            case 'demote': return stepDemote(t)
            case 'skiptop': return stepSkipTop(t, s)
            case 'groupby': return stepGroupBy(t, s)
            case 'replace': return stepReplace(t, s)
            case 'fill': return stepFill(t, s)
            case 'split': return stepSplit(t, s)
            case 'combine': return stepCombine(t, s)
            case 'text': return stepText(t, s)
            case 'changetype': return stepChangeType(t, s)
            case 'extract': return stepExtract(t, s)
            case 'math': return stepMath(t, s)
            case 'removecols': return stepRemoveCols(t, s)
            case 'removeblank': return stepRemoveBlank(t, s)
            case 'keeprows': return stepKeepRows(t, s)
            case 'transpose': return stepTranspose(t, s)
            case 'index': return stepIndex(t, s)
            case 'numformat': return stepNumFormat(t, s)
            case 'errors': return stepErrors(t, s)
            case 'conditional': return stepConditional(t, s)
        }
        throw err('Unknown step type: ' + s.type)
    }

    /*
     * Run all steps on a base table.
     * opts.liveTail: custom-column steps at the END (with asValues off) are not calculated.
     *   They are returned in "live" so the writer can put real formulas on the sheet.
     * opts.snapshots: if an array is given, the table after each step is pushed into it.
     */
    function runSteps(base, steps, ctx, opts) {
        opts = opts || {}
        steps = (steps || []).filter(s => s && !s.disabled)
        let liveStart = steps.length
        if (opts.liveTail) {
            while (liveStart > 0 && isFormulaStep(steps[liveStart - 1])) liveStart--
        }
        let t = base
        for (let i = 0; i < liveStart; i++) {
            try { t = applyStep(t, steps[i], ctx) } catch (e) {
                e.stepIndex = i
                throw e
            }
            if (opts.snapshots) opts.snapshots.push(t)
        }
        const live = steps.slice(liveStart).map((s, k) => {
            try { return asCustom(s) } catch (e) { e.stepIndex = liveStart + k; throw e }
        })
        // check live formulas now, so errors show before anything is written
        const cols = t.columns.slice()
        live.forEach((s, k) => {
            try {
                const name = checkCustom({ columns: cols }, s)
                cols.push(name)
            } catch (e) { e.stepIndex = liveStart + k; throw e }
        })
        return { table: t, live: live }
    }

    PQ.engine = {
        colLetter, colNumber, isBlank, cloneTable, emptyTable, findColumn, uniqueName, makeHeaders,
        tableFrom2D, leadingBlankRows, toNum, compare, normKey, isoDateToSerial,
        translateFormula, formulaColumns, sourceLabel, sourceShortName,
        STEP_LABELS, JOIN_KINDS, FILTER_OPS, AGGS, ROW_OPS, ROW_OP_LABELS, asCustom, isFormulaStep, stepSummary, newStep, applyStep, runSteps,
        GROUP_OPS, TEXT_OPS, TYPES, EXTRACT_OPS, MATH_OPS, KEEP_MODES, groupAggName, changeTypeFailures, changeTypeBadCells,
        NUM_CATS, NUM_CAT_HELP, DATE_FORMATS, TIME_FORMATS, FRACTION_FORMATS, NEGATIVES, numFormatCode, formatSample,
        textOf, autoType, parseNumberLoose,
        FILTER_OPS_ALL, WINDOW_OPS, VALIDATE_KINDS, filterTest, sortCompare, stepInfo, comparePairs, windowName, cleanColumnNames, distinctValues, listKey,
        colKey, nameSimilarity, closestColumns, matchColumns, appendPlan, suggestJoinKeys, isErrorValue, errorText,
        profileColumn, profileTable, parseCSV, detectDelimiter, replaceColumnRefs, explainError, parseDate, looksDateFormat, serialToISO, roundTo
    }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.engine
})(typeof window !== 'undefined' ? window : globalThis)
