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

    function findColumn(columns, name) {
        if (name === null || name === undefined) return -1
        const n = String(name).trim()
        let i = columns.indexOf(n)
        if (i >= 0) return i
        const low = n.toLowerCase()
        for (i = 0; i < columns.length; i++) if (String(columns[i]).toLowerCase() === low) return i
        return -1
    }

    function mustColumn(table, name, where) {
        if (isBlank(name) || String(name).trim() === '') throw err((where ? where + ': ' : '') + 'pick a column')
        const i = findColumn(table.columns, name)
        if (i < 0) throw err((where ? where + ': ' : '') + 'column "' + name + '" not found')
        return i
    }

    function uniqueName(existing, wanted) {
        let name = wanted, k = 2
        while (findColumn(existing, name) >= 0) name = wanted + '_' + (k++)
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
        if (!f) throw err('Formula is empty')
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
                if (idx < 0) throw err('Unknown column [' + name + '] in formula')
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
        }
        return '?'
    }

    function sourceShortName(spec) {
        if (!spec) return 'Table'
        if (spec.type === 'range') return spec.sheet || 'Table'
        return spec.name || 'Table'
    }

    // ---------- steps ----------

    const STEP_LABELS = {
        append: 'Append tables',
        merge: 'Merge (join)',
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
        rowcalc: 'Sum across columns'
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
        begins: 'begins with', ends: 'ends with', blank: 'is blank', notblank: 'is not blank'
    }

    function stepSummary(step) {
        const s = step || {}
        switch (s.type) {
            case 'append': return 'Append ' + ((s.sources || []).map(sourceShortName).join(', ') || '(nothing yet)')
            case 'merge': return 'Merge with ' + sourceShortName(s.source) + ' (' + (s.kind || 'left') + ')'
            case 'custom': return 'Add "' + (s.name || '?') + '" ' + (s.formula || '')
            case 'select': return 'Keep ' + (s.columns || []).length + ' column(s)'
            case 'rename': return 'Rename "' + (s.from || '?') + '" to "' + (s.to || '?') + '"'
            case 'filter': return 'Keep rows where ' + (s.column || '?') + ' ' + (FILTER_OPS[s.op] || s.op || '') +
                (s.op === 'blank' || s.op === 'notblank' ? '' : ' ' + JSON.stringify(s.value === undefined ? '' : s.value))
            case 'sort': return 'Sort by ' + (s.column || '?') + (s.desc ? ' (Z-A)' : ' (A-Z)')
            case 'dedupe': return 'Remove duplicates' + ((s.columns || []).length ? ' by ' + s.columns.join(', ') : '')
            case 'pivot': return 'Values of ' + (s.column || '?') + ' become columns, ' + (AGGS[s.agg] || s.agg || 'Sum') + ' of ' + (s.values || '?')
            case 'promote': return 'Row 1 becomes the column names'
            case 'demote': return 'Column names go back into row 1'
            case 'rowcalc': return '"' + (s.name || '?') + '" = ' + (ROW_OP_LABELS[s.op] || 'Sum') + ' of ' + ((s.columns || []).join(', ') || '(no columns)')
            case 'skiptop': return 'Remove the first ' + (s.count || 0) + ' row(s)'
            case 'unpivot': return (s.mode === 'other' ? 'Keep ' : 'Unpivot ') + ((s.columns || []).join(', ') || '(no columns)') +
                (s.mode === 'other' ? ', unpivot the rest' : '')
        }
        return s.type || '?'
    }

    function newStep(type) {
        switch (type) {
            case 'append': return { type: 'append', sources: [], sourceColumn: '' }
            case 'merge': return { type: 'merge', source: null, kind: 'left', leftKeys: [''], rightKeys: [''], columns: null, prefix: '', ignoreCase: false }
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
        }
        throw err('Unknown step type: ' + type)
    }

    function stepAppend(t, s, ctx) {
        const sources = s.sources || []
        if (!sources.length) throw err('Append: pick at least one table to add')
        const out = cloneTable(t)
        const tagCol = s.sourceColumn ? String(s.sourceColumn).trim() : ''
        const parts = [{ table: t, label: s.baseLabel || 'Base' }]
        sources.forEach(spec => parts.push({ table: ctx.resolveSource(spec), label: sourceShortName(spec) }))
        // union of columns, in order of first appearance
        for (let p = 1; p < parts.length; p++) {
            const pt = parts[p].table
            pt.columns.forEach((c, i) => {
                const k = findColumn(out.columns, c)
                if (k < 0) {
                    out.columns.push(c)
                    out.formats.push(pt.formats[i] || null)
                    out.rows.forEach(r => r.push(null))
                } else if (!out.formats[k] && pt.formats[i]) out.formats[k] = pt.formats[i]
            })
        }
        for (let p = 1; p < parts.length; p++) {
            const pt = parts[p].table
            const map = out.columns.map(c => findColumn(pt.columns, c))
            pt.rows.forEach(r => out.rows.push(map.map(i => (i < 0 ? null : r[i]))))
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

    function filterTest(v, op, target) {
        switch (op) {
            case 'blank': return isBlank(v)
            case 'notblank': return !isBlank(v)
        }
        const sv = isBlank(v) ? '' : String(v).toLowerCase()
        const st = isBlank(target) ? '' : String(target).toLowerCase()
        switch (op) {
            case 'contains': return sv.indexOf(st) >= 0
            case 'notcontains': return sv.indexOf(st) < 0
            case 'begins': return sv.indexOf(st) === 0
            case 'ends': return st.length <= sv.length && sv.slice(sv.length - st.length) === st
        }
        let c
        if (isBlank(v) || isBlank(target)) c = (isBlank(v) && isBlank(target)) ? 0 : (isBlank(v) ? -1 : 1)
        else {
            let tv = target
            if (typeof v === 'number' && toNum(target) === null) {
                const ser = isoDateToSerial(target)
                if (ser !== null) tv = ser
            }
            c = compare(v, tv)
        }
        switch (op) {
            case 'eq': return c === 0
            case 'ne': return c !== 0
            case 'gt': return !isBlank(v) && c > 0
            case 'ge': return !isBlank(v) && c >= 0
            case 'lt': return !isBlank(v) && c < 0
            case 'le': return !isBlank(v) && c <= 0
        }
        throw err('Filter: unknown condition ' + op)
    }

    function stepFilter(t, s) {
        const i = mustColumn(t, s.column, 'Filter')
        const out = cloneTable(t)
        out.rows = out.rows.filter(r => filterTest(r[i], s.op || 'eq', s.value))
        return out
    }

    function stepSort(t, s) {
        const i = mustColumn(t, s.column, 'Sort')
        const out = cloneTable(t)
        const dir = s.desc ? -1 : 1
        const idx = out.rows.map((r, k) => k)
        idx.sort((a, b) => {
            const va = out.rows[a][i], vb = out.rows[b][i]
            if (isBlank(va) !== isBlank(vb)) return isBlank(va) ? 1 : -1 // blanks always last
            return (compare(va, vb) * dir) || (a - b)
        })
        out.rows = idx.map(k => out.rows[k])
        return out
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

    function aggregate(list, agg) {
        const vals = list.filter(v => !isBlank(v))
        switch (agg) {
            case 'count': return vals.length
            case 'countdistinct': return new Set(vals.map(v => normKey(v, false))).size
            case 'first': return vals.length ? vals[0] : null
            case 'join': return vals.length ? vals.map(String).join(', ') : null
        }
        const nums = vals.map(toNum).filter(n => n !== null)
        if (!nums.length) return null
        switch (agg) {
            case 'sum': return nums.reduce((a, b) => a + b, 0)
            case 'avg': return nums.reduce((a, b) => a + b, 0) / nums.length
            case 'min': return Math.min.apply(null, nums)
            case 'max': return Math.max.apply(null, nums)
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
            if (!headIdx.has(k)) { headIdx.set(k, heads.length); heads.push(isBlank(r[pi]) ? '(blank)' : String(r[pi]).trim()) }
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
                r.push(nums.length ? nums.reduce((a, b) => a + b, 0) : null)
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
        if (!t.rows.length) throw err('Use first row as headers: the table has no rows')
        const first = t.rows[0].map(v => (typeof v === 'number' ? String(Math.round(v * 1e10) / 1e10) : v))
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

    function applyStep(t, s, ctx) {
        if (!s || s.disabled) return t
        switch (s.type) {
            case 'append': return stepAppend(t, s, ctx)
            case 'merge': return stepMerge(t, s, ctx)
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
        STEP_LABELS, JOIN_KINDS, FILTER_OPS, AGGS, ROW_OPS, ROW_OP_LABELS, asCustom, isFormulaStep, stepSummary, newStep, applyStep, runSteps
    }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.engine
})(typeof window !== 'undefined' ? window : globalThis)
