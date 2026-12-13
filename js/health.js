/*
 * Power Query Lite - health check.
 * Plain rules (no AI): what is wrong with this table, and the steps that fix it.
 * Pure data logic, no WPS calls, so it can be tested in Node.
 *
 *   PQ.health.checkTable(table, opts) -> { score: 0..100, findings: [...], rows, columns, ms }
 *     finding: { id, level: 'problem' | 'warning' | 'tip', title, detail, count, columns: [names], rows: [0-based, at most 20],
 *                safe: true | false, fix: { label, steps: [step objects] } | null, hint: 'how to fix it by hand', good: true (only for good news) }
 *     opts.stepTypes: step types that exist (default: all of the engine). A fix that needs another type is left out.
 *     opts.filterOps: filter conditions that exist (default: all of the engine).
 *   PQ.health.fixAllSafe(table, opts) -> { steps, table, applied: [{ id, title, label, steps }], before, after }
 *     Applies every safe fix in a good order (headers, names, blank rows / columns, types, text, fill, totals, duplicates)
 *     and checks the table again after each group, because a fix can change column names and values.
 */
(function (root) {
    'use strict'
    const PQ = root.PQ = root.PQ || {}
    const E = PQ.engine || (typeof require !== 'undefined' ? require('./engine.js') : null)

    const MAX_LIST = 20          // row numbers kept per finding
    const SAMPLE = 2000          // rows used to search for calculations
    const MAX_CALC_COLS = 12     // number columns looked at for calculations
    const W_PROBLEM = 15, W_WARNING = 5 // score = 100 - 15 per problem - 5 per warning

    const GEN_NAME = /^Column\d+$/i
    const KEY_NAME = /(^|[^a-z])(item|no|num|number|code|id|ref|key|s\/n|sn|bil)([^a-z]|$)/i
    const LABEL_NAME = /section|desc|heading|trade|element|bill|group|categor|level|block|zone|locat|floor|phase|package|division|kategori|bahagian|seksyen/i
    const NOTE_NAME = /remark|note|comment|memo|catatan/i
    const WS_ANY = /^\s|\s$|[\t\r\n \u0000-\u001f\u007f​﻿]| {2}/
    const HIDDEN = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f​﻿]/
    const TOTAL_RE = /^(grand\s*total|sub\s*-?\s*total|total|jumlah\s+besar|jumlah|carried\s+forward|brought\s+forward|c\/f|b\/f)(?![a-z])\s*(.*)$/i
    // words that may follow "Total": "Total for Section A", "Total carried to summary", "Jumlah dibawa ke ringkasan"
    const TOTAL_NEXT = /^(for|of|to|c\/f|b\/f|carried|brought|amount|cost|sum|price|this|page|section|bill|collection|summary|excluding|including|excl|incl|rm|myr|keseluruhan|kecil|besar|dibawa|ke|bagi|untuk|harga|kos)(?![a-z])/i
    const STAGES = [['headers'], ['names'], ['headerrows', 'blankrows', 'emptycols'], ['numtext', 'datetext'], ['spaces'], ['fill'], ['totals'], ['duplicates']]
    const LEVEL_ORDER = { problem: 0, warning: 1, tip: 2 }
    // most important first inside a level
    const RANK = ['headers', 'numtext', 'totals', 'errors', 'headerrows', 'calc', 'fill', 'fillmaybe', 'datetext', 'spaces', 'variants',
        'blankrows', 'emptycols', 'names', 'duplicates', 'nonames', 'mixed', 'outliers', 'keydup', 'linebreaks', 'emptynamed']
    function rankOf(id) { const k = RANK.indexOf(String(id).split(':')[0]); return k < 0 ? RANK.length : k }

    // ---------- small text helpers ----------

    function fmtN(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',') }
    function plural(n, one, many) { return fmtN(n) + ' ' + (n === 1 ? one : (many || one + 's')) }
    // a value in quotes, short, with line breaks made visible
    function show(v) {
        let s = typeof v === 'string' ? v : E.textOf(v, null)
        s = s.replace(/\r\n|\r|\n/g, '↵').replace(/\t/g, '→')
        if (s.length > 32) s = s.slice(0, 30) + '…'
        return '"' + s + '"'
    }
    function colName(c) { return String(c).replace(/\s+/g, ' ').trim() }
    function listNames(names, max) {
        max = max || 4
        const a = names.slice(0, max).map(colName)
        return a.join(', ') + (names.length > max ? ' +' + (names.length - max) + ' more' : '')
    }
    function listValues(vals, max) {
        max = max || 3
        return vals.slice(0, max).map(show).join(', ') + (vals.length > max ? '…' : '')
    }
    function pushMax(arr, v) { if (arr.length < MAX_LIST) arr.push(v) }
    function pushEx(arr, v) { if (arr.length < 4 && arr.indexOf(v) < 0) arr.push(v) }
    function mergeRows(lists) {
        const seen = {}, out = []
        lists.forEach(l => l.forEach(r => { if (!seen[r]) { seen[r] = 1; out.push(r) } }))
        out.sort((a, b) => a - b)
        return out.slice(0, MAX_LIST)
    }
    function close(r, x) {
        const d = Math.abs(r - x)
        return d <= 0.01 + 1e-9 || d <= 0.001 * Math.abs(r)
    }

    // "1,200.50", "RM 50", "(150)", "12%" -> number; null for other text. Cheap test first: most text ends with a letter.
    function looseNumber(tr) {
        const n = tr.length
        if (n > 40) return null
        const c = tr.charCodeAt(n - 1)
        if (!((c >= 48 && c <= 57) || c === 37 || c === 41 || c === 46)) return null // digit % ) .
        return E.parseNumberLoose(tr)
    }
    // codes ("007"), phone numbers and other long digit runs are not numbers to add up
    function isCode(tr) { return /^[-+(]?0\d/.test(tr) || /^\+?\d{9,}$/.test(tr.replace(/[\s-]/g, '')) }

    function median(sorted) {
        const n = sorted.length
        if (!n) return 0
        return n % 2 ? sorted[(n - 1) / 2] : (sorted[n / 2 - 1] + sorted[n / 2]) / 2
    }
    // middle value of a histogram { value: count } given as an array
    function histMedian(hist, total) {
        let acc = 0
        for (let k = 0; k < hist.length; k++) { acc += hist[k]; if (acc * 2 >= total) return k }
        return 0
    }

    // ---------- the check ----------

    function checkTable(table, opts) {
        opts = opts || {}
        const t0 = Date.now()
        const out = { score: 100, findings: [], rows: 0, columns: 0, ms: 0 }
        if (!table || !table.columns || !table.rows) return out
        const cols = table.columns, rows = table.rows, formats = table.formats || []
        const W = cols.length, N = rows.length
        out.rows = N
        out.columns = W
        if (!W) return out
        const stepTypes = opts.stepTypes || Object.keys(E.STEP_LABELS)
        const filterOps = opts.filterOps || Object.keys(E.FILTER_OPS)
        const hasNotIn = filterOps.indexOf('notin') >= 0
        const findings = []
        const add = f => {
            f.columns = f.columns || []
            f.rows = (f.rows || []).slice(0, MAX_LIST)
            if (f.fix && !f.fix.steps.every(s => stepTypes.indexOf(s.type) >= 0 && (s.type !== 'filter' || filterOps.indexOf(s.op) >= 0))) f.fix = null
            if (!f.fix) f.safe = false
            findings.push(f)
        }

        // --- one pass over all cells: what is in every column and every row ---
        const st = cols.map((c, j) => ({
            j: j, name: c, blank: 0, wsOnly: 0, num: 0, bool: 0, err: 0, text: 0, numText: 0, code: 0, dmy: 0, mdy: 0,
            ws: 0, wsNum: 0, lb: 0, hidden: 0, serial: true,
            exNum: [], rNum: [], exDate: [], rDate: [], exWs: [], rWs: [], exWsN: [], rWsN: [], exLb: [], rLb: [], rErr: [], errKinds: {}, rText: [], rBool: [],
            vals: new Map(), dateFmt: E.looksDateFormat(formats[j]), gen: GEN_NAME.test(c)
        }))
        const rowFilled = new Uint16Array(N), rowText = new Uint16Array(N)
        const totalCand = [], hdrCand = [], blankRows = []
        let nBlankRows = 0
        const dupSeen = new Map(), dupRows = []
        let totalRows = null // row index -> 1 for rows found to be totals
        let nDup = 0, dupHasNumber = false
        let hdrCol = -1
        for (let j = 0; j < W; j++) if (!st[j].gen && E.toNum(cols[j]) === null) { hdrCol = j; break }
        const hdrLower = hdrCol >= 0 ? String(cols[hdrCol]).toLowerCase() : ''

        for (let i = 0; i < N; i++) {
            const r = rows[i]
            let filled = 0, texts = 0, key = '', hasNum = false
            for (let j = 0; j < W; j++) {
                let v = r[j]
                const s = st[j]
                if (v === null || v === undefined || v === '') { s.blank++; key += '\u0001'; continue }
                if (typeof v === 'number') {
                    s.num++; filled++; hasNum = true
                    key += '\u0001' + v
                    if (s.serial && !(v >= 20000 && v <= 80000 && v === Math.floor(v))) s.serial = false
                    continue
                }
                if (typeof v === 'boolean') { s.bool++; filled++; key += '\u0001' + v; pushMax(s.rBool, i); continue }
                if (typeof v !== 'string') v = String(v)
                const wsHit = WS_ANY.test(v)
                const tr = wsHit ? v.trim() : v
                if (tr === '') { // only spaces: looks blank, but is not
                    s.wsOnly++; s.ws++; pushMax(s.rWs, i); pushEx(s.exWs, v)
                    key += '\u0001'
                    continue
                }
                filled++
                const c0 = tr.charCodeAt(0)
                if (c0 === 35 && E.isErrorValue(tr)) { // '#'
                    s.err++; s.errKinds[tr] = (s.errKinds[tr] || 0) + 1; pushMax(s.rErr, i)
                    key += '\u0001' + tr
                    continue
                }
                s.text++; texts++
                key += '\u0001' + ((c0 >= 48 && c0 <= 57) || c0 === 43 || c0 === 45 || c0 === 46 ? E.normKey(tr, false) : tr)
                const len = tr.length
                let numLike = false
                const p = looseNumber(tr)
                if (p !== null) {
                    numLike = true
                    if (isCode(tr)) s.code++
                    else { s.numText++; if (wsHit) s.wsNum++; pushMax(s.rNum, i); pushEx(s.exNum, v) }
                } else {
                    if (len <= 40) {
                        const cl = tr.charCodeAt(len - 1)
                        if ((cl >= 48 && cl <= 57) || cl === 77 || cl === 109) { // ends with a digit (or "am" / "pm")
                            const d1 = E.parseDate(tr, 'dmy'), d2 = E.parseDate(tr, 'mdy')
                            if (d1 !== null) s.dmy++
                            if (d2 !== null) s.mdy++
                            if (d1 !== null || d2 !== null) { pushMax(s.rDate, i); pushEx(s.exDate, v) }
                        }
                    }
                    pushMax(s.rText, i)
                    if (s.vals) {
                        if (len > 80) s.vals = null
                        else {
                            s.vals.set(v, (s.vals.get(v) || 0) + 1)
                            if (s.vals.size > 400) s.vals = null
                        }
                    }
                    if (len <= 80) {
                        const lc = c0 | 32 // lower case letter
                        if (lc === 116 || lc === 115 || lc === 103 || lc === 106 || lc === 99 || lc === 98) { // t s g j c b
                            const m = TOTAL_RE.exec(tr)
                            if (m) {
                                const rest = m[2]
                                if (rest === '' || !/^[a-z]/i.test(rest) || TOTAL_NEXT.test(rest)) totalCand.push({ row: i, col: j, kw: m[1].toLowerCase(), value: v })
                            }
                        }
                    }
                    if (j === hdrCol && tr.toLowerCase() === hdrLower) hdrCand.push(i)
                }
                if (wsHit) {
                    if (/[\r\n]/.test(tr)) { s.lb++; pushMax(s.rLb, i); pushEx(s.exLb, v) }
                    else {
                        s.ws++
                        if (numLike) { pushMax(s.rWsN, i); pushEx(s.exWsN, v) } else { pushMax(s.rWs, i); pushEx(s.exWs, v) }
                        if (HIDDEN.test(v)) s.hidden++
                    }
                }
            }
            rowFilled[i] = filled
            rowText[i] = texts
            if (!filled) { nBlankRows++; pushMax(blankRows, i) }
            else if (filled >= 2) { // a row with one filled cell is a heading or a note, not a record
                if (dupSeen.has(key)) { nDup++; pushMax(dupRows, i); if (hasNum) dupHasNumber = true }
                else dupSeen.set(key, i)
            }
        }
        dupSeen.clear()

        const filledOf = s => N - s.blank - s.wsOnly - s.err
        const dataRows = N - nBlankRows
        // how many cells a normal row has (to tell records from title / total rows)
        const histF = new Array(W + 1).fill(0), histT = new Array(W + 1).fill(0)
        for (let i = 0; i < N; i++) if (rowFilled[i]) { histF[rowFilled[i]]++; histT[rowText[i]]++ }
        const typicalFilled = histMedian(histF, dataRows)

        // --- headers are not in the first row ---
        const nGen = st.filter(s => s.gen).length
        const nNumName = st.filter(s => !s.gen && (E.toNum(s.name) !== null || E.parseDate(String(s.name), 'dmy') !== null)).length
        let headerFix = false
        if (N >= 2 && W >= 2 && (nGen + nNumName) * 2 >= W) {
            const k = findHeaderRow(rows, W, nGen + nNumName)
            if (k >= 0) {
                headerFix = true
                const names = rows[k].filter(v => !E.isBlank(v)).map(String)
                const steps = (k > 0 ? [{ type: 'skiptop', count: k }] : []).concat([{ type: 'promote' }])
                add({
                    id: 'headers', level: 'problem', title: 'The headers are not in the first row',
                    detail: 'Row ' + (k + 1) + ' looks like the real header row (' + listValues(names, 4) + '). The column names now are ' +
                        listNames(cols, 3) + '.',
                    count: 1, rows: [k], safe: true,
                    fix: { label: 'Use row ' + (k + 1) + ' as headers', steps: steps },
                    hint: (k > 0 ? 'Add "Remove top rows" (' + k + '), then ' : 'Add ') + '"Use first row as headers".'
                })
            } else if (nGen * 2 >= W) {
                add({
                    id: 'nonames', level: 'tip', title: plural(nGen, 'column has', 'columns have') + ' no name',
                    detail: 'The names ' + listNames(st.filter(s => s.gen).map(s => s.name), 3) + ' were made up because the header cells are empty.',
                    count: nGen, columns: st.filter(s => s.gen).map(s => s.name), safe: false, fix: null,
                    hint: 'Right-click a column > Rename.'
                })
            }
        }

        // --- column names with line breaks, double spaces or spaces at the ends ---
        const badNames = cols.filter(c => /[\r\n\t]|\s{2,}|^\s|\s$/.test(String(c)))
        if (badNames.length) {
            add({
                id: 'names', level: 'warning', title: 'Column names have line breaks or extra spaces',
                detail: plural(badNames.length, 'name') + ': ' + listValues(badNames, 3) + '. Such names are hard to type in formulas and hard to match with other tables.',
                count: badNames.length, columns: badNames, safe: true,
                fix: { label: 'Clean the names', steps: [{ type: 'cleannames', spaces: true, lineBreaks: true, symbols: false, case: 'keep' }] },
                hint: 'Right-click each column > Rename.'
            })
        }

        if (N) rowRules()
        if (N && !headerFix) columnRules() // with the wrong header row every column looks mixed: fix the headers first

        // --- score and order ---
        let score = 100
        findings.forEach(f => { score -= f.level === 'problem' ? W_PROBLEM : f.level === 'warning' ? W_WARNING : 0 })
        out.score = Math.max(0, score)
        findings.forEach((f, k) => { f._k = k })
        findings.sort((a, b) => (LEVEL_ORDER[a.level] - LEVEL_ORDER[b.level]) || ((a.good ? 1 : 0) - (b.good ? 1 : 0)) || (rankOf(a.id) - rankOf(b.id)) || (a._k - b._k))
        findings.forEach(f => { delete f._k })
        out.findings = findings
        out.ms = Date.now() - t0
        return out

        // ---------- rules about rows ----------

        function rowRules() {
            // completely blank rows
            if (nBlankRows) {
                add({
                    id: 'blankrows', level: 'warning', title: plural(nBlankRows, 'blank row') + ' inside the data',
                    detail: plural(nBlankRows, 'row has', 'rows have') + ' no value in any column (of ' + fmtN(N) + ' rows).',
                    count: nBlankRows, rows: blankRows, safe: true,
                    fix: { label: 'Remove blank rows', steps: [{ type: 'removeblank', columns: [] }] },
                    hint: 'Add the step "Remove blank rows".'
                })
            }

            // the header row again inside the data
            if (hdrCand.length && W >= 2) {
                const named = st.filter(s => !s.gen)
                const need = Math.max(2, Math.ceil(named.length * 0.6))
                const hrows = hdrCand.filter(i => {
                    let hit = 0, other = 0
                    for (let j = 0; j < W; j++) {
                        const v = rows[i][j]
                        if (E.isBlank(v)) continue
                        if (typeof v === 'string' && v.trim().toLowerCase() === String(cols[j]).toLowerCase()) hit++
                        else other++
                    }
                    return hit >= need && other <= 1
                })
                if (hrows.length) {
                    // a column where only these rows hold the column name: one "does not equal" filter removes them
                    let step = null
                    for (let k = 0; k < named.length && !step; k++) {
                        const j = named[k].j, low = String(cols[j]).toLowerCase()
                        if (E.toNum(cols[j]) !== null) continue
                        if (!hrows.every(i => typeof rows[i][j] === 'string' && rows[i][j].toLowerCase() === low)) continue
                        let same = 0
                        for (let i = 0; i < N; i++) { const v = rows[i][j]; if (typeof v === 'string' && v.toLowerCase() === low) same++ }
                        if (same === hrows.length) step = { type: 'filter', column: cols[j], op: 'ne', value: cols[j] }
                    }
                    add({
                        id: 'headerrows', level: 'warning', title: 'The header row is repeated inside the data',
                        detail: plural(hrows.length, 'row repeats', 'rows repeat') + ' the column names (' + listNames(cols, 3) + '). This happens when pages or files are pasted under each other.',
                        count: hrows.length, rows: hrows, safe: true,
                        fix: step ? { label: 'Remove ' + plural(hrows.length, 'header row'), steps: [step] } : null,
                        hint: 'Add "Filter rows": ' + colName(cols[hdrCol]) + ' does not equal "' + colName(cols[hdrCol]) + '".'
                    })
                }
            }

            // total / subtotal rows inside the data
            if (totalCand.length) {
                const maxFilled = Math.max(2, Math.ceil(typicalFilled * 0.5))
                const typicalText = histMedian(histT, dataRows)
                const seenRow = {}
                const tot = totalCand.filter(c => {
                    if (seenRow[c.row]) return false
                    const other = rowText[c.row] - 1
                    if (rowFilled[c.row] > maxFilled || !(other <= 1 || other * 2 <= typicalText - 1)) return false
                    seenRow[c.row] = 1
                    return true
                })
                if (tot.length) {
                    const byCol = {}
                    tot.forEach(c => { (byCol[c.col] = byCol[c.col] || []).push(c) })
                    let steps = []
                    Object.keys(byCol).forEach(j => {
                        if (!steps) return
                        const s = totalSteps(+j, byCol[j])
                        steps = s ? steps.concat(s) : null
                    })
                    const labels = []
                    tot.forEach(c => { const v = c.value.trim(); if (labels.indexOf(v) < 0) labels.push(v) })
                    add({
                        id: 'totals', level: 'problem', title: plural(tot.length, 'total row') + ' inside the data',
                        detail: plural(tot.length, 'row is a total or subtotal', 'rows are totals or subtotals') + ' (' + listValues(labels, 4) + ') in ' +
                            listNames(Object.keys(byCol).map(j => cols[+j])) + '. A sum or a pivot would count these amounts twice.',
                        count: tot.length, columns: Object.keys(byCol).map(j => cols[+j]), rows: tot.map(c => c.row), safe: true,
                        fix: steps && steps.length ? { label: 'Remove ' + plural(tot.length, 'total row'), steps: steps } : null,
                        hint: 'Add "Filter rows" on ' + colName(cols[tot[0].col]) + ' and remove these values.'
                    })
                    totalRows = seenRow
                }
            }

            // fully duplicate rows
            if (nDup) {
                add({
                    id: 'duplicates', level: 'warning', title: plural(nDup, 'duplicate row'),
                    detail: plural(nDup, 'row is', 'rows are') + ' the same as an earlier row in every column.' +
                        (dupHasNumber ? ' They have numbers in them: look at the rows before you remove them, two equal lines can both be real.' : ''),
                    count: nDup, rows: dupRows, safe: !dupHasNumber,
                    fix: { label: 'Remove duplicates', steps: [{ type: 'dedupe', columns: [] }] },
                    hint: 'Add the step "Remove duplicates".'
                })
            }
        }

        // Filter steps that remove exactly the total rows of one column (never a row that is not a total). null = no exact filter.
        function totalSteps(j, cands) {
            const col = cols[j]
            const values = []
            cands.forEach(c => { if (values.indexOf(c.value) < 0) values.push(c.value) })
            if (hasNotIn && values.length <= 40) return [{ type: 'filter', column: col, op: 'notin', values: values }]
            const isCand = {}
            cands.forEach(c => { isCand[c.row] = 1 })
            // "does not contain": only when the word is in no other row of this column
            const kws = []
            cands.forEach(c => { const k = /total/.test(c.kw) ? 'total' : /jumlah/.test(c.kw) ? 'jumlah' : c.kw; if (kws.indexOf(k) < 0) kws.push(k) })
            let exact = true
            const left = {}
            cands.forEach(c => { left[c.row] = 1 })
            for (let i = 0; i < N && exact; i++) {
                const v = rows[i][j]
                if (E.isBlank(v)) continue
                const low = String(v).toLowerCase()
                if (kws.some(k => low.indexOf(k) >= 0)) { if (isCand[i]) delete left[i]; else exact = false }
            }
            if (exact && !Object.keys(left).length) return kws.map(k => ({ type: 'filter', column: col, op: 'notcontains', value: k }))
            // else "does not equal" for every label, when there are only a few
            if (values.length > 6) return null
            const lows = values.map(v => v.toLowerCase())
            for (let i = 0; i < N; i++) {
                const v = rows[i][j]
                if (typeof v === 'string' && !isCand[i] && lows.indexOf(v.toLowerCase()) >= 0) return null
            }
            const uniq = []
            lows.forEach((l, k) => { if (lows.indexOf(l) === k) uniq.push(values[k]) })
            return uniq.map(v => ({ type: 'filter', column: col, op: 'ne', value: v }))
        }

        // ---------- rules about columns ----------

        function columnRules() {
            const hdrRows = {}
            findings.forEach(f => { if (f.id === 'headerrows') f.rows.forEach(r => { hdrRows[r] = 1 }) })

            // completely empty columns
            const empty = st.filter(s => filledOf(s) === 0 && s.err === 0)
            if (N >= 2 && empty.length && empty.length < W) {
                const gen = empty.filter(s => s.gen), named = empty.filter(s => !s.gen)
                if (gen.length) add({
                    id: 'emptycols', level: 'warning', title: plural(gen.length, 'empty column') + ' without a name',
                    detail: listNames(gen.map(s => s.name)) + ': no header and no value in ' + plural(N, 'row') + '.',
                    count: gen.length, columns: gen.map(s => s.name), safe: true,
                    fix: { label: 'Remove ' + plural(gen.length, 'empty column'), steps: [{ type: 'removecols', columns: gen.map(s => s.name) }] },
                    hint: 'Right-click the column > Remove column.'
                })
                if (named.length) add({
                    id: 'emptynamed', level: 'tip', title: plural(named.length, 'column is empty', 'columns are empty'),
                    detail: listNames(named.map(s => s.name)) + ': no value in ' + plural(N, 'row') + '. Remove ' + (named.length === 1 ? 'it' : 'them') +
                        ' only if ' + (named.length === 1 ? 'it' : 'they') + ' will stay empty when the data changes.',
                    count: named.length, columns: named.map(s => s.name), safe: false,
                    fix: { label: 'Remove ' + plural(named.length, 'empty column'), steps: [{ type: 'removecols', columns: named.map(s => s.name) }] },
                    hint: 'Right-click the column > Remove column.'
                })
            }

            // cells with errors
            const errCols = st.filter(s => s.err)
            if (errCols.length) {
                const total = errCols.reduce((a, s) => a + s.err, 0)
                add({
                    id: 'errors', level: 'problem', title: plural(total, 'cell has an error', 'cells have errors'),
                    detail: errCols.slice(0, 4).map(s => colName(s.name) + ': ' + Object.keys(s.errKinds).map(k => fmtN(s.errKinds[k]) + ' × ' + k).join(', ')).join('; ') +
                        (errCols.length > 4 ? '; +' + (errCols.length - 4) + ' more columns' : '') + '. An error cell breaks sums and formulas.',
                    count: total, columns: errCols.map(s => s.name), rows: mergeRows(errCols.map(s => s.rErr)), safe: false,
                    fix: { label: 'Replace errors with blank', steps: [{ type: 'errors', columns: errCols.map(s => s.name), mode: 'replace', value: '' }] },
                    hint: 'Add the step "Remove / replace errors", or correct the cells on the sheet.'
                })
            }

            // numbers stored as text / dates stored as text
            const numCols = [], dateCols = { dmy: [], mdy: [] }
            const isNumFix = {}, isDateCol = {}
            st.forEach(s => {
                const filled = filledOf(s)
                if (!filled) return
                const keyish = KEY_NAME.test(s.name)
                if (s.numText && !s.code) {
                    const like = s.num + s.numText
                    if (s.num ? like >= 0.8 * filled : (s.numText >= 3 && s.numText >= 0.95 * filled && !keyish)) { numCols.push(s); isNumFix[s.j] = 1 }
                }
                const dt = Math.max(s.dmy, s.mdy)
                if (dt && !isNumFix[s.j]) {
                    const numDates = s.num && (s.dateFmt || s.serial) ? s.num : 0
                    if (s.num ? (numDates && dt + numDates >= 0.8 * filled) : (dt >= 3 && dt >= 0.9 * filled)) {
                        dateCols[s.mdy > s.dmy ? 'mdy' : 'dmy'].push(s)
                        isDateCol[s.j] = 1
                    }
                }
            })
            if (numCols.length) {
                const total = numCols.reduce((a, s) => a + s.numText, 0)
                add({
                    id: 'numtext', level: 'problem', title: plural(total, 'number is stored as text', 'numbers are stored as text'),
                    detail: numCols.slice(0, 4).map(s => colName(s.name) + ': ' + plural(s.numText, 'cell') + ' like ' + listValues(s.exNum, 2)).join('; ') +
                        (numCols.length > 4 ? '; +' + (numCols.length - 4) + ' more columns' : '') + '. Sums skip text, so totals come out too low.',
                    count: total, columns: numCols.map(s => s.name), rows: mergeRows(numCols.map(s => s.rNum)), safe: true,
                    fix: { label: 'Change to numbers', steps: [{ type: 'changetype', columns: numCols.map(s => s.name), to: 'number', dateOrder: 'dmy', onError: 'keep' }] },
                    hint: 'Right-click the column > Change type > Decimal number.'
                })
            }
            const allDate = dateCols.dmy.concat(dateCols.mdy)
            if (allDate.length) {
                const total = allDate.reduce((a, s) => a + Math.max(s.dmy, s.mdy), 0)
                const steps = []
                ;['dmy', 'mdy'].forEach(o => { if (dateCols[o].length) steps.push({ type: 'changetype', columns: dateCols[o].map(s => s.name), to: 'date', dateOrder: o, onError: 'keep' }) })
                add({
                    id: 'datetext', level: 'warning', title: plural(total, 'date is stored as text', 'dates are stored as text'),
                    detail: allDate.slice(0, 4).map(s => colName(s.name) + ': ' + plural(Math.max(s.dmy, s.mdy), 'cell') + ' like ' + listValues(s.exDate, 2)).join('; ') +
                        '. Text dates do not sort or filter by date.' + (dateCols.mdy.length ? ' Read as month/day/year in ' + listNames(dateCols.mdy.map(s => s.name)) + '.' : ''),
                    count: total, columns: allDate.map(s => s.name), rows: mergeRows(allDate.map(s => s.rDate)), safe: true,
                    fix: { label: 'Change to dates', steps: steps },
                    hint: 'Right-click the column > Change type > Date.'
                })
            }

            // spaces at the ends, double spaces, hidden characters (safe) / line breaks inside cells (your choice)
            const wsCols = [], lbCols = []
            st.forEach(s => {
                const n = s.ws - (isNumFix[s.j] ? s.wsNum : 0) // text numbers get fixed by "Change to numbers"
                if (s.lb) lbCols.push(s)
                if (n <= 0) return
                s.wsShown = n
                s.wsEx = isNumFix[s.j] ? s.exWs : s.exWs.concat(s.exWsN)
                s.wsRows = isNumFix[s.j] ? s.rWs : s.rWs.concat(s.rWsN)
                wsCols.push(s)
            })
            if (wsCols.length) {
                const total = wsCols.reduce((a, s) => a + s.wsShown, 0)
                const hid = wsCols.filter(s => s.hidden && !s.lb) // "clean" also joins lines, so not where line breaks are
                const steps = []
                if (hid.length) steps.push({ type: 'text', columns: hid.map(s => s.name), op: 'clean', value: '' })
                steps.push({ type: 'text', columns: wsCols.map(s => s.name), op: 'trim', value: '' })
                add({
                    id: 'spaces', level: 'warning', title: plural(total, 'cell has extra spaces', 'cells have extra spaces'),
                    detail: wsCols.slice(0, 4).map(s => colName(s.name) + ': ' + plural(s.wsShown, 'cell') + ' like ' + listValues(s.wsEx, 2)).join('; ') +
                        (wsCols.length > 4 ? '; +' + (wsCols.length - 4) + ' more columns' : '') +
                        '. Spaces at the start or end, double spaces or hidden characters: "Tower" and "Tower " look the same but do not match.',
                    count: total, columns: wsCols.map(s => s.name), rows: mergeRows(wsCols.map(s => s.wsRows)), safe: true,
                    fix: { label: 'Trim spaces', steps: steps },
                    hint: 'Right-click the column > Clean > Trim and clean text.'
                })
            }
            if (lbCols.length) {
                const total = lbCols.reduce((a, s) => a + s.lb, 0)
                add({
                    id: 'linebreaks', level: 'tip', title: plural(total, 'cell has', 'cells have') + ' line breaks inside',
                    detail: lbCols.slice(0, 4).map(s => colName(s.name) + ': ' + plural(s.lb, 'cell') + ' like ' + listValues(s.exLb, 1)).join('; ') +
                        '. Fine for long descriptions; a problem when you group, match or filter by this column.',
                    count: total, columns: lbCols.map(s => s.name), rows: mergeRows(lbCols.map(s => s.rLb)), safe: false,
                    fix: { label: 'Put each cell on one line', steps: [{ type: 'text', columns: lbCols.map(s => s.name), op: 'clean', value: '' },
                        { type: 'text', columns: lbCols.map(s => s.name), op: 'trim', value: '' }] },
                    hint: 'Right-click the column > Clean > Trim and clean text.'
                })
            }

            // the same value written in different ways
            let nVar = 0
            st.forEach(s => {
                if (!s.vals || !s.vals.size || nVar >= 4) return
                const groups = new Map() // lower case -> { spelling: count }
                let cells = 0, spaced = false
                s.vals.forEach((n, raw) => {
                    const sp = raw.replace(/[ \t ]+/g, ' ').trim()
                    if (sp !== raw) spaced = true
                    const k = sp.toLowerCase()
                    let g = groups.get(k)
                    if (!g) { g = {}; groups.set(k, g) }
                    g[sp] = (g[sp] || 0) + n
                    cells += n
                })
                if (groups.size > 50 || cells < 6 || cells < groups.size * 2) return // only columns with few different values
                const vars = []
                groups.forEach(g => {
                    const sps = Object.keys(g)
                    if (sps.length < 2) return
                    sps.sort((a, b) => (g[b] - g[a]) || (a < b ? -1 : 1))
                    vars.push({ best: sps[0], all: sps, counts: g, cells: sps.slice(1).reduce((a, x) => a + g[x], 0) })
                })
                if (!vars.length || vars.length > 15) return
                nVar++
                vars.sort((a, b) => b.cells - a.cells)
                const steps = spaced ? [{ type: 'text', columns: [s.name], op: 'trim', value: '' }] : []
                vars.forEach(v => steps.push({ type: 'replace', columns: [s.name], find: v.best, replace: v.best, match: 'whole', ignoreCase: true }))
                const low = vars.map(v => v.best.toLowerCase())
                const vrows = []
                for (let i = 0; i < N && vrows.length < MAX_LIST; i++) {
                    const v = rows[i][s.j]
                    if (typeof v !== 'string') continue
                    const sp = v.replace(/[ \t ]+/g, ' ').trim()
                    const k = low.indexOf(sp.toLowerCase())
                    if (k >= 0 && sp !== vars[k].best) vrows.push(i)
                }
                const changedCells = vars.reduce((a, v) => a + v.cells, 0)
                add({
                    id: 'variants:' + s.name, level: 'warning', title: colName(s.name) + ': the same value is written in different ways',
                    detail: vars.slice(0, 4).map(v => v.all.map(x => show(x) + ' (' + fmtN(v.counts[x]) + ')').join(' / ')).join('; ') +
                        (vars.length > 4 ? '; +' + (vars.length - 4) + ' more' : '') + '. Group by and pivot treat them as different values.',
                    count: changedCells, columns: [s.name], rows: vrows, safe: false,
                    fix: { label: 'Use the most common spelling', steps: steps },
                    hint: 'Add "Replace values" for each one, or "Format text" > UPPER CASE.'
                })
            })

            // a label column with blanks under each value
            fillRule()

            // calculations: result = a × b, result = sum of columns
            const calcCols = st.filter(s => !s.dateFmt && !s.code && !isDateCol[s.j] && (s.num + s.numText) >= 8 && (s.num + s.numText) >= 0.8 * filledOf(s)).slice(0, MAX_CALC_COLS)
            if (calcCols.length >= 3) calcRules(calcCols)

            // almost all numbers, a few cells are text
            const mixed = []
            st.forEach(s => {
                if (isDateCol[s.j] || !s.vals) return
                const filled = filledOf(s), like = s.num + s.numText
                const odd = s.text - s.numText + s.bool
                if (!odd || like < 8 || like < 0.9 * filled || s.code) return
                const rws = s.rText.concat(s.rBool).filter(r => !hdrRows[r] && !(totalRows && totalRows[r]))
                if (!rws.length) return // only repeated header rows or totals: they have their own finding
                const vals = []
                s.vals.forEach((n, raw) => vals.push({ v: raw.trim(), n: n }))
                if (s.bool) vals.push({ v: 'TRUE / FALSE', n: s.bool })
                vals.sort((a, b) => b.n - a.n)
                mixed.push({ s: s, odd: odd, rows: rws, text: colName(s.name) + ': ' + vals.slice(0, 3).map(x => show(x.v) + ' (' + fmtN(x.n) + ')').join(', ') + (vals.length > 3 ? '…' : '') })
            })
            if (mixed.length) {
                const total = mixed.reduce((a, m) => a + m.odd, 0)
                add({
                    id: 'mixed', level: 'tip', title: plural(total, 'text cell', 'text cells') + ' in number columns',
                    detail: mixed.slice(0, 4).map(m => m.text).join('; ') + (mixed.length > 4 ? '; +' + (mixed.length - 4) + ' more columns' : '') +
                        '. Sums skip these cells. Fine for notes like "incl."; wrong if a number was typed as text.',
                    count: total, columns: mixed.map(m => m.s.name), rows: mergeRows(mixed.map(m => m.rows)), safe: false,
                    fix: { label: 'Make these cells blank', steps: [{ type: 'changetype', columns: mixed.map(m => m.s.name), to: 'number', dateOrder: 'dmy', onError: 'blank' }] },
                    hint: 'Add "Replace values" for each text, or correct the cells on the sheet.'
                })
            }

            // a number far bigger than the others
            const outl = []
            st.forEach(s => {
                if (s.num < 8 || s.dateFmt || isDateCol[s.j] || KEY_NAME.test(s.name)) return
                const step = Math.max(1, Math.floor(N / SAMPLE)), sample = []
                for (let i = 0; i < N; i += step) { const v = rows[i][s.j]; if (typeof v === 'number' && v !== 0) sample.push(Math.abs(v)) }
                if (sample.length < 8) return
                sample.sort((a, b) => a - b)
                const med = median(sample)
                if (!(med > 0)) return
                const lim = med * 1000, hits = []
                for (let i = 0; i < N; i++) {
                    const v = rows[i][s.j]
                    if (typeof v === 'number' && Math.abs(v) > lim && !(totalRows && totalRows[i])) { hits.push(i); if (hits.length > 5) break }
                }
                if (hits.length && hits.length <= 5) outl.push({ s: s, rows: hits, med: med })
            })
            if (outl.length) {
                const total = outl.reduce((a, o) => a + o.rows.length, 0)
                add({
                    id: 'outliers', level: 'tip', title: plural(total, 'number is', 'numbers are') + ' far bigger than the rest',
                    detail: outl.slice(0, 4).map(o => colName(o.s.name) + ': ' + o.rows.slice(0, 3).map(r => E.textOf(rows[r][o.s.j], null) + ' (row ' + fmtN(r + 1) + ')').join(', ') +
                        ', the middle value is ' + E.textOf(Math.round(o.med * 100) / 100, null)).join('; ') + '. More than 1,000 times the middle value: check for a typing mistake or a total.',
                    count: total, columns: outl.map(o => o.s.name), rows: mergeRows(outl.map(o => o.rows)), safe: false, fix: null,
                    hint: 'Check the cells on the sheet.'
                })
            }

            // a key column with repeated values
            let nKey = 0
            st.forEach(s => {
                if (!KEY_NAME.test(s.name) || nKey >= 2) return
                const filled = filledOf(s)
                if (filled < 8) return
                const seen = new Map(), rep = new Map(), rws = []
                for (let i = 0; i < N; i++) {
                    const v = rows[i][s.j]
                    if (E.isBlank(v) || (typeof v === 'string' && v.trim() === '') || E.isErrorValue(v)) continue
                    const k = E.normKey(v, true)
                    if (seen.has(k)) { rep.set(k, (rep.get(k) || 1) + 1); pushMax(rws, i) }
                    else seen.set(k, i)
                    if (rep.size > filled * 0.1 + 1) return // many repeats: this column is not a key
                }
                if (!rep.size || seen.size < 0.9 * filled) return
                nKey++
                const list = []
                rep.forEach((n, k) => list.push({ k: k, n: n }))
                list.sort((a, b) => b.n - a.n)
                add({
                    id: 'keydup:' + s.name, level: 'tip', title: colName(s.name) + ': ' + plural(rep.size, 'value is', 'values are') + ' repeated',
                    detail: 'Almost every ' + colName(s.name) + ' is different, but ' + list.slice(0, 4).map(x => show(x.k) + ' is there ' + x.n + ' times').join(', ') +
                        (list.length > 4 ? '…' : '') + '. A merge on this column would repeat rows.',
                    count: rws.length, columns: [s.name], rows: rws, safe: false, fix: null,
                    hint: 'Check the rows. To keep the first of each: "Remove duplicates" by ' + colName(s.name) + '.'
                })
            })
        }

        function fillRule() {
            if (N < 4 || W < 3) return
            const fullMin = Math.max(3, Math.ceil(typicalFilled * 0.6))
            // first column that holds amounts (numbers, not an item number): labels sit to the left of it
            let firstMeasure = W
            for (let j = 0; j < W; j++) {
                const s = st[j], filled = filledOf(s)
                if (filled >= 3 && s.num + s.numText >= 0.8 * filled && !KEY_NAME.test(s.name) && !s.code) { firstMeasure = j; break }
            }
            const safeCols = [], maybeCols = [], info = {}
            st.forEach(s => {
                const filled = filledOf(s)
                if (filled < 2 || s.text < 2 || s.num > 0.1 * filled || NOTE_NAME.test(s.name)) return
                const byName = LABEL_NAME.test(s.name)
                if (!(s.j < firstMeasure || byName)) return
                if (s.blank + s.wsOnly < 0.3 * N) return
                let full = 0, blankFull = 0, leading = false, seen = false
                const rws = []
                for (let i = 0; i < N; i++) {
                    const v = rows[i][s.j]
                    const empty = v === null || v === undefined || v === '' || (typeof v === 'string' && v.trim() === '')
                    if (!empty) { seen = true; continue }
                    if (rowFilled[i] < fullMin) continue
                    if (!seen) { leading = true; break } // a full row before the first value: fill down would leave it blank
                    blankFull++
                    pushMax(rws, i)
                }
                if (leading) return
                for (let i = 0; i < N; i++) if (rowFilled[i] >= fullMin) full++
                if (!full || blankFull < 3 || blankFull < 0.5 * full) return
                info[s.j] = { blank: blankFull, rows: rws }
                ;(byName ? safeCols : maybeCols).push(s)
            })
            const mk = (id, list, safe) => {
                if (!list.length) return
                const total = list.reduce((a, s) => a + info[s.j].blank, 0)
                add({
                    id: id, level: 'warning', title: listNames(list.map(s => s.name)) + ': blank cells under each value',
                    detail: list.slice(0, 4).map(s => colName(s.name) + ': ' + plural(info[s.j].blank, 'row') + ' with data but no value').join('; ') +
                        '. The value is written once and the rows under it are left blank (like merged cells). Fill down copies it into every row, so filters, groups and pivots work.' +
                        (safe ? '' : ' Do this only if a blank means "same as above".'),
                    count: total, columns: list.map(s => s.name), rows: mergeRows(list.map(s => info[s.j].rows)), safe: safe,
                    fix: { label: 'Fill down', steps: [{ type: 'fill', columns: list.map(s => s.name), direction: 'down' }] },
                    hint: 'Right-click the column > Clean > Fill down.'
                })
            }
            mk('fill', safeCols, true)
            mk('fillmaybe', maybeCols, false)
        }

        function calcRules(cc) {
            const step = Math.max(1, Math.ceil(N / SAMPLE)), idx = []
            for (let i = 0; i < N; i += step) idx.push(i)
            // a cell as a number: NaN = blank, Infinity = something that is not a number
            const cell = (i, s) => {
                const v = rows[i][s.j]
                if (typeof v === 'number') return v
                if (v === null || v === undefined || v === '') return NaN
                if (typeof v === 'string') {
                    const tr = v.trim()
                    if (tr === '') return NaN
                    if (s.numText) { const p = looseNumber(tr); if (p !== null && !isCode(tr)) return p }
                }
                return Infinity
            }
            const smp = cc.map(s => { const a = new Float64Array(idx.length); for (let k = 0; k < idx.length; k++) a[k] = cell(idx[k], s); return a })
            const K = cc.length, M = idx.length
            const found = []

            // result = a × b
            for (let r = 0; r < K; r++) for (let a = 0; a < K; a++) for (let b = a + 1; b < K; b++) {
                if (a === r || b === r) continue
                const R = smp[r], A = smp[a], B = smp[b]
                let cnt = 0, ok = 0, nt = 0, dead = false
                for (let k = 0; k < M; k++) {
                    const x = R[k], y = A[k], z = B[k]
                    if (!isFinite(x) || !isFinite(y) || !isFinite(z)) continue
                    cnt++
                    if (close(x, y * z)) { ok++; if (x !== 0 && y !== 0 && y !== 1 && z !== 0 && z !== 1) nt++ }
                    if (cnt === 16 && ok < 8) { dead = true; break }
                }
                if (dead || cnt < 8 || nt < 5 || ok < 0.85 * cnt) continue
                // count on all rows
                let c2 = 0, o2 = 0, n2 = 0
                const bad = []
                for (let i = 0; i < N; i++) {
                    const x = cell(i, cc[r]), y = cell(i, cc[a]), z = cell(i, cc[b])
                    if (!isFinite(x) || !isFinite(y) || !isFinite(z)) continue
                    c2++
                    if (close(x, y * z)) { o2++; if (x !== 0 && y !== 0 && y !== 1 && z !== 0 && z !== 1) n2++ }
                    else pushMax(bad, i)
                }
                if (c2 >= 8 && n2 >= 8 && o2 >= 0.9 * c2) found.push({ kind: 'product', r: cc[r], parts: [cc[a], cc[b]], cnt: c2, ok: o2, bad: bad })
            }

            // result = sum of 2..6 columns (a blank counts as 0)
            for (let r = 0; r < K; r++) {
                const others = []
                for (let k = 0; k < K; k++) if (k !== r) others.push(k)
                const probe = []
                for (let k = 0; k < M && probe.length < 24; k++) if (isFinite(smp[r][k]) && smp[r][k] !== 0) probe.push(k)
                if (probe.length < 8) continue
                const test = (set, ks, strict) => {
                    let cnt = 0, ok = 0, nt = 0
                    const used = set.map(() => 0)
                    for (let q = 0; q < ks.length; q++) {
                        const k = ks[q], x = smp[r][k]
                        if (!isFinite(x)) continue
                        let sum = 0, any = 0, nz = 0, skip = false
                        for (let m = 0; m < set.length; m++) {
                            const y = smp[set[m]][k]
                            if (y === Infinity || y === -Infinity) { skip = true; break }
                            if (y === y) { any++; sum += y; if (y !== 0) nz++ }
                        }
                        if (skip || !any) continue
                        cnt++
                        if (close(x, sum)) {
                            ok++
                            if (nz >= 2) nt++
                            if (strict) for (let m = 0; m < set.length; m++) { const y = smp[set[m]][k]; if (y === y && y !== 0) used[m]++ }
                        }
                    }
                    if (strict) return cnt >= 8 && nt >= 5 && ok >= 0.85 * cnt && used.every(u => u >= 2)
                    return cnt >= 6 && ok >= 0.75 * cnt
                }
                let hit = null
                const all = []
                for (let k = 0; k < M; k++) all.push(k)
                const maxSize = Math.min(6, others.length)
                for (let size = 2; size <= maxSize && !hit; size++) {
                    const pos = []
                    for (let k = 0; k < size; k++) pos.push(k)
                    for (;;) {
                        const set = pos.map(p => others[p])
                        if (test(set, probe, false) && test(set, all, true)) { hit = set; break }
                        let k = size - 1
                        while (k >= 0 && pos[k] === others.length - size + k) k--
                        if (k < 0) break
                        pos[k]++
                        for (let m = k + 1; m < size; m++) pos[m] = pos[m - 1] + 1
                    }
                }
                if (!hit) continue
                let c2 = 0, o2 = 0, n2 = 0
                const bad = []
                for (let i = 0; i < N; i++) {
                    const x = cell(i, cc[r])
                    if (!isFinite(x)) continue
                    let sum = 0, any = 0, nz = 0, skip = false
                    for (let m = 0; m < hit.length; m++) {
                        const y = cell(i, cc[hit[m]])
                        if (y === Infinity || y === -Infinity) { skip = true; break }
                        if (y === y) { any++; sum += y; if (y !== 0) nz++ }
                    }
                    if (skip || !any) continue
                    c2++
                    if (close(x, sum)) { o2++; if (nz >= 2) n2++ }
                    else pushMax(bad, i)
                }
                if (c2 >= 8 && n2 >= 8 && o2 >= 0.9 * c2) found.push({ kind: 'sum', r: cc[r], parts: hit.map(k => cc[k]), cnt: c2, ok: o2, bad: bad })
            }

            found.forEach(f => {
                const res = colName(f.r.name), names = f.parts.map(p => colName(p.name))
                const formula = res + ' = ' + names.join(f.kind === 'product' ? ' × ' : ' + ')
                const all = f.r.name
                const colsUsed = [all].concat(f.parts.map(p => p.name))
                const id = 'calc:' + f.kind + ':' + colsUsed.join('|')
                if (f.ok === f.cnt) {
                    add({
                        id: id, level: 'tip', good: true, title: res + ' always equals ' + names.join(f.kind === 'product' ? ' × ' : ' + '),
                        detail: 'Checked in ' + plural(f.cnt, 'row') + ' that have all these numbers: every row is right.',
                        count: 0, columns: colsUsed, rows: [], safe: false, fix: null, hint: 'Nothing to fix.'
                    })
                    return
                }
                const miss = f.cnt - f.ok
                const rule = f.kind === 'product' ?
                    { kind: 'product', a: f.parts[0].name, b: f.parts[1].name, result: f.r.name, tolerance: 0.01 } :
                    { kind: 'sum', columns: f.parts.map(p => p.name), result: f.r.name, tolerance: 0.01 }
                add({
                    id: id, level: 'warning', title: plural(miss, 'row does', 'rows do') + ' not add up: ' + formula,
                    detail: formula + ' in ' + fmtN(f.ok) + ' of ' + plural(f.cnt, 'row') + '; ' + plural(miss, 'row does', 'rows do') + ' not match (row ' +
                        f.bad.slice(0, 6).map(r => fmtN(r + 1)).join(', ') + (miss > 6 ? '…' : '') + '). Checked every row that has all these numbers.',
                    count: miss, columns: colsUsed, rows: f.bad, safe: false,
                    fix: { label: 'Add a check column', steps: [{ type: 'validate', name: 'Issues', only: 'all', rules: [rule] }] },
                    hint: 'Look at the rows. To mark them, add a custom column, for example =[' + res + ']-' +
                        (f.kind === 'product' ? '[' + names.join(']*[') + ']' : '([' + names.join(']+[') + '])') + '.'
                })
            })
        }
    }

    // First row (within the first 10) that looks like a header row: text only, different names, title rows above it.
    function findHeaderRow(rows, W, nBad) {
        const lim = Math.min(10, rows.length - 1)
        // it must name at least half of the columns, and more columns than the names we have now
        const need = Math.max(2, Math.ceil(W * 0.5), Math.min(W, W - nBad + 1))
        for (let k = 0; k < lim; k++) {
            const r = rows[k]
            let filled = 0, ok = true
            const seen = {}
            let distinct = 0
            for (let j = 0; j < W && ok; j++) {
                const v = r[j]
                if (E.isBlank(v) || (typeof v === 'string' && v.trim() === '')) continue
                filled++
                if (typeof v !== 'string' || v.length > 60 || E.isErrorValue(v) || E.parseNumberLoose(v) !== null) { ok = false; break }
                const low = v.trim().toLowerCase()
                if (!seen[low]) { seen[low] = 1; distinct++ }
            }
            if (ok && filled >= need && distinct >= 0.7 * filled) return k
            // a row with data before any header row: the table has no header row we can use
            if (filled > 2 && filled * 2 >= W) return -1
        }
        return -1
    }

    // ---------- fix all safe ----------

    function stageOf(id) {
        const base = String(id).split(':')[0]
        for (let k = 0; k < STAGES.length; k++) if (STAGES[k].indexOf(base) >= 0) return k
        return STAGES.length
    }

    function fixAllSafe(table, opts) {
        const steps = [], applied = [], done = {}
        const before = checkTable(table, opts)
        let t = table, res = before
        for (let round = 0; round < 16; round++) {
            const safe = res.findings.filter(f => f.safe && f.fix && !done[f.id])
            if (!safe.length) break
            let stage = STAGES.length
            safe.forEach(f => { stage = Math.min(stage, stageOf(f.id)) })
            safe.filter(f => stageOf(f.id) === stage).forEach(f => {
                done[f.id] = true
                try {
                    let t2 = t
                    f.fix.steps.forEach(s => { t2 = E.applyStep(t2, s) })
                    t = t2
                    f.fix.steps.forEach(s => steps.push(JSON.parse(JSON.stringify(s))))
                    applied.push({ id: f.id, title: f.title, label: f.fix.label, steps: f.fix.steps.length })
                } catch (e) { /* this fix does not run on the table as it is now: leave it out */ }
            })
            res = checkTable(t, opts)
        }
        return { steps: steps, table: t, applied: applied, before: before, after: res }
    }

    PQ.health = { checkTable, fixAllSafe, STAGES, W_PROBLEM, W_WARNING }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.health
})(typeof window !== 'undefined' ? window : globalThis)
