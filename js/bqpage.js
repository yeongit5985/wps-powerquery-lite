/*
 * Power Query Lite - BQ page: the query result written like a printed Bill of Quantities.
 * Pure logic, no WPS calls (testable in Node). Used by report.js when the report layout is 'bq'.
 *
 *   Item | Description | Unit | <one column for each area> | Total | Rate | Amount
 *   A      SECTION NAME (bold, underlined)
 *          (note of the section, italic)
 *          Heading text (underlined)
 *   1      Item description              M2    369   38   892   1,299   7.40   9,612.60
 *                          To Collection RM :                                  44,243.80
 *   ... and a SUMMARY of all sections at the end.
 *
 * Spec, saved on the query as q.report = { layout: 'bq', bq: { ... } }:
 * {
 *   section: 'Section', headings: ['BQ Description'], item: 'Item', desc: 'Description', unit: 'Unit',
 *   area: 'Area', qty: 'Qty',             long data: one row for each item and area
 *   qtyCols: ['PODIUM (Qty)', ...],       wide data: one quantity column for each area (used when area is empty)
 *   total: 'Total Qty', rate: 'Contract Rate (RM)', amount: 'Contract Amount',
 *   hideAreas: ['Unallocated'],           areas with no column of their own (they still count in Total)
 *   title: 'lines of text above the table',
 *   splitSection: true,   "A) STAIR FINISHES (Labour and Material)" -> A | STAIR FINISHES | (Labour and Material)
 *   shortItem: true,      "A.1" -> 1
 *   spacing: true,        an empty row between the items
 *   collection: true,     a "To Collection" row at the end of every section
 *   summary: true,        the SUMMARY block at the end
 *   formulas: true        Total, Amount, Collection and Summary are real formulas
 * }
 */
(function (root) {
    'use strict'
    const PQ = root.PQ = root.PQ || {}
    const E = PQ.engine || require('./engine.js')

    const oneLine = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim()
    const text = v => (v === null || v === undefined ? '' : String(v).replace(/\r\n?/g, '\n').trim())
    const isNum = x => typeof x === 'number' && isFinite(x)
    const clean = x => (x === 0 ? 0 : Number(x.toPrecision(15)))
    const round2 = x => Math.round((x + (x >= 0 ? 1e-9 : -1e-9)) * 100) / 100

    function err(msg, code) { const e = new Error(msg); if (code) e.code = code; return e }

    // ---------- which column is what ----------
    const RX = {
        section: /^(section|bill|trade|element|work\s*section|main\s*heading)\b/i,
        heading: /bq\s*desc|^(sub\s*)?heading|sub\s*-?\s*section|^group/i,
        item: /^(item|item\s*(no|ref|number)\.?|no\.?|ref\.?)$/i,
        desc: /^(desc(ription)?|particulars?|butiran|item\s*desc(ription)?|work\s*desc(ription)?)$/i,
        unit: /^(unit|uom|units?\s*of\s*measure.*|unit\s*\(.*\))$/i,
        area: /^(area|zone|block|location|phase|building|level|floor|part)s?$/i,
        qty: /^(qty|quantity|kuantiti)$/i,
        total: /^(total(\s*(qty|quantity))?|(contract|bq)\s*(qty|quantity)|(qty|quantity)\s*total)(\s*\(.*\))?$/i,
        rate: /rate|price|unit\s*cost|harga|kadar/i,
        amount: /amount|jumlah|^(total\s*)?(cost|value)$/i,
        qtyCol: /\(\s*(qty|quantity)\s*\)\s*$|\b(qty|quantity)\s*$/i
    }

    // A sensible start: find the columns by their names.
    function guess(table) {
        const cols = table.columns || []
        const names = cols.map(oneLine)
        const taken = {}
        const find = (re, also) => {
            for (let i = 0; i < names.length; i++) if (!taken[i] && re.test(names[i]) && (!also || also(i))) { taken[i] = 1; return cols[i] }
            return ''
        }
        const sp = { section: find(RX.section), headings: [], item: '', desc: '', unit: '', area: '', qty: '', qtyCols: [], total: '', rate: '', amount: '', hideAreas: [], title: '',
            splitSection: true, shortItem: true, spacing: true, collection: true, summary: true, formulas: true }
        const hd = find(RX.heading)
        if (hd) sp.headings.push(hd)
        sp.item = find(RX.item)
        sp.desc = find(RX.desc)
        sp.unit = find(RX.unit)
        sp.total = find(RX.total)
        sp.amount = find(RX.amount)
        sp.rate = find(RX.rate)
        sp.area = find(RX.area)
        sp.qty = find(RX.qty)
        if (!sp.area || !sp.qty) {
            // wide data: every "... (Qty)" column is an area
            if (sp.area) { delete taken[E.findColumn(cols, sp.area)]; sp.area = '' }
            for (let i = 0; i < names.length; i++) if (!taken[i] && RX.qtyCol.test(names[i])) { taken[i] = 1; sp.qtyCols.push(cols[i]) }
            if (sp.qtyCols.length === 1 && !sp.qty) { sp.qty = sp.qtyCols[0]; sp.qtyCols = [] }
            else if (sp.qty && sp.qtyCols.length) { if (!sp.total) sp.total = sp.qty; sp.qty = '' }
        }
        if (!sp.desc) sp.desc = find(/desc|particular|name/i)
        // areas that are not real places get no column of their own
        areaLabels(table, sp).forEach(a => { if (/^(unallocated|not\s*allocated|others?|n\/?a|\(blank\)|)$/i.test(oneLine(a))) sp.hideAreas.push(a) })
        return sp
    }

    function normalize(bq) {
        bq = bq && typeof bq === 'object' ? bq : {}
        const s = k => (bq[k] === null || bq[k] === undefined ? '' : String(bq[k]))
        const list = a => (Array.isArray(a) ? a : []).map(x => String(x === null || x === undefined ? '' : x)).filter(x => x.trim() !== '')
        const on = k => bq[k] !== false
        return { section: s('section'), headings: list(bq.headings).slice(0, 3), item: s('item'), desc: s('desc'), unit: s('unit'),
            area: s('area'), qty: s('qty'), qtyCols: list(bq.qtyCols), total: s('total'), rate: s('rate'), amount: s('amount'),
            hideAreas: list(bq.hideAreas), title: s('title').replace(/\r\n?/g, '\n'),
            splitSection: on('splitSection'), shortItem: on('shortItem'), spacing: on('spacing'), collection: on('collection'), summary: on('summary'), formulas: on('formulas') }
    }

    // The name of an area column made from a quantity column: "PODIUM\n(Qty)" -> "PODIUM"
    function qtyColLabel(c) { return oneLine(c).replace(/\s*\(\s*(qty|quantity)\s*\)\s*$/i, '').replace(/\s+(qty|quantity)$/i, '') || oneLine(c) }

    // All areas of the data, in the order they first appear (for the tick list in the form).
    function areaLabels(table, bq) {
        const out = []
        if (bq.area) {
            const ci = E.findColumn(table.columns, bq.area)
            if (ci < 0) return out
            const seen = new Set()
            for (let i = 0; i < table.rows.length && out.length < 60; i++) {
                const t = oneLine(table.rows[i][ci]), k = t.toLowerCase()
                if (!seen.has(k)) { seen.add(k); out.push(t) }
            }
        } else (bq.qtyCols || []).forEach(c => out.push(qtyColLabel(c)))
        return out
    }

    // "A) STAIR FINISHES (Labour and Material)" -> { code: 'A', name: 'STAIR FINISHES', note: '(Labour and Material)' }
    function splitSection(s) {
        let t = text(s).replace(/\n+/g, ' ').replace(/\s+/g, ' ')
        let code = '', note = ''
        let m = /^([A-Za-z]{1,3}|\d{1,3}(?:\.\d{1,3})?)\s*[\)\.:\-]\s+(.+)$/.exec(t)
        if (m) { code = m[1]; t = m[2] }
        m = /^(.*\S)\s*(\([^()]*\))$/.exec(t)
        if (m) { t = m[1]; note = m[2] }
        return { code: code, name: t, note: note }
    }

    // "STAIR FINISHES" -> "Stair Finishes" (only text that is all capitals; used in the Summary)
    function titleCase(s) {
        if (/[a-z]/.test(s) || !/[A-Z]/.test(s)) return s
        return s.toLowerCase().replace(/(^|[\s\-\/(&])([a-z])/g, (m, a, b) => a + b.toUpperCase())
    }

    // "A.1" in section A -> 1
    function shortItem(v, code) {
        if (typeof v === 'number') return v
        let t = oneLine(v)
        if (code && t.toLowerCase().indexOf(code.toLowerCase()) === 0) {
            const rest = t.slice(code.length).replace(/^[\s.\-\/\)]+/, '')
            if (rest && rest !== t.slice(code.length)) t = rest
        }
        return /^\d{1,6}$/.test(t) ? parseInt(t, 10) : t
    }

    function num(v) {
        if (typeof v === 'number') return isFinite(v) ? v : null
        if (E.isBlank(v) || typeof v === 'boolean') return null
        if (E.isErrorValue && E.isErrorValue(v)) return null
        const x = E.parseNumberLoose ? E.parseNumberLoose(v) : parseFloat(v)
        return x === null || x !== x ? null : x
    }

    // ---------- build ----------

    function build(table, bqSpec) {
        const bq = normalize(bqSpec)
        const columns = table.columns, data = table.rows, n = data.length
        const fmts = table.formats || []
        const warnings = []
        const col = (name, what, need) => {
            if (!name) { if (need) throw err('BQ page: choose the column for "' + what + '".', 'bqfield'); return -1 }
            const i = E.findColumn(columns, name)
            if (i < 0) {
                const close = E.closestColumns ? E.closestColumns(columns, name, 1) : []
                throw err('BQ page: the column "' + oneLine(name) + '" (for ' + what + ') is not in the query result any more. Pick another one.' +
                    (close.length ? ' Did you mean "' + oneLine(close[0]) + '"?' : ''), 'nofield')
            }
            return i
        }
        const cSec = col(bq.section, 'Section'), cItem = col(bq.item, 'Item no.'), cDesc = col(bq.desc, 'Description', true), cUnit = col(bq.unit, 'Unit')
        const cHead = bq.headings.map(h => col(h, 'Heading'))
        const cArea = col(bq.area, 'Area'), cRate = col(bq.rate, 'Rate'), cAmt = col(bq.amount, 'Amount'), cTot = col(bq.total, 'Total quantity')
        const long = cArea >= 0
        const cQty = long ? col(bq.qty, 'Quantity', true) : col(bq.qty, 'Quantity')
        const cQtyCols = long ? [] : bq.qtyCols.map(c => col(c, 'Quantity of an area'))
        if (!long && cQty < 0 && !cQtyCols.length && cTot < 0) throw err('BQ page: choose the column for "Quantity".', 'bqfield')

        // areas (columns across), in the order of the data
        const hidden = {}
        bq.hideAreas.forEach(a => { hidden[oneLine(a).toLowerCase()] = 1 })
        const areas = []                       // [{ label, show }]
        const areaAt = new Map()
        const areaOf = label => {
            const k = oneLine(label).toLowerCase()
            let i = areaAt.get(k)
            if (i === undefined) { i = areas.length; areaAt.set(k, i); areas.push({ label: text(label), show: !hidden[k] }) }
            return i
        }
        if (!long) cQtyCols.forEach(ci => areaOf(qtyColLabel(columns[ci])))

        // sections -> heading groups -> items, all in the order of the data
        const sections = [], secAt = new Map()
        let nItems = 0
        for (let i = 0; i < n; i++) {
            const r = data[i]
            const sText = cSec >= 0 ? text(r[cSec]) : ''
            const sKey = oneLine(sText).toLowerCase()
            let sec = secAt.get(sKey)
            if (!sec) { sec = { text: sText, groups: [], at: new Map() }; secAt.set(sKey, sec); sections.push(sec) }
            const hTexts = cHead.map(ci => text(r[ci]))
            const hKey = hTexts.map(t => oneLine(t).toLowerCase()).join('\u0001')
            let grp = sec.at.get(hKey)
            if (!grp) { grp = { heads: hTexts, items: [], at: new Map() }; sec.at.set(hKey, grp); sec.groups.push(grp) }
            const itemRaw = cItem >= 0 ? r[cItem] : null
            const dText = text(r[cDesc])
            const iKey = E.normKey(itemRaw, false) + '\u0001' + oneLine(dText).toLowerCase() + '\u0001' + (cUnit >= 0 ? oneLine(r[cUnit]).toLowerCase() : '')
            let it = grp.at.get(iKey)
            if (!it) {
                it = { item: itemRaw, desc: dText, unit: cUnit >= 0 ? oneLine(r[cUnit]) : '', q: [], rate: null, tot: [], amt: [], rows: 0 }
                grp.at.set(iKey, it); grp.items.push(it); nItems++
            }
            it.rows++
            if (long) {
                const a = areaOf(r[cArea])
                const x = num(r[cQty])
                if (x !== null) it.q[a] = (it.q[a] || 0) + x
            } else {
                cQtyCols.forEach((ci, a) => { const x = num(r[ci]); if (x !== null) it.q[a] = (it.q[a] || 0) + x })
                if (!cQtyCols.length && cQty >= 0) { const x = num(r[cQty]); if (x !== null) it.q[0] = (it.q[0] || 0) + x }
            }
            if (cRate >= 0 && it.rate === null) it.rate = num(r[cRate])
            if (cTot >= 0) { const x = num(r[cTot]); if (x !== null) it.tot.push(x) }
            if (cAmt >= 0) { const x = num(r[cAmt]); if (x !== null) it.amt.push(x) }
        }
        // a number written on every row of an item (long data repeats Total and Amount) is taken once; else it is added up
        const repeated = key => {
            let multi = 0, same = 0
            sections.forEach(s => s.groups.forEach(g => g.items.forEach(it => {
                const a = it[key]
                if (a.length < 2) return
                multi++
                if (a.every(x => Math.abs(x - a[0]) < 1e-9)) same++
            })))
            return multi > 0 && same / multi >= 0.7
        }
        const totOnce = repeated('tot'), amtOnce = repeated('amt')
        const pick = (a, once) => (a.length ? (once ? a[0] : clean(a.reduce((x, y) => x + y, 0))) : null)

        // ---- columns of the block ----
        const shown = []
        areas.forEach((a, i) => { if (a.show) shown.push(i) })
        const oneQty = !long && !cQtyCols.length          // a single quantity column, no areas
        const A = oneQty ? 0 : shown.length
        const C_ITEM = 0, C_DESC = 1, C_UNIT = 2, C_AREA = 3
        const C_TOT = C_AREA + A
        const hasRate = cRate >= 0, hasAmt = cAmt >= 0 || hasRate
        const C_RATE = hasRate ? C_TOT + 1 : -1
        const C_AMT = hasAmt ? C_TOT + 1 + (hasRate ? 1 : 0) : -1
        const cols = C_TOT + 1 + (hasRate ? 1 : 0) + (hasAmt ? 1 : 0)

        const anyFrac = get => {
            let f = false
            sections.forEach(s => s.groups.forEach(g => g.items.forEach(it => { get(it).forEach(x => { if (isNum(x) && Math.abs(x % 1) > 1e-9) f = true }) })))
            return f
        }
        const qtyFrac = anyFrac(it => it.q.concat(it.tot))
        const qFmt = (qtyFrac ? '#,##0.00;-#,##0.00' : '#,##0;-#,##0') + ';"-"'
        const mFmt = '#,##0.00;-#,##0.00;"-"'
        const numFormats = new Array(cols).fill(null)
        for (let c = C_AREA; c <= C_TOT; c++) numFormats[c] = qFmt
        if (hasRate) numFormats[C_RATE] = mFmt
        if (hasAmt) numFormats[C_AMT] = mFmt

        // ---- rows ----
        const cells = [], rowKinds = [], formulas = []
        const blank = () => new Array(cols).fill(null)
        const push = (row, kind) => { cells.push(row); rowKinds.push(kind); return cells.length - 1 }
        const gap = () => { if (rowKinds.length && rowKinds[rowKinds.length - 1] !== 'blank') push(blank(), 'blank') }

        // title lines
        const titleLines = bq.title.split('\n').map(s => s.replace(/\s+$/, ''))
        while (titleLines.length && !titleLines[titleLines.length - 1].trim()) titleLines.pop()
        titleLines.forEach(t => { const r = blank(); r[0] = t === '' ? null : t; push(r, 'title') })
        if (titleLines.length) push(blank(), 'blank')
        const titleRows = cells.length

        // header: two rows when there are areas (Quantity over the area columns), else one
        const rateName = hasRate ? oneLine(columns[cRate]) : ''
        const amtName = cAmt >= 0 ? oneLine(columns[cAmt]) : 'Amount'
        const cur = (/\(([^()]{1,6})\)\s*$/.exec(rateName) || /\(([^()]{1,6})\)\s*$/.exec(amtName) || [])[1] || ''
        const groupWord = /^contract\b/i.test(rateName) || /^contract\b/i.test(amtName) ? 'Contract' : ''
        const strip = s => s.replace(/^contract\s+/i, '')
        const rateLabel = hasRate ? strip(rateName) : ''
        let amtLabel = strip(amtName)
        if (cur && !/\(/.test(amtLabel)) amtLabel += ' (' + cur + ')'
        const merges = []
        const twoRows = A > 0
        const h1 = blank(), h2 = blank()
        const hb = twoRows ? h2 : h1
        hb[C_ITEM] = 'Item'; hb[C_DESC] = 'Description'; hb[C_UNIT] = 'Unit'
        if (twoRows) {
            h1[C_AREA] = 'Quantity'
            shown.forEach((ai, j) => { h2[C_AREA + j] = areas[ai].label })
            h2[C_TOT] = 'Total'
            if (hasAmt && groupWord) h1[hasRate ? C_RATE : C_AMT] = groupWord
        } else hb[C_TOT] = cTot >= 0 && cQty < 0 ? oneLine(columns[cTot]) : (cQty >= 0 ? oneLine(columns[cQty]) : 'Qty')
        if (hasRate) hb[C_RATE] = rateLabel
        if (hasAmt) hb[C_AMT] = amtLabel
        const headTop = cells.length
        if (twoRows) {
            push(h1, 'head'); push(h2, 'head')
            // Item / Description / Unit are one tall cell; Quantity and Contract go across their columns
            h1[C_ITEM] = h2[C_ITEM]; h1[C_DESC] = h2[C_DESC]; h1[C_UNIT] = h2[C_UNIT]; h2[C_ITEM] = null; h2[C_DESC] = null; h2[C_UNIT] = null
            ;[C_ITEM, C_DESC, C_UNIT].forEach(c => merges.push({ r1: headTop, c1: c, r2: headTop + 1, c2: c }))
            merges.push({ r1: headTop, c1: C_AREA, r2: headTop, c2: C_TOT })
            if (hasAmt && groupWord && hasRate) merges.push({ r1: headTop, c1: C_RATE, r2: headTop, c2: C_AMT })
            if (hasAmt && !groupWord) {
                ;[C_RATE, C_AMT].forEach(c => { if (c >= 0) { h1[c] = h2[c]; h2[c] = null; merges.push({ r1: headTop, c1: c, r2: headTop + 1, c2: c }) } })
            }
        } else push(h1, 'head')
        const headRows = cells.length
        const bodyTop = cells.length

        let amtFormula = 0, amtValue = 0, totValue = 0
        const sumRows = []                       // [{ code, label, row of the collection amount, amount }]
        sections.forEach(sec => {
            const parts = bq.splitSection ? splitSection(sec.text) : { code: '', name: text(sec.text), note: '' }
            const hasSec = cSec >= 0 && oneLine(sec.text) !== ''
            gap()
            if (hasSec) {
                const r = blank()
                r[C_ITEM] = parts.code || null
                r[C_DESC] = parts.name
                push(r, 'section')
                if (parts.note) { const r2 = blank(); r2[C_DESC] = parts.note; push(r2, 'note') }
                push(blank(), 'blank')
            }
            const first = cells.length
            let secAmt = 0, anyAmt = false
            let lastHeads = []
            sec.groups.forEach(grp => {
                grp.heads.forEach((t, k) => {
                    if (!oneLine(t)) return
                    if (oneLine(lastHeads[k]).toLowerCase() === oneLine(t).toLowerCase() && grp.heads.slice(0, k).every((x, j) => oneLine(x).toLowerCase() === oneLine(lastHeads[j]).toLowerCase())) return
                    gap()
                    const r = blank(); r[C_DESC] = t
                    push(r, 'heading' + (k + 1))
                })
                lastHeads = grp.heads
                if (bq.spacing) gap()
                grp.items.forEach(it => {
                    const row = blank()
                    row[C_ITEM] = E.isBlank(it.item) ? null : (bq.shortItem ? shortItem(it.item, parts.code) : (typeof it.item === 'number' ? it.item : oneLine(it.item)))
                    row[C_DESC] = it.desc || null
                    row[C_UNIT] = it.unit || null
                    let sumAll = 0, sumShown = 0, any = false
                    it.q.forEach((x, a) => { if (isNum(x)) { sumAll += x; any = true; if (!oneQty && areas[a] && areas[a].show) sumShown += x } })
                    if (!oneQty) shown.forEach((ai, j) => { const x = it.q[ai]; row[C_AREA + j] = isNum(x) ? clean(x) : null })
                    let tot = cTot >= 0 ? pick(it.tot, totOnce) : null
                    if (tot === null && any) tot = clean(sumAll)
                    row[C_TOT] = tot
                    const r = push(row, 'item')
                    // Total as a formula only when it really is the sum of the columns you see
                    if (bq.formulas && A > 0 && tot !== null && Math.abs(tot - sumShown) < 0.005) formulas.push({ r: r, c: C_TOT, fn: 'sumh', c1: C_AREA, c2: C_AREA + A - 1 })
                    else if (A > 0 && tot !== null && Math.abs(tot - sumShown) >= 0.005) totValue++
                    if (hasRate) row[C_RATE] = it.rate
                    if (hasAmt) {
                        let amt = cAmt >= 0 ? pick(it.amt, amtOnce) : null
                        const calc = tot !== null && it.rate !== null ? round2(tot * it.rate) : null
                        if (amt === null) amt = calc
                        row[C_AMT] = amt
                        if (amt !== null) {
                            secAmt += amt; anyAmt = true
                            if (bq.formulas && calc !== null && Math.abs(calc - amt) < 0.005) { formulas.push({ r: r, c: C_AMT, fn: 'mul', a: C_TOT, b: C_RATE }); amtFormula++ }
                            else if (calc !== null && Math.abs(calc - amt) >= 0.005) amtValue++
                        }
                    }
                    if (bq.spacing) push(blank(), 'blank')
                })
            })
            const last = cells.length - 1
            if (hasAmt && bq.collection && hasSec) {
                const r = blank()
                r[C_DESC] = 'To Collection' + (cur ? ' ' + cur : '') + ' :'
                r[C_AMT] = anyAmt ? round2(secAmt) : null
                const at = push(r, 'collect')
                if (bq.formulas && anyAmt && last >= first) formulas.push({ r: at, c: C_AMT, fn: 'range', r1: first, r2: last })
                sumRows.push({ code: parts.code, label: titleCase(oneLine(parts.name)) + (parts.note ? ' ' + parts.note : ''), at: at, amount: anyAmt ? round2(secAmt) : null })
            } else if (hasAmt && hasSec) sumRows.push({ code: parts.code, label: titleCase(oneLine(parts.name)) + (parts.note ? ' ' + parts.note : ''), at: -1, amount: anyAmt ? round2(secAmt) : null, r1: first, r2: last })
        })
        const bodyEnd = cells.length - 1

        // summary
        let summaryTop = -1
        if (hasAmt && bq.summary && sumRows.length > 1) {
            push(blank(), 'blank'); push(blank(), 'blank')
            summaryTop = cells.length
            const t = blank(); t[C_DESC] = 'SUMMARY'; push(t, 'sumtitle')
            push(blank(), 'blank')
            const first = cells.length
            let total = 0
            sumRows.forEach(s => {
                const r = blank()
                r[C_ITEM] = s.code || null; r[C_DESC] = s.label; r[C_AMT] = s.amount
                const at = push(r, 'sumitem')
                if (s.amount !== null) total += s.amount
                if (bq.formulas && s.amount !== null) formulas.push(s.at >= 0 ? { r: at, c: C_AMT, fn: 'ref', r1: s.at } : { r: at, c: C_AMT, fn: 'range', r1: s.r1, r2: s.r2 })
            })
            const last = cells.length - 1
            push(blank(), 'blank')
            const g = blank(); g[C_DESC] = 'TOTAL'; g[C_AMT] = round2(total)
            const at = push(g, 'sumtotal')
            if (bq.formulas) formulas.push({ r: at, c: C_AMT, fn: 'range', r1: first, r2: last })
        }

        // notes for the user
        if (!n) warnings.push('The query result has no rows, so the page is empty.')
        if (amtValue) warnings.push(amtValue + (amtValue === 1 ? ' item has' : ' items have') + ' an Amount that is not Total × Rate in your data. The Amount from your data is written as it is (no formula).')
        if (totValue && cTot >= 0) {
            const hid = areas.filter(a => !a.show).map(a => oneLine(a.label) || '(blank)')
            warnings.push(totValue + (totValue === 1 ? ' item has' : ' items have') + ' a Total that is not the sum of the area columns shown' + (hid.length ? ' (quantity in: ' + hid.join(', ') + ')' : '') + '. The Total from your data is written as it is.')
        }
        if (cSec < 0) warnings.push('No Section column is chosen: the page has no section titles, no "To Collection" rows and no Summary.')

        // column widths (characters), like the printed page
        const widths = new Array(cols).fill(11)
        widths[C_ITEM] = 6; widths[C_DESC] = 46; widths[C_UNIT] = 7
        if (hasRate) widths[C_RATE] = 11
        if (hasAmt) widths[C_AMT] = 15

        const colKinds = []
        for (let c = 0; c < cols; c++) colKinds.push(c < 3 ? 'label' : (c === C_TOT ? 'total' : 'value'))
        return {
            cells: cells, numFormats: numFormats, rowKinds: rowKinds, rowLevels: rowKinds.map(() => 0), indents: rowKinds.map(() => 0),
            colKinds: colKinds, colValue: colKinds.map(() => -1), colSlot: colKinds.map(() => -1),
            headRows: headRows, labelCols: 3, headings: 0, rowFields: 1, rows: cells.length, cols: cols,
            headSpans: [], formulas: formulas, warnings: warnings, valueNames: [], sourceRows: n, itemRows: nItems,
            bq: { titleRows: titleRows, headTop: headTop, headRows: headRows - headTop, bodyTop: bodyTop, bodyEnd: bodyEnd, summaryTop: summaryTop,
                cItem: C_ITEM, cDesc: C_DESC, cUnit: C_UNIT, cArea: C_AREA, areas: A, cTotal: C_TOT, cRate: C_RATE, cAmount: C_AMT,
                widths: widths, merges: merges, sections: sumRows.length, amountFormulas: amtFormula }
        }
    }

    /*
     * The look of the page (black and white, like the printed bill):
     *   boxes   [{ r1, r2, c1, c2, part: { bold, italic, underline }, align: 'left' | 'center' | 'right' }]  later boxes win
     *   borders [{ r1, r2, c1, c2, kind: 'grid' | 'cols' | 'topbottom' }]
     *            grid = every line, cols = outline + lines between the columns (no lines between the rows), topbottom = a line above and below
     */
    function look(rep) {
        const b = rep.bq, boxes = [], borders = []
        const last = rep.cols - 1, n = rep.rows
        const box = (r1, r2, c1, c2, part, align) => { if (r2 >= r1 && c2 >= c1) boxes.push({ r1: r1, r2: r2, c1: c1, c2: c2, part: part || null, align: align || '' }) }
        const tableEnd = b.summaryTop >= 0 ? n - 1 : b.bodyEnd
        // columns: item and unit in the middle, numbers right
        if (n > rep.headRows) {
            box(rep.headRows, n - 1, b.cItem, b.cItem, null, 'center')
            box(rep.headRows, n - 1, b.cUnit, b.cUnit, null, 'center')
            box(rep.headRows, n - 1, b.cArea, last, null, 'right')
        }
        box(b.headTop, rep.headRows - 1, 0, last, null, 'center')
        for (let r = 0; r < n; r++) {
            const k = rep.rowKinds[r]
            if (k === 'title') box(r, r, 0, last, { bold: true }, 'left')
            else if (k === 'section') box(r, r, b.cDesc, b.cDesc, { bold: true, underline: true })
            else if (k === 'note') box(r, r, b.cDesc, b.cDesc, { italic: true })
            else if (/^heading/.test(k)) box(r, r, b.cDesc, b.cDesc, { underline: true })
            else if (k === 'collect') { box(r, r, b.cDesc, b.cDesc, null, 'right'); if (b.cAmount >= 0) borders.push({ r1: r, r2: r, c1: b.cAmount, c2: b.cAmount, kind: 'topbottom' }) }
            else if (k === 'sumtitle') box(r, r, b.cDesc, b.cDesc, { bold: true, underline: true }, 'center')
            else if (k === 'sumtotal') { box(r, r, 0, last, { bold: true }); box(r, r, b.cDesc, b.cDesc, { bold: true }, 'center'); if (b.cAmount >= 0) borders.push({ r1: r, r2: r, c1: b.cAmount, c2: b.cAmount, kind: 'topbottom' }) }
        }
        borders.unshift({ r1: b.headTop, r2: rep.headRows - 1, c1: 0, c2: last, kind: 'grid' })
        if (tableEnd >= rep.headRows) borders.unshift({ r1: rep.headRows, r2: tableEnd, c1: 0, c2: last, kind: 'cols' })
        return { boxes: boxes, borders: borders, merges: b.merges, widths: b.widths, wrapCol: b.cDesc }
    }

    PQ.bqpage = { build, look, guess, normalize, areaLabels, splitSection, shortItem, qtyColLabel, RX }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.bqpage
})(typeof window !== 'undefined' ? window : globalThis)
