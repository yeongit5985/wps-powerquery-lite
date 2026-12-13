/*
 * Power Query Lite - Report builder (in the Load window of the editor).
 * "Report" is our own pivot: pick fields for Rows / Columns / Values, see the result at once.
 * Logic: js/report.js. This file is only the form and the live preview. It uses window.PQEditor.
 */
(function () {
    'use strict'
    const API = window.PQEditor, PQ = window.PQ
    if (!API || !PQ || !PQ.report) return
    const RP = PQ.report, E = PQ.engine, h = API.h, S = API.state
    const PV_ROWS = 60, PV_COLS = 24
    const one = x => String(x === null || x === undefined ? '' : x).replace(/\s+/g, ' ').trim()
    const nf = n => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',')
    const box = () => document.getElementById('ldReport')

    // the result of the whole query (the last step), or null while a step has an error
    function table() {
        const r = S.res
        if (!r || r.error || !r.snapshots || !r.snapshots.length) return null
        return r.snapshots[r.snapshots.length - 1]
    }
    function draft() {
        if (!S.reportDraft) {
            const t = table()
            if (t) S.reportDraft = RP.normalizeSpec(RP.looksLikeBQ(t.columns) ? RP.bqReport(t) : RP.defaultReport(t))
        }
        return S.reportDraft
    }
    function used(sp, col) {
        const same = x => one(x).toLowerCase() === one(col).toLowerCase()
        if (sp.rows.some(same)) return 'rows'
        if (sp.cols.some(same)) return 'cols'
        if (sp.values.some(v => same(v.column))) return 'values'
        return ''
    }
    function takeOut(sp, col) {
        const not = x => one(x).toLowerCase() !== one(col).toLowerCase()
        sp.rows = sp.rows.filter(not); sp.cols = sp.cols.filter(not)
        sp.values = sp.values.filter(v => not(v.column))
    }
    function putIn(sp, zone, col) {
        const t = table()
        if (zone === 'values') { sp.values.push({ column: col, op: t ? RP.guessOp(t, col) : 'sum', name: '', show: 'value' }); return }
        const was = used(sp, col)
        if (was === 'rows' || was === 'cols') takeOut(sp, col) // a field is in Rows or in Columns, not both
        if (zone === 'rows' && sp.rows.length >= RP.MAX_ROW_FIELDS) { PQ.shell.toast('At most ' + RP.MAX_ROW_FIELDS + ' row fields.', 'warn'); return }
        if (zone === 'cols' && sp.cols.length >= RP.MAX_COL_FIELDS) { PQ.shell.toast('At most ' + RP.MAX_COL_FIELDS + ' column fields.', 'warn'); return }
        sp[zone].push(col)
    }
    // click on a field: numbers go to Values, text goes to Rows; a used field is taken out
    function smartToggle(sp, col) {
        if (used(sp, col)) { takeOut(sp, col); return }
        const t = table()
        const op = t ? RP.guessOp(t, col) : 'same'
        putIn(sp, op === 'sum' ? 'values' : 'rows', col)
    }

    // Why the report cannot be loaded now ('' = it can). Shown next to the Load button.
    function problem() {
        const t = table()
        if (!t) return 'Fix the error in the steps first, then set up the report.'
        const sp = draft()
        if (!sp || !sp.rows.length) return 'Report: add at least one field to Rows.'
        if (!sp.values.length) return 'Report: add at least one field to Values.'
        try { RP.buildReport(t, sp, { style: styleNow() }) } catch (e) { return e.message }
        return ''
    }
    function styleNow() { return S.styleDraft && PQ.io.hasPivotStyle(S.styleDraft) ? S.styleDraft : null }

    // ---------- the form ----------

    function change(fn) { fn(draft()); render() }
    const sel = (opts, v, fn, title) => { const s = API.selectEl(opts, v, x => change(sp => fn(sp, x))); if (title) s.title = title; return s }
    const iconBtn = (text, title, fn, off) => h('button', { class: 'icon', text: text, title: title, disabled: !!off, onclick: fn })
    function mover(list, i) {
        return [iconBtn('↑', 'Move up', () => change(() => { const x = list.splice(i, 1)[0]; list.splice(i - 1, 0, x) }), i === 0),
            iconBtn('↓', 'Move down', () => change(() => { const x = list.splice(i, 1)[0]; list.splice(i + 1, 0, x) }), i === list.length - 1)]
    }
    function zone(key, title, hint, items, cols, sp) {
        const z = h('div', { class: 'rp-zone', 'data-zone': key },
            h('div', { class: 'rp-zt' }, h('b', { text: title }), h('span', { class: 'muted small', text: hint })))
        items.forEach(it => z.appendChild(it))
        if (!items.length) z.appendChild(h('div', { class: 'rp-empty muted small', text: 'Drop a field here, or pick one below.' }))
        const free = key === 'values' ? cols : cols.filter(c => used(sp, c) !== key)
        const add = API.selectEl(free.map(c => [c, one(c)]), '', v => { if (v) change(s => putIn(s, key, v)) }, '+ Add a field…')
        add.className = 'rp-add'
        add.setAttribute('aria-label', 'Add a field to ' + title)
        z.appendChild(add)
        // drop a field chip here
        z.addEventListener('dragover', ev => { ev.preventDefault(); z.classList.add('over') })
        z.addEventListener('dragleave', () => z.classList.remove('over'))
        z.addEventListener('drop', ev => {
            ev.preventDefault(); z.classList.remove('over')
            const col = ev.dataTransfer.getData('text/plain')
            if (col) change(s => { if (key !== 'values' && used(s, col) === key) return; putIn(s, key, col) })
        })
        return z
    }

    function orderOpts(sp, withValues) {
        const o = [['source', 'Order: as in the data'], ['az', 'Order: A → Z'], ['za', 'Order: Z → A']]
        if (withValues) sp.values.slice(0, 4).forEach((v, i) => {
            if (v.op === 'join' || v.op === 'same' || v.op === 'first' || v.op === 'last') return
            o.push(['desc:' + i, 'Largest ' + RP.valueLabel(v) + ' first'])
            o.push(['asc:' + i, 'Smallest ' + RP.valueLabel(v) + ' first'])
        })
        return o
    }

    function rowItem(sp, f, i) {
        const last = i === sp.rows.length - 1
        const tn = sp.topN[f]
        const top = h('input', { type: 'number', min: '0', class: 'rp-n', value: tn && tn.n ? tn.n : '', placeholder: 'all', title: 'Top N: keep only the N largest groups (by the first number in Values). Empty = all.', 'aria-label': 'Top N of ' + one(f) })
        top.addEventListener('change', () => change(s => { const n = parseInt(top.value, 10); if (n > 0) s.topN[f] = { n: n, others: !(tn && tn.others === false) }; else delete s.topN[f] }))
        return h('div', { class: 'rp-item', 'data-field': f },
            h('div', { class: 'rp-l1' }, h('span', { class: 'rp-name', text: one(f), title: f }), mover(sp.rows, i),
                iconBtn('✕', 'Take out of Rows', () => change(s => { s.rows.splice(i, 1) }))),
            h('div', { class: 'rp-l2' },
                last ? null : sel([['none', 'No subtotal'], ['bottom', 'Subtotal below'], ['top', 'Subtotal on the heading']], sp.subtotals[f] || 'none', (s, v) => { s.subtotals[f] = v }),
                sp.layout === 'mixed' && !last ? sel([['heading', 'As a heading row'], ['column', 'As a column']], sp.fieldLayout[f] === 'column' ? 'column' : 'heading', (s, v) => { s.fieldLayout[f] = v }) : null,
                sel(orderOpts(sp, true), sp.order[f] || 'source', (s, v) => { s.order[f] = v }),
                h('label', { class: 'rp-top muted small' }, 'Top ', top),
                tn && tn.n ? API.checkEl('Others', tn.others !== false, v => change(s => { s.topN[f].others = v }), 'Add one "Others" row with the rest') : null))
    }
    function colItem(sp, f, i) {
        return h('div', { class: 'rp-item', 'data-field': f },
            h('div', { class: 'rp-l1' }, h('span', { class: 'rp-name', text: one(f), title: f }), mover(sp.cols, i),
                iconBtn('✕', 'Take out of Columns', () => change(s => { s.cols.splice(i, 1) }))),
            h('div', { class: 'rp-l2' }, sel(orderOpts(sp, false), sp.order[f] || 'source', (s, v) => { s.order[f] = v })))
    }
    function valItem(sp, v, i) {
        const name = h('input', { type: 'text', class: 'rp-vname', value: v.name || '', placeholder: RP.valueLabel({ column: v.column, op: v.op, show: v.show }), spellcheck: 'false', title: 'The heading of this column in the report', 'aria-label': 'Heading for ' + one(v.column) })
        name.addEventListener('change', () => change(() => { v.name = name.value.trim() }))
        const ops = Object.keys(RP.OPS).map(k => [k, RP.OPS[k]])
        const shows = Object.keys(RP.SHOWS).map(k => [k, 'Show: ' + RP.SHOWS[k]])
        return h('div', { class: 'rp-item', 'data-field': v.column },
            h('div', { class: 'rp-l1' }, h('span', { class: 'rp-name', text: one(v.column), title: v.column }), mover(sp.values, i),
                iconBtn('✕', 'Take out of Values', () => change(s => { s.values.splice(i, 1) }))),
            h('div', { class: 'rp-l2' }, sel(ops, v.op, (s, x) => { v.op = x }, RP.OP_HELP[v.op]),
                v.op === 'join' || v.op === 'same' || v.op === 'first' || v.op === 'last' ? null : sel(shows, v.show || 'value', (s, x) => { v.show = x }),
                name))
    }

    function fieldChips(sp, cols) {
        const wrap = h('div', { class: 'rp-fields chips ticks' })
        cols.forEach(c => {
            const u = used(sp, c)
            const b = h('button', { class: 'chip' + (u ? ' on' : ''), draggable: 'true', 'aria-pressed': u ? 'true' : 'false', text: (u ? '✓ ' : '') + one(c),
                title: u ? 'In ' + (u === 'cols' ? 'Columns' : u === 'rows' ? 'Rows' : 'Values') + '. Click to take it out.' : 'Click to add (numbers go to Values, text to Rows), or drag it to a box.',
                onclick: () => change(s => smartToggle(s, c)) })
            b.addEventListener('dragstart', ev => { ev.dataTransfer.setData('text/plain', c); ev.dataTransfer.effectAllowed = 'copy' })
            wrap.appendChild(b)
        })
        return wrap
    }

    function lookPicker() {
        const mine = API.savedStyles()
        const opts = [['', 'Default look']].concat(Object.keys(API.stylePresets).map(k => ['p:' + k, k])).concat(Object.keys(mine).map(k => ['m:' + k, k + ' (saved)']))
        let cur = S.styleName || ''
        if (!cur && styleNow()) cur = 'x'
        if (cur === 'x') opts.push(['x', 'The style of this query'])
        const s = API.selectEl(opts, cur, v => {
            if (v === 'x') return
            S.styleName = v
            S.styleDraft = API.fixStyle(JSON.parse(JSON.stringify(v ? (v.slice(0, 2) === 'p:' ? API.stylePresets[v.slice(2)] : mine[v.slice(2)]) : API.defaultStyle())))
            render()
        })
        s.title = 'Colours, bold and lines of the report. Make your own styles under PivotTable → Style: they are listed here too.'
        return s
    }

    // ---------- the live preview ----------

    function preview(t, sp) {
        const out = h('div', { class: 'rp-pv' })
        if (!sp.rows.length || !sp.values.length) {
            out.appendChild(h('div', { class: 'rp-hint' }, h('b', { text: 'Start your report' }),
                h('div', { class: 'muted', text: !sp.rows.length ? 'Click a text field (for example Section) to group the rows by it.' : 'Now click a number field (for example Amount) to add it up.' })))
            return out
        }
        let rep, t0 = Date.now()
        try { rep = RP.buildReport(t, sp, { style: styleNow() }) } catch (e) {
            out.appendChild(h('div', { class: 'msg error', text: e.message }))
            return out
        }
        const ms = Date.now() - t0
        out.appendChild(h('div', { class: 'rp-info muted small', id: 'rpInfo', text: nf(rep.rows) + ' rows × ' + nf(rep.cols) + ' columns, made from ' + nf(rep.sourceRows) + ' rows of data' + (ms > 150 ? ' in ' + (ms / 1000).toFixed(1) + ' s' : '') }))
        if (rep.warnings.length) out.appendChild(h('div', { class: 'msg warn rp-warn' }, rep.warnings.slice(0, 4).map(w => h('div', { text: w })),
            rep.warnings.length > 4 ? h('div', { text: '… and ' + (rep.warnings.length - 4) + ' more notes like these.' }) : null))
        const nr = Math.min(rep.rows, PV_ROWS), nc = Math.min(rep.cols, PV_COLS)
        // style boxes -> one style per cell (later boxes win)
        const st = []
        for (let r = 0; r < nr; r++) st.push(new Array(nc))
        RP.stylePlan(rep, styleNow()).forEach(b => {
            for (let r = b.r1; r <= Math.min(b.r2, nr - 1); r++) for (let c = b.c1; c <= Math.min(b.c2, nc - 1); c++) st[r][c] = Object.assign({}, st[r][c] || {}, b.part)
        })
        const style = RP.styleFor(styleNow())
        const tbl = h('table', { class: 'rp-sheet' + (style.border === 'none' ? ' nolines' : '') })
        for (let r = 0; r < nr; r++) {
            const tr = h('tr', { class: 'k-' + rep.rowKinds[r] })
            for (let c = 0; c < nc; c++) {
                const v = rep.cells[r][c]
                const isHead = r < rep.headRows
                const num = typeof v === 'number'
                let text = v === null || v === undefined ? '' : (num && !isHead ? RP.formatValue(v, rep.numFormats[c]) : String(v))
                if (num && v === 0 && sp.zeroAs !== '0' && c >= rep.labelCols) text = sp.zeroAs
                const td = h(isHead ? 'th' : 'td', { text: text })
                if (num || (isHead && c >= rep.labelCols)) td.className = 'num'
                const p = st[r][c]
                if (p) {
                    if (p.fill) td.style.background = p.fill
                    if (p.color) td.style.color = p.color
                    if (p.bold) td.style.fontWeight = '600'
                    if (p.italic) td.style.fontStyle = 'italic'
                    if (p.underline) td.style.textDecoration = 'underline'
                }
                if (c === 0 && rep.indents[r] > 0) td.style.paddingLeft = (8 + rep.indents[r] * 14) + 'px'
                tr.appendChild(td)
            }
            tbl.appendChild(tr)
        }
        out.appendChild(h('div', { class: 'rp-paper' }, tbl))
        if (rep.rows > nr || rep.cols > nc) out.appendChild(h('div', { class: 'muted small', text: 'The first ' + nr + ' rows' + (rep.cols > nc ? ' and ' + nc + ' columns' : '') + ' are shown here. The sheet gets all of it.' }))
        return out
    }

    // ---------- draw ----------

    function render() {
        const b = box()
        if (!b) return
        const keepL = b.querySelector('.rp-build'), keepR = b.querySelector('.rp-paper')
        const sl = keepL ? keepL.scrollTop : 0, sr = keepR ? [keepR.scrollTop, keepR.scrollLeft] : [0, 0]
        b.innerHTML = ''
        const lm = document.getElementById('ldMsg')
        if (lm) lm.textContent = ''
        const t = table()
        if (!t) {
            b.appendChild(h('div', { class: 'msg error', text: 'A step has an error, so there is no result to make a report from. Close this window and fix the step first.' }))
            return
        }
        const sp = draft()
        const cols = t.columns
        const opt = (label, key, title) => API.checkEl(label, !!sp[key], v => change(s => { s[key] = v }), title)
        const build = h('div', { class: 'rp-build' },
            h('div', { class: 'rp-head' }, h('b', { text: 'Fields' }), h('span', { class: 'grow' }),
                h('button', { class: 'link small', id: 'rpAuto', text: 'Start for me', title: 'Makes a sensible report from your columns: text fields as groups, numbers added up', onclick: () => { S.reportDraft = RP.normalizeSpec(RP.defaultReport(t)); render() } }),
                RP.looksLikeBQ(cols) ? h('button', { class: 'link small', id: 'rpBQ', text: 'BQ report', title: 'Section / BQ Description as headings, the items below with Unit, Qty, Rate and Amount', onclick: () => { S.reportDraft = RP.normalizeSpec(RP.bqReport(t)); render() } }) : null,
                h('button', { class: 'link small', id: 'rpClear', text: 'Clear', title: 'Take all fields out', onclick: () => change(s => { s.rows = []; s.cols = []; s.values = [] }) })),
            fieldChips(sp, cols),
            zone('rows', 'Rows', 'groups down the side, outer first', sp.rows.map((f, i) => rowItem(sp, f, i)), cols, sp),
            zone('cols', 'Columns', 'groups across the top (optional)', sp.cols.map((f, i) => colItem(sp, f, i)), cols, sp),
            zone('values', 'Values', 'what to calculate', sp.values.map((v, i) => valItem(sp, v, i)), cols, sp),
            h('div', { class: 'rp-opts' },
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Layout' }), sel(Object.keys(RP.LAYOUTS).map(k => [k, RP.LAYOUTS[k]]), sp.layout, (s, v) => { s.layout = v })),
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Grand total' }),
                    sel([['bottom', 'At the bottom'], ['top', 'At the top'], ['none', 'None']], sp.grandTotal.rows, (s, v) => { s.grandTotal.rows = v }),
                    sp.cols.length ? API.checkEl('Total column', sp.grandTotal.cols !== false, v => change(s => { s.grandTotal.cols = v })) : null),
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Zero shown as' }), sel([['0', '0'], ['-', '- (dash)'], ['', 'Empty cell']], sp.zeroAs, (s, v) => { s.zeroAs = v })),
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Look' }), lookPicker()),
                h('div', { class: 'rp-orow wrap' },
                    opt('Hide rows that are all zero', 'hideZeroRows'),
                    opt('Totals as formulas', 'totalsAsFormulas', 'Subtotals and the grand total are written as =SUBTOTAL / =SUM formulas, so you can check them in the sheet'),
                    opt('Repeat labels', 'repeatLabels', 'Tabular layout: write the group name on every row (good for filtering later)'),
                    opt('One line per data row', 'detail', 'Do not add up the innermost field: every row of the data gets its own line under its headings'))))
        b.appendChild(h('div', { class: 'rp-grid' }, build, preview(t, sp)))
        const nl = b.querySelector('.rp-build'), nr = b.querySelector('.rp-paper')
        if (nl) nl.scrollTop = sl
        if (nr) { nr.scrollTop = sr[0]; nr.scrollLeft = sr[1] }
    }

    PQ.reportUI = { render: render, problem: problem, draft: draft }
})()
