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
    const PV_ROWS = 60, PV_COLS = 24, BQ_PV_ROWS = 150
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
            if (t) S.reportDraft = RP.normalizeSpec(RP.isBill(t) ? RP.bqPageReport(t) : (RP.looksLikeBQ(t.columns) ? RP.bqReport(t) : RP.defaultReport(t)))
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
        if (sp && sp.layout === 'bq') { try { RP.buildReport(t, sp) } catch (e) { return e.message } return '' }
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
        items.forEach((it, i) => {
            z.appendChild(it)
            it.addEventListener('mousedown', ev => {
                if (ev.target.closest && !ev.target.closest('.rp-l1')) return // only the title line is the handle
                dragStart(ev, { col: it.getAttribute('data-field'), zone: key, index: i, item: true, el: it })
            })
        })
        if (!items.length) z.appendChild(h('div', { class: 'rp-empty muted small', text: 'Drag a field here, or pick one below.' }))
        const free = key === 'values' ? cols : cols.filter(c => used(sp, c) !== key)
        const add = API.selectEl(free.map(c => [c, one(c)]), '', v => { if (v) change(s => putIn(s, key, v)) }, '+ Add a field…')
        add.className = 'rp-add'
        add.setAttribute('aria-label', 'Add a field to ' + title)
        z.appendChild(add)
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

    // the layout of one row field: Compact / Outline / Tabular (choosing one makes the report "Mixed")
    function formSeg(sp, f, i) {
        const now = RP.fieldForms(sp)[i]
        const wrap = h('span', { class: 'rp-form', role: 'group', 'aria-label': 'Layout of ' + one(f) })
        Object.keys(RP.FORMS).forEach(k => {
            wrap.appendChild(h('button', { class: 'seg small' + (now === k ? ' on' : ''), 'data-form': k, 'aria-pressed': now === k ? 'true' : 'false', text: RP.FORMS[k], title: RP.FORM_HELP[k],
                onclick: () => change(s => {
                    if (now === k) return
                    const all = RP.fieldForms(s)
                    s.fieldForm = {}
                    s.rows.forEach((x, j) => { s.fieldForm[x] = all[j] })
                    s.fieldForm[f] = k
                    s.form = 'mixed'
                }) }))
        })
        return wrap
    }

    function rowItem(sp, f, i) {
        const last = i === sp.rows.length - 1
        const form = RP.fieldForms(sp)[i]
        const rpt = sp.repeat[f] === true || sp.repeat[f] === false ? sp.repeat[f] : sp.repeatLabels
        const tn = sp.topN[f]
        const top = h('input', { type: 'number', min: '0', class: 'rp-n', value: tn && tn.n ? tn.n : '', placeholder: 'all', title: 'Top N: keep only the N largest groups (by the first number in Values). Empty = all.', 'aria-label': 'Top N of ' + one(f) })
        top.addEventListener('change', () => change(s => { const n = parseInt(top.value, 10); if (n > 0) s.topN[f] = { n: n, others: !(tn && tn.others === false) }; else delete s.topN[f] }))
        return h('div', { class: 'rp-item', 'data-field': f },
            h('div', { class: 'rp-l1' }, h('button', { class: 'rp-grip', text: '⋮⋮', title: 'Drag up or down to change the order, or into another box', tabindex: '-1' }), h('span', { class: 'rp-name', text: one(f), title: f }), mover(sp.rows, i),
                iconBtn('✕', 'Take out of Rows', () => change(s => { s.rows.splice(i, 1) }))),
            last ? null : h('div', { class: 'rp-l2' }, formSeg(sp, f, i),
                form === 'compact' ? null : API.checkEl('Repeat', rpt, v => change(s => { s.repeat[f] = v }), 'Write the name of this group on every row, not only on the first one (good for filtering later)'),
                API.checkEl('Blank line', sp.blankAfter[f] === true, v => change(s => { if (v) s.blankAfter[f] = true; else delete s.blankAfter[f] }), 'An empty row after each group')),
            h('div', { class: 'rp-l2' },
                last ? null : sel(form === 'tabular' ? [['none', 'No subtotal'], ['bottom', 'Subtotal below']] : [['none', 'No subtotal'], ['bottom', 'Subtotal below'], ['top', 'Subtotal on the heading']],
                    form === 'tabular' && sp.subtotals[f] === 'top' ? 'bottom' : (sp.subtotals[f] || 'none'), (s, v) => { s.subtotals[f] = v }),
                sel(orderOpts(sp, true), sp.order[f] || 'source', (s, v) => { s.order[f] = v }),
                h('label', { class: 'rp-top muted small' }, 'Top ', top),
                tn && tn.n ? API.checkEl('Others', tn.others !== false, v => change(s => { s.topN[f].others = v }), 'Add one "Others" row with the rest') : null))
    }
    function colItem(sp, f, i) {
        return h('div', { class: 'rp-item', 'data-field': f },
            h('div', { class: 'rp-l1' }, h('button', { class: 'rp-grip', text: '⋮⋮', title: 'Drag up or down to change the order, or into another box', tabindex: '-1' }), h('span', { class: 'rp-name', text: one(f), title: f }), mover(sp.cols, i),
                iconBtn('✕', 'Take out of Columns', () => change(s => { s.cols.splice(i, 1) }))),
            h('div', { class: 'rp-l2' }, sel(orderOpts(sp, false), sp.order[f] || 'source', (s, v) => { s.order[f] = v })))
    }
    function valItem(sp, v, i) {
        const name = h('input', { type: 'text', class: 'rp-vname', value: v.name || '', placeholder: RP.valueLabel({ column: v.column, op: v.op, show: v.show }), spellcheck: 'false', title: 'The heading of this column in the report', 'aria-label': 'Heading for ' + one(v.column) })
        name.addEventListener('change', () => change(() => { v.name = name.value.trim() }))
        const ops = Object.keys(RP.OPS).map(k => [k, RP.OPS[k]])
        const shows = Object.keys(RP.SHOWS).map(k => [k, 'Show: ' + RP.SHOWS[k]])
        return h('div', { class: 'rp-item', 'data-field': v.column },
            h('div', { class: 'rp-l1' }, h('button', { class: 'rp-grip', text: '⋮⋮', title: 'Drag up or down to change the order, or into another box', tabindex: '-1' }), h('span', { class: 'rp-name', text: one(v.column), title: v.column }), mover(sp.values, i),
                iconBtn('✕', 'Take out of Values', () => change(s => { s.values.splice(i, 1) }))),
            h('div', { class: 'rp-l2' }, sel(ops, v.op, (s, x) => { v.op = x }, RP.OP_HELP[v.op]),
                v.op === 'join' || v.op === 'same' || v.op === 'first' || v.op === 'last' ? null : sel(shows, v.show || 'value', (s, x) => { v.show = x }),
                name))
    }

    function fieldChips(sp, cols) {
        const wrap = h('div', { class: 'rp-fields chips ticks' })
        cols.forEach(c => {
            const u = used(sp, c)
            const b = h('button', { class: 'chip' + (u ? ' on' : ''), 'aria-pressed': u ? 'true' : 'false', text: (u ? '✓ ' : '') + one(c),
                title: (u ? 'In ' + (u === 'cols' ? 'Columns' : u === 'rows' ? 'Rows' : 'Values') + '. Click to take it out.' : 'Click to add (numbers go to Values, text to Rows).') + ' Or drag it into Rows, Columns or Values.',
                onclick: () => { if (justDragged) return; change(s => smartToggle(s, c)) } })
            b.addEventListener('mousedown', ev => dragStart(ev, { col: c, zone: '', index: -1 }))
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


    // ---------- BQ page: the form ----------
    const BQP = PQ.bqpage
    function bqForm(t, sp) {
        const bq = sp.bq
        const cols = t.columns
        const pick = (label, key, none, title) => {
            const opts = [['', none || '(none)']].concat(cols.map(c => [c, one(c)]))
            const s = API.selectEl(opts, bq[key] || '', v => change(() => { bq[key] = v }))
            s.setAttribute('aria-label', label)
            return h('div', { class: 'rp-orow', 'data-bq': key, title: title || '' }, h('span', { class: 'k', text: label }), s)
        }
        const tick = (label, key, title) => API.checkEl(label, bq[key] !== false, v => change(() => { bq[key] = v }), title)
        const long = !!bq.area
        const head = bq.headings[0] || ''
        const headSel = API.selectEl([['', '(none)']].concat(cols.map(c => [c, one(c)])), head, v => change(() => { bq.headings = v ? [v].concat(bq.headings.slice(1)) : [] }))
        headSel.setAttribute('aria-label', 'Heading')
        const areas = BQP.areaLabels(t, bq)
        const hid = {}
        bq.hideAreas.forEach(a => { hid[one(a).toLowerCase()] = 1 })
        const areaBox = h('div', { class: 'chips ticks rp-areas' })
        areas.forEach(a => {
            const on = !hid[one(a).toLowerCase()]
            areaBox.appendChild(h('button', { class: 'chip' + (on ? ' on' : ''), 'aria-pressed': on ? 'true' : 'false', text: (on ? '✓ ' : '') + (one(a) || '(blank)'),
                title: on ? 'Has its own column. Click to hide it (it still counts in Total).' : 'Hidden: no column of its own, but it still counts in Total. Click to show it.',
                onclick: () => change(() => { bq.hideAreas = on ? bq.hideAreas.concat([a]) : bq.hideAreas.filter(x => one(x).toLowerCase() !== one(a).toLowerCase()) }) }))
        })
        // wide data: tick the quantity columns
        const qtyBox = h('div', { class: 'chips ticks rp-areas' })
        if (!long) cols.forEach(c => {
            if ([bq.section, bq.item, bq.desc, bq.unit, bq.rate, bq.amount, bq.total].concat(bq.headings).some(x => one(x).toLowerCase() === one(c).toLowerCase())) return
            const on = bq.qtyCols.some(x => one(x).toLowerCase() === one(c).toLowerCase())
            if (!on && RP.guessOp(t, c) !== 'sum') return
            qtyBox.appendChild(h('button', { class: 'chip' + (on ? ' on' : ''), 'aria-pressed': on ? 'true' : 'false', text: (on ? '✓ ' : '') + one(c),
                onclick: () => change(() => { bq.qtyCols = on ? bq.qtyCols.filter(x => one(x).toLowerCase() !== one(c).toLowerCase()) : cols.filter(x => x === c || bq.qtyCols.indexOf(x) >= 0) }) }))
        })
        const title = h('textarea', { class: 'rp-title', rows: '3', spellcheck: 'false', placeholder: 'Optional: lines of text above the table, for example the project name and the name of the bill', 'aria-label': 'Title lines' })
        title.value = bq.title || ''
        title.addEventListener('change', () => change(() => { bq.title = title.value }))
        return h('div', { class: 'rp-build', id: 'bqForm' },
            h('div', { class: 'rp-head' }, h('b', { text: 'Which column is what?' }), h('span', { class: 'grow' }),
                h('button', { class: 'link small', id: 'bqGuess', text: 'Find them for me', title: 'Looks at the column names again and fills this in', onclick: () => change(s => { s.bq = BQP.guess(t) }) })),
            h('div', { class: 'rp-zone' },
                pick('Section', 'section', '(no sections)', 'The big title of each part, for example "A) STAIR FINISHES (Labour and Material)"'),
                h('div', { class: 'rp-orow', 'data-bq': 'heading', title: 'The underlined text above a group of items' }, h('span', { class: 'k', text: 'Heading' }), headSel),
                pick('Item no.', 'item', '(none)', 'The number in the first column, for example A.1'),
                pick('Description', 'desc', '(choose)', 'The text of the item'),
                pick('Unit', 'unit', '(none)')),
            h('div', { class: 'rp-zone' },
                pick('Area', 'area', '(each area has its own column)', 'A column with the area names (PODIUM, TOWER …): each area becomes a column. Choose "(each area has its own column)" when your table already has one quantity column for each area.'),
                long ? pick('Quantity', 'qty', '(choose)', 'The quantity of the item in that area') : h('div', { class: 'rp-orow top' }, h('span', { class: 'k', text: 'Quantity columns' }), qtyBox),
                long && areas.length ? h('div', { class: 'rp-orow top', title: 'Areas with a tick get their own column' }, h('span', { class: 'k', text: 'Show areas' }), areaBox) : null,
                pick('Total qty', 'total', '(add up the areas)', 'A column with the total quantity of the item. Without it the areas are added up.'),
                pick('Rate', 'rate', '(none)'),
                pick('Amount', 'amount', '(Total × Rate)', 'A column with the amount of the item. Without it the amount is Total × Rate.')),
            h('div', { class: 'rp-opts' },
                h('div', { class: 'rp-orow wrap' },
                    tick('Section letter in the Item column', 'splitSection', '"A) STAIR FINISHES (Labour and Material)" becomes: A | STAIR FINISHES, and (Labour and Material) on the next line'),
                    tick('Short item numbers', 'shortItem', '"A.1" is written as 1 under section A'),
                    tick('Empty row between items', 'spacing'),
                    tick('"To Collection" rows', 'collection', 'The amount of each section, at its end'),
                    tick('Summary at the end', 'summary', 'A list of all sections with their amounts and the TOTAL'),
                    tick('Real formulas', 'formulas', 'Total, Amount, To Collection and the Summary are written as formulas (=SUM, =ROUND(Total*Rate,2)), so the page still adds up when you change a number')),
                h('div', { class: 'rp-orow top' }, h('span', { class: 'k', text: 'Title lines' }), title)))
    }

    // ---------- BQ page: the live preview (looks like the printed page) ----------
    function bqPreview(t, sp) {
        const out = h('div', { class: 'rp-pv' })
        let rep
        try { rep = RP.buildReport(t, sp) } catch (e) {
            out.appendChild(h('div', { class: 'msg error', text: e.message }))
            return out
        }
        const b = rep.bq
        out.appendChild(h('div', { class: 'rp-info muted small', id: 'rpInfo', text: nf(rep.itemRows) + ' items in ' + nf(b.sections) + ' sections, made from ' + nf(rep.sourceRows) + ' rows of data · ' + nf(rep.rows) + ' rows on the sheet' }))
        if (rep.warnings.length) out.appendChild(h('div', { class: 'msg warn rp-warn' }, rep.warnings.slice(0, 4).map(w => h('div', { text: w }))))
        const lk = BQP.look(rep)
        const nr = Math.min(rep.rows, BQ_PV_ROWS)
        const cell = []
        for (let r = 0; r < nr; r++) { const a = []; for (let c = 0; c < rep.cols; c++) a.push({ cls: [], st: {} }); cell.push(a) }
        const each = (x, fn) => { for (let r = x.r1; r <= Math.min(x.r2, nr - 1); r++) for (let c = x.c1; c <= x.c2; c++) fn(cell[r][c], r, c) }
        lk.boxes.forEach(x => each(x, o => {
            if (x.part) { if (x.part.bold) o.st.fontWeight = '700'; if (x.part.italic) o.st.fontStyle = 'italic'; if (x.part.underline) o.st.textDecoration = 'underline' }
            if (x.align) o.st.textAlign = x.align
        }))
        lk.borders.forEach(x => each(x, (o, r, c) => {
            if (x.kind === 'grid') o.cls.push('b-l', 'b-r', 'b-t', 'b-b')
            else if (x.kind === 'cols') { o.cls.push('b-l', 'b-r'); if (r === x.r1) o.cls.push('b-t'); if (r === x.r2) o.cls.push('b-b') }
            else if (x.kind === 'topbottom') o.cls.push('b-t', 'b-b')
        }))
        const skip = {}, span = {}
        lk.merges.forEach(m => {
            span[m.r1 + ',' + m.c1] = m
            for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) skip[r + ',' + c] = 1
        })
        const tbl = h('table', { class: 'rp-sheet bq' })
        const cg = h('colgroup')
        let tw = 0
        lk.widths.forEach(w => { const c = h('col'), px = Math.round(w * 6.4 + 10); tw += px; c.style.width = px + 'px'; cg.appendChild(c) })
        tbl.style.width = tw + 'px'
        tbl.appendChild(cg)
        for (let r = 0; r < nr; r++) {
            const tr = h('tr', { class: 'k-' + rep.rowKinds[r] })
            for (let c = 0; c < rep.cols; c++) {
                if (skip[r + ',' + c]) continue
                const v = rep.cells[r][c]
                const num = typeof v === 'number'
                const text = v === null || v === undefined ? '' : (num && c >= b.cArea ? RP.formatValue(v, rep.numFormats[c]) : String(v))
                const o = cell[r][c]
                const td = h('td', { text: text })
                if (o.cls.length) td.className = o.cls.join(' ')
                Object.keys(o.st).forEach(k => { td.style[k] = o.st[k] })
                const m = span[r + ',' + c]
                if (m) { if (m.r2 > m.r1) td.rowSpan = m.r2 - m.r1 + 1; if (m.c2 > m.c1) td.colSpan = m.c2 - m.c1 + 1; if (cell[m.r2][m.c2].cls.indexOf('b-b') >= 0) td.classList.add('b-b'); td.classList.add('b-r') }
                tr.appendChild(td)
                if (rep.rowKinds[r] === 'title') { td.classList.add('nowrap'); td.colSpan = rep.cols; break } // a title line runs across the page
            }
            tbl.appendChild(tr)
        }
        out.appendChild(h('div', { class: 'rp-paper bqpaper' }, tbl))
        if (rep.rows > nr) out.appendChild(h('div', { class: 'muted small', text: 'The first ' + nr + ' rows are shown here. The sheet gets all ' + nf(rep.rows) + ' (with the Summary at the end).' }))
        return out
    }

    // ---------- drag with the mouse (WPS does not do the browser's own drag and drop) ----------
    // Drag a field chip into Rows / Columns / Values, or drag an item up and down (also into another box).
    let drag = null
    function dragStart(ev, info) {
        if (ev.button !== 0) return
        const tag = String(ev.target.tagName || '').toLowerCase()
        if (info.item && (tag === 'select' || tag === 'input' || tag === 'option' || (tag === 'button' && !ev.target.classList.contains('rp-grip')))) return
        drag = { info: info, x: ev.clientX, y: ev.clientY, on: false, ghost: null, mark: null, target: null }
        document.addEventListener('mousemove', dragMove, true)
        document.addEventListener('mouseup', dragEnd, true)
        if (info.item) ev.preventDefault() // no text selection while dragging an item
    }
    function dropTarget(x, y) {
        const b = box()
        if (!b) return null
        const zones = b.querySelectorAll('.rp-zone[data-zone]')
        for (let i = 0; i < zones.length; i++) {
            const z = zones[i], rc = z.getBoundingClientRect()
            if (x < rc.left || x > rc.right || y < rc.top || y > rc.bottom) continue
            const items = z.querySelectorAll('.rp-item')
            let at = items.length, before = null
            for (let k = 0; k < items.length; k++) {
                const ir = items[k].getBoundingClientRect()
                if (y < ir.top + ir.height / 2) { at = k; before = items[k]; break }
            }
            return { zone: z.getAttribute('data-zone'), el: z, at: at, before: before, last: items.length ? items[items.length - 1] : null }
        }
        return null
    }
    function dragMove(ev) {
        if (!drag) return
        if (!drag.on) {
            if (Math.abs(ev.clientX - drag.x) < 5 && Math.abs(ev.clientY - drag.y) < 5) return
            drag.on = true
            drag.ghost = h('div', { class: 'rp-ghost', text: one(drag.info.col) })
            drag.mark = h('div', { class: 'rp-mark' })
            document.body.appendChild(drag.ghost)
            document.body.appendChild(drag.mark)
            document.body.classList.add('rp-dragging')
            if (drag.info.el) drag.info.el.classList.add('drag-src')
        }
        ev.preventDefault()
        drag.ghost.style.left = (ev.clientX + 12) + 'px'
        drag.ghost.style.top = (ev.clientY + 10) + 'px'
        const t = dropTarget(ev.clientX, ev.clientY)
        Array.prototype.forEach.call(document.querySelectorAll('.rp-zone.over'), z => z.classList.remove('over'))
        drag.target = t
        if (!t) { drag.mark.style.display = 'none'; return }
        t.el.classList.add('over')
        const zr = t.el.getBoundingClientRect()
        let y
        if (t.before) y = t.before.getBoundingClientRect().top - 4
        else if (t.last) y = t.last.getBoundingClientRect().bottom + 2
        else y = zr.top + 30
        drag.mark.style.display = 'block'
        drag.mark.style.left = (zr.left + 8) + 'px'
        drag.mark.style.width = (zr.width - 16) + 'px'
        drag.mark.style.top = y + 'px'
        // near the top or bottom edge of the list: scroll it
        const sc = box().querySelector('.rp-build')
        if (sc) { const sr = sc.getBoundingClientRect(); if (ev.clientY < sr.top + 24) sc.scrollTop -= 14; else if (ev.clientY > sr.bottom - 24) sc.scrollTop += 14 }
    }
    function dragEnd() {
        document.removeEventListener('mousemove', dragMove, true)
        document.removeEventListener('mouseup', dragEnd, true)
        const d = drag
        drag = null
        if (!d) return
        if (d.ghost && d.ghost.parentNode) d.ghost.parentNode.removeChild(d.ghost)
        if (d.mark && d.mark.parentNode) d.mark.parentNode.removeChild(d.mark)
        document.body.classList.remove('rp-dragging')
        Array.prototype.forEach.call(document.querySelectorAll('.rp-zone.over'), z => z.classList.remove('over'))
        if (d.info.el) d.info.el.classList.remove('drag-src')
        if (!d.on) return
        justDragged = true         // the click that follows a drag does nothing
        setTimeout(() => { justDragged = false }, 0)
        if (!d.target) return
        change(sp => dropInto(sp, d.info, d.target.zone, d.target.at))
    }
    let justDragged = false
    // Put a field into a box at a place. info = { col, zone (where it comes from, '' = the field list), index }
    function dropInto(sp, info, zone, at) {
        const t = table()
        const same = (a, b) => one(a).toLowerCase() === one(b).toLowerCase()
        if (zone === 'values') {
            let v
            if (info.zone === 'values') { v = sp.values[info.index]; sp.values.splice(info.index, 1); if (info.index < at) at-- }
            else v = { column: info.col, op: t ? RP.guessOp(t, info.col) : 'sum', name: '', show: 'value' }
            sp.values.splice(Math.max(0, Math.min(at, sp.values.length)), 0, v)
            return
        }
        const list = sp[zone], max = zone === 'rows' ? RP.MAX_ROW_FIELDS : RP.MAX_COL_FIELDS
        const here = list.findIndex(x => same(x, info.col))
        if (here < 0 && list.length >= max) { PQ.shell.toast('At most ' + max + (zone === 'rows' ? ' row' : ' column') + ' fields.', 'warn'); return }
        if (here >= 0) { list.splice(here, 1); if (here < at) at-- }
        // a field is in Rows or in Columns, not both (a value that is dragged there stays in Values too)
        const other = zone === 'rows' ? 'cols' : 'rows'
        sp[other] = sp[other].filter(x => !same(x, info.col))
        sp[zone].splice(Math.max(0, Math.min(at, sp[zone].length)), 0, info.col)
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
                const k = c < rep.labelCols ? (rep.labelIndents ? (rep.labelIndents[r] ? rep.labelIndents[r][c] : 0) : (c === 0 ? rep.indents[r] : 0)) : 0
                if (k > 0) td.style.paddingLeft = (8 + k * 14) + 'px'
                tr.appendChild(td)
            }
            tbl.appendChild(tr)
        }
        out.appendChild(h('div', { class: 'rp-paper' }, tbl))
        if (rep.rows > nr || rep.cols > nc) out.appendChild(h('div', { class: 'muted small', text: 'The first ' + nr + ' rows' + (rep.cols > nc ? ' and ' + nc + ' columns' : '') + ' are shown here. The sheet gets all of it.' }))
        return out
    }

    // ---------- draw ----------

    let resetScroll = false
    function render() {
        const b = box()
        if (!b) return
        const keepL = b.querySelector('.rp-build'), keepR = b.querySelector('.rp-paper')
        const sl = keepL && !resetScroll ? keepL.scrollTop : 0, sr = keepR && !resetScroll ? [keepR.scrollTop, keepR.scrollLeft] : [0, 0]
        resetScroll = false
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
        // what kind of report: the printed BQ page, or your own grouping
        const isBQ = sp.layout === 'bq'
        const kind = (id, label, on, title, fn) => h('button', { id: id, class: 'seg' + (on ? ' on' : ''), 'aria-pressed': on ? 'true' : 'false', title: title, onclick: fn }, label)
        b.appendChild(h('div', { class: 'rp-kind' },
            kind('rpKindBQ', 'BQ page', isBQ, 'Like a printed Bill of Quantities: Item, Description, Unit, one quantity column for each area, Total, Rate, Amount, "To Collection" for each section and a Summary', () => {
                if (isBQ) return
                resetScroll = true
                change(s => { S.reportPrev = s.layout; s.bq = s.bq && s.bq.desc ? BQP.normalize(s.bq) : BQP.guess(t); s.layout = 'bq' })
            }),
            kind('rpKindOwn', 'My own report', !isBQ, 'Choose the fields for Rows, Columns and Values yourself (like a PivotTable)', () => {
                if (!isBQ) return
                resetScroll = true
                if (!sp.rows.length || !sp.values.length) { const keep = sp.bq; S.reportDraft = RP.normalizeSpec(RP.looksLikeBQ(cols) ? RP.bqReport(t) : RP.defaultReport(t)); S.reportDraft.bq = keep; render(); return }
                change(s => { s.layout = 'pivot' })
            }),
            h('span', { class: 'muted small', text: isBQ ? 'The page is laid out like a printed bill. Check that each column is in the right place on the left.' : 'Drag fields into Rows, Columns and Values. Drag the items up and down to change their order.' })))
        if (isBQ) {
            b.appendChild(h('div', { class: 'rp-grid' }, bqForm(t, sp), bqPreview(t, sp)))
            const nl2 = b.querySelector('.rp-build'), nr2 = b.querySelector('.rp-paper')
            if (nl2) nl2.scrollTop = sl
            if (nr2) { nr2.scrollTop = sr[0]; nr2.scrollLeft = sr[1] }
            return
        }
        const opt = (label, key, title) => API.checkEl(label, !!sp[key], v => change(s => { s[key] = v }), title)
        const build = h('div', { class: 'rp-build' },
            h('div', { class: 'rp-head' }, h('b', { text: 'Fields' }), h('span', { class: 'grow' }),
                h('button', { class: 'link small', id: 'rpAuto', text: 'Start for me', title: 'Makes a sensible report from your columns: text fields as groups, numbers added up', onclick: () => { S.reportDraft = RP.normalizeSpec(RP.defaultReport(t)); render() } }),
                RP.looksLikeBQ(cols) ? h('button', { class: 'link small', id: 'rpBQ', text: 'BQ groups', title: 'Section / BQ Description as headings, the items below with Unit, Qty, Rate and Amount', onclick: () => { S.reportDraft = RP.normalizeSpec(RP.bqReport(t)); render() } }) : null,
                h('button', { class: 'link small', id: 'rpClear', text: 'Clear', title: 'Take all fields out', onclick: () => change(s => { s.rows = []; s.cols = []; s.values = [] }) })),
            fieldChips(sp, cols),
            zone('rows', 'Rows', 'groups down the side, outer first', sp.rows.map((f, i) => rowItem(sp, f, i)), cols, sp),
            zone('cols', 'Columns', 'groups across the top (optional)', sp.cols.map((f, i) => colItem(sp, f, i)), cols, sp),
            zone('values', 'Values', 'what to calculate', sp.values.map((v, i) => valItem(sp, v, i)), cols, sp),
            h('div', { class: 'rp-opts' },
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Layout' }), sel(Object.keys(RP.LAYOUTS).map(k => [k, RP.LAYOUTS[k]]), sp.form, (s, v) => {
                    if (v === 'mixed') { const all = RP.fieldForms(s); s.fieldForm = {}; s.rows.forEach((x, j) => { s.fieldForm[x] = all[j] }) }
                    s.form = v
                }, 'The layout of all row fields. Or choose Compact / Outline / Tabular on each field in Rows: then the layout is "Mixed".')),
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Grand total' }),
                    sel([['bottom', 'At the bottom'], ['top', 'At the top'], ['none', 'None']], sp.grandTotal.rows, (s, v) => { s.grandTotal.rows = v }),
                    sp.cols.length ? API.checkEl('Total column', sp.grandTotal.cols !== false, v => change(s => { s.grandTotal.cols = v })) : null),
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Zero shown as' }), sel([['0', '0'], ['-', '- (dash)'], ['', 'Empty cell']], sp.zeroAs, (s, v) => { s.zeroAs = v })),
                h('div', { class: 'rp-orow' }, h('span', { class: 'k', text: 'Look' }), lookPicker()),
                h('div', { class: 'rp-orow wrap' },
                    opt('Hide rows that are all zero', 'hideZeroRows'),
                    opt('Totals as formulas', 'totalsAsFormulas', 'Subtotals and the grand total are written as =SUBTOTAL / =SUM formulas, so you can check them in the sheet'),
                    opt('Repeat labels', 'repeatLabels', 'Outline / tabular fields: write the group name on every row (good for filtering later). Each field in Rows can also have its own "Repeat".'),
                    opt('+/- to fold groups', 'groupRows', 'The sheet gets + / - buttons on the left to fold and unfold the groups (rows under a heading, or above a subtotal)'),
                    opt('One line per data row', 'detail', 'Do not add up the innermost field: every row of the data gets its own line under its headings'))))
        b.appendChild(h('div', { class: 'rp-grid' }, build, preview(t, sp)))
        const nl = b.querySelector('.rp-build'), nr = b.querySelector('.rp-paper')
        if (nl) nl.scrollTop = sl
        if (nr) { nr.scrollTop = sr[0]; nr.scrollLeft = sr[1] }
    }

    PQ.reportUI = { render: render, problem: problem, draft: draft, dropInto: dropInto }
})()
