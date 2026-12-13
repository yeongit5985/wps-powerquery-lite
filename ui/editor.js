// Query editor (dialog window).
(function () {
    'use strict'
    const E = PQ.engine, IO = PQ.io, R = PQ.runner
    const app = () => window.Application

    const S = {
        wbName: '',
        originalName: '',   // name when the editor opened ('' for a new query)
        query: null,
        queries: [],        // other saved queries in the workbook
        sel: 0,             // 0 = Source, i + 1 = step i
        res: null,          // last preview result
        timer: null,
        dirty: false
    }

    const STEP_HELP = {
        append: 'Stack other tables under this one',
        merge: 'Join another table by key columns',
        custom: 'New column from a formula',
        pivot: 'Column values become new columns',
        unpivot: 'Columns become rows',
        select: 'Keep, remove or reorder columns',
        rename: 'Give a column a new name',
        filter: 'Keep rows that match a condition',
        sort: 'Sort by a column',
        dedupe: 'Keep only the first of equal rows',
        promote: 'Row 1 becomes the column names',
        demote: 'Column names go back into the data',
        skiptop: 'Delete title rows at the top',
        rowcalc: 'Total of several columns in each row',
        groupby: 'Summarize rows (sum, count…)',
        replace: 'Change one value to another',
        fill: 'Copy the value above into blanks',
        split: 'Cut a column by a symbol',
        combine: 'Join columns into one',
        text: 'Trim, clean, UPPER / lower…',
        changetype: 'Make a column number / text / date',
        extract: 'Take part of the text',
        math: 'Round, multiply, divide…',
        removecols: 'Delete the ticked columns',
        removeblank: 'Delete empty rows',
        keeprows: 'First / last N rows, or a range',
        transpose: 'Rows become columns',
        index: 'Add 1, 2, 3… numbering',
        numformat: 'Number, currency, date, %… (like Format Cells)'
    }
    const MENU_GROUPS = [
        ['Combine tables', ['append', 'merge']],
        ['Table shape', ['groupby', 'pivot', 'unpivot', 'transpose', 'promote', 'demote']],
        ['Rows', ['filter', 'sort', 'dedupe', 'removeblank', 'keeprows', 'skiptop', 'fill']],
        ['Columns', ['select', 'removecols', 'rename', 'split', 'combine', 'custom', 'rowcalc', 'index']],
        ['Change values', ['replace', 'text', 'changetype', 'numformat', 'extract', 'math']]
    ]

    // ---------- tiny DOM helpers ----------

    function h(tag, attrs) {
        const e = document.createElement(tag)
        if (attrs) {
            Object.keys(attrs).forEach(k => {
                const v = attrs[k]
                if (v === undefined || v === null) return
                if (k === 'class') e.className = v
                else if (k === 'text') e.textContent = v
                else if (k.slice(0, 2) === 'on') e.addEventListener(k.slice(2), v)
                else if (k === 'value') e.value = v
                else if (k === 'checked' || k === 'disabled') e[k] = !!v
                else e.setAttribute(k, v)
            })
        }
        for (let i = 2; i < arguments.length; i++) add(e, arguments[i])
        return e
    }
    function add(parent, c) {
        if (c === null || c === undefined || c === false) return
        if (Array.isArray(c)) { c.forEach(x => add(parent, x)); return }
        parent.appendChild(typeof c === 'string' ? document.createTextNode(c) : c)
    }
    function frow(label, ...content) {
        return h('div', { class: 'frow' }, h('div', { class: 'k', text: label }), content)
    }
    function frowTop(label, ...content) {
        return h('div', { class: 'frow top' }, h('div', { class: 'k', text: label }), content)
    }

    // <select> from [[value, label], ...]. Keeps an unknown current value visible.
    function selectEl(options, value, onChange, placeholder) {
        const s = h('select')
        if (placeholder !== undefined) s.appendChild(h('option', { value: '', text: placeholder }))
        let found = false
        options.forEach(o => {
            const v = Array.isArray(o) ? o[0] : o, l = Array.isArray(o) ? o[1] : o
            if (String(v) === String(value)) found = true
            s.appendChild(h('option', { value: v, text: l }))
        })
        if (!found && value) s.appendChild(h('option', { value: value, text: value + ' (missing)' }))
        s.value = value === undefined || value === null ? '' : value
        s.addEventListener('change', () => onChange(s.value))
        return s
    }

    function textEl(value, onInput, attrs) {
        const i = h('input', Object.assign({ type: 'text', value: value === undefined || value === null ? '' : value, spellcheck: 'false' }, attrs || {}))
        i.addEventListener('input', () => onInput(i.value))
        return i
    }

    function checkEl(label, checked, onChange, title) {
        const c = h('input', { type: 'checkbox', checked: checked })
        c.addEventListener('change', () => onChange(c.checked))
        return h('label', { class: 'opt', title: title }, c, ' ' + label)
    }

    // ---------- status bar ----------

    function status(text, kind) {
        const s = document.getElementById('status')
        s.className = 'status' + (kind ? ' ' + kind : '')
        document.getElementById('statusText').textContent = text || '' // the key hints on the right stay
        // a toast too for results and failures; not for "Step 2: …" preview errors, which the steps list and the form already show
        if (text && (kind === 'ok' || kind === 'error') && !/^(Source|Step \d+): /.test(text)) PQ.shell.toast(text, kind)
    }

    // Save chip in the top bar: "● Not saved" / "✓ Saved 8:31 PM" (time of the last save in this window).
    function setSaveChip() {
        const c = document.getElementById('saveChip')
        if (!c) return
        const unsaved = S.dirty || !S.originalName // a new query is not in the workbook until the first save
        let text = '✓ Saved'
        if (unsaved) text = '● Not saved'
        else if (S.savedAt) {
            const hh = S.savedAt.getHours(), mm = S.savedAt.getMinutes()
            text += ' ' + (hh % 12 || 12) + ':' + (mm < 10 ? '0' : '') + mm + (hh < 12 ? ' AM' : ' PM')
        }
        if (c.textContent !== text) c.textContent = text
        c.className = 'chip-save' + (unsaved ? ' wait' : '')
    }

    // ---------- data the forms need ----------

    function wb() { return IO.workbook(S.wbName) }

    function inputTable() { // table that goes INTO the selected step
        if (!S.res) return null
        const i = S.sel - 1
        return S.res.snapshots[i] || null
    }

    function columnsBefore() {
        const t = inputTable()
        return t ? t.columns : []
    }

    function tryResolve(spec) {
        if (!spec || !S.res) return { table: null, error: null }
        try { return { table: S.res.ctx.resolveSource(spec), error: null } } catch (e) { return { table: null, error: e.message } }
    }

    function changed(full) {
        S.dirty = true
        S.pendingFull = S.pendingFull || !!full // a quick text edit must not cancel a pending redraw
        clearTimeout(S.timer)
        S.timer = setTimeout(() => {
            const redraw = S.pendingFull
            S.pendingFull = false
            recompute()
            if (redraw) renderForm()
        }, full ? 0 : 450)
        setSaveChip()
    }

    // ---------- source picker (used by Source, Append and Merge) ----------

    function sourcePicker(spec, onChange) {
        const w = h('span', { class: 'srcpick' })
        const types = [['range', 'Sheet / range'], ['table', 'Table'], ['name', 'Named range'], ['query', 'Another query']]
        w.appendChild(selectEl(types, spec.type, v => {
            Object.keys(spec).forEach(k => delete spec[k])
            spec.type = v
            if (v === 'range') { spec.sheet = IO.listSheets(wb())[0] || ''; spec.address = '' }
            else spec.name = ''
            onChange(true)
        }))
        const book = wb()
        if (spec.type === 'range') {
            w.appendChild(selectEl(IO.listSheets(book), spec.sheet, v => { spec.sheet = v; onChange(true) }, '(pick a sheet)'))
            w.appendChild(textEl(spec.address, v => { spec.address = v.trim(); onChange(false) },
                { placeholder: 'All data', title: 'Range like A1:F200. Leave empty to use all used cells of the sheet.' }))
            w.appendChild(h('button', {
                text: 'Use selection', title: 'Select cells on a sheet first, then click here',
                onclick: () => {
                    const sel = IO.selectionInfo()
                    if (!sel) { status('Select a range on a sheet first.', 'error'); return }
                    if (sel.workbook && sel.workbook !== S.wbName) { status('The selection is in another workbook (' + sel.workbook + ').', 'error'); return }
                    spec.sheet = sel.sheet
                    spec.address = sel.address
                    onChange(true)
                }
            }))
        } else if (spec.type === 'table') {
            w.appendChild(selectEl(IO.listTables(book).map(t => [t.name, t.name + ' (' + t.sheet + ')']), spec.name,
                v => { spec.name = v; onChange(true) }, '(pick a table)'))
        } else if (spec.type === 'name') {
            w.appendChild(selectEl(IO.listNames(book), spec.name, v => { spec.name = v; onChange(true) }, '(pick a name)'))
        } else if (spec.type === 'query') {
            // hide queries that use this one (that would make a loop)
            const me = String(S.query.name).toLowerCase(), orig = String(S.originalName).toLowerCase()
            const ok = S.queries.filter(q => !R.usesQuery(q, S.query.name) && !(orig && R.usesQuery(q, S.originalName)) &&
                String(q.name).toLowerCase() !== me).map(q => q.name)
            w.appendChild(selectEl(ok, spec.name, v => { spec.name = v; onChange(true) }, '(pick a query)'))
        }
        return w
    }

    // ---------- column check list (choose / dedupe / unpivot / group by / merge columns) ----------

    function checkList(allCols, chosen, onChange, opts) {
        opts = opts || {}
        const box = h('div', { class: 'checklist' })
        // order: chosen (in their order) first when ordering is allowed, then the rest
        let order = allCols.slice()
        if (opts.reorder) order = chosen.filter(c => allCols.indexOf(c) >= 0).concat(allCols.filter(c => chosen.indexOf(c) < 0))
        order.forEach(c => {
            const on = chosen.indexOf(c) >= 0
            const row = h('div', { class: 'ci' })
            const cb = h('input', { type: 'checkbox', checked: on })
            cb.addEventListener('change', () => {
                let next = chosen.filter(x => x !== c)
                if (cb.checked) {
                    // keep sheet order when not reordering
                    next.push(c)
                    if (!opts.reorder) next = allCols.filter(x => next.indexOf(x) >= 0)
                }
                onChange(next)
            })
            row.appendChild(cb)
            row.appendChild(h('span', { class: 'nm', text: c }))
            if (opts.reorder && on) {
                const i = chosen.indexOf(c)
                row.appendChild(h('button', { text: '↑', title: 'Move up', disabled: i === 0, onclick: () => { const n = chosen.slice(); n.splice(i, 1); n.splice(i - 1, 0, c); onChange(n) } }))
                row.appendChild(h('button', { text: '↓', title: 'Move down', disabled: i === chosen.length - 1, onclick: () => { const n = chosen.slice(); n.splice(i, 1); n.splice(i + 1, 0, c); onChange(n) } }))
            }
            box.appendChild(row)
        })
        if (!allCols.length) box.appendChild(h('div', { class: 'muted', text: 'No columns (fix the steps above first).' }))
        const tools = h('div', { class: 'row small' },
            h('button', { class: 'link', text: 'All', onclick: () => onChange(allCols.slice()) }),
            h('button', { class: 'link', text: 'None', onclick: () => onChange([]) }))
        return h('div', null, box, tools)
    }

    // ---------- forms ----------

    function renderForm() {
        const f = document.getElementById('form')
        f.innerHTML = ''
        if (S.sel === 0) { f.appendChild(formSource()); return }
        const step = S.query.steps[S.sel - 1]
        if (!step) { S.sel = 0; renderForm(); return }
        const title = h('h2', { text: (S.sel) + '. ' + E.STEP_LABELS[step.type] })
        f.appendChild(title)
        const fn = {
            append: formAppend, merge: formMerge, custom: formCustom, select: formSelect, rename: formRename,
            filter: formFilter, sort: formSort, dedupe: formDedupe, pivot: formPivot, unpivot: formUnpivot,
            promote: formPromote, demote: formDemote, skiptop: formSkipTop, rowcalc: formRowCalc,
            groupby: formGroupBy, replace: formReplace, fill: formFill, split: formSplit, combine: formCombine,
            text: formText, changetype: formChangeType, extract: formExtract, math: formMath,
            removecols: formRemoveCols, removeblank: formRemoveBlank, keeprows: formKeepRows,
            transpose: formTranspose, index: formIndex, numformat: formNumFormat
        }[step.type]
        if (fn) f.appendChild(fn(step))
        if (S.res && S.res.errorStep === S.sel - 1) f.appendChild(h('div', { class: 'msg error', text: S.res.error }))
        else if (S.res && S.res.errorStep !== null && S.res.errorStep < S.sel - 1) {
            f.appendChild(h('div', { class: 'msg warn', text: 'An earlier step has an error, so this step cannot run yet.' }))
        }
    }

    function formSource() {
        const q = S.query
        const wrap = h('div', null,
            h('h2', { text: 'Source' }),
            h('p', { class: 'intro', text: 'Where the data comes from. The first row must be the column headers.' }),
            frow('Get data from', sourcePicker(q.source, full => changed(full))),
            h('div', { class: 'help' }, 'Tip: “Another query” lets you build on the result of a saved query (for example a cleaned table you reuse).')
        )
        if (S.res && S.res.errorStep === -1) wrap.appendChild(h('div', { class: 'msg error', text: S.res.error }))
        return wrap
    }

    function formAppend(s) {
        const list = h('div', { class: 'box' })
        ;(s.sources || []).forEach((sp, i) => {
            list.appendChild(h('div', { class: 'frow' },
                h('span', { class: 'muted', text: (i + 1) + '.' }),
                sourcePicker(sp, full => changed(full)),
                h('button', { class: 'icon danger', text: '✕', title: 'Remove', onclick: () => { s.sources.splice(i, 1); changed(true) } })))
        })
        list.appendChild(h('button', {
            text: '+ Add a table', onclick: () => {
                s.sources.push({ type: 'range', sheet: IO.listSheets(wb())[0] || '', address: '' })
                changed(true)
            }
        }))
        const tagOn = !!s.sourceColumn
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds the rows of other tables under the current rows. Columns are matched by header name; a column that is missing in one table is left blank.' }),
            frowTop('Tables to add', list),
            frow('Source column',
                checkEl('Add a column showing which table each row came from', tagOn, v => { s.sourceColumn = v ? 'Source' : ''; changed(true) }),
                tagOn ? textEl(s.sourceColumn, v => { s.sourceColumn = v; changed(false) }, { placeholder: 'Column name' }) : null)
        )
    }

    function formMerge(s) {
        if (!s.source) s.source = { type: 'range', sheet: IO.listSheets(wb())[0] || '', address: '' }
        const leftCols = columnsBefore()
        const r = tryResolve(s.source)
        const rightCols = r.table ? r.table.columns : []
        const keys = h('table', { class: 'keys' })
        keys.appendChild(h('tr', null, h('td', { class: 'muted small', text: 'This table' }), h('td'), h('td', { class: 'muted small', text: 'Second table' })))
        const n = Math.max((s.leftKeys || []).length, (s.rightKeys || []).length, 1)
        for (let i = 0; i < n; i++) {
            keys.appendChild(h('tr', null,
                h('td', null, selectEl(leftCols, s.leftKeys[i] || '', v => {
                    s.leftKeys[i] = v
                    // helpful default: same name on the right
                    if (!s.rightKeys[i] && E.findColumn(rightCols, v) >= 0) s.rightKeys[i] = rightCols[E.findColumn(rightCols, v)]
                    changed(true)
                }, '(column)')),
                h('td', { text: '=' }),
                h('td', null, selectEl(rightCols, s.rightKeys[i] || '', v => { s.rightKeys[i] = v; changed(true) }, '(column)')),
                h('td', null, n > 1 ? h('button', { class: 'icon danger', text: '✕', onclick: () => { s.leftKeys.splice(i, 1); s.rightKeys.splice(i, 1); changed(true) } }) : null)))
        }
        const keyBox = h('div', null, keys, h('button', { class: 'link', text: '+ Add another key column', onclick: () => { s.leftKeys.push(''); s.rightKeys.push(''); changed(true) } }))

        let colsPart = null
        if (s.kind === 'leftanti') {
            colsPart = h('div', { class: 'help', text: 'Left anti keeps only rows of this table that have NO match, so no columns are added.' })
        } else if (r.table) {
            const nonKey = rightCols.filter(c => (s.rightKeys || []).indexOf(c) < 0)
            const chosen = Array.isArray(s.columns) ? s.columns : nonKey
            colsPart = checkList(rightCols, chosen, next => { s.columns = next; changed(true) })
        }
        return h('div', null,
            h('p', { class: 'intro', text: 'Joins another table to this one, matching rows by key columns (like VLOOKUP, but it can bring many columns and use several keys).' }),
            frow('Second table', sourcePicker(s.source, full => { s.columns = null; changed(full) })),
            r.error ? h('div', { class: 'msg error', text: r.error }) : null,
            frow('Join kind', selectEl(Object.keys(E.JOIN_KINDS).map(k => [k, E.JOIN_KINDS[k]]), s.kind, v => { s.kind = v; changed(true) })),
            frowTop('Match rows where', keyBox),
            frow('', checkEl('Ignore upper / lower case', !!s.ignoreCase, v => { s.ignoreCase = v; changed(true) })),
            frowTop('Columns to add', colsPart || h('span', { class: 'muted', text: 'Pick the second table first.' })),
            frow('Name prefix', textEl(s.prefix, v => { s.prefix = v; changed(false) }, { placeholder: 'optional, e.g. Prod.' }),
                h('span', { class: 'help', text: 'Added to the new column names. Without it, only names that clash get a prefix.' }))
        )
    }

    function formCustom(s) {
        const cols = columnsBefore()
        const ta = h('textarea', { id: 'fFormula', spellcheck: 'false' })
        ta.value = s.formula || '='
        const example = h('span', { class: 'example' })
        const live = h('div', { class: 'help' })
        function updateExample() {
            try {
                example.textContent = E.translateFormula(ta.value, cols, 1, 2)
                example.classList.remove('err')
            } catch (e) {
                example.textContent = e.message
                example.classList.add('err')
            }
        }
        ta.addEventListener('input', () => { s.formula = ta.value; updateExample(); changed(false) })
        const chips = h('div', { class: 'chips' })
        cols.forEach(c => chips.appendChild(h('span', {
            class: 'chip', text: c, title: 'Insert [' + c + ']',
            onclick: () => {
                const ins = '[' + c + ']'
                const a = ta.selectionStart === undefined ? ta.value.length : ta.selectionStart
                const b = ta.selectionEnd === undefined ? a : ta.selectionEnd
                ta.value = ta.value.slice(0, a) + ins + ta.value.slice(b)
                ta.focus()
                ta.selectionStart = ta.selectionEnd = a + ins.length
                s.formula = ta.value
                updateExample()
                changed(false)
            }
        })))
        updateExample()

        // is this a live formula on the sheet, or values?
        const idx = S.query.steps.indexOf(s)
        const after = S.query.steps.slice(idx + 1)
        live.textContent = liveText(s)

        const presets = PRESETS
        const fmtInput = textEl(s.format, v => { s.format = v; changed(false) }, { placeholder: 'General', style: 'width:120px' })
        const fmtSel = selectEl(presets, presets.some(p => p[0] === (s.format || '')) ? (s.format || '') : '', v => { s.format = v; fmtInput.value = v; changed(false) })
        return formCustomBody(s, cols, ta, example, chips, fmtSel, fmtInput, live)
    }

    const PRESETS = [['', 'General'], ['0', '0'], ['0.00', '0.00'], ['#,##0', '#,##0'], ['#,##0.00', '#,##0.00'], ['0%', '0%'], ['yyyy-mm-dd', 'yyyy-mm-dd'], ['dd/mm/yyyy', 'dd/mm/yyyy']]

    // Is a formula column live on the sheet, or written as values?
    function liveText(s) {
        const idx = S.query.steps.indexOf(s)
        const after = S.query.steps.slice(idx + 1)
        const isTail = after.every(x => E.isFormulaStep(x))
        return s.asValues ? 'This column is written as plain values.' :
            isTail ? 'This column will be a live formula on the output sheet.' :
                'Other steps come after this one, so this column is calculated and written as values. (Move it to the end to keep live formulas.)'
    }

    function formCustomBody(s, cols, ta, example, chips, fmtSel, fmtInput, live) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds a new column from a formula. Write it like a normal WPS formula and use [Column Name] for a value in the same row.' }),
            frow('New column name', textEl(s.name, v => { s.name = v; changed(false) }, { style: 'width:220px' })),
            frowTop('Formula', h('div', { class: 'formula-wrap' }, ta,
                h('div', { class: 'row small', style: 'margin-top:4px' }, h('span', { class: 'muted', text: 'Row 2 becomes:' }), example))),
            frowTop('Insert column', chips),
            frow('Number format', fmtSel, fmtInput),
            frow('', checkEl('Write values only (no formulas)', !!s.asValues, v => { s.asValues = v; changed(true) })),
            live,
            h('div', { class: 'help', style: 'margin-top:6px' }, 'Examples: ',
                h('code', { text: '=[Qty]*[Price]' }), ' · ', h('code', { text: '=IF([Qty]>10,"Big","Small")' }), ' · ',
                h('code', { text: '=[First]&" "&[Last]' }), ' · ', h('code', { text: '=VLOOKUP([ID],Prices!A:B,2,FALSE)' }), ' · ',
                h('code', { text: '=TEXT([Date],"yyyy-mm")' }))
        )
    }

    function formRowCalc(s) {
        const cols = columnsBefore()
        const example = h('span', { class: 'example' })
        const live = h('div', { class: 'help', text: liveText(s) })
        function updateExample() {
            try {
                const c = E.asCustom(s)
                example.textContent = E.translateFormula(c.formula, cols, 1, 2)
                example.classList.remove('err')
            } catch (e) { example.textContent = e.message; example.classList.add('err') }
        }
        updateExample()
        const fmtInput = textEl(s.format, v => { s.format = v; changed(false) }, { placeholder: 'General', style: 'width:120px' })
        const fmtSel = selectEl(PRESETS, PRESETS.some(p => p[0] === (s.format || '')) ? (s.format || '') : '', v => { s.format = v; fmtInput.value = v; changed(false) })
        // numbers first: columns that have at least one number in them
        const t = inputTable()
        const numeric = cols.filter((c, j) => t && t.rows.some(r => typeof r[j] === 'number'))
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds a column that totals the ticked columns in each row (blank cells count as nothing). Example: tick the PODIUM, FACILITIES, TOWER and Unallocated columns to get the total quantity per item.' }),
            frow('New column name', textEl(s.name, v => { s.name = v; changed(false) }, { style: 'width:220px' })),
            frow('Operation', selectEl(Object.keys(E.ROW_OP_LABELS).map(k => [k, E.ROW_OP_LABELS[k]]), s.op || 'sum', v => { s.op = v; changed(true) })),
            frowTop('Columns', h('div', null,
                checkList(cols, (s.columns || []).filter(c => cols.indexOf(c) >= 0), next => { s.columns = next; changed(true) }),
                numeric.length ? h('button', { class: 'link small', text: 'Tick all number columns', onclick: () => { s.columns = numeric.slice(); changed(true) } }) : null)),
            frow('Formula', h('span', { class: 'muted small', text: 'Row 2 becomes:' }), example),
            frow('Number format', fmtSel, fmtInput),
            frow('', checkEl('Write values only (no formulas)', !!s.asValues, v => { s.asValues = v; changed(true) })),
            live)
    }

    function formSelect(s) {
        const cols = columnsBefore()
        const chosen = Array.isArray(s.columns) ? s.columns : cols.slice()
        return h('div', null,
            h('p', { class: 'intro', text: 'Tick the columns to keep. Use the arrows to change their order.' }),
            checkList(cols, chosen, next => { s.columns = next; changed(true) }, { reorder: true }))
    }

    function formRename(s) {
        return h('div', null,
            frow('Column', selectEl(columnsBefore(), s.from, v => { s.from = v; if (!s.to) s.to = v; changed(true) }, '(pick a column)')),
            frow('New name', textEl(s.to, v => { s.to = v; changed(false) }, { style: 'width:220px' })))
    }

    function formFilter(s) {
        const noValue = s.op === 'blank' || s.op === 'notblank'
        return h('div', null,
            h('p', { class: 'intro', text: 'Keeps only the rows that match. Text matching ignores upper / lower case. For dates type yyyy-mm-dd.' }),
            frow('Column', selectEl(columnsBefore(), s.column, v => { s.column = v; changed(true) }, '(pick a column)')),
            frow('Condition', selectEl(Object.keys(E.FILTER_OPS).map(k => [k, E.FILTER_OPS[k]]), s.op, v => { s.op = v; changed(true) })),
            noValue ? null : frow('Value', textEl(s.value, v => { s.value = v; changed(false) }, { style: 'width:220px' })))
    }

    function formSort(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'For more than one sort level, add one Sort step per column: the LAST sort step is the main order.' }),
            frow('Column', selectEl(columnsBefore(), s.column, v => { s.column = v; changed(true) }, '(pick a column)')),
            frow('Order', selectEl([['asc', 'A to Z / smallest first'], ['desc', 'Z to A / largest first']], s.desc ? 'desc' : 'asc', v => { s.desc = v === 'desc'; changed(true) })))
    }

    function formDedupe(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Removes rows that repeat. Tick the columns to compare, or tick none to compare whole rows. The first row is kept.' }),
            checkList(columnsBefore(), s.columns || [], next => { s.columns = next; changed(true) }))
    }

    function formPivot(s) {
        const cols = columnsBefore()
        const others = cols.filter(c => c !== s.column && c !== s.values)
        const groupAll = !Array.isArray(s.groupBy)
        return h('div', null,
            h('p', { class: 'intro', text: 'Each different value in the pivot column becomes a new column. The cells are filled with a summary of the values column. Example: Month (Jan, Feb…) becomes columns, filled with Sum of Sales.' }),
            frow('Pivot column', selectEl(cols, s.column, v => { s.column = v; changed(true) }, '(values become headers)')),
            frow('Values column', selectEl(cols, s.values, v => { s.values = v; changed(true) }, '(numbers to summarize)')),
            frow('Summary', selectEl(Object.keys(E.AGGS).map(k => [k, E.AGGS[k]]), s.agg || 'sum', v => { s.agg = v; changed(true) })),
            frow('Row total', checkEl('Add a Total column (sum of the new columns in each row)', !!s.addTotal, v => { s.addTotal = v; changed(true) }),
                s.addTotal ? textEl(s.totalName || 'Total', v => { s.totalName = v; changed(false) }, { style: 'width:140px', title: 'Name of the total column' }) : null),
            frowTop('Group rows by', h('div', null,
                checkEl('All other columns (like Power Query)', groupAll, v => { s.groupBy = v ? null : others.slice(); changed(true) }),
                groupAll ? h('div', { class: 'help', text: others.length ? 'Grouped by: ' + others.join(', ') : 'No other columns: one row in total.' }) :
                    checkList(others, s.groupBy.filter(c => others.indexOf(c) >= 0), next => { s.groupBy = next; changed(true) }))))
    }

    function formPromote() {
        return h('p', { class: 'intro', text: 'The first row of the data becomes the column names (like "Use First Row as Headers" in Power Query). Tip: if your headers are lower down, add "Remove top rows" before this step.' })
    }

    function formDemote() {
        return h('p', { class: 'intro', text: 'The column names go back into the data as the first row, and the columns are renamed Column1, Column2, … (like "Use Headers as First Row").' })
    }

    function formSkipTop(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Deletes rows at the top of the table, for example title rows above the real headers.' }),
            frow('Rows to remove', textEl(s.count, v => { s.count = v; changed(false) }, { style: 'width:80px' })))
    }

    function formUnpivot(s) {
        const cols = columnsBefore()
        return h('div', null,
            h('p', { class: 'intro', text: 'Turns columns into rows. Each unpivoted cell becomes one row with the old column name (Attribute) and its value. Useful for month or year columns.' }),
            frow('Mode', selectEl([['other', 'Unpivot OTHER columns (tick the columns to keep)'], ['selected', 'Unpivot SELECTED columns (tick the columns to unpivot)']], s.mode, v => { s.mode = v; changed(true) })),
            frowTop(s.mode === 'other' ? 'Keep these columns' : 'Unpivot these', checkList(cols, s.columns || [], next => { s.columns = next; changed(true) })),
            frow('Attribute name', textEl(s.attrName, v => { s.attrName = v; changed(false) }, { placeholder: 'Attribute' })),
            frow('Value name', textEl(s.valueName, v => { s.valueName = v; changed(false) }, { placeholder: 'Value' })),
            frow('', checkEl('Skip blank cells', s.skipBlank !== false, v => { s.skipBlank = v; changed(true) })))
    }

    // ---------- transform step forms (v1.3.0) ----------

    function opts(o) { return Object.keys(o).map(k => [k, o[k]]) }

    function colsList(s, opt) {
        return checkList(columnsBefore(), s.columns || [], next => { s.columns = next; changed(true) }, opt)
    }

    // columns that have at least one number in them
    function numericCols() {
        const t = inputTable()
        if (!t) return []
        return t.columns.filter((c, j) => t.rows.some(r => typeof r[j] === 'number'))
    }

    // Delimiter / separator picker: a list of common ones plus a box to type any text.
    const TOK = { SP: ' ', NL: '\n', TAB: '\t' }
    const SPLIT_DELIMS = [[',', 'Comma ,'], [';', 'Semicolon ;'], ['-', 'Dash -'], ['/', 'Slash /'], ['SP', 'Space'], ['NL', 'Line break'], ['TAB', 'Tab']]
    const JOIN_SEPS = [['SP', 'Space'], [', ', 'Comma and space'], [',', 'Comma ,'], ['-', 'Dash -'], [' - ', 'Space dash space'], ['/', 'Slash /'], ['', 'Nothing'], ['NL', 'Line break']]

    function delimPicker(value, onChange, presets) {
        value = value === null || value === undefined ? '' : String(value)
        let tok = value
        Object.keys(TOK).forEach(k => { if (TOK[k] === value) tok = k })
        const known = presets.some(p => p[0] === tok)
        let sel = null
        const inp = textEl(known ? '' : value, v => { if (sel) sel.value = '__c'; onChange(v, false) },
            { style: 'width:90px', placeholder: 'or type it', title: 'Type any text as the delimiter' })
        sel = selectEl(presets.concat([['__c', 'Other (type it)']]), known ? tok : '__c', v => {
            if (v === '__c') { inp.focus(); return }
            inp.value = ''
            onChange(TOK[v] !== undefined ? TOK[v] : v, true)
        })
        return [sel, inp]
    }

    function formGroupBy(s) {
        const cols = columnsBefore()
        if (!Array.isArray(s.aggs)) s.aggs = []
        const tbl = h('table', { class: 'keys' })
        tbl.appendChild(h('tr', null, h('td', { class: 'muted small', text: 'Operation' }), h('td', { class: 'muted small', text: 'Of column' }),
            h('td', { class: 'muted small', text: 'New column name' }), h('td')))
        s.aggs.forEach((a, i) => {
            tbl.appendChild(h('tr', null,
                h('td', null, selectEl(opts(E.GROUP_OPS), a.op || 'sum', v => { a.op = v; changed(true) })),
                h('td', null, a.op === 'rows' ? h('span', { class: 'muted', text: '(counts rows)' }) :
                    selectEl(cols, a.column || '', v => { a.column = v; changed(true) }, '(column)')),
                h('td', null, textEl(a.name, v => { a.name = v; changed(false) }, { placeholder: E.groupAggName(a), style: 'width:170px' })),
                h('td', null, s.aggs.length > 1 ? h('button', { class: 'icon danger', text: '✕', title: 'Remove', onclick: () => { s.aggs.splice(i, 1); changed(true) } }) : null)))
        })
        return h('div', null,
            h('p', { class: 'intro', text: 'Makes one row for each group of rows that have the same values in the ticked columns, with the summaries you choose. Example: group by Area, Sum of Qty. Tick columns under "Also keep" you want to see too, like Description or Unit.' }),
            frowTop('Group by', h('div', null,
                checkList(cols, s.groupBy || [], next => { s.groupBy = next; changed(true) }),
                h('div', { class: 'help', text: 'Tick none to get one total row for the whole table.' }))),
            frowTop('New columns', h('div', null, tbl,
                h('button', { class: 'link', text: '+ Add another summary', onclick: () => { s.aggs.push({ name: '', op: 'sum', column: '' }); changed(true) } }))),
            frowTop('Also keep', h('div', null,
                checkList(cols.filter(c => (s.groupBy || []).indexOf(c) < 0), s.keep || [], next => { s.keep = next; changed(true) }),
                h('div', { class: 'help', text: 'These columns stay, with the value from the first row of each group (blank cells are skipped). They keep their place in the table; the summaries come at the end.' }))))
    }

    function formReplace(s) {
        const whole = s.match !== 'part'
        return h('div', null,
            h('p', { class: 'intro', text: 'Changes values in the ticked columns.' }),
            frow('Match', selectEl([['whole', 'The whole cell must match'], ['part', 'Replace text inside the cell']], whole ? 'whole' : 'part', v => { s.match = v; changed(true) })),
            frow('Find', textEl(s.find, v => { s.find = v; changed(false) }, { style: 'width:220px', placeholder: whole ? '(empty = blank cells)' : '' })),
            frow('Replace with', textEl(s.replace, v => { s.replace = v; changed(false) }, { style: 'width:220px', placeholder: '(empty = blank)' })),
            frow('', checkEl('Ignore upper / lower case', !!s.ignoreCase, v => { s.ignoreCase = v; changed(true) })),
            frowTop('Columns', colsList(s)),
            h('div', { class: 'help', text: whole ? 'Tip: leave Find empty to fill blank cells, for example with 0 or "Unallocated".' :
                'Every place the text appears is replaced. Example: find "-" and replace with "/".' }))
    }

    function formFill(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Fills empty cells with the value above (down) or below (up). Useful when a section name is written only once, or after merged cells.' }),
            frow('Direction', selectEl([['down', 'Down (copy the value above)'], ['up', 'Up (copy the value below)']], s.direction === 'up' ? 'up' : 'down', v => { s.direction = v; changed(true) })),
            frowTop('Columns', colsList(s)))
    }

    function formSplit(s) {
        const byChars = s.by === 'chars'
        const atOpts = byChars ?
            [['each', 'Every N characters'], ['first', 'First N characters, then the rest'], ['last', 'The rest, then the last N characters']] :
            [['each', 'At each delimiter'], ['first', 'At the first delimiter only (2 parts)'], ['last', 'At the last delimiter only (2 parts)']]
        return h('div', null,
            h('p', { class: 'intro', text: 'Cuts one column into several columns (or rows). Example: "A-01-X" split by "-" gives A | 01 | X.' }),
            frow('Column', selectEl(columnsBefore(), s.column, v => { s.column = v; changed(true) }, '(pick a column)')),
            frow('Split by', selectEl([['delimiter', 'A delimiter (symbol)'], ['chars', 'Number of characters']], byChars ? 'chars' : 'delimiter', v => { s.by = v; changed(true) })),
            byChars ? frow('Characters', textEl(s.chars, v => { s.chars = v; changed(false) }, { style: 'width:80px' })) :
                frow('Delimiter', delimPicker(s.delimiter, (v, full) => { s.delimiter = v; changed(full) }, SPLIT_DELIMS)),
            frow('Split', selectEl(atOpts, s.at || 'each', v => { s.at = v; changed(true) })),
            frow('Into', selectEl([['columns', 'New columns (Name.1, Name.2, …)'], ['rows', 'New rows (one row per part)']], s.into === 'rows' ? 'rows' : 'columns', v => { s.into = v; changed(true) })),
            frow('', checkEl('Remove spaces around each part', s.trim !== false, v => { s.trim = v; changed(true) })))
    }

    function formCombine(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Joins the ticked columns into one text column, in the order shown (use the arrows to change it). Example: Area + " - " + Code.' }),
            frowTop('Columns', colsList(s, { reorder: true })),
            frow('Separator', delimPicker(s.separator, (v, full) => { s.separator = v; changed(full) }, JOIN_SEPS)),
            frow('New column name', textEl(s.name, v => { s.name = v; changed(false) }, { style: 'width:220px' })),
            frow('', checkEl('Keep the original columns', !!s.keepOriginal, v => { s.keepOriginal = v; changed(true) })),
            frow('', checkEl('Skip blank cells (no double separators)', s.skipBlank !== false, v => { s.skipBlank = v; changed(true) })))
    }

    function formText(s) {
        const needsVal = s.op === 'prefix' || s.op === 'suffix'
        return h('div', null,
            h('p', { class: 'intro', text: 'Cleans or changes the text in the ticked columns. Numbers and dates are not changed (except when you add text).' }),
            frow('Operation', selectEl(opts(E.TEXT_OPS), s.op || 'trim', v => { s.op = v; changed(true) })),
            needsVal ? frow('Text to add', textEl(s.value, v => { s.value = v; changed(false) }, { style: 'width:220px' })) : null,
            frowTop('Columns', colsList(s)))
    }

    function formChangeType(s) {
        const bad = E.changeTypeFailures(inputTable(), s)
        return h('div', null,
            h('p', { class: 'intro', text: 'Changes the data type of the ticked columns. Use it for numbers stored as text (like "1,200" or "RM 50"), or dates typed as text.' }),
            frow('Change to', selectEl(opts(E.TYPES), s.to || 'number', v => { s.to = v; changed(true) })),
            s.to === 'date' ? frow('Dates are typed as', selectEl([['dmy', 'Day / month / year (31/12/2024)'], ['mdy', 'Month / day / year (12/31/2024)']],
                s.dateOrder === 'mdy' ? 'mdy' : 'dmy', v => { s.dateOrder = v; changed(true) })) : null,
            frow('Bad values', selectEl([['keep', 'Keep them as they are'], ['blank', 'Make the cell blank']], s.onError === 'blank' ? 'blank' : 'keep', v => { s.onError = v; changed(true) })),
            frowTop('Columns', colsList(s)),
            bad ? h('div', { class: 'msg warn', text: bad + ' cell(s) cannot be changed to ' + String(E.TYPES[s.to]).toLowerCase() + '.' }) : null)
    }

    function formExtract(s) {
        const op = s.op || 'first'
        const needCount = op === 'first' || op === 'last' || op === 'range'
        const needDelim = op === 'before' || op === 'after' || op === 'between'
        const isNew = s.newColumn !== false
        return h('div', null,
            h('p', { class: 'intro', text: 'Takes part of the text in a column. Example: the first 3 characters of a code, or the text before "-".' }),
            frow('Column', selectEl(columnsBefore(), s.column, v => { s.column = v; changed(true) }, '(pick a column)')),
            frow('Take', selectEl(opts(E.EXTRACT_OPS), op, v => { s.op = v; changed(true) })),
            op === 'range' ? frow('Start at character', textEl(s.start, v => { s.start = v; changed(false) }, { style: 'width:80px' })) : null,
            needCount ? frow('How many characters', textEl(s.count, v => { s.count = v; changed(false) }, { style: 'width:80px' })) : null,
            needDelim ? frow(op === 'between' ? 'Start delimiter' : 'Delimiter', textEl(s.delimiter, v => { s.delimiter = v; changed(false) }, { style: 'width:90px' })) : null,
            op === 'between' ? frow('End delimiter', textEl(s.delimiter2, v => { s.delimiter2 = v; changed(false) }, { style: 'width:90px' })) : null,
            needDelim ? frow('', checkEl(op === 'between' ? 'Start at the LAST start delimiter' : 'Use the LAST delimiter (not the first)', !!s.lastMatch, v => { s.lastMatch = v; changed(true) })) : null,
            frow('', checkEl('Add as a new column (untick to replace the column)', isNew, v => { s.newColumn = v; changed(true) })),
            isNew ? frow('New column name', textEl(s.name, v => { s.name = v; changed(false) }, { style: 'width:220px' })) : null)
    }

    function formMath(s) {
        const op = s.op || 'round'
        const isRound = op === 'round' || op === 'roundup' || op === 'rounddown'
        const numeric = numericCols()
        return h('div', null,
            h('p', { class: 'intro', text: 'Does math on every number in the ticked columns. Text and blank cells are left as they are. The result is a value, not a formula.' }),
            frow('Operation', selectEl(opts(E.MATH_OPS), op, v => { s.op = v; changed(true) })),
            op === 'abs' ? null : frow(isRound ? 'Decimal places' : 'Number', textEl(s.value, v => { s.value = v; changed(false) }, { style: 'width:100px' }),
                isRound ? h('span', { class: 'help', text: '0 = whole numbers, 2 = two decimals, -3 = to the nearest 1000' }) : null),
            frowTop('Columns', h('div', null, colsList(s),
                numeric.length ? h('button', { class: 'link small', text: 'Tick all number columns', onclick: () => { s.columns = numeric.slice(); changed(true) } }) : null)))
    }

    function formRemoveCols(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Deletes the ticked columns. Unlike "Choose columns", new columns that appear later in the source are kept.' }),
            colsList(s))
    }

    function formRemoveBlank(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Deletes empty rows. Tick none to remove rows where every cell is empty. Tick columns to remove rows where all the ticked columns are empty (for example: no Item and no Qty).' }),
            colsList(s))
    }

    function formKeepRows(s) {
        const mode = s.mode || 'top'
        return h('div', null,
            h('p', { class: 'intro', text: 'Keeps or removes rows by their position. Example: remove the last row when it is a total row.' }),
            frow('Option', selectEl(opts(E.KEEP_MODES), mode, v => { s.mode = v; changed(true) })),
            mode === 'range' ? frow('First row to keep', textEl(s.start, v => { s.start = v; changed(false) }, { style: 'width:80px' })) : null,
            frow('Number of rows', textEl(s.count, v => { s.count = v; changed(false) }, { style: 'width:80px' })))
    }

    function formTranspose(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Turns rows into columns, and columns into rows.' }),
            frow('', checkEl('Keep the names: the column names become the first column, and the first column becomes the column names', s.useNames !== false, v => { s.useNames = v; changed(true) })),
            h('div', { class: 'help', text: 'Untick to work like Power Query Transpose (the names are lost and the columns are called Column1, Column2, …). Number formats such as dates are not kept.' }))
    }

    // Format cells: like the Number tab of the WPS "Format Cells" window.
    const CURRENCY_SYMBOLS = [['RM', 'RM'], ['$', '$'], ['S$', 'S$'], ['US$', 'US$'], ['€', '€'], ['£', '£'], ['¥', '¥'], ['₹', '₹'], ['', '(none)']]
    const CUSTOM_PICKS = ['0', '0.00', '#,##0', '#,##0.00', '#,##0.00;[Red]-#,##0.00', '0%', '0.00%', '#,##0 "pcs"', '#,##0.00 "m²"', 'dd/mm/yyyy', 'd-mmm-yy', 'yyyy-mm', 'h:mm', '@']

    function formNumFormat(s) {
        const cat = s.category || 'general'
        const t = inputTable()
        // a sample value: the first filled cell of the first ticked column
        let sv = null
        if (t) {
            ;(s.columns || []).some(c => {
                const j = t.columns.indexOf(c)
                if (j < 0) return false
                const r = t.rows.filter(row => !E.isBlank(row[j]))[0]
                if (r) { sv = r[j]; return true }
                return false
            })
        }
        const sampleBox = h('div', { class: 'nf-sample' })
        const codeBox = h('code')
        const refresh = () => {
            sampleBox.innerHTML = ''
            codeBox.textContent = ''
            let code
            try { code = E.numFormatCode(s) } catch (e) { sampleBox.appendChild(h('span', { class: 'muted', text: e.message })); return }
            codeBox.textContent = code
            if (sv === null) { sampleBox.appendChild(h('span', { class: 'muted', text: (s.columns || []).length ? '(the ticked column is empty)' : 'Tick a column to see a sample' })); return }
            let v = sv
            try { v = E.applyStep({ columns: ['x'], formats: [t.formats[t.columns.indexOf(s.columns.filter(c => t.columns.indexOf(c) >= 0)[0])] || null], rows: [[sv]] }, Object.assign({}, s, { columns: ['x'] })).rows[0][0] } catch (e) { v = sv }
            let txt = E.formatSample(v, code)
            const red = / \(red\)$/.test(txt)
            if (red) txt = txt.slice(0, -6)
            sampleBox.appendChild(h('span', { class: red ? 'red' : '', text: txt }))
        }
        const live = fn => v => { fn(v); S.dirty = true; changed(false); refresh() }
        const decRow = () => frow('Decimal places', textEl(s.decimals === undefined ? 2 : s.decimals, live(v => { s.decimals = v }), { style: 'width:60px', type: 'number', min: '0', max: '15' }))
        const negRow = () => frow('Negative numbers', selectEl(opts(E.NEGATIVES), s.negative || 'minus', v => { s.negative = v; changed(true) }))
        const symRow = () => {
            const known = CURRENCY_SYMBOLS.some(o => o[0] === (s.symbol === undefined ? 'RM' : s.symbol))
            const other = textEl(known ? '' : s.symbol, live(v => { s.symbol = v }), { style: 'width:70px', placeholder: 'other' })
            return frow('Symbol', selectEl(CURRENCY_SYMBOLS, known ? (s.symbol === undefined ? 'RM' : s.symbol) : '', v => { s.symbol = v; changed(true) }), other)
        }
        let opt = []
        switch (cat) {
            case 'number': opt = [decRow(), frow('', checkEl('Use 1,000 separator (,)', s.thousands !== false, v => { s.thousands = v; changed(true) })), negRow()]; break
            case 'currency': opt = [decRow(), symRow(), negRow()]; break
            case 'accounting': opt = [decRow(), symRow()]; break
            case 'percent': case 'scientific': opt = [decRow()]; break
            case 'date':
                opt = [frow('Type', selectEl(E.DATE_FORMATS.map(f => [f, E.formatSample(45657.75, f) + '   (' + f + ')']), s.code || E.DATE_FORMATS[0], v => { s.code = v; changed(true) })),
                    frow('Text dates are typed as', selectEl([['dmy', 'Day / month / year (31/12/2024)'], ['mdy', 'Month / day / year (12/31/2024)']], s.dateOrder === 'mdy' ? 'mdy' : 'dmy', v => { s.dateOrder = v; changed(true) }))]
                break
            case 'time': opt = [frow('Type', selectEl(E.TIME_FORMATS.map(f => [f, E.formatSample(0.5625 + 15 / 86400, f) + '   (' + f + ')']), s.code || E.TIME_FORMATS[0], v => { s.code = v; changed(true) }))]; break
            case 'fraction': opt = [frow('Type', selectEl(opts(E.FRACTION_FORMATS), E.FRACTION_FORMATS[s.code] ? s.code : '# ?/?', v => { s.code = v; changed(true) }))]; break
            case 'special': opt = [frow('Number of digits', textEl(s.digits === undefined ? 5 : s.digits, live(v => { s.digits = v }), { style: 'width:60px', type: 'number', min: '1', max: '20' }))]; break
            case 'custom': {
                const box = textEl(s.custom, live(v => { s.custom = v }), { style: 'width:260px', placeholder: '#,##0.00' })
                opt = [frow('Format code', box),
                    frowTop('Common codes', h('div', { class: 'chips' }, CUSTOM_PICKS.map(c => h('span', { class: 'chip', text: c, onclick: () => { s.custom = c; changed(true) } }))))]
                break
            }
        }
        const cats = h('div', { class: 'nf-cats' }, Object.keys(E.NUM_CATS).map(k =>
            h('button', { class: 'nf-cat' + (k === cat ? ' on' : ''), 'data-cat': k, text: E.NUM_CATS[k], onclick: () => { s.category = k; if (k !== 'date' && k !== 'time') s.code = k === 'fraction' ? s.code : ''; if ((k === 'date' || k === 'time') && (k === 'date' ? E.DATE_FORMATS : E.TIME_FORMATS).indexOf(s.code) < 0) s.code = ''; changed(true) } })))
        refresh()
        return h('div', null,
            h('p', { class: 'intro', text: 'Sets how the numbers in the ticked columns look on the output sheet, like the Number tab of Format Cells in WPS. The values stay the same (except Text, which turns them into text).' }),
            frowTop('Columns', colsList(s)),
            h('div', { class: 'nf' }, cats,
                h('div', { class: 'nf-right' },
                    h('div', { class: 'nf-title', text: 'Sample' }), sampleBox,
                    h('div', { class: 'help', text: E.NUM_CAT_HELP[cat] }),
                    opt,
                    h('div', { class: 'help' }, 'Format code: ', codeBox))))
    }

    function formIndex(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds a column with numbers 1, 2, 3, … (row numbers).' }),
            frow('Column name', textEl(s.name, v => { s.name = v; changed(false) }, { style: 'width:220px' })),
            frow('Start at', textEl(s.start, v => { s.start = v; changed(false) }, { style: 'width:80px' })),
            frow('Step', textEl(s.step, v => { s.step = v; changed(false) }, { style: 'width:80px' })),
            frow('Position', selectEl([['first', 'First column'], ['last', 'Last column']], s.position === 'last' ? 'last' : 'first', v => { s.position = v; changed(true) })))
    }

    // ---------- steps list ----------

    function renderSteps() {
        const ol = document.getElementById('steps')
        ol.innerHTML = ''
        const res = S.res || {}
        const item = (i, label, sum, bad, skipped) => {
            const li = h('li', { class: (S.sel === i ? 'sel' : '') + (bad ? ' bad' : '') + (skipped ? ' skipped' : '') },
                h('span', { class: 'num', text: i === 0 ? '•' : String(i) }),
                h('div', { class: 'txt' }, h('div', { class: 'lbl', text: label }), h('div', { class: 'sum', text: sum, title: sum })))
            li.addEventListener('click', () => { S.sel = i; renderSteps(); renderForm(); renderPreview() })
            return li
        }
        ol.appendChild(item(0, 'Source', E.sourceLabel(S.query.source), res.errorStep === -1, false))
        S.query.steps.forEach((s, k) => {
            const li = item(k + 1, E.STEP_LABELS[s.type] || s.type, E.stepSummary(s), res.errorStep === k,
                res.errorStep !== null && res.errorStep !== undefined && res.errorStep < k)
            const tools = h('div', { class: 'tools' },
                h('button', { text: '↑', title: 'Move up', disabled: k === 0, onclick: ev => { ev.stopPropagation(); move(k, -1) } }),
                h('button', { text: '↓', title: 'Move down', disabled: k === S.query.steps.length - 1, onclick: ev => { ev.stopPropagation(); move(k, 1) } }),
                h('button', { text: '✕', title: 'Delete step', class: 'danger', onclick: ev => { ev.stopPropagation(); removeStep(k) } }))
            li.appendChild(tools)
            ol.appendChild(li)
        })
    }

    function move(k, d) {
        const st = S.query.steps
        const j = k + d
        if (j < 0 || j >= st.length) return
        const x = st.splice(k, 1)[0]
        st.splice(j, 0, x)
        S.sel = j + 1
        changed(true)
    }

    function removeStep(k) {
        S.query.steps.splice(k, 1)
        if (S.sel > k) S.sel = Math.max(0, S.sel - 1)
        changed(true)
    }

    function addStep(type) {
        const step = E.newStep(type)
        const cols = (S.res && S.res.snapshots[S.sel]) ? S.res.snapshots[S.sel].columns : []
        if (type === 'custom') step.name = E.uniqueName(cols, 'Custom')
        if (type === 'extract') step.name = E.uniqueName(cols, 'Extracted')
        if (type === 'index') step.name = E.uniqueName(cols, 'Index')
        if (type === 'combine') step.name = E.uniqueName(cols, 'Merged')
        if (type === 'append') step.sources.push({ type: 'range', sheet: '', address: '' })
        const at = S.sel // insert after the selected item
        S.query.steps.splice(at, 0, step)
        S.sel = at + 1
        document.getElementById('addMenu').classList.add('hidden')
        setForm(false)
        changed(true)
    }

    // Add-step menu: groups open and close (remembered), plus a search box.
    function buildAddMenu() {
        const m = document.getElementById('addMenu')
        m.innerHTML = ''
        const search = h('input', { type: 'text', class: 'msearch', placeholder: 'Search steps… (e.g. split, sum, date)', spellcheck: 'false' })
        m.appendChild(search)
        const groups = []
        MENU_GROUPS.forEach((g, gi) => {
            const head = h('button', { class: 'mg', 'data-group': String(gi), title: 'Click to open or close' },
                h('span', { class: 'arrow' }), g[0], h('span', { class: 'cnt', text: ' (' + g[1].length + ')' }))
            const items = g[1].map(t => h('button', { class: 'mi', onclick: () => addStep(t), 'data-type': t },
                E.STEP_LABELS[t], h('span', { class: 'd', text: STEP_HELP[t] })))
            const grp = { head: head, items: items, types: g[1] }
            head.onclick = ev => { ev.stopPropagation(); pref('menuOpen' + gi, !isOpen(gi)); show() }
            m.appendChild(head)
            items.forEach(b => m.appendChild(b))
            groups.push(grp)
        })
        function isOpen(gi) {
            let v = null
            try { v = window.localStorage.getItem('pq_menuOpen' + gi) } catch (e) { v = null }
            return v === '1' // all groups start closed
        }
        function show() {
            const q = search.value.trim().toLowerCase()
            groups.forEach((g, gi) => {
                let any = false
                g.items.forEach((b, k) => {
                    const t = g.types[k]
                    const hit = !q || (E.STEP_LABELS[t] + ' ' + STEP_HELP[t] + ' ' + t).toLowerCase().indexOf(q) >= 0
                    const vis = q ? hit : isOpen(gi)
                    b.classList.toggle('hidden', !vis)
                    if (hit) any = true
                })
                g.head.classList.toggle('open', q ? any : isOpen(gi))
                g.head.classList.toggle('hidden', !!q && !any)
            })
        }
        search.addEventListener('input', show)
        search.addEventListener('keydown', ev => {
            if (ev.key === 'Escape') { m.classList.add('hidden'); return }
            if (ev.key !== 'Enter') return
            const first = m.querySelector('button.mi:not(.hidden)')
            if (first) first.click()
        })
        show()
        document.getElementById('btnAdd').onclick = ev => {
            ev.stopPropagation()
            m.classList.toggle('hidden')
            if (!m.classList.contains('hidden')) { search.value = ''; show(); try { search.focus() } catch (e) { /* ignore */ } }
        }
        document.addEventListener('click', ev => { if (!m.contains(ev.target)) m.classList.add('hidden') })
    }

    // ---------- preview grid ----------

    const serialToDate = E.serialToISO
    const looksDate = E.looksDateFormat

    function renderPreview() {
        const body = document.getElementById('pvBody')
        const title = document.getElementById('pvTitle')
        const info = document.getElementById('pvInfo')
        body.innerHTML = ''
        title.textContent = S.sel === 0 ? 'Preview: Source' : 'Preview: after step ' + S.sel
        info.textContent = ''
        if (!S.res) return
        const t = S.res.snapshots[S.sel]
        if (!t) {
            body.appendChild(h('div', { class: 'pv-empty', text: S.res.error ? 'Cannot show data: ' + S.res.error : 'No data' }))
            return
        }
        const prev = S.sel > 0 ? S.res.snapshots[S.sel - 1] : null
        const MAX = 200
        info.textContent = t.rows.length + ' rows × ' + t.columns.length + ' columns' + (t.rows.length > MAX ? ' (showing first ' + MAX + ')' : '')
        const table = h('table', { class: 'grid' })
        const hr = h('tr', null, h('th', { class: 'rn', text: '#' }))
        t.columns.forEach(c => hr.appendChild(h('th', { class: prev && prev.columns.indexOf(c) < 0 ? 'new' : '', text: c, title: c })))
        table.appendChild(h('thead', null, hr))
        const tb = h('tbody')
        t.rows.slice(0, MAX).forEach((r, i) => {
            const tr = h('tr', null, h('td', { class: 'rn', text: String(i + 1) }))
            r.forEach((v, j) => {
                let cls = '', txt
                if (E.isBlank(v)) { cls = 'null'; txt = 'null' }
                else if (typeof v === 'number') {
                    cls = 'n'
                    txt = looksDate(t.formats[j]) ? serialToDate(v) : String(Math.round(v * 1e10) / 1e10)
                    const f = t.formats[j]
                    if (f && !/^general$/i.test(f)) { // show it the way the number format will show it
                        try {
                            const ft = E.formatSample(v, f)
                            if (/ \(red\)$/.test(ft)) { cls += ' red'; txt = ft.slice(0, -6) } else txt = ft
                        } catch (e) { /* keep the plain value */ }
                    }
                }
                else if (typeof v === 'boolean') txt = v ? 'TRUE' : 'FALSE'
                else txt = String(v)
                tr.appendChild(h('td', { class: cls, text: txt, title: txt }))
            })
            tb.appendChild(tr)
        })
        table.appendChild(tb)
        if (!t.rows.length) body.appendChild(h('div', { class: 'pv-empty', text: 'The table has no rows at this step.' }))
        body.appendChild(table)
    }

    // ---------- run ----------

    function recompute() {
        status('Calculating…', 'busy')
        try {
            S.res = R.preview(wb(), S.query, S.queries)
            if (S.res.error) status((S.res.errorStep === -1 ? 'Source' : 'Step ' + (S.res.errorStep + 1)) + ': ' + S.res.error, 'error')
            else {
                const last = S.res.snapshots[S.res.snapshots.length - 1]
                status('OK · result has ' + last.rows.length + ' rows and ' + last.columns.length + ' columns' + (S.dirty ? ' · not saved yet' : ''))
            }
        } catch (e) {
            S.res = null
            status(e.message || String(e), 'error')
        }
        renderSteps()
        renderPreview()
    }

    // ---------- header (name) and the Load window ----------

    const LOAD_HELP = R.LOAD_HELP

    function outputLabel(q) {
        const mode = R.loadMode(q)
        if (mode === 'none') return R.LOAD_KINDS.none
        const sheet = (q.output && q.output.sheet) || q.name || '?'
        return R.LOAD_KINDS[mode] + ' → ' + sheet + '!' + ((q.output && q.output.cell) || 'A1')
    }

    function updateLoadSummary() {
        const b = document.getElementById('btnLoadTo')
        b.textContent = outputLabel(S.query) + '  ✎'
    }

    function readHeader() {
        S.query.name = document.getElementById('qName').value.trim()
        S.query.output = S.query.output || { sheet: '', cell: 'A1' }
    }

    // fill the Load window from the query
    function syncDialog() {
        const q = S.query
        const mode = R.loadMode(q)
        const sh = document.getElementById('outSheet'), cell = document.getElementById('outCell')
        sh.value = (q.output && q.output.sheet && q.output.sheet !== q.name) ? q.output.sheet : ''
        sh.placeholder = document.getElementById('qName').value.trim() || 'Sheet name'
        cell.value = (q.output && q.output.cell) || 'A1'
        const box = document.getElementById('ldKinds')
        box.innerHTML = ''
        Object.keys(R.LOAD_KINDS).forEach(k => {
            const r = h('input', { type: 'radio', name: 'ldKind', value: k, checked: k === mode })
            const lab = h('label', { class: 'kind' + (k === mode ? ' on' : ''), 'data-kind': k }, r,
                h('span', null, h('b', { text: R.LOAD_KINDS[k] }), h('span', { class: 'd', text: LOAD_HELP[k] })))
            r.addEventListener('change', markKind)
            box.appendChild(lab)
        })
        S.layoutDraft = JSON.parse(JSON.stringify(q.pivotLayout || defaultLayout()))
        S.styleDraft = fixStyle(JSON.parse(JSON.stringify(q.pivotStyle || defaultStyle())))
        S.styleName = ''
        S.layoutDraft.fields = S.layoutDraft.fields || {}
        markKind()
    }

    // ---------- PivotTable layout (in the Load window) ----------

    function defaultLayout() { return { form: 'keep', repeat: 'keep', subtotals: 'keep', grand: 'keep', blank: 'keep', fields: {} } }

    const KEEP = ['keep', '(as set in WPS)']
    const LAYOUT_OPTS = {
        form: [KEEP, ['compact', 'Compact form'], ['outline', 'Outline form'], ['tabular', 'Tabular form']],
        repeat: [KEEP, ['yes', 'Repeat all item labels'], ['no', 'Do not repeat item labels']],
        subtotals: [KEEP, ['off', 'No subtotals'], ['on', 'Show subtotals']],
        grand: [KEEP, ['both', 'On for rows and columns'], ['rows', 'On for rows only'], ['cols', 'On for columns only'], ['none', 'Off']],
        blank: [KEEP, ['yes', 'Blank line after each item'], ['no', 'No blank lines']]
    }
    const SAME = ['', '(same as whole table)']
    const FIELD_OPTS = {
        form: [SAME, ['compact', 'Compact: next field under it'], ['outline', 'Outline: own column, own row'], ['tabular', 'Tabular: own column']],
        repeat: [SAME, ['yes', 'Repeat'], ['no', 'Do not repeat']],
        subtotal: [SAME, ['off', 'Off'], ['on', 'On']]
    }
    // field names that are usually headings in a BQ: they go compact, above the items
    const HEADING_RE = /section|bq\s*desc|heading|trade|element|bill|^group/i

    function resultColumns() {
        if (!S.res || !S.res.snapshots) return []
        const t = S.res.snapshots[S.res.snapshots.length - 1]
        return t ? t.columns.slice() : []
    }

    function bqPreset() {
        const L = { form: 'tabular', repeat: 'yes', subtotals: 'off', grand: 'both', blank: 'keep', fields: {} }
        resultColumns().forEach(c => { if (HEADING_RE.test(String(c).replace(/\s+/g, ' '))) L.fields[c] = { form: 'compact', repeat: 'no' } })
        return L
    }

    function renderLayout() {
        const box = document.getElementById('ldPivot')
        box.innerHTML = ''
        const L = S.layoutDraft || (S.layoutDraft = defaultLayout())
        L.fields = L.fields || {}
        const sel = (o, v, fn) => selectEl(o, v === undefined || v === null ? o[0][0] : v, fn)
        box.appendChild(h('div', { class: 'ld-head' }, h('b', { text: 'PivotTable layout' }),
            h('span', { class: 'grow' }),
            h('button', { class: 'link small', id: 'ldPreset', text: 'Use "BQ report" layout', title: 'Section / BQ Description as headings above the items (compact), the other fields in tabular columns, no subtotals', onclick: () => { S.layoutDraft = bqPreset(); renderLayout() } }),
            h('button', { class: 'link small', text: 'Reset', title: 'Leave the layout as you set it in WPS', onclick: () => { S.layoutDraft = defaultLayout(); renderLayout() } })))
        const whole = h('div', { class: 'ld-whole' },
            frow('Report layout', sel(LAYOUT_OPTS.form, L.form, v => { L.form = v })),
            frow('Item labels', sel(LAYOUT_OPTS.repeat, L.repeat, v => { L.repeat = v })),
            frow('Subtotals', sel(LAYOUT_OPTS.subtotals, L.subtotals, v => { L.subtotals = v })),
            frow('Grand totals', sel(LAYOUT_OPTS.grand, L.grand, v => { L.grand = v })),
            frow('Blank rows', sel(LAYOUT_OPTS.blank, L.blank, v => { L.blank = v })))
        box.appendChild(whole)
        const cols = resultColumns()
        const tbl = h('table', { class: 'ld-fields' })
        tbl.appendChild(h('tr', null, h('th', { text: 'Field (when it is in Rows)' }), h('th', { text: 'Layout' }), h('th', { text: 'Item labels' }), h('th', { text: 'Subtotal' })))
        cols.forEach(c => {
            const f = L.fields[c] || {}
            const upd = (k, v) => {
                const cur = L.fields[c] || {}
                if (v) cur[k] = v; else delete cur[k]
                if (Object.keys(cur).length) L.fields[c] = cur; else delete L.fields[c]
                tr.classList.toggle('set', !!L.fields[c])
            }
            const tr = h('tr', { class: L.fields[c] ? 'set' : '', 'data-field': c },
                h('td', { class: 'fname', text: String(c).replace(/\s+/g, ' '), title: c }),
                h('td', null, sel(FIELD_OPTS.form, f.form || '', v => upd('form', v))),
                h('td', null, sel(FIELD_OPTS.repeat, f.repeat || '', v => upd('repeat', v))),
                h('td', null, sel(FIELD_OPTS.subtotal, f.subtotal || '', v => upd('subtotal', v))))
            tbl.appendChild(tr)
        })
        box.appendChild(h('div', { class: 'ld-fwrap' }, tbl))
        box.appendChild(h('div', { class: 'help', text: 'Drag the fields into Rows / Columns / Values in the WPS PivotTable panel as usual. These settings are applied on every Load and Refresh (and right after you drag a field, where WPS allows). "(as set in WPS)" leaves that setting alone.' }))
        box.appendChild(h('div', { id: 'ldStyle', class: 'ld-style' }))
        renderStyle()
    }

    // ---------- PivotTable style (in the Load window) ----------

    function defaultStyle() {
        return { base: 'keep', font: '', size: '', border: 'keep', wrap: 'keep', widths: 'keep', labelWidth: '',
            header: {}, levels: [{}, {}, {}], items: {}, band: {}, subtotal: {}, grand: {}, values: {} }
    }
    const STYLE_PRESETS = {
        'BQ report': { base: 'none', font: '', size: '', border: 'thin', wrap: 'yes', widths: 'keep', labelWidth: '50',
            header: { fill: '#D9E1F2', bold: true }, levels: [{ bold: true, underline: true }, { underline: true }, {}],
            items: {}, band: {}, subtotal: { bold: true }, grand: { fill: '#D9E1F2', bold: true }, values: { zeroDash: true } },
        'Clean grey': { base: 'none', font: '', size: '', border: 'thin', wrap: 'keep', widths: 'auto', labelWidth: '',
            header: { fill: '#404040', color: '#FFFFFF', bold: true }, levels: [{ fill: '#E7E6E6', bold: true }, { bold: true }, {}],
            items: {}, band: { fill: '#F7F7F7' }, subtotal: { fill: '#E7E6E6', bold: true }, grand: { fill: '#404040', color: '#FFFFFF', bold: true }, values: {} },
        'Plain black & white': { base: 'none', font: '', size: '', border: 'thin', wrap: 'keep', widths: 'keep', labelWidth: '',
            header: { bold: true }, levels: [{ bold: true }, {}, {}], items: {}, band: {}, subtotal: { bold: true }, grand: { bold: true }, values: {} }
    }
    const STYLE_KEY = 'pq_pivotStyles'
    function savedStyles() {
        try { return JSON.parse(window.localStorage.getItem(STYLE_KEY) || '{}') || {} } catch (e) { return {} }
    }
    function storeStyles(o) {
        try { window.localStorage.setItem(STYLE_KEY, JSON.stringify(o)); return true } catch (e) { return false }
    }
    const clone = o => JSON.parse(JSON.stringify(o))

    function fixStyle(st) {
        const d = defaultStyle()
        Object.keys(d).forEach(k => { if (st[k] === undefined) st[k] = d[k] })
        while (st.levels.length < 3) st.levels.push({})
        return st
    }

    // one colour: a tick to use it + the colour box
    function colorPick(part, key, onChange) {
        const on = !!part[key]
        const box = h('input', { type: 'color', value: part[key] || (key === 'fill' ? '#ffffff' : '#000000'), disabled: !on })
        const cb = h('input', { type: 'checkbox', checked: on, title: 'Use a colour' })
        cb.addEventListener('change', () => { if (cb.checked) part[key] = box.value; else delete part[key]; box.disabled = !cb.checked; onChange() })
        box.addEventListener('input', () => { part[key] = box.value; onChange() })
        return h('span', { class: 'cpick' }, cb, box)
    }
    function flag(part, key, label, onChange) {
        const cb = h('input', { type: 'checkbox', checked: !!part[key] })
        cb.addEventListener('change', () => { if (cb.checked) part[key] = true; else delete part[key]; onChange() })
        return h('label', { class: 'opt', title: label }, cb, label)
    }

    function partCss(p) {
        if (!p) return ''
        let css = ''
        if (p.fill) css += 'background:' + p.fill + ';'
        if (p.color) css += 'color:' + p.color + ';'
        if (p.bold) css += 'font-weight:700;'
        if (p.italic) css += 'font-style:italic;'
        if (p.underline) css += 'text-decoration:underline;'
        return css
    }

    // a small made-up PivotTable that shows the style
    function stylePreview(st) {
        const plain = st.base === 'none'
        const border = st.border === 'thin' ? '1px solid #999' : (st.border === 'none' ? '0' : (plain ? '0' : '1px solid #dde3ea'))
        const td = (txt, css, num) => h('td', { text: txt, style: 'border:' + border + ';padding:2px 6px;' + (num ? 'text-align:right;' : '') + (css || '') })
        const lv = st.levels || []
        const valCss = st.values ? partCss({ color: st.values.color, bold: st.values.bold, fill: st.values.fill }) : ''
        const dash = v => (v === 0 && st.values && st.values.zeroDash ? '-' : v.toLocaleString('en-US'))
        const rows = []
        const item = (k, a, b, c) => {
            const band = k % 2 === 1 && st.band && st.band.fill ? Object.assign({}, st.items, st.band) : st.items
            const rc = partCss(band)
            rows.push(h('tr', null, td(a, rc + partCss(lv[2] || lv[1])), td(b, rc + partCss(lv[2] || {})), td(dash(c), rc + valCss, true)))
        }
        rows.push(h('tr', null, td('Section / Item', partCss(st.header)), td('Unit', partCss(st.header)), td('Sum of Qty', partCss(st.header), true)))
        rows.push(h('tr', null, td('B) EXTERNAL WALLS', partCss(lv[0])), td('', ''), td('', '')))
        rows.push(h('tr', null, td('Bomba approved bricks…', partCss(lv[1])), td('', ''), td('', '')))
        item(0, '230mm thick', 'M2', 269); item(1, '110mm thick', 'M2', 0); item(2, '115mm thick', 'M2', 1208)
        rows.push(h('tr', null, td('B) EXTERNAL WALLS Total', partCss(st.subtotal)), td('', partCss(st.subtotal)), td(dash(1477), partCss(st.subtotal), true)))
        rows.push(h('tr', null, td('Grand Total', partCss(st.grand)), td('', partCss(st.grand)), td(dash(1477), partCss(st.grand), true)))
        const t = h('table', { class: 'st-sample', style: (st.font ? 'font-family:' + st.font + ';' : '') + (parseFloat(st.size) > 0 ? 'font-size:' + Math.min(16, parseFloat(st.size) + 2) + 'px;' : '') + (plain ? '' : 'background:#f4f8fd;') })
        rows.forEach(r => t.appendChild(r))
        return t
    }

    function renderStyle() {
        const box = document.getElementById('ldStyle')
        if (!box) return
        box.innerHTML = ''
        const st = S.styleDraft
        const redraw = () => renderStyle()
        const soft = () => { const pv = box.querySelector('.st-sample'); if (pv) pv.parentNode.replaceChild(stylePreview(st), pv) }
        // saved styles
        const mine = savedStyles()
        const opts2 = [['', '(choose a style)']].concat(Object.keys(STYLE_PRESETS).map(k => ['p:' + k, k + ' (ready-made)']))
            .concat(Object.keys(mine).sort().map(k => ['m:' + k, k]))
        const pickSel = selectEl(opts2, '', v => {
            if (!v) return
            S.styleDraft = fixStyle(clone(v.slice(0, 2) === 'p:' ? STYLE_PRESETS[v.slice(2)] : mine[v.slice(2)]))
            S.styleName = v.slice(0, 2) === 'm:' ? v.slice(2) : ''
            renderStyle()
        })
        pickSel.id = 'stPick'
        const nameBox = textEl(S.styleName || '', v => { S.styleName = v }, { placeholder: 'style name', style: 'width:120px', id: 'stName' })
        const saveBtn = h('button', { class: 'small', id: 'stSave', text: 'Save style', title: 'Keep this style on this computer, to use it again in other queries', onclick: () => {
            const nm = String(S.styleName || '').trim()
            if (!nm) { status('Type a name for the style first.', 'error'); return }
            const all = savedStyles(); all[nm] = clone(st)
            if (storeStyles(all)) status('Saved PivotTable style "' + nm + '".', 'ok'); else status('Could not save the style on this computer.', 'error')
            renderStyle()
        } })
        const delBtn = mine[S.styleName] ? h('button', { class: 'small danger', text: 'Delete', onclick: () => {
            const all = savedStyles(); delete all[S.styleName]; storeStyles(all); S.styleName = ''; renderStyle()
        } }) : null
        box.appendChild(h('div', { class: 'ld-head' }, h('b', { text: 'PivotTable style' }), h('span', { class: 'grow' }), pickSel, nameBox, saveBtn, delBtn,
            h('button', { class: 'link small', text: 'Reset', title: 'Leave the look as WPS makes it', onclick: () => { S.styleDraft = defaultStyle(); S.styleName = ''; renderStyle() } })))
        // whole table
        const sel = (o, v, fn) => selectEl(o, v, x => { fn(x); redraw() })
        box.appendChild(h('div', { class: 'ld-whole' },
            frow('Start from', sel([['keep', 'The WPS PivotTable style'], ['none', 'Plain (no WPS style)']], st.base || 'keep', v => { st.base = v })),
            frow('Borders', sel([['keep', '(as set in WPS)'], ['thin', 'All thin lines'], ['outside', 'Outside only'], ['none', 'No lines']], st.border || 'keep', v => { st.border = v })),
            frow('Font', textEl(st.font, v => { st.font = v; soft() }, { placeholder: '(as in WPS)', style: 'width:110px' }),
                textEl(st.size, v => { st.size = v; soft() }, { placeholder: 'size', style: 'width:50px', type: 'number', min: '6', max: '40' })),
            frow('Wrap text', sel([['keep', '(as set in WPS)'], ['yes', 'Wrap long text'], ['no', 'One line']], st.wrap || 'keep', v => { st.wrap = v })),
            frow('Column width', sel([['keep', '(as set in WPS)'], ['auto', 'Fit to the text']], st.widths || 'keep', v => { st.widths = v })),
            frow('Label column', textEl(st.labelWidth, v => { st.labelWidth = v }, { placeholder: 'width', style: 'width:60px', type: 'number', min: '0', max: '255' }), h('span', { class: 'muted small', text: 'characters' }))))
        // parts
        const tbl = h('table', { class: 'ld-fields st-parts' })
        tbl.appendChild(h('tr', null, h('th', { text: 'Part' }), h('th', { text: 'Fill' }), h('th', { text: 'Font colour' }), h('th', { text: 'Bold / Italic / Underline' }), h('th', { text: '' })))
        const LV = ['1st row field (e.g. Section)', '2nd row field (e.g. BQ Description)', '3rd and next row fields']
        const parts = [['header', 'Header row', st.header]].concat(LV.map((l, i) => ['level' + i, l, st.levels[i]]))
            .concat([['items', 'Item rows', st.items], ['band', 'Every 2nd item row (band)', st.band], ['subtotal', 'Subtotal rows', st.subtotal], ['grand', 'Grand total row', st.grand], ['values', 'Value cells (numbers)', st.values]])
        parts.forEach(pp => {
            const p = pp[2]
            const extra = pp[0] === 'values' ? flag(p, 'zeroDash', 'Zero as "-"', soft) : null
            tbl.appendChild(h('tr', { 'data-part': pp[0] }, h('td', { class: 'fname', text: pp[1] }),
                h('td', null, colorPick(p, 'fill', soft)),
                h('td', null, pp[0] === 'band' ? null : colorPick(p, 'color', soft)),
                h('td', null, pp[0] === 'band' ? h('span', { class: 'muted small', text: '(fill only)' }) : [flag(p, 'bold', 'B', soft), flag(p, 'italic', 'I', soft), flag(p, 'underline', 'U', soft)]),
                h('td', null, extra)))
        })
        box.appendChild(h('div', { class: 'st-grid' }, h('div', { class: 'ld-fwrap' }, tbl), h('div', { class: 'st-pv' }, h('div', { class: 'muted small', text: 'Sample' }), stylePreview(st))))
        box.appendChild(h('div', { class: 'help', text: 'Applied after every Load and Refresh (and after you drag a field, where WPS allows). Untick a box to leave that part as WPS makes it. Saved styles stay on this computer.' }))
    }

    function chosenKind() {
        const r = document.querySelector('#ldKinds input:checked')
        return r ? r.value : 'table'
    }

    function markKind() {
        const k = chosenKind()
        Array.prototype.forEach.call(document.querySelectorAll('#ldKinds .kind'), l => l.classList.toggle('on', l.getAttribute('data-kind') === k))
        document.getElementById('ldWhere').classList.toggle('off', k === 'none')
        document.getElementById('ldGo').textContent = k === 'none' ? 'Save (connection only)' : 'Load'
        const pv = document.getElementById('ldPivot')
        pv.classList.toggle('hidden', k !== 'pivot')
        document.querySelector('#loadDlg .dlg').classList.toggle('wide', k === 'pivot')
        if (k === 'pivot' && !pv.childNodes.length) renderLayout()
    }

    // take the choices from the Load window into the query
    function readDialog() {
        const q = S.query
        const k = chosenKind()
        q.loadAs = k
        q.loadToSheet = k !== 'none'
        q.output = q.output || {}
        q.output.sheet = document.getElementById('outSheet').value.trim()
        q.output.cell = (document.getElementById('outCell').value.trim() || 'A1').toUpperCase()
        if (k === 'pivot' && S.layoutDraft) {
            const L = S.layoutDraft
            const any = Object.keys(L.fields || {}).length || ['form', 'repeat', 'subtotals', 'grand', 'blank'].some(x => L[x] && L[x] !== 'keep')
            if (any) q.pivotLayout = L; else delete q.pivotLayout
        }
        if (k === 'pivot' && S.styleDraft) {
            if (IO.hasPivotStyle(S.styleDraft)) q.pivotStyle = S.styleDraft; else delete q.pivotStyle
        }
        S.dirty = true
        updateLoadSummary()
    }

    function openLoadDialog() {
        document.getElementById('ldPivot').innerHTML = ''
        syncDialog()
        document.getElementById('loadDlg').classList.remove('hidden')
        try { document.getElementById('ldGo').focus() } catch (e) { /* ignore */ }
    }

    function closeLoadDialog() { document.getElementById('loadDlg').classList.add('hidden') }

    function bindHeader() {
        const q = S.query
        const nm = document.getElementById('qName')
        nm.value = q.name
        nm.addEventListener('input', () => { S.dirty = true; S.query.name = nm.value.trim(); updateLoadSummary() })
        updateLoadSummary()
    }

    function save() {
        readHeader()
        const q = JSON.parse(JSON.stringify(S.query))
        if (!q.output.sheet) q.output.sheet = q.name
        const saved = R.saveQuery(S.wbName, q, S.originalName)
        S.originalName = saved.name
        S.query.output = saved.output
        S.queries = R.listQueries(S.wbName).filter(x => x.name !== saved.name)
        S.dirty = false
        S.savedAt = new Date()
        setSaveChip()
        R.notifyChanged()
        return saved
    }

    function closeWindow() {
        try { window.close() } catch (e) { /* ignore */ }
    }

    function doLoad() {
        status('Loading…', 'busy')
        setTimeout(() => {
            try {
                const q = save()
                const done = R.refresh(S.wbName, q.name)
                R.notifyChanged()
                if (done.lastOutput) IO.activateSheet(wb(), done.lastOutput.sheet)
                const mode = R.loadMode(done)
                status(mode === 'none' ? 'Saved "' + q.name + '" as connection only (' + done.rowCount + ' rows).' :
                    'Loaded "' + q.name + '" as ' + R.LOAD_KINDS[mode] + ': ' + done.rowCount + ' rows to ' + done.lastOutput.sheet + '!' + done.lastOutput.address, 'ok')
                window.__pqLoaded = true
                setTimeout(closeWindow, 600)
            } catch (e) { status(e.message, 'error') }
        }, 20)
    }

    // "Minimise": keep the unsaved query and close the window. The Queries panel offers "Continue editing".
    function minimise() {
        readHeader()
        const draft = { workbook: S.wbName, originalName: S.originalName, query: S.query, sel: S.sel, dirty: S.dirty, at: new Date().toISOString() }
        try { app().PluginStorage.setItem('pq_draft', JSON.stringify(draft)) } catch (e) { status('Could not keep your changes: ' + e.message, 'error'); return }
        R.notifyChanged()
        window.__pqMinimised = true
        closeWindow()
    }

    function bindButtons() {
        document.getElementById('btnSave').onclick = () => {
            try { const q = save(); status('Saved "' + q.name + '". Click Load… to write the result to the workbook.', 'ok') } catch (e) { status(e.message, 'error') }
        }
        document.getElementById('btnLoad').onclick = openLoadDialog
        document.getElementById('btnLoadTo').onclick = openLoadDialog
        document.getElementById('ldCancel').onclick = closeLoadDialog
        document.getElementById('ldGo').onclick = () => { readDialog(); closeLoadDialog(); doLoad() }
        document.getElementById('loadDlg').addEventListener('keydown', ev => { if (ev.key === 'Escape') closeLoadDialog() })
        document.getElementById('btnMin').onclick = minimise
        // Close with unsaved changes: no question box. The first click warns, a second click within 4 s closes.
        let closeAsked = 0
        document.getElementById('btnCancel').onclick = () => {
            if (S.dirty && Date.now() - closeAsked > 4000) {
                closeAsked = Date.now()
                PQ.shell.toast('Unsaved changes. Click Close again to discard, or Minimise to keep them.', 'warn', 'Close', closeWindow, 4000)
                return
            }
            closeWindow()
        }
        PQ.shell.moreMenu(document.getElementById('btnMore'), document.getElementById('moreMenu'))
        document.getElementById('btnTheme').onclick = () => PQ.shell.cycleTheme()
    }

    // ---------- collapsible panes ----------

    function pref(key, val, asNumber) { // remembered per computer; never required. pref(key, undefined, true) reads a number
        try {
            if (val === undefined && asNumber) return parseInt(window.localStorage.getItem('pq_' + key) || '0', 10) || 0
            if (val === undefined) return window.localStorage.getItem('pq_' + key) === '1'
            if (val === null) window.localStorage.removeItem('pq_' + key)
            else window.localStorage.setItem('pq_' + key, typeof val === 'number' ? String(val) : (val ? '1' : '0'))
        } catch (e) { /* storage blocked */ }
        return asNumber ? 0 : false
    }

    function setSide(collapsed) {
        document.querySelector('.app').classList.toggle('side-collapsed', collapsed)
        pref('sideCollapsed', collapsed)
    }

    function setForm(collapsed) {
        document.querySelector('.app').classList.toggle('form-collapsed', collapsed)
        document.getElementById('btnForm').textContent = collapsed ? '‹ Show settings' : 'Hide settings ›'
        pref('formCollapsed', collapsed)
    }

    // Drag bar between the preview and the step settings (right panel). The width is remembered.
    // (setFormHeight keeps its old name; it now sets the WIDTH of the panel. 0 = normal width.)
    const FORM_MIN = 240, PREVIEW_MIN = 280, FORM_WIDE = 520
    function setFormHeight(w) {
        const form = document.getElementById('form')
        if (!w) {
            form.classList.remove('sized'); form.style.width = ''; form.style.flexBasis = ''
        } else {
            const work = document.querySelector('.work')
            const max = Math.max(FORM_MIN, work.clientWidth - PREVIEW_MIN - 8)
            w = Math.round(Math.min(Math.max(w, FORM_MIN), max))
            form.classList.add('sized')
            form.style.width = w + 'px'; form.style.flexBasis = w + 'px'
        }
        form.classList.toggle('wide', form.offsetWidth >= FORM_WIDE) // wide: labels beside the fields
        return w
    }

    function bindSplitter() {
        const sp = document.getElementById('splitter'), form = document.getElementById('form'), appEl = document.querySelector('.app')
        let startX = 0, startW = 0, dragging = false, moved = false
        const move = ev => {
            if (!dragging) return
            if (Math.abs(ev.clientX - startX) > 1) moved = true
            if (moved) setFormHeight(startW - (ev.clientX - startX))
            ev.preventDefault()
        }
        const up = () => {
            if (!dragging) return
            dragging = false
            sp.classList.remove('drag'); appEl.classList.remove('dragging')
            document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up)
            if (moved) pref('formWidth', form.offsetWidth)
        }
        sp.addEventListener('mousedown', ev => {
            if (ev.button !== 0) return
            dragging = true; moved = false
            startX = ev.clientX; startW = form.offsetWidth
            sp.classList.add('drag'); appEl.classList.add('dragging')
            document.addEventListener('mousemove', move); document.addEventListener('mouseup', up)
            ev.preventDefault()
        })
        // double-click: big <-> normal
        sp.addEventListener('dblclick', () => {
            const bigW = Math.round(document.querySelector('.work').clientWidth * 0.55)
            if (Math.abs(form.offsetWidth - bigW) > 4) pref('formWidth', setFormHeight(bigW))
            else { setFormHeight(0); pref('formWidth', null) }
        })
        const saved = pref('formWidth', undefined, true)
        if (saved) setFormHeight(saved)
        window.addEventListener('resize', () => { if (form.classList.contains('sized')) setFormHeight(form.offsetWidth) })
    }

    function bindPanes() {
        bindSplitter()
        document.getElementById('btnSide').onclick = () => setSide(true)
        document.getElementById('btnSideOpen').onclick = () => setSide(false)
        document.getElementById('btnForm').onclick = () => setForm(!document.querySelector('.app').classList.contains('form-collapsed'))
        setSide(pref('sideCollapsed'))
        setForm(pref('formCollapsed'))
    }

    // ---------- start ----------

    function uniqueQueryName(base) {
        let n = base, k = 1
        while (R.findQuery(S.queries, n)) n = base + (++k)
        return n
    }

    function init() {
        try { document.getElementById('pqVer').textContent = 'v' + PQ_VERSION } catch (e) { /* ignore */ }
        let edit = {}
        try { edit = JSON.parse(app().PluginStorage.getItem('pq_edit') || '{}') || {} } catch (e) { edit = {} }
        try {
            S.wbName = edit.workbook || pqActiveWorkbookName()
            const all = R.listQueries(S.wbName)
            let draft = null
            if (edit.resume) {
                try { draft = JSON.parse(app().PluginStorage.getItem('pq_draft') || 'null') } catch (e) { draft = null }
                if (draft && draft.workbook !== S.wbName) draft = null
            }
            const found = draft ? (draft.originalName ? R.findQuery(all, draft.originalName) : null) : (edit.query ? R.findQuery(all, edit.query) : null)
            if (draft) {
                // back from "Minimise": everything as it was
                S.query = draft.query
                S.originalName = draft.originalName || ''
                S.sel = draft.sel || 0
                S.dirty = !!draft.dirty
                try { app().PluginStorage.setItem('pq_draft', '') } catch (e) { /* ignore */ }
                R.notifyChanged()
            } else if (found) {
                S.query = JSON.parse(JSON.stringify(found))
                S.originalName = found.name
            } else {
                S.queries = all
                const src = edit.source || { type: 'range', sheet: IO.listSheets(wb())[0] || '', address: '' }
                const base = src.type === 'range' && src.sheet ? E.sourceShortName(src) + '_Query' : 'Query'
                S.query = { name: uniqueQueryName(IO.cleanSheetName(base).replace(/\s+/g, '_')), source: src, steps: [], output: { sheet: '', cell: 'A1' }, loadToSheet: true, loadAs: 'table' }
            }
            S.query.steps = S.query.steps || []
            S.queries = all.filter(q => !found || q.name !== found.name)
            if (S.sel > S.query.steps.length) S.sel = 0
            document.title = (found ? 'Edit query: ' : 'New query: ') + S.query.name
        } catch (e) {
            status(e.message, 'error')
            return
        }
        bindHeader()
        bindButtons()
        bindPanes()
        buildAddMenu()
        recompute()
        renderForm()
        // save chip: also follows changes made outside changed() (query name, Load window)
        setSaveChip()
        const chipSoon = () => setTimeout(setSaveChip, 0)
        document.addEventListener('input', chipSoon, true)
        document.addEventListener('change', chipSoon, true)
        document.addEventListener('click', chipSoon, true)
    }

    window.PQEditor = { state: S, recompute, renderForm }
    init()
})()
