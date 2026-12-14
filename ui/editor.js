// Query editor (dialog window).
(function () {
    'use strict'
    const E = PQ.engine, IO = PQ.io, R = PQ.runner
    const app = () => window.Application

    const API = window.PQEditor = {} // what add-on files (ui/insight.js) may use; filled at the end of this file
    const S = {
        wbName: '',
        originalName: '',   // name when the editor opened ('' for a new query)
        query: null,
        queries: [],        // other saved queries in the workbook
        sel: 0,             // 0 = Source, i + 1 = step i
        res: null,          // last preview result
        timer: null,
        dirty: false,
        cache: R.makeCache()   // source tables + the table after each step, so a change only runs the steps after it
    }

    const STEP_HELP = {
        append: 'Stack other tables under this one',
        merge: 'Join another table by key columns',
        compare: 'Show what changed between two versions', window: 'Running total, rank, % of total, change…', validate: 'Find mistakes with rules (no formulas)', cleannames: 'Tidy all column names in one go',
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
        numformat: 'Number, currency, date, %… (like Format Cells)',
        errors: 'Remove or replace #N/A, #VALUE!…',
        conditional: 'If … then … else (no formula)'
    }
    // other words people type when they look for a step (Excel function names, everyday words)
    const STEP_WORDS = {
        merge: 'vlookup xlookup lookup match index join combine bring', append: 'stack union add rows combine below', groupby: 'sumif sumifs countif subtotal total summary summarize aggregate',
        pivot: 'crosstab cross tab', unpivot: 'flatten normalize melt', combine: 'concat concatenate textjoin join text', split: 'text to columns separate delimiter',
        text: 'trim clean upper lower proper case spaces', replace: 'find substitute swap', dedupe: 'unique distinct duplicates', filter: 'where keep only show hide',
        removeblank: 'empty rows delete', fill: 'copy down merged cells', changetype: 'number date text convert value datevalue', custom: 'formula calculate calc if',
        conditional: 'if ifs switch when case', rowcalc: 'sum total add across average', errors: 'iferror iserror na n/a value div', index: 'row number numbering serial count',
        numformat: 'currency decimal percent format', extract: 'left right mid len', math: 'round multiply divide abs', sort: 'order arrange rank', select: 'pick reorder order of columns',
        removecols: 'delete drop', keeprows: 'top bottom first last head tail', skiptop: 'title rows header', promote: 'header first row', transpose: 'rotate flip',
        compare: 'diff difference changes revision reconcile versus vs old new', window: 'running cumulative rank percent share previous moving average', validate: 'check audit verify test rules wrong mistake',
        cleannames: 'header names rename tidy'
    }
    const MENU_GROUPS = [
        ['Combine tables', ['append', 'merge']],
        ['Table shape', ['groupby', 'pivot', 'unpivot', 'transpose', 'promote', 'demote']],
        ['Rows', ['filter', 'sort', 'dedupe', 'removeblank', 'errors', 'keeprows', 'skiptop', 'fill']],
        ['Columns', ['select', 'removecols', 'rename', 'split', 'combine', 'conditional', 'custom', 'rowcalc', 'index']],
        ['Change values', ['replace', 'text', 'changetype', 'numformat', 'extract', 'math']]
    ]
    // 2.1 steps: [step, its group, the step it comes after]
    ;[['compare', 'Combine tables', 'merge'], ['validate', 'Rows', 'errors'], ['cleannames', 'Columns', 'rename'], ['window', 'Columns', 'index']].forEach(p => {
        const g = MENU_GROUPS.filter(x => x[0] === p[1])[0] || MENU_GROUPS[MENU_GROUPS.length - 1]
        g[1].splice(g[1].indexOf(p[2]) >= 0 ? g[1].indexOf(p[2]) + 1 : g[1].length, 0, p[0])
    })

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
        const tip = () => { const o = s.options[s.selectedIndex]; s.title = o && s.value !== '' ? o.textContent : '' }
        tip()
        s.addEventListener('change', () => { tip(); onChange(s.value) })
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

    // "PODIUM\n(Qty)" is shown as "PODIUM (Qty)" (tooltips keep the real name)
    function flatName(c) { return String(c).replace(/\s*[\r\n]+\s*/g, ' ') }

    // Facts about a table that take time to work out (profile, number columns): worked out once per table, then kept.
    const INFO = typeof WeakMap === 'function' ? new WeakMap() : null
    function tableInfo(t) {
        if (!INFO || !t) return {}
        let i = INFO.get(t)
        if (!i) { i = {}; INFO.set(t, i) }
        return i
    }
    function profileOf(t) {
        const i = tableInfo(t)
        return i.profile || (i.profile = E.profileTable(t))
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
            S.timer = null
            const redraw = S.pendingFull
            S.pendingFull = false
            recordHistory()
            recompute()
            if (redraw) renderForm()
        }, full ? 0 : (S.lastMs !== undefined && S.lastMs < 80 ? 250 : 450)) // a quick preview follows the typing sooner
        S.flashNext = true // the preview may scroll to the column this change made
        setSaveChip()
    }

    // ---------- source picker (used by Source, Append and Merge) ----------

    function sourcePicker(spec, onChange) {
        const w = h('span', { class: 'srcpick' })
        const types = [['range', 'Sheet / range'], ['table', 'Table'], ['name', 'Named range'], ['query', 'Another query'],
            ['csv', 'CSV / text file'], ['file', 'Other workbook (.xlsx / .et)']]
        w.appendChild(selectEl(types, spec.type, v => {
            Object.keys(spec).forEach(k => delete spec[k])
            spec.type = v
            if (v === 'range') { spec.sheet = IO.listSheets(wb())[0] || ''; spec.address = '' }
            else if (v === 'csv') { spec.path = ''; spec.delimiter = 'auto' }
            else if (v === 'file') spec.path = ''
            else spec.name = ''
            onChange(true)
        }))
        const book = wb()
        if (spec.type === 'range') {
            // another sheet: the old range address does not belong to it
            w.appendChild(selectEl(IO.listSheets(book), spec.sheet, v => { spec.sheet = v; spec.address = ''; onChange(true) }, '(pick a sheet)'))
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
            // hide queries that use this one, also through other queries (that would make a loop)
            const me = String(S.query.name).toLowerCase(), orig = String(S.originalName).toLowerCase()
            const users = R.dependents(S.queries, S.query.name).concat(orig ? R.dependents(S.queries, S.originalName) : []).map(n => String(n).toLowerCase())
            const ok = S.queries.filter(q => users.indexOf(String(q.name).toLowerCase()) < 0 &&
                String(q.name).toLowerCase() !== me).map(q => q.name)
            w.appendChild(selectEl(ok, spec.name, v => { spec.name = v; onChange(true) }, '(pick a query)'))
        } else if (spec.type === 'csv' || spec.type === 'file') {
            add(w, filePart(spec, onChange))
        }
        return w
    }

    // ---------- files: CSV and other workbooks ----------

    function fileItems(path) {
        S.fileItems = S.fileItems || {}
        if (!S.fileItems[path]) {
            try { S.fileItems[path] = IO.listFileItems(path) } catch (e) { return { error: e.message } } // errors are not kept: try again next time
        }
        return S.fileItems[path]
    }

    function filePart(spec, onChange) {
        const kind = spec.type === 'csv' ? 'csv' : 'book'
        const out = []
        const pathBox = h('input', { type: 'text', class: 'w-path', value: spec.path || '', spellcheck: 'false',
            placeholder: kind === 'csv' ? 'C:\\data\\items.csv' : 'C:\\data\\BQ.xlsx',
            title: 'Full path of the file (tip: Shift + right-click the file in Explorer > Copy as path), then press Enter. Or click Browse…' })
        pathBox.addEventListener('change', () => { // on Enter / leaving the box, not on every key
            const v = pathBox.value.trim().replace(/^"|"$/g, '')
            if (v === spec.path) return
            spec.path = v
            if (kind === 'book') { delete spec.item; if (S.fileItems) delete S.fileItems[v] }
            onChange(true)
        })
        out.push(pathBox)
        out.push(h('button', {
            text: 'Browse…', title: 'Choose the file',
            onclick: () => {
                const p = IO.pickFile(kind)
                if (!p) { status('No file chosen. You can also paste the full path of the file into the box.'); return }
                spec.path = p
                if (kind === 'book') { delete spec.item; if (S.fileItems) delete S.fileItems[p] }
                onChange(true)
            }
        }))
        if (kind === 'csv') {
            out.push(selectEl([['auto', 'Auto-detect'], [',', 'Comma ,'], [';', 'Semicolon ;'], ['TAB', 'Tab'], ['|', 'Pipe |']],
                spec.delimiter || 'auto', v => { spec.delimiter = v; onChange(true) }))
        } else if (spec.path) {
            const items = fileItems(spec.path)
            if (items.error) out.push(h('span', { class: 'err small', text: items.error }))
            else {
                if (!spec.item) spec.item = { type: 'range', sheet: items.sheets[0] || '', address: '' }
                const it = spec.item
                const choices = items.sheets.map(n => ['range|' + n, 'Sheet: ' + n])
                    .concat(items.tables.map(n => ['table|' + n, 'Table: ' + n]))
                    .concat(items.names.map(n => ['name|' + n, 'Name: ' + n]))
                const cur = it.type === 'table' || it.type === 'name' ? it.type + '|' + (it.name || '') : 'range|' + (it.sheet || '')
                out.push(selectEl(choices, cur, v => {
                    const k = v.indexOf('|'), ty = v.slice(0, k), nm = v.slice(k + 1)
                    spec.item = ty === 'range' ? { type: 'range', sheet: nm, address: '' } : { type: ty, name: nm }
                    onChange(true)
                }))
                if (it.type !== 'table' && it.type !== 'name') {
                    out.push(textEl(it.address, v => { it.address = v.trim(); onChange(false) },
                        { class: 'w-cell', placeholder: 'All data', title: 'Range like A1:F200. Leave empty to use all used cells of the sheet.' }))
                }
            }
        }
        out.push(h('div', { class: 'help', text: kind === 'csv' ?
            'The file is read again on every Refresh. Numbers become numbers; codes like 007 stay text (if this WPS cannot read files directly, WPS opens the CSV itself and may change such codes).' :
            'The workbook is opened read-only in the background, read, and closed again on every Refresh.' }))
        return out
    }

    // ---------- column check list (choose / dedupe / unpivot / group by / merge columns) ----------

    // opts.reorder: arrows to change the order. opts.numbers: the number columns (adds a "Numbers" link).
    // A list of more than 8 columns is taller and has a box to find a column by part of its name.
    function checkList(allCols, chosen, onChange, opts) {
        opts = opts || {}
        const big = allCols.length > 8
        const box = h('div', { class: 'checklist' + (big ? ' tall' : '') })
        const rows = []
        // order: chosen (in their order) first when ordering is allowed, then the rest
        let order = allCols.slice()
        if (opts.reorder) order = chosen.filter(c => allCols.indexOf(c) >= 0).concat(allCols.filter(c => chosen.indexOf(c) < 0))
        order.forEach(c => {
            const on = chosen.indexOf(c) >= 0
            const row = h('div', { class: 'ci', 'data-col': c })
            rows.push([c, row])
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
            row.appendChild(h('span', { class: 'nm', text: flatName(c), title: c }))
            if (opts.reorder && on) {
                const i = chosen.indexOf(c)
                row.appendChild(h('button', { text: '↑', title: 'Move up', disabled: i === 0, onclick: () => { const n = chosen.slice(); n.splice(i, 1); n.splice(i - 1, 0, c); onChange(n) } }))
                row.appendChild(h('button', { text: '↓', title: 'Move down', disabled: i === chosen.length - 1, onclick: () => { const n = chosen.slice(); n.splice(i, 1); n.splice(i + 1, 0, c); onChange(n) } }))
            }
            box.appendChild(row)
        })
        if (!allCols.length) box.appendChild(h('div', { class: 'muted', text: 'No columns (fix the steps above first).' }))
        // find box: hides the rows that do not have the typed text. All / None then work on the rows shown.
        let find = null
        const noHit = h('div', { class: 'muted hidden', text: 'No column has this text.' })
        const shown = () => {
            const q = find ? find.value.trim().toLowerCase() : ''
            return q ? allCols.filter(c => flatName(c).toLowerCase().indexOf(q) >= 0) : null
        }
        const applyFind = () => {
            const vis = shown()
            rows.forEach(r => r[1].classList.toggle('hidden', !!vis && vis.indexOf(r[0]) < 0))
            noHit.classList.toggle('hidden', !vis || vis.length > 0)
        }
        if (big) {
            find = h('input', { type: 'text', class: 'cl-find', placeholder: 'Find a column…', spellcheck: 'false', 'aria-label': 'Find a column in this list',
                title: 'Type part of a column name. All / None then tick only the columns shown.' })
            find.addEventListener('input', applyFind)
            find.addEventListener('keydown', ev => { if (ev.key === 'Escape' && find.value) { ev.stopPropagation(); find.value = ''; applyFind() } })
            find.pqApply = applyFind
            box.appendChild(noHit)
        }
        const merged = more => (opts.reorder ? chosen.concat(more.filter(c => chosen.indexOf(c) < 0)) : allCols.filter(c => chosen.indexOf(c) >= 0 || more.indexOf(c) >= 0))
        const nums = (opts.numbers || []).filter(c => allCols.indexOf(c) >= 0)
        const tools = h('div', { class: 'row small cl-tools' },
            h('button', { class: 'link', text: 'All', title: 'Tick all columns (when you typed in the find box: all columns shown)', onclick: () => { const vis = shown(); onChange(vis ? merged(vis) : allCols.slice()) } }),
            h('button', { class: 'link', text: 'None', title: 'Untick all columns (when you typed in the find box: the columns shown)', onclick: () => { const vis = shown(); onChange(vis ? chosen.filter(c => vis.indexOf(c) < 0) : []) } }),
            nums.length ? h('button', { class: 'link', text: 'Numbers', title: 'Tick the ' + nums.length + ' column(s) that have numbers in them, and no others', onclick: () => onChange(nums.slice()) }) : null)
        return h('div', { class: 'cl-wrap' }, find, box, tools)
    }

    // Bug fix: a redraw of the same form keeps the scroll positions, the text in the find boxes and the focus.
    const FOCUSABLE = 'input, select, textarea, button'
    function formKey() {
        const step = S.sel > 0 ? S.query.steps[S.sel - 1] : null
        return S.sel + ':' + (step ? step.type : 'source')
    }
    function upTo(el, cls, stop) {
        while (el && el !== stop) { if (el.classList && el.classList.contains(cls)) return el; el = el.parentNode }
        return null
    }
    function formKeep(f) {
        const keep = { key: S.formKey, top: f.scrollTop, lists: [], focus: null }
        const wraps = Array.prototype.slice.call(f.querySelectorAll('.cl-wrap'))
        wraps.forEach(w => {
            const box = w.querySelector('.checklist'), find = w.querySelector('.cl-find')
            keep.lists.push({ top: box ? box.scrollTop : 0, find: find ? find.value : '' })
        })
        const a = document.activeElement
        if (a && a !== f && f.contains(a)) {
            const row = upTo(a, 'ci', f), wrap = upTo(a, 'cl-wrap', f)
            keep.focus = {
                index: Array.prototype.indexOf.call(f.querySelectorAll(FOCUSABLE), a), tag: a.tagName, type: a.type || '',
                list: wrap ? wraps.indexOf(wrap) : -1, col: row ? row.getAttribute('data-col') : null, text: a.tagName === 'BUTTON' ? a.textContent : ''
            }
            try { if (a.tagName === 'TEXTAREA' || (a.tagName === 'INPUT' && a.type === 'text')) { keep.focus.start = a.selectionStart; keep.focus.end = a.selectionEnd } } catch (e) { /* ignore */ }
        }
        return keep
    }
    function formRestore(f, keep) {
        S.formKey = formKey()
        if (!keep || keep.key !== S.formKey) return
        const wraps = Array.prototype.slice.call(f.querySelectorAll('.cl-wrap'))
        wraps.forEach((w, i) => {
            const o = keep.lists[i]
            if (!o) return
            const box = w.querySelector('.checklist'), find = w.querySelector('.cl-find')
            if (find && o.find) { find.value = o.find; find.pqApply() }
            if (box) box.scrollTop = o.top
        })
        f.scrollTop = keep.top
        const fo = keep.focus
        if (!fo) return
        let el = null
        if (fo.col !== null && fo.list >= 0 && wraps[fo.list]) {
            // a tick box (or its arrows) in a list: the same column, wherever it is now
            const row = Array.prototype.filter.call(wraps[fo.list].querySelectorAll('.ci'), r => r.getAttribute('data-col') === fo.col)[0]
            if (row) el = Array.prototype.filter.call(row.querySelectorAll(FOCUSABLE), x => x.tagName === fo.tag && (fo.tag !== 'BUTTON' || x.textContent === fo.text))[0] || row.querySelector('input')
        } else {
            el = f.querySelectorAll(FOCUSABLE)[fo.index]
            if (el && (el.tagName !== fo.tag || (el.type || '') !== fo.type)) el = null
        }
        if (!el || el.disabled) return
        try { el.focus({ preventScroll: true }) } catch (e) { try { el.focus() } catch (e2) { /* ignore */ } }
        try { if (fo.start !== undefined && fo.start !== null) { el.selectionStart = fo.start; el.selectionEnd = fo.end } } catch (e) { /* ignore */ }
    }

    // ---------- forms ----------

    function renderForm() {
        const f = document.getElementById('form')
        const keep = formKeep(f)
        f.innerHTML = ''
        if (S.sel === 0) { f.appendChild(formSource()); formRestore(f, keep); return }
        const step = S.query.steps[S.sel - 1]
        if (!step) { S.sel = 0; renderForm(); return }
        const title = h('h2', { text: (S.sel) + '. ' + E.STEP_LABELS[step.type] })
        f.appendChild(title)
        const fn = {
            append: formAppend, merge: formMerge, custom: formCustom, select: formSelect, rename: formRename,
            compare: formCompare, window: formWindow, validate: formValidate, cleannames: formCleanNames,
            filter: formFilter, sort: formSort, dedupe: formDedupe, pivot: formPivot, unpivot: formUnpivot,
            promote: formPromote, demote: formDemote, skiptop: formSkipTop, rowcalc: formRowCalc,
            groupby: formGroupBy, replace: formReplace, fill: formFill, split: formSplit, combine: formCombine,
            text: formText, changetype: formChangeType, extract: formExtract, math: formMath,
            removecols: formRemoveCols, removeblank: formRemoveBlank, keeprows: formKeepRows,
            transpose: formTranspose, index: formIndex, numformat: formNumFormat,
            errors: formErrors, conditional: formConditional
        }[step.type]
        if (step.disabled) f.appendChild(h('div', { class: 'msg warn' }, 'This step is turned off, so it changes nothing. ',
            h('button', { class: 'link', text: 'Turn it on', onclick: () => { step.disabled = false; changed(true) } })))
        if (fn) f.appendChild(fn(step))
        if (S.res && S.res.errorStep === S.sel - 1) f.appendChild(errorHelp(S.sel - 1, true))
        else if (S.res && S.res.errorStep !== null && S.res.errorStep < S.sel - 1) {
            f.appendChild(h('div', { class: 'msg warn', text: 'An earlier step has an error, so this step cannot run yet.' }))
        }
        formRestore(f, keep)
    }

    function formSource() {
        const q = S.query
        const wrap = h('div', null,
            h('h2', { text: 'Source' }),
            h('p', { class: 'intro', text: 'Where the data comes from. The first row must be the column headers.' }),
            frow('Get data from', sourcePicker(q.source, full => changed(full))),
            h('div', { class: 'help' }, 'Tip: “Another query” lets you build on the result of a saved query (for example a cleaned table you reuse).')
        )
        if (S.res && S.res.errorStep === -1) wrap.appendChild(errorHelp(-1, true))
        else if (sourceIsEmpty()) wrap.appendChild(h('div', { class: 'msg warn', id: 'srcEmpty', text: 'No data found here: the sheet or range is empty. Pick another sheet, or change the range.' }))
        return wrap
    }

    function sourceIsEmpty() { return !!(S.res && S.res.snapshots[0] && !S.res.snapshots[0].columns.length) }

    function formAppend(s) {
        const list = h('div', { class: 'box' })
        ;(s.sources || []).forEach((sp, i) => {
            list.appendChild(h('div', { class: 'frow' },
                h('span', { class: 'muted', text: (i + 1) + '.' }),
                sourcePicker(sp, full => changed(full)),
                h('button', { class: 'icon danger', text: '✕', title: 'Remove', onclick: () => { s.sources.splice(i, 1); if (s.maps) s.maps.splice(i, 1); changed(true) } })))
        })
        list.appendChild(h('button', {
            text: '+ Add a table', onclick: () => {
                s.sources.push({ type: 'range', sheet: IO.listSheets(wb())[0] || '', address: '' })
                changed(true)
            }
        }))
        const tagOn = !!s.sourceColumn
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds the rows of other tables under the current rows. The tables may have different columns or column names: check "Column matching" below and change any line. A column that is missing in one table is left blank.' }),
            frowTop('Tables to add', list),
            frow('Match columns', selectEl(MATCH_BY, s.matchBy || 'name', v => { s.matchBy = v; changed(true) })),
            frowTop('Column matching', appendMatching(s)),
            frow('Source column',
                checkEl('Add a column showing which table each row came from', tagOn, v => { s.sourceColumn = v ? 'Source' : ''; changed(true) }),
                tagOn ? textEl(s.sourceColumn, v => { s.sourceColumn = v; changed(false) }, { placeholder: 'Column name' }) : null)
        )
    }

    const MATCH_BY = [['smart', 'Smart: same or similar names (Qty = QTY = Quantity)'], ['name', 'Same names only'],
        ['position', 'By position (1st column with 1st column…)']]
    const HOW = { same: 'same name', similar: 'similar name', position: 'same position', hand: 'your choice', new: 'new column', skip: 'left out' }
    const SKIP = '__skip__'

    // One table per added source: its columns and where each one goes. Change a line to fix it by hand.
    function appendMatching(s) {
        const base = columnsBefore().slice() // grows like the result: new columns of a table can take rows of the next one
        const box = h('div', { class: 'matching' })
        ;(s.sources || []).forEach((sp, i) => {
            const r = tryResolve(sp)
            if (!r.table) return
            const fixes = (s.maps && s.maps[i]) || []
            const plan = E.appendPlan(base, r.table.columns, s.matchBy || 'name', fixes)
            const setFix = (from, v) => {
                s.maps = s.maps || []
                while (s.maps.length <= i) s.maps.push([])
                const arr = (s.maps[i] || []).filter(f => E.findColumn([f.from], from) < 0)
                arr.push(v === SKIP ? { from: from, skip: true } : { from: from, to: v })
                s.maps[i] = arr
                changed(true)
            }
            const tbl = h('table', { class: 'keys match' })
            tbl.appendChild(h('tr', null, h('td', { class: 'muted small', text: 'Column in ' + E.sourceShortName(sp) }), h('td'),
                h('td', { class: 'muted small', text: 'Goes into' }), h('td')))
            const choices = [['', '(add as a new column)'], [SKIP, '(leave it out)']].concat(base.map(c => [c, c]))
            plan.forEach(p => { if (p.how !== 'skip' && E.findColumn(base, p.to === null ? p.from : p.to) < 0) base.push(p.to === null ? p.from : p.to) })
            plan.forEach(p => {
                const cur = p.how === 'skip' ? SKIP : (p.to === null ? '' : p.to)
                tbl.appendChild(h('tr', { class: 'how-' + p.how }, h('td', { text: p.from, title: p.from }), h('td', { text: '→' }),
                    h('td', null, selectEl(choices, cur, v => setFix(p.from, v))),
                    h('td', null, h('span', { class: 'badge b-' + p.how, text: HOW[p.how] || p.how }))))
            })
            box.appendChild(tbl)
            if (fixes.length) box.appendChild(h('button', { class: 'link small', text: 'Undo my changes for ' + E.sourceShortName(sp), onclick: () => { s.maps[i] = []; changed(true) } }))
        })
        if (!box.childNodes.length) box.appendChild(h('span', { class: 'muted', text: 'Pick a table to add first.' }))
        return box
    }

    function formMerge(s) {
        if (!s.source) s.source = { type: 'range', sheet: IO.listSheets(wb())[0] || '', address: '' }
        const leftCols = columnsBefore()
        const r = tryResolve(s.source)
        const rightCols = r.table ? r.table.columns : []
        // first time: guess the key columns (names may differ: "Item No" = "item_no")
        // (only right after the step was added or the second table changed, so Undo is not undone again)
        if (S.guessKeys === s && rightCols.length && leftCols.length) {
            S.guessKeys = null
            if (!(s.leftKeys || []).some(Boolean) && !(s.rightKeys || []).some(Boolean)) {
                const g = E.suggestJoinKeys(leftCols, rightCols)
                if (g) { s.leftKeys = [g.left]; s.rightKeys = [g.right]; S.autoKeys = s; setTimeout(() => changed(true), 0) }
            }
        }
        const keys = h('table', { class: 'keys' })
        keys.appendChild(h('tr', null, h('td', { class: 'muted small', text: 'This table' }), h('td'), h('td', { class: 'muted small', text: 'Second table' })))
        const n = Math.max((s.leftKeys || []).length, (s.rightKeys || []).length, 1)
        for (let i = 0; i < n; i++) {
            keys.appendChild(h('tr', null,
                h('td', null, selectEl(leftCols, s.leftKeys[i] || '', v => {
                    s.leftKeys[i] = v
                    // helpful default: same name on the right
                    if (!s.rightKeys[i]) {
                        const m = E.matchColumns(rightCols, [v], 'smart')[0]
                        if (m.to !== null) s.rightKeys[i] = m.to
                    }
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
            frow('Second table', sourcePicker(s.source, full => {
                s.columns = null
                if (full) { // another table: its key columns are picked again (and guessed again when we guessed them)
                    s.rightKeys = (s.rightKeys || []).map(() => '')
                    if (S.autoKeys === s) s.leftKeys = (s.leftKeys || []).map(() => '')
                    S.guessKeys = s
                }
                changed(full)
            })),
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
        const numeric = numericCols() // columns that have at least one number in them
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds a column that totals the ticked columns in each row (blank cells count as nothing). Example: tick the PODIUM, FACILITIES, TOWER and Unallocated columns to get the total quantity per item.' }),
            frow('New column name', textEl(s.name, v => { s.name = v; changed(false) }, { style: 'width:220px' })),
            frow('Operation', selectEl(Object.keys(E.ROW_OP_LABELS).map(k => [k, E.ROW_OP_LABELS[k]]), s.op || 'sum', v => { s.op = v; changed(true) })),
            frowTop('Columns', h('div', null,
                checkList(cols, (s.columns || []).filter(c => cols.indexOf(c) >= 0), next => { s.columns = next; changed(true) }, { numbers: numeric }))),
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

    // 1234567 -> "1,234,567"
    function nf(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',') }

    // A cell value as the preview shows it (dates as dates, numbers in their number format)
    function valueLabel(v, fmt) {
        if (E.isBlank(v)) return '(blank)'
        if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
        if (typeof v === 'number') {
            if (fmt && !/^general$/i.test(fmt)) { try { return E.formatSample(v, fmt).replace(/ \(red\)$/, '') } catch (e) { /* plain below */ } }
            return E.textOf(v, fmt)
        }
        return String(v)
    }

    // Parts of a form that show numbers from the step's RESULT (count lines) are drawn again after the preview was calculated.
    function liveBox(draw) {
        const box = h('div', { class: 'live' })
        box.pqDraw = () => { box.innerHTML = ''; add(box, draw()) }
        box.pqDraw()
        return box
    }
    // For typing and ticking inside a long list: the preview is calculated a moment later and the count lines follow.
    // The form itself is not rebuilt, so the cursor and the scroll position stay where they are.
    function typed() {
        changed(false)
        clearTimeout(S.liveTimer)
        S.liveTimer = setTimeout(() => {
            Array.prototype.forEach.call(document.querySelectorAll('#form .live'), b => { if (b.pqDraw) b.pqDraw() })
        }, 520)
    }
    function resultInfo() { return S.res ? E.stepInfo(S.res.snapshots[S.sel]) : null }

    // "Filter…" in the column menu: a tick list with every value ticked, so nothing changes until a value is unticked
    const TICK_MAX = 1000
    function filterStart(col) {
        const t = S.res ? S.res.snapshots[S.sel] : null
        const d = t ? E.distinctValues(t, col) : { values: [], total: 0 }
        // too many different values for a list: start with a text search that keeps every row
        if (!d.total || d.total > TICK_MAX) return { column: col, op: 'contains', value: '' }
        return { column: col, op: 'in', values: d.values.map(x => x.value) }
    }

    // Excel-like tick list of the values of a column (for "is one of" / "is not one of"). Ticks change s.values.
    function valueTicks(s, t, col) {
        const fmt = t.formats[E.findColumn(t.columns, col)]
        const all = E.distinctValues(t, col).values
        const inData = {}
        all.forEach(x => { inData[E.listKey(x.value)] = true })
        // ticked values that are not in the data now stay in the list
        ;(s.values || []).forEach(v => { const k = E.listKey(v); if (!inData[k]) { inData[k] = true; all.push({ value: v, count: 0 }) } })
        const picked = {}
        ;(s.values || []).forEach(v => { picked[E.listKey(v)] = true })
        const box = h('div', { class: 'checklist vlist' })
        const search = h('input', { type: 'text', class: 'vsearch', placeholder: 'Search ' + nf(all.length) + ' values…', spellcheck: 'false' })
        const note = h('div', { class: 'help' }), sum = h('span', { class: 'muted vsum' })
        let hits = all
        const save = () => {
            s.values = all.filter(x => picked[E.listKey(x.value)]).map(x => x.value)
            sum.textContent = nf(s.values.length) + ' of ' + nf(all.length) + ' ticked'
            typed()
        }
        const draw = () => {
            const q = search.value.trim().toLowerCase()
            hits = q ? all.filter(x => valueLabel(x.value, fmt).toLowerCase().indexOf(q) >= 0) : all
            box.innerHTML = ''
            hits.slice(0, TICK_MAX).forEach(x => {
                const k = E.listKey(x.value), lbl = valueLabel(x.value, fmt)
                const cb = h('input', { type: 'checkbox', checked: !!picked[k] })
                cb.addEventListener('change', () => { picked[k] = cb.checked; save() })
                box.appendChild(h('label', { class: 'ci' }, cb, h('span', { class: 'nm' + (E.isBlank(x.value) ? ' muted' : ''), text: lbl, title: lbl }),
                    h('span', { class: 'cnt', text: x.count ? nf(x.count) : 'not in the data now' })))
            })
            if (!hits.length) box.appendChild(h('div', { class: 'muted', text: all.length ? 'No value matches the search.' : 'The column has no rows.' }))
            note.textContent = hits.length > TICK_MAX ? 'Showing the first ' + nf(TICK_MAX) + ' of ' + nf(hits.length) + ' values. Type in the search box to find the others.' : ''
        }
        const setAll = on => { hits.forEach(x => { picked[E.listKey(x.value)] = on }); draw(); save() }
        search.addEventListener('input', draw)
        draw()
        sum.textContent = nf((s.values || []).length) + ' of ' + nf(all.length) + ' ticked'
        return h('div', { class: 'vticks' }, search, box,
            h('div', { class: 'row small' },
                h('button', { class: 'link', text: 'All', title: 'Tick every value (while you search: every value found)', onclick: () => setAll(true) }),
                h('button', { class: 'link', text: 'None', title: 'Untick every value (while you search: every value found)', onclick: () => setAll(false) }),
                h('span', { class: 'grow' }), sum),
            note)
    }

    function formFilter(s) {
        const t = inputTable(), cols = columnsBefore()
        const any = s.column === '*'
        const ci = t && !any ? E.findColumn(t.columns, s.column) : -1
        const isDate = ci >= 0 && E.looksDateFormat(t.formats[ci])
        const ANY_OPS = ['contains', 'notcontains', 'begins', 'notbegins', 'ends', 'notends', 'eq', 'ne']
        const allOps = opts(E.FILTER_OPS_ALL)
        const opList = any ? allOps.filter(o => ANY_OPS.indexOf(o[0]) >= 0) : allOps
        const isList = o => o === 'in' || o === 'notin'
        const hint = isDate ? '31/12/2024' : 'value'
        // every value of the column (the list for "is one of" starts with all ticked: no row is removed yet)
        const everyValue = () => {
            const d = ci >= 0 ? E.distinctValues(t, s.column) : { values: [], total: 0 }
            return d.total > TICK_MAX ? [] : d.values.map(x => x.value)
        }
        const setOp = v => {
            const was = s.op
            s.op = v
            if (isList(v)) {
                if (isList(was) && was !== v) { // "is one of" <-> "is not one of": the ticks turn around, the result stays the same
                    const on = {}
                    ;(s.values || []).forEach(x => { on[E.listKey(x)] = true })
                    s.values = everyValue().filter(x => !on[E.listKey(x)])
                } else if (!Array.isArray(s.values)) s.values = v === 'in' ? everyValue() : []
            }
            changed(true)
        }
        // the boxes for one condition (the first one, or one under "More conditions")
        const valueBoxes = c => {
            const o = c.op || 'eq'
            if (o === 'blank' || o === 'notblank' || isList(o)) return null
            if (o === 'between') return [textEl(c.value, v => { c.value = v; typed() }, { class: 'w-val', placeholder: isDate ? '01/01/2024' : 'from' }),
                h('span', { class: 'muted', text: 'and' }), textEl(c.value2, v => { c.value2 = v; typed() }, { class: 'w-val', placeholder: isDate ? '31/12/2024' : 'to' })]
            return textEl(c.value, v => { c.value = v; typed() }, { class: 'w-val2', placeholder: hint })
        }
        const op = s.op || 'eq'
        let listPart = null
        if (isList(op)) {
            if (ci < 0) listPart = h('span', { class: 'muted', text: 'Pick a column first.' })
            else listPart = h('div', null, valueTicks(s, t, s.column),
                h('div', { class: 'help', text: op === 'in' ?
                    'Rows with a ticked value are kept. Untick the values you do not want. A new value that comes into the data later is not ticked, so it is removed: to keep new values, use "is not one of" and tick only what must go.' :
                    'Rows with a ticked value are removed. A new value that comes into the data later is kept.' }))
        }
        const mainBoxes = valueBoxes(s)
        const more = Array.isArray(s.more) ? s.more : []
        const moreOps = opList.filter(o => !isList(o[0]))
        const moreBox = h('div', { class: 'rules' })
        more.forEach((m, i) => {
            const mBoxes = valueBoxes(m)
            moreBox.appendChild(h('div', { class: 'rule' },
                h('div', { class: 'row' },
                    selectEl([['and', 'And'], ['or', 'Or']], m.join === 'or' ? 'or' : 'and', v => { m.join = v; changed(true) }),
                    selectEl(moreOps, m.op || 'eq', v => { m.op = v; changed(true) }),
                    h('span', { class: 'grow' }),
                    h('button', { class: 'icon danger', text: '✕', title: 'Remove this condition', onclick: () => { s.more.splice(i, 1); if (!s.more.length) delete s.more; changed(true) } })),
                mBoxes ? h('div', { class: 'row' }, mBoxes) : null))
        })
        return h('div', null,
            h('p', { class: 'intro', text: 'Keeps only the rows that match. Upper / lower case does not matter. Choose "is one of" to tick values in a list, like the filter in Excel. On a date column type the date as 31/12/2024. Example: Unit is one of M2, M3 – and Qty is greater than 0.' }),
            frow('Column', selectEl([['*', '(any column)']].concat(cols.map(c => [c, c])), s.column, v => {
                s.column = v
                if (v === '*' && ANY_OPS.indexOf(s.op) < 0) s.op = 'contains'
                if (isList(s.op)) delete s.values // the ticks belonged to the other column
                changed(true)
            }, '(pick a column)')),
            frow('Condition', selectEl(opList, op, setOp)),
            isList(op) ? frowTop(op === 'in' ? 'Keep rows with these values' : 'Remove rows with these values', listPart) :
                (mainBoxes ? frow(op === 'between' ? 'Values (both are included)' : 'Value', mainBoxes) : null),
            any ? h('div', { class: 'help', text: 'Any column: the row is kept when the text is found in at least one column. With a "does not…" condition, no column may have it.' }) : null,
            frowTop('More conditions', h('div', null, more.length ? moreBox : null,
                h('button', { class: 'link', text: '+ Add a condition (And / Or)', onclick: () => { s.more = more.concat([{ join: 'and', op: any ? 'contains' : 'eq', value: '' }]); changed(true) } }),
                more.length > 1 ? h('div', { class: 'help', text: 'The conditions are joined from the top: (first And / Or second) And / Or third.' }) : null)))
    }

    function formSort(s) {
        const cols = columnsBefore()
        const levels = [s].concat(Array.isArray(s.more) ? s.more : [])
        const order = [['asc', 'A → Z, 1 → 9'], ['desc', 'Z → A, 9 → 1']]
        const tbl = h('table', { class: 'keys levels' })
        levels.forEach((l, i) => {
            tbl.appendChild(h('tr', null,
                h('td', { class: 'muted small lv', text: i ? 'then by' : 'Sort by' }),
                h('td', null, selectEl(cols, l.column || '', v => { l.column = v; changed(true) }, '(pick a column)')),
                h('td', null, selectEl(order, l.desc ? 'desc' : 'asc', v => { l.desc = v === 'desc'; changed(true) })),
                h('td', null, i ? h('button', { class: 'icon danger', text: '✕', title: 'Remove this level', onclick: () => { s.more.splice(i - 1, 1); if (!s.more.length) delete s.more; changed(true) } }) : null)))
        })
        return h('div', null,
            h('p', { class: 'intro', text: 'Sorts the rows. Add a level to sort by more columns in the same step: rows that are equal in the first column are put in order by the next one. Example: Section A → Z, then Amount largest first.' }),
            tbl,
            h('button', { class: 'link', text: '+ Add level', onclick: () => { s.more = (Array.isArray(s.more) ? s.more : []).concat([{ column: '', desc: false }]); changed(true) } }),
            h('div', { class: 'help', text: 'Numbers come first (smallest to largest), then text (A to Z), then TRUE / FALSE. Blank cells are always last. Rows that are equal keep the order they had.' }))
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
            frowTop(s.mode === 'other' ? 'Keep these columns' : 'Unpivot these', checkList(cols, s.columns || [], next => { s.columns = next; changed(true) },
                s.mode === 'other' ? null : { numbers: numericCols() })),
            frow('Attribute name', textEl(s.attrName, v => { s.attrName = v; changed(false) }, { placeholder: 'Attribute' })),
            frow('Value name', textEl(s.valueName, v => { s.valueName = v; changed(false) }, { placeholder: 'Value' })),
            frow('', checkEl('Skip blank cells', s.skipBlank !== false, v => { s.skipBlank = v; changed(true) })))
    }

    // ---------- transform step forms (v1.3.0) ----------

    function opts(o) { return Object.keys(o).map(k => [k, o[k]]) }

    function colsList(s, opt) {
        return checkList(columnsBefore(), s.columns || [], next => { s.columns = next; changed(true) }, opt)
    }

    // columns that have at least one number in them (kept per table: it is asked for on every redraw)
    function numericCols() {
        const t = inputTable()
        if (!t) return []
        const i = tableInfo(t)
        return (i.numeric || (i.numeric = t.columns.filter((c, j) => t.rows.some(r => typeof r[j] === 'number')))).slice()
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
        const tbl = h('table', { class: 'keys gb' })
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
                h('div', { class: 'help', text: 'Tick none to get one total row for the whole table.' }),
                checkEl('Ignore upper / lower case', !!s.ignoreCase, v => { if (v) s.ignoreCase = true; else delete s.ignoreCase; changed(true) },
                    'With a tick, "M2" and "m2" are one group (the first way of writing found is shown). Without it they are two groups.'))),
            frowTop('New columns', h('div', null, tbl,
                h('button', { class: 'link', text: '+ Add another summary', onclick: () => { s.aggs.push({ name: '', op: 'sum', column: '' }); changed(true) } }))),
            frowTop('Many at once', groupMany(s, cols)),
            frowTop('Also keep', h('div', null,
                checkList(cols.filter(c => (s.groupBy || []).indexOf(c) < 0), s.keep || [], next => { s.keep = next; changed(true) }),
                h('div', { class: 'help', text: 'These columns stay, with the value from the first row of each group (blank cells are skipped). They keep their place in the table; the summaries come at the end.' }))))
    }

    // Same math for many columns in one go: tick Qty, Amount… pick Sum, click Add.
    function groupMany(s, cols) {
        const qa = S.quickAgg || (S.quickAgg = { op: 'sum', cols: [] })
        const nums = numericCols().filter(c => (s.groupBy || []).indexOf(c) < 0)
        const list = (nums.length ? nums : cols).filter(c => (s.groupBy || []).indexOf(c) < 0)
        qa.cols = qa.cols.filter(c => list.indexOf(c) >= 0)
        return h('div', { class: 'box' },
            h('div', { class: 'row' }, selectEl(opts(E.GROUP_OPS).filter(o => o[0] !== 'rows'), qa.op, v => { qa.op = v }),
                h('span', { class: 'muted', text: 'of each ticked column' + (nums.length ? ' (number columns)' : '') + ':' })),
            checkList(list, qa.cols, next => { qa.cols = next; renderForm() }, { numbers: nums }),
            h('button', {
                text: 'Add ' + qa.cols.length + ' summar' + (qa.cols.length === 1 ? 'y' : 'ies'), disabled: !qa.cols.length,
                onclick: () => {
                    s.aggs = (s.aggs || []).filter(a => a.op === 'rows' || !E.isBlank(a.column))
                    qa.cols.forEach(c => {
                        if (!s.aggs.some(a => a.op === qa.op && a.column === c)) s.aggs.push({ name: '', op: qa.op, column: c })
                    })
                    if (!s.aggs.length) s.aggs.push({ name: '', op: 'sum', column: '' })
                    qa.cols = []
                    changed(true)
                }
            }))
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
            frowTop('Columns', colsList(s, s.to === 'text' || s.to === 'date' ? null : { numbers: numericCols() })),
            bad ? h('div', { class: 'msg warn', id: 'ctBad' }, bad + ' cell(s) cannot be changed to ' + String(E.TYPES[s.to]).toLowerCase() + '. ',
                h('button', { class: 'link', id: 'ctShow', text: 'Show these rows', title: 'Show only the rows that have such a cell in the preview (this adds no step)', onclick: () => showBadCells(s) })) : null)
    }

    // "Show these rows": the preview shows only the rows of the table BEFORE this step that have a cell that cannot be changed.
    // Nothing is added to the query. It ends with "Clear", or when another step is picked.
    function badCellFilter(s) {
        const t = inputTable()
        if (!t || !s || s.type !== 'changetype') return null
        const cells = E.changeTypeBadCells(t, s, 20000)
        if (!cells.length) return null
        const rows = [], seen = {}, mark = {}
        cells.forEach(c => { if (!seen[c[0]]) { seen[c[0]] = true; rows.push(c[0]) } mark[c[0] + ',' + c[1]] = true })
        return { sel: S.sel, rows: rows, mark: mark, what: 'a cell that cannot be changed to ' + String(E.TYPES[s.to]).toLowerCase() }
    }
    function showBadCells(s) {
        S.pvFilter = badCellFilter(s)
        if (S.pvFilter) S.pvFilter.before = true
        renderPreview()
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
            frowTop('Columns', h('div', null, colsList(s, { numbers: numeric }))))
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
            frowTop('Columns', colsList(s, cat === 'text' ? null : { numbers: numericCols() })),
            h('div', { class: 'nf' }, cats,
                h('div', { class: 'nf-right' },
                    h('div', { class: 'nf-title', text: 'Sample' }), sampleBox,
                    h('div', { class: 'help', text: E.NUM_CAT_HELP[cat] }),
                    opt,
                    h('div', { class: 'help' }, 'Format code: ', codeBox))))
    }

    function formErrors(s) {
        const cols = columnsBefore(), t = inputTable()
        let count = 0
        if (t) {
            const idx = (s.columns || []).length ? s.columns.map(c => E.findColumn(t.columns, c)).filter(i => i >= 0) : t.columns.map((c, i) => i)
            t.rows.forEach(r => { if (idx.some(i => E.isErrorValue(r[i]))) count++ })
        }
        return h('div', null,
            h('p', { class: 'intro', text: 'Finds cells with errors such as #N/A, #VALUE!, #DIV/0! or #REF! (from formulas in the source, or from a Custom column step). Remove the rows that have them, or put a value in their place.' }),
            frow('Do this', selectEl([['remove', 'Remove rows that have an error'], ['replace', 'Replace errors with a value']], s.mode || 'remove', v => { s.mode = v; changed(true) })),
            s.mode === 'replace' ? frow('New value', textEl(s.value, v => { s.value = v; changed(false) }, { placeholder: 'empty = blank cell; or 0, or any text' })) : null,
            frowTop('Look in', h('div', null, checkList(cols, s.columns || [], next => { s.columns = next; changed(true) }),
                h('div', { class: 'help', text: 'Tick none to look in every column.' }))),
            h('div', { class: count ? 'msg warn' : 'msg ok', text: count ? count + ' row(s) have an error before this step.' : 'No errors in the data before this step.' }))
    }

    // value box, or a column picker when "column" is chosen (If / then column)
    function valueOrColumn(o, key, flagKey, cols, placeholder) {
        return h('span', { class: 'row voc' },
            selectEl([['v', 'value'], ['c', 'column']], o[flagKey] ? 'c' : 'v', v => { o[flagKey] = v === 'c'; o[key] = ''; changed(true) }),
            o[flagKey] ? selectEl(cols, o[key] || '', v => { o[key] = v; changed(true) }, '(column)') :
                textEl(o[key], v => { o[key] = v; changed(false) }, { placeholder: placeholder || 'value' }))
    }

    function formConditional(s) {
        const cols = columnsBefore()
        const newRule = () => ({ column: '', op: 'eq', value: '', valueCol: false, output: '', outputCol: false })
        if (!Array.isArray(s.rules) || !s.rules.length) s.rules = [newRule()]
        const box = h('div', { class: 'rules' })
        s.rules.forEach((r, i) => {
            const noValue = r.op === 'blank' || r.op === 'notblank'
            box.appendChild(h('div', { class: 'rule' },
                h('div', { class: 'row' }, h('b', { class: 'kw', text: i === 0 ? 'If' : 'Else if' }),
                    selectEl(cols, r.column || '', v => { r.column = v; changed(true) }, '(column)'),
                    selectEl(opts(E.FILTER_OPS), r.op || 'eq', v => { r.op = v; changed(true) }),
                    noValue ? null : valueOrColumn(r, 'value', 'valueCol', cols)),
                h('div', { class: 'row' }, h('b', { class: 'kw', text: 'Then' }), valueOrColumn(r, 'output', 'outputCol', cols, 'result'),
                    h('span', { class: 'grow' }),
                    i > 0 ? h('button', { class: 'icon', text: '↑', title: 'Check this rule earlier', onclick: () => { s.rules.splice(i - 1, 0, s.rules.splice(i, 1)[0]); changed(true) } }) : null,
                    s.rules.length > 1 ? h('button', { class: 'icon danger', text: '✕', title: 'Remove this rule', onclick: () => { s.rules.splice(i, 1); changed(true) } }) : null)))
        })
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds a new column whose value depends on rules. The rules are checked from the top; the first one that matches gives the value. No formula needed. Example: If Section contains "Tower" then "T", else if Qty > 100 then "Big", else "Other".' }),
            frow('New column name', textEl(s.name, v => { s.name = v; changed(false) })),
            frowTop('Rules', h('div', null, box, h('button', { class: 'link', text: '+ Add "Else if"', onclick: () => { s.rules.push(newRule()); changed(true) } }))),
            h('div', { class: 'frow else-row' }, h('div', { class: 'k', text: 'Else' }), valueOrColumn(s, 'elseValue', 'elseCol', cols, 'empty = blank')),
            h('div', { class: 'help', text: 'Numbers you type become numbers. Text compare ignores upper / lower case. For dates, type them like 2024-12-31.' }))
    }

    function formIndex(s) {
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds a column with numbers 1, 2, 3, … (row numbers).' }),
            frow('Column name', textEl(s.name, v => { s.name = v; changed(false) }, { style: 'width:220px' })),
            frow('Start at', textEl(s.start, v => { s.start = v; changed(false) }, { style: 'width:80px' })),
            frow('Step', textEl(s.step, v => { s.step = v; changed(false) }, { style: 'width:80px' })),
            frow('Position', selectEl([['first', 'First column'], ['last', 'Last column']], s.position === 'last' ? 'last' : 'first', v => { s.position = v; changed(true) })))
    }

    // ---------- 2.1 forms: compare, running total / rank, check rules, clean column names ----------

    function formCompare(s) {
        const fresh = S.guessKeys === s
        if (!s.source) {
            // the second table: start with another sheet than the one this query reads
            const sheets = IO.listSheets(wb()), mine = S.query.source && S.query.source.type === 'range' ? S.query.source.sheet : ''
            s.source = { type: 'range', sheet: sheets.filter(n => n !== mine)[0] || sheets[0] || '', address: '' }
        }
        if (!Array.isArray(s.leftKeys)) s.leftKeys = ['']
        if (!Array.isArray(s.rightKeys)) s.rightKeys = ['']
        const leftCols = columnsBefore()
        const r = tryResolve(s.source)
        const rightCols = r.table ? r.table.columns : []
        // right after the step was added or the second table changed: guess the key columns ("Item No" = "item_no")
        // (not after Undo, so Undo is not undone again)
        if (fresh && leftCols.length) {
            S.guessKeys = null
            if (rightCols.length) {
                if (!s.leftKeys.some(Boolean) && !s.rightKeys.some(Boolean)) {
                    const g = E.suggestJoinKeys(leftCols, rightCols)
                    if (g) { s.leftKeys = [g.left]; s.rightKeys = [g.right]; S.autoKeys = s }
                } else s.leftKeys.forEach((k, i) => { // keys picked by hand: find the same column in the new second table
                    if (!k || s.rightKeys[i]) return
                    const m = E.matchColumns(rightCols, [k], 'smart')[0]
                    if (m.to !== null) s.rightKeys[i] = m.to
                })
            }
            setTimeout(() => changed(true), 0) // the second table was filled in above: calculate again
        }
        const keys = h('table', { class: 'keys' })
        keys.appendChild(h('tr', null, h('td', { class: 'muted small', text: 'This table' }), h('td'), h('td', { class: 'muted small', text: 'Second table' })))
        const n = Math.max(s.leftKeys.length, s.rightKeys.length, 1)
        for (let i = 0; i < n; i++) {
            keys.appendChild(h('tr', null,
                h('td', null, selectEl(leftCols, s.leftKeys[i] || '', v => {
                    s.leftKeys[i] = v
                    if (!s.rightKeys[i]) { // helpful default: the same name in the second table
                        const m = E.matchColumns(rightCols, [v], 'smart')[0]
                        if (m.to !== null) s.rightKeys[i] = m.to
                    }
                    changed(true)
                }, '(column)')),
                h('td', { text: '=' }),
                h('td', null, selectEl(rightCols, s.rightKeys[i] || '', v => { s.rightKeys[i] = v; changed(true) }, '(column)')),
                h('td', null, n > 1 ? h('button', { class: 'icon danger', text: '✕', title: 'Remove this key', onclick: () => { s.leftKeys.splice(i, 1); s.rightKeys.splice(i, 1); changed(true) } }) : null)))
        }
        const keyBox = h('div', null, keys,
            h('button', { class: 'link', text: '+ Add another key column', onclick: () => { s.leftKeys.push(''); s.rightKeys.push(''); changed(true) } }),
            h('div', { class: 'help', text: 'The key says which rows are the same item in both tables, for example Item. Use two keys (Section and Item) when an item number is used again in another section.' }))

        let colsPart = h('span', { class: 'muted', text: 'Pick the second table first.' })
        if (r.table) {
            const pairs = E.comparePairs(leftCols, rightCols, s.leftKeys, s.rightKeys)
            const can = pairs.filter(p => p.other !== null).map(p => p.column)
            const chosen = Array.isArray(s.columns) ? s.columns.filter(c => can.indexOf(c) >= 0) : can
            const alike = pairs.filter(p => p.other !== null && p.column !== p.other)
            const lone = pairs.filter(p => p.other === null).map(p => p.column)
            const taken = pairs.map(p => p.other).concat(s.rightKeys)
            const extra = rightCols.filter(c => taken.indexOf(c) < 0)
            const one = x => String(x).replace(/\s+/g, ' ')
            colsPart = h('div', null,
                // all ticked = "all columns that are in both tables", also columns that come later
                checkList(can, chosen, next => { s.columns = next.length === can.length ? null : next; changed(true) }),
                alike.length ? h('div', { class: 'help', text: 'Other name in the second table: ' + alike.map(p => one(p.column) + ' = ' + one(p.other)).join(', ') + '.' }) : null,
                lone.length ? h('div', { class: 'help', text: 'Not in the second table, so not compared: ' + lone.map(one).join(', ') + '.' }) : null,
                extra.length ? h('div', { class: 'help', text: 'Only in the second table, so left out: ' + extra.map(one).join(', ') + '.' }) : null)
        }
        const counts = liveBox(() => {
            const info = resultInfo()
            if (!info || info.changed === undefined) return null
            return [h('div', { class: 'msg info countline', title: 'Counted over all rows, also the rows that are not shown' },
                h('b', { text: nf(info.changed) }), ' changed · ', h('b', { text: nf(info.added) }), ' added · ',
                h('b', { text: nf(info.removed) }), ' removed · ', h('b', { text: nf(info.same) }), ' same'),
            info.dupKeys ? h('div', { class: 'msg warn', text: nf(info.dupKeys) + (info.dupKeys === 1 ? ' key is' : ' keys are') + ' used by more than one row (for example ' + info.dupExample +
                '). Such rows are paired in order: the 1st with the 1st, the 2nd with the 2nd. Add a key column to make every key different.' }) : null]
        })
        return h('div', null,
            h('p', { class: 'intro', text: 'Compares this table with another version of it and shows what changed: rows that were added, removed or changed, with the old and the new value. Example: compare BQ revision 2 with revision 1 by Item, to see every rate, quantity and amount that is different.' }),
            frow('Second table', sourcePicker(s.source, full => {
                s.columns = null
                if (full) { // another table: its key columns are found again
                    s.rightKeys = (s.rightKeys || []).map(() => '')
                    if (S.autoKeys === s) s.leftKeys = (s.leftKeys || []).map(() => '')
                    S.guessKeys = s
                }
                changed(full)
            })),
            r.error ? h('div', { class: 'msg error', text: r.error }) : null,
            frow('This table is', selectEl([['new', 'the NEW version (second table = old)'], ['old', 'the OLD version (second table = new)']], s.side === 'old' ? 'old' : 'new', v => { s.side = v; changed(true) })),
            frowTop('Match rows by', keyBox),
            counts,
            frowTop('Columns to compare', colsPart),
            frow('Count as the same', checkEl('Upper / lower case (M2 = m2)', !!s.ignoreCase, v => { s.ignoreCase = v; changed(true) }),
                checkEl('Extra spaces', !!s.ignoreSpaces, v => { s.ignoreSpaces = v; changed(true) })),
            frow('Number tolerance', textEl(s.tolerance === undefined ? 0.005 : s.tolerance, v => { s.tolerance = v; typed() }, { class: 'w-val' }),
                h('span', { class: 'help', text: 'Numbers this close count as the same. Text numbers like "1,200.50" are read as numbers.' })),
            frow('Show', selectEl([['changes', 'Only rows that are Added, Removed or Changed'], ['all', 'All rows (also the rows that are the Same)']], s.show === 'all' ? 'all' : 'changes', v => { s.show = v; changed(true) })),
            frow('Layout', selectEl([['side', 'Columns: X (old), X (new), X (diff)'], ['text', 'One cell: old → new']], s.layout === 'text' ? 'text' : 'side', v => { s.layout = v; changed(true) })),
            frow('Status column name', textEl(s.statusName, v => { s.statusName = v; typed() }, { placeholder: 'Status' })),
            h('div', { class: 'help', text: 'The rows are in the order of the new table. A removed row comes after the row that was above it in the old table, so it stays in its section. "(diff)" is new minus old; a missing side counts as 0, so the column adds up to the total change.' }))
    }

    const WINDOW_EXAMPLE = {
        runtotal: '10, 20, 5 gives 10, 30, 35. Blank cells count as 0.',
        runcount: 'Gives 1, 2, 3… and starts again at 1 for each group.',
        pcttotal: '10, 30, 60 gives 10%, 30%, 60%: each row as a part of the whole table.',
        pctgroup: 'Each row as a part of the total of its own group (tick the group columns below).',
        cumpct: '10, 30, 60 gives 10%, 40%, 100%: the running total as a part of the total.',
        rankdesc: '50, 80, 80, 20 gives 3, 1, 1, 4. Equal values share a rank. Blank cells get no rank.',
        rankasc: '50, 80, 80, 20 gives 2, 3, 3, 1. Equal values share a rank. Blank cells get no rank.',
        diff: '10, 15, 12 gives blank, 5, -3.',
        pctchange: '100, 110, 99 gives blank, 10%, -10%.',
        prev: 'A, B, C gives blank, A, B: the value of the row above.',
        next: 'A, B, C gives B, C, blank: the value of the row below.',
        movavg: 'With 3 rows: the average of this row and the 2 rows above it.'
    }

    function formWindow(s) {
        const cols = columnsBefore()
        const op = s.op || 'runtotal'
        const groups = (s.groupBy || []).filter(c => cols.indexOf(c) >= 0)
        return h('div', null,
            h('p', { class: 'intro', text: 'Adds a column that is calculated down the rows: a running total, a rank, the % of the total, the change from the row above… It can start again for each group. Example: running total of Amount, starting again for each Section.' }),
            frow('Calculation', selectEl(opts(E.WINDOW_OPS), op, v => { s.op = v; changed(true) })),
            h('div', { class: 'help', text: 'Example: ' + WINDOW_EXAMPLE[op] }),
            op === 'runcount' ? null : frow('Of column', selectEl(cols, s.column, v => { s.column = v; changed(true) }, '(pick a column)')),
            op === 'movavg' ? frow('Number of rows', textEl(s.n === undefined ? 3 : s.n, v => { s.n = v; typed() }, { class: 'w-val' })) : null,
            frowTop('Start again for each', h('div', null,
                checkList(cols, groups, next => { s.groupBy = next; changed(true) }),
                h('div', { class: 'help', text: 'Tick none to go down the whole table. Tick Section to start again in every section.' }))),
            frow('New column name', textEl(s.name, v => { s.name = v; typed() }, { placeholder: E.windowName(s) })),
            h('div', { class: 'help', text: 'The rows are used in the order they have now: add a Sort step before this one if needed. Numbers typed as text ("1,200.50") are read as numbers.' }))
    }

    // Small tick buttons for the columns inside a rule (they take less room than a list)
    function chipTicks(all, chosen, onChange) {
        const box = h('div', { class: 'chips ticks' })
        const one = x => String(x).replace(/\s+/g, ' ')
        all.concat(chosen.filter(c => all.indexOf(c) < 0)).forEach(c => {
            const on = chosen.indexOf(c) >= 0, gone = all.indexOf(c) < 0
            box.appendChild(h('button', {
                class: 'chip' + (on ? ' on' : ''), 'aria-pressed': on ? 'true' : 'false', title: gone ? 'This column is not in the table now. Click to take it out.' : c,
                text: (on ? '✓ ' : '') + one(c) + (gone ? ' (missing)' : ''),
                onclick: () => onChange(on ? chosen.filter(x => x !== c) : all.filter(x => x === c || chosen.indexOf(x) >= 0))
            }))
        })
        if (!box.childNodes.length) box.appendChild(h('span', { class: 'muted', text: 'No columns.' }))
        return box
    }

    function formValidate(s) {
        const cols = columnsBefore(), t = inputTable()
        if (!Array.isArray(s.rules)) s.rules = []
        const guess = re => cols.filter(c => re.test(String(c).replace(/\s+/g, ' ')))[0] || ''
        // a new rule of a kind; it keeps the column(s) of the rule it replaces
        const makeRule = (kind, old) => {
            old = old || {}
            const oldCols = Array.isArray(old.columns) ? old.columns : (old.column ? [old.column] : [])
            switch (kind) {
                case 'range': return { kind: kind, column: oldCols[0] || '', min: '', max: '' }
                case 'oneof': return { kind: kind, column: oldCols[0] || '', values: [] }
                case 'product': return { kind: kind, a: guess(/qty|quantity/i), b: guess(/rate|price/i), result: guess(/amount|amt|total/i), tolerance: 0.01 }
                case 'sum': return { kind: kind, columns: [], result: '', tolerance: 0.01 }
            }
            return { kind: kind, columns: old.kind === 'sum' ? [] : oldCols }
        }
        const colSel = (r, key, ph) => selectEl(cols, r[key] || '', v => { r[key] = v; changed(true) }, ph || '(column)')
        const tolRow = r => h('div', { class: 'row' }, h('span', { class: 'muted small', text: 'Allow a difference of' }),
            textEl(r.tolerance === undefined ? 0.01 : r.tolerance, v => { r.tolerance = v; typed() }, { class: 'w-val' }))
        const box = h('div', { class: 'rules checks' })
        s.rules.forEach((r, i) => {
            let body
            switch (r.kind) {
                case 'range':
                    body = [colSel(r, 'column'), h('div', { class: 'row' }, h('span', { class: 'muted small', text: 'from' }),
                        textEl(r.min, v => { r.min = v; typed() }, { class: 'w-val', placeholder: 'no limit' }), h('span', { class: 'muted small', text: 'to' }),
                        textEl(r.max, v => { r.max = v; typed() }, { class: 'w-val', placeholder: 'no limit' }))]
                    break
                case 'oneof':
                    body = [colSel(r, 'column'),
                        textEl((r.values || []).join(', '), v => { r.values = v.split(',').map(x => x.trim()).filter(x => x !== ''); typed() },
                            { class: 'w-full', placeholder: 'Allowed values, with commas: M2, M3, No' }),
                        r.column && t ? h('button', { class: 'link small', text: 'Use the values that are in the column now', onclick: () => {
                            r.values = E.distinctValues(t, r.column, 60).values.filter(x => !E.isBlank(x.value)).map(x => String(x.value).trim())
                            changed(true)
                        } }) : null]
                    break
                case 'product':
                    body = [h('div', { class: 'row eq' }, colSel(r, 'a', '(column A)'), h('span', { text: '×' }), colSel(r, 'b', '(column B)')),
                        h('div', { class: 'row eq' }, h('span', { text: '=' }), colSel(r, 'result', '(result column)')), tolRow(r)]
                    break
                case 'sum':
                    body = [chipTicks(cols, r.columns || [], next => { r.columns = next; changed(true) }),
                        h('div', { class: 'row eq' }, h('span', { class: 'muted small', text: 'add up to' }), colSel(r, 'result', '(result column)')), tolRow(r)]
                    break
                default:
                    body = [chipTicks(cols, r.columns || [], next => { r.columns = next; changed(true) }),
                        r.kind === 'unique' && (r.columns || []).length > 1 ? h('div', { class: 'help', text: 'The ticked columns together must not repeat.' }) : null]
            }
            box.appendChild(h('div', { class: 'rule' },
                h('div', { class: 'row' }, h('b', { class: 'kw', text: String(i + 1) }),
                    selectEl(opts(E.VALIDATE_KINDS), r.kind, v => { s.rules[i] = makeRule(v, r); changed(true) }),
                    h('span', { class: 'grow' }),
                    h('button', { class: 'icon danger', text: '✕', title: 'Remove this rule', onclick: () => { s.rules.splice(i, 1); changed(true) } })),
                body))
        })
        const counts = liveBox(() => {
            const info = resultInfo()
            if (!info || info.total === undefined) return null
            return [h('div', { class: 'msg countline ' + (info.bad ? 'warn' : 'ok'), text: info.bad ?
                nf(info.bad) + ' of ' + nf(info.total) + (info.bad === 1 ? ' rows has a problem' : ' rows have a problem') :
                'No problems: all ' + nf(info.total) + ' rows pass the rules' }),
            info.samples.length ? h('div', { class: 'issues small' }, info.samples.slice(0, 3).map(x => h('div', { title: x.text }, h('b', { text: 'Row ' + nf(x.row) + ': ' }), x.text))) : null]
        })
        return h('div', null,
            h('p', { class: 'intro', text: 'Checks every row against your rules and writes what is wrong in a new column. A blank cell means the row is fine. No formulas needed. Example: Amount must be Qty × Rate, Unit must not be blank, Item must not repeat.' }),
            counts,
            frowTop('Rules', h('div', null, box,
                h('button', { class: 'link', text: '+ Add a rule', onclick: () => { s.rules.push(makeRule('notblank')); changed(true) } }))),
            frow('Name of the new column', textEl(s.name, v => { s.name = v; typed() }, { placeholder: 'Issues' })),
            frow('Keep', selectEl([['all', 'All rows'], ['bad', 'Only rows with a problem'], ['good', 'Only rows without a problem']], s.only || 'all', v => { s.only = v; changed(true) })),
            h('div', { class: 'help', text: 'Numbers typed as text ("1,200.50", "RM 50") are read as numbers. In "A × B" a row is skipped when one of the three cells is blank. Row numbers in the messages are the row numbers before this step.' }))
    }

    function formCleanNames(s) {
        const cols = columnsBefore()
        const after = E.cleanColumnNames(cols, s)
        const show = x => String(x).replace(/\r\n|\r|\n/g, '⏎')
        const tbl = h('table', { class: 'keys names' })
        let n = 0
        cols.forEach((c, i) => {
            if (c === after[i]) return
            n++
            tbl.appendChild(h('tr', null, h('td', { class: 'old', text: show(c), title: c }), h('td', { class: 'muted', text: '→' }), h('td', { text: show(after[i]), title: after[i] })))
        })
        return h('div', null,
            h('p', { class: 'intro', text: 'Tidies all column names in one go. Example: "PODIUM⏎(Qty) " (with a line break and a space at the end) becomes "PODIUM (Qty)". Two columns never get the same name.' }),
            frow('Clean', checkEl('Line breaks become a space', s.lineBreaks !== false, v => { s.lineBreaks = v; changed(true) }),
                checkEl('Remove extra spaces', s.spaces !== false, v => { s.spaces = v; changed(true) }),
                checkEl('Remove symbols', !!s.symbols, v => { s.symbols = v; changed(true) }, 'Removes every character that is not a letter, a digit, a space or one of _ - ( ) % /')),
            frow('Letters', selectEl([['keep', 'Keep as they are'], ['proper', 'Capitalize Each Word'], ['upper', 'UPPER CASE'], ['lower', 'lower case']], s.case || 'keep', v => { s.case = v; changed(true) })),
            frowTop(n ? nf(n) + (n === 1 ? ' name changes' : ' names change') : 'Names', n ? tbl : h('span', { class: 'muted', text: 'No name changes: the names are clean already.' })),
            h('div', { class: 'help', text: 'Steps after this one must use the new names. Put this step near the top, right after the source.' }))
    }


    // ---------- steps list ----------

    // What a step did to the table: "240 → 12 rows", "+1 column". Shown small under the step.
    function impact(i) {
        const sn = S.res && S.res.snapshots
        if (!sn || !sn[i]) return null
        const t = sn[i]
        if (i === 0) return { text: t.rows.length + ' rows · ' + t.columns.length + ' columns', title: 'The source has ' + t.rows.length + ' rows and ' + t.columns.length + ' columns' }
        const p = sn[i - 1]
        if (!p) return null
        const dr = t.rows.length - p.rows.length, dc = t.columns.length - p.columns.length
        const parts = []
        if (dr) parts.push(p.rows.length + ' → ' + t.rows.length + ' rows')
        if (dc) parts.push((dc > 0 ? '+' : '−') + Math.abs(dc) + ' column' + (Math.abs(dc) === 1 ? '' : 's'))
        if (!parts.length) {
            if (S.query.steps[i - 1] && S.query.steps[i - 1].disabled) return null
            parts.push('same size')
        }
        const lost = dr < 0 && p.rows.length > 0 && t.rows.length === 0
        return { text: parts.join(' · '), warn: lost, title: 'Before this step: ' + p.rows.length + ' rows × ' + p.columns.length + ' columns. After: ' + t.rows.length + ' × ' + t.columns.length + '.' + (lost ? ' This step removed every row.' : '') }
    }

    function renderSteps() {
        const ol = document.getElementById('steps')
        ol.innerHTML = ''
        const res = S.res || {}
        const item = (i, label, sum, bad, skipped, off) => {
            const imp = impact(i)
            const li = h('li', { class: (S.sel === i ? 'sel' : '') + (bad ? ' bad' : '') + (skipped ? ' skipped' : '') + (off ? ' off' : ''), tabindex: '0',
                'aria-label': (i === 0 ? 'Source' : 'Step ' + i + ': ' + label) + (S.sel === i ? ' (selected)' : '') },
                h('span', { class: 'num', text: i === 0 ? '•' : String(i) }),
                h('div', { class: 'txt' }, h('div', { class: 'lbl', text: label }), h('div', { class: 'sum', text: sum, title: sum }),
                    imp ? h('div', { class: 'imp' + (imp.warn ? ' warn' : ''), text: imp.text, title: imp.title }) : null))
            const pick = () => { S.sel = i; S.pvFilter = null; renderSteps(); renderForm(); renderPreview() }
            li.addEventListener('click', pick)
            li.addEventListener('keydown', ev => {
                if (ev.target !== li) return
                if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); pick(); const x = document.querySelector('#steps li.sel'); if (x) x.focus() }
                else if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
                    ev.preventDefault()
                    const all = document.querySelectorAll('#steps li'), k = Math.max(0, Math.min(all.length - 1, i + (ev.key === 'ArrowDown' ? 1 : -1)))
                    if (all[k]) all[k].focus()
                }
            })
            return li
        }
        ol.appendChild(item(0, 'Source', E.sourceLabel(S.query.source), res.errorStep === -1, false))
        S.query.steps.forEach((s, k) => {
            const li = item(k + 1, E.STEP_LABELS[s.type] || s.type, (s.disabled ? '(off) ' : '') + E.stepSummary(s), res.errorStep === k,
                res.errorStep !== null && res.errorStep !== undefined && res.errorStep < k, !!s.disabled)
            const tools = h('div', { class: 'tools' },
                h('button', { text: s.disabled ? '○' : '●', title: s.disabled ? 'Turn this step on' : 'Turn this step off (keep it, but skip it)',
                    'aria-label': s.disabled ? 'Turn step ' + (k + 1) + ' on' : 'Turn step ' + (k + 1) + ' off',
                    onclick: ev => { ev.stopPropagation(); s.disabled = !s.disabled; if (!s.disabled) delete s.disabled; changed(true) } }),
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
        const gone = S.query.steps.splice(k, 1)[0]
        if (S.sel > k) S.sel = Math.max(0, S.sel - 1)
        changed(true)
        PQ.shell.toast('Deleted step "' + (E.STEP_LABELS[gone.type] || gone.type) + '"', '', 'Undo', () => undo())
    }

    function addStep(type, props) {
        const step = E.newStep(type)
        if (props) Object.keys(props).forEach(k => { step[k] = props[k] })
        const cols = (S.res && S.res.snapshots[S.sel]) ? S.res.snapshots[S.sel].columns : []
        if (type === 'custom') step.name = E.uniqueName(cols, 'Custom')
        if (type === 'extract') step.name = E.uniqueName(cols, 'Extracted')
        if (type === 'index') step.name = E.uniqueName(cols, 'Index')
        if (type === 'combine') step.name = E.uniqueName(cols, 'Merged')
        if (type === 'append' && !step.sources.length) step.sources.push({ type: 'range', sheet: '', address: '' })
        if (type === 'conditional') step.name = E.uniqueName(cols, step.name || 'Result')
        if (type === 'merge') S.guessKeys = step
        if (type === 'compare') S.guessKeys = step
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
                    const hit = !q || searchRank(t, q) > 0
                    const vis = q ? hit : isOpen(gi)
                    b.classList.toggle('hidden', !vis)
                    if (hit) any = true
                })
                g.head.classList.toggle('open', q ? any : isOpen(gi))
                g.head.classList.toggle('hidden', !!q && !any)
            })
            tpl.classList.toggle('hidden', !!q) // templates show when not searching
            none.classList.toggle('hidden', !q || groups.some(g => g.types.some(t => searchRank(t, q) > 0)))
        }
        // 3 = the name starts with the text, 2 = the name has it, 1 = the help text or another word people use for it has it
        function searchRank(t, q) {
            const label = String(E.STEP_LABELS[t]).toLowerCase()
            if (label.indexOf(q) === 0) return 3
            if (label.indexOf(q) > 0) return 2
            return (STEP_HELP[t] + ' ' + t + ' ' + (STEP_WORDS[t] || '')).toLowerCase().indexOf(q) >= 0 ? 1 : 0
        }
        const none = h('div', { class: 'mnone muted hidden', text: 'No step found. Try another word, for example: join, total, split, blank, date.' })
        m.appendChild(none)
        const tpl = h('div', { class: 'tpl' })
        m.appendChild(tpl)
        search.addEventListener('input', show)
        search.addEventListener('keydown', ev => {
            if (ev.key === 'Escape') { m.classList.add('hidden'); return }
            if (ev.key !== 'Enter') return
            // the best match: a step whose NAME has the text comes before one that only mentions it. No match: nothing happens.
            const q = search.value.trim().toLowerCase()
            let best = null, rank = 0
            Array.prototype.forEach.call(m.querySelectorAll('button.mi[data-type]:not(.hidden)'), b => {
                const r = q ? searchRank(b.getAttribute('data-type'), q) : 1
                if (r > rank) { rank = r; best = b }
            })
            if (best) best.click()
        })
        show()
        document.getElementById('btnAdd').onclick = ev => {
            ev.stopPropagation()
            closeColMenu()
            m.classList.toggle('hidden')
            if (!m.classList.contains('hidden')) { search.value = ''; show(); renderTemplates(tpl); try { search.focus() } catch (e) { /* ignore */ } }
        }
        document.addEventListener('click', ev => { if (!m.contains(ev.target)) m.classList.add('hidden') })
        document.addEventListener('keydown', ev => {
            if (ev.key === 'Escape' && !m.classList.contains('hidden')) { m.classList.add('hidden'); try { document.getElementById('btnAdd').focus() } catch (e) { /* ignore */ } }
        })
    }

    // ---------- step templates (saved on this computer) ----------

    const TPL_KEY = 'pq_templates'
    const BUILTIN_TEMPLATES = [
        { name: 'Tidy table', builtin: true, steps: [{ type: 'removeblank', columns: [] }, { type: 'errors', columns: [], mode: 'replace', value: '' }] }
    ]
    function savedTemplates() {
        try { return JSON.parse(window.localStorage.getItem(TPL_KEY) || '[]') || [] } catch (e) { return [] }
    }
    function storeTemplates(list) {
        try { window.localStorage.setItem(TPL_KEY, JSON.stringify(list)); return true } catch (e) { return false }
    }
    // Put ready-made steps after the selected step, as ONE change (one Undo), and select the last of them.
    function addSteps(list) {
        const steps = JSON.parse(JSON.stringify(list || []))
        if (!steps.length) return 0
        flushPending()
        S.query.steps.splice.apply(S.query.steps, [S.sel, 0].concat(steps))
        S.sel = S.sel + steps.length
        S.pvFilter = null
        changed(true)
        return steps.length
    }
    function useTemplate(t) {
        const steps = JSON.parse(JSON.stringify(t.steps || []))
        if (!steps.length) return
        document.getElementById('addMenu').classList.add('hidden')
        addSteps(steps)
        status('Added ' + steps.length + ' step(s) from template "' + t.name + '". Steps with a red mark need a column picked: click them.', 'ok')
    }
    function renderTemplates(box) {
        box.innerHTML = ''
        const mine = savedTemplates()
        box.appendChild(h('div', { class: 'mg static', text: 'Templates' }))
        BUILTIN_TEMPLATES.concat(mine).forEach((t, i) => {
            const row = h('div', { class: 'tpl-row' },
                h('button', { class: 'mi', title: (t.steps || []).map(x => E.STEP_LABELS[x.type] || x.type).join(' → '), onclick: () => useTemplate(t) },
                    t.name, h('span', { class: 'd', text: (t.steps || []).length + ' step(s)' + (t.builtin ? ' · built in' : '') })))
            if (!t.builtin) row.appendChild(h('button', {
                class: 'icon danger', text: '✕', title: 'Delete this template',
                onclick: ev => {
                    ev.stopPropagation()
                    const list = savedTemplates()
                    const gone = list.splice(i - BUILTIN_TEMPLATES.length, 1)[0]
                    storeTemplates(list)
                    renderTemplates(box)
                    PQ.shell.toast('Deleted template "' + gone.name + '"', '', 'Undo', () => { const l = savedTemplates(); l.push(gone); storeTemplates(l); renderTemplates(box) })
                }
            }))
            box.appendChild(row)
        })
        const n = S.query.steps.length
        const name = h('input', { type: 'text', class: 'tpl-name', placeholder: 'Template name', spellcheck: 'false', value: S.query.name + ' steps' })
        const saveT = () => {
            const nm = name.value.trim()
            if (!nm) { name.focus(); return }
            const list = savedTemplates().filter(t => t.name.toLowerCase() !== nm.toLowerCase())
            list.push({ name: nm, steps: JSON.parse(JSON.stringify(S.query.steps)), saved: new Date().toISOString() })
            if (!storeTemplates(list)) { status('Could not save the template on this computer.', 'error'); return }
            renderTemplates(box)
            status('Saved template "' + nm + '" (' + n + ' steps). Use it from "+ Add step" in any query.', 'ok')
        }
        name.addEventListener('keydown', ev => { if (ev.key === 'Enter') saveT() })
        name.addEventListener('click', ev => ev.stopPropagation())
        box.appendChild(h('div', { class: 'row tpl-save' }, name,
            h('button', { text: 'Save my ' + n + ' steps', disabled: !n, title: 'Keep all steps of this query as a template, to add them to other queries', onclick: ev => { ev.stopPropagation(); saveT() } })))
    }

    // ---------- undo / redo (Ctrl+Z / Ctrl+Y) ----------

    function snapshot() { return JSON.stringify({ source: S.query.source, steps: S.query.steps }) } // not the name: it is saved separately
    function recordHistory() {
        const j = snapshot()
        if (S.hist[S.hpos] && S.hist[S.hpos].q === j) { S.hist[S.hpos].sel = S.sel; return }
        S.hist = S.hist.slice(0, S.hpos + 1)
        S.hist.push({ q: j, sel: S.sel })
        if (S.hist.length > 200) S.hist.shift()
        S.hpos = S.hist.length - 1
        updateUndoButtons()
    }
    function flushPending() {
        if (S.timer) {
            clearTimeout(S.timer)
            S.timer = null
            S.pendingFull = false
            recordHistory()
        }
    }
    function goHistory(d) {
        flushPending()
        const k = S.hpos + d
        if (k < 0 || k >= S.hist.length) { status(d < 0 ? 'Nothing to undo.' : 'Nothing to redo.'); return }
        const sel = d < 0 ? S.hist[S.hpos].sel : S.hist[k].sel
        S.hpos = k
        const q = JSON.parse(S.hist[k].q)
        S.query.source = q.source
        S.query.steps = q.steps
        S.sel = Math.min(sel || 0, S.query.steps.length)
        S.dirty = true
        recompute()
        renderForm()
        setSaveChip()
        updateUndoButtons()
        status(d < 0 ? 'Undone. Ctrl+Y to redo.' : 'Redone.')
    }
    function undo() { goHistory(-1) }
    function redo() { goHistory(1) }
    function updateUndoButtons() {
        const u = document.getElementById('btnUndo'), r = document.getElementById('btnRedo')
        if (u) u.disabled = S.hpos <= 0 && !S.timer
        if (r) r.disabled = S.hpos >= S.hist.length - 1
    }
    function bindUndo() {
        S.hist = []
        S.hpos = -1
        if (S.draftHist && S.draftHist.hist && S.draftHist.hist.length) { S.hist = S.draftHist.hist; S.hpos = Math.min(S.draftHist.hpos, S.hist.length - 1) }
        S.draftHist = null
        recordHistory()
        const u = document.getElementById('btnUndo'), r = document.getElementById('btnRedo')
        if (u) u.onclick = undo
        if (r) r.onclick = redo
        updateUndoButtons()
        document.addEventListener('keydown', ev => {
            if (!(ev.ctrlKey || ev.metaKey) || ev.altKey) return
            const k = String(ev.key).toLowerCase()
            const tg = ev.target && ev.target.tagName
            // inside a box the box's own undo works first; not while the Load window is open
            if ((tg === 'INPUT' && ev.target.type !== 'checkbox' && ev.target.type !== 'radio') || tg === 'TEXTAREA' || tg === 'SELECT') return
            const dlg = document.getElementById('loadDlg')
            if (dlg && !dlg.classList.contains('hidden')) return
            if (k === 'z' && !ev.shiftKey) { ev.preventDefault(); undo() }
            else if (k === 'y' || (k === 'z' && ev.shiftKey)) { ev.preventDefault(); redo() }
        })
    }

    // ---------- plain-words error help with one-click fixes ----------

    // stepIndex: -1 = source. inForm: shown inside the step settings (so "open settings" fixes are not needed)
    function errorHelp(stepIndex, inForm) {
        const step = stepIndex >= 0 ? S.query.steps[stepIndex] : null
        const help = E.explainError(S.res.errorObj || S.res.error, step)
        const where = stepIndex < 0 ? 'Source' : 'Step ' + (stepIndex + 1) + ' (' + (E.STEP_LABELS[step.type] || step.type) + ')'
        const box = h('div', { class: 'msg error errhelp' },
            h('div', { class: 'why' }, h('b', { text: where + ': ' }), help.reason),
            h('div', { class: 'tech small', text: 'Message: ' + S.res.error }))
        // the missing column existed earlier: say which step took it away
        const eo = S.res.errorObj
        if (eo && eo.code === 'nocolumn' && stepIndex > 0 && !/second table/.test(String(S.res.error))) {
            let k = -1
            for (let i = stepIndex; i >= 0 && k < 0; i--) if (S.res.snapshots[i] && E.findColumn(S.res.snapshots[i].columns, eo.column) >= 0) k = i
            if (k >= 0 && k < stepIndex) {
                const st = S.query.steps[k]
                help.reason = 'This step uses the column "' + eo.column + '". It existed until step ' + (k + 1) + ' (' + (E.STEP_LABELS[st.type] || st.type) + '), which removed or renamed it.'
                help.fixes.splice(Math.max(0, help.fixes.length - 1), 0, { label: 'Go to step ' + (k + 1), kind: 'goto', step: k + 1 })
            }
        }
        const fixes = help.fixes.filter(f => !(inForm && (f.kind === 'form' || (f.kind === 'source' && (stepIndex < 0 || step.type === 'append' || step.type === 'merge')))))
        if (fixes.length) {
            box.appendChild(h('div', { class: 'row fixes' }, h('span', { class: 'small', text: 'Fix:' }),
                fixes.map(f => h('button', { class: f.kind === 'column' || f.kind === 'rename' ? 'fix main' : 'fix', text: f.label, onclick: () => applyFix(f, stepIndex) }))))
        }
        return box
    }
    function applyFix(f, stepIndex) {
        const step = stepIndex >= 0 ? S.query.steps[stepIndex] : null
        if (f.kind === 'goto') { setForm(false); selectStep(f.step); return }
        S.sel = stepIndex + 1
        if (f.kind === 'column' && step) {
            const n = E.replaceColumnRefs(step, f.from, f.to, f.side)
            status('Changed ' + n + ' place(s) from "' + f.from + '" to "' + f.to + '". Ctrl+Z to undo.', 'ok')
        } else if (f.kind === 'rename' && step) step[f.key] = f.value
        else if (f.kind === 'disable' && step) step.disabled = true
        else if (f.kind === 'source' || f.kind === 'form') {
            setForm(false)
            renderSteps()
            renderForm()
            renderPreview()
            try { const x = document.querySelector('#form select, #form input'); if (x) x.focus() } catch (e) { /* ignore */ }
            return
        }
        changed(true)
    }

    // ---------- column menu (right-click a column header, or its ▾) ----------

    function closeColMenu() { const m = document.getElementById('colMenu'); if (m) m.remove() }
    function colMenu(col, x, y, cellValue) {
        closeColMenu()
        document.getElementById('addMenu').classList.add('hidden')
        const go = (type, props) => { closeColMenu(); addStep(type, props) }
        const prev = S.sel > 0 ? S.query.steps[S.sel - 1] : null
        const items = [
            ['Sort A → Z', () => go('sort', { column: col, desc: false })],
            ['Sort Z → A', () => go('sort', { column: col, desc: true })],
            ['Filter…', () => go('filter', filterStart(col))]
        ]
        if (cellValue !== undefined) {
            // a date cell is a number inside: show and store it as a date
            const tNow = S.res && S.res.snapshots[S.sel], cj = tNow ? tNow.columns.indexOf(col) : -1
            const isDate = typeof cellValue === 'number' && cj >= 0 && looksDate(tNow.formats[cj])
            const v = E.isBlank(cellValue) ? '' : (isDate ? serialToDate(cellValue) : String(cellValue))
            const vs = v.length > 18 ? v.slice(0, 16) + '…' : v
            items.push(['Keep rows = "' + vs + '"', () => go('filter', E.isBlank(cellValue) ? { column: col, op: 'blank' } : { column: col, op: 'eq', value: v })])
            items.push(['Remove rows = "' + vs + '"', () => go('filter', E.isBlank(cellValue) ? { column: col, op: 'notblank' } : { column: col, op: 'ne', value: v })])
        }
        items.push(null)
        items.push(['Rename…', () => { go('rename', { from: col, to: col }, true); setTimeout(() => { const i = document.querySelectorAll('#form input[type=text]'); if (i.length) { i[i.length - 1].focus(); i[i.length - 1].select() } }, 30) }])
        items.push(['Remove column', () => {
            if (prev && prev.type === 'removecols' && !prev.disabled) { prev.columns = (prev.columns || []).concat([col]); closeColMenu(); changed(true) } // one step for many clicks
            else go('removecols', { columns: [col] })
        }])
        items.push(['Change type', Object.keys(E.TYPES).map(t => [E.TYPES[t], () => go('changetype', { columns: [col], to: t })])])
        items.push(['Group by ' + (col.length > 16 ? col.slice(0, 14) + '…' : col), () => go('groupby', { groupBy: [col], aggs: [{ name: '', op: 'rows', column: '' }] }, true)])
        items.push(['Clean', [
            ['Trim and clean text', () => go('text', { columns: [col], op: 'clean' })],
            ['Replace values…', () => go('replace', { columns: [col] }, true)],
            ['Fill down', () => go('fill', { columns: [col], direction: 'down' })],
            ['Split column…', () => go('split', { column: col }, true)],
            ['Remove blank rows', () => go('removeblank', { columns: [col] })],
            ['Remove errors', () => go('errors', { columns: [col], mode: 'remove' })],
            ['Remove duplicates', () => go('dedupe', { columns: [col] })]
        ]])
        items.push(['If / then column…', () => go('conditional', { rules: [{ column: col, op: 'eq', value: '', valueCol: false, output: '', outputCol: false }] }, true)])
        items.push(['Calculate', [
            ['Running total', () => go('window', { op: 'runtotal', column: col })],
            ['% of total', () => go('window', { op: 'pcttotal', column: col })],
            ['Rank (largest = 1)', () => go('window', { op: 'rankdesc', column: col })],
            ['Change from the row above', () => go('window', { op: 'diff', column: col })],
            ['Row number', () => go('index', {})]
        ]])
        items.push(['Check rule…', () => go('validate', { rules: [{ kind: 'notblank', columns: [col] }] }, true)])
        const m = h('div', { id: 'colMenu', class: 'ctxmenu', role: 'menu' })
        m.appendChild(h('div', { class: 'ctx-title', text: col, title: col }))
        items.forEach(it => {
            if (!it) { m.appendChild(h('div', { class: 'sep' })); return }
            if (Array.isArray(it[1])) {
                const sub = h('div', { class: 'ctxmenu sub' })
                it[1].forEach(si => sub.appendChild(h('button', { class: 'ci', text: si[0], onclick: si[1] })))
                m.appendChild(h('div', { class: 'ci has-sub', tabindex: '0' }, h('span', { text: it[0] }), h('span', { class: 'arr', text: '›' }), sub))
            } else m.appendChild(h('button', { class: 'ci', text: it[0], onclick: it[1] }))
        })
        document.body.appendChild(m)
        const W = window.innerWidth, H = window.innerHeight
        const r = m.getBoundingClientRect()
        m.style.left = Math.max(4, Math.min(x, W - r.width - 4)) + 'px'
        m.style.top = Math.max(4, Math.min(y, H - r.height - 4)) + 'px'
        if (x + r.width + 200 > W) m.classList.add('subs-left')
    }

    // ---------- preview grid ----------

    const serialToDate = E.serialToISO
    const looksDate = E.looksDateFormat

    // Text of a cell the way the preview shows it: { cls, txt }
    function cellText(v, f) {
        let cls = '', txt
        if (E.isBlank(v)) { cls = 'null'; txt = 'null' }
        else if (typeof v === 'number') {
            cls = 'n'
            txt = looksDate(f) ? serialToDate(v) : String(Math.round(v * 1e10) / 1e10)
            if (f && !/^general$/i.test(f)) { // show it the way the number format will show it
                try {
                    const ft = E.formatSample(v, f)
                    if (/ \(red\)$/.test(ft)) { cls += ' red'; txt = ft.slice(0, -6) } else txt = ft
                } catch (e) { /* keep the plain value */ }
            }
        }
        else if (typeof v === 'boolean') txt = v ? 'TRUE' : 'FALSE'
        else if (E.isErrorValue(v)) { cls = 'errv'; txt = v }
        else txt = String(v)
        return { cls: cls, txt: txt }
    }

    // "Show rows": the preview shows only these rows of the table at the selected step (no step is added). mark: { 'row,col': true }
    function showRows(rows, what, mark, focusCol, plain) {
        S.pvFilter = { sel: S.sel, rows: rows.slice(), what: what || 'a problem', mark: mark || {}, col: focusCol, plain: !!plain }
        renderPreview()
    }
    function selectStep(i) { S.sel = Math.max(0, Math.min(i, S.query.steps.length)); S.pvFilter = null; renderSteps(); renderForm(); renderPreview() }

    const PV_HEAD = 150, PV_TAIL = 50 // rows shown from the start and from the end of a long table

    function renderPreview() {
        const body = document.getElementById('pvBody')
        const title = document.getElementById('pvTitle')
        const info = document.getElementById('pvInfo')
        const keepLeft = body.scrollLeft
        body.innerHTML = ''
        title.textContent = S.sel === 0 ? 'Preview: Source' : 'Preview: after step ' + S.sel
        info.textContent = ''
        info.title = ''
        if (!S.res) return
        const t = S.res.snapshots[S.sel]
        if (!t) {
            if (S.res.error && S.res.errorStep !== null) body.appendChild(h('div', { class: 'pv-empty' }, h('div', { text: 'Cannot show the data here because of an error:' }), errorHelp(S.res.errorStep, false)))
            else body.appendChild(h('div', { class: 'pv-empty', text: 'No data' }))
            return
        }
        const prev = S.sel > 0 ? S.res.snapshots[S.sel - 1] : null
        let filter = S.pvFilter && S.pvFilter.sel === S.sel ? S.pvFilter : null
        // "Show these rows" of Change type looks at the table BEFORE the step
        const shown = filter && filter.before && prev ? prev : t
        if (filter && filter.before && !prev) filter = null
        const total = shown.rows.length
        // which rows to draw: all, or the first 150 + the last 50 of a long table, or only the rows of "Show rows"
        let idx = []
        let gapAfter = -1, hidden = 0
        if (filter) idx = filter.rows.filter(r => r < total).slice(0, PV_HEAD + PV_TAIL)
        else if (total <= PV_HEAD + PV_TAIL) for (let i = 0; i < total; i++) idx.push(i)
        else {
            for (let i = 0; i < PV_HEAD; i++) idx.push(i)
            gapAfter = PV_HEAD - 1
            hidden = total - PV_HEAD - PV_TAIL
            for (let i = total - PV_TAIL; i < total; i++) idx.push(i)
        }
        const was = prev && !filter ? ' (before this step: ' + prev.rows.length + ' × ' + prev.columns.length + ')' : ''
        info.textContent = t.rows.length + ' rows × ' + t.columns.length + ' columns' + (hidden ? ' · first ' + PV_HEAD + ' and last ' + PV_TAIL + ' shown' : '')
        info.title = info.textContent + was
        if (filter) {
            const n = filter.rows.length
            body.appendChild(h('div', { class: 'pv-filter', id: 'pvFilter' },
                h('span', { text: 'Showing ' + Math.min(n, idx.length) + ' of ' + total + ' rows' + (filter.before ? ' before this step' : '') + ': ' + (filter.plain ? '' : 'rows with ') + filter.what + (n > idx.length ? ' (first ' + idx.length + ' of ' + n + ')' : '') + ' · ' }),
                h('button', { class: 'link', id: 'pvClear', text: 'Clear', title: 'Show all rows again', onclick: () => { S.pvFilter = null; renderPreview() } })))
        }
        // cells this step changed (only when the rows still line up with the table before the step)
        let changedCol = null
        const lined = !filter && prev && prev.rows.length === t.rows.length
        const prevCol = lined ? t.columns.map(c => prev.columns.indexOf(c)) : null
        const table = h('table', { class: 'grid' })
        const hr = h('tr', null, h('th', { class: 'rn', text: '#' }))
        const ths = []
        shown.columns.forEach(c => {
            const isNew = shown === t && prev && prev.columns.indexOf(c) < 0
            const th = h('th', { class: isNew ? 'new' : '', title: c + '\nRight-click (or ▾) for sort, filter, rename, remove, change type, group by…' },
                h('span', { class: 'hn', text: flatName(c) }),
                h('button', { class: 'hmenu', text: '▾', title: 'Column menu', 'aria-label': 'Menu for column ' + flatName(c), onclick: ev => { ev.stopPropagation(); const r = ev.target.getBoundingClientRect(); colMenu(c, r.left, r.bottom + 2) } }))
            th.addEventListener('contextmenu', ev => { ev.preventDefault(); colMenu(c, ev.clientX, ev.clientY) })
            hr.appendChild(th)
            ths.push(th)
        })
        const thead = h('thead', null, hr)
        if (S.showProfile && shown === t) thead.appendChild(profileRow(t))
        table.appendChild(thead)
        const tb = h('tbody')
        const changedIn = {}
        idx.forEach((ri, k) => {
            const r = shown.rows[ri]
            const tr = h('tr', null, h('td', { class: 'rn', text: String(ri + 1) }))
            for (let j = 0; j < shown.columns.length; j++) {
                const v = r[j]
                const c = cellText(v, shown.formats[j])
                let cls = c.cls
                if (filter && filter.mark[ri + ',' + j]) cls += ' mark'
                if (lined && prevCol[j] >= 0) {
                    const old = prev.rows[ri][prevCol[j]]
                    if (old !== v && !(E.isBlank(old) && E.isBlank(v))) { cls += ' chg'; changedIn[j] = true }
                }
                const td = h('td', { class: cls, text: c.txt, title: cls.indexOf(' chg') >= 0 ? c.txt + '\nBefore this step: ' + cellText(prev.rows[ri][prevCol[j]], prev.formats[prevCol[j]]).txt : c.txt })
                td.addEventListener('contextmenu', ev => { ev.preventDefault(); colMenu(shown.columns[j], ev.clientX, ev.clientY, v) })
                tr.appendChild(td)
            }
            tb.appendChild(tr)
            if (k === gapAfter && hidden) tb.appendChild(h('tr', { class: 'gap' }, h('td', { class: 'rn', text: '…' }),
                h('td', { colspan: String(shown.columns.length), text: '… ' + hidden + ' rows not shown (rows ' + (PV_HEAD + 1) + ' to ' + (total - PV_TAIL) + ') …' })))
        })
        table.appendChild(tb)
        if (!total) body.appendChild(h('div', { class: 'pv-empty', text: 'The table has no rows at this step.' }))
        body.appendChild(table)
        // after a change: bring the new (or changed) column into view and flash it once
        let target = -1
        if (filter && filter.col !== undefined && filter.col !== null) target = shown.columns.indexOf(filter.col)
        else if (S.flashNext && prev && shown === t) {
            for (let j = t.columns.length - 1; j >= 0 && target < 0; j--) if (prev.columns.indexOf(t.columns[j]) < 0) target = j
            if (target < 0) { const ch = Object.keys(changedIn); if (ch.length && ch.length <= 3) target = +ch[0] }
        }
        const flash = S.flashNext
        S.flashNext = false
        body.scrollLeft = keepLeft
        if (target >= 0 && ths[target]) {
            const th = ths[target]
            const left = th.offsetLeft, right = left + th.offsetWidth
            if (right > body.scrollLeft + body.clientWidth || left < body.scrollLeft + 40) body.scrollLeft = Math.max(0, right - body.clientWidth + 24)
            if (flash || filter) { th.classList.add('flash'); setTimeout(() => th.classList.remove('flash'), 1200) }
        }
    }

    // Column profile under the headers: a filled / blank / error bar, distinct count, min / max.
    function shortVal(v, fmt) {
        if (typeof v === 'number') {
            if (E.looksDateFormat(fmt)) return E.serialToISO(v)
            const a = Math.abs(v)
            return a >= 1e6 ? (v / 1e6).toFixed(1) + 'M' : String(Math.round(v * 100) / 100)
        }
        const s = String(v)
        return s.length > 10 ? s.slice(0, 9) + '…' : s
    }
    function profileRow(t) {
        const tr = h('tr', { class: 'prof' }, h('th', { class: 'rn', title: 'Column profile (whole table, not only the rows shown)', text: 'ⓘ' }))
        profileOf(t).forEach((p, j) => {
            const n = p.rows || 1
            const pct = x => (Math.round(x / n * 1000) / 10) + '%'
            const filled = p.rows - p.blanks - p.errors
            const bar = h('div', { class: 'pbar' },
                h('span', { class: 'pf', style: 'width:' + pct(filled) }), h('span', { class: 'pe', style: 'width:' + pct(p.errors) }),
                h('span', { class: 'pb', style: 'width:' + pct(p.blanks) }))
            const tip = [p.rows + ' rows', filled + ' filled', p.blanks + ' blank', p.errors + ' error(s)', p.distinct + ' distinct' + (p.unique ? ' (all different)' : '')]
            if (p.min !== null && p.min !== undefined) tip.push('min ' + shortVal(p.min, t.formats[j]) + ', max ' + shortVal(p.max, t.formats[j]))
            const line1 = h('div', { class: 'pl' },
                p.errors ? h('span', { class: 'pe-t', text: p.errors + ' err' }) : null,
                p.blanks ? h('span', { class: 'pb-t', text: p.blanks + ' blank' }) : null,
                h('span', { text: p.distinct + ' distinct' }))
            const line2 = p.min !== null && p.min !== undefined ? h('div', { class: 'pl muted', text: shortVal(p.min, t.formats[j]) + ' – ' + shortVal(p.max, t.formats[j]) }) : null
            const th = h('th', { title: tip.join('\n') }, bar, line1, line2)
            if (p.errors) th.appendChild(h('button', { class: 'link small', text: 'Remove errors', onclick: () => addStep('errors', { columns: [t.columns[j]], mode: 'remove' }) }))
            tr.appendChild(th)
        })
        return tr
    }

    // ---------- run ----------

    function recompute() {
        status('Calculating…', 'busy')
        const t0 = Date.now()
        if (S.pvFilter && S.pvFilter.sel !== S.sel) S.pvFilter = null
        try {
            S.res = R.preview(wb(), S.query, S.queries, S.cache)
            if (S.res.error) {
                const st = S.res.errorStep >= 0 ? S.query.steps[S.res.errorStep] : null
                status((S.res.errorStep === -1 ? 'Source' : 'Step ' + (S.res.errorStep + 1)) + ': ' + E.explainError(S.res.errorObj || S.res.error, st).reason, 'error')
            }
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
        S.lastMs = Date.now() - t0
        if (typeof API.onPreview === 'function') setTimeout(() => { try { API.onPreview() } catch (e) { /* an add-on must never break the editor */ } }, 0)
    }

    // Read the source data again (the preview keeps it while you edit, so typing stays quick).
    function reloadData(quiet) {
        R.dropCache(S.cache)
        IO.setFileCache(true)
        S.fileItems = {}
        recompute()
        renderForm()
        if (!quiet) status('Read the data again.', 'ok')
    }
    function bindReload() {
        const b = document.getElementById('btnReload')
        if (b) b.onclick = () => reloadData(false)
        // back in this window after working on the sheet: check if the data changed
        window.addEventListener('focus', () => {
            clearTimeout(S.focusTimer)
            S.focusTimer = setTimeout(() => {
                if (S.timer) return
                try { if (R.cacheChanged(wb(), S.cache)) reloadData(true) } catch (e) { /* ignore */ }
            }, 150)
        })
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
        S.reportDraft = q.report ? PQ.report.normalizeSpec(JSON.parse(JSON.stringify(q.report))) : null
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
        box.appendChild(h('div', { class: 'help', text: 'Drag the fields into Rows / Columns / Values in the WPS PivotTable panel as usual. The layout and the style are put on again by themselves a moment after you drag a field (within about 2 seconds), and on every Load and Refresh. "(as set in WPS)" leaves that setting alone.' }))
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
        const rp = document.getElementById('ldReport')
        rp.classList.toggle('hidden', k !== 'report')
        document.querySelector('#loadDlg .dlg').classList.toggle('wide', k === 'pivot' || k === 'report')
        document.querySelector('#loadDlg .dlg').classList.toggle('rep', k === 'report')
        if (k === 'pivot' && !pv.childNodes.length) renderLayout()
        if (k === 'report' && !rp.childNodes.length && PQ.reportUI) PQ.reportUI.render()
        const lm = document.getElementById('ldMsg')
        if (lm) lm.textContent = ''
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
        if ((k === 'pivot' || k === 'report') && S.styleDraft) {
            if (IO.hasPivotStyle(S.styleDraft)) q.pivotStyle = S.styleDraft; else delete q.pivotStyle
        }
        if (k === 'report' && S.reportDraft) q.report = PQ.report.tidySpec(S.reportDraft)
        S.dirty = true
        updateLoadSummary()
    }

    function openLoadDialog() {
        document.getElementById('ldPivot').innerHTML = ''
        document.getElementById('ldReport').innerHTML = ''
        flushPending()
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
        IO.setFileCache(true) // empties the file cache: Load reads the files fresh
        R.dropCache(S.cache)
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
        if (!keepDraft()) return
        R.notifyChanged()
        window.__pqMinimised = true
        closeWindow()
    }

    // Keep the unsaved query in "pq_draft" (for Minimise, and for opening the window again in another size).
    function keepDraft() {
        readHeader()
        flushPending()
        const draft = { workbook: S.wbName, originalName: S.originalName, query: S.query, sel: S.sel, dirty: S.dirty, at: new Date().toISOString() }
        try { // Undo still works after "Continue editing" (left out when it is very big)
            const hj = JSON.stringify(S.hist)
            if (hj.length < 400000) { draft.hist = S.hist; draft.hpos = S.hpos }
        } catch (e) { /* ignore */ }
        try { app().PluginStorage.setItem('pq_draft', JSON.stringify(draft)) } catch (e) { status('Could not keep your changes: ' + e.message, 'error'); return false }
        return true
    }

    // ---------- window size ----------
    // WPS gives a dialog a fixed size. To change it we try window.resizeTo; where WPS does not allow that,
    // the editor keeps its work (like Minimise) and the add-in opens it again in the new size.
    function markWinSize() {
        const c = pqWinChoice()
        Array.prototype.forEach.call(document.querySelectorAll('#winSizes button'), b => b.classList.toggle('on', b.getAttribute('data-size') === c.mode))
    }

    function setWinSize(choice) {
        const before = pqWinChoice()
        pqSetWinChoice(choice)
        markWinSize()
        const want = pqWinSize(choice)
        if (Math.abs(want.w - window.innerWidth) < 8 && Math.abs(want.h - window.innerHeight) < 8) return
        const w0 = window.innerWidth, h0 = window.innerHeight
        try { window.resizeTo(want.w + (window.outerWidth - w0), want.h + (window.outerHeight - h0)) } catch (e) { /* not allowed */ }
        setTimeout(() => {
            if (window.innerWidth !== w0 || window.innerHeight !== h0) return // it worked
            // open again in the new size, with everything as it is now
            if (!keepDraft()) { pqSetWinChoice(before); markWinSize(); return }
            try { app().PluginStorage.setItem('pq_reopen', JSON.stringify({ workbook: S.wbName, query: S.originalName || '', at: Date.now() })) } catch (e) { /* the panel shows "Continue editing" */ }
            R.notifyChanged()
            window.__pqMinimised = true
            closeWindow()
        }, 150)
    }

    function bindWinSize() {
        markWinSize()
        Array.prototype.forEach.call(document.querySelectorAll('#winSizes button'), b => {
            b.onclick = () => setWinSize({ mode: b.getAttribute('data-size') })
        })
        const grip = document.getElementById('winGrip'), ghost = document.getElementById('winGhost')
        if (!grip || !ghost) return
        grip.ondblclick = () => setWinSize({ mode: 'fit' })
        grip.addEventListener('mousedown', ev => {
            if (ev.button !== 0) return
            ev.preventDefault()
            const x0 = ev.screenX, y0 = ev.screenY, w0 = window.innerWidth, h0 = window.innerHeight
            const max = pqWinMax()
            let w = w0, h = h0, moved = false
            const label = document.createElement('span')
            ghost.innerHTML = ''
            ghost.appendChild(label)
            const move = e => {
                w = Math.round(Math.min(max.w, Math.max(PQ_WIN_MIN[0], w0 + e.screenX - x0)))
                h = Math.round(Math.min(max.h, Math.max(PQ_WIN_MIN[1], h0 + e.screenY - y0)))
                if (Math.abs(w - w0) > 4 || Math.abs(h - h0) > 4) moved = true
                ghost.classList.toggle('hidden', !moved)
                ghost.style.width = Math.min(w, w0) + 'px'
                ghost.style.height = Math.min(h, h0) + 'px'
                label.textContent = w + ' × ' + h + (w > w0 || h > h0 ? '  (bigger: let go to apply)' : '')
            }
            const up = () => {
                document.removeEventListener('mousemove', move, true)
                document.removeEventListener('mouseup', up, true)
                document.body.classList.remove('win-sizing')
                ghost.classList.add('hidden')
                if (moved) setWinSize({ mode: 'custom', w: w, h: h })
            }
            document.body.classList.add('win-sizing')
            document.addEventListener('mousemove', move, true)
            document.addEventListener('mouseup', up, true)
        })
    }

    function bindButtons() {
        bindWinSize()
        document.getElementById('btnSave').onclick = () => {
            try { const q = save(); status('Saved "' + q.name + '". Click Load… to write the result to the workbook.', 'ok') } catch (e) { status(e.message, 'error') }
        }
        document.getElementById('btnLoad').onclick = openLoadDialog
        document.getElementById('btnLoadTo').onclick = openLoadDialog
        document.getElementById('ldCancel').onclick = closeLoadDialog
        document.getElementById('ldGo').onclick = () => {
            // a report must have its fields before it can be loaded: say so in the window, do not close it
            const why = chosenKind() === 'report' && PQ.reportUI ? PQ.reportUI.problem() : ''
            document.getElementById('ldMsg').textContent = why || ''
            if (why) return
            readDialog(); closeLoadDialog(); doLoad()
        }
        // Esc closes the Load window from anywhere; Tab stays inside it
        document.addEventListener('keydown', ev => {
            const dlg = document.getElementById('loadDlg')
            if (dlg.classList.contains('hidden')) return
            if (ev.key === 'Escape') { ev.preventDefault(); closeLoadDialog(); try { document.getElementById('btnLoad').focus() } catch (e) { /* ignore */ } return }
            if (ev.key !== 'Tab') return
            const list = Array.prototype.filter.call(dlg.querySelectorAll('button, input, select, textarea, [tabindex]'), el => !el.disabled && el.offsetParent !== null && el.getAttribute('tabindex') !== '-1')
            if (!list.length) return
            const first = list[0], last = list[list.length - 1]
            if (!dlg.contains(document.activeElement)) { ev.preventDefault(); first.focus() }
            else if (ev.shiftKey && document.activeElement === first) { ev.preventDefault(); last.focus() }
            else if (!ev.shiftKey && document.activeElement === last) { ev.preventDefault(); first.focus() }
        })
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

    function bindProfileToggle() {
        const b = document.getElementById('btnProfile')
        if (!b) return
        const show = () => { b.textContent = S.showProfile ? 'Profile ✓' : 'Profile'; b.classList.toggle('on', !!S.showProfile) }
        b.onclick = () => {
            S.showProfile = !S.showProfile
            try { window.localStorage.setItem('pq_profile', S.showProfile ? '1' : '0') } catch (e) { /* ignore */ }
            show()
            renderPreview()
        }
        show()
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
                if (Array.isArray(draft.hist)) S.draftHist = { hist: draft.hist, hpos: draft.hpos || 0 }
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
        IO.setFileCache(true) // files are read once per 30 s while editing, not on every key press
        S.showProfile = !(function () { try { return window.localStorage.getItem('pq_profile') === '0' } catch (e) { return false } })()
        bindProfileToggle()
        bindUndo()
        bindReload()
        document.addEventListener('click', ev => { const m = document.getElementById('colMenu'); if (m && !m.contains(ev.target)) closeColMenu() })
        document.addEventListener('keydown', ev => { if (ev.key === 'Escape') closeColMenu() })
        recompute()
        renderForm()
        // save chip: also follows changes made outside changed() (query name, Load window)
        setSaveChip()
        const chipSoon = () => setTimeout(setSaveChip, 0)
        document.addEventListener('input', chipSoon, true)
        document.addEventListener('change', chipSoon, true)
        document.addEventListener('click', chipSoon, true)
    }

    API.state = S; API.recompute = recompute; API.renderForm = renderForm; API.renderPreview = renderPreview; API.undo = undo; API.redo = redo
    API.colMenu = colMenu; API.addStep = addStep; API.addSteps = addSteps; API.changed = changed; API.status = status; API.h = h
    API.stylePresets = STYLE_PRESETS; API.savedStyles = savedStyles; API.fixStyle = fixStyle; API.defaultStyle = defaultStyle
    API.selectEl = selectEl; API.textEl = textEl; API.checkEl = checkEl; API.openLoadDialog = openLoadDialog
    API.reloadData = reloadData; API.flatName = flatName; API.selectStep = selectStep; API.showRows = showRows
    init()
})()
