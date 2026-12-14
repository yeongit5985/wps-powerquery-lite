// Queries panel (task pane).
(function () {
    'use strict'
    const R = PQ.runner, IO = PQ.io
    const app = () => window.Application
    let lastWb = '', lastStamp = '', lastNotes = '', busy = false

    function el(tag, cls, text) {
        const e = document.createElement(tag)
        if (cls) e.className = cls
        if (text !== undefined) e.textContent = text
        return e
    }

    function setStatus(text, kind) {
        const s = document.getElementById('status')
        s.innerHTML = ''
        if (!text) return
        const m = el('div', 'msg ' + (kind || 'info'), text)
        s.appendChild(m)
        if (kind === 'ok') setTimeout(() => { if (m.parentNode) m.parentNode.removeChild(m) }, 4000)
    }

    function timeText(iso) {
        if (!iso) return 'never refreshed'
        const d = new Date(iso)
        if (isNaN(d.getTime())) return ''
        const pad = n => (n < 10 ? '0' : '') + n
        return 'refreshed ' + d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes())
    }

    function run(label, fn) {
        if (busy) return
        busy = true
        setStatus(label + '...', 'info')
        setTimeout(() => {
            try {
                const msg = fn()
                setStatus(msg || 'Done', 'ok')
            } catch (e) {
                setStatus(e && e.message ? e.message : String(e), 'error')
            } finally {
                busy = false
                R.notifyChanged()
                render()
            }
        }, 20)
    }

    // A minimised editor leaves its unsaved work in "pq_draft".
    function readDraft() {
        try { return JSON.parse(app().PluginStorage.getItem('pq_draft') || 'null') } catch (e) { return null }
    }

    function renderDraft(wbName) {
        const box = document.getElementById('draft')
        box.innerHTML = ''
        const d = readDraft()
        if (!d || !d.query || !wbName || d.workbook !== wbName) { box.className = 'hidden'; return }
        box.className = 'draft'
        box.appendChild(el('div', 'dt', 'Query editor is minimised'))
        box.appendChild(el('div', 'small', '"' + (d.query.name || 'New query') + '"' + (d.dirty ? ' has unsaved changes.' : '')))
        const acts = el('div', 'row acts')
        const go = el('button', '', 'Continue editing')
        go.id = 'btnResume'
        go.onclick = () => pqOpenEditor(d.originalName || '', null, wbName, true)
        const no = el('button', '', 'Discard')
        no.id = 'btnDiscard'
        no.title = 'Throw away the minimised editor and its unsaved changes'
        no.onclick = () => {
            // no question box: do it, and offer Undo
            let old = ''
            try { old = app().PluginStorage.getItem('pq_draft') || '' } catch (e) { old = '' }
            try { app().PluginStorage.setItem('pq_draft', '') } catch (e) { /* ignore */ }
            renderDraft(wbName)
            if (!old) return
            PQ.shell.toast('Discarded the draft "' + (d.query.name || 'New query') + '".', '', 'Undo', () => {
                try { app().PluginStorage.setItem('pq_draft', old) } catch (e) { setStatus('Could not bring the draft back.', 'error'); return }
                renderDraft(lastWb)
            })
        }
        acts.appendChild(go); acts.appendChild(no)
        box.appendChild(acts)
    }

    // "Load…" on a card: the same choices as the editor's Load window, shown inside the card.
    function toggleLoad(card, q, wbName, btn) {
        const open = card.querySelector('.ldbox')
        if (open) { open.parentNode.removeChild(open); btn.classList.remove('on'); return }
        btn.classList.add('on')
        const box = el('div', 'ldbox')
        const mode = R.loadMode(q)
        const group = 'ld_' + Math.random().toString(36).slice(2)
        const where = el('div', 'ldwhere')
        const go = el('button', 'primary', 'Load')
        const mark = () => {
            const k = (box.querySelector('input:checked') || {}).value || 'table'
            Array.prototype.forEach.call(box.querySelectorAll('.kind'), l => l.classList.toggle('on', l.getAttribute('data-kind') === k))
            where.classList.toggle('off', k === 'none')
            go.textContent = k === 'none' ? 'Save (connection only)' : 'Load'
        }
        Object.keys(R.LOAD_KINDS).forEach(k => {
            const lab = el('label', 'kind')
            lab.setAttribute('data-kind', k)
            lab.title = R.LOAD_HELP[k]
            const r = el('input')
            r.type = 'radio'; r.name = group; r.value = k; r.checked = k === mode
            r.addEventListener('change', mark)
            if (k === 'report' && !q.report) { // a report needs its fields first: they are chosen in the editor
                r.disabled = true
                lab.classList.add('off')
                lab.title = 'Set up the report first: click Edit, then Load…, then Report.'
            }
            lab.appendChild(r)
            lab.appendChild(el('span', '', R.LOAD_KINDS[k]))
            box.appendChild(lab)
        })
        const sheet = el('input'); sheet.type = 'text'; sheet.className = 'w-sheet'
        sheet.value = (q.output && q.output.sheet && q.output.sheet !== q.name) ? q.output.sheet : ''
        sheet.placeholder = q.name
        const cell = el('input'); cell.type = 'text'; cell.className = 'w-cell'
        cell.value = (q.output && q.output.cell) || 'A1'
        where.appendChild(el('span', 'muted small', 'Sheet'))
        where.appendChild(sheet)
        where.appendChild(el('span', 'muted small', 'cell'))
        where.appendChild(cell)
        box.appendChild(where)
        const acts = el('div', 'row acts')
        const cancel = el('button', '', 'Cancel')
        cancel.onclick = () => toggleLoad(card, q, wbName, btn)
        go.onclick = () => {
            const k = (box.querySelector('input:checked') || {}).value || 'table'
            run('Loading ' + q.name, () => {
                const done = R.setLoad(wbName, q.name, k, sheet.value, cell.value)
                if (k === 'none') return 'Saved "' + q.name + '" as connection only (' + done.rowCount + ' rows)'
                try { if (done.lastOutput) IO.activateSheet(IO.workbook(wbName), done.lastOutput.sheet) } catch (e) { /* ignore */ }
                return 'Loaded "' + q.name + '" as ' + R.LOAD_KINDS[k] + ': ' + done.rowCount + ' rows to ' + done.lastOutput.sheet + '!' + done.lastOutput.address
            })
        }
        acts.appendChild(go); acts.appendChild(cancel)
        box.appendChild(acts)
        card.appendChild(box)
        mark()
    }

    // What WPS refused when the PivotTable layout / style was applied (from Load / Refresh, or from the watcher).
    function notesText() {
        try { return app().PluginStorage.getItem('pq_pivot_notes') || '' } catch (e) { return '' }
    }
    function pivotNotes(wbName, q) {
        const lo = q.lastOutput
        let all = {}
        try { all = JSON.parse(notesText() || '{}') || {} } catch (e) { all = {} }
        const live = all[wbName + '|' + lo.sheet + '|' + lo.pivot]
        return live || lo.notes || []
    }

    function render() {
        lastNotes = notesText()
        const list = document.getElementById('list')
        const wbEl = document.getElementById('wbName')
        list.innerHTML = ''
        let wbName = ''
        try { wbName = pqActiveWorkbookName() } catch (e) { wbName = '' }
        lastWb = wbName
        renderDraft(wbName)
        if (!wbName) { wbEl.textContent = 'No workbook open'; return }
        wbEl.textContent = 'Workbook: ' + wbName
        let queries = []
        try { queries = R.listQueries(wbName) } catch (e) { setStatus(e.message, 'error'); return }
        if (!queries.length) {
            list.appendChild(el('div', 'empty', 'No queries yet. Click "+ New", or select a table on a sheet and click "From selection".'))
            return
        }
        queries.forEach(q => {
            const card = el('div', 'card' + (q.lastError ? ' bad' : ''))
            const name = el('div', 'name', q.name)
            const mode = R.loadMode(q)
            name.appendChild(el('span', 'badge k-' + mode, R.LOAD_KINDS[mode]))
            card.appendChild(name)
            const where = mode === 'none' ? 'Not loaded to a sheet' :
                (q.lastOutput ? q.lastOutput.sheet + '!' + q.lastOutput.address : 'Output: ' + R.outputSheetName(q) + ' (not loaded yet)')
            const rows = q.rowCount !== undefined ? ' · ' + q.rowCount + ' rows' : ''
            card.appendChild(el('div', 'meta', where + rows + ' · ' + (q.steps || []).length + ' step(s) · ' + timeText(q.lastRefresh)))
            if (q.lastError) card.appendChild(el('div', 'msg error small', q.lastError))
            const pn = mode === 'pivot' && q.lastOutput ? pivotNotes(wbName, q) : []
            if (pn.length) card.appendChild(el('div', 'msg warn small', 'WPS did not accept: ' + pn.join(', ') + '. The rest of the layout was set.'))
            const acts = el('div', 'row acts')
            const b = (text, fn, cls) => { const x = el('button', cls || '', text); x.onclick = fn; acts.appendChild(x); return x }
            b('Refresh', () => run('Refreshing ' + q.name, () => {
                const r = R.refresh(wbName, q.name)
                return 'Refreshed "' + q.name + '" (' + r.rowCount + ' rows)'
            })).title = 'Run the query again and update the result'
            const ldBtn = b('Load…', () => toggleLoad(card, q, wbName, ldBtn))
            ldBtn.title = 'Choose how to load the result: Table, PivotTable, Plain range or Connection only'
            b('Edit', () => pqOpenEditor(q.name, null, wbName))
            if (q.lastOutput) b('Go to', () => IO.activateSheet(IO.workbook(wbName), q.lastOutput.sheet))
            b('Copy', () => run('Copying ' + q.name, () => {
                const c = R.duplicateQuery(wbName, q.name)
                return 'Copied to "' + c.name + '" (connection only: click Load… to write it to a sheet)'
            })).title = 'Duplicate this query (same source and steps) to try changes safely'
            b('Delete', () => {
                // no question box: delete, and offer Undo (the query definition is saved again; Refresh rebuilds the output)
                const old = JSON.parse(JSON.stringify(q))
                run('Deleting', () => {
                    if (!R.deleteQuery(wbName, q.name, true)) return 'Query "' + q.name + '" was already deleted'
                    delete old.lastOutput; delete old.lastRefresh; delete old.rowCount; delete old.lastError // the output cells were cleared
                    PQ.shell.toast('Deleted "' + q.name + '".', '', 'Undo', () => run('Restoring ' + old.name, () => {
                        R.saveQuery(wbName, old)
                        return 'Restored "' + old.name + '". Refresh to rebuild the output.'
                    }))
                    return 'Deleted "' + q.name + '"'
                })
            }, 'danger').title = 'Delete the query and clear its output cells (you can undo)'
            card.appendChild(acts)
            list.appendChild(card)
        })
    }

    document.getElementById('btnNew').onclick = () => pqOpenEditor('', null)
    document.getElementById('btnSel').onclick = () => {
        const sel = IO.selectionInfo()
        if (!sel) { setStatus('Select a range with a header row first.', 'warn'); return }
        pqOpenEditor('', { type: 'range', sheet: sel.sheet, address: sel.address })
    }
    document.getElementById('btnAll').onclick = () => run('Refreshing all', () => {
        const r = R.refreshAll(pqActiveWorkbookName())
        if (r.failed.length) throw new Error('Refreshed ' + r.done.length + ', failed ' + r.failed.length + ': ' + r.failed.map(f => f.name).join(', '))
        return 'Refreshed ' + r.done.length + ' quer' + (r.done.length === 1 ? 'y' : 'ies')
    })

    // Update when another page saves a query, or the user switches workbook.
    setInterval(() => {
        if (busy) return
        try { pqTickIfAlone() } catch (e) { /* ignore */ }
        let stamp = '', wb = ''
        try { stamp = app().PluginStorage.getItem('pq_changed') || '' } catch (e) { /* ignore */ }
        try { wb = pqActiveWorkbookName() } catch (e) { /* ignore */ }
        if (stamp !== lastStamp || wb !== lastWb || notesText() !== lastNotes) { lastStamp = stamp; render() }
    }, 1500)

    PQ.shell.moreMenu(document.getElementById('btnMore'), document.getElementById('moreMenu'))
    document.getElementById('btnTheme').onclick = () => PQ.shell.cycleTheme()

    try { document.getElementById('pqVer').textContent = 'v' + PQ_VERSION } catch (e) { /* ignore */ }
    try { lastStamp = app().PluginStorage.getItem('pq_changed') || '' } catch (e) { /* ignore */ }
    render()
})()
