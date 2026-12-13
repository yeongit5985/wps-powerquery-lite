/*
 * Power Query Lite - editor add-ons that Excel Power Query does not have:
 *   1. Health check: a score for the table at the selected step, what is wrong, and one-click fixes (js/health.js, plain rules, no AI).
 *   2. Steps in words: the whole query as a numbered list in plain English, to check or to paste in an e-mail.
 *   3. Share query: copy the query as text, paste it in another workbook.
 * Uses window.PQEditor. Nothing here may break the editor: every entry point is in try / catch.
 */
(function () {
    'use strict'
    const API = window.PQEditor, PQ = window.PQ
    if (!API || !PQ || !PQ.health) return
    const H = PQ.health, E = PQ.engine, h = API.h, S = API.state
    const BIG = 120000           // above this many rows the check runs only when asked
    const SHARE_HEAD = 'PQLITE-QUERY v1'
    const memo = typeof WeakMap !== 'undefined' ? new WeakMap() : null
    const one = x => String(x === null || x === undefined ? '' : x).replace(/\s+/g, ' ').trim()
    const nf = n => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',')
    let open = false, timer = null, showAll = false

    function table() { const r = S.res; return r && r.snapshots ? r.snapshots[S.sel] || null : null }
    function check(t, force) {
        if (!t) return null
        if (memo && memo.has(t)) return memo.get(t)
        if (!force && t.rows.length > BIG) return null
        let res
        try { res = H.checkTable(t) } catch (e) { res = { score: null, findings: [], error: e.message } }
        if (memo) memo.set(t, res)
        return res
    }
    const levelOf = score => (score === null || score === undefined ? '' : score >= 90 ? 'ok' : score >= 60 ? 'wait' : 'bad')

    // ---------- the chip in the preview head ----------

    function chip() {
        let b = document.getElementById('btnHealth')
        if (b) return b
        const head = document.querySelector('.preview-head'), before = document.getElementById('btnReload')
        if (!head) return null
        b = h('button', { id: 'btnHealth', class: 'health-chip', 'aria-haspopup': 'dialog', onclick: () => { open = !open; showAll = false; if (open) check(table(), true); draw() } })
        head.insertBefore(b, before)
        return b
    }
    function drawChip() {
        const b = chip()
        if (!b) return
        const t = table()
        if (!t || (S.res && S.res.error && S.res.errorStep < S.sel)) { b.className = 'health-chip hidden'; return }
        const res = memo && memo.has(t) ? memo.get(t) : null
        const probs = res ? res.findings.filter(f => !f.good && f.level !== 'tip').length : 0
        b.className = 'health-chip ' + (res ? levelOf(res.score) : '')
        b.textContent = res && res.score !== null ? 'Health ' + res.score : 'Health …'
        b.title = res ? (probs ? probs + (probs === 1 ? ' thing' : ' things') + ' to look at in this table. Click to see them and fix them.' : 'No problems found in this table. Click for details.') :
            'Check this table for problems (numbers stored as text, blank rows, totals inside the data…)'
        b.setAttribute('aria-expanded', open ? 'true' : 'false')
    }

    // ---------- the card ----------

    function fixWords(steps) { return steps.map(s => E.STEP_LABELS[s.type] || s.type).join(', ') }
    function applyFix(f) {
        const before = check(table(), true)
        const n = API.addSteps(f.fix.steps)
        if (!n) return
        afterFix(before ? before.score : null, (n === 1 ? 'Added the step "' + fixWords(f.fix.steps) + '"' : 'Added ' + n + ' steps'))
    }
    function fixAll() {
        const t = table()
        let plan
        try { plan = H.fixAllSafe(t) } catch (e) { PQ.shell.toast('Could not make the fixes: ' + e.message, 'error'); return }
        if (!plan.steps.length) { PQ.shell.toast('Nothing to fix automatically.', ''); return }
        const before = check(t, true)
        const n = API.addSteps(plan.steps)
        afterFix(before ? before.score : null, 'Added ' + n + (n === 1 ? ' step' : ' steps'))
    }
    // after the new steps ran: say what the score is now, with Undo
    function afterFix(was, what) {
        setTimeout(() => {
            const now = check(table(), true)
            const tail = was !== null && now && now.score !== null ? '. Health ' + was + ' → ' + now.score : ''
            PQ.shell.toast(what + tail + '.', 'ok', 'Undo', () => { API.undo() }, 8000)
            draw()
        }, 30)
    }
    function showRows(f) {
        const mark = {}
        const t = table()
        const cols = (f.columns || []).map(c => E.findColumn(t.columns, c)).filter(i => i >= 0)
        f.rows.forEach(r => { cols.forEach(c => { mark[r + ',' + c] = true }) })
        API.showRows(f.rows, one(f.title) + (f.count > f.rows.length ? ' (the first ' + f.rows.length + ')' : ''), mark, cols.length ? cols[0] : undefined, true)
        open = false
        draw()
    }

    function findingEl(f) {
        const kind = f.good ? 'good' : f.level
        const tag = f.good ? 'Good' : f.level === 'problem' ? 'Problem' : f.level === 'warning' ? 'Check' : 'Tip'
        const acts = h('div', { class: 'hc-acts' })
        if (f.fix && f.fix.steps && f.fix.steps.length) acts.appendChild(h('button', { class: 'hc-fix', text: f.fix.label,
            title: (f.safe ? 'Safe fix. ' : 'Look at the rows first: this fix changes values. ') + 'Adds: ' + fixWords(f.fix.steps) + '. You can undo it (Ctrl+Z).', onclick: () => applyFix(f) }))
        if (f.rows && f.rows.length) acts.appendChild(h('button', { class: 'link small', text: 'Show rows', title: 'Show only these rows in the preview' + (f.count > f.rows.length ? ' (the first ' + f.rows.length + ')' : ''), onclick: () => showRows(f) }))
        return h('div', { class: 'hc-item ' + kind, 'data-id': String(f.id).split(':')[0] },
            h('div', { class: 'hc-line' }, h('span', { class: 'hc-tag ' + kind, text: tag }), h('b', { text: f.title })),
            h('div', { class: 'hc-detail', text: f.detail || '', title: f.hint ? 'By hand: ' + f.hint : '' }),
            acts.childNodes.length ? acts : null)
    }

    function drawCard() {
        let card = document.getElementById('healthCard')
        if (!open) { if (card) card.remove(); return }
        const host = document.querySelector('.preview')
        if (!host) return
        const keep = card ? card.querySelector('.hc-list') : null, st = keep ? keep.scrollTop : 0
        if (card) card.remove()
        const t = table(), res = check(t, true)
        card = h('div', { id: 'healthCard', class: 'health-card', role: 'dialog', 'aria-label': 'Health check' })
        const close = h('button', { class: 'icon', text: '✕', title: 'Close (Esc)', onclick: () => { open = false; draw() } })
        if (!res || res.error) {
            card.appendChild(h('div', { class: 'hc-head' }, h('b', { text: 'Health check' }), h('span', { class: 'grow' }), close))
            card.appendChild(h('div', { class: 'msg error', text: res ? 'The check could not run: ' + res.error : 'No table to check.' }))
            host.appendChild(card)
            return
        }
        const todo = res.findings.filter(f => !f.good), good = res.findings.filter(f => f.good)
        const safe = todo.filter(f => f.safe && f.fix)
        const main = todo.filter(f => f.level !== 'tip'), tips = todo.filter(f => f.level === 'tip')
        card.appendChild(h('div', { class: 'hc-head' },
            h('span', { class: 'hc-score ' + levelOf(res.score), text: String(res.score) }),
            h('div', { class: 'hc-ht' }, h('b', { text: main.length ? (main.length === 1 ? '1 thing to look at' : main.length + ' things to look at') : 'This table looks clean' }),
                h('div', { class: 'muted small', text: 'Table after ' + (S.sel === 0 ? 'the source' : 'step ' + S.sel) + ': ' + nf(t.rows.length) + ' rows × ' + t.columns.length + ' columns' })),
            h('span', { class: 'grow' }), close))
        if (safe.length) card.appendChild(h('div', { class: 'hc-all' },
            h('button', { id: 'hcFixAll', class: 'primary', text: 'Fix all safe (' + safe.length + ')', title: 'Adds the steps for: ' + safe.map(f => f.fix.label).join(', ') + '. Fixes that change values you may want to keep are left for you. One Undo takes it all back.', onclick: fixAll }),
            h('span', { class: 'muted small', text: 'Adds normal steps after the selected step. Nothing is changed on your sheet.' })))
        const list = h('div', { class: 'hc-list' })
        main.forEach(f => list.appendChild(findingEl(f)))
        const more = tips.concat(good)
        if (more.length) {
            if (showAll || !main.length) more.forEach(f => list.appendChild(findingEl(f)))
            else list.appendChild(h('button', { class: 'link small hc-more', text: 'Show ' + more.length + ' more (tips and good news)', onclick: () => { showAll = true; draw() } }))
        }
        if (!todo.length && !good.length) list.appendChild(h('div', { class: 'msg ok', text: 'No problems found: no numbers stored as text, no blank rows, no totals inside the data, no repeated rows.' }))
        card.appendChild(list)
        host.appendChild(card)
        list.scrollTop = st
    }

    function draw() { try { drawChip(); drawCard() } catch (e) { /* never break the editor */ } }

    // after every preview: draw at once from the memo, check a little later (so typing stays quick)
    const prev = API.onPreview
    API.onPreview = function () {
        if (typeof prev === 'function') try { prev() } catch (e) { /* ignore */ }
        draw()
        if (timer) clearTimeout(timer)
        const t = table()
        if (!t || (memo && memo.has(t))) return
        timer = setTimeout(() => { timer = null; try { check(table(), open); draw() } catch (e) { /* ignore */ } }, t.rows.length > 20000 ? 700 : 150)
    }

    // ---------- small dialog (steps in words, share) ----------

    function dialog(title, body, buttons) {
        closeDialog()
        const dlg = h('div', { class: 'dlg ins-dlg', role: 'dialog', 'aria-label': title }, h('h2', { text: title }), body,
            h('div', { class: 'row dlg-actions' }, buttons, h('button', { text: 'Close', onclick: closeDialog })))
        const ov = h('div', { id: 'insDlg', class: 'overlay' }, dlg)
        ov.addEventListener('mousedown', ev => { if (ev.target === ov) closeDialog() })
        document.body.appendChild(ov)
        const f = dlg.querySelector('textarea, button')
        if (f) try { f.focus() } catch (e) { /* ignore */ }
        return dlg
    }
    function closeDialog() { const d = document.getElementById('insDlg'); if (d) d.remove() }
    function copyText(text, ta) {
        const done = () => PQ.shell.toast('Copied.', 'ok')
        const old = () => {
            let el = ta, made = false
            if (!el) { el = h('textarea', { class: 'ins-ghost' }); el.value = text; document.body.appendChild(el); made = true }
            el.focus(); el.select()
            let ok = false
            try { ok = document.execCommand('copy') } catch (e) { ok = false }
            if (made) el.remove()
            if (ok) done(); else PQ.shell.toast('Could not copy. Select the text and press Ctrl+C.', 'warn')
        }
        try {
            if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, old)
            else old()
        } catch (e) { old() }
    }

    function sourceWords(src) {
        if (!src) return 'nothing yet'
        if (src.type === 'range') return 'sheet "' + src.sheet + '"' + (src.address ? ', cells ' + src.address : '')
        if (src.type === 'table') return 'table "' + src.name + '"'
        if (src.type === 'name') return 'named range "' + src.name + '"'
        if (src.type === 'query') return 'the query "' + src.name + '"'
        if (src.type === 'csv') return 'the text file ' + src.path
        if (src.type === 'file') return 'the workbook ' + src.path + (src.item ? ' (' + (src.item.sheet || src.item.name || '') + ')' : '')
        return String(src.type)
    }
    function stepsInWords() {
        const q = S.query, sn = S.res && S.res.snapshots ? S.res.snapshots : []
        const size = i => (sn[i] ? ' (' + nf(sn[i].rows.length) + ' rows × ' + sn[i].columns.length + ' columns)' : '')
        const lines = ['Query "' + (q.name || '') + '"', '', 'Start: read ' + sourceWords(q.source) + size(0) + '.']
        q.steps.forEach((s, i) => {
            let sum = ''
            try { sum = one(E.stepSummary(s)) } catch (e) { sum = '' }
            lines.push((i + 1) + '. ' + (s.disabled ? '(switched off) ' : '') + (E.STEP_LABELS[s.type] || s.type) + (sum ? ': ' + sum : '') + size(i + 1) + '.')
        })
        const mode = PQ.runner.loadMode(q)
        lines.push('')
        lines.push(mode === 'none' ? 'Result: not written to a sheet (connection only).' : 'Result: written as ' + PQ.runner.LOAD_KINDS[mode] + ' to sheet "' + ((q.output && q.output.sheet) || q.name) + '" at ' + ((q.output && q.output.cell) || 'A1') + '.')
        return lines.join('\n')
    }
    function openWords() {
        const text = stepsInWords()
        const ta = h('textarea', { class: 'ins-text', readonly: 'readonly', spellcheck: 'false', 'aria-label': 'The steps in words' })
        ta.value = text
        dialog('Steps in words', h('div', null, h('p', { class: 'muted', text: 'What this query does, step by step. Copy it into an e-mail or a method note.' }), ta),
            h('button', { class: 'primary', id: 'insCopy', text: 'Copy', onclick: () => copyText(text, ta) }))
    }

    function shareText() {
        const q = S.query
        const keep = { name: q.name, source: q.source, steps: q.steps }
        if (q.report) keep.report = q.report
        if (q.pivotStyle) keep.pivotStyle = q.pivotStyle
        if (q.loadAs) keep.loadAs = q.loadAs
        return SHARE_HEAD + '\n' + JSON.stringify(keep)
    }
    function readShare(text) {
        const s = String(text || '').trim()
        const at = s.indexOf(SHARE_HEAD)
        if (at < 0) throw new Error('This is not a Power Query Lite query. The text must start with "' + SHARE_HEAD + '".')
        const a = s.indexOf('{', at), b = s.lastIndexOf('}')
        if (a < 0 || b < a) throw new Error('The query text is cut off. Copy all of it again.')
        let q
        try { q = JSON.parse(s.slice(a, b + 1)) } catch (e) { throw new Error('The query text is damaged. Copy all of it again.') }
        if (!q || !Array.isArray(q.steps)) throw new Error('The query text has no steps.')
        q.steps.forEach(st => { if (!st || !E.STEP_LABELS[st.type]) throw new Error('The query uses a step this version does not know: "' + (st && st.type) + '". Update Power Query Lite.') })
        return q
    }
    function openShare() {
        const text = shareText()
        const out = h('textarea', { class: 'ins-text short', readonly: 'readonly', spellcheck: 'false', 'aria-label': 'This query as text' })
        out.value = text
        const inp = h('textarea', { class: 'ins-text short', id: 'insPaste', spellcheck: 'false', placeholder: 'Paste a query here (it starts with ' + SHARE_HEAD + ')', 'aria-label': 'Paste a query' })
        const msg = h('div', { class: 'ld-msg', role: 'alert' })
        const both = h('label', { class: 'opt' }, h('input', { type: 'checkbox', id: 'insSrc' }), ' Also use its source (untick to keep the source of this query)')
        const use = () => {
            let q
            try { q = readShare(inp.value) } catch (e) { msg.textContent = e.message; return }
            const withSrc = document.getElementById('insSrc').checked
            if (withSrc && q.source) S.query.source = q.source
            S.query.steps = q.steps
            if (q.report && !S.query.report) S.query.report = q.report
            S.sel = S.query.steps.length
            S.pvFilter = null
            API.changed(true)
            closeDialog()
            PQ.shell.toast('Pasted ' + q.steps.length + (q.steps.length === 1 ? ' step' : ' steps') + (q.name ? ' from "' + q.name + '"' : '') + '.', 'ok', 'Undo', () => { API.undo() }, 8000)
        }
        dialog('Share query', h('div', null,
            h('p', { class: 'muted', text: 'Give this query to a colleague, or use it in another workbook: copy the text, then paste it in the other editor (⋯ → Share query).' }),
            h('div', { class: 'ins-k', text: 'This query' }), out,
            h('div', { class: 'row' }, h('button', { id: 'insCopy', text: 'Copy', onclick: () => copyText(text, out) })),
            h('div', { class: 'ins-k', text: 'Use a query from someone else' }), inp, both, msg),
            h('button', { class: 'primary', id: 'insUse', text: 'Use pasted query', title: 'Replaces the steps of this query. You can undo it.', onclick: use }))
    }

    // ---------- wire up ----------

    function init() {
        const menu = document.getElementById('moreMenu'), theme = document.getElementById('btnTheme')
        if (menu && theme && !document.getElementById('btnWords')) {
            const hr = h('hr')
            menu.insertBefore(h('button', { id: 'btnWords', text: 'Steps in words', title: 'The whole query as a list in plain English', onclick: () => { menu.classList.add('hidden'); try { openWords() } catch (e) { PQ.shell.toast(e.message, 'error') } } }), theme)
            menu.insertBefore(h('button', { id: 'btnShare', text: 'Share query', title: 'Copy this query as text, or paste one from a colleague', onclick: () => { menu.classList.add('hidden'); try { openShare() } catch (e) { PQ.shell.toast(e.message, 'error') } } }), theme)
            menu.insertBefore(hr, theme)
        }
        document.addEventListener('keydown', ev => {
            if (ev.key !== 'Escape') return
            if (document.getElementById('insDlg')) { closeDialog(); ev.stopPropagation(); return }
            if (open) { open = false; draw() }
        }, true)
        document.addEventListener('mousedown', ev => {
            if (!open) return
            const card = document.getElementById('healthCard'), b = document.getElementById('btnHealth')
            if ((card && card.contains(ev.target)) || (b && b.contains(ev.target))) return
            if (ev.target.closest && ev.target.closest('.toasts')) return
            open = false; draw()
        })
        draw()
        if (S.res) API.onPreview()
    }
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init()

    PQ.insight = { check: check, draw: draw, stepsInWords: stepsInWords, shareText: shareText, readShare: readShare, openWords: openWords, openShare: openShare, isOpen: () => open }
})()
