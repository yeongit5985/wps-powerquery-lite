/*
 * Power Query Lite - runner.
 * Glue between the engine (pure logic) and the workbook layer.
 *
 * Query object (saved as JSON in a hidden sheet of the workbook):
 * {
 *   name: 'SalesReport',
 *   source: { type: 'range'|'table'|'name'|'query', sheet, address, name },
 *   steps: [ ...step objects, see engine.newStep() ],
 *   output: { sheet: 'SalesReport', cell: 'A1' },
 *   loadAs: 'table' | 'pivot' | 'report' | 'range' | 'none'  (old queries: loadToSheet false = 'none', else 'range'),
 *   report: { rows, cols, values, layout ... }  only for loadAs 'report', see js/report.js,
 *   lastOutput: { sheet, address, kind, table?, pivot?, dataSheet?, dataAddress? }, lastRefresh: ISO date, rowCount
 * }
 */
(function (root) {
    'use strict'
    const PQ = root.PQ = root.PQ || {}
    const E = PQ.engine || require('./engine.js')
    const IO = PQ.io || require('./wpsio.js')

    function findQuery(list, name) {
        const low = String(name || '').toLowerCase()
        for (let i = 0; i < list.length; i++) if (String(list[i].name).toLowerCase() === low) return list[i]
        return null
    }

    // A run context: caches source tables for one run and stops query loops.
    // cache (optional, from makeCache): the source tables are kept there, so the next run does not read them again.
    function makeContext(wb, queries, stack, cache) {
        const memo = cache ? cache.sources : {}
        stack = stack || []
        const ctx = {
            wb,
            queries,
            resolveSource(spec) {
                if (!spec) throw new Error('No source picked')
                const key = JSON.stringify(spec)
                if (memo[key]) return memo[key]
                let t
                if (spec.type === 'query') {
                    if (isBlankName(spec.name)) throw new Error('Pick a query')
                    const low = String(spec.name).toLowerCase()
                    // the query that is running is not in the list: asking for it again is a loop, not "not found"
                    if (stack.indexOf(low) >= 0) throw new Error(loopText(queries, stack, spec.name))
                    const q = findQuery(queries, spec.name)
                    if (!q) throw new Error('Query "' + spec.name + '" not found')
                    stack.push(q.name.toLowerCase())
                    try { t = runToTable(ctx, q) } finally { stack.pop() }
                } else {
                    t = IO.readSource(wb, spec)
                }
                memo[key] = t
                if (cache) cache.at[key] = Date.now()
                return t
            },
            evalFormula(table, formula) {
                if (cache) cache.formulas = true // a formula can read any sheet: we cannot tell when its result is old
                return IO.evalFormula(wb, table, formula)
            }
        }
        return ctx
    }

    function isBlankName(n) { return n === null || n === undefined || String(n).trim() === '' }

    // 'Query loop: "Base" uses "Mix", and "Mix" uses "Base" again. ...'
    function loopText(queries, stack, name) {
        const low = String(name).toLowerCase()
        const nice = n => { const q = findQuery(queries, n); return q ? q.name : (n === low ? String(name) : n) }
        const chain = stack.slice(stack.indexOf(low)).map(nice)
        if (chain.length < 2) return 'Query loop: "' + chain[0] + '" uses itself. Pick another source.'
        const parts = chain.map((n, i) => '"' + n + '" uses "' + chain[(i + 1) % chain.length] + '"' + (i === chain.length - 1 ? ' again' : ''))
        return 'Query loop: ' + parts.join(', and ') + '. Change the source of one of them.'
    }

    /*
     * A preview cache for the editor: R.preview(wb, query, queries, cache) keeps the source tables (one per source
     * setting) and the table after every step in it. The next preview only runs again from the first step that changed.
     * Make a new one (or call dropCache) to read everything again.
     */
    function makeCache() { return { sources: {}, age: {}, at: {}, formulas: false, listKey: null, stepKeys: [], snapshots: [] } }

    function dropCache(cache) {
        if (!cache) return
        cache.sources = {}; cache.age = {}; cache.at = {}; cache.formulas = false; cache.listKey = null; cache.stepKeys = []; cache.snapshots = []
    }

    // Keys (JSON) of every source a query reads, also through the queries it uses.
    function usedSourceKeys(query, list) {
        const keys = {}, seen = {}
        const walk = q => specsOf(q).forEach(sp => {
            keys[JSON.stringify(sp)] = true
            if (sp.type !== 'query' || isBlankName(sp.name)) return
            const other = findQuery(list, sp.name), k = String(sp.name).toLowerCase()
            if (other && !seen[k]) { seen[k] = true; walk(other) }
        })
        walk(query)
        return keys
    }

    function sameTable(a, b) {
        if (!a || !b || a.columns.length !== b.columns.length || a.rows.length !== b.rows.length) return false
        for (let c = 0; c < a.columns.length; c++) if (a.columns[c] !== b.columns[c] || (a.formats[c] || null) !== (b.formats[c] || null)) return false
        for (let r = 0; r < a.rows.length; r++) {
            const x = a.rows[r], y = b.rows[r]
            if (x.length !== y.length) return false
            for (let c = 0; c < x.length; c++) if (x[c] !== y[c] && !(x[c] === null && y[c] === undefined) && !(x[c] === undefined && y[c] === null)) return false
        }
        return true
    }

    /*
     * Did the data behind a cache change? Reads every sheet / table / named range source again and compares it.
     * True also when we cannot know: a formula step was calculated (it can read any sheet), or a source cannot be read.
     * Files are opened again only when they were read more than 30 s ago.
     */
    function cacheChanged(wb, cache) {
        if (!cache) return false
        if (cache.formulas) return true
        const keys = Object.keys(cache.sources)
        for (let i = 0; i < keys.length; i++) {
            let spec = null
            try { spec = JSON.parse(keys[i]) } catch (e) { return true }
            if (!spec || spec.type === 'query') continue
            if ((spec.type === 'csv' || spec.type === 'file') && Date.now() - (cache.at[keys[i]] || 0) < 30000) continue
            let fresh = null
            try { fresh = IO.readSource(wb, spec) } catch (e) { return true }
            if (!sameTable(fresh, cache.sources[keys[i]])) return true
        }
        return false
    }

    // Full result of a query as plain values (used when another query uses it as a source).
    function runToTable(ctx, q) {
        const base = ctx.resolveSource(q.source)
        return E.runSteps(base, q.steps, ctx, {}).table
    }

    // Preview: the table after the source and after every step. Stops at the first error.
    // cache (optional): see makeCache. The result is the same with and without it; result.reused = steps not run again.
    function preview(wb, query, queries, cache) {
        const list = (queries || IO.loadQueries(wb)).filter(q => String(q.name).toLowerCase() !== String(query.name || '').toLowerCase())
        if (cache) {
            // other queries can be sources: when one of them changed, nothing that was kept can be trusted
            const listKey = JSON.stringify(list.map(q => [q.name, q.source, q.steps]))
            if (cache.listKey !== listKey) { dropCache(cache); cache.listKey = listKey }
            // source tables the query no longer uses are let go after a few runs (each typed range address is one)
            const used = usedSourceKeys(query, list)
            Object.keys(cache.sources).forEach(k => {
                cache.age[k] = used[k] ? 0 : (cache.age[k] || 0) + 1
                if (cache.age[k] > 4) { delete cache.sources[k]; delete cache.age[k]; delete cache.at[k] }
            })
        }
        const ctx = makeContext(wb, list, [String(query.name || '').toLowerCase()], cache)
        const result = { snapshots: [], error: null, errorStep: null, ctx }
        try {
            result.snapshots.push(ctx.resolveSource(query.source))
        } catch (e) {
            result.error = e.message
            result.errorObj = e
            result.errorStep = -1
            if (cache) { cache.stepKeys = []; cache.snapshots = [] }
            return result
        }
        const steps = query.steps || []
        let t = result.snapshots[0]
        let first = 0, keys = null
        if (cache) {
            keys = steps.map(s => JSON.stringify(s === undefined ? null : s))
            if (cache.snapshots[0] !== t) { cache.stepKeys = []; cache.snapshots = [t] } // another source table
            // the steps from the top that are still the same: take their tables as they are
            while (first < steps.length && first < cache.stepKeys.length && cache.stepKeys[first] === keys[first] && cache.snapshots[first + 1]) {
                t = cache.snapshots[first + 1]
                result.snapshots.push(t)
                first++
            }
            cache.stepKeys.length = first
            cache.snapshots.length = first + 1
            result.reused = first
        }
        for (let i = first; i < steps.length; i++) {
            try {
                t = E.applyStep(t, steps[i], ctx)
                result.snapshots.push(t)
                if (cache) { cache.stepKeys[i] = keys[i]; cache.snapshots[i + 1] = t }
            } catch (e) {
                result.error = e.message
                result.errorObj = e
                result.errorStep = i
                break
            }
        }
        return result
    }

    // Every source spec used by a query (main source + append/merge tables).
    function specsOf(q) {
        const specs = [q.source]
        ;(q.steps || []).forEach(s => {
            if (s.type === 'append') (s.sources || []).forEach(x => specs.push(x))
            if (s.type === 'merge' || s.type === 'compare') specs.push(s.source)
        })
        return specs.filter(Boolean)
    }

    function usesQuery(q, name) {
        return specsOf(q).some(sp => sp.type === 'query' && String(sp.name).toLowerCase() === String(name).toLowerCase())
    }

    // Sheets read directly by a query (writing output onto them would break refresh).
    // (also the sheet of a named range, and the sheets read by the queries this query uses)
    function sourceSheets(wb, q, queries, seen) {
        const specs = specsOf(q)
        const out = []
        seen = seen || {}
        specs.forEach(sp => {
            if (sp.type === 'range' && sp.sheet) out.push(String(sp.sheet).toLowerCase())
            else if (sp.type === 'table' || sp.type === 'name') {
                const sheet = IO.sourceSheetName(wb, sp)
                if (sheet) out.push(sheet.toLowerCase())
            } else if (sp.type === 'query' && !isBlankName(sp.name)) {
                const key = String(sp.name).toLowerCase()
                const other = findQuery(queries || [], sp.name)
                if (!other || seen[key]) return
                seen[key] = true
                sourceSheets(wb, other, queries, seen).forEach(s => out.push(s))
            }
        })
        return out
    }

    // Names of the queries that use query "name", directly or through other queries (using one of them as a source would be a loop).
    function dependents(list, name) {
        const out = [], low = {}
        low[String(name || '').toLowerCase()] = true
        let more = true
        while (more) {
            more = false
            ;(list || []).forEach(q => {
                const k = String(q.name).toLowerCase()
                if (low[k]) return
                if (specsOf(q).some(sp => sp.type === 'query' && low[String(sp.name).toLowerCase()])) { low[k] = true; out.push(q.name); more = true }
            })
        }
        return out
    }

    function outputSheetName(q) { return IO.cleanSheetName((q.output && q.output.sheet) || q.name) }

    const LOAD_KINDS = { table: 'Table', pivot: 'PivotTable', report: 'Report', range: 'Plain range', none: 'Connection only' }
    const LOAD_HELP = {
        table: 'A WPS table with filter buttons and banded rows. Best for most results.',
        pivot: 'A PivotTable that reads the result (kept on a hidden sheet). Drag fields in the PivotTable panel; your layout stays after Refresh.',
        report: 'A grouped summary made by Power Query Lite itself: any order, text in values, subtotals at every level. Rebuilt on every Refresh.',
        range: 'Plain cells with a coloured header row, no table.',
        none: 'Not written to a sheet. Other queries can still use it as a source.'
    }

    // Change how a saved query is loaded, then refresh it (used by the Queries panel).
    function setLoad(wbName, name, kind, sheet, cell) {
        if (!LOAD_KINDS[kind]) throw new Error('Unknown load type: ' + kind)
        const q = findQuery(IO.loadQueries(IO.workbook(wbName)), name)
        if (!q) throw new Error('Query "' + name + '" not found')
        if (kind === 'report' && !q.report) throw new Error('Set up the report in the editor first: Edit → Load…')
        const before = JSON.stringify(q)
        q.loadAs = kind
        q.loadToSheet = kind !== 'none'
        q.output = q.output || {}
        q.output.sheet = String(sheet || '').trim()
        q.output.cell = (String(cell || '').trim() || 'A1').toUpperCase()
        try {
            saveQuery(wbName, q, q.name)
            return refresh(wbName, q.name)
        } catch (e) {
            // the new settings did not work: the query goes back to how it was loaded before (so Refresh still works)
            try {
                const wb = IO.workbook(wbName), list = IO.loadQueries(wb), now = findQuery(list, name)
                if (now) { list[list.indexOf(now)] = JSON.parse(before); IO.saveQueries(wb, list) }
            } catch (e2) { /* keep the first error */ }
            if (e && e.message && !/old load settings/.test(e.message)) e.message += ' (The query keeps its old load settings.)'
            throw e
        }
    }

    // How a query is loaded. Old queries have no loadAs: they were plain ranges.
    function loadMode(q) {
        if (q.loadToSheet === false) return 'none'
        return LOAD_KINDS[q.loadAs] ? q.loadAs : 'range'
    }

    // Run one query and write it to its output sheet.
    function refreshQuery(wb, q, queries) {
        queries = queries || IO.loadQueries(wb)
        const mode = loadMode(q)
        if (mode === 'none') { // "connection only": just check that it runs
            const ctxOnly = makeContext(wb, queries.filter(o => o !== q), [String(q.name).toLowerCase()])
            const t = runToTable(ctxOnly, q)
            IO.clearOutput(wb, IO.locateOutput(wb, q.lastOutput))
            q.lastOutput = null
            q.lastRefresh = new Date().toISOString()
            q.rowCount = t.rows.length
            q.lastError = ''
            return q
        }
        // where the last result is now (the user may have renamed its sheet: the result then stays on that sheet)
        let last = IO.locateOutput(wb, q.lastOutput || null)
        let outName = outputSheetName(q)
        if (last && q.lastOutput && last.sheet !== q.lastOutput.sheet && outName.toLowerCase() === String(q.lastOutput.sheet).toLowerCase() &&
            !IO.findSheet(wb, outName)) outName = last.sheet
        if (sourceSheets(wb, q, queries).indexOf(outName.toLowerCase()) >= 0) {
            throw new Error('Query "' + q.name + '": the output sheet "' + outName + '" is also a source. Pick another output sheet.')
        }
        // other queries must not write to the same place
        queries.forEach(o => {
            if (String(o.name).toLowerCase() !== String(q.name).toLowerCase() && outputSheetName(o).toLowerCase() === outName.toLowerCase() &&
                String((o.output && o.output.cell) || 'A1').toUpperCase() === String((q.output && q.output.cell) || 'A1').toUpperCase()) {
                throw new Error('Query "' + o.name + '" already writes to ' + outName + '!' + ((q.output && q.output.cell) || 'A1') + '. Pick another output sheet or cell.')
            }
        })
        const others = queries.filter(o => String(o.name).toLowerCase() !== String(q.name).toLowerCase())
        const ctx = makeContext(wb, others, [String(q.name).toLowerCase()])
        const base = ctx.resolveSource(q.source)
        const res = E.runSteps(base, q.steps, ctx, mode === 'report' ? {} : { liveTail: true }) // a report needs every column as values
        const out = { sheet: outName, cell: (q.output && q.output.cell) || 'A1' }
        // check before anything is removed or written: the place must be free, and a PivotTable needs rows
        if (mode === 'pivot' && !res.table.rows.length) throw new Error('A PivotTable needs at least one row of data. The query result is empty.')
        if (mode !== 'pivot' && mode !== 'report') IO.checkOutput(wb, res.table, res.live, out, last, { style: mode })
        if (last && mode !== 'report') { // (the report writer checks the target cells first, then removes the old output itself)
            // a different kind of output, or an output that moved (also a plain range): remove the old one first
            const lastKind = last.kind || 'range'
            const moved = String(last.sheet).toLowerCase() !== outName.toLowerCase() ||
                (lastKind === 'pivot' && String(last.address).toUpperCase() !== String(out.cell).toUpperCase())
            if (lastKind !== mode || moved) { IO.clearOutput(wb, last); last = null }
        }
        const written = mode === 'report' ? IO.writeReport(wb, q, res.table, last, out) : mode === 'pivot' ?
            IO.writePivot(wb, res.table, res.live, out, last, { queryName: q.name, pivotName: IO.safeObjName(q.name, 'PQ_'), layout: q.pivotLayout || null, style: q.pivotStyle || null }) :
            IO.writeOutput(wb, res.table, res.live, out, last, { style: mode, tableName: IO.safeObjName(q.name, 'PQ_') })
        q.output = { sheet: written.sheet, cell: (q.output && q.output.cell) || 'A1' }
        q.lastOutput = written
        q.lastRefresh = new Date().toISOString()
        q.rowCount = res.table.rows.length
        q.lastError = ''
        return q
    }

    function validateQuery(q, queries, originalName) {
        const name = String(q.name || '').trim()
        if (!name) throw new Error('Please give the query a name')
        if (!/^[^\[\]:*?\/\\]+$/.test(name)) throw new Error('Query name cannot contain [ ] : * ? / \\')
        const clash = findQuery(queries, name)
        if (clash && String(name).toLowerCase() !== String(originalName || '').toLowerCase()) throw new Error('A query named "' + name + '" already exists')
        if (!q.source) throw new Error('Please pick a source')
        if (q.source.type === 'range' && !q.source.sheet) throw new Error('Please pick the source sheet')
        if ((q.source.type === 'table' || q.source.type === 'name' || q.source.type === 'query') && !q.source.name) throw new Error('Please pick the source')
        if (q.output && q.output.cell) IO.parseCell(q.output.cell)
        q.name = name
        return q
    }

    // ---- public API used by the ribbon, panel and editor ----

    function listQueries(wbName) { return IO.loadQueries(IO.workbook(wbName)) }

    function getQuery(wbName, name) { return findQuery(listQueries(wbName), name) }

    // Save (create or update). originalName is the old name when renaming.
    // at (optional): where a NEW query goes in the list (default: at the end).
    function saveQuery(wbName, q, originalName, at) {
        const wb = IO.workbook(wbName)
        const list = IO.loadQueries(wb)
        validateQuery(q, list, originalName)
        const old = findQuery(list, originalName || q.name)
        if (old) {
            if (!q.lastOutput && old.lastOutput) q.lastOutput = old.lastOutput
            // a renamed query that keeps its default output sheet name follows the new name
            if (originalName && q.output && q.output.sheet === originalName && q.name !== originalName) q.output.sheet = q.name
            list[list.indexOf(old)] = q
            // other queries that use the old name keep working
            if (originalName && originalName !== q.name) renameReferences(list, originalName, q.name)
        } else if (typeof at === 'number' && at >= 0 && at < list.length) list.splice(at, 0, q)
        else list.push(q)
        if (!q.output || !q.output.sheet) q.output = { sheet: q.name, cell: (q.output && q.output.cell) || 'A1' }
        IO.saveQueries(wb, list)
        return q
    }

    // Copy a query under a new name ("Sales (2)"). The copy is connection only until you load it.
    function duplicateQuery(wbName, name) {
        const wb = IO.workbook(wbName)
        const list = IO.loadQueries(wb)
        const q = findQuery(list, name)
        if (!q) throw new Error('Query "' + name + '" not found')
        let k = 2, nn = q.name + ' (2)'
        while (findQuery(list, nn)) nn = q.name + ' (' + (++k) + ')'
        const copy = JSON.parse(JSON.stringify(q))
        copy.name = nn
        copy.output = { sheet: freeSheetName(wb, list, q.name, k), cell: (q.output && q.output.cell) || 'A1' }
        copy.loadAs = 'none'
        copy.loadToSheet = false
        delete copy.lastOutput; delete copy.lastRefresh; delete copy.rowCount; delete copy.lastError
        let at = list.indexOf(q)
        list.forEach((x, i) => { if (String(x.name).toLowerCase().indexOf(q.name.toLowerCase() + ' (') === 0 && i > at) at = i })
        list.splice(at + 1, 0, copy)
        IO.saveQueries(wb, list)
        notifyChanged()
        return copy
    }

    // "Name (2)" as a sheet name: the name is cut so the " (2)" still fits in 31 characters, and no sheet or query uses it yet.
    function freeSheetName(wb, list, base, k) {
        const taken = {}
        list.forEach(o => { taken[outputSheetName(o).toLowerCase()] = true })
        for (; ; k++) {
            const tail = ' (' + k + ')'
            const name = IO.cleanSheetName(IO.cleanSheetName(base).slice(0, 31 - tail.length).replace(/\s+$/, '') + tail)
            if (!taken[name.toLowerCase()] && !IO.findSheet(wb, name)) return name
        }
    }

    function renameReferences(list, from, to) {
        list.forEach(q => specsOf(q).forEach(sp => {
            if (sp.type === 'query' && String(sp.name).toLowerCase() === from.toLowerCase()) sp.name = to
        }))
    }

    function deleteQuery(wbName, name, alsoClearOutput) {
        const wb = IO.workbook(wbName)
        const list = IO.loadQueries(wb)
        const q = findQuery(list, name)
        if (!q) return false
        const users = list.filter(o => o !== q && usesQuery(o, q.name))
        if (users.length) throw new Error('Query "' + q.name + '" is used by: ' + users.map(u => u.name).join(', '))
        if (alsoClearOutput) IO.clearOutput(wb, q.lastOutput)
        list.splice(list.indexOf(q), 1)
        IO.saveQueries(wb, list)
        return true
    }

    function refresh(wbName, name) {
        const wb = IO.workbook(wbName)
        const list = IO.loadQueries(wb)
        const q = findQuery(list, name)
        if (!q) throw new Error('Query "' + name + '" not found')
        try {
            refreshQuery(wb, q, list)
        } catch (e) {
            q.lastError = e.message
            IO.saveQueries(wb, list)
            throw e
        }
        IO.saveQueries(wb, list)
        return q
    }

    function refreshAll(wbName) {
        const wb = IO.workbook(wbName)
        const list = IO.loadQueries(wb)
        const done = [], failed = []
        list.forEach(q => {
            try { refreshQuery(wb, q, list); done.push(q.name) } catch (e) { q.lastError = e.message; failed.push({ name: q.name, error: e.message }) }
        })
        IO.saveQueries(wb, list)
        return { done, failed }
    }

    // Tell other open pages (panel / editor) that queries changed.
    function notifyChanged() {
        try { IO.app().PluginStorage.setItem('pq_changed', String(Date.now())) } catch (e) { /* ignore */ }
    }

    PQ.runner = {
        findQuery, makeContext, specsOf, usesQuery, preview, refreshQuery, validateQuery, makeCache, dropCache, cacheChanged, dependents,
        listQueries, getQuery, saveQuery, duplicateQuery, deleteQuery, refresh, refreshAll, notifyChanged, outputSheetName, loadMode, LOAD_KINDS, LOAD_HELP, setLoad
    }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.runner
})(typeof window !== 'undefined' ? window : globalThis)
