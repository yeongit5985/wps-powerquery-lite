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
    function makeContext(wb, queries, stack) {
        const memo = {}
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
                    const q = findQuery(queries, spec.name)
                    if (!q) throw new Error('Query "' + spec.name + '" not found')
                    if (stack.indexOf(q.name.toLowerCase()) >= 0) throw new Error('Query loop: "' + q.name + '" uses itself')
                    stack.push(q.name.toLowerCase())
                    try { t = runToTable(ctx, q) } finally { stack.pop() }
                } else {
                    t = IO.readSource(wb, spec)
                }
                memo[key] = t
                return t
            },
            evalFormula(table, formula) { return IO.evalFormula(wb, table, formula) }
        }
        return ctx
    }

    // Full result of a query as plain values (used when another query uses it as a source).
    function runToTable(ctx, q) {
        const base = ctx.resolveSource(q.source)
        return E.runSteps(base, q.steps, ctx, {}).table
    }

    // Preview: the table after the source and after every step. Stops at the first error.
    function preview(wb, query, queries) {
        const list = (queries || IO.loadQueries(wb)).filter(q => String(q.name).toLowerCase() !== String(query.name || '').toLowerCase())
        const ctx = makeContext(wb, list, [String(query.name || '').toLowerCase()])
        const result = { snapshots: [], error: null, errorStep: null, ctx }
        try {
            result.snapshots.push(ctx.resolveSource(query.source))
        } catch (e) {
            result.error = e.message
            result.errorObj = e
            result.errorStep = -1
            return result
        }
        const steps = query.steps || []
        let t = result.snapshots[0]
        for (let i = 0; i < steps.length; i++) {
            try {
                t = E.applyStep(t, steps[i], ctx)
                result.snapshots.push(t)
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
            if (s.type === 'merge') specs.push(s.source)
        })
        return specs.filter(Boolean)
    }

    function usesQuery(q, name) {
        return specsOf(q).some(sp => sp.type === 'query' && String(sp.name).toLowerCase() === String(name).toLowerCase())
    }

    // Sheets read directly by a query (writing output onto them would break refresh).
    function sourceSheets(wb, q) {
        const specs = specsOf(q)
        const tables = IO.listTables(wb)
        const out = []
        specs.forEach(sp => {
            if (sp.type === 'range' && sp.sheet) out.push(String(sp.sheet).toLowerCase())
            if (sp.type === 'table') tables.forEach(t => { if (t.name.toLowerCase() === String(sp.name).toLowerCase()) out.push(t.sheet.toLowerCase()) })
        })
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
        q.loadAs = kind
        q.loadToSheet = kind !== 'none'
        q.output = q.output || {}
        q.output.sheet = String(sheet || '').trim()
        q.output.cell = (String(cell || '').trim() || 'A1').toUpperCase()
        saveQuery(wbName, q, q.name)
        return refresh(wbName, q.name)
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
            IO.clearOutput(wb, q.lastOutput)
            q.lastOutput = null
            q.lastRefresh = new Date().toISOString()
            q.rowCount = t.rows.length
            q.lastError = ''
            return q
        }
        const outName = outputSheetName(q)
        if (sourceSheets(wb, q).indexOf(outName.toLowerCase()) >= 0) {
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
        let last = q.lastOutput || null
        if (last && mode !== 'report') { // (the report writer checks the target cells first, then removes the old output itself)
            // a different kind of output, or a table / PivotTable that moved: remove the old one first
            const lastKind = last.kind || 'range'
            const moved = String(last.sheet).toLowerCase() !== outName.toLowerCase() ||
                (lastKind === 'pivot' && String(last.address).toUpperCase() !== String(out.cell).toUpperCase())
            if (lastKind !== mode || (lastKind !== 'range' && moved)) { IO.clearOutput(wb, last); last = null }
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
    function saveQuery(wbName, q, originalName) {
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
        } else list.push(q)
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
        copy.output = { sheet: IO.cleanSheetName(nn), cell: (q.output && q.output.cell) || 'A1' }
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
        findQuery, makeContext, specsOf, usesQuery, preview, refreshQuery, validateQuery,
        listQueries, getQuery, saveQuery, duplicateQuery, deleteQuery, refresh, refreshAll, notifyChanged, outputSheetName, loadMode, LOAD_KINDS, LOAD_HELP, setLoad
    }
    if (typeof module !== 'undefined' && module.exports) module.exports = PQ.runner
})(typeof window !== 'undefined' ? window : globalThis)
