// Regression tests for the bugs found by the v2.0.0 stress test. Run: node test/fixes.test.js
const assert = require('assert')
const M = require('./mock-wps.js')
const E = require('../js/engine.js')
const IO = require('../js/wpsio.js')
const R = require('../js/runner.js')
let n = 0
const SOFT = !!process.env.PQ_SOFT, failed = [] // PQ_SOFT=1: list every failure instead of stopping at the first
function t(name, fn) {
    if (!SOFT) { fn(); n++; console.log('  ok  ' + name); return }
    try { fn(); n++; console.log('  ok  ' + name) } catch (e) { failed.push(name); console.log('  FAIL ' + name + '\n       ' + String(e.message).split('\n').slice(0, 4).join(' | ')) }
}
function fresh() { // a new fake WPS with an empty workbook
    const app = M.createApp()
    globalThis.Application = app
    const wb = app.addBook('T.xlsx')
    return { app, wb }
}
const T = (columns, rows, formats) => ({ columns, rows, formats: formats || columns.map(() => null) })
const A = (tb, s, ctx) => E.applyStep(tb, s, ctx)

t('3. sums read numbers stored as text and have no float noise', () => {
    const tb = T(['G', 'V'], [['a', 0.1], ['a', 0.2], ['a', '1,200.50'], ['a', 'RM 50'], ['a', '#N/A'], ['a', true]])
    const r = A(tb, { type: 'groupby', groupBy: ['G'], aggs: [{ name: 'S', op: 'sum', column: 'V' }] })
    assert.strictEqual(r.rows[0][1], 1250.8)
    const p = A(T(['K', 'C', 'V'], [['k', 'x', 0.1], ['k', 'x', 0.2], ['k', 'x', '(150)']]), { type: 'pivot', column: 'C', values: 'V', agg: 'sum' })
    assert.strictEqual(p.rows[0][1], -149.7)
})

t('13. smart matching: "item no" goes to Item, not Code', () => {
    assert.deepStrictEqual(E.matchColumns(['Item', 'Code'], ['item no'], 'smart').map(p => p.to), ['Item'])
})

t('15. pivot / promote / transpose headers from dates show the date', () => {
    const tb = T(['K', 'D', 'V'], [['k', 45657, 1], ['k', 45658, 2]], [null, 'dd/mm/yyyy', null])
    const p = A(tb, { type: 'pivot', column: 'D', values: 'V', agg: 'sum' })
    assert.deepStrictEqual(p.columns, ['K', '2024-12-31', '2025-01-01'])
})

t('16. if / then copying a date column keeps the date format when Else is blank', () => {
    const tb = T(['Q', 'D'], [[1, 45657], [0, 45658]], [null, 'dd/mm/yyyy'])
    const r = A(tb, { type: 'conditional', name: 'X', rules: [{ column: 'Q', op: 'gt', value: '0', output: 'D', outputCol: true }], elseValue: '' })
    assert.strictEqual(r.formats[2], 'dd/mm/yyyy')
})

t('17. "too many new columns" is not explained as an unfinished step', () => {
    const h = E.explainError(new Error('Pivot: too many new columns (2500). Pick a column with fewer different values.'), { type: 'pivot' })
    assert.ok(!/not finished/.test(h.reason), h.reason)
})

t('18. loose parsing: -RM 50, phone numbers, Malay months, yyyymmdd', () => {
    assert.strictEqual(E.parseNumberLoose('-RM 50'), -50)
    assert.strictEqual(E.parseNumberLoose('+60 12'), null)
    const iso = v => E.serialToISO(E.parseDate(v, 'dmy'))
    assert.strictEqual(iso('31 Dis 2024'), '2024-12-31')
    assert.strictEqual(iso('5 Mac 2024'), '2024-03-05')
    assert.strictEqual(iso('1 Ogos 2024'), '2024-08-01')
    assert.strictEqual(iso(20241231), '2024-12-31')
})

t('19. formula "=" is empty; [PODIUM (Qty)] finds the name with a line break', () => {
    assert.throws(() => E.translateFormula('=', ['A'], 1, 2), /empty/i)
    assert.strictEqual(E.translateFormula('=[PODIUM (Qty)]*2', ['PODIUM\n(Qty)'], 1, 2), '=A2*2')
    assert.strictEqual(E.findColumn(['PODIUM\n(Qty)', 'B'], 'podium  (qty)'), 0)
})

t('22. CSV: delimiters inside quotes are not counted; " 12" is a number', () => {
    assert.strictEqual(E.detectDelimiter('"Item, no";Qty\n"a, b";2\n'), ';')
    assert.deepStrictEqual(E.parseCSV('a;b\nx; 12\n'), [['a', 'b'], ['x', 12]])
})

t('23. one-click column fix leaves "[Unit]" inside quoted text alone', () => {
    const s = { type: 'custom', name: 'X', formula: '=[Unit]&" [Unit] "' }
    E.replaceColumnRefs(s, 'Unit', 'UOM')
    assert.strictEqual(s.formula, '=[UOM]&" [Unit] "')
})

t('25. promote headers on 0 rows gives an empty table; group by can ignore case', () => {
    assert.strictEqual(A(T(['A', 'B'], []), { type: 'promote' }).rows.length, 0)
    const tb = T(['U', 'V'], [['M2', 1], ['m2', 2]])
    assert.strictEqual(A(tb, { type: 'groupby', groupBy: ['U'], aggs: [{ op: 'sum', column: 'V' }] }).rows.length, 2) // old queries: as before
    const r = A(tb, { type: 'groupby', groupBy: ['U'], ignoreCase: true, aggs: [{ op: 'sum', column: 'V' }] })
    assert.deepStrictEqual(r.rows, [['M2', 3]])
})

// ---------- with the fake WPS ----------

function saveQ(q) { return R.saveQuery('T.xlsx', q) }

t('2. a growing result never overwrites the user\'s cells; nothing is written when the place is taken', () => {
    const { wb } = fresh()
    const data = [['Item', 'Qty']]
    for (let i = 1; i <= 5; i++) data.push([i, i * 10])
    wb.addSheet('Data', data)
    saveQ({ name: 'Q', source: { type: 'range', sheet: 'Data' }, steps: [], output: { sheet: 'Out', cell: 'B2' }, loadAs: 'table' })
    R.refresh('T.xlsx', 'Q')
    const out = wb.Worksheets.Item('Out')
    out.Range('B20').Value2 = 'my note'
    const ds = wb.Worksheets.Item('Data')
    for (let i = 6; i <= 30; i++) ds.Range('A' + (i + 1) + ':B' + (i + 1)).Value2 = [[i, i * 10]]
    assert.throws(() => R.refresh('T.xlsx', 'Q'), /B20|not empty|in the way|taken/i)
    assert.strictEqual(out.Range('B20').Value2, 'my note')
    assert.strictEqual(out.Range('B8').Value2, null)   // nothing was written
    out.Range('B20').Value2 = null
    const r = R.refresh('T.xlsx', 'Q')
    assert.strictEqual(r.rowCount, 30)
})

t('6. a plain range that moves to another sheet leaves nothing behind', () => {
    const { wb } = fresh()
    wb.addSheet('Data', [['Item', 'Qty'], [1, 10]])
    saveQ({ name: 'Q', source: { type: 'range', sheet: 'Data' }, steps: [], output: { sheet: 'Out', cell: 'D5' }, loadAs: 'range' })
    R.refresh('T.xlsx', 'Q')
    const q = R.getQuery('T.xlsx', 'Q')
    q.output = { sheet: 'Z', cell: 'D5' }
    R.saveQuery('T.xlsx', q, 'Q')
    R.refresh('T.xlsx', 'Q')
    assert.strictEqual(wb.Worksheets.Item('Out').Range('D5').Value2, null)
    assert.strictEqual(wb.Worksheets.Item('Z').Range('D5').Value2, 'Item')
})

t('7. the user renames the output sheet or the output table: refresh still gives one result', () => {
    const { wb } = fresh()
    wb.addSheet('Data', [['Item', 'Qty'], [1, 10]])
    saveQ({ name: 'Q', source: { type: 'range', sheet: 'Data' }, steps: [], loadAs: 'table' })
    R.refresh('T.xlsx', 'Q')
    wb.Worksheets.Item('Q').Name = 'Report'
    R.refresh('T.xlsx', 'Q')
    assert.strictEqual(IO.findSheet(wb, 'Q'), null)
    assert.strictEqual(wb.Worksheets.Item('Report').ListObjects.Count, 1)
    wb.Worksheets.Item('Report').ListObjects.Item(1).Name = 'MyTable'
    const r = R.refresh('T.xlsx', 'Q')
    assert.ok(!r.lastError)
    assert.strictEqual(wb.Worksheets.Item('Report').ListObjects.Count, 1)
})

t('8. panel Load…: a failed load keeps the old settings', () => {
    const { wb } = fresh()
    wb.addSheet('Small', [['Item', 'Qty'], [1, 10]])
    saveQ({ name: 'Base', source: { type: 'range', sheet: 'Small' }, steps: [], loadAs: 'none', loadToSheet: false })
    assert.throws(() => R.setLoad('T.xlsx', 'Base', 'table', 'Small', 'A1'))
    assert.strictEqual(R.getQuery('T.xlsx', 'Base').loadAs, 'none')
})

t('9. output on a source sheet is refused also for named ranges and through another query', () => {
    const { wb } = fresh()
    wb.addSheet('Data', [['Item', 'Qty'], [1, 10], [2, 20]])
    wb.addName('rng', 'Data', 'A1:B3')
    saveQ({ name: 'N', source: { type: 'name', name: 'rng' }, steps: [], output: { sheet: 'Data', cell: 'B2' }, loadAs: 'range' })
    assert.throws(() => R.refresh('T.xlsx', 'N'), /also a source/)
    saveQ({ name: 'Base', source: { type: 'range', sheet: 'Data' }, steps: [], loadAs: 'none', loadToSheet: false })
    saveQ({ name: 'Sum', source: { type: 'query', name: 'Base' }, steps: [], output: { sheet: 'Data', cell: 'F1' }, loadAs: 'range' })
    assert.throws(() => R.refresh('T.xlsx', 'Sum'), /also a source/)
})

t('14. a query loop is called a loop; an empty pick says "Pick a query"', () => {
    const { wb } = fresh()
    wb.addSheet('Data', [['Item'], [1]])
    saveQ({ name: 'Base', source: { type: 'range', sheet: 'Data' }, steps: [], loadAs: 'none' })
    saveQ({ name: 'Mix', source: { type: 'query', name: 'Base' }, steps: [], loadAs: 'none' })
    const list = R.listQueries('T.xlsx')
    const loop = { name: 'Base', source: { type: 'query', name: 'Mix' }, steps: [] }
    const p = R.preview(wb, loop, list)
    assert.ok(/loop/i.test(p.error), p.error)
    const p2 = R.preview(wb, { name: 'X', source: { type: 'query', name: '' }, steps: [] }, list)
    assert.ok(/pick a query/i.test(p2.error), p2.error)
    assert.deepStrictEqual(R.dependents(list, 'Base'), ['Mix'])
})

t('21. a copy of a query with a long name gets its own sheet name', () => {
    const { wb } = fresh()
    wb.addSheet('Data', [['Item'], [1]])
    const name = 'A very long query name of 34 chars'
    saveQ({ name: name, source: { type: 'range', sheet: 'Data' }, steps: [], loadAs: 'table' })
    R.refresh('T.xlsx', name)
    const c = R.duplicateQuery('T.xlsx', name)
    assert.notStrictEqual(R.outputSheetName(c).toLowerCase(), R.outputSheetName(R.getQuery('T.xlsx', name)).toLowerCase())
    R.setLoad('T.xlsx', c.name, 'table', R.outputSheetName(c), 'A1')
})

t('text that looks like a date or a fraction is written as text', () => {
    assert.strictEqual(IO.safeValue('31-Dec-2024'), "'31-Dec-2024")
    assert.strictEqual(IO.safeValue('1/2'), "'1/2")
    assert.strictEqual(IO.safeValue('Wall'), 'Wall')
})

t('preview cache: same result, earlier steps are not run again, sources are not read again', () => {
    const { wb } = fresh()
    const data = [['Item', 'Sec', 'Qty']]
    for (let i = 1; i <= 50; i++) data.push([i, 'S' + (i % 3), i])
    wb.addSheet('Data', data)
    const q = { name: 'Q', source: { type: 'range', sheet: 'Data' }, steps: [
        { type: 'filter', column: 'Qty', op: 'gt', value: '5' }, { type: 'index', name: 'No', start: 1, step: 1, position: 'last' },
        { type: 'groupby', groupBy: ['Sec'], aggs: [{ name: 'T', op: 'sum', column: 'Qty' }] }] }
    const cache = R.makeCache()
    const a = R.preview(wb, q, [], cache)
    q.steps[2].aggs[0].op = 'max'
    const b = R.preview(wb, q, [], cache)
    const plain = R.preview(wb, q, [])
    assert.deepStrictEqual(b.snapshots, plain.snapshots)
    assert.strictEqual(b.reused, 2)
    assert.strictEqual(a.snapshots.length, 4)
    // the sheet changes: the cache does not see it until it is dropped
    wb.Worksheets.Item('Data').Range('C2').Value2 = 1000
    assert.strictEqual(R.cacheChanged(wb, cache), true)
    R.dropCache(cache)
    const c = R.preview(wb, q, [], cache)
    assert.deepStrictEqual(c.snapshots, R.preview(wb, q, []).snapshots)
})

if (failed.length) { console.log(failed.length + ' FAILED'); process.exit(1) }
console.log(n + ' fixes tests passed')
