// Runner + workbook layer tests, using the fake WPS object model.
const assert = require('assert')
const M = require('./mock-wps.js')
const app = M.createApp()
globalThis.Application = app
const wb = M.demoBook(app)
const E = require('../js/engine.js')
const IO = require('../js/wpsio.js')
const R = require('../js/runner.js')
let n = 0
function t(name, fn) { fn(); n++; console.log('  ok  ' + name) }
const WB = 'Demo.xlsx'

t('lists sheets, tables, names (hides internal sheets)', () => {
    assert.deepStrictEqual(IO.listSheets(wb), ['Sales', 'Sales2', 'Products', 'Budget'])
    assert.deepStrictEqual(IO.listTables(wb), [{ name: 'tblProducts', sheet: 'Products' }])
    assert.deepStrictEqual(IO.listNames(wb), ['rngBudget'])
})

t('reads a sheet with formats, and text codes stay text', () => {
    const s = IO.readSource(wb, { type: 'range', sheet: 'Sales', address: '' })
    assert.deepStrictEqual(s.columns, ['OrderID', 'Date', 'ProductID', 'Qty', 'Region'])
    assert.strictEqual(s.formats[1], 'yyyy-mm-dd')
    const p = IO.readSource(wb, { type: 'table', name: 'tblProducts' })
    assert.deepStrictEqual(p.rows.map(r => r[3]), ['007', '010', '123'])
})

const q1 = {
    name: 'Report',
    source: { type: 'range', sheet: 'Sales', address: '' },
    steps: [
        { type: 'append', sources: [{ type: 'range', sheet: 'Sales2', address: 'A1:F3' }], sourceColumn: 'From' },
        { type: 'merge', source: { type: 'table', name: 'tblProducts' }, kind: 'left', leftKeys: ['ProductID'], rightKeys: ['ProductID'], columns: ['Name', 'Price', 'Code'] },
        { type: 'custom', name: 'Big', formula: '=IF([Qty]>2,"Yes","No")', asValues: false },   // middle: becomes values
        { type: 'sort', column: 'OrderID', desc: false },
        { type: 'custom', name: 'Total', formula: '=[Qty]*[Price]', format: '0.00' },             // end: live formula
        { type: 'custom', name: 'Total2', formula: '=ROUND([Total]*1.1,2)' }
    ],
    output: { sheet: 'Report', cell: 'B2' }
}

t('save + refresh writes values and live formulas', () => {
    R.saveQuery(WB, JSON.parse(JSON.stringify(q1)))
    const done = R.refresh(WB, 'Report')
    assert.strictEqual(done.rowCount, 7)
    assert.deepStrictEqual(done.lastOutput, { sheet: 'Report', address: 'B2:N9' })
    const ws = wb.Worksheets.Item('Report')
    const head = ws.Range('B2:N2').Value2[0]
    assert.deepStrictEqual(head, ['OrderID', 'Date', 'ProductID', 'Qty', 'Region', 'Rep', 'From', 'Name', 'Price', 'Code', 'Big', 'Total', 'Total2'])
    assert.strictEqual(ws.Range('M3').Formula, '=E3*J3')      // live formula, first data row
    assert.strictEqual(ws.Range('M9').Formula, '=E9*J9')      // filled down
    assert.strictEqual(ws.Range('N3').Formula, '=ROUND(M3*1.1,2)')
    assert.strictEqual(ws.Range('M3').Value2, 4.5)            // 3 pens * 1.5
    assert.strictEqual(ws.Range('L5').Value2, 'Yes')          // Big as value (calculated on scratch sheet)
    assert.strictEqual(ws.Range('L5').Formula, 'Yes')
    assert.strictEqual(ws.Range('K3').Value2, '007')          // leading zeros kept
    assert.strictEqual(ws.Range('C3').NumberFormat, 'yyyy-mm-dd')
    assert.strictEqual(ws.Range('M3').NumberFormat, '0.00')
    assert.strictEqual(ws.Range('I7').Value2, null)           // P09 has no product
    assert.strictEqual(ws.Range('H3').Value2, 'Base')
})

t('queries are stored in a very hidden sheet and survive reload', () => {
    const store = wb.Worksheets.Item(IO.STORE_SHEET)
    assert.strictEqual(store.Visible, 2)
    assert.strictEqual(wb.Worksheets.Item(IO.SCRATCH_SHEET).Visible, 2)
    const qs = R.listQueries(WB)
    assert.strictEqual(qs.length, 1)
    assert.strictEqual(qs[0].steps.length, 6)
})

t('refresh after source change: output updates and shrinks cleanly', () => {
    const s2 = wb.Worksheets.Item('Sales2')
    s2.Range('A3:F3').Clear()                 // remove one row
    s2.Range('D2').Value2 = 10
    R.refresh(WB, 'Report')
    const ws = wb.Worksheets.Item('Report')
    assert.strictEqual(ws.Range('B9').Value2, null)           // old last row cleared
    assert.strictEqual(ws.Range('E8').Value2, 10)
    assert.strictEqual(ws.Range('M8').Value2, 120)            // 10 books * 12
})

t('query as a source + pivot + unpivot', () => {
    R.saveQuery(WB, {
        name: 'ByRegion', source: { type: 'query', name: 'Report' },
        steps: [
            { type: 'select', columns: ['Region', 'Name', 'Qty'] },
            { type: 'pivot', column: 'Name', values: 'Qty', agg: 'sum', groupBy: null },
            { type: 'sort', column: 'Region' }
        ],
        output: { sheet: 'ByRegion', cell: 'A1' }
    })
    R.refresh(WB, 'ByRegion')
    const v = wb.Worksheets.Item('ByRegion').UsedRange.Value2
    assert.deepStrictEqual(v[0], ['Region', 'Pen', 'Book', 'Bag', '(blank)'])
    assert.deepStrictEqual(v[1], ['East', 3, 10, 2, null])
    R.saveQuery(WB, {
        name: 'BudgetLong', source: { type: 'name', name: 'rngBudget' },
        steps: [{ type: 'unpivot', mode: 'other', columns: ['Region'], attrName: 'Month', valueName: 'Amount', skipBlank: true }],
        output: { sheet: 'BudgetLong', cell: 'A1' }
    })
    R.refresh(WB, 'BudgetLong')
    const b = wb.Worksheets.Item('BudgetLong').UsedRange.Value2
    assert.strictEqual(b.length, 6) // header + 5 non-blank cells
    assert.deepStrictEqual(b[5], ['West', 'Mar', 99])
})

t('refresh all, errors, protections', () => {
    const r = R.refreshAll(WB)
    assert.deepStrictEqual(r.done, ['Report', 'ByRegion', 'BudgetLong'])
    assert.throws(() => R.deleteQuery(WB, 'Report'), /used by: ByRegion/)
    assert.throws(() => R.saveQuery(WB, { name: 'Report', source: { type: 'range', sheet: 'Sales' }, steps: [] }), /already exists/)
    R.saveQuery(WB, { name: 'Loop', source: { type: 'range', sheet: 'Sales' }, steps: [], output: { sheet: 'Sales' } })
    assert.throws(() => R.refresh(WB, 'Loop'), /also a source/)
    R.saveQuery(WB, { name: 'Bad', source: { type: 'range', sheet: 'Sales' }, steps: [{ type: 'custom', name: 'X', formula: '=[Nope]*2' }], output: { sheet: 'Bad' } })
    assert.throws(() => R.refresh(WB, 'Bad'), /Unknown column \[Nope\]/)
    assert.ok(/Nope/.test(R.getQuery(WB, 'Bad').lastError))
    R.deleteQuery(WB, 'Bad', true); R.deleteQuery(WB, 'Loop', true)
})

t('rename keeps references working', () => {
    const q = R.getQuery(WB, 'Report')
    q.name = 'SalesReport'
    R.saveQuery(WB, q, 'Report')
    assert.strictEqual(R.getQuery(WB, 'ByRegion').source.name, 'SalesReport')
    R.refresh(WB, 'ByRegion')
})

t('connection only query does not write', () => {
    R.saveQuery(WB, { name: 'Stage', source: { type: 'range', sheet: 'Sales' }, steps: [], loadToSheet: false, output: { sheet: 'Stage' } })
    const q = R.refresh(WB, 'Stage')
    assert.strictEqual(q.lastOutput, null)
    assert.throws(() => wb.Worksheets.Item('Stage'))
})

t('preview gives a table per step and stops at the first error', () => {
    const p = R.preview(wb, { name: 'Tmp', source: { type: 'range', sheet: 'Sales' }, steps: [{ type: 'filter', column: 'Qty', op: 'ge', value: '3' }, { type: 'rename', from: 'Nope', to: 'X' }, { type: 'sort', column: 'Qty' }] })
    assert.strictEqual(p.snapshots.length, 2)
    assert.strictEqual(p.snapshots[1].rows.length, 3)
    assert.strictEqual(p.errorStep, 1)
})

t('BQ-style sheet: empty row 1, headers in row 2, formats from row 3', () => {
    const bq = wb.addSheet('BQ', [
        [null, null, null],
        ['Sq', 'Section', 'Contract Rate (RM)'],
        [1, 'A) STAIR FINISHES', 7.4],
        [2, 'B) EXTERNAL WALLS', 34]
    ])
    bq.Range('C3:C4').NumberFormat = '#,##0.00'
    const t = IO.readSource(wb, { type: 'range', sheet: 'BQ', address: '' })
    assert.deepStrictEqual(t.columns, ['Sq', 'Section', 'Contract Rate (RM)'])
    assert.strictEqual(t.rows.length, 2)
    assert.strictEqual(t.formats[2], '#,##0.00')
})

t('sum across area columns on a BQ-style sheet (live SUM formula)', () => {
    const ws = wb.addSheet('Areas', [
        [null, null, null, null, null],
        ['Item', 'PODIUM\n(Qty)', 'FACILITIES\n(LEVEL 11)', 'TOWER\n(Qty)', 'Contract Rate\n(RM)'],
        ['A.1', 369, 38, 892, 7.4],
        ['B.1', 269, null, null, 34],
        ['D.12', null, null, 62, 47]
    ])
    R.saveQuery(WB, {
        name: 'AreaTotals', source: { type: 'range', sheet: 'Areas' },
        steps: [
            { type: 'rowcalc', name: 'Total Qty', op: 'sum', columns: ['PODIUM\n(Qty)', 'FACILITIES\n(LEVEL 11)', 'TOWER\n(Qty)'], format: '#,##0' },
            { type: 'custom', name: 'Amount (RM)', formula: '=[Total Qty]*[Contract Rate\n(RM)]', format: '#,##0.00' }
        ],
        output: { sheet: 'AreaTotals', cell: 'A1' }
    })
    R.refresh(WB, 'AreaTotals')
    const o = wb.Worksheets.Item('AreaTotals')
    assert.strictEqual(o.Range('F2').Formula, '=SUM(B2,C2,D2)')
    assert.strictEqual(o.Range('F4').Formula, '=SUM(B4,C4,D4)')
    assert.deepStrictEqual(o.Range('F2:F4').Value2.map(r => r[0]), [1299, 269, 62])
    assert.strictEqual(o.Range('G2').Formula, '=F2*E2')
    assert.strictEqual(o.Range('G4').Value2, 62 * 47)
    assert.strictEqual(o.Range('F2').NumberFormat, '#,##0')
})

console.log(n + ' runner tests passed')
