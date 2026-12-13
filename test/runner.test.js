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
    assert.deepStrictEqual(done.lastOutput, { sheet: 'Report', address: 'B2:N9', kind: 'range' }) // old queries (no loadAs) stay plain ranges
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

t('transform steps on a BQ-style sheet: fill down, clean, change type, group by, live total at the end', () => {
    wb.addSheet('BQ2', [
        [null, null, null, null],
        ['Section', 'Item', 'Area', 'Qty'],
        ['A) STAIR', 'A.1', ' podium ', '1,200'],
        [null, 'A.2', 'TOWER', 30],
        [null, null, null, null],
        ['B) WALLS', 'B.1', 'tower', 'n/a'],
        [null, 'B.2', 'Podium\n', 5.5],
        ['TOTAL', null, null, 1235.5]
    ])
    R.saveQuery(WB, {
        name: 'BQSummary', source: { type: 'range', sheet: 'BQ2' },
        steps: [
            { type: 'keeprows', mode: 'removebottom', count: 1 },
            { type: 'removeblank', columns: [] },
            { type: 'fill', columns: ['Section'], direction: 'down' },
            { type: 'text', columns: ['Area'], op: 'clean' },
            { type: 'text', columns: ['Area'], op: 'proper' },
            { type: 'changetype', columns: ['Qty'], to: 'number', onError: 'blank' },
            { type: 'groupby', groupBy: ['Section', 'Area'], aggs: [{ op: 'sum', column: 'Qty', name: 'Qty' }, { op: 'rows', name: 'Items' }] },
            { type: 'index', name: 'No' },
            { type: 'custom', name: 'Qty x2', formula: '=[Qty]*2' }
        ],
        output: { sheet: 'BQSummary', cell: 'A1' }
    })
    const res = R.refresh(WB, 'BQSummary')
    assert.strictEqual(res.rowCount, 4)
    const o = wb.Worksheets.Item('BQSummary')
    assert.deepStrictEqual(o.Range('A1:F5').Value2, [
        ['No', 'Section', 'Area', 'Qty', 'Items', 'Qty x2'],
        [1, 'A) STAIR', 'Podium', 1200, 1, 2400],
        [2, 'A) STAIR', 'Tower', 30, 1, 60],
        [3, 'B) WALLS', 'Tower', null, 1, 0], // only bad values: sum is blank, like Power Query
        [4, 'B) WALLS', 'Podium', 5.5, 1, 11]
    ])
    assert.strictEqual(o.Range('F2').Formula, '=D2*2')
})

t('split, merge columns, extract and text codes are written as text, not numbers', () => {
    R.saveQuery(WB, {
        name: 'Codes', source: { type: 'table', name: 'tblProducts' },
        steps: [
            { type: 'combine', columns: ['ProductID', 'Code'], separator: '-', name: 'Key', keepOriginal: true },
            { type: 'split', column: 'Key', delimiter: '-' },
            { type: 'extract', column: 'Name', op: 'first', count: 2, name: 'Short' },
            { type: 'math', columns: ['Price'], op: 'multiply', value: '1.06' },
            { type: 'math', columns: ['Price'], op: 'round', value: '1' }
        ],
        output: { sheet: 'Codes', cell: 'A1' }
    })
    R.refresh(WB, 'Codes')
    const o = wb.Worksheets.Item('Codes')
    assert.deepStrictEqual(o.Range('A1:G1').Value2[0], ['ProductID', 'Name', 'Price', 'Code', 'Key.1', 'Key.2', 'Short'])
    // parts with leading zeros ("007") stay text; a plain "123" becomes a number
    assert.deepStrictEqual(o.Range('F2:F4').Value2.map(r => r[0]), ['007', '010', 123])
    assert.deepStrictEqual(o.Range('C2:C4').Value2.map(r => r[0]), [1.6, 12.7, 31.8])
    assert.deepStrictEqual(o.Range('G2:G4').Value2.map(r => r[0]), ['Pe', 'Bo', 'Ba'])
})

t('load as Table: a real table, refresh keeps one table, rename safe', () => {
    R.saveQuery(WB, { name: 'Sales Table', source: { type: 'range', sheet: 'Sales' }, steps: [{ type: 'custom', name: 'Double', formula: '=[Qty]*2' }],
        output: { sheet: 'SalesT', cell: 'B3' }, loadAs: 'table' })
    let q = R.refresh(WB, 'Sales Table')
    const ws = wb.Worksheets.Item('SalesT')
    assert.strictEqual(q.lastOutput.kind, 'table')
    assert.strictEqual(q.lastOutput.table, 'PQ_Sales_Table')
    assert.strictEqual(ws.tables.length, 1)
    assert.strictEqual(ws.tables[0].addr, 'B3:G8')
    assert.strictEqual(ws.tables[0].TableStyle, 'TableStyleMedium2')
    assert.strictEqual(ws.Range('G4').Formula, '=E4*2')
    // refresh: still exactly one table, same name
    q = R.refresh(WB, 'Sales Table')
    assert.strictEqual(ws.tables.length, 1)
    assert.strictEqual(ws.tables[0].Name, 'PQ_Sales_Table')
    // switch to plain range: the table is removed
    const list = R.listQueries(WB)
    const sq = R.findQuery(list, 'Sales Table'); sq.loadAs = 'range'
    R.saveQuery(WB, sq, 'Sales Table')
    q = R.refresh(WB, 'Sales Table')
    assert.strictEqual(ws.tables.length, 0)
    assert.strictEqual(q.lastOutput.kind, 'range')
    assert.strictEqual(ws.Range('B3').Value2, 'OrderID')
})

t('load as PivotTable: hidden data sheet, refresh keeps the same PivotTable, switching cleans up', () => {
    R.saveQuery(WB, { name: 'SalesPivot', source: { type: 'range', sheet: 'Sales' }, steps: [], output: { sheet: 'PivotOut', cell: 'A3' }, loadAs: 'pivot' })
    let q = R.refresh(WB, 'SalesPivot')
    const out = wb.Worksheets.Item('PivotOut')
    assert.strictEqual(q.lastOutput.kind, 'pivot')
    assert.strictEqual(q.lastOutput.pivot, 'PQ_SalesPivot')
    const ds = wb.Worksheets.Item(q.lastOutput.dataSheet)
    assert.strictEqual(ds.Visible, 2)                              // very hidden
    assert.ok(IO.isInternalSheet(ds.Name))                         // not shown in the source lists
    assert.strictEqual(out.Range('A3').Value2, 'PivotTable PQ_SalesPivot 5x5')
    // source grows: the same PivotTable now reads 6 rows
    wb.Worksheets.Item('Sales').Range('A7:E7').Value2 = [[1006, 45296, 'P02', 9, 'East']]
    q = R.refresh(WB, 'SalesPivot')
    assert.strictEqual(out.pivots.length, 1)
    assert.strictEqual(out.pivots[0].refreshes, 2)
    assert.strictEqual(out.Range('A3').Value2, 'PivotTable PQ_SalesPivot 6x5')
    // value fields get the number format of their column (the user's own format is kept)
    const pt = out.pivots[0]
    const fQty = pt.addDataField('Qty'), fId = pt.addDataField('OrderID', 'Count'), fMine = pt.addDataField('Qty')
    fMine.NumberFormat = '0.0'
    const sq0 = R.findQuery(R.listQueries(WB), 'SalesPivot')
    sq0.steps = [{ type: 'numformat', columns: ['Qty'], category: 'number', decimals: 2, thousands: true }]
    R.saveQuery(WB, sq0, 'SalesPivot')
    q = R.refresh(WB, 'SalesPivot')
    assert.strictEqual(fQty.NumberFormat, '#,##0.00')
    assert.strictEqual(fId.NumberFormat, 'General')
    assert.strictEqual(fMine.NumberFormat, '0.0')
    assert.strictEqual(q.lastOutput.formats.Qty, '#,##0.00')
    const fNew = pt.addDataField('Qty')                      // dragged in later: the event handler formats it
    assert.strictEqual(IO.applyPivotFormats(pt, q.lastOutput.formats), 1)
    assert.strictEqual(fNew.NumberFormat, '#,##0.00')
    // layout: whole table tabular + no subtotals, Section compact, Region repeats labels
    const fSec = pt.addRowField('ProductID'), fReg = pt.addRowField('Region'), fOther = pt.addRowField('Date')
    const sq1 = R.findQuery(R.listQueries(WB), 'SalesPivot')
    sq1.pivotLayout = { form: 'tabular', repeat: 'no', subtotals: 'off', grand: 'rows', blank: 'keep',
        fields: { ProductID: { form: 'compact' }, Region: { repeat: 'yes', subtotal: 'on' } } }
    R.saveQuery(WB, sq1, 'SalesPivot')
    R.refresh(WB, 'SalesPivot')
    assert.strictEqual(pt.rowAxis, 1)
    assert.strictEqual(pt.repeatAll, 1)
    assert.deepStrictEqual([pt.RowGrand, pt.ColumnGrand], [true, false])
    assert.deepStrictEqual([fSec.LayoutForm, fSec.LayoutCompactRow, fSec.RepeatLabels], [1, true, false])
    assert.deepStrictEqual([fReg.LayoutForm, fReg.LayoutCompactRow, fReg.RepeatLabels, fReg.subtotals], [0, false, true, true])
    assert.deepStrictEqual([fOther.LayoutForm, fOther.LayoutCompactRow, fOther.subtotals], [0, false, false])
    // 'keep' everywhere: nothing is touched
    fOther.LayoutForm = 1; fOther.LayoutCompactRow = true
    assert.strictEqual(IO.applyPivotLayout(pt, { form: 'keep', repeat: 'keep', fields: {} }), 0)
    assert.deepStrictEqual([fOther.LayoutForm, fOther.LayoutCompactRow], [1, true])
    // style: header, label levels, bands, subtotal / grand total rows, zero as "-"
    const grid = [['Section', 'Item', 'Sum of Qty'], ['A) STAIR', 'A.1', 5], [null, 'A.2', 0], ['A) STAIR Total', null, 5],
        ['B) WALLS', 'B.1', 7], [null, 'B.2', 3], ['B) WALLS Total', null, 10], ['Grand Total', null, 15]]
    const paint = () => { out.Range('A3:C10').Value2 = grid }
    pt.box = { table: 'A3:C10', body: 'C4:C10' }
    fSec.DataRange = out.Range('A4:A9'); fReg.DataRange = out.Range('B4:B8'); fOther.DataRange = out.Range('B4:B8')
    paint()
    const st = { base: 'none', border: 'thin', wrap: 'yes', size: '10', font: 'Arial',
        header: { fill: '#D9E1F2', bold: true }, levels: [{ bold: true, underline: true }, { italic: true }],
        items: {}, band: { fill: '#F2F2F2' }, subtotal: { bold: true, fill: '#EEEEEE' }, grand: { fill: '#404040', color: '#FFFFFF', bold: true },
        values: { zeroDash: true } }
    assert.strictEqual(IO.applyPivotStyle(pt, { base: 'keep', levels: [{}], header: {} }), 0)   // nothing chosen: nothing done
    assert.ok(IO.applyPivotStyle(pt, st) > 5)
    const S = a => out.Range(a).styleOf()
    assert.strictEqual(pt.TableStyle2, '')
    assert.deepStrictEqual([S('A3').fill, S('C3').bold], [0xF2E1D9, true])                      // #D9E1F2 as BGR
    assert.deepStrictEqual([S('A4').bold, S('A4').underline, S('B4').italic], [true, true, true])
    assert.deepStrictEqual([S('A4').fill, S('C5').fill, S('C7').fill, S('C8').fill], [undefined, 0xF2F2F2, undefined, 0xF2F2F2])
    assert.deepStrictEqual([S('B6').bold, S('C6').fill], [true, 0xEEEEEE])
    assert.deepStrictEqual([S('C10').fill, S('A10').color, S('B10').bold], [0x404040, 0xFFFFFF, true])
    assert.deepStrictEqual([S('B5').fontSize, S('B5').fontName, S('B5').wrap], [10, 'Arial', true])
    assert.ok(out.borders.some(b => b[0] === 'A3:C10' && b[2] === 1))
    assert.strictEqual(fQty.NumberFormat, '#,##0.00;-#,##0.00;"-"')
    // saved with the query: applied again on Refresh
    const sq2 = R.findQuery(R.listQueries(WB), 'SalesPivot'); sq2.pivotStyle = st
    R.saveQuery(WB, sq2, 'SalesPivot')
    out.Range('A3:C10').Clear(); paint()
    R.refresh(WB, 'SalesPivot')
    assert.strictEqual(S('C10').fill, 0x404040)
    assert.strictEqual(fQty.NumberFormat, '#,##0.00;-#,##0.00;"-"')                          // the user's own format stays
    delete pt.box
    // switch to Connection only: PivotTable and data sheet are removed
    const sq = R.findQuery(R.listQueries(WB), 'SalesPivot'); sq.loadAs = 'none'; sq.loadToSheet = false
    R.saveQuery(WB, sq, 'SalesPivot')
    R.refresh(WB, 'SalesPivot')
    assert.strictEqual(out.pivots.length, 0)
    assert.throws(() => wb.Worksheets.Item(q.lastOutput.dataSheet), /no sheet/)
    wb.Worksheets.Item('Sales').Range('A7:E7').Clear()
    assert.strictEqual(R.loadMode({ loadToSheet: true }), 'range')
    assert.strictEqual(R.loadMode({ loadAs: 'pivot' }), 'pivot')
})

t('setLoad (panel "Load…"): connection only -> Table on another sheet -> connection only', () => {
    R.saveQuery(WB, { name: 'Conn', source: { type: 'range', sheet: 'Sales' }, steps: [], output: { sheet: '' }, loadToSheet: false })
    R.refresh(WB, 'Conn')
    let q = R.setLoad(WB, 'Conn', 'table', 'ConnOut', 'b2')
    assert.strictEqual(q.lastOutput.kind, 'table')
    assert.strictEqual(q.lastOutput.sheet, 'ConnOut')
    assert.strictEqual(q.lastOutput.address, 'B2:F7')
    const saved = R.findQuery(R.listQueries(WB), 'Conn')
    assert.strictEqual(saved.loadAs, 'table'); assert.strictEqual(saved.loadToSheet, true); assert.strictEqual(saved.output.cell, 'B2')
    assert.strictEqual(wb.Worksheets.Item('ConnOut').ListObjects.Count, 1)
    q = R.setLoad(WB, 'Conn', 'none', '', '')
    assert.strictEqual(R.loadMode(q), 'none')
    assert.strictEqual(wb.Worksheets.Item('ConnOut').ListObjects.Count, 0)
    assert.throws(() => R.setLoad(WB, 'Conn', 'chart', '', ''), /Unknown load type/)
})

// ---------- v2.0.0 ----------

t('2.0 import from files: CSV (file API and fallback) + other workbook, opened read-only and closed', () => {
    app.files['C:\\data\\boq.csv'] = { text: 'Section,Qty\nTower,5\nPodium,3\n' }
    app.files['C:\\data\\other.xlsx'] = { sheets: { Summary: [['x']], Items: [['Section', 'QTY '], ['Tower', 2], ['Facilities', 4]] } }
    // 1) no wps.FileSystem: WPS opens the CSV as a workbook
    const before = app.books.length
    let tb = IO.readSource(wb, { type: 'csv', path: 'C:\\data\\boq.csv' })
    assert.deepStrictEqual(tb.columns, ['Section', 'Qty'])
    assert.deepStrictEqual(tb.rows, [['Tower', 5], ['Podium', 3]])
    assert.strictEqual(app.books.length, before)
    assert.strictEqual(app.ActiveWorkbook, wb)
    // 2) with the file API: our own CSV parser (quotes, semicolons)
    globalThis.wps = { FileSystem: { ReadFile: p => (p === 'C:\\data\\eu.csv' ? 'Section;Qty\n"Tower; A";1,5\n' : null) } }
    tb = IO.readSource(wb, { type: 'csv', path: 'C:\\data\\eu.csv' })
    assert.deepStrictEqual(tb.rows, [['Tower; A', '1,5']])
    delete globalThis.wps
    // 3) another workbook: a named sheet, and the first sheet by default
    tb = IO.readSource(wb, { type: 'file', path: 'C:\\data\\other.xlsx', item: { type: 'range', sheet: 'Items' } })
    assert.deepStrictEqual(tb.rows, [['Tower', 2], ['Facilities', 4]])
    assert.deepStrictEqual(IO.listFileItems('C:\\data\\other.xlsx').sheets, ['Summary', 'Items'])
    assert.strictEqual(app.books.length, before)
    assert.throws(() => IO.readSource(wb, { type: 'file', path: 'C:\\nope.xlsx' }), /cannot be opened/)
    assert.throws(() => IO.readSource(wb, { type: 'file', path: 'C:\\data\\other.xlsx', item: { sheet: 'Gone' } }), /Sheet "Gone" not found/)
    assert.strictEqual(E.sourceLabel({ type: 'file', path: 'C:\\data\\other.xlsx', item: { type: 'range', sheet: 'Items' } }), 'File: other.xlsx > Items')
    // 4) a query on a CSV + another workbook appended with smart column matching
    R.saveQuery(WB, { name: 'FromFiles', source: { type: 'csv', path: 'C:\\data\\boq.csv' },
        steps: [{ type: 'append', sources: [{ type: 'file', path: 'C:\\data\\other.xlsx', item: { sheet: 'Items' } }], matchBy: 'smart' },
            { type: 'groupby', groupBy: ['Section'], aggs: [{ name: 'Total', op: 'sum', column: 'Qty' }] }],
        output: { sheet: 'FromFiles', cell: 'A1' }, loadAs: 'range' })
    const res = R.refresh(WB, 'FromFiles')
    assert.ok(!res.error, res.error)
    const out = IO.readValues(wb.Worksheets.Item('FromFiles').UsedRange)
    assert.deepStrictEqual(out, [['Section', 'Total'], ['Tower', 7], ['Podium', 3], ['Facilities', 4]])
    // the file picker
    app.nextPick = 'C:\\data\\boq.csv'
    assert.strictEqual(IO.pickFile('csv'), 'C:\\data\\boq.csv')
    assert.strictEqual(IO.pickFile('csv'), null)
})

t('2.0 duplicate a query, cell error codes become #N/A text', () => {
    const copy = R.duplicateQuery(WB, 'FromFiles')
    assert.strictEqual(copy.name, 'FromFiles (2)')
    assert.strictEqual(copy.loadAs, 'none')
    assert.ok(!copy.lastOutput)
    assert.strictEqual(R.duplicateQuery(WB, 'FromFiles').name, 'FromFiles (3)')
    const names = R.listQueries(WB).map(q => q.name)
    assert.ok(names.indexOf('FromFiles (2)') === names.indexOf('FromFiles') + 1)
    const ws = wb.Worksheets.Item('Budget')
    const rng = { Rows: { Count: 1 }, Columns: { Count: 2 }, Value2: [[-2146826246, 5]], Worksheet: ws }
    assert.deepStrictEqual(IO.readValues(rng), [['#N/A', 5]])
})

console.log(n + ' runner tests passed')
