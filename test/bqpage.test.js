// Tests for the BQ page (the Report laid out like a printed bill), with a part of the user's real bill (test/bq-pdf.js).
const assert = require('assert')
const M = require('./mock-wps.js')
const app = M.createApp()
globalThis.Application = app
const RP = require('../js/report.js')
const BQP = require('../js/bqpage.js')
const IO = require('../js/wpsio.js')
const R = require('../js/runner.js')
const F = require('./bq-pdf.js')
let n = 0
function t(name, fn) { fn(); n++; console.log('  ok  ' + name) }
const kindsOf = rep => rep.rowKinds.join(',')
const rowOf = (rep, kind, k) => rep.cells[rep.rowKinds.map((x, i) => (x === kind ? i : -1)).filter(i => i >= 0)[k || 0]]

t('the columns are found by their names (long data and wide data)', () => {
    const g = BQP.guess(F.longTable())
    assert.deepStrictEqual([g.section, g.headings, g.item, g.desc, g.unit, g.area, g.qty, g.total, g.rate, g.amount],
        ['Section', ['BQ Description'], 'Item', 'Description', 'Unit', 'Area', 'Qty', 'Total Qty', 'Contract Rate (RM)', 'Contract Amount'])
    assert.deepStrictEqual(g.hideAreas, ['Unallocated'])
    const w = BQP.guess(F.wideTable())
    assert.deepStrictEqual([w.area, w.qty, w.qtyCols, w.total], ['', '', ['PODIUM\n(Qty)', 'FACILITIES\n(Qty)', 'TOWER\n(Qty)'], 'Contract Qty'])
    assert.strictEqual(RP.isBill(F.longTable()), true)
    assert.strictEqual(RP.isBill({ columns: ['Name', 'City', 'Sales'], rows: [['a', 'b', 1]] }), false)
})

t('section title and item number are split like on the printed page', () => {
    assert.deepStrictEqual(BQP.splitSection('A) STAIR FINISHES (Labour and Material)'), { code: 'A', name: 'STAIR FINISHES', note: '(Labour and Material)' })
    assert.deepStrictEqual(BQP.splitSection('12. External works'), { code: '12', name: 'External works', note: '' })
    assert.deepStrictEqual(BQP.splitSection('PRELIMINARIES'), { code: '', name: 'PRELIMINARIES', note: '' })
    assert.deepStrictEqual(BQP.splitSection('Walls (see note) and floors'), { code: '', name: 'Walls (see note) and floors', note: '' })
    assert.deepStrictEqual([BQP.shortItem('A.1', 'A'), BQP.shortItem('A-12', 'A'), BQP.shortItem('B.1', 'A'), BQP.shortItem(7, 'A'), BQP.shortItem('1a', '')], [1, 12, 'B.1', 7, '1a'])
})

t('the page: the same rows, numbers and totals as the PDF', () => {
    const rep = RP.buildReport(F.longTable(), RP.bqPageReport(F.longTable()))
    assert.deepStrictEqual(rep.cells[0], ['Item', 'Description', 'Unit', 'Quantity', null, null, null, 'Contract', null])
    assert.deepStrictEqual(rep.cells[1], [null, null, null, 'PODIUM', 'FACILITIES', 'TOWER', 'Total', 'Rate (RM)', 'Amount (RM)'])
    assert.strictEqual(kindsOf(rep).split(',').slice(0, 15).join(','), 'head,head,blank,section,note,blank,heading1,blank,item,blank,item,blank,item,blank,collect')
    assert.deepStrictEqual(rowOf(rep, 'section'), ['A', 'STAIR FINISHES', null, null, null, null, null, null, null])
    assert.strictEqual(rowOf(rep, 'note')[1], '(Labour and Material)')
    assert.deepStrictEqual(rowOf(rep, 'item', 0), [1, '3mm Plaster to soffits of landing slabs.', 'M2', 369, 38, 892, 1299, 7.4, 9612.6])
    assert.deepStrictEqual(rowOf(rep, 'item', 2).slice(3), [469, 58, 2434, 2961, 6.6, 19542.6])
    assert.deepStrictEqual([rowOf(rep, 'collect', 0)[1], rowOf(rep, 'collect', 0)[8]], ['To Collection RM :', 44243.8])   // PDF page 1
    assert.strictEqual(rowOf(rep, 'collect', 1)[8], 112438)                                                                // PDF page 2
    // section B has two headings; its items are numbered 1..5
    assert.strictEqual(rep.rowKinds.filter(k => k === 'heading1').length, 3)
    assert.deepStrictEqual([3, 4, 5, 6, 7].map(k => rowOf(rep, 'item', k)[0]), [1, 2, 3, 4, 5])
    // "Unallocated" has no column, but counts in Total (item I.2: 31,793 with no area)
    assert.deepStrictEqual(rowOf(rep, 'item', 9).slice(2), ['m', null, null, null, 31793, 6, 190758])
    assert.ok(/1 item has a Total that is not the sum of the area columns shown \(quantity in: Unallocated\)/.test(rep.warnings.join(' ')))
    // summary
    assert.deepStrictEqual(rowOf(rep, 'sumitem', 0), ['A', 'Stair Finishes (Labour and Material)', null, null, null, null, null, null, 44243.8])
    assert.deepStrictEqual(rowOf(rep, 'sumitem', 2).slice(0, 2), ['I', 'Sundries (Labour Only)'])
    assert.deepStrictEqual([rowOf(rep, 'sumtotal')[1], rowOf(rep, 'sumtotal')[8]], ['TOTAL', 428145.8])
    assert.strictEqual(rep.numFormats[3], '#,##0;-#,##0;"-"')
    assert.strictEqual(rep.numFormats[8], '#,##0.00;-#,##0.00;"-"')
    assert.deepStrictEqual([rep.itemRows, rep.bq.sections, rep.sourceRows], [11, 3, 44])
})

t('wide data (one quantity column for each area) gives the same page', () => {
    const a = RP.buildReport(F.longTable(), RP.bqPageReport(F.longTable()))
    const b = RP.buildReport(F.wideTable(), RP.bqPageReport(F.wideTable()))
    // (a zero in long data is 0, in wide data too: the cells are the same)
    assert.deepStrictEqual(b.cells, a.cells)
    assert.strictEqual(kindsOf(b), kindsOf(a))
})

t('formulas: Total = sum of the areas, Amount = Total x Rate, Collection and Summary add up', () => {
    const rep = RP.buildReport(F.longTable(), RP.bqPageReport(F.longTable()))
    const at = (r, c) => { const f = rep.formulas.filter(x => x.r === r && x.c === c)[0]; return f ? RP.formulaText(f, 1, 1) : null }
    assert.strictEqual(at(8, 6), '=SUM(D9:F9)')
    assert.strictEqual(at(8, 8), '=ROUND(G9*H9,2)')
    assert.strictEqual(at(14, 8), '=SUM(I7:I14)')
    const i2 = rep.cells.findIndex(r => r[6] === 31793)
    assert.strictEqual(at(i2, 6), null)                       // not the sum of the columns shown: the value stays
    assert.strictEqual(at(i2, 8), '=ROUND(G' + (i2 + 1) + '*H' + (i2 + 1) + ',2)')
    const s0 = rep.rowKinds.indexOf('sumitem'), tot = rep.rowKinds.indexOf('sumtotal')
    assert.strictEqual(at(s0, 8), '=I15')
    assert.strictEqual(at(tot, 8), '=SUM(I' + (s0 + 1) + ':I' + (s0 + 3) + ')')
    // an Amount in the data that is not Total x Rate is kept as it is, and said
    const tb = F.longTable()
    tb.rows.forEach(r => { if (r[3] === 'A.2') r[9] = 15000 })
    const rep2 = RP.buildReport(tb, RP.bqPageReport(tb))
    assert.strictEqual(rep2.cells[10][8], 15000)
    assert.ok(!rep2.formulas.some(f => f.r === 10 && f.c === 8))
    assert.ok(/1 item has an Amount that is not Total × Rate/.test(rep2.warnings.join(' ')))
    // no formulas at all when the tick is off
    const sp = RP.bqPageReport(F.longTable()); sp.bq.formulas = false
    assert.strictEqual(RP.buildReport(F.longTable(), sp).formulas.length, 0)
})

t('settings: areas shown, title lines, no spacing, no collection, long item numbers, no amount column', () => {
    const tb = F.longTable()
    const sp = RP.bqPageReport(tb)
    sp.bq.hideAreas = []
    sp.bq.title = 'PROJECT X\nBRICKWORKS\n'
    sp.bq.spacing = false; sp.bq.collection = false; sp.bq.shortItem = false; sp.bq.splitSection = false
    const rep = RP.buildReport(tb, sp)
    assert.deepStrictEqual(rep.cells.slice(0, 3).map(r => r[0]), ['PROJECT X', 'BRICKWORKS', null])
    assert.deepStrictEqual(rep.cells[4].slice(3), ['PODIUM', 'FACILITIES', 'TOWER', 'Unallocated', 'Total', 'Rate (RM)', 'Amount (RM)'])
    assert.strictEqual(rep.headRows, 5)
    assert.deepStrictEqual(rowOf(rep, 'section').slice(0, 2), [null, 'A) STAIR FINISHES (Labour and Material)'])
    assert.strictEqual(rowOf(rep, 'item')[0], 'A.1')
    assert.ok(rep.rowKinds.indexOf('collect') < 0)
    assert.strictEqual(rep.warnings.length, 0)                 // every Total is now the sum of its columns
    assert.strictEqual(rowOf(rep, 'sumtotal')[9], 428145.8)    // the summary works without the collection rows
    // one quantity column, no areas, no rate: Item | Description | Unit | Qty
    const simple = { columns: ['Item', 'Description', 'Unit', 'Qty'], rows: [['1', 'Brick', 'M2', 10], ['2', 'Sand', 'M3', 2.5]], formats: [] }
    const r2 = RP.buildReport(simple, RP.bqPageReport(simple))
    assert.deepStrictEqual(r2.cells[0], ['Item', 'Description', 'Unit', 'Qty'])
    assert.deepStrictEqual(r2.cells.filter((r, i) => r2.rowKinds[i] === 'item'), [[1, 'Brick', 'M2', 10], [2, 'Sand', 'M3', 2.5]])
    assert.strictEqual(r2.numFormats[3], '#,##0.00;-#,##0.00;"-"')
    // a column that is gone: a clear message
    const bad = RP.bqPageReport(tb); bad.bq.desc = 'Descripton'
    assert.throws(() => RP.buildReport(tb, bad), /the column "Descripton" \(for Description\) is not in the query result any more.*Did you mean "Description"/)
    const none = RP.bqPageReport(tb); none.bq.desc = ''
    assert.throws(() => RP.buildReport(tb, none), /choose the column for "Description"/)
})

t('on the sheet: values, formulas, widths, bold / underline / italic, lines, and a second Load in the same place', () => {
    const wb = app.addWorkbook ? app.addWorkbook('Bill.xlsx') : M.demoBook(app)
    const WB = String(wb.Name)
    const tb = F.longTable()
    wb.addSheet('Bill', [tb.columns].concat(tb.rows))
    R.saveQuery(WB, { name: 'BQ', source: { type: 'range', sheet: 'Bill', address: '' }, steps: [], loadAs: 'report', loadToSheet: true, output: { sheet: 'Page', cell: 'B2' }, report: RP.bqPageReport(tb) })
    let q = R.refresh(WB, 'BQ')
    const ws = wb.Worksheets.Item('Page')
    assert.strictEqual(q.lastOutput.kind, 'report')
    assert.ok(/^B2:J\d+$/.test(q.lastOutput.address))
    const v = a => ws.Range(a).Value2, st = a => ws.Range(a).styleOf()
    assert.deepStrictEqual([v('B2'), v('C2'), v('E2'), v('E3'), v('H3'), v('J3')], ['Item', 'Description', 'Quantity', 'PODIUM', 'Total', 'Amount (RM)'])
    assert.deepStrictEqual([v('B5'), v('C5'), v('C6')], ['A', 'STAIR FINISHES', '(Labour and Material)'])
    assert.deepStrictEqual([st('C5').bold, st('C5').underline, st('C6').italic, st('C8').underline], [true, true, true, true])
    assert.deepStrictEqual([v('B10'), v('E10'), ws.Range('H10').Formula, ws.Range('J10').Formula], [1, 369, '=SUM(E10:G10)', '=ROUND(H10*I10,2)'])
    assert.strictEqual(ws.Range('J16').Formula, '=SUM(J8:J15)')
    assert.deepStrictEqual([ws.widths[2], ws.widths[3], ws.widths[4]], [6, 46, 7])
    assert.strictEqual(st('C10').wrap, true)
    assert.strictEqual(ws.Range('E10').NumberFormat, '#,##0;-#,##0;"-"')
    assert.deepStrictEqual([st('B10').hAlign, st('D10').hAlign, st('C16').hAlign], [-4108, -4108, -4152])
    // refresh: same place, same content
    q = R.refresh(WB, 'BQ')
    assert.strictEqual(v('C5'), 'STAIR FINISHES')
})

console.log(n + ' bqpage tests passed')
