// Tests for the Report (our own pivot): pure logic in js/report.js + the sheet writer with the fake WPS.
const assert = require('assert')
const M = require('./mock-wps.js')
const app = M.createApp()
globalThis.Application = app
const E = require('../js/engine.js')
const RP = require('../js/report.js')
const IO = require('../js/wpsio.js')
const R = require('../js/runner.js')
const SOFT = !!process.env.PQ_SOFT, failed = []
let n = 0
function t(name, fn) {
    if (!SOFT) { fn(); n++; console.log('  ok  ' + name); return }
    try { fn(); n++; console.log('  ok  ' + name) } catch (e) { failed.push(name); console.log('  FAIL ' + name + '\n       ' + String(e.message).split('\n').slice(0, 8).join(' | ')) }
}
const bq = { columns: ['Section', 'Desc', 'Unit', 'Area', 'Qty', 'Rate', 'Amount'], formats: [null, null, null, null, '#,##0.00', null, '#,##0.00'], rows: [
    ['Walls', 'Brick', 'M2', 'Podium', 100, 50, 5000], ['Walls', 'Brick', 'M2', 'Tower', 20, 50, 1000], ['Walls', 'Plaster', 'M2', 'Podium', '200', 12, 2400],
    ['Floors', 'Screed', 'M2', 'Tower', 80, 20, 1600], ['Floors', 'Tiles', 'm2 ', 'Podium', 80, 60, 4800], ['Roof', 'Membrane', 'M2', null, 40, 35, 1400]] }
const kinds = rep => rep.rowKinds.join(',')
const colOf = (rep, c) => rep.cells.map(r => r[c])

t('default report: headings, items, subtotals, grand total; text numbers are added; same unit / rate shown', () => {
    const sp = RP.defaultReport(bq)
    assert.deepStrictEqual(sp.rows, ['Section', 'Desc'])
    assert.deepStrictEqual(sp.values.map(v => v.column + ':' + v.op), ['Unit:same', 'Qty:sum', 'Rate:same', 'Amount:sum'])
    const rep = RP.buildReport(bq, sp)
    assert.strictEqual(kinds(rep), 'head,group1,item,item,sub1,group1,item,item,sub1,group1,item,sub1,grand')
    assert.deepStrictEqual(rep.cells[0], ['Desc', 'Unit', 'Qty', 'Rate', 'Amount'])
    assert.deepStrictEqual(rep.cells[2], ['Brick', 'M2', 120, 50, 6000])
    assert.deepStrictEqual(rep.cells[3], ['Plaster', 'M2', 200, 12, 2400]) // '200' is text in the data
    assert.deepStrictEqual(rep.cells[4], ['Total Walls', null, 320, null, 8400])
    assert.deepStrictEqual(rep.cells[12], ['Grand total', null, 520, null, 16200])
    assert.strictEqual(rep.numFormats[4], '#,##0.00')
    assert.strictEqual(rep.itemRows, 5)
})

t('column field: one column per area + Total, blanks get a name, source order is kept', () => {
    const rep = RP.buildReport(bq, { rows: ['Section', 'Desc'], cols: ['Area'], values: [{ column: 'Amount', op: 'sum' }], layout: 'outline', subtotals: { Section: 'top' } })
    assert.deepStrictEqual(rep.cells[0], ['Section / Desc', 'Podium', 'Tower', '(blank)', 'Total'])
    assert.deepStrictEqual(rep.cells[1], ['Walls', 7400, 1000, null, 8400])
    assert.deepStrictEqual(rep.cells[2], ['Brick', 5000, 1000, null, 6000])
    assert.deepStrictEqual(rep.cells[rep.rows - 1], ['Grand total', 12200, 2600, 1400, 16200])
    assert.deepStrictEqual(colOf(rep, 0).slice(1), ['Walls', 'Brick', 'Plaster', 'Floors', 'Screed', 'Tiles', 'Roof', 'Membrane', 'Grand total'])
})

t('show as: % of grand total, running total, rank; sort by value; Top N keeps the largest and adds Others', () => {
    const rep = RP.buildReport(bq, { rows: ['Section', 'Desc'], cols: [], layout: 'tabular', subtotals: { Section: 'bottom' }, order: { Section: 'asc:0' }, topN: { Desc: { n: 1, others: true } },
        values: [{ column: 'Amount', op: 'sum' }, { column: 'Amount', op: 'sum', show: 'pctGrand' }, { column: 'Amount', op: 'sum', show: 'running' }, { column: 'Amount', op: 'sum', show: 'rank' }] })
    assert.deepStrictEqual(colOf(rep, 0).filter(x => x && !/^Total|Grand/.test(x)), ['Section', 'Roof', 'Floors', 'Walls'])
    const floors = rep.cells.filter(r => r[1] === 'Tiles' || r[1] === 'Others').slice(0, 2)
    assert.deepStrictEqual(floors.map(r => [r[1], r[2]]), [['Tiles', 4800], ['Others', 1600]]) // Tiles is the largest, not the first
    const g = rep.cells[rep.rows - 1]
    assert.deepStrictEqual([g[2], g[3]], [16200, 1])
    assert.ok(/%/.test(rep.numFormats[3]))
})

t('all the calculations; a field that is gone gives a clear error with a suggestion', () => {
    const ops = ['sum', 'rows', 'count', 'distinct', 'avg', 'min', 'max', 'first', 'last', 'join', 'same']
    const rep = RP.buildReport(bq, { rows: ['Section'], cols: [], grandTotal: { rows: 'none' }, values: ops.map(op => ({ column: op === 'join' || op === 'same' ? 'Unit' : 'Qty', op: op })) })
    assert.deepStrictEqual(rep.cells[1], ['Walls', 320, 3, 3, 3, 106.666666666667, 20, 200, 100, '200', 'M2', 'M2'])
    assert.deepStrictEqual(rep.cells[2].slice(-2), ['M2, m2', 'M2']) // "M2" and "m2 " are the same unit
    assert.throws(() => RP.buildReport(bq, { rows: ['Sektion'], values: [{ column: 'Qty', op: 'sum' }] }), e => e.code === 'nofield' && /Did you mean "Section"/.test(e.message))
    assert.throws(() => RP.buildReport(bq, { rows: [], values: [{ column: 'Qty', op: 'sum' }] }), /at least one field to Rows/)
    assert.throws(() => RP.buildReport(bq, { rows: ['Section'], values: [] }), /at least one field to Values/)
    const empty = RP.buildReport({ columns: bq.columns, formats: bq.formats, rows: [] }, RP.defaultReport(bq))
    assert.ok(empty.warnings.length === 1 && empty.rows >= 1)
})

t('totals as formulas; zero as dash; hide zero rows; detail rows', () => {
    const f = RP.buildReport(bq, { rows: ['Section', 'Desc'], cols: [], values: [{ column: 'Amount', op: 'sum' }], subtotals: { Section: 'bottom' }, totalsAsFormulas: true })
    assert.ok(f.formulas.length >= 4)
    assert.ok(/^=SUBTOTAL\(9,|^=SUM\(/.test(RP.formulaText(f.formulas[0], 1, 1)))
    const z = { columns: ['K', 'V'], formats: [null, null], rows: [['a', 0], ['b', 5], ['a', 0]] }
    assert.strictEqual(RP.buildReport(z, { rows: ['K'], values: [{ column: 'V', op: 'sum' }], hideZeroRows: true }).itemRows, 1)
    assert.strictEqual(RP.buildReport(z, { rows: ['K'], values: [{ column: 'V', op: 'sum' }], detail: true }).itemRows, 3)
    assert.ok(/-/.test(RP.buildReport(z, { rows: ['K'], values: [{ column: 'V', op: 'sum' }], zeroAs: '-' }).numFormats[1]))
})

t('quick on 50,000 rows', () => {
    const rows = []
    for (let i = 0; i < 50000; i++) rows.push(['S' + (i % 20), 'Item ' + (i % 700), 'M2', 'A' + (i % 4), i % 13, 2.5, (i % 13) * 2.5])
    const big = { columns: bq.columns, formats: bq.formats, rows: rows }
    const t0 = Date.now()
    const rep = RP.buildReport(big, { rows: ['Section', 'Desc'], cols: ['Area'], values: [{ column: 'Qty', op: 'sum' }, { column: 'Amount', op: 'sum' }], subtotals: { Section: 'bottom' } })
    const ms = Date.now() - t0
    console.log('      50,000 rows -> ' + rep.rows + ' x ' + rep.cols + ' report in ' + ms + ' ms')
    assert.ok(ms < 1500)
})

// ----- on the sheet (fake WPS)
const wb = app.addBook('T.xlsx')
wb.addSheet('BQ', [bq.columns].concat(bq.rows))
const WB = 'T.xlsx'
const cells = (sheet, addr) => IO.readValues(wb.Worksheets.Item(sheet).Range(addr))

t('load as Report: written as normal cells, refresh follows the data, smaller report leaves nothing behind', () => {
    const q = { name: 'Sum', source: { type: 'range', sheet: 'BQ', address: '' }, steps: [], loadAs: 'report', loadToSheet: true, output: { sheet: 'Summary', cell: 'B2' }, report: RP.defaultReport(bq) }
    R.saveQuery(WB, q)
    R.refresh(WB, 'Sum')
    let saved = R.getQuery(WB, 'Sum')
    assert.strictEqual(saved.lastOutput.kind, 'report')
    assert.strictEqual(saved.lastOutput.address, 'B2:F14')
    let v = cells('Summary', 'B2:F14')
    assert.deepStrictEqual(v[0], ['Desc', 'Unit', 'Qty', 'Rate', 'Amount'])
    assert.deepStrictEqual(v[12], ['Grand total', null, 520, null, 16200])
    // the data changes: Roof goes away
    wb.Worksheets.Item('BQ').Range('A7:G7').Clear()
    R.refresh(WB, 'Sum')
    saved = R.getQuery(WB, 'Sum')
    assert.strictEqual(saved.lastOutput.address, 'B2:F11')
    v = cells('Summary', 'B2:F14')
    assert.deepStrictEqual(v[9], ['Grand total', null, 480, null, 14800])
    assert.deepStrictEqual(v[10], [null, null, null, null, null])
    assert.deepStrictEqual(v[12], [null, null, null, null, null])
})

t('the report never writes over cells of the user; switching Report <-> Table cleans up', () => {
    const ws = wb.Worksheets.Item('Summary')
    ws.Range('H3').Value2 = 'my note'
    const q = R.getQuery(WB, 'Sum')
    q.report.cols = ['Area'] // now the report is wider and would reach H
    q.report.values = [{ column: 'Qty', op: 'sum' }, { column: 'Amount', op: 'sum' }]
    R.saveQuery(WB, q, 'Sum')
    assert.throws(() => R.refresh(WB, 'Sum'), /cell H3 .* is not empty/)
    assert.strictEqual(cells('Summary', 'H3:H3')[0][0], 'my note')
    ws.Range('H3').Clear()
    R.refresh(WB, 'Sum')
    assert.ok(/^B2:/.test(R.getQuery(WB, 'Sum').lastOutput.address))
    R.setLoad(WB, 'Sum', 'table', 'Summary', 'B2')
    assert.strictEqual(R.getQuery(WB, 'Sum').lastOutput.kind, 'table')
    assert.strictEqual(cells('Summary', 'B2:B2')[0][0], 'Section')
    R.setLoad(WB, 'Sum', 'report', 'Summary', 'B2')
    assert.strictEqual(R.getQuery(WB, 'Sum').lastOutput.kind, 'report')
    assert.strictEqual(wb.Worksheets.Item('Summary').ListObjects.Count, 0)
})

t('a report cannot be chosen before it is set up', () => {
    R.saveQuery(WB, { name: 'Plain', source: { type: 'range', sheet: 'BQ', address: '' }, steps: [], loadAs: 'none', loadToSheet: false })
    assert.throws(() => R.setLoad(WB, 'Plain', 'report', 'X', 'A1'), /Set up the report/)
    assert.strictEqual(R.loadMode(R.getQuery(WB, 'Plain')), 'none')
})

// ---------- v2.3.0: a layout for each row field (compact / outline / tabular, any order) ----------

t('older reports keep their layout: outline = compact, mixed heading / column = compact / tabular without indent', () => {
    let sp = RP.normalizeSpec({ rows: ['Section', 'Desc'], layout: 'mixed', fieldLayout: { Section: 'heading' } })
    assert.strictEqual(sp.form, 'mixed')
    assert.deepStrictEqual(RP.fieldForms(sp), ['compact', 'tabular'])
    assert.strictEqual(sp.indent, false)
    assert.strictEqual(sp.layout, 'pivot')
    sp = RP.normalizeSpec({ rows: ['Section', 'Desc'], layout: 'outline' })
    assert.deepStrictEqual(RP.fieldForms(sp), ['compact', 'compact'])
    assert.strictEqual(sp.indent, undefined)
    assert.deepStrictEqual(RP.fieldForms(RP.normalizeSpec({ rows: ['Section', 'Desc'], layout: 'tabular' })), ['tabular', 'tabular'])
    assert.strictEqual(RP.normalizeSpec({ layout: 'bq' }).layout, 'bq')
    // the default BQ report still looks like before
    const rep = RP.buildReport(bq, RP.bqReport(bq))
    assert.deepStrictEqual(rep.cells[0].slice(0, 2), ['Desc', 'Unit'])
    assert.ok(rep.indents.every(k => k === 0))
})

t('mixed: tabular Section, outline Area, then the items in their own column', () => {
    const rep = RP.buildReport(bq, { rows: ['Section', 'Area', 'Desc'], values: [{ column: 'Amount', op: 'sum' }], form: 'mixed', fieldForm: { Section: 'tabular', Area: 'outline' } })
    assert.strictEqual(rep.labelCols, 3)
    assert.deepStrictEqual(rep.cells[0], ['Section', 'Area', 'Desc', 'Amount'])
    assert.deepStrictEqual(rep.cells[1], ['Walls', 'Podium', null, null])     // Section sits on the first row of its group
    assert.deepStrictEqual(rep.cells[2], [null, null, 'Brick', 5000])
    assert.deepStrictEqual(rep.cells[4], [null, 'Tower', null, null])
    assert.deepStrictEqual(rep.cells[6], ['Floors', 'Tower', null, null])
    assert.strictEqual(kinds(rep), 'head,group2,item,item,group2,item,group2,item,group2,item,group2,item,grand')
    assert.deepStrictEqual(rep.forms, ['tabular', 'outline', 'tabular'])
})

t('mixed: tabular Area, then compact Section with the items indented in the same column', () => {
    const rep = RP.buildReport(bq, { rows: ['Area', 'Section', 'Desc'], values: [{ column: 'Amount', op: 'sum' }], form: 'mixed', fieldForm: { Area: 'tabular', Section: 'compact' } })
    assert.strictEqual(rep.labelCols, 2)
    assert.deepStrictEqual(rep.cells[1], ['Podium', 'Walls', null])
    assert.deepStrictEqual(rep.cells[2], [null, 'Brick', 5000])
    assert.deepStrictEqual(rep.labelIndents[2], [0, 1])
    assert.strictEqual(rep.labelIndents[1], null)
    assert.deepStrictEqual(rep.cells[6], ['Tower', 'Walls', null])
})

t('outline with repeat labels, subtotal below, a blank line after each group and +/- groups', () => {
    const rep = RP.buildReport(bq, { rows: ['Section', 'Desc'], values: [{ column: 'Amount', op: 'sum' }], form: 'outline', repeat: { Section: true }, blankAfter: { Section: true }, subtotals: { Section: 'bottom' }, groupRows: true })
    assert.strictEqual(kinds(rep), 'head,group1,item,item,sub1,blank,group1,item,item,sub1,blank,group1,item,sub1,blank,grand')
    assert.deepStrictEqual(rep.cells[2], ['Walls', 'Brick', 6000])
    assert.deepStrictEqual(rep.cells[4], ['Total Walls', null, 8400])
    assert.deepStrictEqual(rep.cells[5], [null, null, null])
    assert.deepStrictEqual(rep.groups[0], { r1: 2, r2: 3, level: 0, above: true })
    // tabular: subtotal "on the heading" has no heading row, so it goes below
    const tab = RP.buildReport(bq, { rows: ['Section', 'Desc'], values: [{ column: 'Amount', op: 'sum' }], form: 'tabular', subtotals: { Section: 'top' } })
    assert.strictEqual(kinds(tab).split(',').slice(0, 4).join(), 'head,item,item,sub1')
    assert.deepStrictEqual(tab.cells[1], ['Walls', 'Brick', 6000])
    // tidy keeps the new settings of fields that are used, drops the others
    const t2 = RP.tidySpec({ rows: ['Section'], form: 'mixed', fieldForm: { Section: 'outline', Gone: 'tabular' }, repeat: { Gone: true }, blankAfter: { Section: true } })
    assert.deepStrictEqual(t2.fieldForm, { Section: 'outline' })
    assert.deepStrictEqual(t2.repeat, {})
    assert.deepStrictEqual(t2.blankAfter, { Section: true })
})

t('on the sheet: indent in any label column, +/- folds, and a Load without folds takes them away', () => {
    const q = { name: 'Fold', source: { type: 'range', sheet: 'BQ', address: '' }, steps: [], loadAs: 'report', loadToSheet: true, output: { sheet: 'Folds', cell: 'B2' },
        report: { rows: ['Area', 'Section', 'Desc'], values: [{ column: 'Amount', op: 'sum' }], form: 'mixed', fieldForm: { Area: 'tabular', Section: 'compact' }, subtotals: { Area: 'bottom' }, groupRows: true } }
    R.saveQuery(WB, q)
    R.refresh(WB, 'Fold')
    const ws = wb.Worksheets.Item('Folds')
    const saved = R.getQuery(WB, 'Fold')
    assert.strictEqual(saved.lastOutput.folds, true)
    assert.strictEqual(ws.Range('C4').IndentLevel, 1)                 // "Brick" under "Walls", in the 2nd label column
    assert.strictEqual(ws.Range('C3').IndentLevel, 0)
    assert.strictEqual(ws.Outline.SummaryRow, 0)                       // the +/- is on the heading row above
    assert.ok(Object.keys(ws.outline).length > 0)
    assert.ok(Object.keys(ws.outline).some(r => ws.outline[r] === 2))  // folds inside folds
    saved.report.groupRows = false
    R.saveQuery(WB, saved, 'Fold')
    R.refresh(WB, 'Fold')
    assert.strictEqual(Object.keys(ws.outline).length, 0)
    assert.ok(!R.getQuery(WB, 'Fold').lastOutput.folds)
})

if (failed.length) { console.log(failed.length + ' FAILED'); process.exit(1) }
console.log(n + ' report tests passed')
