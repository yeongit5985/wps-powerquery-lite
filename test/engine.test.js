// Engine tests (pure logic). Run: node test/engine.test.js
const assert = require('assert')
const E = require('../js/engine.js')
let n = 0
function t(name, fn) { fn(); n++; console.log('  ok  ' + name) }
const ctxOf = tables => ({ resolveSource: sp => tables[sp.name], evalFormula: () => { throw new Error('no eval in engine test') } })

const sales = { columns: ['ID', 'Prod', 'Qty'], rows: [[1, 'P1', 2], [2, 'P2', 1], [3, 'P1', 5], [4, 'P9', 1]], formats: [null, null, null] }
const prod = { columns: ['Prod', 'Name', 'Price'], rows: [['P1', 'Pen', 1.5], ['P2', 'Book', 12], ['P3', 'Bag', 30]], formats: [null, null, '0.00'] }
const ctx = ctxOf({ prod, sales })

t('headers: blanks and duplicates get names', () => {
    const tb = E.tableFrom2D([['A', null, 'A', null], [1, 2, 3, null], [null, null, null, null]])
    assert.deepStrictEqual(tb.columns, ['A', 'Column2', 'A_2'])
    assert.strictEqual(tb.rows.length, 1)
})

t('formula translation', () => {
    assert.strictEqual(E.translateFormula('=[Qty]*[Price]', ['ID', 'Qty', 'Price'], 1, 2), '=B2*C2')
    assert.strictEqual(E.translateFormula('[@qty]+1', ['ID', 'Qty'], 3, 10), '=D10+1')
    assert.strictEqual(E.translateFormula('=IF([Qty]>1,"[Qty] big","small")', ['Qty'], 1, 2), '=IF(A2>1,"[Qty] big","small")')
    assert.strictEqual(E.translateFormula("=SUM(Table1[[#This Row],[A]])+'My [x]'!A1", ['A'], 1, 2), "=SUM(Table1[[#This Row],[A]])+'My [x]'!A1")
    assert.strictEqual(E.translateFormula('=[Unit Price]', ['Unit Price'], 27, 2), '=AA2')
    assert.throws(() => E.translateFormula('=[Nope]', ['A'], 1, 2), /Unknown column \[Nope\]/)
})

t('append: union of columns + source column', () => {
    const other = { columns: ['Qty', 'ID', 'Rep'], rows: [[9, 5, 'Ann']], formats: [null, null, null] }
    const r = E.applyStep(sales, { type: 'append', sources: [{ type: 'query', name: 'other' }], sourceColumn: 'From' }, ctxOf({ other }))
    assert.deepStrictEqual(r.columns, ['ID', 'Prod', 'Qty', 'Rep', 'From'])
    assert.deepStrictEqual(r.rows[4], [5, null, 9, 'Ann', 'other'])
    assert.strictEqual(r.rows[0][4], 'Base')
})

const m = kind => E.applyStep(sales, { type: 'merge', source: { type: 'query', name: 'prod' }, kind, leftKeys: ['Prod'], rightKeys: ['Prod'], columns: null }, ctx)
t('merge: left / inner / full / right / anti', () => {
    assert.deepStrictEqual(m('left').columns, ['ID', 'Prod', 'Qty', 'Name', 'Price'])
    assert.deepStrictEqual(m('left').rows.map(r => r[3]), ['Pen', 'Book', 'Pen', null])
    assert.strictEqual(m('left').formats[4], '0.00')
    assert.strictEqual(m('inner').rows.length, 3)
    assert.strictEqual(m('full').rows.length, 5)
    assert.deepStrictEqual(m('full').rows[4], [null, 'P3', null, 'Bag', 30])
    assert.strictEqual(m('right').rows.length, 4)
    assert.deepStrictEqual(m('leftanti').rows, [[4, 'P9', 1]])
    assert.deepStrictEqual(m('rightanti').rows, [[null, 'P3', null, 'Bag', 30]])
})

t('merge: key 1 matches "1", ignore case, name clash prefix', () => {
    const a = { columns: ['K', 'Name'], rows: [[1, 'x'], ['ab', 'y']], formats: [null, null] }
    const b = { columns: ['K', 'Name'], rows: [['1', 'one'], ['AB', 'two']], formats: [null, null] }
    const r = E.applyStep(a, { type: 'merge', source: { type: 'query', name: 'b' }, kind: 'left', leftKeys: ['K'], rightKeys: ['K'], ignoreCase: true }, ctxOf({ b }))
    assert.deepStrictEqual(r.columns, ['K', 'Name', 'b.Name'])
    assert.deepStrictEqual(r.rows, [[1, 'x', 'one'], ['ab', 'y', 'two']])
})

t('filter, sort, dedupe, rename, select', () => {
    assert.strictEqual(E.applyStep(sales, { type: 'filter', column: 'Qty', op: 'gt', value: '1' }).rows.length, 2)
    assert.strictEqual(E.applyStep(sales, { type: 'filter', column: 'prod', op: 'contains', value: 'p1' }).rows.length, 2)
    assert.deepStrictEqual(E.applyStep(sales, { type: 'sort', column: 'Qty', desc: true }).rows.map(r => r[0]), [3, 1, 2, 4])
    assert.strictEqual(E.applyStep(sales, { type: 'dedupe', columns: ['Prod'] }).rows.length, 3)
    assert.deepStrictEqual(E.applyStep(sales, { type: 'rename', from: 'Qty', to: 'Quantity' }).columns, ['ID', 'Prod', 'Quantity'])
    assert.deepStrictEqual(E.applyStep(sales, { type: 'select', columns: ['Qty', 'ID'] }).rows[0], [2, 1])
    const dated = { columns: ['D'], rows: [[45292], [45300]], formats: ['yyyy-mm-dd'] }
    assert.strictEqual(E.applyStep(dated, { type: 'filter', column: 'D', op: 'ge', value: '2024-01-05' }).rows.length, 1)
})

const long = { columns: ['Store', 'Month', 'Sales'], rows: [['A', 'Jan', 10], ['A', 'Feb', 5], ['B', 'Jan', 7], ['A', 'Jan', 1], ['B', 'Mar', 'x']], formats: [null, null, '#,##0'] }
t('pivot: sum / count / first / group by', () => {
    const p = E.applyStep(long, { type: 'pivot', column: 'Month', values: 'Sales', agg: 'sum', groupBy: null })
    assert.deepStrictEqual(p.columns, ['Store', 'Jan', 'Feb', 'Mar'])
    assert.deepStrictEqual(p.rows, [['A', 11, 5, null], ['B', 7, null, null]])
    assert.strictEqual(p.formats[1], '#,##0')
    const c = E.applyStep(long, { type: 'pivot', column: 'Month', values: 'Sales', agg: 'count' })
    assert.deepStrictEqual(c.rows, [['A', 2, 1, 0], ['B', 1, 0, 1]])
    const f = E.applyStep(long, { type: 'pivot', column: 'Store', values: 'Sales', agg: 'first', groupBy: [] })
    assert.deepStrictEqual(f.rows, [[10, 7]])
    assert.throws(() => E.applyStep(long, { type: 'pivot', column: 'Month', values: 'Month', agg: 'sum' }), /must be different/)
})

t('unpivot: other / selected / skip blanks', () => {
    const wide = { columns: ['Region', 'Jan', 'Feb'], rows: [['East', 100, null], ['West', 90, 95]], formats: [null, '0', '0'] }
    const u = E.applyStep(wide, { type: 'unpivot', mode: 'other', columns: ['Region'], attrName: 'Month', valueName: 'Amount', skipBlank: true })
    assert.deepStrictEqual(u.columns, ['Region', 'Month', 'Amount'])
    assert.deepStrictEqual(u.rows, [['East', 'Jan', 100], ['West', 'Jan', 90], ['West', 'Feb', 95]])
    assert.strictEqual(u.formats[2], '0')
    const s = E.applyStep(wide, { type: 'unpivot', mode: 'selected', columns: ['Feb'], skipBlank: false })
    assert.deepStrictEqual(s.columns, ['Region', 'Jan', 'Attribute', 'Value'])
    assert.strictEqual(s.rows.length, 2)
    // pivot then unpivot gets back the same data
    const back = E.applyStep(E.applyStep(u, { type: 'pivot', column: 'Month', values: 'Amount', agg: 'sum' }),
        { type: 'unpivot', mode: 'other', columns: ['Region'], attrName: 'Month', valueName: 'Amount' })
    assert.deepStrictEqual(back.rows, u.rows)
})

t('runSteps: trailing custom columns stay live', () => {
    const steps = [{ type: 'sort', column: 'ID', desc: true }, { type: 'custom', name: 'Double', formula: '=[Qty]*2' }, { type: 'custom', name: 'Quad', formula: '=[Double]*2' }]
    const r = E.runSteps(sales, steps, ctx, { liveTail: true })
    assert.strictEqual(r.live.length, 2)
    assert.throws(() => E.runSteps(sales, [{ type: 'custom', name: 'X', formula: '=[Bad]' }], ctx, { liveTail: true }), /Unknown column/)
})

t('empty rows above the header are skipped', () => {
    const tb = E.tableFrom2D([[null, null], ['', null], ['Sq', 'Section'], [1, 'A) STAIR']])
    assert.deepStrictEqual(tb.columns, ['Sq', 'Section'])
    assert.deepStrictEqual(tb.rows, [[1, 'A) STAIR']])
})

t('promote / demote / remove top rows', () => {
    const raw = { columns: ['Column1', 'Column2', 'Column3'], rows: [['Title', null, null], ['Sq', 'Qty', 2024], [1, 5, 7]], formats: [null, null, null] }
    const skipped = E.applyStep(raw, { type: 'skiptop', count: 1 })
    const p = E.applyStep(skipped, { type: 'promote' })
    assert.deepStrictEqual(p.columns, ['Sq', 'Qty', '2024'])
    assert.deepStrictEqual(p.rows, [[1, 5, 7]])
    const d = E.applyStep(p, { type: 'demote' })
    assert.deepStrictEqual(d.columns, ['Column1', 'Column2', 'Column3'])
    assert.deepStrictEqual(d.rows[0], ['Sq', 'Qty', '2024'])
    // promote again gives back the same table
    assert.deepStrictEqual(E.applyStep(d, { type: 'promote' }).columns, p.columns)
    assert.throws(() => E.applyStep(raw, { type: 'skiptop', count: 'x' }), /how many rows/)
    assert.throws(() => E.applyStep({ columns: ['A'], rows: [], formats: [null] }, { type: 'promote' }), /no rows/)
})

t('sum across columns: formula, live at the end, values in the middle', () => {
    const wide = { columns: ['Item', 'PODIUM\n(Qty)', 'TOWER\n(Qty)', 'Rate'], rows: [['A.1', 369, 892, 7.4], ['A.2', null, 5, 1]], formats: [null, null, null, null] }
    const step = { type: 'rowcalc', name: 'Total Qty', op: 'sum', columns: ['PODIUM\n(Qty)', 'TOWER\n(Qty)'] }
    assert.strictEqual(E.asCustom(step).formula, '=SUM([PODIUM\n(Qty)],[TOWER\n(Qty)])')
    assert.strictEqual(E.translateFormula(E.asCustom(step).formula, wide.columns, 1, 2), '=SUM(B2,C2)')
    const r = E.runSteps(wide, [step], ctx, { liveTail: true })
    assert.strictEqual(r.live[0].formula, '=SUM([PODIUM\n(Qty)],[TOWER\n(Qty)])')
    // in the middle it is evaluated (here by a fake evaluator)
    const ctx2 = { evalFormula: (tb, f) => { assert.strictEqual(f, '=SUM([PODIUM\n(Qty)],[TOWER\n(Qty)])'); return [1261, 5] } }
    const m = E.runSteps(wide, [step, { type: 'sort', column: 'Total Qty' }], ctx2, { liveTail: true })
    assert.deepStrictEqual(m.table.rows.map(x => x[4]), [5, 1261])
    assert.throws(() => E.asCustom({ type: 'rowcalc', name: 'T', op: 'sum', columns: [] }), /tick at least one/)
})

t('pivot with a Total column', () => {
    const p = E.applyStep(long, { type: 'pivot', column: 'Month', values: 'Sales', agg: 'sum', addTotal: true, totalName: 'All months' })
    assert.deepStrictEqual(p.columns, ['Store', 'Jan', 'Feb', 'Mar', 'All months'])
    assert.deepStrictEqual(p.rows, [['A', 11, 5, null, 16], ['B', 7, null, null, 7]])
})

console.log(n + ' engine tests passed')
