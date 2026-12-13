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
    // (tester bug 25: an empty table stays an empty table, it is not an error)
    assert.deepStrictEqual(E.applyStep({ columns: ['A'], rows: [], formats: [null] }, { type: 'promote' }), { columns: ['A'], rows: [], formats: [null] })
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

// ---------- transform steps (v1.3.0) ----------
const A = (tb, step) => E.applyStep(tb, Object.assign(E.newStep(step.type), step))

t('group by: sum, count rows, average, join, whole table', () => {
    const g = A(long, { type: 'groupby', groupBy: ['Store'], aggs: [{ op: 'sum', column: 'Sales' }, { op: 'rows' }, { op: 'avg', column: 'Sales', name: 'Avg' }, { op: 'join', column: 'Month' }] })
    assert.deepStrictEqual(g.columns, ['Store', 'Sum of Sales', 'Count', 'Avg', 'All of Month'])
    assert.deepStrictEqual(g.rows, [['A', 16, 3, 16 / 3, 'Jan, Feb, Jan'], ['B', 7, 2, 7, 'Jan, Mar']])
    assert.deepStrictEqual(g.formats, [null, '#,##0', null, '#,##0', null])
    const all = A(long, { type: 'groupby', groupBy: [], aggs: [{ op: 'sum', column: 'Sales' }, { op: 'countdistinct', column: 'Month' }] })
    assert.deepStrictEqual(all.rows, [[23, 3]])
    const two = A(long, { type: 'groupby', groupBy: ['Store', 'Month'], aggs: [{ op: 'max', column: 'Sales' }] })
    assert.deepStrictEqual(two.rows, [['A', 'Jan', 10], ['A', 'Feb', 5], ['B', 'Jan', 7], ['B', 'Mar', null]])
    assert.throws(() => A(long, { type: 'groupby', groupBy: ['Store'], aggs: [] }), /add at least one/)
    assert.throws(() => A(long, { type: 'groupby', groupBy: ['Store'], aggs: [{ op: 'sum', column: '' }] }), /pick a column/)
    assert.throws(() => A(long, { type: 'groupby', groupBy: ['Store'], aggs: [{ op: 'sum', column: 'Sales', name: 'Store' }] }), /two columns are named/)
})

t('group by: keep other columns (first value, own column order)', () => {
    const bq = { columns: ['Item', 'Description', 'Unit', 'Area', 'Qty'], formats: [null, null, null, null, '#,##0'], rows: [
        ['A.1', 'Door', 'nr', 'TOWER', 2], ['A.1', 'Door', 'nr', 'PODIUM', 3], ['A.2', null, 'm2', 'TOWER', 5], ['A.2', 'Wall', 'm2', 'TOWER', 1]] }
    const g = A(bq, { type: 'groupby', groupBy: ['Item'], aggs: [{ op: 'sum', column: 'Qty', name: 'Total Qty' }], keep: ['Unit', 'Description', 'Item', 'Gone'] })
    assert.deepStrictEqual(g.columns, ['Item', 'Description', 'Unit', 'Total Qty'])
    assert.deepStrictEqual(g.rows, [['A.1', 'Door', 'nr', 5], ['A.2', 'Wall', 'm2', 6]])
    assert.deepStrictEqual(g.formats, [null, null, null, '#,##0'])
    const g2 = A(bq, { type: 'groupby', groupBy: ['Area', 'Item'], aggs: [{ op: 'sum', column: 'Qty' }], keep: ['Description'] })
    assert.deepStrictEqual(g2.columns, ['Item', 'Description', 'Area', 'Sum of Qty'])
    assert.ok(/keep 1 other column/.test(E.stepSummary({ type: 'groupby', groupBy: ['Item'], aggs: [{ op: 'sum', column: 'Qty' }], keep: ['Unit'] })))
})

t('format cells: format codes, text / date conversion, sample text', () => {
    const tb = { columns: ['Amt', 'When', 'Code'], formats: [null, null, null], rows: [[1234.5, '31/12/2024', 7], ['1,200', 45657, 12], [-3, null, null]] }
    const f = st => A(tb, Object.assign({ type: 'numformat', columns: ['Amt'] }, st))
    assert.strictEqual(f({ category: 'number', decimals: 2 }).formats[0], '#,##0.00')
    assert.strictEqual(f({ category: 'number', decimals: 0, thousands: false, negative: 'red' }).formats[0], '0;[Red]0')
    assert.strictEqual(f({ category: 'number' }).rows[1][0], 1200)                    // number stored as text becomes a number
    assert.strictEqual(f({ category: 'currency', symbol: 'RM', decimals: 2 }).formats[0], '"RM" #,##0.00')
    assert.strictEqual(f({ category: 'currency', symbol: '$', decimals: 0, negative: 'paren' }).formats[0], '"$"#,##0_);("$"#,##0)')
    assert.strictEqual(f({ category: 'percent', decimals: 1 }).formats[0], '0.0%')
    assert.strictEqual(f({ category: 'scientific', decimals: 2 }).formats[0], '0.00E+00')
    assert.strictEqual(f({ category: 'special', digits: 6 }).formats[0], '000000')
    assert.strictEqual(f({ category: 'general' }).formats[0], 'General')
    assert.throws(() => f({ category: 'custom', custom: ' ' }), /custom format code/)
    const d = A(tb, { type: 'numformat', columns: ['When'], category: 'date', code: 'd-mmm-yy' })
    assert.strictEqual(d.rows[0][1], 45657)                                          // text date became a real date
    assert.strictEqual(d.formats[1], 'd-mmm-yy')
    const tx = A(tb, { type: 'numformat', columns: ['Code', 'Amt'], category: 'text' })
    assert.deepStrictEqual([tx.rows[0][2], tx.rows[0][0], tx.formats[2]], ['7', '1234.5', '@'])
    assert.throws(() => A(tb, { type: 'numformat', columns: ['Nope'], category: 'number' }), /Nope/)
    assert.ok(/Amt as Currency/.test(E.stepSummary({ type: 'numformat', columns: ['Amt'], category: 'currency', symbol: 'RM' })))
    const S = E.formatSample
    assert.strictEqual(S(1234.5, '#,##0.00'), '1,234.50')
    assert.strictEqual(S(-1234.5, '#,##0.00_);(#,##0.00)'), '(1,234.50)')
    assert.strictEqual(S(-5, '0;[Red]0'), '5 (red)')
    assert.strictEqual(S(1234.5, '"RM" #,##0.00'), 'RM 1,234.50')
    assert.strictEqual(S(-7, '"RM" #,##0.00'), '-RM 7.00')
    assert.strictEqual(S(0, E.numFormatCode({ category: 'accounting', symbol: 'RM' })), 'RM -')
    assert.strictEqual(S(0.256, '0.0%'), '25.6%')
    assert.strictEqual(S(123456, '0.00E+00'), '1.23E+05')
    assert.strictEqual(S(1.25, '# ?/?'), '1 1/4')
    assert.strictEqual(S(45657, 'd-mmm-yy'), '31-Dec-24')
    assert.strictEqual(S(45657, 'dddd, d mmmm yyyy'), 'Tuesday, 31 December 2024')
    assert.strictEqual(S(0.5625, 'h:mm AM/PM'), '1:30 PM')
    assert.strictEqual(S(0.5625, 'h:mm'), '13:30')
    assert.strictEqual(S(45657.5625, 'dd/mm/yyyy h:mm'), '31/12/2024 13:30')
    assert.strictEqual(S(123, '000000'), '000123')
    assert.strictEqual(S(1234.56, '#,##0.0 "kg"'), '1,234.6 kg')
    assert.strictEqual(S('abc', '#,##0'), 'abc')
})

const mess = {
    columns: ['Code', 'Name', 'Qty', 'Area'],
    rows: [['A-01-X', '  john   SMITH ', '1,200', 'Tower'], ['B-22', 'mary\njane', 5, null], [null, "o'neil", 'n/a', null], ['C-3-Y-Z', 'bob', 2.5, 'Podium']],
    formats: [null, null, null, null]
}

t('replace values: whole cell, part of text, blanks, ignore case', () => {
    const w = A(mess, { type: 'replace', columns: ['Area'], find: 'tower', replace: 'TOWER BLOCK', match: 'whole', ignoreCase: true })
    assert.deepStrictEqual(w.rows.map(r => r[3]), ['TOWER BLOCK', null, null, 'Podium'])
    assert.strictEqual(A(mess, { type: 'replace', columns: ['Area'], find: 'tower', replace: 'x' }).rows[0][3], 'Tower') // case matters by default
    const b = A(mess, { type: 'replace', columns: ['Area'], find: '', replace: 'Unallocated' })
    assert.deepStrictEqual(b.rows.map(r => r[3]), ['Tower', 'Unallocated', 'Unallocated', 'Podium'])
    const n = A(mess, { type: 'replace', columns: ['Qty'], find: 'n/a', replace: '0' })
    assert.strictEqual(n.rows[2][2], 0) // replacement that looks like a number becomes a number
    const p = A(mess, { type: 'replace', columns: ['Code'], find: '-', replace: '/', match: 'part' })
    assert.deepStrictEqual(p.rows.map(r => r[0]), ['A/01/X', 'B/22', null, 'C/3/Y/Z'])
    const num = A({ columns: ['V'], rows: [[1.5], [20]], formats: [null] }, { type: 'replace', columns: ['V'], find: '.5', replace: '.75', match: 'part' })
    assert.deepStrictEqual(num.rows, [[1.75], [20]])
    assert.throws(() => A(mess, { type: 'replace', columns: ['Code'], find: '', match: 'part' }), /text to find/)
    assert.throws(() => A(mess, { type: 'replace', columns: [], find: 'x' }), /tick at least one column/)
})

t('fill down / up', () => {
    const tb = { columns: ['Section', 'Item'], rows: [['A) STAIR', 1], [null, 2], ['', 3], ['B) LIFT', 4], [null, 5]], formats: [null, null] }
    assert.deepStrictEqual(A(tb, { type: 'fill', columns: ['Section'] }).rows.map(r => r[0]), ['A) STAIR', 'A) STAIR', 'A) STAIR', 'B) LIFT', 'B) LIFT'])
    assert.deepStrictEqual(A(tb, { type: 'fill', columns: ['Section'], direction: 'up' }).rows.map(r => r[0]), ['A) STAIR', 'B) LIFT', 'B) LIFT', 'B) LIFT', null])
    assert.deepStrictEqual(tb.rows[1], [null, 2]) // input table is not changed
})

t('split column: delimiter / first / last / characters / into rows', () => {
    const s = A(mess, { type: 'split', column: 'Code', delimiter: '-' })
    assert.deepStrictEqual(s.columns, ['Code.1', 'Code.2', 'Code.3', 'Code.4', 'Name', 'Qty', 'Area'])
    assert.deepStrictEqual(s.rows[0].slice(0, 4), ['A', '01', 'X', null]) // "01" keeps its zero
    assert.deepStrictEqual(s.rows[1].slice(0, 4), ['B', 22, null, null])   // "22" becomes a number
    assert.deepStrictEqual(s.rows[2].slice(0, 4), [null, null, null, null])
    const f = A(mess, { type: 'split', column: 'Code', delimiter: '-', at: 'last' })
    assert.deepStrictEqual(f.rows.map(r => [r[0], r[1]]), [['A-01', 'X'], ['B', 22], [null, null], ['C-3-Y', 'Z']])
    const c = A(mess, { type: 'split', column: 'Code', by: 'chars', chars: 2, at: 'first' })
    assert.deepStrictEqual(c.rows[0].slice(0, 2), ['A-', '01-X'])
    const e = A({ columns: ['X'], rows: [['ABCDE']], formats: [null] }, { type: 'split', column: 'X', by: 'chars', chars: 2 })
    assert.deepStrictEqual(e.rows, [['AB', 'CD', 'E']])
    const r = A({ columns: ['Id', 'Tags'], rows: [[1, 'a, b ,c'], [2, null]], formats: [null, null] }, { type: 'split', column: 'Tags', delimiter: ',', into: 'rows' })
    assert.deepStrictEqual(r.rows, [[1, 'a'], [1, 'b'], [1, 'c'], [2, null]])
    const nl = A({ columns: ['H'], rows: [['PODIUM\n(Qty)']], formats: [null] }, { type: 'split', column: 'H', delimiter: '\n' })
    assert.deepStrictEqual(nl.rows, [['PODIUM', '(Qty)']])
    assert.throws(() => A(mess, { type: 'split', column: 'Code', delimiter: '' }), /type the delimiter/)
})

t('merge columns: replace in place, keep originals, skip blanks, dates as text', () => {
    const m = A(mess, { type: 'combine', columns: ['Area', 'Code'], separator: ' / ', name: 'Key' })
    assert.deepStrictEqual(m.columns, ['Key', 'Name', 'Qty'])
    assert.deepStrictEqual(m.rows.map(r => r[0]), ['Tower / A-01-X', 'B-22', null, 'Podium / C-3-Y-Z'])
    const k = A(mess, { type: 'combine', columns: ['Code', 'Area'], separator: '-', skipBlank: false, keepOriginal: true, name: 'K' })
    assert.deepStrictEqual(k.columns, ['Code', 'Name', 'Qty', 'Area', 'K'])
    assert.strictEqual(k.rows[1][4], 'B-22-')
    const d = A({ columns: ['D', 'N'], rows: [[45292, 7]], formats: ['dd/mm/yyyy', null] }, { type: 'combine', columns: ['D', 'N'], separator: '#' })
    assert.deepStrictEqual(d.rows, [['2024-01-01#7']])
    assert.throws(() => A(mess, { type: 'combine', columns: ['Code'] }), /at least two/)
    assert.throws(() => A(mess, { type: 'combine', columns: ['Code', 'Area'], name: 'Name' }), /already exists/)
})

t('format text: trim, clean, case, prefix', () => {
    const col = (op, c, v) => A(mess, { type: 'text', columns: [c || 'Name'], op: op, value: v }).rows.map(r => r[findIdx(c || 'Name')])
    const findIdx = c => mess.columns.indexOf(c)
    assert.deepStrictEqual(col('trim'), ['john SMITH', 'mary\njane', "o'neil", 'bob'])
    assert.deepStrictEqual(col('clean'), ['john   SMITH', 'mary jane', "o'neil", 'bob'])
    assert.deepStrictEqual(col('upper'), ['  JOHN   SMITH ', 'MARY\nJANE', "O'NEIL", 'BOB'])
    assert.deepStrictEqual(col('proper'), ['  John   Smith ', 'Mary\nJane', "O'neil", 'Bob'])
    assert.deepStrictEqual(col('lower', 'Area'), ['tower', null, null, 'podium'])
    const p = A(mess, { type: 'text', columns: ['Qty'], op: 'prefix', value: 'Q' })
    assert.deepStrictEqual(p.rows.map(r => r[2]), ['Q1,200', 'Q5', 'Qn/a', 'Q2.5'])
    assert.deepStrictEqual(A(mess, { type: 'text', columns: ['Qty'], op: 'upper' }).rows[1][2], 5) // numbers stay numbers
})

t('change type: number, whole number, text, date', () => {
    const num = A(mess, { type: 'changetype', columns: ['Qty'], to: 'number' })
    assert.deepStrictEqual(num.rows.map(r => r[2]), [1200, 5, 'n/a', 2.5]) // bad value kept by default
    assert.deepStrictEqual(A(mess, { type: 'changetype', columns: ['Qty'], to: 'number', onError: 'blank' }).rows.map(r => r[2]), [1200, 5, null, 2.5])
    assert.deepStrictEqual(A(mess, { type: 'changetype', columns: ['Qty'], to: 'integer' }).rows.map(r => r[2]), [1200, 5, 'n/a', 3])
    assert.strictEqual(E.changeTypeFailures(mess, { columns: ['Qty'], to: 'number' }), 1)
    const tx = A({ columns: ['N', 'D'], rows: [[7, 45292], [0.1 + 0.2, null]], formats: [null, 'yyyy-mm-dd'] }, { type: 'changetype', columns: ['N', 'D'], to: 'text' })
    assert.deepStrictEqual(tx.rows, [['7', '2024-01-01'], ['0.3', null]])
    assert.deepStrictEqual(tx.formats, [null, null])
    const dates = { columns: ['D'], rows: [['2024-01-01'], ['01/02/2024'], ['1-Feb-24'], ['Feb 1, 2024'], ['31/02/2024'], [45292.75]], formats: [null] }
    const d = A(dates, { type: 'changetype', columns: ['D'], to: 'date', onError: 'blank' })
    assert.deepStrictEqual(d.rows.map(r => r[0]), [45292, 45323, 45323, 45323, null, 45292])
    assert.strictEqual(d.formats[0], 'dd/mm/yyyy')
    assert.strictEqual(A(dates, { type: 'changetype', columns: ['D'], to: 'date', dateOrder: 'mdy' }).rows[1][0], 45293)
    assert.strictEqual(E.parseNumberLoose('RM 1,234.50'), 1234.5)
    assert.strictEqual(E.parseNumberLoose('(150)'), -150)
    assert.strictEqual(E.parseNumberLoose('12.5%'), 0.125)
    assert.strictEqual(E.parseNumberLoose('Ab1'), null)
    assert.strictEqual(E.parseNumberLoose('1,23'), null)
})

t('extract text: first, last, range, before, after, between, length', () => {
    const x = (op, extra) => A(mess, Object.assign({ type: 'extract', column: 'Code', op: op, name: 'X' }, extra || {})).rows.map(r => r[4])
    assert.deepStrictEqual(x('first', { count: 1 }), ['A', 'B', null, 'C'])
    assert.deepStrictEqual(x('last', { count: 2 }), ['-X', 22, null, '-Z'])
    assert.deepStrictEqual(x('range', { start: 3, count: 2 }), ['01', 22, null, '3-'])
    assert.deepStrictEqual(x('before', { delimiter: '-' }), ['A', 'B', null, 'C'])
    assert.deepStrictEqual(x('before', { delimiter: '-', lastMatch: true }), ['A-01', 'B', null, 'C-3-Y'])
    assert.deepStrictEqual(x('after', { delimiter: '-' }), ['01-X', 22, null, '3-Y-Z'])
    assert.deepStrictEqual(x('between', { delimiter: '-', delimiter2: '-' }), ['01', null, null, 3])
    assert.deepStrictEqual(x('length'), [6, 4, 0, 7])
    const inPlace = A(mess, { type: 'extract', column: 'Code', op: 'first', count: 1, newColumn: false })
    assert.deepStrictEqual(inPlace.columns, mess.columns)
    assert.strictEqual(inPlace.rows[0][0], 'A')
    assert.throws(() => x('between', { delimiter: '-', delimiter2: '' }), /end delimiter/)
    assert.throws(() => A(mess, { type: 'extract', column: 'Code', op: 'first', count: 1, name: 'Name' }), /already exists/)
})

t('round / number math', () => {
    const nums = { columns: ['V', 'T'], rows: [[1.005, 'x'], [-2.5, 1], [1234.5678, null], ['7', 2]], formats: ['0.00', null] }
    const m = (op, value, cols) => A(nums, { type: 'math', columns: cols || ['V'], op: op, value: value }).rows.map(r => r[0])
    assert.deepStrictEqual(m('round', 2), [1.01, -2.5, 1234.57, 7])
    assert.deepStrictEqual(m('round', 0), [1, -3, 1235, 7])
    assert.deepStrictEqual(m('round', -2), [0, 0, 1200, 0])
    assert.deepStrictEqual(m('roundup', 1), [1.1, -2.5, 1234.6, 7])
    assert.deepStrictEqual(m('rounddown', 0), [1, -2, 1234, 7])
    assert.deepStrictEqual(m('multiply', '0.1'), [0.1005, -0.25, 123.45678, 0.7])
    assert.deepStrictEqual(m('abs'), [1.005, 2.5, 1234.5678, 7])
    assert.deepStrictEqual(A(nums, { type: 'math', columns: ['T'], op: 'add', value: 10 }).rows.map(r => r[1]), ['x', 11, null, 12])
    assert.throws(() => m('divide', 0), /divide by 0/)
    assert.throws(() => m('add', 'abc'), /type a number/)
})

t('remove columns, remove blank rows, keep rows', () => {
    assert.deepStrictEqual(A(mess, { type: 'removecols', columns: ['Name', 'Area'] }).columns, ['Code', 'Qty'])
    assert.throws(() => A(mess, { type: 'removecols', columns: mess.columns.slice() }), /every column/)
    const blanks = { columns: ['A', 'B'], rows: [[1, null], [null, '  '], [null, 2], ['', null]], formats: [null, null] }
    assert.deepStrictEqual(A(blanks, { type: 'removeblank' }).rows, [[1, null], [null, 2]])
    assert.deepStrictEqual(A(blanks, { type: 'removeblank', columns: ['A'] }).rows, [[1, null]])
    const ten = { columns: ['N'], rows: [[1], [2], [3], [4], [5]], formats: [null] }
    const k = (mode, count, start) => A(ten, { type: 'keeprows', mode: mode, count: count, start: start }).rows.map(r => r[0])
    assert.deepStrictEqual(k('top', 2), [1, 2])
    assert.deepStrictEqual(k('bottom', 2), [4, 5])
    assert.deepStrictEqual(k('bottom', 0), [])
    assert.deepStrictEqual(k('range', 2, 3), [3, 4])
    assert.deepStrictEqual(k('removebottom', 1), [1, 2, 3, 4])
    assert.throws(() => k('top', ''), /how many rows/)
})

t('transpose: with names and plain', () => {
    const wide = { columns: ['Region', 'Jan', 'Feb'], rows: [['East', 100, 120], ['West', 90, 95]], formats: [null, '0', '0'] }
    const tr = A(wide, { type: 'transpose' })
    assert.deepStrictEqual(tr.columns, ['Region', 'East', 'West'])
    assert.deepStrictEqual(tr.rows, [['Jan', 100, 90], ['Feb', 120, 95]])
    assert.deepStrictEqual(A(tr, { type: 'transpose' }).rows, wide.rows) // twice gives the table back
    const plain = A(wide, { type: 'transpose', useNames: false })
    assert.deepStrictEqual(plain.columns, ['Column1', 'Column2'])
    assert.deepStrictEqual(plain.rows, [['East', 'West'], [100, 90], [120, 95]])
})

t('index column', () => {
    const i = A(sales, { type: 'index' })
    assert.deepStrictEqual(i.columns, ['Index', 'ID', 'Prod', 'Qty'])
    assert.deepStrictEqual(i.rows.map(r => r[0]), [1, 2, 3, 4])
    const j = A(sales, { type: 'index', name: 'No', start: 10, step: 0.1, position: 'last' })
    assert.deepStrictEqual(j.rows.map(r => r[3]), [10, 10.1, 10.2, 10.3])
    assert.throws(() => A(sales, { type: 'index', name: 'Qty' }), /already exists/)
})

t('every step type has a label, a summary and a default', () => {
    Object.keys(E.STEP_LABELS).forEach(k => {
        const s = E.newStep(k)
        assert.strictEqual(s.type, k)
        assert.ok(typeof E.stepSummary(s) === 'string' && E.stepSummary(s).length > 2, k)
    })
})

// ---------- v2.0.0 ----------

t('2.0 append: smart matching of different column names + fixes by hand', () => {
    const base = { columns: ['Section', 'PODIUM\n(Qty)', 'Description', 'Rate'], rows: [['A', 1, 'Wall', 10]], formats: [null, '0.00', null, null] }
    const other = { columns: ['section ', 'PODIUM (Qty)', 'Desc', 'Unit Price', 'Remarks'], rows: [['B', 2, 'Slab', 20, 'x']], formats: [null, null, null, null, null] }
    const plan = E.matchColumns(base.columns, other.columns, 'smart')
    assert.deepStrictEqual(plan.map(p => p.to), ['Section', 'PODIUM\n(Qty)', 'Description', 'Rate', null])
    assert.deepStrictEqual(plan.map(p => p.how), ['same', 'similar', 'similar', 'similar', 'new'])
    const c = ctxOf({ other })
    let r = E.applyStep(base, { type: 'append', sources: [{ type: 'query', name: 'other' }], matchBy: 'smart' }, c)
    assert.deepStrictEqual(r.columns, ['Section', 'PODIUM\n(Qty)', 'Description', 'Rate', 'Remarks'])
    assert.deepStrictEqual(r.rows[1], ['B', 2, 'Slab', 20, 'x'])
    // old queries (no matchBy) keep matching by name only
    r = E.applyStep(base, { type: 'append', sources: [{ type: 'query', name: 'other' }] }, c)
    assert.strictEqual(r.columns.length, 8)
    // by position
    r = E.applyStep(base, { type: 'append', sources: [{ type: 'query', name: 'other' }], matchBy: 'position' }, c)
    assert.deepStrictEqual(r.rows[1], ['B', 2, 'Slab', 20, 'x'])
    assert.deepStrictEqual(r.columns, ['Section', 'PODIUM\n(Qty)', 'Description', 'Rate', 'Remarks'])
    // fixes by hand: skip Remarks, Unit Price as a new column
    r = E.applyStep(base, { type: 'append', sources: [{ type: 'query', name: 'other' }], matchBy: 'smart',
        maps: [[{ from: 'Remarks', skip: true }, { from: 'Unit Price', to: '' }]] }, c)
    assert.deepStrictEqual(r.columns, ['Section', 'PODIUM\n(Qty)', 'Description', 'Rate', 'Unit Price'])
    assert.deepStrictEqual(r.rows[1], ['B', 2, 'Slab', null, 20])
    assert.deepStrictEqual(E.suggestJoinKeys(['Order No', 'Qty'], ['Qty', 'order_no']), { left: 'Order No', right: 'order_no' })
})

t('2.0 remove / replace errors', () => {
    const tb = { columns: ['A', 'B'], rows: [[1, '#N/A'], ['#DIV/0!', 2], [3, 4]], formats: [null, null] }
    assert.deepStrictEqual(E.applyStep(tb, { type: 'errors', columns: [], mode: 'remove' }).rows, [[3, 4]])
    assert.deepStrictEqual(E.applyStep(tb, { type: 'errors', columns: ['B'], mode: 'remove' }).rows, [['#DIV/0!', 2], [3, 4]])
    assert.deepStrictEqual(E.applyStep(tb, { type: 'errors', columns: [], mode: 'replace', value: '0' }).rows, [[1, 0], [0, 2], [3, 4]])
    assert.strictEqual(E.errorText(-2146826246), '#N/A')
    assert.strictEqual(E.errorText(5), null)
})

t('2.0 if / then column', () => {
    const s = { type: 'conditional', name: 'Size', rules: [
        { column: 'Qty', op: 'ge', value: '5', output: 'Big' },
        { column: 'Prod', op: 'eq', value: 'P2', output: 'Prod', outputCol: true }], elseValue: '0' }
    const r = E.applyStep(sales, s)
    assert.deepStrictEqual(r.rows.map(x => x[3]), [0, 'P2', 'Big', 0])
    const r2 = E.applyStep(sales, { type: 'conditional', name: 'Q2', rules: [{ column: 'Qty', op: 'gt', value: 'ID', valueCol: true, output: 'yes' }], elseValue: 'no' })
    assert.deepStrictEqual(r2.rows.map(x => x[3]), ['yes', 'no', 'yes', 'no'])
    assert.throws(() => E.applyStep(sales, { type: 'conditional', name: 'Qty', rules: [{ column: 'Qty' }] }), /already exists/)
})

t('2.0 column profile', () => {
    const tb = { columns: ['A', 'B'], rows: [[1, 'x'], [5, null], ['#N/A', 'y'], [5, 'x']], formats: [null, null] }
    const p = E.profileTable(tb)
    assert.deepStrictEqual([p[0].blanks, p[0].errors, p[0].distinct, p[0].min, p[0].max, p[0].numeric], [0, 1, 2, 1, 5, true])
    assert.deepStrictEqual([p[1].blanks, p[1].distinct, p[1].min, p[1].max], [1, 2, 'x', 'y'])
})

t('2.0 CSV parsing', () => {
    assert.deepStrictEqual(E.parseCSV('﻿a,b,c\r\n1,"x, y",007\n2,"say ""hi""",\n'),
        [['a', 'b', 'c'], [1, 'x, y', '007'], [2, 'say "hi"', null]])
    assert.deepStrictEqual(E.parseCSV('a;b\n1,5;2\n'), [['a', 'b'], ['1,5', 2]])
    assert.deepStrictEqual(E.parseCSV('a\tb\n1\t2', 'TAB'), [['a', 'b'], [1, 2]])
    assert.deepStrictEqual(E.parseCSV('"line\nbreak",2'), [['line\nbreak', 2]])
})

t('2.0 error help: plain words + one-click column fix', () => {
    const step = { type: 'groupby', groupBy: ['Sectoin'], aggs: [{ name: 'Total', op: 'sum', column: 'Qty' }] }
    let e = null
    try { E.applyStep({ columns: ['Section', 'Qty'], rows: [], formats: [null, null] }, step) } catch (x) { e = x }
    const h = E.explainError(e, step)
    assert.ok(/renamed/.test(h.reason))
    assert.deepStrictEqual(h.fixes[0], { label: 'Use "Section"', kind: 'column', from: 'Sectoin', to: 'Section' })
    assert.strictEqual(E.replaceColumnRefs(step, 'Sectoin', 'Section'), 1)
    assert.deepStrictEqual(step.groupBy, ['Section'])
    const cs = { type: 'custom', name: 'Qty', formula: '=[qty]*2+[@Qty]' }
    assert.strictEqual(E.replaceColumnRefs(cs, 'Qty', 'Amount'), 1)
    assert.strictEqual(cs.formula, '=[Amount]*2+[@Amount]')
    assert.strictEqual(cs.name, 'Qty')
    const ren = { type: 'rename', from: 'Qty', to: 'Qty' }
    E.replaceColumnRefs(ren, 'Qty', 'Q')
    assert.deepStrictEqual(ren, { type: 'rename', from: 'Q', to: 'Qty' })
    assert.ok(E.explainError(new Error('Sheet "Data" not found'), null).fixes[0].kind === 'source')
    assert.ok(E.explainError(new Error('Rename: a column named "A" already exists'), { type: 'rename' }).fixes[0].value === 'A 2')
})

t('2.0 review fixes: no false matches, refs only, CSV spaces / blank lines', () => {
    assert.deepStrictEqual(E.matchColumns(['Item', 'Date', 'Qty'], ['Item', 'Rate', 'Qty'], 'smart').map(p => p.to), ['Item', null, 'Qty'])
    assert.deepStrictEqual(E.matchColumns(['Qty', 'Unit', 'Amount'], ['PODIUM (Qty)', 'Unit Rate', 'Total Amount'], 'smart').map(p => p.to), [null, null, null])
    assert.deepStrictEqual(E.matchColumns(['Section'], ['Sectoin'], 'smart').map(p => p.to), ['Section'])
    const nf = { type: 'numformat', columns: ['Date'], category: 'date' }
    E.replaceColumnRefs(nf, 'Date', 'Order Date')
    assert.deepStrictEqual(nf, { type: 'numformat', columns: ['Order Date'], category: 'date' })
    const g = { type: 'groupby', groupBy: [], aggs: [{ name: '', op: 'count', column: 'Count' }] }
    E.replaceColumnRefs(g, 'Count', 'Qty')
    assert.deepStrictEqual(g.aggs[0], { name: '', op: 'count', column: 'Qty' })
    const m = { type: 'merge', leftKeys: ['ID'], rightKeys: ['ID'], columns: ['ID', 'Price'] }
    E.replaceColumnRefs(m, 'ID', 'Item ID')
    assert.deepStrictEqual([m.leftKeys, m.rightKeys, m.columns], [['Item ID'], ['ID'], ['ID', 'Price']])
    E.replaceColumnRefs(m, 'ID', 'Code', 'right')
    assert.deepStrictEqual([m.rightKeys, m.columns], [['Code'], ['Code', 'Price']])
    assert.deepStrictEqual(E.parseCSV('a,b\n\n1, "x, y"\n\n'), [['a', 'b'], [1, 'x, y']])
})

console.log(n + ' engine tests passed')
