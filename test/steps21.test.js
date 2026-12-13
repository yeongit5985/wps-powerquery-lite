// Tests for the 2.1 steps: compare, running total / rank, check rules, clean names, multi sort, filter upgrades.
const assert = require('assert')
const E = require('../js/engine.js')
const SOFT = !!process.env.PQ_SOFT, failed = []
let n = 0
function t(name, fn) {
    if (!SOFT) { fn(); n++; console.log('  ok  ' + name); return }
    try { fn(); n++; console.log('  ok  ' + name) } catch (e) { failed.push(name); console.log('  FAIL ' + name + '\n       ' + String(e.message).split('\n').slice(0, 6).join(' | ')) }
}
const T = (columns, rows, formats) => ({ columns, rows, formats: formats || columns.map(() => null) })
const A = (tb, s, ctx) => E.applyStep(tb, s, ctx)
const col = (tb, name) => { const i = tb.columns.indexOf(name); assert.ok(i >= 0, 'no column ' + name + ' in ' + tb.columns.join('|')); return tb.rows.map(r => r[i]) }
const mk = (type, props) => Object.assign(E.newStep(type), props)

const oldT = T(['Item', 'Desc', 'Qty', 'Rate'], [['001', 'Wall', 10, 5], ['002', 'Slab', 4, 30], ['003', 'Door', 2, 100], ['004', 'Roof', 1, 1]], [null, null, '0.00', null])
const newT = T(['Item', 'Desc', 'Qty', 'Rate'], [['001', 'Wall', 12, 5], ['002', 'Slab', 4, 30], ['005', 'Lift', 1, 900], ['004', 'roof ', 1, '1.00']], [null, null, '0.00', null])
const ctx = { resolveSource: () => oldT }
const cmp = props => mk('compare', Object.assign({ source: { type: 'query', name: 'old' }, leftKeys: ['Item'], rightKeys: ['Item'] }, props))

t('compare: added / removed / changed / same, old-new-diff columns, removed rows stay in place', () => {
    const r = A(newT, cmp({ show: 'all' }), ctx)
    assert.deepStrictEqual(r.columns, ['Status', 'Changed columns', 'Item', 'Desc (old)', 'Desc (new)', 'Qty (old)', 'Qty (new)', 'Qty (diff)', 'Rate (old)', 'Rate (new)', 'Rate (diff)'])
    assert.deepStrictEqual(col(r, 'Status'), ['Changed', 'Same', 'Removed', 'Added', 'Changed'])
    assert.deepStrictEqual(col(r, 'Item'), ['001', '002', '003', '005', '004'])
    assert.deepStrictEqual(col(r, 'Qty (diff)'), [2, 0, -2, 1, 0])
    assert.strictEqual(r.formats[r.columns.indexOf('Qty (new)')], '0.00')
    assert.strictEqual(r.rows[4][1], 'Desc')          // "1.00" as text equals 1: only Desc differs
    const info = E.stepInfo(r)
    assert.deepStrictEqual([info.changed, info.added, info.removed, info.same], [2, 1, 1, 1])
})

t('compare: changes only, ignore case / spaces, text layout, this table as the old one', () => {
    const r = A(newT, cmp({ layout: 'text', ignoreCase: true, ignoreSpaces: true }), ctx)
    assert.deepStrictEqual(r.columns, ['Status', 'Changed columns', 'Item', 'Desc', 'Qty', 'Rate'])
    assert.deepStrictEqual(r.rows, [['Changed', 'Qty', '001', 'Wall', '10.00 → 12.00', 5], ['Removed', null, '003', 'Door', 2, 100], ['Added', null, '005', 'Lift', 1, 900]])
    const o = A(newT, cmp({ side: 'old', show: 'all' }), ctx) // now newT is the OLD one: 005 was removed, 003 added
    const st = {}
    o.rows.forEach(x => { st[x[2]] = x[0] })
    assert.deepStrictEqual([st['005'], st['003'], st['001']], ['Removed', 'Added', 'Changed'])
})

t('compare: key names may differ, tolerance, duplicate keys pair in order, 0 rows, missing column', () => {
    const a = T(['Code', 'Amt'], [['x', 100.004], ['x', 5], ['y', 1]])
    const b = T(['item code', 'Amt'], [['x', 100], ['y', 1], ['x', 7], ['x', 9]])
    const r = A(a, mk('compare', { source: { type: 'query', name: 'b' }, leftKeys: ['Code'], rightKeys: ['item code'], show: 'all' }), { resolveSource: () => b })
    assert.deepStrictEqual(col(r, 'Status').slice().sort(), ['Changed', 'Removed', 'Same', 'Same'])
    assert.strictEqual(E.stepInfo(r).dupKeys > 0, true)
    assert.strictEqual(A(T(['Item', 'Qty'], []), cmp({}), ctx).rows.length, 4) // everything was removed
    assert.throws(() => A(newT, cmp({ leftKeys: ['Nope'] }), ctx), /column "Nope" not found/)
    const s = cmp({ leftKeys: ['Nope'] })
    E.replaceColumnRefs(s, 'Nope', 'Item')
    assert.deepStrictEqual([s.leftKeys, s.rightKeys], [['Item'], ['Item']])
})

const sales = T(['Sec', 'Item', 'Amt'], [['A', 'a1', 10], ['A', 'a2', '30'], ['B', 'b1', 40], ['B', 'b2', null], ['B', 'b3', 20]], [null, null, '#,##0.00'])
const win = props => mk('window', Object.assign({ column: 'Amt' }, props))

t('running total, count, % of total, % of group, cumulative %', () => {
    assert.deepStrictEqual(col(A(sales, win({ op: 'runtotal', name: 'RT' })), 'RT'), [10, 40, 80, 80, 100])
    const g = A(sales, win({ op: 'runtotal', groupBy: ['Sec'], name: 'RT' }))
    assert.deepStrictEqual(col(g, 'RT'), [10, 40, 40, 40, 60])
    assert.strictEqual(g.formats[g.columns.indexOf('RT')], '#,##0.00')
    assert.deepStrictEqual(col(A(sales, win({ op: 'runcount', groupBy: ['Sec'], name: 'N' })), 'N'), [1, 2, 1, 2, 3])
    const p = A(sales, win({ op: 'pcttotal', name: 'P' }))
    assert.deepStrictEqual(col(p, 'P').map(v => v === null ? null : Math.round(v * 100)), [10, 30, 40, null, 20])
    assert.strictEqual(p.formats[p.columns.indexOf('P')], '0.0%')
    assert.deepStrictEqual(col(A(sales, win({ op: 'pctgroup', groupBy: ['Sec'], name: 'P' })), 'P').map(v => v === null ? null : Math.round(v * 100)), [25, 75, 67, null, 33])
    assert.deepStrictEqual(col(A(sales, win({ op: 'cumpct', name: 'C' })), 'C').map(v => Math.round(v * 100)), [10, 40, 80, 80, 100])
})

t('rank, difference, % change, previous / next, moving average; default name; name clash', () => {
    assert.deepStrictEqual(col(A(sales, win({ op: 'rankdesc', name: 'R' })), 'R'), [4, 2, 1, null, 3])
    assert.deepStrictEqual(col(A(sales, win({ op: 'rankasc', groupBy: ['Sec'], name: 'R' })), 'R'), [1, 2, 2, null, 1])
    const ties = T(['V'], [[5], [5], [3]])
    assert.deepStrictEqual(col(A(ties, mk('window', { op: 'rankdesc', column: 'V', name: 'R' })), 'R'), [1, 1, 3])
    assert.deepStrictEqual(col(A(sales, win({ op: 'diff', name: 'D' })), 'D'), [null, 20, 10, null, null])
    assert.deepStrictEqual(col(A(sales, win({ op: 'prev', groupBy: ['Sec'], name: 'Pv' })), 'Pv'), [null, 10, null, 40, null])
    assert.deepStrictEqual(col(A(sales, win({ op: 'next', name: 'Nx' })), 'Nx'), ['30', 40, null, 20, null])
    assert.deepStrictEqual(col(A(T(['V'], [[2], [4], [6], [8]]), mk('window', { op: 'movavg', column: 'V', n: 2, name: 'M' })), 'M'), [2, 3, 5, 7])
    const d = A(sales, win({ op: 'runtotal', name: '' }))
    assert.strictEqual(d.columns.length, 4)
    assert.ok(d.columns[3].length > 2)
    assert.throws(() => A(sales, win({ op: 'runtotal', name: 'Amt' })), /already exists/)
    assert.throws(() => A(sales, win({ op: 'runtotal', column: 'Nope' })), /not found/)
    assert.strictEqual(A(T(['Sec', 'Item', 'Amt'], []), win({ op: 'rankdesc', name: 'R' })).rows.length, 0)
})

const bq = T(['Item', 'Unit', 'Qty', 'Rate', 'Amount', 'A', 'B', 'Tot'], [
    ['001', 'm2', 10, 5, 50, 1, 2, 3],
    ['002', '', '4', 30, 125, 1, 1, 2],
    ['001', 'nr', 2, 100, 200, 5, 5, 11],
    ['004', 'xx', 'abc', 1, null, null, null, null]])

t('check rules: every kind, messages with numbers, only bad / good', () => {
    const s = mk('validate', { rules: [
        { kind: 'notblank', columns: ['Unit'] }, { kind: 'unique', columns: ['Item'] }, { kind: 'number', columns: ['Qty'] },
        { kind: 'range', column: 'Rate', min: 2, max: 50 }, { kind: 'oneof', column: 'Unit', values: ['M2', 'nr ', ''] },
        { kind: 'product', a: 'Qty', b: 'Rate', result: 'Amount', tolerance: 0.01 }, { kind: 'sum', columns: ['A', 'B'], result: 'Tot', tolerance: 0.01 }] })
    const r = A(bq, s)
    const iss = col(r, 'Issues')
    assert.ok(/repeated/i.test(iss[0]) && !/Unit/.test(iss[0]), iss[0])
    assert.ok(/Unit is blank/.test(iss[1]) && /Amount is 125/.test(iss[1]) && /120/.test(iss[1]) && /difference 5/.test(iss[1]), iss[1])
    assert.ok(/repeated/i.test(iss[2]) && /Rate/.test(iss[2]) && /Tot/.test(iss[2]), iss[2])
    assert.ok(/Qty/.test(iss[3]) && /number/.test(iss[3]) && /Unit/.test(iss[3]) && /Rate/.test(iss[3]), iss[3])
    assert.strictEqual(A(bq, Object.assign({}, s, { only: 'bad' })).rows.length, 4)
    const ok = mk('validate', { rules: [{ kind: 'product', a: 'Qty', b: 'Rate', result: 'Amount' }] })
    assert.deepStrictEqual(col(A(bq, ok), 'Issues').map(v => !!v), [false, true, false, false]) // blank or text rows are skipped
    assert.strictEqual(A(bq, Object.assign({}, ok, { only: 'good' })).rows.length, 3)
    assert.strictEqual(A(bq, Object.assign({}, ok, { only: 'bad' })).rows.length, 1)
    const info = E.stepInfo(A(bq, ok))
    assert.ok(info && info.bad === 1, JSON.stringify(info))
    assert.throws(() => A(bq, mk('validate', { rules: [{ kind: 'product', a: 'Qty', b: 'Nope', result: 'Amount' }] })), /not found/)
    const fx = mk('validate', { rules: [{ kind: 'product', a: 'Qty', b: 'Nope', result: 'Amount' }, { kind: 'notblank', columns: ['Nope'] }] })
    assert.strictEqual(E.replaceColumnRefs(fx, 'Nope', 'Rate'), 2)
    assert.strictEqual(A(T(['Item'], []), mk('validate', { rules: [{ kind: 'notblank', columns: ['Item'] }] })).rows.length, 0)
})

t('clean column names: line breaks, spaces, symbols, case, names stay unique', () => {
    const tb = T(['PODIUM\n(Qty)', '  Unit  Rate ', 'amt#$', 'Unit Rate'], [[1, 2, 3, 4]])
    assert.deepStrictEqual(A(tb, mk('cleannames', {})).columns, ['PODIUM (Qty)', 'Unit Rate', 'amt#$', 'Unit Rate_2'])
    assert.deepStrictEqual(A(tb, mk('cleannames', { symbols: true, case: 'upper' })).columns, ['PODIUM (QTY)', 'UNIT RATE', 'AMT', 'UNIT RATE_2'])
    assert.deepStrictEqual(A(tb, mk('cleannames', { case: 'proper' })).columns[0], 'Podium (Qty)')
})

t('sort: numbers before text, stable, blanks last both ways; many levels in one step', () => {
    const items = [2, '10a', 10, '1', 'A', null, 'b', 1.5, '007', true, '10', '2a', 3]
    const tb = T(['Item'], items.map(v => [v]))
    const az = col(A(tb, mk('sort', { column: 'Item' })), 'Item')
    assert.deepStrictEqual(az, ['1', 1.5, 2, 3, '007', 10, '10', '10a', '2a', 'A', 'b', true, null])
    const rev = col(A(T(['Item'], items.slice().reverse().map(v => [v])), mk('sort', { column: 'Item' })), 'Item')
    assert.deepStrictEqual(rev.map(String), ['1', '1.5', '2', '3', '007', '10', '10', '10a', '2a', 'A', 'b', 'true', 'null'])
    const za = col(A(tb, mk('sort', { column: 'Item', desc: true })), 'Item')
    assert.strictEqual(za[za.length - 1], null)
    assert.strictEqual(za[0], true)
    const m = T(['Sec', 'Qty'], [['B', 1], ['A', 2], ['B', 3], ['A', 1]])
    assert.deepStrictEqual(A(m, mk('sort', { column: 'Sec', more: [{ column: 'Qty', desc: true }] })).rows, [['A', 2], ['A', 1], ['B', 3], ['B', 1]])
    assert.deepStrictEqual(A(m, { type: 'sort', column: 'Sec', desc: false }).rows, [['A', 2], ['A', 1], ['B', 1], ['B', 3]]) // old step: stable
})

t('filter: is one of / is not one of, between, not begins / ends, And / Or, any column', () => {
    const tb = T(['Sec', 'Qty'], [['Tower', 5], ['podium ', 3], [null, 1], ['Facilities', 10], ['TOWER', '7']])
    const f = props => Object.assign({ type: 'filter', column: 'Sec' }, props)
    assert.deepStrictEqual(col(A(tb, f({ op: 'in', values: ['tower', ''] })), 'Qty'), [5, 1, '7'])
    assert.deepStrictEqual(col(A(tb, f({ op: 'notin', values: ['tower', ''] })), 'Qty'), [3, 10])
    assert.deepStrictEqual(col(A(tb, f({ column: 'Qty', op: 'in', values: [5, '7'] })), 'Qty'), [5, '7'])
    assert.deepStrictEqual(col(A(tb, f({ column: 'Qty', op: 'between', value: '3', value2: '7' })), 'Qty'), [5, 3, '7'])
    assert.deepStrictEqual(col(A(tb, f({ op: 'notbegins', value: 'to' })), 'Qty'), [3, 1, 10])
    assert.deepStrictEqual(col(A(tb, f({ op: 'notends', value: 'ER' })), 'Qty'), [3, 1, 10])
    assert.deepStrictEqual(col(A(tb, f({ column: 'Qty', op: 'gt', value: '4', more: [{ join: 'and', op: 'lt', value: '10' }] })), 'Qty'), [5, '7'])
    assert.deepStrictEqual(col(A(tb, f({ column: 'Qty', op: 'eq', value: '1', more: [{ join: 'or', op: 'eq', value: '10' }] })), 'Qty'), [1, 10])
    assert.deepStrictEqual(col(A(tb, f({ column: '*', op: 'contains', value: 'ow' })), 'Qty'), [5, '7'])
    assert.deepStrictEqual(col(A(tb, { type: 'filter', column: 'Sec', op: 'eq', value: 'tower' }), 'Qty'), [5, '7']) // old steps as before
})

t('filter and if / then on a date column: dates typed the way they are shown', () => {
    const tb = T(['D', 'V'], [[45656, 'a'], [45657, 'b'], [45658, 'c']], ['dd/mm/yyyy', null]) // 30, 31 Dec 2024, 1 Jan 2025
    const f = (op, value, value2) => col(A(tb, { type: 'filter', column: 'D', op: op, value: value, value2: value2 }), 'V')
    assert.deepStrictEqual(f('gt', '31/12/2024'), ['c'])
    assert.deepStrictEqual(f('lt', '1/1/2025'), ['a', 'b'])
    assert.deepStrictEqual(f('eq', '31-Dec-2024'), ['b'])
    assert.deepStrictEqual(f('ge', '2024-12-31'), ['b', 'c'])
    assert.deepStrictEqual(f('between', '31/12/2024', '01/01/2025'), ['b', 'c'])
    assert.deepStrictEqual(col(A(tb, { type: 'filter', column: 'D', op: 'in', values: ['31/12/2024', 45658] }), 'V'), ['b', 'c'])
    const c = A(tb, { type: 'conditional', name: 'X', rules: [{ column: 'D', op: 'ge', value: '31/12/2024', output: 'late' }], elseValue: 'early' })
    assert.deepStrictEqual(col(c, 'X'), ['early', 'late', 'late'])
})

t('every new step has a label, a summary, a default; steps are quick on 50,000 rows', () => {
    ;['compare', 'window', 'validate', 'cleannames'].forEach(k => {
        assert.ok(E.STEP_LABELS[k], k)
        assert.ok(E.stepSummary(E.newStep(k)).length > 2, k)
    })
    const rows = []
    for (let i = 0; i < 50000; i++) rows.push(['I' + i, 'S' + (i % 40), i % 97, (i % 13) + 1, (i % 97) * ((i % 13) + 1)])
    const big = T(['Item', 'Sec', 'Qty', 'Rate', 'Amount'], rows)
    const big2 = T(big.columns, rows.map((r, i) => (i % 500 === 0 ? [r[0], r[1], r[2] + 1, r[3], r[4]] : r)).filter((r, i) => i % 1000 !== 7))
    const time = (name, fn) => { const t0 = Date.now(); fn(); const ms = Date.now() - t0; assert.ok(ms < 1500, name + ' took ' + ms + ' ms'); return ms }
    const ms = [
        time('compare', () => A(big2, mk('compare', { source: { type: 'query', name: 'x' }, leftKeys: ['Item'], rightKeys: ['Item'] }), { resolveSource: () => big })),
        time('window', () => A(big, mk('window', { op: 'rankdesc', column: 'Amount', groupBy: ['Sec'], name: 'R' }))),
        time('validate', () => A(big, mk('validate', { rules: [{ kind: 'product', a: 'Qty', b: 'Rate', result: 'Amount' }, { kind: 'unique', columns: ['Item'] }] }))),
        time('sort', () => A(big, mk('sort', { column: 'Sec', more: [{ column: 'Amount', desc: true }] }))),
        time('filter in', () => A(big, { type: 'filter', column: 'Sec', op: 'in', values: ['S1', 'S2', 'S3'] }))]
    console.log('      50,000 rows: compare ' + ms[0] + ' ms, rank ' + ms[1] + ' ms, check rules ' + ms[2] + ' ms, sort ' + ms[3] + ' ms, filter ' + ms[4] + ' ms')
})

if (failed.length) { console.log(failed.length + ' FAILED'); process.exit(1) }
console.log(n + ' steps21 tests passed')
