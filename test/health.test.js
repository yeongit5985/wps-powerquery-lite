// Tests for the health check (js/health.js): what it finds, what it must NOT find, and that the fixes work.
const assert = require('assert')
const E = require('../js/engine.js')
const H = require('../js/health.js')
const B = require('./make-bq.js')
const SOFT = !!process.env.PQ_SOFT, failed = []
let n = 0
function t(name, fn) {
    if (!SOFT) { fn(); n++; console.log('  ok  ' + name); return }
    try { fn(); n++; console.log('  ok  ' + name) } catch (e) { failed.push(name); console.log('  FAIL ' + name + '\n       ' + String(e.message).split('\n').slice(0, 8).join(' | ')) }
}
const T = (columns, rows, formats) => ({ columns, rows, formats: formats || columns.map(() => null) })
const ids = r => r.findings.filter(f => !f.good).map(f => String(f.id).split(':')[0])
const get = (r, id) => r.findings.filter(f => String(f.id).split(':')[0] === id)[0]
function toTable(grid) { // like the sheet reader: empty rows above the header are skipped
    let k = 0
    while (k < grid.length && grid[k].every(v => v === null || v === '')) k++
    return T(grid[k].map(String), grid.slice(k + 1))
}
const clean = T(['Item', 'Desc', 'Unit', 'Qty', 'Rate', 'Amount'], [])
for (let i = 1; i <= 200; i++) clean.rows.push(['A' + i, 'Work item ' + i, ['M2', 'M3', 'No'][i % 3], 10 + (i * 7) % 90, 5 + i % 40, (10 + (i * 7) % 90) * (5 + i % 40)])

t('a clean table scores 100 and has nothing to fix', () => {
    const r = H.checkTable(clean)
    assert.strictEqual(r.score, 100)
    assert.deepStrictEqual(ids(r).filter(x => x !== 'calc'), [])
    assert.strictEqual(H.fixAllSafe(clean).steps.length, 0)
    assert.strictEqual(H.checkTable(T(['A'], [])).score, 100) // no rows: nothing to say
})

t('the messy BQ: the main problems are found, with counts, rows and fixes', () => {
    const bq = toTable(B.makeBQ(300, 3, { messy: true }))
    const r = H.checkTable(bq)
    assert.ok(r.score < 50, 'score ' + r.score)
    ;['numtext', 'totals', 'errors', 'fill', 'datetext', 'spaces', 'blankrows', 'names', 'calc'].forEach(id => assert.ok(get(r, id), 'no finding ' + id))
    const nt = get(r, 'numtext')
    assert.ok(nt.safe && nt.fix.steps[0].type === 'changetype' && nt.count > 10 && nt.rows.length > 0 && nt.rows.length <= 20)
    assert.ok(/Rate/.test(nt.detail))
    assert.strictEqual(get(r, 'errors').safe, false) // replacing errors changes values: the user decides
    assert.ok(r.findings[0].level === 'problem') // problems first
})

t('fix all safe: the steps run, the score goes up, the fixed things are gone', () => {
    const bq = toTable(B.makeBQ(300, 3, { messy: true }))
    const before = H.checkTable(bq)
    const plan = H.fixAllSafe(bq)
    assert.ok(plan.steps.length >= 5)
    let tb = bq
    plan.steps.forEach(s => { tb = E.applyStep(tb, s, {}) }) // the same steps on the engine: must not throw
    const after = H.checkTable(tb)
    assert.ok(after.score >= before.score + 30, before.score + ' -> ' + after.score)
    ;['numtext', 'totals', 'fill', 'datetext', 'spaces', 'blankrows', 'names'].forEach(id => assert.ok(!get(after, id), id + ' is still there'))
    assert.ok(tb.columns.indexOf('PODIUM (Qty)') >= 0)
    assert.ok(tb.rows.length < bq.rows.length)
})

t('must NOT trigger: codes with leading zeros, phone numbers, notes, one-word totals in a name, real duplicates of a key only', () => {
    const codes = T(['Code', 'Phone', 'Name', 'Qty'], [])
    for (let i = 0; i < 60; i++) codes.rows.push(['00' + (100 + i), '0123456' + (100 + i), 'Total Energies station ' + i, i + 1])
    const r = H.checkTable(codes)
    assert.ok(!get(r, 'numtext'), 'codes / phone numbers are not numbers stored as text')
    assert.ok(!get(r, 'totals'), '"Total Energies station" is a name, not a total row')
    assert.strictEqual(r.score, 100)
    // a description column that is blank now and then is not a "fill down" case
    const notes = T(['Item', 'Remark', 'Qty'], [])
    for (let i = 0; i < 60; i++) notes.rows.push(['A' + i, i % 7 === 0 ? 'see drawing' : null, i + 1])
    assert.ok(!get(H.checkTable(notes), 'fill'))
    // numbers that are really numbers
    assert.ok(!get(H.checkTable(clean), 'numtext') && !get(H.checkTable(clean), 'mixed'))
})

t('single findings: header row inside the data, empty column, repeated rows, generic names', () => {
    const rows = []
    for (let i = 0; i < 40; i++) rows.push(['A' + i, 'Item ' + i, i + 1, null])
    rows.splice(20, 0, ['Code', 'Desc', 'Qty', 'Empty'])
    rows.push(['A1', 'Item 1', 2, null])
    const r = H.checkTable(T(['Code', 'Desc', 'Qty', 'Empty'], rows))
    assert.ok(get(r, 'headerrows') && get(r, 'headerrows').count === 1)
    assert.ok(get(r, 'duplicates'))
    const e = H.checkTable(T(['Code', 'Desc', 'Qty', 'Column4'], rows.filter(x => x[0] !== 'Code')))
    assert.ok(get(e, 'emptycols') && get(e, 'emptycols').safe)
    const g = H.checkTable(T(['Column1', 'Column2'], [['Name', 'Qty'], ['a', 1], ['b', 2], ['c', 3]]))
    assert.ok(get(g, 'headers'), 'first row looks like the headers')
    assert.strictEqual(get(g, 'headers').fix.steps[0].type, 'promote')
})

t('calculations are found: Amount = Qty × Rate with a few wrong rows', () => {
    const tb = T(clean.columns, clean.rows.map(r => r.slice()))
    tb.rows[10][5] += 7; tb.rows[50][5] -= 3
    const f = get(H.checkTable(tb), 'calc')
    assert.ok(f && !f.good && f.count === 2)
    assert.deepStrictEqual(f.rows, [10, 50])
    assert.strictEqual(f.fix.steps[0].type, 'validate')
    const out = E.applyStep(tb, f.fix.steps[0], {})
    assert.strictEqual(out.rows.filter(r => r[r.length - 1]).length, 2)
})

t('quick on 50,000 rows', () => {
    const big = toTable(B.makeBQ(50000, 5, { messy: true }))
    const t0 = Date.now()
    const r = H.checkTable(big)
    const ms = Date.now() - t0
    console.log('      50,000 rows checked in ' + ms + ' ms, ' + r.findings.length + ' findings')
    assert.ok(ms < 4000)
})

if (failed.length) { console.log(failed.length + ' FAILED'); process.exit(1) }
console.log(n + ' health tests passed')
