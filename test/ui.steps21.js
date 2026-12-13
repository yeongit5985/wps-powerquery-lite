// Browser checks for the 2.1 steps: compare, running total / rank, check rules, clean names, filter list, sort levels.
// Run: node test/ui.steps21.js
const U = require('./ui-lib.js')
const path = require('path')
const shots = path.join(U.ROOT, 'test', 'shots')
require('fs').mkdirSync(shots, { recursive: true })

const SETUP = `
put('Rev1', [['Item No', 'Section', 'Description', 'Unit', 'Qty', 'Rate', 'Amount'],
  ['A1', 'Walls', 'Brick wall', 'M2', 100, 50, 5000], ['A2', 'Walls', 'Plaster', 'M2', 200, 12, 2400],
  ['B1', 'Floors', 'Screed', 'M2', 80, 20, 1600], ['B2', 'Floors', 'Tiles', 'M2', 80, 60, 4800], ['C1', 'Roof', 'Membrane', 'M2', 40, 35, 1400]]);
put('Rev2', [['item_no', 'Section', 'Description', 'Unit', 'Qty', 'Rate', 'Amount'],
  ['A1', 'Walls', 'Brick wall', 'M2', 120, 50, 6000], ['A2', 'Walls', 'Plaster', 'm2', 200, 12, 2400],
  ['B1', 'Floors', 'Screed', 'M2', 80, 22, 1760], ['C1', 'Roof', 'Membrane', 'M2', 40, 35, 1400], ['D1', 'Doors', 'Timber door', 'No', 6, 900, 5400]]);
put('Check', [['Item', 'Unit', 'Qty', 'Rate', 'Amount'], ['1', 'M2', 10, 5, 50], ['2', null, 4, 30, 125], ['2', 'M3', 3, 7, 21], ['4', 'kg', -2, 8, -16]]);
`

;(async () => {
    const { browser, page, errors } = await U.launch({ width: 1180, height: 760 })
    const bad = m => { errors.push(m); console.log('  FAIL ' + m) }
    const last = () => U.lastTable(page)
    const formWidth = () => page.evaluate(() => { const f = document.getElementById('form'); return { sw: f.scrollWidth, cw: f.clientWidth } })
    const fits = async what => { const w = await formWidth(); if (w.sw > w.cw + 1) bad(what + ': the form is wider than the panel (' + w.sw + ' > ' + w.cw + ')') }

    // --- Compare two tables: keys are guessed ("item_no" = "Item No"), counts are shown
    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Rev2', address: '' } })
    await U.addType(page, 'compare')
    await page.evaluate(() => { const s = PQEditor.state.query.steps[0]; s.source = { type: 'range', sheet: 'Rev1', address: '' }; s.leftKeys = ['']; s.rightKeys = ['']; PQEditor.state.guessKeys = s; PQEditor.renderForm(); })
    await U.settle(page)
    let st = await U.state(page)
    let s0 = st.steps[0]
    if (s0.leftKeys[0] !== 'item_no' || s0.rightKeys[0] !== 'Item No') bad('compare: keys not guessed: ' + JSON.stringify([s0.leftKeys, s0.rightKeys]))
    let t = await last()
    const status = t.rows.map(r => r[0] + ':' + r[2]).join(',')
    console.log('compare:', t.columns.join(' | '))
    console.log('        ', status, st.error || '')
    if (status !== 'Changed:A1,Changed:A2,Changed:B1,Removed:B2,Added:D1') bad('compare rows wrong: ' + status)
    const countline = await page.textContent('#form .countline')
    if (!/3 changed · 1 added · 1 removed · 1 same/.test(countline)) bad('compare count line: ' + countline)
    await fits('compare')
    await page.screenshot({ path: path.join(shots, 's21-compare.png') })
    // ignore case: A2 "m2" is the same already? no: without the tick it would be Changed. Check both.
    await page.evaluate(() => { const s = PQEditor.state.query.steps[0]; s.show = 'all'; PQEditor.changed(true) })
    await U.settle(page)
    t = await last()
    const a2 = t.rows.filter(r => r[2] === 'A2')[0]
    if (!a2 || a2[0] !== 'Changed') bad('compare: A2 (M2 / m2) should be Changed without "ignore case", got ' + (a2 && a2[0]))
    await page.click('#form label:has-text("Upper / lower case") input')
    await U.settle(page)
    t = await last()
    if (t.rows.filter(r => r[2] === 'A2')[0][0] !== 'Same') bad('compare: A2 should be Same with "ignore case"')
    // undo brings it back
    await page.keyboard.press('Control+z')
    await U.settle(page)
    st = await U.state(page)
    if (st.steps[0].ignoreCase) bad('compare: undo did not untick "ignore case"')
    console.log('compare: ok')

    // --- Running total / rank
    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Rev1', address: '' } })
    await U.addType(page, 'window')
    await page.selectOption('#form select >> nth=1', 'Amount')
    await U.settle(page)
    await page.click('#form .checklist .ci[data-col="Section"] input')
    await U.settle(page)
    t = await last()
    st = await U.state(page)
    const rt = t.rows.map(r => r[r.length - 1]).join(',')
    console.log('window:', t.columns[t.columns.length - 1], '=', rt, st.error || '')
    if (rt !== '5000,7400,1600,6400,1400') bad('running total per section wrong: ' + rt)
    await page.selectOption('#form select >> nth=0', 'rankdesc')
    await U.settle(page)
    t = await last()
    if (t.rows.map(r => r[r.length - 1]).join(',') !== '1,2,2,1,1') bad('rank per section wrong: ' + t.rows.map(r => r[r.length - 1]).join(','))
    await fits('window')
    await page.screenshot({ path: path.join(shots, 's21-window.png') })
    console.log('window: ok')

    // --- Check rules
    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Check', address: '' } })
    await U.addType(page, 'validate')
    await page.click('#form button:has-text("+ Add a rule")')
    await U.settle(page, 100)
    await page.click('#form .rule .chip:has-text("Unit")')
    await page.click('#form button:has-text("+ Add a rule")')
    await page.selectOption('#form .rule >> nth=1 >> select >> nth=0', 'product')
    await page.click('#form button:has-text("+ Add a rule")')
    await page.selectOption('#form .rule >> nth=2 >> select >> nth=0', 'unique')
    await page.click('#form .rule >> nth=2 >> .chip:has-text("Item")')
    await page.click('#form button:has-text("+ Add a rule")')
    await page.selectOption('#form .rule >> nth=3 >> select >> nth=0', 'range')
    await page.selectOption('#form .rule >> nth=3 >> select >> nth=1', 'Qty')
    await page.fill('#form .rule >> nth=3 >> input >> nth=0', '0')
    await U.settle(page)
    st = await U.state(page)
    t = await last()
    const issues = t.rows.map(r => r[r.length - 1])
    console.log('validate rules:', JSON.stringify(st.steps[0].rules))
    issues.forEach((x, i) => console.log('   row', i + 1, ':', x))
    const pr = st.steps[0].rules[1]
    if (pr.a !== 'Qty' || pr.b !== 'Rate' || pr.result !== 'Amount') bad('validate: Qty × Rate = Amount not guessed')
    if (issues[0] !== null && issues[0] !== '') bad('validate: row 1 should be fine: ' + issues[0])
    if (!/Unit/.test(issues[1]) || !/Amount/.test(issues[1]) || !/Item/.test(issues[1])) bad('validate: row 2 should name Unit, Amount and Item: ' + issues[1])
    if (!/Item/.test(issues[2])) bad('validate: row 3 should name Item (repeats): ' + issues[2])
    if (!/Qty/.test(issues[3])) bad('validate: row 4 should name Qty (below 0): ' + issues[3])
    const cl = await page.textContent('#form .countline')
    if (!/3 of 4 rows have a problem/.test(cl)) bad('validate count line: ' + cl)
    await fits('validate')
    await page.screenshot({ path: path.join(shots, 's21-validate.png') })
    console.log('validate: ok')

    // --- Clean column names on the messy BQ
    await U.openEditor(page, { rows: 40, seed: 2 })
    await U.addType(page, 'cleannames')
    await U.settle(page)
    t = await last()
    if (t.columns.indexOf('PODIUM (Qty)') < 0) bad('clean names: PODIUM (Qty) not found in ' + t.columns.join('|'))
    const nameRows = await page.$$eval('#form table.names tr', r => r.length)
    if (nameRows < 3) bad('clean names: the list of changes is short: ' + nameRows)
    await fits('cleannames')
    await page.screenshot({ path: path.join(shots, 's21-cleannames.png') })
    console.log('clean names: ok,', nameRows, 'names change')

    // --- Filter: "is one of" tick list; then And / Or
    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Rev1', address: '' } })
    await U.addType(page, 'filter')
    await page.selectOption('#form select >> nth=0', 'Section')
    await page.selectOption('#form select >> nth=1', 'in')
    await U.settle(page)
    t = await last()
    if (t.n !== 5) bad('filter "is one of": all values start ticked, so 5 rows; got ' + t.n)
    await page.click('#form .checklist .ci:has-text("Floors") input')
    await U.settle(page)
    t = await last()
    st = await U.state(page)
    console.log('filter in:', JSON.stringify(st.steps[0].values), '->', t.n, 'rows')
    if (t.n !== 3) bad('filter "is one of" without Floors: 3 rows expected, got ' + t.n)
    await page.selectOption('#form select >> nth=1', 'notin')
    await U.settle(page)
    t = await last(); st = await U.state(page)
    if (t.n !== 3 || JSON.stringify(st.steps[0].values) !== '["Floors"]') bad('filter: switch to "is not one of" must keep the result: ' + t.n + ' ' + JSON.stringify(st.steps[0].values))
    await page.click('#form button:has-text("+ Add a condition")')
    await U.settle(page, 100)
    await fits('filter')
    await page.screenshot({ path: path.join(shots, 's21-filter.png') })
    console.log('filter: ok')

    // --- column menu "Filter…" makes an "is one of" filter with every value ticked
    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Rev1', address: '' } })
    await page.click('.grid thead th:has-text("Unit")', { button: 'right' })
    await page.waitForSelector('.colmenu, #colMenu')
    await page.screenshot({ path: path.join(shots, 's21-colmenu.png') })
    await page.click('.colmenu button:has-text("Filter"), #colMenu button:has-text("Filter")')
    await U.settle(page)
    st = await U.state(page)
    t = await last()
    console.log('column menu filter:', JSON.stringify(st.steps[0]))
    if (!st.steps[0] || st.steps[0].type !== 'filter' || st.steps[0].op !== 'in' || t.n !== 5) bad('column menu "Filter…" should add an "is one of" filter that keeps all rows')

    // --- Sort: two levels in one step
    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Rev1', address: '' } })
    await U.addType(page, 'sort')
    await page.selectOption('#form table.levels select >> nth=0', 'Section')
    await page.click('#form button:has-text("+ Add level")')
    await page.selectOption('#form table.levels tr >> nth=1 >> select >> nth=0', 'Amount')
    await page.selectOption('#form table.levels tr >> nth=1 >> select >> nth=1', 'desc')
    await U.settle(page)
    t = await last()
    const order = t.rows.map(r => r[0]).join(',')
    console.log('sort levels:', order)
    if (order !== 'B2,B1,C1,A1,A2') bad('sort Section, then Amount largest first: ' + order)
    await fits('sort')

    // --- dark theme picture of the compare form
    const d = await U.launch({ width: 1180, height: 760 }, { dark: true })
    await U.openEditor(d.page, { setup: SETUP, source: { type: 'range', sheet: 'Rev2', address: '' } })
    await U.addType(d.page, 'compare')
    await U.settle(d.page)
    await d.page.screenshot({ path: path.join(shots, 's21-compare-dark.png') })
    d.errors.forEach(e => errors.push('dark: ' + e))
    await d.browser.close()

    await browser.close()
    if (errors.length) { console.log('\nui steps21: ' + errors.length + ' problem(s)'); errors.forEach(e => console.log(' - ' + e)); process.exit(1) }
    console.log('\nui steps21: no errors')
})().catch(e => { console.error(e); process.exit(1) })
