// Browser checks for the Health check, Steps in words and Share query. Run: node test/ui.health.js
const U = require('./ui-lib.js')
const path = require('path')
const shots = path.join(U.ROOT, 'test', 'shots')
require('fs').mkdirSync(shots, { recursive: true })

const CLEAN = `
var rows = [['Item', 'Desc', 'Unit', 'Qty', 'Rate', 'Amount']];
for (var i = 1; i <= 60; i++) rows.push(['A' + i, 'Work item ' + i, ['M2', 'M3', 'No'][i % 3], 10 + (i * 7) % 90, 5 + i % 40, (10 + (i * 7) % 90) * (5 + i % 40)]);
put('Clean', rows);
`
;(async () => {
    const { browser, page, errors } = await U.launch({ width: 1280, height: 800 })
    const bad = m => { errors.push(m); console.log('  FAIL ' + m) }
    const chip = async () => { await page.waitForFunction(() => /Health \d+/.test((document.getElementById('btnHealth') || {}).textContent || ''), null, { timeout: 5000 }); return page.textContent('#btnHealth') }

    // --- a clean table: 100, green, no "things to look at"
    await U.openEditor(page, { setup: CLEAN, source: { type: 'range', sheet: 'Clean', address: '' } })
    let c = await chip()
    let cls = await page.getAttribute('#btnHealth', 'class')
    console.log('clean:', c, '|', cls)
    if (c !== 'Health 100' || !/\bok\b/.test(cls)) bad('clean table should be Health 100 (ok): ' + c + ' ' + cls)
    await page.click('#btnHealth')
    let head = await page.textContent('#healthCard .hc-ht b')
    if (head !== 'This table looks clean') bad('clean card title: ' + head)
    if (await page.$('#hcFixAll')) bad('clean table: no "Fix all safe" button expected')
    await page.keyboard.press('Escape')
    if (await page.$('#healthCard')) bad('Esc should close the health card')

    // --- the messy BQ: low score, findings, show rows, one fix, fix all safe, undo
    await U.openEditor(page, { rows: 300, seed: 3 })
    c = await chip()
    const score0 = +c.replace(/\D/g, '')
    console.log('messy:', c)
    if (!(score0 < 60)) bad('messy BQ should score under 60: ' + c)
    await page.click('#btnHealth')
    await page.waitForSelector('#healthCard .hc-item')
    const titles = await page.$$eval('#healthCard .hc-item b', els => els.map(e => e.textContent))
    titles.forEach(x => console.log('   -', x))
    if (!titles.some(x => /numbers are stored as text/.test(x)) || !titles.some(x => /total rows inside the data/.test(x))) bad('expected findings are missing')
    await page.screenshot({ path: path.join(shots, 'health-card.png') })
    // show rows
    await page.click('#healthCard .hc-item[data-id="totals"] button:has-text("Show rows")')
    const pf = await page.textContent('#pvFilter')
    console.log('show rows:', pf)
    if (!/Showing \d+ of \d+ rows/.test(pf)) bad('Show rows did not filter the preview: ' + pf)
    await page.click('#pvClear')
    // one fix
    await page.click('#btnHealth')
    await page.click('#healthCard .hc-item[data-id="blankrows"] .hc-fix')
    await U.settle(page)
    let st = await U.state(page)
    if (st.steps.length !== 1 || st.steps[0].type !== 'removeblank') bad('fix "Remove blank rows" should add 1 step: ' + JSON.stringify(st.steps.map(s => s.type)))
    await page.keyboard.press('Control+z')
    await U.settle(page)
    st = await U.state(page)
    if (st.steps.length !== 0) bad('Ctrl+Z should take the fix back')
    // fix all safe
    await page.click('#btnHealth').catch(() => {})
    if (!(await page.$('#healthCard'))) await page.click('#btnHealth')
    const label = await page.textContent('#hcFixAll')
    await page.click('#hcFixAll')
    await U.settle(page, 900)
    st = await U.state(page)
    c = await chip()
    const score1 = +c.replace(/\D/g, '')
    console.log(label, '->', st.steps.map(s => s.type).join(', '), '| now', c, st.error || '')
    if (st.steps.length < 5 || st.error) bad('Fix all safe should add several working steps')
    if (!(score1 > score0 + 30)) bad('score should go up a lot after Fix all safe: ' + score0 + ' -> ' + score1)
    const toast = await page.textContent('.toasts')
    if (!/Health \d+ → \d+/.test(toast) || !/Undo/.test(toast)) bad('toast after fix all: ' + toast)
    await page.screenshot({ path: path.join(shots, 'health-after.png') })
    // one undo takes all of it back
    await page.click('.toasts button:has-text("Undo")')
    await U.settle(page)
    st = await U.state(page)
    if (st.steps.length !== 0) bad('one Undo should take back all fixes, steps left: ' + st.steps.length)
    await page.keyboard.press('Control+y')
    await U.settle(page)

    // --- steps in words
    await page.click('#btnMore'); await page.click('#btnWords')
    const words = await page.inputValue('#insDlg textarea')
    console.log(words.split('\n').slice(0, 6).join('\n'))
    if (!/^Query "/.test(words) || !/Start: read sheet "BQ Details"/.test(words) || !/\n1\. /.test(words) || !/Result: /.test(words)) bad('steps in words text is wrong')
    await page.keyboard.press('Escape')
    if (await page.$('#insDlg')) bad('Esc should close the dialog')

    // --- share: copy text from this query, paste into a fresh editor
    const share = await page.evaluate(() => PQ.insight.shareText())
    const nSteps = (await U.state(page)).steps.length
    await U.openEditor(page, { rows: 300, seed: 3 })
    await page.click('#btnMore'); await page.click('#btnShare')
    await page.fill('#insPaste', 'rubbish')
    await page.click('#insUse')
    const emsg = await page.textContent('#insDlg .ld-msg')
    if (!/not a Power Query Lite query/.test(emsg)) bad('bad paste should give a clear message: ' + emsg)
    await page.fill('#insPaste', 'Hi, here is my query:\n' + share + '\nThanks')
    await page.click('#insUse')
    await U.settle(page, 900)
    st = await U.state(page)
    console.log('pasted steps:', st.steps.length, 'of', nSteps, st.error || '')
    if (st.steps.length !== nSteps || st.error) bad('pasted query should bring ' + nSteps + ' steps')

    // --- dark picture
    const dk = await U.launch({ width: 1280, height: 800 }, { dark: true })
    await U.openEditor(dk.page, { rows: 300, seed: 3 })
    await dk.page.waitForFunction(() => /Health \d+/.test((document.getElementById('btnHealth') || {}).textContent || ''))
    await dk.page.click('#btnHealth')
    await dk.page.waitForSelector('#healthCard .hc-item')
    await dk.page.screenshot({ path: path.join(shots, 'health-card-dark.png') })
    dk.errors.forEach(e => errors.push('dark: ' + e))
    await dk.browser.close()

    await browser.close()
    if (errors.length) { console.log('\nui health: ' + errors.length + ' problem(s)'); errors.forEach(e => console.log(' - ' + e)); process.exit(1) }
    console.log('\nui health: no errors')
})().catch(e => { console.error(e); process.exit(1) })
