// Browser checks for the fixes of the v2.0.0 stress test. Run: node test/ui.fixes.js
const U = require('./ui-lib.js')
const path = require('path')
const shots = path.join(U.ROOT, 'test', 'shots')
require('fs').mkdirSync(shots, { recursive: true })

;(async () => {
    const { browser, page, errors } = await U.launch({ width: 1180, height: 760 })
    const bad = m => { errors.push(m); console.log('  FAIL ' + m) }
    const S = fn => page.evaluate(fn)

    // --- add-step search: no match adds nothing; the name beats the help text; other words work
    await U.openEditor(page, { rows: 300, seed: 3 })
    await page.click('#btnAdd'); await page.fill('#addMenu .msearch', 'zzzz'); await page.press('#addMenu .msearch', 'Enter')
    let st = await U.state(page)
    const none = await page.isVisible('#addMenu .mnone')
    if (st.steps.length !== 0 || !none) bad('search with no match: steps ' + st.steps.length + ', "No step found" shown ' + none)
    await page.keyboard.press('Escape')
    await U.add(page, 'Keep rows')
    st = await U.state(page)
    if (st.steps[0].type !== 'keeprows') bad('search "Keep rows" added ' + st.steps[0].type)
    await page.click('#steps li >> nth=0')
    await U.add(page, 'vlookup')
    st = await U.state(page)
    if (st.steps[0].type !== 'merge') bad('search "vlookup" added ' + st.steps[0].type)
    console.log('search: ok')

    // --- long table: first 150 + last 50 rows, with a "not shown" row
    await U.openEditor(page, { rows: 300, seed: 3 })
    const rn = await page.$$eval('.grid tbody td.rn', tds => tds.map(t => t.textContent))
    const gap = await page.textContent('.grid tr.gap td:nth-child(2)')
    const lastRn = rn[rn.length - 1]
    const total = await S(() => PQEditor.state.res.snapshots[0].rows.length)
    console.log('long preview:', rn.length, 'rows drawn of', total, '| last #', lastRn, '|', gap)
    if (rn.length !== 201 || +lastRn !== total || !/rows not shown/.test(gap)) bad('first + last rows preview wrong')
    // header names with a line break are shown on one line
    const heads = await page.$$eval('.grid thead tr:first-child th .hn', els => els.map(e => e.textContent))
    if (heads.indexOf('PODIUM (Qty)') < 0) bad('header with line break not flattened: ' + heads.join('|'))
    await page.screenshot({ path: path.join(shots, 'fix-long-preview.png') })

    // --- cached preview: a change in the last step does not run the earlier steps again; Reload reads the sheet again
    await U.addType(page, 'removeblank')
    await U.addType(page, 'fill'); await page.locator('#form .ci:has-text("Section") input').check(); await U.settle(page, 100)
    await U.addType(page, 'index'); await U.settle(page, 100)
    await page.fill('#form input[type=text] >> nth=0', 'RowNo'); await U.settle(page, 600)
    const reused = await S(() => PQEditor.state.res.reused)
    console.log('cache: steps reused after a change in the last step:', reused)
    if (reused !== 2) bad('preview cache did not reuse the earlier steps: ' + reused)
    const imp = await page.$$eval('#steps li .imp', els => els.map(e => e.textContent))
    console.log('step impact:', imp.join(' | '))
    if (imp.length < 3 || !/rows/.test(imp[0])) bad('step impact lines missing')
    await S(() => { Application.ActiveWorkbook.Worksheets.Item('BQ Details').Range('B4').Value2 = 'CHANGED SECTION' })
    await page.click('#btnReload'); await U.settle(page, 100)
    const sec = await S(() => PQEditor.state.res.snapshots[0].rows[1][1])
    if (sec !== 'CHANGED SECTION') bad('Reload did not read the sheet again: ' + sec)

    // --- changed cells are marked after Fill down
    await page.click('#steps li >> nth=2'); await U.settle(page, 50)
    const chg = await page.$$eval('.grid td.chg', tds => tds.length)
    console.log('changed cells marked after fill down:', chg)
    if (!chg) bad('no changed cells marked')

    // --- keyboard: a step can be picked with the keyboard; Esc closes the add menu from anywhere
    await page.focus('#steps li >> nth=1'); await page.keyboard.press('Enter')
    if ((await U.state(page)).sel !== 1) bad('Enter on a step did not select it')
    await page.keyboard.press('ArrowDown'); await page.keyboard.press(' ')
    if ((await U.state(page)).sel !== 2) bad('Arrow down + Space did not select the next step')
    await page.click('#btnAdd'); await page.focus('#btnAdd'); await page.keyboard.press('Escape')
    if (await page.isVisible('#addMenu')) bad('Esc did not close the add-step menu')

    // --- tick lists keep their place; a find box when there are many columns
    await U.addType(page, 'groupby')
    const list = page.locator('#form .checklist').nth(0)
    await page.fill('#form .cl-find >> nth=0', 'tower')
    const vis = await list.locator('.ci:not(.hidden)').count()
    await page.fill('#form .cl-find >> nth=0', '')
    await list.evaluate(el => { el.scrollTop = 150 })
    await list.locator('.ci:has-text("TOWER") input').check(); await U.settle(page, 100)
    const top = await page.locator('#form .checklist').nth(0).evaluate(el => el.scrollTop)
    console.log('tick list: find "tower" shows', vis, 'row(s); scrollTop after a tick:', top)
    if (vis !== 1 || top < 50) bad('tick list find / scroll position wrong')

    // --- Change type: "Show these rows" filters the preview without adding a step
    await U.openEditor(page, { rows: 300, seed: 3 })
    await U.addType(page, 'skiptop'); await U.addType(page, 'changetype')
    await page.locator('#form .ci:has-text("Rate") input').check(); await U.settle(page, 150)
    if (await page.isVisible('#ctShow')) {
        const before = (await U.state(page)).steps.length
        await page.click('#ctShow')
        const line = await page.textContent('#pvFilter')
        const marks = await page.$$eval('.grid td.mark', t => t.length)
        console.log('show these rows:', line, '| marked cells', marks)
        if (!/Showing/.test(line) || !marks || (await U.state(page)).steps.length !== before) bad('"Show these rows" wrong')
        await page.screenshot({ path: path.join(shots, 'fix-show-rows.png') })
        await page.click('#pvClear')
        if (await page.isVisible('#pvFilter')) bad('Clear did not remove the row filter')
    } else console.log('show these rows: no bad cells in this data (skipped)')

    // --- source picker: another sheet clears the old range address
    await U.openEditor(page, { source: { type: 'range', sheet: 'Small', address: 'A1:D2' } })
    await page.locator('#form .srcpick select').nth(1).selectOption('Rates'); await U.settle(page, 100)
    st = await U.state(page)
    if (st.source.address) bad('range address kept after picking another sheet: ' + st.source.address)

    // --- narrow window: nothing overlaps badly (screenshot for the eye), no page errors
    await page.setViewportSize({ width: 900, height: 600 })
    await U.openEditor(page, { rows: 60, seed: 3 })
    await page.screenshot({ path: path.join(shots, 'fix-900.png') })

    await browser.close()
    if (errors.length) { console.log('PAGE ERRORS:\n' + errors.join('\n')); process.exit(1) }
    console.log('ui fixes: no errors')
})().catch(e => { console.error(e); process.exit(1) })
