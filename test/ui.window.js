// Browser checks for the window size (small screen, size menu, drag corner). Run: node test/ui.window.js
const U = require('./ui-lib.js')
const path = require('path')
const shots = path.join(U.ROOT, 'test', 'shots')
require('fs').mkdirSync(shots, { recursive: true })

;(async () => {
    // a small window, as on a 1366 x 768 laptop
    const { browser, page, errors } = await U.launch({ width: 1000, height: 640 })
    const bad = m => { errors.push(m); console.log('  FAIL ' + m) }
    await page.addInitScript("Object.defineProperty(window, 'screen', { value: { availWidth: 1920, availHeight: 1080, width: 1920, height: 1080 } })") // the screen is bigger than the window
    await U.openEditor(page, {})
    await U.add(page, 'Remove duplicates')

    // 1. the Load window fits: its Load button is inside the window, also with the PivotTable settings open
    await page.click('#btnLoad')
    await page.click('#ldKinds .kind[data-kind="pivot"]')
    await page.waitForSelector('#ldPivot:not(.hidden) .ld-fields')
    const box = await page.locator('#ldGo').boundingBox()
    console.log('Load button at', Math.round(box.y + box.height), 'of 640')
    if (!(box.y + box.height <= 640 && box.x + box.width <= 1000)) bad('Load button is outside a 1000 x 640 window')
    const help = await page.textContent('#ldPivot')
    if (!/put on again by themselves/.test(help)) bad('PivotTable help text should say the layout is put on again by itself')
    await page.screenshot({ path: path.join(shots, 'window-small-load.png') })
    await page.keyboard.press('Escape')

    // 2. the size menu: the choice is marked and remembered; the editor keeps its work and asks for a new window
    await page.click('#btnMore')
    const labels = await page.$$eval('#winSizes button', bs => bs.map(b => b.textContent))
    if (labels.join(',') !== 'Small,Medium,Large,Fit screen') bad('size choices: ' + labels.join(','))
    await page.screenshot({ path: path.join(shots, 'window-size-menu.png') })
    await page.click('#winSizes button[data-size="fit"]')
    await page.waitForFunction(() => window.__closed === true, null, { timeout: 3000 })
    const st = await page.evaluate(() => {
        const ps = Application.PluginStorage
        return { choice: localStorage.getItem('pq_win'), reopen: JSON.parse(ps.getItem('pq_reopen') || 'null'), draft: JSON.parse(ps.getItem('pq_draft') || 'null'),
            on: Array.prototype.map.call(document.querySelectorAll('#winSizes button.on'), b => b.textContent).join(',') }
    })
    console.log('fit:', st.choice, '| reopen:', JSON.stringify(st.reopen && st.reopen.workbook), '| draft steps:', st.draft && st.draft.query.steps.length)
    if (st.choice !== '{"mode":"fit"}' || st.on !== 'Fit screen') bad('the choice "fit" was not kept: ' + st.choice + ' / ' + st.on)
    if (!st.reopen || st.reopen.workbook !== 'Test.xlsx') bad('no "open again" request')
    if (!st.draft || st.draft.query.steps.length !== 1 || !st.draft.dirty) bad('the unsaved step was not kept for the new window')

    // 3. the new window: the work is back (as after Minimise)
    await page.evaluate(() => { window.__keep = { draft: Application.PluginStorage.getItem('pq_draft') } })
    const draft = st.draft
    await U.openEditor(page, { draft: draft, edit: { workbook: 'Test.xlsx', query: '', resume: true } })
    const s2 = await U.state(page)
    if (s2.steps.length !== 1 || !s2.dirty) bad('after opening again: steps ' + s2.steps.length + ', dirty ' + s2.dirty)

    // 4. the choice that is already the size of the window: nothing happens
    await page.evaluate(() => { window.__closed = false; localStorage.setItem('pq_win', JSON.stringify({ mode: 'custom', w: window.innerWidth, h: window.innerHeight })) })
    await page.click('#btnMore')
    await page.evaluate(() => { PQ_WIN_SIZES.small = [window.innerWidth, window.innerHeight] })
    await page.click('#winSizes button[data-size="small"]')
    await page.waitForTimeout(300)
    if (await page.evaluate(() => window.__closed)) bad('same size: the window must stay open')

    // 5. drag the corner: a frame with the size shows; letting go keeps the size
    const g = await page.locator('#winGrip').boundingBox()
    await page.mouse.move(g.x + 9, g.y + 9)
    await page.mouse.down()
    await page.mouse.move(g.x - 91, g.y - 51, { steps: 4 })
    const ghost = await page.textContent('#winGhost')
    await page.screenshot({ path: path.join(shots, 'window-drag.png') })
    await page.mouse.up()
    await page.waitForFunction(() => window.__closed === true, null, { timeout: 3000 })
    const c2 = await page.evaluate(() => localStorage.getItem('pq_win'))
    console.log('drag:', ghost.trim(), '|', c2)
    if (!/^900 × 580/.test(ghost.trim())) bad('drag label: ' + ghost)
    if (c2 !== '{"mode":"custom","w":900,"h":580}') bad('drag size not kept: ' + c2)
    await page.evaluate(() => localStorage.removeItem('pq_win'))

    await browser.close()
    if (errors.length) { console.log('\nFAILED:\n' + errors.join('\n')); process.exit(1) }
    console.log('window UI checks passed')
})().catch(e => { console.error(e); process.exit(1) })
