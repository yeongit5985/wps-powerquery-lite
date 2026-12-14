// Browser checks for the BQ page (Report laid out like a printed bill) and for dragging fields. Run: node test/ui.bqpage.js
const U = require('./ui-lib.js')
const path = require('path')
const F = require('./bq-pdf.js')
const shots = path.join(U.ROOT, 'test', 'shots')
require('fs').mkdirSync(shots, { recursive: true })

const long = F.longTable()
const SETUP = 'put("Bill", ' + JSON.stringify([long.columns].concat(long.rows)) + ');'
const sheetText = page => page.$$eval('#ldReport .rp-sheet tr', trs => trs.map(tr => Array.prototype.map.call(tr.children, td => td.textContent.replace(/\s+/g, ' ')).join(' | ')))
const draft = page => page.evaluate(() => JSON.parse(JSON.stringify(PQEditor.state.reportDraft)))

;(async () => {
    const { browser, page, errors } = await U.launch({ width: 1366, height: 700 })
    const bad = m => { errors.push(m); console.log('  FAIL ' + m) }
    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Bill', address: '' } })
    await page.click('#btnLoad')
    await page.click('#ldKinds label[data-kind="report"]')
    await page.waitForSelector('#ldReport .rp-sheet.bq')

    // 1. one click: the page is there, like the PDF
    let rows = await sheetText(page)
    rows.slice(0, 16).forEach(r => console.log('   ' + r))
    if (rows[0] !== 'Item | Description | Unit | Quantity | Contract') bad('header row 1: ' + rows[0])
    if (rows[1] !== 'PODIUM | FACILITIES | TOWER | Total | Rate (RM) | Amount (RM)') bad('header row 2: ' + rows[1])
    if (!/^A \| STAIR FINISHES \|/.test(rows[3]) || !/^ \| \(Labour and Material\)/.test(rows[4])) bad('section title: ' + rows[3] + ' / ' + rows[4])
    if (rows[8] !== '1 | 3mm Plaster to soffits of landing slabs. | M2 | 369 | 38 | 892 | 1,299 | 7.40 | 9,612.60') bad('first item: ' + rows[8])
    if (!rows.some(r => /To Collection RM : .* 44,243\.80$/.test(r))) bad('To Collection of section A (44,243.80) is missing')
    if (!rows.some(r => /^B \| External Walls \(Labour Only\) .* 112,438\.00$/.test(r))) bad('Summary line of section B is missing')
    if (!rows.some(r => /^ \| TOTAL /.test(r))) bad('Summary TOTAL is missing')
    const d0 = await draft(page)
    if (d0.layout !== 'bq' || d0.bq.hideAreas.join() !== 'Unallocated') bad('start: ' + JSON.stringify([d0.layout, d0.bq.hideAreas]))
    const box = await page.locator('#ldGo').boundingBox()
    if (!(box.y + box.height <= 700)) bad('Load button is outside the window')
    await page.screenshot({ path: path.join(shots, 'bqpage-start.png') })
    await page.locator('#ldReport .rp-paper').screenshot({ path: path.join(shots, 'bqpage-paper.png') })

    // 2. settings: show the hidden area, long item numbers, title lines
    await page.click('#bqForm .rp-areas .chip:has-text("Unallocated")')
    rows = await sheetText(page)
    if (rows[1] !== 'PODIUM | FACILITIES | TOWER | Unallocated | Total | Rate (RM) | Amount (RM)') bad('area shown again: ' + rows[1])
    await page.click('#bqForm .rp-areas .chip:has-text("Unallocated")')
    await page.click('#bqForm label.opt:has-text("Short item numbers") input')
    rows = await sheetText(page)
    if (!/^A\.1 \|/.test(rows[8])) bad('long item number: ' + rows[8])
    await page.click('#bqForm label.opt:has-text("Short item numbers") input')
    await page.fill('#bqForm .rp-title', 'BRICKWORKS, DOOR FRAME, SKIM COATING AND RENDERING')
    await page.locator('#bqForm .rp-title').blur()
    rows = await sheetText(page)
    if (!/^BRICKWORKS/.test(rows[0])) bad('title line: ' + rows[0])
    // a column that is not chosen: a clear message, Load is refused in the window
    await page.selectOption('#bqForm [data-bq="desc"] select', '')
    await page.click('#ldGo')
    const msg = await page.textContent('#ldMsg')
    if (!/choose the column for "Description"/.test(msg)) bad('missing Description should be said: ' + msg)
    await page.selectOption('#bqForm [data-bq="desc"] select', 'Description')

    // 3. "My own report": drag a field into a box, drag items up and down, drag into another box
    await page.click('#rpKindOwn')
    await page.waitForSelector('#ldReport .rp-zone[data-zone="rows"] .rp-item')
    let d = await draft(page)
    console.log('own report rows:', d.rows.join(' > '), '| cols:', d.cols.join(), '| values:', d.values.map(v => v.column).join())
    const rows0 = d.rows.slice()
    const item = (zone, i) => page.locator('#ldReport .rp-zone[data-zone="' + zone + '"] .rp-item').nth(i)
    const dragTo = async (from, to, where) => {
        await from.scrollIntoViewIfNeeded()
        const a = await from.boundingBox(), b = await to.boundingBox()
        await page.mouse.move(a.x + 30, a.y + 10)
        await page.mouse.down()
        await page.mouse.move(a.x + 40, a.y + 20, { steps: 2 })
        if (where === 'shot') { // the box is below the fold: holding the field at the bottom edge scrolls the list
            const sc = await page.locator('#ldReport .rp-build').boundingBox()
            for (let i = 0; i < 40; i++) await page.mouse.move(sc.x + 60 + (i % 2), sc.y + sc.height - 8)
            const b2 = await to.boundingBox()
            await page.mouse.move(b2.x + 40, b2.y + 8, { steps: 3 })
        } else await page.mouse.move(b.x + 40, where === 'top' ? b.y + 4 : b.y + b.height - 4, { steps: 5 })
        if (where === 'shot') await page.screenshot({ path: path.join(shots, 'report-drag.png') })
        await page.mouse.up()
        await page.waitForTimeout(60)
    }
    // the 2nd row field above the 1st
    await dragTo(item('rows', 1).locator('.rp-l1'), item('rows', 0), 'top')
    d = await draft(page)
    if (d.rows[0] !== rows0[1] || d.rows[1] !== rows0[0]) bad('drag up: ' + d.rows.join(' > '))
    // and back down again
    await dragTo(item('rows', 0).locator('.rp-l1'), item('rows', 1), 'bottom')
    d = await draft(page)
    if (d.rows.join() !== rows0.join()) bad('drag down: ' + d.rows.join(' > '))
    // a field from the list into Columns
    await page.click('#rpClear')
    await dragTo(page.locator('#ldReport .rp-fields .chip:has-text("Section")'), page.locator('#ldReport .rp-zone[data-zone="rows"]'), 'bottom')
    await dragTo(page.locator('#ldReport .rp-fields .chip:has-text("Area")'), page.locator('#ldReport .rp-zone[data-zone="cols"]'), 'bottom')
    await dragTo(page.locator('#ldReport .rp-fields .chip:has-text("Contract Amount")'), page.locator('#ldReport .rp-zone[data-zone="values"]'), 'shot')
    d = await draft(page)
    if (d.rows.join() !== 'Section' || d.cols.join() !== 'Area' || d.values.map(v => v.column + ':' + v.op).join() !== 'Contract Amount:sum') bad('drag from the list: ' + JSON.stringify([d.rows, d.cols, d.values]))
    // an item from Columns into Rows, above Section
    await dragTo(item('cols', 0).locator('.rp-l1'), item('rows', 0), 'top')
    d = await draft(page)
    if (d.rows.join() !== 'Area,Section' || d.cols.length) bad('drag Columns -> Rows: ' + JSON.stringify([d.rows, d.cols]))
    // a click (no drag) still ticks a field
    await page.click('#ldReport .rp-fields .chip:has-text("Unit")')
    d = await draft(page)
    if (d.rows.indexOf('Unit') < 0) bad('click on a field should still add it')
    // back to the BQ page: the settings are still there
    await page.click('#rpKindBQ')
    await page.waitForSelector('#ldReport .rp-sheet.bq')
    d = await draft(page)
    if (d.layout !== 'bq' || !/BRICKWORKS/.test(d.bq.title)) bad('BQ page settings were lost: ' + JSON.stringify(d.bq))

    // 4. Load: the sheet gets the page with real formulas
    await page.click('#ldGo')
    await page.waitForFunction(() => window.__pqLoaded === true, null, { timeout: 5000 })
    const sheet = await page.evaluate(() => {
        const wb = Application.ActiveWorkbook, q = PQ.runner.listQueries('Test.xlsx')[0]
        const ws = wb.Worksheets.Item(q.lastOutput.sheet)
        const v = a => ws.Range(a).Value2, f = a => ws.Range(a).Formula
        return { addr: q.lastOutput.address, a1: v('A1'), head: [v('A3'), v('D3'), v('H3'), v('D4'), v('G4'), v('I4')], item: [v('A11'), v('B11'), v('C11'), v('D11'), v('F11'), v('H11')],
            f: [f('G11'), f('I11'), f('I17')], w: ws.widths[2], bold: ws.Range('B6').styleOf().bold }
    })
    console.log('sheet:', JSON.stringify(sheet))
    if (sheet.a1 !== 'BRICKWORKS, DOOR FRAME, SKIM COATING AND RENDERING') bad('sheet title: ' + sheet.a1)
    if (sheet.head.join('|') !== 'Item|Quantity|Contract|PODIUM|Total|Amount (RM)') bad('sheet header: ' + sheet.head.join('|'))
    if (sheet.item.join('|') !== '1|3mm Plaster to soffits of landing slabs.|M2|369|892|7.4') bad('sheet item: ' + sheet.item.join('|'))
    if (sheet.f.join(' ') !== '=SUM(D11:F11) =ROUND(G11*H11,2) =SUM(I9:I16)') bad('sheet formulas: ' + sheet.f.join(' '))
    if (sheet.w !== 46 || sheet.bold !== true) bad('sheet look: width ' + sheet.w + ', bold ' + sheet.bold)

    await browser.close()
    if (errors.length) { console.log('\nFAILED:\n' + errors.join('\n')); process.exit(1) }
    console.log('BQ page UI checks passed')
})().catch(e => { console.error(e); process.exit(1) })
