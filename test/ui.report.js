// Browser checks for the Report (our own pivot) builder in the Load window. Run: node test/ui.report.js
const U = require('./ui-lib.js')
const path = require('path')
const shots = path.join(U.ROOT, 'test', 'shots')
require('fs').mkdirSync(shots, { recursive: true })

const SETUP = `
put('Costs', [['Section', 'Description', 'Unit', 'Area', 'Qty', 'Rate', 'Amount'],
  ['Walls', 'Brick wall', 'M2', 'Podium', 100, 50, 5000], ['Walls', 'Brick wall', 'M2', 'Tower', 20, 50, 1000], ['Walls', 'Plaster', 'M2', 'Podium', 200, 12, 2400],
  ['Floors', 'Screed', 'M2', 'Tower', 80, 20, 1600], ['Floors', 'Tiles', 'M2', 'Podium', 80, 60, 4800], ['Roof', 'Membrane', 'M2', 'Tower', 40, 35, 1400]]);
wb.Worksheets.Item('Costs').Range('G2:G7').NumberFormat = '#,##0.00';
`
const sheetText = page => page.$$eval('#ldReport .rp-sheet tr', trs => trs.map(tr => Array.prototype.map.call(tr.children, td => td.textContent).join(' | ')))

;(async () => {
    const { browser, page, errors } = await U.launch({ width: 1280, height: 800 })
    const bad = m => { errors.push(m); console.log('  FAIL ' + m) }

    await U.openEditor(page, { setup: SETUP, source: { type: 'range', sheet: 'Costs', address: '' } })
    await page.click('#btnLoad')
    const kinds = await page.$$eval('#ldKinds input', els => els.map(e => e.value).join(','))
    if (kinds !== 'table,pivot,report,range,none') bad('load kinds: ' + kinds)
    await page.click('#ldKinds label[data-kind="report"]')
    await page.waitForSelector('#ldReport .rp-sheet')
    // this table is a bill, so it starts as a BQ page; the checks below are for "My own report"
    if (!(await page.$('#rpKindBQ.on'))) bad('a bill should start as a BQ page')
    await page.click('#rpKindOwn')
    await page.waitForSelector('#ldReport .rp-zone[data-zone="rows"]')
    // a report is there at once (made for me)
    let rows = await sheetText(page)
    console.log('first report:'); rows.forEach(r => console.log('   ' + r))
    if (!/Grand total/.test(rows[rows.length - 1]) || !/16,200\.00/.test(rows[rows.length - 1])) bad('the start report has no grand total 16,200.00')
    if (rows[1] !== 'Walls |  |  |  | ' && !/^Walls/.test(rows[1])) bad('first group should be Walls: ' + rows[1])
    await page.screenshot({ path: path.join(shots, 'rep-start.png') })

    // Clear -> hints; Load is refused with a clear message, the window stays open
    await page.click('#rpClear')
    await page.click('#ldGo')
    let msg = await page.textContent('#ldMsg')
    if (!/add at least one field to Rows/.test(msg) || !(await page.isVisible('#loadDlg'))) bad('Load without fields should be refused in the window: ' + msg)

    // click fields: text goes to Rows, numbers to Values
    await page.click('#ldReport .rp-fields .chip:has-text("Section")')
    await page.click('#ldReport .rp-fields .chip:has-text("Amount")')
    let d = await page.evaluate(() => JSON.parse(JSON.stringify(PQEditor.state.reportDraft)))
    if (d.rows.join() !== 'Section' || d.values.length !== 1 || d.values[0].op !== 'sum') bad('click on fields: ' + JSON.stringify([d.rows, d.values]))
    // Area to Columns with the "+ Add a field" list
    await page.selectOption('#ldReport .rp-zone[data-zone="cols"] select.rp-add', 'Area')
    rows = await sheetText(page)
    console.log('Section x Area:'); rows.forEach(r => console.log('   ' + r))
    if (rows[0] !== 'Section | Podium | Tower | Total') bad('header with areas: ' + rows[0])
    if (rows[1] !== 'Walls | 7,400.00 | 1,000.00 | 8,400.00') bad('Walls row: ' + rows[1])
    // sort by the largest amount, add % of grand total
    await page.selectOption('#ldReport .rp-zone[data-zone="rows"] .rp-item select >> nth=0', 'desc:0')
    await page.selectOption('#ldReport .rp-zone[data-zone="values"] select.rp-add', 'Amount')
    await page.selectOption('#ldReport .rp-zone[data-zone="values"] .rp-item >> nth=1 >> select >> nth=1', 'pctGrand')
    rows = await sheetText(page)
    if (!/^Walls/.test(rows[2] || rows[1])) bad('largest first: ' + rows.join(' / '))
    // drag Description into Rows
    const rz = await page.locator('#ldReport .rp-zone[data-zone="rows"]').boundingBox()
    await page.dragAndDrop('#ldReport .rp-fields .chip:has-text("Description")', '#ldReport .rp-zone[data-zone="rows"]', { targetPosition: { x: 60, y: rz.height - 6 } }) // below Section
    d = await page.evaluate(() => JSON.parse(JSON.stringify(PQEditor.state.reportDraft)))
    if (d.rows.join() !== 'Section,Description') bad('drag to Rows: ' + d.rows.join())
    // look
    await page.selectOption('#ldReport .rp-orow select >> nth=3', { index: 1 })
    await page.screenshot({ path: path.join(shots, 'rep-build.png') })
    const info = await page.textContent('#rpInfo')
    console.log('info:', info)

    // Esc closes; open again: the draft of the query (none saved yet) starts fresh; set it up and Load
    await page.keyboard.press('Escape')
    if (await page.isVisible('#loadDlg')) bad('Esc did not close the Load window')
    await page.click('#btnLoad')
    await page.click('#ldKinds label[data-kind="report"]')
    await page.waitForSelector('#ldReport .rp-sheet')
    await page.click('#rpKindOwn')
    await page.waitForSelector('#ldReport .rp-zone[data-zone="rows"]')
    await page.fill('#outSheet', 'Summary')
    await page.fill('#outCell', 'B2')
    await page.click('#ldGo')
    await page.waitForFunction(() => window.__pqLoaded === true, null, { timeout: 5000 })
    const out = await page.evaluate(() => {
        const wb = Application.Workbooks.Item('Test.xlsx')
        const q = PQ.runner.getQuery('Test.xlsx', PQEditor.state.query.name)
        return { last: q.lastOutput, loadAs: q.loadAs, report: !!q.report, cells: PQ.io.readValues(wb.Worksheets.Item('Summary').Range(q.lastOutput.address)) }
    })
    console.log('loaded:', JSON.stringify(out.last))
    out.cells.forEach(r => console.log('   ' + JSON.stringify(r)))
    if (out.loadAs !== 'report' || !out.report || out.last.kind !== 'report' || !/^B2:/.test(out.last.address)) bad('report was not loaded: ' + JSON.stringify(out.last))
    const lastRow = out.cells[out.cells.length - 1]
    if (lastRow[0] !== 'Grand total' || lastRow[lastRow.length - 1] !== 16200) bad('grand total on the sheet: ' + JSON.stringify(lastRow))

    // open the saved query again: the Load window shows the saved report
    await U.openEditor(page, { setup: SETUP, edit: { workbook: 'Test.xlsx', query: 'Costs_Query' }, queries: [{ name: 'Costs_Query', source: { type: 'range', sheet: 'Costs', address: '' }, steps: [], loadAs: 'report', loadToSheet: true, output: { sheet: 'Summary', cell: 'A1' },
        report: { rows: ['Area', 'Section'], cols: [], values: [{ column: 'Qty', op: 'sum' }], layout: 'tabular', subtotals: { Area: 'bottom' } } }] })
    const label = await page.textContent('#btnLoadTo')
    if (!/Report → Summary!A1/.test(label)) bad('"Load to" label: ' + label)
    await page.click('#btnLoad')
    await page.waitForSelector('#ldReport .rp-sheet')
    rows = await sheetText(page)
    if (rows[0] !== 'Area | Section | Qty' || !/Total Podium/.test(rows.join('/'))) bad('saved report not shown: ' + rows.join(' / '))
    await page.keyboard.press('Escape')

    // dark theme + a bigger BQ
    const dk = await U.launch({ width: 1280, height: 800 }, { dark: true })
    await U.openEditor(dk.page, { rows: 400, seed: 4 })
    await dk.page.click('#btnLoad')
    await dk.page.click('#ldKinds label[data-kind="report"]')
    await dk.page.waitForSelector('#ldReport .rp-sheet, #ldReport .msg')
    await dk.page.screenshot({ path: path.join(shots, 'rep-bq-dark.png') })
    console.log('BQ info:', await dk.page.textContent('#rpInfo').catch(() => '(none)'))
    dk.errors.forEach(e => errors.push('dark: ' + e))
    await dk.browser.close()

    await browser.close()
    if (errors.length) { console.log('\nui report: ' + errors.length + ' problem(s)'); errors.forEach(e => console.log(' - ' + e)); process.exit(1) }
    console.log('\nui report: no errors')
})().catch(e => { console.error(e); process.exit(1) })
