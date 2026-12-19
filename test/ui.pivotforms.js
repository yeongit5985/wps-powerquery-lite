// Browser checks for v2.3.0: a layout for each row field in the Report builder (Compact / Outline / Tabular, any mix),
// Repeat, Blank line, +/- folds. Run: node test/ui.pivotforms.js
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
const QUERY = { name: 'Costs_Query', source: { type: 'range', sheet: 'Costs', address: '' }, steps: [], loadAs: 'report', loadToSheet: true, output: { sheet: 'Summary', cell: 'B2' },
    report: { rows: ['Area', 'Section', 'Description'], cols: [], values: [{ column: 'Qty', op: 'sum' }, { column: 'Amount', op: 'sum' }], form: 'compact', subtotals: { Area: 'bottom' } } }
const sheetText = page => page.$$eval('#ldReport .rp-sheet tr', trs => trs.map(tr => Array.prototype.map.call(tr.children, td => td.textContent).join(' | ')))
const item = n => '#ldReport .rp-zone[data-zone="rows"] .rp-item >> nth=' + n

;(async () => {
    const scale = process.env.PQ_SHOT_SCALE ? +process.env.PQ_SHOT_SCALE : 1
    const { browser, page, errors } = await U.launch({ width: 1280, height: 820 }, { scale: scale })
    const bad = m => { errors.push(m); console.log('  FAIL ' + m) }
    const draft = () => page.evaluate(() => JSON.parse(JSON.stringify(PQEditor.state.reportDraft)))

    await U.openEditor(page, { setup: SETUP, edit: { workbook: 'Test.xlsx', query: 'Costs_Query' }, queries: [QUERY] })
    await page.click('#btnLoad')
    await page.waitForSelector('#ldReport .rp-sheet')
    let rows = await sheetText(page)
    console.log('compact:'); rows.forEach(r => console.log('   ' + r))
    if (rows[0] !== 'Area / Section / Description | Qty | Amount') bad('compact header: ' + rows[0])
    // every row field but the last has the three buttons; Compact is on
    const segs = await page.$$eval('#ldReport .rp-form', els => els.map(e => e.querySelector('.seg.on').textContent).join(','))
    if (segs !== 'Compact,Compact') bad('layout buttons: ' + segs)
    const pad = await page.$eval('#ldReport .rp-sheet tr:nth-child(4) td', td => td.style.paddingLeft)
    if (pad !== '36px') bad('compact: items should be indented 2 steps: ' + pad + ' / ' + rows[3])

    // Area -> Tabular: Area gets its own column, Section + Description share the next one
    await page.click(item(0) + ' >> .rp-form .seg[data-form="tabular"]')
    let d = await draft()
    if (d.form !== 'mixed' || d.fieldForm.Area !== 'tabular' || d.fieldForm.Section !== 'compact') bad('after Tabular on Area: ' + JSON.stringify([d.form, d.fieldForm]))
    rows = await sheetText(page)
    console.log('Area tabular, Section compact:'); rows.forEach(r => console.log('   ' + r))
    if (rows[0] !== 'Area | Section / Description | Qty | Amount') bad('mixed header: ' + rows[0])
    if (!/^Podium \| Walls \|/.test(rows[1])) bad('Area on the first row of its group: ' + rows[1])
    if (!/^ \| Brick wall \| 100 \| 5,000\.00$/.test(rows[2])) bad('item row: ' + rows[2])
    // the layout list says Mixed
    const lay = await page.$eval('#ldReport .rp-opts select', s => s.value)
    if (lay !== 'mixed') bad('layout list: ' + lay)

    // Section -> Outline: Description gets a column of its own
    await page.click(item(1) + ' >> .rp-form .seg[data-form="outline"]')
    rows = await sheetText(page)
    console.log('tabular / outline:'); rows.forEach(r => console.log('   ' + r))
    if (rows[0] !== 'Area | Section | Description | Qty | Amount') bad('three label columns: ' + rows[0])
    if (!/^Podium \| Walls \|  \|/.test(rows[1]) || !/^ \|  \| Brick wall \|/.test(rows[2])) bad('outline rows: ' + rows.slice(1, 3).join(' / '))
    // Repeat on Area + a blank line after each Section
    await page.click(item(0) + ' >> label:has-text("Repeat") input')
    await page.click(item(1) + ' >> label:has-text("Blank line") input')
    rows = await sheetText(page)
    if (!/^Podium \|  \| Brick wall \|/.test(rows[2])) bad('Area repeats: ' + rows[2])
    d = await draft()
    if (d.repeat.Area !== true || d.blankAfter.Section !== true) bad('repeat / blank in the draft: ' + JSON.stringify([d.repeat, d.blankAfter]))
    const blanks = await page.$$eval('#ldReport .rp-sheet tr.k-blank', x => x.length)
    if (blanks < 3) bad('blank lines: ' + blanks)
    // tabular has no "subtotal on the heading"
    const subOpts = await page.$$eval('#ldReport .rp-zone[data-zone="rows"] .rp-item[data-field="Area"] .rp-l2 select', ss => Array.prototype.map.call(ss[0].options, o => o.value).join())
    if (subOpts !== 'none,bottom') bad('subtotal choices of a tabular field: ' + subOpts)
    await page.check('#ldReport .rp-opts label:has-text("+/- to fold groups") input')
    await page.$eval('#ldReport .rp-zone[data-zone="rows"]', z => { const b = z.closest('.rp-build'); b.scrollTop = z.offsetTop - b.offsetTop - 8 })
    await page.screenshot({ path: path.join(shots, 'v230-pivot-forms.png') })

    // the whole report back to one layout: Tabular
    await page.selectOption('#ldReport .rp-opts select >> nth=0', 'tabular')
    rows = await sheetText(page)
    if (!/^Podium \| Walls \| Brick wall \| 100 \| 5,000\.00$/.test(rows[1])) bad('all tabular: ' + rows[1])
    // and back to Mixed: the per-field choices come back from the buttons
    await page.selectOption('#ldReport .rp-opts select >> nth=0', 'mixed')
    await page.click(item(1) + ' >> .rp-form .seg[data-form="outline"]')

    // Load: the sheet has the report, the indents and the folds
    await page.click('#ldGo')
    await page.waitForFunction(() => window.__pqLoaded === true, null, { timeout: 5000 })
    const out = await page.evaluate(() => {
        const wb = Application.Workbooks.Item('Test.xlsx')
        const q = PQ.runner.getQuery('Test.xlsx', PQEditor.state.query.name)
        const ws = wb.Worksheets.Item('Summary')
        return { last: q.lastOutput, form: q.report.form, ff: q.report.fieldForm, cells: PQ.io.readValues(ws.Range(q.lastOutput.address)), folds: Object.keys(ws.outline).length, summary: ws.Outline.SummaryRow }
    })
    console.log('loaded:', JSON.stringify(out.last), 'folds on', out.folds, 'rows')
    out.cells.slice(0, 6).forEach(r => console.log('   ' + JSON.stringify(r)))
    if (out.form !== 'mixed' || !out.ff || out.ff.Section !== 'outline') bad('saved form: ' + JSON.stringify([out.form, out.ff]))
    if (!out.last.folds || !out.folds) bad('no +/- folds on the sheet')
    if (JSON.stringify(out.cells[0]) !== '["Area","Section","Description","Qty","Amount"]') bad('sheet header: ' + JSON.stringify(out.cells[0]))

    await browser.close()
    if (errors.length) { console.log('\nui pivot forms: ' + errors.length + ' problem(s)'); errors.forEach(e => console.log(' - ' + e)); process.exit(1) }
    console.log('\nui pivot forms: no errors')
})().catch(e => { console.error(e); process.exit(1) })
