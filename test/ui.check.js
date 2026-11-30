// Browser check of the editor + panel pages with the fake WPS. Run: node test/ui.check.js [shotDir]
const { chromium } = require('playwright')
const path = require('path')
const fs = require('fs')
const root = path.resolve(__dirname, '..')
const shots = process.argv[2] || path.join(root, 'test', 'shots')
fs.mkdirSync(shots, { recursive: true })
const mock = fs.readFileSync(path.join(__dirname, 'mock-wps.js'), 'utf8')
const init = mock + `
;(function(){
  const app = PQMock.createApp(); const wb = PQMock.demoBook(app);
  window.Application = app;
  app.Selection = wb.Worksheets.Item('Sales').Range('A1:E6');
  app.PluginStorage.setItem('pq_edit', sessionStorage.getItem('pq_edit_override') || JSON.stringify({ workbook: 'Demo.xlsx', query: '', source: { type: 'range', sheet: 'Sales', address: 'A1:E6' } }));
  window.close = function(){ window.__closed = true };
})();`

;(async () => {
    const browser = await chromium.launch()
    const page = await browser.newPage({ viewport: { width: 1180, height: 760 } })
    const errors = []
    page.on('pageerror', e => errors.push(e.message))
    page.on('dialog', d => d.accept())
    await page.addInitScript(init)
    await page.goto('file://' + path.join(root, 'ui', 'editor.html'))
    await page.waitForSelector('#steps li')
    const add = async label => { await page.click('#btnAdd'); await page.click(`#addMenu button:has-text("${label}")`); await page.waitForTimeout(50) }

    // 1. merge with Products
    await add('Merge (join)')
    let sels = page.locator('#form .srcpick select')
    await sels.nth(0).selectOption('table')
    await page.locator('#form .srcpick select').nth(1).selectOption('tblProducts')
    await page.locator('#form .keys select').nth(0).selectOption('ProductID')   // right key auto-fills
    await page.waitForTimeout(100)
    // 2. custom column
    await add('Custom column')
    await page.fill('#form input[type=text] >> nth=0', 'Total')
    await page.fill('#fFormula', '=')
    await page.click('#form .chip:has-text("Qty")')
    await page.type('#fFormula', '*')
    await page.click('#form .chip:has-text("Price")')
    await page.waitForTimeout(600)
    const example = await page.textContent('#form .example')
    await page.screenshot({ path: path.join(shots, 'editor-custom.png') })
    // 3. save & load
    await page.fill('#qName', 'SalesReport')
    await page.click('#btnLoad')
    await page.waitForFunction(() => window.__pqLoaded === true, null, { timeout: 5000 })
    const out = await page.evaluate(() => {
        const ws = Application.ActiveWorkbook.Worksheets.Item('SalesReport')
        return { head: ws.Range('A1:I1').Value2, f: ws.Range('I2').Formula, v: ws.Range('I4').Value2, status: document.getElementById('status').textContent }
    })
    console.log('custom example:', example)
    console.log('output:', JSON.stringify(out))

    // 4. pivot + unpivot in a second query, shown on screen
    await page.evaluate(() => sessionStorage.setItem('pq_edit_override', JSON.stringify({ workbook: 'Demo.xlsx', query: '', source: { type: 'name', name: 'rngBudget' } })))
    await page.reload()
    await page.waitForSelector('#steps li')
    await add('Unpivot columns')
    await page.locator('#form .checklist input[type=checkbox]').nth(0).check()
    await page.waitForTimeout(100)
    const unpivotInfo = await page.textContent('#pvInfo')
    await page.screenshot({ path: path.join(shots, 'editor-unpivot.png') })
    await add('Pivot column')
    await page.locator('#form select').nth(0).selectOption('Attribute')
    await page.locator('#form select').nth(1).selectOption('Value')
    await page.waitForTimeout(100)
    const pivotHead = await page.$$eval('.grid thead th', ths => ths.map(t => t.textContent))
    await page.screenshot({ path: path.join(shots, 'editor-pivot.png') })
    console.log('unpivot:', unpivotInfo, '| pivot head:', pivotHead.join(','))

    // 4b. the add-step menu with all steps
    await page.click('#steps li >> nth=0')
    await page.click('#btnAdd')
    await page.screenshot({ path: path.join(shots, 'editor-menu.png') })
    await page.click('#addMenu button:has-text("Use headers as first row")')
    await page.waitForTimeout(100)
    console.log('demote head:', (await page.$$eval('.grid thead th', ths => ths.map(t => t.textContent))).join(','))
    await add('Use first row as headers')
    console.log('promote head:', (await page.$$eval('.grid thead th', ths => ths.map(t => t.textContent))).join(','))

    // 5. append form renders
    await add('Append tables')
    await page.screenshot({ path: path.join(shots, 'editor-append.png') })

    // 5b. every new transform step: the form opens without page errors
    await page.evaluate(() => sessionStorage.setItem('pq_edit_override', JSON.stringify({ workbook: 'Demo.xlsx', query: '', source: { type: 'range', sheet: 'Sales', address: '' } })))
    await page.reload()
    await page.waitForSelector('#steps li')
    const newTypes = ['groupby', 'replace', 'fill', 'split', 'combine', 'text', 'changetype', 'extract', 'math', 'removecols', 'removeblank', 'keeprows', 'transpose', 'index']
    const formTitles = []
    for (const ty of newTypes) {
        await page.click('#steps li >> nth=0')
        await page.click('#btnAdd')
        await page.click(`#addMenu button[data-type="${ty}"]`)
        await page.waitForTimeout(30)
        formTitles.push(await page.textContent('#form h2'))
        await page.click('#steps li.sel .tools button.danger')
        await page.waitForTimeout(30)
    }
    console.log('new step forms:', formTitles.join(' | '))

    // 5c. group by Region, Sum of Qty + Count rows
    await page.click('#btnAdd'); await page.click('#addMenu button[data-type="groupby"]'); await page.waitForTimeout(50)
    await page.locator('#form .checklist .ci:has-text("Region") input').check()
    await page.waitForTimeout(50)
    await page.locator('#form table.keys select').nth(1).selectOption('Qty')
    await page.click('#form button:has-text("+ Add another summary")')
    await page.locator('#form table.keys select').nth(2).selectOption('rows')
    await page.waitForTimeout(100)
    const gHead = await page.$$eval('.grid thead th', ths => ths.map(t => t.textContent))
    const gRows = await page.$$eval('.grid tbody tr', trs => trs.map(tr => Array.from(tr.children).slice(1).map(td => td.textContent).join('/')))
    console.log('group by:', gHead.join(','), '|', gRows.join('  '))
    await page.screenshot({ path: path.join(shots, 'editor-groupby.png') })

    // 5d. split ProductID after the first 1 character, then change the number part to a number
    await page.click('#steps li >> nth=0')
    await page.click('#btnAdd'); await page.click('#addMenu button[data-type="split"]'); await page.waitForTimeout(50)
    await page.locator('#form select').nth(0).selectOption('ProductID')
    await page.locator('#form select').nth(1).selectOption('chars')
    await page.waitForTimeout(50)
    await page.fill('#form input[type=text] >> nth=0', '1')
    await page.locator('#form select').nth(2).selectOption('first')
    await page.waitForTimeout(600)
    const sHead = await page.$$eval('.grid thead th', ths => ths.map(t => t.textContent))
    const sCell = await page.$$eval('.grid tbody tr:first-child td', tds => tds.map(t => t.textContent))
    console.log('split:', sHead.join(','), '|', sCell.join(','))
    await page.screenshot({ path: path.join(shots, 'editor-split.png') })
    // the step list shows all steps with summaries
    console.log('steps:', (await page.$$eval('#steps li .sum', x => x.map(e => e.textContent))).join(' | '))
    await page.click('#btnAdd')
    await page.screenshot({ path: path.join(shots, 'editor-menu-1.3.png') })
    await page.mouse.click(1150, 740) // click outside closes the menu

    // 5e. collapse the steps list and the step settings
    const pvBefore = await page.$eval('#pvBody', e => e.getBoundingClientRect())
    await page.click('#btnSide')
    await page.click('#btnForm')
    const pvAfter = await page.$eval('#pvBody', e => e.getBoundingClientRect())
    console.log('preview size before:', Math.round(pvBefore.width) + 'x' + Math.round(pvBefore.height), 'after collapse:', Math.round(pvAfter.width) + 'x' + Math.round(pvAfter.height), '| button:', await page.textContent('#btnForm'))
    if (!(pvAfter.width > pvBefore.width + 150 && pvAfter.height > pvBefore.height + 100)) errors.push('collapse did not make the preview bigger')
    await page.screenshot({ path: path.join(shots, 'editor-collapsed.png') })
    await page.reload()
    await page.waitForSelector('#steps li', { state: 'attached' })
    const kept = await page.evaluate(() => document.querySelector('.app').className)
    console.log('after reload:', kept)
    if (kept.indexOf('side-collapsed') < 0 || kept.indexOf('form-collapsed') < 0) errors.push('collapse state not remembered')
    await page.click('#btnSideOpen')
    await page.click('#btnAdd'); await page.click('#addMenu button[data-type="index"]'); await page.waitForTimeout(50)
    if (await page.evaluate(() => document.querySelector('.app').classList.contains('form-collapsed'))) errors.push('adding a step did not show the settings')
    await page.screenshot({ path: path.join(shots, 'editor-expanded.png') })

    // 6. panel with the saved query
    const p2 = await browser.newPage({ viewport: { width: 340, height: 600 } })
    p2.on('pageerror', e => errors.push('panel: ' + e.message))
    await p2.addInitScript(init + `;(function(){ const R = null; window.__seed = true })();`)
    await p2.goto('file://' + path.join(root, 'ui', 'panel.html'))
    await p2.evaluate(() => {
        PQ.runner.saveQuery('Demo.xlsx', { name: 'SalesReport', source: { type: 'range', sheet: 'Sales' }, steps: [{ type: 'custom', name: 'T', formula: '=[Qty]*2' }], output: { sheet: 'SalesReport' } })
        PQ.runner.notifyChanged()
    })
    await p2.waitForSelector('.card')
    await p2.click('.card button:has-text("Refresh")')
    await p2.waitForSelector('.msg.ok')
    console.log('panel:', await p2.textContent('.msg.ok'), '|', await p2.textContent('.card .meta'))
    await p2.screenshot({ path: path.join(shots, 'panel.png') })

    console.log(errors.length ? 'PAGE ERRORS:\n' + errors.join('\n') : 'no page errors')
    await browser.close()
    process.exit(errors.length ? 1 : 0)
})()
