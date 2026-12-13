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
  const h = (location.hash.length > 1 ? decodeURIComponent(location.hash.slice(1)) : '') || JSON.stringify({ workbook: 'Demo.xlsx', query: '', source: { type: 'range', sheet: 'Sales', address: 'A1:E6' } });
  const he = JSON.parse(h);
  if (he.draft) { app.PluginStorage.setItem('pq_draft', JSON.stringify(he.draft)); delete he.draft }
  app.PluginStorage.setItem('pq_edit', JSON.stringify(he));
  window.close = function(){ window.__closed = true };
})();`

;(async () => {
    const browser = await chromium.launch()
    const page = await browser.newPage({ viewport: { width: 1180, height: 760 } })
    const errors = []
    page.on('pageerror', e => errors.push(e.message))
    page.on('dialog', d => d.accept())
    await page.addInitScript(init)
    const editorUrl = 'file://' + path.join(root, 'ui', 'editor.html')
    // a new editor page for a source (the source goes in the #hash, read by the fake WPS above)
    const openEditor = async src => {
        await page.goto('about:blank')
        await page.goto(editorUrl + '#' + encodeURIComponent(JSON.stringify({ workbook: 'Demo.xlsx', query: '', source: src })))
    }
    await page.goto(editorUrl)
    await page.waitForSelector('#steps li')
    // groups in the add-step menu start closed: search by name and press Enter
    const add = async label => { await page.click('#btnAdd'); await page.fill('#addMenu .msearch', label); await page.press('#addMenu .msearch', 'Enter'); await page.waitForTimeout(50) }
    // or open the item's group, then click it
    const openGroupOf = async ty => page.evaluate(t => {
        const b = document.querySelector('#addMenu button[data-type="' + t + '"]')
        if (!b.classList.contains('hidden')) return
        let e = b.previousElementSibling
        while (e && !e.classList.contains('mg')) e = e.previousElementSibling
        e.click()
    }, ty)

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
    // 2b. drag bar between the preview and the step settings (right panel): changes the panel width
    const formW0 = await page.$eval('#form', e => e.offsetWidth)
    const spPos = () => page.$eval('#splitter', e => { const r = e.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 } })
    const drag = async toX => { const p = await spPos(); await page.mouse.move(p.x, p.y); await page.mouse.down(); await page.mouse.move(toX, p.y, { steps: 5 }); await page.mouse.up() }
    const x0 = (await spPos()).x
    await drag(x0 - 120)
    const formW1 = await page.$eval('#form', e => e.offsetWidth)
    await drag(1175)
    const formW2 = await page.$eval('#form', e => e.offsetWidth)
    console.log('drag bar: settings width', formW0, '-> left 120:', formW1, '-> to the right edge:', formW2, '| saved', await page.evaluate(() => localStorage.getItem('pq_formWidth')))
    if (Math.abs(formW1 - formW0 - 120) > 3 || formW2 !== 240) errors.push('drag bar did not resize the step settings')
    await drag(x0)
    if (await page.evaluate(() => String(window.getSelection()))) errors.push('dragging selected text')
    // double-click: big, again: normal
    await page.dblclick('#splitter')
    const formW3 = await page.$eval('#form', e => e.offsetWidth)
    await page.dblclick('#splitter')
    const formW4 = await page.$eval('#form', e => e.offsetWidth)
    console.log('drag bar double-click: big', formW3, '-> normal', formW4)
    if (!(formW3 > formW0 + 100) || formW4 !== formW0) errors.push('double-click on the drag bar did not toggle big / normal')
    // save chip + theme
    const chip0 = await page.textContent('#saveChip')
    await page.evaluate(() => document.activeElement && document.activeElement.blur()) // T works only outside fields
    const th0 = await page.evaluate(() => document.documentElement.getAttribute('data-theme'))
    await page.keyboard.press('t'); await page.keyboard.press('t')
    const th1 = await page.evaluate(() => document.documentElement.getAttribute('data-theme') + '/' + localStorage.getItem('pq_theme'))
    await page.evaluate(() => { localStorage.removeItem('pq_theme'); PQ.shell.applyTheme() })
    console.log('save chip:', chip0, '| theme', th0, '-> T T ->', th1)
    if (chip0.indexOf('Not saved') < 0) errors.push('save chip does not show "Not saved"')
    await page.screenshot({ path: path.join(shots, 'editor-splitter.png') })
    // 3. Load window: Table (the default for a new query)
    await page.fill('#qName', 'SalesReport')
    await page.click('#btnLoad')
    await page.waitForSelector('#loadDlg:not(.hidden)')
    const kinds = await page.$$eval('#ldKinds .kind', ks => ks.map(k => k.dataset.kind + (k.classList.contains('on') ? '*' : '')))
    await page.screenshot({ path: path.join(shots, 'editor-load-dialog.png') })
    console.log('load kinds:', kinds.join(','))
    if (kinds.join(',') !== 'table*,pivot,report,range,none') errors.push('Load window kinds wrong: ' + kinds.join(','))
    await page.click('#ldGo')
    await page.waitForFunction(() => window.__pqLoaded === true, null, { timeout: 5000 })
    const out = await page.evaluate(() => {
        const ws = Application.ActiveWorkbook.Worksheets.Item('SalesReport')
        const t = ws.ListObjects.Count ? ws.ListObjects.Item(1) : null
        return { head: ws.Range('A1:I1').Value2, f: ws.Range('I2').Formula, v: ws.Range('I4').Value2, table: t ? t.Name + ' ' + t.Range.Address(false, false) : 'none', status: document.getElementById('status').textContent }
    })
    console.log('custom example:', example)
    console.log('output:', JSON.stringify(out))
    if (out.table.indexOf('PQ_SalesReport') !== 0) errors.push('result was not loaded as a table')

    // 4. pivot + unpivot in a second query, shown on screen
    await page.waitForFunction(() => window.__closed === true, null, { timeout: 5000 }) // let Load finish first
    await openEditor({ type: 'name', name: 'rngBudget' })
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
    const pivotHead = await page.$$eval('.grid thead tr:first-child th', ths => ths.map(t => (t.querySelector('.hn') || t).textContent))
    await page.screenshot({ path: path.join(shots, 'editor-pivot.png') })
    console.log('unpivot:', unpivotInfo, '| pivot head:', pivotHead.join(','))

    // 4b. the add-step menu with all steps
    await page.click('#steps li >> nth=0')
    await page.click('#btnAdd')
    await page.screenshot({ path: path.join(shots, 'editor-menu.png') })
    await page.fill('#addMenu .msearch', 'headers as first'); await page.press('#addMenu .msearch', 'Enter')
    await page.waitForTimeout(100)
    console.log('demote head:', (await page.$$eval('.grid thead tr:first-child th', ths => ths.map(t => (t.querySelector('.hn') || t).textContent))).join(','))
    await add('Use first row as headers')
    console.log('promote head:', (await page.$$eval('.grid thead tr:first-child th', ths => ths.map(t => (t.querySelector('.hn') || t).textContent))).join(','))

    // 4c. Load as PivotTable
    await page.fill('#qName', 'BudgetPivot')
    await page.click('#btnLoadTo')
    await page.click('#ldKinds .kind[data-kind="pivot"]')
    await page.waitForSelector('#ldPivot:not(.hidden) .ld-fields')
    await page.locator('#ldPivot .ld-whole select').nth(0).selectOption('tabular')
    await page.locator('#ldPivot .ld-whole select').nth(2).selectOption('off')
    await page.locator('#ldPivot tr[data-field="Region"] select').nth(0).selectOption('compact')
    await page.locator('#ldPivot tr[data-field="Region"] select').nth(1).selectOption('no')
    await page.screenshot({ path: path.join(shots, 'editor-load-pivot.png') })
    // PivotTable style: start from the "Clean grey" ready-made style, change the header fill, save it by name
    await page.selectOption('#stPick', 'p:Clean grey')
    await page.click('#ldStyle tr[data-part="values"] td:last-child input')       // zero as "-"
    await page.locator('#ldStyle tr[data-part="header"] input[type=color]').nth(0).evaluate(e => { e.value = '#1f4e78'; e.dispatchEvent(new Event('input')) })
    await page.fill('#stName', 'My grey')
    await page.click('#stSave')
    const pvSample = await page.$eval('#ldStyle .st-sample tr:first-child td', td => td.getAttribute('style'))
    await page.$eval('#ldStyle', e => e.scrollIntoView())
    await page.screenshot({ path: path.join(shots, 'editor-pivot-style.png') })
    console.log('style sample header css:', pvSample, '| saved styles:', await page.evaluate(() => Object.keys(JSON.parse(localStorage.getItem('pq_pivotStyles') || '{}')).join(',')))
    if (pvSample.indexOf('#1f4e78') < 0) errors.push('style sample did not change')
    await page.click('#ldGo')
    await page.waitForFunction(() => window.__pqLoaded === true || document.getElementById('status').className.indexOf('error') >= 0, null, { timeout: 5000 })
    const pv = await page.evaluate(() => {
        const ws = Application.ActiveWorkbook.Worksheets.Item('BudgetPivot')
        return { pivots: ws.PivotTables().Count, a1: ws.Range('A1').Value2, status: document.getElementById('status').textContent }
    })
    console.log('pivot load:', JSON.stringify(pv), '| summary:', await page.textContent('#btnLoadTo'))
    if (pv.pivots !== 1) errors.push('PivotTable not created')
    const pst = await page.evaluate(() => PQ.runner.findQuery(PQ.runner.listQueries('Demo.xlsx'), 'BudgetPivot').pivotStyle)
    console.log('pivot style saved:', JSON.stringify({ base: pst && pst.base, header: pst && pst.header, values: pst && pst.values }))
    if (!pst || pst.base !== 'none' || pst.header.fill !== '#1f4e78' || !pst.values.zeroDash) errors.push('pivot style not saved')
    const lay = await page.evaluate(() => JSON.stringify(PQ.runner.findQuery(PQ.runner.listQueries('Demo.xlsx'), 'BudgetPivot').pivotLayout))
    console.log('pivot layout saved:', lay)
    if (lay !== JSON.stringify({ form: 'tabular', repeat: 'keep', subtotals: 'off', grand: 'keep', blank: 'keep', fields: { Region: { form: 'compact', repeat: 'no' } } })) errors.push('pivot layout not saved: ' + lay)

    // 4d. Minimise keeps the unsaved work; "Continue editing" brings it back
    await openEditor({ type: 'range', sheet: 'Sales', address: '' })
    await page.waitForSelector('#steps li')
    await add('Keep rows')
    await page.fill('#qName', 'Draft_Query')
    await page.click('#btnMore')
    await page.click('#btnMin')
    await page.waitForFunction(() => window.__pqMinimised === true && window.__closed === true)
    const draft = JSON.parse(await page.evaluate(() => Application.PluginStorage.getItem('pq_draft')))
    await page.goto('about:blank')
    await page.goto(editorUrl + '#' + encodeURIComponent(JSON.stringify({ workbook: 'Demo.xlsx', query: '', resume: true, draft: draft })))
    await page.waitForSelector('#steps li')
    const resumed = { name: await page.inputValue('#qName'), steps: await page.$$eval('#steps li .lbl', x => x.map(e => e.textContent)), draftLeft: await page.evaluate(() => Application.PluginStorage.getItem('pq_draft')) }
    console.log('resumed:', JSON.stringify(resumed))
    if (resumed.name !== 'Draft_Query' || resumed.steps.length !== 2 || resumed.draftLeft) errors.push('Minimise / Continue editing lost the work')

    // 5. append form renders
    await add('Append tables')
    await page.screenshot({ path: path.join(shots, 'editor-append.png') })

    // 5b. every new transform step: the form opens without page errors
    await openEditor({ type: 'range', sheet: 'Sales', address: '' })
    await page.waitForSelector('#steps li')
    const newTypes = ['groupby', 'replace', 'fill', 'split', 'combine', 'text', 'changetype', 'extract', 'math', 'removecols', 'removeblank', 'keeprows', 'transpose', 'index', 'numformat']
    const formTitles = []
    for (const ty of newTypes) {
        await page.click('#steps li >> nth=0')
        await page.click('#btnAdd')
        await openGroupOf(ty)
        await page.click(`#addMenu button[data-type="${ty}"]`)
        await page.waitForTimeout(30)
        formTitles.push(await page.textContent('#form h2'))
        await page.click('#steps li.sel .tools button.danger')
        await page.waitForTimeout(30)
    }
    console.log('new step forms:', formTitles.join(' | '))

    // 5c. group by Region, Sum of Qty + Count rows
    await page.click('#btnAdd'); await openGroupOf('groupby'); await page.click('#addMenu button[data-type="groupby"]'); await page.waitForTimeout(50)
    await page.locator('#form .checklist').nth(0).locator('.ci:has-text("Region") input').check()
    await page.waitForTimeout(50)
    await page.locator('#form table.keys select').nth(1).selectOption('Qty')
    await page.click('#form button:has-text("+ Add another summary")')
    await page.locator('#form table.keys select').nth(2).selectOption('rows')
    await page.waitForTimeout(100)
    const gHead = await page.$$eval('.grid thead tr:first-child th', ths => ths.map(t => (t.querySelector('.hn') || t).textContent))
    const gRows = await page.$$eval('.grid tbody tr', trs => trs.map(tr => Array.from(tr.children).slice(1).map(td => td.textContent).join('/')))
    console.log('group by:', gHead.join(','), '|', gRows.join('  '))
    await page.locator('#form .checklist').nth(2).locator('.ci:has-text("Date") input').check() // nth(1) = "Many at once"
    await page.waitForTimeout(100)
    const kHead = await page.$$eval('.grid thead tr:first-child th', ths => ths.map(t => (t.querySelector('.hn') || t).textContent))
    console.log('group by + keep Date:', kHead.join(','))
    if (kHead.join(',') !== '#,Date,Region,Sum of Qty,Count') errors.push('group by keep columns wrong: ' + kHead.join(','))
    await page.screenshot({ path: path.join(shots, 'editor-groupby.png') })

    // 5d. split ProductID after the first 1 character, then change the number part to a number
    await page.click('#steps li >> nth=0')
    await page.click('#btnAdd'); await openGroupOf('split'); await page.click('#addMenu button[data-type="split"]'); await page.waitForTimeout(50)
    await page.locator('#form select').nth(0).selectOption('ProductID')
    await page.locator('#form select').nth(1).selectOption('chars')
    await page.waitForTimeout(50)
    await page.fill('#form input[type=text] >> nth=0', '1')
    await page.locator('#form select').nth(2).selectOption('first')
    await page.waitForTimeout(600)
    const sHead = await page.$$eval('.grid thead tr:first-child th', ths => ths.map(t => (t.querySelector('.hn') || t).textContent))
    const sCell = await page.$$eval('.grid tbody tr:first-child td', tds => tds.map(t => t.textContent))
    console.log('split:', sHead.join(','), '|', sCell.join(','))
    await page.screenshot({ path: path.join(shots, 'editor-split.png') })
    // the step list shows all steps with summaries
    console.log('steps:', (await page.$$eval('#steps li .sum', x => x.map(e => e.textContent))).join(' | '))
    await page.click('#btnAdd')
    await page.screenshot({ path: path.join(shots, 'editor-menu-1.3.png') })
    await page.mouse.click(1150, 740) // click outside closes the menu

    // 5d2. Format cells: Qty as currency RM, then a date format on Date
    await page.click('#steps li >> nth=0')
    await add('Format cells')
    await page.locator('#form .checklist .ci:has-text("Qty") input').check()
    await page.waitForTimeout(50)
    await page.click('#form .nf-cat[data-cat="currency"]')
    await page.waitForTimeout(100)
    const nf = { sample: await page.textContent('#form .nf-sample'), code: await page.textContent('#form .nf code'), cell: await page.textContent('.grid tbody tr:first-child td:nth-child(5)') }
    await page.screenshot({ path: path.join(shots, 'editor-format-cells.png') })
    await page.click('#form .nf-cat[data-cat="date"]')
    await page.waitForTimeout(100)
    const nfDate = await page.$$eval('#form .nf-right select option', os => os.map(o => o.textContent))
    console.log('format cells:', JSON.stringify(nf), '| date types:', nfDate.slice(0, 3).join(' | '))
    if (nf.sample !== 'RM 3.00' || nf.cell !== 'RM 3.00') errors.push('format cells sample / preview wrong: ' + JSON.stringify(nf))
    await page.click('#form .nf-cat[data-cat="custom"]')
    await page.fill('#form .nf-right input[type=text]', '0.0 "pcs"')
    await page.waitForTimeout(700)
    const nfc = { sample: await page.textContent('#form .nf-sample'), cell: await page.textContent('.grid tbody tr:first-child td:nth-child(5)') }
    console.log('format cells custom:', JSON.stringify(nfc))
    if (nfc.sample !== '3.0 pcs' || nfc.cell !== '3.0 pcs') errors.push('custom format sample wrong: ' + JSON.stringify(nfc))
    await page.click('#steps li.sel .tools button.danger')
    await page.waitForTimeout(50)

    // 5e. collapse the steps list and the step settings (right panel)
    const pvBefore = await page.$eval('#pvBody', e => e.getBoundingClientRect())
    await page.click('#btnSide')
    await page.click('#btnForm')
    const pvAfter = await page.$eval('#pvBody', e => e.getBoundingClientRect())
    console.log('preview size before:', Math.round(pvBefore.width) + 'x' + Math.round(pvBefore.height), 'after collapse:', Math.round(pvAfter.width) + 'x' + Math.round(pvAfter.height), '| button:', await page.textContent('#btnForm'))
    if (!(pvAfter.width > pvBefore.width + 400)) errors.push('collapse did not make the preview bigger')
    await page.screenshot({ path: path.join(shots, 'editor-collapsed.png') })
    await page.reload()
    await page.waitForSelector('#steps li', { state: 'attached' })
    const kept = await page.evaluate(() => document.querySelector('.app').className)
    console.log('after reload:', kept)
    if (kept.indexOf('side-collapsed') < 0 || kept.indexOf('form-collapsed') < 0) errors.push('collapse state not remembered')
    await page.click('#btnSideOpen')
    await page.click('#btnAdd'); await openGroupOf('index'); await page.click('#addMenu button[data-type="index"]'); await page.waitForTimeout(50)
    if (await page.evaluate(() => document.querySelector('.app').classList.contains('form-collapsed'))) errors.push('adding a step did not show the settings')
    await page.screenshot({ path: path.join(shots, 'editor-expanded.png') })

    // 5f. menu groups: closed by default, open on click, remembered; search shows matches from all groups
    await page.evaluate(() => { for (let i = 0; i < 5; i++) localStorage.removeItem('pq_menuOpen' + i) })
    await page.reload(); await page.waitForSelector('#steps li', { state: 'attached' })
    await page.click('#btnAdd')
    const visItems = () => page.$$eval('#addMenu > button.mi', bs => bs.filter(b => b.offsetParent !== null).length)
    const closedCount = await visItems()
    await page.screenshot({ path: path.join(shots, 'editor-menu-closed.png') })
    await page.click('#addMenu button.mg[data-group="2"]')
    const rowsOpen = await visItems()
    await page.screenshot({ path: path.join(shots, 'editor-menu-rows-open.png') })
    await page.fill('#addMenu .msearch', 'date')
    const found = await page.$$eval('#addMenu > button.mi', bs => bs.filter(b => b.offsetParent !== null).map(b => b.dataset.type))
    await page.screenshot({ path: path.join(shots, 'editor-menu-search.png') })
    await page.fill('#addMenu .msearch', '')
    await page.mouse.click(1150, 740)
    await page.click('#btnAdd')
    const reopened = await visItems()
    console.log('menu items visible: closed', closedCount, '| Rows open', rowsOpen, '| search "date":', found.join(','), '| reopened', reopened)
    if (closedCount !== 0 || rowsOpen !== 9 || reopened !== 9 || found.indexOf('changetype') < 0) errors.push('menu groups do not open / close as expected')
    await page.mouse.click(1150, 740)

    // 5g. v2.0: column menu, undo / redo, profile, cell filter, error help, if / then, append matching, templates, CSV source
    await openEditor({ type: 'range', sheet: 'Sales', address: '' })
    await page.waitForSelector('.grid tr.prof')
    const steps = () => page.$$eval('#steps li .sum', els => els.map(e => e.textContent))
    const colVals = (name) => page.evaluate(n => { const t = PQEditor.state.res.snapshots[PQEditor.state.sel]; const i = t.columns.indexOf(n); return t.rows.map(r => r[i]) }, name)
    await page.click('.grid thead tr:first-child th:has-text("Qty")', { button: 'right' })
    await page.screenshot({ path: path.join(shots, 'editor-colmenu.png') })
    await page.click('#colMenu button:has-text("Sort Z → A")')
    await page.waitForTimeout(80)
    const sorted = await colVals('Qty')
    await page.click('#pvTitle')
    await page.keyboard.press('Control+z'); await page.waitForTimeout(80)
    const afterUndo = (await steps()).length
    await page.keyboard.press('Control+y'); await page.waitForTimeout(80)
    const afterRedo = await steps()
    console.log('2.0 sort from menu:', sorted.join(','), '| steps after undo', afterUndo, '| after redo', afterRedo.join(' / '))
    if (sorted.join(',') !== '5,4,3,2,1' || afterUndo !== 1 || afterRedo.length !== 2) errors.push('column menu sort / undo / redo wrong')
    // right-click a cell: keep rows equal to it
    await page.click('.grid tbody td:has-text("West") >> nth=0', { button: 'right' })
    await page.click('#colMenu button:has-text("Keep rows")')
    await page.waitForTimeout(80)
    const west = await colVals('Region')
    if (west.join(',') !== 'West,West') errors.push('cell filter wrong: ' + west.join(','))
    // a step with a wrong column name: plain-words help + one-click fix
    await page.evaluate(() => { PQEditor.state.query.steps.push({ type: 'sort', column: 'Regoin', desc: false }); PQEditor.state.sel = PQEditor.state.query.steps.length; PQEditor.recompute(); PQEditor.renderForm() })
    await page.waitForSelector('#form .errhelp button.fix.main')
    const why = await page.textContent('#form .errhelp .why')
    await page.screenshot({ path: path.join(shots, 'editor-errorhelp.png') })
    await page.click('#form .errhelp button.fix.main')
    await page.waitForTimeout(80)
    const fixed = await page.evaluate(() => ({ err: PQEditor.state.res.error, col: PQEditor.state.query.steps[PQEditor.state.query.steps.length - 1].column }))
    console.log('2.0 error help:', why, '| after fix:', JSON.stringify(fixed))
    if (fixed.err || fixed.col !== 'Region') errors.push('error one-click fix did not work')
    // If / then column
    await add('If / then')
    await page.locator('#form .rule select').nth(0).selectOption('Qty')
    await page.locator('#form .rule select').nth(1).selectOption('ge')
    await page.fill('#form .rule .voc input >> nth=0', '3')
    await page.fill('#form .rule .voc input >> nth=1', 'Big')
    await page.fill('#form .else-row .voc input', 'Small')
    await page.waitForTimeout(600)
    const cond = await colVals('Result')
    await page.screenshot({ path: path.join(shots, 'editor-ifthen.png') })
    console.log('2.0 if/then:', cond.join(','))
    if (cond.join(',') !== 'Big,Small') errors.push('if / then column wrong: ' + cond.join(','))
    // profile row
    const prof = await page.$$eval('.grid tr.prof th', ths => ths.map(t => t.title.split('\n').slice(0, 3).join(' ')))
    console.log('2.0 profile:', prof.slice(1, 3).join(' | '))

    // append a table with different column names (smart matching)
    await openEditor({ type: 'range', sheet: 'Sales', address: '' })
    await page.waitForSelector('#steps li')
    await page.evaluate(() => Application.ActiveWorkbook.addSheet('Extra', [['order id', 'Region ', 'QTY', 'Note'], [3001, 'East', 9, 'x']]))
    await add('Append tables')
    await page.locator('#form .srcpick select').nth(1).selectOption('Extra')
    await page.waitForTimeout(150)
    await page.locator('#form .frow:has-text("Match columns") select').selectOption('smart')
    await page.waitForTimeout(150)
    const badges = await page.$$eval('#form .matching .badge', bs => bs.map(b => b.textContent))
    const apCols = await page.evaluate(() => PQEditor.state.res.snapshots[PQEditor.state.sel].columns)
    await page.screenshot({ path: path.join(shots, 'editor-append-matching.png') })
    console.log('2.0 append matching:', badges.join(','), '|', apCols.join(','))
    if (apCols.join(',') !== 'OrderID,Date,ProductID,Qty,Region,Note') errors.push('append smart matching wrong: ' + apCols.join(','))
    // leave a column out by hand
    await page.locator('#form .matching tr:has-text("Note") select').selectOption('__skip__')
    await page.waitForTimeout(150)
    const apCols2 = await page.evaluate(() => PQEditor.state.res.snapshots[PQEditor.state.sel].columns)
    if (apCols2.indexOf('Note') >= 0) errors.push('append: leave out did not work')

    // templates: save the steps, use them in another query
    await page.click('#btnAdd')
    await page.fill('#addMenu .tpl-name', 'My append')
    await page.click('#addMenu .tpl-save button')
    const tpls = await page.evaluate(() => JSON.parse(localStorage.getItem('pq_templates') || '[]').map(t => t.name + ':' + t.steps.length))
    console.log('2.0 templates:', tpls.join(','))
    if (tpls.indexOf('My append:1') < 0) errors.push('template not saved')
    await page.mouse.click(1150, 740)

    // CSV file as the source (Browse… uses the WPS file dialog)
    await openEditor({ type: 'range', sheet: 'Sales', address: '' })
    await page.waitForSelector('#steps li')
    await page.evaluate(() => { Application.files['C:\\data\\boq.csv'] = { text: 'Section,Qty\nTower,5\nPodium,3\n' }; Application.nextPick = 'C:\\data\\boq.csv'; window.wps = { FileSystem: { ReadFile: p => 'Section,Qty\n"Tower, A",5\nPodium,3\n' } } })
    await page.locator('#form .srcpick select').nth(0).selectOption('csv')
    await page.click('#form button:has-text("Browse…")')
    await page.waitForTimeout(150)
    const csv = await page.evaluate(() => PQEditor.state.res.snapshots[0].rows)
    await page.screenshot({ path: path.join(shots, 'editor-csv.png') })
    console.log('2.0 CSV source:', JSON.stringify(csv))
    if (JSON.stringify(csv) !== '[["Tower, A",5],["Podium",3]]') errors.push('CSV source wrong')

    // Undo walks back through a Merge (its key guess must not block Undo) and keeps the typed query name
    await openEditor({ type: 'range', sheet: 'Sales', address: '' })
    await page.waitForSelector('#steps li')
    await page.fill('#qName', 'KeepMe')
    await add('Merge (join)')
    await page.locator('#form .srcpick select').nth(0).selectOption('table')
    await page.locator('#form .srcpick select').nth(1).selectOption('tblProducts')
    await page.waitForTimeout(150)
    const guessed = await page.evaluate(() => PQEditor.state.query.steps[0].leftKeys.concat(PQEditor.state.query.steps[0].rightKeys).join('='))
    await page.click('#pvTitle')
    for (let k = 0; k < 6; k++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(40) }
    const back = await page.evaluate(() => ({ steps: PQEditor.state.query.steps.length, name: document.getElementById('qName').value }))
    console.log('2.0 merge key guess:', guessed, '| after undo:', JSON.stringify(back))
    if (guessed !== 'ProductID=ProductID' || back.steps !== 0 || back.name !== 'KeepMe') errors.push('undo through merge / name wrong')

    // 6. panel with the saved query
    const p2 = await browser.newPage({ viewport: { width: 340, height: 600 } })
    p2.on('pageerror', e => errors.push('panel: ' + e.message))
    p2.on('dialog', d => d.accept())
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
    // "Load…" on the card: load as a Table without opening the editor
    await p2.click('.card button:has-text("Load…")')
    await p2.click('.ldbox .kind[data-kind="table"]')
    await p2.fill('.ldbox .w-sheet', 'PanelOut')
    await p2.screenshot({ path: path.join(shots, 'panel-load.png') })
    await p2.click('.ldbox button.primary')
    await p2.waitForFunction(() => { const m = document.querySelector('.msg.ok'); return m && m.textContent.indexOf('Loaded') === 0 }, null, { timeout: 4000 })
    const pl = await p2.evaluate(() => ({ msg: document.querySelector('.msg.ok').textContent, tables: Application.ActiveWorkbook.Worksheets.Item('PanelOut').ListObjects.Count, badge: document.querySelector('.card .badge').textContent }))
    console.log('panel load:', JSON.stringify(pl))
    if (pl.tables !== 1 || pl.badge !== 'Table') errors.push('panel Load… did not load as a table')
    await p2.click('.card button:has-text("Copy")')
    await p2.waitForFunction(() => document.querySelectorAll('.card').length === 2, null, { timeout: 4000 })
    console.log('panel copy:', (await p2.$$eval('.card h3, .card .name, .card .qname', els => els.map(e => e.textContent))).join(' | '))

    // a minimised editor shows a "Continue editing" banner
    await p2.evaluate(() => {
        Application.PluginStorage.setItem('pq_draft', JSON.stringify({ workbook: 'Demo.xlsx', originalName: '', query: { name: 'Draft_Query', steps: [] }, sel: 0, dirty: true }))
        PQ.runner.notifyChanged()
    })
    await p2.waitForSelector('#btnResume', { timeout: 4000 })
    await p2.screenshot({ path: path.join(shots, 'panel.png') })
    console.log('panel banner:', await p2.textContent('#draft'), '| badge:', await p2.textContent('.card .badge'))
    await p2.click('#btnDiscard')
    if (await p2.evaluate(() => Application.PluginStorage.getItem('pq_draft'))) errors.push('Discard did not clear the draft')

    console.log(errors.length ? 'PAGE ERRORS:\n' + errors.join('\n') : 'no page errors')
    await browser.close()
    process.exit(errors.length ? 1 : 0)
})()
