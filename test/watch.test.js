// Window size + the PivotTable watcher (util.js), using the fake WPS object model.
const assert = require('assert')
const fs = require('fs')
const path = require('path')
const vm = require('vm')
const M = require('./mock-wps.js')
const app = M.createApp()
globalThis.Application = app
const wb = M.demoBook(app)
require('../js/engine.js')
const IO = require('../js/wpsio.js')
const R = require('../js/runner.js')
// util.js is a plain browser script: give it a window
const store = {}
globalThis.window = globalThis
globalThis.document = { location: { toString: () => 'file:///addin/index.html' } }
globalThis.localStorage = { getItem: k => (k in store ? store[k] : null), setItem: (k, v) => { store[k] = String(v) } }
globalThis.screen = { availWidth: 1366, availHeight: 728 }
globalThis.PQ = { io: IO, runner: R }
vm.runInThisContext(fs.readFileSync(path.join(__dirname, '..', 'js', 'util.js'), 'utf8'))
let n = 0
function t(name, fn) { fn(); n++; console.log('  ok  ' + name) }
const WB = 'Demo.xlsx'

t('window size: never bigger than the screen, the choice is remembered', () => {
    assert.deepStrictEqual(pqWinSize(), { w: 1180, h: 664 })                 // medium, cut to a 1366 x 728 screen
    pqSetWinChoice({ mode: 'small' })
    assert.deepStrictEqual(pqWinSize(), { w: 1000, h: 640 })
    pqSetWinChoice({ mode: 'fit' })
    assert.deepStrictEqual(pqWinSize(), { w: 1342, h: 664 })
    pqSetWinChoice({ mode: 'custom', w: 300, h: 5000 })
    assert.deepStrictEqual(pqWinSize(), { w: 820, h: 664 })                  // not smaller than the minimum
    globalThis.screen = { availWidth: 2560, availHeight: 1400 }
    assert.deepStrictEqual(pqWinSize({ mode: 'large' }), { w: 1440, h: 900 })
    const calls = []
    app.ShowDialog = (url, title, w, h, modal) => calls.push([title, w, h, modal])
    pqSetWinChoice({ mode: 'large' })
    pqOpenEditor('', null, WB)
    assert.deepStrictEqual(calls[0], ['New query', 1440, 900, false])
    // the editor asked for a new window (other size): opened again with "resume"
    app.PluginStorage.setItem('pq_reopen', JSON.stringify({ workbook: WB, query: 'Q1', at: Date.now() }))
    assert.strictEqual(pqCheckReopen(), true)
    assert.strictEqual(calls[1][0], 'Edit query: Q1')
    assert.strictEqual(JSON.parse(app.PluginStorage.getItem('pq_edit')).resume, true)
    assert.strictEqual(pqCheckReopen(), false)                                // only once
})

t('PivotTable watcher: fields dragged in after Load get the layout and the style, without Refresh', () => {
    const st = { header: { fill: '#D9E1F2', bold: true }, subtotal: { bold: true }, grand: { fill: '#404040', color: '#FFFFFF' } }
    R.saveQuery(WB, { name: 'SalesPivot', source: { type: 'range', sheet: 'Sales' }, steps: [], output: { sheet: 'PivotOut', cell: 'A3' }, loadAs: 'pivot',
        pivotLayout: { form: 'tabular', repeat: 'yes', subtotals: 'off', grand: 'cols', fields: { ProductID: { form: 'compact', repeat: 'no', subtotal: 'on' } } },
        pivotStyle: st })
    const q = R.refresh(WB, 'SalesPivot')
    R.notifyChanged()
    const out = wb.Worksheets.Item('PivotOut')
    const pt = out.pivots[0]
    assert.ok(q.lastOutput.sig)                                               // the shape when it was loaded (still empty)
    out.Activate()
    assert.strictEqual(pqCheckPivots(), 0)                                    // nothing changed: nothing done
    // the user drags two fields into Rows and one into Values (WPS gives them its own default layout)
    const fSec = pt.addRowField('ProductID'), fReg = pt.addRowField('Region')
    pt.addDataField('Qty')
    fSec.LayoutForm = 0; fSec.LayoutCompactRow = false; fSec.RepeatLabels = true; fReg.subtotals = true
    out.Range('A3:C6').Value2 = [['ProductID', 'Region', 'Sum of Qty'], ['P01', 'East', 5], ['P01 Total', null, 5], ['Grand Total', null, 5]]
    pt.box = { table: 'A3:C6', body: 'C4:C6' }
    wb.Saved = false
    assert.strictEqual(pqCheckPivots(), 1)
    assert.deepStrictEqual([fSec.LayoutForm, fSec.LayoutCompactRow, fSec.RepeatLabels, fSec.subtotals], [1, true, false, true])
    assert.deepStrictEqual([fReg.LayoutForm, fReg.RepeatLabels, fReg.subtotals], [0, true, false])
    const S = a => out.Range(a).styleOf()
    assert.deepStrictEqual([S('A3').fill, S('B5').bold, S('C6').fill], [0xF2E1D9, true, 0x404040])
    assert.strictEqual(wb.Saved, false)
    assert.strictEqual(pqCheckPivots(), 0)                                    // done once, not again and again
    // another sheet in front: the PivotTable is left alone
    pt.box = { table: 'A3:C7', body: 'C4:C7' }
    wb.Worksheets.Item('Sales').Activate()
    assert.strictEqual(pqCheckPivots(), 0)
    // back on the sheet, in a workbook with no unsaved changes: applied, and the workbook stays "saved"
    out.Activate()
    wb.Saved = true
    assert.strictEqual(pqCheckPivots(), 1)
    assert.strictEqual(wb.Saved, true)
})

t('what WPS refuses is noted, the rest is still set', () => {
    const out = wb.Worksheets.Item('PivotOut')
    const pt = out.pivots[0]
    const f = pt.addRowField('Date')
    Object.defineProperty(f, 'RepeatLabels', { get() { return true }, set() { throw new Error('not supported') } })
    const q = R.findQuery(R.listQueries(WB), 'SalesPivot')
    q.pivotLayout.fields.Date = { repeat: 'no', form: 'outline' }
    const res = IO.dressPivot(pt, q.pivotLayout, null, null)
    assert.deepStrictEqual(res.notes, ['Item labels', 'Item labels of "Date"'])
    assert.deepStrictEqual([f.LayoutForm, f.LayoutCompactRow], [1, false])
})

console.log(n + ' watch tests passed')
