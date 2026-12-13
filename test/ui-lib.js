// Playwright helpers: open the editor / panel pages with the fake WPS and messy BQ data.
//   const U = require('./ui-lib.js')
//   const { browser, page, errors } = await U.launch({ width: 1180, height: 760 })
//   await U.openEditor(page, { rows: 2000, seed: 1, source: {type:'range', sheet:'BQ Details', address:''}, queries: [...], setup: 'js code run with (app, wb)' })
'use strict'
const { chromium } = require('playwright')
const path = require('path')
const fs = require('fs')
const ROOT = path.resolve(__dirname, '..')
const mock = fs.readFileSync(path.join(ROOT, 'test/mock-wps.js'), 'utf8')
const bqSrc = fs.readFileSync(path.join(__dirname, 'make-bq.js'), 'utf8')

// Runs in the page before the add-in scripts. Options come from sessionStorage 'pqtest' (set by openEditor).
function initScript() {
    return mock + `
;(function(){
  var module = { exports: {} }; var require = { main: null };
  (function(module, require){ ${bqSrc.replace(/if \(require\.main === module\)[\s\S]*$/, '')} })(module, require);
  window.BQ = module.exports;
})();
;(function(){
  var o = {}; try { o = JSON.parse(location.hash.length > 1 ? decodeURIComponent(location.hash.slice(1)) : '{}') } catch (e) {}
  var app = PQMock.createApp(); var wb = app.addBook('Test.xlsx');
  window.Application = app;
  function put(name, data) {
    var safe = data.map(function (r) { return r.map(function (v) {
      if (typeof v !== 'string') return v; if (v === '') return null;
      if (/^\\s*[-+]?(\\d+\\.?\\d*|\\.\\d+)\\s*$/.test(v) || /^(true|false)$/i.test(v) || v[0] === '=' || v[0] === "'") return "'" + v; return v }) });
    return wb.addSheet(name, safe)
  }
  window.pqPut = put;
  var ws = put('BQ Details', BQ.makeBQ(o.rows || 20, o.seed || 1, { messy: o.messy !== false, extraCols: o.extraCols || 0 }));
  if (o.dateFormat !== false) ws.Range('M3:M' + ((o.rows || 20) + 2)).NumberFormat = 'dd/mm/yyyy';
  put('BQ2', BQ.makeBQ2(o.rows2 || 8, o.seed || 1));
  put('Rates', BQ.makeRates());
  wb.Worksheets.Item('Rates').addTable('tblRates', 'A1:D9');
  wb.addName('rngRates', 'Rates', 'A1:D9');
  put('Small', [['Region', 'Jan', 'Feb', 'Mar'], ['East', 100, 120, null], ['West', 90, 95, 99]]);
  app.files['C:\\\\data\\\\items.csv'] = { text: 'Item;Desc;Qty\\n001;"Bricks; red";5\\n002;Sand;7\\n' };
  app.files['C:\\\\data\\\\other.xlsx'] = { sheets: { S1: [['A', 'B'], [1, 2]], S2: [['X', 'Y'], [3, 4]] } };
  window.wps = { FileSystem: { ReadFile: function (p) { if (!app.files[p] || app.files[p].text === undefined) throw new Error('no file'); return app.files[p].text } } };
  wb.sheets[0].Activate();
  app.Selection = wb.Worksheets.Item('Small').Range('A1:D3');
  if (o.setup) { try { (new Function('app', 'wb', 'put', o.setup))(app, wb, put) } catch (e) { console.error('setup failed: ' + e.message) } }
  if ((o.queries || []).length) {
    var rows = [['Power Query Lite storage. Do not edit.', 'saved', 'data']];
    o.queries.forEach(function (q) { var j = JSON.stringify(q), row = [q.name, 'x']; for (var i = 0; i < j.length; i += 8000) row.push('~' + j.slice(i, i + 8000)); rows.push(row) });
    var w = 3; rows.forEach(function (r) { if (r.length > w) w = r.length }); rows.forEach(function (r) { while (r.length < w) r.push(null) });
    var st = wb.addSheet('_PQLite_Queries', rows); st.Visible = 2;
  }
  var edit = o.edit || { workbook: 'Test.xlsx', query: '', source: o.source || { type: 'range', sheet: 'BQ Details', address: '' } };
  if (o.draft) app.PluginStorage.setItem('pq_draft', JSON.stringify(o.draft));
  app.PluginStorage.setItem('pq_edit', JSON.stringify(edit));
  window.close = function(){ window.__closed = true };
})();`
}

async function launch(viewport, opts) {
    opts = opts || {}
    const browser = await chromium.launch()
    const ctx = await browser.newContext({ viewport: viewport || { width: 1180, height: 760 }, deviceScaleFactor: opts.scale || 1, colorScheme: opts.dark ? 'dark' : 'light' })
    const page = await ctx.newPage()
    const errors = []
    page.on('pageerror', e => errors.push('pageerror: ' + e.message))
    page.on('console', m => { if (m.type() === 'error') errors.push('console: ' + m.text()) })
    page.on('dialog', d => { errors.push('dialog: ' + d.message()); d.accept() })
    await page.addInitScript(initScript())
    return { browser, ctx, page, errors }
}

async function openEditor(page, o) {
    o = o || {}
    await page.goto('about:blank')
    await page.goto('file://' + path.join(ROOT, 'ui', 'editor.html') + '#' + encodeURIComponent(JSON.stringify(o)))
    await page.waitForSelector('#steps li')
    await page.waitForTimeout(50)
}
async function openPanel(page, o) {
    o = o || {}
    await page.goto('about:blank')
    await page.goto('file://' + path.join(ROOT, 'ui', 'panel.html') + '#' + encodeURIComponent(JSON.stringify(o)))
    await page.waitForSelector('#list')
}

// add a step from the menu by its label (search box + Enter), like a user
async function add(page, label) {
    await page.click('#btnAdd')
    await page.fill('#addMenu .msearch', label)
    await page.press('#addMenu .msearch', 'Enter')
    await page.waitForTimeout(80)
}
const state = page => page.evaluate(() => { const S = PQEditor.state; return { sel: S.sel, steps: JSON.parse(JSON.stringify(S.query.steps)), source: S.query.source, error: S.res && S.res.error, errorStep: S.res && S.res.errorStep, snaps: S.res ? S.res.snapshots.map(t => t.rows.length + 'x' + t.columns.length) : null, hpos: S.hpos, hlen: S.hist.length, dirty: S.dirty, status: document.getElementById('statusText').textContent } })
const lastTable = page => page.evaluate(() => { const S = PQEditor.state; const t = S.res.snapshots[S.res.snapshots.length - 1]; return { columns: t.columns, rows: t.rows.slice(0, 50), n: t.rows.length } })
const settle = (page, ms) => page.waitForTimeout(ms === undefined ? 550 : ms)
module.exports = { launch, openEditor, openPanel, add, state, lastTable, settle, ROOT, initScript }
// add a step by its type: type the label in the search box, then click that item
async function addType(page, type) {
    await page.click('#btnAdd')
    const label = await page.evaluate(t => PQ.engine.STEP_LABELS[t], type)
    await page.fill('#addMenu .msearch', label)
    await page.click('#addMenu button.mi[data-type="' + type + '"]')
    await page.waitForTimeout(80)
}
module.exports.addType = addType
