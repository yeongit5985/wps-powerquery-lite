// Small helpers shared by every page of the add-in.
var PQ_VERSION = '2.2.0'
var WPS_Enum = {
    msoCTPDockPositionLeft: 0,
    msoCTPDockPositionRight: 2,
    xlSheetVeryHidden: 2
}

// Folder of the current page, e.g. "http://127.0.0.1:3889" or ".../PowerQueryLite_1.0.0".
function GetUrlPath() {
    let e = decodeURI(document.location.toString())
    if (e.indexOf("/") !== -1) e = e.substring(0, e.lastIndexOf("/"))
    return e
}

// Root folder of the add-in (pages in /ui/ are one level down).
function GetAddinRoot() {
    let p = GetUrlPath()
    if (/\/ui$/.test(p)) p = p.substring(0, p.length - 3)
    return p
}

function pqActiveWorkbookName() {
    const wb = window.Application.ActiveWorkbook
    return wb ? String(wb.Name) : ''
}

// Open the query editor. Called from the ribbon and from the panel.
function pqOpenEditor(queryName, prefillSource, workbookName, resume) {
    const app = window.Application
    const wbName = workbookName || pqActiveWorkbookName()
    if (!wbName) { alert("Please open a workbook first."); return }
    app.PluginStorage.setItem("pq_edit", JSON.stringify({
        workbook: wbName,
        query: queryName || "",
        source: prefillSource || null,
        resume: !!resume
    }))
    const ratio = window.devicePixelRatio || 1
    const size = pqWinSize()
    app.ShowDialog(GetAddinRoot() + "/ui/editor.html?v=" + PQ_VERSION, queryName ? "Edit query: " + queryName : "New query",
        size.w * ratio, size.h * ratio, false)
}

// ---------- size of the editor window ----------
// The choice is kept in localStorage "pq_win": { mode: 'auto' | 'small' | 'medium' | 'large' | 'fit' | 'custom', w, h }.
// The window is never made bigger than the screen ('auto' = medium, or smaller on a small screen).
var PQ_WIN_SIZES = { small: [1000, 640], medium: [1180, 760], large: [1440, 900] }
var PQ_WIN_MIN = [820, 520]

function pqWinChoice() {
    let c = null
    try { c = JSON.parse(window.localStorage.getItem("pq_win") || "null") } catch (e) { c = null }
    return c && c.mode ? c : { mode: "auto" }
}

// The biggest window that still fits on the screen (room left for the title bar and the Windows task bar).
function pqWinMax() {
    let sw = 0, sh = 0
    try { sw = window.screen.availWidth || window.screen.width || 0; sh = window.screen.availHeight || window.screen.height || 0 } catch (e) { sw = 0; sh = 0 }
    if (!(sw > 400) || !(sh > 300)) return { w: 1180, h: 760 } // screen size not known
    return { w: Math.max(PQ_WIN_MIN[0], sw - 24), h: Math.max(PQ_WIN_MIN[1], sh - 64) }
}

function pqWinSize(choice) {
    const c = choice || pqWinChoice()
    const max = pqWinMax()
    let w = PQ_WIN_SIZES.medium[0], h = PQ_WIN_SIZES.medium[1]
    if (c.mode === "fit") { w = max.w; h = max.h }
    else if (c.mode === "custom" && c.w > 0 && c.h > 0) { w = c.w; h = c.h }
    else if (PQ_WIN_SIZES[c.mode]) { w = PQ_WIN_SIZES[c.mode][0]; h = PQ_WIN_SIZES[c.mode][1] }
    w = Math.round(Math.min(max.w, Math.max(PQ_WIN_MIN[0], w)))
    h = Math.round(Math.min(max.h, Math.max(PQ_WIN_MIN[1], h)))
    return { w: w, h: h }
}

function pqSetWinChoice(choice) {
    try { window.localStorage.setItem("pq_win", JSON.stringify(choice)) } catch (e) { /* ignore */ }
}

// ---------- background work (ribbon page; the Queries panel takes over when that page has no timer) ----------
var pqSeenPivots = {}
var pqQueryCache = { key: "", list: [] }
var pqTickCount = 0

// The editor asks for a new window (other size): it kept its work in "pq_draft" and closed itself.
function pqCheckReopen() {
    const st = window.Application.PluginStorage
    let ask = null
    try { ask = JSON.parse(st.getItem("pq_reopen") || "null") } catch (e) { ask = null }
    if (!ask) return false
    try { st.setItem("pq_reopen", "") } catch (e) { return false }
    if (Date.now() - (ask.at || 0) > 20000) return false // too old: "Continue editing" in the panel is still there
    pqOpenEditor(ask.query || "", null, ask.workbook, true)
    return true
}

// Put the layout, number formats and style of a query on its PivotTable again.
function pqDressPivot(wbName, q, pt) {
    const lo = q.lastOutput
    const wb = PQ.io.workbook(wbName)
    let saved
    try { saved = wb.Saved } catch (e) { saved = undefined }
    const res = PQ.io.dressPivot(pt, q.pivotLayout || null, lo.formats || null, q.pivotStyle || null)
    // a workbook with no unsaved changes stays that way (nothing new was set, WPS only notes the writes)
    if (saved === true) { try { wb.Saved = true } catch (e) { /* ignore */ } }
    const k = wbName + "|" + lo.sheet + "|" + lo.pivot
    pqSeenPivots[k] = res.sig
    try { // the Queries panel shows what WPS refused
        const st = window.Application.PluginStorage
        const all = JSON.parse(st.getItem("pq_pivot_notes") || "{}") || {}
        if (JSON.stringify(all[k] || []) !== JSON.stringify(res.notes)) { all[k] = res.notes; st.setItem("pq_pivot_notes", JSON.stringify(all)) }
    } catch (e) { /* ignore */ }
    return res
}

// PivotTables made by queries on the sheet in front: when one changed shape (fields dragged, items folded),
// its layout and style are put on again. WPS has no dependable event for this, so we look every 1.5 s.
function pqCheckPivots() {
    const R = PQ.runner, IO = PQ.io
    let wbName = ""
    try { wbName = pqActiveWorkbookName() } catch (e) { return 0 }
    if (!wbName) return 0
    let stamp = ""
    try { stamp = window.Application.PluginStorage.getItem("pq_changed") || "" } catch (e) { stamp = "" }
    const key = wbName + "|" + stamp
    if (pqQueryCache.key !== key) {
        let list = []
        try { list = R.listQueries(wbName) } catch (e) { list = [] }
        pqQueryCache = { key: key, list: list.filter(q => q.lastOutput && q.lastOutput.kind === "pivot" && (q.pivotLayout || q.pivotStyle || q.lastOutput.formats)) }
    }
    if (!pqQueryCache.list.length) return 0
    let ws = null, sheet = ""
    try { ws = IO.workbook(wbName).ActiveSheet; sheet = String(ws.Name) } catch (e) { return 0 }
    let n = 0
    pqQueryCache.list.forEach(q => {
        const lo = q.lastOutput
        if (String(lo.sheet).toLowerCase() !== sheet.toLowerCase()) return
        try {
            const pt = IO.findPivot(ws, lo.pivot)
            if (!pt) return
            const k = wbName + "|" + lo.sheet + "|" + lo.pivot
            const known = pqSeenPivots[k] !== undefined ? pqSeenPivots[k] : (lo.sig || "")
            if (IO.pivotSig(pt) === known) return
            pqDressPivot(wbName, q, pt)
            n++
        } catch (e) { /* WPS is busy (a cell is being edited ...): try again next time */ }
    })
    return n
}

function pqTick() {
    pqTickCount++
    try { pqCheckReopen() } catch (e) { /* ignore */ }
    if (pqTickCount % 3 !== 0) return
    try { window.Application.PluginStorage.setItem("pq_tick", String(Date.now())) } catch (e) { /* ignore */ }
    try { pqCheckPivots() } catch (e) { /* never break WPS */ }
}

// For a page that is not the ribbon page: do the background work only when the ribbon page is silent.
function pqTickIfAlone() {
    let last = 0
    try { last = parseInt(window.Application.PluginStorage.getItem("pq_tick") || "0", 10) || 0 } catch (e) { last = 0 }
    if (Date.now() - last < 6000) return
    try { pqCheckReopen() } catch (e) { /* ignore */ }
    try { pqCheckPivots() } catch (e) { /* ignore */ }
}

