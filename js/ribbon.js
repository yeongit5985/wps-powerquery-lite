// Ribbon handlers. Runs inside the hidden index.html page.

// First function WPS calls in the add-in.
function OnAddinLoad(ribbonUI) {
    if (typeof (window.Application.ribbonUI) != "object") {
        window.Application.ribbonUI = ribbonUI
    }
    if (typeof (window.Application.Enum) != "object") {
        window.Application.Enum = WPS_Enum
    }
    pqWatchPivots()
    return true
}

// PivotTables made by queries keep their layout, number formats and style:
// - the event below (not every WPS version has it) reacts right away,
// - pqTick (util.js) looks every 1.5 s, so it also works without the event.
function pqWatchPivots() {
    try { window.setInterval(pqTick, 500) } catch (e) { /* no timer on this page: the Queries panel does it */ }
    try {
        const ev = window.Application.ApiEvent
        if (!ev || typeof ev.AddApiEventListener !== "function") return
        ev.AddApiEventListener("SheetPivotTableUpdate", function (a, b) {
            try { pqFormatPivot(b && b.Name !== undefined ? b : a) } catch (e) { /* never break WPS */ }
        })
    } catch (e) { /* event not supported */ }
}

function pqFormatPivot(pt) {
    if (!pt) return
    let wbName = ""
    try { wbName = pqActiveWorkbookName() } catch (e) { return }
    if (!wbName) return
    const name = String(pt.Name)
    PQ.runner.listQueries(wbName).forEach(q => {
        const lo = q.lastOutput
        if (!lo || lo.kind !== "pivot" || lo.pivot !== name) return
        pqDressPivot(wbName, q, pt)
    })
}

function pqTogglePanel(forceShow) {
    const app = window.Application
    let tsId = app.PluginStorage.getItem("pq_taskpane_id")
    let pane = null
    if (tsId) {
        try { pane = app.GetTaskPane(tsId) } catch (e) { pane = null }
    }
    if (!pane) {
        pane = app.CreateTaskPane(GetAddinRoot() + "/ui/panel.html?v=" + PQ_VERSION)
        app.PluginStorage.setItem("pq_taskpane_id", pane.ID)
        try { pane.DockPosition = app.Enum.msoCTPDockPositionRight } catch (e) { /* ignore */ }
        pane.Visible = true
        return
    }
    pane.Visible = forceShow ? true : !pane.Visible
}

function OnAction(control) {
    const id = control.Id
    try {
        switch (id) {
            case "pqBtnPanel":
                pqTogglePanel(false)
                break
            case "pqBtnNew":
                pqOpenEditor("", null)
                break
            case "pqBtnFromSel": {
                const sel = PQ.io.selectionInfo()
                if (!sel) { alert("Please select a range of cells first (with a header row)."); return true }
                pqOpenEditor("", { type: "range", sheet: sel.sheet, address: sel.address })
                break
            }
            case "pqBtnRefreshAll": {
                const res = PQ.runner.refreshAll(pqActiveWorkbookName())
                PQ.runner.notifyChanged()
                if (!res.done.length && !res.failed.length) alert("There are no queries in this workbook yet.")
                else if (res.failed.length) alert("Refreshed: " + res.done.length + "\nFailed:\n" + res.failed.map(f => "- " + f.name + ": " + f.error).join("\n"))
                break
            }
        }
    } catch (e) {
        alert("Power Query Lite: " + (e && e.message ? e.message : e))
    }
    return true
}

function GetImage(control) {
    switch (control.Id) {
        case "pqBtnPanel": return "images/panel.svg"
        case "pqBtnNew": return "images/new.svg"
        case "pqBtnFromSel": return "images/selection.svg"
        case "pqBtnRefreshAll": return "images/refresh.svg"
    }
    return "images/new.svg"
}
