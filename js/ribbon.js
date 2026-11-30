// Ribbon handlers. Runs inside the hidden index.html page.

// First function WPS calls in the add-in.
function OnAddinLoad(ribbonUI) {
    if (typeof (window.Application.ribbonUI) != "object") {
        window.Application.ribbonUI = ribbonUI
    }
    if (typeof (window.Application.Enum) != "object") {
        window.Application.Enum = WPS_Enum
    }
    return true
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
