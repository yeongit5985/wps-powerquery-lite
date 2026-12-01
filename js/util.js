// Small helpers shared by every page of the add-in.
var PQ_VERSION = '1.4.0'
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
    app.ShowDialog(GetAddinRoot() + "/ui/editor.html?v=" + PQ_VERSION, queryName ? "Edit query: " + queryName : "New query",
        1180 * ratio, 760 * ratio, false)
}

