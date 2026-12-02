#Requires AutoHotkey v2.0
#SingleInstance Force
#Include C:\Users\eduev\Meu Drive\17 - Projects\scripts\vendor\UIA-v2\Lib\UIA.ahk
#Include C:\Users\eduev\Meu Drive\17 - Projects\scripts\vendor\UIA-v2\Lib\UIA_Browser.ahk
#Include C:\Users\eduev\Meu Drive\17 - Projects\scripts\Shift keys\predicates_chrome_pdf.ahk

global USE_CHROME_PDF_SHALLOW_DOC_PROBE := true
HookTiming_Begin(*) {
}
HookTiming_End(*) {
}
Chrome_IsAiCompanionTitle(*) => false
ChromePdf_InvalidateSession() {
}
ChromeHotIf_IsContainerType(ct) => (ct = 50032 || ct = 50033 || ct = 50021 || ct = 50026 || ct = 50025)
ChromeHotIf_IsOmniboxEdit(el) {
    ak := "", name := "", id := "", cls := ""
    try ak := el.AcceleratorKey
    try id := el.AutomationId
    if (ak = "Ctrl+L" || id = "view_1012")
        return true
    try cls := el.ClassName
    if (cls = "OmniboxViewViews")
        return true
    try name := el.Name
    return (InStr(name, "Address and search bar", false) || InStr(name, "Barra de endereço", false))
}

outPath := "C:\Users\eduev\Meu Drive\17 - Projects\scripts\assets\data\_chrome_pdf_eff_test.txt"
try FileDelete outPath

ChromePdf_GetViewerRoot(uia) {
    if (!uia)
        return 0
    root := 0
    try root := uia.FindElement({ Type: 50030, Value: "chrome-extension://mhjfbmdgcfjbbpaeojofohoefgiehjai",
        matchmode: "Substring" })
    if (root)
        return root
    try root := uia.GetCurrentDocumentElement()
    if (root)
        return root
    try root := uia.BrowserElement
    return root
}
ChromePdf_FindByAutomationId(root, automationId, typeHint := 0) {
    if (!root || automationId = "")
        return 0
    el := 0
    if (typeHint) {
        try el := root.FindFirst({ Type: typeHint, AutomationId: automationId })
    }
    if (!el)
        try el := root.FindFirst({ Type: 50000, AutomationId: automationId })
    if (!el)
        try el := root.FindFirst({ AutomationId: automationId })
    return el
}

lines := []
chromeActive := WinActive("ahk_exe chrome.exe") ? 1 : 0
lines.Push("chromeActive=" chromeActive)
t0 := A_TickCount
r1 := IsChromePdfViewerActive()
t1 := A_TickCount - t0
src1 := g_ChromePdf_LastMatchSource
lines.Push("pred1=" r1 " ms=" t1 " src=" src1)
t0 := A_TickCount
r2 := IsChromePdfViewerActive()
t2 := A_TickCount - t0
src2 := g_ChromePdf_LastMatchSource
lines.Push("pred2_cached=" r2 " ms=" t2 " src=" src2)

chromeList := WinGetList("ahk_exe chrome.exe")
lines.Push("chromeWindows=" chromeList.Length)
pdfFound := 0
for hwnd in chromeList {
    title := ""
    try title := WinGetTitle("ahk_id " hwnd)
    pt0 := A_TickCount
    probe := ChromePdf_ProbeWindow(hwnd)
    pt1 := A_TickCount - pt0
    lines.Push("probe hwnd=" hwnd " ok=" probe.ok " isPdf=" probe.isPdf " src=" probe.source " ms=" pt1 " title=" SubStr(title, 1, 60))
    if (probe.isPdf)
        pdfFound += 1
}
lines.Push("pdfFound=" pdfFound)

text := ""
for line in lines
    text .= line "`n"
FileAppend text, outPath
ExitApp
