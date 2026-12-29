; =============================================================================
; Utils module: finance_launcher.ahk
; Finance app main menu (Utility Shortcuts [F] / Win+Alt+Shift+D)
; =============================================================================

global g_FinanceMenuLabels := []

Finance_LaunchApp() {
    Finance_ShowMainMenu()
}

Finance_ShowMainMenu() {
    global g_FinanceGui, g_FinanceMonth
    Finance_CloseGui()
    Finance_EnsureData()
    if (g_FinanceMonth = "")
        g_FinanceMonth := Finance_CurrentYearMonth()

    g_FinanceGui := Gui("+AlwaysOnTop +ToolWindow", "Finance")
    g_FinanceGui.SetFont("s10", "Segoe UI")
    g_FinanceGui.BackColor := "1E1E1E"
    g_FinanceGui.OnEvent("Close", (*) => Finance_CloseGui())
    g_FinanceGui.OnEvent("Escape", (*) => Finance_CloseGui())

    g_FinanceGui.SetFont("s16 cWhite Bold", "Segoe UI")
    g_FinanceGui.Add("Text", "x20 y16 w505", "Finance")
    g_FinanceGui.SetFont("s10 cC0C0C0 Norm", "Segoe UI")
    tot := Finance_MonthTotals(g_FinanceMonth)
    g_FinanceGui.Add("Text", "x20 y48 w505 h20 +0x4000",
        Finance_FormatBrl(Finance_TotalBalance()) . "  ·  "
        . Finance_MonthLabel(g_FinanceMonth) . "  ·  In "
        . Finance_FormatBrl(tot.income) . "  ·  Out "
        . Finance_FormatBrl(tot.expense))

    notes := Finance_CollectNotifications()
    noteLine := notes.Length ? notes[1] : "No alerts"
    if (notes.Length > 1)
        noteLine .= "  (+" . (notes.Length - 1) . " more)"
    g_FinanceGui.SetFont("s9 cF1C40F", "Segoe UI")
    g_FinanceGui.Add("Text", "x20 y74 w505 h18 +0x4000", noteLine)

    avail := Finance_AvailableCash()
    if (!avail.resolved) {
        availColor := "A0A0A0"
        availAccent := "555555"
        availValueText := "—"
        availMetaText := "No checking account or card"
    } else {
        availColor := (avail.available >= 0) ? "2ECC71" : "E74C3C"
        availAccent := availColor
        availValueText := Finance_FormatBrl(avail.available)
        availMetaText := "Checking " . Finance_FormatBrl(avail.checking)
            . " − Card " . Finance_FormatBrl(avail.cardSpent)
    }
    g_FinanceGui.Add("Text", "x540 y12 w340 h90 Background2C2C2C", "")
    g_FinanceGui.Add("Text", "x540 y12 w4 h90 Background" . availAccent, "")
    g_FinanceGui.SetFont("s8 cA0A0A0 Bold", "Segoe UI")
    g_FinanceGui.Add("Text", "x554 y17 w314 h14 Right BackgroundTrans", "AVAILABLE CASH")
    g_FinanceGui.SetFont("s24 Bold c" . availColor, "Segoe UI")
    g_FinanceGui.Add("Text", "x554 y30 w314 h44 Right BackgroundTrans", availValueText)
    g_FinanceGui.SetFont("s8 c9A9A9A Norm", "Segoe UI")
    g_FinanceGui.Add("Text", "x554 y78 w314 h16 Right BackgroundTrans +0x4000", availMetaText)

    items := [
        ["D", "Dashboard", "Cockpit charts and widgets"],
        ["T", "Transactions", "List, filter, edit"],
        ["A", "Accounts", "Balances, CRUD, primary"],
        ["C", "Credit cards", "Limits, spent, pay, primary"],
        ["B", "Budgets", "Monthly limits"],
        ["G", "Goals", "Funds and targets"],
        ["L", "Recurring bills", "Tracking only, no auto-charge"],
        ["K", "Categories", "CRUD, search, filter"],
        ["S", "Settings", "Dashboard widgets"]
    ]

    x0 := 20
    y0 := 114
    colW := 440
    rowH := 78
    idx := 0
    g_FinanceGui.SetFont("s11 cWhite", "Segoe UI")
    for it in items {
        col := Mod(idx, 2)
        row := idx // 2
        x := x0 + col * colW
        y := y0 + row * rowH
        box := g_FinanceGui.Add("Text", "x" . x . " y" . y . " w420 h70 Background2C2C2C cWhite",
            "")
        g_FinanceGui.SetFont("s14 cF1C40F Bold", "Segoe UI")
        g_FinanceGui.Add("Text", "x" . (x + 12) . " y" . (y + 10) . " w40 BackgroundTrans", "[" . it[1] . "]")
        g_FinanceGui.SetFont("s12 cWhite Bold", "Segoe UI")
        g_FinanceGui.Add("Text", "x" . (x + 58) . " y" . (y + 10) . " w340 BackgroundTrans", it[2])
        g_FinanceGui.SetFont("s9 cA0A0A0 Norm", "Segoe UI")
        g_FinanceGui.Add("Text", "x" . (x + 58) . " y" . (y + 36) . " w340 BackgroundTrans", it[3])
        idx += 1
    }

    g_FinanceGui.SetFont("s9 c808080", "Segoe UI")
    g_FinanceGui.Add("Text", "x20 y586 w880",
        "Backspace utility shortcuts   Esc close   letters open a module   S settings   Pack import via #!+X / Utility [J]"
    )

    Finance_BindHotkeys([
        ["d", Finance_OnDash], ["t", Finance_OnTx], ["a", Finance_OnAcc], ["c", Finance_OnCard],
        ["b", Finance_OnBud], ["g", Finance_OnGoals], ["l", Finance_OnRec], ["k", Finance_OnCat],
        ["s", Finance_OnSet],
        ["Backspace", (*) => Finance_ReturnToUtilityShortcuts()],
        ["Escape", (*) => Finance_CloseGui()]
    ])
    Finance_CenterGui(g_FinanceGui, 900, 620)
}

Finance_ReturnToUtilityShortcuts() {
    Finance_CloseGui()
    try ShowHotstringSelector()
    catch {
    }
}

Finance_OnDash(*) {
    Finance_OpenDashboard()
}
Finance_OnTx(*) {
    Finance_ShowTransactions()
}
Finance_OnAcc(*) {
    Finance_ShowAccounts()
}
Finance_OnCard(*) {
    Finance_ShowCreditCard()
}
Finance_OnBud(*) {
    Finance_ShowBudgets()
}
Finance_OnGoals(*) {
    Finance_ShowGoals()
}
Finance_OnRec(*) {
    Finance_ShowRecurring()
}
Finance_OnCat(*) {
    Finance_ShowCategories()
}
Finance_OnSet(*) {
    Finance_ShowSettings()
}

Finance_OpenDashboard() {
    Finance_EnsureData()
    py := Finance_PythonDir() . "\chart_generator.py"
    if (!FileExist(py)) {
        Finance_Notify("chart_generator.py not found", 2000, BANNER_ACCENT_ERROR)
        return
    }
    dataDir := Finance_DataDir()
    outDir := Finance_OutputDir()
    html := outDir . "\dashboard.html"
    if (Finance_ChartsAreCurrent() && FileExist(html)) {
        Finance_OpenDashboardServer(dataDir, outDir, html)
        return
    }
    pyCmd := Finance_FindPythonCmd()
    if (pyCmd = "") {
        Finance_Notify("Python not found. Install Python or enable the py launcher.", 3500, BANNER_ACCENT_ERROR)
        return
    }
    try StandardLoadingBar_Show("Building dashboard…", BANNER_ACCENT_INTERMEDIATE)
    catch {
    }
    cmd := pyCmd . ' "' . py . '" --data-dir "' . dataDir . '" --output-dir "' . outDir . '"'
    exitCode := 0
    try {
        exitCode := RunWait(cmd, A_ScriptDir, "Hide")
    } catch as e {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        Finance_Notify("Python failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
        return
    }
    if (exitCode != 0) {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        Finance_Notify("Dashboard Python failed (exit " . exitCode . ")", 3500, BANNER_ACCENT_ERROR)
        return
    }
    html := outDir . "\dashboard.html"
    try StandardLoadingBar_Hide(400)
    catch {
    }
    if (!FileExist(html)) {
        Finance_Notify("dashboard.html was not generated", 2200, BANNER_ACCENT_ERROR)
        return
    }
    Finance_WriteChartStamp()
    Finance_OpenDashboardServer(dataDir, outDir, html)
}

Finance_DataStamp() {
    stamp := ""
    for name in ["transactions.csv", "accounts.csv", "credit_cards.csv", "budgets.csv", "categories.csv", "goals.csv", "recurring_bills.csv", "portfolio_allocation.json"] {
        p := Finance_DataDir() . "\" . name
        stamp .= name . ":" . (FileExist(p) ? FileGetTime(p, "M") : "0") . ";"
    }
    return stamp
}

Finance_ChartsAreCurrent() {
    stampPath := Finance_OutputDir() . "\chart_stamp.txt"
    if (!FileExist(stampPath))
        return false
    try return Trim(FileRead(stampPath, "UTF-8")) = Finance_DataStamp()
    catch {
        return false
    }
}

Finance_WriteChartStamp() {
    path := Finance_OutputDir() . "\chart_stamp.txt"
    try {
        if (FileExist(path))
            FileDelete(path)
        FileAppend(Finance_DataStamp(), path, "UTF-8")
    }
}

Finance_OpenDashboardServer(dataDir, outDir, html) {
    pyCmd := Finance_FindPythonCmd()
    if (pyCmd = "") {
        Finance_Notify("Python not found. Install Python or enable the py launcher.", 3500, BANNER_ACCENT_ERROR)
        return
    }
    serverPy := Finance_PythonDir() . "\dashboard_server.py"
    if (!FileExist(serverPy)) {
        Finance_Notify("dashboard_server.py not found", 2000, BANNER_ACCENT_ERROR)
        return
    }
    ; Reuse warm :8765 when healthy (static HTML is re-read per request after chart regen).
    if (!Finance_IsDashboardServerRunning()) {
        srvCmd := pyCmd . ' -u "' . serverPy . '" --data-dir "' . dataDir . '" --output-dir "' . outDir . '"'
        try Run(srvCmd, A_ScriptDir, "Hide")
        catch as e {
            Finance_Notify("Dashboard server failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
            return
        }
        deadline := A_TickCount + 4000
        while (A_TickCount < deadline) {
            if (Finance_IsDashboardServerRunning())
                break
            Sleep 150
        }
        if (!Finance_IsDashboardServerRunning()) {
            Finance_Notify("Dashboard server did not start", 2500, BANNER_ACCENT_ERROR)
            return
        }
    }
    dashUrl := "http://127.0.0.1:8765/dashboard.html?t=" . A_TickCount
    try Run('chrome.exe --new-window "' . dashUrl . '"')
    catch as e {
        Finance_Notify("Chrome failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
        return
    }
    Finance_CloseGui()
}

Finance_IsDashboardServerRunning(port := 8765) {
    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        whr.Open("GET", "http://127.0.0.1:" . port . "/health", false)
        whr.SetTimeouts(400, 400, 1200, 1200)
        whr.Send()
        if (whr.Status = 200)
            return true
    } catch {
    }
    try {
        whr2 := ComObject("WinHttp.WinHttpRequest.5.1")
        whr2.Open("GET", "http://127.0.0.1:" . port . "/api/health", false)
        whr2.SetTimeouts(400, 400, 1200, 1200)
        whr2.Send()
        return (whr2.Status = 200)
    } catch {
        return false
    }
}

Finance_StopDashboardServer() {
    ; Kill whatever is listening on the cockpit port (stale python server).
    try RunWait(A_ComSpec
        . ' /c for /f "tokens=5" %a in (' 'netstat -ano ^| findstr :8765 ^| findstr LISTENING' ')'
        . ' do @taskkill /F /PID %a >nul 2>&1', A_ScriptDir, "Hide")
    catch {
    }
}

Finance_ShowSettings() {
    global g_FinanceGui
    Finance_CloseGui()
    Finance_EnsureData()
    g_FinanceGui := Gui("+AlwaysOnTop +ToolWindow", "Finance settings")
    g_FinanceGui.SetFont("s10", "Segoe UI")
    g_FinanceGui.Add("Text", "x12 y10 w480", "Dashboard widgets")
    keys := [
        ["ShowBalance", "Current balance / incomes / expenses / card"],
        ["ShowAccounts", "Accounts comparison"],
        ["ShowPies", "Pie charts"],
        ["ShowPerformance", "Performance metrics"],
        ["ShowGoals", "Goals overview"],
        ["ShowBudgets", "Budgets overview"],
        ["ShowRecurring", "Recurring bills"],
        ["ShowPortfolio", "Portfolio allocation"],
        ["ShowNotifications", "Notification banners"]
    ]
    ctrls := Map()
    y := 34
    for k in keys {
        v := Finance_Setting("Dashboard", k[1], "1")
        ctrls[k[1]] := g_FinanceGui.Add("CheckBox",
            "x12 y" . y . " w480 Checked" . (v = "1" ? "1" : "0"), k[2])
        y += 24
    }
    y += 8
    g_FinanceGui.Add("Text", "x12 y" . y . " w480", "Alerts")
    y += 24
    n1 := g_FinanceGui.Add("CheckBox",
        "x12 y" . y . " w480 Checked" . (Finance_Setting("General", "NotifyBudgetExceeded", "1") = "1" ? "1" : "0"),
        "Budget exceeded")
    y += 24
    n2 := g_FinanceGui.Add("CheckBox",
        "x12 y" . y . " w480 Checked" . (Finance_Setting("General", "NotifyCardHighUsage", "1") = "1" ? "1" : "0"),
        "High credit-card usage")
    y += 32
    g_FinanceGui.Add("Button", "x12 y" . y . " w100 Default", "Save").OnEvent("Click", SaveSettings)
    g_FinanceGui.Add("Button", "x120 y" . y . " w100", "Back").OnEvent("Click", (*) => Finance_ShowMainMenu())
    g_FinanceGui.Add("Button", "x230 y" . y . " w200", "Rebuild balances [Shift+R]").OnEvent("Click", (*) =>
        Finance_OnRebuildBalances())
    y += 36
    g_FinanceGui.SetFont("s9 c555555", "Segoe UI")
    g_FinanceGui.Add("Text", "x12 y" . y . " w480",
        "Rebuild: reset accounts/cards from initial balances, replay all transactions. Esc / Backspace = back")
    g_FinanceGui.OnEvent("Escape", (*) => Finance_ShowMainMenu())
    g_FinanceGui.OnEvent("Close", (*) => Finance_CloseGui())
    Finance_BindHotkeys([
        ["+r", (*) => Finance_OnRebuildBalances()],
        ["Backspace", (*) => Finance_ShowMainMenu()],
        ["Escape", (*) => Finance_ShowMainMenu()]
    ])
    Finance_CenterGui(g_FinanceGui, 510, y + 40)

    SaveSettings(*) {
        for k in keys
            Finance_SetSetting("Dashboard", k[1], ctrls[k[1]].Value ? "1" : "0")
        Finance_SetSetting("General", "NotifyBudgetExceeded", n1.Value ? "1" : "0")
        Finance_SetSetting("General", "NotifyCardHighUsage", n2.Value ? "1" : "0")
        Finance_Notify("Settings saved", 1200, BANNER_ACCENT_SUCCESS)
        Finance_ShowMainMenu()
    }
}

Finance_OnRebuildBalances(*) {
    if (!Finance_Confirm(
        "Reset account balances from initial_balance and card spent from initial_spent, then replay every transaction? This cannot be undone except by Restore from backups.",
        "Rebuild balances"))
        return
    n := Finance_RebuildBalancesFromTransactions()
    Finance_Notify("Rebuilt balances from " . n . " transaction(s)", 2200, BANNER_ACCENT_SUCCESS)
    Finance_ShowMainMenu()
}
