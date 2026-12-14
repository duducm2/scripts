; =============================================================================
; Utils/web_servers_warmup.ahk
; Persistent keep-alive for local web services (prioritize zero cold-start latency):
;   Tasks (:8766), Memory Palace (:8767), Finance dashboard (:8765).
; Started by Act.ahk and/or Utils.ahk. Heartbeats restart any dead process.
; Self-contained — does not #include task/palace/finance launchers (no UIA).
; Does not stop Python servers on exit (Utils reload must not create cold starts).
; =============================================================================
#Requires AutoHotkey v2.0+
#SingleInstance Force

#Include %A_ScriptDir%\..\env.ahk
#Include %A_ScriptDir%\efficiency_flags.ahk
#Include %A_ScriptDir%\..\lib\python_port_runtime.ahk

global WEB_WARMUP_TASK_PORT := 8766
global WEB_WARMUP_PALACE_PORT := 8767
global WEB_WARMUP_FINANCE_PORT := 8765
global WEB_WARMUP_CDP_PORT := 8768
; Heartbeat interval — keep runtimes warm; RAM cost is acceptable.
global WEB_WARMUP_HEARTBEAT_MS := 30000
global WEB_WARMUP_HEALTH_PATHS := Map(
    8766, "/health",
    8767, "/health",
    8765, "/health",
    8768, "/health"
)

WebWarmup_ScriptsRoot() {
    return A_ScriptDir . "\.."
}

WebWarmup_PidPath() {
    return WebWarmup_ScriptsRoot() . "\assets\data\web_servers_warmup.pid"
}

WebWarmup_WriteOwnPid() {
    path := WebWarmup_PidPath()
    WebWarmup_EnsureDir(WebWarmup_ScriptsRoot() . "\assets\data")
    try FileDelete(path)
    catch {
    }
    try FileAppend(String(ProcessExist()), path, "UTF-8")
    catch {
    }
}

WebWarmup_ClearOwnPid() {
    try FileDelete(WebWarmup_PidPath())
    catch {
    }
}

WebWarmup_FindPythonCmd() {
    global EFF_DIRECT_PYTHON_EXE_CACHE
    if (IsSet(EFF_DIRECT_PYTHON_EXE_CACHE) && EFF_DIRECT_PYTHON_EXE_CACHE) {
        direct := Runtime_FindPythonExe()
        if (direct != "")
            return direct
    }
    static cached := ""
    if (cached != "")
        return cached
    candidates := ["py -3", "py", "python3", "python"]
    for c in candidates {
        try {
            ec := RunWait(A_ComSpec . ' /c ' . c . ' -c "print(1)" >nul 2>&1', , "Hide")
            if (ec = 0) {
                cached := c
                return c
            }
        } catch {
        }
    }
    localApps := EnvGet("LOCALAPPDATA")
    explicitPaths := [
        localApps . "\Python\pythoncore-3.14-64\python.exe",
        "C:\Users\fie7ca\AppData\Local\Python\pythoncore-3.14-64\python.exe"
    ]
    for ep in explicitPaths {
        if FileExist(ep) {
            cached := '"' . ep . '"'
            return cached
        }
    }
    pathGlobs := [
        localApps . "\Programs\Python\Python3*\python.exe",
        EnvGet("ProgramFiles") . "\Python3*\python.exe",
        "C:\Python3*\python.exe"
    ]
    for g in pathGlobs {
        loop files g, "F" {
            try {
                ec := RunWait('"' . A_LoopFileFullPath . '" -c "print(1)"', , "Hide")
                if (ec = 0) {
                    cached := '"' . A_LoopFileFullPath . '"'
                    return cached
                }
            } catch {
            }
        }
    }
    return ""
}

WebWarmup_HealthOk(port) {
    global WEB_WARMUP_HEALTH_PATHS
    path := "/health"
    try {
        if (WEB_WARMUP_HEALTH_PATHS.Has(port))
            path := WEB_WARMUP_HEALTH_PATHS[port]
    } catch {
    }
    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        try whr.SetProxy(1)
        whr.Open("GET", "http://127.0.0.1:" . port . path, false)
        whr.SetTimeouts(400, 400, 1200, 1200)
        whr.Send()
        if (whr.Status = 200) {
            if (port = 8768 && InStr(whr.ResponseText, '"stale": true')) {
                try {
                    shut := ComObject("WinHttp.WinHttpRequest.5.1")
                    try shut.SetProxy(1)
                    shut.Open("POST", "http://127.0.0.1:" . port . "/shutdown", false)
                    shut.SetTimeouts(300, 300, 500, 500)
                    shut.Send("{}")
                } catch {
                }
                Sleep 150
                return false
            }
            return true
        }
    } catch {
    }
    ; Finance historically exposed /api/health only.
    if (port = 8765) {
        try {
            whr2 := ComObject("WinHttp.WinHttpRequest.5.1")
            whr2.Open("GET", "http://127.0.0.1:" . port . "/api/health", false)
            whr2.SetTimeouts(400, 400, 1200, 1200)
            whr2.Send()
            return (whr2.Status = 200)
        } catch {
        }
    }
    return false
}

WebWarmup_WaitHealthy(port, deadlineMs := 6000) {
    deadline := A_TickCount + deadlineMs
    while (A_TickCount < deadline) {
        if (WebWarmup_HealthOk(port))
            return true
        Sleep 150
    }
    return WebWarmup_HealthOk(port)
}

WebWarmup_EnsureDir(path) {
    if (path != "" && !DirExist(path))
        DirCreate(path)
}

WebWarmup_TaskEnvFocus() {
    global IS_WORK_ENVIRONMENT
    try {
        if (IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT)
            return "work"
    } catch {
    }
    return "personal"
}

WebWarmup_WriteTaskEnvFocus(dataDir) {
    focus := WebWarmup_TaskEnvFocus()
    path := dataDir . "\environment.txt"
    existing := ""
    try {
        if (FileExist(path))
            existing := Trim(FileRead(path, "UTF-8"), " `t`r`n")
    } catch {
        existing := ""
    }
    if (existing = focus)
        return
    try {
        f := FileOpen(path, "w", "UTF-8-RAW")
        if (f) {
            f.Write(focus)
            f.Close()
        }
    } catch {
    }
}

WebWarmup_StartTaskServer() {
    global WEB_WARMUP_TASK_PORT
    port := WEB_WARMUP_TASK_PORT
    root := WebWarmup_ScriptsRoot()
    dataDir := root . "\tasks\data"
    WebWarmup_EnsureDir(dataDir)
    ; Same work/personal rule as Task_DefaultFilterForEnv. Refresh even if the server is already up.
    WebWarmup_WriteTaskEnvFocus(dataDir)
    if (WebWarmup_HealthOk(port))
        return true
    py := root . "\tasks\python\task_server.py"
    if (!FileExist(py))
        return false
    pyCmd := WebWarmup_FindPythonCmd()
    if (pyCmd = "")
        return false
    WebWarmup_EnsureDir(dataDir . "\attachments")
    cmd := pyCmd . ' -u "' . py . '" --data-dir "' . dataDir . '" --scripts-root "' . root
        . '" --port ' . port
    try Run(cmd, root, "Hide")
    catch {
        return false
    }
    return WebWarmup_WaitHealthy(port)
}

WebWarmup_StartPalaceServer() {
    global WEB_WARMUP_PALACE_PORT
    port := WEB_WARMUP_PALACE_PORT
    if (WebWarmup_HealthOk(port))
        return true
    root := WebWarmup_ScriptsRoot()
    py := root . "\mnemonics\python\palace_server.py"
    if (!FileExist(py))
        return false
    pyCmd := WebWarmup_FindPythonCmd()
    if (pyCmd = "")
        return false
    dataDir := root . "\mnemonics\data"
    outDir := root . "\mnemonics\output"
    studiesRoot := root . "\mnemonics\studies"
    WebWarmup_EnsureDir(dataDir)
    WebWarmup_EnsureDir(outDir)
    cmd := pyCmd . ' -u "' . py . '" --data-dir "' . dataDir . '" --output-dir "' . outDir
        . '" --studies-root "' . studiesRoot . '" --scripts-root "' . root
        . '" --port ' . port
    try Run(cmd, root, "Hide")
    catch {
        return false
    }
    return WebWarmup_WaitHealthy(port)
}

WebWarmup_StartFinanceServer() {
    global WEB_WARMUP_FINANCE_PORT
    port := WEB_WARMUP_FINANCE_PORT
    if (WebWarmup_HealthOk(port))
        return true
    root := WebWarmup_ScriptsRoot()
    py := root . "\finances\python\dashboard_server.py"
    if (!FileExist(py))
        return false
    pyCmd := WebWarmup_FindPythonCmd()
    if (pyCmd = "")
        return false
    dataDir := root . "\finances\data"
    outDir := root . "\finances\output"
    WebWarmup_EnsureDir(dataDir)
    WebWarmup_EnsureDir(outDir)
    ; Ensure a minimal dashboard exists so first open is not blocked on cold generate.
    if (!FileExist(outDir . "\dashboard.html")) {
        chartPy := root . "\finances\python\chart_generator.py"
        if (FileExist(chartPy)) {
            try RunWait(A_ComSpec . ' /c ' . pyCmd . ' "' . chartPy . '" --data-dir "'
                . dataDir . '" --output-dir "' . outDir . '"', root, "Hide")
            catch {
            }
        }
    }
    cmd := pyCmd . ' -u "' . py . '" --data-dir "' . dataDir . '" --output-dir "' . outDir
        . '" --port ' . port
    try Run(cmd, root, "Hide")
    catch {
        return false
    }
    return WebWarmup_WaitHealthy(port)
}

WebWarmup_KillStaleCdpServer() {
    try {
        wmi := ComObjGet("winmgmts:")
        procs := wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE CommandLine LIKE '%ai_companion_cdp_server.py%'")
        for proc in procs {
            try ProcessClose(Integer(proc.ProcessId))
            catch {
            }
        }
    } catch {
    }
}

WebWarmup_StartCdpServer() {
    global WEB_WARMUP_CDP_PORT
    port := WEB_WARMUP_CDP_PORT
    if (WebWarmup_HealthOk(port))
        return true
    root := WebWarmup_ScriptsRoot()
    py := root . "\infra\cdp\ai_companion_cdp_server.py"
    if (!FileExist(py))
        return false
    pyCmd := WebWarmup_FindPythonCmd()
    if (pyCmd = "")
        return false
    WebWarmup_KillStaleCdpServer()
    Sleep 150
    cmd := pyCmd . ' -u "' . py . '"'
    try Run(cmd, root, "Hide")
    catch {
        return false
    }
    return WebWarmup_WaitHealthy(port)
}

WebWarmup_EnsureAll() {
    ; Ctrl+Alt+Win+3 sets this so the heartbeat does not bring the servers back.
    ; Each launcher still starts its own server when you open that app.
    if FileExist(A_Temp "\ahk-web-servers.paused")
        return
    WebWarmup_StartTaskServer()
    WebWarmup_StartPalaceServer()
    WebWarmup_StartFinanceServer()
    WebWarmup_StartCdpServer()
}

WebWarmup_Heartbeat(*) {
    WebWarmup_EnsureAll()
}

WebWarmup_OnExit(*) {
    WebWarmup_ClearOwnPid()
}

WebWarmup_WriteOwnPid()
OnExit(WebWarmup_OnExit)
WebWarmup_EnsureAll()
SetTimer(WebWarmup_Heartbeat, WEB_WARMUP_HEARTBEAT_MS)
; Stay resident — persistent keep-alive (do not ExitApp).
