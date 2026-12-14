; =============================================================================
; Lib module: python_port_runtime.ahk
; Zero-subprocess Win32 TCP listener PID lookup (<0.1ms via iphlpapi) and
; unified direct python.exe discovery (eliminates cmd.exe/netstat spawns and
; resident py.exe wrapper processes).
; =============================================================================

global g_RuntimePythonExe := ""

Runtime_ClearPythonExeCache() {
    global g_RuntimePythonExe
    g_RuntimePythonExe := ""
}

; Sub-millisecond (<0.1ms) Win32 TCP listener PID lookup (IPv4 + IPv6 fallback).
; Returns owning PID (> 0) if port is in LISTENING state, else 0.
Runtime_QueryListeningPortPid(port) {
    try port := Integer(port)
    catch {
        return 0
    }
    if (port <= 0 || port > 65535)
        return 0

    ; 1. IPv4 listener table: AF_INET = 2, TCP_TABLE_OWNER_PID_LISTENER = 3
    try {
        size := 0
        DllCall("iphlpapi\GetExtendedTcpTable", "Ptr", 0, "UInt*", &size, "Int", 0, "UInt", 2, "Int", 3, "UInt", 0, "UInt")
        if (size > 0) {
            buf := Buffer(size, 0)
            if (DllCall("iphlpapi\GetExtendedTcpTable", "Ptr", buf, "UInt*", &size, "Int", 0, "UInt", 2, "Int", 3, "UInt", 0, "UInt") = 0) {
                numEntries := NumGet(buf, 0, "UInt")
                loop numEntries {
                    offset := 4 + (A_Index - 1) * 24
                    if (offset + 24 > size)
                        break
                    rawPort := NumGet(buf, offset + 8, "UInt")
                    localPort := ((rawPort & 0xFF) << 8) | ((rawPort >> 8) & 0xFF)
                    if (localPort = port) {
                        owningPid := NumGet(buf, offset + 20, "UInt")
                        if (owningPid > 0)
                            return owningPid
                    }
                }
            }
        }
    } catch {
    }

    ; 2. IPv6 listener table fallback: AF_INET6 = 23, TCP_TABLE_OWNER_PID_LISTENER = 3
    ; MIB_TCP6ROW_OWNER_PID is 56 bytes (ucLocalAddr[16], dwLocalScopeId, dwLocalPort, ucRemoteAddr[16], dwRemoteScopeId, dwRemotePort, dwState, dwOwningPid)
    try {
        size6 := 0
        DllCall("iphlpapi\GetExtendedTcpTable", "Ptr", 0, "UInt*", &size6, "Int", 0, "UInt", 23, "Int", 3, "UInt", 0, "UInt")
        if (size6 > 0) {
            buf6 := Buffer(size6, 0)
            if (DllCall("iphlpapi\GetExtendedTcpTable", "Ptr", buf6, "UInt*", &size6, "Int", 0, "UInt", 23, "Int", 3, "UInt", 0, "UInt") = 0) {
                numEntries6 := NumGet(buf6, 0, "UInt")
                loop numEntries6 {
                    offset6 := 4 + (A_Index - 1) * 56
                    if (offset6 + 56 > size6)
                        break
                    rawPort6 := NumGet(buf6, offset6 + 20, "UInt")
                    localPort6 := ((rawPort6 & 0xFF) << 8) | ((rawPort6 >> 8) & 0xFF)
                    if (localPort6 = port) {
                        owningPid6 := NumGet(buf6, offset6 + 52, "UInt")
                        if (owningPid6 > 0)
                            return owningPid6
                    }
                }
            }
        }
    } catch {
    }

    return 0
}

; Resolve a direct quoted python.exe command string before falling back to py launcher,
; avoiding extra ~15MB resident py.exe wrapper processes and cmd.exe discovery spawns.
Runtime_FindPythonExe(forceRefresh := false) {
    global g_RuntimePythonExe, ENV_PYTHON_EXE
    if (!forceRefresh && g_RuntimePythonExe != "")
        return g_RuntimePythonExe

    ; 1. Explicit env.ahk override if provided
    try {
        if (IsSet(ENV_PYTHON_EXE) && Trim(ENV_PYTHON_EXE) != "") {
            cleanOverride := Trim(ENV_PYTHON_EXE, ' "')
            if (FileExist(cleanOverride)) {
                g_RuntimePythonExe := '"' . cleanOverride . '"'
                return g_RuntimePythonExe
            }
        }
    } catch {
    }

    ; 2. Fast filesystem scan for direct python.exe installations (newest first).
    ; Note: Win32 FindFirstFileW only expands wildcards in the leaf segment, so enumerate
    ; matching version directories ("D") first, then check child "\python.exe".
    localApps := EnvGet("LOCALAPPDATA")
    progFiles := EnvGet("ProgramFiles")
    foundPaths := []
    dirPatterns := [
        localApps . "\Python\pythoncore-*",
        localApps . "\Programs\Python\Python3*",
        progFiles . "\Python3*",
        "C:\Python3*"
    ]
    for pat in dirPatterns {
        try {
            loop files pat, "D" {
                exePath := A_LoopFileFullPath . "\python.exe"
                if (FileExist(exePath))
                    foundPaths.Push(exePath)
            }
        } catch {
        }
    }

    ; Reverse-iterate within each tier so higher minor versions (e.g. Python314 > Python312) win
    idx := foundPaths.Length
    while (idx >= 1) {
        candidate := foundPaths[idx]
        idx--
        try {
            if (RunWait('"' . candidate . '" -B -c "print(1)"', , "Hide") = 0) {
                g_RuntimePythonExe := '"' . candidate . '"'
                return g_RuntimePythonExe
            }
        } catch {
        }
    }

    ; 3. PATH / py launcher fallback when Python is installed in a non-standard location
    for c in ["python3", "python", "py -3", "py"] {
        try {
            if (RunWait(A_ComSpec . ' /c ' . c . ' -B -c "print(1)" >nul 2>&1', , "Hide") = 0) {
                g_RuntimePythonExe := c
                return c
            }
        } catch {
        }
    }

    g_RuntimePythonExe := ""
    return ""
}
