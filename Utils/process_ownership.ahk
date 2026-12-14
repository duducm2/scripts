; =============================================================================
; Utils module: process_ownership.ahk
; Single-owner hotkey & keyboard-hook governance across processes that
; #include Utils.ahk (AppLaunchers, Shift keys, WindowManagement, Gemini,
; Outlook, Microsoft Teams, Act).
; Controlled by EFF_SINGLE_OWNER_UTILS_HOTKEYS (rollback to false in env.ahk).
; =============================================================================

Utils_IsPrimaryHotkeyOwner() {
    return (A_ScriptName = "AppLaunchers.ahk" || A_ScriptName = "Utils.ahk")
}

Utils_IsShiftKeysProcess() {
    return (A_ScriptName = "Shift keys.ahk" || A_ScriptName = "Utils.ahk")
}

Utils_ShouldSpawnWebWarmup() {
    global EFF_GUARD_WARMUP_SPAWN
    if (!IsSet(EFF_GUARD_WARMUP_SPAWN) || !EFF_GUARD_WARMUP_SPAWN)
        return true
    pidPath := A_ScriptDir . "\assets\data\web_servers_warmup.pid"
    if (!FileExist(pidPath))
        return true
    pid := 0
    try pid := Integer(Trim(FileRead(pidPath, "UTF-8"), " `t`r`n"))
    catch {
        pid := 0
    }
    if (pid > 0 && ProcessExist(pid)) {
        procName := ""
        try procName := StrLower(ProcessGetName(pid))
        catch {
            procName := ""
        }
        if (InStr(procName, "autohotkey"))
            return false
    }
    return true
}

Utils_ConfigureProcessOwnership() {
    global EFF_SINGLE_OWNER_UTILS_HOTKEYS
    if (!IsSet(EFF_SINGLE_OWNER_UTILS_HOTKEYS) || !EFF_SINGLE_OWNER_UTILS_HOTKEYS)
        return

    ; 1. Shift keys.ahk owns Focus Mode (#!+Y), Study Topic / Import (#!+X),
    ;    and Chrome Memory Palace study-link Shift/Alt hotkeys.
    if (!Utils_IsShiftKeysProcess()) {
        for hk in ["#!+Y", "#!+x"] {
            try Hotkey(hk, "Off")
            catch {
            }
        }
        try {
            HotIf("Palace_IsMemoryPalaceChromeActive()")
            for hk in ["+v", "+a", "+f", "!v", "!a", "!f"] {
                try Hotkey(hk, "Off")
                catch {
                }
            }
        } catch {
        } finally {
            try HotIf()
            catch {
            }
        }
    }

    ; 2. AppLaunchers.ahk (or standalone Utils.ahk) owns shared global Utils hotkeys,
    ;    Reading Mode page keys, and the idle global I10 Escape handler.
    if (!Utils_IsPrimaryHotkeyOwner()) {
        globalHotkeys := [
            "*#!+U",
            "*#!+w",
            "#!+l",
            "!PrintScreen",
            "#!+d",
            "#!+Q",
            "#!+Right",
            "#!+Left",
            "#!+Down",
            "#!+Up",
            "#!q",
            "#!m",
            "^!#2",
            "^!#3",
            "^!#5",
            "#!+c",
            "^!#8",
            "#!+o",
            "$#^!m"
        ]
        for hk in globalHotkeys {
            try Hotkey(hk, "Off")
            catch {
            }
        }
        try {
            HotIf("ReadingMode_IsActive()")
            for hk in ["Left", "Right"] {
                try Hotkey(hk, "Off")
                catch {
                }
            }
        } catch {
        } finally {
            try HotIf()
            catch {
            }
        }
        try Utils_EnsureGlobalEscapeHotkey()
        catch {
        }
    }
}
