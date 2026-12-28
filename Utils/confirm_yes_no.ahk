; =============================================================================
; Utils module: confirm_yes_no.ahk
; Language-independent Yes/No confirmation modal wrapper around native MsgBox.
; Guarantees English "&Yes" / "&No" buttons (and Y/N keyboard accelerators)
; even on non-English Windows UI locales (e.g., pt-BR "&Sim" / "&Não"), while
; preserving native #32770 Win32 dialog behavior (AutoSlot, WinExist, Owner,
; Default1/Default2, 0x40000, icons).
; =============================================================================

global g_MsgBoxYesNo_HookStack := []

MsgBoxYesNo(text, title := "", options := "") {
    global g_MsgBoxYesNo_HookStack
    opts := Trim(String(options))
    if (opts = "")
        opts := "YesNo"
    else if !RegExMatch(opts, "i)(?:^|\s)(?:YesNoCancel|YesNo|YNC|YN|Y/N/C|Y/N)(?:\s|$)")
        opts := "YesNo " . opts

    state := { hHook: 0, patched: false }
    cb := CallbackCreate(_MsgBoxYesNo_CallWndRetProc, "Fast", 3)
    tid := DllCall("kernel32\GetCurrentThreadId", "UInt")
    ; WH_CALLWNDPROCRET = 12
    state.hHook := DllCall("user32\SetWindowsHookExW", "Int", 12, "Ptr", cb, "Ptr", 0, "UInt", tid, "Ptr")
    g_MsgBoxYesNo_HookStack.Push(state)

    try {
        return MsgBox(text, title, opts)
    } finally {
        idx := g_MsgBoxYesNo_HookStack.Length
        while (idx >= 1) {
            if (g_MsgBoxYesNo_HookStack[idx] = state) {
                g_MsgBoxYesNo_HookStack.RemoveAt(idx)
                break
            }
            idx -= 1
        }
        if (state.hHook) {
            try DllCall("user32\UnhookWindowsHookEx", "Ptr", state.hHook)
            catch {
            }
            state.hHook := 0
        }
        try CallbackFree(cb)
        catch {
        }
    }
}

_MsgBoxYesNo_CallWndRetProc(nCode, wParam, lParam) {
    global g_MsgBoxYesNo_HookStack
    state := (g_MsgBoxYesNo_HookStack.Length > 0) ? g_MsgBoxYesNo_HookStack[g_MsgBoxYesNo_HookStack.Length] : 0
    hHook := IsObject(state) ? state.hHook : 0

    try {
        if (nCode >= 0 && lParam && IsObject(state) && !state.patched) {
            ; CWPRETSTRUCT: lResult (Ptr), lParam (Ptr), wParam (Ptr), message (UInt), hwnd (Ptr)
            msg := NumGet(lParam, 3 * A_PtrSize, "UInt")
            if (msg = 0x0110) { ; WM_INITDIALOG
                hwnd := NumGet(lParam, 4 * A_PtrSize, "Ptr")
                if (hwnd) {
                    clsBuf := Buffer(32, 0)
                    len := DllCall("user32\GetClassNameW", "Ptr", hwnd, "Ptr", clsBuf.Ptr, "Int", 16, "Int")
                    if (len = 6 && StrGet(clsBuf.Ptr, len, "UTF-16") = "#32770") {
                        hasYes := DllCall("user32\GetDlgItem", "Ptr", hwnd, "Int", 6, "Ptr") ; IDYES
                        hasNo := DllCall("user32\GetDlgItem", "Ptr", hwnd, "Int", 7, "Ptr")  ; IDNO
                        if (hasYes && hasNo) {
                            DllCall("user32\SetDlgItemTextW", "Ptr", hwnd, "Int", 6, "WStr", "&Yes")
                            DllCall("user32\SetDlgItemTextW", "Ptr", hwnd, "Int", 7, "WStr", "&No")
                            if (DllCall("user32\GetDlgItem", "Ptr", hwnd, "Int", 2, "Ptr")) ; IDCANCEL
                                DllCall("user32\SetDlgItemTextW", "Ptr", hwnd, "Int", 2, "WStr", "Cancel")
                            state.patched := true
                            if (state.hHook) {
                                DllCall("user32\UnhookWindowsHookEx", "Ptr", state.hHook)
                                state.hHook := 0
                            }
                        }
                    }
                }
            }
        }
    } catch {
    }

    return DllCall("user32\CallNextHookEx", "Ptr", hHook, "Int", nCode, "UPtr", wParam, "Ptr", lParam, "Ptr")
}
