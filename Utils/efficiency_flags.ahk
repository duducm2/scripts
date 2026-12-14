; =============================================================================
; Utils module: efficiency_flags.ahk
; Centralized rollback switches for the 2026-12 Efficiency Rollout.
; Any flag can be overridden in local env.ahk BEFORE #include Utils.ahk to
; restore the verbatim legacy code path immediately without reverting commits.
; =============================================================================

if !IsSet(EFF_SINGLE_OWNER_UTILS_HOTKEYS)
    global EFF_SINGLE_OWNER_UTILS_HOTKEYS := true

if !IsSet(EFF_GUARD_WARMUP_SPAWN)
    global EFF_GUARD_WARMUP_SPAWN := true

if !IsSet(EFF_CACHE_FILE_DIALOG_HOTIF)
    global EFF_CACHE_FILE_DIALOG_HOTIF := true

if !IsSet(EFF_OUTLOOK_HOTIF_DEDUP)
    global EFF_OUTLOOK_HOTIF_DEDUP := true

if !IsSet(EFF_MOBILLS_FOCUS_CACHE)
    global EFF_MOBILLS_FOCUS_CACHE := true

if !IsSet(EFF_WIN32_PORT_PID_PROBE)
    global EFF_WIN32_PORT_PID_PROBE := true

if !IsSet(EFF_DIRECT_PYTHON_EXE_CACHE)
    global EFF_DIRECT_PYTHON_EXE_CACHE := true

if !IsSet(EFF_EXPLORER_SINGLE_ITEMSVIEW_LOOKUP)
    global EFF_EXPLORER_SINGLE_ITEMSVIEW_LOOKUP := true

if !IsSet(EFF_CDP_REUSE_WINHTTP_AND_KEEPALIVE)
    global EFF_CDP_REUSE_WINHTTP_AND_KEEPALIVE := true

if !IsSet(EFF_GATE_AGENT_DEBUG_IO)
    global EFF_GATE_AGENT_DEBUG_IO := true

if !IsSet(EFF_UIA_BULK_CACHE_REQUEST)
    global EFF_UIA_BULK_CACHE_REQUEST := true
