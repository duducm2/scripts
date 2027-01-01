; =============================================================================
; Utils module: act_repos_sync.ahk
; Fault-isolated startup repository sync module for Act.ahk.
;
; Reads enabled repositories for the current environment from
; assets\data\git_push_repos.ini (managed via Win+Alt+Shift+W -> [Y]),
; runs the exact same stash -> fetch -> pull -> stash-pop flow as editor
; Alt+S (infra\tools\Editor-GitStashFetchPull.ps1), isolates errors per repo
; and at the module level so Act.ahk never breaks, and shows a static summary
; log modal with an OK button when Act finishes.
;
; Thin-bootstrap safe: NO full Utils.ahk dependencies, NO Hotkey(), NO #HotIf,
; NO Yes/No MsgBox(). Assumes env.ahk, Utils\git_cli.ahk,
; Utils\standard_loading_bar.ahk, and Utils\git_push_repos_data.ahk are loaded.
; =============================================================================

global ACT_REPOS_SYNC_STEP_TIMEOUT_SEC := 180
global ACT_REPOS_SYNC_OUTER_TIMEOUT_MS := 600000
global g_ActReposSyncModalGui := 0

ActReposSync_Timestamp() {
    return Format("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}",
        A_YYYY, A_MM, A_DD, A_Hour, A_Min, A_Sec)
}

ActReposSync_ReportStatus(onStatus, text) {
    if (onStatus != "") {
        try onStatus(text)
        catch {
        }
    }
}

ActReposSync_PsQuote(s) {
    return "'" . StrReplace(s, "'", "''") . "'"
}

; Hidden powershell -File runner for Editor-GitStashFetchPull.ps1.
; Uses single-string ArgumentList (array form splits paths with spaces),
; WorkingDirectory = A_Temp (never locks repoDir during stash/pop),
; and double WaitForExit() so ExitCode is never null (-196608).
ActReposSync_BuildRunnerScript(flowPs1Path, repoDir, resultPath, timeoutSec, outerTimeoutMs, stashMsg := "") {
    arg := "-NoProfile -ExecutionPolicy Bypass -File `"" . flowPs1Path
        . "`" -RepoDir `"" . repoDir
        . "`" -ResultPath `"" . resultPath
        . "`" -TimeoutSec " . timeoutSec
    if (stashMsg != "")
        arg .= " -StashMessage `"" . stashMsg . "`""
    return "$ErrorActionPreference='Stop';"
        . "$arg=" . ActReposSync_PsQuote(arg) ";"
        . "$p=Start-Process -FilePath 'powershell.exe' -ArgumentList $arg -WorkingDirectory " . ActReposSync_PsQuote(A_Temp)
        . " -PassThru -WindowStyle Hidden;"
        . "if(-not $p.WaitForExit([int]" . outerTimeoutMs . ")){try{$p.Kill()}catch{}; exit 124};"
        . "$p.WaitForExit()|Out-Null;"
        . "if($null -eq $p.ExitCode){exit 1};"
        . "exit $p.ExitCode"
}

; UTF-16LE base64 for powershell -EncodedCommand. Drops trailing null.
ActReposSync_EncodePsCommand(script) {
    bytes := StrPut(script, "UTF-16")
    if (bytes <= 2)
        return ""
    buf := Buffer(bytes)
    StrPut(script, buf, "UTF-16")
    payload := bytes - 2
    flags := 0x40000001  ; CRYPT_STRING_BASE64 | CRYPT_STRING_NOCRLF
    chars := 0
    if !DllCall("crypt32\CryptBinaryToStringW", "Ptr", buf.Ptr, "UInt", payload, "UInt", flags, "Ptr", 0, "UInt*", &chars)
        return ""
    out := Buffer(chars * 2)
    if !DllCall("crypt32\CryptBinaryToStringW", "Ptr", buf.Ptr, "UInt", payload, "UInt", flags, "Ptr", out.Ptr, "UInt*", &chars)
        return ""
    return Trim(StrGet(out, "UTF-16"), "`r`n `t")
}

ActReposSync_JsonBoolField(raw, key) {
    pattern := '"' . key . '"\s*:\s*(true|false)'
    if RegExMatch(raw, pattern, &m)
        return (StrLower(m[1]) = "true")
    return false
}

ActReposSync_JsonStringField(raw, key) {
    if !RegExMatch(raw, '"' . key . '"\s*:\s*"', &m)
        return ""
    i := m.Pos + m.Len
    totalLen := StrLen(raw)
    out := ""
    while (i <= totalLen) {
        ch := SubStr(raw, i, 1)
        if (ch = "\") {
            if (i >= totalLen)
                break
            n := SubStr(raw, i + 1, 1)
            if (n = "n") {
                out .= "`n"
                i += 2
            } else if (n = "r") {
                out .= "`r"
                i += 2
            } else if (n = "t") {
                out .= "`t"
                i += 2
            } else if (n = "b") {
                out .= Chr(8)
                i += 2
            } else if (n = "f") {
                out .= Chr(12)
                i += 2
            } else if (n = '"') {
                out .= '"'
                i += 2
            } else if (n = "\") {
                out .= "\"
                i += 2
            } else if (n = "/") {
                out .= "/"
                i += 2
            } else if (n = "u" && i + 5 <= totalLen) {
                hex := SubStr(raw, i + 2, 4)
                if RegExMatch(hex, "^[0-9A-Fa-f]{4}$") {
                    out .= Chr(Integer("0x" . hex))
                    i += 6
                } else {
                    out .= n
                    i += 2
                }
            } else {
                out .= n
                i += 2
            }
            continue
        }
        if (ch = '"')
            break
        out .= ch
        i += 1
    }
    return out
}

ActReposSync_ParseResultJson(raw) {
    parsed := {
        hasJson: false,
        ok: false,
        didStash: false,
        pulledUpdated: false,
        stashRestoredOnError: false,
        stashPopWarning: false,
        failedStep: "",
        error: "",
        upstream: "",
        stashRef: ""
    }
    t := Trim(StrReplace(StrReplace(String(raw), Chr(0), ""), Chr(65279), ""), "`r`n `t")
    if (t = "" || SubStr(t, 1, 1) != "{")
        return parsed
    parsed.hasJson := true
    parsed.ok := ActReposSync_JsonBoolField(t, "ok")
    parsed.didStash := ActReposSync_JsonBoolField(t, "didStash")
    parsed.pulledUpdated := ActReposSync_JsonBoolField(t, "pulledUpdated")
    parsed.stashRestoredOnError := ActReposSync_JsonBoolField(t, "stashRestoredOnError")
    parsed.stashPopWarning := ActReposSync_JsonBoolField(t, "stashPopWarning")
    parsed.failedStep := ActReposSync_JsonStringField(t, "failedStep")
    parsed.error := ActReposSync_JsonStringField(t, "error")
    parsed.upstream := ActReposSync_JsonStringField(t, "upstream")
    parsed.stashRef := ActReposSync_JsonStringField(t, "stashRef")
    return parsed
}

ActReposSync_FindStashRefByTag(repoDir, stashTag) {
    if (stashTag = "")
        return ""
    res := GitCli_Run(repoDir, "stash list", 15000)
    if (res.exitCode != 0 || res.stdout = "")
        return ""
    for line in StrSplit(res.stdout, "`n", "`r") {
        if (InStr(line, stashTag) && RegExMatch(line, "^(stash@\{\d+\}):", &m))
            return m[1]
    }
    return ""
}

; External zero-data-loss safety net for aborted / killed / timed-out stash runs.
; Applies the exact tagged stash first and drops ONLY after git stash apply exits 0.
ActReposSync_EnsureStashRestored(repoDir, stashTag) {
    ref := ActReposSync_FindStashRefByTag(repoDir, stashTag)
    if (ref = "")
        return { found: false, restored: false, stashRef: "", error: "" }

    ; Wait briefly for index.lock to clear after a killed child process.
    gitDir := GitCli_CaptureStdout(repoDir, "rev-parse --absolute-git-dir", 10000)
    if (gitDir != "") {
        lockPath := RTrim(gitDir, "\/") . "\index.lock"
        deadline := A_TickCount + 10000
        while (FileExist(lockPath) && A_TickCount < deadline)
            Sleep 250
    }

    ; Abort any half-finished rebase before re-applying the stash.
    for rebaseRef in ["REBASE_HEAD", "REBASE_MERGE", "REBASE_APPLY"] {
        chk := GitCli_Run(repoDir, "rev-parse -q --verify " . rebaseRef, 10000)
        if (chk.exitCode = 0) {
            GitCli_Run(repoDir, "rebase --abort", 30000)
            break
        }
    }

    applyRes := GitCli_Run(repoDir, "stash apply " . ref, 60000)
    if (applyRes.exitCode = 0) {
        dropRef := ActReposSync_FindStashRefByTag(repoDir, stashTag)
        if (dropRef != "")
            GitCli_Run(repoDir, "stash drop " . dropRef, 30000)
        return { found: true, restored: true, stashRef: "", error: "" }
    }

    ; NEVER drop the stash when apply fails.
    errText := (applyRes.stderr != "") ? applyRes.stderr : applyRes.stdout
    return { found: true, restored: false, stashRef: ref, error: errText }
}

ActReposSync_RunOneRepo(flowPs1Path, repoDir, timeoutSec := 180, outerTimeoutMs := 600000) {
    cleanRepo := (StrLen(repoDir) > 3) ? RTrim(repoDir, "\/") : repoDir
    resultPath := A_Temp . "\act-repo-sync-" . A_TickCount . "-" . Random(1000, 9999) . ".json"
    stashTag := "act-sync-" . A_TickCount . "-" . Random(100000, 999999)
    try FileDelete(resultPath)
    catch {
    }

    raw := ""
    exitCode := 1
    try {
        ps := ActReposSync_BuildRunnerScript(flowPs1Path, cleanRepo, resultPath, timeoutSec, outerTimeoutMs, stashTag)
        encoded := ActReposSync_EncodePsCommand(ps)
        if (encoded = "") {
            return {
                ok: false,
                exitCode: 1,
                didStash: false,
                pulledUpdated: false,
                stashRestoredOnError: false,
                stashPopWarning: false,
                failedStep: "Process",
                error: "Could not encode the stash/pull PowerShell command.",
                upstream: "",
                stashRef: ""
            }
        }
        try {
            exitCode := RunWait("powershell.exe -NoProfile -ExecutionPolicy Bypass -EncodedCommand " . encoded,
                A_Temp, "Hide")
        } catch as e {
            return {
                ok: false,
                exitCode: 1,
                didStash: false,
                pulledUpdated: false,
                stashRestoredOnError: false,
                stashPopWarning: false,
                failedStep: "Process",
                error: "Failed to start stash/pull runner: " . e.Message,
                upstream: "",
                stashRef: ""
            }
        }
        try {
            if FileExist(resultPath)
                raw := FileRead(resultPath, "UTF-8")
        } catch {
            raw := ""
        }
    } finally {
        try FileDelete(resultPath)
        catch {
        }
    }

    parsed := ActReposSync_ParseResultJson(raw)
    if (exitCode = 0 && parsed.ok) {
        return {
            ok: true,
            exitCode: 0,
            didStash: parsed.didStash,
            pulledUpdated: parsed.pulledUpdated,
            stashRestoredOnError: parsed.stashRestoredOnError,
            stashPopWarning: parsed.stashPopWarning,
            failedStep: "",
            error: "",
            upstream: parsed.upstream,
            stashRef: ""
        }
    }

    stashRestored := parsed.stashRestoredOnError
    stashWarn := parsed.stashPopWarning
    stashRef := parsed.stashRef

    ; External safety net: if the child failed or was killed before restoring our tagged stash
    ; (skip StashPop so we never double-apply on top of conflict markers), apply it back safely.
    if (parsed.failedStep != "StashPop") {
        recovery := ActReposSync_EnsureStashRestored(cleanRepo, stashTag)
        if (recovery.found) {
            if (recovery.restored) {
                stashRestored := true
                stashWarn := false
                stashRef := ""
            } else {
                stashRestored := false
                stashWarn := true
                stashRef := recovery.stashRef
            }
        }
    }

    if (exitCode = 124) {
        return {
            ok: false,
            exitCode: 124,
            didStash: parsed.didStash,
            pulledUpdated: false,
            stashRestoredOnError: stashRestored,
            stashPopWarning: stashWarn,
            failedStep: "Timeout",
            error: "Timed out waiting for git (possible credential prompt or network/proxy block).",
            upstream: parsed.upstream,
            stashRef: stashRef
        }
    }

    failedStep := (parsed.failedStep != "") ? parsed.failedStep : "Process"
    errText := (parsed.error != "")
        ? parsed.error
        : ("Stash/pull runner failed (exit code " . exitCode . ").")
    return {
        ok: false,
        exitCode: exitCode,
        didStash: parsed.didStash,
        pulledUpdated: false,
        stashRestoredOnError: stashRestored,
        stashPopWarning: stashWarn,
        failedStep: failedStep,
        error: errText,
        upstream: parsed.upstream,
        stashRef: stashRef
    }
}

; True when the repo has at least one configured remote (e.g. origin).
; False only when `git remote` succeeds with empty output (local-only repo).
ActReposSync_HasAnyRemote(repoDir) {
    r := GitCli_Run(repoDir, "remote", 15000)
    if (r.exitCode != 0)
        return true  ; let normal sync surface any real git/repo error
    return (Trim(r.stdout, " `t`r`n") != "")
}

; Core fault-isolated runner for all enabled repositories in git_push_repos.ini
; Never throws and never calls ExitApp.
ActReposSync_Run(onStatus := "", reposOverride := "", flowPs1Override := "", outerTimeoutMsOverride := 0) {
    global ACT_REPOS_SYNC_STEP_TIMEOUT_SEC, ACT_REPOS_SYNC_OUTER_TIMEOUT_MS
    effectiveOuterMs := (outerTimeoutMsOverride > 0) ? outerTimeoutMsOverride : ACT_REPOS_SYNC_OUTER_TIMEOUT_MS
    report := {
        ok: true,
        envName: "Personal",
        finishedAt: "",
        totalConfigured: 0,
        totalActive: 0,
        updatedCount: 0,
        upToDateCount: 0,
        alertCount: 0,
        failedCount: 0,
        skippedDupCount: 0,
        moduleError: "",
        items: []
    }
    tempFlowPs1 := ""
    copiedTemp := false

    try {
        report.envName := GitPushRepos_IsWorkEnv() ? "Work" : "Personal"
        flowPs1 := (flowPs1Override != "")
            ? flowPs1Override
            : (A_ScriptDir . "\infra\tools\Editor-GitStashFetchPull.ps1")
        if (!FileExist(flowPs1)) {
            report.ok := false
            report.moduleError := "Editor-GitStashFetchPull.ps1 not found: " . flowPs1
            return report
        }

        allRepos := IsObject(reposOverride) ? reposOverride : GitPushRepos_Load(true)
        targets := GitPushRepos_ActiveForCurrentEnv(allRepos)
        report.totalConfigured := allRepos.Length
        report.totalActive := targets.Length

        if (targets.Length = 0)
            return report

        tempFlowPs1 := A_Temp . "\act-repos-sync-flow-" . A_TickCount . "-" . Random(1000, 9999) . ".ps1"
        try {
            FileCopy(flowPs1, tempFlowPs1, 1)
            copiedTemp := true
        } catch {
            tempFlowPs1 := flowPs1
            copiedTemp := false
        }

        seenTops := Map()
        isWork := GitPushRepos_IsWorkEnv()

        for idx, entry in targets {
            label := "Repo " . idx
            rawPath := ""
            try {
                if (IsObject(entry) && entry.HasProp("name") && Trim(entry.name) != "")
                    label := Trim(entry.name)
                rawPath := GitPushRepos_EnvPath(entry, isWork)
                ActReposSync_ReportStatus(onStatus,
                    "⏳ [" . idx . "/" . targets.Length . "] Stash & pull: " . label . "…")

                if (rawPath = "" || !DirExist(rawPath)) {
                    report.alertCount += 1
                    report.items.Push({
                        name: label,
                        path: rawPath,
                        ok: true,
                        warn: true,
                        warnKind: "missing",
                        status: "Skipped (folder not found on this PC)",
                        detail: "Directory not found on this computer — skipped.",
                        note: "Not an error — manage repos in Win+Alt+Shift+W → [Y].",
                        didStash: false,
                        pulledUpdated: false,
                        failedStep: ""
                    })
                    continue
                }

                repoTop := GitCli_RevParseTopLevel(rawPath)
                if (repoTop = "") {
                    report.items.Push({
                        name: label,
                        path: rawPath,
                        ok: false,
                        status: "Not a git repository",
                        detail: "Folder exists but git could not resolve a repository root.",
                        note: "",
                        didStash: false,
                        pulledUpdated: false,
                        failedStep: "Repo"
                    })
                    report.failedCount += 1
                    report.ok := false
                    continue
                }

                topKey := GitPushRepos_NormalizePathKey(repoTop)
                if (seenTops.Has(topKey)) {
                    report.skippedDupCount += 1
                    continue
                }
                seenTops[topKey] := true

                if (!ActReposSync_HasAnyRemote(repoTop)) {
                    report.alertCount += 1
                    report.items.Push({
                        name: label,
                        path: repoTop,
                        ok: true,
                        warn: true,
                        warnKind: "no_remote",
                        status: "Skipped pull (no remote repository)",
                        detail: "This repository has no remote configured, so there is nothing to pull.",
                        note: "Not an error — configure a remote with: git remote add origin <url>",
                        didStash: false,
                        pulledUpdated: false,
                        failedStep: ""
                    })
                    continue
                }

                one := ActReposSync_RunOneRepo(tempFlowPs1, repoTop,
                    ACT_REPOS_SYNC_STEP_TIMEOUT_SEC, effectiveOuterMs)

                if (one.ok) {
                    if (one.pulledUpdated) {
                        report.updatedCount += 1
                        statusText := one.didStash
                            ? "Updated (pulled new changes, stash applied)"
                            : "Updated (pulled new changes)"
                    } else {
                        report.upToDateCount += 1
                        statusText := one.didStash
                            ? "Up to date (local changes preserved via stash)"
                            : "Up to date (clean)"
                    }
                    report.items.Push({
                        name: label,
                        path: repoTop,
                        ok: true,
                        status: statusText,
                        detail: "",
                        note: "",
                        didStash: one.didStash,
                        pulledUpdated: one.pulledUpdated,
                        failedStep: ""
                    })
                } else {
                    report.failedCount += 1
                    report.ok := false
                    if (one.exitCode = 124)
                        statusText := "Timed out"
                    else if (one.failedStep != "")
                        statusText := "Failed at " . one.failedStep
                    else
                        statusText := "Failed"

                    noteText := ""
                    if (one.stashRestoredOnError)
                        noteText := "No data lost — local changes were automatically restored via stash apply."
                    else if (one.stashPopWarning) {
                        refLabel := (one.HasProp("stashRef") && one.stashRef != "") ? one.stashRef : "git stash list"
                        noteText := "⚠ No data lost — your local changes are safely kept in " . refLabel . " (run: git stash apply " . refLabel . ")."
                    }

                    report.items.Push({
                        name: label,
                        path: repoTop,
                        ok: false,
                        status: statusText,
                        detail: one.error,
                        note: noteText,
                        didStash: one.didStash,
                        pulledUpdated: false,
                        failedStep: one.failedStep
                    })
                }
            } catch as repoErr {
                report.failedCount += 1
                report.ok := false
                report.items.Push({
                    name: label,
                    path: rawPath,
                    ok: false,
                    status: "Unexpected error",
                    detail: repoErr.Message,
                    note: "",
                    didStash: false,
                    pulledUpdated: false,
                    failedStep: "Unexpected"
                })
            }
        }
    } catch as e {
        report.ok := false
        report.moduleError := e.Message
    } finally {
        if (copiedTemp && tempFlowPs1 != "") {
            try FileDelete(tempFlowPs1)
            catch {
            }
        }
        report.finishedAt := ActReposSync_Timestamp()
    }

    return report
}

ActReposSync_NormalizeCrlf(s) {
    t := StrReplace(StrReplace(String(s), "`r`n", "`n"), "`r", "`n")
    return StrReplace(t, "`n", "`r`n")
}

ActReposSync_FormatReport(report, actMeta := "") {
    hasModuleErr := (report.HasProp("moduleError") && report.moduleError != "")
    totalItems := (IsObject(report) && report.HasProp("items")) ? report.items.Length : 0
    failedCount := report.HasProp("failedCount") ? report.failedCount : 0
    updatedCount := report.HasProp("updatedCount") ? report.updatedCount : 0
    upToDateCount := report.HasProp("upToDateCount") ? report.upToDateCount : 0
    alertCount := report.HasProp("alertCount") ? report.alertCount : 0
    envName := report.HasProp("envName") ? report.envName : ""
    finishedAt := report.HasProp("finishedAt") ? report.finishedAt : ActReposSync_Timestamp()
    prefix := (IsObject(actMeta) && actMeta.HasProp("headlinePrefix") && actMeta.headlinePrefix != "")
        ? actMeta.headlinePrefix
        : "Act finished"
    updatedLabel := (IsObject(actMeta) && actMeta.HasProp("updatedLabel") && actMeta.updatedLabel != "")
        ? actMeta.updatedLabel
        : "Updated"
    upToDateLabel := (IsObject(actMeta) && actMeta.HasProp("upToDateLabel") && actMeta.upToDateLabel != "")
        ? actMeta.upToDateLabel
        : "Up to date"
    alertLabel := (IsObject(actMeta) && actMeta.HasProp("alertLabel") && actMeta.alertLabel != "")
        ? actMeta.alertLabel
        : "Warnings"
    successVerb := (IsObject(actMeta) && actMeta.HasProp("successVerb") && actMeta.successVerb != "")
        ? actMeta.successVerb
        : "synced"
    footerNote := (IsObject(actMeta) && actMeta.HasProp("footerNote") && actMeta.footerNote != "")
        ? actMeta.footerNote
        : ""
    moduleErrorTitle := (IsObject(actMeta) && actMeta.HasProp("moduleErrorTitle") && actMeta.moduleErrorTitle != "")
        ? actMeta.moduleErrorTitle
        : "Repo sync module error"
    isActContext := (prefix = "Act finished")

    if (!report.ok || failedCount > 0 || hasModuleErr)
        accent := BANNER_ACCENT_ERROR
    else if (totalItems = 0)
        accent := BANNER_ACCENT_INFO
    else
        accent := BANNER_ACCENT_SUCCESS

    if (hasModuleErr) {
        headline := "❌ " . prefix . " — " . moduleErrorTitle
    } else if (failedCount > 0) {
        headline := "❌ " . prefix . " — " . failedCount . " of " . totalItems
            . (totalItems = 1 ? " repo" : " repos") . " failed"
        if (alertCount > 0)
            headline .= " (" . alertCount . (alertCount = 1 ? " warning)" : " warnings)")
    } else if (totalItems = 0) {
        headline := "ℹ " . prefix . " — No active push repos configured"
    } else if (alertCount > 0) {
        headline := "✅ " . prefix
    } else {
        headline := "✅ " . prefix . " — All " . totalItems
            . (totalItems = 1 ? " repo " : " repos ") . successVerb
    }

    subtitle := envName
        . "  ·  " . updatedLabel . ": " . updatedCount
        . "  ·  " . upToDateLabel . ": " . upToDateCount
    if (alertCount > 0)
        subtitle .= "  ·  " . alertLabel . ": " . alertCount
    subtitle .= "  ·  Failed: " . failedCount
        . "  ·  " . finishedAt
    if (IsObject(actMeta) && actMeta.HasProp("clipAngelOk") && !actMeta.clipAngelOk)
        subtitle .= "  ·  ⚠ Clip Angel check failed"

    lines := []
    if (hasModuleErr) {
        lines.Push("❌ Error: " . report.moduleError)
        if (footerNote != "") {
            lines.Push("")
            lines.Push(footerNote)
        } else if (isActContext) {
            lines.Push("")
            lines.Push("Other Act startup tasks continued normally.")
        }
    } else if (totalItems = 0) {
        lines.Push("No enabled repositories found for " . envName . " in assets\data\git_push_repos.ini")
        lines.Push("(manage via Win+Alt+Shift+W → [Y]).")
    } else {
        for i, item in report.items {
            if (i > 1)
                lines.Push("")
            isWarn := item.ok && item.HasProp("warn") && item.warn
            icon := !item.ok ? "❌" : (isWarn ? "⚠" : "✅")
            lines.Push("[" . i . "/" . totalItems . "] " . icon . " " . item.name)
            lines.Push("      Status: " . item.status)
            if (item.HasProp("detail") && item.detail != "") {
                detailStr := StrReplace(StrReplace(String(item.detail), "`r`n", "`n"), "`r", "`n")
                detailLines := StrSplit(detailStr, "`n")
                detailLbl := isWarn ? "      Warning: " : "      Error:   "
                for di, dl in detailLines {
                    prefixLine := (di = 1) ? detailLbl : "               "
                    lines.Push(prefixLine . dl)
                }
            }
            if (item.HasProp("note") && item.note != "")
                lines.Push("      Note:   " . item.note)
            if (item.HasProp("path") && item.path != "")
                lines.Push("      Path:   " . item.path)
        }
        if (failedCount > 0) {
            lines.Push("")
            if (footerNote != "")
                lines.Push(footerNote)
            else if (isActContext)
                lines.Push("Other Act startup steps continued normally. Manage repos in Win+Alt+Shift+W → [Y].")
            else
                lines.Push("Manage repos in Win+Alt+Shift+W → [Y].")
        }
    }

    logText := ""
    for i, lineText in lines {
        if (i > 1)
            logText .= "`r`n"
        logText .= lineText
    }
    logText := ActReposSync_NormalizeCrlf(logText)

    return {
        headline: headline,
        subtitle: subtitle,
        accent: accent,
        logText: logText
    }
}

ActReposSync_EstimateLogHeight(logText) {
    visualLines := 0
    for line in StrSplit(logText, "`n", "`r") {
        len := StrLen(line)
        visualLines += (len <= 0) ? 1 : Ceil(len / 78)
    }
    return Max(140, Min(380, visualLines * 19 + 24))
}

; Static summary log modal. Never auto-closes unless autoCloseMs > 0 is explicitly passed.
; Pass waitClose := false for non-blocking display inside resident hotkey hosts (e.g. #!+W [J]).
ActReposSync_ShowSummaryModal(report, actMeta := "", autoCloseMs := 0, waitClose := true) {
    global g_ActReposSyncModalGui
    fmt := ActReposSync_FormatReport(report, actMeta)
    title := (IsObject(actMeta) && actMeta.HasProp("title") && actMeta.title != "")
        ? actMeta.title
        : "Act — Startup Repo Sync Log"

    try {
        if (IsObject(g_ActReposSyncModalGui)) {
            try g_ActReposSyncModalGui.Destroy()
            catch {
            }
            g_ActReposSyncModalGui := 0
        }

        GetActiveMonitorWorkArea_StandardBar(&ml, &mt, &mr, &mb)
        monW := mr - ml
        monH := mb - mt
        innerW := Min(680, Max(420, monW - 100))
        totalW := innerW + 40

        logH := ActReposSync_EstimateLogHeight(fmt.logText)
        maxLogH := Max(120, monH - 240)
        if (logH > maxLogH)
            logH := maxLogH

        modalGui := Gui("+AlwaysOnTop -MinimizeBox +ToolWindow", title)
        g_ActReposSyncModalGui := modalGui
        modalGui.BackColor := "1E1E2E"
        modalGui.MarginX := 0
        modalGui.MarginY := 0

        ; Top semantic accent bar
        modalGui.Add("Text", "x0 y0 w" . totalW . " h6 Background" . fmt.accent)

        ; Header & subtitle
        modalGui.SetFont("s13 Bold cFFFFFF", "Segoe UI")
        modalGui.Add("Text", "x20 y18 w" . innerW, fmt.headline)

        modalGui.SetFont("s9.5 Norm cBAC2DE", "Segoe UI")
        modalGui.Add("Text", "x20 y+6 w" . innerW, fmt.subtitle)

        ; Scrollable read-only log area (CRLF for Win32 Edit control)
        modalGui.SetFont("s10 Norm cCDD6F4", "Consolas")
        logEdit := modalGui.Add("Edit",
            "x20 y+12 w" . innerW . " h" . logH
            . " ReadOnly Multi VScroll -WantReturn -E0x200 Background181825 cCDD6F4",
            fmt.logText)

        ; Footer buttons
        modalGui.SetFont("s10 Norm cFFFFFF", "Segoe UI")
        copyBtn := modalGui.Add("Button", "x20 y+14 w104 h32", "Copy Log")
        copiedLbl := modalGui.Add("Text", "x+12 yp+7 w220 cA6E3A1 Background1E1E2E", "")
        okX := totalW - 20 - 116
        okBtn := modalGui.Add("Button", "x" . okX . " yp-7 w116 h32 Default", "OK")

        ; Bottom padding spacer
        modalGui.Add("Text", "x0 y+14 w" . totalW . " h2 Background1E1E2E")

        hwnd := modalGui.Hwnd
        isClosed := false
        closeFn(*) {
            global g_ActReposSyncModalGui
            if (isClosed)
                return
            isClosed := true
            if (g_ActReposSyncModalGui = modalGui)
                g_ActReposSyncModalGui := 0
            try modalGui.Destroy()
            catch {
            }
        }
        copyFn(*) {
            try {
                A_Clipboard := fmt.headline . "`r`n" . fmt.subtitle . "`r`n`r`n" . fmt.logText
                copiedLbl.Value := "Copied to clipboard"
            } catch {
                copiedLbl.Value := "Could not copy"
            }
        }

        copyBtn.OnEvent("Click", copyFn)
        okBtn.OnEvent("Click", closeFn)
        modalGui.OnEvent("Close", closeFn)
        modalGui.OnEvent("Escape", closeFn)

        modalGui.Show("AutoSize Hide")
        modalGui.GetPos(, , &gw, &gh)
        guiX := Round(ml + (monW - gw) / 2)
        guiY := Round(mt + (monH - gh) / 2)
        if (guiX < ml)
            guiX := ml
        if (guiY < mt)
            guiY := mt

        modalGui.Show("x" . guiX . " y" . guiY)
        try PostMessage(0x00B1, 0, 0, logEdit.Hwnd)  ; EM_SETSEL(0, 0) - clear initial selection
        catch {
        }
        try okBtn.Focus()
        catch {
        }

        if (autoCloseMs > 0)
            SetTimer(closeFn, -autoCloseMs)

        if (waitClose) {
            try WinWaitClose("ahk_id " . hwnd)
            catch {
            }
        }
    } catch {
        g_ActReposSyncModalGui := 0
        iconOpt := (fmt.accent = BANNER_ACCENT_ERROR) ? "IconX 0x40000" : "Iconi 0x40000"
        MsgBox(fmt.headline . "`n" . fmt.subtitle . "`n`n" . StrReplace(fmt.logText, "`r`n", "`n"),
            title, iconOpt)
    }
}
