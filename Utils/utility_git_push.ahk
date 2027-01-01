; =============================================================================
; Utils module: utility_git_push.ahk
; Commit and push configured repositories (assets\data\git_push_repos.ini)
; from Utility [G], #!+9 tap, #!+W [P] Turn off PC, and Main Repos [G]/[P].
; Manage the list from #!+W [Y].
; When the scripts repo is in the list, exports personal → tasks/output/punctual.md
; and habits → tasks/output/habits.md in this scripts repo (never work, never the notes repo),
; refreshes mnemonics/output/entertainment.md, and syncs Palace MD when mnemonics/data is dirty.
; Runs in the background; no mid-run loading bar — final 3s banner on all monitors.
; =============================================================================

global g_UtilityGitPushBusy := false
global g_UtilityGitPullBusy := false
global g_UtilityGitPullResultReport := ""
global UTILITY_GIT_RESULT_BANNER_MS := 3000
global UTILITY_GIT_ALERT_BANNER_MS := 5000
global UTILITY_GIT_PUSH_WATCHDOG_MS := 180000
global g_UtilityGitPushResultMsg := ""
global g_UtilityGitPushResultAccent := ""
global g_UtilityGitPushResultObj := ""
global g_UtilityGitPushWatchdogArmed := false

Utility_GitChimeStart() {
    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\commit-start.wav")
    catch {
    }
}

Utility_GitChimeEnd(ok := true) {
    path := ok
        ? (A_ScriptDir . "\assets\sounds\pull-successful.wav")
            : (A_ScriptDir . "\assets\sounds\quick-update-failure.wav")
    try ScriptSoundPlay(path)
    catch {
    }
}

; Final status on every monitor for exactly UTILITY_GIT_RESULT_BANNER_MS (default 3s).
Utility_GitNotify(msg, ms := 0, accent := "") {
    global UTILITY_GIT_RESULT_BANNER_MS
    if (ms <= 0)
        ms := UTILITY_GIT_RESULT_BANNER_MS
    if (accent = "")
        accent := BANNER_ACCENT_INFO
    shown := false
    try shown := StandardLoadingBar_ShowPassiveAllMonitors(msg, ms, accent)
    catch {
        shown := false
    }
    if (!shown) {
        ; Fallback: single-monitor overlay, then tray tip.
        try {
            ShowCenteredOverlay_Utils(msg, ms, accent)
            shown := true
        } catch {
        }
    }
    if (!shown)
        TrayTip("Git push", msg)
}

Utility_GitFirstErrorLine(r) {
    text := ""
    if (IsObject(r)) {
        if (r.HasProp("stderr") && r.stderr != "")
            text := r.stderr
        else if (r.HasProp("stdout") && r.stdout != "")
            text := r.stdout
    }
    if (text = "")
        return "unknown error"
    text := StrReplace(StrReplace(text, "`r`n", "`n"), "`r", "`n")
    firstNonEmpty := ""
    for line in StrSplit(text, "`n") {
        t := Trim(line)
        if (t = "")
            continue
        if (firstNonEmpty = "")
            firstNonEmpty := t
        ; Skip bare "To <remote>" header so callers see the real rejection/fatal/error line.
        if (RegExMatch(t, "^To\s+\S+"))
            continue
        return SubStr(t, 1, 140)
    }
    if (firstNonEmpty != "")
        return SubStr(firstNonEmpty, 1, 140)
    return SubStr(Trim(text), 1, 140)
}

Utility_GitFullErrorText(r, maxLines := 8, maxChars := 650) {
    text := ""
    if (IsObject(r)) {
        if (r.HasProp("stderr") && r.stderr != "")
            text := r.stderr
        else if (r.HasProp("stdout") && r.stdout != "")
            text := r.stdout
    }
    if (text = "")
        return "unknown error"
    text := StrReplace(StrReplace(text, "`r`n", "`n"), "`r", "`n")
    outLines := []
    for line in StrSplit(text, "`n") {
        t := Trim(line)
        if (t = "")
            continue
        outLines.Push(t)
        if (outLines.Length >= maxLines)
            break
    }
    out := ""
    for i, lineText in outLines {
        if (i > 1)
            out .= "`n"
        out .= lineText
    }
    if (out = "")
        out := Trim(text)
    if (StrLen(out) > maxChars)
        out := SubStr(out, 1, maxChars) . "…"
    lower := StrLower(out)
    if (InStr(lower, "non-fast-forward") || InStr(lower, "fetch first") || InStr(lower, "rejected"))
        out .= "`nHint: pull first (Alt+S or #!+W [J])."
    else if (IsObject(r) && r.HasProp("exitCode") && r.exitCode = 124)
        out .= "`nHint: timed out — check network or run git push in a terminal."
    else if (InStr(lower, "authentication") || InStr(lower, "permission") || InStr(lower, "could not read"))
        out .= "`nHint: sign in to git in a terminal."
    return out
}

Utility_GitFormatPushError(r) {
    line := Utility_GitFirstErrorLine(r)
    lower := StrLower(line)
    if (InStr(lower, "non-fast-forward") || InStr(lower, "fetch first") || InStr(lower, "rejected"))
        return line . " — pull first (Alt+S or Act)"
    if (r.HasProp("exitCode") && r.exitCode = 124)
        return "timed out — check network or run git push in a terminal"
    if (InStr(lower, "authentication") || InStr(lower, "permission") || InStr(lower, "could not read"))
        return line . " — sign in to git in a terminal"
    return line
}

Utility_GitPassiveBar(msg) {
    ; Used by discard (Main Repos); push path intentionally does not call this.
    try StandardLoadingBar_Update(msg)
    catch {
        try StandardLoadingBar_Show(msg, BANNER_ACCENT_INTERMEDIATE)
        catch {
        }
    }
}

; True if porcelain status mentions a path under prefix (forward or backslash).
Utility_GitStatusHasPathPrefix(porcelain, prefixFwd) {
    pref := StrLower(StrReplace(prefixFwd, "\", "/"))
    prefAlt := StrReplace(pref, "/", "\")
    for line in StrSplit(porcelain, "`n", "`r") {
        t := Trim(line)
        if (t = "")
            continue
        ; XY<space>path  or  XY path / rename with " -> "
        low := StrLower(t)
        if (InStr(low, pref) || InStr(low, prefAlt))
            return true
    }
    return false
}

Utility_GitExportPhoneTasksMd(scriptsRoot) {
    ; Phone mirror lives in this repo: personal + habits only (work stays local CSV).
    py := scriptsRoot . "\tasks\python\export_to_md.py"
    if (!FileExist(py))
        return "error:export_to_md.py not found"
    pyCmd := ""
    try pyCmd := Task_FindPythonCmd()
    catch {
        pyCmd := ""
    }
    if (pyCmd = "")
        return "error:Python not found for Tasks MD export"
    dataDir := scriptsRoot . "\tasks\data"
    punctual := scriptsRoot . "\tasks\output\punctual.md"
    habits := scriptsRoot . "\tasks\output\habits.md"
    cmd := pyCmd . ' "' . py . '" --data-dir "' . dataDir
        . '" --punctual "' . punctual . '" --habits "' . habits . '"'
    ; Temp .cmd avoids RunWaitWithTimeout PowerShell -Command breaking on quoted
    ; paths that contain spaces (e.g. "Meu Drive").
    bat := A_Temp . "\utility-git-export-" . A_TickCount . ".cmd"
    try FileDelete(bat)
    catch {
    }
    try FileAppend("@echo off`r`n" . cmd . "`r`n", bat, "CP0")
    catch as e {
        return "error:Tasks MD export failed: " . e.Message
    }
    exitCode := 0
    try {
        exitCode := RunWaitWithTimeout('"' . bat . '"', scriptsRoot, "Hide", 60000)
    } catch as e {
        try FileDelete(bat)
        catch {
        }
        return "error:Tasks MD export failed: " . e.Message
    }
    try FileDelete(bat)
    catch {
    }
    if (exitCode = 124)
        return "error:Tasks MD export timed out"
    if (exitCode != 0)
        return "error:Tasks MD export failed (exit " . exitCode . ")"
    return "ok"
}

Utility_GitExportEntertainmentMd(scriptsRoot) {
    py := scriptsRoot . "\mnemonics\python\export_entertainment_md.py"
    if (!FileExist(py))
        return "error:export_entertainment_md.py not found"
    pyCmd := ""
    try pyCmd := Task_FindPythonCmd()
    catch {
        pyCmd := ""
    }
    if (pyCmd = "")
        return "error:Python not found for entertainment MD export"
    csvPath := scriptsRoot . "\mnemonics\data\entertainment.csv"
    outPath := scriptsRoot . "\mnemonics\output\entertainment.md"
    cmd := pyCmd . ' "' . py . '" --csv "' . csvPath . '" --output "' . outPath . '"'
    bat := A_Temp . "\utility-git-export-ent-" . A_TickCount . ".cmd"
    try FileDelete(bat)
    catch {
    }
    try FileAppend("@echo off`r`n" . cmd . "`r`n", bat, "CP0")
    catch as e {
        return "error:Entertainment MD export failed: " . e.Message
    }
    exitCode := 0
    try {
        exitCode := RunWaitWithTimeout('"' . bat . '"', scriptsRoot, "Hide", 60000)
    } catch as e {
        try FileDelete(bat)
        catch {
        }
        return "error:Entertainment MD export failed: " . e.Message
    }
    try FileDelete(bat)
    catch {
    }
    if (exitCode = 124)
        return "error:Entertainment MD export timed out"
    if (exitCode != 0)
        return "error:Entertainment MD export failed (exit " . exitCode . ")"
    return "ok"
}

; Backward-compatible alias (#!+9 / Utility [G] path).
Utility_GitExportPunctualMd(scriptsRoot) {
    return Utility_GitExportPhoneTasksMd(scriptsRoot)
}

Utility_GitPrepareExports(scriptsRoot) {
    status := GitCli_Run(scriptsRoot, "status --porcelain", 30000)
    if (status.exitCode != 0)
        return "error:Scripts status failed: " . Utility_GitFirstErrorLine(status)

    export := Utility_GitExportPhoneTasksMd(scriptsRoot)
    if (SubStr(export, 1, 6) = "error:")
        return export

    export := Utility_GitExportEntertainmentMd(scriptsRoot)
    if (SubStr(export, 1, 6) = "error:")
        return export

    porcelain := status.stdout
    needPalace := Utility_GitStatusHasPathPrefix(porcelain, "mnemonics/data/")

    if (needPalace) {
        ; Soft-fail: Drive-locked prune must not abort the scripts push
        try Palace_SyncAllPracticeMd(false)
        catch {
        }
        try Palace_SyncAllPlansMd(false)
        catch {
        }
    }
    return "ok"
}

; True if the repo has a configured upstream (@{u}) OR an 'origin' remote URL.
; False means local-only repo (commit succeeds, push is skipped as an alert, not an error).
Utility_GitHasPushOrigin(repo) {
    upstream := GitCli_Run(repo, 'rev-parse --abbrev-ref --symbolic-full-name "@{u}"', 15000)
    if (upstream.exitCode = 0 && Trim(upstream.stdout) != "")
        return true
    origin := GitCli_Run(repo, "remote get-url origin", 15000)
    if (origin.exitCode = 0 && Trim(origin.stdout) != "")
        return true
    return false
}

; Push current branch (setting upstream if needed). Returns "pushed" or "error:…"
Utility_GitPushBranch(repo, label) {
    push := GitCli_Run(repo, "push", 120000)
    if (push.exitCode != 0) {
        branch := GitCli_CaptureStdout(repo, "branch --show-current", 15000)
        if (branch != "") {
            pushUp := GitCli_Run(repo, 'push -u origin "' . StrReplace(branch, '"', '') . '"', 120000)
            if (pushUp.exitCode != 0)
                return "error:" . label . " push failed:`n" . Utility_GitFullErrorText(pushUp)
        } else {
            return "error:" . label . " push failed:`n" . Utility_GitFullErrorText(push)
        }
    }
    return "pushed"
}

; When working tree is clean, still push unpushed local commits if ahead of upstream (or unconfigured branch).
; Returns "pushed", "noop", "clean_no_origin", or "error:…"
Utility_GitAheadOrPush(repo, label) {
    upstream := GitCli_Run(repo, 'rev-parse --abbrev-ref --symbolic-full-name "@{u}"', 15000)
    if (upstream.exitCode = 0 && upstream.stdout != "") {
        ahead := GitCli_Run(repo, 'rev-list --count "@{upstream}..HEAD"', 15000)
        if (ahead.exitCode != 0 || !RegExMatch(ahead.stdout, "^\d+$"))
            return "error:" . label . " ahead check failed: " . Utility_GitFirstErrorLine(ahead)
        if (Integer(ahead.stdout) > 0)
            return Utility_GitPushBranch(repo, label)
        return "noop"
    }
    if (!Utility_GitHasPushOrigin(repo))
        return "clean_no_origin"
    branch := GitCli_CaptureStdout(repo, "branch --show-current", 15000)
    if (branch = "")
        return "error:" . label . " is in detached HEAD state — cannot push"
    return Utility_GitPushBranch(repo, label)
}

Utility_GitIsSamePath(a, b) {
    ak := GitPushRepos_NormalizePathKey(a)
    bk := GitPushRepos_NormalizePathKey(b)
    return (ak != "" && bk != "" && ak = bk)
}

; Returns "pushed", "noop", "committed_no_origin", "clean_no_origin", or "error:…"
Utility_GitSyncPushOne(repoDir, label, commitMsg) {
    repo := GitCli_RevParseTopLevel(repoDir)
    if (repo = "")
        return "error:" . label . " not a git repository"

    status := GitCli_Run(repo, "status --porcelain", 30000)
    if (status.exitCode != 0)
        return "error:" . label . " status failed: " . Utility_GitFirstErrorLine(status)

    changed := 0
    for line in StrSplit(status.stdout, "`n", "`r") {
        if (Trim(line) != "")
            changed += 1
    }
    if (changed = 0)
        return Utility_GitAheadOrPush(repo, label)

    add := GitCli_Run(repo, "add -A", 60000)
    if (add.exitCode != 0)
        return "error:" . label . " add failed: " . Utility_GitFirstErrorLine(add)

    safeLabel := RegExReplace(label, "[^A-Za-z0-9_-]", "_")
    if (safeLabel = "")
        safeLabel := "repo"
    msgFile := A_Temp . "\utility-git-msg-" . A_TickCount . "-" . safeLabel . ".txt"
    try FileDelete(msgFile)
    catch {
    }
    try FileAppend(commitMsg, msgFile, "UTF-8")
    catch as e {
        return "error:" . label . " could not write commit message: " . e.Message
    }
    commit := GitCli_Run(repo, 'commit -F "' . StrReplace(msgFile, '"', '') . '"', 120000)
    try FileDelete(msgFile)
    catch {
    }
    if (commit.exitCode != 0) {
        err := Utility_GitFirstErrorLine(commit)
        if (InStr(StrLower(err), "nothing to commit"))
            return Utility_GitAheadOrPush(repo, label)
        return "error:" . label . " commit failed:`n" . Utility_GitFullErrorText(commit)
    }

    if (!Utility_GitHasPushOrigin(repo))
        return "committed_no_origin"

    return Utility_GitPushBranch(repo, label)
}

Utility_GitPushModalMeta(overrides := "") {
    meta := {
        title: "Git Push Repos — Sync Log",
        headlinePrefix: "Git push finished",
        updatedLabel: "Pushed",
        upToDateLabel: "Clean",
        alertLabel: "Warnings",
        successVerb: "pushed",
        moduleErrorTitle: "Git push error",
        footerNote: ""
    }
    if (IsObject(overrides)) {
        for key, val in overrides.OwnProps()
            meta.%key% := val
    }
    return meta
}

Utility_GitPushMakeModuleErrorReport(errMsg) {
    return {
        ok: false,
        envName: GitPushRepos_IsWorkEnv() ? "Work" : "Personal",
        finishedAt: ActReposSync_Timestamp(),
        totalConfigured: 0,
        totalActive: 0,
        updatedCount: 0,
        upToDateCount: 0,
        alertCount: 0,
        failedCount: 0,
        skippedDupCount: 0,
        moduleError: errMsg,
        items: []
    }
}

Utility_GitPushCancelWatchdog() {
    global g_UtilityGitPushWatchdogArmed
    try SetTimer(Utility_GitPushWatchdog, 0)
    catch {
    }
    g_UtilityGitPushWatchdogArmed := false
}

Utility_GitPushArmWatchdog(timeoutMs := 0) {
    global g_UtilityGitPushWatchdogArmed, UTILITY_GIT_PUSH_WATCHDOG_MS
    ms := (timeoutMs > 0) ? timeoutMs : UTILITY_GIT_PUSH_WATCHDOG_MS
    Utility_GitPushCancelWatchdog()
    SetTimer(Utility_GitPushWatchdog, -ms)
    g_UtilityGitPushWatchdogArmed := true
}

; If worker still busy after timeout, force an explicit static modal result (never silent).
Utility_GitPushWatchdog(*) {
    global g_UtilityGitPushBusy, g_UtilityGitPushWatchdogArmed
    g_UtilityGitPushWatchdogArmed := false
    if (!g_UtilityGitPushBusy)
        return
    g_UtilityGitPushBusy := false
    msg := "Push timed out — check network or git"
    res := {
        ok: false,
        msg: "❌ " . msg,
        accent: BANNER_ACCENT_ERROR,
        pushed: [],
        noop: [],
        alerts: [],
        failed: [{ name: "Push", error: msg }],
        details: msg,
        report: Utility_GitPushMakeModuleErrorReport(msg)
    }
    Utility_GitSyncPushScheduleResult(res)
}

; Fresh-timer delivery so GUIs paint after a long blocking worker.
Utility_GitSyncPushShowResult(*) {
    global g_UtilityGitPushResultMsg, g_UtilityGitPushResultAccent, g_UtilityGitPushResultObj
    global UTILITY_GIT_RESULT_BANNER_MS, UTILITY_GIT_ALERT_BANNER_MS
    res := g_UtilityGitPushResultObj
    msg := g_UtilityGitPushResultMsg
    accent := g_UtilityGitPushResultAccent
    g_UtilityGitPushResultObj := ""
    g_UtilityGitPushResultMsg := ""
    g_UtilityGitPushResultAccent := ""

    if (IsObject(res)) {
        if (!res.ok) {
            Utility_GitChimeEnd(false)
            report := (res.HasProp("report") && IsObject(res.report))
                ? res.report
                : Utility_GitPushMakeModuleErrorReport(res.msg)
            ActReposSync_ShowSummaryModal(report, Utility_GitPushModalMeta(), 0, false)
            return
        }
        Utility_GitChimeEnd(true)
        hasAlerts := (res.HasProp("alerts") && IsObject(res.alerts) && res.alerts.Length > 0)
        ms := hasAlerts ? UTILITY_GIT_ALERT_BANNER_MS : UTILITY_GIT_RESULT_BANNER_MS
        Utility_GitNotify(res.msg, ms, res.accent)
        return
    }

    if (msg = "")
        return
    if (accent = "")
        accent := BANNER_ACCENT_INFO
    if (accent = BANNER_ACCENT_ERROR) {
        Utility_GitChimeEnd(false)
        ActReposSync_ShowSummaryModal(
            Utility_GitPushMakeModuleErrorReport(msg),
            Utility_GitPushModalMeta(),
            0, false)
        return
    }
    Utility_GitChimeEnd(true)
    Utility_GitNotify(msg, , accent)
}

; Accepts either a full push result object (preferred) or legacy (msg, accent) pair.
Utility_GitSyncPushScheduleResult(resultOrMsg, accent := "") {
    global g_UtilityGitPushResultMsg, g_UtilityGitPushResultAccent, g_UtilityGitPushResultObj
    if (IsObject(resultOrMsg)) {
        g_UtilityGitPushResultObj := resultOrMsg
        g_UtilityGitPushResultMsg := resultOrMsg.HasProp("msg") ? resultOrMsg.msg : ""
        g_UtilityGitPushResultAccent := resultOrMsg.HasProp("accent") ? resultOrMsg.accent : BANNER_ACCENT_INFO
    } else {
        if (resultOrMsg = "")
            return
        g_UtilityGitPushResultObj := ""
        g_UtilityGitPushResultMsg := resultOrMsg
        g_UtilityGitPushResultAccent := accent
    }
    try SetTimer(Utility_GitSyncPushShowResult, 0)
    catch {
    }
    SetTimer(Utility_GitSyncPushShowResult, -50)
}

; Entry from Utility Shortcuts [G] / #!+9 tap — arms background worker immediately.
Utility_GitSyncPush() {
    global g_UtilityGitPushBusy, g_UtilityGitPullBusy, UTILITY_GIT_PUSH_WATCHDOG_MS
    if (g_UtilityGitPushBusy) {
        Utility_GitNotify("ℹ Push already running", , BANNER_ACCENT_INFO)
        return
    }
    if (g_UtilityGitPullBusy) {
        Utility_GitNotify("ℹ Git pull is running — wait for it to finish", , BANNER_ACCENT_INFO)
        return
    }
    activeCount := 1
    try activeCount := GitPushRepos_ActiveForCurrentEnv(GitPushRepos_Load(true)).Length
    catch {
        activeCount := 1
    }
    watchdogMs := Max(UTILITY_GIT_PUSH_WATCHDOG_MS, Min(900000, Max(1, activeCount) * 120000))
    g_UtilityGitPushBusy := true
    Utility_GitChimeStart()
    Utility_GitPushArmWatchdog(watchdogMs)
    SetTimer(Utility_GitSyncPushWorker, -1)
}

Utility_GitReportStatus(onStatus, text) {
    if (onStatus != "") {
        try onStatus(text)
        catch {
        }
    }
}

Utility_GitJoinNames(arr, sep := " + ") {
    out := ""
    for i, item in arr {
        if (i > 1)
            out .= sep
        out .= item
    }
    return out
}

Utility_GitBuildDetails(pushed, noop, failed, alerts := "") {
    lines := []
    if (failed.Length > 0) {
        lines.Push("Failed (" . failed.Length . "):")
        for f in failed
            lines.Push("• ❌ " . f.error)
    }
    if (IsObject(alerts) && alerts.Length > 0) {
        if (lines.Length > 0)
            lines.Push("")
        lines.Push("Alerts (" . alerts.Length . "):")
        for a in alerts
            lines.Push("• ⚠ " . a.detail)
    }
    if (pushed.Length > 0) {
        if (lines.Length > 0)
            lines.Push("")
        lines.Push("Pushed (" . pushed.Length . "): " . Utility_GitJoinNames(pushed, ", "))
    }
    if (noop.Length > 0) {
        if (lines.Length > 0)
            lines.Push("")
        lines.Push("Clean (" . noop.Length . "): " . Utility_GitJoinNames(noop, ", "))
    }
    out := ""
    for i, lineText in lines {
        if (i > 1)
            out .= "`n"
        out .= lineText
    }
    return out
}

Utility_GitFormatAlertBanner(pushed, alerts) {
    missingCount := 0
    noOriginCount := 0
    committedCount := 0
    for a in alerts {
        kind := a.HasProp("kind") ? a.kind : "no_origin"
        if (kind = "missing") {
            missingCount += 1
        } else {
            noOriginCount += 1
            if (a.committed)
                committedCount += 1
        }
    }
    if (alerts.Length = 1) {
        kind := alerts[1].HasProp("kind") ? alerts[1].kind : "no_origin"
        if (kind = "missing")
            alertPart := alerts[1].name . " not found (skipped)"
        else if (alerts[1].committed)
            alertPart := alerts[1].name . " committed (no origin)"
        else
            alertPart := alerts[1].name . " has no origin"
    } else if (missingCount = alerts.Length) {
        alertPart := alerts.Length . " repos not found (skipped)"
    } else if (noOriginCount = alerts.Length && committedCount = alerts.Length) {
        alertPart := alerts.Length . " repos committed (no origin)"
    } else if (noOriginCount = alerts.Length) {
        alertPart := alerts.Length . " repos have no origin"
    } else {
        alertPart := alerts.Length . " repo warnings (skipped / no origin)"
    }
    if (pushed.Length = 0)
        return "⚠ " . alertPart
    if (pushed.Length <= 2)
        pushPart := Utility_GitJoinNames(pushed, " + ") . " pushed"
    else
        pushPart := pushed.Length . " repos pushed"
    return "⚠ " . pushPart . " · " . alertPart
}

; Synchronous commit & push for all enabled repos in git_push_repos.ini
; (or reposOverride array for tests).
; Returns { ok, msg, accent, pushed, noop, alerts, failed, details, report, scriptsResult, personalResult }.
Utility_GitSyncPushCore(onStatus := "", reposOverride := "") {
    commitMsg := Format("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}",
        A_YYYY, A_MM, A_DD, A_Hour, A_Min, A_Sec)

    allRepos := IsObject(reposOverride) ? reposOverride : GitPushRepos_Load(true)
    targets := GitPushRepos_ActiveForCurrentEnv(allRepos)
    isWork := GitPushRepos_IsWorkEnv()
    envName := isWork ? "Work" : "Personal"

    if (targets.Length = 0) {
        emptyReport := {
            ok: true,
            envName: envName,
            finishedAt: ActReposSync_Timestamp(),
            totalConfigured: allRepos.Length,
            totalActive: 0,
            updatedCount: 0,
            upToDateCount: 0,
            alertCount: 0,
            failedCount: 0,
            skippedDupCount: 0,
            moduleError: "",
            items: []
        }
        return {
            ok: true,
            msg: "ℹ No push repos configured",
            accent: BANNER_ACCENT_INFO,
            pushed: [],
            noop: [],
            alerts: [],
            failed: [],
            details: "No enabled repositories configured for this environment.",
            report: emptyReport,
            scriptsResult: "noop",
            personalResult: "noop"
        }
    }

    scriptsRoot := GitCli_RevParseTopLevel(A_ScriptDir)
    pushed := []
    noop := []
    alerts := []
    failed := []
    reportItems := []
    seenTops := Map()
    skippedDupCount := 0
    scriptsResult := "noop"
    personalResult := "noop"

    for idx, entry in targets {
        label := (entry.HasProp("name") && Trim(entry.name) != "") ? Trim(entry.name) : ("Repo " . idx)
        rawPath := GitPushRepos_EnvPath(entry, isWork)
        prefix := (targets.Length > 1) ? ("[" . idx . "/" . targets.Length . "] ") : ""
        lowerLabel := StrLower(label)

        if (!DirExist(rawPath)) {
            alerts.Push({ name: label, committed: false, kind: "missing",
                detail: label . ": folder not found on this PC — skipped" })
            reportItems.Push({
                name: label,
                path: rawPath,
                ok: true,
                warn: true,
                warnKind: "missing",
                status: "Skipped (folder not found on this PC)",
                detail: "Directory not found on this computer — skipped.",
                note: "Not an error — manage repos in Win+Alt+Shift+W → [Y]."
            })
            continue
        }

        repoTop := GitCli_RevParseTopLevel(rawPath)
        if (repoTop = "") {
            errText := label . ": not a git repository (" . rawPath . ")"
            failed.Push({ name: label, error: errText })
            reportItems.Push({
                name: label,
                path: rawPath,
                ok: false,
                warn: false,
                status: "Not a git repository",
                detail: "Folder exists but git could not resolve a repository root.",
                note: ""
            })
            if (lowerLabel = "scripts")
                scriptsResult := "error:" . errText
            else if (lowerLabel = "personal")
                personalResult := "error:" . errText
            continue
        }

        topKey := GitPushRepos_NormalizePathKey(repoTop)
        if (seenTops.Has(topKey)) {
            skippedDupCount += 1
            continue
        }
        seenTops[topKey] := true

        isScriptsRepo := (scriptsRoot != "" && Utility_GitIsSamePath(repoTop, scriptsRoot))
        if (isScriptsRepo) {
            Utility_GitReportStatus(onStatus, "⏳ " . prefix . "Preparing " . label . " exports…")
            prep := Utility_GitPrepareExports(repoTop)
            if (SubStr(prep, 1, 6) = "error:") {
                errText := SubStr(prep, 7)
                failed.Push({ name: label, error: errText })
                reportItems.Push({
                    name: label,
                    path: repoTop,
                    ok: false,
                    warn: false,
                    status: "Scripts export failed",
                    detail: errText,
                    note: ""
                })
                scriptsResult := prep
                continue
            }
        }

        Utility_GitReportStatus(onStatus, "⏳ " . prefix . "Committing & pushing " . label . "…")
        oneRes := Utility_GitSyncPushOne(repoTop, label, commitMsg)

        if (isScriptsRepo || lowerLabel = "scripts")
            scriptsResult := oneRes
        else if (lowerLabel = "personal")
            personalResult := oneRes

        if (SubStr(oneRes, 1, 6) = "error:") {
            errDetail := SubStr(oneRes, 7)
            failed.Push({ name: label, error: errDetail })
            reportItems.Push({
                name: label,
                path: repoTop,
                ok: false,
                warn: false,
                status: "Commit / push failed",
                detail: errDetail,
                note: ""
            })
        } else if (oneRes = "committed_no_origin") {
            alerts.Push({ name: label, committed: true, kind: "no_origin", detail: label . ": committed locally — no 'origin' remote configured" })
            reportItems.Push({
                name: label,
                path: repoTop,
                ok: true,
                warn: true,
                warnKind: "no_origin",
                status: "Committed locally (no 'origin' remote)",
                detail: "Changes were committed locally, but no 'origin' remote is configured to push to.",
                note: "Not an error — configure a remote with: git remote add origin <url>"
            })
        } else if (oneRes = "clean_no_origin") {
            alerts.Push({ name: label, committed: false, kind: "no_origin", detail: label . ": clean locally — no 'origin' remote configured" })
            reportItems.Push({
                name: label,
                path: repoTop,
                ok: true,
                warn: true,
                warnKind: "no_origin",
                status: "Clean locally (no 'origin' remote)",
                detail: "No uncommitted changes, and no 'origin' remote is configured to push to.",
                note: "Not an error — configure a remote with: git remote add origin <url>"
            })
        } else if (oneRes = "pushed") {
            pushed.Push(label)
            reportItems.Push({
                name: label,
                path: repoTop,
                ok: true,
                warn: false,
                status: "Committed & pushed",
                detail: "",
                note: ""
            })
        } else {
            noop.Push(label)
            reportItems.Push({
                name: label,
                path: repoTop,
                ok: true,
                warn: false,
                status: "Clean (nothing to commit)",
                detail: "",
                note: ""
            })
        }
    }

    report := {
        ok: (failed.Length = 0),
        envName: envName,
        finishedAt: ActReposSync_Timestamp(),
        totalConfigured: allRepos.Length,
        totalActive: targets.Length,
        updatedCount: pushed.Length,
        upToDateCount: noop.Length,
        alertCount: alerts.Length,
        failedCount: failed.Length,
        skippedDupCount: skippedDupCount,
        moduleError: "",
        items: reportItems
    }

    details := Utility_GitBuildDetails(pushed, noop, failed, alerts)

    if (failed.Length > 0) {
        if (failed.Length = 1) {
            msg := "❌ " . Utility_GitFirstErrorLine({ stderr: failed[1].error })
        } else {
            msg := "❌ " . failed.Length . " repos failed: " . failed[1].name . ", " . failed[2].name
            if (failed.Length > 2)
                msg .= "…"
        }
        if (pushed.Length > 0)
            msg .= " (" . pushed.Length . " pushed)"
        return {
            ok: false,
            msg: msg,
            accent: BANNER_ACCENT_ERROR,
            pushed: pushed,
            noop: noop,
            alerts: alerts,
            failed: failed,
            details: details,
            report: report,
            scriptsResult: scriptsResult,
            personalResult: personalResult
        }
    }

    if (alerts.Length > 0) {
        return {
            ok: true,
            msg: Utility_GitFormatAlertBanner(pushed, alerts),
            accent: BANNER_ACCENT_INTERMEDIATE,
            pushed: pushed,
            noop: noop,
            alerts: alerts,
            failed: failed,
            details: details,
            report: report,
            scriptsResult: scriptsResult,
            personalResult: personalResult
        }
    }

    if (pushed.Length = 0) {
        msg := (seenTops.Count > 2)
            ? ("ℹ Nothing to commit (" . seenTops.Count . " repos clean)")
            : "ℹ Nothing to commit"
        return {
            ok: true,
            msg: msg,
            accent: BANNER_ACCENT_INFO,
            pushed: pushed,
            noop: noop,
            alerts: alerts,
            failed: failed,
            details: details,
            report: report,
            scriptsResult: scriptsResult,
            personalResult: personalResult
        }
    }

    if (pushed.Length <= 3) {
        resultMsg := "✅ " . Utility_GitJoinNames(pushed, " + ") . " pushed"
    } else {
        resultMsg := "✅ " . pushed.Length . " repos pushed (" . pushed[1] . ", " . pushed[2]
            . ", +" . (pushed.Length - 2) . ")"
    }
    return {
        ok: true,
        msg: resultMsg,
        accent: BANNER_ACCENT_SUCCESS,
        pushed: pushed,
        noop: noop,
        alerts: alerts,
        failed: failed,
        details: details,
        report: report,
        scriptsResult: scriptsResult,
        personalResult: personalResult
    }
}

Utility_GitSyncPushWorker() {
    global g_UtilityGitPushBusy
    res := ""
    try {
        ; No mid-run loading bar — final banner on success/alert, static modal on error.
        res := Utility_GitSyncPushCore()
    } catch as e {
        errMsg := "Push failed: " . e.Message
        res := {
            ok: false,
            msg: "❌ " . errMsg,
            accent: BANNER_ACCENT_ERROR,
            pushed: [],
            noop: [],
            alerts: [],
            failed: [{ name: "Push", error: errMsg }],
            details: errMsg,
            report: Utility_GitPushMakeModuleErrorReport(errMsg)
        }
    } finally {
        Utility_GitPushCancelWatchdog()
        g_UtilityGitPushBusy := false
        if (IsObject(res))
            Utility_GitSyncPushScheduleResult(res)
    }
}

; =============================================================================
; On-demand pull for all enabled repos in assets\data\git_push_repos.ini
; Entry: Win+Alt+Shift+W → [J]. Mirrors #!+9 push UX (chime, background run,
; 3s all-monitors banner on success; static non-blocking sync log on error).
; =============================================================================
Utility_GitSyncPullFormatBanner(report) {
    if (!IsObject(report) || !report.HasProp("items") || report.items.Length = 0)
        return { msg: "ℹ No pull repos configured", accent: BANNER_ACCENT_INFO }

    updatedNames := []
    warnItems := []
    for item in report.items {
        if (!item.ok)
            continue
        if (item.HasProp("warn") && item.warn)
            warnItems.Push(item)
        else if (item.pulledUpdated)
            updatedNames.Push(item.name)
    }

    if (warnItems.Length > 0) {
        missingCount := 0
        noRemoteCount := 0
        for wi in warnItems {
            wk := wi.HasProp("warnKind") ? wi.warnKind : "no_remote"
            if (wk = "missing")
                missingCount += 1
            else
                noRemoteCount += 1
        }
        if (warnItems.Length = 1) {
            wk := warnItems[1].HasProp("warnKind") ? warnItems[1].warnKind : "no_remote"
            warnPart := (wk = "missing")
                ? (warnItems[1].name . " not found (skipped)")
                : (warnItems[1].name . " skipped (no remote)")
        } else if (missingCount = warnItems.Length) {
            warnPart := warnItems.Length . " repos not found (skipped)"
        } else if (noRemoteCount = warnItems.Length) {
            warnPart := warnItems.Length . " repos skipped (no remote)"
        } else {
            warnPart := warnItems.Length . " repos skipped (warnings)"
        }
        syncedPart := ""
        if (updatedNames.Length > 0) {
            if (updatedNames.Length <= 2)
                syncedPart := Utility_GitJoinNames(updatedNames, " + ") . " pulled"
            else
                syncedPart := updatedNames.Length . " repos pulled"
        } else if (report.upToDateCount > 0) {
            syncedPart := report.upToDateCount . (report.upToDateCount = 1 ? " repo up to date" : " repos up to date")
        }
        msg := (syncedPart != "") ? ("⚠ " . syncedPart . " · " . warnPart) : ("⚠ " . warnPart)
        return { msg: msg, accent: BANNER_ACCENT_INTERMEDIATE }
    }

    if (report.updatedCount = 0) {
        if (report.items.Length = 1)
            return { msg: "ℹ " . report.items[1].name . " already up to date", accent: BANNER_ACCENT_INFO }
        return { msg: "ℹ All " . report.items.Length . " repos up to date", accent: BANNER_ACCENT_INFO }
    }

    if (updatedNames.Length <= 3) {
        msg := "✅ " . Utility_GitJoinNames(updatedNames, " + ") . " pulled"
        if (report.upToDateCount > 0)
            msg .= " (" . report.upToDateCount . " up to date)"
    } else {
        msg := "✅ " . updatedNames.Length . " repos pulled (" . updatedNames[1] . ", " . updatedNames[2]
            . ", +" . (updatedNames.Length - 2) . ")"
    }
    return { msg: msg, accent: BANNER_ACCENT_SUCCESS }
}

Utility_GitSyncPullShowResult(*) {
    global g_UtilityGitPullResultReport, UTILITY_GIT_RESULT_BANNER_MS, UTILITY_GIT_ALERT_BANNER_MS
    report := g_UtilityGitPullResultReport
    g_UtilityGitPullResultReport := ""
    if (!IsObject(report))
        return
    if (report.ok) {
        Utility_GitChimeEnd(true)
        banner := Utility_GitSyncPullFormatBanner(report)
        hasAlerts := (report.HasProp("alertCount") && report.alertCount > 0)
        ms := hasAlerts ? UTILITY_GIT_ALERT_BANNER_MS : UTILITY_GIT_RESULT_BANNER_MS
        Utility_GitNotify(banner.msg, ms, banner.accent)
        return
    }
    Utility_GitChimeEnd(false)
    ActReposSync_ShowSummaryModal(report,
        { title: "Git Pull Repos — Sync Log", headlinePrefix: "Git pull finished" },
        0, false)
}

Utility_GitSyncPullScheduleResult(report) {
    global g_UtilityGitPullResultReport
    g_UtilityGitPullResultReport := report
    try SetTimer(Utility_GitSyncPullShowResult, 0)
    catch {
    }
    SetTimer(Utility_GitSyncPullShowResult, -50)
}

Utility_GitSyncPull(*) {
    global g_UtilityGitPullBusy, g_UtilityGitPushBusy
    if (g_UtilityGitPullBusy) {
        Utility_GitNotify("ℹ Pull already running", , BANNER_ACCENT_INFO)
        return
    }
    if (g_UtilityGitPushBusy) {
        Utility_GitNotify("ℹ Git push is running — wait for it to finish", , BANNER_ACCENT_INFO)
        return
    }
    g_UtilityGitPullBusy := true
    Utility_GitChimeStart()
    SetTimer(Utility_GitSyncPullWorker, -1)
}

Utility_GitSyncPullWorker() {
    global g_UtilityGitPullBusy
    report := ""
    try {
        report := ActReposSync_Run()
    } catch as e {
        report := {
            ok: false,
            envName: GitPushRepos_IsWorkEnv() ? "Work" : "Personal",
            finishedAt: ActReposSync_Timestamp(),
            totalConfigured: 0,
            totalActive: 0,
            updatedCount: 0,
            upToDateCount: 0,
            alertCount: 0,
            failedCount: 0,
            skippedDupCount: 0,
            moduleError: e.Message,
            items: []
        }
    } finally {
        g_UtilityGitPullBusy := false
        if (IsObject(report))
            Utility_GitSyncPullScheduleResult(report)
    }
}
