# Regression harness for Utils\act_repos_sync.ahk.
# Uses throwaway repos under %TEMP% — never touches the user's real repos.
$ErrorActionPreference = 'Stop'
$failed = 0
$passed = 0
$testRoot = Join-Path $env:TEMP ("act-repos-sync-test-" + [guid]::NewGuid().ToString('N'))
$scriptsDir = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path

$ahkCandidates = @(
    "$env:LOCALAPPDATA\Programs\AutoHotkey\v2\AutoHotkey64.exe",
    "$env:ProgramFiles\AutoHotkey\v2\AutoHotkey64.exe",
    "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe"
)
$ahkExe = $ahkCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $ahkExe) {
    throw "AutoHotkey64.exe (v2) not found."
}

function Write-Case {
    param([string]$Name, [bool]$Ok, [string]$Detail = '')
    if ($Ok) {
        $script:passed++
        Write-Host "PASS  $Name"
    } else {
        $script:failed++
        Write-Host "FAIL  $Name  $Detail"
    }
}

function Set-GitIdentity {
    param([string]$Dir)
    git -C $Dir config user.email 'act-test@test.local' | Out-Null
    git -C $Dir config user.name 'Act Test' | Out-Null
    git -C $Dir config commit.gpgsign false | Out-Null
    git -C $Dir config core.autocrlf false | Out-Null
    git -C $Dir config advice.detachedHead false | Out-Null
}

function New-TestRepoPair {
    param([string]$Name)
    $root = Join-Path $script:testRoot $Name
    New-Item -ItemType Directory -Path $root | Out-Null
    $bare = Join-Path $root 'upstream.git'
    $seed = Join-Path $root 'seed'
    $clone = Join-Path $root 'clone'
    $other = Join-Path $root 'other'
    git init --bare --initial-branch=main --quiet $bare
    git init --initial-branch=main --quiet $seed
    Set-GitIdentity $seed
    Set-Content -LiteralPath (Join-Path $seed 'README.md') -Value 'seed' -Encoding utf8
    git -C $seed add README.md
    git -C $seed commit -m 'init' --quiet
    git -C $seed remote add origin $bare
    git -C $seed push -u origin main --quiet
    git clone --quiet $bare $clone
    Set-GitIdentity $clone
    git -C $clone checkout main --quiet
    git clone --quiet $bare $other
    Set-GitIdentity $other
    return [pscustomobject]@{ Root = $root; Bare = $bare; Clone = $clone; Other = $other }
}

function AhkEscape {
    param([string]$s)
    return $s.Replace('"', '""')
}

try {
    New-Item -ItemType Directory -Path $testRoot | Out-Null

    # --- Repo 1: dirty tracked + untracked + upstream commit ---
    $r1 = New-TestRepoPair 'dirty-upstream'
    Set-Content -LiteralPath (Join-Path $r1.Clone 'README.md') -Value 'local-edit' -Encoding utf8
    Set-Content -LiteralPath (Join-Path $r1.Clone 'local_untracked.txt') -Value 'untracked-ok' -Encoding utf8
    Set-Content -LiteralPath (Join-Path $r1.Other 'upstream.txt') -Value 'from-upstream' -Encoding utf8
    git -C $r1.Other add upstream.txt
    git -C $r1.Other commit -m 'upstream commit' --quiet
    git -C $r1.Other push origin main --quiet

    # --- Repo 2: missing folder (fault isolation) ---
    $missingPath = Join-Path $testRoot 'does-not-exist-repo'

    # --- Repo 3: clean up-to-date repo (must still run after Repo 2 fails) ---
    $r3 = New-TestRepoPair 'clean-ok'

    # --- Repo 4: diverged pull error (stash must be restored automatically) ---
    $rPullErr = New-TestRepoPair 'pull-error-restore'
    Set-Content -LiteralPath (Join-Path $rPullErr.Clone 'local.txt') -Value 'base' -Encoding utf8
    git -C $rPullErr.Clone add local.txt
    git -C $rPullErr.Clone commit -m 'add local.txt' --quiet
    git -C $rPullErr.Clone push origin main --quiet
    git -C $rPullErr.Other pull origin main --quiet
    Set-Content -LiteralPath (Join-Path $rPullErr.Clone 'README.md') -Value 'local-commit' -Encoding utf8
    git -C $rPullErr.Clone add README.md
    git -C $rPullErr.Clone commit -m 'local commit' --quiet
    Set-Content -LiteralPath (Join-Path $rPullErr.Other 'README.md') -Value 'upstream-commit' -Encoding utf8
    git -C $rPullErr.Other add README.md
    git -C $rPullErr.Other commit -m 'upstream commit' --quiet
    git -C $rPullErr.Other push origin main --quiet
    Set-Content -LiteralPath (Join-Path $rPullErr.Clone 'local.txt') -Value 'keep-tracked-after-pull-err' -Encoding utf8
    Set-Content -LiteralPath (Join-Path $rPullErr.Clone 'keep_untracked.txt') -Value 'keep-untracked-after-pull-err' -Encoding utf8

    # --- Repo 5: stash apply conflict (stash must remain preserved, never dropped) ---
    $rConflict = New-TestRepoPair 'stash-apply-conflict'
    Set-Content -LiteralPath (Join-Path $rConflict.Clone 'README.md') -Value 'local-conflict-edit' -Encoding utf8
    Set-Content -LiteralPath (Join-Path $rConflict.Other 'README.md') -Value 'upstream-conflict-edit' -Encoding utf8
    git -C $rConflict.Other add README.md
    git -C $rConflict.Other commit -m 'upstream conflict' --quiet
    git -C $rConflict.Other push origin main --quiet

    # --- Repo 6: outer timeout kill after stash (AHK safety net restores stranded stash) ---
    $rTimeout = New-TestRepoPair 'outer-timeout-restore'
    Set-Content -LiteralPath (Join-Path $rTimeout.Clone 'README.md') -Value 'tracked-before-timeout' -Encoding utf8
    Set-Content -LiteralPath (Join-Path $rTimeout.Clone 'untracked_timeout.txt') -Value 'untracked-before-timeout' -Encoding utf8
    $mockHangPs1 = Join-Path $testRoot 'mock_stash_hang.ps1'
    $mockHangCode = @'
param(
    [string]$RepoDir,
    [string]$ResultPath,
    [int]$TimeoutSec = 45,
    [string]$StashMessage = ''
)
$msg = if ($StashMessage) { $StashMessage } else { 'mock-hang' }
git -C $RepoDir stash push -u -m $msg | Out-Null
Start-Sleep -Seconds 30
'@
    [IO.File]::WriteAllText($mockHangPs1, $mockHangCode, [Text.Encoding]::UTF8)

    $outJson = Join-Path $testRoot 'harness_out.json'
    $harnessAhk = Join-Path $testRoot 'harness.ahk'
    $includeEnv = Join-Path $scriptsDir 'env.ahk'
    $includeGitCli = Join-Path $scriptsDir 'Utils\git_cli.ahk'
    $includeLoading = Join-Path $scriptsDir 'Utils\standard_loading_bar.ahk'
    $includeData = Join-Path $scriptsDir 'Utils\git_push_repos_data.ahk'
    $includeSync = Join-Path $scriptsDir 'Utils\act_repos_sync.ahk'
    $flowPs1 = Join-Path $scriptsDir 'infra\tools\Editor-GitStashFetchPull.ps1'

    $ahkCode = @"
#Requires AutoHotkey v2.0+
#SingleInstance Force
#Include "$(AhkEscape $includeEnv)"
#Include "$(AhkEscape $includeGitCli)"
#Include "$(AhkEscape $includeLoading)"
#Include "$(AhkEscape $includeData)"
#Include "$(AhkEscape $includeSync)"
Utils_EnsureGlobalEscapeHotkey() {
}

JsonEsc(s) {
    s := StrReplace(String(s), "\", "\\")
    s := StrReplace(s, '"', '\"')
    s := StrReplace(s, "``r", "\r")
    s := StrReplace(s, "``n", "\n")
    return s
}

; Force personal path resolution for test override entries.
global IS_WORK_ENVIRONMENT := false

; 1) Fault-isolated run: [dirty+upstream, missing, clean-ok]
repos := [
    { name: "DirtyUpstream", path: "$(AhkEscape $r1.Clone)", workPath: "$(AhkEscape $r1.Clone)", enabled: true },
    { name: "MissingRepo",   path: "$(AhkEscape $missingPath)", workPath: "$(AhkEscape $missingPath)", enabled: true },
    { name: "CleanOk",       path: "$(AhkEscape $r3.Clone)", workPath: "$(AhkEscape $r3.Clone)", enabled: true }
]
rep1 := ActReposSync_Run("", repos, "$(AhkEscape $flowPs1)")

; 2) Module-level error isolation (nonexistent flow script)
rep2 := ActReposSync_Run("", repos, "$(AhkEscape (Join-Path $testRoot 'missing_flow.ps1'))")

; 3) JSON unicode unescaping
sample := '{"ok":false,"didStash":true,"pulledUpdated":false,"failedStep":"Pull","error":"can\u0027t pull \"main\"\\line1\nline2"}'
parsed := ActReposSync_ParseResultJson(sample)

; 4) Pull error restores stash automatically (no data loss)
repPull := ActReposSync_Run("", [
    { name: "PullErr", path: "$(AhkEscape $rPullErr.Clone)", workPath: "$(AhkEscape $rPullErr.Clone)", enabled: true }
], "$(AhkEscape $flowPs1)")

; 5) Stash apply conflict preserves stash (never drops)
repConf := ActReposSync_Run("", [
    { name: "StashConflict", path: "$(AhkEscape $rConflict.Clone)", workPath: "$(AhkEscape $rConflict.Clone)", enabled: true }
], "$(AhkEscape $flowPs1)")

; 6) Outer timeout kill restores stranded stash via AHK safety net
repTime := ActReposSync_Run("", [
    { name: "TimeoutKill", path: "$(AhkEscape $rTimeout.Clone)", workPath: "$(AhkEscape $rTimeout.Clone)", enabled: true }
], "$(AhkEscape $mockHangPs1)", 2500)

; 7) Custom headlinePrefix for standalone #!+W [J] pull omits "Other Act startup..."
fmtPull := ActReposSync_FormatReport(repConf, { headlinePrefix: "Git pull finished" })

out := "{"
    . '"r1_ok":' . (rep1.ok ? "true" : "false")
    . ',"r1_updated":' . rep1.updatedCount
    . ',"r1_uptodate":' . rep1.upToDateCount
    . ',"r1_failed":' . rep1.failedCount
    . ',"r1_items":' . rep1.items.Length
    . ',"r1_moderr":"' . JsonEsc(rep1.moduleError) . '"'
    . ',"r1_i1_ok":' . (rep1.items.Length >= 1 && rep1.items[1].ok ? "true" : "false")
    . ',"r1_i1_stashed":' . (rep1.items.Length >= 1 && rep1.items[1].didStash ? "true" : "false")
    . ',"r1_i1_pulled":' . (rep1.items.Length >= 1 && rep1.items[1].pulledUpdated ? "true" : "false")
    . ',"r1_i2_ok":' . (rep1.items.Length >= 2 && rep1.items[2].ok ? "true" : "false")
    . ',"r1_i3_ok":' . (rep1.items.Length >= 3 && rep1.items[3].ok ? "true" : "false")
    . ',"r2_ok":' . (rep2.ok ? "true" : "false")
    . ',"r2_moderr":"' . JsonEsc(rep2.moduleError) . '"'
    . ',"j_ok":' . (parsed.ok ? "true" : "false")
    . ',"j_stash":' . (parsed.didStash ? "true" : "false")
    . ',"j_err":"' . JsonEsc(parsed.error) . '"'
    . ',"rp_ok":' . (repPull.ok ? "true" : "false")
    . ',"rp_step":"' . JsonEsc(repPull.items.Length >= 1 ? repPull.items[1].failedStep : "") . '"'
    . ',"rp_note":"' . JsonEsc(repPull.items.Length >= 1 ? repPull.items[1].note : "") . '"'
    . ',"rc_ok":' . (repConf.ok ? "true" : "false")
    . ',"rc_step":"' . JsonEsc(repConf.items.Length >= 1 ? repConf.items[1].failedStep : "") . '"'
    . ',"rc_note":"' . JsonEsc(repConf.items.Length >= 1 ? repConf.items[1].note : "") . '"'
    . ',"rt_ok":' . (repTime.ok ? "true" : "false")
    . ',"rt_step":"' . JsonEsc(repTime.items.Length >= 1 ? repTime.items[1].failedStep : "") . '"'
    . ',"rt_note":"' . JsonEsc(repTime.items.Length >= 1 ? repTime.items[1].note : "") . '"'
    . ',"fmt_headline":"' . JsonEsc(fmtPull.headline) . '"'
    . ',"fmt_log":"' . JsonEsc(fmtPull.logText) . '"'
    . "}"
FileAppend(out, "$(AhkEscape $outJson)", "UTF-8")
ExitApp 0
"@
    [IO.File]::WriteAllText($harnessAhk, $ahkCode, [Text.Encoding]::UTF8)

    $hPsi = New-Object System.Diagnostics.ProcessStartInfo
    $hPsi.FileName = $ahkExe
    $hPsi.Arguments = "/ErrorStdOut `"$harnessAhk`""
    $hPsi.WorkingDirectory = $scriptsDir
    $hPsi.UseShellExecute = $false
    $hPsi.RedirectStandardOutput = $true
    $hPsi.RedirectStandardError = $true
    $proc = [System.Diagnostics.Process]::Start($hPsi)
    $hOut = $proc.StandardOutput.ReadToEnd()
    $hErr = $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    if (-not (Test-Path -LiteralPath $outJson)) {
        throw "harness.ahk exited $($proc.ExitCode) without writing output. stdout=[$hOut] stderr=[$hErr]"
    }
    $res = Get-Content -LiteralPath $outJson -Raw -Encoding UTF8 | ConvertFrom-Json

    # Case 1: dirty + upstream pulled & stash applied
    $readme = Get-Content -LiteralPath (Join-Path $r1.Clone 'README.md') -Raw
    $untracked = Get-Content -LiteralPath (Join-Path $r1.Clone 'local_untracked.txt') -Raw
    $hasUp = Test-Path -LiteralPath (Join-Path $r1.Clone 'upstream.txt')
    $stashCount = @(git -C $r1.Clone stash list).Count
    Write-Case 'dirty-upstream-stash-pull-apply' (
        $proc.ExitCode -eq 0 -and
        $res.r1_i1_ok -eq $true -and
        $res.r1_i1_stashed -eq $true -and
        $res.r1_i1_pulled -eq $true -and
        $hasUp -and
        ($readme -match 'local-edit') -and
        ($untracked -match 'untracked-ok') -and
        $stashCount -eq 0
    ) ("exit=$($proc.ExitCode) i1_ok=$($res.r1_i1_ok) stashed=$($res.r1_i1_stashed) pulled=$($res.r1_i1_pulled) hasUp=$hasUp stashCount=$stashCount moderr=$($res.r1_moderr)")

    # Case 2: fault isolation across 3 repos
    Write-Case 'fault-isolation-continues-loop' (
        $res.r1_ok -eq $false -and
        $res.r1_items -eq 3 -and
        $res.r1_updated -eq 1 -and
        $res.r1_failed -eq 1 -and
        $res.r1_uptodate -eq 1 -and
        $res.r1_i2_ok -eq $false -and
        $res.r1_i3_ok -eq $true
    ) ("ok=$($res.r1_ok) items=$($res.r1_items) updated=$($res.r1_updated) failed=$($res.r1_failed) uptodate=$($res.r1_uptodate) i2=$($res.r1_i2_ok) i3=$($res.r1_i3_ok)")

    # Case 3: module-level error isolation
    Write-Case 'module-error-does-not-exit' (
        $res.r2_ok -eq $false -and
        ($res.r2_moderr -match 'not found')
    ) ("r2_ok=$($res.r2_ok) moderr=$($res.r2_moderr)")

    # Case 4: JSON unicode unescaping
    $expectedErr = "can't pull `"main`"\line1`nline2"
    Write-Case 'json-unicode-unescape' (
        $res.j_ok -eq $false -and
        $res.j_stash -eq $true -and
        $res.j_err -eq $expectedErr
    ) ("j_err=[$($res.j_err)] expected=[$expectedErr]")

    # Case 5: pull error restores stash automatically (zero data loss)
    $rpLocal = Get-Content -LiteralPath (Join-Path $rPullErr.Clone 'local.txt') -Raw
    $rpUntracked = if (Test-Path -LiteralPath (Join-Path $rPullErr.Clone 'keep_untracked.txt')) {
        Get-Content -LiteralPath (Join-Path $rPullErr.Clone 'keep_untracked.txt') -Raw
    } else { '' }
    $rpStashCount = @(git -C $rPullErr.Clone stash list).Count
    Write-Case 'pull-error-restores-stash-no-data-loss' (
        $res.rp_ok -eq $false -and
        $res.rp_step -eq 'Pull' -and
        ($res.rp_note -match 'restored') -and
        ($rpLocal -match 'keep-tracked-after-pull-err') -and
        ($rpUntracked -match 'keep-untracked-after-pull-err') -and
        $rpStashCount -eq 0
    ) ("rp_ok=$($res.rp_ok) step=$($res.rp_step) note=[$($res.rp_note)] stash=$rpStashCount")

    # Case 6: stash apply conflict preserves stash (never drops)
    $rcStashCount = @(git -C $rConflict.Clone stash list).Count
    Write-Case 'stash-apply-conflict-preserves-stash' (
        $res.rc_ok -eq $false -and
        $res.rc_step -eq 'StashPop' -and
        ($res.rc_note -match 'stash@\{0\}') -and
        $rcStashCount -ge 1
    ) ("rc_ok=$($res.rc_ok) step=$($res.rc_step) note=[$($res.rc_note)] stash=$rcStashCount")

    # Case 7: outer timeout kill restores stranded stash via AHK safety net
    $rtReadme = Get-Content -LiteralPath (Join-Path $rTimeout.Clone 'README.md') -Raw
    $rtUntracked = if (Test-Path -LiteralPath (Join-Path $rTimeout.Clone 'untracked_timeout.txt')) {
        Get-Content -LiteralPath (Join-Path $rTimeout.Clone 'untracked_timeout.txt') -Raw
    } else { '' }
    $rtStashCount = @(git -C $rTimeout.Clone stash list).Count
    Write-Case 'outer-timeout-kill-restores-stranded-stash' (
        $res.rt_ok -eq $false -and
        $res.rt_step -eq 'Timeout' -and
        ($res.rt_note -match 'restored') -and
        ($rtReadme -match 'tracked-before-timeout') -and
        ($rtUntracked -match 'untracked-before-timeout') -and
        $rtStashCount -eq 0
    ) ("rt_ok=$($res.rt_ok) step=$($res.rt_step) note=[$($res.rt_note)] stash=$rtStashCount")

    # Case 8: custom headlinePrefix omits "Other Act startup"
    Write-Case 'custom-headline-prefix-format' (
        ($res.fmt_headline -match '^.*Git pull finished') -and
        ($res.fmt_log -notmatch 'Other Act startup') -and
        ($res.fmt_log -match 'Win\+Alt\+Shift\+W')
    ) ("headline=[$($res.fmt_headline)] log=[$($res.fmt_log)]")

    # Case 5: static modal stays open until OK is clicked
    $modalAhk = Join-Path $testRoot 'modal_test.ahk'
    $modalCode = @"
#Requires AutoHotkey v2.0+
#SingleInstance Force
#Include "$(AhkEscape $includeEnv)"
#Include "$(AhkEscape $includeGitCli)"
#Include "$(AhkEscape $includeLoading)"
#Include "$(AhkEscape $includeData)"
#Include "$(AhkEscape $includeSync)"
Utils_EnsureGlobalEscapeHotkey() {
}
report := {
    ok: false,
    envName: "Personal",
    finishedAt: "2026-12-29 12:00:00",
    totalConfigured: 2,
    totalActive: 2,
    updatedCount: 1,
    upToDateCount: 0,
    failedCount: 1,
    skippedDupCount: 0,
    moduleError: "",
    items: [
        { name: "RepoA", path: "C:\Temp\RepoA", ok: true, status: "Updated (pulled new changes)", detail: "", note: "", didStash: false, pulledUpdated: true, failedStep: "" },
        { name: "RepoB", path: "C:\Temp\RepoB", ok: false, status: "Failed at Pull", detail: "non-fast-forward", note: "Local changes were restored from stash.", didStash: true, pulledUpdated: false, failedStep: "Pull" }
    ]
}
ActReposSync_ShowSummaryModal(report, { clipAngelOk: true })
ExitApp 0
"@
    [IO.File]::WriteAllText($modalAhk, $modalCode, [Text.Encoding]::UTF8)

    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class WinApiActTest {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")]
    public static extern bool EnumWindows(EnumProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")]
    public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool IsWindow(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr FindWindowEx(IntPtr parentHandle, IntPtr childAfter, string className, string windowTitle);
    [DllImport("user32.dll")]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    public static IntPtr FindVisibleWindowByPidAndTitle(uint targetPid, string title) {
        IntPtr found = IntPtr.Zero;
        EnumWindows((h, l) => {
            uint pid;
            GetWindowThreadProcessId(h, out pid);
            if (pid == targetPid && IsWindowVisible(h)) {
                var sb = new StringBuilder(512);
                GetWindowText(h, sb, 512);
                if (sb.ToString() == title) {
                    found = h;
                    return false;
                }
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }
}
"@
    $modalProc = Start-Process -FilePath $ahkExe -ArgumentList "`"$modalAhk`"" -WorkingDirectory $scriptsDir -PassThru
    $expectedTitle = 'Act ' + [char]0x2014 + ' Startup Repo Sync Log'
    $deadline = [datetime]::UtcNow.AddSeconds(8)
    $hwnd = [IntPtr]::Zero
    while ([datetime]::UtcNow -lt $deadline) {
        $hwnd = [WinApiActTest]::FindVisibleWindowByPidAndTitle([uint32]$modalProc.Id, $expectedTitle)
        if ($hwnd -ne [IntPtr]::Zero) { break }
        if ($modalProc.HasExited) { break }
        Start-Sleep -Milliseconds 100
    }
    $appeared = ($hwnd -ne [IntPtr]::Zero)
    Start-Sleep -Milliseconds 2500
    $stillOpen = $appeared -and [WinApiActTest]::IsWindow($hwnd) -and (-not $modalProc.HasExited)
    $closedAfterOk = $false
    if ($stillOpen) {
        $okBtn = [WinApiActTest]::FindWindowEx($hwnd, [IntPtr]::Zero, 'Button', 'OK')
        if ($okBtn -ne [IntPtr]::Zero) {
            [void][WinApiActTest]::SendMessage($okBtn, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) # BM_CLICK
        }
        $closedAfterOk = $modalProc.WaitForExit(5000) -and ($modalProc.ExitCode -eq 0)
    }
    if (-not $modalProc.HasExited) {
        try { $modalProc.Kill(); $modalProc.WaitForExit(2000) | Out-Null } catch {}
    }
    Write-Case 'static-modal-stays-open-and-closes-on-ok' (
        $appeared -and $stillOpen -and $closedAfterOk
    ) ("appeared=$appeared stillOpen=$stillOpen closedAfterOk=$closedAfterOk exit=$($modalProc.ExitCode) title=$expectedTitle")

    # Case 10: non-blocking modal (waitClose := false) returns immediately and closes on OK
    $nbAhk = Join-Path $testRoot 'modal_nb_test.ahk'
    $nbFlag = Join-Path $testRoot 'nb_returned.txt'
    $nbCode = @"
#Requires AutoHotkey v2.0+
#SingleInstance Force
#Include "$(AhkEscape $includeEnv)"
#Include "$(AhkEscape $includeGitCli)"
#Include "$(AhkEscape $includeLoading)"
#Include "$(AhkEscape $includeData)"
#Include "$(AhkEscape $includeSync)"
Utils_EnsureGlobalEscapeHotkey() {
}
report := {
    ok: false,
    envName: "Personal",
    finishedAt: "2026-12-29 12:00:00",
    totalConfigured: 1,
    totalActive: 1,
    updatedCount: 0,
    upToDateCount: 0,
    failedCount: 1,
    skippedDupCount: 0,
    moduleError: "",
    items: [
        { name: "RepoX", path: "C:\Temp\RepoX", ok: false, status: "Failed at Pull", detail: "conflict", note: "No data lost", didStash: true, pulledUpdated: false, failedStep: "Pull" }
    ]
}
ActReposSync_ShowSummaryModal(report, { title: "Git Pull Repos Sync Log Test", headlinePrefix: "Git pull finished" }, 0, false)
FileAppend("returned", "$(AhkEscape $nbFlag)", "UTF-8")
OnMessage(0x0010, (*) => ExitApp(0))
SetTimer(() => (WinExist("Git Pull Repos Sync Log Test") ? 0 : ExitApp(0)), 100)
Persistent(true)
"@
    [IO.File]::WriteAllText($nbAhk, $nbCode, [Text.Encoding]::UTF8)
    $nbProc = Start-Process -FilePath $ahkExe -ArgumentList "`"$nbAhk`"" -WorkingDirectory $scriptsDir -PassThru
    $nbDeadline = [datetime]::UtcNow.AddSeconds(8)
    $nbHwnd = [IntPtr]::Zero
    while ([datetime]::UtcNow -lt $nbDeadline) {
        $nbHwnd = [WinApiActTest]::FindVisibleWindowByPidAndTitle([uint32]$nbProc.Id, 'Git Pull Repos Sync Log Test')
        if ($nbHwnd -ne [IntPtr]::Zero) { break }
        if ($nbProc.HasExited) { break }
        Start-Sleep -Milliseconds 100
    }
    $nbAppeared = ($nbHwnd -ne [IntPtr]::Zero)
    $nbReturnedWhileOpen = $nbAppeared -and (Test-Path -LiteralPath $nbFlag) -and (-not $nbProc.HasExited)
    $nbClosedAfterOk = $false
    if ($nbReturnedWhileOpen) {
        $nbOk = [WinApiActTest]::FindWindowEx($nbHwnd, [IntPtr]::Zero, 'Button', 'OK')
        if ($nbOk -ne [IntPtr]::Zero) {
            [void][WinApiActTest]::SendMessage($nbOk, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
        }
        $nbClosedAfterOk = $nbProc.WaitForExit(5000) -and ($nbProc.ExitCode -eq 0)
    }
    if (-not $nbProc.HasExited) {
        try { $nbProc.Kill(); $nbProc.WaitForExit(2000) | Out-Null } catch {}
    }
    Write-Case 'non-blocking-modal-returns-and-closes-on-ok' (
        $nbAppeared -and $nbReturnedWhileOpen -and $nbClosedAfterOk
    ) ("appeared=$nbAppeared returnedWhileOpen=$nbReturnedWhileOpen closedAfterOk=$nbClosedAfterOk exit=$($nbProc.ExitCode)")
}
finally {
    try {
        if (Test-Path -LiteralPath $testRoot) {
            Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    } catch {}
}

Write-Host ""
Write-Host "Summary: $passed passed, $failed failed"
if ($failed -gt 0) { exit 1 }
exit 0
