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

    $outJson = Join-Path $testRoot 'harness_out.json'
    $harnessAhk = Join-Path $testRoot 'harness.ahk'
    $includeEnv = Join-Path $scriptsDir 'env.ahk'
    $includeGitCli = Join-Path $scriptsDir 'Utils\git_cli.ahk'
    $includeLoading = Join-Path $scriptsDir 'Utils\standard_loading_bar.ahk'
    $includeData = Join-Path $scriptsDir 'Utils\git_push_repos_data.ahk'
    $includeSync = Join-Path $scriptsDir 'Utils\act_repos_sync.ahk'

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
rep1 := ActReposSync_Run("", repos)

; 2) Module-level error isolation (nonexistent flow script)
rep2 := ActReposSync_Run("", repos, "$(AhkEscape (Join-Path $testRoot 'missing_flow.ps1'))")

; 3) JSON unicode unescaping
sample := '{"ok":false,"didStash":true,"pulledUpdated":false,"failedStep":"Pull","error":"can\u0027t pull \"main\"\\line1\nline2"}'
parsed := ActReposSync_ParseResultJson(sample)

out := "{"
    . '"r1_ok":' . (rep1.ok ? "true" : "false")
    . ',"r1_updated":' . rep1.updatedCount
    . ',"r1_uptodate":' . rep1.upToDateCount
    . ',"r1_failed":' . rep1.failedCount
    . ',"r1_items":' . rep1.items.Length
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
    . "}"
FileAppend(out, "$(AhkEscape $outJson)", "UTF-8")
ExitApp 0
"@
    [IO.File]::WriteAllText($harnessAhk, $ahkCode, [Text.Encoding]::UTF8)

    $proc = Start-Process -FilePath $ahkExe -ArgumentList "`"$harnessAhk`"" -WorkingDirectory $scriptsDir -PassThru -Wait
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
    ) ("exit=$($proc.ExitCode) i1_ok=$($res.r1_i1_ok) stashed=$($res.r1_i1_stashed) pulled=$($res.r1_i1_pulled) hasUp=$hasUp stashCount=$stashCount")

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
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);
    [DllImport("user32.dll")]
    public static extern bool IsWindow(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr FindWindowEx(IntPtr parentHandle, IntPtr childAfter, string className, string windowTitle);
    [DllImport("user32.dll")]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
}
"@
    $modalProc = Start-Process -FilePath $ahkExe -ArgumentList "`"$modalAhk`"" -WorkingDirectory $scriptsDir -PassThru
    $deadline = [datetime]::UtcNow.AddSeconds(8)
    $hwnd = [IntPtr]::Zero
    while ([datetime]::UtcNow -lt $deadline) {
        $hwnd = [WinApiActTest]::FindWindow($null, 'Act — Startup Repo Sync Log')
        if ($hwnd -ne [IntPtr]::Zero) { break }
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
        try { $modalProc.Kill() } catch {}
    }
    Write-Case 'static-modal-stays-open-and-closes-on-ok' (
        $appeared -and $stillOpen -and $closedAfterOk
    ) ("appeared=$appeared stillOpen=$stillOpen closedAfterOk=$closedAfterOk exit=$($modalProc.ExitCode)")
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
