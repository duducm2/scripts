param(
    [string]$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..\..")).Path
)

$ErrorActionPreference = "Stop"

$ahkCandidates = @(
    "$env:LOCALAPPDATA\Programs\AutoHotkey\v2\AutoHotkey64.exe",
    "$env:ProgramFiles\AutoHotkey\v2\AutoHotkey64.exe",
    "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe"
)

$ahkExe = $ahkCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $ahkExe) {
    Write-Error "AutoHotkey64.exe (v2) not found in standard locations."
    exit 2
}

$entryScripts = @(
    "Act.ahk",
    "Shift keys.ahk",
    "Utils.ahk",
    "WindowManagement.ahk",
    "AppLaunchers.ahk",
    "Gemini.ahk",
    "Outlook.ahk",
    "Microsoft Teams.ahk",
    "Spotify.ahk",
    "mousemaster.ahk",
    "Utils\web_servers_warmup.ahk"
)

$failed = 0
foreach ($rel in $entryScripts) {
    $full = Join-Path $RepoRoot $rel
    if (-not (Test-Path $full)) {
        Write-Host "[FAIL] Missing script: $rel" -ForegroundColor Red
        $failed++
        continue
    }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $ahkExe
    $psi.Arguments = "/ErrorStdOut /Validate `"$full`""
    $psi.WorkingDirectory = $RepoRoot
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true

    $proc = [System.Diagnostics.Process]::Start($psi)
    $stdout = $proc.StandardOutput.ReadToEnd()
    $stderr = $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    $ec = $proc.ExitCode

    if ($ec -ne 0) {
        Write-Host "[FAIL] $rel (exit $ec)" -ForegroundColor Red
        $combined = ($stdout + $stderr).Trim()
        if ($combined) { Write-Host $combined }
        $failed++
    } else {
        Write-Host "[OK]   $rel"
    }
}

if ($failed -gt 0) {
    Write-Error "$failed script(s) failed AutoHotkey v2 /Validate."
    exit 1
}

Write-Host "All $($entryScripts.Count) AutoHotkey entry scripts passed /Validate."
exit 0
