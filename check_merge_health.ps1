# One-line health check for the "Merge to One PDF" Send To tool.
# Run after any Python upgrade (or whenever in doubt):
#
#   powershell -ExecutionPolicy Bypass -File check_merge_health.ps1
#
# It verifies the Send To shortcut, then runs the REAL launch chain
# (launcher.js resolves an interpreter exactly as a click does, and the
# script checks -- and if necessary installs -- its own dependencies, so the
# first run after an upgrade can take a minute or two).
# The last line is the verdict: "OK: ..." or "FAIL: <cause> <fix>".
# Exit code: 0 = a merge would work right now, 1 = it would not.

# Explicit: when the installer calls this script it would otherwise inherit
# 'Stop', under which Windows PowerShell turns any stderr line from cscript
# into a terminating error instead of a FAIL verdict.
$ErrorActionPreference = 'Continue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$launcher = Join-Path $here 'launcher.js'
if (-not (Test-Path -LiteralPath $launcher)) {
    Write-Host "FAIL: launcher.js is missing from $here -- restore it, then run install_sendto_shortcut.ps1."
    exit 1
}

# The shortcut itself is part of the launch path; a stale one (pointing at a
# deleted program, or at a moved copy of this folder) can fail without a word.
$lnkPath = Join-Path $env:APPDATA 'Microsoft\Windows\SendTo\Merge to One PDF.lnk'
if (-not (Test-Path -LiteralPath $lnkPath)) {
    Write-Host "FAIL: the Send To shortcut is missing -- run install_sendto_shortcut.ps1."
    exit 1
}
$ws = New-Object -ComObject WScript.Shell
$lnk = $ws.CreateShortcut($lnkPath)
$targetOk = ($lnk.TargetPath -like '*\wscript.exe') -and
            (Test-Path -LiteralPath $lnk.TargetPath) -and
            ($lnk.Arguments.ToLower().Contains($launcher.ToLower())) -and
            ($lnk.Arguments.ToLower().Contains('//e:jscript')) -and
            ($lnk.Arguments.ToLower().Contains('//t:0'))
if (-not $targetOk) {
    Write-Host ("FAIL: the Send To shortcut runs '$($lnk.TargetPath) $($lnk.Arguments)' " +
                "instead of wscript.exe //E:jscript //T:0 with this folder's launcher.js -- run install_sendto_shortcut.ps1.")
    exit 1
}

Write-Host "Shortcut OK. Checking interpreter, components, and a test merge through Word (a minute or two if it has to install components)..."
# Capture the output: cscript exits 0 even when a script dies on a runtime
# error, so the verdict must be an explicit "OK:" line, not just exit code 0.
$out = & (Join-Path $env:WINDIR 'System32\cscript.exe') //nologo //E:jscript //T:0 $launcher --health 2>&1 |
    ForEach-Object { "$_" }
$code = $LASTEXITCODE
$out | ForEach-Object { Write-Host $_ }
$verdictOk = [bool]($out | Where-Object { $_ -like 'OK:*' })
if ($code -eq 0 -and $verdictOk) { exit 0 }
if ($code -eq 0 -and -not $verdictOk) {
    Write-Host "FAIL: the launcher ended without an OK verdict (see the output above) -- run install_sendto_shortcut.ps1."
}
exit 1
