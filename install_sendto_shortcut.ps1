# Installs (or repairs) the "Merge to One PDF" Send To tool.
# Re-runnable any time; safe after any Python upgrade.
#
#   powershell -ExecutionPolicy Bypass -File install_sendto_shortcut.ps1
#
# VERSION-AGNOSTIC: the Send To shortcut targets wscript.exe + launcher.js,
# which resolves a Python interpreter at every click, and the script installs
# its own dependencies for whatever Python is running. Nothing this installer
# writes names a Python version, so future upgrades cannot break the tool.
# (Never pin an interpreter path in the shortcut: a Python upgrade removes it,
# and the shortcut would then fail without a word.)
#
# What it does:
#   1. points the Send To shortcut at wscript.exe "launcher.js", first backing
#      up a differing existing shortcut (to LOCALAPPDATA, NOT into the SendTo
#      folder, where a backup would show up as a dead Send To entry),
#   2. runs check_merge_health.ps1, which exercises the real launch chain and
#      lets the tool install its dependencies for the current Python.
$ErrorActionPreference = 'Stop'

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$launcher = Join-Path $here 'launcher.js'
$script = Join-Path $here 'pdf_merge.pyw'
$health = Join-Path $here 'check_merge_health.ps1'
foreach ($f in @($launcher, $script, $health)) {
    if (-not (Test-Path -LiteralPath $f)) { throw "Missing file: $f" }
}

$appData = Join-Path $env:LOCALAPPDATA 'pdf-merge'
$backupDir = Join-Path $appData 'shortcut-backups'
New-Item -ItemType Directory -Force -Path $backupDir | Out-Null

# --- 1. Send To shortcut -> wscript.exe "launcher.js" ------------------------
$sendTo = Join-Path $env:APPDATA 'Microsoft\Windows\SendTo'
$lnkPath = Join-Path $sendTo 'Merge to One PDF.lnk'
$wscript = Join-Path $env:WINDIR 'System32\wscript.exe'
# //E:jscript: Script Host otherwise picks the engine from the .js file
# association, which an editor or installer may take over -- every click
# would then fail with "no script engine". //T:0: no machine-wide timeout.
$wantArgs = '//E:jscript //T:0 "' + $launcher + '"'
$ws = New-Object -ComObject WScript.Shell

if (Test-Path -LiteralPath $lnkPath) {
    $old = $ws.CreateShortcut($lnkPath)
    if ($old.TargetPath -ne $wscript -or $old.Arguments -ne $wantArgs) {
        $bak = Join-Path $backupDir ("Merge to One PDF.lnk.bak-" + (Get-Date -Format 'yyyyMMdd-HHmmss'))
        Copy-Item -LiteralPath $lnkPath -Destination $bak
        Write-Host "Backed up the previous shortcut to: $bak"
    }
}
$lnk = $ws.CreateShortcut($lnkPath)
$lnk.TargetPath = $wscript
$lnk.Arguments = $wantArgs
$lnk.WorkingDirectory = $here
$lnk.IconLocation = 'shell32.dll,71'
$lnk.Description = 'Merge selected documents into one ordered PDF'
$lnk.Save()
Write-Host "Shortcut installed: $lnkPath"
Write-Host "  -> $wscript $wantArgs"

# --- 2. prove it works right now (installs dependencies if needed) ----------
$ErrorActionPreference = 'Continue'
& $health
exit $LASTEXITCODE
