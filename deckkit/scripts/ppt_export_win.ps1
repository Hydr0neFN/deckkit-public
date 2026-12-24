# PowerPoint .pptx -> PDF through COM (Windows). Untested on macOS (see DESIGN, Revision).
# Usage: powershell -NoProfile -ExecutionPolicy Bypass -File ppt_export_win.ps1 -InPath in.pptx -OutPath out.pdf
# Works on a copy under %TEMP%, attaches to a running PowerPoint if there is one and never quits
# it, closes only the presentation it opened, and quits PowerPoint only if this script started it.
param(
    [Parameter(Mandatory = $true)][string]$InPath,
    [Parameter(Mandatory = $true)][string]$OutPath,
    [string]$WorkDir = ''   # work folder chosen by the caller (so it can remove it if this script is killed)
)
$ErrorActionPreference = 'Stop'
$in = (Resolve-Path -LiteralPath $InPath).Path
$out = [System.IO.Path]::GetFullPath($OutPath).Replace('/', '\')
$outDir = [System.IO.Path]::GetDirectoryName($out)
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$work = $WorkDir
if (-not $work) { $work = Join-Path ([System.IO.Path]::GetTempPath()) ('deckkit-export-' + [guid]::NewGuid().ToString('N')) }
New-Item -ItemType Directory -Path $work | Out-Null
$tmpIn = Join-Path $work 'export.pptx'
$tmpPdf = Join-Path $work 'export.pdf'
Copy-Item -LiteralPath $in -Destination $tmpIn

$wasRunning = [bool](Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)
$app = $null
$pres = $null
$oldAlerts = $null
try {
    # New-Object -ComObject returns the running instance when PowerPoint is already open
    $app = New-Object -ComObject PowerPoint.Application
    $oldAlerts = $app.DisplayAlerts
    $app.DisplayAlerts = 1   # ppAlertsNone
    # Open(FileName, ReadOnly = msoTrue, Untitled = msoFalse, WithWindow = msoFalse)
    $pres = $app.Presentations.Open($tmpIn, -1, 0, 0)
    $pres.SaveAs($tmpPdf, 32)   # ppSaveAsPDF
    $pres.Close()
    $pres = $null
    Copy-Item -LiteralPath $tmpPdf -Destination $out -Force
    Write-Output $out
}
finally {
    if ($pres -ne $null) { try { $pres.Close() } catch {} }
    if ($app -ne $null) {
        if ($oldAlerts -ne $null) { try { $app.DisplayAlerts = $oldAlerts } catch {} }
        if (-not $wasRunning) { try { $app.Quit() } catch {} }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
    if ($pres -ne $null) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
    # the work dir only holds copies this script made
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
