<#
.SYNOPSIS
  Dump the structure of an Origin .opju project.

.DESCRIPTION
  Opens a project read-only in a hidden Origin session and reports:
    - every worksheet
    - every graph page, with its project-explorer path, long name, and X/Y axis
      ranges
    - each graph's plot count and first/last dataset name when Origin's
      FindGraphLayer can resolve the window name

  Optionally exports every graph to PNG so the figures can be inspected.

  Nothing is saved. The project on disk is left untouched.

.NOTES
  Run this in its own PowerShell process. Wrap in a script file; do not paste
  into a long-lived interactive host.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File origin_probe.ps1 `
      -Project 'D:\data\MES.opju'

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File origin_probe.ps1 `
      -Project 'D:\data\MES.opju' -ExportDir 'C:\Temp\probe'
#>
param(
    [Parameter(Mandatory = $true)][string]$Project,
    [string]$ExportDir,
    [int]$WaitSeconds = 5
)

$ErrorActionPreference = 'Continue'

if (-not (Test-Path -LiteralPath $Project)) {
    Write-Output "ERROR: project not found: $Project"
    exit 1
}

if (Get-Process Origin64 -ErrorAction SilentlyContinue) {
    Write-Output "NOTE: Origin64.exe is already running. New-Object attaches to that"
    Write-Output "      instance; its current project is replaced by this one."
    Write-Output ""
}

$origin = New-Object -ComObject Origin.Application
$origin.Visible = 0

function Get-LabTalkString([string]$script) {
    $origin.Execute('string __probe$ = "";') | Out-Null
    $origin.Execute($script) | Out-Null
    return $origin.LTStr('__probe$')
}

Write-Output "PROJECT : $Project"
Write-Output ("LOADED  : " + $origin.Load($Project))
Start-Sleep -Seconds $WaitSeconds

# ---- worksheets -------------------------------------------------------------
$sheets = Get-LabTalkString 'doc -e W { __probe$ = __probe$ + "%H" + "|"; }'
$sheetList = $sheets -split '\|' | Where-Object { $_ }
Write-Output ""
Write-Output ("WORKSHEETS ({0}):" -f $sheetList.Count)
foreach ($s in $sheetList) { Write-Output "  $s" }

# ---- graph pages ------------------------------------------------------------
$pages = Get-LabTalkString 'doc -e P { __probe$ = __probe$ + "%H" + "|"; }'
$graphPages = ($pages -split '\|' | Where-Object { $_ }) | Where-Object { $_ -notlike 'sparkline*' }
$sparkCount = (($pages -split '\|' | Where-Object { $_ }) | Where-Object { $_ -like 'sparkline*' }).Count

Write-Output ""
Write-Output ("GRAPH PAGES ({0}), plus {1} sparkline helper page(s):" -f $graphPages.Count, $sparkCount)
Write-Output ""

$rows = @()
foreach ($g in $graphPages) {
    $origin.Execute("win -a $g;") | Out-Null
    Start-Sleep -Milliseconds 350

    $x = $origin.LTStr('layer.x.from') + ' -> ' + $origin.LTStr('layer.x.to')
    $y = $origin.LTStr('layer.y.from') + ' -> ' + $origin.LTStr('layer.y.to')

    $plots = 'n/a'
    $ds1 = 'n/a'
    $dsN = 'n/a'
    $path = 'n/a'
    try {
        $layer = $origin.FindGraphLayer($g)
        if ($null -ne $layer) {
            $plots = $layer.DataPlots.Count
            if ($plots -gt 0) {
                $ds1 = $layer.DataPlots.Item(0).GetDatasetName()
                $dsN = $layer.DataPlots.Item($plots - 1).GetDatasetName()
            }
            $path = $layer.PEPath
        }
    } catch { }

    Write-Output ("  {0,-18} path={1}" -f $g, $path)
    Write-Output ("      X: {0}    Y: {1}" -f $x, $y)
    Write-Output ("      plots: {0}    first dataset: {1}    last dataset: {2}" -f $plots, $ds1, $dsN)
    Write-Output ("      long name: {0}" -f $origin.LTStr('page.longname$'))
    Write-Output ""

    $rows += [pscustomobject]@{ Graph = $g; Path = $path; Plots = $plots; First = $ds1; Last = $dsN; XRange = $x; YRange = $y }
}

# ---- optional PNG export ----------------------------------------------------
if ($ExportDir) {
    New-Item -ItemType Directory -Force -Path $ExportDir | Out-Null
    Write-Output "EXPORTING PNGs to $ExportDir"
    foreach ($g in $graphPages) {
        $origin.Execute("win -a $g;") | Out-Null
        Start-Sleep -Milliseconds 400
        $ok = $origin.Execute('expGraph type:=png path:="' + $ExportDir + '" filename:="' + $g + '" overwrite:=1;')
        Write-Output ("  {0} -> {1}" -f $g, $ok)
        Start-Sleep -Milliseconds 800
    }
    Write-Output ""
}

# ---- cross-check against pre-existing notes ---------------------------------
$origin.Exit() | Out-Null
Write-Output "NOTE: nothing was saved; $Project is unchanged."
