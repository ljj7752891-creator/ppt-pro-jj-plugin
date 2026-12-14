param(
    [Parameter(Mandatory = $true)]
    [string]$PptxPath,

    [Parameter(Mandatory = $true)]
    [string]$OutDir,

    [int]$Width = 1920,

    [string]$Prefix = "slide",

    [switch]$ReuseRunning
)

$ErrorActionPreference = "Stop"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $utf8NoBom
$OutputEncoding = $utf8NoBom

$absPptx = (Resolve-Path -LiteralPath $PptxPath).Path
if (-not (Test-Path -LiteralPath $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}
$absOutDir = (Resolve-Path -LiteralPath $OutDir).Path

$wasRunning = [bool](Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)
if ($wasRunning -and -not $ReuseRunning) {
    $refused = [ordered]@{
        ok              = $false
        backend         = "powerpoint-com"
        refused         = $true
        reused_instance = $false
        count           = 0
        dir             = $null
        files           = @()
        error           = "PowerPoint (POWERPNT) is currently running. Refusing to attach to avoid closing unsaved decks or polluting global COM settings (exit code 2). Close PowerPoint first, or pass -ReuseRunning to attach safely without Quit()."
    }
    $refused | ConvertTo-Json -Depth 4
    exit 2
}

$runDir = Join-Path $absOutDir ("render_" + (Get-Date -Format "yyyyMMdd_HHmmss") + "_$PID")
New-Item -ItemType Directory -Path $runDir -Force | Out-Null

$ppt = $null
$pres = $null
$ownInstance = -not $wasRunning
$result = [ordered]@{
    ok              = $false
    backend         = "powerpoint-com"
    refused         = $false
    reused_instance = $wasRunning
    width           = $Width
    height          = 0
    slide_width_pt  = 0.0
    slide_height_pt = 0.0
    aspect_ratio    = $null
    count           = 0
    dir             = $runDir
    files           = @()
    error           = $null
}

try {
    $ppt = New-Object -ComObject PowerPoint.Application
    if ($ownInstance) {
        # Only set global Application flags when we own a fresh instance
        try { $ppt.DisplayAlerts = 1 } catch {}       # ppAlertsNone
        try { $ppt.AutomationSecurity = 3 } catch {}  # msoAutomationSecurityForceDisable
    }

    # Open(FileName, ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0))
    $pres = $ppt.Presentations.Open($absPptx, -1, 0, 0)
    $sw = [double]$pres.PageSetup.SlideWidth
    $sh = [double]$pres.PageSetup.SlideHeight
    $ratio = if ($sw -gt 0) { $sh / $sw } else { 9.0 / 16.0 }
    $height = [int][math]::Round($Width * $ratio)

    $result.slide_width_pt = [math]::Round($sw, 2)
    $result.slide_height_pt = [math]::Round($sh, 2)
    $result.height = $height
    if ($sh -gt 0) {
        $ar = $sw / $sh
        if ([math]::Abs($ar - (16.0 / 9.0)) -lt 0.02) { $result.aspect_ratio = "16:9" }
        elseif ([math]::Abs($ar - (4.0 / 3.0)) -lt 0.02) { $result.aspect_ratio = "4:3" }
        else { $result.aspect_ratio = ("{0:N2}:1" -f $ar) }
    }

    $count = $pres.Slides.Count
    for ($i = 1; $i -le $count; $i++) {
        $num = "{0:D3}" -f $i
        $outPng = Join-Path $runDir "${Prefix}_${num}.png"
        $pres.Slides.Item($i).Export($outPng, "PNG", $Width, $height)
        $f = Get-Item -LiteralPath $outPng -ErrorAction SilentlyContinue
        if ($null -eq $f -or $f.Length -le 1024) {
            throw "Slide $i export produced missing or empty PNG ($outPng)"
        }
        $result.files += $outPng
    }

    $result.count = $result.files.Count
    $result.ok = ($result.count -eq $count)
    if (-not $result.ok) {
        $result.error = "Export count mismatch: $($result.count)/$count"
    }
}
catch {
    $result.error = $_.Exception.Message
}
finally {
    if ($null -ne $pres) {
        try { $pres.Close() } catch {}
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
    }
    if ($ownInstance -and $null -ne $ppt) {
        try { $ppt.Quit() } catch {}
    }
    if ($null -ne $ppt) {
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$result | ConvertTo-Json -Depth 4
if (-not $result.ok) { exit 1 }
