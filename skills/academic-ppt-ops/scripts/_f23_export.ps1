# _f23_export.ps1 — Render one slide of a deck to PNG via PowerPoint COM.
# Platform: Windows only, requires a locally installed Microsoft PowerPoint
# (COM automation). Not usable on macOS/Linux or with PowerPoint online.
# Usage: powershell -File _f23_export.ps1 -Deck <deck.pptx> -OutDir <dir> [-Slide 1]
# Kills stray POWERPNT processes first (a hung invisible instance blocks export).
param(
    [Parameter(Mandatory=$true)][string]$Deck,
    [Parameter(Mandatory=$true)][string]$OutDir,
    [int]$Slide = 1,
    [int]$Width = 1600,
    [int]$Height = 900
)
$ErrorActionPreference = "Stop"
Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 2
$Deck = (Resolve-Path $Deck).Path
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$OutDir = (Resolve-Path $OutDir).Path
$app = New-Object -ComObject PowerPoint.Application
try {
    $pres = $app.Presentations.Open($Deck, $true, $false, $false)
    $png = Join-Path $OutDir ("slide" + $Slide + ".png")
    $pres.Slides.Item($Slide).Export($png, "PNG", $Width, $Height)
    Write-Host ("exported " + $png)
    $pres.Close()
} finally {
    if ($app.Presentations.Count -eq 0) { $app.Quit() }
}
