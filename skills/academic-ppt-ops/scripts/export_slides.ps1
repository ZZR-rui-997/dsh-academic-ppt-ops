# -*- coding: utf-8 -*-
<# export_slides.ps1 — QA③ PowerPoint COM 导出（每页 PNG，供人工目检）
# 平台限制：仅 Windows + 本机已安装 Microsoft PowerPoint 时可用（COM 自动化）。
用法：powershell -File export_slides.ps1 <deck.pptx> <out_dir> [width] [height]
默认 1600x900。已打开的 PowerPoint 实例会被复用（不强制关闭用户的程序）。
#>
param(
    [Parameter(Mandatory=$true)][string]$Deck,
    [Parameter(Mandatory=$true)][string]$OutDir,
    [int]$Width = 1600,
    [int]$Height = 900
)
$ErrorActionPreference = "Stop"
$Deck = (Resolve-Path $Deck).Path
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
$OutDir = (Resolve-Path $OutDir).Path

try {
    $app = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
    Write-Host "reuse running PowerPoint"
} catch {
    $app = New-Object -ComObject PowerPoint.Application
}

try {
    $pres = $app.Presentations.Open($Deck, $true, $false, $false)  # ReadOnly, no window
    $i = 0
    foreach ($slide in $pres.Slides) {
        $i++
        $out = Join-Path $OutDir ("slide{0:D2}.png" -f $i)
        $slide.Export($out, "PNG", $Width, $Height) | Out-Null
        Write-Host "exported $out"
    }
    $pres.Close()
    Write-Host "done: $i slides"
} finally {
    # 不 Quit：复用场景下保留用户实例；独立实例留给调用方决定
}
