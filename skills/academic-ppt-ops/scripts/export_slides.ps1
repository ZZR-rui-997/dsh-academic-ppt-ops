# -*- coding: utf-8 -*-
<# export_slides.ps1 — QA③ PowerPoint COM 导出（每页 PNG，供人工目检）
用法：powershell -File export_slides.ps1 <deck.pptx> <out_dir> [width] [height]
默认 1600x900。优先复用运行中的 PowerPoint 实例（不强制关闭用户的程序）；
WPS 等工具打包的 deck 在 WithWindow:=false 下会 E_FAIL（2026-12-04 待定参数.pptx 实证），
自动带窗口重开；实例不可用（僵尸 RCW）时换新实例再试。
-LiveManifest：每页导出后立即把 manifest.json 增量写盘（构建中面板轮询即可看到逐页出现，F29）。
F33 双引擎：-Engine auto（默认）= WPS(KWPP.Application) 优先、PowerPoint 回退（Office 未激活机器实测 WPS 全链可用）；
wps / office 强制指定引擎。两引擎共用同一 Open/Export 重试与 LiveManifest 逻辑。
#>
param(
    [Parameter(Mandatory=$true)][string]$Deck,
    [Parameter(Mandatory=$true)][string]$OutDir,
    [int]$Width = 1600,
    [int]$Height = 900,
    [switch]$LiveManifest,
    [string]$Engine = "auto"   # auto | wps | office（F33：auto=WPS 优先回退 PowerPoint）
)
$ErrorActionPreference = "Stop"
$Deck = (Resolve-Path $Deck).Path
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
$OutDir = (Resolve-Path $OutDir).Path

function Open-Deck([object]$App, [string]$Path) {
    # ReadOnly=true；先无窗口，E_FAIL 则带窗口重开（WPS 打包文件必需）；忙拒绝(RPC_E_CALL_REJECTED)重试
    foreach ($withWin in @($false, $true)) {
        for ($attempt = 1; $attempt -le 15; $attempt++) {
            try { return $App.Presentations.Open($Path, $true, $false, $withWin) }
            catch {
                $msg = [string]$_.Exception.Message
                Write-Host ("open WithWindow={0} attempt {1} failed: {2}" -f $withWin, $attempt, $msg)
                if ($msg -match "0x80010001" -or $msg -match "RPC_E_CALL_REJECTED") { Start-Sleep -Seconds 1; continue }
                break   # 其它错误（E_FAIL 等）：换下一个窗口模式
            }
        }
    }
    return $null
}

# ---- F29 增量 manifest（-LiveManifest 时每页导出即写盘，面板轮询逐页出现）----
$Script:DeckName = [System.IO.Path]::GetFileName($Deck)
function Write-LiveLog([string]$Msg) {
    if (-not $LiveManifest) { return }
    try {
        $mp = Join-Path $OutDir "manifest.json"
        $m = $null
        if (Test-Path $mp) {
            try { $m = Get-Content $mp -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $m = $null }
        }
        if ($null -eq $m) { $m = @{ deck = $Script:DeckName; out_dir = $OutDir; slides = 0; pages = @() } }
        $log = @()
        if ($m.PSObject.Properties['log'] -and $m.log) { $log = @($m.log) }
        $log += @{ t = (Get-Date).ToString("HH:mm:ss"); msg = $Msg }
        if ($log.Count -gt 60) { $log = @($log | Select-Object -Last 60) }
        $m | Add-Member -NotePropertyName log -NotePropertyValue $log -Force
        $m | Add-Member -NotePropertyName updated -NotePropertyValue ((Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")) -Force
        $json = $m | ConvertTo-Json -Depth 4
        [System.IO.File]::WriteAllText($mp, $json, (New-Object System.Text.UTF8Encoding($false)))
    } catch { Write-Host ("live log write failed: " + $_.Exception.Message) }
}

function Write-LiveManifest([int]$Done, [bool]$Finished) {
    if (-not $LiveManifest) { return }
    try {
        $pages = @()
        Get-ChildItem -Path $OutDir -Filter "slide*.png" |
            Where-Object { $_.Name -match "^slide(\d+)\.png$" } |
            Sort-Object { [int]$Matches[1] } | ForEach-Object {
                $pages += @{ page = [int]$Matches[1]; png = $_.FullName; errors = @(); warnings = @() }
            }
        $m = @{ deck = $Script:DeckName; out_dir = $OutDir; slides = $pages.Count;
                updated = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss");
                building = (-not $Finished); pages = $pages }
        # F30：保留既有 log（Write-LiveLog 追加的条目不被覆盖）
        $mp = Join-Path $OutDir "manifest.json"
        if (Test-Path $mp) {
            try {
                $prev = Get-Content $mp -Raw -Encoding UTF8 | ConvertFrom-Json
                if ($prev.PSObject.Properties['log'] -and $prev.log) {
                    $m.log = @($prev.log)
                }
            } catch {}
        }
        $json = $m | ConvertTo-Json -Depth 4
        [System.IO.File]::WriteAllText((Join-Path $OutDir "manifest.json"), $json,
            (New-Object System.Text.UTF8Encoding($false)))
    } catch { Write-Host ("live manifest write failed: " + $_.Exception.Message) }
}

$Script:Engine = "unknown"
function New-WpsApp {
    try {
        $a = New-Object -ComObject KWPP.Application
        $null = $a.Version
        return $a
    } catch { return $null }
}
function New-PptApp {
    try {
        $a = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
        $null = $a.Version
        Write-Host "reuse running PowerPoint"
        return $a
    } catch {
        try {
            $a = New-Object -ComObject PowerPoint.Application
            Start-Sleep -Seconds 2   # 让实例完成初始化，避免立刻调用吃 RPC_E_CALL_REJECTED
            Write-Host "new PowerPoint instance"
            return $a
        } catch { return $null }
    }
}
# F33 双引擎：auto = WPS(KWPP) 优先（本机 Office 可能未激活，2026-12-04 实证），打不开回退 PowerPoint。
$app = $null
$pres = $null
$engineOrder = @()
if ($Engine -eq "wps") { $engineOrder = @("wps") }
elseif ($Engine -eq "office") { $engineOrder = @("ppt") }
else { $engineOrder = @("wps", "ppt") }
foreach ($eng in $engineOrder) {
    if ($eng -eq "wps") { $app = New-WpsApp; if ($app) { Write-Host "engine: WPS (KWPP.Application)" } }
    else { $app = New-PptApp }
    if (-not $app) { continue }
    $Script:Engine = $eng
    $pres = Open-Deck $app $Deck
    if (-not $pres) {
        # 实例半死（如僵尸 RCW）或档开不了：换新实例重试（有用户文稿在开时不 Quit，绝不碰用户工作）
        Write-Host ("existing {0} instance cannot open deck; starting a fresh instance" -f $eng)
        try { if ($app.Presentations.Count -eq 0) { $app.Quit() } } catch {}
        if ($eng -eq "wps") { $app = New-WpsApp } else { $app = New-PptApp }
        if ($app) { $pres = Open-Deck $app $Deck }
    }
    if ($pres) { break }
}
if (-not $pres) { throw "cannot open deck via any engine (WPS/PowerPoint): $Deck" }

# F32: 打开成功后实例可能仍在初始化（激活横幅/首帧），任何 COM 属性读取都可能被忙拒绝。
# Slides.Count 与 Slides.Item 都走重试助手，不再用裸 foreach。
function Get-SlideCount([object]$Pres) {
    for ($attempt = 1; $attempt -le 15; $attempt++) {
        try { return $Pres.Slides.Count } catch {
            $msg = [string]$_.Exception.Message
            if (($msg -match "0x80010001" -or $msg -match "RPC_E_CALL_REJECTED") -and $attempt -lt 15) { Start-Sleep -Seconds 1; continue }
            throw
        }
    }
    return 0
}
function Get-SlideAt([object]$Pres, [int]$Idx) {
    for ($attempt = 1; $attempt -le 15; $attempt++) {
        try { return $Pres.Slides.Item($Idx) } catch {
            $msg = [string]$_.Exception.Message
            if (($msg -match "0x80010001" -or $msg -match "RPC_E_CALL_REJECTED") -and $attempt -lt 15) { Start-Sleep -Seconds 1; continue }
            throw
        }
    }
    return $null
}
try {
    Start-Sleep -Seconds 2   # 带窗口打开后等 UI 就绪，首张 Export 最容易吃 CALL_REJECTED
    # F32b: 半加载实例 Slides.Count 可为 0（打开成功但未就绪），轮询等 >0 再导出
    $total = 0
    for ($poll = 1; $poll -le 20; $poll++) {
        $total = Get-SlideCount $pres
        if ($total -gt 0) { break }
        Start-Sleep -Seconds 1
    }
    if ($total -eq 0) { throw "opened deck reports 0 slides after 20s (half-initialized instance)" }
    Write-LiveLog ("开始逐页导出 PNG（共 {0} 页）" -f $total)
    $i = 0
    for ($idx = 1; $idx -le $total; $idx++) {
        $slide = Get-SlideAt $pres $idx
        $i++
        $out = Join-Path $OutDir ("slide{0:D2}.png" -f $i)
        for ($attempt = 1; $attempt -le 15; $attempt++) {
            try { $slide.Export($out, "PNG", $Width, $Height) | Out-Null; break }
            catch {
                $msg = [string]$_.Exception.Message
                if (($msg -match "0x80010001" -or $msg -match "RPC_E_CALL_REJECTED") -and $attempt -lt 15) { Write-Host ("export p{0} retry {1}" -f $i, $attempt); Start-Sleep -Seconds 1; continue }
                throw
            }
        }
        Write-Host "exported $out"
        Write-LiveManifest $i $false
        Write-LiveLog ("第 {0} 页 PNG 已导出" -f $i)
    }
    try { $pres.Close() } catch { Write-Host ("pres.Close() skipped: " + $_.Exception.Message) }   # F32: 收口 Close 也可能被忙拒绝，不因它毁掉已完成的导出
    Write-LiveManifest $i $true
    Write-LiveLog ("PNG 导出收口：{0} 页" -f $i)
    Write-Host "done: $i slides"
} finally {
    # 不 Quit：复用场景下保留用户实例
}
