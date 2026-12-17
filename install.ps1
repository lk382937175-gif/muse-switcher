param(
    [string]$Target = '',
    [string]$ShortcutDir = '',
    [switch]$NoShortcut,
    [switch]$NoLaunch
)

$ErrorActionPreference = 'Stop'
$appName = 'Muse 账号切换器'
$src = Join-Path $PSScriptRoot 'app'

Write-Host ''
Write-Host "  ===== $appName 安装 =====" -ForegroundColor Cyan
Write-Host ''

if (-not (Test-Path -LiteralPath (Join-Path $src 'MuseSwitcher.ps1'))) {
    Write-Host '  找不到 app\MuseSwitcher.ps1。请先把压缩包完整解压，再运行 安装.bat。' -ForegroundColor Red
    exit 1
}

if (-not $Target) {
    $Target = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Programs\Muse账号切换器'
}

# 桌面
if (-not $ShortcutDir) {
    $desktop = [Environment]::GetFolderPath('Desktop')
    if (-not $desktop) { $desktop = Join-Path $env:USERPROFILE 'Desktop' }
    $ShortcutDir = $desktop
}

# ---------- 1. 检查 Chrome ----------
$chrome = $null
foreach ($k in @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe')) {
    try {
        $p = (Get-ItemProperty -LiteralPath $k -ErrorAction Stop).'(default)'
        if ($p -and (Test-Path -LiteralPath $p)) { $chrome = $p; break }
    } catch { }
}
if (-not $chrome) {
    $cands = @()
    if ($env:ProgramFiles) { $cands += (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe') }
    if (${env:ProgramFiles(x86)}) { $cands += (Join-Path ${env:ProgramFiles(x86)} 'Google\Chrome\Application\chrome.exe') }
    if ($env:LOCALAPPDATA) { $cands += (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe') }
    foreach ($p in $cands) {
        if ($p -and (Test-Path -LiteralPath $p)) { $chrome = $p; break }
    }
}
if ($chrome) {
    Write-Host "  [1/3] 已检测到 Chrome：$chrome" -ForegroundColor Green
} else {
    Write-Host '  [1/3] 没找到 Google Chrome。程序照样能装，但需要在「设置」里手动指定 chrome.exe。' -ForegroundColor Yellow
}

# ---------- 2. 复制文件 ----------
Write-Host "  [2/3] 安装到：$Target"
New-Item -ItemType Directory -Force -Path $Target | Out-Null
# app 下的东西整体拷过去（含 lang 语言包），README 改名成说明书
foreach ($it in @(Get-ChildItem -LiteralPath $src -Force)) {
    if ($it.Name -eq 'README.md') { continue }
    Copy-Item -LiteralPath $it.FullName -Destination $Target -Recurse -Force
}
if (Test-Path -LiteralPath (Join-Path $src 'README.md')) {
    Copy-Item -LiteralPath (Join-Path $src 'README.md') -Destination (Join-Path $Target '使用说明.md') -Force
}
$vbs = Join-Path $Target '启动Muse切换器.vbs'
if (-not (Test-Path -LiteralPath $vbs)) {
    Write-Host '  复制失败，请检查是否有杀毒软件拦截。' -ForegroundColor Red
    exit 1
}

# ---------- 3. 快捷方式 ----------
if (-not $NoShortcut) {
    $ws = New-Object -ComObject WScript.Shell
    $mk = {
        param($lnkPath)
        $s = $ws.CreateShortcut($lnkPath)
        $s.TargetPath = Join-Path $env:SystemRoot 'System32\wscript.exe'
        $s.Arguments = '"' + $vbs + '"'
        $s.WorkingDirectory = $Target
        $s.Description = '多个 Muse 账号同机并存，一键切换'
        if ($chrome) { $s.IconLocation = "$chrome,0" } else { $s.IconLocation = "$env:SystemRoot\System32\shell32.dll,14" }
        $s.Save()
    }
    & $mk (Join-Path $ShortcutDir "$appName.lnk")
    Write-Host "  [3/3] 桌面快捷方式：$(Join-Path $ShortcutDir "$appName.lnk")"

    $startMenu = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'
    if (Test-Path -LiteralPath $startMenu) {
        try { & $mk (Join-Path $startMenu "$appName.lnk") } catch { }
    }
} else {
    Write-Host '  [3/3] 已跳过快捷方式'
}

Write-Host ''
Write-Host '  安装完成。' -ForegroundColor Green
Write-Host '  账号数据存在 %LOCALAPPDATA%\MuseSwitcher，卸载程序不会删它。'
Write-Host ''

if (-not $NoLaunch) {
    Start-Process -FilePath 'wscript.exe' -ArgumentList ('"' + $vbs + '"')
}
