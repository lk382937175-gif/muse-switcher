param([switch]$Force, [string]$Target = '', [string]$ShortcutDir = '')

$ErrorActionPreference = 'Continue'
$appName = 'Muse 账号切换器'
if (-not $Target) { $Target = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Programs\Muse账号切换器' }
$DataDir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'MuseSwitcher'

Write-Host ''
Write-Host "  ===== $appName 卸载 =====" -ForegroundColor Cyan
Write-Host ''
Write-Host '  将删除：程序文件、桌面与开始菜单快捷方式。'
Write-Host "  将保留：$DataDir （账号与登录态，需要的话可手动删）"
Write-Host ''

if (-not $Force) {
    $ans = Read-Host '  确认卸载？输入 y 回车继续'
    if ($ans -notmatch '^[yY]') { Write-Host '  已取消。'; exit 0 }
}

if (-not $ShortcutDir) { $ShortcutDir = [Environment]::GetFolderPath('Desktop') }
if (-not $ShortcutDir) { $ShortcutDir = Join-Path $env:USERPROFILE 'Desktop' }
foreach ($lnk in @(
        (Join-Path $ShortcutDir "$appName.lnk"),
        (Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\$appName.lnk"))) {
    if (Test-Path -LiteralPath $lnk) { Remove-Item -LiteralPath $lnk -Force; Write-Host "  已删除快捷方式：$lnk" }
}

# 先关掉这个安装目录里正在运行的程序（别误伤别人从别处启动的同一程序）
$procs = Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
    Where-Object { $_.CommandLine -like '*MuseSwitcher.ps1*' -and $_.CommandLine -like "*$Target*" }
foreach ($p in $procs) { Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Milliseconds 500

if (Test-Path -LiteralPath $Target) {
    Remove-Item -LiteralPath $Target -Recurse -Force -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $Target) { Write-Host "  程序目录删不掉（可能还在运行），请重启后再删：$Target" -ForegroundColor Yellow }
    else { Write-Host "  已删除程序目录：$Target" }
}

Write-Host ''
Write-Host '  卸载完成。账号数据保留在：' -ForegroundColor Green
Write-Host "  $DataDir"
Write-Host ''
