# ============================================================
#  Muse 账号切换器
#  每个账号 = 一套独立的 Chrome 配置目录，登录一次长期有效
#  运行环境：Windows PowerShell 5.1（系统自带）+ Chrome
#  数据位置：%LOCALAPPDATA%\MuseSwitcher
# ============================================================
param([switch]$SelfTest)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:Palette = @{
    BG     = '#F4F5F7'
    CARD   = '#FFFFFF'
    LINE   = '#E3E6EB'
    TXT    = '#15181D'
    SUB    = '#8A9099'
    ACC    = '#2B6CE6'
    OK     = '#1FA463'
    DANGER = '#D93A32'
    CHIP   = '#EEF1F6'
}

function HtmlColor([string]$hex) { [System.Drawing.ColorTranslator]::FromHtml($hex) }

$script:DataRoot    = if ($env:MUSE_DATA_ROOT) { $env:MUSE_DATA_ROOT } else { Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'MuseSwitcher' }
$script:ProfileRoot = Join-Path $script:DataRoot 'profiles'
$script:DataFile    = Join-Path $script:DataRoot 'accounts.json'
$script:SharedDir   = Join-Path $script:DataRoot 'Shared'
$script:NotesFile   = 'prompts.txt'
$script:Accounts    = New-Object System.Collections.ArrayList
$script:ChromePath  = ''
$script:Rows        = @{}
$script:MuseHome    = 'https://muse.ai/'
$script:MuseLogin   = 'https://muse.ai/access'
$script:ShowEmail   = $false

# ------------------------------------------------------------
# 多语言
#   内置简体中文为基准；lang\<code>.json 里只写需要覆盖的条目，
#   缺条目自动回落中文，不喜欢的翻译可以直接改 json。
# ------------------------------------------------------------
$script:AppDir = ''
if ($PSScriptRoot) { $script:AppDir = $PSScriptRoot }
elseif ($PSCommandPath) { $script:AppDir = Split-Path -Parent $PSCommandPath }
elseif ($MyInvocation.MyCommand.Path) { $script:AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path }
elseif ($env:MUSE_APP_DIR) { $script:AppDir = $env:MUSE_APP_DIR }
$script:LangDir  = if ($script:AppDir) { Join-Path $script:AppDir 'lang' } else { '' }
$script:Lang     = 'zh-CN'
$script:Strings  = @{}

$script:Langs = @(
    @{ code = 'zh-CN'; label = '简体中文' },
    @{ code = 'zh-TW'; label = '繁體中文' },
    @{ code = 'en-US'; label = 'English' },
    @{ code = 'ja-JP'; label = '日本語' }
)

$script:Base = @{
    'app.title'          = 'Muse 账号切换器'

    'btn.add'            = '+ 添加账号'
    'btn.batch'          = '批量添加'
    'btn.send'           = '互传'
    'btn.eye.show'       = '显示邮箱'
    'btn.eye.hide'       = '隐藏邮箱'

    'head.sub'           = '每个账号独立登录，点「打开」切换'
    'foot.count'         = '共 {0} 个账号'
    'foot.hint'          = '登录一次就会记住；再点「打开」不会重复开窗，直接切到已开的那个'
    'empty.text'         = "还没有账号`r`n点右上角「+ 添加账号」，填个名字，登录一次就记住了"

    'card.open'          = '打开'
    'card.switch'        = '切过去'
    'card.never'         = '还没登录 · 点「打开」登录一次就好'
    'card.lastused'      = '上次使用 {0} · 配置已保存'
    'card.running'       = '运行中 · 再点「打开」会切到这个窗口'
    'mail.none'          = '未填写邮箱'
    'name.auto'          = '账号 {0}'

    'menu.relogin'       = '重新登录（打开登录页）'
    'menu.rename'        = '重命名'
    'menu.folder'        = '打开配置文件夹'
    'menu.shared'        = '打开共享素材库'
    'menu.reset'         = '清空该账号登录数据'
    'menu.delete'        = '删除账号'

    'dlg.add.title'      = '添加账号'
    'dlg.add.tip'        = '填个名字方便区分，邮箱可留空。'
    'dlg.add.name'       = '账号名称'
    'dlg.add.email'      = '邮箱（可留空）'
    'dlg.add.ok'         = '保存并登录'

    'dlg.batch.title'    = '批量添加'
    'dlg.batch.tip'      = '每行一个账号，格式：名称,邮箱（邮箱可省略）'
    'dlg.batch.hint'     = '只创建账号条目，不自动登录；之后逐个点「打开」登录。'
    'dlg.batch.ok'       = '全部创建'

    'dlg.set.title'      = '设置'
    'dlg.set.chrome'     = 'Chrome 位置'
    'dlg.set.browse'     = '浏览…'
    'dlg.set.datadir'    = '数据目录：{0}'
    'dlg.set.opendir'    = '打开数据目录'
    'dlg.set.lang'       = '界面语言'
    'dlg.set.filter'     = 'chrome.exe|chrome.exe|可执行文件|*.exe'
    'dlg.set.ok'         = '保存'

    'dlg.rename.title'   = '重命名'
    'dlg.rename.prompt'  = '新的账号名称：'

    'dlg.send.title'     = '互传 · 链接 / 提示词'
    'dlg.send.tip'       = '粘贴链接（一行一个）会直接在选中账号里打开；纯文字按提示词处理，复制到剪贴板并存进素材库。'
    'dlg.send.to'        = '发给哪些账号'
    'dlg.send.all'       = '全选'
    'dlg.send.none'      = '全不选'
    'dlg.send.folder'    = '共享素材库'
    'dlg.send.ok'        = '发出去'

    'common.cancel'      = '取消'

    'msg.busy'           = '这个账号的窗口还开着，先在 Chrome 里关掉再操作。'
    'msg.reset.title'    = '清空登录数据'
    'msg.reset.body'     = '会删掉这个账号保存的登录状态和浏览数据，之后需要重新登录。继续？'
    'msg.del.title'      = '删除账号'
    'msg.del.body'       = '确认删除账号「{0}」？配置数据会一起删除。'
    'msg.nochrome'       = '没找到 Chrome，请在设置里手动指定 chrome.exe 的位置。'
    'msg.openfail'       = '打开失败：{0}'

    'msg.send.title'     = '互传'
    'msg.send.opened'    = '已在 {0} 个账号里打开 {1} 条链接'
    'msg.send.noselect'  = '没勾选账号，链接没发出去'
    'msg.send.copied'    = '文字已复制到剪贴板，并追加到共享素材库的 {0}'
}

function Load-Strings {
    $script:Strings = @{}
    foreach ($k in $script:Base.Keys) { $script:Strings[$k] = $script:Base[$k] }
    if ($script:Lang -and $script:Lang -ne 'zh-CN' -and $script:LangDir) {
        $f = Join-Path $script:LangDir ($script:Lang + '.json')
        if (Test-Path -LiteralPath $f) {
            try {
                $raw = [System.IO.File]::ReadAllText($f, [System.Text.Encoding]::UTF8)
                $obj = $raw | ConvertFrom-Json
                foreach ($p in $obj.PSObject.Properties) {
                    if ($null -ne $p.Value) { $script:Strings[$p.Name] = [string]$p.Value }
                }
            } catch { }
        }
    }
}

function T {
    param([string]$Key, $A1, $A2)
    $s = $script:Strings[$Key]
    if ($null -eq $s) { return $Key }
    try {
        if ($PSBoundParameters.ContainsKey('A2')) { return ($s -f $A1, $A2) }
        if ($PSBoundParameters.ContainsKey('A1')) { return ($s -f $A1) }
    } catch { }
    return $s
}

function Map-Lang([string]$code) {
    if (-not $code) { return '' }
    $c = $code.ToLower()
    if ($c -like 'zh-hant*' -or $c -like 'zh-tw*' -or $c -like 'zh-hk*' -or $c -like 'zh-mo*') { return 'zh-TW' }
    if ($c -like 'zh*') { return 'zh-CN' }
    if ($c -like 'ja*') { return 'ja-JP' }
    if ($c -like 'en*') { return 'en-US' }
    return ''
}

function Detect-Lang {
    # 1) 用户配置里的界面语言（与当前进程 culture 无关，最可靠）
    try {
        $k = Get-ChildItem 'HKCU:\Control Panel\International\User Profile' -ErrorAction Stop | Select-Object -First 1
        if ($k) {
            $m = Map-Lang $k.PSChildName
            if ($m) { return $m }
        }
    } catch { }
    # 2) 系统安装语言
    try {
        $n = [string](Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Nls\Language' -Name InstallLanguage -ErrorAction Stop).InstallLanguage
        switch ($n) {
            '0804' { return 'zh-CN' }
            '0404' { return 'zh-TW' }
            '0411' { return 'ja-JP' }
            '0409' { return 'en-US' }
        }
    } catch { }
    # 3) 进程 UI culture 兜底
    $m = ''
    try { $m = Map-Lang ([System.Globalization.CultureInfo]::CurrentUICulture.Name) } catch { }
    if ($m) { return $m }
    return 'en-US'
}

function Pick-FontName {
    $pref = @()
    if ($script:Lang -eq 'ja-JP') { $pref += @('Yu Gothic UI', 'Meiryo UI', 'MS UI Gothic') }
    if ($script:Lang -eq 'zh-TW') { $pref += @('Microsoft JhengHei UI', 'Microsoft JhengHei') }
    $pref += @('Microsoft YaHei UI', 'Microsoft YaHei', 'Segoe UI', 'Tahoma')
    $avail = @()
    try { $avail = @([System.Drawing.FontFamily]::Families | ForEach-Object { $_.Name }) } catch { }
    foreach ($n in $pref) { if ($avail -contains $n) { return $n } }
    return 'Segoe UI'
}

$script:FontName = 'Microsoft YaHei UI'
$script:UiFont   = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

Load-Strings

New-Item -ItemType Directory -Force -Path $script:ProfileRoot | Out-Null

# 旧版本把共享素材库叫「共享素材」，改名时顺手迁移，避免素材“消失”
$legacyShared = Join-Path $script:DataRoot '共享素材'
if (-not (Test-Path -LiteralPath $script:SharedDir) -and (Test-Path -LiteralPath $legacyShared)) {
    try { Move-Item -LiteralPath $legacyShared -Destination $script:SharedDir -Force } catch { }
}
$legacyNotes = Join-Path $script:SharedDir '提示词记录.txt'
if ((Test-Path -LiteralPath $legacyNotes) -and -not (Test-Path -LiteralPath (Join-Path $script:SharedDir $script:NotesFile))) {
    try { Move-Item -LiteralPath $legacyNotes -Destination (Join-Path $script:SharedDir $script:NotesFile) -Force } catch { }
}

# ------------------------------------------------------------
# 数据读写
# ------------------------------------------------------------
function Save-State {
    $obj = [pscustomobject]@{
        version    = 2
        chromePath = $script:ChromePath
        showEmail  = [bool]$script:ShowEmail
        lang       = [string]$script:Lang
        accounts   = @($script:Accounts)
    }
    try {
        $json = $obj | ConvertTo-Json -Depth 6
        [System.IO.File]::WriteAllText($script:DataFile, $json, (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}

function Load-State {
    $script:Accounts = New-Object System.Collections.ArrayList
    $script:ChromePath = ''
    $script:ShowEmail = $false
    $script:Lang = ''
    if (Test-Path -LiteralPath $script:DataFile) {
        try {
            $raw = [System.IO.File]::ReadAllText($script:DataFile, [System.Text.Encoding]::UTF8)
            $obj = $raw | ConvertFrom-Json
            if ($obj.PSObject.Properties.Name -contains 'chromePath') { $script:ChromePath = [string]$obj.chromePath }
            if ($obj.PSObject.Properties.Name -contains 'showEmail') { $script:ShowEmail = [bool]$obj.showEmail }
            if ($obj.PSObject.Properties.Name -contains 'lang') { $script:Lang = [string]$obj.lang }
            foreach ($a in @($obj.accounts)) {
                if ($null -eq $a) { continue }
                if (-not ($a.PSObject.Properties.Name -contains 'id')) { continue }
                [void]$script:Accounts.Add([pscustomobject]@{
                    id       = [string]$a.id
                    name     = [string]$a.name
                    email    = [string]$a.email
                    created  = [string]$a.created
                    lastUsed = [string]$a.lastUsed
                })
            }
        } catch { }
    }
    if (-not $script:Lang) { $script:Lang = Detect-Lang; $script:LangFromState = $false } else { $script:LangFromState = $true }
}

# 语言与字体要在建窗之前定下来（控件尺寸、字体都依赖它）
Load-State
Load-Strings
$script:FontName = Pick-FontName
$script:UiFont = New-Object System.Drawing.Font($script:FontName, 9)
# 第一次自动识别出的语言也存下来，之后不再反复猜
if (-not $script:LangFromState -and (Test-Path -LiteralPath $script:DataFile)) { Save-State }

# ------------------------------------------------------------
# Chrome 定位
# ------------------------------------------------------------
function Find-Chrome {
    $keys = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe'
    )
    foreach ($k in $keys) {
        if (Test-Path $k) {
            try {
                $p = (Get-ItemProperty -Path $k -ErrorAction Stop).'(default)'
                if ($p -and (Test-Path -LiteralPath $p)) { return $p }
            } catch { }
        }
    }
    $cands = @()
    foreach ($base in @($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:LOCALAPPDATA)) {
        if ($base) { $cands += (Join-Path $base 'Google\Chrome\Application\chrome.exe') }
    }
    foreach ($drv in (Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue)) {
        if ($drv.Root -and $drv.Root -match '^[A-Za-z]:\\$') {
            $cands += ($drv.Root + 'Program Files\Google\Chrome\Application\chrome.exe')
            $cands += ($drv.Root + 'Program Files (x86)\Google\Chrome\Application\chrome.exe')
        }
    }
    foreach ($c in $cands) { if (Test-Path -LiteralPath $c) { return $c } }
    return ''
}

function Ensure-Chrome {
    if ($script:ChromePath -and (Test-Path -LiteralPath $script:ChromePath)) { return $true }
    $found = Find-Chrome
    if ($found) {
        $script:ChromePath = $found
        Save-State
        return $true
    }
    return $false
}

# ------------------------------------------------------------
# 进程 / 窗口
# ------------------------------------------------------------
$win32Code = @'
using System;
using System.Runtime.InteropServices;
public static class MuseWin {
    delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr hWnd, int cmd);
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr hWnd, uint cmd);
    [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
    public static bool Focus(int pid) {
        IntPtr found = IntPtr.Zero;
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            uint p;
            GetWindowThreadProcessId(h, out p);
            if (p == (uint)pid && IsWindowVisible(h) && GetWindow(h, 4) == IntPtr.Zero) { found = h; return false; }
            return true;
        }, IntPtr.Zero);
        if (found == IntPtr.Zero) return false;
        if (IsIconic(found)) { ShowWindow(found, 9); } else { ShowWindow(found, 5); }
        SetForegroundWindow(found);
        SetWindowPos(found, new IntPtr(-1), 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0040);
        return true;
    }
}
'@
try { Add-Type -TypeDefinition $win32Code -ErrorAction Stop } catch { }

function Get-ChromeSessions {
    $map = @{}
    try {
        $procs = Get-CimInstance Win32_Process -Filter "Name='chrome.exe'" -ErrorAction Stop
    } catch { return $map }
    foreach ($p in $procs) {
        $cl = $p.CommandLine
        if (-not $cl) { continue }
        if ($cl -match '--type=') { continue }   # 只认浏览器主进程，跳过渲染/GPU 子进程
        $m = [regex]::Match($cl, '--user-data-dir="?([^"]+?)"?(?=\s|$)')
        if ($m.Success) {
            $key = $m.Groups[1].Value.TrimEnd('\').ToLower()
            if (-not $map.ContainsKey($key)) { $map[$key] = [int]$p.ProcessId }
        }
    }
    return $map
}

function Get-AccountDir($acct) { Join-Path $script:ProfileRoot $acct.id }

function Test-AccountRunning($acct) {
    $sessions = Get-ChromeSessions
    return $sessions.ContainsKey((Get-AccountDir $acct).ToLower())
}

# ------------------------------------------------------------
# 共享素材库（所有账号的下载都落在这里，按账号分子目录）
# ------------------------------------------------------------
function Get-SafeName([string]$s) {
    $t = $s -replace '[\\/:*?"<>|]', '_'
    $t = $t.Trim().TrimEnd('.')
    if (-not $t) { $t = 'account' }
    if ($t.Length -gt 30) { $t = $t.Substring(0, 30) }
    return $t
}

function Get-AccountDownloadDir($acct) {
    return (Join-Path $script:SharedDir (Get-SafeName ([string]$acct.name)))
}

function Set-AccountDownloadDir($acct) {
    $dl = Get-AccountDownloadDir $acct
    New-Item -ItemType Directory -Force -Path $dl | Out-Null
    $accDir = Get-AccountDir $acct
    $prefs = Join-Path $accDir 'Default\Preferences'
    if (-not (Test-Path -LiteralPath $accDir)) { return }

    # Chrome 已开着时改 Preferences 无效，等下次冷启动再改
    if (Test-AccountRunning $acct) { return }

    if (-not (Test-Path -LiteralPath $prefs)) {
        New-Item -ItemType Directory -Force -Path (Join-Path $accDir 'Default') | Out-Null
        $mini = [pscustomobject]@{
            download = [pscustomobject]@{ default_directory = $dl; prompt_for_download = $false; directory_upgrade = $true }
            savefile = [pscustomobject]@{ default_directory = $dl }
        }
        try {
            [System.IO.File]::WriteAllText($prefs, ($mini | ConvertTo-Json -Depth 6 -Compress), (New-Object System.Text.UTF8Encoding($false)))
        } catch { }
        return
    }

    try {
        $raw = [System.IO.File]::ReadAllText($prefs, [System.Text.Encoding]::UTF8)
        $obj = $raw | ConvertFrom-Json
        if (-not ($obj.PSObject.Properties.Name -contains 'download')) {
            $obj | Add-Member -NotePropertyName download -NotePropertyValue ([pscustomobject]@{}) -Force
        }
        $cur = ''
        if ($obj.download.PSObject.Properties.Name -contains 'default_directory') { $cur = [string]$obj.download.default_directory }
        if ($cur -eq $dl) { return }   # 已经设好了，不用重写整个文件
        $obj.download | Add-Member -NotePropertyName default_directory -NotePropertyValue $dl -Force
        $obj.download | Add-Member -NotePropertyName prompt_for_download -NotePropertyValue $false -Force
        $obj.download | Add-Member -NotePropertyName directory_upgrade -NotePropertyValue $true -Force
        if (-not ($obj.PSObject.Properties.Name -contains 'savefile')) {
            $obj | Add-Member -NotePropertyName savefile -NotePropertyValue ([pscustomobject]@{}) -Force
        }
        $obj.savefile | Add-Member -NotePropertyName default_directory -NotePropertyValue $dl -Force

        $json = $obj | ConvertTo-Json -Depth 100 -Compress
        $null = $json | ConvertFrom-Json    # 写回前先校验，坏 JSON 就不写了
        if (-not (Test-Path -LiteralPath ($prefs + '.bak'))) { Copy-Item -LiteralPath $prefs -Destination ($prefs + '.bak') -Force }
        [System.IO.File]::WriteAllText($prefs, $json, (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}

function Open-UrlsInAccount($acct, [string[]]$urls) {
    if (-not (Ensure-Chrome)) { return }
    $dir = Get-AccountDir $acct
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    Set-AccountDownloadDir $acct
    $parts = @()
    foreach ($u in $urls) { if ($u) { $parts += ('"{0}"' -f $u) } }
    $argLine = '--user-data-dir="{0}" --profile-directory=Default --no-first-run --no-default-browser-check {1}' -f $dir, ($parts -join ' ')
    try {
        Start-Process -FilePath $script:ChromePath -ArgumentList $argLine | Out-Null
        $acct.lastUsed = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    } catch { }
}

function Open-Account($acct, [switch]$Login) {
    if (-not (Ensure-Chrome)) {
        [System.Windows.Forms.MessageBox]::Show((T 'msg.nochrome'), (T 'app.title')) | Out-Null
        Show-Settings
        if (-not (Ensure-Chrome)) { return }
    }
    $dir = Get-AccountDir $acct
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }

    $sessions = Get-ChromeSessions
    $key = $dir.ToLower()
    if ($sessions.ContainsKey($key)) {
        if ([MuseWin]::Focus($sessions[$key])) { return }
    }

    $url = if ($Login) { $script:MuseLogin } else { $script:MuseHome }
    Set-AccountDownloadDir $acct
    $argLine = '--user-data-dir="{0}" --profile-directory=Default --no-first-run --no-default-browser-check --new-window {1}' -f $dir, $url
    try {
        Start-Process -FilePath $script:ChromePath -ArgumentList $argLine | Out-Null
    } catch {
        [System.Windows.Forms.MessageBox]::Show((T 'msg.openfail' $_.Exception.Message), (T 'app.title')) | Out-Null
        return
    }
    $acct.lastUsed = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    Save-State
    if ($script:WatchTimer) { $script:WatchTimer.Start() }
    if ($script:SettleTimer) { $script:SettleTimer.Start() }
}

# ------------------------------------------------------------
# 主窗体
# ------------------------------------------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = (T 'app.title')
$form.ClientSize = New-Object System.Drawing.Size(920, 660)
$form.MinimumSize = New-Object System.Drawing.Size(880, 560)
$form.StartPosition = 'CenterScreen'
$form.BackColor = (HtmlColor $script:Palette.BG)
$form.Font = $script:UiFont
$form.KeyPreview = $true
try { $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None } catch { }

# 列表（先放，位置后面按窗体的 Resize 精确计算）
$script:List = New-Object System.Windows.Forms.FlowLayoutPanel
$script:List.AutoScroll = $true
$script:List.WrapContents = $false
$script:List.FlowDirection = 'TopDown'
$script:List.Padding = New-Object System.Windows.Forms.Padding(18, 14, 18, 14)
$script:List.BackColor = (HtmlColor $script:Palette.BG)
$script:List.Location = New-Object System.Drawing.Point(0, 86)
$form.Controls.Add($script:List)

# 顶部
$header = New-Object System.Windows.Forms.Panel
$header.Location = New-Object System.Drawing.Point(0, 0)
$header.Height = 86
$header.BackColor = (HtmlColor $script:Palette.CARD)
$header.add_Paint({
    param($s, $e)
    $pen = New-Object System.Drawing.Pen((HtmlColor $script:Palette.LINE))
    $e.Graphics.DrawLine($pen, 0, ($s.Height - 1), $s.Width, ($s.Height - 1))
    $pen.Dispose()
})
$form.Controls.Add($header)

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = (T 'app.title')
$lblTitle.Font = New-Object System.Drawing.Font($script:FontName, 14, [System.Drawing.FontStyle]::Bold)
$lblTitle.ForeColor = (HtmlColor $script:Palette.TXT)
$lblTitle.AutoSize = $true
$lblTitle.Location = New-Object System.Drawing.Point(24, 18)
$header.Controls.Add($lblTitle)

$lblSub = New-Object System.Windows.Forms.Label
$lblSub.Text = (T 'head.sub')
$lblSub.ForeColor = (HtmlColor $script:Palette.SUB)
$lblSub.AutoSize = $true
$lblSub.Location = New-Object System.Drawing.Point(26, 50)
$header.Controls.Add($lblSub)

function New-HeaderButton([string]$text, [int]$x, [int]$w, [bool]$primary) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text
    $b.Size = New-Object System.Drawing.Size($w, 36)
    $b.Location = New-Object System.Drawing.Point($x, 24)
    $b.FlatStyle = 'Flat'
    $b.UseVisualStyleBackColor = $false
    if ($primary) { $b.FlatAppearance.BorderSize = 0 } else { $b.FlatAppearance.BorderSize = 1 }
    $b.FlatAppearance.BorderColor = (HtmlColor $script:Palette.LINE)
    if ($primary) { $b.BackColor = (HtmlColor $script:Palette.ACC) } else { $b.BackColor = (HtmlColor $script:Palette.CARD) }
    if ($primary) { $b.ForeColor = [System.Drawing.Color]::White } else { $b.ForeColor = (HtmlColor $script:Palette.TXT) }
    if ($primary) { $b.FlatAppearance.MouseOverBackColor = (HtmlColor '#1F5CD0') } else { $b.FlatAppearance.MouseOverBackColor = (HtmlColor '#F2F4F8') }
    $b.Cursor = 'Hand'
    $header.Controls.Add($b)
    return $b
}

$btnAdd = New-HeaderButton (T 'btn.add') 400 112 $true
$btnBatch = New-HeaderButton (T 'btn.batch') 520 100 $false
$btnSend = New-HeaderButton (T 'btn.send') 628 80 $false
$btnEye = New-HeaderButton (T 'btn.eye.show') 716 100 $false
$btnGear = New-HeaderButton '⚙' 824 40 $false

# 底部状态条
$footer = New-Object System.Windows.Forms.Panel
$footer.Height = 38
$footer.BackColor = (HtmlColor $script:Palette.CARD)
$footer.add_Paint({
    param($s, $e)
    $pen = New-Object System.Drawing.Pen((HtmlColor $script:Palette.LINE))
    $e.Graphics.DrawLine($pen, 0, 0, $s.Width, 0)
    $pen.Dispose()
})
$form.Controls.Add($footer)

$lblCount = New-Object System.Windows.Forms.Label
$lblCount.ForeColor = (HtmlColor $script:Palette.SUB)
$lblCount.AutoSize = $true
$lblCount.Location = New-Object System.Drawing.Point(24, 11)
$footer.Controls.Add($lblCount)

$lblHint = New-Object System.Windows.Forms.Label
$lblHint.Text = (T 'foot.hint')
$lblHint.ForeColor = (HtmlColor $script:Palette.SUB)
$lblHint.AutoSize = $true
$lblHint.Location = New-Object System.Drawing.Point(210, 11)
$footer.Controls.Add($lblHint)

$script:Empty = New-Object System.Windows.Forms.Label
$script:Empty.TextAlign = 'MiddleCenter'
$script:Empty.Text = (T 'empty.text')
$script:Empty.ForeColor = (HtmlColor $script:Palette.SUB)
$script:Empty.Size = New-Object System.Drawing.Size(700, 220)
$script:Empty.Visible = $false
$script:List.Controls.Add($script:Empty)

function Fit-HeaderButtons {
    # 按当前语言文字实际宽度撑按钮，英文/日文比中文长，写死宽度会被切字
    $specs = @(
        @{ b = $btnAdd; min = 112 },
        @{ b = $btnBatch; min = 100 },
        @{ b = $btnSend; min = 80 },
        @{ b = $btnEye; min = 100 }
    )
    foreach ($s in $specs) {
        $b = $s.b
        $w = $s.min
        try {
            $m = [System.Windows.Forms.TextRenderer]::MeasureText([string]$b.Text, $script:UiFont)
            $w = [math]::Max($s.min, ($m.Width + 30))
        } catch { }
        $b.Width = $w
    }
}

function Resize-Layout {
    Fit-HeaderButtons
    $c = $form.ClientSize
    $header.Width = $c.Width
    $gap = 10
    $x = $c.Width - 60
    $btnGear.Location = New-Object System.Drawing.Point($x, 24)
    $x = $x - $gap - $btnEye.Width
    $btnEye.Location = New-Object System.Drawing.Point($x, 24)
    $x = $x - $gap - $btnSend.Width
    $btnSend.Location = New-Object System.Drawing.Point($x, 24)
    $x = $x - $gap - $btnBatch.Width
    $btnBatch.Location = New-Object System.Drawing.Point($x, 24)
    $x = $x - $gap - $btnAdd.Width
    $btnAdd.Location = New-Object System.Drawing.Point($x, 24)

    $footer.Location = New-Object System.Drawing.Point(0, ($c.Height - 38))
    $footer.Width = $c.Width

    $listTop = 86
    $listH = $c.Height - 86 - 38
    $script:List.Location = New-Object System.Drawing.Point(0, $listTop)
    $script:List.Size = New-Object System.Drawing.Size($c.Width, $listH)
}

function Set-RoundRegion($card, [int]$r) {
    $w = $card.Width
    $h = $card.Height
    if ($w -le ($r * 2) -or $h -le ($r * 2)) { return }
    $p = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    $p.AddArc(0, 0, $d, $d, 180, 90)
    $p.AddArc(($w - $d), 0, $d, $d, 270, 90)
    $p.AddArc(($w - $d), ($h - $d), $d, $d, 0, 90)
    $p.AddArc(0, ($h - $d), $d, $d, 90, 90)
    $p.CloseFigure()
    $old = $card.Region
    $card.Region = New-Object System.Drawing.Region($p)
    if ($old) { $old.Dispose() }
    $p.Dispose()
}

function Layout-Card($card) {    if ($card.IsDisposed) { return }
    $w = $card.Width
    $textW = [math]::Max(140, ($w - 80 - 180))
    foreach ($n in @('lblName', 'lblMail', 'lblStatus')) {
        $ctl = $card.Controls[$n]
        if ($ctl) { $ctl.Width = $textW }
    }
    $bo = $card.Controls['btnOpen']
    if ($bo) { $bo.Location = New-Object System.Drawing.Point(($w - 164), 30) }
    $bm = $card.Controls['btnMore']
    if ($bm) { $bm.Location = New-Object System.Drawing.Point(($w - 58), 30) }
}

function Update-RunningState {
    $sessions = Get-ChromeSessions
    foreach ($id in @($script:Rows.Keys)) {
        $row = $script:Rows[$id]
        if (-not $row) { continue }
        if ($row.Card.IsDisposed) { continue }
        $acct = $script:Accounts | Where-Object { $_.id -eq $id } | Select-Object -First 1
        if (-not $acct) { continue }
        $dir = (Get-AccountDir $acct).ToLower()
        if ($sessions.ContainsKey($dir)) {
            $row.Status.Text = (T 'card.running')
            $row.Status.ForeColor = (HtmlColor $script:Palette.OK)
            $row.Open.Text = (T 'card.switch')
        } else {
            if ($acct.lastUsed) {
                $t = $acct.lastUsed
                try { $t = ([datetime]$acct.lastUsed).ToString('MM-dd HH:mm') } catch { }
                $row.Status.Text = (T 'card.lastused' $t)
            } else {
                $row.Status.Text = (T 'card.never')
            }
            $row.Status.ForeColor = (HtmlColor $script:Palette.SUB)
            $row.Open.Text = (T 'card.open')
        }
    }
}

function Update-EyeLabel {
    if ($script:ShowEmail) { $btnEye.Text = (T 'btn.eye.hide') } else { $btnEye.Text = (T 'btn.eye.show') }
}

function Refresh-Cards {
    $script:Rows = @{}
    foreach ($c in @($script:List.Controls)) {
        if ($c -ne $script:Empty) { $script:List.Controls.Remove($c); $c.Dispose() }
    }
    $script:Empty.Visible = ($script:Accounts.Count -eq 0)
    $script:Empty.Width = [math]::Max(320, ($script:List.ClientSize.Width - 44))
    foreach ($acct in $script:Accounts) { New-AccountCard $acct | Out-Null }
    $lblCount.Text = (T 'foot.count' $script:Accounts.Count)
    Update-RunningState
}

function Mask-Email([string]$mail) {
    $mail = $mail.Trim()
    if (-not $mail) { return (T 'mail.none') }
    $at = $mail.IndexOf('@')
    if ($at -lt 1) { return '***' }
    $local = $mail.Substring(0, $at)
    $dom = $mail.Substring($at + 1)
    $keep = if ($local.Length -ge 2) { $local.Substring(0, 2) } else { $local.Substring(0, 1) }
    $tail = ''
    $dot = $dom.LastIndexOf('.')
    if ($dot -gt 0 -and $dot -lt ($dom.Length - 1)) { $tail = $dom.Substring($dot) }
    return ($keep + '***@***' + $tail)
}

function New-AccountCard($acct) {
    $card = New-Object System.Windows.Forms.Panel
    $card.Width = [math]::Max(320, ($script:List.ClientSize.Width - 44))
    $card.Height = 96
    $card.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 10)
    $card.BackColor = (HtmlColor $script:Palette.CARD)
    $card.Tag = $acct.id
    $card.Cursor = 'Hand'

    $card.add_Paint({
        param($s, $e)
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $id = [string]$s.Tag
        $acc = $script:Accounts | Where-Object { $_.id -eq $id } | Select-Object -First 1
        $rect = New-Object System.Drawing.Rectangle(0, 0, ($s.Width - 1), ($s.Height - 1))
        $r = 10
        $d = $r * 2
        $path = New-Object System.Drawing.Drawing2D.GraphicsPath
        $path.AddArc($rect.X, $rect.Y, $d, $d, 180, 90)
        $path.AddArc(($rect.Right - $d), $rect.Y, $d, $d, 270, 90)
        $path.AddArc(($rect.Right - $d), ($rect.Bottom - $d), $d, $d, 0, 90)
        $path.AddArc($rect.X, ($rect.Bottom - $d), $d, $d, 90, 90)
        $path.CloseFigure()
        $pen = New-Object System.Drawing.Pen((HtmlColor $script:Palette.LINE))
        $g.DrawPath($pen, $path)
        $pen.Dispose()

        $avatarBrush = New-Object System.Drawing.SolidBrush((HtmlColor $script:Palette.CHIP))
        $g.FillEllipse($avatarBrush, 20, 26, 44, 44)
        $avatarBrush.Dispose()
        $initial = '?'
        if ($acc) {
            $nm = ([string]$acc.name).Trim()
            if ($nm.Length -gt 0) { $initial = $nm.Substring(0, 1).ToUpper() }
        }
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = 'Center'
        $sf.LineAlignment = 'Center'
        $fnt = New-Object System.Drawing.Font($script:FontName, 14, [System.Drawing.FontStyle]::Bold)
        $tb = New-Object System.Drawing.SolidBrush((HtmlColor '#5B6472'))
        $rc = New-Object System.Drawing.RectangleF(20, 26, 44, 44)
        $g.DrawString($initial, $fnt, $tb, $rc, $sf)
        $tb.Dispose()
        $fnt.Dispose()
        $sf.Dispose()
        $path.Dispose()
    })

    $lblName = New-Object System.Windows.Forms.Label
    $lblName.Name = 'lblName'
    $lblName.Text = [string]$acct.name
    $lblName.Font = New-Object System.Drawing.Font($script:FontName, 11, [System.Drawing.FontStyle]::Bold)
    $lblName.ForeColor = (HtmlColor $script:Palette.TXT)
    $lblName.AutoSize = $false
    $lblName.AutoEllipsis = $true
    $lblName.Location = New-Object System.Drawing.Point(80, 12)
    $lblName.Height = 26
    $lblName.BackColor = [System.Drawing.Color]::Transparent
    $card.Controls.Add($lblName)

    $lblMail = New-Object System.Windows.Forms.Label
    $lblMail.Name = 'lblMail'
    $mailTxt = [string]$acct.email
    if (-not $mailTxt) {
        $lblMail.Text = (T 'mail.none')
    } elseif ($script:ShowEmail) {
        $lblMail.Text = $mailTxt
    } else {
        $lblMail.Text = Mask-Email $mailTxt
    }
    $lblMail.ForeColor = (HtmlColor $script:Palette.SUB)
    $lblMail.AutoSize = $false
    $lblMail.AutoEllipsis = $true
    $lblMail.Location = New-Object System.Drawing.Point(80, 36)
    $lblMail.Height = 18
    $lblMail.BackColor = [System.Drawing.Color]::Transparent
    $card.Controls.Add($lblMail)

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Name = 'lblStatus'
    $lblStatus.Text = ''
    $lblStatus.Font = New-Object System.Drawing.Font($script:FontName, 8.5)
    $lblStatus.ForeColor = (HtmlColor $script:Palette.SUB)
    $lblStatus.AutoSize = $false
    $lblStatus.AutoEllipsis = $true
    $lblStatus.Location = New-Object System.Drawing.Point(80, 58)
    $lblStatus.Height = 20
    $lblStatus.BackColor = [System.Drawing.Color]::Transparent
    $card.Controls.Add($lblStatus)

    $btnOpen = New-Object System.Windows.Forms.Button
    $btnOpen.Name = 'btnOpen'
    $btnOpen.Text = (T 'card.open')
    $btnOpen.Size = New-Object System.Drawing.Size(94, 36)
    $btnOpen.FlatStyle = 'Flat'
    $btnOpen.UseVisualStyleBackColor = $false
    $btnOpen.FlatAppearance.BorderSize = 0
    $btnOpen.FlatAppearance.MouseOverBackColor = (HtmlColor '#1F5CD0')
    $btnOpen.BackColor = (HtmlColor $script:Palette.ACC)
    $btnOpen.ForeColor = [System.Drawing.Color]::White
    $btnOpen.Cursor = 'Hand'
    $btnOpen.Tag = $acct.id
    $card.Controls.Add($btnOpen)

    $btnMore = New-Object System.Windows.Forms.Button
    $btnMore.Name = 'btnMore'
    $btnMore.Text = '⋯'
    $btnMore.Size = New-Object System.Drawing.Size(38, 36)
    $btnMore.FlatStyle = 'Flat'
    $btnMore.UseVisualStyleBackColor = $false
    $btnMore.FlatAppearance.BorderSize = 1
    $btnMore.FlatAppearance.BorderColor = (HtmlColor $script:Palette.LINE)
    $btnMore.FlatAppearance.MouseOverBackColor = (HtmlColor '#F2F4F8')
    $btnMore.BackColor = (HtmlColor $script:Palette.CARD)
    $btnMore.ForeColor = (HtmlColor '#6B7480')
    $btnMore.Font = New-Object System.Drawing.Font($script:FontName, 12, [System.Drawing.FontStyle]::Bold)
    $btnMore.Cursor = 'Hand'
    $btnMore.Tag = $acct.id
    $card.Controls.Add($btnMore)

    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $itemLogin = $menu.Items.Add((T 'menu.relogin'))
    $itemRename = $menu.Items.Add((T 'menu.rename'))
    $itemFolder = $menu.Items.Add((T 'menu.folder'))
    $itemShared = $menu.Items.Add((T 'menu.shared'))
    $itemReset = $menu.Items.Add((T 'menu.reset'))
    $menu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator)) | Out-Null
    $itemDel = $menu.Items.Add((T 'menu.delete'))
    foreach ($it in @($itemLogin, $itemRename, $itemFolder, $itemReset, $itemDel)) { $it.Tag = $acct.id }
    $itemShared.Name = 'itemShared'
    $btnMore.ContextMenuStrip = $menu

    $btnOpen.add_Click({
        param($sender, $e)
        $a = $script:Accounts | Where-Object { $_.id -eq $sender.Tag } | Select-Object -First 1
        if ($a) { Open-Account $a }
    })
    $card.add_DoubleClick({
        param($sender, $e)
        $a = $script:Accounts | Where-Object { $_.id -eq $sender.Tag } | Select-Object -First 1
        if ($a) { Open-Account $a }
    })
    $btnMore.add_Click({
        param($sender, $e)
        $sender.ContextMenuStrip.Show([System.Windows.Forms.Cursor]::Position)
    })
    $itemLogin.add_Click({
        param($sender, $e)
        $a = $script:Accounts | Where-Object { $_.id -eq $sender.Tag } | Select-Object -First 1
        if ($a) { Open-Account $a -Login }
    })
    $itemShared.add_Click({ param($sender, $e) Open-SharedDir })
    $itemRename.add_Click({
        param($sender, $e)
        $a = $script:Accounts | Where-Object { $_.id -eq $sender.Tag } | Select-Object -First 1
        if (-not $a) { return }
        $new = [Microsoft.VisualBasic.Interaction]::InputBox((T 'dlg.rename.prompt'), (T 'dlg.rename.title'), $a.name)
        if ($new -and $new.Trim()) {
            $a.name = $new.Trim()
            Save-State
            Refresh-Cards
        }
    })
    $itemFolder.add_Click({
        param($sender, $e)
        $a = $script:Accounts | Where-Object { $_.id -eq $sender.Tag } | Select-Object -First 1
        if (-not $a) { return }
        $d = Get-AccountDir $a
        if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Force -Path $d | Out-Null }
        Start-Process explorer.exe -ArgumentList ('"{0}"' -f $d)
    })
    $itemReset.add_Click({
        param($sender, $e)
        $a = $script:Accounts | Where-Object { $_.id -eq $sender.Tag } | Select-Object -First 1
        if (-not $a) { return }
        if (Test-AccountRunning $a) {
            [System.Windows.Forms.MessageBox]::Show((T 'msg.busy'), (T 'app.title')) | Out-Null
            return
        }
        $r = [System.Windows.Forms.MessageBox]::Show((T 'msg.reset.body'), (T 'msg.reset.title'), 'YesNo', 'Question')
        if ($r -ne 'Yes') { return }
        $d = Get-AccountDir $a
        if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue }
        New-Item -ItemType Directory -Force -Path $d | Out-Null
        $a.lastUsed = ''
        Save-State
        Refresh-Cards
    })
    $itemDel.add_Click({
        param($sender, $e)
        $a = $script:Accounts | Where-Object { $_.id -eq $sender.Tag } | Select-Object -First 1
        if (-not $a) { return }
        if (Test-AccountRunning $a) {
            [System.Windows.Forms.MessageBox]::Show((T 'msg.busy'), (T 'app.title')) | Out-Null
            return
        }
        $r = [System.Windows.Forms.MessageBox]::Show((T 'msg.del.body' $a.name), (T 'msg.del.title'), 'YesNo', 'Question')
        if ($r -ne 'Yes') { return }
        $d = Get-AccountDir $a
        if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue }
        $script:Accounts.Remove($a)
        Save-State
        Refresh-Cards
    })

    $script:List.Controls.Add($card)
    Set-RoundRegion $card 10
    Layout-Card $card
    $card.add_Resize({ param($s, $e) Set-RoundRegion $s 10; Layout-Card $s })
    $script:Rows[$acct.id] = @{ Card = $card; Status = $lblStatus; Open = $btnOpen }
    return $card
}

# ------------------------------------------------------------
# 对话框
# ------------------------------------------------------------
function New-Dialog([string]$title, [int]$w, [int]$h) {
    $d = New-Object System.Windows.Forms.Form
    $d.Text = $title
    $d.ClientSize = New-Object System.Drawing.Size($w, $h)
    $d.StartPosition = 'CenterParent'
    $d.FormBorderStyle = 'FixedDialog'
    $d.MaximizeBox = $false
    $d.MinimizeBox = $false
    $d.BackColor = (HtmlColor $script:Palette.CARD)
    $d.Font = $script:UiFont
    $d.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    return $d
}

function Add-AccountRecord([string]$name, [string]$email) {
    $id = [guid]::NewGuid().ToString('N').Substring(0, 12)
    $dir = Join-Path $script:ProfileRoot $id
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $acct = [pscustomobject]@{
        id       = $id
        name     = $name
        email    = $email
        created  = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        lastUsed = ''
    }
    [void]$script:Accounts.Add($acct)
    return $acct
}

function Show-AddDialog {
    $d = New-Dialog (T 'dlg.add.title') 420 252
    $tip = New-Object System.Windows.Forms.Label
    $tip.Text = (T 'dlg.add.tip')
    $tip.ForeColor = (HtmlColor $script:Palette.SUB)
    $tip.Location = New-Object System.Drawing.Point(24, 16)
    $tip.Size = New-Object System.Drawing.Size(372, 22)
    $d.Controls.Add($tip)

    $l1 = New-Object System.Windows.Forms.Label
    $l1.Text = (T 'dlg.add.name')
    $l1.Location = New-Object System.Drawing.Point(24, 52)
    $l1.AutoSize = $true
    $d.Controls.Add($l1)

    $t1 = New-Object System.Windows.Forms.TextBox
    $t1.Location = New-Object System.Drawing.Point(24, 74)
    $t1.Size = New-Object System.Drawing.Size(372, 26)
    $d.Controls.Add($t1)

    $l2 = New-Object System.Windows.Forms.Label
    $l2.Text = (T 'dlg.add.email')
    $l2.Location = New-Object System.Drawing.Point(24, 112)
    $l2.AutoSize = $true
    $d.Controls.Add($l2)

    $t2 = New-Object System.Windows.Forms.TextBox
    $t2.Location = New-Object System.Drawing.Point(24, 134)
    $t2.Size = New-Object System.Drawing.Size(372, 26)
    $d.Controls.Add($t2)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = (T 'dlg.add.ok')
    $ok.Size = New-Object System.Drawing.Size(116, 34)
    $ok.Location = New-Object System.Drawing.Point(280, 196)
    $ok.FlatStyle = 'Flat'
    $ok.UseVisualStyleBackColor = $false
    $ok.FlatAppearance.BorderSize = 0
    $ok.FlatAppearance.MouseOverBackColor = (HtmlColor '#1F5CD0')
    $ok.BackColor = (HtmlColor $script:Palette.ACC)
    $ok.ForeColor = [System.Drawing.Color]::White
    $ok.DialogResult = 'OK'
    $d.Controls.Add($ok)

    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = (T 'common.cancel')
    $cancel.Size = New-Object System.Drawing.Size(96, 34)
    $cancel.Location = New-Object System.Drawing.Point(176, 196)
    $cancel.FlatStyle = 'Flat'
    $cancel.DialogResult = 'Cancel'
    $d.Controls.Add($cancel)
    $d.AcceptButton = $ok
    $d.CancelButton = $cancel
    $d.add_Shown({ $t1.Focus() })

    if ($d.ShowDialog($form) -eq 'OK') {
        $name = $t1.Text.Trim()
        if (-not $name) { $name = (T 'name.auto' ($script:Accounts.Count + 1)) }
        return @{ name = $name; email = $t2.Text.Trim() }
    }
    return $null
}

function Show-BatchDialog {
    $d = New-Dialog (T 'dlg.batch.title') 470 400
    $tip = New-Object System.Windows.Forms.Label
    $tip.Text = (T 'dlg.batch.tip')
    $tip.ForeColor = (HtmlColor $script:Palette.SUB)
    $tip.Location = New-Object System.Drawing.Point(22, 14)
    $tip.Size = New-Object System.Drawing.Size(426, 22)
    $d.Controls.Add($tip)

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ScrollBars = 'Vertical'
    $tb.Location = New-Object System.Drawing.Point(22, 44)
    $tb.Size = New-Object System.Drawing.Size(426, 262)
    $tb.Font = New-Object System.Drawing.Font('Consolas', 9.5)
    $d.Controls.Add($tb)

    $hint = New-Object System.Windows.Forms.Label
    $hint.Text = (T 'dlg.batch.hint')
    $hint.ForeColor = (HtmlColor $script:Palette.SUB)
    $hint.Location = New-Object System.Drawing.Point(22, 314)
    $hint.Size = New-Object System.Drawing.Size(426, 20)
    $d.Controls.Add($hint)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = (T 'dlg.batch.ok')
    $ok.Size = New-Object System.Drawing.Size(112, 34)
    $ok.Location = New-Object System.Drawing.Point(336, 344)
    $ok.FlatStyle = 'Flat'
    $ok.UseVisualStyleBackColor = $false
    $ok.FlatAppearance.BorderSize = 0
    $ok.FlatAppearance.MouseOverBackColor = (HtmlColor '#1F5CD0')
    $ok.BackColor = (HtmlColor $script:Palette.ACC)
    $ok.ForeColor = [System.Drawing.Color]::White
    $ok.DialogResult = 'OK'
    $d.Controls.Add($ok)

    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = (T 'common.cancel')
    $cancel.Size = New-Object System.Drawing.Size(96, 34)
    $cancel.Location = New-Object System.Drawing.Point(228, 344)
    $cancel.FlatStyle = 'Flat'
    $cancel.DialogResult = 'Cancel'
    $d.Controls.Add($cancel)
    $d.CancelButton = $cancel
    $d.AcceptButton = $ok

    if ($d.ShowDialog($form) -eq 'OK') { return $tb.Text }
    return $null
}

function Show-Settings {
    $d = New-Dialog (T 'dlg.set.title') 560 306
    $l = New-Object System.Windows.Forms.Label
    $l.Text = (T 'dlg.set.chrome')
    $l.Location = New-Object System.Drawing.Point(22, 18)
    $l.AutoSize = $true
    $d.Controls.Add($l)

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Text = $script:ChromePath
    $tb.Location = New-Object System.Drawing.Point(22, 42)
    $tb.Size = New-Object System.Drawing.Size(392, 26)
    $d.Controls.Add($tb)

    $browse = New-Object System.Windows.Forms.Button
    $browse.Text = (T 'dlg.set.browse')
    $browse.Size = New-Object System.Drawing.Size(96, 28)
    $browse.Location = New-Object System.Drawing.Point(428, 41)
    $browse.FlatStyle = 'Flat'
    $d.Controls.Add($browse)
    $browse.add_Click({
        param($sender, $e)
        $ofd = New-Object System.Windows.Forms.OpenFileDialog
        $ofd.Filter = (T 'dlg.set.filter')
        if ($ofd.ShowDialog() -eq 'OK') { $sender.Parent.Controls['tbChrome'].Text = $ofd.FileName }
    })
    $tb.Name = 'tbChrome'

    $info = New-Object System.Windows.Forms.Label
    $info.Text = (T 'dlg.set.datadir' $script:DataRoot)
    $info.ForeColor = (HtmlColor $script:Palette.SUB)
    $info.Location = New-Object System.Drawing.Point(22, 82)
    $info.Size = New-Object System.Drawing.Size(510, 20)
    $d.Controls.Add($info)

    $openDir = New-Object System.Windows.Forms.Button
    $openDir.Text = (T 'dlg.set.opendir')
    $openDir.Size = New-Object System.Drawing.Size(122, 30)
    $openDir.Location = New-Object System.Drawing.Point(22, 106)
    $openDir.FlatStyle = 'Flat'
    $d.Controls.Add($openDir)
    $openDir.add_Click({ param($sender, $e) Start-Process explorer.exe -ArgumentList ('"{0}"' -f $script:DataRoot) })

    # 界面语言
    $sep = New-Object System.Windows.Forms.Label
    $sep.Location = New-Object System.Drawing.Point(22, 150)
    $sep.Size = New-Object System.Drawing.Size(510, 1)
    $sep.BackColor = (HtmlColor $script:Palette.LINE)
    $d.Controls.Add($sep)

    $lLang = New-Object System.Windows.Forms.Label
    $lLang.Text = (T 'dlg.set.lang')
    $lLang.Location = New-Object System.Drawing.Point(22, 164)
    $lLang.AutoSize = $true
    $d.Controls.Add($lLang)

    $cb = New-Object System.Windows.Forms.ComboBox
    $cb.Name = 'cbLang'
    $cb.DropDownStyle = 'DropDownList'
    $cb.Location = New-Object System.Drawing.Point(22, 186)
    $cb.Size = New-Object System.Drawing.Size(200, 26)
    $cb.Font = $script:UiFont
    $idx = 0
    for ($i = 0; $i -lt $script:Langs.Count; $i++) {
        [void]$cb.Items.Add($script:Langs[$i].label)
        if ($script:Langs[$i].code -eq $script:Lang) { $idx = $i }
    }
    $cb.SelectedIndex = $idx
    $d.Controls.Add($cb)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = (T 'dlg.set.ok')
    $ok.Size = New-Object System.Drawing.Size(96, 32)
    $ok.Location = New-Object System.Drawing.Point(428, 254)
    $ok.FlatStyle = 'Flat'
    $ok.UseVisualStyleBackColor = $false
    $ok.FlatAppearance.BorderSize = 0
    $ok.FlatAppearance.MouseOverBackColor = (HtmlColor '#1F5CD0')
    $ok.BackColor = (HtmlColor $script:Palette.ACC)
    $ok.ForeColor = [System.Drawing.Color]::White
    $ok.DialogResult = 'OK'
    $d.Controls.Add($ok)

    if ($d.ShowDialog($form) -eq 'OK') {
        $script:ChromePath = $tb.Text.Trim()
        $newLang = $script:Lang
        if ($cb.SelectedIndex -ge 0 -and $cb.SelectedIndex -lt $script:Langs.Count) {
            $newLang = $script:Langs[$cb.SelectedIndex].code
        }
        if ($newLang -ne $script:Lang) {
            $script:Lang = $newLang
            Load-Strings
            Save-State
            Apply-Language
        } else {
            Save-State
        }
    }
}

# 语言切换后把已有界面文字换掉，不用重启
function Apply-Language {
    $form.Text = (T 'app.title')
    $lblTitle.Text = (T 'app.title')
    $lblSub.Text = (T 'head.sub')
    $btnAdd.Text = (T 'btn.add')
    $btnBatch.Text = (T 'btn.batch')
    $btnSend.Text = (T 'btn.send')
    $btnGear.Text = '⚙'
    $lblHint.Text = (T 'foot.hint')
    $script:Empty.Text = (T 'empty.text')
    Update-EyeLabel
    if ($script:Accounts.Count -eq 0) { $script:Empty.Visible = $true }
    Resize-Layout
    Refresh-Cards
}

# ------------------------------------------------------------
# 互传：把链接 / 提示词发给其他账号
# ------------------------------------------------------------
function Open-SharedDir {
    New-Item -ItemType Directory -Force -Path $script:SharedDir | Out-Null
    Start-Process explorer.exe -ArgumentList ('"{0}"' -f $script:SharedDir)
}

function Add-SharedNote([string]$txt) {
    try {
        New-Item -ItemType Directory -Force -Path $script:SharedDir | Out-Null
        $f = Join-Path $script:SharedDir $script:NotesFile
        $line = ('[{0}] {1}' -f (Get-Date).ToString('MM-dd HH:mm'), ($txt -replace "`r?`n", ' / '))
        Add-Content -LiteralPath $f -Value $line -Encoding UTF8
    } catch { }
}

function Show-SendDialog {
    $d = New-Dialog (T 'dlg.send.title') 640 580

    $tip = New-Object System.Windows.Forms.Label
    $tip.Text = (T 'dlg.send.tip')
    $tip.ForeColor = (HtmlColor $script:Palette.SUB)
    $tip.Location = New-Object System.Drawing.Point(22, 12)
    $tip.Size = New-Object System.Drawing.Size(590, 44)
    $d.Controls.Add($tip)

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ScrollBars = 'Vertical'
    $tb.Location = New-Object System.Drawing.Point(22, 58)
    $tb.Size = New-Object System.Drawing.Size(596, 130)
    $tb.Font = New-Object System.Drawing.Font($script:FontName, 9.5)
    $d.Controls.Add($tb)

    $lblTo = New-Object System.Windows.Forms.Label
    $lblTo.Text = (T 'dlg.send.to')
    $lblTo.ForeColor = (HtmlColor $script:Palette.SUB)
    $lblTo.Location = New-Object System.Drawing.Point(22, 198)
    $lblTo.AutoSize = $true
    $d.Controls.Add($lblTo)

    $list = New-Object System.Windows.Forms.CheckedListBox
    $list.Name = 'sendList'
    $list.Location = New-Object System.Drawing.Point(22, 220)
    $list.Size = New-Object System.Drawing.Size(490, 210)
    $list.CheckOnClick = $true
    $list.BorderStyle = 'FixedSingle'
    $list.Font = New-Object System.Drawing.Font($script:FontName, 9.5)
    $d.Controls.Add($list)

    $ids = New-Object System.Collections.ArrayList
    foreach ($a in $script:Accounts) {
        $mask = Mask-Email ([string]$a.email)
        $label = [string]$a.name
        if ($mask -and $mask -ne (T 'mail.none')) { $label = $label + '   ·   ' + $mask }
        [void]$ids.Add($a.id)
        [void]$list.Items.Add($label, $true)
    }

    $btnAll = New-Object System.Windows.Forms.Button
    $btnAll.Text = (T 'dlg.send.all')
    $btnAll.Size = New-Object System.Drawing.Size(96, 32)
    $btnAll.Location = New-Object System.Drawing.Point(522, 220)
    $btnAll.FlatStyle = 'Flat'
    $d.Controls.Add($btnAll)
    $btnAll.add_Click({
        param($sender, $e)
        $lst = $sender.Parent.Controls['sendList']
        if ($lst) { for ($i = 0; $i -lt $lst.Items.Count; $i++) { $lst.SetItemChecked($i, $true) } }
    })

    $btnNone = New-Object System.Windows.Forms.Button
    $btnNone.Text = (T 'dlg.send.none')
    $btnNone.Size = New-Object System.Drawing.Size(96, 32)
    $btnNone.Location = New-Object System.Drawing.Point(522, 258)
    $btnNone.FlatStyle = 'Flat'
    $d.Controls.Add($btnNone)
    $btnNone.add_Click({
        param($sender, $e)
        $lst = $sender.Parent.Controls['sendList']
        if ($lst) { for ($i = 0; $i -lt $lst.Items.Count; $i++) { $lst.SetItemChecked($i, $false) } }
    })

    $btnDir = New-Object System.Windows.Forms.Button
    $btnDir.Text = (T 'dlg.send.folder')
    $btnDir.Size = New-Object System.Drawing.Size(96, 32)
    $btnDir.Location = New-Object System.Drawing.Point(522, 300)
    $btnDir.FlatStyle = 'Flat'
    $d.Controls.Add($btnDir)
    $btnDir.add_Click({ param($sender, $e) Open-SharedDir })

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = (T 'dlg.send.ok')
    $ok.Size = New-Object System.Drawing.Size(110, 36)
    $ok.Location = New-Object System.Drawing.Point(416, 452)
    $ok.FlatStyle = 'Flat'
    $ok.UseVisualStyleBackColor = $false
    $ok.FlatAppearance.BorderSize = 0
    $ok.FlatAppearance.MouseOverBackColor = (HtmlColor '#1F5CD0')
    $ok.BackColor = (HtmlColor $script:Palette.ACC)
    $ok.ForeColor = [System.Drawing.Color]::White
    $ok.DialogResult = 'OK'
    $d.Controls.Add($ok)

    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = (T 'common.cancel')
    $cancel.Size = New-Object System.Drawing.Size(90, 36)
    $cancel.Location = New-Object System.Drawing.Point(532, 452)
    $cancel.FlatStyle = 'Flat'
    $cancel.DialogResult = 'Cancel'
    $d.Controls.Add($cancel)
    $d.CancelButton = $cancel

    $d.AcceptButton = $ok
    $d.ActiveControl = $tb

    if ($d.ShowDialog($form) -eq 'OK') {
        $sel = @()
        for ($i = 0; $i -lt $list.Items.Count; $i++) {
            if ($list.GetItemChecked($i)) { $sel += [string]$ids[$i] }
        }
        return @{ text = $tb.Text; ids = $sel }
    }
    return $null
}

# ------------------------------------------------------------
# 事件
# ------------------------------------------------------------
$btnAdd.add_Click({
    $res = Show-AddDialog
    if ($res) {
        $a = Add-AccountRecord $res.name $res.email
        Save-State
        Refresh-Cards
        Open-Account $a
    }
})

$btnBatch.add_Click({
    $txt = Show-BatchDialog
    if (-not $txt) { return }
    $added = 0
    foreach ($line in ($txt -split "`r?`n")) {
        $ln = $line.Trim()
        if (-not $ln) { continue }
        $parts = $ln -split '[,，\t;；]'
        $name = $parts[0].Trim()
        $mail = ''
        if ($parts.Count -gt 1) { $mail = $parts[1].Trim() }
        if (-not $name -and $mail) { $name = $mail.Split('@')[0] }
        if (-not $name) { continue }
        Add-AccountRecord $name $mail | Out-Null
        $added++
    }
    if ($added -gt 0) {
        Save-State
        Refresh-Cards
    }
})

$btnGear.add_Click({ Show-Settings })

$btnEye.add_Click({
    $script:ShowEmail = -not $script:ShowEmail
    Save-State
    Update-EyeLabel
    Refresh-Cards
})

$btnSend.add_Click({
    $res = Show-SendDialog
    if (-not $res) { return }
    $text = ([string]$res.text).Trim()
    if (-not $text) { return }

    $lines = @($text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $urls = @($lines | Where-Object { $_ -match '^https?://\S+$' })
    $plain = @($lines | Where-Object { $_ -notmatch '^https?://\S+$' })

    $targets = @()
    foreach ($id in @($res.ids)) {
        $a = $script:Accounts | Where-Object { $_.id -eq $id } | Select-Object -First 1
        if ($a) { $targets += $a }
    }

    $opened = 0
    if ($urls.Count -gt 0 -and $targets.Count -gt 0) {
        foreach ($a in $targets) {
            Open-UrlsInAccount $a $urls
            $opened++
        }
        Save-State
        if ($script:SettleTimer) { $script:SettleTimer.Start() }
    }

    if ($plain.Count -gt 0) {
        $plainText = ($plain -join "`r`n")
        try { [System.Windows.Forms.Clipboard]::SetText($plainText) } catch { }
        Add-SharedNote $plainText
    }

    $msg = @()
    if ($opened -gt 0) { $msg += (T 'msg.send.opened' $opened $urls.Count) }
    if ($urls.Count -gt 0 -and $targets.Count -eq 0) { $msg += (T 'msg.send.noselect') }
    if ($plain.Count -gt 0) { $msg += (T 'msg.send.copied' $script:NotesFile) }
    if ($msg.Count -gt 0) { [System.Windows.Forms.MessageBox]::Show(($msg -join "`r`n"), (T 'msg.send.title')) | Out-Null }
})

$script:List.add_Resize({
    $w = [math]::Max(320, ($script:List.ClientSize.Width - 44))
    foreach ($c in @($script:List.Controls)) { $c.Width = $w }
})

$script:WatchTimer = New-Object System.Windows.Forms.Timer
$script:WatchTimer.Interval = 3500
$script:WatchTimer.add_Tick({ Update-RunningState })

$script:SettleTimer = New-Object System.Windows.Forms.Timer
$script:SettleTimer.Interval = 1200
$script:SettleTimer.add_Tick({
    Update-RunningState
    $script:SettleTimer.Stop()
})

$form.add_Resize({ Resize-Layout })

$form.add_Shown({
    Resize-Layout
    Update-EyeLabel
    Refresh-Cards
    $script:WatchTimer.Start()
    if (-not $script:ChromePath) { Show-Settings }
})

$form.add_KeyDown({
    param($s, $e)
    if ($e.KeyCode -eq 'F5') { Refresh-Cards }
})

# ------------------------------------------------------------
# 启动（账号与语言在文件开头已经读过了，这里只补 Chrome 路径）
# ------------------------------------------------------------
if (-not $script:ChromePath) {
    $script:ChromePath = Find-Chrome
    if ($script:ChromePath) { Save-State }
}

if ($SelfTest) {
    Resize-Layout
    Refresh-Cards
    Write-Output ('SELFTEST OK accounts=' + $script:Accounts.Count + ' chrome=' + $script:ChromePath + ' lang=' + $script:Lang + ' font=' + $script:FontName)
    $form.Dispose()
    return
}

[void][System.Windows.Forms.Application]::Run($form)
