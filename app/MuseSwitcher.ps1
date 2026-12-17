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
$script:SharedDir   = Join-Path $script:DataRoot '共享素材'
$script:Accounts    = New-Object System.Collections.ArrayList
$script:ChromePath  = ''
$script:Rows        = @{}
$script:MuseHome    = 'https://muse.ai/'
$script:MuseLogin   = 'https://muse.ai/access'
$script:ShowEmail   = $false
$script:UiFont      = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

New-Item -ItemType Directory -Force -Path $script:ProfileRoot | Out-Null

# ------------------------------------------------------------
# 数据读写
# ------------------------------------------------------------
function Save-State {
    $obj = [pscustomobject]@{
        version    = 1
        chromePath = $script:ChromePath
        showEmail  = [bool]$script:ShowEmail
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
    if (Test-Path -LiteralPath $script:DataFile) {
        try {
            $raw = [System.IO.File]::ReadAllText($script:DataFile, [System.Text.Encoding]::UTF8)
            $obj = $raw | ConvertFrom-Json
            if ($obj.PSObject.Properties.Name -contains 'chromePath') { $script:ChromePath = [string]$obj.chromePath }
            if ($obj.PSObject.Properties.Name -contains 'showEmail') { $script:ShowEmail = [bool]$obj.showEmail }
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
}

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
        [System.Windows.Forms.MessageBox]::Show("没找到 Chrome，请在设置里手动指定 chrome.exe 的位置。", 'Muse 账号切换器') | Out-Null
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
        [System.Windows.Forms.MessageBox]::Show(("打开失败：{0}" -f $_.Exception.Message), 'Muse 账号切换器') | Out-Null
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
$form.Text = 'Muse 账号切换器'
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
$lblTitle.Text = 'Muse 账号切换器'
$lblTitle.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 14, [System.Drawing.FontStyle]::Bold)
$lblTitle.ForeColor = (HtmlColor $script:Palette.TXT)
$lblTitle.AutoSize = $true
$lblTitle.Location = New-Object System.Drawing.Point(24, 18)
$header.Controls.Add($lblTitle)

$lblSub = New-Object System.Windows.Forms.Label
$lblSub.Text = '每个账号独立登录，点「打开」切换'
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

$btnAdd = New-HeaderButton '+ 添加账号' 400 112 $true
$btnBatch = New-HeaderButton '批量添加' 520 100 $false
$btnSend = New-HeaderButton '互传' 628 80 $false
$btnEye = New-HeaderButton '显示邮箱' 716 100 $false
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
$lblHint.Text = '登录一次就会记住；再点「打开」不会重复开窗，直接切到已开的那个'
$lblHint.ForeColor = (HtmlColor $script:Palette.SUB)
$lblHint.AutoSize = $true
$lblHint.Location = New-Object System.Drawing.Point(210, 11)
$footer.Controls.Add($lblHint)

$script:Empty = New-Object System.Windows.Forms.Label
$script:Empty.TextAlign = 'MiddleCenter'
$script:Empty.Text = "还没有账号`r`n点右上角「+ 添加账号」，填个名字，登录一次就记住了"
$script:Empty.ForeColor = (HtmlColor $script:Palette.SUB)
$script:Empty.Size = New-Object System.Drawing.Size(700, 220)
$script:Empty.Visible = $false
$script:List.Controls.Add($script:Empty)

function Resize-Layout {
    $c = $form.ClientSize
    $header.Width = $c.Width
    $btnGear.Location = New-Object System.Drawing.Point(($c.Width - 60), 24)
    $btnEye.Location = New-Object System.Drawing.Point(($c.Width - 170), 24)
    $btnSend.Location = New-Object System.Drawing.Point(($c.Width - 258), 24)
    $btnBatch.Location = New-Object System.Drawing.Point(($c.Width - 366), 24)
    $btnAdd.Location = New-Object System.Drawing.Point(($c.Width - 486), 24)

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
            $row.Status.Text = '运行中 · 再点「打开」会切到这个窗口'
            $row.Status.ForeColor = (HtmlColor $script:Palette.OK)
            $row.Open.Text = '切过去'
        } else {
            if ($acct.lastUsed) {
                $t = $acct.lastUsed
                try { $t = ([datetime]$acct.lastUsed).ToString('MM-dd HH:mm') } catch { }
                $row.Status.Text = ('上次使用 {0} · 配置已保存' -f $t)
            } else {
                $row.Status.Text = '还没登录 · 点「打开」登录一次就好'
            }
            $row.Status.ForeColor = (HtmlColor $script:Palette.SUB)
            $row.Open.Text = '打开'
        }
    }
}

function Update-EyeLabel {
    if ($script:ShowEmail) { $btnEye.Text = '隐藏邮箱' } else { $btnEye.Text = '显示邮箱' }
}

function Refresh-Cards {
    $script:Rows = @{}
    foreach ($c in @($script:List.Controls)) {
        if ($c -ne $script:Empty) { $script:List.Controls.Remove($c); $c.Dispose() }
    }
    $script:Empty.Visible = ($script:Accounts.Count -eq 0)
    $script:Empty.Width = [math]::Max(320, ($script:List.ClientSize.Width - 44))
    foreach ($acct in $script:Accounts) { New-AccountCard $acct | Out-Null }
    $lblCount.Text = ('共 {0} 个账号' -f $script:Accounts.Count)
    Update-RunningState
}

function Mask-Email([string]$mail) {
    $mail = $mail.Trim()
    if (-not $mail) { return '未填写邮箱' }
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
        $fnt = New-Object System.Drawing.Font('Microsoft YaHei UI', 14, [System.Drawing.FontStyle]::Bold)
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
    $lblName.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 11, [System.Drawing.FontStyle]::Bold)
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
        $lblMail.Text = '未填写邮箱'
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
    $lblStatus.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 8.5)
    $lblStatus.ForeColor = (HtmlColor $script:Palette.SUB)
    $lblStatus.AutoSize = $false
    $lblStatus.AutoEllipsis = $true
    $lblStatus.Location = New-Object System.Drawing.Point(80, 58)
    $lblStatus.Height = 20
    $lblStatus.BackColor = [System.Drawing.Color]::Transparent
    $card.Controls.Add($lblStatus)

    $btnOpen = New-Object System.Windows.Forms.Button
    $btnOpen.Name = 'btnOpen'
    $btnOpen.Text = '打开'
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
    $btnMore.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnMore.Cursor = 'Hand'
    $btnMore.Tag = $acct.id
    $card.Controls.Add($btnMore)

    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $itemLogin = $menu.Items.Add('重新登录（打开登录页）')
    $itemRename = $menu.Items.Add('重命名')
    $itemFolder = $menu.Items.Add('打开配置文件夹')
    $itemShared = $menu.Items.Add('打开共享素材库')
    $itemReset = $menu.Items.Add('清空该账号登录数据')
    $menu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator)) | Out-Null
    $itemDel = $menu.Items.Add('删除账号')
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
        $new = [Microsoft.VisualBasic.Interaction]::InputBox('新的账号名称：', '重命名', $a.name)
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
            [System.Windows.Forms.MessageBox]::Show('这个账号的窗口还开着，先在 Chrome 里关掉再操作。', 'Muse 账号切换器') | Out-Null
            return
        }
        $r = [System.Windows.Forms.MessageBox]::Show('会删掉这个账号保存的登录状态和浏览数据，之后需要重新登录。继续？', '清空登录数据', 'YesNo', 'Question')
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
            [System.Windows.Forms.MessageBox]::Show('这个账号的窗口还开着，先在 Chrome 里关掉再删除。', 'Muse 账号切换器') | Out-Null
            return
        }
        $r = [System.Windows.Forms.MessageBox]::Show(("确认删除账号「{0}」？配置数据会一起删除。" -f $a.name), '删除账号', 'YesNo', 'Question')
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
    $d = New-Dialog '添加账号' 420 252
    $tip = New-Object System.Windows.Forms.Label
    $tip.Text = '填个名字方便区分，邮箱可留空。'
    $tip.ForeColor = (HtmlColor $script:Palette.SUB)
    $tip.Location = New-Object System.Drawing.Point(24, 16)
    $tip.Size = New-Object System.Drawing.Size(372, 22)
    $d.Controls.Add($tip)

    $l1 = New-Object System.Windows.Forms.Label
    $l1.Text = '账号名称'
    $l1.Location = New-Object System.Drawing.Point(24, 52)
    $l1.AutoSize = $true
    $d.Controls.Add($l1)

    $t1 = New-Object System.Windows.Forms.TextBox
    $t1.Location = New-Object System.Drawing.Point(24, 74)
    $t1.Size = New-Object System.Drawing.Size(372, 26)
    $d.Controls.Add($t1)

    $l2 = New-Object System.Windows.Forms.Label
    $l2.Text = '邮箱（可留空）'
    $l2.Location = New-Object System.Drawing.Point(24, 112)
    $l2.AutoSize = $true
    $d.Controls.Add($l2)

    $t2 = New-Object System.Windows.Forms.TextBox
    $t2.Location = New-Object System.Drawing.Point(24, 134)
    $t2.Size = New-Object System.Drawing.Size(372, 26)
    $d.Controls.Add($t2)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = '保存并登录'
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
    $cancel.Text = '取消'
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
        if (-not $name) { $name = '账号 ' + ($script:Accounts.Count + 1) }
        return @{ name = $name; email = $t2.Text.Trim() }
    }
    return $null
}

function Show-BatchDialog {
    $d = New-Dialog '批量添加' 470 400
    $tip = New-Object System.Windows.Forms.Label
    $tip.Text = "每行一个账号，格式：名称,邮箱（邮箱可省略）"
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
    $hint.Text = '只创建账号条目，不自动登录；之后逐个点「打开」登录。'
    $hint.ForeColor = (HtmlColor $script:Palette.SUB)
    $hint.Location = New-Object System.Drawing.Point(22, 314)
    $hint.Size = New-Object System.Drawing.Size(426, 20)
    $d.Controls.Add($hint)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = '全部创建'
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
    $cancel.Text = '取消'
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
    $d = New-Dialog '设置' 540 226
    $l = New-Object System.Windows.Forms.Label
    $l.Text = 'Chrome 位置'
    $l.Location = New-Object System.Drawing.Point(22, 18)
    $l.AutoSize = $true
    $d.Controls.Add($l)

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Text = $script:ChromePath
    $tb.Location = New-Object System.Drawing.Point(22, 42)
    $tb.Size = New-Object System.Drawing.Size(380, 26)
    $d.Controls.Add($tb)

    $browse = New-Object System.Windows.Forms.Button
    $browse.Text = '浏览…'
    $browse.Size = New-Object System.Drawing.Size(96, 28)
    $browse.Location = New-Object System.Drawing.Point(412, 41)
    $browse.FlatStyle = 'Flat'
    $d.Controls.Add($browse)
    $browse.add_Click({
        param($sender, $e)
        $ofd = New-Object System.Windows.Forms.OpenFileDialog
        $ofd.Filter = 'chrome.exe|chrome.exe|可执行文件|*.exe'
        if ($ofd.ShowDialog() -eq 'OK') { $sender.Parent.Controls['tbChrome'].Text = $ofd.FileName }
    })
    $tb.Name = 'tbChrome'

    $info = New-Object System.Windows.Forms.Label
    $info.Text = ('数据目录：' + $script:DataRoot)
    $info.ForeColor = (HtmlColor $script:Palette.SUB)
    $info.Location = New-Object System.Drawing.Point(22, 82)
    $info.Size = New-Object System.Drawing.Size(490, 20)
    $d.Controls.Add($info)

    $openDir = New-Object System.Windows.Forms.Button
    $openDir.Text = '打开数据目录'
    $openDir.Size = New-Object System.Drawing.Size(112, 30)
    $openDir.Location = New-Object System.Drawing.Point(22, 108)
    $openDir.FlatStyle = 'Flat'
    $d.Controls.Add($openDir)
    $openDir.add_Click({ param($sender, $e) Start-Process explorer.exe -ArgumentList ('"{0}"' -f $script:DataRoot) })

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = '保存'
    $ok.Size = New-Object System.Drawing.Size(96, 32)
    $ok.Location = New-Object System.Drawing.Point(412, 172)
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
        Save-State
    }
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
        $f = Join-Path $script:SharedDir '提示词记录.txt'
        $line = ('[{0}] {1}' -f (Get-Date).ToString('MM-dd HH:mm'), ($txt -replace "`r?`n", ' / '))
        Add-Content -LiteralPath $f -Value $line -Encoding UTF8
    } catch { }
}

function Show-SendDialog {
    $d = New-Dialog '互传 · 链接 / 提示词' 640 580

    $tip = New-Object System.Windows.Forms.Label
    $tip.Text = "粘贴链接（一行一个）会直接在选中账号里打开；纯文字按提示词处理，复制到剪贴板并存进素材库。"
    $tip.ForeColor = (HtmlColor $script:Palette.SUB)
    $tip.Location = New-Object System.Drawing.Point(22, 14)
    $tip.Size = New-Object System.Drawing.Size(590, 40)
    $d.Controls.Add($tip)

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ScrollBars = 'Vertical'
    $tb.Location = New-Object System.Drawing.Point(22, 56)
    $tb.Size = New-Object System.Drawing.Size(596, 132)
    $tb.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9.5)
    $d.Controls.Add($tb)

    $lblTo = New-Object System.Windows.Forms.Label
    $lblTo.Text = '发给哪些账号'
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
    $list.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9.5)
    $d.Controls.Add($list)

    $ids = New-Object System.Collections.ArrayList
    foreach ($a in $script:Accounts) {
        $mask = Mask-Email ([string]$a.email)
        $label = [string]$a.name
        if ($mask -and $mask -ne '未填写邮箱') { $label = $label + '   ·   ' + $mask }
        [void]$ids.Add($a.id)
        [void]$list.Items.Add($label, $true)
    }

    $btnAll = New-Object System.Windows.Forms.Button
    $btnAll.Text = '全选'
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
    $btnNone.Text = '全不选'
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
    $btnDir.Text = '共享素材库'
    $btnDir.Size = New-Object System.Drawing.Size(96, 32)
    $btnDir.Location = New-Object System.Drawing.Point(522, 300)
    $btnDir.FlatStyle = 'Flat'
    $d.Controls.Add($btnDir)
    $btnDir.add_Click({ param($sender, $e) Open-SharedDir })

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = '发出去'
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
    $cancel.Text = '取消'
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
    if ($opened -gt 0) { $msg += ('已在 {0} 个账号里打开 {1} 条链接' -f $opened, $urls.Count) }
    if ($urls.Count -gt 0 -and $targets.Count -eq 0) { $msg += '没勾选账号，链接没发出去' }
    if ($plain.Count -gt 0) { $msg += '文字已复制到剪贴板，并追加到「共享素材库\提示词记录.txt」' }
    if ($msg.Count -gt 0) { [System.Windows.Forms.MessageBox]::Show(($msg -join "`r`n"), '互传') | Out-Null }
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
# 启动
# ------------------------------------------------------------
Load-State
if (-not $script:ChromePath) {
    $script:ChromePath = Find-Chrome
    if ($script:ChromePath) { Save-State }
}

if ($SelfTest) {
    Resize-Layout
    Refresh-Cards
    Write-Output ('SELFTEST OK accounts=' + $script:Accounts.Count + ' chrome=' + $script:ChromePath)
    $form.Dispose()
    return
}

[void][System.Windows.Forms.Application]::Run($form)
