# 可爱桌面小组件 v2 (Windows / PowerShell + WPF, no install needed)
# Downstream sync (automatic): schedule from the Apple Calendar subscription .ics
# plus suggestions/todos from widget-data.json, both in the user's own GitHub repo
# Xiaode666/xiaode-calendar; polled every 5 min, manual sync button in header.
# Upstream sync: timer/todo records queue locally; the sync button sends them to
# 可爱's mailbox (yuki-muse-521@muse.ai) via the user's QQ SMTP auth code if set
# up (DPAPI-encrypted on this PC only), otherwise copies text to paste to 可爱.
$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12} catch {}

$script:IcsUrl = 'https://raw.githubusercontent.com/Xiaode666/xiaode-calendar/main/xiaode-calendar.ics'
$script:DataUrl = 'https://raw.githubusercontent.com/Xiaode666/xiaode-calendar/main/widget-data.json'
$script:MuseMail = 'yuki-muse-521@muse.ai'
$script:Version = '4.6.0'
$script:Changelog = @"
可爱桌面小组件 v4.6.0 更新公告
· 计时可选颜色：计时卡里点色点选（蓝/绿/紫/橙/红/粉/青/黄/灰，与人生管理同一套），开始前、计时中、暂停时都能改，结束回传会写明颜色，每段都带
· v4.5.0 计时改成分段记录：暂停再继续会记成几段，暂停的空档不算进日程
· v4.4.1 建议不再进待办，只留在日程里
· v4.4.0 待办新增明日安排
· v4.3.4 一键更新测试版
· v4.3.3 修复：一键更新黑框报错退出的问题
· v4.3.2 去掉打开时的更新公告弹窗，公告只在旁聊发
· v4.3.1 修复：一键更新点了退出却没换上新版的问题
· v4.3.0 迷你按钮换成小窗图标；待办恢复白色卡片背景；底部不再挤压截断
· v4.2.2 修复：双击打开时弹出黑色终端窗口的问题
· v4.2.1 修复：更新公告每次打开都弹的问题
· v4.2.0 UI 迭代：按钮改圆角半透明、悬停变色；「置顶」挪到底部，标题不再被挤掉
· v4.1.2 修复：一键更新后旧版退不干净、新版打不开的问题
· v4.1.1 修复：启动时不再弹出黑色 PowerShell 窗口
· v4.1.0 新增迷你模式：点头部「迷你」缩成小条，只留下一下项、计时和同步状态，放旁边不占地方；点「展开」恢复，关掉重开也记得
· v4.0.1 修复：更新公告第一次没弹出来的问题
· v4.0.0 正式版：版本号改用三段式 X.Y.Z：大改动进 X、新功能进 Y、修小问题进 Z
· 新增：每次更新后第一次打开，自动弹出更新说明（就是这个）
· v3.8：背景改成和人生管理空间一样的蓝灰渐变，计时卡浅天蓝到薄荷绿渐变；颜色分类保留（白=日程、黄=建议、红=截止、灰=已过去）
· v3.7：计时加「取消」按钮，误触可丢弃；计时不到2分钟点结束会先确认
"@
$script:VersionUrl = 'https://raw.githubusercontent.com/Xiaode666/xiaode-calendar/main/widget-version.txt'
$script:ScriptUrl = 'https://raw.githubusercontent.com/Xiaode666/xiaode-calendar/main/KeaiWidget.ps1'
$script:UpdateAvailable = $null
$script:AppDir = Join-Path $env:APPDATA 'KeaiWidget'
$script:ScriptPath = $MyInvocation.MyCommand.Path
$script:ScriptDir = Split-Path -Parent $script:ScriptPath
if (-not (Test-Path $script:AppDir)) { New-Item -ItemType Directory -Path $script:AppDir -Force | Out-Null}
$script:SettingsPath = Join-Path $script:AppDir 'settings.json'
$script:StatePath = Join-Path $script:AppDir 'state.json'
$script:CachePath = Join-Path $script:AppDir 'cache.ics'
$script:OutboxPath = Join-Path $script:AppDir 'sync-outbox.txt'
$script:SeedPath = Join-Path $script:ScriptDir 'data.json'
$script:DataCachePath = Join-Path $script:AppDir 'cache-widget-data.json'
$script:SmtpPath = Join-Path $script:AppDir 'smtp.json'

# Relaunch headless so Windows Terminal does not flash a black console window
if (-not $env:KEAI_HEADLESS) {
    $conhost = Join-Path $env:SystemRoot 'System32\conhost.exe'
    if (Test-Path $conhost) {
        $env:KEAI_HEADLESS = '1'
        Start-Process $conhost -ArgumentList '--headless','powershell','-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',('"' + $script:ScriptPath + '"') -WindowStyle Hidden
        exit 0
    }
}
$script:Mutex = New-Object Threading.Mutex($false, 'KeaiWidgetSingleInstance')
if (-not $script:Mutex.WaitOne(0)) { exit 0 }
try {
    Add-Type -Name ConsoleWin -Namespace Keai -MemberDefinition '[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow(); [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);'
    $consoleHwnd = [Keai.ConsoleWin]::GetConsoleWindow()
    if ($consoleHwnd -ne [IntPtr]::Zero) { [void][Keai.ConsoleWin]::ShowWindow($consoleHwnd, 0) }
} catch {}
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Security

# ---------- settings / state ----------
function Read-JsonFile($path) {
if (Test-Path $path) {
try { return (Get-Content -Raw -Encoding UTF8 $path | ConvertFrom-Json)} catch { return $null}
}
return $null
}
$script:Settings = @{ left = $null; top = $null; width = 370; height = 600; topmost = $true; opacity = 0.96; view = 'today'; lastSeenVersion = $null; mini = $false; timerColor = 'blue'}
$s = Read-JsonFile $script:SettingsPath
if ($s) { foreach ($k in @($script:Settings.Keys)) { if ($null -ne $s.$k) { $script:Settings[$k] = $s.$k}}}
function Save-Settings {
$script:Settings | ConvertTo-Json | Set-Content -Encoding UTF8 $script:SettingsPath
}
$script:Checked = @{}
$script:CustomTodos = @()
$script:TimerLog = @()
$script:Pending = @()
$script:SavedTimer = $null
$st = Read-JsonFile $script:StatePath
if ($st) {
if ($st.checked) { foreach ($p in $st.checked.PSObject.Properties) { $script:Checked[$p.Name] = [bool]$p.Value}}
if ($st.customTodos) { $script:CustomTodos = @($st.customTodos)}
if ($st.timerLog) { $script:TimerLog = @($st.timerLog)}
    if ($st.pending) { $script:Pending = @($st.pending) }
    $script:SavedTimer = $st.timer
}
function Save-State {
@{ checked = $script:Checked; customTodos = @($script:CustomTodos); timerLog = @($script:TimerLog); pending = @($script:Pending); timer = $script:SavedTimer } |
ConvertTo-Json -Depth 6 | Set-Content -Encoding UTF8 $script:StatePath
}

# ---------- ICS parsing ----------
function ConvertTo-IcsDate($value) {
# returns @{ Date=[datetime]; AllDay=[bool]} in local time, or $null
if (-not $value) { return $null}
$v = $value.Trim()
if ($v -match '^\d{8}$') {
$d = [datetime]::ParseExact($v, 'yyyyMMdd', $null)
return @{ Date = $d; AllDay = $true}
}
if ($v -match '^(\d{8}T\d{6})(Z)?$') {
$d = [datetime]::ParseExact($Matches[1], 'yyyyMMddTHHmmss', $null)
if ($Matches[2] -eq 'Z') { $d = [datetime]::SpecifyKind($d, [DateTimeKind]::Utc).ToLocalTime()}
return @{ Date = $d; AllDay = $false}
}
return $null
}
function Parse-Ics($text) {
$events = @()
if (-not $text) { return $events}
$lines = @()
foreach ($raw in ($text -split "`r?`n")) {
if ($raw -match '^[ \t]' -and $lines.Count -gt 0) { $lines[$lines.Count - 1] += $raw.Substring(1)}
elseif ($raw.Trim() -ne '') { $lines += $raw.Trim()}
}
$cur = $null
foreach ($line in $lines) {
if ($line -eq 'BEGIN:VEVENT') { $cur = @{}; continue}
if ($line -eq 'END:VEVENT') {
if ($cur -and $cur.ContainsKey('start')) {
$events += [pscustomobject]@{
Start = $cur.start; End = $cur.end; AllDay = [bool]$cur.allDay
Title = $cur.title; Location = $cur.location; Kind = $cur.kind
}
}
$cur = $null; continue
}
if ($null -eq $cur) { continue}
$idx = $line.IndexOf(':')
if ($idx -lt 1) { continue}
$namePart = $line.Substring(0, $idx); $value = $line.Substring($idx + 1)
$name = ($namePart -split ';')[0].ToUpper()
switch ($name) {
'DTSTART' { $p = ConvertTo-IcsDate $value; if ($p) { $cur.start = $p.Date; $cur.allDay = $p.AllDay}}
'DTEND' { $p = ConvertTo-IcsDate $value; if ($p) { $cur.end = $p.Date}}
'SUMMARY' { $cur.title = ($value -replace '\\,', ',' -replace '\\;', ';' -replace '\\n', ' ')}
'LOCATION' { $cur.location = ($value -replace '\\,', ',')}
}
}
foreach ($e in $events) {
if (-not $e.End) { $e.End = $e.Start}
$e.Kind = if ($e.Title -like '截止：*') { 'deadline'} else { 'event'}
if ($e.Kind -eq 'deadline') { $e.Title = $e.Title.Substring(3)}
}
return @($events | Sort-Object Start)
}
$script:Events = @()
$script:RemoteTodos = @()   # @{ Key; Label; Done }
$script:TodoLabels = @{}
$script:LastSync = $null
$script:SyncOnline = $false
$script:DataGeneratedAt = $null
function Refresh-Data {
    $online = $false
    # 1) calendar subscription (courses / deadlines / confirmed arrangements)
    $icsText = $null
    try {
        $resp = Invoke-WebRequest -Uri ($script:IcsUrl + '?t=' + [DateTimeOffset]::Now.ToUnixTimeSeconds()) -UseBasicParsing -TimeoutSec 8 -Headers @{ 'Cache-Control' = 'no-cache' }
        $icsText = $resp.Content; $online = $true
        Set-Content -Encoding UTF8 $script:CachePath $icsText
    } catch {
        if (Test-Path $script:CachePath) { $icsText = Get-Content -Raw -Encoding UTF8 $script:CachePath }
    }
    # 2) widget data (suggestions + deadline checklist todos), exported from 人生管理
    $data = $null
    try {
        $resp2 = Invoke-WebRequest -Uri ($script:DataUrl + '?t=' + [DateTimeOffset]::Now.ToUnixTimeSeconds()) -UseBasicParsing -TimeoutSec 8 -Headers @{ 'Cache-Control' = 'no-cache' }
        $data = $resp2.Content | ConvertFrom-Json; $online = $true
        Set-Content -Encoding UTF8 $script:DataCachePath $resp2.Content
    } catch {
        $data = Read-JsonFile $script:DataCachePath
    }
    $events = @(Parse-Ics $icsText)
    $todos = @()
    if ($data) {
        $script:DataGeneratedAt = $data.generatedAt
        $today = (Get-Date).Date
        foreach ($s in @($data.suggestions)) {
            if (-not $s.start) { continue }
            $st = [datetime]::ParseExact("$($s.date) $($s.start)", 'yyyy-MM-dd HH:mm', $null)
            $en = if ($s.end) { [datetime]::ParseExact("$($s.date) $($s.end)", 'yyyy-MM-dd HH:mm', $null) } else { $st.AddMinutes(30) }
            $dup = $events | Where-Object { $_.Start -eq $st -and $_.Title -eq $s.title }
            if (-not $dup) {
                $events += [pscustomobject]@{ Start = $st; End = $en; AllDay = $false
                    Title = $s.title; Location = '建议 · 未确认'; Kind = 'suggestion' }
            }
        }
        $tomorrow = $today.AddDays(1)
        foreach ($ev in @($events | Where-Object { $_.Start.Date -eq $tomorrow -and $_.Kind -eq 'event' -and $_.Title -notlike '*睡眠*' } | Sort-Object Start)) {
            $todos += @{ Key = "ev|$($ev.Start.ToString('yyyy-MM-dd HH:mm'))|$($ev.Title)"; Label = "明日 $($ev.Start.ToString('HH:mm')) $($ev.Title)"; Done = $false }
        }
        foreach ($dl in @($data.deadlines)) {
            if (-not $dl.dueDate) { continue }
            $due = [datetime]::ParseExact($dl.dueDate, 'yyyy-MM-dd', $null)
            if ($due -lt $today -or $due -gt $today.AddDays(7)) { continue }
            $open = @($dl.items | Where-Object { -not $_.done })
            if ($open.Count -eq 0 -and @($dl.items).Count -gt 0) { continue }
            if (@($dl.items).Count -eq 0) {
                $todos += @{ Key = "dl|$($dl.dueDate)|$($dl.title)"
                             Label = "$($due.ToString('M月d日')) 截止：$($dl.title)"; Done = $false }
            } else {
                foreach ($it in $open) {
                    $todos += @{ Key = "item|$($dl.title)|$($it.label)"
                                 Label = "$($due.ToString('M月d日')) $($dl.title)：$($it.label)"; Done = $false }
                }
            }
        }
    }
    $script:Events = @($events | Sort-Object Start)
    $script:RemoteTodos = $todos
    $script:SyncOnline = $online
    if ($online) { $script:LastSync = Get-Date }
    try {
        $v = (Invoke-WebRequest -Uri ($script:VersionUrl + '?t=' + [DateTimeOffset]::Now.ToUnixTimeSeconds()) -UseBasicParsing -TimeoutSec 5).Content.Trim()
        if ($v -and [version]$v -gt [version]$script:Version) { $script:UpdateAvailable = $v } else { $script:UpdateAvailable = $null }
    } catch {}
    return $online
}

# ---------- upstream sync (pending queue -> Muse mailbox) ----------
function Add-Pending($text) {
    $script:Pending = @($script:Pending) + $text
    Add-Content -Encoding UTF8 $script:OutboxPath $text
    Save-State
}
$script:SmtpConfigCache = $null; $script:SmtpConfigLoaded = $false
function Get-SmtpConfig {
    if ($script:SmtpConfigLoaded) { return $script:SmtpConfigCache }
    $cfg = Read-JsonFile $script:SmtpPath
    if (-not $cfg -or -not $cfg.email -or -not $cfg.codeProtected) { $script:SmtpConfigLoaded = $true; return $null }
    try {
        $bytes = [Convert]::FromBase64String($cfg.codeProtected)
        $plain = [Security.Cryptography.ProtectedData]::Unprotect($bytes, $null, 'CurrentUser')
        $script:SmtpConfigCache = @{ Email = $cfg.email; Code = [Text.Encoding]::UTF8.GetString($plain) }; $script:SmtpConfigLoaded = $true; return $script:SmtpConfigCache
    } catch { $script:SmtpConfigLoaded = $true; return $null }
}
function Save-SmtpConfig($email, $code) {
    $bytes = [Text.Encoding]::UTF8.GetBytes($code)
    $protected = [Security.Cryptography.ProtectedData]::Protect($bytes, $null, 'CurrentUser')
    @{ email = $email; codeProtected = [Convert]::ToBase64String($protected) } |
        ConvertTo-Json | Set-Content -Encoding UTF8 $script:SmtpPath
    $script:SmtpConfigCache = @{ Email = $email; Code = $code }; $script:SmtpConfigLoaded = $true
}
function Send-PendingMail {
    # returns $true when sent (or nothing pending); $false when not configured / failed
    if (@($script:Pending).Count -eq 0) { return $true }
    $cfg = Get-SmtpConfig
    if (-not $cfg) { return $false }
    $body = "可爱，这是桌面小组件自动回传的记录，请写进人生管理（计时记录进日程，待办完成就勾掉对应截止清单项），不要重复记：`r`n`r`n" +
            (@($script:Pending) -join "`r`n")
    $msg = New-Object Net.Mail.MailMessage($cfg.Email, $script:MuseMail, 'KEAI-WIDGET-SYNC 桌面小组件同步', $body)
    $smtp = New-Object Net.Mail.SmtpClient('smtp.qq.com', 587)
    $smtp.EnableSsl = $true
    $smtp.Credentials = New-Object Net.NetworkCredential($cfg.Email, $cfg.Code)
    $smtp.Timeout = 20000
    try {
        $smtp.Send($msg)
        $script:Pending = @(); Save-State
        return $true
    } catch {
        $script:LastMailError = $_.Exception.Message
        return $false
    } finally { $msg.Dispose(); $smtp.Dispose() }
}

# ---------- XAML ----------
$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
Title="可爱桌面小组件" Width="370" Height="600" MinWidth="310" MinHeight="430"
WindowStyle="None" AllowsTransparency="True" Background="Transparent"
ResizeMode="CanResizeWithGrip" ShowInTaskbar="True" FontFamily="Microsoft YaHei UI">
<Window.Resources>
<Style TargetType="Button">
<Setter Property="Background" Value="#B3FFFFFF"/>
<Setter Property="BorderBrush" Value="#CCD5E2"/>
<Setter Property="BorderThickness" Value="1"/>
<Setter Property="Foreground" Value="#1C1C1E"/>
<Setter Property="Cursor" Value="Hand"/>
<Setter Property="Template"><Setter.Value>
<ControlTemplate TargetType="Button">
<Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8" Padding="{TemplateBinding Padding}">
<ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
</Border>
<ControlTemplate.Triggers>
<Trigger Property="IsMouseOver" Value="True"><Setter TargetName="bd" Property="Background" Value="#E6F0FF"/></Trigger>
<Trigger Property="IsPressed" Value="True"><Setter TargetName="bd" Property="Background" Value="#CCE0FF"/></Trigger>
<Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.45"/></Trigger>
</ControlTemplate.Triggers>
</ControlTemplate>
</Setter.Value></Setter>
</Style>
</Window.Resources>
<Border x:Name="RootBorder" CornerRadius="16" BorderBrush="#CCD5E2" BorderThickness="1">
<Border.Background>
<LinearGradientBrush StartPoint="0,0" EndPoint="0,1">
<GradientStop Color="#EEF1F7" Offset="0"/>
<GradientStop Color="#E3E9F2" Offset="1"/>
</LinearGradientBrush>
</Border.Background>
<Border.Effect><DropShadowEffect BlurRadius="18" ShadowDepth="2" Opacity="0.25"/></Border.Effect>
<Grid Margin="14,10,14,10">
<Grid.RowDefinitions>
<RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
<RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
</Grid.RowDefinitions>
<StackPanel x:Name="Header" Grid.Row="0" Background="Transparent">
<Grid>
<Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
<TextBlock Text="可爱 · 今日" FontSize="16" FontWeight="Bold" Foreground="#1C1C1E" VerticalAlignment="Center"/>
<StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
<Button x:Name="UpdateBtn" Content="⬆ 有新版" Padding="8,3" FontSize="11" Margin="0,0,5,0" Visibility="Collapsed" Background="#FEF3C7"/>
<Button x:Name="SyncBtn" Content="⟳ 同步" Margin="2,0" Padding="9,2" FontSize="11" FontWeight="Bold" Foreground="#0066CC"/>
<Button x:Name="MiniBtn" Content="⧉" ToolTip="迷你模式" Margin="2,0" Padding="7,2" FontSize="13"/>
<Button x:Name="MinBtn" Content="—" Margin="2,0" Padding="7,2" FontSize="11"/>
<Button x:Name="CloseBtn" Content="✕" Margin="2,0,0,0" Padding="7,2" FontSize="11"/>
</StackPanel>
</Grid>
<TextBlock x:Name="DateText" FontSize="11" Foreground="#555B68"/>
<TextBlock x:Name="NextEvent" FontSize="11" Foreground="#0066CC" Text="" TextTrimming="CharacterEllipsis"/>
<TextBlock x:Name="SyncState" FontSize="11" FontWeight="Bold" Foreground="#16A34A" Text="● 同步中…"/>
</StackPanel>
<Border x:Name="TimerCard" Grid.Row="1" Margin="0,10,0,0" CornerRadius="12" Padding="12,9">
<Border.Background>
<LinearGradientBrush StartPoint="0,0" EndPoint="1,1">
<GradientStop Color="#DBEAFE" Offset="0"/>
<GradientStop Color="#E0F2FE" Offset="0.52"/>
<GradientStop Color="#D1FAE5" Offset="1"/>
</LinearGradientBrush>
</Border.Background>
<StackPanel>
<Grid>
<Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
<TextBox x:Name="TaskName" FontSize="13" BorderThickness="0" Background="Transparent" Foreground="#1C1C1E" VerticalAlignment="Center"/>
<TextBlock x:Name="TimerText" Grid.Column="1" Text="00:00:00" FontSize="20" FontWeight="Bold" Foreground="#0066CC" VerticalAlignment="Center"/>
</Grid>
<StackPanel x:Name="TimerButtons" Orientation="Horizontal" Margin="0,7,0,0">
<Button x:Name="StartBtn" Content="开始" Padding="14,4" Margin="0,0,6,0" FontSize="12"/>
<Button x:Name="PauseBtn" Content="暂停" Padding="14,4" Margin="0,0,6,0" FontSize="12" IsEnabled="False"/>
<Button x:Name="FinishBtn" Content="结束并同步" Padding="14,4" FontSize="12" IsEnabled="False"/>
<Button x:Name="CancelBtn" Content="取消" Padding="10,4" FontSize="12" Margin="6,0,0,0" IsEnabled="False" Foreground="#555B68"/>
</StackPanel>
<StackPanel x:Name="ColorRow" Orientation="Horizontal" Margin="0,7,0,0" VerticalAlignment="Center">
<TextBlock Text="颜色" FontSize="11" Foreground="#555B68" VerticalAlignment="Center" Margin="0,0,4,0"/>
<StackPanel x:Name="ColorDots" Orientation="Horizontal" VerticalAlignment="Center"/>
<TextBlock x:Name="ColorName" FontSize="11" FontWeight="Bold" Foreground="#555B68" VerticalAlignment="Center" Margin="5,0,0,0"/>
</StackPanel>
<TextBlock x:Name="TimerStatus" FontSize="11" Foreground="#555B68" Margin="0,5,0,0" TextWrapping="Wrap"/>
</StackPanel>
</Border>
<StackPanel x:Name="TabsPanel" Grid.Row="2" Orientation="Horizontal" Margin="0,10,0,6">
<Button x:Name="TodayTab" Content="今日待办+日程" Padding="10,4" Margin="0,0,6,0" FontSize="12"/>
<Button x:Name="WeekTab" Content="本周日程" Padding="10,4" FontSize="12"/>
</StackPanel>
<ScrollViewer x:Name="ContentScroll" Grid.Row="3" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
<StackPanel x:Name="ContentPanel"/>
</ScrollViewer>
<Grid x:Name="FooterPanel" Grid.Row="4" Margin="0,8,0,0">
<Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
<StackPanel>
<TextBlock x:Name="SyncText" FontSize="10" Foreground="#9CA3AF" TextWrapping="Wrap"/>
<StackPanel Orientation="Horizontal" Margin="0,3,0,0">
<TextBlock Text="透明度" FontSize="10" Foreground="#555B68" VerticalAlignment="Center"/>
<Slider x:Name="OpacitySlider" Width="55" Minimum="0.55" Maximum="1" Margin="4,0" VerticalAlignment="Center"/>
<Button x:Name="TopmostBtn" Content="置顶" Padding="7,2" FontSize="10" Margin="6,0,0,0" VerticalAlignment="Center"/>
<CheckBox x:Name="AutostartBox" Content="开机自启" FontSize="10" Foreground="#555B68" VerticalAlignment="Center" Margin="6,0,0,0"/>
</StackPanel>
</StackPanel>
<StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Bottom">
<Button x:Name="SmtpBtn" Content="自动回传" Padding="7,3" FontSize="11" Margin="0,0,5,0"/>
<Button x:Name="OpenLogBtn" Content="记录" Padding="8,3" FontSize="11"/>
</StackPanel>
</Grid>
</Grid>
</Border>
</Window>
'@
$window = [Windows.Markup.XamlReader]::Parse($xaml)
function Find($name) { return $window.FindName($name)}
$header = Find 'Header'; $dateText = Find 'DateText'; $taskName = Find 'TaskName'
$timerText = Find 'TimerText'; $timerStatus = Find 'TimerStatus'
$colorRow = Find 'ColorRow'; $colorDots = Find 'ColorDots'; $colorName = Find 'ColorName'
$startBtn = Find 'StartBtn'; $pauseBtn = Find 'PauseBtn'; $finishBtn = Find 'FinishBtn'; $cancelBtn = Find 'CancelBtn'
$content = Find 'ContentPanel'; $syncText = Find 'SyncText'
$todayTab = Find 'TodayTab'; $weekTab = Find 'WeekTab'
$topmostBtn = Find 'TopmostBtn'; $opacitySlider = Find 'OpacitySlider'; $autostartBox = Find 'AutostartBox'
$syncBtn = Find 'SyncBtn'; $syncState = Find 'SyncState'; $smtpBtn = Find 'SmtpBtn'; $nextEvent = Find 'NextEvent'; $updateBtn = Find 'UpdateBtn'; $miniBtn = Find 'MiniBtn'

$window.Width = [double]$script:Settings.width
$window.Height = [double]$script:Settings.height
$window.Topmost = [bool]$script:Settings.topmost
$window.Opacity = [double]$script:Settings.opacity
$opacitySlider.Value = [double]$script:Settings.opacity
if ($null -ne $script:Settings.left -and $null -ne $script:Settings.top) {
$window.WindowStartupLocation = 'Manual'
$window.Left = [double]$script:Settings.left; $window.Top = [double]$script:Settings.top
} else { $window.WindowStartupLocation = 'CenterScreen'}

# ---------- rendering helpers ----------
function New-Text($text, $size, $color, $bold) {
$t = New-Object Windows.Controls.TextBlock
$t.Text = $text; $t.FontSize = $size; $t.TextWrapping = 'Wrap'
$t.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString($color)
if ($bold) { $t.FontWeight = 'Bold'}
return $t
}
function New-SectionTitle($text) {
$t = New-Text $text 12 '#0066CC' $true
$t.Margin = '0,8,0,4'
return $t
}
function Format-Range($e) {
if ($e.AllDay) { return '全天'}
$s = $e.Start.ToString('HH:mm')
if ($e.End -and $e.End -gt $e.Start) { return "$s–$($e.End.ToString('HH:mm'))"}
return $s
}
function New-EventRow($e, $now) {
$border = New-Object Windows.Controls.Border
$border.CornerRadius = 9; $border.Padding = '9,6'; $border.Margin = '0,0,0,5'
$isNow = (-not $e.AllDay) -and $now -ge $e.Start -and $now -lt $e.End
$isPast = $e.End -lt $now -and $e.Start.Date -eq $now.Date
if ($isNow) { $border.Background = [Windows.Media.BrushConverter]::new().ConvertFromString('#DCE9FD')}
elseif ($e.Kind -eq 'deadline') { $border.Background = [Windows.Media.BrushConverter]::new().ConvertFromString('#FDECEC')}
elseif ($e.Kind -eq 'suggestion') { $border.Background = [Windows.Media.BrushConverter]::new().ConvertFromString('#FFF7E0')}
else { $border.Background = [Windows.Media.BrushConverter]::new().ConvertFromString('#FFFFFF')}
$grid = New-Object Windows.Controls.Grid
$c1 = New-Object Windows.Controls.ColumnDefinition; $c1.Width = '86'
$c2 = New-Object Windows.Controls.ColumnDefinition; $c2.Width = '*'
$grid.ColumnDefinitions.Add($c1); $grid.ColumnDefinitions.Add($c2)
$timeColor = if ($isPast) { '#9CA3AF'} else { '#0066CC'}
$time = New-Text (Format-Range $e) 12 $timeColor $true
[Windows.Controls.Grid]::SetColumn($time, 0); $grid.Children.Add($time) | Out-Null
$stack = New-Object Windows.Controls.StackPanel
$titleColor = if ($isPast) { '#9CA3AF'} else { '#1C1C1E'}
$prefix = ''
if ($e.Kind -eq 'deadline') { $prefix = '⏰ 截止 · '}
if ($isNow) { $prefix = '▶ 现在 · ' + $prefix}
$stack.Children.Add((New-Text ($prefix + $e.Title) 13 $titleColor $isNow)) | Out-Null
if ($e.Location) { $stack.Children.Add((New-Text $e.Location 11 '#555B68' $false)) | Out-Null}
[Windows.Controls.Grid]::SetColumn($stack, 1); $grid.Children.Add($stack) | Out-Null
$border.Child = $grid
return $border
}
function New-TodoRow($key, $label) {
$cb = New-Object Windows.Controls.CheckBox
$cb.Margin = '2,0,0,6'; $cb.FontSize = 13
$cb.IsChecked = [bool]$script:Checked[$key]
$tb = New-Text $label 13 $(if ($cb.IsChecked) { '#9CA3AF'} else { '#1C1C1E'}) $false
if ($cb.IsChecked) { $tb.TextDecorations = [Windows.TextDecorations]::Strikethrough}
$cb.Content = $tb
$cb.Tag = $key
    $script:TodoLabels[$key] = $label
$cb.Add_Click({
param($sender, $e)
$script:Checked[$sender.Tag] = [bool]$sender.IsChecked
        $label = $script:TodoLabels[$sender.Tag]
        $script:Pending = @($script:Pending | Where-Object { $_ -notlike "*$label*" })
        $verb = if ($sender.IsChecked) { '待办完成' } else { '待办取消完成' }
        Add-Pending "【$verb】$label（$((Get-Date).ToString('yyyy-MM-dd HH:mm')) 在桌面小组件操作）"
Save-State; Render
})
$card = New-Object Windows.Controls.Border
$card.CornerRadius = 10; $card.Padding = '8,6'; $card.Margin = '0,0,0,6'
$card.Background = [Windows.Media.BrushConverter]::new().ConvertFromString($(if ($cb.IsChecked) { '#EEF1F7' } else { '#FFFFFF' }))
$card.BorderBrush = [Windows.Media.BrushConverter]::new().ConvertFromString('#E1E8F2'); $card.BorderThickness = 1
$cb.Margin = '0'
$card.Child = $cb
return $card
}
function Render-Today {
$content.Children.Clear()
$now = Get-Date; $today = $now.Date
$dateText.Text = $now.ToString('yyyy年M月d日 dddd', [Globalization.CultureInfo]::GetCultureInfo('zh-CN'))
# todos: seed (today) + deadlines within 7 days + custom
$content.Children.Add((New-SectionTitle '今日待办（点一下打勾）')) | Out-Null
    $todoCount = 0
    $script:ShowAllTodos = [bool]$script:ShowAllTodos
    $visibleTodos = if ($script:ShowAllTodos) { $script:RemoteTodos } else { @($script:RemoteTodos | Select-Object -First 8) }
    foreach ($todo in $visibleTodos) {
        $content.Children.Add((New-TodoRow $todo.Key $todo.Label)) | Out-Null; $todoCount++
    }
    if ($todoCount -eq 0) {
        foreach ($e in $script:Events) {
            if ($e.Kind -eq 'deadline' -and $e.Start.Date -ge $today -and $e.Start.Date -le $today.AddDays(7)) {
                $label = "$($e.Start.ToString('M月d日')) 截止：$($e.Title)"
                $content.Children.Add((New-TodoRow ("dl|$($e.Start.ToString('yyyy-MM-dd'))|$($e.Title)") $label)) | Out-Null; $todoCount++
            }
        }
    }
foreach ($t in @($script:CustomTodos)) {
$content.Children.Add((New-TodoRow ("custom|$t") $t)) | Out-Null; $todoCount++
}
if (@($script:RemoteTodos).Count -gt 8) {
        $moreBtn = New-Object Windows.Controls.Button
        $moreBtn.Content = if ($script:ShowAllTodos) { '收起待办' } else { "展开全部 $(@($script:RemoteTodos).Count) 条待办" }
        $moreBtn.Padding = '10,3'; $moreBtn.FontSize = 11; $moreBtn.Margin = '0,0,0,4'
        $moreBtn.Add_Click({ $script:ShowAllTodos = -not $script:ShowAllTodos; Render })
        $content.Children.Add($moreBtn) | Out-Null
    }
    if ($todoCount -eq 0) { $content.Children.Add((New-Text '这一周没有截止，待办是空的。' 12 '#555B68' $false)) | Out-Null}
$addGrid = New-Object Windows.Controls.Grid
$ac1 = New-Object Windows.Controls.ColumnDefinition; $ac1.Width = '*'
$ac2 = New-Object Windows.Controls.ColumnDefinition; $ac2.Width = 'Auto'
$addGrid.ColumnDefinitions.Add($ac1); $addGrid.ColumnDefinitions.Add($ac2)
$addBox = New-Object Windows.Controls.TextBox
$addBox.FontSize = 12; $addBox.Margin = '0,2,6,0'; $addBox.ToolTip = '加一条自己的待办'
$addBtn = New-Object Windows.Controls.Button
$addBtn.Content = '加待办'; $addBtn.Padding = '10,3'; $addBtn.FontSize = 12
$addBtn.Tag = $addBox
$addBtn.Add_Click({
param($sender, $e)
$v = $sender.Tag.Text.Trim()
if ($v) { $script:CustomTodos = @($script:CustomTodos) + $v; Add-Pending "【新增待办】$v（桌面小组件添加，请记进人生管理待办）"; Save-State; Render}
})
[Windows.Controls.Grid]::SetColumn($addBox, 0); [Windows.Controls.Grid]::SetColumn($addBtn, 1)
$addGrid.Children.Add($addBox) | Out-Null; $addGrid.Children.Add($addBtn) | Out-Null
$content.Children.Add($addGrid) | Out-Null
# schedule
$content.Children.Add((New-SectionTitle '今日日程')) | Out-Null
$todayEvents = @($script:Events | Where-Object { $_.Start.Date -eq $today -and $_.Kind -ne 'deadline' -and $_.Title -notlike '*睡眠*' })
if ($todayEvents.Count -eq 0) {
$content.Children.Add((New-Text '今天日程是空的，安心自己安排。' 12 '#555B68' $false)) | Out-Null
} else {
foreach ($e in $todayEvents) { $content.Children.Add((New-EventRow $e $now)) | Out-Null}
}
$tomorrow = @($script:Events | Where-Object { $_.Start.Date -eq $today.AddDays(1) -and $_.Kind -ne 'deadline' -and $_.Title -notlike '*睡眠*' })
if ($tomorrow.Count -gt 0) {
$content.Children.Add((New-SectionTitle '明天')) | Out-Null
foreach ($e in $tomorrow) { $content.Children.Add((New-EventRow $e $now)) | Out-Null}
}
}
function Render-Week {
$content.Children.Clear()
$now = Get-Date; $today = $now.Date
$dateText.Text = $now.ToString('yyyy年M月d日 dddd', [Globalization.CultureInfo]::GetCultureInfo('zh-CN'))
$offset = ([int]$today.DayOfWeek + 6) % 7
$monday = $today.AddDays(-$offset)
$names = @('周一','周二','周三','周四','周五','周六','周日')
for ($i = 0; $i -lt 7; $i++) {
$day = $monday.AddDays($i)
$mark = if ($day -eq $today) { '（今天）'} else { ''}
$content.Children.Add((New-SectionTitle "$($names[$i]) $($day.ToString('M月d日'))$mark")) | Out-Null
$dayEvents = @($script:Events | Where-Object { $_.Start.Date -eq $day -and $_.Title -notlike '*睡眠*' })
        $dayTitles = @($dayEvents | Where-Object { $_.Kind -ne 'deadline' } | ForEach-Object { $_.Title })
        $dayEvents = @($dayEvents | Where-Object { $_.Kind -ne 'deadline' -or $dayTitles -notcontains $_.Title })
if ($dayEvents.Count -eq 0) {
$content.Children.Add((New-Text '—' 12 '#9CA3AF' $false)) | Out-Null
} else {
foreach ($e in $dayEvents) { $content.Children.Add((New-EventRow $e $now)) | Out-Null}
}
}
}
function Render {
if ($script:Settings.view -eq 'week') { Render-Week} else { Render-Today}
$todayTab.FontWeight = if ($script:Settings.view -eq 'today') { 'Bold'} else { 'Normal'}
$weekTab.FontWeight = if ($script:Settings.view -eq 'week') { 'Bold'} else { 'Normal'}
$topmostBtn.Content = if ($window.Topmost) { '置顶✓'} else { '置顶'}
    $nowR = Get-Date
    $next = $script:Events | Where-Object { $_.Kind -ne 'deadline' -and $_.End -gt $nowR -and $_.Title -notlike '*睡眠*' } | Select-Object -First 1
    if ($next) {
        $mins = [int][Math]::Ceiling(($next.Start - $nowR).TotalMinutes)
        $nextEvent.Text = if ($mins -le 0) { "▶ 正在进行：$($next.Title)（到 $($next.End.ToString('HH:mm'))）" }
                          elseif ($next.Start.Date -eq $nowR.Date) { "下一项 $($next.Start.ToString('HH:mm')) $($next.Title)（还有 $mins 分钟）" }
                          else { "下一项 $($next.Start.ToString('M月d日 HH:mm')) $($next.Title)" }
    } else { $nextEvent.Text = '' }
    $pendingCount = @($script:Pending).Count
    $updateBtn.Visibility = if ($script:UpdateAvailable) { 'Visible' } else { 'Collapsed' }
    if ($script:UpdateAvailable) { $updateBtn.Content = "⬆ 更新到 v$($script:UpdateAvailable)" }
    $syncBtn.Content = if ($pendingCount -gt 0) { "⟳ 同步（$pendingCount 条待回传）" } else { '⟳ 同步' }
    if (-not $script:SyncOnline) {
        $syncState.Text = '● 离线 · 显示缓存'
        $syncState.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString('#D97706')
    } elseif ($pendingCount -gt 0) {
        $syncState.Text = "● 已同步 $($script:LastSync.ToString('HH:mm')) · $pendingCount 条待回传"
        $syncState.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString('#D97706')
    } else {
        $syncState.Text = "● 已同步 $($script:LastSync.ToString('HH:mm'))"
        $syncState.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString('#16A34A')
    }
    $gen = '待办数据还没拉到'
    if ($script:DataGeneratedAt) {
        try {
            $genTime = [datetime]$script:DataGeneratedAt
            $ageMin = [int]((Get-Date) - $genTime).TotalMinutes
            $gen = "待办数据生成于 $($genTime.ToString('HH:mm'))"
        } catch { $gen = "待办数据生成于 $($script:DataGeneratedAt)" }
    }
    $auto = if (Get-SmtpConfig) { '自动回传已设置' } else { '自动回传未设置（点右下设置）' }
    $syncText.Text = "$gen · $auto · 每5分钟自动同步 · v$($script:Version)"
}

# ---------- timer ----------
# Color palette shared with 人生管理 (same key / 中文名 / hex). Default blue.
$script:TimerPalette = @(
    @{ key = 'blue';   name = '蓝'; hex = '#3B82F6' }
    @{ key = 'green';  name = '绿'; hex = '#22C55E' }
    @{ key = 'purple'; name = '紫'; hex = '#8B5CF6' }
    @{ key = 'orange'; name = '橙'; hex = '#F97316' }
    @{ key = 'red';    name = '红'; hex = '#EF4444' }
    @{ key = 'pink';   name = '粉'; hex = '#EC4899' }
    @{ key = 'teal';   name = '青'; hex = '#14B8A6' }
    @{ key = 'yellow'; name = '黄'; hex = '#EAB308' }
    @{ key = 'gray';   name = '灰'; hex = '#6B7280' }
)
function Get-TimerColorInfo($key) {
    foreach ($c in $script:TimerPalette) { if ($c.key -eq $key) { return $c } }
    return $script:TimerPalette[0]   # unknown / old state without color -> blue
}
function Format-TimerColor($key) {
    $c = Get-TimerColorInfo $key
    return "$($c.key) $($c.name) $($c.hex)"
}
$script:TimerColor = (Get-TimerColorInfo $script:Settings.timerColor).key
$script:ColorDotEls = @{}
function Update-ColorUI {
    $info = Get-TimerColorInfo $script:TimerColor
    foreach ($k in @($script:ColorDotEls.Keys)) {
        $dot = $script:ColorDotEls[$k]
        if ($k -eq $script:TimerColor) {
            $dot.Stroke = [Windows.Media.BrushConverter]::new().ConvertFromString('#1C1C1E')
            $dot.StrokeThickness = 2.5
        } else {
            $dot.Stroke = [Windows.Media.BrushConverter]::new().ConvertFromString('#FFFFFF')
            $dot.StrokeThickness = 1
        }
    }
    $colorName.Text = $info.name
    $timerText.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString($info.hex)
}
function Set-TimerColor($key) {
    # One color per task: picking before start, while running or while paused
    # recolors the whole task, including segments already closed by pauses.
    $script:TimerColor = (Get-TimerColorInfo $key).key
    foreach ($seg in @($script:TimerSegments)) { $seg.color = $script:TimerColor }
    $script:Settings.timerColor = $script:TimerColor
    Save-Settings
    Update-ColorUI
    if ($script:TimerFirstStart) { Save-TimerState }
}
foreach ($c in $script:TimerPalette) {
    $dot = New-Object Windows.Shapes.Ellipse
    $dot.Width = 16; $dot.Height = 16; $dot.Margin = '2,0'
    $dot.Fill = [Windows.Media.BrushConverter]::new().ConvertFromString($c.hex)
    $dot.Cursor = 'Hand'; $dot.Tag = $c.key
    $dot.ToolTip = "$($c.name) $($c.key) $($c.hex)"
    $dot.Add_MouseLeftButtonDown({
        param($sender, $e)
        Set-TimerColor $sender.Tag
        if ($script:TimerFirstStart) {
            $timerStatus.Text = "颜色已改成$((Get-TimerColorInfo $script:TimerColor).name)色，整任务每段都按这个颜色回传。"
        }
    })
    $script:ColorDotEls[$c.key] = $dot
    $colorDots.Children.Add($dot) | Out-Null
}
Update-ColorUI
$script:TimerRunning = $false
$script:TimerStartWall = $null
$script:TimerAccumulated = [TimeSpan]::Zero
$script:TimerFirstStart = $null
$script:TimerSegments = @()
function Close-CurrentSegment($segEnd) {
    if ($script:TimerStartWall -and $segEnd -gt $script:TimerStartWall) {
        $script:TimerSegments = @($script:TimerSegments) + [pscustomobject]@{ start = $script:TimerStartWall; end = $segEnd; color = $script:TimerColor }
    }
}
function Get-Elapsed {
$e = $script:TimerAccumulated
if ($script:TimerRunning) { $e += (Get-Date) - $script:TimerStartWall}
return $e
}
function Save-TimerState {
    if ($script:TimerFirstStart) {
        $script:SavedTimer = @{
            name = $taskName.Text.Trim()
            firstStart = $script:TimerFirstStart.ToString('yyyy-MM-dd HH:mm:ss')
            accumulatedSec = [int]$script:TimerAccumulated.TotalSeconds
            running = [bool]$script:TimerRunning
            startWall = if ($script:TimerStartWall) { $script:TimerStartWall.ToString('yyyy-MM-dd HH:mm:ss') } else { $null }
            color = $script:TimerColor
            segments = @($script:TimerSegments | ForEach-Object { @{ start = $_.start.ToString('yyyy-MM-dd HH:mm:ss'); end = $_.end.ToString('yyyy-MM-dd HH:mm:ss'); color = if ($_.color) { $_.color } else { $script:TimerColor } } })
        }
    } else { $script:SavedTimer = $null }
    Save-State
}
$tick = New-Object Windows.Threading.DispatcherTimer
$tick.Interval = [TimeSpan]::FromSeconds(1)
$script:TickCount = 0
$tick.Add_Tick({
$e = Get-Elapsed
$timerText.Text = '{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($e.TotalHours), $e.Minutes, $e.Seconds
$script:TickCount++
if ($script:TickCount % 30 -eq 0 -and $script:TimerFirstStart) { Save-TimerState }
if ($script:TickCount % 60 -eq 0) { Render }
})
$tick.Start()
$startBtn.Add_Click({
if (-not $taskName.Text.Trim()) { $taskName.Text = '专注任务'}
$script:TimerRunning = $true
$script:TimerStartWall = Get-Date
if (-not $script:TimerFirstStart) { $script:TimerFirstStart = Get-Date; $script:TimerSegments = @() }
$startBtn.IsEnabled = $false; $pauseBtn.IsEnabled = $true; $finishBtn.IsEnabled = $true; $cancelBtn.IsEnabled = $true
$timerStatus.Text = "计时中：$($taskName.Text.Trim())（$($script:TimerFirstStart.ToString('HH:mm')) 开始，$((Get-TimerColorInfo $script:TimerColor).name)色）"; Save-TimerState
})
$pauseBtn.Add_Click({
if ($script:TimerRunning) {
$pauseAt = Get-Date
$script:TimerAccumulated += $pauseAt - $script:TimerStartWall
Close-CurrentSegment $pauseAt
$script:TimerRunning = $false; $script:TimerStartWall = $null
$pauseBtn.Content = '继续'; $timerStatus.Text = "已暂停（已记 $(@($script:TimerSegments).Count) 段），点继续接着计，暂停时间不算。"; Save-TimerState
} else {
$script:TimerStartWall = Get-Date; $script:TimerRunning = $true
$pauseBtn.Content = '暂停'; $timerStatus.Text = "计时中：$($taskName.Text.Trim())（$((Get-TimerColorInfo $script:TimerColor).name)色）"; Save-TimerState
}
})
$cancelBtn.Add_Click({
    $ans = [Windows.MessageBox]::Show('取消这次计时？记录会直接丢弃，不同步。', '取消计时', 'YesNo', 'Question')
    if ($ans -ne 'Yes') { return }
    $script:TimerRunning = $false; $script:TimerAccumulated = [TimeSpan]::Zero; $script:TimerFirstStart = $null; $script:TimerSegments = @(); $script:TimerStartWall = $null; $script:SavedTimer = $null; Save-State
    $timerText.Text = '00:00:00'
    $startBtn.IsEnabled = $true; $pauseBtn.IsEnabled = $false; $pauseBtn.Content = '暂停'; $finishBtn.IsEnabled = $false; $cancelBtn.IsEnabled = $false
    $timerStatus.Text = '已取消这次计时，没有记录。改好任务名，点开始重新计。'
})
$finishBtn.Add_Click({
$end = Get-Date
$elapsed = Get-Elapsed
if ($elapsed.TotalMinutes -lt 2) {
    $ans = [Windows.MessageBox]::Show("才计了 $([int]$elapsed.TotalSeconds) 秒，确定要结束并同步吗？点否可以继续计时，误触的话点取消按钮直接丢弃。", '确认结束', 'YesNo', 'Question')
    if ($ans -ne 'Yes') { return }
}
$name = $taskName.Text.Trim(); if (-not $name) { $name = '专注任务'}
if ($script:TimerRunning) { Close-CurrentSegment $end }
$segments = @($script:TimerSegments)
if ($segments.Count -eq 0) {
    # Old saved state without segments: approximate one segment from first start.
    $fbStart = if ($script:TimerFirstStart) { $script:TimerFirstStart } else { $end - $elapsed }
    $segments = @([pscustomobject]@{ start = $fbStart; end = $fbStart + $elapsed; color = $script:TimerColor })
}
$mins = [int][Math]::Round($elapsed.TotalMinutes)
$colorText = Format-TimerColor $script:TimerColor
if ($segments.Count -eq 1) {
    $seg = $segments[0]
    $msg = "$($seg.start.ToString('yyyy-MM-dd HH:mm'))–$($seg.end.ToString('HH:mm')) $name（约${mins}分钟），请记入人生管理日程。`r`n颜色：$colorText"
} else {
    $lines = @("【分段计时】$name 共$($segments.Count)段，合计约${mins}分钟，请逐段记入人生管理日程，段与段之间的暂停空档不要记：")
    $lines += "颜色：$colorText（整任务每段同色）"
    for ($i = 0; $i -lt $segments.Count; $i++) {
        $seg = $segments[$i]
        $segMins = [int][Math]::Round(($seg.end - $seg.start).TotalMinutes)
        $segColor = if ($seg.color) { Format-TimerColor $seg.color } else { $colorText }
        $lines += "第$($i + 1)段 $($seg.start.ToString('yyyy-MM-dd HH:mm'))–$($seg.end.ToString('yyyy-MM-dd HH:mm')) $name（约${segMins}分钟）[颜色：$segColor]"
    }
    $msg = $lines -join "`r`n"
}
foreach ($seg in $segments) {
    $script:TimerLog = @($script:TimerLog) + [pscustomobject]@{
        date = $seg.start.ToString('yyyy-MM-dd'); start = $seg.start.ToString('HH:mm')
        end = $seg.end.ToString('HH:mm'); minutes = [int][Math]::Round(($seg.end - $seg.start).TotalMinutes); title = $name; color = if ($seg.color) { $seg.color } else { $script:TimerColor }
    }
}
Save-State
    Add-Pending $msg
$script:TimerRunning = $false; $script:TimerAccumulated = [TimeSpan]::Zero; $script:TimerFirstStart = $null; $script:TimerSegments = @(); $script:TimerStartWall = $null; $script:SavedTimer = $null; Save-State
$timerText.Text = '00:00:00'
$startBtn.IsEnabled = $true; $pauseBtn.IsEnabled = $false; $pauseBtn.Content = '暂停'; $finishBtn.IsEnabled = $false; $cancelBtn.IsEnabled = $false
    if (Send-PendingMail) {
        $timerStatus.Text = "完成 $name 约${mins}分钟，已自动回传给可爱，会写进人生管理日程。"
    } else {
        try { [Windows.Clipboard]::SetText($msg) } catch {}
        $timerStatus.Text = "完成 $name 约${mins}分钟，已进待回传队列。点右上「同步」回传（未设置自动回传时同步文本已复制，粘贴发给可爱也行）。"
    }
    Render
})

# ---------- window behaviour ----------
function Test-IsButton($obj) {
$o = $obj
while ($null -ne $o) {
if ($o -is [Windows.Controls.Button] -or $o -is [Windows.Controls.TextBox] -or
$o -is [Windows.Controls.CheckBox] -or $o -is [Windows.Controls.Slider]) { return $true}
$o = [Windows.Media.VisualTreeHelper]::GetParent($o)
}
return $false
}
$header.Add_MouseLeftButtonDown({
param($sender, $e)
if (-not (Test-IsButton $e.OriginalSource)) { try { $window.DragMove()} catch {}}
})
(Find 'MinBtn').Add_Click({ $window.WindowState = 'Minimized'})
(Find 'CloseBtn').Add_Click({ $window.Close()})
$topmostBtn.Add_Click({
$window.Topmost = -not $window.Topmost
$script:Settings.topmost = $window.Topmost; Save-Settings; Render
})
$opacitySlider.Add_ValueChanged({
param($sender, $e)
$window.Opacity = $sender.Value
$script:Settings.opacity = [Math]::Round($sender.Value, 2); Save-Settings
})
$todayTab.Add_Click({ $script:Settings.view = 'today'; Save-Settings; Render})
$weekTab.Add_Click({ $script:Settings.view = 'week'; Save-Settings; Render})
function Sync-Now($manual) {
    $syncState.Text = '◐ 同步中…'
    $syncState.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString('#0066CC')
    $window.Dispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::Render)
    Refresh-Data | Out-Null
    if (@($script:Pending).Count -gt 0) {
        if (Send-PendingMail) {
            $timerStatus.Text = '待回传记录已发给可爱，会写进人生管理。'
        } elseif ($manual) {
            try { [Windows.Clipboard]::SetText((@($script:Pending) -join "`r`n")) } catch {}
            $timerStatus.Text = '还没设置自动回传：待回传文本已复制，粘贴发给可爱即可；或点右下「设置自动回传」一次，以后点同步自动发。'
        }
    } elseif ($manual) {
        $timerStatus.Text = if ($script:SyncOnline) { "同步完成 $(Get-Date -Format 'HH:mm')，日程和待办都是最新的。" } else { '网络没通，显示的是上次同步的缓存。' }
    }
    Render
}
$syncBtn.Add_Click({ Sync-Now $true })
$updateBtn.Add_Click({
    try {
        $updateBtn.Content = '更新中…'; $updateBtn.IsEnabled = $false
        $newScript = Join-Path $script:AppDir 'KeaiWidget-new.ps1'
        Invoke-WebRequest -Uri ($script:ScriptUrl + '?t=' + [DateTimeOffset]::Now.ToUnixTimeSeconds()) -UseBasicParsing -TimeoutSec 20 -OutFile $newScript
        $downloaded = Get-Content -Raw $newScript
        if ($downloaded -notlike '*SyncBtn*' -or $downloaded -notlike '*UpdateBtn*') { throw '下载到的文件不对，已取消更新' }
        $target = $script:ScriptPath
        $updater = Join-Path $script:AppDir 'update.bat'
        $bat = "@echo off`r`n" +
               "timeout /t 2 /nobreak >nul`r`n" +
               "copy /y `"$newScript`" `"$target`" >nul`r`n" +
               "set KEAI_HEADLESS=1`r`n" +
               "start `"`" conhost --headless powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$target`"`r`n"
        [IO.File]::WriteAllText($updater, $bat, [Text.Encoding]::ASCII)
        Start-Process $updater -WindowStyle Hidden
        try { $script:Mutex.ReleaseMutex() } catch {}
        [Environment]::Exit(0)
    } catch {
        $updateBtn.IsEnabled = $true; $updateBtn.Content = '⬆ 更新失败，点我重试'
        $timerStatus.Text = "更新失败：$($_.Exception.Message)"
    }
})
$smtpBtn.Add_Click({
    $cfg = Get-SmtpConfig
    $dlg = New-Object Windows.Window
    $dlg.Title = '设置自动回传'; $dlg.Width = 380; $dlg.Height = 340
    $dlg.WindowStartupLocation = 'CenterOwner'; $dlg.Owner = $window
    $dlg.FontFamily = 'Microsoft YaHei UI'; $dlg.ResizeMode = 'NoResize'
    $panel = New-Object Windows.Controls.StackPanel; $panel.Margin = '16'
    $info = New-Object Windows.Controls.TextBlock
    $info.TextWrapping = 'Wrap'; $info.FontSize = 12
    $info.Text = "设置一次后，点「同步」或计时结束，小组件会用你的 QQ 邮箱把记录自动发给可爱，她写进人生管理。`n`n授权码不是 QQ 密码：在 QQ 邮箱网页版 → 设置 → 账户 → POP3/SMTP 服务 → 开启并生成授权码。授权码只加密存在你这台电脑上（Windows DPAPI），不上传。"
    $panel.Children.Add($info) | Out-Null
    $emailLabel = New-Object Windows.Controls.TextBlock; $emailLabel.Text = 'QQ 邮箱'; $emailLabel.Margin = '0,12,0,3'
    $panel.Children.Add($emailLabel) | Out-Null
    $emailBox = New-Object Windows.Controls.TextBox; $emailBox.FontSize = 13
    $emailBox.Text = if ($cfg) { $cfg.Email } else { '' }
    $panel.Children.Add($emailBox) | Out-Null
    $codeLabel = New-Object Windows.Controls.TextBlock; $codeLabel.Text = 'SMTP 授权码'; $codeLabel.Margin = '0,10,0,3'
    $panel.Children.Add($codeLabel) | Out-Null
    $codeBox = New-Object Windows.Controls.PasswordBox; $codeBox.FontSize = 13
    $panel.Children.Add($codeBox) | Out-Null
    $row = New-Object Windows.Controls.StackPanel; $row.Orientation = 'Horizontal'; $row.Margin = '0,16,0,0'
    $saveBtn = New-Object Windows.Controls.Button; $saveBtn.Content = '保存并测试发送'; $saveBtn.Padding = '12,5'; $saveBtn.Margin = '0,0,8,0'
    $clearBtn = New-Object Windows.Controls.Button; $clearBtn.Content = '清除设置'; $clearBtn.Padding = '12,5'
    $row.Children.Add($saveBtn) | Out-Null; $row.Children.Add($clearBtn) | Out-Null
    $panel.Children.Add($row) | Out-Null
    $dlg.Content = $panel
    $saveBtn.Add_Click({
        if (-not $emailBox.Text.Trim() -or -not $codeBox.Password) {
            [Windows.MessageBox]::Show('邮箱和授权码都要填。') | Out-Null; return
        }
        Save-SmtpConfig $emailBox.Text.Trim() $codeBox.Password
        Add-Pending "【桌面小组件同步测试】$((Get-Date).ToString('yyyy-MM-dd HH:mm')) 自动回传设置完成，这条不用记日程。"
        if (Send-PendingMail) {
            [Windows.MessageBox]::Show('设置成功，测试记录已发给可爱。以后点同步就自动回传。') | Out-Null
            $dlg.Close(); Render
        } else {
            [Windows.MessageBox]::Show("发送失败：$($script:LastMailError)`n检查授权码是否正确、SMTP 服务是否已开启。") | Out-Null
        }
    }.GetNewClosure())
    $clearBtn.Add_Click({
        if (Test-Path $script:SmtpPath) { Remove-Item $script:SmtpPath -Force }; $script:SmtpConfigCache = $null; $script:SmtpConfigLoaded = $true
        [Windows.MessageBox]::Show('已清除自动回传设置。') | Out-Null
        $dlg.Close(); Render
    }.GetNewClosure())
    $dlg.ShowDialog() | Out-Null
})
(Find 'OpenLogBtn').Add_Click({
if (-not (Test-Path $script:OutboxPath)) { Set-Content -Encoding UTF8 $script:OutboxPath '（还没有计时同步记录）'}
Start-Process notepad.exe $script:OutboxPath
})
# autostart shortcut
$startupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'KeaiWidget.lnk'
$autostartBox.IsChecked = Test-Path $startupLnk
$autostartBox.Add_Click({
param($sender, $e)
if ($sender.IsChecked) {
$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut($startupLnk)
$lnk.TargetPath = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$($script:ScriptPath)`""
$lnk.WorkingDirectory = $script:ScriptDir
$lnk.Save()
} elseif (Test-Path $startupLnk) { Remove-Item $startupLnk -Force}
})
$script:Mini = $false
$script:NormalWidth = $null; $script:NormalHeight = $null
function Set-MiniMode($on) {
    $script:Mini = [bool]$on
    $vis = if ($on) { 'Collapsed' } else { 'Visible' }
    foreach ($n in 'TabsPanel','ContentScroll','FooterPanel','TimerButtons','TimerStatus','DateText','ColorRow') {
        $el = Find $n; if ($el) { $el.Visibility = $vis }
    }
    if ($on) {
        $script:NormalWidth = $window.Width; $script:NormalHeight = $window.Height
        $window.MinWidth = 240; $window.MinHeight = 120
        $window.Width = 280; $window.Height = 168
        $miniBtn.Content = '⧈'; $miniBtn.ToolTip = '展开'
    } else {
        $window.MinWidth = 310; $window.MinHeight = 430
        if ($script:NormalWidth) { $window.Width = $script:NormalWidth; $window.Height = $script:NormalHeight }
        $miniBtn.Content = '⧉'; $miniBtn.ToolTip = '迷你模式'
    }
    if ($script:Settings.PSObject.Properties['mini']) { $script:Settings.mini = $script:Mini }
    else { $script:Settings | Add-Member -NotePropertyName mini -NotePropertyValue $script:Mini }
    Save-Settings
}
$miniBtn.Add_Click({ Set-MiniMode (-not $script:Mini) })
$window.Add_Closing({
$script:Settings.left = $window.Left; $script:Settings.top = $window.Top
if (-not $script:Mini) { $script:Settings.width = $window.Width; $script:Settings.height = $window.Height }
Save-Settings
})
# auto refresh every 30 minutes
$auto = New-Object Windows.Threading.DispatcherTimer
$auto.Interval = [TimeSpan]::FromMinutes(5)
$auto.Add_Tick({ Sync-Now $false })
$auto.Start()

# ---------- start ----------
Refresh-Data | Out-Null
$now = Get-Date
$next = $script:Events | Where-Object { $_.Kind -ne 'deadline' -and $_.End -gt $now -and $_.Start.Date -eq $now.Date} | Select-Object -First 1
$taskName.Text = if ($next) { $next.Title} else { '专注任务'}
$timerStatus.Text = '改好任务名，点开始计时；结束自动进待回传，点同步发给可爱写进人生管理。'
if ($script:SavedTimer -and $script:SavedTimer.firstStart) {
    try {
        $taskName.Text = $script:SavedTimer.name
        $savedColor = if ($script:SavedTimer.color) { $script:SavedTimer.color } else { 'blue' }
        $script:TimerColor = (Get-TimerColorInfo $savedColor).key
        $script:TimerFirstStart = [datetime]::ParseExact($script:SavedTimer.firstStart, 'yyyy-MM-dd HH:mm:ss', $null)
        $script:TimerAccumulated = [TimeSpan]::FromSeconds([int]$script:SavedTimer.accumulatedSec)
        $script:TimerSegments = @()
        if ($script:SavedTimer.segments) {
            foreach ($sg in @($script:SavedTimer.segments)) {
                $script:TimerSegments += [pscustomobject]@{
                    start = [datetime]::ParseExact($sg.start, 'yyyy-MM-dd HH:mm:ss', $null)
                    end = [datetime]::ParseExact($sg.end, 'yyyy-MM-dd HH:mm:ss', $null)
                    color = if ($sg.color) { (Get-TimerColorInfo $sg.color).key } else { $script:TimerColor }
                }
            }
        } elseif ($script:TimerAccumulated.TotalSeconds -gt 0) {
            # Old state had no segments; approximate the already-accumulated part as one segment.
            $script:TimerSegments = @([pscustomobject]@{ start = $script:TimerFirstStart; end = $script:TimerFirstStart + $script:TimerAccumulated; color = $script:TimerColor })
        }
        $startBtn.IsEnabled = $false; $pauseBtn.IsEnabled = $true; $finishBtn.IsEnabled = $true; $cancelBtn.IsEnabled = $true
        if ($script:SavedTimer.running -and $script:SavedTimer.startWall) {
            $wall = [datetime]::ParseExact($script:SavedTimer.startWall, 'yyyy-MM-dd HH:mm:ss', $null)
            $gap = (Get-Date) - $wall
            if ($gap.TotalHours -le 4) {
                $script:TimerStartWall = $wall; $script:TimerRunning = $true
                $timerStatus.Text = "已恢复计时：$($taskName.Text)（小组件关掉期间也算上了）"
            } else {
                $script:TimerStartWall = $null
                $pauseBtn.Content = '继续'
                $timerStatus.Text = "已恢复暂停的计时：$($taskName.Text)（间隔太久，关掉期间没算）"
            }
        } else {
            $pauseBtn.Content = '继续'
            $timerStatus.Text = "已恢复暂停的计时：$($taskName.Text)"
        }
    } catch { $script:SavedTimer = $null }
}
Update-ColorUI
Render
$window.Add_Loaded({
    if ($script:Settings.mini) { Set-MiniMode $true }
    if ($script:Settings.PSObject.Properties['lastSeenVersion']) { $script:Settings.lastSeenVersion = $script:Version }
    else { $script:Settings | Add-Member -NotePropertyName lastSeenVersion -NotePropertyValue $script:Version }
    Save-Settings
})
try { $window.ShowDialog() | Out-Null }
catch {
    $logPath = Join-Path $script:AppDir 'error.log'
    Add-Content -Encoding UTF8 $logPath "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $($_.Exception.Message)`r`n$($_.ScriptStackTrace)"
    try { [Windows.MessageBox]::Show("小组件出错了，错误已记到 $logPath，把这个文件发给可爱看。`n$($_.Exception.Message)") | Out-Null } catch {}
}
