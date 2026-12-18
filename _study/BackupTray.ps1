<#
.SYNOPSIS
    Значок возле часов: показывает состояние резервного копирования.
.DESCRIPTION
    Зелёный - все последние копии успешны; жёлтый - есть частичные ошибки
    или давно не было свежих копий; красный - последняя копия с ошибкой;
    серый - копий ещё не было. Правый клик - меню.
#>
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'backup-config.json'),
    [string]$SelfTest = ''
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$created = $false
$mutex = New-Object System.Threading.Mutex($true, 'Global\DbBackupTrayIcon', [ref]$created)
if (-not $created -and -not $SelfTest) { return }

$Script:Title = 'Бэкаппер БД'
$Script:Shown = @{}

function Get-SafeName([string]$Name) {
    $invalid = [System.IO.Path]::GetInvalidFileNameChars() + [char[]]'\/:*?"<>|'
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Name.ToCharArray()) { if ($invalid -contains $ch) { [void]$sb.Append('_') } else { [void]$sb.Append($ch) } }
    $s = $sb.ToString().Trim().TrimEnd('.')
    if (-not $s) { $s = 'unnamed' }
    return $s
}
function Get-Cfg {
    try { return (Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { return $null }
}
# То же правило, что в BackupManager.ps1 и Backup-Databases.ps1:
# BackupRootPath главнее, иначе старая схема "рабочий стол + BackupRootName".
function ConvertTo-BackupRoot([string]$RootPath) {
    $p = [Environment]::ExpandEnvironmentVariables(([string]$RootPath).Trim().Trim('"'))
    if (-not $p) { return '' }
    if (-not [System.IO.Path]::IsPathRooted($p) -and -not $p.StartsWith('\\')) { $base = $PSScriptRoot; if (-not $base) { $base = (Get-Location).Path }; $p = Join-Path $base $p }
    $p = $p.TrimEnd([char[]]@('\', '/'))
    if ($p -match '^[A-Za-z]:$') { $p += '\' }
    return $p
}
function Get-Root {
    $c = Get-Cfg
    $rp = ''
    if ($c -and $c.PSObject.Properties['BackupRootPath']) { $rp = [string]$c.BackupRootPath }
    $full = ConvertTo-BackupRoot $rp
    if ($full) { return $full }
    $desk = ''; $name = ''
    if ($c) { $desk = [string]$c.DesktopPath; $name = [string]$c.BackupRootName }
    if (-not $desk) { $desk = [Environment]::GetFolderPath('Desktop') }
    if (-not $desk) { $desk = $env:USERPROFILE }
    if (-not $desk) { $desk = $PSScriptRoot }
    if (-not $desk) { $desk = (Get-Location).Path }
    if (-not $name) { $name = 'Бэкапы баз данных' }
    return (Join-Path $desk (Get-SafeName $name))
}
function New-DotIcon([System.Drawing.Color]$Color) {
    $bmp = New-Object System.Drawing.Bitmap 16, 16
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $g.Clear([System.Drawing.Color]::Transparent)
    $g.FillEllipse((New-Object System.Drawing.SolidBrush $Color), 1, 1, 14, 14)
    $g.DrawEllipse((New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(90, 0, 0, 0))), 1, 1, 14, 14)
    $g.FillRectangle([System.Drawing.Brushes]::White, 5, 7, 6, 2)
    $g.Dispose()
    return [System.Drawing.Icon]::FromHandle($bmp.GetHicon())
}
$Script:Icons = @{
    ok   = New-DotIcon ([System.Drawing.Color]::FromArgb(46, 160, 67))
    warn = New-DotIcon ([System.Drawing.Color]::FromArgb(230, 160, 0))
    err  = New-DotIcon ([System.Drawing.Color]::FromArgb(210, 50, 50))
    none = New-DotIcon ([System.Drawing.Color]::FromArgb(140, 140, 140))
}

function Get-Status {
    $root = Get-Root
    $sf = Join-Path (Join-Path $root 'Логи') '_state.json'
    $r = [pscustomobject]@{ Level = 'none'; Text = 'Копий ещё не было'; Lines = @(); Bad = @() }
    if (-not (Test-Path -LiteralPath $sf)) { return $r }
    try { $st = Get-Content -LiteralPath $sf -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $r.Text = 'Не удалось прочитать состояние'; return $r }
    $staleH = 36
    $c = Get-Cfg
    if ($c -and $c.Notify -and $c.Notify.PSObject.Properties['StaleHours'] -and [int]$c.Notify.StaleHours -gt 0) { $staleH = [int]$c.Notify.StaleHours }
    $lvl = 0; $lines = New-Object System.Collections.Generic.List[string]; $bad = New-Object System.Collections.Generic.List[string]
    foreach ($p in $st.PSObject.Properties) {
        $s = $p.Value; $status = [string]$s.LastStatus
        $last = $null
        if ([string]$s.LastSuccess) { try { $last = [datetime]::ParseExact([string]$s.LastSuccess, 'yyyy-MM-dd HH:mm:ss', $null) } catch { } }
        $mark = 'OK'
        if ($status -eq 'FAILED') { $mark = 'ОШИБКА'; $lvl = [Math]::Max($lvl, 2); $bad.Add("$($p.Name): ошибка ($($s.LastRun))") }
        elseif ($status -eq 'PARTIAL') { $mark = 'частично'; $lvl = [Math]::Max($lvl, 1) }
        if (-not $last -or ((Get-Date) - $last).TotalHours -gt $staleH) { if ($mark -eq 'OK') { $mark = 'давно нет копии' }; $lvl = [Math]::Max($lvl, 1) }
        $when = if ($last) { $last.ToString('dd.MM HH:mm') } else { 'никогда' }
        $lines.Add("$($p.Name): $mark, удачная $when")
    }
    if ($lines.Count -eq 0) { return $r }
    $r.Level = @('ok', 'warn', 'err')[$lvl]
    $r.Text = @('Все копии в порядке', 'Есть предупреждения', 'Есть ошибки')[$lvl]
    $r.Lines = @($lines); $r.Bad = @($bad)
    return $r
}

$ni = New-Object System.Windows.Forms.NotifyIcon
$menu = New-Object System.Windows.Forms.ContextMenuStrip
$miStatus = $menu.Items.Add('...'); $miStatus.Enabled = $false
[void]$menu.Items.Add('-')
$miOpen = $menu.Items.Add('Открыть программу')
$miOpen.Font = New-Object System.Drawing.Font($miOpen.Font, [System.Drawing.FontStyle]::Bold)
$miRun = $menu.Items.Add('Запустить резервное копирование')
$miFolder = $menu.Items.Add('Открыть папку с копиями')
$miLog = $menu.Items.Add('Последний отчёт')
[void]$menu.Items.Add('-')
$miExit = $menu.Items.Add('Убрать значок')
$ni.ContextMenuStrip = $menu
$ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

function Update-Tray {
    $s = Get-Status
    $ni.Icon = $Script:Icons[$s.Level]
    $t = "Бэкап: $($s.Text)"
    if ($t.Length -gt 63) { $t = $t.Substring(0, 63) }
    $ni.Text = $t
    $miStatus.Text = $s.Text
    $miStatus.ToolTipText = ($s.Lines -join "`n")
    foreach ($b in $s.Bad) {
        if (-not $Script:Shown.ContainsKey($b)) {
            $Script:Shown[$b] = 1
            if ($Script:Started) { $ni.ShowBalloonTip(10000, 'Ошибка резервного копирования', $b, [System.Windows.Forms.ToolTipIcon]::Error) }
        }
    }
    return $s
}
$openApp = {
    $mgr = Join-Path $PSScriptRoot 'BackupManager.ps1'
    Start-Process -FilePath $ps -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -ConfigPath "{1}"' -f $mgr, $ConfigPath) -WindowStyle Hidden
}
$ni.Add_DoubleClick($openApp)
$miOpen.Add_Click($openApp)
$miRun.Add_Click({
        $bk = Join-Path $PSScriptRoot 'Backup-Databases.ps1'
        Start-Process -FilePath $ps -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -ConfigPath "{1}"' -f $bk, $ConfigPath) -WindowStyle Hidden
        $ni.ShowBalloonTip(5000, $Script:Title, 'Бэкап запущен. Значок обновится, когда он закончится.', [System.Windows.Forms.ToolTipIcon]::Info)
    })
$miFolder.Add_Click({
        $root = Get-Root
        if (Test-Path -LiteralPath $root) { Start-Process explorer.exe -ArgumentList ('"{0}"' -f $root) }
        else { [System.Windows.Forms.MessageBox]::Show("Папки с копиями ещё нет:`n$root", $Script:Title) | Out-Null }
    })
$miLog.Add_Click({
        $ld = Join-Path (Get-Root) 'Логи'
        $f = $null
        if (Test-Path -LiteralPath $ld) { $f = Get-ChildItem -LiteralPath $ld -Filter '*.log' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1 }
        if ($f) { Start-Process notepad.exe -ArgumentList ('"{0}"' -f $f.FullName) }
        else { [System.Windows.Forms.MessageBox]::Show('Отчётов пока нет.', $Script:Title) | Out-Null }
    })
$miExit.Add_Click({ $ni.Visible = $false; [System.Windows.Forms.Application]::Exit() })

$Script:Started = $false
$s0 = Update-Tray
$Script:Started = $true
$ni.Visible = $true

if ($SelfTest) {
    $out = @("[TRAY] level=$($s0.Level) text='$($s0.Text)' tip='$($ni.Text)'", "[TRAY] lines=" + ($s0.Lines -join ' | '), "[TRAY] menu=" + ((@($menu.Items) | ForEach-Object { $_.Text }) -join ';'))
    [System.IO.File]::WriteAllLines($SelfTest, $out, (New-Object System.Text.UTF8Encoding($true)))
    $ni.Visible = $false; $ni.Dispose()
    return
}

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 60000
$timer.Add_Tick({ try { [void](Update-Tray) } catch { } })
$timer.Start()
[System.Windows.Forms.Application]::Run()
$timer.Stop(); $ni.Dispose(); $mutex.ReleaseMutex()
