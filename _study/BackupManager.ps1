#Requires -Version 5.1
<#
.SYNOPSIS
    Бэкаппер БД — программа для резервного копирования баз данных на основе Backup-Databases.ps1.

.DESCRIPTION
    Запуск: двойной щелчок по файлу «Start-Backupper.cmd».
    Все настройки хранятся в backup-config.json рядом со скриптом. Пароли шифруются (Windows DPAPI).

.PARAMETER SelfTest
    Служебный режим автоматической проверки: строит все окна, сохраняет их снимки в указанную папку и выходит.
#>
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'backup-config.json'),
    [string]$SelfTest = ''
)

# Карта файла (основные блоки, сверху вниз):
#   тема и элементы управления -> конфигурация -> каркас окна и журнал
#   выполнения -> список заданий -> обнаружение баз (Discovery) -> сетевой
#   поиск (базы и FTP) -> редактор задания -> разделы настроек (главный
#   экран, FTP, облако, папка, уведомления, расписание, восстановление,
#   журнал) -> трей и Планировщик -> мастер первой настройки.
# Границы разделов помечены «# ==== ... ====\".

$ErrorActionPreference = 'Stop'

# Любая ошибка при запуске показывается в окне и сохраняется в файл - чтобы программа не «пропадала молча»
trap {
    $err = $_
    $log = Join-Path ([System.IO.Path]::GetTempPath()) 'Backupper-error.log'
    $txt = "Программа не смогла запуститься.`r`n`r`nОшибка: $($err.Exception.Message)`r`nСтрока $($err.InvocationInfo.ScriptLineNumber): $("$($err.InvocationInfo.Line)".Trim())"
    try {
        $full = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')`r`n$txt`r`n`r`nPowerShell: $($PSVersionTable.PSVersion), ОС: $([Environment]::OSVersion.VersionString), папка: $PSScriptRoot`r`n`r`n$($err | Out-String)`r`n$($err.ScriptStackTrace)"
        [System.IO.File]::WriteAllText($log, $full, (New-Object System.Text.UTF8Encoding($true)))
    } catch { }
    if (-not $SelfTest) {
        try {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
            [void][System.Windows.Forms.MessageBox]::Show("$txt`r`n`r`nПодробности сохранены в файл:`r`n$log`r`n`r`nПришлите этот файл, чтобы разобраться с проблемой.", 'Бэкаппер БД', 'OK', 'Error')
        } catch { }
    }
    [Console]::Error.WriteLine($txt)
    if ($SelfTest) { [Console]::Error.WriteLine([string]$err.ScriptStackTrace) }
    exit 1
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
# Модуль обнаружения баз данных: только чтение, без изменения серверов.
. (Join-Path $PSScriptRoot 'Discovery.ps1')
[System.Windows.Forms.Application]::EnableVisualStyles()
try { [System.Windows.Forms.Application]::SetUnhandledExceptionMode([System.Windows.Forms.UnhandledExceptionMode]::CatchException) } catch { }

# ---------------------------------------------------------------------------
# Общие настройки
# ---------------------------------------------------------------------------
$Script:AppTitle   = 'Бэкаппер БД'
$Script:ConfigPath = $ConfigPath
$Script:Backend    = Join-Path $PSScriptRoot 'Backup-Databases.ps1'
$Script:Readme     = Join-Path $PSScriptRoot 'README.md'
$Script:TaskName   = 'Резервное копирование баз данных'
$Script:SelfTest   = $SelfTest
$Script:Config     = $null
$Script:SavedJson  = ''
$Script:Populating = $false
$Script:UiReady    = $false   # до показа окна ListView шлёт ложные события ItemChecked
$Script:ToolsInfo  = $null
$Script:SelfTestLog = New-Object System.Collections.Generic.List[string]

$Script:Utf8Bom = New-Object System.Text.UTF8Encoding($true)

$Script:FontMain  = New-Object System.Drawing.Font('Segoe UI', 9.75)
$Script:FontBold  = New-Object System.Drawing.Font('Segoe UI', 9.75, [System.Drawing.FontStyle]::Bold)
$Script:FontBig   = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$Script:FontTitle = New-Object System.Drawing.Font('Segoe UI Semibold', 16)
$Script:FontHint  = New-Object System.Drawing.Font('Segoe UI', 8.75)
$Script:FontMono  = New-Object System.Drawing.Font('Consolas', 9.5)
# Символы интерфейса: шестерёнка U+2699 и крестик U+00D7 берутся из Segoe UI Symbol.
# Это обычные символы Unicode, а не приватная область шрифта иконок, поэтому они
# отображаются и там, где Segoe MDL2 Assets отсутствует или неполон.
$Script:FontSymbol = $null
try {
    $fs = New-Object System.Drawing.Font('Segoe UI Symbol', 13)
    if ($fs.Name -eq 'Segoe UI Symbol') { $Script:FontSymbol = $fs }
} catch { }

function RGB([int]$r, [int]$g, [int]$b) { [System.Drawing.Color]::FromArgb($r, $g, $b) }
$Script:C = @{
    # Тёмная тема: графит + приглушённый оранжевый. Оранжевый - только акценты.
    Accent      = RGB 184 115 62    # #B8733E основной акцент
    AccentHover = RGB 204 134 76    # #CC864C наведение
    AccentDown  = RGB 154 95 50     # #9A5F32 нажатие
    OnAccent    = RGB 23 25 28      # текст на оранжевом
    Page        = RGB 23 25 28      # #17191C основной фон
    Panel       = RGB 34 38 42      # #22262A панели
    Surface     = RGB 42 46 51      # #2A2E33 дополнительные поверхности
    Border      = RGB 59 64 70      # #3B4046 границы
    Text        = RGB 232 229 223   # #E8E5DF основной текст
    Gray        = RGB 167 162 154   # #A7A29A второстепенный текст
    Green       = RGB 143 176 122   # спокойный зелёный
    Amber       = RGB 200 162 96    # приглушённый янтарный
    Red         = RGB 214 122 114   # мягкий красный
    White       = RGB 34 38 42      # фон панелей (историческое имя ключа)
    Navy        = RGB 232 229 223   # заголовки
    Header      = RGB 30 34 38      # шапка и нижняя строка
    GreenBg     = RGB 36 44 34
    RedBg       = RGB 51 35 38
    AmberBg     = RGB 50 42 32
    BlueBg      = RGB 42 46 51
    BtnDown     = RGB 58 63 69
    OffBg       = RGB 38 42 47
    OffFg       = RGB 110 106 100
    OffLine     = RGB 51 56 61
}

# Единая тема всех таблиц (ListView). Заголовки рисуются владельцем, поэтому
# они не зависят от светлой системной темы Windows. Строки оформляются
# чередующимся фоном; галочки, выбор и прокрутка остаются штатными.
$Script:LvTheme = @{
    Row       = (RGB 34 38 42)      # обычная строка #22262A
    RowAlt    = (RGB 38 42 47)      # чередующаяся строка
    Hover     = (RGB 47 52 58)      # ненавязчивое наведение
    Header    = (RGB 42 46 51)      # шапка таблицы #2A2E33
    HeaderText = (RGB 232 229 223)
    Separator = (RGB 51 56 61)
    Text      = (RGB 232 229 223)
    Selected  = (RGB 57 63 70)      # спокойное выделение строки
    SelectedText = (RGB 245 242 236)
}

$Script:TypeInfo = [ordered]@{
    'MySQL'      = @{ Title = 'MySQL / MariaDB';                        Port = 3306 }
    'PostgreSQL' = @{ Title = 'PostgreSQL';                             Port = 5432 }
    'MSSQL'      = @{ Title = 'Microsoft SQL Server';                   Port = 0 }
    'File'       = @{ Title = 'Файловая база (1С, SQLite, Access и др.)'; Port = 0 }
    'OneC'       = @{ Title = '1С: выгрузка в .dt (через конфигуратор)'; Port = 0 }
}

$Script:TypeHelp = @{
    'MySQL' = @"
На компьютере с MySQL/MariaDB:
1. В файле my.ini (my.cnf) укажите bind-address = 0.0.0.0 и перезапустите службу.
2. Откройте в брандмауэре порт 3306.
3. Создайте пользователя для бэкапа (в консоли MySQL):
   CREATE USER 'backup'@'%' IDENTIFIED BY 'пароль';
   GRANT SELECT, SHOW VIEW, TRIGGER, LOCK TABLES, EVENT, PROCESS ON *.* TO 'backup'@'%';
   Чтобы программа могла отключать пользователей перед копией (галка в настройках задания), добавьте:
   GRANT CONNECTION_ADMIN ON *.* TO 'backup'@'%'; (MySQL 8+) или GRANT SUPER ON *.* (MySQL 5.x, MariaDB).
На этом компьютере нужны mysql.exe и mysqldump.exe (раздел «Папка и хранение копий» покажет, найдены ли они).
"@
    'PostgreSQL' = @"
На компьютере с PostgreSQL:
1. В postgresql.conf: listen_addresses = '*'.
2. В pg_hba.conf добавьте строку:  host all backup 192.168.1.0/24 scram-sha-256
3. Перезапустите службу и откройте в брандмауэре порт 5432.
4. Пользователю нужны права на чтение всех таблиц (в PostgreSQL 14+ роль pg_read_all_data).
   Чтобы программа могла отключать пользователей перед копией (галка в настройках задания),
   нужны права суперпользователя или выданная роль pg_signal_backend.
На этом компьютере нужен клиент PostgreSQL той же или более новой версии, что и сервер.
"@
    'MSSQL' = @"
На компьютере с SQL Server:
1. Создайте папку для бэкапов (например D:\SQLBackup) и дайте учётной записи службы SQL Server право записи.
2. Откройте к этой папке общий доступ (\\SRV-SQL\SQLBackup) для пользователя, под которым работает эта программа.
3. Для подключения по сети включите TCP/IP в SQL Server Configuration Manager и службу SQL Server Browser.
4. Пользователю SQL нужна роль db_backupoperator в каждой базе (или sysadmin).
   Чтобы программа могла отключать пользователей перед копией (галка в настройках задания),
   в этих базах нужна роль db_owner (право изменять базу).
На этом компьютере нужен sqlcmd (Microsoft Command Line Utilities for SQL Server).
"@
    'File' = @"
На компьютере с файловой базой:
1. Откройте общий доступ к папке с базой (свойства папки -> Доступ).
2. Убедитесь, что этот компьютер видит папку: откройте \\ИМЯ-КОМПЬЮТЕРА\Папка в Проводнике.
Для 1С: в момент копирования в базе не должно быть пользователей. Если файл изменится во время
копирования, программа заметит это по контрольной сумме и сообщит об ошибке.
"@
    'OneC' = @"
Выгрузка .dt - штатный способ 1С сохранить базу целиком. Подходит и для файловых, и для серверных баз.
1. На этом компьютере должна быть установлена платформа 1С:Предприятие той же версии, что и база
   (нужен 1cv8.exe с конфигуратором; программа найдёт его сама в Program Files\1cv8).
2. Укажите пользователя 1С с правами администратора (если в базе есть пользователи).
3. Для выгрузки нужен монопольный доступ: в момент бэкапа в базе никто не должен работать.
   Если сеансы установлены с блокировкой, укажите код разрешения (/UC).
   Для серверной базы проще включить галку «Перед копией отключить пользователей от базы» (нужен RAS).
4. Для файловой базы этот компьютер должен видеть её папку по сети (\\ИМЯ-ПК\Папка).
"@
}

$Script:ToolDefs = [ordered]@{
    'mysqldump'  = @{ For = 'MySQL';      Text = 'mysqldump - копирование MySQL / MariaDB';     Url = 'https://dev.mysql.com/downloads/mysql/' }
    'mysql'      = @{ For = 'MySQL';      Text = 'mysql - проверка подключения к MySQL';         Url = 'https://dev.mysql.com/downloads/mysql/' }
    'pg_dump'    = @{ For = 'PostgreSQL'; Text = 'pg_dump - копирование PostgreSQL';             Url = 'https://www.enterprisedb.com/downloads/postgres-postgresql-downloads' }
    'psql'       = @{ For = 'PostgreSQL'; Text = 'psql - проверка подключения к PostgreSQL';     Url = 'https://www.enterprisedb.com/downloads/postgres-postgresql-downloads' }
    'pg_restore' = @{ For = 'PostgreSQL'; Text = 'pg_restore - проверка дампов PostgreSQL';      Url = 'https://www.enterprisedb.com/downloads/postgres-postgresql-downloads' }
    'sqlcmd'     = @{ For = 'MSSQL';      Text = 'sqlcmd - копирование Microsoft SQL Server';    Url = 'https://learn.microsoft.com/sql/tools/sqlcmd/sqlcmd-utility' }
    '1cv8'       = @{ For = 'OneC';       Text = '1cv8 - платформа 1С для выгрузки .dt (только для заданий 1С)'; Url = 'https://releases.1c.ru/' }
    'rar'        = @{ For = '';           Text = 'WinRAR - сжатие и шифрование архива паролем (рекомендуется)'; Url = 'https://www.win-rar.com/'; Missing = 'не найдена - будет использован 7-Zip или встроенный ZIP' }
    '7z'         = @{ For = '';           Text = '7-Zip - сжатие и пароль на архив (необязательно)'; Url = 'https://www.7-zip.org/'; Missing = 'не найдена - будет использован встроенный ZIP' }
    'WinSCP'     = @{ For = '';           Text = 'WinSCP - выгрузка по SFTP (только для SFTP)'; Url = 'https://winscp.net/'; Missing = 'не найдена (нужна только для выгрузки по SFTP)' }
    'rclone'     = @{ For = '';           Text = 'rclone - Google Drive, OneDrive, Dropbox и др.'; Url = 'https://rclone.org/downloads/'; Missing = 'не найдена (нужна только для Google Drive и других облаков через rclone)' }
}

# ---------------------------------------------------------------------------
# Сообщения
# ---------------------------------------------------------------------------
function Show-Msg {
    param([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK', $Owner = $null)
    if ($Script:SelfTest) {
        $Script:SelfTestLog.Add("[MSG/$Icon] $Text")
        Write-Host "[MSG/$Icon] $Text"
        if ($Buttons -eq 'OK') { return 'OK' } else { return 'No' }
    }
    # Своё тёмное окно вместо системного MessageBox: системный всегда светлый
    # и выбивается из общей темы. Если по какой-то причине своё окно построить
    # не удалось, остаётся системное - сообщение никогда не теряется.
    try { return (Show-DarkMessage -Text $Text -Icon $Icon -Buttons $Buttons -Owner $Owner) }
    catch {
        try {
            if ($Owner) { return [System.Windows.Forms.MessageBox]::Show($Owner, $Text, $Script:AppTitle, $Buttons, $Icon).ToString() }
            return [System.Windows.Forms.MessageBox]::Show($Text, $Script:AppTitle, $Buttons, $Icon).ToString()
        } catch { return 'No' }
    }
}

[System.Windows.Forms.Application]::add_ThreadException({
        param($s, $e)
        Show-Msg ("Произошла непредвиденная ошибка:`n`n" + $e.Exception.Message + "`n`nПрограмма продолжит работу.") 'Error'
    })

# ---------------------------------------------------------------------------
# Вспомогательные функции (имена и пути - так же, как в Backup-Databases.ps1)
# ---------------------------------------------------------------------------
function Get-SafeName([string]$Name) {
    $invalid = [System.IO.Path]::GetInvalidFileNameChars() + [char[]]'\/:*?"<>|'
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Name.ToCharArray()) { if ($invalid -contains $ch) { [void]$sb.Append('_') } else { [void]$sb.Append($ch) } }
    $s = $sb.ToString().Trim().TrimEnd('.')
    if (-not $s) { $s = 'unnamed' }
    return $s
}

# Единое правило определения основной папки резервных копий (так же в Backup-Databases.ps1 и BackupTray.ps1).
# Новый параметр BackupRootPath имеет приоритет; если его нет - старая схема DesktopPath + BackupRootName.
function Resolve-BackupRootPath([string]$RootPath, [string]$DesktopPath, [string]$RootName) {
    $p = ''
    if ($RootPath) { $p = [Environment]::ExpandEnvironmentVariables(([string]$RootPath).Trim().Trim('"')) }
    if ($p) {
        if (-not [System.IO.Path]::IsPathRooted($p) -and -not $p.StartsWith('\\')) { $base = $PSScriptRoot; if (-not $base) { $base = (Get-Location).Path }; $p = Join-Path $base $p }
        $p = $p.TrimEnd([char[]]@('\', '/'))
        if ($p -match '^[A-Za-z]:$') { $p += '\' }
        if ($p) { return $p }
    }
    $desk = $DesktopPath
    if (-not $desk) { $desk = [Environment]::GetFolderPath('Desktop') }
    if (-not $desk) { $desk = $env:USERPROFILE }
    if (-not $desk) { $desk = (Get-Location).Path }
    $name = $RootName
    if (-not $name) { $name = 'Бэкапы баз данных' }
    return (Join-Path $desk (Get-SafeName $name))
}

function Get-BackupRoot {
    if (-not $Script:Config) { return (Resolve-BackupRootPath '' '' '') }
    return (Resolve-BackupRootPath ([string]$Script:Config.BackupRootPath) ([string]$Script:Config.DesktopPath) ([string]$Script:Config.BackupRootName))
}
function Get-LogDir { Join-Path (Get-BackupRoot) 'Логи' }

# Проверка папки: существует ли, можно ли создать и записать файл. Возвращает @{ Ok; Error }.
function Test-BackupFolder([string]$Path, [switch]$Create) {
    if (-not $Path) { return @{ Ok = $false; Error = 'Путь к папке не задан.' } }
    try {
        if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
            if (-not $Create) { return @{ Ok = $false; Error = 'Папка не существует или недоступна.' } }
            $null = New-Item -ItemType Directory -Path $Path -Force -ErrorAction Stop
        }
        $probe = Join-Path $Path ('.dbbk_write_{0}.tmp' -f [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText($probe, 'test')
        Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
        return @{ Ok = $true; Error = '' }
    } catch {
        return @{ Ok = $false; Error = $_.Exception.Message }
    }
}

function ConvertTo-ArgString([string]$a) {
    if ($a -eq '') { return '""' }
    if ($a -notmatch '[\s"]') { return $a }
    $escaped = [regex]::Replace($a, '(\\*)"', { param($m) ($m.Groups[1].Value * 2) + '\"' })
    $escaped = [regex]::Replace($escaped, '(\\+)$', { param($m) $m.Groups[1].Value * 2 })
    return '"' + $escaped + '"'
}

function Protect-Secret([string]$Plain) {
    if (-not $Plain) { return '' }
    $sec = ConvertTo-SecureString -String $Plain -AsPlainText -Force
    return 'dpapi:' + (ConvertFrom-SecureString -SecureString $sec)
}

function Test-LocalHostName([string]$h) { return (@('localhost', '127.0.0.1', '::1', '.', "$env:COMPUTERNAME") -contains $h) }

function Split-List([string]$Text) {
    return @($Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

function Get-NormalType([string]$t) {
    switch -Regex ("$t".Trim()) {
        '^(mysql|mariadb)$'                     { return 'MySQL' }
        '^(postgresql|postgres|pgsql|pg)$'      { return 'PostgreSQL' }
        '^(mssql|sqlserver|sql server|ms sql)$' { return 'MSSQL' }
        '^(onec|1c-dt|1с-dt|1cdt|1c_dt|dt|1c dt)$' { return 'OneC' }
        '^(file|files|1c|1с|sqlite|folder)$'    { return 'File' }
        # Неизвестный тип НЕЛЬЗЯ молча считать MySQL: задание может быть повреждено
        # или сделано в другой версии программы. Возвращаем пусто - вызывающий код
        # покажет понятное сообщение и отключит задание.
        default                                 { return '' }
    }
}

# ---------------------------------------------------------------------------
# Конфигурация
# ---------------------------------------------------------------------------
function ConvertTo-Plain($o) {
    if ($null -eq $o) { return $null }
    if ($o -is [System.Management.Automation.PSCustomObject]) {
        $h = [ordered]@{}
        foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = ConvertTo-Plain $p.Value }
        return $h
    }
    if ($o -is [array]) {
        $list = @(foreach ($x in $o) { ConvertTo-Plain $x })
        return , $list
    }
    return $o
}

function New-DefaultConfig {
    return [ordered]@{
        BackupRootPath   = ''
        BackupRootName   = 'Бэкапы баз данных'
        DesktopPath      = ''
        RetentionDays    = 14
        MinKeepCount     = 3
        LogRetentionDays = 60
        MinFreeSpaceGB   = 5
        Compress         = $true
        ArchiveFormat    = 'auto'
        KeepUncompressed = $false
        ArchivePassword  = ''
        Tools            = [ordered]@{}
        Ftp              = [ordered]@{
            Enabled = $false; Host = ''; Port = 21; User = ''; Password = ''; RemoteDir = '/backups'
            UseSsl = $false; IgnoreCertErrors = $false; Passive = $true; Retries = 3; RetryDelaySec = 15
            TimeoutSec = 300; RetentionDays = 30; UploadLogs = $true; Transliterate = $true; MaxSpeedKBps = 0
        }
        Retention        = [ordered]@{ Mode = 'days'; Daily = 7; Weekly = 4; Monthly = 12; Yearly = 0 }
        CopyTo           = [ordered]@{ Enabled = $false; Path = ''; User = ''; Password = '' }
        Cloud            = [ordered]@{
            Enabled = $false; Kind = 'yandex'; Url = ''; User = ''; Password = ''; Bucket = ''; Region = ''; AccessKey = ''; SecretKey = ''
            Host = ''; Port = 22; KeyFile = ''; HostKey = ''; Remote = ''; RemoteDir = 'backups'; RetentionDays = 30; MaxSpeedKBps = 0; UploadLogs = $true
        }
        AutoDiscover     = $true
        DiscoveryFolders = @()
        JobRetries       = 1
        JobRetryDelayMin = 5
        VerifyWeekly     = $false
        WeeklySummary    = $false
        Tray             = $false
        Notify           = [ordered]@{
            When = 'always'; StaleCheck = $true; StaleHours = 36
            Telegram = [ordered]@{ Enabled = $false; BotToken = ''; ChatId = '' }
            Email    = [ordered]@{ Enabled = $false; SmtpServer = ''; Port = 587; UseSsl = $true; User = ''; Password = ''; From = ''; To = @() }
        }
        Schedule         = [ordered]@{
            Time = '02:00'; Daily = $true; LoggedOff = $false
            Days = @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday')
        }
        Jobs             = (New-Object System.Collections.ArrayList)
    }
}

function Import-Config {
    $cfg = New-DefaultConfig
    $Script:UnknownTypes = @()
    $Script:DemoConfig = $false
    if (Test-Path -LiteralPath $Script:ConfigPath) {
        $loaded = $null
        try {
            $raw = Get-Content -LiteralPath $Script:ConfigPath -Raw -Encoding UTF8
            if (-not $raw -or -not $raw.Trim()) { throw 'Файл настроек пуст.' }
            $loaded = ConvertTo-Plain ($raw | ConvertFrom-Json)
        } catch {
            Show-Msg "Не удалось прочитать файл настроек:`n$($Script:ConfigPath)`n`n$($_.Exception.Message)`n`nБудут использованы настройки по умолчанию. Старый файл будет сохранён как .broken при первом сохранении." 'Warning'
            $Script:BrokenConfig = $true
            $loaded = $null
        }
        # Демонстрационный пример нельзя использовать как рабочую конфигурацию:
        # в нём тестовые серверы и условные пароли, бэкап по ним запускать нельзя.
        if ($loaded -and (@($loaded.Keys) -contains 'ExampleConfig') -and (Get-BoolOr $loaded['ExampleConfig'] $false)) {
            Show-Msg "Файл $($Script:ConfigPath) — это демонстрационный пример (backup-config.example.json).`n`nВ нём тестовые серверы и условные пароли, поэтому программа НЕ будет по нему работать.`n`nБудут использованы настройки по умолчанию. Заполните настройки заново: добавьте задание и выберите папку для копий." 'Warning'
            $Script:DemoConfig = $true
            $loaded = $null
        }
        if ($loaded) {
            foreach ($k in @($loaded.Keys)) {
                if ($k -eq 'Jobs') { continue }
                if (@('Ftp', 'Schedule', 'Tools', 'Retention', 'CopyTo', 'Notify', 'Cloud') -contains $k -and $loaded[$k] -is [System.Collections.IDictionary]) {
                    foreach ($k2 in @($loaded[$k].Keys)) {
                        if ($k -eq 'Notify' -and ($k2 -eq 'Telegram' -or $k2 -eq 'Email') -and $loaded[$k][$k2] -is [System.Collections.IDictionary]) {
                            foreach ($k3 in @($loaded[$k][$k2].Keys)) { $cfg[$k][$k2][$k3] = $loaded[$k][$k2][$k3] }
                        } else { $cfg[$k][$k2] = $loaded[$k][$k2] }
                    }
                } else { $cfg[$k] = $loaded[$k] }
            }
            foreach ($j in @($loaded['Jobs'])) {
                if ($j -is [System.Collections.IDictionary]) {
                    if (-not $j.Contains('Enabled')) { $j['Enabled'] = $true }
                    $tn = [string]$j['Type']
                    $nt = Get-NormalType $tn
                    if ($nt) { $j['Type'] = $nt }
                    else {
                        # Неизвестный тип: не превращаем в MySQL, а отключаем задание и сообщаем об этом
                        $j['Enabled'] = $false
                        $Script:UnknownTypes += [pscustomobject]@{ Name = [string]$j['Name']; Type = $tn }
                    }
                    [void]$cfg.Jobs.Add($j)
                }
            }
        }
    }
    # Совместимость: если нового параметра нет, действует старая схема (рабочий стол + имя папки).
    # Результат всегда сохраняется в BackupRootPath - чтобы все части программы работали с одним путём.
    $cfg['BackupRootPath'] = (Resolve-BackupRootPath ([string]$cfg['BackupRootPath']) ([string]$cfg['DesktopPath']) ([string]$cfg['BackupRootName']))
    $Script:Config = $cfg
    if (@($Script:UnknownTypes).Count -gt 0) {
        $lst = (@($Script:UnknownTypes) | ForEach-Object { "  - «$($_.Name)» — тип «$($_.Type)»" }) -join "`n"
        Show-Msg "В настройках есть задания с неизвестным типом:`n`n$lst`n`nТакие задания отключены, чтобы программа не выполнила их по ошибке. Допустимые типы: MySQL, PostgreSQL, MSSQL, File, OneC.`nОткройте задание в списке и выберите правильный тип." 'Warning'
    }
}

function Get-ConfigJson { return (ConvertTo-Json -InputObject $Script:Config -Depth 10) }

# Подпись настроек, от которых зависят дополнительные задачи Планировщика и значок в трее.
# Нужна, чтобы не трогать Планировщик при каждом сохранении (это медленно).
function Get-ExtraTaskSignature {
    $n = $Script:Config.Notify
    return ('{0}|{1}|{2}|{3}|{4}|{5}|{6}' -f (Get-BoolOr $n.Telegram.Enabled $false), (Get-BoolOr $n.Email.Enabled $false), (Get-BoolOr $n.StaleCheck $true), (Get-BoolOr $Script:Config.VerifyWeekly $false), (Get-BoolOr $Script:Config.WeeklySummary $false), (Get-BoolOr $Script:Config.Tray $false), @($Script:Config.Jobs).Count)
}

# Атомарное сохранение: сначала пишем .tmp, проверяем чтением, делаем .bak и подменяем файл.
# Так при сбое питания или ошибке записи рабочий конфиг не останется «полузаписанным».
function Save-Config {
    param([switch]$Quiet)
    $Script:LastSaveError = ''
    $tmp = $Script:ConfigPath + '.tmp'
    try {
        Read-AllTabs
        $json = Get-ConfigJson
        [System.IO.File]::WriteAllText($tmp, $json, $Script:Utf8Bom)
        $null = [System.IO.File]::ReadAllText($tmp, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        if (Test-Path -LiteralPath $Script:ConfigPath) {
            $suffix = '.bak'
            if ($Script:BrokenConfig) { $suffix = '.broken'; $Script:BrokenConfig = $false }
            Copy-Item -LiteralPath $Script:ConfigPath -Destination ($Script:ConfigPath + $suffix) -Force
            try { [System.IO.File]::Replace($tmp, $Script:ConfigPath, $null) }
            catch { Move-Item -LiteralPath $tmp -Destination $Script:ConfigPath -Force }
        } else {
            Move-Item -LiteralPath $tmp -Destination $Script:ConfigPath -Force
        }
        $Script:SavedJson = $json
        $sig = Get-ExtraTaskSignature
        if ($sig -ne $Script:ExtraTaskSig) {
            $Script:ExtraTaskSig = $sig
            try { Sync-WatchdogTask } catch { }
        }
        if (-not $Quiet) { Set-Status 'Настройки сохранены' $Script:C.Green }
        try { Update-Header } catch { }
        return $true
    } catch {
        try { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } } catch { }
        $Script:LastSaveError = $_.Exception.Message
        if (-not $Quiet) { Show-Msg "Не удалось сохранить настройки:`n$($Script:ConfigPath)`n`n$($_.Exception.Message)`n`nПроверьте, что папка с программой доступна для записи и файл не открыт другой программой." 'Error' }
        return $false
    }
}

function Test-Dirty {
    try { Read-AllTabs } catch { }
    return ((Get-ConfigJson) -ne $Script:SavedJson)
}

# ---------------------------------------------------------------------------
# Построение интерфейса: помощники
# ---------------------------------------------------------------------------
function New-Ctl {
    param([string]$Type, [hashtable]$P = @{})
    $c = New-Object ("System.Windows.Forms.$Type")
    if ($Type -eq 'Form') {
        # Масштабирование под DPI Windows (100/125/150/200%): размеры элементов
        # пересчитываются от 96 DPI, поэтому ничего не обрезается и не наезжает.
        $c.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Dpi
        $c.AutoScaleDimensions = (New-Object System.Drawing.SizeF(96, 96))
        # Тёмный фон по умолчанию для ЛЮБОЙ формы, включая окна, создаваемые
        # позже (редактор задания, запуск, сканирование). Явные значения из $P
        # применяются ниже и побеждают.
        $c.BackColor = $Script:C.Page
        $c.ForeColor = $Script:C.Text
    }
    # Тёмная тема по умолчанию: задаём цвета до применения $P, чтобы явные значения побеждали.
    switch ($Type) {
        'Label' { $c.ForeColor = $Script:C.Text }
        'CheckBox' { $c.ForeColor = $Script:C.Text; $c.BackColor = [System.Drawing.Color]::Transparent }
        'RadioButton' { $c.ForeColor = $Script:C.Text; $c.BackColor = [System.Drawing.Color]::Transparent }
        'LinkLabel' { $c.ForeColor = $Script:C.Text; $c.BackColor = [System.Drawing.Color]::Transparent; $c.LinkColor = $Script:C.Accent; $c.ActiveLinkColor = $Script:C.AccentHover }
        'GroupBox' { $c.ForeColor = $Script:C.Text }
        'TextBox' { $c.BackColor = $Script:C.Surface; $c.ForeColor = $Script:C.Text; $c.BorderStyle = 'FixedSingle' }
        'RichTextBox' { $c.BackColor = $Script:C.Surface; $c.ForeColor = $Script:C.Text; $c.BorderStyle = 'FixedSingle' }
        'NumericUpDown' { $c.BackColor = $Script:C.Surface; $c.ForeColor = $Script:C.Text; $c.BorderStyle = 'FixedSingle' }
        'ComboBox' { $c.BackColor = $Script:C.Surface; $c.ForeColor = $Script:C.Text; $c.FlatStyle = 'Flat' }
        'ListBox' { $c.BackColor = $Script:C.Surface; $c.ForeColor = $Script:C.Text; $c.BorderStyle = 'FixedSingle' }
        'CheckedListBox' { $c.BackColor = $Script:C.Surface; $c.ForeColor = $Script:C.Text; $c.BorderStyle = 'FixedSingle' }
        'DateTimePicker' { $c.BackColor = $Script:C.Surface; $c.ForeColor = $Script:C.Text }
        'ProgressBar' { $c.BackColor = $Script:C.Panel; $c.ForeColor = $Script:C.Accent }
        'ListView' { $c.BackColor = $Script:C.Panel; $c.ForeColor = $Script:C.Text }
        'TreeView' { $c.BackColor = $Script:C.Panel; $c.ForeColor = $Script:C.Text }
        'TabControl' { $c.BackColor = $Script:C.Page }
    }
    foreach ($k in $P.Keys) { $c.$k = $P[$k] }
    if ($Type -eq 'Form') {
        # При показе формы тема применяется ко всему дереву контролов. Это
        # важно для вкладок и окон, которые создаются не при старте, а позже.
        $c.Add_Shown({ param($s, $e) Apply-DarkTheme $s })
    }
    return $c
}
function Sz([int]$w, [int]$h) { New-Object System.Drawing.Size($w, $h) }
function Pt([int]$x, [int]$y) { New-Object System.Drawing.Point($x, $y) }
function Pad([int]$l, [int]$t, [int]$r, [int]$b) { New-Object System.Windows.Forms.Padding($l, $t, $r, $b) }

# ---------------------------------------------------------------------------
# Единое оформление таблиц. Одна функция применяется ко всем ListView окна:
# тёмная шапка с контрастным текстом, без сетки и белых рамок, чередующиеся
# строки и мягкое наведение. Штатные галочки, выбор, прокрутка и двойной
# щелчок сохраняются: строки рисует сама Windows, мы задаём только их фон.
# ---------------------------------------------------------------------------
function Test-ListViewVScroll($lv) {
    # Истинно, если строкам не хватает высоты и ListView показывает
    # вертикальный скроллбар. Скроллбар занимает место внутри ClientSize,
    # поэтому доступная ширина колонок должна уменьшаться на его ширину —
    # иначе последняя колонка уходит под скроллбар и текст обрезается.
    try {
        if ($null -eq $lv -or -not $lv.Scrollable -or $lv.Items.Count -lt 1) { return $false }
        $rowH = $lv.Items[0].Bounds.Height
        if ($rowH -lt 1) { return $false }
        return (($rowH * [int64]$lv.Items.Count) -gt [int64]$lv.ClientSize.Height)
    } catch { return $false }
}

function Set-TextFormat($fmt) {
    $fmt.Alignment = [System.Drawing.StringAlignment]::Near
    $fmt.LineAlignment = [System.Drawing.StringAlignment]::Center
    $fmt.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
    $fmt.FormatFlags = [System.Drawing.StringFormatFlags]::NoWrap
}

function Fit-ListViewLastColumn($lv) {
    if ($null -eq $lv) { return }
    try {
        $n = $lv.Columns.Count
        if ($n -lt 1) { return }
        $sum = 0
        for ($i = 0; $i -lt ($n - 1); $i++) { $sum += $lv.Columns[$i].Width }
        $min = 100
        if ($n -eq 1) { $min = 140 }
        $w = $lv.ClientSize.Width - $sum - 4
        if (Test-ListViewVScroll $lv) { $w -= [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth }
        if ($w -lt $min) { $w = $min }
        if ($lv.Columns[$n - 1].Width -ne $w) { $lv.Columns[$n - 1].Width = $w }
    } catch { }
}

function Set-ListViewRowBack($it, $Color) {
    if ($null -eq $it) { return }
    try { $it.BackColor = $Color } catch { }
    # Штатная отрисовка подэлементов берёт цвета из SubItem.BackColor и
    # SubItem.ForeColor. Задаём их явно, чтобы чередование, наведение и цвет
    # статуса были одинаковыми во всех столбцах, включая первый столбец
    # с галочкой, и текст не оказался системным чёрным на тёмном фоне.
    try {
        $fg = $it.ForeColor
        $setFg = ($fg.A -gt 0)
        foreach ($si in $it.SubItems) {
            $si.BackColor = $Color
            if ($setFg) { $si.ForeColor = $fg }
        }
    } catch { }
}

function Set-ListViewBanding($lv) {
    if ($null -eq $lv) { return }
    try {
        $row = $Script:LvTheme.Row
        $rowAlt = $Script:LvTheme.RowAlt
        $count = $lv.Items.Count
        for ($i = 0; $i -lt $count; $i++) {
            $it = $lv.Items[$i]
            if ($null -eq $it) { continue }
            if (($i % 2) -eq 1) { Set-ListViewRowBack $it $rowAlt }
            else { Set-ListViewRowBack $it $row }
        }
        # Раскраска вызывается сразу после заполнения списка: заодно
        # пересчитываем ширину последней колонки, потому что после появления
        # строк может понадобиться вертикальный скроллбар.
        Fit-ListViewLastColumn $lv
    } catch { }
}

function Initialize-ListViewTheme($lv) {
    if ($null -eq $lv -or $lv.OwnerDraw) { return }
    $list = $lv
    $row = $Script:LvTheme.Row
    $rowAlt = $Script:LvTheme.RowAlt
    $hover = $Script:LvTheme.Hover
    $headerBg = $Script:LvTheme.Header
    $headerFg = $Script:LvTheme.HeaderText
    $separator = $Script:LvTheme.Separator
    $textColor = $Script:LvTheme.Text
    $headerFont = $Script:FontBold
    $headerBrush = New-Object System.Drawing.SolidBrush($headerBg)
    $headerTextBrush = New-Object System.Drawing.SolidBrush($headerFg)
    $separatorPen = New-Object System.Drawing.Pen($separator, 1)
    $state = @{ Hover = -1 }

    $list.OwnerDraw = $true
    $list.GridLines = $false
    $list.BorderStyle = 'None'
    $list.BackColor = $row
    $list.ForeColor = $textColor
    try {
        $list.GetType().GetProperty('DoubleBuffered', [Reflection.BindingFlags]'Instance,NonPublic').SetValue($list, $true, $null)
    } catch { }

    $list.Add_DrawColumnHeader({
            param($s, $e)
            $g = $e.Graphics
            $r = $e.Bounds
            $e.DrawDefault = $false
            if ($r.Width -le 0 -or $r.Height -le 0) { return }
            $g.FillRectangle($headerBrush, $r)
            $g.DrawLine($separatorPen, $r.Left, $r.Bottom - 1, $r.Right, $r.Bottom - 1)
            $tr = New-Object System.Drawing.Rectangle(($r.Left + 10), $r.Top, [Math]::Max(1, ($r.Width - 20)), $r.Height)
            $fmt = New-Object System.Drawing.StringFormat
            try {
                Set-TextFormat $fmt
                $g.DrawString([string]$e.Header.Text, $headerFont, $headerTextBrush, $tr, $fmt)
            } finally { $fmt.Dispose() }
        }.GetNewClosure())

    # ВАЖНО: в режиме Details нельзя ставить e.DrawDefault = $true в DrawItem:
    # Windows тогда рисует только сам элемент и НЕ вызывает DrawSubItem, а все
    # данные (название, тип, путь, статус) лежат именно в подэлементах. Первый
    # столбец с галочкой пустой, поэтому строки выглядели пустыми.
    # Обработчик DrawItem здесь вообще не нужен. У стандартного ListView есть
    # известная ошибка: при наведении DrawItem иногда вызывается без
    # DrawSubItem. Любая заливка фона в DrawItem в этот момент затёрла бы
    # текст. Поэтому фон задаётся через BackColor строки и подэлементов, а
    # содержимое рисует штатная Windows-отрисовка DrawSubItem. Так сохраняются
    # галочки, выделение, клавиатура и текст при любом состоянии строки.
    $list.Add_DrawSubItem({ param($s, $e) $e.DrawDefault = $true }.GetNewClosure())

    $list.Add_MouseMove({
            param($s, $e)
            $hit = $list.HitTest($e.X, $e.Y)
            $idx = -1
            if ($hit.Item) { $idx = $hit.Item.Index }
            if ($idx -eq $state.Hover) { return }
            if ($state.Hover -ge 0 -and $state.Hover -lt $list.Items.Count) {
                $old = $list.Items[$state.Hover]
                if (($state.Hover % 2) -eq 1) { Set-ListViewRowBack $old $rowAlt } else { Set-ListViewRowBack $old $row }
                $list.Invalidate($old.Bounds)
            }
            $state.Hover = $idx
            if ($idx -ge 0 -and $idx -lt $list.Items.Count) {
                $cur = $list.Items[$idx]
                Set-ListViewRowBack $cur $hover
                $list.Invalidate($cur.Bounds)
            }
        }.GetNewClosure())

    $list.Add_MouseLeave({
            if ($state.Hover -ge 0 -and $state.Hover -lt $list.Items.Count) {
                $old = $list.Items[$state.Hover]
                if (($state.Hover % 2) -eq 1) { Set-ListViewRowBack $old $rowAlt } else { Set-ListViewRowBack $old $row }
                $list.Invalidate($old.Bounds)
            }
            $state.Hover = -1
        }.GetNewClosure())

    $list.Add_Resize({ Fit-ListViewLastColumn $list }.GetNewClosure())
    Fit-ListViewLastColumn $list
}

function Initialize-AllListViews($root) {
    if ($null -eq $root) { return }
    foreach ($c in @($root.Controls)) {
        if ($c -is [System.Windows.Forms.ListView]) { Initialize-ListViewTheme $c }
        if ($c.Controls -and $c.Controls.Count -gt 0) { Initialize-AllListViews $c }
    }
}

# ---------------------------------------------------------------------------
# Единая тёмная тема для ВСЕХ окон, вкладок и элементов управления.
# Функция рекурсивно обходит дерево контролов и применяется к каждой форме
# при её показе, поэтому динамически создаваемые формы и окна тоже получают
# тему, а не остаются со светлым системным оформлением.
# ---------------------------------------------------------------------------
function Test-ThemeDefaultBackColor($c) {
    if ($null -eq $c) { return $false }
    try {
        $a = $c.BackColor.ToArgb()
        $sys = @(
            [System.Drawing.SystemColors]::Control,
            [System.Drawing.SystemColors]::Window,
            [System.Drawing.SystemColors]::ButtonFace,
            [System.Drawing.SystemColors]::ControlLight,
            [System.Drawing.SystemColors]::White
        )
        foreach ($s in $sys) { if ($a -eq $s.ToArgb()) { return $true } }
        if ($a -eq [System.Drawing.Color]::White.ToArgb()) { return $true }
    } catch { }
    return $false
}

function Get-ThemeParentBack($c) {
    try {
        $p = $c.Parent
        while ($null -ne $p) {
            if ($p.BackColor.A -gt 0 -and -not (Test-ThemeDefaultBackColor $p)) { return $p.BackColor }
            $p = $p.Parent
        }
    } catch { }
    return $Script:C.Page
}

function Set-ProgressBarDark($pb) {
    if ($null -eq $pb) { return }
    try { $pb.BackColor = $Script:C.Panel; $pb.ForeColor = $Script:C.Accent } catch { }
    # Штатный ProgressBar Windows рисует зелёным и не слушает ForeColor.
    # PBM_SETBARCOLOR / PBM_SETBKCOLOR дают аккуратный приглушённый акцент.
    try {
        if (-not ('DbBackup.NativeMethods' -as [type])) {
            Add-Type -Namespace DbBackup -Name NativeMethods -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern System.IntPtr SendMessage(System.IntPtr hWnd, int msg, System.IntPtr wParam, System.IntPtr lParam);
'@ -ErrorAction Stop
        }
        if ($pb.IsHandleCreated) {
            $bg = [System.Drawing.ColorTranslator]::ToWin32($Script:C.Panel)
            $fg = [System.Drawing.ColorTranslator]::ToWin32($Script:C.Accent)
            [void][DbBackup.NativeMethods]::SendMessage($pb.Handle, 0x2001, [IntPtr]::Zero, [IntPtr]$bg)
            [void][DbBackup.NativeMethods]::SendMessage($pb.Handle, 0x0409, [IntPtr]::Zero, [IntPtr]$fg)
        }
    } catch { }
}

function Format-ThemeToolStrip($ts) {
    if ($null -eq $ts) { return }
    try {
        $ts.BackColor = $Script:C.Header
        $ts.ForeColor = $Script:C.Text
        foreach ($it in @($ts.Items)) {
            if ($null -eq $it) { continue }
            try {
                $it.BackColor = $Script:C.Header
                $it.ForeColor = $Script:C.Text
                if ($it -is [System.Windows.Forms.ToolStripDropDownItem] -and $it.DropDown) {
                    $it.DropDown.BackColor = $Script:C.Surface
                    $it.DropDown.ForeColor = $Script:C.Text
                }
            } catch { }
        }
    } catch { }
}

function Set-ComboBoxDark($cb) {
    if ($null -eq $cb) { return }
    try {
        $cb.BackColor = $Script:C.Surface
        $cb.ForeColor = $Script:C.Text
        $cb.FlatStyle = 'Flat'
        # Стандартный список ComboBox на Windows часто остаётся белым даже
        # при тёмном фоне поля. Владельческая отрисовка задаёт тёмный фон и
        # контрастный текст для всех пунктов, не меняя выбор и клавиатуру.
        if ($cb.DrawMode -ne [System.Windows.Forms.DrawMode]::OwnerDrawFixed) {
            $cb.DrawMode = [System.Windows.Forms.DrawMode]::OwnerDrawFixed
            try {
                $needH = [int][Math]::Ceiling($cb.Font.GetHeight()) + 6
                if ($cb.ItemHeight -lt $needH) { $cb.ItemHeight = $needH }
            } catch { }
            $cb.Add_DrawItem({
                    param($s, $e)
                    if ($null -eq $e -or $e.Index -lt 0 -or $e.Index -ge $s.Items.Count) { return }
                    $bg = New-Object System.Drawing.SolidBrush($Script:C.Surface)
                    $selBg = New-Object System.Drawing.SolidBrush($Script:C.BlueBg)
                    $fg = New-Object System.Drawing.SolidBrush($Script:C.Text)
                    $fmt = New-Object System.Drawing.StringFormat
                    try {
                        $r = $e.Bounds
                        $brush = $bg
                        if (($e.State -band [System.Windows.Forms.DrawItemState]::Selected) -ne 0) { $brush = $selBg }
                        $e.Graphics.FillRectangle($brush, $r)
                        Set-TextFormat $fmt
                        $tr = New-Object System.Drawing.RectangleF(($r.X + 4), $r.Y, [Math]::Max(1, ($r.Width - 8)), $r.Height)
                        $e.Graphics.DrawString([string]$s.GetItemText($s.Items[$e.Index]), $s.Font, $fg, $tr, $fmt)
                    } finally {
                        $bg.Dispose(); $selBg.Dispose(); $fg.Dispose(); $fmt.Dispose()
                    }
                })
        }
    } catch { }
}

function Apply-DarkTheme($root) {
    if ($null -eq $root) { return }
    try {
        if ($root -is [System.Windows.Forms.Form]) {
            $root.BackColor = $Script:C.Page
            $root.ForeColor = $Script:C.Text
        } elseif ($root -is [System.Windows.Forms.TabPage]) {
            $root.BackColor = $Script:C.Page
            $root.ForeColor = $Script:C.Text
        } elseif ($root -is [System.Windows.Forms.GroupBox]) {
            if (Test-ThemeDefaultBackColor $root) { $root.BackColor = $Script:C.Panel }
            $root.ForeColor = $Script:C.Text
        } elseif ($root -is [System.Windows.Forms.TableLayoutPanel] -or $root -is [System.Windows.Forms.FlowLayoutPanel] -or $root -is [System.Windows.Forms.Panel]) {
            if (Test-ThemeDefaultBackColor $root) { $root.BackColor = Get-ThemeParentBack $root }
        } elseif ($root -is [System.Windows.Forms.Label]) {
            if ($root.BackColor.A -gt 0 -and (Test-ThemeDefaultBackColor $root)) { $root.BackColor = Get-ThemeParentBack $root }
            if ($root.ForeColor.ToArgb() -eq [System.Drawing.SystemColors]::ControlText.ToArgb() -or $root.ForeColor.ToArgb() -eq [System.Drawing.Color]::Black.ToArgb()) { $root.ForeColor = $Script:C.Text }
        } elseif ($root -is [System.Windows.Forms.CheckBox] -or $root -is [System.Windows.Forms.RadioButton]) {
            $root.BackColor = [System.Drawing.Color]::Transparent
            if ($root.ForeColor.ToArgb() -eq [System.Drawing.SystemColors]::ControlText.ToArgb()) { $root.ForeColor = $Script:C.Text }
        } elseif ($root -is [System.Windows.Forms.LinkLabel]) {
            $root.BackColor = [System.Drawing.Color]::Transparent
            $root.ForeColor = $Script:C.Text
            $root.LinkColor = $Script:C.Accent
            $root.ActiveLinkColor = $Script:C.AccentHover
            $root.VisitedLinkColor = $Script:C.Accent
        } elseif ($root -is [System.Windows.Forms.TextBox] -or $root -is [System.Windows.Forms.RichTextBox] -or $root -is [System.Windows.Forms.NumericUpDown] -or $root -is [System.Windows.Forms.ListBox] -or $root -is [System.Windows.Forms.CheckedListBox]) {
            if (Test-ThemeDefaultBackColor $root) { $root.BackColor = $Script:C.Surface }
            $root.ForeColor = $Script:C.Text
            if ($root -is [System.Windows.Forms.TextBox] -or $root -is [System.Windows.Forms.RichTextBox]) { if ($root.BorderStyle -ne 'None') { $root.BorderStyle = 'FixedSingle' } }
        } elseif ($root -is [System.Windows.Forms.ComboBox]) {
            Set-ComboBoxDark $root
        } elseif ($root -is [System.Windows.Forms.DateTimePicker]) {
            $root.BackColor = $Script:C.Surface
            $root.ForeColor = $Script:C.Text
            $root.CalendarMonthBackground = $Script:C.Surface
            $root.CalendarForeColor = $Script:C.Text
            $root.CalendarTitleBackColor = $Script:C.Header
            $root.CalendarTitleForeColor = $Script:C.Text
            $root.CalendarTrailingForeColor = $Script:C.Gray
        } elseif ($root -is [System.Windows.Forms.Button]) {
            if ($root.FlatStyle -ne 'Flat' -or (Test-ThemeDefaultBackColor $root)) {
                $root.FlatStyle = 'Flat'
                $root.BackColor = $Script:C.Surface
                $root.ForeColor = $Script:C.Text
                $root.FlatAppearance.BorderSize = 1
                $root.FlatAppearance.BorderColor = $Script:C.Border
                $root.FlatAppearance.MouseOverBackColor = $Script:C.BlueBg
                $root.FlatAppearance.MouseDownBackColor = $Script:C.BtnDown
            }
        } elseif ($root -is [System.Windows.Forms.ProgressBar]) {
            Set-ProgressBarDark $root
        } elseif ($root -is [System.Windows.Forms.ListView]) {
            $root.BackColor = $Script:C.Panel
            $root.ForeColor = $Script:C.Text
            Initialize-ListViewTheme $root
        } elseif ($root -is [System.Windows.Forms.TreeView]) {
            $root.BackColor = $Script:C.Panel
            $root.ForeColor = $Script:C.Text
            $root.BorderStyle = 'None'
            try { $root.LineColor = $Script:C.Border } catch { }
        } elseif ($root -is [System.Windows.Forms.TabControl]) {
            $root.BackColor = $Script:C.Page
            $root.ForeColor = $Script:C.Text
        } elseif ($root -is [System.Windows.Forms.ToolStrip] -or $root -is [System.Windows.Forms.StatusStrip] -or $root -is [System.Windows.Forms.MenuStrip]) {
            Format-ThemeToolStrip $root
        } elseif ($root -is [System.Windows.Forms.ContextMenuStrip]) {
            $root.BackColor = $Script:C.Surface
            $root.ForeColor = $Script:C.Text
        } elseif ($root -is [System.Windows.Forms.SplitContainer]) {
            $root.BackColor = $Script:C.Border
            try { $root.Panel1.BackColor = $Script:C.Page } catch { }
            try { $root.Panel2.BackColor = $Script:C.Page } catch { }
        }
    } catch { }
    try {
        foreach ($c in @($root.Controls)) { Apply-DarkTheme $c }
    } catch { }
}

function New-Button([string]$Text, [int]$Width = 0, [string]$Style = '', [int]$Height = 0) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    # Единая высота: обычные кнопки 38 px, главная 44 px. MinimumSize масштабируется вместе с DPI.
    $h = if ($Height -gt 0) { $Height } elseif ($Style -eq 'primary') { 44 } else { 38 }
    $b.AutoSize = $true
    $b.AutoSizeMode = 'GrowAndShrink'
    $b.MinimumSize = Sz 0 $h
    $b.Padding = Pad 12 4 12 4
    $b.Margin = Pad 4 4 4 4
    if ($Width -gt 0) { $b.AutoSize = $false; $b.Size = Sz $Width $h }
    $b.UseVisualStyleBackColor = $true
    $on = $Script:C.White; $onLine = $Script:C.Border; $fgOn = $Script:C.Text
    if ($Style -eq 'primary') {
        $on = $Script:C.Accent; $onLine = $Script:C.Accent; $fgOn = $Script:C.OnAccent
        $b.FlatAppearance.MouseOverBackColor = $Script:C.AccentHover; $b.FlatAppearance.MouseDownBackColor = $Script:C.AccentDown
        $b.Font = $Script:FontBig; $b.Padding = Pad 16 6 16 6
    } elseif ($Style -eq 'accent') {
        $on = $Script:C.Accent; $onLine = $Script:C.Accent; $fgOn = $Script:C.OnAccent
        $b.FlatAppearance.MouseOverBackColor = $Script:C.AccentHover; $b.FlatAppearance.MouseDownBackColor = $Script:C.AccentDown
        $b.Font = $Script:FontBold
    } else {
        $b.FlatAppearance.MouseOverBackColor = $Script:C.BlueBg; $b.FlatAppearance.MouseDownBackColor = $Script:C.BtnDown
    }
    # Единый плоский вид; у недоступных кнопок - заметно более бледный (раньше они не отличались от обычных)
    $b.FlatStyle = 'Flat'
    $b.FlatAppearance.BorderSize = 1
    $b.BackColor = $on; $b.ForeColor = $fgOn; $b.FlatAppearance.BorderColor = $onLine
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $off = $Script:C.OffBg; $offFg = $Script:C.OffFg; $offLine = $Script:C.OffLine
    $b.Add_EnabledChanged({
            param($s, $e)
            if ($s.Enabled) { $s.BackColor = $on; $s.ForeColor = $fgOn; $s.FlatAppearance.BorderColor = $onLine; $s.Cursor = [System.Windows.Forms.Cursors]::Hand }
            else { $s.BackColor = $off; $s.ForeColor = $offFg; $s.FlatAppearance.BorderColor = $offLine; $s.Cursor = [System.Windows.Forms.Cursors]::Default }
        }.GetNewClosure())
    return $b
}

# Своё модальное окно сообщения в единой тёмной теме. Поддерживает те же
# варианты кнопок, что использовались с системным MessageBox: OK, OKCancel,
# YesNo, YesNoCancel. Возвращает английские OK / Yes / No / Cancel.
function Show-DarkMessage {
    param([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK', $Owner = $null)
    $ownerForm = $null
    if ($Owner -is [System.Windows.Forms.Form]) { $ownerForm = $Owner }
    elseif ($Owner -is [System.Windows.Forms.IWin32Window]) { $ownerForm = $Owner }
    else { try { $ownerForm = [System.Windows.Forms.Form]::ActiveForm } catch { } }

    $pos = 'CenterScreen'
    if ($ownerForm) { $pos = 'CenterParent' }
    $f = New-Ctl Form @{
        Text = $Script:AppTitle; ClientSize = (Sz 600 300); FormBorderStyle = 'FixedDialog'
        StartPosition = $pos; MaximizeBox = $false; MinimizeBox = $false
        ShowInTaskbar = $false; BackColor = $Script:C.Page; ForeColor = $Script:C.Text
        Padding = (Pad 0 0 0 0)
    }
    $f.Tag = 'Cancel'

    $grid = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 2; RowCount = 2; Padding = (Pad 18 18 18 12); BackColor = $Script:C.Page }
    [void]$grid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 54)))
    [void]$grid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$grid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$grid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $glyph = 'i'; $glyphColor = $Script:C.Gray
    if ($Icon -eq 'Error') { $glyph = '×'; $glyphColor = $Script:C.Red }
    elseif ($Icon -eq 'Warning') { $glyph = '!'; $glyphColor = $Script:C.Amber }
    elseif ($Icon -eq 'Question') { $glyph = '?'; $glyphColor = $Script:C.Accent }
    $icon = New-Ctl Label @{
        Text = $glyph; Font = (New-Object System.Drawing.Font('Segoe UI', 22, [System.Drawing.FontStyle]::Bold))
        ForeColor = $glyphColor; BackColor = $Script:C.Page; TextAlign = 'MiddleCenter'
        Dock = 'Fill'; Margin = (Pad 0 0 8 8)
    }
    $msg = New-Ctl RichTextBox @{
        Text = $Text; ReadOnly = $true; BorderStyle = 'None'; Dock = 'Fill'
        ScrollBars = 'Vertical'; DetectUrls = $false; TabStop = $false
        Font = $Script:FontMain; BackColor = $Script:C.Panel; ForeColor = $Script:C.Text
        Margin = (Pad 0 0 0 12)
    }
    $buttonRow = New-Ctl FlowLayoutPanel @{
        Dock = 'Fill'; FlowDirection = 'RightToLeft'; WrapContents = $false
        AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; BackColor = $Script:C.Page
        Margin = (Pad 0 4 0 0)
    }

    $defs = @(@{ T = 'ОК'; V = 'OK'; S = 'accent' })
    if ($Buttons -eq 'YesNo' -or $Buttons -eq 'YesNoCancel') {
        $defs = @(@{ T = 'Да'; V = 'Yes'; S = 'accent' }, @{ T = 'Нет'; V = 'No'; S = '' })
        if ($Buttons -eq 'YesNoCancel') { $defs += @{ T = 'Отмена'; V = 'Cancel'; S = '' } }
    } elseif ($Buttons -eq 'OKCancel') {
        $defs = @(@{ T = 'ОК'; V = 'OK'; S = 'accent' }, @{ T = 'Отмена'; V = 'Cancel'; S = '' })
    }
    $primary = $null; $cancel = $null
    $orderedButtons = @()
    foreach ($d in $defs) {
        $btn = New-Button ([string]$d.T) 0 ([string]$d.S)
        $btn.MinimumSize = (Sz 96 ([int]$btn.MinimumSize.Height))
        $btn.Margin = Pad 8 4 0 4
        $val = [string]$d.V
        $btn.Add_Click({ param($s, $e) $f.Tag = $val; $f.Close() }.GetNewClosure())
        if ($null -eq $primary) { $primary = $btn }
        if ($val -eq 'Cancel' -or ($Buttons -eq 'YesNo' -and $val -eq 'No')) { $cancel = $btn }
        $orderedButtons += $btn
    }
    # Поток справа налево прижимает кнопки к правому краю. Добавляем их в
    # обратном порядке, чтобы на экране сохранился привычный порядок Windows:
    # Да, Нет или ОК, Отмена (слева направо).
    for ($i = $orderedButtons.Count - 1; $i -ge 0; $i--) { [void]$buttonRow.Controls.Add($orderedButtons[$i]) }
    if ($null -eq $cancel) { $cancel = $primary }
    if ($primary) { $f.AcceptButton = $primary }
    if ($cancel) { $f.CancelButton = $cancel }

    [void]$grid.Controls.Add($icon, 0, 0)
    [void]$grid.Controls.Add($msg, 1, 0)
    [void]$grid.Controls.Add($buttonRow, 0, 1)
    $grid.SetColumnSpan($buttonRow, 2)
    [void]$f.Controls.Add($grid)
    $f.Add_Shown({ try { if ($primary) { $primary.Focus() } } catch { } }.GetNewClosure())

    if ($ownerForm) { [void]$f.ShowDialog($ownerForm) } else { [void]$f.ShowDialog() }
    $res = [string]$f.Tag
    $f.Dispose()
    if (-not $res) { $res = 'Cancel' }
    return $res
}

function New-Hint([string]$Text, [int]$Width = 520) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.AutoSize = $true
    $l.MaximumSize = Sz $Width 0
    $l.ForeColor = $Script:C.Gray
    $l.Font = $Script:FontHint
    $l.Margin = Pad 2 0 2 6
    return $l
}

function New-Grid([int]$LabelWidth = 250) {
    $g = New-Object System.Windows.Forms.TableLayoutPanel
    $g.ColumnCount = 2
    [void]$g.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, $LabelWidth)))
    [void]$g.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $g.AutoSize = $true
    $g.AutoSizeMode = 'GrowAndShrink'
    $g.Dock = 'Top'
    $g.Padding = Pad 10 10 10 10
    return $g
}

# Строка «подпись - поле - подсказка». Возвращает объект для управления видимостью.
function Add-Row {
    param($Grid, [string]$Label, $Control, [string]$Hint = '', [switch]$Bold)
    $row = $Grid.RowCount
    $Grid.RowCount = $row + 1
    [void]$Grid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $Label
    $lbl.AutoSize = $true
    $lbl.MaximumSize = Sz ($Grid.ColumnStyles[0].Width - 10) 0
    $lbl.ForeColor = $Script:C.Text
    $lbl.Margin = Pad 2 9 8 2
    if ($Bold) { $lbl.Font = $Script:FontBold }
    $holder = New-Object System.Windows.Forms.FlowLayoutPanel
    $holder.FlowDirection = 'TopDown'
    $holder.WrapContents = $false
    $holder.AutoSize = $true
    $holder.AutoSizeMode = 'GrowAndShrink'
    $holder.Margin = Pad 0 2 0 2
    $Control.Margin = Pad 2 4 2 2
    $holder.Controls.Add($Control)
    $hintLbl = $null
    if ($Hint) { $hintLbl = New-Hint $Hint; $holder.Controls.Add($hintLbl) }
    $Grid.Controls.Add($lbl, 0, $row)
    $Grid.Controls.Add($holder, 1, $row)
    return [pscustomobject]@{ Label = $lbl; Holder = $holder; Hint = $hintLbl; Control = $Control }
}

function Set-RowVisible($Row, [bool]$Visible) {
    $Row.Label.Visible = $Visible
    $Row.Holder.Visible = $Visible
}

# Ряд из нескольких элементов в одну строку
function New-Line {
    param([object[]]$Controls)
    $p = New-Object System.Windows.Forms.FlowLayoutPanel
    $p.FlowDirection = 'LeftToRight'
    # перенос вместо обрезания: при узком окне и крупном DPI кнопки остаются видны
    $p.WrapContents = $true
    $p.AutoSize = $true
    $p.AutoSizeMode = 'GrowAndShrink'
    $p.Margin = Pad 0 0 0 0
    foreach ($c in $Controls) { $p.Controls.Add($c) }
    return $p
}

function New-TextBox([int]$Width = 380, [string]$Text = '') {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = $Width
    $t.Text = $Text
    $t.BackColor = $Script:C.Surface
    $t.ForeColor = $Script:C.Text
    $t.BorderStyle = 'FixedSingle'
    return $t
}

function New-Number([int]$Min, [int]$Max, [int]$Value, [int]$Width = 90) {
    $n = New-Object System.Windows.Forms.NumericUpDown
    $n.Minimum = $Min; $n.Maximum = $Max
    $n.Value = [Math]::Min([Math]::Max($Value, $Min), $Max)
    $n.Width = $Width
    $n.BackColor = $Script:C.Surface
    $n.ForeColor = $Script:C.Text
    $n.BorderStyle = 'FixedSingle'
    return $n
}

function New-Check([string]$Text, [bool]$Checked = $false) {
    $c = New-Object System.Windows.Forms.CheckBox
    $c.Text = $Text
    $c.AutoSize = $true
    $c.Checked = $Checked
    $c.ForeColor = $Script:C.Text
    $c.BackColor = [System.Drawing.Color]::Transparent
    return $c
}

function New-PasswordBox {
    $t = New-TextBox 300
    $t.UseSystemPasswordChar = $true
    return $t
}

function Get-IntOr($v, [int]$Default) {
    $n = 0
    if ($null -ne $v -and [int]::TryParse("$v", [ref]$n)) { return $n }
    return $Default
}

function Get-BoolOr($v, [bool]$Default) {
    if ($null -eq $v -or "$v" -eq '') { return $Default }
    if ($v -is [bool]) { return $v }
    return (@('true', '1', 'yes', 'да', 'on') -contains "$v".ToLowerInvariant())
}

function Save-Shot($Form, [string]$Name) {
    if (-not $Script:SelfTest) { return }
    for ($i = 0; $i -lt 5; $i++) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 80 }
    $b = $Form.Bounds
    $bmp = New-Object System.Drawing.Bitmap($b.Width, $b.Height)
    try {
        $Form.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle(0, 0, $b.Width, $b.Height)))
        $bmp.Save((Join-Path $Script:SelfTest "$Name.png"), [System.Drawing.Imaging.ImageFormat]::Png)
    } finally { $bmp.Dispose() }
    try {
        $bmp2 = New-Object System.Drawing.Bitmap($b.Width, $b.Height)
        $g = [System.Drawing.Graphics]::FromImage($bmp2)
        $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size)
        $g.Dispose()
        $bmp2.Save((Join-Path $Script:SelfTest "$Name.screen.png"), [System.Drawing.Imaging.ImageFormat]::Png)
        $bmp2.Dispose()
    } catch { }
}

# ---------------------------------------------------------------------------
# Запуск основного скрипта и окно хода выполнения
# ---------------------------------------------------------------------------
function Start-Backend {
    param([string[]]$ExtraArgs = @(), [string]$CfgPath = $Script:ConfigPath, [string]$RootOverride = '')
    if (-not (Test-Path -LiteralPath $Script:Backend)) { throw "Не найден основной скрипт: $($Script:Backend)" }
    # При ручном запуске в выбранную папку лог тоже пишется туда, иначе окно
    # выполнения не увидит ход процесса и покажет пустой отчёт.
    $logDir = Get-LogDir
    if ($RootOverride) { $logDir = Join-Path $RootOverride 'Логи' }
    $stamp = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
    # Коллизия метки возможна только внутри одной секунды: вместо опроса
    # каждые 400 мс ждём конца текущей секунды — диск проверяется один раз,
    # а следующий доступный штамп подхватывается сразу после границы секунды.
    while (Test-Path -LiteralPath (Join-Path $logDir "backup_$stamp.log")) {
        $waitMs = 1000 - [DateTime]::Now.Millisecond + 25
        Start-Sleep -Milliseconds $waitMs
        $stamp = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
    }
    $exe = (Get-Process -Id $PID).Path
    if ($exe -notmatch '(powershell|pwsh)(\.exe)?$') { $exe = Join-Path $PSHOME 'powershell.exe' }
    $argList = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $Script:Backend, '-ConfigPath', $CfgPath, '-RunStamp', $stamp) + $ExtraArgs
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $exe
    $psi.Arguments = (@($argList) | ForEach-Object { ConvertTo-ArgString $_ }) -join ' '
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.WorkingDirectory = $PSScriptRoot
    $p = New-Object System.Diagnostics.Process
    $p.StartInfo = $psi
    [void]$p.Start()
    return [pscustomobject]@{
        Process = $p
        Out     = $p.StandardOutput.ReadToEndAsync()
        Err     = $p.StandardError.ReadToEndAsync()
        Log     = Join-Path $logDir "backup_$stamp.log"
        AltLog  = $(if ($RootOverride) { Join-Path $logDir "backup_$stamp.log" } else { Join-Path (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Бэкапы баз данных\Логи') "backup_$stamp.log" })
        Stamp   = $stamp
    }
}

function Read-LogLines([string]$Path) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return , @() }
    $fs = $null
    try {
        $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
        $sr = New-Object System.IO.StreamReader($fs, [System.Text.Encoding]::UTF8, $true)
        $text = $sr.ReadToEnd()
        $sr.Dispose()
    } catch { return , @() } finally { if ($fs) { $fs.Dispose() } }
    $parts = $text -split "`r?`n"
    if ($parts.Count -le 1) { return , @() }
    return , @($parts[0..($parts.Count - 2)])
}

# История запусков открывает до 200 журналов за раз: полное чтение каждого
# файла (Read-LogLines читает целиком) на больших логах заметно тормозит
# вкладку «Журнал запусков» на слабых дисках. Для строки истории нужны
# первые строки — вид запуска — и хвост с итогом и кодом выхода.
function Read-LogEdges([string]$Path, [int]$HeadBytes = 8192, [int]$TailBytes = 65536) {
    $empty = [pscustomobject]@{ Head = @(); Tail = @() }
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $empty }
    $fs = $null
    try {
        $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
        $len = $fs.Length
        if ($len -le ($HeadBytes + $TailBytes)) {
            # Маленький журнал читается целиком — это дешевле двух обращений.
            $sr = New-Object System.IO.StreamReader($fs, [System.Text.Encoding]::UTF8, $true)
            $text = $sr.ReadToEnd()
            $sr.Dispose()
            $all = @($text -split "`r?`n")
            if ($all.Count -gt 0 -and $all[$all.Count - 1] -eq '') { $all = @($all[0..($all.Count - 2)]) }
            return [pscustomobject]@{ Head = @($all | Select-Object -First 4); Tail = $all }
        }
        $hb = New-Object byte[] $HeadBytes
        [void]$fs.Read($hb, 0, $HeadBytes)
        $headText = [System.Text.Encoding]::UTF8.GetString($hb)
        $head = @(($headText -split "`r?`n") | Select-Object -First 4)
        $tb = New-Object byte[] $TailBytes
        $fs.Position = $len - $TailBytes
        [void]$fs.Read($tb, 0, $TailBytes)
        $tailText = [System.Text.Encoding]::UTF8.GetString($tb)
        # Первая строка хвоста может быть обрезана границей чтения — отбрасываем её.
        $nl = [regex]::Match($tailText, "`r?`n")
        if ($nl.Success) { $tailText = $tailText.Substring($nl.Index + $nl.Length) }
        $tail = @($tailText -split "`r?`n")
        if ($tail.Count -gt 0 -and $tail[$tail.Count - 1] -eq '') { $tail = @($tail[0..($tail.Count - 2)]) }
        return [pscustomobject]@{ Head = $head; Tail = $tail }
    } catch {
        return $empty
    } finally {
        if ($fs) { $fs.Dispose() }
    }
}

# Инкрементальное чтение лога для активного окна. Раньше каждые 300 мс
# перечитывался весь файл с начала: на длинном бэкапе это создавало лишнюю
# нагрузку на диск и интерфейс. Теперь читаются только добавленные байты.
function Read-LogDelta {
    param([string]$Path, [long]$Offset, $Decoder, [string]$Pending = '')
    $result = New-Object System.Collections.Generic.List[string]
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) {
        return [pscustomobject]@{ Lines = @(); Offset = $Offset; Pending = $Pending }
    }
    $fs = $null
    try {
        $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
        if ($fs.Length -lt $Offset) {
            # Лог был пересоздан или очищен во время работы.
            $Offset = 0
            $Pending = ''
            $Decoder = [System.Text.Encoding]::UTF8.GetDecoder()
        }
        [void]$fs.Seek($Offset, [System.IO.SeekOrigin]::Begin)
        $buffer = New-Object byte[] 8192
        $builder = New-Object System.Text.StringBuilder
        while (($read = $fs.Read($buffer, 0, $buffer.Length)) -gt 0) {
            $charBuffer = New-Object char[] ($read + 4)
            $charCount = $Decoder.GetChars($buffer, 0, $read, $charBuffer, 0, $false)
            if ($charCount -gt 0) { [void]$builder.Append($charBuffer, 0, $charCount) }
        }
        $Offset = $fs.Position
        $text = $Pending + $builder.ToString()
        if ($text.Length -gt 0 -and [int]$text[0] -eq 0xFEFF) { $text = $text.Substring(1) }
        if ($text.Length -gt 0) {
            $parts = [regex]::Split($text, "`r?`n")
            $completeCount = $parts.Count
            if ($text.EndsWith("`n")) {
                $Pending = ''
            } else {
                $Pending = [string]$parts[$parts.Count - 1]
                $completeCount--
            }
            for ($i = 0; $i -lt $completeCount; $i++) {
                if ($parts[$i].Length -gt 0) { $result.Add([string]$parts[$i]) }
            }
        }
    } catch {
        # Временная блокировка лога не должна ломать окно выполнения.
    } finally {
        if ($fs) { $fs.Dispose() }
    }
    return [pscustomobject]@{ Lines = @($result.ToArray()); Offset = $Offset; Pending = $Pending; Decoder = $Decoder }
}

function Get-ExitFromLines([string[]]$Lines) {
    for ($i = $Lines.Count - 1; $i -ge 0 -and $i -ge $Lines.Count - 60; $i--) {
        if ($Lines[$i] -match 'Код выхода: (\d)') { return [int]$Matches[1] }
    }
    return -1
}

<#
  Окно хода выполнения. Показывает лог в реальном времени, цветом выделяет ошибки,
  по окончании - понятный итог. Если $Run = $null - режим просмотра готового лога.
#>
function Show-RunWindow {
    param($Run, [string]$Title, [bool]$IsTest = $false, [string]$ViewFile = '', $Owner = $null, [string]$ShotName = 'run', [string]$DoneText = '', [string]$RootOverride = '')

    $f = New-Ctl Form @{ Text = $Title; Size = (Sz 980 680); MinimumSize = (Sz 760 480); StartPosition = 'CenterParent'; Font = $Script:FontMain; ShowInTaskbar = ($null -eq $Owner) }

    # Верх: стадия, прогресс и живая строка сведений
    $top = New-Ctl Panel @{ Dock = 'Top'; Height = 100; Padding = (Pad 16 10 16 8); BackColor = $Script:C.Header }
    $lblStage = New-Ctl Label @{ Text = 'Подготовка: чтение настроек...'; AutoSize = $false; AutoEllipsis = $true; Dock = 'Top'; Height = 28; Font = $Script:FontBig }
    $progress = New-Ctl ProgressBar @{ Dock = 'Top'; Height = 18; Style = 'Marquee'; MarqueeAnimationSpeed = 30 }
    # Строка под прогрессом: сколько идёт запуск, какое задание в работе и куда
    # сохраняются копии. Окно показывает сведения и до первой строки журнала —
    # раньше в первые секунды верх окна выглядел как пустая «загрузка».
    $lblInfo = New-Ctl Label @{ Text = ''; AutoSize = $false; AutoEllipsis = $true; Dock = 'Top'; Height = 24; Font = $Script:FontHint; ForeColor = $Script:C.Gray }
    $top.Controls.Add($lblInfo); $top.Controls.Add($progress); $top.Controls.Add($lblStage)

    # Итог (скрыт до окончания)
    $banner = New-Ctl Panel @{ Dock = 'Top'; Height = 62; Visible = $false; Padding = (Pad 16 8 16 8) }
    $lblResult = New-Ctl Label @{ Dock = 'Fill'; Font = $Script:FontBig; TextAlign = 'MiddleLeft' }
    $banner.Controls.Add($lblResult)

    $rtb = New-Ctl RichTextBox @{ Dock = 'Fill'; ReadOnly = $true; BackColor = $Script:C.White; Font = $Script:FontMono; DetectUrls = $false; BorderStyle = 'None'; WordWrap = $true }
    $rtbHolder = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 10 6 4 4); BackColor = $Script:C.White }
    $rtbHolder.Controls.Add($rtb)

    # Две строки вместо одной: фильтры лога и кнопки не конкурируют за ширину.
    # Это предотвращает обрезание действий в окне 760 px и при увеличенном DPI.
    $bottom = New-Ctl TableLayoutPanel @{ Dock = 'Bottom'; Height = 100; ColumnCount = 1; RowCount = 2; Padding = (Pad 10 4 10 4); BackColor = $Script:C.Header }
    [void]$bottom.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$bottom.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 42)))
    [void]$bottom.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 48)))
    $left = New-Ctl FlowLayoutPanel @{ Dock = 'Fill'; WrapContents = $true; FlowDirection = 'LeftToRight'; Margin = (Pad 0 0 0 0) }
    $chkErr = New-Check 'Показать только ошибки и предупреждения'
    $chkDbg = New-Check 'Технические подробности'
    $chkErr.Margin = Pad 4 6 12 2; $chkDbg.Margin = Pad 4 6 4 2
    $left.Controls.Add($chkErr); $left.Controls.Add($chkDbg)
    $right = New-Ctl FlowLayoutPanel @{ Dock = 'Fill'; WrapContents = $true; FlowDirection = 'RightToLeft'; Margin = (Pad 0 0 0 0) }
    $btnClose = New-Button 'Закрыть'
    $btnStop = New-Button 'Остановить'
    $btnLog = New-Button 'Открыть лог в Блокноте'
    $btnFolder = New-Button 'Папка с копиями'
    $right.Controls.Add($btnClose); $right.Controls.Add($btnStop); $right.Controls.Add($btnLog); $right.Controls.Add($btnFolder)
    $bottom.Controls.Add($left, 0, 0); $bottom.Controls.Add($right, 0, 1)

    $f.Controls.Add($rtbHolder); $f.Controls.Add($banner); $f.Controls.Add($top); $f.Controls.Add($bottom)

    $st = @{ Items = (New-Object System.Collections.Generic.List[object]); Count = 0; Done = $false; LogPath = $ViewFile; Exit = -1; Jobs = 0; Offset = [long]0; Pending = ''; Decoder = [System.Text.Encoding]::UTF8.GetDecoder(); JobLabel = ''; Started = (Get-Date); JobPos = '' }
    if ($Run) { $st.LogPath = $Run.Log }

    $renderItem = {
        param($it)
        if ($chkErr.Checked -and $it.L -ne 'ERROR' -and $it.L -ne 'WARN' -and -not $it.Head) { return }
        if (-not $chkDbg.Checked -and $it.L -eq 'DEBUG') { return }
        $color = $Script:C.Text
        switch ($it.L) {
            'ERROR' { $color = $Script:C.Red }
            'WARN'  { $color = $Script:C.Amber }
            'OK'    { $color = $Script:C.Green }
            'DEBUG' { $color = $Script:C.Gray }
        }
        $rtb.SelectionStart = $rtb.TextLength
        $rtb.SelectionLength = 0
        if ($it.Head) {
            $rtb.SelectionFont = $Script:FontBold
            $rtb.SelectionColor = $Script:C.Accent
            $rtb.AppendText("`n" + $it.M + "`n")
        } else {
            $rtb.SelectionFont = $Script:FontMono
            $rtb.SelectionColor = $color
            $mark = '   '
            if ($it.L -eq 'ERROR') { $mark = '[!]' } elseif ($it.L -eq 'WARN') { $mark = '[?]' } elseif ($it.L -eq 'OK') { $mark = '[v]' }
            $rtb.AppendText("$($it.T)  $mark $($it.M)`n")
        }
    }

    $rerender = {
        $rtb.SuspendLayout()
        $rtb.Clear()
        foreach ($it in $st.Items) { & $renderItem $it }
        $rtb.SelectionStart = $rtb.TextLength
        $rtb.ScrollToCaret()
        $rtb.ResumeLayout()
    }

    $addLine = {
        param([string]$line)
        if ($line -notmatch '^\d{4}-\d{2}-\d{2} (\d{2}:\d{2}:\d{2})\.\d+ \[(\w+)\s*\] (.*)$') { return }
        $t = $Matches[1]; $lvl = $Matches[2]; $msg = $Matches[3]
        if ($msg -match '^[=#]{10,}$') { return }
        $isHead = $false
        $stageNew = $null
        if ($msg -match '^ЗАДАНИЕ \[(\d+)/(\d+)\]: (.+?)  \(') {
            $isHead = $true
            $i = [int]$Matches[1]; $n = [int]$Matches[2]; $jn = $Matches[3]
            $progress.Style = 'Continuous'
            $progress.Maximum = $n * 10
            $progress.Value = [Math]::Min($progress.Maximum, ($i - 1) * 10 + 1)
            $verb = 'Копирование'
            if ($IsTest) { $verb = 'Проверка' }
            $stageNew = "$verb - задание $i из ${n}: $jn"
            $st.JobLabel = $stageNew
            $st.JobPos = "$i из $n"
        } elseif ($msg -eq 'ИТОГИ') {
            $isHead = $true
            $progress.Style = 'Continuous'
            $progress.Value = $progress.Maximum
            $stageNew = 'Подведение итогов...'
            $st.JobLabel = ''
            $st.JobPos = ''
        } elseif ($msg -match '^Конфигурация корректна, заданий: (\d+)$') {
            # Число заданий известно - переключаем полосу с бегущей на счётную:
            # до первого задания видно, что программа пошла дальше настроек.
            $stageNew = 'Настройки проверены'
            $total = [int]$Matches[1]
            if ($total -gt 0) {
                $progress.Style = 'Continuous'
                $progress.Maximum = $total * 10
                $progress.Value = 1
            }
        } elseif ($msg -like 'Чтение конфигурации*') {
            $stageNew = 'Чтение настроек...'
        } elseif ($msg -like 'Папка резервных копий*') {
            $stageNew = 'Проверка папки для копий...'
        } elseif ($msg -like '  Проверка доступности*') {
            $stageNew = 'Проверка сервера, порта и баз...'
        } elseif ($msg -like 'Проверка FTP-сервера*') {
            $stageNew = 'Проверка FTP-сервера...'
        } elseif ($msg -like 'Выгрузка логов на FTP*') {
            $stageNew = 'Выгрузка логов на FTP...'
        } elseif ($msg -match '^(ПРОВЕРОЧНОЕ )?ВОССТАНОВЛЕНИЕ') {
            $isHead = $true
            $stageNew = 'Восстановление из копии...'
        } elseif ($msg -like '*Распаковка копии*') {
            $stageNew = 'Распаковка копии...'
        }
        if ($null -eq $stageNew -and $lvl -ne 'DEBUG') {
            # Строка состояния вместо «просто загрузки»: показываем последнее
            # действие движка (чтение настроек, выгрузку архива, текст ошибки),
            # а внутри задания - вместе с его именем.
            $stageNew = $msg
            if ($st.JobLabel) { $stageNew = "$($st.JobLabel): $msg" }
        }
        if ($null -ne $stageNew) { $lblStage.Text = $stageNew }
        if ($msg -match 'Код выхода: (\d)') { $st.Exit = [int]$Matches[1] }
        $it = @{ T = $t; L = $lvl; M = $msg; Head = $isHead }
        $st.Items.Add($it)
        # Ограничиваем историю в памяти окна. Полный лог остаётся на диске;
        # интерфейс показывает последние 5 000 событий, не раздувая RichTextBox.
        if ($st.Items.Count -gt 5000) {
            $st.Items.RemoveRange(0, 1000)
            & $rerender
        } else {
            & $renderItem $it
        }
    }

    $showResult = {
        param([int]$code, [string]$extra)
        $progress.Style = 'Continuous'
        $progress.Value = $progress.Maximum
        $btnStop.Visible = $false
        $banner.Visible = $true
        switch ($code) {
            0 {
                $banner.BackColor = $Script:C.GreenBg; $lblResult.ForeColor = $Script:C.Green
                if ($DoneText) { $lblResult.Text = $DoneText }
                elseif ($IsTest) { $lblResult.Text = 'Проверка пройдена: всё настроено правильно.' }
                else { $lblResult.Text = 'Готово. Все копии созданы, проверены и сохранены.' }
            }
            1 {
                $banner.BackColor = $Script:C.AmberBg; $lblResult.ForeColor = $Script:C.Amber
                if ($IsTest) { $lblResult.Text = 'Проверка пройдена, но есть предупреждения (выделены оранжевым).' }
                else { $lblResult.Text = 'Готово, но есть предупреждения. Они выделены оранжевым.' }
            }
            2 {
                $banner.BackColor = $Script:C.RedBg; $lblResult.ForeColor = $Script:C.Red
                if ($IsTest) { $lblResult.Text = 'Проверка нашла проблемы. Ошибки выделены красным, под ними - возможная причина.' }
                else { $lblResult.Text = 'Есть ошибки. Строки с ошибками выделены красным, под ними - возможная причина.' }
            }
            3 {
                $banner.BackColor = $Script:C.RedBg; $lblResult.ForeColor = $Script:C.Red
                $lblResult.Text = 'Критическая ошибка - работа остановлена. Причина выделена красным.'
            }
            default {
                $banner.BackColor = $Script:C.RedBg; $lblResult.ForeColor = $Script:C.Red
                $lblResult.Text = 'Выполнение прервано или не завершено.'
            }
        }
        if ($extra) { $lblResult.Text += "  $extra" }
        $lblStage.Text = 'Завершено'
        if ($code -ge 2 -and -not $chkErr.Checked -and $st.Items.Count -gt 40) {
            $lblStage.Text = 'Завершено - включите «Показать только ошибки», чтобы быстро найти проблемы'
        }
        if ($Run) {
            $el = (Get-Date) - $st.Started
            $elTxt = '{0}:{1:D2}' -f [int][math]::Floor($el.TotalMinutes), $el.Seconds
            $lblInfo.Text = "Выполнено за $elTxt · записей журнала: $($st.Items.Count)"
        }
    }

    $tick = {
        # Живая строка сведений под прогрессом: время работы и позиция задания.
        # Обновляется здесь же — интервал таймера (500 мс) не меняется.
        $el = (Get-Date) - $st.Started
        $elTxt = '{0}:{1:D2}' -f [int][math]::Floor($el.TotalMinutes), $el.Seconds
        $info = "Прошло $elTxt"
        if ($st.JobPos) { $info += " · Задание $($st.JobPos)" }
        if ($st.Items.Count -eq 0) { $info += ' · ожидание журнала основного скрипта' }
        elseif ($destInfo) { $info += " · копии: $destInfo" }
        $lblInfo.Text = $info
        $path = $st.LogPath
        if ($Run -and -not (Test-Path -LiteralPath $path) -and (Test-Path -LiteralPath $Run.AltLog)) {
            $st.LogPath = $Run.AltLog; $path = $Run.AltLog
            $st.Offset = 0; $st.Pending = ''; $st.Decoder = [System.Text.Encoding]::UTF8.GetDecoder()
        }
        $delta = Read-LogDelta -Path $path -Offset $st.Offset -Decoder $st.Decoder -Pending $st.Pending
        $st.Offset = [long]$delta.Offset; $st.Pending = [string]$delta.Pending
        if ($delta.Decoder) { $st.Decoder = $delta.Decoder }
        # Один раз материализуем новые строки: раньше массив создавался дважды
        # за каждые 500 мс — в цикле обработки и ещё раз при проверке.
        $lines = @($delta.Lines)
        foreach ($line in $lines) { & $addLine $line; $st.Count++ }
        if ($lines.Count -gt 0) {
            $rtb.SelectionStart = $rtb.TextLength
            $rtb.ScrollToCaret()
        }
        if ($Run -and $Run.Process.HasExited -and -not $st.Done) {
            # Процесс завершился: инкрементальное чтение в начале этого Tick уже
            # забрало весь доступный хвост. Если последняя строка без перевода строки,
            # выводим её отдельно; полный лог повторно с диска не перечитываем.
            if ($st.Pending) { & $addLine $st.Pending; $st.Pending = '' }
            if ($st.Items.Count -eq 0) {
                # запасной вариант: тот же лог, выведенный основным скриптом в консоль
                $outText = ''
                try { $outText = [string]$Run.Out.Result } catch { }
                foreach ($l in ($outText -split "`r?`n")) { & $addLine $l }
            }
            $st.Done = $true
            $timer.Stop()
            $code = $Run.Process.ExitCode
            if ($code -ge 0 -and $code -le 3) { $st.Exit = $code }
            $extra = ''
            if ($st.Items.Count -eq 0) {
                $out = ''
                try { $out = ($Run.Out.Result + "`n" + $Run.Err.Result).Trim() } catch { }
                $rtb.SelectionColor = $Script:C.Red
                $rtb.AppendText("Основной скрипт завершился, но лог не создан (код $code).`n`n$out`n")
                if ($code -lt 2) { $code = 3 }
            }
            & $showResult $code $extra
            $rtb.SelectionStart = $rtb.TextLength
            $rtb.ScrollToCaret()
        }
    }

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 500
    $timer.Add_Tick({ & $tick })

    $chkErr.Add_CheckedChanged({ & $rerender })
    $chkDbg.Add_CheckedChanged({ & $rerender })
    $btnClose.Add_Click({ $f.Close() })
    $btnFolder.Add_Click({
            $root = $(if ($RootOverride) { $RootOverride } else { Get-BackupRoot })
            if (-not (Test-Path -LiteralPath $root)) { $null = New-Item -ItemType Directory -Path $root -Force }
            $Script:FolderOkAt = $null
            Start-Process explorer.exe -ArgumentList ('"' + $root + '"')
        })
    $btnLog.Add_Click({
            if ($st.LogPath -and (Test-Path -LiteralPath $st.LogPath)) { Start-Process notepad.exe -ArgumentList ('"' + $st.LogPath + '"') }
            else { Show-Msg 'Лог ещё не создан.' 'Information' 'OK' $f }
        })
    $btnStop.Add_Click({
            if ($Run -and -not $Run.Process.HasExited) {
                if ((Show-Msg 'Остановить выполнение? Текущая копия не будет завершена.' 'Question' 'YesNo' $f) -eq 'Yes') {
                    try { & taskkill.exe /PID $Run.Process.Id /T /F | Out-Null } catch { try { $Run.Process.Kill() } catch { } }
                }
            }
        })
    $f.Add_FormClosing({
            param($s, $e)
            if ($Run -and -not $Run.Process.HasExited -and -not $Script:SelfTest) {
                if ((Show-Msg "Резервное копирование ещё выполняется.`n`nОстановить его и закрыть окно?" 'Warning' 'YesNo' $f) -eq 'Yes') {
                    try { & taskkill.exe /PID $Run.Process.Id /T /F | Out-Null } catch { }
                } else { $e.Cancel = $true }
            }
        })

    if ($Run) {
        $btnStop.Visible = $true
        # Папка для строки сведений; до появления журнала таймер показывает
        # «ожидание журнала основного скрипта», пока движок стартует.
        $destInfo = ''
        try { $destInfo = $(if ($RootOverride) { $RootOverride } else { Get-BackupRoot }) } catch { }
        $lblInfo.Text = 'Подключение к журналу выполнения...'
        $timer.Start()
    } else {
        $lblInfo.Visible = $false
        # Просмотр готового лога
        $btnStop.Visible = $false
        $lines = Read-LogLines $ViewFile
        foreach ($l in $lines) { & $addLine $l }
        $st.Done = $true
        $lblStage.Text = "Лог: $([System.IO.Path]::GetFileName($ViewFile))"
        & $showResult (Get-ExitFromLines $lines) ''
        $rtb.SelectionStart = $rtb.TextLength
        $rtb.ScrollToCaret()
    }

    if ($Script:SelfTest) {
        $f.Show()
        $deadline = (Get-Date).AddMinutes(15)
        while (-not $st.Done -and (Get-Date) -lt $deadline) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 100 }
        Save-Shot $f $ShotName
        $chkErr.Checked = $true
        Save-Shot $f "$ShotName.errors-only"
        $Script:SelfTestLog.Add("[RUN] $ShotName exit=$($st.Exit) items=$($st.Items.Count) log='$($st.LogPath)' result='$($lblResult.Text)'")
        if ($st.Items.Count -eq 0) { $Script:SelfTestLog.Add("[RUN-TEXT] " + $rtb.Text) }
        $timer.Stop()
        $f.Close()
        $f.Dispose()
        return $st.Exit
    }
    if ($Owner) { [void]$f.ShowDialog($Owner) } else { [void]$f.ShowDialog() }
    $timer.Dispose()
    $f.Dispose()
    return $st.Exit
}

function Invoke-BackendUi {
    param([string[]]$ExtraArgs, [string]$Title, [bool]$IsTest, [string]$CfgPath = $Script:ConfigPath, $Owner = $null, [string]$ShotName = 'run', [string]$DoneText = '', [string]$RootOverride = '')
    try { $run = Start-Backend -ExtraArgs $ExtraArgs -CfgPath $CfgPath -RootOverride $RootOverride }
    catch { Show-Msg "Не удалось запустить основной скрипт:`n$($_.Exception.Message)" 'Error'; return -1 }
    $code = Show-RunWindow -Run $run -Title $Title -IsTest $IsTest -Owner $Owner -ShotName $ShotName -DoneText $DoneText -RootOverride $RootOverride
    return $code
}

# Короткий служебный запуск основного скрипта без окна хода выполнения (список содержимого копии, проверка уведомлений)
function Invoke-BackendQuick {
    param([string[]]$ExtraArgs, [int]$TimeoutSec = 120, [string]$CfgPath = $Script:ConfigPath)
    $exe = (Get-Process -Id $PID).Path
    if ($exe -notmatch '(powershell|pwsh)(\.exe)?$') { $exe = Join-Path $PSHOME 'powershell.exe' }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $exe
    $psi.Arguments = (@(@('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $Script:Backend, '-ConfigPath', $CfgPath) + $ExtraArgs) | ForEach-Object { ConvertTo-ArgString $_ }) -join ' '
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $p = [System.Diagnostics.Process]::Start($psi)
    $outT = $p.StandardOutput.ReadToEndAsync(); $errT = $p.StandardError.ReadToEndAsync()
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    while (-not $p.HasExited -and $sw.Elapsed.TotalSeconds -lt $TimeoutSec) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 80 }
    if (-not $p.HasExited) { try { $p.Kill() } catch { }; return [pscustomobject]@{ Exit = -1; Out = 'Превышено время ожидания'; Json = $null } }
    $p.WaitForExit()
    $out = [string]$outT.Result + [string]$errT.Result
    $json = $null
    foreach ($l in ($out -split "`r?`n")) { if ($l.StartsWith('###JSON###')) { try { $json = $l.Substring(10) | ConvertFrom-Json } catch { } } }
    return [pscustomobject]@{ Exit = $p.ExitCode; Out = $out; Json = $json }
}

# ---------------------------------------------------------------------------
# Описание заданий для списка
# ---------------------------------------------------------------------------

function Get-JobTarget($j) {
    if ($j.Type -eq 'File') { return [string]$j.SourcePath }
    if ($j.Type -eq 'OneC') {
        if ("$($j.BaseKind)" -eq 'Server') { return "$($j.Server)\$($j.Ref)" }
        return [string]$j.BasePath
    }
    $h = [string]$j.Host
    if ($j.Type -eq 'MSSQL' -and $j.Instance) { $h = "$h\$($j.Instance)" }
    if ($j.Port) { $h = "${h}:$($j.Port)" }
    return $h
}

function Get-JobWhat($j) {
    if ($j.Type -eq 'OneC') { return 'вся информационная база (.dt)' }
    if ($j.Type -eq 'File') {
        $m = @($j.Include) -join ', '
        if (-not $m) { $m = '*' }
        $s = "файлы: $m"
        if (Get-BoolOr $j.Recurse $true) { $s += ' (с подпапками)' }
        return $s
    }
    $dbs = @($j.Databases | Where-Object { $_ })
    if ($dbs.Count -eq 0 -or $dbs -contains '*') {
        $s = 'все базы'
        $ex = @($j.Exclude | Where-Object { $_ })
        if ($ex.Count -gt 0) { $s += ', кроме: ' + ($ex -join ', ') }
        return $s
    }
    return ($dbs -join ', ')
}

function Copy-Dict($d) {
    $n = [ordered]@{}
    foreach ($k in @($d.Keys)) {
        $v = $d[$k]
        if ($v -is [array]) { $n[$k] = @($v) } else { $n[$k] = $v }
    }
    return $n
}

# ---------------------------------------------------------------------------
# Редактор задания
# ---------------------------------------------------------------------------
function Show-JobEditor {
    param($Job, $Owner, [string]$ShotName = '', $Template = $null)
    $isNew = ($null -eq $Job)
    if ($isNew) { $j = [ordered]@{ Name = ''; Type = 'MySQL'; Enabled = $true; Databases = @('*') } } else { $j = Copy-Dict $Job }
    if ($Template) { foreach ($k in @($Template.Keys)) { $j[$k] = $Template[$k] } }
    $origName = [string]$j.Name
    $result = @{ Job = $null }

    $f = New-Ctl Form @{ Text = $(if ($isNew) { 'Новое задание резервного копирования' } else { "Изменение задания: $origName" }); Size = (Sz 860 760); MinimumSize = (Sz 760 520); StartPosition = 'CenterParent'; Font = $Script:FontMain; MaximizeBox = $false; MinimizeBox = $false; ShowInTaskbar = $false }
    $ep = New-Object System.Windows.Forms.ErrorProvider
    $ep.BlinkStyle = 'NeverBlink'

    $scroll = New-Ctl Panel @{ Dock = 'Fill'; AutoScroll = $true }
    $grid = New-Grid 230

    $cbType = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; Width = 380 }
    foreach ($k in $Script:TypeInfo.Keys) { [void]$cbType.Items.Add($Script:TypeInfo[$k].Title) }
    $rows = @{}
    $rows.Type = Add-Row $grid 'Что копируем' $cbType 'Что будем копировать: MySQL/MariaDB, PostgreSQL, SQL Server, файлы (1С, SQLite, Access, папки) или выгрузку 1С.' -Bold
    $tbName = New-TextBox 380 ([string]$j.Name)
    $rows.Name = Add-Row $grid 'Название задания' $tbName 'Имя задания — по нему создаётся папка с копиями внутри основной папки резервных копий, например «Бухгалтерия».'
    $chkEnabled = New-Check 'Задание включено (участвует в бэкапе)' (Get-BoolOr $j.Enabled $true)
    $rows.Enabled = Add-Row $grid '' $chkEnabled

    $tbHost = New-TextBox 380 ([string]$j.Host)
    $rows.Host = Add-Row $grid 'Компьютер с базой' $tbHost 'Имя компьютера в сети или IP-адрес, например SRV-1C или 192.168.1.10.'
    $tbInstance = New-TextBox 200 ([string]$j.Instance)
    $rows.Instance = Add-Row $grid 'Экземпляр SQL Server' $tbInstance 'Например SQLEXPRESS. Пусто - экземпляр по умолчанию (MSSQLSERVER).'
    $numPort = New-Number 0 65535 0 100
    $rows.Port = Add-Row $grid 'Порт' $numPort ' '
    $chkWin = New-Check 'Входить под текущей учётной записью Windows' (Get-BoolOr $j.UseWindowsAuth $false)
    $rows.WinAuth = Add-Row $grid 'Способ входа' $chkWin 'Галочка — вход от имени текущего пользователя Windows (только SQL Server). Снимите галочку, чтобы войти логином и паролем базы.'
    $chkDbSsl = New-Check 'Требовать шифрование TLS' (Get-BoolOr $j.UseSsl $false)
    $rows.DbSsl = Add-Row $grid 'Защита соединения' $chkDbSsl 'MySQL: ssl-mode=REQUIRED; PostgreSQL: PGSSLMODE=require. Требует шифрование канала, но не проверяет имя и сертификат сервера. Включайте, если сервер настроен для TLS.'
    $chkTrustCert = New-Check 'Доверять сертификату сервера без проверки' (Get-BoolOr $j.TrustServerCertificate $false)
    $rows.TrustCert = Add-Row $grid 'Проверка сертификата SQL Server' $chkTrustCert 'По умолчанию выключено: проверка сертификата включена. Включайте только при самоподписанном сертификате и осознанном принятии риска подмены сервера.'
    $tbUser = New-TextBox 300 ([string]$j.User)
    $rows.User = Add-Row $grid 'Пользователь базы' $tbUser 'Пользователь СУБД с правами на чтение (см. подсказку внизу окна).'
    $tbPass = New-PasswordBox
    $chkShow = New-Check 'показать'
    $chkShow.Margin = Pad 8 6 2 2
    $passHint = 'Пароль сохранится в зашифрованном виде.'
    if ($j.Password) { $passHint = 'Пароль уже сохранён (зашифрован). Оставьте поле пустым, чтобы не менять его.' }
    $rows.Pass = Add-Row $grid 'Пароль' (New-Line @($tbPass, $chkShow)) $passHint

    $dbPanel = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; AutoSize = $true; WrapContents = $false }
    $rbAll = New-Ctl RadioButton @{ Text = 'Все базы на сервере (кроме системных)'; AutoSize = $true }
    $rbList = New-Ctl RadioButton @{ Text = 'Только эти базы:'; AutoSize = $true }
    $tbDbs = New-TextBox 380
    $dbPanel.Controls.Add($rbAll); $dbPanel.Controls.Add($rbList); $dbPanel.Controls.Add($tbDbs)
    $rows.Dbs = Add-Row $grid 'Какие базы копировать' $dbPanel 'Несколько баз - через запятую, например: buh, sklad.'
    $tbExclude = New-TextBox 380 (@($j.Exclude) -join ', ')
    $rows.Exclude = Add-Row $grid 'Пропускать базы' $tbExclude 'Необязательно. Маски через запятую, например test*, temp_*.'

    $tbSrv = New-TextBox 380 ([string]$j.ServerBackupPath)
    $rows.Srv = Add-Row $grid 'Папка для .bak на сервере' $tbSrv 'Путь на самом сервере SQL, например D:\SQLBackup. У службы SQL Server должно быть право записи.'
    $tbShare = New-TextBox 380 ([string]$j.ShareBackupPath)
    $rows.Share = Add-Row $grid 'Эта же папка по сети' $tbShare 'Сетевой путь к той же папке, например \\SRV-SQL\SQLBackup. Можно не заполнять, если SQL Server на этом компьютере.'

    $tbSource = New-TextBox 380 ([string]$j.SourcePath)
    $btnBrowse = New-Button 'Обзор...'
    $rows.Source = Add-Row $grid 'Папка с базой' (New-Line @($tbSource, $btnBrowse)) 'Сетевой путь к папке с базой, например \\PC-OFFICE2\1CBases\Trade.'
    $inc = @($j.Include) -join ', '
    if (-not $inc) { $inc = '*' }
    $tbMasks = New-TextBox 380 $inc
    $rows.Masks = Add-Row $grid 'Какие файлы копировать' $tbMasks '1С: *.1CD   SQLite: *.db, *.sqlite   Access: *.accdb, *.mdb   * - все файлы.'
    $chkSub = New-Check 'Включая вложенные папки' (Get-BoolOr $j.Recurse $true)
    $rows.Sub = Add-Row $grid '' $chkSub
    $tbShareUser = New-TextBox 300 ([string]$j.ShareUser)
    $rows.ShareUser = Add-Row $grid 'Пользователь сети' $tbShareUser 'Необязательно. Только если папка открыта для другой учётной записи, например PC-OFFICE2\backup.'
    $tbSharePass = New-PasswordBox
    $sph = 'Пароль сохранится в зашифрованном виде.'
    if ($j.SharePassword) { $sph = 'Пароль уже сохранён. Оставьте пустым, чтобы не менять.' }
    $rows.SharePass = Add-Row $grid 'Пароль сети' $tbSharePass $sph

    $chkDiff = New-Check 'Копировать только изменения' (Get-BoolOr $j.Differential $false)
    $numFullDays = New-Number 1 90 (Get-IntOr $j.FullEveryDays 7) 60
    $rows.Diff = Add-Row $grid 'Экономия места' (New-Line @($chkDiff, (New-Ctl Label @{ Text = 'полная копия раз в'; AutoSize = $true; Margin = (Pad 10 6 3 3) }), $numFullDays, (New-Ctl Label @{ Text = 'дн.'; AutoSize = $true; Margin = (Pad 3 6 3 3) }))) ' '

    # 1С: выгрузка .dt
    $rbIbFile = New-Ctl RadioButton @{ Text = 'Файловая (папка с файлом 1Cv8.1CD)'; AutoSize = $true }
    $rbIbSrv = New-Ctl RadioButton @{ Text = 'Серверная (на сервере 1С:Предприятия)'; AutoSize = $true; Margin = (Pad 14 3 3 3) }
    $rows.IbKind = Add-Row $grid 'Вид базы 1С' (New-Line @($rbIbFile, $rbIbSrv)) 'Файловая — база лежит в папке (файл 1Cv8.1CD). Серверная — база установлена на сервере 1С и доступна по имени.'
    $tbIbPath = New-TextBox 380 ([string]$j.BasePath)
    $btnIbBrowse = New-Button 'Обзор...'
    $rows.IbPath = Add-Row $grid 'Папка базы 1С' (New-Line @($tbIbPath, $btnIbBrowse)) 'Папка, где лежит 1Cv8.1CD, например \\PC-BUH\1CBases\Buh.'
    $tbIbSrv = New-TextBox 260 ([string]$j.Server)
    $rows.IbSrv = Add-Row $grid 'Сервер 1С' $tbIbSrv 'Имя сервера 1С, например SRV-1C (если порт не стандартный: SRV-1C:2541).'
    $tbIbRef = New-TextBox 260 ([string]$j.Ref)
    $rows.IbRef = Add-Row $grid 'Имя базы на сервере' $tbIbRef 'Как база называется в списке кластера 1С, например buh.'
    $tbUc = New-TextBox 200 ([string]$j.UnlockCode)
    $rows.IbUc = Add-Row $grid 'Код разрешения входа' $tbUc 'Необязательно. Нужен, только если сеансы в базе заблокированы с кодом (параметр /UC).'
    if ("$($j.BaseKind)" -eq 'Server') { $rbIbSrv.Checked = $true } else { $rbIbFile.Checked = $true }
    $rbModeDt = New-Ctl RadioButton @{ Text = 'Выгрузка .dt через конфигуратор (нужна платформа 1С)'; AutoSize = $true }
    $rbModeCopy = New-Ctl RadioButton @{ Text = 'Копия файла 1Cv8.1CD (быстро, платформа 1С не нужна)'; AutoSize = $true }
    $modePanel = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; AutoSize = $true; WrapContents = $false }
    $modePanel.Controls.AddRange(@($rbModeDt, $rbModeCopy))
    $rows.IbMode = Add-Row $grid 'Как копировать' $modePanel 'Копия файла: если в базе работают люди, программа сделает снимок диска (теневую копию Windows) - для этого её нужно запускать от имени администратора на компьютере, где лежит база. Выгрузка .dt надёжнее для переноса на другую версию 1С.'
    if ("$($j.OneCMode)" -eq 'copy') { $rbModeCopy.Checked = $true } else { $rbModeDt.Checked = $true }
    $chkKick = New-Check 'Перед копией отключить пользователей от базы' (Get-BoolOr $j.KickUsers $false)
    $numKickWait = New-Number 0 60 (Get-IntOr $j.KickWaitMin 5) 60
    $lblKickWarn = New-Ctl Label @{ Text = 'предупредить за'; AutoSize = $true; Margin = (Pad 10 6 3 3) }
    $lblKickMin = New-Ctl Label @{ Text = 'мин'; AutoSize = $true; Margin = (Pad 3 6 3 3) }
    $rows.Kick = Add-Row $grid 'Пользователи в базе' (New-Line @($chkKick, $lblKickWarn, $numKickWait, $lblKickMin)) 'Пользователи получат сообщение «Резервное копирование базы...», вход в базу блокируется, через указанное время оставшиеся сеансы завершаются. После копии блокировка снимается автоматически. Нужна служба администрирования 1С (RAS) на сервере.'
    $tbRas = New-TextBox 260 ([string]$j.RasServer)
    $rows.Ras = Add-Row $grid 'Служба RAS' $tbRas 'Пусто - сервер 1С, порт 1545. Запуск RAS на сервере: ras.exe cluster --service (см. README).'
    $tbClUserJ = New-TextBox 200 ([string]$j.ClusterUser)
    $tbClPassJ = New-PasswordBox
    $rows.ClAdm = Add-Row $grid 'Администратор кластера' (New-Line @($tbClUserJ, $tbClPassJ)) 'Логин и пароль администратора кластера 1С. Пусто - если администратор кластера не задан.'

    $help = New-Ctl GroupBox @{ Text = 'Что нужно настроить на компьютере с базой'; Dock = 'Top'; AutoSize = $true; Padding = (Pad 10 6 10 10); Margin = (Pad 10 6 10 10) }
    $helpLbl = New-Ctl Label @{ AutoSize = $true; MaximumSize = (Sz 760 0); Dock = 'Top'; ForeColor = $Script:C.Text; Font = $Script:FontHint }
    $help.Controls.Add($helpLbl)
    $helpWrap = New-Ctl Panel @{ Dock = 'Top'; AutoSize = $true; Padding = (Pad 10 4 14 10) }
    $helpWrap.Controls.Add($help)

    $scroll.Controls.Add($helpWrap)
    $scroll.Controls.Add($grid)

    $bottom = New-Ctl Panel @{ Dock = 'Bottom'; Height = 62; Padding = (Pad 10 8 10 8); BackColor = $Script:C.Header }
    $btnTest = New-Button 'Проверить подключение' 0 'accent'
    $leftB = New-Ctl FlowLayoutPanel @{ Dock = 'Left'; AutoSize = $true; WrapContents = $false }
    $leftB.Controls.Add($btnTest)
    $rightB = New-Ctl FlowLayoutPanel @{ Dock = 'Right'; AutoSize = $true; FlowDirection = 'RightToLeft'; WrapContents = $false }
    $btnCancel = New-Button 'Отмена'
    $btnOk = New-Button 'Сохранить'
    $btnOk.Font = $Script:FontBold
    $rightB.Controls.Add($btnCancel); $rightB.Controls.Add($btnOk)
    $bottom.Controls.Add($rightB); $bottom.Controls.Add($leftB)
    $f.Controls.Add($scroll); $f.Controls.Add($bottom)
    $f.CancelButton = $btnCancel

    $visible = @{
        Host = @('MySQL', 'PostgreSQL', 'MSSQL'); Instance = @('MSSQL'); Port = @('MySQL', 'PostgreSQL', 'MSSQL'); WinAuth = @('MSSQL')
        DbSsl = @('MySQL', 'PostgreSQL'); TrustCert = @('MSSQL')
        User = @('MySQL', 'PostgreSQL', 'MSSQL'); Pass = @('MySQL', 'PostgreSQL', 'MSSQL'); Dbs = @('MySQL', 'PostgreSQL', 'MSSQL'); Exclude = @('MySQL', 'PostgreSQL', 'MSSQL')
        Srv = @('MSSQL'); Share = @('MSSQL'); Source = @('File'); Masks = @('File'); Sub = @('File'); ShareUser = @('File'); SharePass = @('File')
        IbKind = @('OneC'); IbPath = @('OneC'); IbSrv = @('OneC'); IbRef = @('OneC'); IbUc = @('OneC')
        IbMode = @('OneC'); Kick = @('OneC', 'MySQL', 'PostgreSQL', 'MSSQL'); Ras = @('OneC'); ClAdm = @('OneC'); Diff = @('File', 'MSSQL')
    }
    $visible.User += 'OneC'; $visible.Pass += 'OneC'
    $typeKeys = @($Script:TypeInfo.Keys)

    $getType = { $typeKeys[[Math]::Max(0, $cbType.SelectedIndex)] }

    $applyType = {
        $t = & $getType
        $grid.SuspendLayout()
        foreach ($k in $visible.Keys) { Set-RowVisible $rows[$k] ($visible[$k] -contains $t) }
        if ($t -eq 'OneC') {
            Set-RowVisible $rows.IbPath $rbIbFile.Checked
            Set-RowVisible $rows.IbSrv $rbIbSrv.Checked
            Set-RowVisible $rows.IbRef $rbIbSrv.Checked
            Set-RowVisible $rows.IbMode $rbIbFile.Checked
            Set-RowVisible $rows.Kick $rbIbSrv.Checked
            Set-RowVisible $rows.Ras ($rbIbSrv.Checked -and $chkKick.Checked)
            Set-RowVisible $rows.ClAdm ($rbIbSrv.Checked -and $chkKick.Checked)
            $numKickWait.Enabled = $chkKick.Checked
            $lblKickWarn.Visible = $true; $lblKickMin.Visible = $true; $numKickWait.Visible = $true
            $rows.Kick.Hint.Text = 'Пользователи получат сообщение «Резервное копирование базы...», вход в базу блокируется, через указанное время оставшиеся сеансы завершаются. После копии блокировка снимается автоматически. Нужна служба администрирования 1С (RAS) на сервере.'
            $rows.User.Label.Text = 'Пользователь 1С'
            $rows.User.Hint.Text = 'Пользователь информационной базы с правами администратора. Пусто - если в базе нет пользователей.'
        } else {
            $rows.User.Label.Text = 'Пользователь базы'
            $rows.User.Hint.Text = 'Пользователь СУБД с правами на чтение (см. подсказку внизу окна).'
            $lblKickWarn.Visible = $false; $lblKickMin.Visible = $false; $numKickWait.Visible = $false
            $rows.Kick.Hint.Text = 'Программа завершит все соединения с выбранными базами перед началом копии и откроет вход сразу после создания бэкапа. Нужны права: MySQL - CONNECTION_ADMIN (8+) или SUPER; PostgreSQL - суперпользователь или роль pg_signal_backend; SQL Server - право изменять базу (db_owner). Если прав не хватит, в журнале будет предупреждение и копирование продолжится без отключения пользователей.'
        }
        $grid.ResumeLayout()
        $helpLbl.Text = $Script:TypeHelp[$t]
        $numFullDays.Enabled = $chkDiff.Checked
        if ($t -eq 'MSSQL') { $rows.Diff.Hint.Text = 'Раз в N дней - полная копия, в остальные дни - только изменения (DIFFERENTIAL): копии в разы меньше. Не включайте, если на сервере уже настроены свои полные бэкапы - программа это заметит и будет делать полные.' }
        else { $rows.Diff.Hint.Text = 'Раз в N дней - полная копия, в остальные дни копируются только изменившиеся файлы. Восстановление собирает полную копию и изменения автоматически.' }
        $def = $Script:TypeInfo[$t].Port
        $defaults = @($Script:TypeInfo.Values | ForEach-Object { $_.Port })
        if ($defaults -contains [int]$numPort.Value) { $numPort.Value = $def }
        switch ($t) {
            'MySQL' { $rows.Port.Hint.Text = 'Обычно 3306.' }
            'PostgreSQL' { $rows.Port.Hint.Text = 'Обычно 5432.' }
            'MSSQL' { $rows.Port.Hint.Text = '0 - определить автоматически (1433 или через SQL Browser для именованного экземпляра).' }
        }
        & $applyAuth
    }
    $applyAuth = {
        $t = & $getType
        $sqlLogin = -not ($t -eq 'MSSQL' -and $chkWin.Checked)
        $tbUser.Enabled = $sqlLogin; $tbPass.Enabled = $sqlLogin
    }
    $applyDbs = { $tbDbs.Enabled = $rbList.Checked; $tbExclude.Enabled = $rbAll.Checked }

    # начальные значения
    # Неизвестный тип не подменяем молча на MySQL: просим выбрать тип вручную
    $tIdx = $typeKeys.IndexOf([string]$j.Type)
    if ($tIdx -lt 0 -and [string]$j.Type) {
        Show-Msg "У задания «$($j.Name)» неизвестный тип «$($j.Type)».`n`nВыберите правильный тип в поле «Что копируем». После этого задание можно включить." 'Warning' 'OK' $f
    }
    $cbType.SelectedIndex = $tIdx
    $p0 = Get-IntOr $j.Port -1
    if ($p0 -lt 0 -and $cbType.SelectedIndex -ge 0) { $p0 = $Script:TypeInfo[$typeKeys[$cbType.SelectedIndex]].Port }
    if ($p0 -lt 0) { $p0 = 0 }
    $numPort.Value = $p0
    $dbs = @($j.Databases | Where-Object { $_ })
    if ($dbs.Count -eq 0 -or $dbs -contains '*') { $rbAll.Checked = $true } else { $rbList.Checked = $true; $tbDbs.Text = $dbs -join ', ' }
    & $applyType
    & $applyDbs

    $cbType.Add_SelectedIndexChanged({ & $applyType })
    $rbIbFile.Add_CheckedChanged({ & $applyType })
    $chkKick.Add_CheckedChanged({ & $applyType })
    $chkDiff.Add_CheckedChanged({ $numFullDays.Enabled = $chkDiff.Checked })
    $btnIbBrowse.Add_Click({
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = 'Выберите папку файловой базы 1С (где лежит 1Cv8.1CD)'
            if ($tbIbPath.Text -and (Test-Path -LiteralPath $tbIbPath.Text)) { $dlg.SelectedPath = $tbIbPath.Text }
            if ($dlg.ShowDialog($f) -eq 'OK') { $tbIbPath.Text = $dlg.SelectedPath }
        })
    $chkWin.Add_CheckedChanged({ & $applyAuth })
    $rbAll.Add_CheckedChanged({ & $applyDbs })
    $rbList.Add_CheckedChanged({ & $applyDbs })
    $chkShow.Add_CheckedChanged({ $tbPass.UseSystemPasswordChar = -not $chkShow.Checked })
    $btnBrowse.Add_Click({
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = 'Выберите папку с базой (можно сетевую: Сеть -> компьютер -> папка)'
            if ($tbSource.Text -and (Test-Path -LiteralPath $tbSource.Text)) { $dlg.SelectedPath = $tbSource.Text }
            if ($dlg.ShowDialog($f) -eq 'OK') { $tbSource.Text = $dlg.SelectedPath }
        })

    # Сборка и проверка введённого
    $build = {
        param([bool]$ForTest)
        $ep.Clear()
        $problems = New-Object System.Collections.Generic.List[string]
        $t = & $getType
        $name = $tbName.Text.Trim()
        $bad = { param($ctl, [string]$msg) $ep.SetError($ctl, $msg); $problems.Add($msg) }
        if (-not $name) { & $bad $tbName 'Введите название задания.' }
        elseif (-not $ForTest) {
            foreach ($other in $Script:Config.Jobs) {
                if ([string]$other.Name -eq $name -and $name -ne $origName) { & $bad $tbName "Задание с названием «$name» уже есть." }
            }
        }
        if ($t -eq 'OneC') {
            if ($rbIbFile.Checked -and -not $tbIbPath.Text.Trim()) { & $bad $tbIbPath 'Укажите папку файловой базы 1С.' }
            if ($rbIbSrv.Checked -and -not $tbIbSrv.Text.Trim()) { & $bad $tbIbSrv 'Укажите имя сервера 1С.' }
            if ($rbIbSrv.Checked -and -not $tbIbRef.Text.Trim()) { & $bad $tbIbRef 'Укажите имя базы на сервере 1С.' }
        } elseif ($t -ne 'File') {
            if (-not $tbHost.Text.Trim()) { & $bad $tbHost 'Укажите имя или IP-адрес компьютера с базой.' }
            elseif ($tbHost.Text.Trim() -match '[\s\\/]') { & $bad $tbHost 'Имя компьютера не должно содержать пробелы и косые черты. Экземпляр SQL укажите в отдельном поле.' }
            if ($tbUser.Enabled -and -not $tbUser.Text.Trim()) { & $bad $tbUser 'Укажите пользователя базы данных.' }
            if ($rbList.Checked -and (Split-List $tbDbs.Text).Count -eq 0) { & $bad $tbDbs 'Перечислите базы через запятую или выберите «Все базы».' }
        }
        if ($t -eq 'MSSQL') {
            $srv = $tbSrv.Text.Trim(); $sh = $tbShare.Text.Trim()
            if (-not $srv) { & $bad $tbSrv 'Укажите папку на сервере, куда SQL Server сохранит файл .bak.' }
            elseif (-not $sh -and -not $srv.StartsWith('\\') -and -not (Test-LocalHostName $tbHost.Text.Trim())) {
                & $bad $tbShare 'Сервер SQL на другом компьютере: укажите сетевой путь к этой папке, например \\SRV-SQL\SQLBackup.'
            }
        }
        if ($t -eq 'File' -and -not $tbSource.Text.Trim()) { & $bad $tbSource 'Укажите папку с базой.' }
        if ($problems.Count -gt 0) {
            Show-Msg ("Проверьте поля, отмеченные значком:`n`n- " + ($problems -join "`n- ")) 'Warning' 'OK' $f
            return $null
        }

        $o = Copy-Dict $j
        $known = @('Host', 'Port', 'Instance', 'UseWindowsAuth', 'UseSsl', 'TrustServerCertificate', 'User', 'Password', 'Databases', 'ServerBackupPath', 'ShareBackupPath', 'SourcePath', 'Include', 'Recurse', 'ShareUser', 'SharePassword', 'BaseKind', 'BasePath', 'Server', 'Ref', 'UnlockCode', 'OneCMode', 'KickUsers', 'KickWaitMin', 'RasServer', 'ClusterUser', 'ClusterPassword', 'Differential', 'FullEveryDays')
        foreach ($k in $known) { if ($o.Contains($k)) { $o.Remove($k) } }
        $o['Name'] = $name
        $o['Type'] = $t
        $o['Enabled'] = $chkEnabled.Checked
        if ($t -eq 'OneC') {
            if ($o.Contains('Exclude')) { $o.Remove('Exclude') }
            if ($rbIbSrv.Checked) { $o['BaseKind'] = 'Server'; $o['Server'] = $tbIbSrv.Text.Trim(); $o['Ref'] = $tbIbRef.Text.Trim() }
            else { $o['BaseKind'] = 'File'; $o['BasePath'] = $tbIbPath.Text.Trim() }
            $o['User'] = $tbUser.Text.Trim()
            if ($tbPass.Text) { $o['Password'] = Protect-Secret $tbPass.Text } elseif ($j.Password) { $o['Password'] = $j.Password } else { $o['Password'] = '' }
            if ($tbUc.Text.Trim()) { $o['UnlockCode'] = $tbUc.Text.Trim() }
            if ($rbIbFile.Checked) { $o['OneCMode'] = $(if ($rbModeCopy.Checked) { 'copy' } else { 'dt' }) }
            elseif ($chkKick.Checked) {
                $o['KickUsers'] = $true
                $o['KickWaitMin'] = [int]$numKickWait.Value
                if ($tbRas.Text.Trim()) { $o['RasServer'] = $tbRas.Text.Trim() }
                if ($tbClUserJ.Text.Trim()) {
                    $o['ClusterUser'] = $tbClUserJ.Text.Trim()
                    if ($tbClPassJ.Text) { $o['ClusterPassword'] = Protect-Secret $tbClPassJ.Text } elseif ($j.ClusterPassword) { $o['ClusterPassword'] = $j.ClusterPassword }
                }
            }
        } elseif ($t -ne 'File') {
            $o['Host'] = $tbHost.Text.Trim()
            if ([int]$numPort.Value -gt 0) { $o['Port'] = [int]$numPort.Value }
            if ($tbUser.Enabled) {
                $o['User'] = $tbUser.Text.Trim()
                if ($tbPass.Text) { $o['Password'] = Protect-Secret $tbPass.Text } elseif ($j.Password) { $o['Password'] = $j.Password } else { $o['Password'] = '' }
            }
            if ($o.Contains('Exclude')) { $o.Remove('Exclude') }
            if ($rbAll.Checked) { $o['Databases'] = @('*'); $o['Exclude'] = @(Split-List $tbExclude.Text) }
            else { $o['Databases'] = @(Split-List $tbDbs.Text); $o['Exclude'] = @() }
            if ($chkKick.Checked) { $o['KickUsers'] = $true }
        }
        if ($t -in @('MySQL', 'PostgreSQL')) { $o['UseSsl'] = $chkDbSsl.Checked }
        if ($t -eq 'MSSQL') {
            if ($tbInstance.Text.Trim()) { $o['Instance'] = $tbInstance.Text.Trim() }
            $o['UseWindowsAuth'] = $chkWin.Checked
            $o['TrustServerCertificate'] = $chkTrustCert.Checked
            $o['ServerBackupPath'] = $tbSrv.Text.Trim()
            if ($tbShare.Text.Trim()) { $o['ShareBackupPath'] = $tbShare.Text.Trim() }
        }
        if (($t -eq 'File' -or $t -eq 'MSSQL') -and $chkDiff.Checked) { $o['Differential'] = $true; $o['FullEveryDays'] = [int]$numFullDays.Value }
        if ($t -eq 'File') {
            $o['SourcePath'] = $tbSource.Text.Trim()
            $masks = @(Split-List $tbMasks.Text)
            if ($masks.Count -eq 0) { $masks = @('*') }
            $o['Include'] = $masks
            $o['Recurse'] = $chkSub.Checked
            if ($tbShareUser.Text.Trim()) {
                $o['ShareUser'] = $tbShareUser.Text.Trim()
                if ($tbSharePass.Text) { $o['SharePassword'] = Protect-Secret $tbSharePass.Text } elseif ($j.SharePassword) { $o['SharePassword'] = $j.SharePassword }
            }
        }
        return $o
    }

    $btnOk.Add_Click({
            if ($cbType.SelectedIndex -lt 0) {
                Show-Msg 'Выберите тип базы в поле «Что копируем»: сейчас тип не выбран.' 'Warning' 'OK' $f
                return
            }
            $o = & $build $false
            if ($o) { $result.Job = $o; $f.DialogResult = 'OK'; $f.Close() }
        })
    $btnTest.Add_Click({
            $o = & $build $true
            if (-not $o) { return }
            Read-AllTabs
            $tmpCfg = Copy-Dict $Script:Config
            $o['Enabled'] = $true
            $tmpCfg['Jobs'] = @($o)
            $tmpPath = Join-Path ([System.IO.Path]::GetTempPath()) ("dbbk_test_{0}.json" -f [guid]::NewGuid().ToString('N'))
            [System.IO.File]::WriteAllText($tmpPath, (ConvertTo-Json -InputObject $tmpCfg -Depth 10), $Script:Utf8Bom)
            try {
                [void](Invoke-BackendUi -ExtraArgs @('-TestOnly', '-SkipFtp', '-JobName', $o.Name) -Title "Проверка подключения: $($o.Name)" -IsTest $true -CfgPath $tmpPath -Owner $f -ShotName "$ShotName.test")
            } finally { Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue }
        })

    if ($Script:SelfTest) {
        $f.Show()
        Save-Shot $f $ShotName
        if ($isNew) {
            # проверка подсказок об ошибках
            [void](& $build $false)
            Save-Shot $f "$ShotName.validation"
        } else {
            $r = & $build $false
            $Script:SelfTestLog.Add("[EDITOR] $ShotName build=" + $(if ($r) { (ConvertTo-Json -InputObject $r -Compress -Depth 5) } else { 'null' }))
        }
        $f.Close(); $f.Dispose()
        return $null
    }
    [void]$f.ShowDialog($Owner)
    $f.Dispose()
    return $result.Job
}

# ---------------------------------------------------------------------------
# Планировщик заданий Windows
# ---------------------------------------------------------------------------
$Script:DayNames = [ordered]@{ Monday = 'Пн'; Tuesday = 'Вт'; Wednesday = 'Ср'; Thursday = 'Чт'; Friday = 'Пт'; Saturday = 'Сб'; Sunday = 'Вс' }

$Script:TaskCache = $null
$Script:TaskCacheAt = [datetime]::MinValue
function Clear-TaskCache { $Script:TaskCache = $null; $Script:TaskCacheAt = [datetime]::MinValue }

# Опрос Планировщика через CIM медленный (0,5-2 с), поэтому результат помнится 30 секунд.
# -Fresh - прочитать состояние повторно (раздел «Расписание»); кэш сбрасывается при изменении задачи.
function Get-TaskState([switch]$Fresh) {
    if (-not $Fresh -and $Script:TaskCacheAt -gt [datetime]::MinValue -and ((Get-Date) - $Script:TaskCacheAt).TotalSeconds -lt 30) { return $Script:TaskCache }
    $res = $null
    try {
        $t = Get-ScheduledTask -TaskName $Script:TaskName -ErrorAction Stop
        $i = $t | Get-ScheduledTaskInfo
        $res = [pscustomobject]@{ Task = $t; Info = $i }
    } catch { $res = $null }
    $Script:TaskCache = $res; $Script:TaskCacheAt = Get-Date
    return $res
}

function Get-ResultText($code) {
    switch ([int64]$code) {
        0 { return 'успешно' }
        1 { return 'с предупреждениями' }
        2 { return 'с ошибками' }
        3 { return 'критическая ошибка' }
        267009 { return 'выполняется сейчас' }
        267011 { return 'ещё не запускалась' }
        default { return ('код {0} (0x{0:X})' -f [int64]$code) }
    }
}

function Get-ScheduleSummary {
    $st = Get-TaskState
    if (-not $st) { return @{ Text = 'Автоматический бэкап: не настроен'; Color = $Script:C.Amber } }
    $s = $Script:Config.Schedule
    $when = if (Get-BoolOr $s.Daily $true) { 'ежедневно' } else { (@($s.Days) | ForEach-Object { $Script:DayNames[$_] }) -join ', ' }
    $txt = "Автоматический бэкап: $when в $($s.Time)"
    if ($st.Task.State -eq 'Disabled') { return @{ Text = "$txt (задача отключена в Планировщике)"; Color = $Script:C.Amber } }
    return @{ Text = $txt; Color = $Script:C.Green }
}

function Register-BackupTask {
    Clear-TaskCache
    $s = $Script:Config.Schedule
    $at = [datetime]::ParseExact([string]$s.Time, 'HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $arg = '-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -ConfigPath "{1}"' -f $Script:Backend, $Script:ConfigPath
    $action = New-ScheduledTaskAction -Execute $psExe -Argument $arg -WorkingDirectory $PSScriptRoot
    if (Get-BoolOr $s.Daily $true) { $trigger = New-ScheduledTaskTrigger -Daily -At $at }
    else {
        $days = @($s.Days)
        if ($days.Count -eq 0) { throw 'Выберите хотя бы один день недели.' }
        $trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $days -At $at
    }
    $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 12) -MultipleInstances IgnoreNew
    $user = "$env:USERDOMAIN\$env:USERNAME"
    $desc = "Создано программой «$($Script:AppTitle)». Скрипт: $($Script:Backend)"
    if (Get-BoolOr $s.LoggedOff $false) {
        $cred = Get-Credential -UserName $user -Message "Введите пароль Windows для $user.`nОн нужен, чтобы бэкап выполнялся, даже когда вы не вошли в систему."
        if (-not $cred) { return $false }
        Register-ScheduledTask -TaskName $Script:TaskName -Description $desc -Action $action -Trigger $trigger -Settings $settings `
            -User $cred.UserName -Password $cred.GetNetworkCredential().Password -RunLevel Limited -Force | Out-Null
    } else {
        $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
        Register-ScheduledTask -TaskName $Script:TaskName -Description $desc -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force | Out-Null
    }
    Clear-TaskCache
    return $true
}

$Script:WatchTaskName = "$($Script:TaskName) - контроль"
$Script:VerifyTaskName = "$($Script:TaskName) - проверка"
$Script:SummaryTaskName = "$($Script:TaskName) - сводка"
function Sync-ExtraTask([string]$Name, [bool]$Need, [string]$Switch, $Trigger, [string]$Desc, [int]$LimitMin = 30) {
    $ex = $null
    try { $ex = Get-ScheduledTask -TaskName $Name -ErrorAction Stop } catch { }
    if ($Need -and -not $ex) {
        $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $arg = '-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -ConfigPath "{1}" {2}' -f $Script:Backend, $Script:ConfigPath, $Switch
        $action = New-ScheduledTaskAction -Execute $psExe -Argument $arg -WorkingDirectory $PSScriptRoot
        $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes $LimitMin) -MultipleInstances IgnoreNew
        $principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
        Register-ScheduledTask -TaskName $Name -Description "Создано программой «$($Script:AppTitle)»: $Desc" -Action $action -Trigger $Trigger -Settings $settings -Principal $principal -Force | Out-Null
    } elseif (-not $Need -and $ex) {
        Unregister-ScheduledTask -TaskName $Name -Confirm:$false
    }
}
function Get-TrayLinkPath { Join-Path ([Environment]::GetFolderPath('Startup')) "$($Script:AppTitle) - значок.lnk" }
function Get-LegacyTrayLinkPath {
    # Старое имя создавалось в версиях до переименования в «Бэкаппер БД».
    Join-Path ([Environment]::GetFolderPath('Startup')) 'Резервное копирование баз данных - значок.lnk'
}
function Sync-TrayIcon {
    $lnk = Get-TrayLinkPath
    $legacy = Get-LegacyTrayLinkPath
    $need = Get-BoolOr $Script:Config.Tray $false
    $trayScript = Join-Path $PSScriptRoot 'BackupTray.ps1'
    $startup = [Environment]::GetFolderPath('Startup')

    # Удаляем ярлык старого бренда, который после обновления мог остаться в Startup
    # и ссылаться на прежнюю папку приложения. Не трогаем одноимённые посторонние ярлыки.
    if ($legacy -ne $lnk -and (Test-Path -LiteralPath $legacy)) {
        try {
            $shLegacy = New-Object -ComObject WScript.Shell
            $oldShortcut = $shLegacy.CreateShortcut($legacy)
            if ([string]$oldShortcut.Arguments -match '(?i)BackupTray\.ps1') {
                Remove-Item -LiteralPath $legacy -Force -ErrorAction SilentlyContinue
            }
        } catch { }
    }

    if ($need -and (Test-Path -LiteralPath $trayScript)) {
        if (-not (Test-Path -LiteralPath $startup)) { New-Item -ItemType Directory -Path $startup -Force | Out-Null }
        $sh = New-Object -ComObject WScript.Shell
        $target = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $args = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -ConfigPath "{1}"' -f $trayScript, $Script:ConfigPath
        $refresh = $true
        if (Test-Path -LiteralPath $lnk) {
            try {
                $current = $sh.CreateShortcut($lnk)
                $refresh = -not (
                    ([string]$current.TargetPath -ieq $target) -and
                    ([string]$current.Arguments -ceq $args) -and
                    ([string]$current.WorkingDirectory -ieq $PSScriptRoot)
                )
            } catch { $refresh = $true }
        }
        if ($refresh) {
            # Создаём временный ярлык и атомарно заменяем старый, чтобы не оставить
            # битую ссылку при неудачном создании ярлыка или обновлении пути программы.
            $tmpLnk = Join-Path $env:TEMP ('dbbk_{0}.lnk' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
            try {
                $s = $sh.CreateShortcut($tmpLnk)
                $s.TargetPath = $target
                $s.Arguments = $args
                $s.WorkingDirectory = $PSScriptRoot
                $appIconPath = Join-Path $PSScriptRoot 'assets\Backupper.ico'
                if (Test-Path -LiteralPath $appIconPath) { $s.IconLocation = $appIconPath + ',0' }
                $s.Save()
                Move-Item -LiteralPath $tmpLnk -Destination $lnk -Force
                if (-not $Script:SelfTest) { Start-Process -FilePath $target -ArgumentList $args -WorkingDirectory $PSScriptRoot -WindowStyle Hidden }
            } finally {
                if (Test-Path -LiteralPath $tmpLnk) { Remove-Item -LiteralPath $tmpLnk -Force -ErrorAction SilentlyContinue }
            }
        }
    } elseif (-not $need) {
        foreach ($shortcut in @($lnk, $legacy)) {
            if ($shortcut -and (Test-Path -LiteralPath $shortcut)) {
                Remove-Item -LiteralPath $shortcut -Force -ErrorAction SilentlyContinue
            }
        }
    }
}
function Sync-WatchdogTask {
    # Дополнительные задачи Планировщика: контроль «давно не было копий», плановая проверка копий, недельная сводка
    if ($Script:SelfTest -and -not $Script:SelfTestWatch) { return }
    $n = $Script:Config.Notify
    $notifyOn = (Get-BoolOr $n.Telegram.Enabled $false) -or (Get-BoolOr $n.Email.Enabled $false)
    $hasJobs = @($Script:Config.Jobs).Count -gt 0
    try {
        Sync-ExtraTask $Script:WatchTaskName ((Get-BoolOr $n.StaleCheck $true) -and $notifyOn -and $hasJobs) '-CheckStale' (New-ScheduledTaskTrigger -Daily -At ([datetime]::Today.AddHours(12))) 'предупреждает, если давно не было свежих копий.'
    } catch { }
    try {
        Sync-ExtraTask $Script:VerifyTaskName ((Get-BoolOr $Script:Config.VerifyWeekly $false) -and $hasJobs) '-VerifyLatest' (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Sunday -At ([datetime]::Today.AddHours(5))) 'раз в неделю проверяет, что из последних копий можно восстановиться.' 720
    } catch { }
    try {
        Sync-ExtraTask $Script:SummaryTaskName ((Get-BoolOr $Script:Config.WeeklySummary $false) -and $notifyOn -and $hasJobs) '-WeeklyReport' (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At ([datetime]::Today.AddHours(9))) 'присылает сводку бэкапов за неделю.'
    } catch { }
    try { Sync-TrayIcon } catch { if ($Script:SelfTest) { $Script:SelfTestLog.Add("[TRAY-ERR] $($_.Exception.Message)") } }
}
# ---------------------------------------------------------------------------
# Поиск баз данных в локальной сети
# ---------------------------------------------------------------------------
$Script:ScanPorts = [ordered]@{ 3306 = 'MySQL/MariaDB'; 5432 = 'PostgreSQL'; 1433 = 'SQL Server'; 1541 = 'Сервер 1С'; 445 = 'Общие папки' }
$Script:ScanPortNames = @{ 3306 = 'MySQL/MariaDB'; 5432 = 'PostgreSQL'; 1433 = 'SQL Server'; 1541 = 'Сервер 1С'; 445 = 'Общие папки' }

function Get-LocalRange {
    try {
        foreach ($ni in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
            if ($ni.OperationalStatus -ne 'Up' -or $ni.NetworkInterfaceType -eq 'Loopback') { continue }
            $props = $ni.GetIPProperties()
            if (@($props.GatewayAddresses).Count -eq 0) { continue }
            foreach ($ua in $props.UnicastAddresses) {
                if ($ua.Address.AddressFamily -eq 'InterNetwork' -and -not $ua.Address.ToString().StartsWith('169.254')) {
                    $p = $ua.Address.ToString().Split('.')
                    return "$($p[0]).$($p[1]).$($p[2]).1-254"
                }
            }
        }
    } catch { }
    return '192.168.1.1-254'
}

function Expand-IpRange([string]$Text) {
    $res = New-Object System.Collections.Generic.List[string]
    foreach ($part in ($Text -split '[,;\s]+' | Where-Object { $_ })) {
        if ($part -match '^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})(-(\d{1,3}))?$') {
            $a = [int]$Matches[4]; $b = $a
            if ($Matches[6]) { $b = [int]$Matches[6] }
            if ($b -lt $a -or $b -gt 255) { throw "Неверный диапазон: $part" }
            for ($i = $a; $i -le $b; $i++) { $res.Add("$($Matches[1]).$($Matches[2]).$($Matches[3]).$i") }
        } elseif ($part -match '^[\w\.\-]+$') { $res.Add($part) }
        else { throw "Не понимаю адрес: $part. Пример: 192.168.1.1-254" }
    }
    if ($res.Count -gt 4096) { throw 'Слишком много адресов (больше 4096). Сузьте диапазон.' }
    return , $res
}

function Show-NetScanDialog {
    param([ValidateSet('Db', 'Ftp')][string]$Mode = 'Db')
    # Один каркас для двух поисков: базы (порты $Script:ScanPorts, кнопка
    # «Добавить задание») и FTP (порт 21, приветствие, возврат адреса) —
    # окно, поле диапазона, кнопка «Искать» и цикл проверки общие для обоих.
    $isFtp = ($Mode -eq 'Ftp')
    if ($isFtp) {
        $Script:FtpScanResult = $null
        $f = New-Ctl Form @{ Text = 'Поиск FTP-серверов в сети'; Size = (Sz 780 480); MinimumSize = (Sz 640 360); StartPosition = 'CenterParent'; Font = $Script:FontMain; ShowInTaskbar = $false; MinimizeBox = $false }
        $lblText = 'Порт 21 (FTP). Для открытого сервера читается приветствие «220» — так видно, что это именно FTP-сервер.'
        $cols = @(@('Адрес', 130), @('Имя компьютера', 230), @('Порт', 60), @('Приветствие сервера', 300))
        $hintText = 'Ищется только порт 21 в указанном диапазоне. После выбора адрес и порт подставятся в настройки FTP — останется ввести логин и пароль.'
        $actionText = 'Использовать выбранный'
    }
    else {
        $f = New-Ctl Form @{ Text = 'Поиск баз данных в сети'; Size = (Sz 860 560); MinimumSize = (Sz 700 420); StartPosition = 'CenterParent'; Font = $Script:FontMain; ShowInTaskbar = $false; MinimizeBox = $false }
        $lblText = 'Порты: MySQL 3306, PostgreSQL 5432, SQL Server 1433, 1С 1541, SMB 445.'
        $cols = @(@('Адрес', 120), @('Имя компьютера', 220), @('Порт', 70), @('Что найдено', 200))
        $hintText = 'Проверяются открытые порты. Для подключения к базе отдельно нужны логин и пароль. Пример диапазона: 192.168.1.1-254.'
        $actionText = 'Добавить задание для выбранного...'
    }
    # Поле диапазона и кнопка находятся в первой строке, пояснение — отдельно.
    # Длинный текст больше не выталкивает кнопку за край на узких окнах.
    $top = New-Ctl TableLayoutPanel @{ Dock = 'Top'; Height = 84; ColumnCount = 1; RowCount = 2; Padding = (Pad 8 6 8 4) }
    [void]$top.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$top.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 46)))
    [void]$top.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $topRow = New-Ctl FlowLayoutPanel @{ Dock = 'Fill'; WrapContents = $true; FlowDirection = 'LeftToRight'; Margin = (Pad 0 0 0 0) }
    $tbRange = New-TextBox 260 (Get-LocalRange)
    $btnGo = New-Button 'Искать' 0 'accent'
    $lblSt = New-Ctl Label @{ Dock = 'Fill'; AutoSize = $false; AutoEllipsis = $true; Margin = (Pad 3 2 3 0); ForeColor = $Script:C.Gray; Text = $lblText }
    $topRow.Controls.AddRange(@((New-Ctl Label @{ Text = 'Адреса:'; AutoSize = $true; Margin = (Pad 3 8 3 3) }), $tbRange, $btnGo))
    $top.Controls.Add($topRow, 0, 0); $top.Controls.Add($lblSt, 0, 1)
    $lv = New-Ctl ListView @{ Dock = 'Fill'; View = 'Details'; FullRowSelect = $true; GridLines = $true; MultiSelect = $false; HideSelection = $false }
    foreach ($c in $cols) { [void]$lv.Columns.Add($c[0], $c[1]) }
    Initialize-ListViewTheme $lv
    $bottom = New-Ctl FlowLayoutPanel @{ Dock = 'Bottom'; Height = 58; FlowDirection = 'RightToLeft'; Padding = (Pad 8 6 8 0) }
    $btnClose = New-Button 'Закрыть'
    $btnAct = New-Button $actionText 0 'primary'
    $btnAct.Enabled = $false
    $bottom.Controls.AddRange(@($btnClose, $btnAct))
    $hint = New-Ctl Label @{ Dock = 'Bottom'; Height = 44; AutoEllipsis = $true; ForeColor = $Script:C.Gray; Text = $hintText }
    $f.Controls.Add($lv); $f.Controls.Add($hint); $f.Controls.Add($bottom); $f.Controls.Add($top)
    $f.CancelButton = $btnClose
    $btnClose.Add_Click({ $f.Close() })
    $lv.Add_SelectedIndexChanged({ $btnAct.Enabled = ($lv.SelectedItems.Count -gt 0) })
    $state = @{ Busy = $false; Cancel = $false }
    $f.Add_FormClosing({ $state.Cancel = $true })
    if ($isFtp) {
        $btnAct.Add_Click({
                $sel = $lv.SelectedItems
                if ($sel.Count -eq 0) { return }
                $row = $sel[0].Tag
                if (-not $row) { return }
                $Script:FtpScanResult = @{ Host = [string]$row.Ip; Port = [int]$row.Port }
                $f.Close()
            })
    }
    else {
        $addJob = {
            if ($lv.SelectedItems.Count -eq 0) { return }
            $t = $lv.SelectedItems[0].Tag
            $h = $t.Ip
            if ($t.Name -and $t.Name -notmatch '^\d') { $h = ($t.Name -split '\.')[0] }
            $tpl = switch ($t.Port) {
                3306 { @{ Type = 'MySQL'; Host = $h; Port = 3306 } }
                5432 { @{ Type = 'PostgreSQL'; Host = $h; Port = 5432 } }
                1433 { @{ Type = 'MSSQL'; Host = $h } }
                1541 { @{ Type = 'OneC'; BaseKind = 'Server'; Server = $h } }
                default { @{ Type = 'File'; SourcePath = "\\$h\" } }
            }
            $f.Hide()
            $j = Show-JobEditor -Job $null -Owner $main -Template $tpl
            if ($j) {
                [void]$Script:Config.Jobs.Add($j)
                $saved = Save-Config -Quiet
                Update-Header
                Update-Overview
                if ($saved) { Set-Status "Сервер «$h» добавлен в главный список баз. Проверьте подключение выбранной строки." $Script:C.Green }
                else { Set-Status 'Задание создано, но настройки не удалось сохранить. Проверьте права на файл конфигурации.' $Script:C.Red }
                $f.Close()
            }
            else { $f.Show() }
        }
        $btnAct.Add_Click($addJob)
        $lv.Add_DoubleClick($addJob)
    }
    $runScan = {
        if ($state.Busy) { $state.Cancel = $true; return }
        try { $ips = Expand-IpRange $tbRange.Text } catch { Show-Msg $_.Exception.Message 'Warning' 'OK' $f; return }
        $state.Busy = $true; $state.Cancel = $false
        $btnGo.Text = 'Остановить'
        $lv.Items.Clear()
        if ($isFtp) { $btnAct.Enabled = $false }
        $targets = New-Object System.Collections.Generic.List[object]
        if ($isFtp) {
            foreach ($ip in $ips) { $targets.Add(@($ip, 21)) }
        }
        else {
            foreach ($ip in $ips) { foreach ($port in $Script:ScanPorts.Keys) { $targets.Add(@($ip, [int]$port)) } }
        }
        $batch = 200; $done = 0; $found = 0
        for ($s = 0; $s -lt $targets.Count -and -not $state.Cancel; $s += $batch) {
            $pend = @()
            foreach ($t in $targets.GetRange($s, [Math]::Min($batch, $targets.Count - $s))) {
                $c = New-Object System.Net.Sockets.TcpClient
                $task = $null
                try { $task = $c.ConnectAsync($t[0], $t[1]) } catch { }
                $pend += , @($t[0], $t[1], $c, $task)
            }
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            while ($sw.ElapsedMilliseconds -lt 600) {
                [System.Windows.Forms.Application]::DoEvents()
                if (@($pend | Where-Object { $_[3] -and -not $_[3].IsCompleted }).Count -eq 0) { break }
                Start-Sleep -Milliseconds 30
            }
            foreach ($p in $pend) {
                $ok = $false
                try { $ok = ($p[3] -and $p[3].IsCompleted -and -not $p[3].IsFaulted -and $p[2].Connected) } catch { }
                if ($isFtp) {
                    if (-not $ok) { try { $p[2].Close() } catch { }; continue }
                    # Порт открыт: читаем приветствие (FTP отвечает «220 ...» сразу),
                    # затем закрываем соединение — настройки сервера не меняются.
                    $banner = ''
                    try {
                        $p[2].ReceiveTimeout = 2000
                        $stream = $p[2].GetStream()
                        $buf = New-Object byte[] 256
                        $n = $stream.Read($buf, 0, $buf.Length)
                        if ($n -gt 0) {
                            $banner = ([System.Text.Encoding]::ASCII.GetString($buf, 0, $n) -split "`r?`n")[0].Trim()
                            if ($banner.Length -gt 80) { $banner = $banner.Substring(0, 80) }
                        }
                    } catch { $banner = '' }
                    try { $p[2].Close() } catch { }
                    $found++
                    $name = ''
                    try { $name = [System.Net.Dns]::GetHostEntry($p[0]).HostName } catch { }
                    $it = New-Object System.Windows.Forms.ListViewItem([string]$p[0])
                    [void]$it.SubItems.Add($name)
                    [void]$it.SubItems.Add([string]$p[1])
                    [void]$it.SubItems.Add($banner)
                    $it.Tag = [pscustomobject]@{ Ip = [string]$p[0]; Port = [int]$p[1] }
                    [void]$lv.Items.Add($it)
                }
                else {
                    try { $p[2].Close() } catch { }
                    if ($ok) {
                        $found++
                        $name = ''
                        try { $name = [System.Net.Dns]::GetHostEntry($p[0]).HostName } catch { }
                        $it = New-Object System.Windows.Forms.ListViewItem([string]$p[0])
                        [void]$it.SubItems.Add($name)
                        [void]$it.SubItems.Add([string]$p[1])
                        [void]$it.SubItems.Add([string]$Script:ScanPortNames[[int]$p[1]])
                        $it.Tag = [pscustomobject]@{ Ip = [string]$p[0]; Name = $name; Port = [int]$p[1] }
                        [void]$lv.Items.Add($it)
                    }
                }
            }
            $done += $pend.Count
            if ($isFtp) { $lblSt.Text = "Проверено адресов: $done из $($ips.Count), найдено FTP-серверов: $found" }
            else { $lblSt.Text = "Проверено адресов: $([Math]::Floor($done / $Script:ScanPorts.Count)) из $($ips.Count), найдено служб: $found" }
            [System.Windows.Forms.Application]::DoEvents()
        }
        if ($isFtp) {
            Set-ListViewBanding $lv
            if ($state.Cancel) { $lblSt.Text += ' (остановлено)' }
            elseif ($found -eq 0) { $lblSt.Text = 'Готово. FTP-серверы (порт 21) не найдены. Проверьте диапазон или введите адрес вручную.' }
            else { $lblSt.Text = "Готово. Найдено FTP-серверов: $found. Выберите строку и нажмите «Использовать выбранный»." }
        }
        else {
            if ($state.Cancel) { $lblSt.Text += ' (остановлено)' } else { $lblSt.Text = "Готово. Проверено адресов: $($ips.Count), найдено служб: $found" + $(if ($found -eq 0) { '. Если сервер точно есть - возможно, порт закрыт брандмауэром.' } else { '' }) }
            Set-ListViewBanding $lv
            $Script:SelfTestLog.Add("[SCAN] range='$($tbRange.Text)' found=$found items=$((@($lv.Items | ForEach-Object { $_.Text + ':' + $_.SubItems[2].Text })) -join ',')")
        }
        $state.Busy = $false
        $btnGo.Text = 'Искать'
    }
    $btnGo.Add_Click($runScan)
    if ($Script:SelfTest -and -not $isFtp) {
        $f.Show(); [System.Windows.Forms.Application]::DoEvents()
        $tbRange.Text = '127.0.0.1-3'
        & $runScan
        Save-Shot $f 'scan'
        $f.Close()
        return
    }
    [void]$f.ShowDialog($main)
    if ($isFtp) { return $Script:FtpScanResult }
}

function Show-ScanDialog {
    Show-NetScanDialog -Mode Db
}

# ---------------------------------------------------------------------------
# История запусков
# ---------------------------------------------------------------------------
$Script:HistCache = $null
function Get-RunHistory([int]$Max = 200) {
    $dir = Get-LogDir
    if (-not (Test-Path -LiteralPath $dir)) { return }
    $files = @(Get-ChildItem -LiteralPath $dir -Filter 'backup_*.log' -File | Where-Object { $_.Name -match '^backup_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}\.log$' } | Sort-Object Name -Descending | Select-Object -First $Max)
    # Кэш по составу файлов (имя, размер, время изменения): пока журнал не
    # менялся, повторные открытия вкладки не перечитывают сотни файлов.
    $sig = "$Max|" + (@($files | ForEach-Object { '{0}:{1}:{2}' -f $_.Name, $_.Length, $_.LastWriteTimeUtc.Ticks }) -join '|')
    if ($Script:HistCache -and $Script:HistCache.Sig -eq $sig) { return $Script:HistCache.Runs }
    $list = foreach ($fi in $files) {
        $edges = Read-LogEdges $fi.FullName
        $head = @($edges.Head) -join ' '
        $lines = @($edges.Tail)
        $code = -1; $errs = ''; $warns = ''
        for ($i = $lines.Count - 1; $i -ge 0 -and $i -ge $lines.Count - 60; $i--) {
            if ($lines[$i] -match 'Ошибок: (\d+), предупреждений: (\d+)\. Код выхода: (\d)') { $errs = $Matches[1]; $warns = $Matches[2]; $code = [int]$Matches[3]; break }
        }
        $null = $fi.Name -match '(\d{4})-(\d{2})-(\d{2})_(\d{2})-(\d{2})-(\d{2})'
        $when = "$($Matches[3]).$($Matches[2]).$($Matches[1])  $($Matches[4]):$($Matches[5])"
        $kind = 'Бэкап'
        if ($head -match 'РЕЖИМ ПРОВЕРКИ') { $kind = 'Проверка' }
        if ($head -match 'ВОССТАНОВЛЕНИЕ') { $kind = 'Восстановление' }
        $txt = switch ($code) { 0 { 'Успешно' } 1 { 'Успешно, есть предупреждения' } 2 { 'Есть ошибки' } 3 { 'Критическая ошибка' } default { 'Не завершён' } }
        [pscustomobject]@{ When = $when; Kind = $kind; Code = $code; Text = $txt; Errors = $errs; Warnings = $warns; Path = $fi.FullName }
    }
    $runs = @($list | Where-Object { $_ -and $_.Path })
    $Script:HistCache = @{ Sig = $sig; Runs = $runs }
    return $runs
}

function Get-CodeColor([int]$code) {
    switch ($code) { 0 { return $Script:C.Green } 1 { return $Script:C.Amber } default { return $Script:C.Red } }
}

# ---------------------------------------------------------------------------
# Поиск утилит (через основной скрипт)
# ---------------------------------------------------------------------------
function Update-ToolsInfo {
    $Script:ToolsInfo = @{}
    try {
        $exe = (Get-Process -Id $PID).Path
        if ($exe -notmatch '(powershell|pwsh)(\.exe)?$') { $exe = Join-Path $PSHOME 'powershell.exe' }
        $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("dbbk_tools_{0}.json" -f [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText($tmp, (Get-ConfigJson), $Script:Utf8Bom)
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $exe
        $psi.Arguments = (@('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $Script:Backend, '-ConfigPath', $tmp, '-ListTools') | ForEach-Object { ConvertTo-ArgString $_ }) -join ' '
        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
        $p = [System.Diagnostics.Process]::Start($psi)
        $outT = $p.StandardOutput.ReadToEndAsync(); $errT = $p.StandardError.ReadToEndAsync()
        if (-not $p.WaitForExit(30000)) { try { $p.Kill() } catch { } }
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        foreach ($l in ($outT.Result -split "`r?`n")) {
            if ($l.StartsWith('###JSON###')) {
                $o = $l.Substring(10) | ConvertFrom-Json
                foreach ($pp in $o.PSObject.Properties) { $Script:ToolsInfo[$pp.Name] = [string]$pp.Value }
            }
        }
    } catch { }
}

# ===========================================================================
# ГЛАВНОЕ ОКНО
# ===========================================================================
Import-Config
$Script:FirstRun = -not (Test-Path -LiteralPath $Script:ConfigPath)

$main = New-Ctl Form @{ Text = $Script:AppTitle; Size = (Sz 1100 780); MinimumSize = (Sz 800 560); StartPosition = 'CenterScreen'; Font = $Script:FontMain; BackColor = $Script:C.Page; AutoScaleMode = 'Dpi' }
$appIconPath = Join-Path $PSScriptRoot 'assets\Backupper.ico'
if (Test-Path -LiteralPath $appIconPath) { try { $main.Icon = New-Object System.Drawing.Icon($appIconPath) } catch { } }

# --- Шапка: название слева, компактная кнопка настроек справа.
# TableLayoutPanel сам считает размеры, поэтому при DPI и ресайзе ничего не наезжает.
$header = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 2; RowCount = 2; AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; BackColor = $Script:C.Header; Padding = (Pad 18 10 14 0) }
[void]$header.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$header.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 54)))
[void]$header.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$header.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 1)))
$hdrLeft = New-Ctl TableLayoutPanel @{ ColumnCount = 1; RowCount = 2; Anchor = 'Left'; AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; Margin = (Pad 0 0 0 4) }
[void]$hdrLeft.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$hdrLeft.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$hdrLeft.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
$lblTitle = New-Ctl Label @{ Text = $Script:AppTitle; Font = $Script:FontTitle; AutoSize = $true; ForeColor = $Script:C.Text; Margin = (Pad 0 0 0 0) }
# Компактная строка-подпись: сколько баз, FTP и облако. Подробности - в карточках ниже.
$lblHdr1 = New-Ctl Label @{ AutoSize = $true; Font = $Script:FontHint; ForeColor = $Script:C.Gray; Margin = (Pad 2 3 0 0) }
# Эти две подписи больше не показываются на главном экране (их данные есть в карточках),
# но остаются в коде: Update-Header продолжает их заполнять без ошибок.
$lblHdr2 = New-Ctl Label @{ AutoSize = $true; Visible = $false }
$lblHdr3 = New-Ctl Label @{ AutoSize = $true; Visible = $false }
$hdrLeft.Controls.Add($lblTitle, 0, 0); $hdrLeft.Controls.Add($lblHdr1, 0, 1)

# Кнопка настроек 42x42: шестерёнка U+2699 (Segoe UI Symbol).
$gearGlyph = [string][char]0x2699
$btnGear = New-Ctl Button @{ Text = $gearGlyph; Size = (Sz 42 42); AutoSize = $false; Anchor = 'Top, Right'; Margin = (Pad 0 0 4 6); FlatStyle = 'Flat'; TextAlign = 'MiddleCenter'; Cursor = 'Hand'; TabStop = $true; BackColor = $Script:C.Panel; ForeColor = $Script:C.Text }
if ($Script:FontSymbol) { $btnGear.Font = $Script:FontSymbol }
$btnGear.FlatAppearance.BorderSize = 1
$btnGear.FlatAppearance.BorderColor = $Script:C.Border
$btnGear.FlatAppearance.MouseOverBackColor = $Script:C.Surface
$btnGear.FlatAppearance.MouseDownBackColor = $Script:C.BtnDown
try { $btnGear.AccessibleName = 'Настройки' } catch { }

$headLine = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $Script:C.Border }
$header.Controls.Add($hdrLeft, 0, 0); $header.Controls.Add($btnGear, 1, 0); $header.Controls.Add($headLine, 0, 1)
$header.SetColumnSpan($headLine, 2)

# --- Кнопки действий. На главном экране их нет: они вызываются из шторки настроек,
# поэтому обработчики остаются прежними, а лишние кнопки не занимают место.
# Основная кнопка запуска создаётся на главном экране «Базы данных».
$btnCheck = New-Button 'Проверить конфигурацию'
$btnOpenRoot = New-Button 'Открыть папку с копиями'
$btnHelp = New-Button 'Справка'
$btnDiag = New-Button 'Диагностика'
$btnSave = New-Button 'Сохранить настройки'
$btnExit = New-Button 'Выход'

# --- Нижняя панель: только компактная строка состояния.
# Кнопки «Закрыть» и «Сохранить настройки» перенесены в шторку.
$footer = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 2; BackColor = $Script:C.Header }
[void]$footer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$footer.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 1)))
[void]$footer.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$footLine = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $Script:C.Border }
$lblStatus = New-Ctl Label @{ Dock = 'Fill'; TextAlign = 'MiddleLeft'; ForeColor = $Script:C.Gray; Padding = (Pad 16 0 16 0); AutoEllipsis = $true }
$footer.Controls.Add($footLine, 0, 0); $footer.Controls.Add($lblStatus, 0, 1)

function Set-Status([string]$Text, $Color = $null) {
    if (-not $Color) { $Color = $Script:C.Gray }
    $lblStatus.ForeColor = $Color
    $lblStatus.Text = "$(Get-Date -Format 'HH:mm')  $Text"
}

# ===========================================================================
# Страницы настроек. Постоянного левого меню больше нет: разделы открываются
# из шторки, которая вызывается кнопкой с шестерёнкой.
# ===========================================================================
$content = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $Script:C.Page; Padding = (Pad 18 12 18 10) }
$tabOverview = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 2 2 2 2); Visible = $false }
$tabFtp = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 6 4 6 4); Visible = $false }
$tabCloud = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 6 4 6 4); Visible = $false }
$tabStore = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 6 4 6 4); Visible = $false }
$tabNotify = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 6 4 6 4); Visible = $false }
$tabSched = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 6 4 6 4); Visible = $false }
$tabRestore = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 12 8 12 8); Visible = $false }
$tabLog = New-Ctl Panel @{ Dock = 'Fill'; Padding = (Pad 12 8 12 8); Visible = $false }
$Script:Pages = @($tabOverview, $tabFtp, $tabCloud, $tabStore, $tabNotify, $tabSched, $tabRestore, $tabLog)
foreach ($pg in $Script:Pages) { $content.Controls.Add($pg) }

# Ленивая загрузка: тяжёлые данные читаются только при открытии раздела
function Update-PageContent($Page) {
    if ($null -eq $Page) { return }
    if ([object]::ReferenceEquals($Page, $tabStore)) { if ($null -eq $Script:ToolsInfo) { try { Update-ToolsView } catch { } } }
    elseif ([object]::ReferenceEquals($Page, $tabLog)) { try { Update-History } catch { } }
    elseif ([object]::ReferenceEquals($Page, $tabSched)) { try { Update-ScheduleState } catch { } }
    elseif ([object]::ReferenceEquals($Page, $tabRestore)) {
        try { Update-BackupList }
        catch { try { $lblRsSel.Text = "Не удалось прочитать список копий: $($_.Exception.Message)" } catch { } }
    }
    elseif ([object]::ReferenceEquals($Page, $tabOverview)) { try { Update-Overview } catch { } }
}

function Show-Page($Page) {
    if ($null -eq $Page) { return }
    $isVisiblePage = $false
    foreach ($p in $Script:Pages) { if ([object]::ReferenceEquals($p, $Page)) { $isVisiblePage = $true; break } }
    if (-not $isVisiblePage) { return }
    foreach ($p in $Script:Pages) { $p.Visible = [object]::ReferenceEquals($p, $Page) }
    $Script:ActivePage = $Page
    Update-PageContent $Page
    try { Update-NavHighlight } catch { }
}

# ===========================================================================
# Шторка настроек: скрытая панель справа шириной 296 px.
# Лежит поверх содержимого и не меняет размеры главного экрана,
# поэтому при открытии и закрытии элементы не перемещаются.
# ===========================================================================
$Script:NavItems = @()
$Script:DrawerOpen = $false

$drawer = New-Ctl Panel @{ Width = 280; MinimumSize = (Sz 0 0); BackColor = $Script:C.Panel; Visible = $false }
$drawerEdge = New-Ctl Panel @{ Dock = 'Left'; Width = 1; BackColor = $Script:C.Border }
$drawerHead = New-Ctl TableLayoutPanel @{ Dock = 'Top'; Height = 58; ColumnCount = 2; RowCount = 1; BackColor = $Script:C.Panel; Padding = (Pad 16 10 8 6) }
[void]$drawerHead.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$drawerHead.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 40)))
[void]$drawerHead.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$lblDrawer = New-Ctl Label @{ Text = 'Разделы и настройки'; Font = $Script:FontBig; ForeColor = $Script:C.Text; Dock = 'Fill'; TextAlign = 'MiddleLeft' }
$closeGlyph = [string][char]0x00D7
$btnDrawerClose = New-Ctl Button @{ Text = $closeGlyph; Size = (Sz 32 32); AutoSize = $false; Anchor = 'Right'; Margin = (Pad 0 4 0 0); FlatStyle = 'Flat'; TextAlign = 'MiddleCenter'; Cursor = 'Hand'; BackColor = $Script:C.Panel; ForeColor = $Script:C.Gray; TabStop = $true }
if ($Script:FontSymbol) { $btnDrawerClose.Font = $Script:FontSymbol }
$btnDrawerClose.FlatAppearance.BorderSize = 0
$btnDrawerClose.FlatAppearance.MouseOverBackColor = $Script:C.Surface
$btnDrawerClose.FlatAppearance.MouseDownBackColor = $Script:C.BtnDown
try { $btnDrawerClose.AccessibleName = 'Закрыть настройки' } catch { }
$drawerHead.Controls.Add($lblDrawer, 0, 0); $drawerHead.Controls.Add($btnDrawerClose, 1, 0)

$drawerFoot = New-Ctl TableLayoutPanel @{ Dock = 'Bottom'; Height = 104; ColumnCount = 1; RowCount = 2; BackColor = $Script:C.Panel; Padding = (Pad 16 8 16 12) }
[void]$drawerFoot.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$drawerFoot.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 46)))
[void]$drawerFoot.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 38)))
$btnSave.AutoSize = $false; $btnSave.Dock = 'Fill'; $btnSave.Margin = (Pad 0 0 0 8); $btnSave.Font = $Script:FontBold
$btnSave.BackColor = $Script:C.Accent; $btnSave.ForeColor = $Script:C.OnAccent
$btnSave.FlatAppearance.BorderColor = $Script:C.Accent; $btnSave.FlatAppearance.MouseOverBackColor = $Script:C.AccentHover
$btnExit.AutoSize = $false; $btnExit.Dock = 'Fill'; $btnExit.Margin = (Pad 0 0 0 0)
$btnExit.FlatStyle = 'Flat'; $btnExit.BackColor = $Script:C.Panel; $btnExit.ForeColor = $Script:C.Gray
$btnExit.FlatAppearance.BorderSize = 0; $btnExit.FlatAppearance.MouseOverBackColor = $Script:C.Surface
$drawerFoot.Controls.Add($btnSave, 0, 0); $drawerFoot.Controls.Add($btnExit, 0, 1)

$drawerScroll = New-Ctl Panel @{ Dock = 'Fill'; AutoScroll = $true; BackColor = $Script:C.Panel; Padding = (Pad 0 4 0 4) }
$drawerFlow = New-Ctl FlowLayoutPanel @{ Dock = 'Top'; FlowDirection = 'TopDown'; WrapContents = $false; AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; BackColor = $Script:C.Panel; Padding = (Pad 10 2 8 8); Anchor = 'Top, Left, Right' }
$drawerScroll.Controls.Add($drawerFlow)

$drawer.Controls.Add($drawerScroll)
$drawer.Controls.Add($drawerHead)
$drawer.Controls.Add($drawerFoot)
$drawer.Controls.Add($drawerEdge)

function Update-NavHighlight {
    $active = $Script:ActivePage
    foreach ($n in @($Script:NavItems)) {
        if ($null -eq $n) { continue }
        $on = ($null -ne $n.Page) -and [object]::ReferenceEquals($n.Page, $active)
        $n.Panel.BackColor = $(if ($on) { $Script:C.Surface } else { $Script:C.Panel })
        $n.Panel.AccessibleDescription = $(if ($on) { 'sel' } else { '' })
        $n.Bar.Visible = $on
        $n.Text.ForeColor = $(if ($on) { $Script:C.Text } else { $Script:C.Gray })
        $n.Text.Font = $(if ($on) { $Script:FontBold } else { $Script:FontMain })
    }
}

function Add-DrawerGroup([string]$Text) {
    $l = New-Ctl Label @{ Text = $Text.ToUpperInvariant(); AutoSize = $false; Height = 26; Width = 240; Font = $Script:FontHint; ForeColor = $Script:C.Gray; Margin = (Pad 6 10 0 2); TextAlign = 'MiddleLeft' }
    [void]$drawerFlow.Controls.Add($l)
}

# Пункт меню: полоска выбора + подпись. Высота у всех одинаковая - 38 px.
# Шрифтовые иконки не используются: на части систем символы Segoe MDL2 Assets
# рисуются пустыми квадратами, поэтому пункт читается по подписи.
function Add-DrawerItem([string]$Text, $Page, [scriptblock]$Action = $null) {
    $it = New-Ctl TableLayoutPanel @{ ColumnCount = 2; RowCount = 1; Width = 240; Height = 38; BackColor = $Script:C.Panel; Margin = (Pad 0 4 0 4); Cursor = 'Hand'; Anchor = 'Left, Right' }
    [void]$it.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 3)))
    [void]$it.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$it.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $bar = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $Script:C.Accent; Visible = $false; Margin = (Pad 0 5 0 5) }
    $txt = New-Ctl Label @{ Text = $Text; Dock = 'Fill'; TextAlign = 'MiddleLeft'; ForeColor = $Script:C.Gray; BackColor = [System.Drawing.Color]::Transparent; AutoEllipsis = $true; Margin = (Pad 11 0 6 0) }
    $it.Controls.Add($bar, 0, 0); $it.Controls.Add($txt, 1, 0)
    $act = { param($s, $e) Show-Page $Page; Set-Drawer $false; if ($Action) { & $Action } }.GetNewClosure()
    # Цвета копируются в локальные переменные: внутри замыкания $Script:C недоступен.
    $hoverBg = $Script:C.Surface
    $baseBg = $Script:C.Panel
    $enter = { param($s, $e) if ($null -ne $it) { $it.BackColor = $hoverBg } }.GetNewClosure()
    $leave = { param($s, $e) if ($null -ne $it) { $it.BackColor = $(if ($it.AccessibleDescription -eq 'sel') { $hoverBg } else { $baseBg }) } }.GetNewClosure()
    foreach ($c in @($it, $bar, $txt)) {
        $c.Add_Click($act)
        $c.Add_MouseEnter($enter)
        $c.Add_MouseLeave($leave)
    }
    $it.Tag = $Page
    [void]$drawerFlow.Controls.Add($it)
    $Script:NavItems += [pscustomobject]@{ Panel = $it; Bar = $bar; Text = $txt; Page = $Page }
}

# Кнопка-пункт меню для действий: остаётся настоящей кнопкой, поэтому её
# обработчик и состояние Enabled работают как раньше.
function Add-DrawerButton($Control) {
    $Control.AutoSize = $false
    $Control.Size = Sz 240 38
    $Control.FlatStyle = 'Flat'
    $Control.TextAlign = 'MiddleLeft'
    $Control.Padding = Pad 14 0 8 0
    $Control.Font = $Script:FontMain
    $Control.BackColor = $Script:C.Panel
    $Control.ForeColor = $Script:C.Text
    $Control.FlatAppearance.BorderSize = 0
    $Control.FlatAppearance.MouseOverBackColor = $Script:C.Surface
    $Control.FlatAppearance.MouseDownBackColor = $Script:C.Surface
    $Control.Margin = Pad 0 4 0 4
    $Control.Cursor = 'Hand'
    [void]$drawerFlow.Controls.Add($Control)
}

Add-DrawerGroup 'Рабочее пространство'
Add-DrawerItem 'Базы данных' $tabOverview
Add-DrawerItem 'Восстановление' $tabRestore
Add-DrawerItem 'Журнал операций' $tabLog
Add-DrawerGroup 'Настройки резервного копирования'
Add-DrawerItem 'Папка и хранение копий' $tabStore
Add-DrawerItem 'Расписание' $tabSched
Add-DrawerGroup 'Дополнительные подключения'
Add-DrawerItem 'FTP / FTPS' $tabFtp
Add-DrawerItem 'Облачное хранение' $tabCloud
Add-DrawerItem 'Уведомления' $tabNotify
Add-DrawerGroup 'Сервис'
Add-DrawerButton $btnCheck
Add-DrawerButton $btnDiag
Add-DrawerButton $btnHelp
Add-DrawerButton $btnOpenRoot

function Set-Drawer([bool]$Open) {
    if ($Script:DrawerOpen -eq $Open) { return }
    $Script:DrawerOpen = $Open
    $drawer.Visible = $Open
    if ($Open) {
        $drawer.BringToFront()
        Update-NavHighlight
        $btnGear.BackColor = $Script:C.Surface
        $btnGear.ForeColor = $Script:C.Accent
    } else {
        $btnGear.BackColor = $Script:C.Panel
        $btnGear.ForeColor = $Script:C.Text
    }
}
$btnGear.Add_Click({ Set-Drawer (-not $Script:DrawerOpen) })
$btnDrawerClose.Add_Click({ Set-Drawer $false })

# --- Корневая компоновка окна: строки/колонки фиксирует TableLayoutPanel
$rootGrid = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 3 }
[void]$rootGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$rootGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$rootGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$rootGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 34)))
$body = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $Script:C.Page }
$body.Controls.Add($content)
$body.Controls.Add($drawer)
$rootGrid.Controls.Add($header, 0, 0); $rootGrid.Controls.Add($body, 0, 1); $rootGrid.Controls.Add($footer, 0, 2)
$main.Controls.Add($rootGrid)

# Шторка прижата к правому краю. Позиция пересчитывается только при изменении
# размера окна, поэтому открытие/закрытие не сдвигает элементы главного экрана.
$placeDrawer = {
    try {
        # Адаптивная ширина: панель не занимает чрезмерную часть окна на
        # небольших экранах и не становится слишком узкой на широких.
        $bodyWidth = [Math]::Max(1, [int]$body.ClientSize.Width)
        $w = [int][Math]::Max(240, [Math]::Min(320, [Math]::Round($bodyWidth * 0.30)))
        $drawer.Width = $w
        $innerWidth = [Math]::Max(180, $w - 28)
        foreach ($ctl in @($drawerFlow.Controls)) {
            if ($ctl -is [System.Windows.Forms.Control]) { $ctl.Width = $innerWidth }
        }
        $drawer.Bounds = New-Object System.Drawing.Rectangle(($bodyWidth - $w), 0, $w, $body.ClientSize.Height)
    } catch { }
}
$body.Add_Resize({ & $placeDrawer })
$main.Add_Resize({ try { & $placeDrawer } catch { } })
& $placeDrawer
$drawer.BringToFront()

# ===========================================================================
# Главный раздел «Базы данных»: всё основное на одном экране
# ===========================================================================
function New-InfoCard([string]$Title) {
    $box = New-Ctl TableLayoutPanel @{ ColumnCount = 1; RowCount = 2; Dock = 'Fill'; BackColor = $Script:C.Surface; Padding = (Pad 14 10 14 10); Margin = (Pad 0 0 12 0) }
    [void]$box.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$box.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$box.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $cap = New-Ctl Label @{ Text = $Title; AutoSize = $true; MaximumSize = (Sz 220 0); ForeColor = $Script:C.Gray; Font = $Script:FontHint; Margin = (Pad 0 0 0 4) }
    $val = New-Ctl Label @{ Text = '—'; AutoSize = $false; Dock = 'Fill'; AutoEllipsis = $true; TextAlign = 'TopLeft'; Font = $Script:FontMain; ForeColor = $Script:C.Text; Margin = (Pad 0 0 0 0) }
    $box.Controls.Add($cap, 0, 0); $box.Controls.Add($val, 0, 1)
    return @{ Box = $box; Value = $val }
}
$Script:Tip = New-Object System.Windows.Forms.ToolTip
$Script:Tip.BackColor = $Script:C.Surface
$Script:Tip.ForeColor = $Script:C.Text
try { $Script:Tip.SetToolTip($btnGear, 'Разделы и настройки: открыть или закрыть панель') } catch { }
try { $Script:Tip.SetToolTip($btnDrawerClose, 'Закрыть настройки') } catch { }
$Script:Tip.AutoPopDelay = 20000
$Script:Tip.InitialDelay = 500
$ovCards = New-Ctl TableLayoutPanel @{ Dock = 'Top'; ColumnCount = 3; RowCount = 1; Height = 96; Margin = (Pad 0 0 0 12) }
foreach ($i in 1..3) { [void]$ovCards.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 33))) }
[void]$ovCards.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$cardFolder = New-InfoCard 'Основная папка резервных копий'
$cardLast = New-InfoCard 'Последний результат выполнения'
$cardNext = New-InfoCard 'Следующий запланированный запуск'
$ovCards.Controls.Add($cardFolder.Box, 0, 0); $ovCards.Controls.Add($cardLast.Box, 1, 0); $ovCards.Controls.Add($cardNext.Box, 2, 0)

$ovActions = New-Ctl FlowLayoutPanel @{ Dock = 'Top'; AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; WrapContents = $true; Margin = (Pad 0 0 0 14) }
$btnRun = New-Button 'Запустить для отмеченных баз' 0 'primary'
$btnRun.MinimumSize = Sz 300 44
$btnMainAdd = New-Button 'Добавить базу' 155 '' 42
$btnMainEdit = New-Button 'Изменить выбранную' 170 '' 42
$btnMainDel = New-Button 'Удалить задание' 145 '' 42
$btnMainTest = New-Button 'Проверить подключение' 180 '' 42
$btnRun.Margin = Pad 0 0 8 0
$btnMainAdd.Margin = Pad 0 0 6 0
$btnMainEdit.Margin = Pad 0 0 6 0
$btnMainDel.Margin = Pad 0 0 6 0
$btnMainTest.Margin = Pad 0 0 0 0
$ovActions.Controls.AddRange(@($btnRun, $btnMainAdd, $btnMainEdit, $btnMainDel, $btnMainTest))

$lblOvJobs = New-Ctl Label @{ Dock = 'Fill'; AutoSize = $true; Font = $Script:FontBold; ForeColor = $Script:C.Text; Margin = (Pad 0 2 0 6) }
$ovJobsPanel = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 4; MinimumSize = (Sz 0 150) }
[void]$ovJobsPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$ovJobsPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$ovJobsPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$ovJobsPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$ovJobsPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

# Панель над списком: счётчики и массовые действия.
$ovDbBar = New-Ctl FlowLayoutPanel @{ Dock = 'Fill'; AutoSize = $true; WrapContents = $true; Margin = (Pad 0 0 0 6) }
$lblOvAll = New-Ctl Label @{ Text = 'Всего найдено баз: 0'; AutoSize = $true; ForeColor = $Script:C.Gray; Margin = (Pad 2 12 16 4) }
$lblOvSel = New-Ctl Label @{ Text = 'Выбрано для резервирования: 0'; AutoSize = $true; ForeColor = $Script:C.Text; Margin = (Pad 0 12 16 4) }
$btnOvRefresh = New-Button 'Быстрый поиск' 0 ''
$btnOvAll = New-Button 'Выбрать все' 0 ''
$btnOvNone = New-Button 'Снять выделение' 0 ''
$btnOvRefresh.Margin = Pad 0 2 6 4
$btnOvAll.Margin = Pad 0 2 6 4
$btnOvNone.Margin = Pad 0 2 4 4
$ovDbBar.Controls.Add($lblOvAll); $ovDbBar.Controls.Add($lblOvSel)
$ovDbBar.Controls.Add($btnOvRefresh); $ovDbBar.Controls.Add($btnOvAll); $ovDbBar.Controls.Add($btnOvNone)

$lvOv = New-Ctl ListView @{ Dock = 'Fill'; View = 'Details'; FullRowSelect = $true; GridLines = $false; HideSelection = $false; MultiSelect = $false; Font = $Script:FontMain; BorderStyle = 'None' }
$lvOv.CheckBoxes = $true
[void]$lvOv.Columns.Add('Резервировать', 112)
[void]$lvOv.Columns.Add('Название', 190)
[void]$lvOv.Columns.Add('Тип', 105)
[void]$lvOv.Columns.Add('Компьютер / папка', 215)
[void]$lvOv.Columns.Add('Что копируется', 210)
[void]$lvOv.Columns.Add('Статус', 170)
$fitOvCols = {
    try {
        $w = [int]$lvOv.ClientSize.Width - 6
        # Вертикальный скроллбар занимает место внутри клиентской области:
        # без его учёта при большом количестве найденных баз колонка
        # «Статус» уходила под скроллбар и обрезалась.
        if (Test-ListViewVScroll $lvOv) { $w -= [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth }
        if ($w -lt 360) { Fit-ListViewLastColumn $lvOv; return }
        # Первые колонки имеют понятные минимумы, длинные значения получают
        # больше места. Последняя колонка забирает остаток, без горизонтального
        # скролла на обычной ширине окна.
        $reserve = 104
        $name = [int][Math]::Max(125, [Math]::Round($w * 0.18))
        $type = 76
        $machine = [int][Math]::Max(135, [Math]::Round($w * 0.22))
        $what = [int][Math]::Max(130, [Math]::Round($w * 0.20))
        $status = [int][Math]::Max(110, $w - $reserve - $name - $type - $machine - $what)
        $widths = @($reserve, $name, $type, $machine, $what, $status)
        for ($ci = 0; $ci -lt [Math]::Min($lvOv.Columns.Count, $widths.Count); $ci++) { if ($lvOv.Columns[$ci].Width -ne $widths[$ci]) { $lvOv.Columns[$ci].Width = $widths[$ci] } }
    } catch { try { Fit-ListViewLastColumn $lvOv } catch { } }
}
$lvOv.Add_Resize({ & $fitOvCols })
$tabOverview.Add_Resize({ try { & $fitOvCols } catch { } })
$lblOvHint = New-Ctl Label @{ Dock = 'Fill'; AutoSize = $false; Height = 38; ForeColor = $Script:C.Gray; TextAlign = 'MiddleLeft'; Margin = (Pad 0 4 0 0) }
$ovJobsPanel.Controls.Add($lblOvJobs)
$ovJobsPanel.Controls.Add($ovDbBar)
$ovJobsPanel.Controls.Add($lvOv)
$ovJobsPanel.Controls.Add($lblOvHint)

# Раскладка обзора: кнопки / карточки / список заданий
$ovGrid = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 3 }
[void]$ovGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$ovGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$ovGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$ovGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$ovGrid.Controls.Add($ovActions, 0, 0); $ovGrid.Controls.Add($ovCards, 0, 1); $ovGrid.Controls.Add($ovJobsPanel, 0, 2)
$tabOverview.Controls.Add($ovGrid)
$tabOverview.Add_VisibleChanged({ if ($tabOverview.Visible) { try { & $fitOvCols } catch { } } })

$btnMainAdd.Add_Click({ Invoke-AddJob })
$btnMainEdit.Add_Click({ Open-MainRowEditor (Get-MainSelectedRow) })
$btnMainDel.Add_Click({
        $r = Get-MainSelectedRow
        if (-not $r) { return }
        if (-not $r.Job) {
            Show-Msg 'У этой базы ещё нет задания. Чтобы включить её, поставьте галочку «Резервировать», затем измените настройки.' 'Information' 'OK' $main
            return
        }
        $jn = [string]$r.Job.Name
        if (-not $jn) { $jn = [string]$r.Name }
        if ((Show-Msg "Удалить задание «$jn»?`n`nСама база и уже сделанные копии останутся на месте. Найденная база снова появится в списке без галочки." 'Question' 'YesNo' $main) -ne 'Yes') { return }
        $Script:Config.Jobs.Remove($r.Job)
        $ok = Save-Config -Quiet
        Update-Header
        try { Update-Overview } catch { }
        if (-not $ok) { Set-Status 'Задание удалено из списка, но сохранить настройки не удалось. Проверьте права на файл настроек.' $Script:C.Red }
        else { Set-Status "Задание «$jn» удалено." $Script:C.Green }
    })
$btnMainTest.Add_Click({
        $r = Get-MainSelectedRow
        if (-not $r) { return }
        if (-not $r.Job) {
            Show-Msg 'Сначала включите базу галочкой «Резервировать» или откройте её настройки двойным щелчком.' 'Information' 'OK' $main
            return
        }
        Save-Config -Quiet
        [void](Invoke-BackendUi -ExtraArgs @('-TestOnly', '-SkipFtp', '-JobName', $r.Job.Name) -Title "Проверка подключения: $($r.Job.Name)" -IsTest $true -Owner $main -ShotName 'test-main')
        Update-Header
    })

# ===========================================================================
# Автоматическое обнаружение баз.
# Сканирование выполняется в фоновом задании PowerShell; найденные объекты
# сразу отображаются в единственной таблице главного экрана.
# ===========================================================================
$Script:FoundItems = @()
$Script:DiscJob = $null
$Script:DiscMode = 'Quick'

function Get-DiscoveryCachePath {
    $dir = Split-Path -Parent $Script:ConfigPath
    if (-not $dir) { $dir = $PSScriptRoot }
    return (Join-Path $dir 'discovery-cache.json')
}

function Read-DiscoveryCache {
    $p = Get-DiscoveryCachePath
    if (-not (Test-Path -LiteralPath $p)) { return @() }
    try {
        $o = [System.IO.File]::ReadAllText($p, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        if ($null -eq $o) { return @() }
        return @($o.Items)
    } catch { return @() }
}

function Save-DiscoveryCache {
    try {
        $o = [ordered]@{ SavedAt = (Get-Date).ToString('s'); Items = @($Script:FoundItems) }
        $json = ConvertTo-Json -InputObject $o -Depth 6
        $p = Get-DiscoveryCachePath
        $tmp = $p + '.tmp'
        [System.IO.File]::WriteAllText($tmp, $json, $Script:Utf8Bom)
        Move-Item -LiteralPath $tmp -Destination $p -Force
    } catch { }
}

# Расшифровка сохранённого пароля. Нужна только чтобы прочитать список баз
# на уже известном сервере; в кэш и журнал пароль не попадает.
function Unprotect-Secret([string]$Value) {
    if (-not $Value) { return '' }
    if ($Value -notlike 'dpapi:*') { return $Value }
    try {
        $sec = ConvertTo-SecureString -String $Value.Substring(6)
        $b = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
        try { return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) }
        finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
    } catch { return '' }
}

# Сохранённые пользователем подключения к серверам. Пароли не подбираются:
# используются только те, что уже сохранены в заданиях.
function Get-DiscoveryCredentials {
    $out = @()
    foreach ($j in @($Script:Config.Jobs)) {
        $t = [string]$j.Type
        if (-not (@('MySQL', 'PostgreSQL', 'MSSQL') -contains $t)) { continue }
        if (-not [string]$j.Host) { continue }
        # Для SQL Server список баз можно прочитать под текущей учётной
        # записью Windows, поэтому пользователь не обязателен.
        $winAuth = ($t -eq 'MSSQL' -and (Get-BoolOr $j.UseWindowsAuth $false))
        if (-not [string]$j.User -and -not $winAuth) { continue }
        $pwd = ''
        try { $pwd = Unprotect-Secret ([string]$j.Password) } catch { $pwd = '' }
        $out += [pscustomobject]@{ Kind = $t; Host = [string]$j.Host; Port = [int]$j.Port; User = [string]$j.User; Password = $pwd }
    }
    return @($out)
}

function Set-FoundStatus([string]$Text, $Color = $null) {
    if ($null -eq $Color) { $Color = $Script:C.Gray }
    try { $lblFoundStatus.Text = $Text; $lblFoundStatus.ForeColor = $Color } catch { }
}

function Start-DiscoveryScan([string]$Mode) {
    if ($Script:DiscJob) {
        Set-FoundStatus 'Сканирование уже выполняется — дождитесь завершения.' $Script:C.Amber
        return
    }
    $disc = Join-Path $PSScriptRoot 'Discovery.ps1'
    if (-not (Test-Path -LiteralPath $disc)) {
        Set-FoundStatus 'Не найден файл Discovery.ps1 рядом с программой.' $Script:C.Red
        return
    }
    $roots = @(Get-DiscoveryRoots -Extra @($Script:Config.DiscoveryFolders))
    $known = @($Script:FoundItems)
    $conns = @(Get-DiscoveryCredentials)
    $maxDirs = 20000
    if ($Mode -eq 'Quick') { $maxDirs = 0 }
    $Script:DiscMode = $Mode
    Set-FoundStatus 'Поиск установленных баз данных…' $Script:C.Accent
    Set-Status 'Поиск установленных баз данных…' $Script:C.Gray
    # Во время любого сканирования блокируем обе видимые кнопки поиска.
    # Это предотвращает повторный запуск и даёт пользователю ясную индикацию.
    $btnFoundScan.Enabled = $false
    $btnOvRefresh.Enabled = $false
    try {
        $Script:DiscJob = Start-Job -ScriptBlock {
            param($DiscPath, $ScanMode, $ScanRoots, $KnownItems, $Creds, $Dirs)
            . $DiscPath
            $r = Invoke-Discovery -Mode $ScanMode -Roots $ScanRoots -Known $KnownItems -Connections $Creds -MaxDirs $Dirs
            return (ConvertTo-Json -InputObject @($r) -Depth 6 -Compress)
        } -ArgumentList $disc, $Mode, $roots, $known, $conns, $maxDirs
        $Script:DiscTimer.Start()
    } catch {
        $Script:DiscJob = $null
        $btnFoundScan.Enabled = $true; $btnOvRefresh.Enabled = $true
        Set-FoundStatus "Не удалось запустить сканирование: $($_.Exception.Message)" $Script:C.Red
    }
}

function Complete-DiscoveryScan {
    $j = $Script:DiscJob
    if (-not $j) { return }
    $state = [string]$j.State
    if ($state -eq 'Running' -or $state -eq 'NotStarted') { return }
    $raw = ''
    try { $raw = (Receive-Job -Job $j -ErrorAction Stop | Out-String) } catch { $raw = '' }
    try { Remove-Job -Job $j -Force -ErrorAction SilentlyContinue } catch { }
    $Script:DiscJob = $null
    $Script:DiscTimer.Stop()
    $btnFoundScan.Enabled = $true; $btnOvRefresh.Enabled = $true
    if ($state -ne 'Completed') {
        Set-FoundStatus 'Не удалось выполнить сканирование. Попробуйте ещё раз.' $Script:C.Red
        Set-Status 'Поиск баз завершился ошибкой' $Script:C.Red
        return
    }
    $items = @()
    try {
        if ($raw.Trim()) {
            $parsed = $raw | ConvertFrom-Json
            $items = @($parsed)
        }
    } catch { $items = @() }
    try {
        $Script:FoundItems = @(Merge-FoundItems -Existing $Script:FoundItems -New $items -Mode $Script:DiscMode)
        Save-DiscoveryCache
        $n = @($Script:FoundItems).Count

        # Главный список обновляем отдельно и до карточек. Раньше обновление
        # таблицы было внутри общего Update-Overview, а его ошибка глушилась:
        # при сбое оформления карточек найденные базы оставались невидимыми.
        $mainError = ''
        try { Update-MainList } catch { $mainError = $_.Exception.Message }
        try { Update-Overview -NoList } catch { }

        if ($mainError) {
            Set-FoundStatus "Найдено баз: $n, но главный список не удалось обновить: $mainError" $Script:C.Red
            Set-Status "Поиск завершён, но таблица баз не обновлена: $mainError" $Script:C.Red
            return
        }
        $shown = 0
        try { $shown = $lvOv.Items.Count } catch { $shown = 0 }
        if ($n -gt 0 -and $shown -lt $n) {
            Set-FoundStatus "Найдено баз: $n, но в главном списке показано только $shown. Проверьте журнал и повторите поиск." $Script:C.Red
            Set-Status "Поиск завершён, но показаны не все найденные базы: $shown из $n" $Script:C.Red
            return
        }
        if ($n -gt 0) {
            Set-FoundStatus "Поиск завершён: найдено $n. Показано в главном списке: $shown." $Script:C.Green
            Set-Status "Поиск баз завершён: найдено $n, показано $shown. Все найденные базы доступны в главном списке." $Script:C.Gray
        } else {
            Set-FoundStatus 'Ничего не найдено. Добавьте папки для поиска и повторите сканирование.' $Script:C.Amber
            Set-Status 'Поиск баз: ничего не найдено' $Script:C.Amber
        }
    } catch {
        Set-FoundStatus "Ошибка обработки результатов: $($_.Exception.Message)" $Script:C.Red
    }
}

function Get-FoundJobType([string]$Kind) {
    switch ($Kind) {
        'MySQL' { return 'MySQL' }
        'MariaDB' { return 'MySQL' }
        'PostgreSQL' { return 'PostgreSQL' }
        'MSSQL' { return 'MSSQL' }
        'OneC' { return 'OneC' }
        default { return 'File' }
    }
}

function Get-JobForFound($f, $Jobs = $null) {
    $t = Get-FoundJobType ([string]$f.Kind)
    $path = ([string]$f.Path).TrimEnd('\', '/')
    # $Jobs — готовый пул (обычно задания одного типа) от Get-MainDbRows:
    # перебор всех заданий на каждую найденную строку дорого на больших списках.
    if ($null -eq $Jobs) { $Jobs = @($Script:Config.Jobs) }
    foreach ($j in @($Jobs)) {
        if ([string]$j.Type -ne $t) { continue }
        if ($t -eq 'OneC') {
            if ([string]$j.BaseKind -eq 'Server') {
                if (([string]$j.Server) -ieq ([string]$f.Server) -and ([string]$j.Ref) -ieq ([string]$f.Database)) { return $j }
            } elseif ($path -and (([string]$j.BasePath).TrimEnd('\', '/')) -eq $path) { return $j }
        } elseif ($t -eq 'File') {
            if ($path -and (([string]$j.SourcePath).TrimEnd('\', '/')) -eq $path) { return $j }
        } else {
            if (([string]$j.Host) -ine ([string]$f.Server)) { continue }
            if ([int]$j.Port -gt 0 -and [int]$f.Port -gt 0 -and [int]$j.Port -ne [int]$f.Port) { continue }
            $dbs = @($j.Databases | ForEach-Object { [string]$_ })
            if ($dbs -contains '*') { return $j }
            if ($f.Database -and ($dbs -contains ([string]$f.Database))) { return $j }
        }
    }
    return $null
}

function Test-FoundHasJob($f) {
    return ($null -ne (Get-JobForFound $f))
}

function New-JobFromFound($f) {
    $t = Get-FoundJobType ([string]$f.Kind)
    $name = [string]$f.Name
    if ($f.Database) { $name = [string]$f.Database }
    if (-not $name) { return $null }
    $base = $name
    $n = 2
    while (@($Script:Config.Jobs | Where-Object { [string]$_.Name -eq $name }).Count -gt 0) { $name = "$base ($n)"; $n++ }
    $job = [ordered]@{ Name = $name; Type = $t; Enabled = $true }
    if ($t -eq 'OneC') {
        if ([string]$f.Server -and [string]$f.Database) {
            $job['BaseKind'] = 'Server'
            $job['Server'] = [string]$f.Server
            $job['Ref'] = [string]$f.Database
        } else {
            $job['BaseKind'] = 'File'
            $job['BasePath'] = [string]$f.Path
            $job['OneCMode'] = 'copy'
        }
        $job['User'] = ''
        $job['Password'] = ''
    } elseif ($t -eq 'File') {
        $job['SourcePath'] = [string]$f.Path
        $job['Include'] = @('*')
        $job['Recurse'] = $true
    } else {
        $job['Host'] = [string]$f.Server
        if ([int]$f.Port -gt 0) { $job['Port'] = [int]$f.Port }
        if ($t -eq 'MSSQL') {
            if ([string]$f.Instance) { $job['Instance'] = [string]$f.Instance }
            $job['UseWindowsAuth'] = $true
            $job['ServerBackupPath'] = ''
        }
        $job['User'] = ''
        $job['Password'] = ''
        $job['Databases'] = @([string]$f.Database)
        $job['Exclude'] = @()
        # Если к этому серверу уже сохранено подключение, переносим его:
        # пароль остаётся зашифрованным, повторно вводить его не нужно.
        foreach ($ex in @($Script:Config.Jobs)) {
            if ([string]$ex.Type -ne $t) { continue }
            if (([string]$ex.Host) -ine ([string]$f.Server)) { continue }
            if ([int]$ex.Port -gt 0 -and [int]$f.Port -gt 0 -and [int]$ex.Port -ne [int]$f.Port) { continue }
            if ($ex.User) { $job['User'] = [string]$ex.User }
            if ($ex.Password) { $job['Password'] = [string]$ex.Password }
            break
        }
    }
    return $job
}

# --- Интерфейс раздела ---
$btnFoundScan = New-Button 'Полное сканирование'
$btnFoundFolder = New-Button 'Добавить папку поиска'
$btnScan = New-Button 'Поиск серверов в сети'
$chkFoundAuto = New-Check 'Автопоиск при запуске' (Get-BoolOr $Script:Config.AutoDiscover $true)
$lblFoundStatus = New-Ctl Label @{ AutoSize = $true; Font = $Script:FontMain; ForeColor = $Script:C.Gray; Margin = (Pad 4 8 4 4) }
foreach ($b in @($btnFoundScan, $btnFoundFolder, $btnScan)) { $b.Margin = Pad 0 2 8 4 }
$chkFoundAuto.Margin = Pad 0 2 8 4

$Script:DiscTimer = New-Object System.Windows.Forms.Timer
$Script:DiscTimer.Interval = 800
$Script:DiscTimer.Add_Tick({ Complete-DiscoveryScan })

$btnFoundScan.Add_Click({ Start-DiscoveryScan 'Full' })
$btnFoundFolder.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Папка, в которой нужно искать файловые базы (например, каталог с базами 1С)'
        if ($dlg.ShowDialog($main) -eq 'OK') {
            $p = [string]$dlg.SelectedPath
            $folders = @($Script:Config.DiscoveryFolders | Where-Object { $_ })
            if ($folders -notcontains $p) {
                $folders += $p
                $Script:Config.DiscoveryFolders = @($folders)
                $r = Save-Config -Quiet
                if ($r) { Set-FoundStatus "Папка добавлена в поиск: $p. Нажмите «Полное сканирование»." $Script:C.Green }
                else { Set-FoundStatus 'Не удалось сохранить список папок для поиска.' $Script:C.Red }
            } else { Set-FoundStatus 'Эта папка уже есть в списке поиска.' $Script:C.Gray }
        }
    })
$chkFoundAuto.Add_CheckedChanged({
        $Script:Config.AutoDiscover = $chkFoundAuto.Checked
        try { Save-Config -Quiet } catch { }
        if ($chkFoundAuto.Checked) { Set-FoundStatus 'Автоматический поиск при запуске включён.' $Script:C.Gray }
        else { Set-FoundStatus 'Автоматический поиск при запуске выключен.' $Script:C.Gray }
    })

# Элементы обнаружения размещены непосредственно над единственным рабочим
# списком баз; отдельная таблица обнаружения и промежуточный этап добавления удалены.
foreach ($ctl in @($btnFoundScan, $btnFoundFolder, $chkFoundAuto, $lblFoundStatus)) {
    try {
        if ($ctl.Parent) { [void]$ctl.Parent.Controls.Remove($ctl) }
        $ctl.Margin = Pad 0 2 8 4
        [void]$ovDbBar.Controls.Add($ctl)
    } catch { }
}
[void]$ovDbBar.Controls.Add($btnScan)
try { $Script:Tip.SetToolTip($btnScan, 'Проверить доступность серверных портов в указанном диапазоне локальной сети') } catch { }
$btnFoundScan.Text = 'Полное сканирование'
$btnFoundFolder.Text = 'Добавить папку поиска'
$chkFoundAuto.Text = 'Автопоиск при запуске'
$chkFoundAuto.AutoSize = $true
$lblFoundStatus.AutoSize = $true
$lblFoundStatus.Dock = 'None'
$lblFoundStatus.MaximumSize = Sz 760 0
$lblFoundStatus.Margin = Pad 4 8 4 4



function Get-RuPlural([int]$n, [string]$One, [string]$Few, [string]$Many) {
    $m10 = $n % 10; $m100 = $n % 100
    if ($m10 -eq 1 -and $m100 -ne 11) { return $One }
    if ($m10 -ge 2 -and $m10 -le 4 -and ($m100 -lt 12 -or $m100 -gt 14)) { return $Few }
    return $Many
}

function Get-DbTypeShort([string]$Kind) {
    if ($Kind -match 'Maria') { return 'MariaDB' }
    if ($Kind -match 'MySQL') { return 'MySQL' }
    if ($Kind -match 'Postgre') { return 'PostgreSQL' }
    if ($Kind -match 'MSSQL|SQL Server|MSSql') { return 'MS SQL' }
    if ($Kind -match 'OneC|1C|1С') { return '1С' }
    if ($Kind -match 'File|Файл') { return 'Файлы' }
    if ($Kind) { return $Kind }
    return '—'
}

function Get-DbStatusColor([string]$Status) {
    if ($Status -match 'Не найдена|Недоступна|недоступ|не отвечает') { return $Script:C.Red }
    if ($Status -match 'Требуется настройка|учётные данные|учетные данные|остановлен|не запущен') { return $Script:C.Amber }
    if ($Status -match '^Найдена|^Доступна|^Задание включено') { return $Script:C.Green }
    return $Script:C.Gray
}

function Set-JobEnabled($Job, [bool]$On) {
    if (-not $Job) { return }
    if ($Job -is [System.Collections.IDictionary]) { $Job['Enabled'] = $On; return }
    try { $Job.Enabled = $On } catch { try { $Job | Add-Member -NotePropertyName Enabled -NotePropertyValue $On -Force } catch { } }
}

# Понятное описание того, что именно будет скопировано, если задание ещё не
# создано. После создания задания используется более точное Get-JobWhat.
function Get-FoundWhat($f) {
    $kind = [string]$f.Kind
    if ($kind -eq 'OneC') {
        if ([string]$f.Server -and [string]$f.Database) { return "База 1С: $($f.Database)" }
        return 'Файловая база 1С'
    }
    if ($kind -eq 'File') { return 'Файловая база' }
    if ([string]$f.Database) { return "База: $($f.Database)" }
    return 'Все базы сервера'
}

function Get-MainTypeTitle([string]$Kind) {
    if ($Kind -eq 'OneC') { return '1С' }
    if ($Kind -eq 'File') { return 'Файловая база' }
    return (Get-DbTypeShort $Kind)
}

# Строки главного списка: все найденные базы плюс задания, добавленные вручную.
# Для найденной базы задание ищется по типу, серверу/пути и имени базы, чтобы
# галочка и задание всегда означали одно и то же и не появлялось дублей.
function Get-MainDbRows {
    $rows = New-Object System.Collections.Generic.List[object]
    $used = New-Object System.Collections.Generic.List[object]
    # Индекс заданий по типу: без него Get-JobForFound перебирает ВСЕ задания
    # для каждой найденной строки (O(N×M)). На сотнях баз и заданий перерисовка
    # главного списка на слабой машине заметно подвисает — с индексом проверка
    # пропорциональна числу заданий нужного типа.
    $jobsByType = @{}
    foreach ($j in @($Script:Config.Jobs)) {
        $jt = [string]$j.Type
        if (-not $jobsByType.ContainsKey($jt)) { $jobsByType[$jt] = New-Object System.Collections.Generic.List[object] }
        [void]$jobsByType[$jt].Add($j)
    }
    # Каждая найденная запись строится изолированно. Раньше одна повреждённая
    # или неполная запись могла вызвать исключение и оборвать создание ВСЕГО
    # списка: обнаружение завершалось, а таблица оставалась пустой. Теперь
    # проблемная запись всё равно показывается со статусом «Требуется настройка».
    foreach ($f in @($Script:FoundItems)) {
        if ($null -eq $f) { continue }
        try {
            $ft = Get-FoundJobType ([string]$f.Kind)
            $pool = @()
            if ($jobsByType.ContainsKey($ft)) { $pool = $jobsByType[$ft] }
            $j = Get-JobForFound $f $pool
            if ($j) { [void]$used.Add($j) }
            $status = [string]$f.Status
            if (-not $status) { $status = 'Найдена' }
            $name = [string]$f.Name
            if (-not $name) { $name = [string]$f.Database }
            if (-not $name) { $name = '(без названия)' }
            $loc = [string]$f.Location
            if (-not $loc) { $loc = [string]$f.Path }
            if (-not $loc -and $j) { $loc = Get-JobTarget $j }
            if (-not $loc) { $loc = [string]$f.Server }
            $can = $false
            if ($j) { $can = $true } elseif ($f.Database -or $f.Path) { $can = $true }
            # База показывается всегда. Если автоматически создать задание
            # нельзя (например, найден только сервер без списка баз и без
            # сохранённого подключения), честно помечаем это в статусе.
            if (-not $j -and -not $can) { $status = 'Требуется настройка' }
            $what = Get-FoundWhat $f
            if ($j) { $what = Get-JobWhat $j }
            [void]$rows.Add([pscustomobject]@{
                    Name = $name; Type = (Get-MainTypeTitle ([string]$f.Kind)); Location = $loc
                    What = $what; Status = $status; Found = $f; Job = $j; CanSelect = $can
                })
        } catch {
            $badName = [string]$f.Name
            if (-not $badName) { $badName = [string]$f.Database }
            if (-not $badName) { $badName = '(запись обнаружения)' }
            $badLoc = [string]$f.Location
            if (-not $badLoc) { $badLoc = [string]$f.Path }
            if (-not $badLoc) { $badLoc = [string]$f.Server }
            [void]$rows.Add([pscustomobject]@{
                    Name = $badName; Type = (Get-MainTypeTitle ([string]$f.Kind)); Location = $badLoc
                    What = 'Данные обнаружения'; Status = 'Требуется настройка'; Found = $f; Job = $null; CanSelect = $false
                })
        }
    }
    foreach ($j in @($Script:Config.Jobs)) {
        if ($null -eq $j) { continue }
        try {
            $hit = $false
            foreach ($u in $used) { if ([object]::ReferenceEquals($u, $j)) { $hit = $true; break } }
            if ($hit) { continue }
            $en = Get-BoolOr $j.Enabled $true
            $jn = [string]$j.Name
            if (-not $jn) { $jn = '(без названия)' }
            [void]$rows.Add([pscustomobject]@{
                    Name = $jn; Type = (Get-MainTypeTitle ([string]$j.Type)); Location = (Get-JobTarget $j)
                    What = (Get-JobWhat $j); Status = $(if ($en) { 'Настроено вручную' } else { 'Задание выключено' }); Found = $null; Job = $j; CanSelect = $true
                })
        } catch {
            $jn = [string]$j.Name
            if (-not $jn) { $jn = '(задание без названия)' }
            [void]$rows.Add([pscustomobject]@{
                    Name = $jn; Type = 'Задание'; Location = ''
                    What = 'Настройки задания'; Status = 'Требуется настройка'; Found = $null; Job = $j; CanSelect = $false
                })
        }
    }
    return $rows
}

function Get-MainSelectedRow {
    if ($lvOv.SelectedItems.Count -eq 0) { return $null }
    return $lvOv.SelectedItems[0].Tag
}

# Открытие настроек строки главного списка. Если задания ещё нет, редактор
# получает шаблон найденной базы; задание создаётся только после «Сохранить»,
# поэтому отмена не добавляет лишнюю запись.
function Open-MainRowEditor($r) {
    if ($null -eq $r) { return }
    $res = $null
    if (-not $r.Job) {
        if (-not $r.CanSelect) {
            Show-Msg 'Для этой строки недостаточно данных, чтобы создать задание. Откройте настройки базы и укажите необходимые параметры подключения либо добавьте базу вручную.' 'Information' 'OK' $main
            return
        }
        $tpl = New-JobFromFound $r.Found
        if (-not $tpl) {
            Set-Status 'Не удалось подготовить задание: проверьте название базы и путь.' $Script:C.Amber
            return
        }
        $res = Show-JobEditor -Job $null -Owner $main -Template $tpl
        if ($res) {
            [void]$Script:Config.Jobs.Add($res)
            $r.Job = $res
        }
    } else {
        $res = Show-JobEditor -Job $r.Job -Owner $main
        if ($res) {
            $idx = $Script:Config.Jobs.IndexOf($r.Job)
            if ($idx -ge 0) { $Script:Config.Jobs[$idx] = $res } else { [void]$Script:Config.Jobs.Add($res) }
            $r.Job = $res
        }
    }
    if (-not $res) { return }
    $ok = Save-Config -Quiet
    Update-Header
    try { Update-Overview } catch { }
    if (-not $ok) { Set-Status 'Настройки изменены, но сохранить их не удалось. Проверьте права на файл настроек.' $Script:C.Red }
    else { Set-Status 'Настройки базы сохранены.' $Script:C.Green }
}

function Update-MainActions {
    $r = Get-MainSelectedRow
    try { $btnMainEdit.Enabled = ($null -ne $r) } catch { }
    try { $btnMainDel.Enabled = ($null -ne $r -and $null -ne $r.Job) } catch { }
    try { $btnMainTest.Enabled = ($null -ne $r -and $null -ne $r.Job) } catch { }
}

function Update-MainSummary {
    $all = 0; $sel = 0; $found = 0
    try { $all = $lvOv.Items.Count } catch { $all = 0 }
    try { $found = @($Script:FoundItems).Count } catch { $found = 0 }
    try { foreach ($it in $lvOv.Items) { if ($it.Checked) { $sel++ } } } catch { }
    try {
        if ($all -gt $found) { $lblOvAll.Text = "Всего найдено баз: $found (в списке: $all)" }
        else { $lblOvAll.Text = "Всего найдено баз: $found" }
    } catch { }
    try {
        $lblOvSel.Text = "Выбрано для резервирования: $sel"
        $lblOvSel.ForeColor = $(if ($sel -gt 0) { $Script:C.Text } else { $Script:C.Gray })
    } catch { }
    try {
        if ($sel -gt 0) {
            $b = Get-RuPlural $sel 'база' 'базы' 'баз'
            $btnRun.Text = "Запустить для отмеченных баз ($sel $b)"
        } else { $btnRun.Text = 'Запустить для отмеченных баз' }
        $btnRun.Enabled = ($sel -gt 0)
    } catch { }
}

function Update-MainList {
    $rows = @(Get-MainDbRows)
    $Script:Populating = $true
    try {
        $lvOv.BeginUpdate()
        try {
            $lvOv.Items.Clear()
            $badRows = 0
            foreach ($r in $rows) {
                try {
                    # Первая колонка - только галочка «Резервировать». Название
                    # начинается со второй колонки, поэтому выбор виден отдельно.
                    $it = New-Object System.Windows.Forms.ListViewItem('')
                    [void]$it.SubItems.Add([string]$r.Name)
                    [void]$it.SubItems.Add([string]$r.Type)
                    [void]$it.SubItems.Add([string]$r.Location)
                    [void]$it.SubItems.Add([string]$r.What)
                    [void]$it.SubItems.Add([string]$r.Status)
                    $it.Tag = $r
                    $on = $false
                    if ($r.Job) { $on = Get-BoolOr $r.Job.Enabled $true }
                    $it.Checked = [bool]$on
                    $it.ForeColor = Get-DbStatusColor ([string]$r.Status)
                    [void]$lvOv.Items.Add($it)
                } catch {
                    $badRows++
                    $it = New-Object System.Windows.Forms.ListViewItem('')
                    [void]$it.SubItems.Add('(запись списка)')
                    [void]$it.SubItems.Add('—')
                    [void]$it.SubItems.Add('')
                    [void]$it.SubItems.Add('Данные обнаружения')
                    [void]$it.SubItems.Add('Требуется настройка')
                    $it.ForeColor = $Script:C.Amber
                    [void]$lvOv.Items.Add($it)
                }
            }
            Set-ListViewBanding $lvOv
        } finally { $lvOv.EndUpdate() }
    } finally { $Script:Populating = $false }
    try { $lblOvJobs.Text = 'Базы данных' } catch { }
    if ($rows.Count -eq 0) {
        $lblOvHint.Text = 'Базы пока не найдены. Запустите быстрый поиск или полное сканирование. Можно добавить папку для поиска.'
        $lblOvHint.ForeColor = $Script:C.Gray
    } else {
        $lblOvHint.Text = 'Список формируется автоматически. Двойной щелчок или контекстное меню открывает действия выбранной базы. Галочка включает её в резервное копирование.'
        $lblOvHint.ForeColor = $Script:C.Gray
    }
    if ($badRows -gt 0) {
        $lblOvHint.Text = "Часть записей показана в упрощённом виде: $badRows. Проверьте исходные данные обнаружения."
        $lblOvHint.ForeColor = $Script:C.Amber
    }
    Update-MainSummary
    Update-MainActions
    & $fitOvCols
}

function Invoke-SelectAllDbs([bool]$On) {
    $changed = 0; $skipped = 0
    foreach ($it in @($lvOv.Items)) {
        $r = $it.Tag
        if (-not $r) { continue }
        if ($On) {
            if ($r.Job) {
                if (-not (Get-BoolOr $r.Job.Enabled $true)) { Set-JobEnabled $r.Job $true; $changed++ }
            } elseif ($r.CanSelect) {
                $j = New-JobFromFound $r.Found
                if ($j) { [void]$Script:Config.Jobs.Add($j); $r.Job = $j; $changed++ } else { $skipped++ }
            } else { $skipped++ }
        } else {
            if ($r.Job -and (Get-BoolOr $r.Job.Enabled $true)) { Set-JobEnabled $r.Job $false; $changed++ }
        }
    }
    if ($changed -gt 0) {
        $ok = Save-Config -Quiet
        Update-Header
        if (-not $ok) { Set-Status 'Не удалось сохранить выбор баз в конфигурации. Проверьте права на файл настроек.' $Script:C.Red }
        else { Set-Status "Выбор баз сохранён: включено $((@($Script:Config.Jobs | Where-Object { Get-BoolOr $_.Enabled $true })).Count)." $Script:C.Green }
    }
    if ($On -and $skipped -gt 0) { Set-Status "Не удалось включить баз: $skipped. Для них не хватает имени базы, пути или учётных данных." $Script:C.Amber }
    Update-MainList
}

function Update-Overview {
    param([switch]$NoList)
    $root = Get-BackupRoot
    # Доступность папки - запрос к диску (на сетевом пути заметно на каждом
    # обновлении). Кэшируем на 30 с, как Get-TaskState; создание папки
    # сбрасывает кэш, чтобы карточка сразу показала «папка доступна».
    if ($Script:FolderOkRoot -eq $root -and $Script:FolderOkAt -and ((Get-Date) - $Script:FolderOkAt).TotalSeconds -lt 30) {
        $exists = $Script:FolderOkVal
    } else {
        $exists = Test-Path -LiteralPath $root
        $Script:FolderOkRoot = $root
        $Script:FolderOkAt = Get-Date
        $Script:FolderOkVal = $exists
    }
    $cardFolder.Value.Text = $root
    $cardFolder.Value.ForeColor = $Script:C.Text
    try { $Script:Tip.SetToolTip($cardFolder.Value, $root) } catch { }
    if ($exists) { $cardFolder.Value.Text = "$root`nпапка доступна" } else { $cardFolder.Value.Text = "$root`nбудет создана при первом запуске"; }
    $lr = $Script:LastRun
    if ($lr) { $cardLast.Value.Text = "$($lr.When)`n$($lr.Text.ToLower())"; $cardLast.Value.ForeColor = Get-CodeColor $lr.Code; try { $Script:Tip.SetToolTip($cardLast.Value, "$($lr.When) - $($lr.Text)") } catch { } }
    else { $cardLast.Value.Text = 'Запусков ещё не было'; $cardLast.Value.ForeColor = $Script:C.Gray }
    if (-not $Script:AllowTaskQuery) { $cardNext.Value.Text = 'проверяется...'; $cardNext.Value.ForeColor = $Script:C.Gray }
    else {
        $st = Get-TaskState
        $s = $Script:Config.Schedule
        if ($st -and $st.Info -and $st.Info.NextRunTime) {
            $cardNext.Value.Text = "$($st.Info.NextRunTime.ToString('dd.MM.yyyy HH:mm'))`n$(if (Get-BoolOr $s.Daily $true) { 'ежедневно' } else { 'по дням недели' }), в $($s.Time)"
            $cardNext.Value.ForeColor = $Script:C.Text
            try { $Script:Tip.SetToolTip($cardNext.Value, "Следующий запуск: $($st.Info.NextRunTime.ToString('dd.MM.yyyy HH:mm'))") } catch { }
        } else {
            $cardNext.Value.Text = 'Автоматический бэкап не настроен'
            $cardNext.Value.ForeColor = $Script:C.Amber
        }
    }
    if (-not $NoList) { Update-MainList }
}

# Контекстное меню связывает основные действия с конкретной выбранной базой.
# Никаких пунктов без обработчиков: недоступные действия блокируются по состоянию строки.
$mainDbMenu = New-Object System.Windows.Forms.ContextMenuStrip
$miDbEdit = New-Object System.Windows.Forms.ToolStripMenuItem('Настроить базу')
$miDbDuplicate = New-Object System.Windows.Forms.ToolStripMenuItem('Создать копию задания')
$miDbTest = New-Object System.Windows.Forms.ToolStripMenuItem('Проверить подключение')
$miDbBackup = New-Object System.Windows.Forms.ToolStripMenuItem('Создать копию в основной папке')
$miDbDelete = New-Object System.Windows.Forms.ToolStripMenuItem('Удалить задание')
[void]$mainDbMenu.Items.Add($miDbEdit)
[void]$mainDbMenu.Items.Add($miDbDuplicate)
[void]$mainDbMenu.Items.Add($miDbTest)
[void]$mainDbMenu.Items.Add($miDbBackup)
[void]$mainDbMenu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$mainDbMenu.Items.Add($miDbDelete)
$lvOv.ContextMenuStrip = $mainDbMenu
$lvOv.Add_MouseDown({
    param($sender, $e)
    if ($e.Button -ne [System.Windows.Forms.MouseButtons]::Right) { return }
    $hit = $lvOv.GetItemAt($e.X, $e.Y)
    if ($null -eq $hit) {
        # Щелчок по пустому месту не должен оставлять активным предыдущее задание:
        # иначе контекстное меню могло бы запустить действие не для той строки.
        foreach ($selected in @($lvOv.SelectedItems)) { $selected.Selected = $false }
        return
    }
    foreach ($selected in @($lvOv.SelectedItems)) { $selected.Selected = $false }
    $hit.Selected = $true
    $hit.Focused = $true
})
$mainDbMenu.Add_Opening({
    param($sender, $e)
    $r = Get-MainSelectedRow
    if ($null -eq $r) { $e.Cancel = $true; return }
    $miDbEdit.Enabled = $true
    $miDbDuplicate.Enabled = ($null -ne $r.Job)
    $miDbTest.Enabled = ($null -ne $r.Job)
    $miDbBackup.Enabled = ($null -ne $r.Job -and (Get-BoolOr $r.Job.Enabled $true))
    $miDbDelete.Enabled = ($null -ne $r.Job)
})
$miDbEdit.Add_Click({ Open-MainRowEditor (Get-MainSelectedRow) })
$miDbDuplicate.Add_Click({
    $r = Get-MainSelectedRow
    if (-not $r -or -not $r.Job) { return }
    $copy = Copy-Dict $r.Job
    $baseName = [string]$r.Job.Name
    $newName = "$baseName (копия)"
    $suffix = 2
    while (@($Script:Config.Jobs | Where-Object { [string]$_.Name -eq $newName }).Count -gt 0) { $newName = "$baseName (копия $suffix)"; $suffix++ }
    $copy['Name'] = $newName
    $result = Show-JobEditor -Job $copy -Owner $main
    if ($result) {
        [void]$Script:Config.Jobs.Add($result)
        $saved = Save-Config -Quiet
        Update-Header
        Update-Overview
        if ($saved) { Set-Status "Создана копия задания «$($result.Name)»." $Script:C.Green }
        else { Set-Status 'Копия задания создана, но сохранить настройки не удалось.' $Script:C.Red }
    }
})
$miDbTest.Add_Click({ if ($btnMainTest.Enabled) { $btnMainTest.PerformClick() } })
$miDbDelete.Add_Click({ if ($btnMainDel.Enabled) { $btnMainDel.PerformClick() } })
$miDbBackup.Add_Click({
    $r = Get-MainSelectedRow
    if (-not $r -or -not $r.Job) { return }
    $jobName = ([string]$r.Job.Name).Trim()
    if (-not $jobName) {
        Show-Msg 'У этого задания не заполнено название. Откройте настройки базы и укажите название перед запуском.' 'Warning' 'OK' $main
        return
    }
    $root = Get-BackupRoot
    $question = "Создать резервную копию базы «$($r.Name)»?`n`nКопия будет сохранена в основную папку:`n$root"
    if ((Show-Msg $question 'Question' 'YesNo' $main) -ne 'Yes') { return }
    if (-not (Save-Config -Quiet)) {
        Show-Msg "Не удалось сохранить настройки перед запуском:`n$($Script:LastSaveError)" 'Error' 'OK' $main
        Set-Status 'Резервное копирование не запущено: настройки не сохранены.' $Script:C.Red
        return
    }
    $code = Invoke-BackendUi -ExtraArgs @('-JobName', $jobName) -Title "Резервное копирование: $jobName" -IsTest $false -Owner $main -ShotName 'backup-main-row'
    Update-LastRunInfo
    Update-Header
    try { Update-Overview } catch { }
    if ($code -eq 0) { Set-Status "Резервная копия базы «$($r.Name)» создана в основной папке." $Script:C.Green }
    elseif ($code -eq 1) { Set-Status "Копия базы «$($r.Name)» создана с предупреждениями. Проверьте журнал." $Script:C.Amber }
    elseif ($code -ge 2) { Set-Status "Не удалось создать копию базы «$($r.Name)». Проверьте журнал." $Script:C.Red }
    else { Set-Status 'Не удалось запустить резервное копирование. Проверьте журнал программы.' $Script:C.Red }
})
$lvOv.Add_DoubleClick({
        Open-MainRowEditor (Get-MainSelectedRow)
    })
$lvOv.Add_SelectedIndexChanged({ Update-MainActions })
$lvOv.Add_ItemChecked({
        param($s, $e)
        if ($Script:Populating -or -not $Script:UiReady -or $Script:SelfTest) { return }
        $r = $e.Item.Tag
        if (-not $r) { return }
        if ($e.Item.Checked) {
            if (-not $r.Job -and -not $r.CanSelect) {
                $Script:Populating = $true; $e.Item.Checked = $false; $Script:Populating = $false
                Show-Msg 'Эту базу нельзя включить автоматически: не хватает имени базы, пути или учётных данных. Откройте настройки этой базы и укажите необходимые параметры подключения либо добавьте задание вручную.' 'Information' 'OK' $main
                return
            }
            if (-not $r.Job) {
                $j = New-JobFromFound $r.Found
                if ($j) { [void]$Script:Config.Jobs.Add($j); $r.Job = $j }
                else {
                    $Script:Populating = $true; $e.Item.Checked = $false; $Script:Populating = $false
                    Set-Status 'Не удалось создать задание для этой базы: проверьте её параметры.' $Script:C.Amber
                    return
                }
            }
            Set-JobEnabled $r.Job $true
        } else {
            if ($r.Job) {
                # Задание «все базы сервера» относится сразу к нескольким строкам.
                # Снятие галочки с одной базы не должно молча выключать все остальные.
                $dbs = @($r.Job.Databases | ForEach-Object { [string]$_ })
                if ($dbs -contains '*') {
                    $Script:Populating = $true; $e.Item.Checked = $true; $Script:Populating = $false
                    Show-Msg "Задание «$($r.Job.Name)» настроено на все базы сервера. Чтобы исключить отдельную базу, откройте задание двойным щелчком и укажите список баз." 'Information' 'OK' $main
                    return
                }
                Set-JobEnabled $r.Job $false
            }
        }
        $ok = Save-Config -Quiet
        Update-Header
        Update-MainSummary
        if (-not $ok) { Set-Status 'Не удалось сохранить выбор баз в конфигурации. Проверьте права на файл настроек.' $Script:C.Red }
        else { Set-Status 'Выбор баз сохранён. Он останется прежним после перезапуска программы.' $Script:C.Green }
        # Полная перерисовка списка отложенно: одно задание может относиться к нескольким
        # строкам, и все галочки должны сразу показывать одинаковое состояние.
        try { $main.BeginInvoke([System.Action]{ Update-Overview }) | Out-Null } catch { }
    })
$btnOvRefresh.Add_Click({
        if ($Script:DiscJob) { Set-Status 'Поиск баз уже выполняется — дождитесь завершения.' $Script:C.Amber; return }
        Start-DiscoveryScan 'Quick'
    })
$btnOvAll.Add_Click({ Invoke-SelectAllDbs $true })
$btnOvNone.Add_Click({ Invoke-SelectAllDbs $false })

# Добавление базы выполняется из единого главного списка.
function Invoke-AddJob {
    $r = Show-JobEditor -Job $null -Owner $main
    if ($r) {
        [void]$Script:Config.Jobs.Add($r)
        $saved = Save-Config -Quiet
        Update-Header
        Update-Overview
        if ($saved) { Set-Status "Задание «$($r.Name)» добавлено в главный список баз." $Script:C.Green }
        else { Set-Status 'Задание создано, но настройки не удалось сохранить. Проверьте права на файл конфигурации.' $Script:C.Red }
    }
}
$btnScan.Add_Click({ Show-ScanDialog })

# ===========================================================================
# Раздел: FTP / FTPS
# ===========================================================================
$ftpScroll = New-Ctl Panel @{ Dock = 'Fill'; AutoScroll = $true }
$ftpGrid = New-Grid 270
$chkFtp = New-Check 'Выгружать копии и отчёты на FTP-сервер'
$chkFtp.Font = $Script:FontBold
$rFtpOn = Add-Row $ftpGrid 'Выгрузка на FTP' $chkFtp 'Копии всегда сохраняются на этом компьютере. FTP - вторая копия на случай поломки диска, вируса-шифровальщика и т.п.' -Bold
$tbFtpHost = New-TextBox 380
$btnFtpFind = New-Button 'Найти в сети...'
# Адрес можно не вводить руками: кнопка сканирует локальную сеть на FTP
# (порт 21) и подставляет найденный сервер в поля настроек.
$rFtpHost = Add-Row $ftpGrid 'Адрес сервера' (New-Line @($tbFtpHost, $btnFtpFind)) 'Например ftp.example.com или 192.168.1.5 (без ftp://). Кнопка «Найти в сети...» сама найдёт FTP-серверы в локальной сети.'
$numFtpPort = New-Number 1 65535 21
$rFtpPort = Add-Row $ftpGrid 'Порт' $numFtpPort 'Обычно 21.'
$tbFtpUser = New-TextBox 300
$rFtpUser = Add-Row $ftpGrid 'Логин' $tbFtpUser 'Логин учётной записи на FTP-сервере, например backup. Это не учётная запись Windows.'
$tbFtpPass = New-PasswordBox
$rFtpPass = Add-Row $ftpGrid 'Пароль' $tbFtpPass 'Пароль от этой же учётной записи. Хранится в зашифрованном виде.'
$tbFtpDir = New-TextBox 380
$rFtpDir = Add-Row $ftpGrid 'Папка на сервере' $tbFtpDir 'Например /backups/office. Будет создана автоматически.'
$chkSsl = New-Check 'Шифровать соединение (FTPS) - если сервер поддерживает'
$chkPassive = New-Check 'Пассивный режим (рекомендуется; выключите, если загрузка зависает)'
$chkIgnoreCert = New-Check 'Не проверять сертификат сервера (только для своей локальной сети)'
$optPanel = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; AutoSize = $true; WrapContents = $false }
$optPanel.Controls.AddRange(@($chkSsl, $chkPassive, $chkIgnoreCert))
$rFtpOpt = Add-Row $ftpGrid 'Параметры соединения' $optPanel 'FTPS — шифрование, если сервер его поддерживает. Пассивный режим оставьте включённым (выключите, если загрузка зависает). «Не проверять сертификат» — только для своего сервера с самоподписанным сертификатом.'
$numFtpRet = New-Number 0 3650 30
$rFtpRet = Add-Row $ftpGrid 'Хранить копии на FTP, дней' $numFtpRet '0 - никогда не удалять. Последние копии (см. раздел «Папка и хранение копий») не удаляются никогда.'
$numFtpSpeed = New-Number 0 1000000 0 110
$rFtpSpeed = Add-Row $ftpGrid 'Ограничить скорость, КБ/с' $numFtpSpeed '0 - без ограничения. Например 2000 (около 2 МБ/с), чтобы выгрузка днём не занимала весь интернет.'
$chkFtpLogs = New-Check 'Выгружать отчёты (логи) на FTP'
$chkTranslit = New-Check 'Писать русские имена файлов латиницей (рекомендуется)'
$opt2 = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; AutoSize = $true; WrapContents = $false }
$opt2.Controls.AddRange(@($chkFtpLogs, $chkTranslit))
$rFtpOpt2 = Add-Row $ftpGrid 'Дополнительно' $opt2 'Отчёты — логи запусков. Латиница — для FTP-серверов, которые не понимают кириллицу в именах файлов.'
$btnFtpTest = New-Button 'Проверить подключение к FTP' 0 'accent'
$rFtpTest = Add-Row $ftpGrid '' $btnFtpTest 'Проверка входа, создания папки, записи и удаления тестового файла.'
$ftpScroll.Controls.Add($ftpGrid)
$tabFtp.Controls.Add($ftpScroll)

$applyFtpEnabled = {
    foreach ($r in @($rFtpHost, $rFtpPort, $rFtpUser, $rFtpPass, $rFtpDir, $rFtpOpt, $rFtpRet, $rFtpSpeed, $rFtpOpt2, $rFtpTest)) { $r.Holder.Enabled = $chkFtp.Checked }
    $chkIgnoreCert.Enabled = $chkFtp.Checked -and $chkSsl.Checked
}
$chkFtp.Add_CheckedChanged({ & $applyFtpEnabled })
$chkSsl.Add_CheckedChanged({ & $applyFtpEnabled })

function Write-FtpTab {
    $x = $Script:Config.Ftp
    $chkFtp.Checked = Get-BoolOr $x.Enabled $false
    $tbFtpHost.Text = [string]$x.Host
    $numFtpPort.Value = [Math]::Max(1, (Get-IntOr $x.Port 21))
    $tbFtpUser.Text = [string]$x.User
    $tbFtpPass.Text = ''
    if ($x.Password) { $rFtpPass.Hint.Text = 'Пароль сохранён (зашифрован). Оставьте поле пустым, чтобы не менять.' }
    else { $rFtpPass.Hint.Text = 'Пароль от этой же учётной записи. Хранится в зашифрованном виде.' }
    $tbFtpDir.Text = [string]$x.RemoteDir
    $chkSsl.Checked = Get-BoolOr $x.UseSsl $false
    $chkPassive.Checked = Get-BoolOr $x.Passive $true
    $chkIgnoreCert.Checked = Get-BoolOr $x.IgnoreCertErrors $false
    $numFtpRet.Value = [Math]::Min(3650, [Math]::Max(0, (Get-IntOr $x.RetentionDays 30)))
    $chkFtpLogs.Checked = Get-BoolOr $x.UploadLogs $true
    $chkTranslit.Checked = Get-BoolOr $x.Transliterate $true
    $numFtpSpeed.Value = [Math]::Min(1000000, [Math]::Max(0, (Get-IntOr $x.MaxSpeedKBps 0)))
    & $applyFtpEnabled
}

function Read-FtpTab {
    $x = $Script:Config.Ftp
    $x['Enabled'] = $chkFtp.Checked
    $x['Host'] = ($tbFtpHost.Text.Trim() -replace '^(ftps?://)', '').TrimEnd('/')
    $x['Port'] = [int]$numFtpPort.Value
    $x['User'] = $tbFtpUser.Text.Trim()
    if ($x['Enabled'] -and (-not [string]$x['Host'] -or -not [string]$x['User'])) {
        # Без адреса и логина загрузка невозможна: не сохраняем включённый FTP,
        # иначе следующий бэкап упрётся в проверку настроек и остановится.
        $x['Enabled'] = $false
        $chkFtp.Checked = $false
        if (-not $Script:SelfTest) {
            $miss = @()
            if (-not [string]$x['Host']) { $miss += 'адрес сервера' }
            if (-not [string]$x['User']) { $miss += 'логин' }
            Show-Msg "FTP включён, но не задан $($miss -join ' и ').`n`nГалка снята: копии будут только локальными. Чтобы включить выгрузку, укажите адрес и логин." 'Warning' 'OK' $main
        }
    }
    if ($tbFtpPass.Text) {
        $x['Password'] = Protect-Secret $tbFtpPass.Text
        $tbFtpPass.Text = ''
        $rFtpPass.Hint.Text = 'Пароль сохранён (зашифрован). Оставьте поле пустым, чтобы не менять.'
    }
    $d = $tbFtpDir.Text.Trim()
    if (-not $d) { $d = '/backups' }
    $x['RemoteDir'] = $d
    $x['UseSsl'] = $chkSsl.Checked
    $x['Passive'] = $chkPassive.Checked
    $x['IgnoreCertErrors'] = $chkIgnoreCert.Checked
    $x['RetentionDays'] = [int]$numFtpRet.Value
    $x['UploadLogs'] = $chkFtpLogs.Checked
    $x['Transliterate'] = $chkTranslit.Checked
    $x['MaxSpeedKBps'] = [int]$numFtpSpeed.Value
}

$btnFtpTest.Add_Click({
        Read-FtpTab
        $x = $Script:Config.Ftp
        if (-not $x.Host -or -not $x.User) { Show-Msg 'Заполните адрес сервера и логин.' 'Warning' 'OK' $main; return }
        Save-Config -Quiet
        [void](Invoke-BackendUi -ExtraArgs @('-TestOnly', '-FtpOnly') -Title 'Проверка подключения к FTP' -IsTest $true -Owner $main -ShotName 'test-ftp')
    })

# ---------------------------------------------------------------------------
# Поиск FTP-серверов в локальной сети (порт 21) с чтением приветствия.
# Возвращает @{ Host; Port } выбранного сервера или $null, если закрыто
# без выбора. Используется из раздела «FTP / FTPS» и из мастера настройки.
# ---------------------------------------------------------------------------
function Show-FtpScanDialog {
    return Show-NetScanDialog -Mode Ftp
}

$btnFtpFind.Add_Click({
        $sel = Show-FtpScanDialog
        if ($sel) {
            $tbFtpHost.Text = [string]$sel.Host
            $numFtpPort.Value = [Math]::Min(65535, [Math]::Max(1, [int]$sel.Port))
            $rFtpHost.Hint.Text = "Найдено в сети и подставлено: $($sel.Host):$($sel.Port). Осталось ввести логин и пароль."
            $rFtpHost.Hint.ForeColor = $Script:C.Green
        }
    })

# ===========================================================================
# Раздел: Облачное хранение
# ===========================================================================
$Script:CloudKinds = [ordered]@{
    'yandex' = 'Яндекс Диск'
    'webdav' = 'WebDAV (Nextcloud, ownCloud, NAS, Mail.ru и др.)'
    's3'     = 'S3-хранилище (Yandex Cloud, VK Cloud, Selectel, MinIO, AWS)'
    'sftp'   = 'SFTP-сервер (через WinSCP)'
    'rclone' = 'Google Drive, OneDrive, Dropbox и др. (через rclone)'
}
function Get-CloudKindTitle([string]$k) {
    $t = $Script:CloudKinds[$k.ToLowerInvariant()]
    if (-not $t) { return $k }
    return ($t -replace '\s*\(.*$', '')
}
$clScroll = New-Ctl Panel @{ Dock = 'Fill'; AutoScroll = $true }
$clGrid = New-Grid 270
$chkCloud = New-Check 'Выгружать копии в облако или на SFTP-сервер'
$chkCloud.Font = $Script:FontBold
$rClOn = Add-Row $clGrid 'Выгрузка в облако' $chkCloud 'Ещё одна копия вне офиса - на случай пожара, кражи или вируса-шифровальщика. Работает вместе с FTP или вместо него.' -Bold
$cbClKind = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; Width = 440 }
[void]$cbClKind.Items.AddRange([object[]]@($Script:CloudKinds.Values))
$rClKind = Add-Row $clGrid 'Куда выгружать' $cbClKind ' '
$tbClUrl = New-TextBox 440
$rClUrl = Add-Row $clGrid 'Адрес' $tbClUrl ' '
$tbClHost = New-TextBox 300
$numClPort = New-Number 1 65535 22 80
$rClHost = Add-Row $clGrid 'Сервер и порт' (New-Line @($tbClHost, $numClPort)) 'Например sftp.example.com, порт обычно 22.'
$tbClBucket = New-TextBox 300
$rClBucket = Add-Row $clGrid 'Бакет' $tbClBucket 'Имя бакета (создайте его заранее в консоли хранилища).'
$tbClRegion = New-TextBox 200
$rClRegion = Add-Row $clGrid 'Регион' $tbClRegion 'Например ru-central1 (Yandex Cloud), ru-msk (VK Cloud), us-east-1. Пусто - us-east-1.'
$tbClAccess = New-TextBox 300
$rClAccess = Add-Row $clGrid 'Access Key' $tbClAccess 'Идентификатор ключа доступа (статический ключ сервисного аккаунта).'
$tbClSecret = New-PasswordBox
$rClSecret = Add-Row $clGrid 'Secret Key' $tbClSecret 'Хранится в зашифрованном виде.'
$tbClUser = New-TextBox 300
$rClUser = Add-Row $clGrid 'Логин' $tbClUser ' '
$tbClPass = New-PasswordBox
$rClPass = Add-Row $clGrid 'Пароль' $tbClPass ' '
$tbClKey = New-TextBox 300
$btnClKey = New-Button 'Обзор...'
$rClKey = Add-Row $clGrid 'Файл ключа (.ppk)' (New-Line @($tbClKey, $btnClKey)) 'Необязательно: вход по ключу вместо пароля (ключ в формате PuTTY .ppk).'
$tbClHostKey = New-TextBox 440
$rClHostKey = Add-Row $clGrid 'Отпечаток ключа сервера' $tbClHostKey 'Обязательно: отпечаток SSH-ключа сервера. Получите проверенный fingerprint у администратора сервера. Без него подключение будет запрещено.'
$tbClRemote = New-TextBox 300
$btnRclone = New-Button 'Настроить rclone...'
$rClRemote = Add-Row $clGrid 'Подключение rclone' (New-Line @($tbClRemote, $btnRclone)) 'Имя подключения и папка, например gdrive:Backups. Подключение создаётся один раз кнопкой «Настроить rclone...» (откроется окно, в нём нужно войти в аккаунт Google).'
$tbClDir = New-TextBox 300
$rClDir = Add-Row $clGrid 'Папка в облаке' $tbClDir 'Например backups/office. Будет создана автоматически.'
$numClRet = New-Number 0 3650 30
$rClRet = Add-Row $clGrid 'Хранить копии в облаке, дней' $numClRet '0 - никогда не удалять. Последние копии (см. раздел «Папка и хранение копий») не удаляются никогда.'
$numClSpeed = New-Number 0 1000000 0 110
$rClSpeed = Add-Row $clGrid 'Ограничить скорость, КБ/с' $numClSpeed '0 - без ограничения.'
$chkClLogs = New-Check 'Выгружать отчёты (логи) в облако'
$rClLogs = Add-Row $clGrid 'Дополнительно' $chkClLogs 'Отчёты — логи запусков будут лежать в папке Logs внутри папки копий.'
$btnClTest = New-Button 'Проверить подключение' 0 'accent'
$rClTest = Add-Row $clGrid '' $btnClTest 'Проверка входа, создания папки, записи и удаления тестового файла.'
$clScroll.Controls.Add($clGrid)
$tabCloud.Controls.Add($clScroll)
$Script:ClKindKeys = @($Script:CloudKinds.Keys)

$applyCloud = {
    $k = $Script:ClKindKeys[[Math]::Max(0, $cbClKind.SelectedIndex)]
    $on = $chkCloud.Checked
    $clGrid.SuspendLayout()
    $vis = @{
        Url = @('yandex', 'webdav', 's3'); Host = @('sftp'); Bucket = @('s3'); Region = @('s3'); Access = @('s3'); Secret = @('s3')
        User = @('yandex', 'webdav', 'sftp'); Pass = @('yandex', 'webdav', 'sftp'); Key = @('sftp'); HostKey = @('sftp'); Remote = @('rclone'); Dir = @('yandex', 'webdav', 's3', 'sftp')
    }
    $map = @{ Url = $rClUrl; Host = $rClHost; Bucket = $rClBucket; Region = $rClRegion; Access = $rClAccess; Secret = $rClSecret; User = $rClUser; Pass = $rClPass; Key = $rClKey; HostKey = $rClHostKey; Remote = $rClRemote; Dir = $rClDir }
    foreach ($n in $vis.Keys) { Set-RowVisible $map[$n] ($vis[$n] -contains $k) }
    switch ($k) {
        'yandex' {
            $rClKind.Hint.Text = 'Подходит обычный Яндекс ID. Пароль - не основной, а «пароль приложения»: id.yandex.ru -> Безопасность -> Пароли приложений -> «Файлы (WebDAV)».'
            $rClUrl.Hint.Text = 'Можно не менять: https://webdav.yandex.ru'
            $rClUser.Hint.Text = 'Логин Яндекса (без @yandex.ru).'
            $rClPass.Hint.Text = 'Пароль приложения для WebDAV. Хранится в зашифрованном виде.'
        }
        'webdav' {
            $rClKind.Hint.Text = 'Любой сервер с поддержкой WebDAV: Nextcloud, ownCloud, Synology/QNAP, Облако Mail.ru (https://webdav.cloud.mail.ru) и др.'
            $rClUrl.Hint.Text = 'Например https://cloud.example.com/remote.php/dav/files/ivan'
            $rClUser.Hint.Text = 'Логин на сервере.'
            $rClPass.Hint.Text = 'Хранится в зашифрованном виде.'
        }
        's3' {
            $rClKind.Hint.Text = 'Объектное хранилище S3. Файл до 5 ГБ за раз - для больших баз включите сжатие.'
            $rClUrl.Hint.Text = 'Адрес (endpoint), например https://storage.yandexcloud.net, https://hb.ru-msk.vkcs.cloud, https://s3.amazonaws.com'
        }
        'sftp' {
            $rClKind.Hint.Text = 'Защищённая выгрузка на свой сервер по SSH. Нужна бесплатная программа WinSCP (см. раздел «Папка и хранение копий»).'
            $rClUser.Hint.Text = 'Пользователь SSH на сервере.'
            $rClPass.Hint.Text = 'Хранится в зашифрованном виде. Можно не заполнять при входе по ключу.'
            $rClDir.Hint.Text = 'Например backups/office - путь от домашней папки пользователя, или /srv/backups.'
        }
        'rclone' { $rClKind.Hint.Text = 'Через бесплатную программу rclone: Google Drive, OneDrive, Dropbox, Mega, pCloud и десятки других. Нужен rclone.exe (см. раздел «Папка и хранение копий»).' }
    }
    if ($k -ne 'sftp') { $rClDir.Hint.Text = 'Например backups/office. Будет создана автоматически.' }
    $clGrid.ResumeLayout()
    foreach ($r in @($rClKind, $rClUrl, $rClHost, $rClBucket, $rClRegion, $rClAccess, $rClSecret, $rClUser, $rClPass, $rClKey, $rClHostKey, $rClRemote, $rClDir, $rClRet, $rClSpeed, $rClLogs, $rClTest)) { $r.Holder.Enabled = $on }
}
$chkCloud.Add_CheckedChanged({ & $applyCloud })
$cbClKind.Add_SelectedIndexChanged({
        if ($Script:ClKindKeys[$cbClKind.SelectedIndex] -eq 'yandex' -and -not $tbClUrl.Text.Trim()) { $tbClUrl.Text = 'https://webdav.yandex.ru' }
        & $applyCloud
    })
$btnClKey.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = 'Файл закрытого ключа PuTTY'
        $dlg.Filter = 'Ключ PuTTY (*.ppk)|*.ppk|Все файлы (*.*)|*.*'
        if ($dlg.ShowDialog($main) -eq 'OK') { $tbClKey.Text = $dlg.FileName }
    })
$btnRclone.Add_Click({
        if ($null -eq $Script:ToolsInfo) { Update-ToolsInfo }
        $rc = [string]$Script:ToolsInfo['rclone']
        if (-not $rc) {
            if ((Show-Msg "Программа rclone не найдена.`n`nСкачайте её с https://rclone.org/downloads/ (файл rclone.exe), затем укажите путь в разделе «Папка и хранение копий» -> «Программы для копирования».`n`nОткрыть страницу загрузки?" 'Question' 'YesNo' $main) -eq 'Yes') { Start-Process 'https://rclone.org/downloads/' }
            return
        }
        Show-Msg "Сейчас откроется окно настройки rclone. Для Google Drive:`n`n1. n - новое подключение, имя: gdrive`n2. Тип хранилища: drive (Google Drive)`n3. client_id и client_secret - просто Enter`n4. scope: 1 (полный доступ)`n5. Остальное - Enter, на вопрос про браузер - y, войдите в Google и разрешите доступ`n6. q - выход`n`nЗатем в поле «Подключение rclone» напишите: gdrive:Backups" 'Information' 'OK' $main
        Start-Process -FilePath $rc -ArgumentList 'config'
    })

function Write-CloudTab {
    $x = $Script:Config.Cloud
    $chkCloud.Checked = Get-BoolOr $x.Enabled $false
    $idx = [Array]::IndexOf($Script:ClKindKeys, ([string]$x.Kind).ToLowerInvariant())
    $cbClKind.SelectedIndex = [Math]::Max(0, $idx)
    $tbClUrl.Text = [string]$x.Url
    $tbClHost.Text = [string]$x.Host
    $numClPort.Value = [Math]::Min(65535, [Math]::Max(1, (Get-IntOr $x.Port 22)))
    $tbClBucket.Text = [string]$x.Bucket
    $tbClRegion.Text = [string]$x.Region
    $tbClAccess.Text = [string]$x.AccessKey
    $tbClSecret.Text = ''
    if ($x.SecretKey) { $rClSecret.Hint.Text = 'Ключ сохранён (зашифрован). Оставьте пустым, чтобы не менять.' } else { $rClSecret.Hint.Text = 'Хранится в зашифрованном виде.' }
    $tbClUser.Text = [string]$x.User
    $tbClPass.Text = ''
    $tbClKey.Text = [string]$x.KeyFile
    $tbClHostKey.Text = [string]$x.HostKey
    $tbClRemote.Text = [string]$x.Remote
    $tbClDir.Text = [string]$x.RemoteDir
    $numClRet.Value = [Math]::Min(3650, [Math]::Max(0, (Get-IntOr $x.RetentionDays 30)))
    $numClSpeed.Value = [Math]::Min(1000000, [Math]::Max(0, (Get-IntOr $x.MaxSpeedKBps 0)))
    $chkClLogs.Checked = Get-BoolOr $x.UploadLogs $true
    & $applyCloud
    if ($x.Password) { $rClPass.Hint.Text = 'Пароль сохранён (зашифрован). Оставьте пустым, чтобы не менять.' }
}

function Read-CloudTab {
    $x = $Script:Config.Cloud
    $x['Enabled'] = $chkCloud.Checked
    $x['Kind'] = $Script:ClKindKeys[[Math]::Max(0, $cbClKind.SelectedIndex)]
    $x['Url'] = $tbClUrl.Text.Trim().TrimEnd('/')
    $x['Host'] = ($tbClHost.Text.Trim() -replace '^sftp://', '').TrimEnd('/')
    $x['Port'] = [int]$numClPort.Value
    $x['Bucket'] = $tbClBucket.Text.Trim()
    $x['Region'] = $tbClRegion.Text.Trim()
    $x['AccessKey'] = $tbClAccess.Text.Trim()
    if ($tbClSecret.Text) { $x['SecretKey'] = Protect-Secret $tbClSecret.Text.Trim(); $tbClSecret.Text = ''; $rClSecret.Hint.Text = 'Ключ сохранён (зашифрован). Оставьте пустым, чтобы не менять.' }
    $x['User'] = $tbClUser.Text.Trim()
    if ($tbClPass.Text) { $x['Password'] = Protect-Secret $tbClPass.Text; $tbClPass.Text = ''; $rClPass.Hint.Text = 'Пароль сохранён (зашифрован). Оставьте пустым, чтобы не менять.' }
    $x['KeyFile'] = $tbClKey.Text.Trim()
    $x['HostKey'] = $tbClHostKey.Text.Trim()
    $x['Remote'] = $tbClRemote.Text.Trim()
    $d = $tbClDir.Text.Trim().Trim('/')
    if (-not $d -and $x['Kind'] -ne 'rclone') { $d = 'backups' }
    $x['RemoteDir'] = $d
    $x['RetentionDays'] = [int]$numClRet.Value
    $x['MaxSpeedKBps'] = [int]$numClSpeed.Value
    $x['UploadLogs'] = $chkClLogs.Checked
}

$btnClTest.Add_Click({
        Read-CloudTab
        $x = $Script:Config.Cloud
        $miss = ''
        switch ($x.Kind) {
            { $_ -eq 'yandex' -or $_ -eq 'webdav' } { if (-not $x.Url -or -not $x.User -or -not $x.Password) { $miss = 'Заполните адрес, логин и пароль.' } }
            's3' { if (-not $x.Url -or -not $x.Bucket -or -not $x.AccessKey -or -not $x.SecretKey) { $miss = 'Заполните адрес, бакет, Access Key и Secret Key.' } }
            'sftp' { if (-not $x.Host -or -not $x.User) { $miss = 'Заполните сервер и логин.' } elseif (-not $x.HostKey -or $x.HostKey.Trim() -eq '*' -or $x.HostKey.Trim() -notmatch '^[A-Za-z0-9:+/=_., -]{16,512}$') { $miss = 'Укажите проверенный отпечаток SSH-ключа сервера. Без него подключение небезопасно.' } }
            'rclone' { if ($x.Remote -notmatch ':') { $miss = 'Укажите подключение rclone в виде имя:папка, например gdrive:Backups.' } }
        }
        if ($miss) { Show-Msg $miss 'Warning' 'OK' $main; return }
        Save-Config -Quiet
        [void](Invoke-BackendUi -ExtraArgs @('-TestOnly', '-FtpOnly', '-SkipFtp') -Title 'Проверка подключения к облаку' -IsTest $true -Owner $main -ShotName 'test-cloud')
    })

# ===========================================================================
# Раздел: Папка и хранение копий
# ===========================================================================
$stScroll = New-Ctl Panel @{ Dock = 'Fill'; AutoScroll = $true }
$stGrid = New-Grid 270
$tbRootPath = New-TextBox 520
$btnRootBrowse = New-Button 'Обзор...'
$btnOpenRoot2 = New-Button 'Открыть'
$btnRootCheck = New-Button 'Проверить папку'
$rootInput = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; WrapContents = $false; AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; Margin = (Pad 0 0 0 0) }
$rootInput.Controls.Add((New-Line @($tbRootPath)))
$rootInput.Controls.Add((New-Line @($btnRootBrowse, $btnOpenRoot2, $btnRootCheck)))
$rRoot = Add-Row $stGrid 'Основная папка резервных копий' $rootInput 'Полный путь, где хранятся копии. Внутри программа сама создаёт папку для каждого задания и папку «Логи». Можно указать локальный диск, сетевую папку (\\NAS\Backup) или внешний диск.'
$rbRetDays = New-Ctl RadioButton @{ Text = 'Простое: хранить все копии за последние'; AutoSize = $true; Margin = (Pad 3 6 3 3) }
$numRet = New-Number 0 3650 14 80
$lblRetDays = New-Ctl Label @{ Text = 'дней'; AutoSize = $true; Margin = (Pad 4 8 3 3) }
$rbRetGfs = New-Ctl RadioButton @{ Text = 'Умное: последние дни + по одной копии за недели, месяцы и годы'; AutoSize = $true; Margin = (Pad 3 6 3 3) }
$numGd = New-Number 1 365 7 60; $numGw = New-Number 0 520 4 60; $numGm = New-Number 0 600 12 60; $numGy = New-Number 0 50 0 60
$gfsLine = New-Line @(
    (New-Ctl Label @{ Text = 'дней:'; AutoSize = $true; Margin = (Pad 22 8 3 3) }), $numGd,
    (New-Ctl Label @{ Text = 'недель:'; AutoSize = $true; Margin = (Pad 10 8 3 3) }), $numGw,
    (New-Ctl Label @{ Text = 'месяцев:'; AutoSize = $true; Margin = (Pad 10 8 3 3) }), $numGm,
    (New-Ctl Label @{ Text = 'лет:'; AutoSize = $true; Margin = (Pad 10 8 3 3) }), $numGy)
$retPanel = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; AutoSize = $true; WrapContents = $false }
$retPanel.Controls.AddRange(@((New-Line @($rbRetDays, $numRet, $lblRetDays)), $rbRetGfs, $gfsLine))
$rRet = Add-Row $stGrid 'Как долго хранить копии' $retPanel 'Умное хранение («дед-отец-сын») экономит место: например 7 ежедневных, 4 еженедельных и 12 ежемесячных копий - это год истории всего из 23 архивов. Действует для этого компьютера, FTP и сетевой папки. Старые копии удаляются только после успешного нового бэкапа.'
$numKeep = New-Number 1 1000 3
$rKeep = Add-Row $stGrid 'Всегда оставлять последних копий' $numKeep 'Столько последних копий каждой базы не удаляется никогда, даже если они старые.'
$numFree = New-Number 0 10000 5
$rFree = Add-Row $stGrid 'Минимум свободного места, ГБ' $numFree 'Если на диске меньше - бэкап не начнётся, в отчёте будет понятная ошибка.'
$chkCompress = New-Check 'Сжимать копии в архив (экономит место и время выгрузки)'
$rComp = Add-Row $stGrid 'Сжатие' $chkCompress 'Уменьшает размер копии в несколько раз. Рекомендуется включить.'
$cbFormat = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; Width = 380 }
[void]$cbFormat.Items.AddRange(@('Автоматически (WinRAR, если нет - 7-Zip, если нет - ZIP)', 'ZIP (встроен в Windows)', '7z (нужен 7-Zip)', 'RAR (нужен WinRAR, рекомендуется для пароля)'))
$rFmt = Add-Row $stGrid 'Формат архива' $cbFormat '«Авто» — лучший из установленных: WinRAR, затем 7-Zip, затем встроенный ZIP.'
$tbArcPass = New-PasswordBox
$rArcPass = Add-Row $stGrid 'Пароль на архив' $tbArcPass ' '
$numLogs = New-Number 1 3650 60
$rLogs = Add-Row $stGrid 'Хранить отчёты (логи), дней' $numLogs 'Сколько дней хранить отчёты о запусках. 0 — не удалять. По умолчанию 60.'

$chkCopy = New-Check 'Дополнительно сохранять копии в сетевую папку или на другой диск'
$chkCopy.Font = $Script:FontBold
$rCopy = Add-Row $stGrid 'Вторая копия' $chkCopy 'Защита на случай поломки этого компьютера: каждый архив дополнительно записывается, например, на NAS или внешний диск и сверяется по контрольной сумме.'
$tbCopyPath = New-TextBox 300
$btnCopyBrowse = New-Button 'Обзор...'
$rCopyPath = Add-Row $stGrid 'Папка для второй копии' (New-Line @($tbCopyPath, $btnCopyBrowse)) 'Например \\NAS\Backup или E:\Backup. Для каждой базы будет своя папка.'
$tbCopyUser = New-TextBox 260
$rCopyUser = Add-Row $stGrid 'Пользователь сети' $tbCopyUser 'Необязательно. Только если папка открыта для другой учётной записи, например NAS\backup.'
$tbCopyPass = New-PasswordBox
$rCopyPass = Add-Row $stGrid 'Пароль сети' $tbCopyPass 'Хранится в зашифрованном виде.'
$btnCopyTest = New-Button 'Проверить папку' 0 'accent'
$rCopyTest = Add-Row $stGrid '' $btnCopyTest 'Проверка доступа и права на запись.'

$toolsBox = New-Ctl GroupBox @{ Text = 'Программы для копирования (нужны только для используемых типов баз)'; AutoSize = $true; Dock = 'Top'; Padding = (Pad 10 8 10 10) }
$toolsGrid = New-Ctl TableLayoutPanel @{ ColumnCount = 3; AutoSize = $true; Dock = 'Top' }
[void]$toolsGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 340)))
[void]$toolsGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$toolsGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
$Script:ToolLabels = @{}
$r = 0
foreach ($tn in $Script:ToolDefs.Keys) {
    $toolsGrid.RowCount = $r + 1
    [void]$toolsGrid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    $l1 = New-Ctl Label @{ Text = $Script:ToolDefs[$tn].Text; AutoSize = $true; Margin = (Pad 2 8 6 2) }
    $l2 = New-Ctl Label @{ Text = '...'; AutoSize = $true; MaximumSize = (Sz 420 0); Margin = (Pad 2 8 6 2) }
    $bp = New-Ctl FlowLayoutPanel @{ AutoSize = $true; WrapContents = $false; Margin = (Pad 0 0 0 0) }
    $b1 = New-Button 'Указать...'
    $b1.Tag = $tn
    $b2 = New-Ctl LinkLabel @{ Text = 'где скачать'; AutoSize = $true; Margin = (Pad 4 10 4 2); Tag = $Script:ToolDefs[$tn].Url }
    $bp.Controls.Add($b1); $bp.Controls.Add($b2)
    $toolsGrid.Controls.Add($l1, 0, $r); $toolsGrid.Controls.Add($l2, 1, $r); $toolsGrid.Controls.Add($bp, 2, $r)
    $Script:ToolLabels[$tn] = $l2
    $b1.Add_Click({
            $name = [string]$this.Tag
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = "Где находится $name.exe?"
            $dlg.Filter = "$name.exe|$name.exe;$name*.exe|Программы (*.exe)|*.exe"
            if ($dlg.ShowDialog($main) -eq 'OK') {
                $Script:Config.Tools[$name] = $dlg.FileName
                Save-Config -Quiet
                Update-ToolsView -Refresh
            }
        })
    $b2.Add_LinkClicked({ Start-Process ([string]$this.Tag) })
    $r++
}
# ---------------------------------------------------------------------------
# Перенос настроек на другой компьютер (файл, зашифрованный паролем)
# ---------------------------------------------------------------------------
function Convert-ConfigSecrets($o, [string]$Mode) {
    if ($o -is [System.Collections.IDictionary]) {
        foreach ($k in @($o.Keys)) {
            $v = $o[$k]
            if ($v -is [string]) {
                if ($Mode -eq 'export' -and $v -like 'dpapi:*') {
                    $sec = ConvertTo-SecureString -String $v.Substring(6)
                    $o[$k] = 'plain:' + [System.Net.NetworkCredential]::new('', $sec).Password
                } elseif ($Mode -eq 'import' -and $v -like 'plain:*') {
                    $o[$k] = Protect-Secret $v.Substring(6)
                }
            } elseif ($v -is [System.Collections.IDictionary] -or ($v -is [System.Collections.IEnumerable] -and $v -isnot [string])) { Convert-ConfigSecrets $v $Mode }
        }
    } elseif ($o -is [System.Collections.IEnumerable] -and $o -isnot [string]) {
        foreach ($x in @($o)) { if ($x -is [System.Collections.IDictionary]) { Convert-ConfigSecrets $x $Mode } }
    }
}
function Get-XferKeys([string]$Password, [byte[]]$Salt) {
    $kdf = New-Object System.Security.Cryptography.Rfc2898DeriveBytes($Password, $Salt, 200000)
    $b = $kdf.GetBytes(64); $kdf.Dispose()
    return @(, $b[0..31]) + @(, $b[32..63])
}
function Export-Settings([string]$Path, [string]$Password) {
    $copy = ConvertTo-Plain ((Get-ConfigJson) | ConvertFrom-Json)
    Convert-ConfigSecrets $copy 'export'
    $plain = [System.Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $copy -Depth 10))
    $salt = New-Object byte[] 16; $iv = New-Object byte[] 16
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create(); $rng.GetBytes($salt); $rng.GetBytes($iv); $rng.Dispose()
    $keys = Get-XferKeys $Password $salt
    $aes = [System.Security.Cryptography.Aes]::Create(); $aes.Key = [byte[]]$keys[0]; $aes.IV = $iv
    $enc = $aes.CreateEncryptor().TransformFinalBlock($plain, 0, $plain.Length); $aes.Dispose()
    $head = [System.Text.Encoding]::ASCII.GetBytes('DBBKCFG1')
    $body = [byte[]]($head + $salt + $iv + $enc)
    $h = New-Object System.Security.Cryptography.HMACSHA256(, [byte[]]$keys[1])
    $mac = $h.ComputeHash($body); $h.Dispose()
    [System.IO.File]::WriteAllBytes($Path, [byte[]]($body + $mac))
}
function Import-Settings([string]$Path, [string]$Password) {
    $all = [System.IO.File]::ReadAllBytes($Path)
    if ($all.Length -lt 8 + 32 + 16 + 32 -or [System.Text.Encoding]::ASCII.GetString($all, 0, 8) -ne 'DBBKCFG1') { throw 'Это не файл переноса настроек этой программы.' }
    $salt = [byte[]]$all[8..23]; $iv = [byte[]]$all[24..39]
    $body = [byte[]]$all[0..($all.Length - 33)]; $mac = [byte[]]$all[($all.Length - 32)..($all.Length - 1)]
    $keys = Get-XferKeys $Password $salt
    $h = New-Object System.Security.Cryptography.HMACSHA256(, [byte[]]$keys[1])
    $calc = $h.ComputeHash($body); $h.Dispose()
    if ([Convert]::ToBase64String($calc) -ne [Convert]::ToBase64String($mac)) { throw 'Неверный пароль (или файл повреждён).' }
    $enc = [byte[]]$all[40..($all.Length - 33)]
    $aes = [System.Security.Cryptography.Aes]::Create(); $aes.Key = [byte[]]$keys[0]; $aes.IV = $iv
    $plain = $aes.CreateDecryptor().TransformFinalBlock($enc, 0, $enc.Length); $aes.Dispose()
    $cfg = ConvertTo-Plain ([System.Text.Encoding]::UTF8.GetString($plain) | ConvertFrom-Json)
    Convert-ConfigSecrets $cfg 'import'
    if (Test-Path -LiteralPath $Script:ConfigPath) { Copy-Item -LiteralPath $Script:ConfigPath -Destination ($Script:ConfigPath + '.before-import') -Force }
    [System.IO.File]::WriteAllText($Script:ConfigPath, (ConvertTo-Json -InputObject $cfg -Depth 10), $Script:Utf8Bom)
    Import-Config; Write-FtpTab; Write-CloudTab; Write-StorageTab; Write-NotifyTab; Write-ScheduleTab; Read-AllTabs
    Save-Config -Quiet
    Update-Header
    Update-Overview
    return @($Script:Config.Jobs).Count
}
function Show-PasswordPrompt([string]$Title, [string]$Text, [bool]$Confirm) {
    # Раскладка на TableLayoutPanel: диалог корректно выглядит при любом DPI
    $f = New-Ctl Form @{ Text = $Title; ClientSize = (Sz 500 250); StartPosition = 'CenterParent'; Font = $Script:FontMain; FormBorderStyle = 'FixedDialog'; MaximizeBox = $false; MinimizeBox = $false; ShowInTaskbar = $false; BackColor = $Script:C.Page; Padding = (Pad 14 12 14 12) }
    $grid = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 4 }
    [void]$grid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    foreach ($i in 1..4) { [void]$grid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize))) }
    $l = New-Ctl Label @{ Text = $Text; AutoSize = $true; MaximumSize = (Sz 460 0); Margin = (Pad 0 0 0 10) }
    $p1 = New-Ctl TextBox @{ Dock = 'Fill'; UseSystemPasswordChar = $true; Margin = (Pad 0 0 0 6) }
    $p2 = New-Ctl TextBox @{ Width = 240; UseSystemPasswordChar = $true; Margin = (Pad 0 0 8 0) }
    $l2 = New-Ctl Label @{ Text = 'ещё раз'; AutoSize = $true; Margin = (Pad 0 6 0 0) }
    $confLine = New-Line @($p2, $l2)
    $confLine.Visible = $Confirm
    $confLine.Margin = (Pad 0 0 0 6)
    $btns = New-Ctl FlowLayoutPanel @{ AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; FlowDirection = 'RightToLeft'; Dock = 'Fill'; Margin = (Pad 0 8 0 0) }
    $ok = New-Button 'OK' 0 'primary'
    $cn = New-Button 'Отмена'
    $btns.Controls.AddRange(@($ok, $cn))
    $grid.Controls.Add($l, 0, 0); $grid.Controls.Add($p1, 0, 1); $grid.Controls.Add($confLine, 0, 2); $grid.Controls.Add($btns, 0, 3)
    $f.Controls.Add($grid)
    $f.AcceptButton = $ok; $f.CancelButton = $cn
    $res = @{ V = $null }
    $ok.Add_Click({
            if ($p1.Text.Length -lt 6) { Show-Msg 'Пароль должен быть не короче 6 символов.' 'Warning' 'OK' $f; return }
            if ($Confirm -and $p1.Text -ne $p2.Text) { Show-Msg 'Пароли не совпадают.' 'Warning' 'OK' $f; return }
            $res.V = $p1.Text; $f.Close()
        })
    $cn.Add_Click({ $f.Close() })
    [void]$f.ShowDialog($main)
    $f.Dispose()
    return $res.V
}
$btnXfer = New-Button 'Перенос настроек на другой компьютер...'
$btnXfer.Add_Click({
        $ans = Show-Msg "Перенос всех настроек (базы, FTP, облако, уведомления, расписание) на другой компьютер.`n`nДа - сохранить настройки в файл`nНет - загрузить настройки из файла`n`nПароли в файле зашифрованы паролем, который вы зададите." 'Question' 'YesNoCancel' $main
        try {
            if ($ans -eq 'Yes') {
                Save-Config -Quiet
                $dlg = New-Object System.Windows.Forms.SaveFileDialog
                $dlg.Filter = 'Настройки бэкапа (*.dbbk)|*.dbbk'
                $dlg.FileName = "Настройки бэкапа $env:COMPUTERNAME.dbbk"
                if ($dlg.ShowDialog($main) -ne 'OK') { return }
                $pw = Show-PasswordPrompt 'Пароль для файла настроек' 'Придумайте пароль. Он понадобится при загрузке настроек на другом компьютере. Без него файл не открыть.' $true
                if (-not $pw) { return }
                Export-Settings $dlg.FileName $pw
                Show-Msg "Настройки сохранены в файл:`n$($dlg.FileName)`n`nНа новом компьютере: скопируйте папку с программой, запустите её и нажмите «Перенос настроек...» -> «Нет» (загрузить)." 'Information' 'OK' $main
            } elseif ($ans -eq 'No') {
                $dlg = New-Object System.Windows.Forms.OpenFileDialog
                $dlg.Filter = 'Настройки бэкапа (*.dbbk)|*.dbbk'
                if ($dlg.ShowDialog($main) -ne 'OK') { return }
                $pw = Show-PasswordPrompt 'Пароль файла настроек' 'Введите пароль, который был задан при сохранении настроек.' $false
                if (-not $pw) { return }
                $n = Import-Settings $dlg.FileName $pw
                Show-Msg "Настройки загружены, заданий: $n.`n`nПроверьте их кнопкой «Проверить конфигурацию» и включите расписание в разделе «Расписание»." 'Information' 'OK' $main
            }
        } catch { Show-Msg "Не удалось: $($_.Exception.Message)" 'Error' 'OK' $main }
    })

$toolsBtns = New-Ctl FlowLayoutPanel @{ AutoSize = $true; Dock = 'Top' }
$btnToolsRefresh = New-Button 'Найти программы заново'
$btnShortcut = New-Button 'Создать ярлык этой программы на рабочем столе'
$toolsBtns.Controls.AddRange(@($btnToolsRefresh, $btnShortcut, $btnXfer))
$toolsBox.Controls.Add($toolsBtns)
$toolsBox.Controls.Add($toolsGrid)
$toolsWrap = New-Ctl Panel @{ Dock = 'Top'; AutoSize = $true; Padding = (Pad 10 6 18 10) }
$toolsWrap.Controls.Add($toolsBox)
$stScroll.Controls.Add($toolsWrap)
$stScroll.Controls.Add($stGrid)
$tabStore.Controls.Add($stScroll)

$updateRootHint = {
    $p = [string]$tbRootPath.Text
    $full = Resolve-BackupRootPath $p ([string]$Script:Config.DesktopPath) ([string]$Script:Config.BackupRootName)
    $state = 'папка будет создана при первом запуске'
    if (Test-Path -LiteralPath $full -PathType Container) { $state = 'папка существует' }
    $rRoot.Hint.Text = "Полный путь: $full`n$state. Внутри - отдельная папка для каждого задания и папка «Логи» с отчётами."
}
$applyCompress = { $rFmt.Holder.Enabled = $chkCompress.Checked; $rArcPass.Holder.Enabled = $chkCompress.Checked }
$applyRet = {
    $numRet.Enabled = $rbRetDays.Checked; $lblRetDays.Enabled = $rbRetDays.Checked
    $gfsLine.Enabled = $rbRetGfs.Checked
}
$applyCopy = { foreach ($rr in @($rCopyPath, $rCopyUser, $rCopyPass, $rCopyTest)) { $rr.Holder.Enabled = $chkCopy.Checked } }
$rbRetDays.Add_CheckedChanged({ & $applyRet })
$rbRetGfs.Add_CheckedChanged({ & $applyRet })
$chkCopy.Add_CheckedChanged({ & $applyCopy })
$btnCopyBrowse.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Выберите папку для второй копии (сетевую папку или другой диск)'
        if ($tbCopyPath.Text -and (Test-Path -LiteralPath $tbCopyPath.Text)) { $dlg.SelectedPath = $tbCopyPath.Text }
        if ($dlg.ShowDialog($main) -eq 'OK') { $tbCopyPath.Text = $dlg.SelectedPath }
    })
$btnCopyTest.Add_Click({
        Read-StorageTab
        if (-not $tbCopyPath.Text.Trim()) { Show-Msg 'Укажите папку для второй копии.' 'Warning' 'OK' $main; return }
        Save-Config -Quiet
        [void](Invoke-BackendUi -ExtraArgs @('-TestOnly', '-FtpOnly', '-SkipFtp') -Title 'Проверка папки для второй копии' -IsTest $true -Owner $main -ShotName 'test-copyto')
    })
$tbRootPath.Add_TextChanged({ try { $Script:Tip.SetToolTip($tbRootPath, $tbRootPath.Text) } catch { }; & $updateRootHint })
$chkCompress.Add_CheckedChanged({ & $applyCompress })
$btnOpenRoot2.Add_Click({
        Read-StorageTab
        try { $null = Ensure-BackupFolders } catch { }
        & $openRoot
    })
$btnRootBrowse.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Выберите основную папку для резервных копий'
        $dlg.ShowNewFolderButton = $true
        try { if ($tbRootPath.Text -and (Test-Path -LiteralPath $tbRootPath.Text)) { $dlg.SelectedPath = $tbRootPath.Text } } catch { }
        if ($dlg.ShowDialog($main) -ne 'OK') { return }
        $tbRootPath.Text = $dlg.SelectedPath
        $chk = Test-BackupFolder $dlg.SelectedPath -Create
        if (-not $chk.Ok) {
            Show-Msg "Папка выбрана, но записать в неё не удалось:`n$($dlg.SelectedPath)`n`n$($chk.Error)`n`nПроверьте права доступа. Путь сохранён - его можно исправить позже." 'Warning' 'OK' $main
        } else {
            Read-StorageTab
            try { $null = Ensure-BackupFolders } catch { }
            Set-Status "Основная папка: $($dlg.SelectedPath)" $Script:C.Green
        }
    })
$btnRootCheck.Add_Click({
        Read-StorageTab
        $full = Resolve-BackupRootPath ([string]$tbRootPath.Text) ([string]$Script:Config.DesktopPath) ([string]$Script:Config.BackupRootName)
        $chk = Test-BackupFolder $full -Create
        if (-not $chk.Ok) {
            Show-Msg "Папка недоступна для записи:`n$full`n`n$($chk.Error)`n`nЧто можно сделать:`n- проверить, что диск или сетевой ресурс подключён;`n- выбрать другую папку кнопкой «Обзор...»;`n- проверить права на запись в эту папку." 'Error' 'OK' $main
            return
        }
        try {
            $null = Ensure-BackupFolders
            $n = @($Script:Config.Jobs).Count
            Show-Msg "Папка доступна для записи:`n$full`n`nПодпапки для $n заданий и папка «Логи» созданы (если их не было)." 'Information' 'OK' $main
        } catch {
            Show-Msg "Папка доступна, но создать подпапки не удалось:`n$($_.Exception.Message)" 'Warning' 'OK' $main
        }
    })

function Write-StorageTab {
    $c = $Script:Config
    $tbRootPath.Text = [string]$c.BackupRootPath
    $numRet.Value = [Math]::Min(3650, [Math]::Max(0, (Get-IntOr $c.RetentionDays 14)))
    $numKeep.Value = [Math]::Min(1000, [Math]::Max(1, (Get-IntOr $c.MinKeepCount 3)))
    $numFree.Value = [Math]::Min(10000, [Math]::Max(0, (Get-IntOr $c.MinFreeSpaceGB 5)))
    $chkCompress.Checked = Get-BoolOr $c.Compress $true
    $fmtIdx = 0
    switch ("$($c.ArchiveFormat)".ToLowerInvariant()) { 'zip' { $fmtIdx = 1 } '7z' { $fmtIdx = 2 } 'rar' { $fmtIdx = 3 } }
    $cbFormat.SelectedIndex = $fmtIdx
    $tbArcPass.Text = ''
    if ($c.ArchivePassword) { $rArcPass.Hint.Text = 'Пароль сохранён. Оставьте пустым, чтобы не менять. Чтобы убрать пароль, введите один пробел.' }
    else { $rArcPass.Hint.Text = 'Необязательно. Архив шифруется WinRAR (AES-256, скрываются даже имена файлов); если WinRAR нет - 7-Zip или встроенным шифрованием. Без пароля копию не открыть даже с доступом к FTP или облаку. Не потеряйте пароль!' }
    $numLogs.Value = [Math]::Min(3650, [Math]::Max(1, (Get-IntOr $c.LogRetentionDays 60)))
    $rt = $c.Retention
    if ("$($rt.Mode)".ToLowerInvariant() -eq 'gfs') { $rbRetGfs.Checked = $true } else { $rbRetDays.Checked = $true }
    $numGd.Value = [Math]::Min(365, [Math]::Max(1, (Get-IntOr $rt.Daily 7)))
    $numGw.Value = [Math]::Min(520, [Math]::Max(0, (Get-IntOr $rt.Weekly 4)))
    $numGm.Value = [Math]::Min(600, [Math]::Max(0, (Get-IntOr $rt.Monthly 12)))
    $numGy.Value = [Math]::Min(50, [Math]::Max(0, (Get-IntOr $rt.Yearly 0)))
    $ct = $c.CopyTo
    $chkCopy.Checked = Get-BoolOr $ct.Enabled $false
    $tbCopyPath.Text = [string]$ct.Path
    $tbCopyUser.Text = [string]$ct.User
    $tbCopyPass.Text = ''
    if ($ct.Password) { $rCopyPass.Hint.Text = 'Пароль сохранён. Оставьте пустым, чтобы не менять.' } else { $rCopyPass.Hint.Text = 'Хранится в зашифрованном виде.' }
    & $updateRootHint
    & $applyCompress
    & $applyRet
    & $applyCopy
}

function Read-StorageTab {
    $c = $Script:Config
    # Полный путь хранится в BackupRootPath; старые DesktopPath/BackupRootName не меняем
    $c['BackupRootPath'] = (Resolve-BackupRootPath ([string]$tbRootPath.Text) ([string]$c.DesktopPath) ([string]$c.BackupRootName))
    $c['RetentionDays'] = [int]$numRet.Value
    $c['MinKeepCount'] = [int]$numKeep.Value
    $c['MinFreeSpaceGB'] = [int]$numFree.Value
    $c['Compress'] = $chkCompress.Checked
    $c['ArchiveFormat'] = @('auto', 'zip', '7z', 'rar')[[Math]::Max(0, $cbFormat.SelectedIndex)]
    if ($tbArcPass.Text -eq ' ') { $c['ArchivePassword'] = ''; $tbArcPass.Text = ''; Write-StorageTab }
    elseif ($tbArcPass.Text) {
        $c['ArchivePassword'] = Protect-Secret $tbArcPass.Text
        $tbArcPass.Text = ''
        $rArcPass.Hint.Text = 'Пароль сохранён. Оставьте пустым, чтобы не менять. Чтобы убрать пароль, введите один пробел.'
    }
    $c['LogRetentionDays'] = [int]$numLogs.Value
    $rt = $c.Retention
    $rt['Mode'] = $(if ($rbRetGfs.Checked) { 'gfs' } else { 'days' })
    $rt['Daily'] = [int]$numGd.Value; $rt['Weekly'] = [int]$numGw.Value; $rt['Monthly'] = [int]$numGm.Value; $rt['Yearly'] = [int]$numGy.Value
    $ct = $c.CopyTo
    $ct['Enabled'] = $chkCopy.Checked
    $ct['Path'] = $tbCopyPath.Text.Trim()
    $ct['User'] = $tbCopyUser.Text.Trim()
    if ($tbCopyPass.Text) {
        $ct['Password'] = Protect-Secret $tbCopyPass.Text
        $tbCopyPass.Text = ''
        $rCopyPass.Hint.Text = 'Пароль сохранён. Оставьте пустым, чтобы не менять.'
    }
}

function Update-ToolsView {
    param([switch]$Refresh)
    if ($Refresh -or $null -eq $Script:ToolsInfo) {
        $main.Cursor = 'WaitCursor'
        foreach ($l in $Script:ToolLabels.Values) { $l.Text = 'поиск...'; $l.ForeColor = $Script:C.Gray }
        [System.Windows.Forms.Application]::DoEvents()
        Update-ToolsInfo
        $main.Cursor = 'Default'
    }
    $used = @($Script:Config.Jobs | Where-Object { Get-BoolOr $_.Enabled $true } | ForEach-Object { [string]$_.Type } | Select-Object -Unique)
    foreach ($tn in $Script:ToolDefs.Keys) {
        $l = $Script:ToolLabels[$tn]
        $path = $Script:ToolsInfo[$tn]
        $need = $Script:ToolDefs[$tn].For
        if ($path) { $l.Text = "найдена: $path"; $l.ForeColor = $Script:C.Green }
        elseif ($need -and $used -contains $need) { $l.Text = 'НЕ НАЙДЕНА - нужна для ваших заданий. Установите или укажите путь.'; $l.ForeColor = $Script:C.Red }
        elseif (-not $need) { $l.Text = [string]$Script:ToolDefs[$tn].Missing; $l.ForeColor = $Script:C.Gray }
        else { $l.Text = 'не найдена (не нужна - нет заданий этого типа)'; $l.ForeColor = $Script:C.Gray }
    }
}
$btnToolsRefresh.Add_Click({ Update-ToolsView -Refresh })
$btnShortcut.Add_Click({
        try {
            $desk = [Environment]::GetFolderPath('Desktop')
            $lnk = Join-Path $desk "$($Script:AppTitle).lnk"
            $sh = New-Object -ComObject WScript.Shell
            $tmpLnk = Join-Path $env:TEMP ('dbbk_{0}.lnk' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
            $s = $sh.CreateShortcut($tmpLnk)
            $s.TargetPath = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
            $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}"' -f (Join-Path $PSScriptRoot 'BackupManager.ps1')
            $s.WorkingDirectory = $PSScriptRoot
            $appIconPath = Join-Path $PSScriptRoot 'assets\Backupper.ico'
        if (Test-Path -LiteralPath $appIconPath) { $s.IconLocation = $appIconPath + ',0' }
            $s.Description = $Script:AppTitle
            $s.Save()
            Move-Item -LiteralPath $tmpLnk -Destination $lnk -Force
            Show-Msg "Ярлык создан на рабочем столе:`n$lnk" 'Information' 'OK' $main
        } catch { Show-Msg "Не удалось создать ярлык: $($_.Exception.Message)" 'Error' 'OK' $main }
    })

# ===========================================================================
# Раздел: Уведомления
# ===========================================================================
$ntScroll = New-Ctl Panel @{ Dock = 'Fill'; AutoScroll = $true }
$ntGrid = New-Grid 270
$rbNtAlways = New-Ctl RadioButton @{ Text = 'После каждого запуска (и об успехе, и об ошибках)'; AutoSize = $true }
$rbNtProblems = New-Ctl RadioButton @{ Text = 'Только если что-то пошло не так'; AutoSize = $true }
$ntWhen = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; AutoSize = $true; WrapContents = $false }
$ntWhen.Controls.AddRange(@($rbNtAlways, $rbNtProblems))
$rNtWhen = Add-Row $ntGrid 'Когда сообщать' $ntWhen 'Сообщение содержит итог по каждой базе. При ошибках к письму прикладывается подробный отчёт.' -Bold

$chkTg = New-Check 'Присылать сообщения в Telegram'
$chkTg.Font = $Script:FontBold
$rTg = Add-Row $ntGrid 'Telegram' $chkTg 'Включите и заполните ниже токен бота и ID чата.'
$tbTgToken = New-PasswordBox
$tbTgToken.Width = 380
$rTgToken = Add-Row $ntGrid 'Токен бота' $tbTgToken 'Как получить: в Telegram найдите @BotFather, отправьте /newbot, придумайте имя - он пришлёт токен вида 123456789:AAE.... Хранится в зашифрованном виде.'
$tbTgChat = New-TextBox 200
$rTgChat = Add-Row $ntGrid 'ID чата' $tbTgChat 'Напишите своему боту любое сообщение, затем узнайте свой ID у бота @userinfobot (число, например 123456789). Для группы ID начинается с минуса; бота нужно добавить в группу.'

$chkMail = New-Check 'Присылать письма на почту'
$chkMail.Font = $Script:FontBold
$rMail = Add-Row $ntGrid 'Электронная почта' $chkMail 'Включите и заполните ниже SMTP-сервер, логин и пароль.'
$tbSmtp = New-TextBox 260
$numSmtpPort = New-Number 1 65535 587 80
$chkSmtpSsl = New-Check 'Шифрование (STARTTLS)' $true
$chkSmtpSsl.Margin = Pad 12 4 3 3
$rSmtp = Add-Row $ntGrid 'SMTP-сервер и порт' (New-Line @($tbSmtp, $numSmtpPort, $chkSmtpSsl)) 'Например: smtp.yandex.ru, smtp.mail.ru, smtp.gmail.com - порт 587 с шифрованием. Порт 465 не поддерживается.'
$tbSmtpUser = New-TextBox 260
$rSmtpUser = Add-Row $ntGrid 'Логин почты' $tbSmtpUser 'Обычно это полный адрес ящика.'
$tbSmtpPass = New-PasswordBox
$rSmtpPass = Add-Row $ntGrid 'Пароль почты' $tbSmtpPass 'Для Яндекса, Mail.ru и Gmail нужен «пароль приложения» (создаётся в настройках безопасности ящика), обычный пароль не подойдёт.'
$tbMailFrom = New-TextBox 260
$rMailFrom = Add-Row $ntGrid 'От кого' $tbMailFrom 'Пусто - тот же адрес, что и логин.'
$tbMailTo = New-TextBox 380
$rMailTo = Add-Row $ntGrid 'Кому' $tbMailTo 'Один или несколько адресов через запятую.'

$chkStale = New-Check 'Предупредить, если свежих копий нет дольше'
$numStale = New-Number 2 720 36 70
$lblStale = New-Ctl Label @{ Text = 'часов'; AutoSize = $true; Margin = (Pad 4 6 3 3) }
$rStale = Add-Row $ntGrid 'Контроль' (New-Line @($chkStale, $numStale, $lblStale)) 'Каждый день в 12:00 программа проверяет, когда была последняя удачная копия каждой базы. Так вы узнаете, даже если бэкап вообще не запускался (компьютер выключен, расписание сбилось).'

$chkWeekly = New-Check 'Присылать сводку за неделю (по понедельникам в 09:00)'
$rWeekly = Add-Row $ntGrid 'Недельная сводка' $chkWeekly 'Коротко: сколько было запусков и ошибок, когда была последняя удачная копия каждой базы, сколько места занято и на сколько дней его ещё хватит.'
$chkTray = New-Check 'Показывать значок возле часов (зелёный - всё хорошо, красный - ошибка)'
$rTray = Add-Row $ntGrid 'Значок на панели задач' $chkTray 'Значок запускается вместе с Windows. По нему видно состояние последнего бэкапа, при ошибке появляется всплывающее сообщение. Правой кнопкой мыши - быстрые действия.'
$btnNtTest = New-Button 'Отправить проверочное сообщение' 0 'accent'
$rNtTest = Add-Row $ntGrid '' $btnNtTest 'Отправит проверочное сообщение в Telegram и на почту — убедитесь, что настройки рабочие.'
$ntScroll.Controls.Add($ntGrid)
$tabNotify.Controls.Add($ntScroll)

$applyNotify = {
    foreach ($rr in @($rTgToken, $rTgChat)) { $rr.Holder.Enabled = $chkTg.Checked }
    foreach ($rr in @($rSmtp, $rSmtpUser, $rSmtpPass, $rMailFrom, $rMailTo)) { $rr.Holder.Enabled = $chkMail.Checked }
    $any = $chkTg.Checked -or $chkMail.Checked
    $rNtWhen.Holder.Enabled = $any; $rStale.Holder.Enabled = $any; $rNtTest.Holder.Enabled = $any; $rWeekly.Holder.Enabled = $any
    $numStale.Enabled = $chkStale.Checked
}
$chkTg.Add_CheckedChanged({ & $applyNotify })
$chkMail.Add_CheckedChanged({ & $applyNotify })
$chkStale.Add_CheckedChanged({ & $applyNotify })

function Write-NotifyTab {
    $n = $Script:Config.Notify
    if ("$($n.When)".ToLowerInvariant() -eq 'problems') { $rbNtProblems.Checked = $true } else { $rbNtAlways.Checked = $true }
    $chkStale.Checked = Get-BoolOr $n.StaleCheck $true
    $numStale.Value = [Math]::Min(720, [Math]::Max(2, (Get-IntOr $n.StaleHours 36)))
    $t = $n.Telegram
    $chkTg.Checked = Get-BoolOr $t.Enabled $false
    $tbTgToken.Text = ''
    if ($t.BotToken) { $rTgToken.Hint.Text = 'Токен сохранён. Оставьте пустым, чтобы не менять.' }
    $tbTgChat.Text = [string]$t.ChatId
    $m = $n.Email
    $chkMail.Checked = Get-BoolOr $m.Enabled $false
    $tbSmtp.Text = [string]$m.SmtpServer
    $numSmtpPort.Value = [Math]::Min(65535, [Math]::Max(1, (Get-IntOr $m.Port 587)))
    $chkSmtpSsl.Checked = Get-BoolOr $m.UseSsl $true
    $tbSmtpUser.Text = [string]$m.User
    $tbSmtpPass.Text = ''
    if ($m.Password) { $rSmtpPass.Hint.Text = 'Пароль сохранён. Оставьте пустым, чтобы не менять.' }
    $tbMailFrom.Text = [string]$m.From
    $tbMailTo.Text = (@($m.To) | Where-Object { $_ }) -join ', '
    $chkWeekly.Checked = Get-BoolOr $Script:Config.WeeklySummary $false
    $chkTray.Checked = Get-BoolOr $Script:Config.Tray $false
    & $applyNotify
}

function Read-NotifyTab {
    $n = $Script:Config.Notify
    $n['When'] = $(if ($rbNtProblems.Checked) { 'problems' } else { 'always' })
    $n['StaleCheck'] = $chkStale.Checked
    $n['StaleHours'] = [int]$numStale.Value
    $t = $n.Telegram
    $t['Enabled'] = $chkTg.Checked
    if ($tbTgToken.Text.Trim()) { $t['BotToken'] = Protect-Secret $tbTgToken.Text.Trim(); $tbTgToken.Text = ''; $rTgToken.Hint.Text = 'Токен сохранён. Оставьте пустым, чтобы не менять.' }
    $t['ChatId'] = $tbTgChat.Text.Trim()
    $m = $n.Email
    $m['Enabled'] = $chkMail.Checked
    $m['SmtpServer'] = $tbSmtp.Text.Trim()
    $m['Port'] = [int]$numSmtpPort.Value
    $m['UseSsl'] = $chkSmtpSsl.Checked
    $m['User'] = $tbSmtpUser.Text.Trim()
    if ($tbSmtpPass.Text) { $m['Password'] = Protect-Secret $tbSmtpPass.Text; $tbSmtpPass.Text = ''; $rSmtpPass.Hint.Text = 'Пароль сохранён. Оставьте пустым, чтобы не менять.' }
    $m['From'] = $tbMailFrom.Text.Trim()
    $m['To'] = @(Split-List $tbMailTo.Text)
    $Script:Config['WeeklySummary'] = $chkWeekly.Checked
    $Script:Config['Tray'] = $chkTray.Checked
}

$btnNtTest.Add_Click({
        Read-NotifyTab
        $n = $Script:Config.Notify
        if ($chkTg.Checked -and (-not $n.Telegram.BotToken -or -not $n.Telegram.ChatId)) { Show-Msg 'Укажите токен бота и ID чата.' 'Warning' 'OK' $main; return }
        if ($chkMail.Checked -and (-not $n.Email.SmtpServer -or @($n.Email.To).Count -eq 0)) { Show-Msg 'Укажите SMTP-сервер и хотя бы один адрес в поле «Кому».' 'Warning' 'OK' $main; return }
        Save-Config -Quiet
        $main.Cursor = 'WaitCursor'; Set-Status 'Отправка проверочного сообщения...'
        $r = Invoke-BackendQuick -ExtraArgs @('-TestNotify') -TimeoutSec 90
        $main.Cursor = 'Default'
        $lines = @($r.Out -split "`r?`n" | Where-Object { $_ -match '\[(OK|ERROR|WARN)\]|Возможная причина|Что сделать|^\s{2,}\S' } | ForEach-Object { ($_ -replace '^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d\s*', '').Trim() } | Where-Object { $_ })
        $Script:SelfTestLog.Add("[NOTIFY] exit=$($r.Exit) out='$((($lines) -join ' | '))'")
        if ($r.Exit -eq 0) {
            Set-Status 'Проверочное сообщение отправлено' $Script:C.Green
            Show-Msg ("Проверочное сообщение отправлено. Проверьте Telegram и/или почту.`n`n" + ($lines -join "`n")) 'Information' 'OK' $main
        } else {
            Set-Status 'Не удалось отправить сообщение' $Script:C.Red
            Show-Msg ("Не удалось отправить сообщение:`n`n" + ($lines -join "`n")) 'Error' 'OK' $main
        }
    })

# ===========================================================================
# Раздел: Расписание
# ===========================================================================
$scScroll = New-Ctl Panel @{ Dock = 'Fill'; AutoScroll = $true }
$scGrid = New-Grid 270
$chkAuto = New-Check 'Делать резервные копии автоматически'
$chkAuto.Font = $Script:FontBold
$rAuto = Add-Row $scGrid 'Автоматический бэкап' $chkAuto "Создаётся задача в Планировщике заданий Windows от имени $env:USERDOMAIN\$env:USERNAME." -Bold
$dtTime = New-Ctl DateTimePicker @{ Format = 'Custom'; CustomFormat = 'HH:mm'; ShowUpDown = $true; Width = 90 }
$rTime = Add-Row $scGrid 'Время запуска' $dtTime 'Лучше ночью, когда с базами никто не работает. Если компьютер был выключен, бэкап выполнится сразу после включения.'
$rbDaily = New-Ctl RadioButton @{ Text = 'Каждый день'; AutoSize = $true }
$rbDays = New-Ctl RadioButton @{ Text = 'Только в выбранные дни:'; AutoSize = $true }
$daysLine = New-Ctl FlowLayoutPanel @{ AutoSize = $true; WrapContents = $false; Margin = (Pad 18 0 0 0) }
$Script:DayChecks = @{}
foreach ($dn in $Script:DayNames.Keys) {
    $cb = New-Check $Script:DayNames[$dn]
    $cb.Tag = $dn
    $cb.Margin = Pad 2 2 10 2
    $Script:DayChecks[$dn] = $cb
    $daysLine.Controls.Add($cb)
}
$dayPanel = New-Ctl FlowLayoutPanel @{ FlowDirection = 'TopDown'; AutoSize = $true; WrapContents = $false }
$dayPanel.Controls.AddRange(@($rbDaily, $rbDays, $daysLine))
$rDays = Add-Row $scGrid 'Дни' $dayPanel 'Отметьте дни, в которые запускать бэкап. При ежедневном расписании можно не трогать.'
$chkLoggedOff = New-Check 'Выполнять, даже если я не вошёл в Windows'
$rLoggedOff = Add-Row $scGrid 'Когда я не в системе' $chkLoggedOff 'Понадобится ввести пароль Windows. Без этой галочки бэкап выполняется, только пока вы вошли в систему (экран можно заблокировать).'
$numRetries = New-Number 0 5 1 60
$numRetryDelay = New-Number 0 120 5 60
$rRetry = Add-Row $scGrid 'Если задание не удалось' (New-Line @(
        (New-Ctl Label @{ Text = 'повторить'; AutoSize = $true; Margin = (Pad 3 6 3 3) }), $numRetries,
        (New-Ctl Label @{ Text = 'раз через'; AutoSize = $true; Margin = (Pad 6 6 3 3) }), $numRetryDelay,
        (New-Ctl Label @{ Text = 'мин'; AutoSize = $true; Margin = (Pad 3 6 3 3) }))) 'Помогает, если сервер с базой был занят или ненадолго пропала сеть. 0 - не повторять. Действует и при ручном запуске.'
$chkVerifyWeekly = New-Check 'Раз в неделю проверять, что из копий можно восстановиться'
$rVerifyWeekly = Add-Row $scGrid 'Плановая проверка копий' $chkVerifyWeekly 'Каждое воскресенье в 05:00 последняя копия каждой базы восстанавливается во временную базу, проверяется и удаляется. Рабочие базы не затрагиваются. Результат придёт в уведомлении и попадёт в журнал запусков.'
$btnApplySched = New-Button 'Применить расписание' 0 'accent'
$rApply = Add-Row $scGrid '' $btnApplySched
$lblSched = New-Ctl Label @{ AutoSize = $true; MaximumSize = (Sz 600 0); Font = $Script:FontMain }
$rSchedState = Add-Row $scGrid 'Состояние' $lblSched
$scScroll.Controls.Add($scGrid)
$tabSched.Controls.Add($scScroll)

$applySchedEnabled = {
    foreach ($rr in @($rTime, $rDays, $rLoggedOff)) { $rr.Holder.Enabled = $chkAuto.Checked }
    $daysLine.Enabled = $rbDays.Checked
}
$chkAuto.Add_CheckedChanged({ & $applySchedEnabled })
$rbDays.Add_CheckedChanged({ & $applySchedEnabled })

function Write-ScheduleTab {
    $s = $Script:Config.Schedule
    try { $dtTime.Value = [datetime]::ParseExact([string]$s.Time, 'HH:mm', [Globalization.CultureInfo]::InvariantCulture) } catch { $dtTime.Value = [datetime]::Today.AddHours(2) }
    if (Get-BoolOr $s.Daily $true) { $rbDaily.Checked = $true } else { $rbDays.Checked = $true }
    foreach ($dn in $Script:DayChecks.Keys) { $Script:DayChecks[$dn].Checked = (@($s.Days) -contains $dn) }
    $chkLoggedOff.Checked = Get-BoolOr $s.LoggedOff $false
    $numRetries.Value = [Math]::Min(5, [Math]::Max(0, (Get-IntOr $Script:Config.JobRetries 1)))
    $numRetryDelay.Value = [Math]::Min(120, [Math]::Max(0, (Get-IntOr $Script:Config.JobRetryDelayMin 5)))
    $chkVerifyWeekly.Checked = Get-BoolOr $Script:Config.VerifyWeekly $false
    $chkAuto.Checked = ($null -ne (Get-TaskState))
    & $applySchedEnabled
    Update-ScheduleState
}

function Read-ScheduleTab {
    $s = $Script:Config.Schedule
    $s['Time'] = $dtTime.Value.ToString('HH:mm')
    $s['Daily'] = $rbDaily.Checked
    $s['Days'] = @($Script:DayNames.Keys | Where-Object { $Script:DayChecks[$_].Checked })
    $s['LoggedOff'] = $chkLoggedOff.Checked
    $Script:Config['JobRetries'] = [int]$numRetries.Value
    $Script:Config['JobRetryDelayMin'] = [int]$numRetryDelay.Value
    $Script:Config['VerifyWeekly'] = $chkVerifyWeekly.Checked
}

function Update-ScheduleState {
    $st = Get-TaskState -Fresh
    if (-not $st) {
        $lblSched.Text = 'Расписание не настроено: резервное копирование запускается вручную с главного экрана «Базы данных».'
        $lblSched.ForeColor = $Script:C.Amber
        return
    }
    $i = $st.Info
    $next = 'нет'
    if ($i.NextRunTime -and $i.NextRunTime.Year -gt 2000) { $next = $i.NextRunTime.ToString('dd.MM.yyyy HH:mm') }
    $last = 'ещё не запускалась'
    if ($i.LastRunTime -and $i.LastRunTime.Year -gt 2000) { $last = $i.LastRunTime.ToString('dd.MM.yyyy HH:mm') + ' - ' + (Get-ResultText $i.LastTaskResult) }
    $mode = 'только когда вы в системе'
    if ("$($st.Task.Principal.LogonType)" -eq 'Password') { $mode = 'даже когда вы не в системе' }
    $lblSched.Text = "Задача включена ($mode).`nСледующий запуск: $next`nПоследний запуск: $last"
    $lblSched.ForeColor = $Script:C.Green
    if ($st.Task.State -eq 'Disabled') { $lblSched.Text += "`nВнимание: задача отключена в Планировщике заданий."; $lblSched.ForeColor = $Script:C.Amber }
    elseif ($i.LastRunTime -and $i.LastRunTime.Year -gt 2000 -and @(0, 1, 267009, 267011) -notcontains [int64]$i.LastTaskResult) { $lblSched.ForeColor = $Script:C.Red }
}

$btnApplySched.Add_Click({
        Read-ScheduleTab
        try {
            if ($chkAuto.Checked) {
                if (-not (Test-Path -LiteralPath $Script:ConfigPath) -or $Script:Config.Jobs.Count -eq 0) {
                    Show-Msg 'Сначала добавьте хотя бы одну базу на главном экране или в разделе заданий.' 'Warning' 'OK' $main
                    return
                }
                Save-Config -Quiet
                if (Register-BackupTask) { Set-Status 'Расписание сохранено' $Script:C.Green }
            } else {
                if (Get-TaskState -Fresh) {
                    Unregister-ScheduledTask -TaskName $Script:TaskName -Confirm:$false
                    Clear-TaskCache
                    Set-Status 'Автоматический бэкап выключен' $Script:C.Amber
                }
                Save-Config -Quiet
            }
        } catch {
            Show-Msg "Не удалось изменить расписание:`n$($_.Exception.Message)`n`nЕсли ошибка «Отказано в доступе» - запустите программу от имени администратора." 'Error' 'OK' $main
        }
        Update-ScheduleState
        Update-Header
    })

# ===========================================================================
# Раздел: Восстановление
# ===========================================================================
$lblRsHint = New-Ctl Label @{ Dock = 'Top'; Height = 62; ForeColor = $Script:C.Gray; Text = "Выберите копию, отметьте базы и нажмите «Восстановить». По умолчанию база восстанавливается под НОВЫМ именем - рабочая база не затрагивается.`nКнопка «Проверить копию» восстанавливает во временную базу и сразу удаляет её - так можно убедиться, что из копии действительно можно восстановиться." }
$lvBk = New-Ctl ListView @{ Dock = 'Fill'; View = 'Details'; FullRowSelect = $true; GridLines = $true; HideSelection = $false; MultiSelect = $false }
[void]$lvBk.Columns.Add('Дата копии', 150)
[void]$lvBk.Columns.Add('Задание', 220)
[void]$lvBk.Columns.Add('Размер', 90)
[void]$lvBk.Columns.Add('Файл', 330)
$rsPanel = New-Ctl Panel @{ Dock = 'Bottom'; Height = 250 }
$rsGrid = New-Grid 190
$lblRsSel = New-Ctl Label @{ AutoSize = $true; MaximumSize = (Sz 640 0); Text = 'Выберите копию в списке выше.'; ForeColor = $Script:C.Gray }
$rRsSel = Add-Row $rsGrid 'Копия' $lblRsSel 'Копия выбирается в списке выше — после выбора здесь появится её путь и дата.'
$clbItems = New-Ctl CheckedListBox @{ Width = 420; Height = 60; CheckOnClick = $true; IntegralHeight = $false }
$rRsItems = Add-Row $rsGrid 'Что восстановить' $clbItems 'Отметьте базы или файлы, которые вернуть из этой копии. По умолчанию отмечено всё.'
$rbRsNew = New-Ctl RadioButton @{ Text = 'В новую базу:'; AutoSize = $true; Checked = $true; Margin = (Pad 3 6 3 3) }
$tbRsName = New-TextBox 260
$rbRsOver = New-Ctl RadioButton @{ Text = 'Заменить существующую (осторожно)'; AutoSize = $true; Margin = (Pad 16 6 3 3) }
$rRsTarget = Add-Row $rsGrid 'Куда' (New-Line @($rbRsNew, $tbRsName, $rbRsOver)) 'Имя новой базы. Если база с таким именем уже есть - восстановление остановится, ничего не испортив.'
$tbRsFolder = New-TextBox 360
$btnRsFolder = New-Button 'Обзор...'
$rRsFolder = Add-Row $rsGrid 'В папку' (New-Line @($tbRsFolder, $btnRsFolder)) 'Пусто - в папку «Восстановлено» рядом с копиями. Существующие файлы не перезаписываются.'
$btnRsVerify = New-Button 'Проверить копию' 0 'accent'
$btnRsRun = New-Button 'Восстановить...' 0 'primary'
$btnRsVerify.Margin = Pad 0 3 10 3
$rRsBtns = Add-Row $rsGrid '' (New-Line @($btnRsVerify, $btnRsRun))
$rsPanel.Controls.Add($rsGrid)
$rsTop = New-Ctl FlowLayoutPanel @{ Dock = 'Top'; Height = 38; WrapContents = $false }
$cbRsJob = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; Width = 260 }
$btnRsRefresh = New-Button 'Обновить список'
$btnRsOpen = New-Button 'Выбрать файл копии...'
$rsTop.Controls.AddRange(@((New-Ctl Label @{ Text = 'Показать:'; AutoSize = $true; Margin = (Pad 3 8 3 3) }), $cbRsJob, $btnRsRefresh, $btnRsOpen))
$tabRestore.Controls.Add($lvBk); $tabRestore.Controls.Add($rsPanel); $tabRestore.Controls.Add($rsTop); $tabRestore.Controls.Add($lblRsHint)
$Script:RsInfo = $null
$Script:RsFilling = $false

function Get-JobBySafeName([string]$Safe) {
    foreach ($j in @($Script:Config.Jobs)) { if ((Get-SafeName ([string]$j.Name)) -eq $Safe) { return $j } }
    return $null
}

function Get-BackupList {
    $root = Get-BackupRoot
    $list = New-Object System.Collections.Generic.List[object]
    if (-not (Test-Path -LiteralPath $root)) { return }
    foreach ($d in @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue)) {
        if (@('Логи', 'Восстановлено') -contains $d.Name -or $d.Name.StartsWith('_')) { continue }
        $chains = @{}
        $chf = Join-Path $d.FullName '_chains.json'
        if (Test-Path -LiteralPath $chf) { try { foreach ($pp in (Get-Content -LiteralPath $chf -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties) { $chains[$pp.Name] = [string]$pp.Value } } catch { } }
        foreach ($it in @(Get-ChildItem -LiteralPath $d.FullName -ErrorAction SilentlyContinue)) {
            $stamp = $null
            if (-not $it.PSIsContainer -and $it.Name -match '_(\d{4}-\d\d-\d\d_\d\d-\d\d-\d\d)\.(zip|7z|rar|enc)$') { $stamp = $Matches[1] }
            elseif ($it.PSIsContainer -and $it.Name -match '^(\d{4}-\d\d-\d\d_\d\d-\d\d-\d\d)$') { $stamp = $Matches[1] }
            if (-not $stamp) { continue }
            $size = 0
            if ($it.PSIsContainer) { $size = (@(Get-ChildItem -LiteralPath $it.FullName -Recurse -File -ErrorAction SilentlyContinue) | Measure-Object Length -Sum).Sum }
            else { $size = $it.Length }
            $job = Get-JobBySafeName $d.Name
            $jn = if ($job) { [string]$job.Name } else { $d.Name }
            $dt = [datetime]::ParseExact($stamp, 'yyyy-MM-dd_HH-mm-ss', [Globalization.CultureInfo]::InvariantCulture)
            $list.Add([pscustomobject]@{ When = $dt; Job = $jn; Folder = $d.Name; Size = [int64]$size; Path = $it.FullName; Diff = $chains.ContainsKey($stamp) })
        }
    }
    foreach ($x in @($list.ToArray() | Sort-Object When -Descending)) { $x }
}

function Update-BackupList {
    $sel = [string]$cbRsJob.SelectedItem
    $Script:RsAll = [object[]]@(Get-BackupList | Where-Object { $_ -and $_.Path })
    $Script:RsFilling = $true
    $cbRsJob.Items.Clear()
    [void]$cbRsJob.Items.Add('Все задания')
    foreach ($n in @($Script:RsAll | ForEach-Object { $_.Job } | Select-Object -Unique)) { [void]$cbRsJob.Items.Add($n) }
    $cbRsJob.SelectedIndex = [Math]::Max(0, $cbRsJob.Items.IndexOf($sel))
    $Script:RsFilling = $false
    Show-BackupList
}

function Show-BackupList {
    $flt = [string]$cbRsJob.SelectedItem
    $lvBk.BeginUpdate()
    $lvBk.Items.Clear()
    $arr = [object[]]@()
    if ($null -ne $Script:RsAll) { $arr = [object[]]$Script:RsAll }
    foreach ($b in $arr) {
        if ($flt -and $flt -ne 'Все задания' -and $b.Job -ne $flt) { continue }
        $it = New-Object System.Windows.Forms.ListViewItem($b.When.ToString('dd.MM.yyyy  HH:mm'))
        [void]$it.SubItems.Add($b.Job)
        [void]$it.SubItems.Add((Format-SizeUi $b.Size))
        $fn = [System.IO.Path]::GetFileName($b.Path)
        if ($b.Diff) { $fn += '  (только изменения)' }
        [void]$it.SubItems.Add($fn)
        $it.Tag = $b
        [void]$lvBk.Items.Add($it)
    }
    Set-ListViewBanding $lvBk
    $lvBk.EndUpdate()
    Clear-RestoreSel
    if ($lvBk.Items.Count -eq 0) { $lblRsSel.Text = "Копий пока нет в папке:`n$(Get-BackupRoot)" }
}

function Format-SizeUi([int64]$b) {
    if ($b -ge 1GB) { return ('{0:N1} ГБ' -f ($b / 1GB)) }
    if ($b -ge 1MB) { return ('{0:N1} МБ' -f ($b / 1MB)) }
    if ($b -ge 1KB) { return ('{0:N0} КБ' -f ($b / 1KB)) }
    return "$b Б"
}

function Clear-RestoreSel {
    $Script:RsInfo = $null
    $clbItems.Items.Clear()
    $lblRsSel.Text = 'Выберите копию в списке выше.'; $lblRsSel.ForeColor = $Script:C.Gray
    foreach ($rr in @($rRsItems, $rRsTarget, $rRsFolder, $rRsBtns)) { $rr.Holder.Enabled = $false }
    Set-RowVisible $rRsFolder $false; Set-RowVisible $rRsTarget $true
}

function Update-RestoreName {
    if (-not $Script:RsInfo -or $Script:RsInfo.IsFiles) { return }
    $cnt = $clbItems.CheckedItems.Count
    if ($cnt -eq 1) {
        $rbRsNew.Text = 'В новую базу:'
        $tbRsName.Text = "$($clbItems.CheckedItems[0])_restored_$((Get-Date).ToString('yyyyMMdd'))"
        $rRsTarget.Hint.Text = 'Имя новой базы. Если база с таким именем уже есть - восстановление остановится, ничего не испортив.'
    } else {
        $rbRsNew.Text = 'В новые базы, к имени добавить:'
        $tbRsName.Text = "_restored_$((Get-Date).ToString('yyyyMMdd'))"
        $rRsTarget.Hint.Text = 'Например buh превратится в buh_restored_... Существующие базы не затрагиваются.'
    }
    $tbRsName.Enabled = $rbRsNew.Checked
}

function Select-RestoreBackup([string]$Path, [string]$JobName) {
    Clear-RestoreSel
    $lblRsSel.Text = 'Чтение содержимого копии...'
    $main.Cursor = 'WaitCursor'
    [System.Windows.Forms.Application]::DoEvents()
    $r = Invoke-BackendQuick -ExtraArgs @('-RestoreList', '-RestoreArchive', $Path) -TimeoutSec 600
    $main.Cursor = 'Default'
    $j = $r.Json
    if (-not $j -or -not $j.Ok) {
        $err = if ($j -and $j.Error) { [string]$j.Error } else { ($r.Out -split "`r?`n" | Where-Object { $_ } | Select-Object -Last 3) -join ' ' }
        $lblRsSel.Text = "Не удалось прочитать копию: $err"; $lblRsSel.ForeColor = $Script:C.Red
        $Script:SelfTestLog.Add("[RESTORE-LIST] fail '$err'")
        return
    }
    $type = [string]$j.Type
    if ($JobName -eq '' -or $null -eq (@($Script:Config.Jobs) | Where-Object { $_.Name -eq $JobName })) { if ($j.Job) { $JobName = [string]$j.Job } }
    $isFiles = @('File', 'OneC') -contains $type
    $Script:RsInfo = [pscustomobject]@{ Path = $Path; Job = $JobName; Type = $type; IsFiles = $isFiles; Stamp = [string]$j.Stamp }
    $tn = $type
    if ($Script:TypeInfo.Contains($type)) { $tn = $Script:TypeInfo[$type].Title }
    $lblRsSel.Text = "$([System.IO.Path]::GetFileName($Path))  -  задание «$JobName», $tn"; $lblRsSel.ForeColor = $Script:C.Text
    foreach ($n in @($j.Items)) { [void]$clbItems.Items.Add([string]$n, $true) }
    $Script:SelfTestLog.Add("[RESTORE-LIST] ok type=$type items=$((@($j.Items)) -join ',')")
    foreach ($rr in @($rRsItems, $rRsTarget, $rRsFolder, $rRsBtns)) { $rr.Holder.Enabled = $true }
    if ($isFiles) {
        Set-RowVisible $rRsTarget $false; Set-RowVisible $rRsFolder $true
        $clbItems.Enabled = ($type -ne 'File')
    } else {
        Set-RowVisible $rRsTarget $true; Set-RowVisible $rRsFolder $false
        $clbItems.Enabled = $true
        $rbRsNew.Checked = $true
        Update-RestoreName
    }
}

function Get-RestoreArgs([switch]$Verify) {
    $i = $Script:RsInfo
    $a = @('-Restore', '-RestoreArchive', $i.Path)
    if ($i.Job) { $a += @('-RestoreJob', $i.Job) }
    $items = @($clbItems.CheckedItems | ForEach-Object { [string]$_ })
    if ($i.Type -ne 'File' -and $items.Count -gt 0 -and $items.Count -lt $clbItems.Items.Count) { $a += @('-RestoreItems', ($items -join ',')) }
    if ($Verify) { return , ($a + '-RestoreVerify') }
    if ($i.IsFiles) {
        if ($tbRsFolder.Text.Trim()) { $a += @('-RestoreTarget', $tbRsFolder.Text.Trim()) }
    } elseif ($rbRsOver.Checked) { $a += '-RestoreOverwrite' }
    elseif ($items.Count -eq 1) { $a += @('-RestoreTarget', $tbRsName.Text.Trim()) }
    else { $a += @('-RestoreSuffix', $tbRsName.Text.Trim()) }
    return , $a
}

$lvBk.Add_SelectedIndexChanged({
        if ($lvBk.SelectedItems.Count -eq 0) { return }
        $b = $lvBk.SelectedItems[0].Tag
        Select-RestoreBackup $b.Path $b.Job
    })
$cbRsJob.Add_SelectedIndexChanged({ if (-not $Script:RsFilling) { Show-BackupList } })
$btnRsRefresh.Add_Click({ Update-BackupList })
$btnRsOpen.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = 'Выберите файл резервной копии'
        $dlg.Filter = 'Резервные копии (*.rar;*.7z;*.zip;*.enc)|*.rar;*.7z;*.zip;*.enc|Все файлы (*.*)|*.*'
        $root = Get-BackupRoot
        if (Test-Path -LiteralPath $root) { $dlg.InitialDirectory = $root }
        if ($dlg.ShowDialog($main) -eq 'OK') {
            $lvBk.SelectedItems.Clear()
            $job = Get-JobBySafeName ([System.IO.Path]::GetFileName([System.IO.Path]::GetDirectoryName($dlg.FileName)))
            Select-RestoreBackup $dlg.FileName $(if ($job) { [string]$job.Name } else { '' })
        }
    })
$btnRsFolder.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Куда восстановить файлы'
        if ($dlg.ShowDialog($main) -eq 'OK') { $tbRsFolder.Text = $dlg.SelectedPath }
    })
$clbItems.Add_ItemCheck({ $main.BeginInvoke([Action] { Update-RestoreName }) | Out-Null })
$rbRsNew.Add_CheckedChanged({ $tbRsName.Enabled = $rbRsNew.Checked })
$rbRsOver.Add_CheckedChanged({
        if ($rbRsOver.Checked -and $Script:UiReady -and -not $Script:SelfTest) {
            $ans = Show-Msg "Внимание: существующая база будет ЗАМЕНЕНА данными из копии.`nВсё, что было изменено в ней после даты копии, пропадёт.`n`nПрежние данные сохраняются до успешного завершения замены, но лучше сначала восстановить в новую базу и проверить её. Всё равно выбрать замену?" 'Warning' 'YesNo' $main
            if ($ans -ne 'Yes') { $rbRsNew.Checked = $true }
        }
    })

$btnRsVerify.Add_Click({
        if (-not $Script:RsInfo) { return }
        if ($Script:RsInfo.Type -ne 'File' -and $clbItems.CheckedItems.Count -eq 0) { Show-Msg 'Отметьте хотя бы одну базу.' 'Warning' 'OK' $main; return }
        Save-Config -Quiet
        $code = Invoke-BackendUi -ExtraArgs (Get-RestoreArgs -Verify) -Title 'Проверка копии' -IsTest $true -Owner $main -ShotName 'restore-verify' -DoneText 'Проверка пройдена: из этой копии можно восстановиться. Временная база удалена.'
        $Script:SelfTestLog.Add("[RESTORE-VERIFY] code=$code")
        Update-History
    })
$btnRsRun.Add_Click({
        $i = $Script:RsInfo
        if (-not $i) { return }
        $items = @($clbItems.CheckedItems | ForEach-Object { [string]$_ })
        if ($i.Type -ne 'File' -and $items.Count -eq 0) { Show-Msg 'Отметьте хотя бы одну базу.' 'Warning' 'OK' $main; return }
        if (-not $i.IsFiles -and $rbRsNew.Checked -and -not $tbRsName.Text.Trim()) { Show-Msg 'Укажите имя новой базы.' 'Warning' 'OK' $main; return }
        if ($i.IsFiles) {
            $dest = if ($tbRsFolder.Text.Trim()) { $tbRsFolder.Text.Trim() } else { 'папку «Восстановлено» рядом с копиями' }
            $q = "Восстановить файлы из копии от $($i.Stamp) в $dest ?"
        } elseif ($rbRsOver.Checked) {
            $q = "ПОСЛЕДНЕЕ ПРЕДУПРЕЖДЕНИЕ.`n`nБазы $($items -join ', ') будут заменены данными из копии от $($i.Stamp). Всё, что изменилось в них после этой даты, пропадёт.`n`nПеред заменой копия проверяется, а прежние данные сохраняются до успешного завершения (MySQL - во временной базе, PostgreSQL - под именем *_old_*, SQL Server - страховочная копия на сервере). Если замена не удастся, путь к сохранённым данным будет в отчёте.`n`nПродолжить?"
        } elseif ($items.Count -eq 1) {
            $q = "Восстановить базу $($items[0]) из копии от $($i.Stamp) в новую базу «$($tbRsName.Text.Trim())»?`nРабочая база не изменится."
        } else {
            $q = "Восстановить базы $($items -join ', ') в новые базы с окончанием «$($tbRsName.Text.Trim())»?`nРабочие базы не изменятся."
        }
        if (-not $Script:SelfTest) {
            if ((Show-Msg $q $(if ($rbRsOver.Checked) { 'Warning' } else { 'Question' }) 'YesNo' $main) -ne 'Yes') { return }
        }
        Save-Config -Quiet
        $code = Invoke-BackendUi -ExtraArgs (Get-RestoreArgs) -Title 'Восстановление из копии' -IsTest $false -Owner $main -ShotName 'restore-run' -DoneText 'Восстановление завершено. Подробности - в отчёте ниже.'
        $Script:SelfTestLog.Add("[RESTORE-RUN] code=$code")
        Update-History
        if ($rbRsNew.Checked) { Update-RestoreName }
    })

# ===========================================================================
# Раздел: Журнал операций
# ===========================================================================
$lblHistHint = New-Ctl Label @{ Dock = 'Top'; Height = 30; ForeColor = $Script:C.Gray; Text = 'Все запуски - ручные и по расписанию. Двойной щелчок - открыть подробный отчёт.' }
$lvHist = New-Ctl ListView @{ Dock = 'Fill'; View = 'Details'; FullRowSelect = $true; GridLines = $true; HideSelection = $false; MultiSelect = $false }
[void]$lvHist.Columns.Add('Дата и время', 160)
[void]$lvHist.Columns.Add('Что', 100)
[void]$lvHist.Columns.Add('Результат', 260)
[void]$lvHist.Columns.Add('Ошибок', 80)
[void]$lvHist.Columns.Add('Предупреждений', 120)
$histBtns = New-Ctl FlowLayoutPanel @{ Dock = 'Right'; Width = 230; FlowDirection = 'TopDown'; WrapContents = $false; Padding = (Pad 12 0 0 0) }
$btnHistOpen = New-Button 'Открыть отчёт' 205 'accent'
$btnHistNotepad = New-Button 'Открыть в Блокноте' 205
$btnHistFolder = New-Button 'Папка с отчётами' 205
$btnHistRefresh = New-Button 'Обновить' 205
$histBtns.Controls.AddRange(@($btnHistOpen, $btnHistNotepad, $btnHistFolder, $btnHistRefresh))
$tabLog.Controls.Add($lvHist); $tabLog.Controls.Add($histBtns); $tabLog.Controls.Add($lblHistHint)

function Update-History {
    $lvHist.BeginUpdate()
    $lvHist.Items.Clear()
    foreach ($h in (Get-RunHistory)) {
        $it = New-Object System.Windows.Forms.ListViewItem($h.When)
        [void]$it.SubItems.Add($h.Kind)
        [void]$it.SubItems.Add($h.Text)
        [void]$it.SubItems.Add([string]$h.Errors)
        [void]$it.SubItems.Add([string]$h.Warnings)
        $it.ForeColor = Get-CodeColor $h.Code
        $it.Tag = $h.Path
        [void]$lvHist.Items.Add($it)
    }
    Set-ListViewBanding $lvHist
    $lvHist.EndUpdate()
    if ($lvHist.Items.Count -eq 0) { $lblHistHint.Text = 'Запусков ещё не было. Используйте «Проверить конфигурацию» или запустите резервное копирование на главном экране «Базы данных».' }
    else { $lblHistHint.Text = 'Все запуски - ручные и по расписанию. Двойной щелчок - открыть подробный отчёт.' }
}
$openHist = {
    if ($lvHist.SelectedItems.Count -eq 0) { return }
    $p = [string]$lvHist.SelectedItems[0].Tag
    [void](Show-RunWindow -Run $null -Title "Отчёт: $($lvHist.SelectedItems[0].Text)" -ViewFile $p -Owner $main -ShotName 'history-view')
}
$lvHist.Add_DoubleClick({ & $openHist })
$btnHistOpen.Add_Click({ & $openHist })
$btnHistNotepad.Add_Click({ if ($lvHist.SelectedItems.Count -gt 0) { Start-Process notepad.exe -ArgumentList ('"' + [string]$lvHist.SelectedItems[0].Tag + '"') } })
$btnHistFolder.Add_Click({ $d = Get-LogDir; if (-not (Test-Path -LiteralPath $d)) { $null = New-Item -ItemType Directory -Path $d -Force }; Start-Process explorer.exe -ArgumentList ('"' + $d + '"') })
$btnHistRefresh.Add_Click({ Update-History })

# ===========================================================================
# Общие действия
# ===========================================================================
function Read-AllTabs { Read-FtpTab; Read-CloudTab; Read-StorageTab; Read-NotifyTab; Read-ScheduleTab }

# Последний запуск: читаем только хвост самого свежего отчёта (быстро), а не весь журнал
function Update-LastRunInfo {
    param([string]$Dir = '')
    $Script:LastRun = $null
    try {
        $dir = $(if ($Dir) { Join-Path $Dir 'Логи' } else { Get-LogDir })
        if (-not (Test-Path -LiteralPath $dir)) { return }
        $fi = Get-ChildItem -LiteralPath $dir -Filter 'backup_*.log' -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '^backup_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}\.log$' } |
            Sort-Object Name -Descending | Select-Object -First 1
        if (-not $fi) { return }
        $lines = @(Get-Content -LiteralPath $fi.FullName -Tail 80 -ErrorAction Stop)
        $code = -1
        for ($i = $lines.Count - 1; $i -ge 0; $i--) { if ($lines[$i] -match 'Код выхода: (\d)') { $code = [int]$Matches[1]; break } }
        $null = $fi.Name -match '(\d{4})-(\d{2})-(\d{2})_(\d{2})-(\d{2})-(\d{2})'
        $when = "$($Matches[3]).$($Matches[2]).$($Matches[1])  $($Matches[4]):$($Matches[5])"
        $txt = switch ($code) { 0 { 'Успешно' } 1 { 'С предупреждениями' } 2 { 'С ошибками' } 3 { 'Критическая ошибка' } default { 'Не завершён' } }
        $Script:LastRun = [pscustomobject]@{ When = $when; Code = $code; Text = $txt; Path = $fi.FullName }
    } catch { $Script:LastRun = $null }
}

function Update-Header {
    $jobs = @($Script:Config.Jobs)
    $en = @($jobs | Where-Object { Get-BoolOr $_.Enabled $true }).Count
    if ($jobs.Count -eq 0) { $lblHdr1.Text = 'Баз для копирования: нет'; $lblHdr1.ForeColor = $Script:C.Amber }
    else { $lblHdr1.Text = "Баз для копирования: $en из $($jobs.Count)"; $lblHdr1.ForeColor = $Script:C.Text }
    $ftp = $Script:Config.Ftp
    if (Get-BoolOr $ftp.Enabled $false) { $lblHdr1.Text += "   |   FTP: $($ftp.Host)" } else { $lblHdr1.Text += '   |   FTP: выключен' }
    $cl = $Script:Config.Cloud
    if ($cl -and (Get-BoolOr $cl.Enabled $false)) { $lblHdr1.Text += "   |   облако: $(Get-CloudKindTitle ([string]$cl.Kind))" }
    # Планировщик опрашивается только после показа окна и не чаще раза в 30 секунд
    if ($Script:AllowTaskQuery) {
        $s = Get-ScheduleSummary
        $lblHdr2.Text = $s.Text; $lblHdr2.ForeColor = $s.Color
    } else {
        $lblHdr2.Text = 'Автоматический бэкап: проверяется...'; $lblHdr2.ForeColor = $Script:C.Gray
    }
    $lr = $Script:LastRun
    if ($lr) {
        $lblHdr3.Text = "Последний запуск: $($lr.When) - $($lr.Text.ToLower())"
        $lblHdr3.ForeColor = Get-CodeColor $lr.Code
    } else { $lblHdr3.Text = 'Запусков ещё не было'; $lblHdr3.ForeColor = $Script:C.Gray }
    $btnRun.Enabled = ($en -gt 0)
}

# Создание основной папки, папки логов и папок заданий (если их ещё нет)
function Ensure-BackupFolders {
    $root = Get-BackupRoot
    foreach ($p in @($root, (Join-Path $root 'Логи'))) {
        if (-not (Test-Path -LiteralPath $p -PathType Container)) { $null = New-Item -ItemType Directory -Path $p -Force -ErrorAction Stop }
    }
    foreach ($j in @($Script:Config.Jobs)) {
        $n = [string]$j.Name
        if (-not $n) { continue }
        $d = Join-Path $root (Get-SafeName $n)
        if (-not (Test-Path -LiteralPath $d -PathType Container)) { $null = New-Item -ItemType Directory -Path $d -Force -ErrorAction SilentlyContinue }
    }
    # Папка могла только что появиться - сбрасываем кэш доступности.
    $Script:FolderOkAt = $null
    return $root
}

$openRoot = {
    $root = Get-BackupRoot
    if (-not (Test-Path -LiteralPath $root)) { $null = New-Item -ItemType Directory -Path $root -Force }
    $Script:FolderOkAt = $null
    Start-Process explorer.exe -ArgumentList ('"' + $root + '"')
}

$btnOpenRoot.Add_Click({ & $openRoot })
function Invoke-RunAllBackup {
    $jobs = @($Script:Config.Jobs | Where-Object { Get-BoolOr $_.Enabled $true })
    if ($jobs.Count -eq 0) {
        Show-Msg 'Нет выбранных баз. Поставьте галочки напротив нужных баз в списке на главном экране.' 'Warning' 'OK' $main
        return
    }
    # Автотест не должен открывать диалоги: он проверяет обычный запуск.
    if ($Script:SelfTest) {
        Save-Config -Quiet
        [void](Invoke-BackendUi -ExtraArgs @() -Title 'Резервное копирование' -IsTest $false -Owner $main -ShotName 'run-all')
        Update-LastRunInfo; Update-Header; Update-Overview
        return
    }
    $root = Get-BackupRoot
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Выберите папку, в которую сохранить резервные копии выбранных баз'
    $dlg.ShowNewFolderButton = $true
    if (Test-Path -LiteralPath $root) { $dlg.SelectedPath = $root }
    $res = $dlg.ShowDialog($main)
    if ($res -ne [System.Windows.Forms.DialogResult]::OK) { Set-Status 'Запуск отменён: папка не выбрана.' $Script:C.Gray; return }
    $dest = ([string]$dlg.SelectedPath).Trim()
    if (-not $dest) { Set-Status 'Запуск отменён: папка не выбрана.' $Script:C.Gray; return }
    $chk = Test-BackupFolder $dest -Create
    if (-not $chk.Ok) {
        Show-Msg "Выбранная папка недоступна для записи:`n$dest`n`n$($chk.Error)`n`nВыберите другую папку." 'Warning' 'OK' $main
        return
    }
    $names = @($jobs | ForEach-Object { [string]$_.Name } | Where-Object { $_ } | Select-Object -Unique)
    if ($names.Count -eq 0) {
        Show-Msg 'У выбранных баз не заполнены названия заданий. Откройте задание и укажите название.' 'Warning' 'OK' $main
        return
    }
    $n = $names.Count
    $b = Get-RuPlural $n 'база' 'базы' 'баз'
    $msg = "Будет скопировано: $n $b.`n`nПапка для копий:`n$dest`n`nКопии сохранятся в эту папку только для текущего запуска. Основная папка в настройках и автоматические запуски по расписанию не изменятся."
    if ((Show-Msg $msg 'Question' 'YesNo' $main) -ne 'Yes') { Set-Status 'Запуск отменён.' $Script:C.Gray; return }
    Save-Config -Quiet
    $args = @('-JobName', ($names -join ','), '-BackupRootOverride', $dest)
    $code = Invoke-BackendUi -ExtraArgs $args -Title "Резервное копирование ($n $b)" -IsTest $false -Owner $main -ShotName 'run-selected' -RootOverride $dest
    if ($code -ge 0) { Update-LastRunInfo -Dir $dest } else { Update-LastRunInfo }
    Update-Header; Update-Overview
    if ($code -eq 0) { Set-Status "Резервное копирование завершено. Копии сохранены в $dest" $Script:C.Green }
    elseif ($code -eq 1) { Set-Status "Резервное копирование завершено с предупреждениями. Копии: $dest" $Script:C.Amber }
    elseif ($code -ge 2) { Set-Status "Резервное копирование завершилось с ошибками. Подробности в журнале: $dest" $Script:C.Red }
}
$btnRun.Add_Click({ Invoke-RunAllBackup })
$btnCheck.Add_Click({
        if ($Script:Config.Jobs.Count -eq 0 -and -not $chkFtp.Checked) {
            Show-Msg 'Пока нечего проверять: добавьте базу на главном экране или откройте настройки выбранной базы.' 'Information' 'OK' $main
            return
        }
        Save-Config -Quiet
        [void](Invoke-BackendUi -ExtraArgs @('-TestOnly') -Title 'Проверка всех настроек' -IsTest $true -Owner $main -ShotName 'test-all')
        Update-LastRunInfo; Update-Header; Update-Overview
    })
$btnHelp.Add_Click({
        $Script:HelpRootPath = (Get-BackupRoot)
        $t = @"
Как пользоваться:

1. На главном экране нажмите «Добавить базу» или выберите найденную базу и откройте её настройки
   (MySQL, MariaDB, PostgreSQL, SQL Server, файловая или серверная 1С),
   укажите компьютер, логин и пароль. Нажмите «Проверить подключение» в главном списке баз.

2. Раздел «Папка и хранение копий» - выберите основную папку для копий кнопкой
   «Обзор...». Внутри программа сама создаст папку для каждого задания
   и папку «Логи». Там же - сжатие, шифрование архивов и вторая копия.

3. Раздел «FTP / FTPS» или «Облачное хранение» - дополнительное хранение копий
   (FTP, FTPS, Яндекс Диск, S3, SFTP, Google Drive через rclone).

4. Нажмите «Запустить для отмеченных баз» на главном экране («Базы данных»)
   и посмотрите результат.

5. Раздел «Расписание» - включите автоматический бэкап, например каждую ночь в 02:00.

6. Раздел «Уведомления» - результат каждого бэкапа можно получать в Telegram
   или на почту, а также предупреждение, если свежих копий давно нет.

7. Раздел «Восстановление» - выберите копию и восстановите базу (по умолчанию
   под новым именем, рабочая база не затрагивается) или просто проверьте,
   что из копии можно восстановиться.

Копии лежат в основной папке: $($Script:HelpRootPath)
Отчёты о каждом запуске - в разделе «Журнал операций». Ошибки там выделены красным,
под каждой написана возможная причина и что сделать.

Подробная инструкция - в файле README.md рядом с программой. Открыть её?
"@
        if ((Show-Msg $t 'Information' 'YesNo' $main) -eq 'Yes' -and (Test-Path -LiteralPath $Script:Readme)) { Start-Process notepad.exe -ArgumentList ('"' + $Script:Readme + '"') }
    })
$btnDiag.Add_Click({
        $cmd = Join-Path $PSScriptRoot 'Start-Diagnostics.cmd'
        if ($Script:SelfTest) { $Script:SelfTestLog.Add("[DIAG] exists=$(Test-Path -LiteralPath $cmd) path=$cmd"); return }
        if (Test-Path -LiteralPath $cmd) {
            try { Start-Process -FilePath $cmd -WorkingDirectory $PSScriptRoot }
            catch { Show-Msg "Не удалось запустить диагностику:`n$($_.Exception.Message)" 'Error' 'OK' $main }
        } else {
            Show-Msg "Файл Start-Diagnostics.cmd не найден рядом с программой.`n`nПапка программы: $PSScriptRoot`nФайл настроек: $($Script:ConfigPath)`nПапка копий: $(Get-BackupRoot)" 'Warning' 'OK' $main
        }
    })
$btnSave.Add_Click({ Save-Config })
$btnExit.Add_Click({ $main.Close() })

$main.Add_FormClosing({
        param($s, $e)
        if ($Script:SelfTest) { return }
        try {
            if (-not (Test-Dirty)) { return }
            $ans = Show-Msg 'Сохранить изменения в настройках?' 'Question' 'YesNoCancel' $main
            if ($ans -eq 'Cancel') { $e.Cancel = $true; return }
            if ($ans -eq 'Yes') {
                # Ошибку сохранения не скрываем: сообщаем и оставляем окно открытым,
                # иначе пользователь потеряет настройки, считая их сохранёнными.
                if (-not (Save-Config -Quiet)) {
                    Show-Msg "Не удалось сохранить настройки, поэтому программа осталась открытой.`n`n$($Script:LastSaveError)`n`nПроверьте папку с программой и права на запись файла $($Script:ConfigPath)." 'Error' 'OK' $main
                    $e.Cancel = $true
                }
            }
        } catch {
            $e.Cancel = $true
            Show-Msg ("Не удалось проверить изменения в настройках:`n" + $_.Exception.Message) 'Error' 'OK' $main
        }
    })

# Планировщик не опрашиваем до показа окна: это заметно ускоряет запуск
$Script:AllowTaskQuery = $false
$Script:LastRun = $null
$Script:ActivePage = $tabOverview

# --- Заполнение
Write-FtpTab
Write-CloudTab
Write-StorageTab
Write-NotifyTab
Write-ScheduleTab
Read-AllTabs
$Script:SavedJson = Get-ConfigJson
Update-LastRunInfo
Show-Page $tabOverview
if ($Script:FirstRun) {
    Set-Status 'Первый запуск: выберите папку для копий и добавьте базу' $Script:C.Accent
} else {
    Set-Status "Настройки загружены из $($Script:ConfigPath)"
}
if (-not (Test-Path -LiteralPath $Script:Backend)) {
    Show-Msg "Не найден основной скрипт Backup-Databases.ps1.`nОн должен лежать в той же папке, что и эта программа:`n$PSScriptRoot" 'Error'
}
# Двойная буферизация списков: без мерцания и быстрее прокрутка
foreach ($lv in @($lvBk, $lvHist)) {
    try { [void]$lv.GetType().GetProperty('DoubleBuffered', [Reflection.BindingFlags]'Instance,NonPublic').SetValue($lv, $true, $null) } catch { }
}
# Единое оформление применяется ко всем таблицам программы, включая разделы настроек,
# которые ещё не открывались: шапки, фон, чередование строк и наведение.
Initialize-AllListViews $main
# Полная тёмная тема всего дерева контролов главного окна. Для остальных форм
# она применяется автоматически при показе (см. New-Ctl).
Apply-DarkTheme $main
# ===========================================================================
# Мастер первой настройки: запускается, если файла настроек ещё нет
# ===========================================================================
function Start-FirstRunWizard {
    $Script:WizResult = $false
    $f = New-Ctl Form @{ Text = 'Первая настройка'; ClientSize = (Sz 680 320); StartPosition = 'CenterParent'; FormBorderStyle = 'FixedDialog'; MaximizeBox = $false; MinimizeBox = $false; Font = $Script:FontMain; BackColor = $Script:C.Page; Padding = (Pad 18 14 18 12); ShowInTaskbar = $false }
    $Script:WizForm = $f
    $grid = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 5 }
    [void]$grid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    foreach ($i in 1..5) { [void]$grid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize))) }
    $lblT = New-Ctl Label @{ Text = 'Первый запуск: выберите папку для резервных копий'; Font = $Script:FontBig; AutoSize = $true; ForeColor = $Script:C.Navy; Margin = (Pad 0 0 0 8) }
    $lblI = New-Ctl Label @{ Text = 'В этой папке программа будет хранить копии баз. Подойдёт локальный диск, сетевой ресурс или внешний диск. Для каждого задания и для отчётов программа сама создаст подпапки.'; AutoSize = $true; MaximumSize = (Sz 620 0); ForeColor = $Script:C.Text; Margin = (Pad 0 0 0 12) }
    $tbWizPath = New-TextBox 440
    try { $tbWizPath.Text = Get-BackupRoot } catch { }
    $btnWizBrowse = New-Button 'Обзор...'
    $linePath = New-Line @($tbWizPath, $btnWizBrowse)
    $lblWizHint = New-Ctl Label @{ Text = 'Если ничего не менять, копии будут храниться в папке по умолчанию на рабочем столе.'; AutoSize = $true; ForeColor = $Script:C.Gray; Margin = (Pad 0 6 0 10); MaximumSize = (Sz 620 0) }
    $wizBtns = New-Ctl FlowLayoutPanel @{ AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; FlowDirection = 'RightToLeft'; Dock = 'Fill' }
    $btnWizOk = New-Button 'Продолжить' 0 'primary'
    $btnWizCancel = New-Button 'Отмена'
    $wizBtns.Controls.AddRange(@($btnWizOk, $btnWizCancel))
    $grid.Controls.Add($lblT, 0, 0); $grid.Controls.Add($lblI, 0, 1); $grid.Controls.Add($linePath, 0, 2); $grid.Controls.Add($lblWizHint, 0, 3); $grid.Controls.Add($wizBtns, 0, 4)
    $f.Controls.Add($grid)
    $f.AcceptButton = $btnWizOk
    $f.CancelButton = $btnWizCancel

    $btnWizBrowse.Add_Click({
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = 'Выберите основную папку для резервных копий'
            try { if ($tbWizPath.Text -and (Test-Path -LiteralPath $tbWizPath.Text)) { $dlg.SelectedPath = $tbWizPath.Text } } catch { }
            if ($dlg.ShowDialog($Script:WizForm) -eq 'OK') { $tbWizPath.Text = $dlg.SelectedPath }
        })
    $btnWizCancel.Add_Click({ $Script:WizForm.Close() })
    $btnWizOk.Add_Click({
            $p = ([string]$tbWizPath.Text).Trim()
            if (-not $p) {
                Show-Msg 'Укажите папку для резервных копий или нажмите «Обзор...», чтобы выбрать её.' 'Warning' 'OK' $Script:WizForm
                return
            }
            $chk = Test-BackupFolder $p -Create
            if (-not $chk.Ok) {
                Show-Msg "Не удалось использовать эту папку:`n$p`n`n$($chk.Error)`n`nВыберите другую папку или проверьте права на запись." 'Error' 'OK' $Script:WizForm
                return
            }
            $Script:Config['BackupRootPath'] = (Resolve-BackupRootPath $p ([string]$Script:Config.DesktopPath) ([string]$Script:Config.BackupRootName))
            try { $null = Ensure-BackupFolders } catch { }
            if (-not (Save-Config -Quiet)) {
                Show-Msg "Папка выбрана, но сохранить настройки не удалось:`n$($Script:LastSaveError)" 'Error' 'OK' $Script:WizForm
                return
            }
            $Script:WizResult = $true
            $Script:WizForm.Close()
        })
    [void]$f.ShowDialog($main)
    if ($Script:WizResult) {
        Write-StorageTab
        # Шаг 2: FTP-сервер (необязательно). Базы данных при этом ищутся
        # автоматически в фоне — это не зависит от мастера.
        $ftpStep = Show-FirstRunFtpStep
        Show-Page $tabOverview
        if ($ftpStep -eq 'saved') {
            Set-Status 'Папка и FTP сохранены. Базы данных ищутся автоматически — они появятся на главном экране.' $Script:C.Green
        } else {
            Set-Status 'Папка сохранена, FTP не настроен (настроить позже: раздел «FTP / FTPS»). Базы данных ищутся автоматически — они появятся на главном экране.' $Script:C.Green
        }
    } else {
        Set-Status 'Первая настройка не завершена: папку для копий можно выбрать в разделе «Папка и хранение копий».' $Script:C.Amber
    }
}

# ===========================================================================
# Шаг 2 мастера первой настройки: FTP-сервер (необязательно).
# Адрес можно найти в сети (Show-FtpScanDialog), логин и пароль вводит
# пользователь — секреты автоматически не подтягиваются.
# Возвращает 'saved' (FTP настроен) или 'skipped' (FTP выключен).
# ===========================================================================
function Show-FirstRunFtpStep {
    $Script:WizFtpResult = 'skipped'
    $f = New-Ctl Form @{ Text = 'Первая настройка — шаг 2 из 2'; ClientSize = (Sz 700 360); StartPosition = 'CenterParent'; FormBorderStyle = 'FixedDialog'; MaximizeBox = $false; MinimizeBox = $false; Font = $Script:FontMain; BackColor = $Script:C.Page; Padding = (Pad 18 14 18 12); ShowInTaskbar = $false }
    $grid = New-Ctl TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 6 }
    [void]$grid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    foreach ($i in 1..6) { [void]$grid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize))) }
    $lblT = New-Ctl Label @{ Text = 'FTP-сервер для второй копии (можно пропустить)'; Font = $Script:FontBig; AutoSize = $true; ForeColor = $Script:C.Navy; Margin = (Pad 0 0 0 8) }
    $lblI = New-Ctl Label @{ Text = 'Базы данных программа ищет сама — они появятся на главном экране. Здесь настройте выгрузку копий на FTP: нажмите «Найти в сети...» или введите адрес, затем укажите логин и пароль. Пароль автоматически не подтягивается — введите его сами.'; AutoSize = $true; MaximumSize = (Sz 640 0); ForeColor = $Script:C.Text; Margin = (Pad 0 0 0 12) }
    $tbWizFtpHost = New-TextBox 230
    $numWizFtpPort = New-Number 1 65535 21 70
    $btnWizFtpFind = New-Button 'Найти в сети...'
    $lineHost = New-Line @($btnWizFtpFind, (New-Ctl Label @{ Text = 'Адрес:'; AutoSize = $true; Margin = (Pad 10 6 4 0) }), $tbWizFtpHost, (New-Ctl Label @{ Text = 'Порт:'; AutoSize = $true; Margin = (Pad 8 6 4 0) }), $numWizFtpPort)
    $tbWizFtpUser = New-TextBox 150
    $tbWizFtpPass = New-PasswordBox
    $lineCreds = New-Line @((New-Ctl Label @{ Text = 'Логин:'; AutoSize = $true; Margin = (Pad 2 6 4 0) }), $tbWizFtpUser, (New-Ctl Label @{ Text = 'Пароль:'; AutoSize = $true; Margin = (Pad 8 6 4 0) }), $tbWizFtpPass)
    $lblWizFtpSt = New-Ctl Label @{ Text = 'Сервер не выбран — введите адрес вручную, найдите в сети или нажмите «Пропустить».'; AutoSize = $true; MaximumSize = (Sz 640 0); ForeColor = $Script:C.Gray; Margin = (Pad 0 8 0 8) }
    $wizFtpBtns = New-Ctl FlowLayoutPanel @{ AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; FlowDirection = 'RightToLeft'; Dock = 'Fill' }
    $btnWizFtpDone = New-Button 'Готово' 0 'primary'
    $btnWizFtpTest = New-Button 'Проверить подключение'
    $btnWizFtpSkip = New-Button 'Пропустить'
    # Порядок добавления при потоке справа налево: Готово окажется справа.
    $wizFtpBtns.Controls.AddRange(@($btnWizFtpDone, $btnWizFtpTest, $btnWizFtpSkip))
    $grid.Controls.Add($lblT, 0, 0); $grid.Controls.Add($lblI, 0, 1); $grid.Controls.Add($lineHost, 0, 2); $grid.Controls.Add($lineCreds, 0, 3); $grid.Controls.Add($lblWizFtpSt, 0, 4); $grid.Controls.Add($wizFtpBtns, 0, 5)
    $f.Controls.Add($grid)
    $f.CancelButton = $btnWizFtpSkip

    $btnWizFtpFind.Add_Click({
            $sel = Show-FtpScanDialog
            if ($sel) {
                $tbWizFtpHost.Text = [string]$sel.Host
                $numWizFtpPort.Value = [Math]::Min(65535, [Math]::Max(1, [int]$sel.Port))
                $lblWizFtpSt.Text = "Найден FTP-сервер: $($sel.Host):$($sel.Port). Укажите логин и пароль."
                $lblWizFtpSt.ForeColor = $Script:C.Green
            }
        })

    # Общая запись полей мастера в конфиг; пароль шифруется сразу (DPAPI).
    $writeWizFtp = {
        $x = $Script:Config.Ftp
        $x['Host'] = ($tbWizFtpHost.Text.Trim() -replace '^(ftps?://)', '').TrimEnd('/')
        $x['Port'] = [int]$numWizFtpPort.Value
        $x['User'] = $tbWizFtpUser.Text.Trim()
        if ($tbWizFtpPass.Text) { $x['Password'] = Protect-Secret $tbWizFtpPass.Text; $tbWizFtpPass.Text = '' }
        if (-not $x['RemoteDir']) { $x['RemoteDir'] = '/backups' }
    }

    $btnWizFtpTest.Add_Click({
            if (-not $tbWizFtpHost.Text.Trim() -or -not $tbWizFtpUser.Text.Trim()) {
                $lblWizFtpSt.Text = 'Заполните адрес сервера и логин, чтобы проверить подключение.'
                $lblWizFtpSt.ForeColor = $Script:C.Amber
                return
            }
            & $writeWizFtp
            $Script:Config.Ftp['Enabled'] = $true
            if (-not (Save-Config -Quiet)) {
                $lblWizFtpSt.Text = "Не удалось сохранить настройки: $($Script:LastSaveError)"
                $lblWizFtpSt.ForeColor = $Script:C.Red
                return
            }
            $code = Invoke-BackendUi -ExtraArgs @('-TestOnly', '-FtpOnly') -Title 'Проверка подключения к FTP' -IsTest $true -Owner $f -ShotName 'test-ftp-wizard'
            if ($code -ge 0 -and $code -le 1) {
                $lblWizFtpSt.Text = 'Подключение работает. Нажмите «Готово», чтобы сохранить настройки.'
                $lblWizFtpSt.ForeColor = $Script:C.Green
            } else {
                $lblWizFtpSt.Text = 'Подключение не прошло — причина в журнале. Исправьте данные или нажмите «Пропустить».'
                $lblWizFtpSt.ForeColor = $Script:C.Red
            }
        })
    $btnWizFtpSkip.Add_Click({
            $Script:Config.Ftp['Enabled'] = $false
            try { Save-Config -Quiet } catch { }
            $Script:WizFtpResult = 'skipped'
            $f.Close()
        })
    $btnWizFtpDone.Add_Click({
            $ftpHost = $tbWizFtpHost.Text.Trim()
            if (-not $ftpHost) {
                # Пустой адрес = FTP не нужен
                $Script:Config.Ftp['Enabled'] = $false
                try { Save-Config -Quiet } catch { }
                $Script:WizFtpResult = 'skipped'
                $f.Close()
                return
            }
            if (-not $tbWizFtpUser.Text.Trim()) {
                $lblWizFtpSt.Text = 'Укажите логин от FTP-сервера или нажмите «Пропустить».'
                $lblWizFtpSt.ForeColor = $Script:C.Amber
                return
            }
            & $writeWizFtp
            $Script:Config.Ftp['Enabled'] = $true
            if (-not (Save-Config -Quiet)) {
                $lblWizFtpSt.Text = "Настройки не сохранены: $($Script:LastSaveError)"
                $lblWizFtpSt.ForeColor = $Script:C.Red
                return
            }
            $Script:WizFtpResult = 'saved'
            $f.Close()
        })
    [void]$f.ShowDialog($main)
    return $Script:WizFtpResult
}

$main.Add_Shown({
        $Script:UiReady = $true
        $Script:AllowTaskQuery = $true
        Update-Header
        Update-Overview
        if ($Script:FirstRun) {
            $Script:FirstRun = $false
            Start-FirstRunWizard
            Update-Header
            Update-Overview
        }
        # Обнаружение баз: сначала показываем сохранённый кэш, затем запускаем
        # фоновое сканирование. Главное окно к этому моменту уже открыто.
        try { $Script:FoundItems = @(Read-DiscoveryCache) } catch { }
        try { Update-MainList } catch { $Script:SelfTestLog.Add("[MAINLIST] $($_.Exception.Message)") }
        try { Update-Overview -NoList } catch { $Script:SelfTestLog.Add("[OVERVIEW] $($_.Exception.Message)") }
        if ((Get-BoolOr $Script:Config.AutoDiscover $true) -and -not $Script:SelfTest) {
            $mode = 'Full'
            if (@($Script:FoundItems).Count -gt 0) { $mode = 'Quick' }
            Start-DiscoveryScan $mode
        }
    })

# ===========================================================================
# Режим самопроверки (для автоматического тестирования)
# ===========================================================================
if ($Script:SelfTest) {
    $null = New-Item -ItemType Directory -Path $Script:SelfTest -Force
    $main.Show()
    [System.Windows.Forms.Application]::DoEvents()
    $Script:UiReady = $true
    Update-Header
    $i = 1
    foreach ($tp in @($Script:Pages)) {
        Show-Page $tp
        if ($tp -eq $tabStore) { Update-ToolsView -Refresh }
        if ($tp -eq $tabRestore) { try { Update-BackupList } catch { [Console]::Error.WriteLine("RSERR2: $($_.Exception.Message) | line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line) | $($_.ScriptStackTrace)") } }
        [System.Windows.Forms.Application]::DoEvents()
        Save-Shot $main ("main_{0}" -f $i)
        $i++
    }
    Show-Page $tabOverview
    Set-Drawer $true
    [System.Windows.Forms.Application]::DoEvents()
    Save-Shot $main 'drawer'
    Set-Drawer $false
    [System.Windows.Forms.Application]::DoEvents()
    Show-Page $tabOverview
    # Редакторы для каждого типа
    $k = 0
    foreach ($j in @($Script:Config.Jobs)) { $k++; [void](Show-JobEditor -Job $j -Owner $main -ShotName ("editor_{0}_{1}" -f $k, $j.Type)) }
    [void](Show-JobEditor -Job $null -Owner $main -ShotName 'editor_new')
    # Сохранение и повторная загрузка не должны менять настройки
    Save-Config -Quiet
    $before = Get-ConfigJson
    Import-Config; Write-FtpTab; Write-CloudTab; Write-StorageTab; Write-NotifyTab; Write-ScheduleTab; Read-AllTabs
    $after = Get-ConfigJson
    $Script:SelfTestLog.Add("[ROUNDTRIP] equal=$($before -eq $after)")
    # Перенос настроек: сохранить в файл и загрузить обратно
    try {
        $xf = Join-Path $Script:SelfTest 'settings.dbbk'
        $before2 = Get-ConfigJson
        Export-Settings $xf 'test-pass-123'
        $raw = [System.IO.File]::ReadAllBytes($xf)
        $plainLeak = [System.Text.Encoding]::UTF8.GetString($raw) -match 'plain:'
        $bad = $false; try { [void](Import-Settings $xf 'wrong-pass') } catch { $bad = $_.Exception.Message -match 'Неверный пароль' }
        $n2 = Import-Settings $xf 'test-pass-123'
        $Script:SelfTestLog.Add("[XFER] jobs=$n2 wrongpw-rejected=$bad leak=$plainLeak sameJobs=$(@((($before2 | ConvertFrom-Json).Jobs)).Count -eq $n2)")
    } catch { $Script:SelfTestLog.Add("[XFER] ERROR $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)") }
    # Облако: проверка подключения, если включено
    if (Get-BoolOr $Script:Config.Cloud.Enabled $false) { Show-Page $tabCloud; [System.Windows.Forms.Application]::DoEvents(); $btnClTest.PerformClick() }
    # Запуски
    $testItem = $null
    foreach ($candidate in $lvOv.Items) { if ($candidate.Tag -and $candidate.Tag.Job) { $testItem = $candidate; break } }
    if ($testItem) { $testItem.Selected = $true; [System.Windows.Forms.Application]::DoEvents(); $btnMainTest.PerformClick() }
    $btnCheck.PerformClick()
    $btnRun.PerformClick()
    if (Get-BoolOr $Script:Config.Ftp.Enabled $false) { Show-Page $tabFtp; [System.Windows.Forms.Application]::DoEvents(); $btnFtpTest.PerformClick() }
    # Уведомления
    if ((Get-BoolOr $Script:Config.Notify.Telegram.Enabled $false) -or (Get-BoolOr $Script:Config.Notify.Email.Enabled $false)) {
        Show-Page $tabNotify; [System.Windows.Forms.Application]::DoEvents(); $btnNtTest.PerformClick()
    }
    # Восстановление: список копий, содержимое, проверка и восстановление первой копии
    Show-Page $tabRestore
    Update-BackupList
    $Script:SelfTestLog.Add("[RESTORE] backups=$($lvBk.Items.Count)")
    if ($lvBk.Items.Count -gt 0) {
        $lvBk.Items[0].Selected = $true
        [System.Windows.Forms.Application]::DoEvents()
        Save-Shot $main 'main_6_restore_selected'
        if ($Script:RsInfo) { $btnRsVerify.PerformClick(); $btnRsRun.PerformClick() }
    }
    # Поиск в сети
    Show-ScanDialog
    Show-Page $tabLog
    Update-History
    Save-Shot $main 'main_7_after_runs'
    if ($lvHist.Items.Count -gt 0) { $lvHist.Items[0].Selected = $true; & $openHist }
    # Расписание
    Show-Page $tabSched
    $chkAuto.Checked = $true
    $rbDays.Checked = $true
    $btnApplySched.PerformClick()
    Save-Shot $main 'main_4_scheduled'
    $Script:SelfTestLog.Add("[SCHED] state='$($lblSched.Text -replace "`n", ' | ')'")
    $chkAuto.Checked = $false
    $btnApplySched.PerformClick()
    $Script:SelfTestLog.Add("[SCHED] after-off='$($lblSched.Text -replace "`n", ' | ')'")
    # Задача контроля давности копий
    $Script:SelfTestWatch = $true
    Sync-WatchdogTask
    $w = $null; try { $w = Get-ScheduledTask -TaskName $Script:WatchTaskName -ErrorAction Stop } catch { }
    $Script:SelfTestLog.Add("[WATCH] registered=$($null -ne $w) args='$(if ($w) { $w.Actions[0].Arguments })'")
    $keep = $chkStale.Checked
    $chkStale.Checked = $false; Read-NotifyTab; Sync-WatchdogTask
    $w = $null; try { $w = Get-ScheduledTask -TaskName $Script:WatchTaskName -ErrorAction Stop } catch { }
    $Script:SelfTestLog.Add("[WATCH] after-off registered=$($null -ne $w)")
    $chkStale.Checked = $keep; Read-NotifyTab
    $chkVerifyWeekly.Checked = $true; $chkWeekly.Checked = $true; $chkTray.Checked = $true; Read-AllTabs; Sync-WatchdogTask
    $v = $null; try { $v = Get-ScheduledTask -TaskName $Script:VerifyTaskName -ErrorAction Stop } catch { }
    $w2 = $null; try { $w2 = Get-ScheduledTask -TaskName $Script:SummaryTaskName -ErrorAction Stop } catch { }
    $Script:SelfTestLog.Add("[EXTRA] verify=$($null -ne $v) args='$(if ($v) { $v.Actions[0].Arguments })' summary=$($null -ne $w2) tray=$(Test-Path -LiteralPath (Get-TrayLinkPath))")
    $chkVerifyWeekly.Checked = $false; $chkWeekly.Checked = $false; $chkTray.Checked = $false; Read-AllTabs; Sync-WatchdogTask
    $v = $null; try { $v = Get-ScheduledTask -TaskName $Script:VerifyTaskName -ErrorAction Stop } catch { }
    $Script:SelfTestLog.Add("[EXTRA] after-off verify=$($null -ne $v) tray=$(Test-Path -LiteralPath (Get-TrayLinkPath))")
    $Script:SelfTestWatch = $false
    Update-Header
    Show-Page $tabOverview
    Save-Shot $main 'main_1_final'
    [System.IO.File]::WriteAllLines((Join-Path $Script:SelfTest 'selftest.txt'), [string[]]$Script:SelfTestLog, $Script:Utf8Bom)
    $main.Close()
    exit 0
}

[System.Windows.Forms.Application]::Run($main)
