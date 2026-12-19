#Requires -Version 5.1
<#
.SYNOPSIS
    Универсальное резервное копирование баз данных с удалённых компьютеров с выгрузкой на FTP.

.DESCRIPTION
    Поддерживаемые типы заданий:
      MySQL      - MySQL / MariaDB (mysqldump)
      PostgreSQL - PostgreSQL (pg_dump, формат custom)
      MSSQL      - Microsoft SQL Server (BACKUP DATABASE + RESTORE VERIFYONLY)
      File       - файловые базы по сети: 1С (1Cv8.1CD), SQLite, Access, DBF и т.д.

    Что делает скрипт:
      1. Проверяет конфиг, окружение, свободное место, права на запись, наличие утилит.
      2. Для каждого компьютера: DNS, ping, TCP-порт, вход в СУБД, наличие баз, версии.
      3. Делает копии в папку на рабочем столе: <Рабочий стол>\<BackupRootName>\<Имя задания>\
      4. Проверяет каждую копию (код выхода, размер, целостность дампа, контрольные суммы).
      5. Сжимает (7-Zip или встроенный ZIP), проверяет архив, считает SHA-256.
      6. Выгружает на FTP/FTPS с повторами и сверкой размера.
      7. Удаляет старые копии (локально и на FTP), но только после успешного бэкапа.
      8. Пишет подробный лог + отдельный лог ошибок и выгружает их на FTP.

.PARAMETER ConfigPath
    Путь к файлу конфигурации JSON. По умолчанию backup-config.json рядом со скриптом.

.PARAMETER TestOnly
    Только проверки (конфиг, подключения, логины, FTP) без создания копий.

.PARAMETER EncryptPassword
    Зашифровать пароль (DPAPI) для вставки в конфиг вместо открытого текста.

.PARAMETER JobName
    Выполнить только указанные задания (по полю Name).

.PARAMETER SkipFtp
    Не подключаться к FTP (копии только локально).

.PARAMETER RunStamp
    Метка запуска yyyy-MM-dd_HH-mm-ss (используется графическим интерфейсом, чтобы найти лог).

.PARAMETER ListTools
    Вывести найденные пути к утилитам в формате JSON (для графического интерфейса).

.PARAMETER TestNotify
    Отправить проверочное уведомление в Telegram и/или на почту.

.PARAMETER CheckStale
    Проверить, давно ли были успешные копии, и прислать уведомление, если копий нет дольше Notify.StaleHours.

.PARAMETER Restore
    Восстановить базу из архива -RestoreArchive (см. README, раздел «Восстановление»).
    Дополнительно: -RestoreJob, -RestoreItems, -RestoreTarget, -RestoreSuffix, -RestoreOverwrite, -RestoreVerify.

.PARAMETER RestoreVerify
    Проверочное восстановление: база восстанавливается во временную, проверяется и удаляется.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Backup-Databases.ps1
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Backup-Databases.ps1 -TestOnly
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Backup-Databases.ps1 -EncryptPassword

.NOTES
    Коды выхода: 0 - успешно, 1 - есть предупреждения, 2 - есть ошибки, 3 - критическая ошибка.
#>
[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'backup-config.json'),
    [switch]$TestOnly,
    [switch]$EncryptPassword,
    [string[]]$JobName = @(),
    [switch]$SkipFtp,
    [string]$RunStamp = '',
    # Разовая папка копий для ручного запуска из интерфейса. Не меняет конфиг
    # и не влияет на запуски Планировщика: действует только в этом процессе.
    [string]$BackupRootOverride = '',
    [switch]$ListTools,
    [switch]$FtpOnly,
    [switch]$TestNotify,
    [switch]$CheckStale,
    [switch]$Restore,
    [switch]$RestoreList,
    [string]$RestoreArchive = '',
    [string]$RestoreJob = '',
    [string[]]$RestoreItems = @(),
    [string]$RestoreTarget = '',
    [string]$RestoreSuffix = '',
    [switch]$RestoreOverwrite,
    [switch]$RestoreVerify,
    [switch]$VerifyLatest,
    [switch]$WeeklyReport
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

# 1.3.2.1 — сборка с правками после инженерного аудита (AUDIT-REPORT, раздел 14):
# разбор -JobName с запятыми, учёт скроллбара в ширине последней колонки,
# пересчёт колонок после заполнения списка, две оптимизации. Отличается от
# исходной 1.3.2 по номеру в логах, описи копии (_manifest.json) и UserAgent.
$Script:Version = '1.3.2.1'

# Карта файла (основные блоки, сверху вниз):
#   журнал и секреты -> чтение конфига -> запуск утилит -> загрузка конфига
#   -> хранилище и временная папка -> FTP -> создание копий по типам СУБД
#   -> архивы и ротация -> цикл задания -> вторая копия -> уведомления
#   -> восстановление -> шифрование .enc -> облако/SFTP -> дифференциалы
#   -> история и сводки -> 1С (rac, сеансы) -> итоги и коды выхода.
# Границы блоков помечены разделителями «# ---- ... ----».

# ---------------------------------------------------------------------------
# Режим шифрования пароля
# ---------------------------------------------------------------------------
if ($EncryptPassword) {
    $sec = Read-Host 'Введите пароль для шифрования' -AsSecureString
    $enc = ConvertFrom-SecureString -SecureString $sec
    Write-Host ''
    Write-Host "dpapi:$enc" -ForegroundColor Green
    Write-Host ''
    Write-Host 'Вставьте эту строку целиком в поле Password / SharePassword / ArchivePassword конфига.'
    Write-Host "Расшифровать её сможет только пользователь $env:USERDOMAIN\$env:USERNAME на компьютере $env:COMPUTERNAME."
    Write-Host 'Поэтому задачу в Планировщике нужно запускать от этого же пользователя.'
    exit 0
}

# ---------------------------------------------------------------------------
# Глобальное состояние
# ---------------------------------------------------------------------------
$Script:RunStamp     = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
if ($RunStamp -match '^\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$') { $Script:RunStamp = $RunStamp }
$Script:StartTime    = Get-Date
$Script:Utf8Bom      = New-Object System.Text.UTF8Encoding($true)
$Script:Utf8NoBom    = New-Object System.Text.UTF8Encoding($false)
$Script:LogFile      = $null
$Script:ErrLogFile   = $null
$Script:LogWriter    = $null
$Script:LogBuffer    = New-Object System.Collections.Generic.List[string]
$Script:ErrorCount   = 0
$Script:WarnCount    = 0
$Script:Fatal        = $false
$Script:Cfg          = $null
$Script:BackupRoot   = $null
$Script:LogDir       = $null
$Script:BackupRootOverride = $BackupRootOverride
$Script:Ftp          = $null
$Script:FtpPassword  = $null
$Script:FtpReady     = $false
$Script:SevenZip     = $null
$Script:ToolCache    = @{}
$Script:MySqlVerCache = @{}
$Script:Results      = New-Object System.Collections.Generic.List[object]
$Script:ExitCode     = 0
$Script:DefaultRoot  = 'Бэкапы баз данных'
$Script:StampRegex   = '(\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2})'
$Script:WorkRoot     = $null
$Script:ForceEnabled = $false
$Script:IsWindowsOs  = [Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT
$Script:Gfs          = $null
$Script:CopyTo       = $null
$Script:CopyReady    = $false
$Script:CopyDrive    = $null
$Script:CopyFailed   = $false
$Script:Mode         = 'backup'
$Script:ReportNotes  = New-Object System.Collections.Generic.List[string]
$Script:PrevState    = $null
$Script:Archiver     = 'zip'
$Script:Rar          = $null
$Script:OneCLock     = $null
$Script:RacExe       = $null
$Script:Secrets      = New-Object System.Collections.Generic.List[string]
$Script:SecretsSorted = $null
$Script:UsedNames    = @{}
$Script:PartialPrefix = '.partial-'

# Секреты (пароли, токены), которые программа расшифровала в этом запуске. Любая строка лога и
# сообщения об ошибке проходит через Hide-Secrets, поэтому пароль не попадает в журнал, даже если
# его вернула внешняя утилита или он оказался в тексте исключения.
# ---------------------------------------------------------------------------
# Журнал, маскировка секретов и атомарная запись файлов
# ---------------------------------------------------------------------------

function Register-Secret([string]$Value) {
    if ([string]::IsNullOrEmpty($Value) -or $Value.Length -lt 4) { return }
    foreach ($v in @($Value, [Uri]::EscapeDataString($Value))) {
        if (-not $Script:Secrets.Contains($v)) { $Script:Secrets.Add($v) }
    }
}

function Hide-Secrets([string]$Text) {
    if ([string]::IsNullOrEmpty($Text) -or $Script:Secrets.Count -eq 0) { return $Text }
    # Порядок «сначала длинные» нужен каждый вызов (запись в лог идёт часто),
    # но список меняется только при регистрации секрета - кэшируем по счётчику.
    if ($null -eq $Script:SecretsSorted -or $Script:SecretsSorted.Count -ne $Script:Secrets.Count) {
        $Script:SecretsSorted = @($Script:Secrets | Sort-Object Length -Descending)
    }
    foreach ($s in $Script:SecretsSorted) {
        if ($Text.Contains($s)) { $Text = $Text.Replace($s, '*****') }
    }
    return $Text
}

# Запись файла «всё или ничего»: сначала временный файл, затем подмена. Обрыв питания не оставит полуфайл.
function Write-FileAtomic([string]$Path, [string]$Text, $Encoding = $null) {
    if ($null -eq $Encoding) { $Encoding = $Script:Utf8NoBom }
    $tmp = "$Path.tmp"
    [System.IO.File]::WriteAllText($tmp, $Text, $Encoding)
    if (Test-Path -LiteralPath $Path) {
        try { [System.IO.File]::Replace($tmp, $Path, $null) }
        catch { Move-Item -LiteralPath $tmp -Destination $Path -Force }
    } else { Move-Item -LiteralPath $tmp -Destination $Path -Force }
}

# Уникальное имя файла внутри запуска. Два разных имени баз («my db» и «my_db», «а» и «a») после
# перевода в безопасное имя могли совпасть, и второй дамп затирал первый при «успешном» итоге.
function Get-UniqueFileName([string]$Dir, [string]$Base, [string]$Ext) {
    $n = 1
    $name = "$Base$Ext"
    while ($Script:UsedNames.ContainsKey((Join-Path $Dir $name).ToLowerInvariant()) -or (Test-Path -LiteralPath (Join-Path $Dir $name))) {
        $n++
        $name = "${Base}_$n$Ext"
    }
    $Script:UsedNames[(Join-Path $Dir $name).ToLowerInvariant()] = $true
    return $name
}

# Относительный путь из описи копии не должен выходить за пределы папки копии.
function Test-SafeRelPath([string]$Rel) {
    if ([string]::IsNullOrWhiteSpace($Rel)) { return $false }
    if ([System.IO.Path]::IsPathRooted($Rel) -or $Rel.StartsWith('\\') -or $Rel.StartsWith('/')) { return $false }
    if ($Rel -match '[:*?"<>|]') { return $false }
    foreach ($seg in ($Rel -split '[\\/]')) { if ($seg -eq '..') { return $false } }
    return $true
}

# ---------------------------------------------------------------------------
# Логирование
# ---------------------------------------------------------------------------
function Write-Log {
    param(
        [Parameter(Position = 0)][AllowEmptyString()][string]$Message = '',
        [Parameter(Position = 1)][ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'DEBUG')][string]$Level = 'INFO'
    )
    $Message = Hide-Secrets $Message
    $line = '{0} [{1,-5}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'), $Level, $Message
    if ($Level -eq 'WARN') { $Script:WarnCount++ }

    if ($Script:LogFile) {
        try {
            # Писатель держится открытым весь запуск: прежний AppendAllText
            # открывал и закрывал файл на КАЖДУЮ строку, а лог пишется часто
            # (DEBUG на каждом файле) — на слабых машинах это лишняя работа.
            # FileShare.Read даёт окну журнала читать лог во время записи.
            if ($null -eq $Script:LogWriter) {
                $Script:LogWriter = New-Object System.IO.StreamWriter($Script:LogFile, $true, $Script:Utf8Bom)
                $Script:LogWriter.AutoFlush = $true
            }
            $Script:LogWriter.WriteLine($line)
            if ($Level -eq 'WARN' -or $Level -eq 'ERROR') {
                [System.IO.File]::AppendAllText($Script:ErrLogFile, $line + "`r`n", $Script:Utf8Bom)
            }
        } catch {
            Write-Host "!!! Не удалось записать в лог: $($_.Exception.Message)" -ForegroundColor Red
        }
    } else {
        $Script:LogBuffer.Add($line)
    }

    $color = switch ($Level) {
        'ERROR' { 'Red' }
        'WARN'  { 'Yellow' }
        'OK'    { 'Green' }
        'DEBUG' { 'DarkGray' }
        default { 'Gray' }
    }
    Write-Host $line -ForegroundColor $color
}

# Подсказки по типичным ошибкам
$Script:ErrorHints = @(
    @{ P = 'Access denied for user';                  H = 'MySQL: неверный логин/пароль или пользователю не разрешён вход с этого компьютера (проверьте GRANT ... TO user@''%'' или @''IP'').' },
    @{ P = 'Unknown database';                        H = 'MySQL: указанной базы нет на сервере - проверьте имя в Databases.' },
    @{ P = "Can't connect to MySQL server|Can't connect to server"; H = 'MySQL: сервер недоступен - проверьте bind-address в my.cnf/my.ini и брандмауэр (порт 3306).' },
    @{ P = 'Lost connection to MySQL server';         H = 'MySQL: соединение оборвалось - проверьте сеть, max_allowed_packet и net_read_timeout на сервере.' },
    @{ P = "doesn't have the EVENT|EVENT command denied"; H = 'MySQL: у пользователя нет права EVENT. Выдайте его или уберите --events через ExtraArgs/DisableEvents.' },
    @{ P = 'column.statistics|COLUMN_STATISTICS';     H = 'MySQL: несовместимость mysqldump 8.x с сервером. Скрипт сам добавляет --column-statistics=0, проверьте версию утилиты.' },
    @{ P = 'password authentication failed';          H = 'PostgreSQL: неверный пароль или метод аутентификации в pg_hba.conf.' },
    @{ P = 'no pg_hba.conf entry';                    H = 'PostgreSQL: в pg_hba.conf нет разрешения для этого компьютера. Добавьте строку host all <user> <IP>/32 scram-sha-256 и перезагрузите конфиг.' },
    @{ P = 'Connection refused|could not connect to server|connection to server at'; H = 'PostgreSQL: сервер не принимает подключения - проверьте listen_addresses в postgresql.conf и брандмауэр (порт 5432).' },
    @{ P = 'server version mismatch|aborting because of server version mismatch'; H = 'PostgreSQL: версия pg_dump ниже версии сервера. Установите клиент той же или более новой версии.' },
    @{ P = 'permission denied for';                   H = 'Недостаточно прав пользователя СУБД на объекты базы.' },
    @{ P = 'Login failed for user';                   H = 'MSSQL: неверный логин/пароль, отключена SQL-аутентификация (Mixed Mode) или у учётной записи нет доступа.' },
    @{ P = 'Operating system error 5|Access is denied|Отказано в доступе'; H = 'Нет прав на папку. Для MSSQL: учётной записи службы SQL Server нужны права на запись в ServerBackupPath, а пользователю скрипта - на чтение ShareBackupPath.' },
    @{ P = 'Operating system error 3';                H = 'MSSQL: путь ServerBackupPath не существует на сервере.' },
    @{ P = 'Named Pipes Provider|network-related or instance-specific|Login timeout expired'; H = 'MSSQL: сервер недоступен. Проверьте имя экземпляра, включён ли TCP/IP в SQL Server Configuration Manager, службу SQL Browser и брандмауэр (1433/1434).' },
    @{ P = 'certificate chain|SSL Provider|certificate verify'; H = 'MSSQL/FTP: сертификат не прошёл проверку. Сначала установите доверенный сертификат и проверьте имя сервера. TrustServerCertificate отключает проверку сертификата SQL Server и допускается только при осознанном принятии риска; IgnoreCertErrors для FTPS также ослабляет проверку.' },
    @{ P = "Unknown Option|unknown option: -C|'-C'";   H = 'sqlcmd: старая версия не знает параметр -C. Установите TrustServerCertificate = false или обновите sqlcmd.' },
    @{ P = 'COMPRESSION is not supported';            H = 'MSSQL: сжатие бэкапа не поддерживается этой редакцией (Express). Установите SqlCompression = false.' },
    @{ P = 'being used by another process|используется другим процессом'; H = 'Файл заблокирован. Для файловой базы 1С - завершите сеансы пользователей или делайте копию в нерабочее время.' },
    @{ P = 'multiple connections to a server|1219';   H = 'Windows: уже есть подключение к этому компьютеру под другим пользователем. Отключите его (net use * /delete) или используйте те же учётные данные.' },
    @{ P = 'network path was not found|сетевой путь не найден|BadNetPath'; H = 'Сетевая папка недоступна: проверьте имя компьютера, общий доступ к папке, службу "Сервер" и брандмауэр (порт 445).' },
    @{ P = '\(530\)|530 ';                            H = 'FTP: неверный логин или пароль.' },
    @{ P = '\(550\)|550 ';                            H = 'FTP: нет доступа к файлу/папке или она не существует - проверьте RemoteDir и права пользователя FTP.' },
    @{ P = '\(553\)|553 ';                            H = 'FTP: недопустимое имя файла - включите Transliterate.' },
    @{ P = '\(425\)|\(426\)|425 |426 ';                H = 'FTP: не удаётся открыть канал данных - попробуйте переключить Passive (true/false) и проверьте брандмауэр.' },
    @{ P = 'timed out|время ожидания|Timeout';        H = 'Превышено время ожидания - проверьте сеть или увеличьте таймауты в конфиге.' },
    @{ P = 'There is not enough space|Недостаточно места'; H = 'Закончилось место на диске.' },
    @{ P = 'монопольн|exclusive mode';               H = '1С: для выгрузки в .dt нужен монопольный доступ. Завершите сеансы пользователей (или укажите код блокировки UnlockCode) и повторите.' },
    @{ P = 'Идентификация пользователя не выполнена|Неправильное имя пользователя|Неверный пароль|Invalid user name|Incorrect password'; H = '1С: неверное имя пользователя или пароль информационной базы (поля User/Password задания).' },
    @{ P = 'Не обнаружена лицензия|Не найден ключ защиты|license not found'; H = '1С: на этом компьютере не найдена лицензия для запуска конфигуратора.' },
    @{ P = 'Информационная база не обнаружена|Infobase not found'; H = '1С: база не найдена - проверьте путь к папке базы или имя сервера и базы на сервере 1С.' },
    @{ P = 'Unauthorized|chat not found|bot was blocked'; H = 'Telegram: проверьте токен бота и номер чата, и что вы написали боту хотя бы одно сообщение.' },
    @{ P = 'Authentication|5\.7\.\d|535 ';            H = 'Почта: сервер не принял логин или пароль. Для Яндекса, Mail.ru и Gmail нужен специальный пароль приложения.' }
)

function Write-Hint([string]$Text) {
    if (-not $Text) { return }
    foreach ($h in $Script:ErrorHints) {
        if ($Text -match $h.P) { Write-Log "  Возможная причина : $($h.H)" ERROR; return }
    }
}

function Write-ErrorDetails {
    param(
        [Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$Err,
        [string]$Context = 'Ошибка'
    )
    $Script:ErrorCount++
    $ex = $Err.Exception
    Write-Log "$Context" ERROR
    # Сообщение может содержать несколько строк (список ошибок конфигурации):
    # пишем каждую строкой лога, иначе окно и Блокнот видят только первую.
    $msgLines = @(([string]$ex.Message) -split "`r?`n")
    Write-Log "  Сообщение         : $($msgLines[0])" ERROR
    for ($mi = 1; $mi -lt $msgLines.Count; $mi++) { Write-Log "  $($msgLines[$mi])" ERROR }
    Write-Log "  Тип исключения    : $($ex.GetType().FullName)" ERROR
    $inner = $ex.InnerException
    $depth = 0
    while ($null -ne $inner -and $depth -lt 5) {
        Write-Log "  Внутренняя ошибка : [$($inner.GetType().Name)] $($inner.Message)" ERROR
        $inner = $inner.InnerException
        $depth++
    }
    $ftpText = Get-FtpErrorText $ex
    if ($ftpText -ne $ex.Message) { Write-Log "  Ответ FTP         : $ftpText" ERROR }
    if ($null -ne $Err.InvocationInfo -and $Err.InvocationInfo.ScriptLineNumber -gt 0) {
        $codeLine = ''
        if ($null -ne $Err.InvocationInfo.Line) { $codeLine = $Err.InvocationInfo.Line.Trim() }
        Write-Log "  Строка скрипта    : $($Err.InvocationInfo.ScriptLineNumber): $codeLine" ERROR
    }
    if ($Err.ScriptStackTrace) {
        foreach ($l in ($Err.ScriptStackTrace -split "`r?`n")) { if ($l.Trim()) { Write-Log "  Стек вызовов      : $l" DEBUG } }
    }
    Write-Hint ("$($ex.Message) $ftpText")
}

# ---------------------------------------------------------------------------
# Вспомогательные функции
# ---------------------------------------------------------------------------

function Get-Opt {
    param($Obj, [string]$Name, $Default = $null)
    if ($null -ne $Obj -and $null -ne $Obj.PSObject.Properties[$Name]) {
        $v = $Obj.$Name
        if ($null -eq $v) { return $Default }
        if ($v -is [string] -and $v.Trim() -eq '') { return $Default }
        if ($v -is [array] -and $v.Count -eq 0) { return $Default }
        return $v
    }
    return $Default
}

function Get-Bool {
    param($Obj, [string]$Name, [bool]$Default)
    $v = Get-Opt $Obj $Name $null
    if ($null -eq $v) { return $Default }
    if ($v -is [bool]) { return $v }
    $s = "$v".Trim().ToLowerInvariant()
    if (@('true', '1', 'yes', 'да', 'on') -contains $s) { return $true }
    if (@('false', '0', 'no', 'нет', 'off') -contains $s) { return $false }
    throw "Параметр '$Name' должен быть true или false, сейчас: '$v'"
}

function Resolve-Secret {
    param([string]$Value, [string]$What)
    if ([string]::IsNullOrEmpty($Value)) { return '' }
    if ($Value -like 'env:*') {
        $n = $Value.Substring(4)
        $v = [Environment]::GetEnvironmentVariable($n)
        if ($null -eq $v) { throw "Пароль '$What': переменная окружения '$n' не задана" }
        Register-Secret $v
        return $v
    }
    if ($Value -like 'dpapi:*') {
        try {
            $sec = ConvertTo-SecureString -String $Value.Substring(6)
            $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
            try { $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
            finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
            Register-Secret $plain
            return $plain
        } catch {
            throw "Пароль '$What': не удалось расшифровать DPAPI-строку. Она была создана другим пользователем или на другом компьютере. Пересоздайте её командой -EncryptPassword от имени пользователя, под которым работает задача. ($($_.Exception.Message))"
        }
    }
    Register-Secret $Value
    return $Value
}

function Get-SafeName([string]$Name) {
    $invalid = [System.IO.Path]::GetInvalidFileNameChars() + [char[]]'\/:*?"<>|'
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Name.ToCharArray()) {
        if ($invalid -contains $ch) { [void]$sb.Append('_') } else { [void]$sb.Append($ch) }
    }
    $s = $sb.ToString().Trim().TrimEnd('.')
    if (-not $s) { $s = 'unnamed' }
    return $s
}

$Script:TranslitMap = @{
    'а' = 'a'; 'б' = 'b'; 'в' = 'v'; 'г' = 'g'; 'д' = 'd'; 'е' = 'e'; 'ё' = 'e'; 'ж' = 'zh'; 'з' = 'z'; 'и' = 'i'
    'й' = 'y'; 'к' = 'k'; 'л' = 'l'; 'м' = 'm'; 'н' = 'n'; 'о' = 'o'; 'п' = 'p'; 'р' = 'r'; 'с' = 's'; 'т' = 't'
    'у' = 'u'; 'ф' = 'f'; 'х' = 'kh'; 'ц' = 'ts'; 'ч' = 'ch'; 'ш' = 'sh'; 'щ' = 'shch'; 'ъ' = ''; 'ы' = 'y'; 'ь' = ''
    'э' = 'e'; 'ю' = 'yu'; 'я' = 'ya'; 'і' = 'i'; 'ї' = 'yi'; 'є' = 'ye'
}

function ConvertTo-Latin([string]$Text) {
    $sb = New-Object System.Text.StringBuilder
    $chars = $Text.ToCharArray()
    for ($i = 0; $i -lt $chars.Length; $i++) {
        $ch = $chars[$i]
        $lower = ([string]$ch).ToLowerInvariant()
        if ($Script:TranslitMap.ContainsKey($lower)) {
            $t = $Script:TranslitMap[$lower]
            if ([char]::IsUpper($ch) -and $t) {
                $nextUpper = ($i + 1 -lt $chars.Length -and [char]::IsUpper($chars[$i + 1])) -or ($i -gt 0 -and [char]::IsUpper($chars[$i - 1]))
                if ($nextUpper) { $t = $t.ToUpperInvariant() }
                else { $t = $t.Substring(0, 1).ToUpperInvariant() + $t.Substring(1) }
            }
            [void]$sb.Append($t)
        } elseif (([string]$ch) -match '^[A-Za-z0-9._-]$') {
            [void]$sb.Append($ch)
        } else {
            [void]$sb.Append('_')
        }
    }
    return $sb.ToString()
}

function Get-AsciiName([string]$Name) {
    $n = ConvertTo-Latin (Get-SafeName $Name)
    if (-not $n.Trim('_')) { $n = 'db_' + [Math]::Abs($Name.GetHashCode()) }
    return $n
}

function Format-Size([double]$Bytes) {
    if ($Bytes -ge 1GB) { return '{0:N2} ГБ' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N2} МБ' -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return '{0:N1} КБ' -f ($Bytes / 1KB) }
    return "$Bytes Б"
}

function Get-StampDate([string]$Name) {
    if ($Name -match $Script:StampRegex) {
        try { return [datetime]::ParseExact($Matches[1], 'yyyy-MM-dd_HH-mm-ss', [Globalization.CultureInfo]::InvariantCulture) } catch { return $null }
    }
    return $null
}

function Get-FileTail([string]$Path, [int]$Bytes = 4096) {
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $len = [int][Math]::Min([int64]$Bytes, $fs.Length)
        [void]$fs.Seek(-$len, [System.IO.SeekOrigin]::End)
        $buf = New-Object byte[] $len
        [void]$fs.Read($buf, 0, $len)
        return [System.Text.Encoding]::UTF8.GetString($buf)
    } finally { $fs.Dispose() }
}

function Test-LocalHost([string]$HostName) {
    return (@('localhost', '127.0.0.1', '::1', '.', "$env:COMPUTERNAME") -contains $HostName)
}

# ---------------------------------------------------------------------------
# Запуск внешних программ
# ---------------------------------------------------------------------------
function ConvertTo-ArgString([string]$a) {
    if ($a -eq '') { return '""' }
    if ($a -notmatch '[\s"]') { return $a }
    $escaped = [regex]::Replace($a, '(\\*)"', { param($m) ($m.Groups[1].Value * 2) + '\"' })
    $escaped = [regex]::Replace($escaped, '(\\+)$', { param($m) $m.Groups[1].Value * 2 })
    return '"' + $escaped + '"'
}

# ---------------------------------------------------------------------------
# Запуск и поиск внешних утилит (mysqldump, pg_dump, sqlcmd, 7z, rac...)
# ---------------------------------------------------------------------------

function Invoke-External {
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [string[]]$Arguments = @(),
        [hashtable]$Environment = @{},
        [int]$TimeoutSec = 0,
        [string]$RawArgs = $null
    )
    $argLine = (@($Arguments) | ForEach-Object { ConvertTo-ArgString $_ }) -join ' '
    if ($RawArgs) { $argLine = $RawArgs }
    # Маскируем пароль в каждом аргументе отдельно: регулярное выражение по склеенной строке
    # пропускало пароли с пробелами и кавычками.
    $maskedArgs = New-Object System.Collections.Generic.List[string]
    $maskNext = $false
    foreach ($ar in @($Arguments)) {
        $s = [string]$ar
        if ($maskNext) { $maskedArgs.Add('*****'); $maskNext = $false; continue }
        if ($s -ceq '/P' -or $s -ceq '/UC') { $maskedArgs.Add($s); $maskNext = $true; continue }
        if ($s -cmatch '^-(h?)p(.+)$') { $maskedArgs.Add('-' + $Matches[1] + 'p*****'); continue }
        if ($s -match '^(--(?:cluster|infobase)-pwd=)') { $maskedArgs.Add($Matches[1] + '*****'); continue }
        $maskedArgs.Add($s)
    }
    $safeLine = (@($maskedArgs) | ForEach-Object { ConvertTo-ArgString $_ }) -join ' '
    if ($RawArgs) { $safeLine = $RawArgs }
    Write-Log "  > $([System.IO.Path]::GetFileName($FilePath)) $safeLine" DEBUG

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $FilePath
    $psi.Arguments = $argLine
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    foreach ($k in $Environment.Keys) { $psi.EnvironmentVariables[$k] = [string]$Environment[$k] }

    $p = New-Object System.Diagnostics.Process
    $p.StartInfo = $psi
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try { [void]$p.Start() }
    catch { throw "Не удалось запустить '$FilePath': $($_.Exception.Message)" }
    $outTask = $p.StandardOutput.ReadToEndAsync()
    $errTask = $p.StandardError.ReadToEndAsync()
    $waitMs = -1
    if ($TimeoutSec -gt 0) { $waitMs = [int][Math]::Min([int64]$TimeoutSec * 1000, [int64][int]::MaxValue) }
    if (-not $p.WaitForExit($waitMs)) {
        # Убиваем всё дерево процессов (архиватор мог запустить дочерние) и ждём освобождения файлов
        try { & taskkill.exe /PID $p.Id /T /F 2>&1 | Out-Null } catch { }
        try { $p.Kill() } catch { }
        [void]$p.WaitForExit(10000)
        throw "Процесс '$([System.IO.Path]::GetFileName($FilePath))' не завершился за $TimeoutSec с и был остановлен принудительно"
    }
    $p.WaitForExit()
    $sw.Stop()
    $res = [pscustomobject]@{
        ExitCode = $p.ExitCode
        StdOut   = [string]$outTask.Result
        StdErr   = [string]$errTask.Result
        Seconds  = [Math]::Round($sw.Elapsed.TotalSeconds, 1)
    }
    $p.Dispose()
    return $res
}

function Assert-ExternalOk {
    param($Result, [string]$What, [int[]]$OkCodes = @(0))
    $isOk = $OkCodes -contains $Result.ExitCode
    $text = ($Result.StdErr + "`n" + $(if (-not $isOk) { $Result.StdOut } else { '' })).Trim()
    if ($text) {
        $lvl = 'WARN'
        if (-not $isOk) { $lvl = 'ERROR' }
        foreach ($l in ($text -split "`r?`n")) { if ($l.Trim()) { Write-Log "  [$What] $($l.TrimEnd())" $lvl } }
    }
    if (-not $isOk) {
        Write-Hint $text
        throw "$What завершился с кодом $($Result.ExitCode)"
    }
}

# ---------------------------------------------------------------------------
# Поиск утилит
# ---------------------------------------------------------------------------
function Find-Tool([string]$Name) {
    $configured = $null
    $tools = Get-Opt $Script:Cfg 'Tools' $null
    if ($tools) { $configured = Get-Opt $tools $Name $null }
    if ($configured) {
        if (Test-Path -LiteralPath $configured -PathType Leaf) { return (Resolve-Path -LiteralPath $configured).Path }
        Write-Log "Путь к '$Name' из конфига не существует: $configured. Ищу автоматически." WARN
    }
    # Автопоиск дорогой: Get-Command и до нескольких десятков масок
    # Get-ChildItem по Program Files. За время одного запуска результат не
    # меняется - кэшируем (включая «не найдено»): повторные вызовы на слабой
    # машине экономят секунды. Путь из конфига проверяется до кэша, поэтому
    # предупреждение «путь не существует» по-прежнему пишется при каждом вызове.
    $cacheKey = "auto:$Name"
    if ($Script:ToolCache.ContainsKey($cacheKey)) { return $Script:ToolCache[$cacheKey] }
    $found = $null
    if ($Name -eq '1cv8') {
        $found = Find-OneCPlatform
    } else {
        foreach ($candidate in @("$Name.exe", $Name)) {
            $cmd = Get-Command $candidate -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($cmd) { $found = $cmd.Path; break }
        }
        if (-not $found) {
            $pf = @($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramW6432) | Where-Object { $_ } | Select-Object -Unique
            $patterns = New-Object System.Collections.Generic.List[string]
            foreach ($p in $pf) {
                $patterns.Add("$p\MySQL\*\bin\$Name.exe")
                $patterns.Add("$p\MariaDB*\bin\$Name.exe")
                $patterns.Add("$p\PostgreSQL\*\bin\$Name.exe")
                $patterns.Add("$p\Microsoft SQL Server\Client SDK\ODBC\*\Tools\Binn\$Name.exe")
                $patterns.Add("$p\Microsoft SQL Server\*\Tools\Binn\$Name.exe")
                $patterns.Add("$p\SqlCmd\$Name.exe")
                $patterns.Add("$p\7-Zip\$Name.exe")
                $patterns.Add("$p\WinRAR\$Name.exe")
                $patterns.Add("$p\WinSCP\$Name.exe")
                $patterns.Add("$p\rclone\$Name.exe")
            }
            $patterns.Add("C:\xampp\mysql\bin\$Name.exe")
            $patterns.Add("C:\OpenServer\modules\database\*\bin\$Name.exe")
            foreach ($pat in $patterns) {
                $f = Get-ChildItem -Path $pat -ErrorAction SilentlyContinue | Sort-Object FullName -Descending | Select-Object -First 1
                if ($f) { $found = $f.FullName; break }
            }
        }
    }
    $Script:ToolCache[$cacheKey] = $found
    return $found
}

function Find-OneCPlatform {
    # Ищем самую новую установленную платформу 1С: Program Files\1cv8\<версия>\bin\1cv8.exe
    $best = $null; $bestVer = $null
    foreach ($p in (@($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramW6432) | Where-Object { $_ } | Select-Object -Unique)) {
        foreach ($d in @(Get-ChildItem -Path (Join-Path $p '1cv8') -Directory -ErrorAction SilentlyContinue)) {
            $exe = Join-Path $d.FullName 'bin\1cv8.exe'
            $v = $null
            if (-not (Test-Path -LiteralPath $exe -PathType Leaf) -or -not [version]::TryParse($d.Name, [ref]$v)) { continue }
            if ($null -eq $bestVer -or $v -gt $bestVer) { $bestVer = $v; $best = $exe }
        }
    }
    return $best
}

$Script:ToolAliases = @{
    'mysql'     = @('mariadb')
    'mysqldump' = @('mariadb-dump')
}

function Get-RequiredTool([string]$Name, [string]$Hint) {
    if ($Script:ToolCache.ContainsKey($Name)) { return $Script:ToolCache[$Name] }
    $path = Find-Tool $Name
    if (-not $path -and $Script:ToolAliases.ContainsKey($Name)) {
        foreach ($alias in $Script:ToolAliases[$Name]) { $path = Find-Tool $alias; if ($path) { break } }
    }
    if (-not $path) {
        throw "Не найдена утилита '$Name'. $Hint Укажите полный путь в разделе Tools конфига или добавьте папку в PATH."
    }
    $Script:ToolCache[$Name] = $path
    Write-Log "  Утилита $Name : $path" DEBUG
    return $path
}

# ---------------------------------------------------------------------------
# Проверки окружения и сети
# ---------------------------------------------------------------------------
function Test-RemoteHost {
    param([string]$HostName, [int]$Port, [string]$What = 'сервис')
    Write-Log "  Проверка доступности $HostName (порт $Port, $What)..."
    try {
        $ips = @([System.Net.Dns]::GetHostAddresses($HostName) | ForEach-Object { $_.IPAddressToString })
        Write-Log "  DNS: $HostName -> $($ips -join ', ')" OK
    } catch {
        throw "Не удалось определить IP-адрес компьютера '$HostName' (DNS/NetBIOS). Проверьте имя или укажите IP. $($_.Exception.Message)"
    }
    try {
        $ping = New-Object System.Net.NetworkInformation.Ping
        $reply = $ping.Send($HostName, 2000)
        if ($reply.Status -eq 'Success') { Write-Log "  Ping: ответ за $($reply.RoundtripTime) мс" OK }
        else { Write-Log "  Ping: нет ответа ($($reply.Status)). Возможно ICMP закрыт брандмауэром - продолжаю проверку порта." WARN }
        $ping.Dispose()
    } catch {
        Write-Log "  Ping: не выполнен ($($_.Exception.Message)) - продолжаю проверку порта." WARN
    }
    if ($Port -gt 0) {
        $client = New-Object System.Net.Sockets.TcpClient
        try {
            $ar = $client.BeginConnect($HostName, $Port, $null, $null)
            if (-not $ar.AsyncWaitHandle.WaitOne(7000)) {
                throw "Порт $Port на '$HostName' не отвечает (таймаут 7 с). Служба не запущена, слушает другой порт или закрыта брандмауэром."
            }
            try { $client.EndConnect($ar) }
            catch { throw "Порт $Port на '$HostName' закрыт: $($_.Exception.Message)" }
            Write-Log "  TCP-порт $Port открыт" OK
        } finally { $client.Close() }
    }
}

function Test-FreeSpace([string]$Path) {
    $minGb = [double](Get-Opt $Script:Cfg 'MinFreeSpaceGB' 5)
    $root = [System.IO.Path]::GetPathRoot($Path)
    if (-not $root -or $root.StartsWith('\\')) {
        Write-Log "  Свободное место на сетевом пути '$Path' не проверяется" WARN
        return
    }
    try {
        $drive = New-Object System.IO.DriveInfo($root)
        $free = $drive.AvailableFreeSpace
    } catch {
        Write-Log "  Не удалось проверить свободное место на '$root': $($_.Exception.Message)" WARN
        return
    }
    $freeGb = [Math]::Round($free / 1GB, 2)
    if ($freeGb -lt $minGb) {
        throw "Недостаточно места на диске ${root}: свободно $freeGb ГБ, минимум по конфигу $minGb ГБ (MinFreeSpaceGB)"
    }
    Write-Log "  Свободно на диске ${root}: $freeGb ГБ (минимум $minGb ГБ)" OK
}

function Test-WriteAccess([string]$Dir) {
    $probe = Join-Path $Dir ".write_test_$([guid]::NewGuid().ToString('N')).tmp"
    try {
        [System.IO.File]::WriteAllText($probe, 'test')
        Remove-Item -LiteralPath $probe -Force
    } catch {
        throw "Нет прав на запись в папку '$Dir': $($_.Exception.Message)"
    }
}

# ---------------------------------------------------------------------------
# Конфигурация
# ---------------------------------------------------------------------------
function Get-JobType([string]$Type) {
    switch -Regex ($Type.Trim()) {
        '^(mysql|mariadb)$'                       { return 'MySQL' }
        '^(postgresql|postgres|pgsql|pg)$'        { return 'PostgreSQL' }
        '^(mssql|sqlserver|sql server|ms sql)$'   { return 'MSSQL' }
        '^(onec|1c-dt|1с-dt|1cdt|1c_dt|dt|1c dt)$' { return 'OneC' }
        '^(file|files|1c|1с|sqlite|folder)$'      { return 'File' }
        default                                   { return $null }
    }
}

# Единое правило основной папки копий (так же в BackupManager.ps1 и BackupTray.ps1).
# BackupRootPath имеет приоритет; если его нет - старая схема: рабочий стол + BackupRootName.
function ConvertTo-BackupRoot([string]$RootPath) {
    $p = [Environment]::ExpandEnvironmentVariables(([string]$RootPath).Trim().Trim('"'))
    if (-not $p) { return '' }
    if (-not [System.IO.Path]::IsPathRooted($p) -and -not $p.StartsWith('\\')) { $base = $PSScriptRoot; if (-not $base) { $base = (Get-Location).Path }; $p = Join-Path $base $p }
    $p = $p.TrimEnd([char[]]@('\', '/'))
    if ($p -match '^[A-Za-z]:$') { $p += '\' }
    return $p
}

function Get-ConfiguredBackupRoot {
    if ($Script:BackupRootOverride) {
        $ov = ConvertTo-BackupRoot $Script:BackupRootOverride
        if ($ov) { return $ov }
    }
    $rp = ''
    if ($Script:Cfg) { $rp = [string](Get-Opt $Script:Cfg 'BackupRootPath' '') }
    $full = ConvertTo-BackupRoot $rp
    if ($full) { return $full }
    $rootName = $Script:DefaultRoot
    $override = $null
    if ($Script:Cfg) {
        $rootName = [string](Get-Opt $Script:Cfg 'BackupRootName' $Script:DefaultRoot)
        $override = [string](Get-Opt $Script:Cfg 'DesktopPath' '')
    }
    $desktop = Get-DesktopPath $override
    return (Join-Path $desktop (Get-SafeName $rootName))
}

# ---------------------------------------------------------------------------
# Загрузка и проверка конфигурации (backup-config.json)
# ---------------------------------------------------------------------------

function Import-BackupConfig([string]$Path) {
    Write-Log "Чтение конфигурации: $Path"
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Файл конфигурации не найден: '$Path'. Скопируйте backup-config.example.json в backup-config.json рядом со скриптом и заполните его."
    }
    $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
    if (-not $raw -or -not $raw.Trim()) { throw "Файл конфигурации '$Path' пуст" }
    try {
        $cfg = $raw | ConvertFrom-Json
    } catch {
        throw "Ошибка синтаксиса JSON в '$Path': $($_.Exception.Message). Частые причины: одиночная \ в пути (нужно писать \\), лишняя запятая в конце списка, пропущенная кавычка."
    }

    # Демонстрационный пример нельзя использовать как рабочую настройку:
    # в нём тестовые серверы (192.168.1.10, ftp.example.com) и условные пароли.
    $isExample = $false
    try { $isExample = [bool](Get-Opt $cfg 'ExampleConfig' $false) } catch { $isExample = $false }
    if ($isExample) {
        throw "Файл '$Path' - это демонстрационный пример (backup-config.example.json): в нём тестовые серверы и условные пароли. Создайте рабочую конфигурацию в программе (мастер первоначальной настройки или раздел «Папка и хранение») и укажите реальные серверы - работать по демонстрационным адресам нельзя."
    }

    $problems = New-Object System.Collections.Generic.List[string]
    $jobs = @(Get-Opt $cfg 'Jobs' @())
    if ($jobs.Count -eq 0) { $problems.Add('Не задано ни одного задания в разделе Jobs') }
    $names = @{}
    $safeNames = @{}
    $i = 0
    foreach ($j in $jobs) {
        $i++
        $n = [string](Get-Opt $j 'Name' '')
        $p = "Задание #$i"
        if ($n) { $p = "Задание #$i '$n'" }
        if (-not $n) { $problems.Add("${p}: не задано поле Name") }
        elseif ($names.ContainsKey($n)) { $problems.Add("${p}: имя повторяется - имена заданий должны быть уникальными") }
        else {
            $names[$n] = $true
            # Папка задания называется по безопасному имени: разные имена («a/b» и «a:b») не должны давать одну папку
            $sn = (Get-SafeName $n).ToLowerInvariant()
            if ($sn -eq 'логи' -or $sn -eq 'восстановлено') { $problems.Add("${p}: имя '$n' зарезервировано (так называются служебные папки), выберите другое") }
            elseif ($safeNames.ContainsKey($sn)) { $problems.Add("${p}: имя после замены недопустимых символов совпадает с заданием '$($safeNames[$sn])' - копии попали бы в одну папку. Переименуйте задание") }
            else { $safeNames[$sn] = $n }
        }

        $tRaw = [string](Get-Opt $j 'Type' '')
        $t = Get-JobType $tRaw
        if (-not $t) { $problems.Add("${p}: неизвестный Type '$tRaw'. Допустимо: MySQL, PostgreSQL, MSSQL, File, OneC"); continue }
        $j | Add-Member -NotePropertyName '_Type' -NotePropertyValue $t -Force

        try { [void](Get-Bool $j 'Enabled' $true) } catch { $problems.Add("${p}: $($_.Exception.Message)") }

        $portVal = Get-Opt $j 'Port' $null
        if ($null -ne $portVal) {
            $pn = 0
            if (-not [int]::TryParse("$portVal", [ref]$pn) -or $pn -lt 1 -or $pn -gt 65535) { $problems.Add("${p}: неверный Port '$portVal'") }
        }
        if ($t -eq 'OneC') {
            $kind = ([string](Get-Opt $j 'BaseKind' 'File')).ToLowerInvariant()
            if ($kind -ne 'file' -and $kind -ne 'server') { $problems.Add("${p}: BaseKind должен быть File или Server, сейчас '$kind'") }
            elseif ($kind -eq 'file' -and -not (Get-Opt $j 'BasePath' '')) { $problems.Add("${p}: не задан BasePath (папка файловой базы 1С)") }
            elseif ($kind -eq 'server' -and (-not (Get-Opt $j 'Server' '') -or -not (Get-Opt $j 'Ref' ''))) { $problems.Add("${p}: для серверной базы 1С укажите Server (сервер 1С) и Ref (имя базы на сервере)") }
            continue
        }
        if ($t -ne 'File' -and -not (Get-Opt $j 'Host' '')) { $problems.Add("${p}: не задан Host (имя или IP компьютера)") }
        if (($t -eq 'MySQL' -or $t -eq 'PostgreSQL') -and -not (Get-Opt $j 'User' '')) { $problems.Add("${p}: не задан User") }
        if ($t -eq 'MSSQL') {
            $winAuth = $false
            try { $winAuth = Get-Bool $j 'UseWindowsAuth' $false } catch { $problems.Add("${p}: $($_.Exception.Message)") }
            if (-not $winAuth -and -not (Get-Opt $j 'User' '')) { $problems.Add("${p}: укажите User/Password или UseWindowsAuth = true") }
            $sbp = [string](Get-Opt $j 'ServerBackupPath' '')
            $shp = [string](Get-Opt $j 'ShareBackupPath' '')
            if (-not $sbp) { $problems.Add("${p}: не задан ServerBackupPath (папка на сервере SQL, куда он запишет .bak)") }
            elseif (-not $shp -and -not $sbp.StartsWith('\\') -and -not (Test-LocalHost ([string](Get-Opt $j 'Host' '')))) {
                $problems.Add("${p}: ServerBackupPath '$sbp' - локальный путь на удалённом сервере. Укажите ShareBackupPath - ту же папку в виде сетевого пути \\\\сервер\\папка")
            }
        }
        if ($t -eq 'File' -and -not (Get-Opt $j 'SourcePath' '')) { $problems.Add("${p}: не задан SourcePath (сетевой путь к папке с базой)") }
    }

    $ftp = Get-Opt $cfg 'Ftp' $null
    if ($ftp) {
        $ftpOn = $false
        try { $ftpOn = Get-Bool $ftp 'Enabled' $false } catch { $problems.Add("Ftp: $($_.Exception.Message)") }
        if ($ftpOn) {
            $ftpHost = [string](Get-Opt $ftp 'Host' '')
            $ftpUser = [string](Get-Opt $ftp 'User' '')
            if (-not $ftpHost -or -not $ftpUser) {
                # Незаполненный FTP не должен останавливать весь бэкап: загрузка
                # и так невозможна без адреса и логина - копии остаются локальными.
                # Раньше здесь был throw, и один незаполненный раздел ломал запуск.
                $miss = @()
                if (-not $ftpHost) { $miss += 'адрес (Host)' }
                if (-not $ftpUser) { $miss += 'логин (User)' }
                Write-Log "FTP включён, но не задан $($miss -join ' и ') - загрузка на FTP отключена, копии будут только локальными. Заполните раздел FTP в настройках." WARN
                if ($ftp -is [System.Collections.IDictionary]) { $ftp['Enabled'] = $false } else { $ftp.Enabled = $false }
            }
        }
    }
    $ret = Get-Opt $cfg 'Retention' $null
    if ($ret) {
        $mode = ([string](Get-Opt $ret 'Mode' 'days')).ToLowerInvariant()
        if ($mode -ne 'days' -and $mode -ne 'gfs') { $problems.Add("Retention.Mode: допустимо days или gfs, сейчас '$mode'") }
    }
    $ct = Get-Opt $cfg 'CopyTo' $null
    if ($ct) {
        $ctOn = $false
        try { $ctOn = Get-Bool $ct 'Enabled' $false } catch { $problems.Add("CopyTo: $($_.Exception.Message)") }
        if ($ctOn -and -not (Get-Opt $ct 'Path' '')) { $problems.Add('CopyTo: не задан Path (сетевая папка или второй диск для дополнительной копии)') }
    }
    foreach ($numKey in @('RetentionDays', 'LogRetentionDays', 'MinFreeSpaceGB', 'MinKeepCount')) {
        $v = Get-Opt $cfg $numKey $null
        $d = 0.0
        if ($null -ne $v -and -not [double]::TryParse("$v", [ref]$d)) { $problems.Add("${numKey}: должно быть числом, сейчас '$v'") }
    }

    if ($problems.Count -gt 0) {
        foreach ($pr in $problems) { Write-Log "  Конфиг: $pr" ERROR }
        # Ошибки перечисляем в самом сообщении: иначе пользователь видит только
        # "есть ошибки" и не понимает, что именно исправить.
        $shown = @($problems | Select-Object -First 12)
        $tail = ''
        if ($problems.Count -gt $shown.Count) { $tail = "`n... и ещё $($problems.Count - $shown.Count)." }
        throw ("В настройках найдены ошибки ($($problems.Count)):`n - " + ($shown -join "`n - ") + $tail)
    }
    Write-Log "Конфигурация корректна, заданий: $($jobs.Count)" OK
    return $cfg
}

function Get-DesktopPath([string]$Override) {
    if ($Override) { return $Override }
    $d = [Environment]::GetFolderPath('Desktop')
    if (-not $d -or $d -match '\\systemprofile\\' -or -not (Test-Path -LiteralPath $d)) {
        $public = if ($env:PUBLIC) { Join-Path $env:PUBLIC 'Desktop' } else { $null }
        Write-Log "Рабочий стол текущего пользователя недоступен ('$d') - вероятно, запуск от SYSTEM. Использую общий рабочий стол: $public" WARN
        $d = $public
    }
    if (-not $d) { throw 'Не удалось определить папку рабочего стола. Укажите DesktopPath в конфиге.' }
    return $d
}

# ---------------------------------------------------------------------------
# Временная рабочая папка и хранилище резервных копий
# ---------------------------------------------------------------------------

function Initialize-WorkDir {
    $configured = [string](Get-Opt $Script:Cfg 'WorkDir' '')
    if ($configured) {
        # Папку, заданную пользователем, программа не чистит и не меняет ей права:
        # всё временное лежит в собственной подпапке _DbBackup_work.
        $root = [System.IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($configured.Trim().Trim('"')))
        if ($root.TrimEnd('\') -match '^[A-Za-z]:$') { throw "WorkDir '$configured' - это корень диска. Укажите отдельную папку, например D:\DbBackupWork." }
        $wd = Join-Path $root '_DbBackup_work'
    } elseif ($env:ProgramData) { $wd = Join-Path $env:ProgramData 'DbBackup\work' }
    else { $wd = Join-Path ([System.IO.Path]::GetTempPath()) 'DbBackup_work' }
    if ($wd -match '[^\x00-\x7F]') {
        Write-Log "Рабочая папка '$wd' содержит не латинские символы - mysqldump/pg_dump могут не открыть такой путь. Укажите WorkDir латиницей." WARN
    }
    if (-not (Test-Path -LiteralPath $wd)) { $null = New-Item -ItemType Directory -Path $wd -Force }
    Test-WriteAccess $wd
    if ($Script:IsWindowsOs) {
        # В рабочей папке временно находятся конфиги и скрипты с секретами. При ошибке ACL
        # продолжать нельзя: иначе пароли могут оказаться доступны другим локальным пользователям.
        try {
            $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
            $allowedSids = @($sid, 'S-1-5-18', 'S-1-5-32-544')
            $out = & icacls.exe $wd /inheritance:r /grant:r "*${sid}:(OI)(CI)F" '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F' 2>&1
            if ($LASTEXITCODE -ne 0) { throw "icacls завершился с кодом $LASTEXITCODE. $($out -join ' ')" }
            $acl = Get-Acl -LiteralPath $wd -ErrorAction Stop
            if (-not $acl.AreAccessRulesProtected) { throw 'Наследование ACL не отключено.' }
            $rules = $acl.GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier])
            foreach ($rule in $rules) {
                if ($allowedSids -notcontains $rule.IdentityReference.Value) {
                    throw "В ACL осталась неразрешённая учётная запись $($rule.IdentityReference.Value)."
                }
                if ($rule.AccessControlType -ne [System.Security.AccessControl.AccessControlType]::Allow) {
                    throw "В ACL обнаружено запрещающее правило для $($rule.IdentityReference.Value)."
                }
                if (($rule.FileSystemRights -band [System.Security.AccessControl.FileSystemRights]::FullControl) -ne [System.Security.AccessControl.FileSystemRights]::FullControl) {
                    throw "Для $($rule.IdentityReference.Value) не установлен полный контроль над рабочей папкой."
                }
            }
            foreach ($allowedSid in $allowedSids) {
                if (-not (@($rules | Where-Object { $_.IdentityReference.Value -eq $allowedSid -and $_.AccessControlType -eq [System.Security.AccessControl.AccessControlType]::Allow }).Count)) {
                    throw "В ACL отсутствует разрешение для обязательной учётной записи $allowedSid."
                }
            }
        } catch {
            throw "Не удалось подтвердить безопасные права доступа к рабочей папке '$wd'. Резервное копирование остановлено, поскольку во временных файлах могут находиться пароли. $($_.Exception.Message)"
        }
    }
    # Остатки прерванных запусков старше 2 дней. Чистим только внутри собственной папки; второй экземпляр
    # сюда не попадает: взаимное исключение (mutex) берётся раньше.
    foreach ($old in @(Get-ChildItem -LiteralPath $wd -Force -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-2) })) {
        Remove-Item -LiteralPath $old.FullName -Recurse -Force -ErrorAction SilentlyContinue
    }
    $Script:WorkRoot = $wd
    Write-Log "Временная рабочая папка: $wd" DEBUG
}

function Initialize-Storage {
    $Script:BackupRoot = Get-ConfiguredBackupRoot
    if (-not $Script:BackupRoot) { throw 'Не удалось определить папку для резервных копий: проверьте параметр BackupRootPath в настройках.' }
    if (-not (Test-Path -LiteralPath $Script:BackupRoot -PathType Container)) {
        try { $null = New-Item -ItemType Directory -Path $Script:BackupRoot -Force -ErrorAction Stop }
        catch { throw "Папка резервных копий недоступна и создать её не удалось: '$($Script:BackupRoot)'. $($_.Exception.Message). Проверьте путь в настройках (BackupRootPath) и права на запись." }
    }
    $Script:LogDir = Join-Path $Script:BackupRoot 'Логи'
    if (-not (Test-Path -LiteralPath $Script:LogDir)) {
        $null = New-Item -ItemType Directory -Path $Script:LogDir -Force
    }
    $Script:LogFile = Join-Path $Script:LogDir "backup_$($Script:RunStamp).log"
    $Script:ErrLogFile = Join-Path $Script:LogDir "backup_$($Script:RunStamp)_ОШИБКИ.log"
    foreach ($l in $Script:LogBuffer) {
        [System.IO.File]::AppendAllText($Script:LogFile, $l + "`r`n", $Script:Utf8Bom)
        if ($l -match '\[(WARN |ERROR)\]') { [System.IO.File]::AppendAllText($Script:ErrLogFile, $l + "`r`n", $Script:Utf8Bom) }
    }
    $Script:LogBuffer.Clear()
    Write-Log "Папка резервных копий: $($Script:BackupRoot)" OK
    Write-Log "Файл лога: $($Script:LogFile)"
}

# ---------------------------------------------------------------------------
# FTP
# ---------------------------------------------------------------------------

function Get-FtpErrorText([Exception]$Ex) {
    $e = $Ex
    while ($null -ne $e) {
        if ($e -is [System.Net.WebException]) {
            $r = $e.Response -as [System.Net.FtpWebResponse]
            if ($null -ne $r) {
                $desc = ''
                if ($r.StatusDescription) { $desc = $r.StatusDescription.Trim() }
                return "FTP ($([int]$r.StatusCode)) $($r.StatusCode): $desc"
            }
            return "$($e.Status): $($e.Message)"
        }
        $e = $e.InnerException
    }
    return $Ex.Message
}

function ConvertTo-FtpName([string]$Name) {
    if ($Script:Ftp -and $Script:Ftp.Transliterate) { return (ConvertTo-Latin $Name) }
    return $Name
}

function Get-FtpUri([string]$RemotePath) {
    $segments = @($RemotePath -split '/' | Where-Object { $_ } | ForEach-Object { [Uri]::EscapeDataString($_) })
    $uri = 'ftp://{0}:{1}/{2}' -f $Script:Ftp.Host, $Script:Ftp.Port, ($segments -join '/')
    if ($RemotePath.EndsWith('/') -and $segments.Count -gt 0) { $uri += '/' }
    return $uri
}

function Set-FtpTrust([bool]$On) {
    if (('DbBackupTrustAll' -as [type]) -and $Script:Ftp -and $Script:Ftp.UseSsl -and $Script:Ftp.IgnoreCertErrors) { [DbBackupTrustAll]::Enabled = $On }
}

function New-FtpRequest([string]$RemotePath, [string]$Method) {
    Set-FtpTrust $true
    $req = [System.Net.FtpWebRequest][System.Net.WebRequest]::Create((Get-FtpUri $RemotePath))
    $req.Method = $Method
    $req.Credentials = New-Object System.Net.NetworkCredential($Script:Ftp.User, $Script:FtpPassword)
    $req.UsePassive = $Script:Ftp.Passive
    $req.UseBinary = $true
    $req.EnableSsl = $Script:Ftp.UseSsl
    $req.KeepAlive = $false
    $req.Timeout = $Script:Ftp.TimeoutSec * 1000
    $req.ReadWriteTimeout = $Script:Ftp.TimeoutSec * 1000
    return $req
}

function Invoke-FtpSimple([string]$RemotePath, [string]$Method) {
    $req = New-FtpRequest $RemotePath $Method
    try {
        $resp = $req.GetResponse()
        try {
            $reader = New-Object System.IO.StreamReader($resp.GetResponseStream())
            $body = $reader.ReadToEnd()
            $reader.Dispose()
            return [pscustomobject]@{
                Status        = $resp.StatusCode
                Description   = $resp.StatusDescription
                Body          = $body
                ContentLength = $resp.ContentLength
            }
        } finally { $resp.Close() }
    } finally { Set-FtpTrust $false }
}

function Get-FtpFileSize([string]$RemotePath) {
    # 1) Команда SIZE
    try {
        $len = (Invoke-FtpSimple $RemotePath ([System.Net.WebRequestMethods+Ftp]::GetFileSize)).ContentLength
        if ($len -ge 0) { return [int64]$len }
    } catch { }
    # 2) Запасной вариант: подробный листинг папки (форматы Unix и IIS/DOS)
    $dir = $RemotePath.Substring(0, $RemotePath.LastIndexOf('/'))
    $leaf = $RemotePath.Substring($RemotePath.LastIndexOf('/') + 1)
    try {
        $body = (Invoke-FtpSimple "$dir/" ([System.Net.WebRequestMethods+Ftp]::ListDirectoryDetails)).Body
    } catch { return [int64]-1 }
    foreach ($line in ($body -split "`r?`n")) {
        if (-not $line.EndsWith($leaf)) { continue }
        if ($line -match '^[\-dlrwxsStT]{10}\S*\s+\d+\s+\S+\s+\S+\s+(\d+)\s+\w{3}\s+\d{1,2}\s+[\d:]{4,5}\s+(.+)$' -and $Matches[2] -eq $leaf) { return [int64]$Matches[1] }
        if ($line -match '^\d{2}-\d{2}-\d{2,4}\s+\d{1,2}:\d{2}(AM|PM)?\s+(\d+)\s+(.+)$' -and $Matches[3] -eq $leaf) { return [int64]$Matches[2] }
    }
    return [int64]-1
}

function Invoke-WithRetry {
    param([scriptblock]$Action, [string]$What, [int]$Retries = 3, [int]$DelaySec = 10)
    if ($Retries -lt 1) { $Retries = 1 }
    for ($attempt = 1; $attempt -le $Retries; $attempt++) {
        try {
            & $Action
            if ($attempt -gt 1) { Write-Log "  ${What}: успешно с попытки $attempt" OK }
            return
        } catch {
            $msg = Get-FtpErrorText $_.Exception
            if ($msg -ne $_.Exception.Message) { $msg = "$msg | $($_.Exception.Message)" }
            if ($attempt -lt $Retries) {
                Write-Log "  ${What}: попытка $attempt из $Retries не удалась: $msg. Повтор через $DelaySec с" WARN
                Start-Sleep -Seconds $DelaySec
            } else {
                throw "${What}: все попытки ($Retries) не удались. Последняя ошибка: $msg"
            }
        }
    }
}

function New-FtpDirectory([string]$RemoteDir) {
    $parts = @($RemoteDir -split '/' | Where-Object { $_ })
    $cur = ''
    foreach ($part in $parts) {
        $cur = "$cur/$part"
        try {
            [void](Invoke-FtpSimple $cur ([System.Net.WebRequestMethods+Ftp]::MakeDirectory))
            Write-Log "  FTP: создана папка $cur" OK
        } catch {
            $mkErr = Get-FtpErrorText $_.Exception
            # Папка уже существует (обычно ответ 550) - убеждаемся, что она открывается
            try { [void](Invoke-FtpSimple "$cur/" ([System.Net.WebRequestMethods+Ftp]::ListDirectory)) }
            catch { throw "FTP: не удалось создать или открыть папку '$cur'. Создание: $mkErr; открытие: $(Get-FtpErrorText $_.Exception)" }
        }
    }
}

function Send-FtpFile([string]$LocalPath, [string]$RemoteDir) {
    $name = ConvertTo-FtpName ([System.IO.Path]::GetFileName($LocalPath))
    $remote = "$($RemoteDir.TrimEnd('/'))/$name"
    $tmpRemote = "$remote.part"
    $size = (Get-Item -LiteralPath $LocalPath).Length
    Write-Log "  FTP: выгрузка $([System.IO.Path]::GetFileName($LocalPath)) ($(Format-Size $size)) -> $remote"
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
    Invoke-WithRetry -What "FTP выгрузка '$name'" -Retries $Script:Ftp.Retries -DelaySec $Script:Ftp.RetryDelaySec -Action {
        $req = New-FtpRequest $tmpRemote ([System.Net.WebRequestMethods+Ftp]::UploadFile)
        $req.ContentLength = $size
        $src = [System.IO.File]::OpenRead($LocalPath)
        try {
            $dst = $req.GetRequestStream()
            try {
                $limit = [int]$Script:Ftp.MaxSpeedKBps
                if ($limit -gt 0) {
                    # Ограничение скорости, чтобы не занимать весь канал
                    $buf = New-Object byte[] 65536
                    [int64]$sent = 0
                    $tw = [System.Diagnostics.Stopwatch]::StartNew()
                    while (($n = $src.Read($buf, 0, $buf.Length)) -gt 0) {
                        $dst.Write($buf, 0, $n)
                        $sent += $n
                        $ahead = ($sent * 1000.0 / ($limit * 1024)) - $tw.ElapsedMilliseconds
                        if ($ahead -gt 20) { Start-Sleep -Milliseconds ([int]$ahead) }
                    }
                } else { $src.CopyTo($dst, 1MB) }
            } finally { $dst.Close() }
        } finally { $src.Dispose() }
        $resp = $req.GetResponse()
        $resp.Close()

        $remoteSize = Get-FtpFileSize $tmpRemote
        if ($remoteSize -lt 0) {
            Write-Log "  FTP: сервер не сообщает размер файла (ни SIZE, ни LIST) - сверка размера пропущена" WARN
        } elseif ($remoteSize -ne $size) {
            throw "размер файла на FTP ($remoteSize байт) не совпадает с локальным ($size байт) - файл повреждён при передаче"
        }

        try { [void](Invoke-FtpSimple $remote ([System.Net.WebRequestMethods+Ftp]::DeleteFile)) } catch { }
        $rn = New-FtpRequest $tmpRemote ([System.Net.WebRequestMethods+Ftp]::Rename)
        $rn.RenameTo = $name
        $rn.GetResponse().Close()
    }
    } finally { Set-FtpTrust $false }
    $sw.Stop()
    $speed = 0
    if ($sw.Elapsed.TotalSeconds -gt 0) { $speed = [int64]($size / $sw.Elapsed.TotalSeconds) }
    Write-Log "  FTP: файл выгружен, размер на сервере совпадает, время $([Math]::Round($sw.Elapsed.TotalSeconds,1)) с ($(Format-Size $speed)/с)" OK
}

function Initialize-Ftp {
    $f = Get-Opt $Script:Cfg 'Ftp' $null
    if (-not $f -or -not (Get-Bool $f 'Enabled' $false)) {
        Write-Log 'Выгрузка на FTP отключена в конфиге (Ftp.Enabled = false). Копии будут только локальными.' WARN
        return
    }
    $remoteDir = '/' + ([string](Get-Opt $f 'RemoteDir' '/backups')).Trim().Trim('/')
    $Script:Ftp = [pscustomobject]@{
        Host             = [string]$f.Host
        Port             = [int](Get-Opt $f 'Port' 21)
        User             = [string]$f.User
        Passive          = Get-Bool $f 'Passive' $true
        UseSsl           = Get-Bool $f 'UseSsl' $false
        IgnoreCertErrors = Get-Bool $f 'IgnoreCertErrors' $false
        Retries          = [int](Get-Opt $f 'Retries' 3)
        RetryDelaySec    = [int](Get-Opt $f 'RetryDelaySec' 15)
        TimeoutSec       = [int](Get-Opt $f 'TimeoutSec' 300)
        RemoteDir        = $remoteDir
        RetentionDays    = [int](Get-Opt $f 'RetentionDays' 0)
        UploadLogs       = Get-Bool $f 'UploadLogs' $true
        Transliterate    = Get-Bool $f 'Transliterate' $true
        MaxSpeedKBps     = [int](Get-Opt $f 'MaxSpeedKBps' 0)
    }
    if ($Script:Ftp.MaxSpeedKBps -gt 0) { Write-Log "FTP: скорость выгрузки ограничена до $($Script:Ftp.MaxSpeedKBps) КБ/с" }
    $Script:FtpPassword = Resolve-Secret ([string](Get-Opt $f 'Password' '')) 'Ftp.Password'

    try {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
    } catch { }
    if ($Script:Ftp.UseSsl -and $Script:Ftp.IgnoreCertErrors) {
        # Обработчик на C#: скриптовый блок PowerShell может вызываться в потоке без runspace и ронять процесс
        if (-not ('DbBackupTrustAll' -as [type])) {
            Add-Type -TypeDefinition @'
using System.Net.Security;
using System.Security.Cryptography.X509Certificates;
public static class DbBackupTrustAll {
    // Включается только на время FTP-запросов (Set-FtpTrust). В остальное время обычная проверка сертификата,
    // поэтому Telegram, почта, WebDAV и S3 не теряют защиту из-за настройки FTP.
    public static volatile bool Enabled;
    public static bool Validate(object s, X509Certificate c, X509Chain ch, SslPolicyErrors e) { return Enabled || e == SslPolicyErrors.None; }
    public static RemoteCertificateValidationCallback Callback { get { return new RemoteCertificateValidationCallback(Validate); } }
}
'@
        }
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback = [DbBackupTrustAll]::Callback
        Write-Log 'FTP: проверка сертификата FTP-сервера отключена (IgnoreCertErrors = true), для остальных соединений проверка включена' WARN
    }
    if ($Script:Ftp.UseSsl -eq $false) {
        Write-Log 'FTP: соединение без шифрования (UseSsl = false). Пароль и данные передаются открыто - рекомендуется FTPS или пароль на архив.' INFO
    }

    Write-Log "Проверка FTP-сервера $($Script:Ftp.Host):$($Script:Ftp.Port), папка $remoteDir ..."
    Test-RemoteHost -HostName $Script:Ftp.Host -Port $Script:Ftp.Port -What 'FTP'
    try {
        [void](Invoke-FtpSimple '/' ([System.Net.WebRequestMethods+Ftp]::PrintWorkingDirectory))
        Write-Log '  FTP: вход выполнен' OK
    } catch {
        throw "FTP: не удалось войти на сервер: $(Get-FtpErrorText $_.Exception)"
    }
    New-FtpDirectory $remoteDir

    # Проверка записи
    $probeLocal = Join-Path ([System.IO.Path]::GetTempPath()) "ftp_write_test_$($Script:RunStamp).tmp"
    [System.IO.File]::WriteAllText($probeLocal, "write test $(Get-Date -Format o)")
    try {
        $probeRemote = "$remoteDir/_write_test_$($Script:RunStamp).tmp"
        $req = New-FtpRequest $probeRemote ([System.Net.WebRequestMethods+Ftp]::UploadFile)
        $bytes = [System.IO.File]::ReadAllBytes($probeLocal)
        $req.ContentLength = $bytes.Length
        $s = $req.GetRequestStream(); $s.Write($bytes, 0, $bytes.Length); $s.Close()
        $req.GetResponse().Close()
        [void](Invoke-FtpSimple $probeRemote ([System.Net.WebRequestMethods+Ftp]::DeleteFile))
        Write-Log '  FTP: проверка записи и удаления пройдена' OK
    } catch {
        throw "FTP: нет прав на запись/удаление в '$remoteDir': $(Get-FtpErrorText $_.Exception)"
    } finally {
        Set-FtpTrust $false
        Remove-Item -LiteralPath $probeLocal -Force -ErrorAction SilentlyContinue
    }
    $Script:FtpReady = $true
}

function Remove-OldFtpBackups([string]$RemoteDir, [int]$Days, [int]$MinKeep, $Gfs = $null, [string]$Skip = '', $Chains = $null) {
    if ($Days -le 0 -and -not $Gfs) { return }
    $list = @((Invoke-FtpSimple "$RemoteDir/" ([System.Net.WebRequestMethods+Ftp]::ListDirectory)).Body -split "`r?`n" | Where-Object { $_.Trim() } | ForEach-Object { ($_ -split '/')[-1] })
    $stamps = @($list | Where-Object { $_ -notlike '*.part' -and $_ -notlike '*.sha256' } | ForEach-Object { if ($_ -match $Script:StampRegex) { $Matches[1] } })
    $del = @(Select-StampsToDelete -Stamps $stamps -Days $Days -MinKeep $MinKeep -Gfs $Gfs -Skip $Skip -Chains $Chains)
    foreach ($n in $list) {
        if ($n -notmatch $Script:StampRegex -or $del -notcontains $Matches[1]) { continue }
        try {
            [void](Invoke-FtpSimple "$RemoteDir/$n" ([System.Net.WebRequestMethods+Ftp]::DeleteFile))
            Write-Log "  FTP: удалена старая копия $RemoteDir/$n"
        } catch {
            try {
                Remove-FtpTree "$RemoteDir/$n"
                Write-Log "  FTP: удалена старая папка $RemoteDir/$n"
            } catch {
                Write-Log "  FTP: не удалось удалить '$RemoteDir/$n': $(Get-FtpErrorText $_.Exception)" WARN
            }
        }
    }
}

function Remove-FtpTree([string]$RemotePath) {
    $items = @((Invoke-FtpSimple "$RemotePath/" ([System.Net.WebRequestMethods+Ftp]::ListDirectory)).Body -split "`r?`n" | Where-Object { $_.Trim() } | ForEach-Object { ($_ -split '/')[-1] })
    foreach ($i in $items) {
        if ($i -eq '.' -or $i -eq '..') { continue }
        try { [void](Invoke-FtpSimple "$RemotePath/$i" ([System.Net.WebRequestMethods+Ftp]::DeleteFile)) }
        catch { Remove-FtpTree "$RemotePath/$i" }
    }
    [void](Invoke-FtpSimple $RemotePath ([System.Net.WebRequestMethods+Ftp]::RemoveDirectory))
}

# ---------------------------------------------------------------------------
# Выбор баз
# ---------------------------------------------------------------------------

function Select-Databases {
    param([string[]]$Available, $Job, [string[]]$SystemDbs, $JobResult)
    $wanted = @(Get-Opt $Job 'Databases' @('*'))
    $exclude = @(Get-Opt $Job 'Exclude' @())
    $selected = New-Object System.Collections.Generic.List[string]
    if ($wanted -contains '*') {
        foreach ($d in $Available) {
            if ($SystemDbs -contains $d) { continue }
            $skip = $false
            foreach ($e in $exclude) { if ($d -like $e) { $skip = $true } }
            if ($skip) { Write-Log "  База '$d' исключена (Exclude)"; continue }
            $selected.Add($d)
        }
    } else {
        foreach ($w in $wanted) {
            if ($Available -contains $w) { $selected.Add($w) }
            else {
                Write-Log "  База '$w' не найдена на сервере. Доступные: $($Available -join ', ')" ERROR
                $Script:ErrorCount++
                $JobResult.DbFailed.Add($w)
            }
        }
    }
    if ($selected.Count -eq 0) { throw 'Нет ни одной базы для резервного копирования (проверьте Databases/Exclude и права пользователя)' }
    Write-Log "  Базы для копирования ($($selected.Count)): $($selected -join ', ')" OK
    return , $selected.ToArray()
}

function Test-BackupFile([string]$Path, [string]$What) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "${What}: файл копии не создан ($Path)" }
    $len = (Get-Item -LiteralPath $Path).Length
    if ($len -le 0) { throw "${What}: файл копии пустой (0 байт)" }
    return $len
}

# ---------------------------------------------------------------------------
# MySQL / MariaDB
# ---------------------------------------------------------------------------
function Get-MySqlTlsOptionLine([string]$ClientVersion) {
    # MariaDB Connector/C использует ssl=1; MySQL 5.7+ - ssl-mode=REQUIRED.
    # Старые MySQL-клиенты до 5.7 не знают ssl-mode и используют ssl=1.
    if ($ClientVersion -match '(?i)MariaDB') { return "ssl=1`r`n" }
    $vm = [regex]::Match($ClientVersion, '(?i)Distrib\s+(\d+)\.(\d+)')
    if (-not $vm.Success) { $vm = [regex]::Match($ClientVersion, '(?i)Ver\s+(\d+)\.(\d+)') }
    if (-not $vm.Success) { throw "Не удалось определить версию MySQL-клиента для безопасной настройки TLS: $ClientVersion" }
    $major = [int]$vm.Groups[1].Value; $minor = [int]$vm.Groups[2].Value
    if ($major -lt 5 -or ($major -eq 5 -and $minor -lt 7)) { return "ssl=1`r`n" }
    return "ssl-mode=REQUIRED`r`n"
}

function Get-MySqlClientVer([string]$mysql) {
    # Версия клиента нужна и в бэкапе, и в восстановлении: от неё зависит
    # TLS-строка конфига и сверка семейства mysql/mysqldump.
    # mysql --version - запуск процесса; за один запуск версия не меняется,
    # поэтому успешный ответ кэшируем. Ошибки не кэшируем: повторная попытка
    # сохраняет диагностику.
    if ($Script:MySqlVerCache.ContainsKey($mysql)) { return $Script:MySqlVerCache[$mysql] }
    $r = Invoke-External -FilePath $mysql -Arguments @('--version') -TimeoutSec 30
    if ($r.ExitCode -ne 0) { Assert-ExternalOk $r 'mysql --version' }
    $ver = ($r.StdOut + ' ' + $r.StdErr).Trim()
    if (-not $ver) { throw 'mysql --version не вернул сведения о версии.' }
    $Script:MySqlVerCache[$mysql] = $ver
    return $ver
}

function Invoke-MySqlJob($Job, [string]$RunDir, $JobResult) {
    $hint = 'Установите MySQL Shell/Server или MariaDB клиент (нужны mysql.exe и mysqldump.exe).'
    $mysql = Get-RequiredTool 'mysql' $hint
    $mysqldump = Get-RequiredTool 'mysqldump' $hint
    $port = [int](Get-Opt $Job 'Port' 3306)
    $hostName = [string]$Job.Host
    $timeout = [int](Get-Opt $Job 'TimeoutSec' 14400)

    $ver = Invoke-External -FilePath $mysqldump -Arguments @('--version') -TimeoutSec 30
    if ($ver.ExitCode -ne 0) { Assert-ExternalOk $ver 'mysqldump --version' }
    $dumpVer = ($ver.StdOut + ' ' + $ver.StdErr).Trim()
    if (-not $dumpVer) { throw 'mysqldump --version не вернул сведения о версии.' }
    Write-Log "  Версия mysqldump: $dumpVer" DEBUG
    $mysqlClientVer = Get-MySqlClientVer $mysql
    Write-Log "  Версия mysql: $mysqlClientVer" DEBUG
    $isMariaDbDump = $dumpVer -match '(?i)MariaDB'
    $isMariaDbClient = $mysqlClientVer -match '(?i)MariaDB'
    if ($isMariaDbDump -ne $isMariaDbClient) { throw "Утилиты mysql и mysqldump принадлежат разным семействам (mysql: '$mysqlClientVer'; mysqldump: '$dumpVer'). Укажите согласованные клиентские утилиты одного семейства." }
    $isMySql8 = ($dumpVer -match 'Ver 8\.|Distrib 8\.|Ver 9\.') -and ($dumpVer -notmatch 'MariaDB')

    Test-RemoteHost -HostName $hostName -Port $port -What 'MySQL'

    $pass = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"
    $q = { param($v) '"' + (([string]$v) -replace '\\', '\\' -replace '"', '\"') + '"' }
    $cnfText = "[client]`r`nhost=$hostName`r`nport=$port`r`nuser=$(& $q $Job.User)`r`npassword=$(& $q $pass)`r`n"
    if (Get-Bool $Job 'UseSsl' $false) { $cnfText += Get-MySqlTlsOptionLine $mysqlClientVer }
    $cnf = Join-Path $Script:WorkRoot ("dbbk_{0}.cnf" -f [guid]::NewGuid().ToString('N'))
    [System.IO.File]::WriteAllText($cnf, $cnfText, $Script:Utf8NoBom)
    try {
        $base = @("--defaults-extra-file=$cnf")
        $r = Invoke-External -FilePath $mysql -Arguments ($base + @('--connect-timeout=15', '-N', '-B', '-e', 'SELECT VERSION()')) -TimeoutSec 60
        Assert-ExternalOk $r 'mysql (вход на сервер)'
        Write-Log "  Вход выполнен, версия сервера: $($r.StdOut.Trim())" OK

        $r = Invoke-External -FilePath $mysql -Arguments ($base + @('--connect-timeout=15', '-N', '-B', '-e', 'SHOW DATABASES')) -TimeoutSec 60
        Assert-ExternalOk $r 'mysql (список баз)'
        $available = @($r.StdOut -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $system = @('information_schema', 'performance_schema', 'sys')
        if (-not (Get-Bool $Job 'IncludeSystem' $false)) { $system += 'mysql' }
        $dbs = Select-Databases -Available $available -Job $Job -SystemDbs $system -JobResult $JobResult

        if ($TestOnly) { Write-Log '  Режим проверки: дамп не выполняется' ; return }

        $extra = @(Get-Opt $Job 'ExtraArgs' @())
        foreach ($db in $dbs) {
            $file = Join-Path $RunDir (Get-UniqueFileName $RunDir (Get-AsciiName $db) '.sql')
            if (Get-Bool $Job 'KickUsers' $false) {
                # Выгнать всех: завершаем соединения этой базы. Право на чужие
                # сеансы - CONNECTION_ADMIN (MySQL 8+) или SUPER (5.x, MariaDB);
                # при его отсутствии - предупреждение и обычная копия.
                Write-Log "  [$db] отключение пользователей от базы..."
                try {
                    $dbL = $db -replace "'", "''"
                    $q = "SELECT Id FROM information_schema.processlist WHERE Db = '$dbL' AND Id <> connection_id();"
                    $r = Invoke-External -FilePath $mysql -Arguments ($base + @('--connect-timeout=15', '-N', '-B', '-e', $q)) -TimeoutSec 60
                    Assert-ExternalOk $r 'mysql (соединения базы)'
                    $ids = @($r.StdOut -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' })
                    $killed = 0
                    foreach ($id in $ids) {
                        $kr = Invoke-External -FilePath $mysql -Arguments ($base + @('--connect-timeout=15', '-N', '-B', '-e', "KILL $id")) -TimeoutSec 30
                        if ($kr.ExitCode -eq 0) { $killed++ }
                    }
                    if ($ids.Count -eq 0) { Write-Log "  [$db] активных соединений не было" OK }
                    elseif ($killed -eq $ids.Count) { Write-Log "  [$db] пользователи отключены, закрыто соединений: $killed" OK }
                    else { Write-Log "  [$db] закрыто соединений: $killed из $($ids.Count) (часть уже отключилась сама)" WARN }
                } catch {
                    Write-Log "  [$db] не удалось отключить пользователей (нужны права CONNECTION_ADMIN или SUPER): $($_.Exception.Message). Копирование продолжается." WARN
                }
            }
            Write-Log "  [$db] создание дампа..."
            try {
                $a = $base + @('--single-transaction', '--quick', '--routines', '--triggers', '--hex-blob',
                               '--default-character-set=utf8mb4', '--add-drop-table', "--result-file=$file")
                if (-not (Get-Bool $Job 'DisableEvents' $false)) { $a += '--events' }
                if ($isMySql8) { $a += '--column-statistics=0' }
                $a += $extra
                $a += @('--databases', $db)
                $r = Invoke-External -FilePath $mysqldump -Arguments $a -TimeoutSec $timeout
                Assert-ExternalOk $r "mysqldump [$db]"
                $len = Test-BackupFile $file "[$db]"
                $tail = Get-FileTail $file 2048
                if ($tail -notmatch '-- Dump completed') {
                    throw "[$db] дамп неполный: в конце файла нет отметки '-- Dump completed' (дамп прерван)"
                }
                Write-Log "  [$db] дамп готов и проверен: $(Format-Size $len) за $($r.Seconds) с" OK
                $JobResult.DbOk.Add($db)
                $JobResult.Files.Add([pscustomobject]@{ Name = $db; File = [System.IO.Path]::GetFileName($file) })
            } catch {
                Write-ErrorDetails $_ "  [$db] ошибка резервного копирования базы"
                $JobResult.DbFailed.Add($db)
                Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
            }
        }
    } finally {
        Remove-Item -LiteralPath $cnf -Force -ErrorAction SilentlyContinue
    }
}

# ---------------------------------------------------------------------------
# PostgreSQL
# ---------------------------------------------------------------------------
function Get-PgVersionNum([string]$Text) {
    if ($Text -match '(\d+)\.(\d+)') {
        $maj = [int]$Matches[1]; $min = [int]$Matches[2]
        if ($maj -ge 10) { return $maj * 10000 }
        return $maj * 10000 + $min * 100
    }
    return 0
}

function Invoke-PostgreSqlJob($Job, [string]$RunDir, $JobResult) {
    $hint = 'Установите клиент PostgreSQL (psql.exe, pg_dump.exe, pg_restore.exe) той же или более новой версии, что и сервер.'
    $psql = Get-RequiredTool 'psql' $hint
    $pgdump = Get-RequiredTool 'pg_dump' $hint
    $pgrestore = Get-RequiredTool 'pg_restore' $hint
    $port = [int](Get-Opt $Job 'Port' 5432)
    $hostName = [string]$Job.Host
    $timeout = [int](Get-Opt $Job 'TimeoutSec' 14400)
    $mdb = [string](Get-Opt $Job 'MaintenanceDb' 'postgres')

    Test-RemoteHost -HostName $hostName -Port $port -What 'PostgreSQL'

    $pgEnv = @{
        PGPASSWORD       = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"
        PGCONNECT_TIMEOUT = '15'
        PGCLIENTENCODING = 'UTF8'
        LC_MESSAGES      = 'C'
    }
    if (Get-Bool $Job 'UseSsl' $false) { $pgEnv['PGSSLMODE'] = 'require' }
    $base = @('-h', $hostName, '-p', "$port", '-U', [string]$Job.User, '-w')

    $r = Invoke-External -FilePath $psql -Arguments ($base + @('-d', $mdb, '-At', '-c', 'SHOW server_version_num')) -Environment $pgEnv -TimeoutSec 60
    Assert-ExternalOk $r 'psql (вход на сервер)'
    $srvNum = 0
    [void][int]::TryParse($r.StdOut.Trim(), [ref]$srvNum)
    $srvBase = [int]([Math]::Floor($srvNum / 100) * 100)
    Write-Log "  Вход выполнен, версия сервера: $srvNum" OK

    $v = Invoke-External -FilePath $pgdump -Arguments @('--version') -TimeoutSec 30
    $cliNum = Get-PgVersionNum $v.StdOut
    Write-Log "  Версия pg_dump: $($v.StdOut.Trim())" DEBUG
    if ($srvNum -gt 0 -and $cliNum -gt 0 -and $cliNum -lt $srvBase) {
        throw "pg_dump ($($v.StdOut.Trim())) старее сервера ($srvNum). pg_dump должен быть той же или более новой версии - установите новый клиент PostgreSQL."
    }

    $r = Invoke-External -FilePath $psql -Arguments ($base + @('-d', $mdb, '-At', '-c', 'SELECT datname FROM pg_database WHERE datallowconn AND NOT datistemplate ORDER BY 1')) -Environment $pgEnv -TimeoutSec 60
    Assert-ExternalOk $r 'psql (список баз)'
    $available = @($r.StdOut -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $system = @()
    if (-not (Get-Bool $Job 'IncludeSystem' $false)) { $system = @('postgres') }
    $dbs = Select-Databases -Available $available -Job $Job -SystemDbs $system -JobResult $JobResult

    if ($TestOnly) { Write-Log '  Режим проверки: дамп не выполняется'; return }

    if (Get-Bool $Job 'IncludeGlobals' $true) {
        $gfile = Join-Path $RunDir '_globals_roles.sql'
        try {
            $pgdumpall = Get-RequiredTool 'pg_dumpall' $hint
            $r = Invoke-External -FilePath $pgdumpall -Arguments ($base + @('-l', $mdb, '--globals-only', '-f', $gfile)) -Environment $pgEnv -TimeoutSec 600
            Assert-ExternalOk $r 'pg_dumpall (роли)'
            $len = Test-BackupFile $gfile 'роли и табличные пространства'
            Write-Log "  Роли и табличные пространства сохранены: $(Format-Size $len)" OK
        } catch {
            Write-Log "  Не удалось сохранить роли (нужны права суперпользователя). Базы будут скопированы без ролей: $($_.Exception.Message)" WARN
            Remove-Item -LiteralPath $gfile -Force -ErrorAction SilentlyContinue
        }
    }

    $extra = @(Get-Opt $Job 'ExtraArgs' @())
    foreach ($db in $dbs) {
        $file = Join-Path $RunDir (Get-UniqueFileName $RunDir (Get-AsciiName $db) '.dump')
        if (Get-Bool $Job 'KickUsers' $false) {
            # Выгнать всех: разрываем подключения к этой базе. Нужен
            # суперпользователь или выданная роль pg_signal_backend.
            Write-Log "  [$db] отключение пользователей от базы..."
            try {
                $dbL = $db -replace "'", "''"
                $q = "SELECT count(*) FROM (SELECT pg_terminate_backend(pid) FROM pg_stat_activity WHERE datname = '$dbL' AND pid <> pg_backend_pid()) t;"
                $r = Invoke-External -FilePath $psql -Arguments ($base + @('-d', $mdb, '-At', '-v', 'ON_ERROR_STOP=1', '-c', $q)) -Environment $pgEnv -TimeoutSec 60
                Assert-ExternalOk $r 'psql (отключение пользователей)'
                $n = 0; [void][int]::TryParse($r.StdOut.Trim(), [ref]$n)
                if ($n -gt 0) { Write-Log "  [$db] пользователи отключены, закрыто подключений: $n" OK }
                else { Write-Log "  [$db] активных подключений не было" OK }
            } catch {
                Write-Log "  [$db] не удалось отключить пользователей (нужен суперпользователь или роль pg_signal_backend): $($_.Exception.Message). Копирование продолжается." WARN
            }
        }
        Write-Log "  [$db] создание дампа..."
        try {
            $a = $base + @('-d', $db, '-Fc', '-b', '-f', $file) + $extra
            $r = Invoke-External -FilePath $pgdump -Arguments $a -Environment $pgEnv -TimeoutSec $timeout
            Assert-ExternalOk $r "pg_dump [$db]"
            $len = Test-BackupFile $file "[$db]"
            $chk = Invoke-External -FilePath $pgrestore -Arguments @('--list', $file) -TimeoutSec 600
            Assert-ExternalOk $chk "pg_restore --list [$db] (проверка дампа)"
            $objects = @($chk.StdOut -split "`r?`n" | Where-Object { $_ -and -not $_.StartsWith(';') }).Count
            Write-Log "  [$db] дамп готов и проверен (pg_restore читает его, объектов: $objects): $(Format-Size $len) за $($r.Seconds) с" OK
            $JobResult.DbOk.Add($db)
            $JobResult.Files.Add([pscustomobject]@{ Name = $db; File = [System.IO.Path]::GetFileName($file) })
        } catch {
            Write-ErrorDetails $_ "  [$db] ошибка резервного копирования базы"
            $JobResult.DbFailed.Add($db)
            Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
        }
    }
}

# ---------------------------------------------------------------------------
# Microsoft SQL Server
# ---------------------------------------------------------------------------
function Invoke-MsSqlJob($Job, [string]$RunDir, $JobResult) {
    $sqlcmd = Get-RequiredTool 'sqlcmd' 'Установите "Microsoft Command Line Utilities for SQL Server" (sqlcmd).'
    $hostName = [string]$Job.Host
    $instance = [string](Get-Opt $Job 'Instance' '')
    $portOpt = Get-Opt $Job 'Port' $null
    $timeout = [int](Get-Opt $Job 'TimeoutSec' 14400)

    if ($instance) { $server = "$hostName\$instance" } else { $server = $hostName }
    if ($null -ne $portOpt) { $server = "$hostName,$([int]$portOpt)" }

    if ($null -ne $portOpt) { Test-RemoteHost -HostName $hostName -Port ([int]$portOpt) -What 'MSSQL' }
    elseif (-not $instance) { Test-RemoteHost -HostName $hostName -Port 1433 -What 'MSSQL' }
    else {
        Test-RemoteHost -HostName $hostName -Port 0 -What 'MSSQL'
        Write-Log "  Именованный экземпляр '$instance' без Port: порт определяется службой SQL Browser (UDP 1434), TCP-порт не проверяется" WARN
    }

    $sqlEnv = @{}
    $base = @('-S', $server, '-l', '15', '-b', '-f', '65001', '-h', '-1', '-W')
    if (Get-Bool $Job 'UseWindowsAuth' $false) {
        $base += '-E'
        Write-Log "  Аутентификация Windows от имени $env:USERDOMAIN\$env:USERNAME"
    } else {
        $base += @('-U', [string]$Job.User)
        $sqlEnv['SQLCMDPASSWORD'] = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"
    }
    if (Get-Bool $Job 'TrustServerCertificate' $false) { $base += '-C' }

    $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-Q', "SET NOCOUNT ON; SELECT CAST(SERVERPROPERTY('ProductVersion') AS varchar(50)) + ' ' + CAST(SERVERPROPERTY('Edition') AS varchar(100))")) -Environment $sqlEnv -TimeoutSec 60
    Assert-ExternalOk $r 'sqlcmd (вход на сервер)'
    $srvInfo = ($r.StdOut -split "`r?`n" | Where-Object { $_.Trim() } | Select-Object -First 1)
    Write-Log "  Вход выполнен, сервер: $srvInfo" OK
    $isExpress = $srvInfo -match 'Express'

    $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-Q', "SET NOCOUNT ON; SELECT name FROM sys.databases WHERE name <> 'tempdb' AND state_desc = 'ONLINE' AND source_database_id IS NULL ORDER BY name")) -Environment $sqlEnv -TimeoutSec 60
    Assert-ExternalOk $r 'sqlcmd (список баз)'
    $available = @($r.StdOut -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $system = @()
    if (-not (Get-Bool $Job 'IncludeSystem' $false)) { $system = @('master', 'model', 'msdb') }
    $dbs = Select-Databases -Available $available -Job $Job -SystemDbs $system -JobResult $JobResult

    $serverPath = ([string]$Job.ServerBackupPath).TrimEnd('\')
    $sharePath = ([string](Get-Opt $Job 'ShareBackupPath' $serverPath)).TrimEnd('\')
    if (-not (Test-Path -LiteralPath $sharePath -PathType Container)) {
        throw "Папка с бэкапами сервера недоступна с этого компьютера: '$sharePath'. Откройте к ней общий доступ на чтение для $env:USERDOMAIN\$env:USERNAME."
    }
    Write-Log "  Папка бэкапов на сервере: $serverPath, доступ отсюда: $sharePath" OK

    if ($TestOnly) { Write-Log '  Режим проверки: резервное копирование не выполняется'; return }

    $useCompression = Get-Bool $Job 'SqlCompression' $false
    if ($useCompression -and $isExpress) {
        Write-Log '  Редакция Express не поддерживает сжатие бэкапа - SqlCompression отключено' WARN
        $useCompression = $false
    }
    $keepOnServer = Get-Bool $Job 'KeepOnServer' $false
    $isDiffMode = Get-Bool $Job 'Differential' $false
    $diffBase = Get-DiffBase $Job 'MSSQL'
    $baseMap = @{}
    if ($diffBase) {
        foreach ($p in $diffBase.Index.PSObject.Properties) { $baseMap[$p.Name] = [string]$p.Value }
        foreach ($db in $dbs) {
            $ok = $false
            if ($baseMap.ContainsKey($db)) {
                $dbL = $db -replace "'", "''"
                $q = "SET NOCOUNT ON; SELECT TOP 1 mf.physical_device_name FROM msdb.dbo.backupset b JOIN msdb.dbo.backupmediafamily mf ON mf.media_set_id = b.media_set_id WHERE b.database_name = N'$dbL' AND b.type = 'D' AND b.is_copy_only = 0 ORDER BY b.backup_finish_date DESC"
                $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-Q', $q)) -Environment $sqlEnv -TimeoutSec 60
                $last = ($r.StdOut -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -First 1)
                if ($r.ExitCode -eq 0 -and $last -and $last.EndsWith($baseMap[$db], [StringComparison]::OrdinalIgnoreCase)) { $ok = $true }
            }
            if (-not $ok) {
                Write-Log "  [$db] после нашей полной копии на сервере делался другой полный бэкап (или база новая) - сейчас делается полная копия всех баз" WARN
                $diffBase = $null; break
            }
        }
    }
    if ($diffBase) {
        $JobResult.Kind = 'diff'
        $JobResult.BaseStamp = [string]$diffBase.Stamp
    }
    $index = [ordered]@{}
    $JobResult.Index = $index

    foreach ($db in $dbs) {
        $bakSuffix = '.bak'
        if ($diffBase) { $bakSuffix = '_diff.bak' }
        $bakName = Get-UniqueFileName $RunDir ("{0}_{1}" -f (Get-AsciiName $db), $Script:RunStamp) $bakSuffix
        $srvFile = "$serverPath\$bakName"
        $shareFile = Join-Path $sharePath $bakName
        $localFile = Join-Path $RunDir $bakName
        $dbQ = $db -replace '\]', ']]'
        $kick = $false
        if (Get-Bool $Job 'KickUsers' $false) {
            # Выгнать всех: соединения разрываются, вход в базу закрыт до конца
            # копирования. Нужно право изменять базу (например, роль db_owner);
            # при его отсутствии - предупреждение и обычная копия.
            $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-t', '120', '-Q', "SET NOCOUNT ON; ALTER DATABASE [$dbQ] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;")) -Environment $sqlEnv -TimeoutSec 180
            if ($r.ExitCode -eq 0) {
                $kick = $true
                Write-Log "  [$db] все пользователи отключены, вход в базу закрыт до конца копирования" OK
            } else {
                Write-Log "  [$db] не удалось отключить пользователей (нужно право изменять базу, например роль db_owner): $((($r.StdErr + ' ' + $r.StdOut).Trim() -split "`r?`n" | Select-Object -First 2) -join ' '). Копирование продолжается." WARN
            }
        }
        Write-Log "  [$db] BACKUP DATABASE на сервере..."
        try {
            $opts = @('INIT', 'FORMAT', 'CHECKSUM', 'STATS = 25')
            if ($diffBase) { $opts += 'DIFFERENTIAL' }
            elseif (-not $isDiffMode -and (Get-Bool $Job 'CopyOnly' $true)) { $opts += 'COPY_ONLY' }
            if ($useCompression) { $opts += 'COMPRESSION' }
            $pathQ = $srvFile -replace "'", "''"
            $sql = "SET NOCOUNT ON; BACKUP DATABASE [$dbQ] TO DISK = N'$pathQ' WITH $($opts -join ', ');"
            $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-t', '0', '-Q', $sql)) -Environment $sqlEnv -TimeoutSec $timeout
            Assert-ExternalOk $r "BACKUP DATABASE [$db]"
            Write-Log "  [$db] бэкап создан на сервере за $($r.Seconds) с" OK
            if ($kick) {
                $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-t', '120', '-Q', "SET NOCOUNT ON; ALTER DATABASE [$dbQ] SET MULTI_USER;")) -Environment $sqlEnv -TimeoutSec 180
                if ($r.ExitCode -eq 0) {
                    $kick = $false
                    Write-Log "  [$db] вход в базу открыт - пользователи могут подключаться" OK
                } else {
                    Write-Log "  [$db] НЕ СНЯТ закрытый режим входа! Выполните на сервере вручную: ALTER DATABASE [$dbQ] SET MULTI_USER. Ошибка: $((($r.StdErr + ' ' + $r.StdOut).Trim() -split "`r?`n" | Select-Object -First 2) -join ' ')" ERROR
                }
            }

            $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-t', '0', '-Q', "RESTORE VERIFYONLY FROM DISK = N'$pathQ' WITH CHECKSUM;")) -Environment $sqlEnv -TimeoutSec $timeout
            Assert-ExternalOk $r "RESTORE VERIFYONLY [$db]"
            Write-Log "  [$db] RESTORE VERIFYONLY: копия читается, контрольные суммы верны" OK

            if (-not (Test-Path -LiteralPath $shareFile -PathType Leaf)) {
                throw "[$db] файл '$shareFile' не найден. ServerBackupPath и ShareBackupPath должны указывать на одну и ту же папку."
            }
            $srcLen = (Get-Item -LiteralPath $shareFile).Length
            Copy-Item -LiteralPath $shareFile -Destination $localFile -Force
            $len = Test-BackupFile $localFile "[$db]"
            if ($len -ne $srcLen) { throw "[$db] размер копии ($len) не совпадает с исходным файлом ($srcLen)" }
            Write-Log "  [$db] файл скопирован и сверен по размеру: $(Format-Size $len)" OK
            if (-not $keepOnServer) {
                try { Remove-Item -LiteralPath $shareFile -Force; Write-Log "  [$db] временный файл на сервере удалён" DEBUG }
                catch { Write-Log "  [$db] не удалось удалить временный файл на сервере '$shareFile': $($_.Exception.Message)" WARN }
            }
            $JobResult.DbOk.Add($db)
            if ($diffBase) {
                $JobResult.Files.Add([pscustomobject]@{ Name = $db; File = $bakName; BaseFile = $baseMap[$db] })
            } else {
                $JobResult.Files.Add([pscustomobject]@{ Name = $db; File = $bakName })
                $index[$db] = $bakName
            }
        } catch {
            Write-ErrorDetails $_ "  [$db] ошибка резервного копирования базы"
            $JobResult.DbFailed.Add($db)
            Remove-Item -LiteralPath $localFile -Force -ErrorAction SilentlyContinue
        } finally {
            if ($kick) {
                $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-t', '120', '-Q', "SET NOCOUNT ON; ALTER DATABASE [$dbQ] SET MULTI_USER;")) -Environment $sqlEnv -TimeoutSec 180
                if ($r.ExitCode -eq 0) {
                    $kick = $false
                    Write-Log "  [$db] вход в базу открыт - пользователи могут подключаться" OK
                } else {
                    Write-Log "  [$db] НЕ СНЯТ закрытый режим входа! Выполните на сервере вручную: ALTER DATABASE [$dbQ] SET MULTI_USER. Ошибка: $((($r.StdErr + ' ' + $r.StdOut).Trim() -split "`r?`n" | Select-Object -First 2) -join ' ')" ERROR
                }
            }
        }
    }
}

# ---------------------------------------------------------------------------
# Файловые базы (1С, SQLite, Access, DBF...)
# ---------------------------------------------------------------------------
function Invoke-FileJob($Job, [string]$RunDir, $JobResult) {
    $srcRaw = ([string]$Job.SourcePath).Trim().Trim('"')
    $src = $srcRaw.TrimEnd('\', '/')
    try { $src = [System.IO.Path]::GetFullPath($srcRaw).TrimEnd('\', '/') } catch { }
    if ($src -match '^[A-Za-z]:$') { $src += '\' }   # корень диска: 'D:' означал бы текущую папку диска
    $srcPrefix = $src.TrimEnd('\') + '\'
    $include = @(Get-Opt $Job 'Include' @('*'))
    $exclude = @(Get-Opt $Job 'Exclude' @())
    $recurse = Get-Bool $Job 'Recurse' $true
    $verifyHash = Get-Bool $Job 'VerifyHash' $true
    $drive = $null

    $hostName = [string](Get-Opt $Job 'Host' '')
    $shareRoot = $null
    if ($src -match '^\\\\([^\\]+)\\([^\\]+)') {
        if (-not $hostName) { $hostName = $Matches[1] }
        $shareRoot = "\\$($Matches[1])\$($Matches[2])"
    }
    if ($hostName -and -not (Test-LocalHost $hostName)) { Test-RemoteHost -HostName $hostName -Port 445 -What 'общие папки SMB' }

    try {
        $shareUser = [string](Get-Opt $Job 'ShareUser' '')
        if ($shareUser -and $shareRoot) {
            $sp = Resolve-Secret ([string](Get-Opt $Job 'SharePassword' '')) "$($Job.Name).SharePassword"
            $cred = New-Object System.Management.Automation.PSCredential($shareUser, (ConvertTo-SecureString $sp -AsPlainText -Force))
            $drive = 'DBBK' + [guid]::NewGuid().ToString('N').Substring(0, 6)
            try {
                $null = New-PSDrive -Name $drive -PSProvider FileSystem -Root $shareRoot -Credential $cred -Scope Script -ErrorAction Stop
                Write-Log "  Подключена сетевая папка $shareRoot от имени $shareUser" OK
            } catch {
                $drive = $null
                throw "Не удалось подключиться к '$shareRoot' от имени '$shareUser': $($_.Exception.Message)"
            }
        }

        if (-not (Test-Path -LiteralPath $src -PathType Container)) {
            throw "Папка с базой недоступна: '$src'. Проверьте путь, общий доступ и права пользователя $env:USERDOMAIN\$env:USERNAME."
        }
        Write-Log "  Папка доступна: $src" OK

        $all = New-Object System.Collections.Generic.List[object]
        foreach ($pat in $include) {
            $gciErr = $null
            $found = @(Get-ChildItem -LiteralPath $src -Filter $pat -File -Recurse:$recurse -Force -ErrorAction SilentlyContinue -ErrorVariable gciErr)
            foreach ($e in @($gciErr)) { if ($e) { Write-Log "  Нет доступа при обходе: $($e.Exception.Message)" WARN } }
            foreach ($f in $found) { $all.Add($f) }
        }
        $files = @($all | Sort-Object FullName -Unique | Where-Object {
                $n = $_.Name; $keep = $true
                foreach ($e in $exclude) { if ($n -like $e) { $keep = $false } }
                $keep
            })
        if ($files.Count -eq 0) { throw "В '$src' нет файлов по маскам: $($include -join ', ')" }
        $total = ($files | Measure-Object -Property Length -Sum).Sum
        Write-Log "  Найдено файлов: $($files.Count), общий размер: $(Format-Size $total)" OK
        if (-not $TestOnly -and $Script:WorkRoot) {
            $freeW = Get-FreeBytes $Script:WorkRoot
            if ($freeW -ge 0 -and $total -gt 0 -and $freeW -lt ($total * 1.1)) {
                throw "Не хватит места во временной папке ($($Script:WorkRoot)): нужно примерно $(Format-Size ($total * 1.1)), свободно $(Format-Size $freeW)"
            }
        }
        if ($files | Where-Object { $_.Name -like '*.1CD' }) {
            Write-Log '  Обнаружена файловая база 1С. Для согласованной копии в момент бэкапа в базе не должно быть пользователей.' INFO
        }

        if ($TestOnly) { Write-Log '  Режим проверки: копирование не выполняется'; return }

        $diffBase = Get-DiffBase $Job 'File'
        $baseIdx = @{}
        if ($diffBase -and $diffBase.Index) { foreach ($p in $diffBase.Index.PSObject.Properties) { $baseIdx[$p.Name] = [string]$p.Value } }
        $index = [ordered]@{}
        $skipped = 0
        foreach ($f in $files) {
            $rel = $f.FullName.Substring($srcPrefix.Length)
            $sig = '{0}|{1}' -f $f.Length, $f.LastWriteTimeUtc.Ticks
            $index[$rel] = $sig
            if ($diffBase -and $baseIdx.ContainsKey($rel) -and $baseIdx[$rel] -eq $sig) { $skipped++; $JobResult.DbOk.Add($rel); continue }
        }
        if ($diffBase) {
            $JobResult.Kind = 'diff'
            $JobResult.BaseStamp = [string]$diffBase.Stamp
            $JobResult.Deleted = @($baseIdx.Keys | Where-Object { -not $index.Contains($_) } | Sort-Object)
            Write-Log "  Изменилось файлов: $($files.Count - $skipped), без изменений: $skipped, удалено с момента полной копии: $($JobResult.Deleted.Count)" OK
        }
        $JobResult.Index = $index

        foreach ($f in $files) {
            $rel = $f.FullName.Substring($srcPrefix.Length)
            if ($diffBase -and $baseIdx.ContainsKey($rel) -and $baseIdx[$rel] -eq ('{0}|{1}' -f $f.Length, $f.LastWriteTimeUtc.Ticks)) { continue }
            $dest = Join-Path $RunDir $rel
            try {
                $destDir = Split-Path -Path $dest -Parent
                if (-not (Test-Path -LiteralPath $destDir)) { $null = New-Item -ItemType Directory -Path $destDir -Force }
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                Copy-Item -LiteralPath $f.FullName -Destination $dest -Force
                $sw.Stop()
                $srcLen = (Get-Item -LiteralPath $f.FullName).Length
                $dstLen = Test-BackupFile $dest "[$rel]"
                if ($srcLen -ne $dstLen) { throw "[$rel] размер копии ($dstLen) не совпадает с оригиналом ($srcLen) - файл менялся во время копирования" }
                $msg = "  [$rel] скопирован: $(Format-Size $dstLen) за $([Math]::Round($sw.Elapsed.TotalSeconds,1)) с"
                if ($verifyHash) {
                    $h1 = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash
                    $h2 = (Get-FileHash -LiteralPath $dest -Algorithm SHA256).Hash
                    if ($h1 -ne $h2) { throw "[$rel] SHA-256 копии не совпадает с оригиналом - файл изменялся во время копирования (база открыта пользователями?)" }
                    $msg += ', SHA-256 совпадает'
                }
                Write-Log $msg OK
                $JobResult.DbOk.Add($rel)
                $JobResult.Files.Add([pscustomobject]@{ Name = $rel; File = $rel })
            } catch {
                Write-ErrorDetails $_ "  [$rel] ошибка копирования файла"
                $JobResult.DbFailed.Add($rel)
                Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
            }
        }
    } finally {
        if ($drive) { Remove-PSDrive -Name $drive -Scope Script -Force -ErrorAction SilentlyContinue }
    }
}

# ---------------------------------------------------------------------------
# 1С:Предприятие - выгрузка информационной базы в .dt через конфигуратор
# ---------------------------------------------------------------------------
function Read-OneCOut([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return '' }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -eq 0) { return '' }
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        return $strict.GetString($bytes).TrimStart([char]0xFEFF)
    } catch {
        return [System.Text.Encoding]::GetEncoding(1251).GetString($bytes)
    }
}

function Get-OneCConnArgs($Job, [string]$CodeOverride = '') {
    $kind = ([string](Get-Opt $Job 'BaseKind' 'File')).ToLowerInvariant()
    $a = @()
    if ($kind -eq 'server') { $a += @('/S', ('{0}\{1}' -f ([string]$Job.Server).Trim(), ([string]$Job.Ref).Trim())) }
    else { $a += @('/F', ([string]$Job.BasePath).TrimEnd('\')) }
    $user = [string](Get-Opt $Job 'User' '')
    if ($user) {
        $a += @('/N', $user)
        $pass = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"
        if ($pass) { $a += @('/P', $pass) }
    }
    $uc = [string](Get-Opt $Job 'UnlockCode' '')
    if ($CodeOverride) { $uc = $CodeOverride }
    if ($uc) { $a += @('/UC', $uc) }
    return , $a
}

function Invoke-OneCDesigner([string]$Exe, [string[]]$Arguments, [string]$What, [int]$TimeoutSec) {
    $out = Join-Path $Script:WorkRoot ('1c_out_{0}.txt' -f [guid]::NewGuid().ToString('N'))
    try {
        $a = @('DESIGNER') + $Arguments + @('/DisableStartupDialogs', '/DisableStartupMessages', '/Out', $out)
        $r = Invoke-External -FilePath $Exe -Arguments $a -TimeoutSec $TimeoutSec
        $text = (Read-OneCOut $out).Trim()
        $lvl = 'DEBUG'
        if ($r.ExitCode -ne 0) { $lvl = 'ERROR' }
        foreach ($l in ($text -split "`r?`n")) { if ($l.Trim()) { Write-Log "  [1С] $($l.TrimEnd())" $lvl } }
        if ($r.ExitCode -ne 0) {
            Write-Hint $text
            throw "$What : конфигуратор 1С завершился с кодом $($r.ExitCode). $(($text -split "`r?`n" | Select-Object -First 3) -join ' ')"
        }
        return $r
    } finally { Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue }
}

function Test-OneCFileBase([string]$path) {
    # Файловая база 1С: доступность общего пути (SMB) и сам 1Cv8.1CD
    # одинаково проверяются в режиме «копия файла» и в обычной выгрузке.
    if ($path -match '^\\\\([^\\]+)\\' -and -not (Test-LocalHost $Matches[1])) { Test-RemoteHost -HostName $Matches[1] -Port 445 -What 'общие папки SMB' }
    if (-not (Test-Path -LiteralPath $path -PathType Container)) { throw "Папка базы 1С недоступна: '$path'" }
    if (-not (Test-Path -LiteralPath (Join-Path $path '1Cv8.1CD') -PathType Leaf)) { throw "В папке '$path' нет файла 1Cv8.1CD - это не файловая база 1С" }
}

function Invoke-OneCJob($Job, [string]$RunDir, $JobResult) {
    $timeout = [int](Get-Opt $Job 'TimeoutSec' 14400)
    $kind = ([string](Get-Opt $Job 'BaseKind' 'File')).ToLowerInvariant()
    $mode = ([string](Get-Opt $Job 'OneCMode' 'dt')).ToLowerInvariant()
    if ($kind -ne 'server' -and $mode -eq 'copy') {
        $path = ([string]$Job.BasePath).TrimEnd('\')
        Test-OneCFileBase $path
        Write-Log "  Файловая база найдена: $path (режим: копия файла 1Cv8.1CD, платформа 1С не нужна)" OK
        Invoke-OneCFileCopy $Job $path $RunDir $JobResult
        return
    }
    $exe = Get-RequiredTool '1cv8' 'Установите платформу 1С:Предприятие с конфигуратором (нужен 1cv8.exe; тонкого клиента недостаточно). Для файловой базы можно выбрать режим «копия файла 1Cv8.1CD» - он работает без платформы.'
    $label = ''
    if ($kind -eq 'server') {
        $srv = ([string]$Job.Server).Trim()
        $srvHost = ($srv -split '[:,]')[0]
        $srvPort = 1541
        if ($srv -match '[:,](\d+)$') { $srvPort = [int]$Matches[1] }
        if (-not (Test-LocalHost $srvHost)) { Test-RemoteHost -HostName $srvHost -Port $srvPort -What 'сервер 1С' }
        $label = "$srv\$($Job.Ref)"
    } else {
        $path = ([string]$Job.BasePath).TrimEnd('\')
        Test-OneCFileBase $path
        Write-Log "  Файловая база найдена: $path" OK
        $label = $path
    }
    Write-Log "  Платформа 1С: $exe" OK
    if ($TestOnly) { Write-Log '  Режим проверки: выгрузка .dt не выполняется (вход в базу проверяется при выгрузке)'; return }

    $dt = Join-Path $RunDir ('{0}.dt' -f (Get-AsciiName ([string]$Job.Name)))
    $code = ''
    try {
        if ($kind -eq 'server' -and (Get-Bool $Job 'KickUsers' $false)) {
            Write-Log "  [$label] отключение пользователей перед выгрузкой..."
            $code = Lock-OneCSessions $Job $exe
        }
        Write-Log "  [$label] выгрузка информационной базы в .dt (конфигуратор)..."
        $r = Invoke-OneCDesigner -Exe $exe -Arguments ((Get-OneCConnArgs $Job $code) + @('/DumpIB', $dt)) -What 'Выгрузка .dt' -TimeoutSec $timeout
        $len = Test-BackupFile $dt "[$label]"
        Write-Log "  [$label] выгрузка .dt готова: $(Format-Size $len) за $($r.Seconds) с" OK
        $JobResult.DbOk.Add($label)
        $JobResult.Files.Add([pscustomobject]@{ Name = $label; File = [System.IO.Path]::GetFileName($dt) })
    } catch {
        Write-ErrorDetails $_ "  [$label] ошибка выгрузки базы 1С"
        $JobResult.DbFailed.Add($label)
        Remove-Item -LiteralPath $dt -Force -ErrorAction SilentlyContinue
    } finally {
        if ($Script:OneCLock) { Unlock-OneCSessions $Job }
    }
}

# ---------------------------------------------------------------------------
# Архивирование и контрольные суммы
# ---------------------------------------------------------------------------

function New-BackupArchive([string]$SourceDir, [string]$ArchiveBase, [string]$Password) {
    $srcFiles = @(Get-ChildItem -LiteralPath $SourceDir -Recurse -File -Force)
    $srcSize = ($srcFiles | Measure-Object -Property Length -Sum).Sum
    if ($null -eq $srcSize) { $srcSize = 0 }
    if ($Script:Archiver -eq 'rar') {
        $archive = "$ArchiveBase.rar"
        $enc = ''
        if ($Password) { $enc = ' с шифрованием AES-256 (имена файлов тоже скрыты)' }
        Write-Log "  Сжатие WinRAR -> $([System.IO.Path]::GetFileName($archive))$enc"
        if (Test-Path -LiteralPath $archive) { Remove-Item -LiteralPath $archive -Force }
        $a = @('a', '-ma5', '-m3', '-ep1', '-r', '-y', '-idq')
        if ($Password) { $a += "-hp$Password" }
        $a += @($archive, (Join-Path $SourceDir '*'))
        $r = Invoke-External -FilePath $Script:Rar -Arguments $a -TimeoutSec 14400
        Assert-ExternalOk $r 'WinRAR (сжатие)'
        $t = @('t', '-y', '-idq')
        if ($Password) { $t += "-p$Password" } else { $t += '-p-' }
        $t += $archive
        $r = Invoke-External -FilePath $Script:Rar -Arguments $t -TimeoutSec 14400
        Assert-ExternalOk $r 'WinRAR (проверка архива)'
        Write-Log '  Архив проверен (rar t): ошибок нет' OK
    } elseif ($Script:Archiver -eq '7z') {
        $archive = "$ArchiveBase.7z"
        Write-Log "  Сжатие 7-Zip -> $([System.IO.Path]::GetFileName($archive))"
        $a = @('a', '-t7z', '-mx=5', '-mmt=on', '-y', '-bd')
        if ($Password) { $a += @("-p$Password", '-mhe=on') }
        $a += @($archive, (Join-Path $SourceDir '*'))
        $r = Invoke-External -FilePath $Script:SevenZip -Arguments $a -TimeoutSec 14400
        Assert-ExternalOk $r '7-Zip (сжатие)'
        $t = @('t', '-y', '-bd')
        if ($Password) { $t += "-p$Password" }
        $t += $archive
        $r = Invoke-External -FilePath $Script:SevenZip -Arguments $t -TimeoutSec 14400
        Assert-ExternalOk $r '7-Zip (проверка архива)'
        if ($r.StdOut -notmatch 'Everything is Ok') { throw '7-Zip: проверка архива не подтвердила целостность' }
        Write-Log '  Архив проверен (7z t): ошибок нет' OK
    } else {
        $archive = "$ArchiveBase.zip"
        Write-Log "  Сжатие ZIP -> $([System.IO.Path]::GetFileName($archive))"
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        if (Test-Path -LiteralPath $archive) { Remove-Item -LiteralPath $archive -Force }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($SourceDir, $archive, [System.IO.Compression.CompressionLevel]::Optimal, $false)
        $zip = [System.IO.Compression.ZipFile]::OpenRead($archive)
        try {
            $entries = @($zip.Entries | Where-Object { $_.Name })
            if ($entries.Count -ne $srcFiles.Count) { throw "ZIP: в архиве $($entries.Count) файлов, а должно быть $($srcFiles.Count)" }
            # .NET Framework не проверяет CRC32 при чтении ZIP, поэтому сверяем SHA-256 каждого файла с исходным
            [int64]$sum = 0
            $sha = [System.Security.Cryptography.SHA256]::Create()
            try {
                foreach ($e in $entries) {
                    $s = $e.Open()
                    try { $hashArc = [BitConverter]::ToString($sha.ComputeHash($s)).Replace('-', '') } finally { $s.Dispose() }
                    $srcPath = Join-Path $SourceDir ($e.FullName -replace '/', '\')
                    if (-not (Test-Path -LiteralPath $srcPath -PathType Leaf)) { throw "ZIP: в архиве лишний файл '$($e.FullName)'" }
                    $hashSrc = (Get-FileHash -LiteralPath $srcPath -Algorithm SHA256).Hash
                    if ($hashArc -ne $hashSrc) { throw "ZIP: файл '$($e.FullName)' в архиве не совпадает с исходным (SHA-256) - архив повреждён" }
                    $sum += $e.Length
                }
            } finally { $sha.Dispose() }
            if ($sum -ne $srcSize) { throw "ZIP: суммарный размер распакованных данных ($sum) не совпадает с исходным ($srcSize)" }
        } finally { $zip.Dispose() }
        Write-Log "  Архив проверен полной распаковкой: $($entries.Count) файлов, SHA-256 каждого файла совпадает с исходным" OK
        if ($Password) {
            $encFile = "$ArchiveBase.enc"
            Write-Log "  Шифрование AES-256 (встроенное, WinRAR и 7-Zip не найдены) -> $([System.IO.Path]::GetFileName($encFile))"
            Protect-BackupFile $archive $encFile $Password
            Unprotect-BackupFile $encFile $null $Password -CheckOnly
            Remove-Item -LiteralPath $archive -Force
            $archive = $encFile
            Write-Log '  Архив зашифрован, подпись проверена' OK
        }
    }
    $arcLen = (Get-Item -LiteralPath $archive).Length
    $ratio = 0
    if ($srcSize -gt 0) { $ratio = [Math]::Max(0, [Math]::Round(100 - ($arcLen * 100.0 / $srcSize), 0)) }
    Write-Log "  Архив: $(Format-Size $arcLen) (исходно $(Format-Size $srcSize), экономия $ratio%)" OK
    return $archive
}

function New-HashFile([string[]]$Files, [string]$HashPath, [string]$BaseDir = '') {
    # Для набора файлов в подпапках пишем относительный путь: файлы с одинаковым именем в разных папках не путаются
    $prefix = ''
    if ($BaseDir) { $prefix = $BaseDir.TrimEnd('\') + '\' }
    $lines = foreach ($f in $Files) {
        $h = (Get-FileHash -LiteralPath $f -Algorithm SHA256).Hash.ToLowerInvariant()
        $nm = [System.IO.Path]::GetFileName($f)
        if ($prefix -and $f.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { $nm = $f.Substring($prefix.Length) }
        "$h *$nm"
    }
    [System.IO.File]::WriteAllLines($HashPath, [string[]]@($lines), $Script:Utf8NoBom)
    Write-Log "  Контрольные суммы SHA-256 записаны: $([System.IO.Path]::GetFileName($HashPath))" OK
}

# ---------------------------------------------------------------------------
# Очистка старых копий
# ---------------------------------------------------------------------------
# Умное хранение «дед-отец-сын»: последние N дней, по одной копии за N недель, N месяцев и N лет
function Get-GfsKeep([string[]]$Stamps, $Gfs) {
    $keep = New-Object System.Collections.Generic.List[string]
    $dated = @($Stamps | ForEach-Object { $d = Get-StampDate $_; if ($d) { [pscustomobject]@{ S = $_; D = $d } } } | Sort-Object D -Descending)
    $cal = [Globalization.CultureInfo]::InvariantCulture.Calendar
    $rules = @(
        @{ N = [int]$Gfs.Daily;   K = { param($d) $d.ToString('yyyy-MM-dd') } },
        @{ N = [int]$Gfs.Weekly;  K = { param($d) '{0}-W{1}' -f $d.AddDays(3 - (([int]$d.DayOfWeek + 6) % 7)).Year, $cal.GetWeekOfYear($d, [Globalization.CalendarWeekRule]::FirstFourDayWeek, [DayOfWeek]::Monday) } },
        @{ N = [int]$Gfs.Monthly; K = { param($d) $d.ToString('yyyy-MM') } },
        @{ N = [int]$Gfs.Yearly;  K = { param($d) $d.ToString('yyyy') } }
    )
    foreach ($rule in $rules) {
        if ($rule.N -le 0) { continue }
        $seen = @{}
        foreach ($x in $dated) {
            $k = & $rule.K $x.D
            if ($seen.ContainsKey($k)) { continue }
            if ($seen.Count -ge $rule.N) { break }
            $seen[$k] = $true
            if (-not $keep.Contains($x.S)) { $keep.Add($x.S) }
        }
    }
    return $keep.ToArray()
}

# Имена, которые программа сама создаёт для копий. Чужие файлы в папке задания (заметки, ручные архивы)
# и временные папки .partial-* ротация не трогает.
$Script:BackupNameRegex = '^(.+_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}\.(zip|7z|rar|enc|sha256)|\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2})$'

function Remove-OldLocalBackups([string]$Dir, [int]$Days, [int]$MinKeep, [string]$Skip, $Gfs = $null, $Chains = $null, [string]$NameRegex = '') {
    if (($Days -le 0 -and -not $Gfs) -or -not (Test-Path -LiteralPath $Dir)) { return }
    $items = @(Get-ChildItem -LiteralPath $Dir -Force | Where-Object { $null -ne (Get-StampDate $_.Name) -and (-not $NameRegex -or $_.Name -match $NameRegex) })
    # В число «хранимых копий» входят только настоящие копии (архив или папка). Одиночный .sha256 копией не считается.
    $stamps = @($items | Where-Object { $_.Name -notlike '*.sha256' } | ForEach-Object { if ($_.Name -match $Script:StampRegex) { $Matches[1] } })
    $del = @(Select-StampsToDelete -Stamps $stamps -Days $Days -MinKeep $MinKeep -Gfs $Gfs -Skip $Skip -Chains $Chains)
    foreach ($it in $items) {
        $null = $it.Name -match $Script:StampRegex
        if ($del -notcontains $Matches[1]) { continue }
        try {
            Remove-Item -LiteralPath $it.FullName -Recurse -Force
            Write-Log "  Удалена старая копия: $($it.FullName)"
        } catch {
            Write-Log "  Не удалось удалить старую копию '$($it.FullName)': $($_.Exception.Message)" WARN
        }
    }
}

# ---------------------------------------------------------------------------
# Выполнение одного задания
# ---------------------------------------------------------------------------

function Invoke-BackupJob($Job, [int]$Index = 1, [int]$Total = 1) {
    $Script:UsedNames = @{}
    $name = [string]$Job.Name
    $safe = Get-SafeName $name
    $type = [string]$Job._Type
    $res = [pscustomobject]@{
        Name      = $name
        Type      = $type
        Status    = 'OK'
        DbOk      = New-Object System.Collections.Generic.List[string]
        DbFailed  = New-Object System.Collections.Generic.List[string]
        SizeBytes = [int64]0
        Ftp       = '-'
        Copy      = '-'
        Cloud     = '-'
        Seconds   = 0
        Message   = ''
        Files     = New-Object System.Collections.Generic.List[object]
        RawBytes  = [int64]0
        Kind      = 'full'
        BaseStamp = ''
        Deleted   = @()
        Index     = $null
    }
    $Script:Results.Add($res)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $runDir = $null
    Write-Log ('=' * 78)
    Write-Log "ЗАДАНИЕ [$Index/$Total]: $name  (тип: $type, компьютер: $(Get-Opt $Job 'Host' (Get-Opt $Job 'SourcePath' '-')))"
    Write-Log ('=' * 78)
    try {
        if (-not $Script:ForceEnabled -and -not (Get-Bool $Job 'Enabled' $true)) {
            $res.Status = 'SKIPPED'
            Write-Log '  Задание отключено (Enabled = false) - пропуск'
            return
        }
        $jobDir = Join-Path $Script:BackupRoot $safe
        if (-not (Test-Path -LiteralPath $jobDir)) {
            $null = New-Item -ItemType Directory -Path $jobDir -Force
            Write-Log "  Создана папка задания: $jobDir" OK
        }
        Test-WriteAccess $jobDir
        foreach ($pd in @(Get-ChildItem -LiteralPath $jobDir -Directory -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -like ($Script:PartialPrefix + '*') })) {
            Write-Log "  Удалены остатки прерванного запуска: $($pd.Name)" WARN
            Remove-Item -LiteralPath $pd.FullName -Recurse -Force -ErrorAction SilentlyContinue
        }
        Test-FreeSpace $jobDir
        if (-not $TestOnly) { Test-SpaceForecast $name $jobDir }

        # Дампы пишутся во временную папку с латинским путём: mysqldump/pg_dump не умеют
        # работать с кириллицей в пути, если в Windows не русская системная локаль.
        if ([System.IO.Path]::GetPathRoot($Script:WorkRoot) -ne [System.IO.Path]::GetPathRoot($jobDir)) { Test-FreeSpace $Script:WorkRoot }
        $runDir = Join-Path $Script:WorkRoot ('{0}_{1}' -f (Get-AsciiName $name), $Script:RunStamp)
        if (Test-Path -LiteralPath $runDir) { Remove-Item -LiteralPath $runDir -Recurse -Force }
        $null = New-Item -ItemType Directory -Path $runDir -Force

        switch ($type) {
            'MySQL'      { $null = Invoke-MySqlJob      $Job $runDir $res }
            'PostgreSQL' { $null = Invoke-PostgreSqlJob $Job $runDir $res }
            'MSSQL'      { $null = Invoke-MsSqlJob      $Job $runDir $res }
            'File'       { $null = Invoke-FileJob       $Job $runDir $res }
            'OneC'       { $null = Invoke-OneCJob       $Job $runDir $res }
        }

        if ($TestOnly) {
            $res.Status = 'TEST-OK'
            if ($res.DbFailed.Count -gt 0) { $res.Status = 'ERROR' }
            return
        }

        $files = @(Get-ChildItem -LiteralPath $runDir -Recurse -File -Force)
        if ($files.Count -eq 0 -and $res.Kind -ne 'diff') { throw 'Не создано ни одного файла резервной копии' }
        $res.RawBytes = [int64](($files | Measure-Object -Property Length -Sum).Sum)
        # Опись копии: какие базы в каких файлах. Нужна для восстановления.
        $manifest = [ordered]@{
            Version  = $Script:Version
            Job      = $name
            Type     = $type
            Stamp    = $Script:RunStamp
            Computer = $env:COMPUTERNAME
            Source   = [string](Get-Opt $Job 'Host' (Get-Opt $Job 'SourcePath' (Get-Opt $Job 'BasePath' '')))
            Items    = @($res.Files | ForEach-Object {
                    $o = [ordered]@{ Name = $_.Name; File = $_.File }
                    if ($_.PSObject.Properties['BaseFile'] -and $_.BaseFile) { $o['BaseFile'] = $_.BaseFile }
                    $o
                })
            Kind      = $res.Kind
            BaseStamp = $res.BaseStamp
            Deleted   = @($res.Deleted)
        }
        [System.IO.File]::WriteAllText((Join-Path $runDir '_manifest.json'), (ConvertTo-Json -InputObject $manifest -Depth 5), $Script:Utf8NoBom)
        $files = @(Get-ChildItem -LiteralPath $runDir -Recurse -File -Force)

        $upload = New-Object System.Collections.Generic.List[string]
        $remoteSub = $null
        $finalDir = $null
        $archivePassword = Resolve-Secret ([string](Get-Opt $Script:Cfg 'ArchivePassword' '')) 'ArchivePassword'
        # Копия собирается во временной папке рядом с хранилищем и публикуется переименованием только после
        # проверки. Обрыв питания или принудительная остановка оставят только папку .partial-*, которую
        # следующий запуск удалит; в списке копий и в ротации такая папка не участвует.
        $partialDir = Join-Path $jobDir ($Script:PartialPrefix + $Script:RunStamp)
        if (Test-Path -LiteralPath $partialDir) { Remove-Item -LiteralPath $partialDir -Recurse -Force }
        $null = New-Item -ItemType Directory -Path $partialDir -Force
        if (Get-Bool $Script:Cfg 'Compress' $true) {
            $archiveP = New-BackupArchive -SourceDir $runDir -ArchiveBase (Join-Path $partialDir "${safe}_$($Script:RunStamp)") -Password $archivePassword
            $hashFileP = Join-Path $partialDir "${safe}_$($Script:RunStamp).sha256"
            New-HashFile -Files @($archiveP) -HashPath $hashFileP
            $keepDir = $null
            if (Get-Bool $Script:Cfg 'KeepUncompressed' $false) {
                $keepDir = Join-Path $partialDir 'unpacked'
                Copy-Item -LiteralPath $runDir -Destination $keepDir -Recurse -Force
            }
            $archive = Join-Path $jobDir ([System.IO.Path]::GetFileName($archiveP))
            $hashFile = Join-Path $jobDir ([System.IO.Path]::GetFileName($hashFileP))
            if ((Test-Path -LiteralPath $archive) -or (Test-Path -LiteralPath $hashFile)) { throw "Файл назначения уже существует: '$archive'. Существующая копия не перезаписывается." }
            if ($keepDir) {
                $finalDir = Join-Path $jobDir $Script:RunStamp
                if (Test-Path -LiteralPath $finalDir) { throw "Папка назначения уже существует: '$finalDir'" }
                Move-Item -LiteralPath $keepDir -Destination $finalDir
                Write-Log "  Несжатые файлы сохранены в $finalDir (KeepUncompressed = true)" DEBUG
            }
            # Точка фиксации: сначала контрольная сумма, затем сам архив. Пока архива нет, копии как бы нет.
            Move-Item -LiteralPath $hashFileP -Destination $hashFile
            Move-Item -LiteralPath $archiveP -Destination $archive
            $upload.Add($archive); $upload.Add($hashFile)
            $res.SizeBytes = (Get-Item -LiteralPath $archive).Length
            Write-Log "  Копия опубликована: $archive" OK
        } else {
            $hashFileR = Join-Path $runDir '_checksums.sha256'
            New-HashFile -Files ($files | ForEach-Object { $_.FullName }) -HashPath $hashFileR -BaseDir $runDir
            $stageDir = Join-Path $partialDir 'data'
            Copy-Item -LiteralPath $runDir -Destination $stageDir -Recurse -Force
            $copied = @(Get-ChildItem -LiteralPath $stageDir -Recurse -File -Force)
            $srcSum = (@(Get-ChildItem -LiteralPath $runDir -Recurse -File -Force) | Measure-Object -Property Length -Sum).Sum
            $dstSum = ($copied | Measure-Object -Property Length -Sum).Sum
            if ($copied.Count -ne ($files.Count + 1) -or $srcSum -ne $dstSum) {
                throw "Перенос копии в хранилище не удался: файлов $($copied.Count) из $($files.Count + 1), размер $dstSum из $srcSum"
            }
            Get-ArchiveHashCheck $stageDir
            $finalDir = Join-Path $jobDir $Script:RunStamp
            if (Test-Path -LiteralPath $finalDir) { throw "Папка назначения уже существует: '$finalDir'. Существующая копия не перезаписывается." }
            Move-Item -LiteralPath $stageDir -Destination $finalDir
            $copied = @(Get-ChildItem -LiteralPath $finalDir -Recurse -File -Force)
            Write-Log "  Копия перенесена в $finalDir и проверена по SHA-256" OK
            foreach ($f in $copied) { $upload.Add($f.FullName) }
            $res.SizeBytes = $dstSum
            $remoteSub = $Script:RunStamp
        }
        Remove-Item -LiteralPath $partialDir -Recurse -Force -ErrorAction SilentlyContinue

        if ($res.DbFailed.Count -gt 0) { $res.Status = 'PARTIAL' }
        # Ротация (удаление старых копий) разрешена только если ВСЕ базы задания скопированы и проверены.
        # Иначе в старых копиях может лежать последняя исправная копия базы, которая сейчас не копируется.
        $rotate = ($res.Status -eq 'OK' -and $res.DbFailed.Count -eq 0)
        if (-not $rotate) { Write-Log '  Старые копии НЕ удаляются: задание выполнено не полностью (последняя исправная копия проблемной базы должна сохраниться)' WARN }
        $chains = $null
        if (Get-Bool $Job 'Differential' $false) {
            if ($res.Kind -eq 'diff') { Save-Chain $safe $Script:RunStamp $res.BaseStamp }
            elseif ($res.Index -and $res.DbFailed.Count -eq 0) { Save-DiffBase $Job $type $res.Index }
            $chains = Read-Chains $safe
        }

        if ($Script:FtpReady) {
            try {
                $remoteDir = "$($Script:Ftp.RemoteDir)/$(ConvertTo-FtpName $safe)"
                if ($remoteSub) { $remoteDir = "$remoteDir/$remoteSub" }
                New-FtpDirectory $remoteDir
                foreach ($u in $upload) {
                    if (-not $remoteSub) { Send-FtpFile $u $remoteDir }
                    else {
                        $relDir = [System.IO.Path]::GetDirectoryName($u.Substring($finalDir.Length).TrimStart('\', '/'))
                        $target = $remoteDir
                        if ($relDir) { $target = "$remoteDir/" + (($relDir -split '[\\/]' | ForEach-Object { ConvertTo-FtpName $_ }) -join '/'); New-FtpDirectory $target }
                        Send-FtpFile $u $target
                    }
                }
                $res.Ftp = 'OK'
                if (-not $rotate) {
                    Write-Log '  FTP: ротация пропущена (задание выполнено не полностью)' WARN
                } elseif ($Script:Ftp.RetentionDays -gt 0) {
                    $base = "$($Script:Ftp.RemoteDir)/$(ConvertTo-FtpName $safe)"
                    Remove-OldFtpBackups -RemoteDir $base -Days $Script:Ftp.RetentionDays -MinKeep ([int](Get-Opt $Script:Cfg 'MinKeepCount' 3)) -Gfs $Script:Gfs -Skip $Script:RunStamp -Chains $chains
                } elseif ($Script:Gfs) {
                    $base = "$($Script:Ftp.RemoteDir)/$(ConvertTo-FtpName $safe)"
                    Remove-OldFtpBackups -RemoteDir $base -Days 0 -MinKeep ([int](Get-Opt $Script:Cfg 'MinKeepCount' 3)) -Gfs $Script:Gfs -Skip $Script:RunStamp -Chains $chains
                }
            } catch {
                $res.Ftp = 'ОШИБКА'
                Write-ErrorDetails $_ '  Ошибка выгрузки на FTP (локальная копия сохранена)'
            }
        } else {
            $res.Ftp = 'нет'
        }

        if ($Script:CopyReady) {
            try {
                Copy-ToNetwork -Files $upload.ToArray() -Safe $safe -SubDir $remoteSub -BaseDir $finalDir -Chains $chains -Rotate $rotate
                $res.Copy = 'OK'
            } catch {
                $res.Copy = 'ОШИБКА'
                Write-ErrorDetails $_ '  Ошибка дополнительной копии в сетевую папку (локальная копия сохранена)'
            }
        } else { $res.Copy = 'нет' }

        if ($Script:CloudReady) {
            try {
                Send-JobToCloud -Files $upload.ToArray() -Safe $safe -SubDir $remoteSub -BaseDir $finalDir
                $res.Cloud = 'OK'
                if ($rotate) { Remove-OldCloudBackups -Safe $safe -Chains $chains }
                else { Write-Log '  Облако: ротация пропущена (задание выполнено не полностью)' WARN }
            } catch {
                $res.Cloud = 'ОШИБКА'
                Write-ErrorDetails $_ "  Ошибка выгрузки в облако ($(Get-CloudTitle $Script:Cloud.Kind)) - локальная копия сохранена"
            }
        } else { $res.Cloud = 'нет' }

        if ($rotate) {
            Remove-OldLocalBackups -Dir $jobDir -Days ([int](Get-Opt $Script:Cfg 'RetentionDays' 14)) -MinKeep ([int](Get-Opt $Script:Cfg 'MinKeepCount' 3)) -Skip $Script:RunStamp -Gfs $Script:Gfs -Chains $chains -NameRegex $Script:BackupNameRegex
        }
    } catch {
        $res.Status = 'ERROR'
        $res.Message = $_.Exception.Message
        Write-ErrorDetails $_ "Задание '$name' завершилось с ошибкой"
        Write-Log '  Старые копии этого задания НЕ удаляются, так как новая копия не создана' WARN
    } finally {
        $sw.Stop()
        $res.Seconds = [Math]::Round($sw.Elapsed.TotalSeconds, 0)
        if ($runDir -and (Test-Path -LiteralPath $runDir)) {
            Remove-Item -LiteralPath $runDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        if ($res.Status -eq 'OK' -and $res.DbFailed.Count -gt 0) { $res.Status = 'PARTIAL' }
        $lvl = 'OK'
        if ($res.Status -eq 'ERROR') { $lvl = 'ERROR' } elseif ($res.Status -eq 'PARTIAL') { $lvl = 'WARN' }
        Write-Log "  Итог задания: $($res.Status), успешно: $($res.DbOk.Count), с ошибками: $($res.DbFailed.Count), время: $($res.Seconds) с" $lvl
    }
}

# ---------------------------------------------------------------------------
# Дополнительная копия в сетевую папку (или на другой диск)
# ---------------------------------------------------------------------------
function Initialize-CopyTo {
    $c = Get-Opt $Script:Cfg 'CopyTo' $null
    if (-not $c -or -not (Get-Bool $c 'Enabled' $false)) { return }
    $path = ([string]$c.Path).Trim().TrimEnd('\')
    Write-Log "Проверка папки для дополнительной копии: $path ..."
    if ($path -match '^\\\\([^\\]+)\\([^\\]+)') {
        $srvName = $Matches[1]
        $shareRoot = "\\$($Matches[1])\$($Matches[2])"
        if (-not (Test-LocalHost $srvName)) { Test-RemoteHost -HostName $srvName -Port 445 -What 'общие папки SMB' }
        $user = [string](Get-Opt $c 'User' '')
        if ($user) {
            $pw = Resolve-Secret ([string](Get-Opt $c 'Password' '')) 'CopyTo.Password'
            $cred = New-Object System.Management.Automation.PSCredential($user, (ConvertTo-SecureString $pw -AsPlainText -Force))
            $drive = 'DBCP' + [guid]::NewGuid().ToString('N').Substring(0, 6)
            try {
                $null = New-PSDrive -Name $drive -PSProvider FileSystem -Root $shareRoot -Credential $cred -Scope Script -ErrorAction Stop
                $Script:CopyDrive = $drive
                Write-Log "  Подключена сетевая папка $shareRoot от имени $user" OK
            } catch { throw "Не удалось подключиться к '$shareRoot' от имени '$user': $($_.Exception.Message)" }
        }
    }
    if (-not (Test-Path -LiteralPath $path -PathType Container)) {
        try { $null = New-Item -ItemType Directory -Path $path -Force -ErrorAction Stop; Write-Log "  Создана папка $path" OK }
        catch { throw "Папка для дополнительной копии недоступна: '$path'. $($_.Exception.Message)" }
    }
    Test-WriteAccess $path
    Write-Log '  Права на запись есть' OK
    Test-FreeSpace $path
    $Script:CopyTo = [pscustomobject]@{
        Path          = $path
        RetentionDays = [int](Get-Opt $c 'RetentionDays' (Get-Opt $Script:Cfg 'RetentionDays' 14))
    }
    $Script:CopyReady = $true
}

function Copy-ToNetwork([string[]]$Files, [string]$Safe, [string]$SubDir, [string]$BaseDir, $Chains = $null, [bool]$Rotate = $true) {
    $dest = Join-Path $Script:CopyTo.Path $Safe
    if ($SubDir) { $dest = Join-Path $dest $SubDir }
    if (-not (Test-Path -LiteralPath $dest)) { $null = New-Item -ItemType Directory -Path $dest -Force }
    Write-Log "  Дополнительная копия -> $dest"
    foreach ($f in $Files) {
        $target = $dest
        if ($SubDir -and $BaseDir) {
            $rel = [System.IO.Path]::GetDirectoryName($f.Substring($BaseDir.Length).TrimStart('\', '/'))
            if ($rel) { $target = Join-Path $dest $rel; if (-not (Test-Path -LiteralPath $target)) { $null = New-Item -ItemType Directory -Path $target -Force } }
        }
        $out = Join-Path $target ([System.IO.Path]::GetFileName($f))
        Copy-Item -LiteralPath $f -Destination $out -Force
        $l1 = (Get-Item -LiteralPath $f).Length; $l2 = (Get-Item -LiteralPath $out).Length
        if ($l1 -ne $l2) { throw "Размер копии '$out' ($l2) не совпадает с оригиналом ($l1)" }
        $h1 = (Get-FileHash -LiteralPath $f -Algorithm SHA256).Hash
        $h2 = (Get-FileHash -LiteralPath $out -Algorithm SHA256).Hash
        if ($h1 -ne $h2) { throw "Контрольная сумма копии '$out' не совпадает с оригиналом" }
    }
    Write-Log "  Дополнительная копия записана и сверена по SHA-256 (файлов: $($Files.Count))" OK
    $base = Join-Path $Script:CopyTo.Path $Safe
    if ($Rotate) {
        Remove-OldLocalBackups -Dir $base -Days $Script:CopyTo.RetentionDays -MinKeep ([int](Get-Opt $Script:Cfg 'MinKeepCount' 3)) -Skip $Script:RunStamp -Gfs $Script:Gfs -Chains $Chains -NameRegex $Script:BackupNameRegex
    } else { Write-Log '  Вторая копия: ротация пропущена (задание выполнено не полностью)' WARN }
}

# ---------------------------------------------------------------------------
# Состояние: когда каждое задание последний раз прошло успешно
# ---------------------------------------------------------------------------

function Get-StatePath([string]$LogDir) { return (Join-Path $LogDir '_state.json') }

function Read-State([string]$LogDir) {
    $p = Get-StatePath $LogDir
    $h = @{}
    if (Test-Path -LiteralPath $p) {
        try {
            $o = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($pr in $o.PSObject.Properties) { $h[$pr.Name] = $pr.Value }
        } catch { }
    }
    return $h
}

function Save-State {
    if ($TestOnly -or $FtpOnly -or -not $Script:LogDir) { return }
    try {
        $st = Read-State $Script:LogDir
        $now = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        foreach ($r in $Script:Results) {
            if ($r.Status -eq 'SKIPPED') { continue }
            $prev = $st[$r.Name]
            $last = ''
            if ($prev -and $prev.PSObject.Properties['LastSuccess']) { $last = [string]$prev.LastSuccess }
            if ($r.Status -eq 'OK' -or $r.Status -eq 'PARTIAL') { $last = $now }
            $o = [ordered]@{ LastRun = $now; LastStatus = $r.Status; LastSuccess = $last; LastSize = [int64]0; LastRaw = [int64]0 }
            if ($prev -and $prev.PSObject.Properties['LastSize']) { $o.LastSize = [int64]$prev.LastSize; $o.LastRaw = [int64]$prev.LastRaw }
            if (($r.Status -eq 'OK' -or $r.Status -eq 'PARTIAL') -and $r.SizeBytes -gt 0 -and $r.PSObject.Properties['Kind'] -and $r.Kind -ne 'diff') { $o.LastSize = [int64]$r.SizeBytes; $o.LastRaw = [int64]$r.RawBytes }
            $st[$r.Name] = $o
        }
        Write-FileAtomic (Get-StatePath $Script:LogDir) (ConvertTo-Json -InputObject $st -Depth 4)
    } catch { Write-Log "Не удалось сохранить файл состояния: $($_.Exception.Message)" WARN }
}

# ---------------------------------------------------------------------------
# Уведомления: Telegram и электронная почта
# ---------------------------------------------------------------------------
function Get-NotifyConfig {
    $n = Get-Opt $Script:Cfg 'Notify' $null
    $tg = Get-Opt $n 'Telegram' $null
    $em = Get-Opt $n 'Email' $null
    return [pscustomobject]@{
        When       = ([string](Get-Opt $n 'When' 'always')).ToLowerInvariant()
        StaleHours = [int](Get-Opt $n 'StaleHours' 36)
        Telegram   = $tg
        TgOn       = ($tg -and (Get-Bool $tg 'Enabled' $false))
        Email      = $em
        EmailOn    = ($em -and (Get-Bool $em 'Enabled' $false))
    }
}

function Send-Telegram($Tg, [string]$Text) {
    $token = Resolve-Secret ([string](Get-Opt $Tg 'BotToken' '')) 'Notify.Telegram.BotToken'
    $chat = [string](Get-Opt $Tg 'ChatId' '')
    if (-not $token -or -not $chat) { throw 'Telegram: не заданы токен бота или номер чата' }
    $api = ([string](Get-Opt $Tg 'ApiUrl' 'https://api.telegram.org')).TrimEnd('/')
    try { [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12 } catch { }
    if ($Text.Length -gt 3900) { $Text = $Text.Substring(0, 3900) + "`n..." }
    $body = ConvertTo-Json -InputObject ([ordered]@{ chat_id = $chat; text = $Text; disable_web_page_preview = $true }) -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)
    try {
        $resp = Invoke-RestMethod -Uri "$api/bot$token/sendMessage" -Method Post -ContentType 'application/json; charset=utf-8' -Body $bytes -TimeoutSec 30 -UseBasicParsing
    } catch {
        $detail = $_.Exception.Message
        try {
            $sr = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
            $detail += ' ' + $sr.ReadToEnd()
        } catch { }
        throw "Telegram: сообщение не отправлено: $detail"
    }
    if ($resp -and $resp.PSObject.Properties['ok'] -and -not $resp.ok) { throw "Telegram: сервер ответил ошибкой: $($resp.description)" }
}

function Send-Email($Em, [string]$Subject, [string]$Text, [string[]]$Attach = @()) {
    $srv = [string](Get-Opt $Em 'SmtpServer' '')
    $to = @(Get-Opt $Em 'To' @()) | ForEach-Object { "$_" -split '[,;]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ }
    $from = [string](Get-Opt $Em 'From' (Get-Opt $Em 'User' ''))
    if (-not $srv -or @($to).Count -eq 0 -or -not $from) { throw 'Почта: не заданы SMTP-сервер, отправитель или получатели' }
    $client = New-Object System.Net.Mail.SmtpClient($srv, [int](Get-Opt $Em 'Port' 587))
    $client.EnableSsl = Get-Bool $Em 'UseSsl' $true
    $client.Timeout = 60000
    $user = [string](Get-Opt $Em 'User' '')
    if ($user) {
        $pw = Resolve-Secret ([string](Get-Opt $Em 'Password' '')) 'Notify.Email.Password'
        $client.Credentials = New-Object System.Net.NetworkCredential($user, $pw)
    }
    $msg = New-Object System.Net.Mail.MailMessage
    try {
        $msg.From = New-Object System.Net.Mail.MailAddress($from)
        foreach ($t in $to) { $msg.To.Add($t) }
        $msg.Subject = $Subject
        $msg.SubjectEncoding = [System.Text.Encoding]::UTF8
        $msg.Body = $Text
        $msg.BodyEncoding = [System.Text.Encoding]::UTF8
        foreach ($a in $Attach) { if ($a -and (Test-Path -LiteralPath $a)) { $msg.Attachments.Add((New-Object System.Net.Mail.Attachment($a))) } }
        try { $client.Send($msg) }
        catch {
            $e = $_.Exception; $m = $e.Message
            while ($e.InnerException) { $e = $e.InnerException; $m += ' | ' + $e.Message }
            throw "Почта: письмо не отправлено через ${srv}: $m"
        }
    } finally { $msg.Dispose(); $client.Dispose() }
}

function Send-Notification([string]$Subject, [string]$Text, [string[]]$Attach = @()) {
    $nc = Get-NotifyConfig
    $sent = 0; $failed = 0
    if ($nc.TgOn) {
        try { Send-Telegram $nc.Telegram ("$Subject`n`n$Text"); Write-Log 'Уведомление отправлено в Telegram' OK; $sent++ }
        catch { $failed++; Write-Log $_.Exception.Message ERROR; Write-Hint $_.Exception.Message }
    }
    if ($nc.EmailOn) {
        try { Send-Email $nc.Email $Subject $Text $Attach; Write-Log 'Уведомление отправлено на почту' OK; $sent++ }
        catch { $failed++; Write-Log $_.Exception.Message ERROR; Write-Hint $_.Exception.Message }
    }
    return [pscustomobject]@{ Sent = $sent; Failed = $failed; Configured = [int]$nc.TgOn + [int]$nc.EmailOn }
}

function Get-StatusRu([string]$s) {
    switch ($s) {
        'OK' { 'успешно' } 'TEST-OK' { 'проверка пройдена' } 'PARTIAL' { 'частично' }
        'SKIPPED' { 'пропущено' } default { 'ОШИБКА' }
    }
}

function Send-RunReport {
    if ($Script:Mode -ne 'backup' -or $FtpOnly) { return }
    $nc = Get-NotifyConfig
    if (-not $nc.TgOn -and -not $nc.EmailOn) { return }
    if ($nc.When -eq 'problems' -and $Script:ExitCode -eq 0 -and $Script:ReportNotes.Count -eq 0) { Write-Log 'Уведомление не отправляется: всё успешно, а включены уведомления только о проблемах' DEBUG; return }
    $head = switch ($Script:ExitCode) { 0 { 'Бэкап: всё успешно' } 1 { 'Бэкап: есть предупреждения' } 2 { 'Бэкап: ЕСТЬ ОШИБКИ' } default { 'Бэкап: КРИТИЧЕСКАЯ ОШИБКА' } }
    if ($TestOnly) { $head = $head -replace '^Бэкап', 'Проверка' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("Компьютер: $env:COMPUTERNAME, $(Get-Date -Format 'dd.MM.yyyy HH:mm')")
    [void]$sb.AppendLine('')
    foreach ($r in $Script:Results) {
        if ($r.Status -eq 'SKIPPED') { continue }
        $line = "$($r.Name): $(Get-StatusRu $r.Status)"
        if ($r.SizeBytes -gt 0) { $line += ", $(Format-Size $r.SizeBytes)" }
        if ($r.Ftp -ne '-' -and $r.Ftp -ne 'нет') { $line += ", FTP: $($r.Ftp)" }
        if ($r.Copy -ne '-' -and $r.Copy -ne 'нет') { $line += ", сеть: $($r.Copy)" }
        if ($r.PSObject.Properties['Cloud'] -and $r.Cloud -ne '-' -and $r.Cloud -ne 'нет') { $line += ", облако: $($r.Cloud)" }
        if ($r.PSObject.Properties['Kind'] -and $r.Kind -eq 'diff') { $line += ' (только изменения)' }
        [void]$sb.AppendLine($line)
        if ($r.DbFailed.Count -gt 0) { [void]$sb.AppendLine("  не скопировано: $($r.DbFailed -join ', ')") }
        if ($r.Message) { [void]$sb.AppendLine("  причина: $($r.Message)") }
    }
    if ($Script:ErrLogFile -and (Test-Path -LiteralPath $Script:ErrLogFile) -and $Script:ExitCode -ge 1) {
        $errs = @(Get-Content -LiteralPath $Script:ErrLogFile -Encoding UTF8 | Where-Object { $_ -match '\[ERROR\]' -and $_ -notmatch 'Тип исключения|Строка скрипта|Внутренняя ошибка|Завершено за|Итог задания|успешно: \d|\] \s*причина: |завершилось с ошибкой\s*$' } | Select-Object -First 12)
        if ($errs.Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('Первые ошибки:')
            foreach ($e in $errs) { [void]$sb.AppendLine(($e -replace '^\S+ \S+ \[ERROR\]\s*', '- ' -replace '^- (Сообщение|Возможная причина)\s*:\s*', '- ')) }
        }
    }
    if ($Script:ReportNotes.Count -gt 0) {
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('Внимание:')
        foreach ($n in $Script:ReportNotes) { [void]$sb.AppendLine("- $n") }
    }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("Подробный лог: $($Script:LogFile)")
    $attach = @()
    if ($Script:ExitCode -ge 1 -and $Script:ErrLogFile -and (Test-Path -LiteralPath $Script:ErrLogFile)) {
        $snap = Join-Path ([System.IO.Path]::GetTempPath()) ("errors_{0}.log" -f $Script:RunStamp)
        Copy-Item -LiteralPath $Script:ErrLogFile -Destination $snap -Force
        $attach = @($snap)
    }
    try { [void](Send-Notification $head $sb.ToString() $attach) }
    finally { foreach ($a in $attach) { Remove-Item -LiteralPath $a -Force -ErrorAction SilentlyContinue } }
}

function Get-StorageLogDir {
    return (Join-Path (Get-ConfiguredBackupRoot) 'Логи')
}

function Invoke-StaleCheck {
    $nc = Get-NotifyConfig
    $logDir = Get-StorageLogDir
    $st = Read-State $logDir
    $limit = (Get-Date).AddHours(-$nc.StaleHours)
    $stale = New-Object System.Collections.Generic.List[string]
    foreach ($j in @($Script:Cfg.Jobs)) {
        if (-not (Get-Bool $j 'Enabled' $true)) { continue }
        $n = [string]$j.Name
        $s = $st[$n]
        $last = $null
        if ($s -and $s.PSObject.Properties['LastSuccess'] -and $s.LastSuccess) {
            try { $last = [datetime]::ParseExact([string]$s.LastSuccess, 'yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) } catch { }
        }
        if ($null -eq $last) { $stale.Add("${n}: успешных копий ещё не было"); continue }
        if ($last -lt $limit) { $stale.Add("${n}: последняя успешная копия $($last.ToString('dd.MM.yyyy HH:mm')) ($([int]((Get-Date) - $last).TotalHours) ч назад)") }
    }
    if ($stale.Count -eq 0) { Write-Log "Все задания имеют свежие копии (не старше $($nc.StaleHours) ч)" OK; return 0 }
    foreach ($s in $stale) { Write-Log $s WARN }
    $text = "Компьютер: $env:COMPUTERNAME`nНет свежих копий дольше $($nc.StaleHours) ч:`n`n- " + ($stale -join "`n- ") + "`n`nПроверьте, работает ли задача в Планировщике и включён ли компьютер."
    $r = Send-Notification 'ВНИМАНИЕ: резервные копии давно не создавались' $text
    if ($r.Configured -eq 0) { Write-Log 'Уведомления не настроены (Notify): сообщить некуда' WARN }
    return 1
}

# ---------------------------------------------------------------------------
# Восстановление из резервной копии
# ---------------------------------------------------------------------------

function Get-ArchiveHashCheck([string]$Archive) {
    if (Test-Path -LiteralPath $Archive -PathType Container) {
        $hf = Join-Path $Archive '_checksums.sha256'
        if (-not (Test-Path -LiteralPath $hf)) { Write-Log '  Файл контрольных сумм не найден - проверка целостности пропущена' WARN; return }
        $bad = 0
        foreach ($line in (Get-Content -LiteralPath $hf -Encoding UTF8)) {
            if ($line -notmatch '^([0-9a-fA-F]{64}) \*(.+)$') { continue }
            $want = $Matches[1].ToUpperInvariant(); $relName = $Matches[2]
            $target = $null
            if (Test-SafeRelPath $relName) {
                $cand = Join-Path $Archive $relName
                if (Test-Path -LiteralPath $cand -PathType Leaf) { $target = $cand }
            }
            if (-not $target -and $relName -notmatch '[\\/]') {
                # копии старых версий: в файле контрольных сумм только имя файла
                $f = @(Get-ChildItem -LiteralPath $Archive -Recurse -File -Force | Where-Object { $_.Name -eq $relName } | Select-Object -First 1)
                if ($f.Count -gt 0) { $target = $f[0].FullName }
            }
            if (-not $target -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $want) { $bad++ }
        }
        if ($bad -gt 0) { throw "Копия повреждена: у $bad файл(ов) не совпадает контрольная сумма" }
        Write-Log '  Контрольные суммы файлов совпадают' OK
        return
    }
    $hf = [System.IO.Path]::ChangeExtension($Archive, '.sha256')
    if (-not (Test-Path -LiteralPath $hf)) { Write-Log "  Нет файла $([System.IO.Path]::GetFileName($hf)) - целостность архива хэшем НЕ подтверждена (при распаковке 7-Zip и WinRAR проверяют CRC, встроенный ZIP - нет)" WARN; return }
    $line = @(Get-Content -LiteralPath $hf -Encoding UTF8 | Where-Object { $_ -match '^[0-9a-fA-F]{64}' } | Select-Object -First 1)
    if ($line.Count -eq 0) { Write-Log '  Файл контрольной суммы пуст - проверка пропущена' WARN; return }
    $expected = $line[0].Substring(0, 64).ToUpperInvariant()
    $actual = (Get-FileHash -LiteralPath $Archive -Algorithm SHA256).Hash
    if ($expected -ne $actual) { throw "Архив повреждён: контрольная сумма SHA-256 не совпадает с записанной при создании копии" }
    Write-Log '  Контрольная сумма архива совпадает - архив не повреждён' OK
}

function Expand-BackupArchive([string]$Archive, [string]$Dest, [switch]$ManifestOnly) {
    if (Test-Path -LiteralPath $Archive -PathType Container) {
        if ($ManifestOnly) { $m = Join-Path $Archive '_manifest.json'; if (Test-Path -LiteralPath $m) { Copy-Item -LiteralPath $m -Destination $Dest } }
        else { Copy-Item -Path (Join-Path $Archive '*') -Destination $Dest -Recurse -Force }
        return
    }
    $ext = [System.IO.Path]::GetExtension($Archive).ToLowerInvariant()
    if ($ext -eq '.enc') {
        $pw = Resolve-Secret ([string](Get-Opt $Script:Cfg 'ArchivePassword' '')) 'ArchivePassword'
        $wd = $Script:WorkRoot
        if (-not $wd) { $wd = [System.IO.Path]::GetTempPath() }
        $tz = Join-Path $wd ('dec_{0}.zip' -f [guid]::NewGuid().ToString('N'))
        try {
            Unprotect-BackupFile $Archive $tz $pw
            if ($ManifestOnly) { Expand-BackupArchive $tz $Dest -ManifestOnly } else { Expand-BackupArchive $tz $Dest }
        } finally { Remove-Item -LiteralPath $tz -Force -ErrorAction SilentlyContinue }
        return
    }
    if ($ext -eq '.rar') {
        $rar = Find-Tool 'rar'
        if (-not $rar) { $rar = Find-Tool 'unrar' }
        if ($rar) {
            $pw = Resolve-Secret ([string](Get-Opt $Script:Cfg 'ArchivePassword' '')) 'ArchivePassword'
            $a = @('x', '-y', '-o+', '-idq')
            if ($pw) { $a += "-p$pw" } else { $a += '-p-' }
            $a += $Archive
            if ($ManifestOnly) { $a += '_manifest.json' }
            $a += ($Dest.TrimEnd('\') + '\')
            $r = Invoke-External -FilePath $rar -Arguments $a -TimeoutSec 14400
            if ($r.ExitCode -eq 11 -or ($r.StdErr + $r.StdOut) -match 'password is incorrect|Incorrect password|wrong password') {
                throw 'Архив зашифрован другим паролем: укажите верный пароль архива в разделе «Папка и хранение копий»'
            }
            if ($ManifestOnly -and $r.ExitCode -ne 0 -and -not (Test-Path -LiteralPath (Join-Path $Dest '_manifest.json'))) { $r = [pscustomobject]@{ ExitCode = 0; StdOut = ''; StdErr = '' } }
            Assert-ExternalOk $r 'WinRAR (распаковка)'
            if ($ManifestOnly -and -not (Test-Path -LiteralPath (Join-Path $Dest '_manifest.json'))) {
                $l = @('lb')
                if ($pw) { $l += "-p$pw" } else { $l += '-p-' }
                $l += $Archive
                $r = Invoke-External -FilePath $rar -Arguments $l -TimeoutSec 600
                $names = @($r.StdOut -split "`r?`n" | Where-Object { $_.Trim() })
                [System.IO.File]::WriteAllLines((Join-Path $Dest '_list.txt'), [string[]]$names, $Script:Utf8NoBom)
            }
            return
        }
        if (-not (Find-Tool '7z')) { throw 'Для распаковки .rar нужен WinRAR (https://www.win-rar.com) или 7-Zip' }
        $ext = '.7z'
    }
    if ($ext -eq '.zip') {
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        if ($ManifestOnly) {
            $z = [System.IO.Compression.ZipFile]::OpenRead($Archive)
            try {
                $e = $z.GetEntry('_manifest.json')
                if ($e) { [System.IO.Compression.ZipFileExtensions]::ExtractToFile($e, (Join-Path $Dest '_manifest.json'), $true) }
                else {
                    $names = @($z.Entries | Where-Object { $_.Name } | ForEach-Object { $_.FullName })
                    [System.IO.File]::WriteAllLines((Join-Path $Dest '_list.txt'), [string[]]$names, $Script:Utf8NoBom)
                }
            } finally { $z.Dispose() }
        } else {
            # Распаковка с заменой файлов (нужно для копий «только изменения» поверх полной)
            $z = [System.IO.Compression.ZipFile]::OpenRead($Archive)
            try {
                $sep = [System.IO.Path]::DirectorySeparatorChar
                $destFull = [System.IO.Path]::GetFullPath($Dest).TrimEnd($sep) + $sep
                foreach ($e in $z.Entries) {
                    $t = [System.IO.Path]::GetFullPath((Join-Path $Dest $e.FullName))
                    if (-not $t.StartsWith($destFull, [StringComparison]::OrdinalIgnoreCase)) { throw "Подозрительный путь в архиве: $($e.FullName)" }
                    if (-not $e.Name) { $null = New-Item -ItemType Directory -Path $t -Force; continue }
                    $pd = Split-Path -Path $t -Parent
                    if (-not (Test-Path -LiteralPath $pd)) { $null = New-Item -ItemType Directory -Path $pd -Force }
                    [System.IO.Compression.ZipFileExtensions]::ExtractToFile($e, $t, $true)
                }
            } finally { $z.Dispose() }
        }
        return
    }
    if ($ext -eq '.7z') {
        $7z = Find-Tool '7z'
        if (-not $7z) { throw 'Для распаковки .7z нужен 7-Zip. Установите его (https://www.7-zip.org).' }
        $pw = Resolve-Secret ([string](Get-Opt $Script:Cfg 'ArchivePassword' '')) 'ArchivePassword'
        $a = @('x', '-y', '-bd', "-o$Dest")
        if ($pw) { $a += "-p$pw" } else { $a += '-p' }
        $a += $Archive
        if ($ManifestOnly) { $a += '_manifest.json' }
        $r = Invoke-External -FilePath $7z -Arguments $a -TimeoutSec 14400
        if ($r.ExitCode -ne 0 -and ($r.StdErr + $r.StdOut) -match 'Wrong password|Неверный пароль|Cannot open encrypted') {
            throw 'Архив зашифрован другим паролем: укажите верный пароль архива в настройках (ArchivePassword)'
        }
        Assert-ExternalOk $r '7-Zip (распаковка)'
        if ($ManifestOnly -and -not (Test-Path -LiteralPath (Join-Path $Dest '_manifest.json'))) {
            $l = @('l', '-slt', '-ba')
            if ($pw) { $l += "-p$pw" } else { $l += '-p' }
            $l += $Archive
            $r = Invoke-External -FilePath $7z -Arguments $l -TimeoutSec 600
            $names = @($r.StdOut -split "`r?`n" | Where-Object { $_ -match '^Path = ' } | ForEach-Object { $_.Substring(7) })
            [System.IO.File]::WriteAllLines((Join-Path $Dest '_list.txt'), [string[]]$names, $Script:Utf8NoBom)
        }
        return
    }
    throw "Неизвестный формат копии: '$Archive' (ожидается .rar, .7z, .zip, .enc или папка копии)"
}

function Get-TypeByFile([string]$f) {
    switch -Regex ($f) {
        '\.sql$'  { if ($f -match '_globals_roles') { return 'PostgreSQL' } return 'MySQL' }
        '\.dump$' { return 'PostgreSQL' }
        '\.bak$'  { return 'MSSQL' }
        '\.dt$'   { return 'OneC' }
        default   { return 'File' }
    }
}

function Get-BackupManifest([string]$Dir) {
    $mf = Join-Path $Dir '_manifest.json'
    if (Test-Path -LiteralPath $mf) {
        $m = Get-Content -LiteralPath $mf -Raw -Encoding UTF8 | ConvertFrom-Json
        $kind = 'full'; if ($m.PSObject.Properties['Kind'] -and $m.Kind) { $kind = [string]$m.Kind }
        $bs = ''; if ($m.PSObject.Properties['BaseStamp']) { $bs = [string]$m.BaseStamp }
        $del = @(); if ($m.PSObject.Properties['Deleted']) { $del = @($m.Deleted | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
        # Опись приходит из архива, который мог лежать на сетевой папке/FTP/в облаке: считаем её недоверенной.
        $stampOk = [string]$m.Stamp
        if ($stampOk -and $stampOk -notmatch ('^' + $Script:StampRegex + '$')) { throw "Опись копии повреждена или подменена: некорректная метка времени '$stampOk'" }
        if ($bs -and $bs -notmatch ('^' + $Script:StampRegex + '$')) { throw "Опись копии повреждена или подменена: некорректная метка основы '$bs'" }
        $itemsOut = @($m.Items | ForEach-Object {
                $bf = ''; if ($_.PSObject.Properties['BaseFile']) { $bf = [string]$_.BaseFile }
                if (-not (Test-SafeRelPath ([string]$_.File)) -or ($bf -and -not (Test-SafeRelPath $bf))) { throw "Опись копии содержит небезопасный путь '$($_.File)'. Восстановление остановлено." }
                [pscustomobject]@{ Name = [string]$_.Name; File = [string]$_.File; BaseFile = $bf } })
        $delOk = @($del | Where-Object { Test-SafeRelPath $_ })
        if ($delOk.Count -ne $del.Count) { Write-Log '  В описи копии есть небезопасные пути в списке удалённых файлов - они проигнорированы' WARN }
        return [pscustomobject]@{ Job = [string]$m.Job; Type = [string]$m.Type; Stamp = $stampOk; Kind = $kind; BaseStamp = $bs; Deleted = $delOk; Items = $itemsOut }
    }
    # Старая копия без описи: определяем по файлам
    $names = @()
    $lf = Join-Path $Dir '_list.txt'
    if (Test-Path -LiteralPath $lf) { $names = @(Get-Content -LiteralPath $lf -Encoding UTF8 | Where-Object { $_ }) }
    else { $names = @(Get-ChildItem -LiteralPath $Dir -Recurse -File -Force | ForEach-Object { $_.FullName.Substring($Dir.Length).TrimStart('\', '/') }) }
    $names = @($names | Where-Object { $_ -notmatch '^(_checksums\.sha256|_list\.txt)$' })
    $types = @($names | Where-Object { $_ -notmatch '_globals_roles' } | ForEach-Object { Get-TypeByFile $_ } | Sort-Object -Unique)
    $type = 'File'
    if ($types.Count -eq 1) { $type = $types[0] }
    $items = @($names | Where-Object { $_ -notmatch '_globals_roles' } | ForEach-Object {
            $n = [System.IO.Path]::GetFileNameWithoutExtension($_)
            if ($type -eq 'MSSQL') { $n = $n -replace '_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$', '' }
            if ($type -eq 'File') { $n = $_ }
            [pscustomobject]@{ Name = $n; File = $_ }
        })
    return [pscustomobject]@{ Job = ''; Type = $type; Stamp = ''; Kind = 'full'; BaseStamp = ''; Deleted = @(); Items = $items }
}

function Get-RestoreName([string]$Name, [int]$Count) {
    if ($RestoreVerify) {
        $n = 'verify_' + (Get-AsciiName $Name) + '_' + (Get-Random -Minimum 10000 -Maximum 99999)
        if ($n.Length -gt 60) { $n = $n.Substring(0, 60) }
        return $n
    }
    if ($RestoreTarget -and $Count -eq 1) { return $RestoreTarget }
    if ($RestoreOverwrite) { return $Name }
    $suffix = $RestoreSuffix
    if (-not $suffix) { $suffix = '_restored_' + (Get-Date -Format 'yyyyMMdd_HHmm') }
    $n = $Name + $suffix
    if ($n.Length -gt 63) { $n = $n.Substring(0, 63) }
    return $n
}

function Restore-MySql($Job, [string]$Dir, $Items, $Res) {
    $mysql = Get-RequiredTool 'mysql' 'Установите клиент MySQL/MariaDB (mysql.exe).'
    $mysqlClientVer = Get-MySqlClientVer $mysql
    $port = [int](Get-Opt $Job 'Port' 3306)
    $hostName = [string]$Job.Host
    $timeout = [int](Get-Opt $Job 'TimeoutSec' 14400)
    Test-RemoteHost -HostName $hostName -Port $port -What 'MySQL'
    $pass = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"
    $q = { param($v) '"' + (([string]$v) -replace '\\', '\\' -replace '"', '\"') + '"' }
    $cnfText = "[client]`r`nhost=$hostName`r`nport=$port`r`nuser=$(& $q (Get-Opt $Job 'RestoreUser' $Job.User))`r`npassword=$(& $q (Resolve-Secret ([string](Get-Opt $Job 'RestorePassword' $pass)) 'RestorePassword'))`r`n"
    if (Get-Bool $Job 'UseSsl' $false) { $cnfText += Get-MySqlTlsOptionLine $mysqlClientVer }
    $cnf = Join-Path $Script:WorkRoot ("dbbk_{0}.cnf" -f [guid]::NewGuid().ToString('N'))
    [System.IO.File]::WriteAllText($cnf, $cnfText, $Script:Utf8NoBom)
    $sqlFiles = New-Object System.Collections.Generic.List[string]
    # SQL передаётся через файл: так имена баз на кириллице не искажаются в командной строке
    $runSql = {
        param([string]$Sql, [string]$What, [int]$To = 120)
        $f = Join-Path $Script:WorkRoot ("q_{0}.sql" -f [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText($f, $Sql, $Script:Utf8NoBom)
        $sqlFiles.Add($f)
        $r = Invoke-External -FilePath $mysql -Arguments @("--defaults-extra-file=$cnf", '--default-character-set=utf8mb4', '-N', '-B', '-e', "source $($f -replace '\\','/')") -TimeoutSec $To
        Assert-ExternalOk $r $What
        return $r.StdOut.Trim()
    }
    try {
        $v = & $runSql 'SELECT VERSION();' 'mysql (вход на сервер)'
        Write-Log "  Вход выполнен, версия сервера: $v" OK
        # Загрузка дампа в базу с указанным именем (создаёт её). Из дампа убираются только CREATE DATABASE и USE
        # исходной базы, строки не пересобираются заново: переводы строк внутри процедур и значений не меняются.
        $loadDump = {
            param([string]$File, [string]$SrcName, [string]$DbName)
            $dq = $DbName -replace '`', '``'
            [void](& $runSql "CREATE DATABASE ``$dq`` CHARACTER SET utf8mb4;" 'mysql (создание базы)')
            $filtered = Join-Path $Script:WorkRoot ("restore_{0}.sql" -f [guid]::NewGuid().ToString('N'))
            $sqlFiles.Add($filtered)
            $srcEsc = [regex]::Escape($SrcName)
            $reader = New-Object System.IO.StreamReader($File, [System.Text.Encoding]::UTF8)
            $writer = New-Object System.IO.StreamWriter($filtered, $false, $Script:Utf8NoBom)
            $writer.NewLine = "`n"
            try {
                $writer.WriteLine("USE ``$dq``;")
                while ($null -ne ($line = $reader.ReadLine())) {
                    if ($line -match ('^CREATE DATABASE (/\*![0-9]+ IF NOT EXISTS\*/ )?`' + $srcEsc + '`') -or $line -match ('^USE `' + $srcEsc + '`;\s*$')) { continue }
                    $writer.WriteLine($line)
                }
            } finally { $reader.Dispose(); $writer.Dispose() }
            [void](& $runSql "source $($filtered -replace '\\','/')" "mysql (загрузка дампа [$SrcName])" $timeout)
            $dl = $DbName -replace '\\', '\\' -replace "'", "''"
            return (& $runSql "SELECT COUNT(*) FROM information_schema.TABLES WHERE TABLE_SCHEMA = '$dl';" 'mysql (проверка таблиц)')
        }
        foreach ($it in $Items) {
            $file = Join-Path $Dir $it.File
            $target = Get-RestoreName $it.Name @($Items).Count
            $tq = $target -replace '`', '``'
            $tl = $target -replace '\\', '\\' -replace "'", "''"
            Write-Log "  [$($it.Name)] восстановление в базу '$target'..."
            $stage = $null
            try {
                if (-not (Test-Path -LiteralPath $file)) { throw "в копии нет файла '$($it.File)'" }
                $exists = & $runSql "SELECT COUNT(*) FROM information_schema.SCHEMATA WHERE SCHEMA_NAME = '$tl';" 'mysql (проверка базы)'
                if ([int]$exists -gt 0) {
                    if (-not $RestoreOverwrite) { throw "база '$target' уже существует. Выберите другое имя или включите замену существующей базы." }
                    Write-Log "  [$($it.Name)] база '$target' существует и будет ЗАМЕНЕНА. Сначала дамп загружается во временную базу для проверки - существующая база пока не тронута" WARN
                    $stage = 'dbbk_stage_' + (Get-Random -Minimum 10000 -Maximum 99999)
                    try { [void](& $loadDump $file $it.Name $stage) }
                    catch {
                        $m0 = $_.Exception.Message
                        try { [void](& $runSql "DROP DATABASE IF EXISTS ``$stage``;" 'mysql (уборка)') } catch { }
                        throw "дамп не загружается во временную базу, существующая база '$target' НЕ изменена: $m0"
                    }
                    Write-Log "  [$($it.Name)] дамп проверен загрузкой во временную базу '$stage'" OK
                    [void](& $runSql "DROP DATABASE ``$tq``;" 'mysql (удаление старой базы)')
                }
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                try { $cnt = & $loadDump $file $it.Name $target }
                catch {
                    if ($stage) { throw "загрузка в '$target' не удалась ($($_.Exception.Message)). Проверенные данные сохранены во временной базе '$stage' - она НЕ удалена, перенесите данные из неё" }
                    throw
                }
                $sw.Stop()
                Write-Log "  [$($it.Name)] восстановлено в '$target' за $([Math]::Round($sw.Elapsed.TotalSeconds,1)) с, таблиц: $cnt" OK
                if ($stage) { try { [void](& $runSql "DROP DATABASE IF EXISTS ``$stage``;" 'mysql (удаление временной базы)') } catch { Write-Log "  Не удалось удалить временную базу '$stage'" WARN } }
                if ($RestoreVerify) {
                    [void](& $runSql "DROP DATABASE ``$tq``;" 'mysql (удаление временной базы)')
                    Write-Log "  [$($it.Name)] проверка пройдена, временная база '$target' удалена" OK
                }
                $Res.DbOk.Add($it.Name)
            } catch {
                Write-ErrorDetails $_ "  [$($it.Name)] ошибка восстановления"
                $Res.DbFailed.Add($it.Name)
                if ($RestoreVerify) { try { [void](& $runSql "DROP DATABASE IF EXISTS ``$tq``;" 'mysql (уборка)') } catch { } }
            }
        }
    } finally {
        Remove-Item -LiteralPath $cnf -Force -ErrorAction SilentlyContinue
        foreach ($f in $sqlFiles) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
    }
}

function Restore-PostgreSql($Job, [string]$Dir, $Items, $Res) {
    $hint = 'Установите клиент PostgreSQL (psql.exe, pg_restore.exe).'
    $psql = Get-RequiredTool 'psql' $hint
    $pgrestore = Get-RequiredTool 'pg_restore' $hint
    $port = [int](Get-Opt $Job 'Port' 5432)
    $hostName = [string]$Job.Host
    $timeout = [int](Get-Opt $Job 'TimeoutSec' 14400)
    $mdb = [string](Get-Opt $Job 'MaintenanceDb' 'postgres')
    Test-RemoteHost -HostName $hostName -Port $port -What 'PostgreSQL'
    $pgEnv = @{
        PGPASSWORD        = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"
        PGCONNECT_TIMEOUT = '15'
        PGCLIENTENCODING  = 'UTF8'
        LC_MESSAGES       = 'C'
    }
    if (Get-Bool $Job 'UseSsl' $false) { $pgEnv['PGSSLMODE'] = 'require' }
    $base = @('-h', $hostName, '-p', "$port", '-U', [string]$Job.User, '-w')
    $tmpFiles = New-Object System.Collections.Generic.List[string]
    $runSql = {
        param([string]$Db, [string]$Sql, [string]$What)
        $f = Join-Path $Script:WorkRoot ("q_{0}.sql" -f [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText($f, $Sql, $Script:Utf8NoBom)
        $tmpFiles.Add($f)
        $r = Invoke-External -FilePath $psql -Arguments ($base + @('-d', $Db, '-At', '-v', 'ON_ERROR_STOP=1', '-f', $f)) -Environment $pgEnv -TimeoutSec 300
        Assert-ExternalOk $r $What
        return $r.StdOut.Trim()
    }
    try {
        $v = & $runSql $mdb 'SHOW server_version;' 'psql (вход на сервер)'
        Write-Log "  Вход выполнен, версия сервера: $v" OK
        foreach ($it in $Items) {
            $file = Join-Path $Dir $it.File
            $target = Get-RestoreName $it.Name @($Items).Count
            $tl = $target -replace "'", "''"
            $ti = '"' + ($target -replace '"', '""') + '"'
            Write-Log "  [$($it.Name)] восстановление в базу '$target'..."
            $oldName = $null
            try {
                if (-not (Test-Path -LiteralPath $file)) { throw "в копии нет файла '$($it.File)'" }
                $exists = & $runSql $mdb "SELECT count(*) FROM pg_database WHERE datname = '$tl';" 'psql (проверка базы)'
                if ([int]$exists -gt 0) {
                    if (-not $RestoreOverwrite) { throw "база '$target' уже существует. Выберите другое имя или включите замену существующей базы." }
                    Write-Log "  [$($it.Name)] база '$target' существует и будет ЗАМЕНЕНА (подключения к ней будут разорваны). Прежняя база не удаляется, а переименовывается: при ошибке она вернётся на место" WARN
                    [void](& $runSql $mdb "SELECT pg_terminate_backend(pid) FROM pg_stat_activity WHERE datname = '$tl' AND pid <> pg_backend_pid();" 'psql (отключение пользователей)')
                    $oldBase = $target
                    if ($oldBase.Length -gt 40) { $oldBase = $oldBase.Substring(0, 40) }
                    $oldName = $oldBase + '_old_' + (Get-Date -Format 'yyyyMMddHHmmss')
                    $oi = '"' + ($oldName -replace '"', '""') + '"'
                    [void](& $runSql $mdb "ALTER DATABASE $ti RENAME TO $oi;" 'psql (переименование прежней базы)')
                }
                try {
                    [void](& $runSql $mdb "CREATE DATABASE $ti;" 'psql (создание базы)')
                    $a = $base + @('-d', $target, '--exit-on-error')
                    if (-not $RestoreOverwrite) { $a += '--no-owner' }
                    $a += $file
                    $r = Invoke-External -FilePath $pgrestore -Arguments $a -Environment $pgEnv -TimeoutSec $timeout
                    Assert-ExternalOk $r "pg_restore [$($it.Name)]"
                } catch {
                    $m0 = $_.Exception.Message
                    if ($oldName) {
                        try {
                            [void](& $runSql $mdb "SELECT pg_terminate_backend(pid) FROM pg_stat_activity WHERE datname = '$tl' AND pid <> pg_backend_pid();" 'psql (отключение)')
                            [void](& $runSql $mdb "DROP DATABASE IF EXISTS $ti;" 'psql (удаление неполной базы)')
                            [void](& $runSql $mdb "ALTER DATABASE $oi RENAME TO $ti;" 'psql (возврат прежней базы)')
                            Write-Log "  [$($it.Name)] восстановление не удалось - прежняя база '$target' возвращена без изменений" WARN
                        } catch { Write-Log "  НЕ УДАЛОСЬ вернуть прежнюю базу: $($_.Exception.Message). Её данные лежат в базе '$oldName'" ERROR }
                    }
                    throw $m0
                }
                $cnt = & $runSql $target "SELECT count(*) FROM information_schema.tables WHERE table_schema NOT IN ('pg_catalog','information_schema');" 'psql (проверка таблиц)'
                if ($oldName) {
                    try { [void](& $runSql $mdb "DROP DATABASE $oi;" 'psql (удаление прежней базы)') }
                    catch { Write-Log "  Прежняя база сохранена под именем '$oldName' (удалить её не удалось: $($_.Exception.Message))" WARN }
                }
                Write-Log "  [$($it.Name)] восстановлено в '$target' за $($r.Seconds) с, таблиц: $cnt" OK
                if ($RestoreVerify) {
                    [void](& $runSql $mdb "DROP DATABASE $ti;" 'psql (удаление временной базы)')
                    Write-Log "  [$($it.Name)] проверка пройдена, временная база '$target' удалена" OK
                }
                $Res.DbOk.Add($it.Name)
            } catch {
                Write-ErrorDetails $_ "  [$($it.Name)] ошибка восстановления"
                $Res.DbFailed.Add($it.Name)
                if ($RestoreVerify) { try { [void](& $runSql $mdb "DROP DATABASE IF EXISTS $ti;" 'psql (уборка)') } catch { } }
            }
        }
        if (Test-Path -LiteralPath (Join-Path $Dir '_globals_roles.sql')) {
            Write-Log '  Роли (_globals_roles.sql) автоматически не восстанавливаются. При переносе на новый сервер выполните этот файл через psql вручную.' INFO
        }
    } finally { foreach ($f in $tmpFiles) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
}

function Restore-MsSql($Job, [string]$Dir, $Items, $Res) {
    $sqlcmd = Get-RequiredTool 'sqlcmd' 'Установите "Microsoft Command Line Utilities for SQL Server" (sqlcmd).'
    $hostName = [string]$Job.Host
    $instance = [string](Get-Opt $Job 'Instance' '')
    $portOpt = Get-Opt $Job 'Port' $null
    $timeout = [int](Get-Opt $Job 'TimeoutSec' 14400)
    if ($instance) { $server = "$hostName\$instance" } else { $server = $hostName }
    if ($null -ne $portOpt) { $server = "$hostName,$([int]$portOpt)" }
    $sqlEnv = @{}
    $base = @('-S', $server, '-l', '15', '-b', '-f', '65001', '-h', '-1', '-W', '-s', '|')
    if (Get-Bool $Job 'UseWindowsAuth' $false) { $base += '-E' }
    else {
        $base += @('-U', [string]$Job.User)
        $sqlEnv['SQLCMDPASSWORD'] = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"
    }
    if (Get-Bool $Job 'TrustServerCertificate' $false) { $base += '-C' }
    $tmpFiles = New-Object System.Collections.Generic.List[string]
    $runSql = {
        param([string]$Sql, [string]$What, [int]$To = 300)
        $f = Join-Path $Script:WorkRoot ("q_{0}.sql" -f [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText($f, "SET NOCOUNT ON;`r`n$Sql", $Script:Utf8NoBom)
        $tmpFiles.Add($f)
        $r = Invoke-External -FilePath $sqlcmd -Arguments ($base + @('-t', '0', '-i', $f)) -Environment $sqlEnv -TimeoutSec $To
        Assert-ExternalOk $r $What
        return , @($r.StdOut -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }
    $serverPath = ([string]$Job.ServerBackupPath).TrimEnd('\')
    $sharePath = ([string](Get-Opt $Job 'ShareBackupPath' $serverPath)).TrimEnd('\')
    if (-not (Test-Path -LiteralPath $sharePath -PathType Container)) { throw "Папка бэкапов сервера недоступна: '$sharePath'" }
    $tmpShare = New-Object System.Collections.Generic.List[string]
    try {
        $info = & $runSql "SELECT CAST(SERVERPROPERTY('ProductVersion') AS varchar(50));" 'sqlcmd (вход на сервер)'
        Write-Log "  Вход выполнен, версия сервера: $($info[0])" OK
        $paths = & $runSql "SELECT ISNULL(CAST(SERVERPROPERTY('InstanceDefaultDataPath') AS nvarchar(400)),''), ISNULL(CAST(SERVERPROPERTY('InstanceDefaultLogPath') AS nvarchar(400)),'');" 'sqlcmd (папки данных)'
        $pp = @(($paths[0]) -split '\|')
        $dataDir = $pp[0].TrimEnd('\'); $logDir = ''
        if ($pp.Count -gt 1) { $logDir = $pp[1].TrimEnd('\') }
        if (-not $dataDir) {
            $mf = & $runSql "SELECT physical_name FROM sys.master_files WHERE database_id = 1 AND file_id = 1;" 'sqlcmd (папка master)'
            $dataDir = [System.IO.Path]::GetDirectoryName($mf[0])
        }
        if (-not $logDir) { $logDir = $dataDir }
        Write-Log "  Папка данных сервера: $dataDir, журналов: $logDir" DEBUG
        foreach ($it in $Items) {
            $file = Join-Path $Dir $it.File
            $target = Get-RestoreName $it.Name @($Items).Count
            $tq = $target -replace '\]', ']]'
            $tl = $target -replace "'", "''"
            $bakName = "restore_$([guid]::NewGuid().ToString('N')).bak"
            $shareFile = Join-Path $sharePath $bakName
            $srvFile = ("$serverPath\$bakName") -replace "'", "''"
            Write-Log "  [$($it.Name)] восстановление в базу '$target'..."
            $safetyShare = $null
            $isExisting = $false
            try {
                if (-not (Test-Path -LiteralPath $file)) { throw "в копии нет файла '$($it.File)'" }
                Copy-Item -LiteralPath $file -Destination $shareFile -Force
                $hasBase = $it.PSObject.Properties['BaseFile'] -and $it.BaseFile
                $listFile = $srvFile
                if ($hasBase) {
                    $bf = Join-Path $Dir $it.BaseFile
                    if (-not (Test-Path -LiteralPath $bf)) { throw "нет полной копии '$($it.BaseFile)', на которую опирается копия изменений" }
                    $baseBak = "restore_$([guid]::NewGuid().ToString('N'))_full.bak"
                    $shareBase = Join-Path $sharePath $baseBak
                    $tmpShare.Add($shareBase)
                    Copy-Item -LiteralPath $bf -Destination $shareBase -Force
                    $srvBase = ("$serverPath\$baseBak") -replace "'", "''"
                    $listFile = $srvBase
                    Write-Log "  [$($it.Name)] копия изменений: сначала восстанавливается полная копия $($it.BaseFile), затем изменения" INFO
                }
                Write-Log "  [$($it.Name)] файл копии передан на сервер" DEBUG
                $exists = & $runSql "SELECT COUNT(*) FROM sys.databases WHERE name = N'$tl';" 'sqlcmd (проверка базы)'
                $isExisting = [int]$exists[0] -gt 0
                if ($isExisting -and -not $RestoreOverwrite) { throw "база '$target' уже существует. Выберите другое имя или включите замену существующей базы." }
                $fl = & $runSql "RESTORE FILELISTONLY FROM DISK = N'$listFile';" 'RESTORE FILELISTONLY'
                $moves = New-Object System.Collections.Generic.List[string]
                $n = 0
                foreach ($row in $fl) {
                    $c = @($row -split '\|')
                    if ($c.Count -lt 3) { continue }
                    $n++
                    $logical = $c[0]; $phys = $c[1]; $ftype = $c[2]
                    $ext = [System.IO.Path]::GetExtension($phys)
                    if (-not $ext) { $ext = if ($ftype -eq 'L') { '.ldf' } else { '.ndf' } }
                    $folder = if ($ftype -eq 'L') { $logDir } else { $dataDir }
                    $newPhys = "$folder\$(Get-SafeName $target)_$n$ext"
                    $moves.Add("MOVE N'$($logical -replace "'", "''")' TO N'$($newPhys -replace "'", "''")'")
                }
                if ($moves.Count -eq 0) { throw 'не удалось прочитать список файлов из копии (RESTORE FILELISTONLY)' }
                $opts = @('RECOVERY', 'STATS = 25')
                $pre = ''
                if ($isExisting) {
                    Write-Log "  [$($it.Name)] база '$target' существует и будет ЗАМЕНЕНА (пользователи будут отключены)" WARN
                    $opts += 'REPLACE'
                    $pre = "ALTER DATABASE [$tq] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;`r`n"
                    # 1) копия должна читаться и иметь верные контрольные суммы - иначе замену даже не начинаем
                    [void](& $runSql "RESTORE VERIFYONLY FROM DISK = N'$srvFile' WITH CHECKSUM;" "RESTORE VERIFYONLY [$($it.Name)] (проверка перед заменой)" $timeout)
                    if ($hasBase) { [void](& $runSql "RESTORE VERIFYONLY FROM DISK = N'$srvBase' WITH CHECKSUM;" "RESTORE VERIFYONLY [$($it.Name)] (полная копия)" $timeout) }
                    # 2) страховочный бэкап существующей базы: если замена не удастся, данные не потеряны
                    $safetyName = "prerestore_$([guid]::NewGuid().ToString('N')).bak"
                    $safetyShare = Join-Path $sharePath $safetyName
                    $safetySrv = ("$serverPath\$safetyName") -replace "'", "''"
                    try { [void](& $runSql "BACKUP DATABASE [$tq] TO DISK = N'$safetySrv' WITH COPY_ONLY, INIT, CHECKSUM, STATS = 25;" "страховочный BACKUP [$target]" $timeout) }
                    catch { $safetyShare = $null; throw "не удалось сделать страховочную копию существующей базы '$target' - замена отменена, база не изменена: $($_.Exception.Message)" }
                    Write-Log "  [$($it.Name)] страховочная копия существующей базы: $safetyShare" INFO
                }
                # Если база восстанавливается под своим именем поверх себя - файлы остаются на своих местах,
                # иначе раскладываем их под новым именем, чтобы не задеть исходную базу
                if (-not ($isExisting -and $target -eq $it.Name)) { $opts = @($moves) + $opts }
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                if ($hasBase) {
                    $bopts = @($opts | Where-Object { $_ -ne 'RECOVERY' }) + 'NORECOVERY'
                    [void](& $runSql "$pre RESTORE DATABASE [$tq] FROM DISK = N'$srvBase' WITH $($bopts -join ', ');" "RESTORE DATABASE [$target] (полная)" $timeout)
                    [void](& $runSql "RESTORE DATABASE [$tq] FROM DISK = N'$srvFile' WITH RECOVERY, STATS = 25;" "RESTORE DATABASE [$target] (изменения)" $timeout)
                } else {
                    [void](& $runSql "$pre RESTORE DATABASE [$tq] FROM DISK = N'$srvFile' WITH $($opts -join ', ');" "RESTORE DATABASE [$target]" $timeout)
                }
                if ($isExisting) { try { [void](& $runSql "ALTER DATABASE [$tq] SET MULTI_USER;" 'sqlcmd (MULTI_USER)') } catch { } }
                $sw.Stop()
                if ($safetyShare) { Remove-Item -LiteralPath $safetyShare -Force -ErrorAction SilentlyContinue; $safetyShare = $null }
                $cnt = & $runSql "SELECT COUNT(*) FROM [$tq].sys.tables;" 'sqlcmd (проверка таблиц)'
                Write-Log "  [$($it.Name)] восстановлено в '$target' за $([Math]::Round($sw.Elapsed.TotalSeconds,1)) с, таблиц: $($cnt[0])" OK
                if ($RestoreVerify) {
                    [void](& $runSql "DROP DATABASE [$tq];" 'sqlcmd (удаление временной базы)')
                    Write-Log "  [$($it.Name)] проверка пройдена, временная база '$target' удалена" OK
                }
                $Res.DbOk.Add($it.Name)
            } catch {
                Write-ErrorDetails $_ "  [$($it.Name)] ошибка восстановления"
                $Res.DbFailed.Add($it.Name)
                if ($RestoreVerify) { try { [void](& $runSql "IF DB_ID(N'$tl') IS NOT NULL DROP DATABASE [$tq];" 'sqlcmd (уборка)') } catch { } }
                elseif ($isExisting) { try { [void](& $runSql "ALTER DATABASE [$tq] SET MULTI_USER;" 'sqlcmd (MULTI_USER)') } catch { } }
                if ($safetyShare -and (Test-Path -LiteralPath $safetyShare)) { Write-Log "  Страховочная копия прежней базы СОХРАНЕНА: $safetyShare (на сервере: $serverPath). Восстановите её командой RESTORE DATABASE, если база повреждена" WARN }
            } finally {
                $isExisting = $false
                Remove-Item -LiteralPath $shareFile -Force -ErrorAction SilentlyContinue
                foreach ($f in $tmpShare) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
                $tmpShare.Clear()
            }
        }
    } finally { foreach ($f in $tmpFiles) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
}

function Get-RestoreFolder([string]$JobName, [string]$Stamp) {
    if ($RestoreVerify) { return (Join-Path $Script:WorkRoot ("verify_{0}" -f [guid]::NewGuid().ToString('N').Substring(0, 8))) }
    if ($RestoreTarget) { return $RestoreTarget }
    if (-not $Stamp) { $Stamp = $Script:RunStamp }
    return (Join-Path (Join-Path $Script:BackupRoot 'Восстановлено') ("{0}_{1}" -f (Get-SafeName $JobName), $Stamp))
}

function Restore-Files($JobName, [string]$Dir, $Man, $Res) {
    $target = Get-RestoreFolder $JobName $Man.Stamp
    Write-Log "  Восстановление файлов в папку: $target"
    $existing = (Test-Path -LiteralPath $target) -and @(Get-ChildItem -LiteralPath $target -Force).Count -gt 0
    if ($existing -and -not $RestoreOverwrite) {
        throw "Папка '$target' не пустая. Выберите пустую папку или включите замену файлов."
    }
    $files = @(Get-ChildItem -LiteralPath $Dir -Recurse -File -Force | Where-Object { $_.Name -notin @('_manifest.json', '_checksums.sha256', '_list.txt') })
    if ($files.Count -eq 0) { throw 'В копии нет файлов' }
    if (-not (Test-Path -LiteralPath $target)) { $null = New-Item -ItemType Directory -Path $target -Force }
    Test-WriteAccess $target

    # Замена существующих файлов выполняется в два шага: сначала вся копия раскладывается во временную папку
    # рядом и проверяется по SHA-256; затем старые файлы переносятся в «.before-restore-...», а новые ставятся
    # на их место. Если что-то пошло не так - старые файлы возвращаются обратно.
    $work = $target
    $staged = $false
    if ($existing -and -not $RestoreVerify) {
        $staged = $true
        $work = $target.TrimEnd('\') + '.dbbk-stage-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
        $null = New-Item -ItemType Directory -Path $work -Force
    }
    $okRel = New-Object System.Collections.Generic.List[string]
    foreach ($f in $files) {
        $rel = $f.FullName.Substring($Dir.Length).TrimStart('\', '/')
        $dest = Join-Path $work $rel
        try {
            $dd = Split-Path -Path $dest -Parent
            if (-not (Test-Path -LiteralPath $dd)) { $null = New-Item -ItemType Directory -Path $dd -Force }
            Copy-Item -LiteralPath $f.FullName -Destination $dest -Force
            if ((Get-Item -LiteralPath $dest).Length -ne $f.Length) { throw 'размер не совпадает' }
            if ((Get-FileHash -LiteralPath $dest -Algorithm SHA256).Hash -ne (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash) { throw 'SHA-256 восстановленного файла не совпадает с файлом из копии' }
            $note = ''
            if ($f.Name -like '*.1CD') {
                $fs = [System.IO.File]::OpenRead($dest)
                try { $hdr = New-Object byte[] 6; [void]$fs.Read($hdr, 0, 6) } finally { $fs.Dispose() }
                if ([System.Text.Encoding]::ASCII.GetString($hdr) -eq '1CDBMS') { $note = ', заголовок базы 1С верный' }
                else { Write-Log "  [$rel] файл не похож на базу 1С (нет заголовка 1CDBMS)" WARN }
            }
            Write-Log "  [$rel] восстановлен: $(Format-Size $f.Length)$note" OK
            $okRel.Add($rel)
        } catch {
            Write-ErrorDetails $_ "  [$rel] ошибка восстановления файла"
            $Res.DbFailed.Add($rel)
        }
    }
    if ($staged) {
        if ($Res.DbFailed.Count -gt 0) {
            Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
            throw "Часть файлов не удалось восстановить. Существующие файлы в '$target' НЕ изменены."
        }
        $safety = $target.TrimEnd('\') + '.before-restore-' + (Get-Date -Format 'yyyyMMdd_HHmmss')
        $moved = New-Object System.Collections.Generic.List[object]
        try {
            foreach ($rel in $okRel) {
                $cur = Join-Path $target $rel
                if (Test-Path -LiteralPath $cur -PathType Leaf) {
                    $sv = Join-Path $safety $rel
                    $svd = Split-Path -Path $sv -Parent
                    if (-not (Test-Path -LiteralPath $svd)) { $null = New-Item -ItemType Directory -Path $svd -Force }
                    Move-Item -LiteralPath $cur -Destination $sv
                    $moved.Add([pscustomobject]@{ From = $sv; To = $cur })
                }
                $nd = Split-Path -Path $cur -Parent
                if (-not (Test-Path -LiteralPath $nd)) { $null = New-Item -ItemType Directory -Path $nd -Force }
                Move-Item -LiteralPath (Join-Path $work $rel) -Destination $cur
                $moved.Add([pscustomobject]@{ From = $cur; To = $null })
            }
        } catch {
            Write-Log "  Замена файлов прервана ($($_.Exception.Message)) - возвращаю прежние файлы" ERROR
            for ($i = $moved.Count - 1; $i -ge 0; $i--) {
                $m = $moved[$i]
                try {
                    if ($m.To) { Move-Item -LiteralPath $m.From -Destination $m.To -Force }
                    else { Remove-Item -LiteralPath $m.From -Force -ErrorAction SilentlyContinue }
                } catch { Write-Log "  НЕ УДАЛОСЬ вернуть файл '$($m.To)': $($_.Exception.Message). Прежние файлы лежат в '$safety'" ERROR }
            }
            Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
            throw
        }
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
        Write-Log "  Прежние версии заменённых файлов сохранены в: $safety (удалите папку, когда убедитесь, что всё в порядке)" INFO
    }
    foreach ($rel in $okRel) { $Res.DbOk.Add($rel) }
    if ($RestoreVerify) {
        Remove-Item -LiteralPath $target -Recurse -Force -ErrorAction SilentlyContinue
        if ($Res.DbFailed.Count -eq 0) { Write-Log '  Проверка пройдена: все файлы читаются и совпадают по SHA-256, временная папка удалена' OK }
        else { Write-Log "  Проверка НЕ пройдена: файлов с ошибками - $($Res.DbFailed.Count)" ERROR }
    } else { Write-Log "  Файлы восстановлены в: $target" OK }
}

function Restore-OneC($Job, [string]$JobName, [string]$Dir, $Man, $Res) {
    $it = @($Man.Items)[0]
    $dt = Join-Path $Dir $it.File
    if (-not (Test-Path -LiteralPath $dt)) { throw "В копии нет файла выгрузки '$($it.File)'" }
    if ($it.File -like '*.1CD') {
        Write-Log '  Копия файловой базы 1С (файл 1Cv8.1CD) - восстанавливается как файл' INFO
        $fs = [System.IO.File]::OpenRead($dt)
        try { $hdr = New-Object byte[] 6; [void]$fs.Read($hdr, 0, 6) } finally { $fs.Dispose() }
        if ([System.Text.Encoding]::ASCII.GetString($hdr) -ne '1CDBMS') { throw 'файл 1Cv8.1CD в копии повреждён (нет заголовка 1CDBMS)' }
        Write-Log '  Заголовок базы 1С верный' OK
        Restore-Files $JobName $Dir $Man $Res
        return
    }
    $exe = Find-Tool '1cv8'
    if (-not $exe -and $RestoreVerify) {
        $len = Test-BackupFile $dt 'выгрузка .dt'
        Write-Log "  Платформа 1С на этом компьютере не установлена: проверены только целостность архива и файл выгрузки ($(Format-Size $len)). Полная проверка загрузкой .dt возможна там, где стоит 1С." WARN
        $Res.DbOk.Add($it.Name)
        return
    }
    if (-not $RestoreVerify -and -not $RestoreTarget) {
        $folder = Get-RestoreFolder $JobName $Man.Stamp
        if (-not (Test-Path -LiteralPath $folder)) { $null = New-Item -ItemType Directory -Path $folder -Force }
        Copy-Item -LiteralPath $dt -Destination $folder -Force
        Write-Log "  Файл выгрузки сохранён: $(Join-Path $folder $it.File)" OK
        Write-Log '  Загрузите его в 1С: Конфигуратор -> Администрирование -> Загрузить информационную базу. Или укажите папку для новой базы - программа загрузит сама.' INFO
        $Res.DbOk.Add($it.Name)
        return
    }
    if (-not $exe) { throw 'Для загрузки .dt нужна платформа 1С:Предприятие (1cv8.exe) на этом компьютере' }
    $ib = (Get-RestoreFolder $JobName $Man.Stamp).TrimEnd('\')
    $swap = $false
    $loadIb = $ib
    if (Test-Path -LiteralPath (Join-Path $ib '1Cv8.1CD')) {
        if (-not $RestoreOverwrite) { throw "В папке '$ib' уже есть база 1С. Выберите пустую папку или включите замену." }
        # Существующую базу не трогаем, пока выгрузка не загружена целиком во временную базу рядом
        Write-Log "  База в '$ib' будет ЗАМЕНЕНА. Сначала .dt загружается во временную базу - существующая пока не тронута" WARN
        $swap = $true
        $loadIb = $ib + '.dbbk-stage-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    }
    if (-not (Test-Path -LiteralPath $loadIb)) { $null = New-Item -ItemType Directory -Path $loadIb -Force }
    $out = Join-Path $Script:WorkRoot ('1c_create_{0}.txt' -f [guid]::NewGuid().ToString('N'))
    $r = Invoke-External -FilePath $exe -RawArgs ('CREATEINFOBASE File="{0}"; /Out "{1}" /DisableStartupDialogs' -f $loadIb, $out) -TimeoutSec 600
    $txt = Read-OneCOut $out; Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue
    if ($r.ExitCode -ne 0) {
        if ($swap) { Remove-Item -LiteralPath $loadIb -Recurse -Force -ErrorAction SilentlyContinue }
        throw "Не удалось создать пустую базу 1С в '$loadIb' (код $($r.ExitCode)): $txt"
    }
    Write-Log "  Создана пустая база 1С: $loadIb" OK
    $conn = @('/F', $loadIb)
    $user = [string](Get-Opt $Job 'User' '')
    if ($user -and -not $swap) {
        $conn += @('/N', $user)
        $pass = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$JobName.Password"
        if ($pass) { $conn += @('/P', $pass) }
    }
    Write-Log "  Загрузка .dt в базу $loadIb ..."
    try {
        $r = Invoke-OneCDesigner -Exe $exe -Arguments ($conn + @('/RestoreIB', $dt)) -What 'Загрузка .dt' -TimeoutSec ([int](Get-Opt $Job 'TimeoutSec' 14400))
        $len = Test-BackupFile (Join-Path $loadIb '1Cv8.1CD') 'база 1С'
    } catch {
        if ($swap) { Remove-Item -LiteralPath $loadIb -Recurse -Force -ErrorAction SilentlyContinue; Write-Log "  Существующая база '$ib' НЕ изменена" WARN }
        throw
    }
    Write-Log "  Выгрузка загружена за $($r.Seconds) с, размер базы: $(Format-Size $len)" OK
    if ($swap) {
        $oldCd = Join-Path $ib '1Cv8.1CD'
        $saved = $oldCd + '.before-restore-' + (Get-Date -Format 'yyyyMMdd_HHmmss')
        try {
            Move-Item -LiteralPath $oldCd -Destination $saved
            try { Move-Item -LiteralPath (Join-Path $loadIb '1Cv8.1CD') -Destination $oldCd }
            catch { Move-Item -LiteralPath $saved -Destination $oldCd -Force; throw }
        } catch {
            Remove-Item -LiteralPath $loadIb -Recurse -Force -ErrorAction SilentlyContinue
            throw "Не удалось подменить файл базы (возможно, она открыта пользователями): $($_.Exception.Message). Существующая база не изменена."
        }
        Remove-Item -LiteralPath $loadIb -Recurse -Force -ErrorAction SilentlyContinue
        Write-Log "  Прежний файл базы сохранён: $saved (удалите его, когда убедитесь, что всё в порядке)" INFO
    }
    if ($RestoreVerify) {
        Remove-Item -LiteralPath $ib -Recurse -Force -ErrorAction SilentlyContinue
        Write-Log '  Проверка пройдена: выгрузка загружается, временная база удалена' OK
    }
    $Res.DbOk.Add($it.Name)
}


function Invoke-Restore {
    $arch = $RestoreArchive
    if (-not $arch -or -not (Test-Path -LiteralPath $arch)) { throw "Файл копии не найден: '$arch'" }
    $arch = (Resolve-Path -LiteralPath $arch).Path
    $res = [pscustomobject]@{
        Name = 'Восстановление'; Type = '-'; Status = 'OK'
        DbOk = New-Object System.Collections.Generic.List[string]; DbFailed = New-Object System.Collections.Generic.List[string]
        SizeBytes = [int64]0; Ftp = '-'; Copy = '-'; Cloud = '-'; Seconds = 0; Message = ''; Files = $null
        RawBytes = [int64]0; Kind = 'full'; BaseStamp = ''; Deleted = @(); Index = $null
    }
    $Script:Results.Add($res)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $tmp = Join-Path $Script:WorkRoot ("restore_{0}" -f $Script:RunStamp)
    try {
        Write-Log ('=' * 78)
        $what = if ($RestoreVerify) { 'ПРОВЕРОЧНОЕ ВОССТАНОВЛЕНИЕ (во временную базу, затем удаляется)' } else { 'ВОССТАНОВЛЕНИЕ' }
        Write-Log "${what}: $arch"
        Write-Log ('=' * 78)
        if (-not (Test-Path -LiteralPath $arch -PathType Container)) { $res.SizeBytes = (Get-Item -LiteralPath $arch).Length }
        Get-ArchiveHashCheck $arch
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force }
        $null = New-Item -ItemType Directory -Path $tmp -Force
        Write-Log '  Распаковка копии...'
        Expand-BackupArchive $arch $tmp
        $cnt = @(Get-ChildItem -LiteralPath $tmp -Recurse -File -Force).Count
        Write-Log "  Распаковано файлов: $cnt" OK
        $man = Get-BackupManifest $tmp
        if ($man.Kind -eq 'diff') {
            Write-Log "  Это копия «только изменения». Нужна полная копия от $($man.BaseStamp) - ищу её рядом..."
            $parent = Split-Path -Path $arch -Parent
            if (Test-Path -LiteralPath $arch -PathType Container) { $parent = Split-Path -Path $arch.TrimEnd('\') -Parent }
            $baseArch = Find-BackupByStamp $parent $man.BaseStamp
            if (-not $baseArch) { throw "Не найдена полная копия от $($man.BaseStamp) в папке '$parent'. Без неё копию изменений восстановить нельзя - положите оба файла в одну папку." }
            Write-Log "  Полная копия найдена: $baseArch" OK
            Get-ArchiveHashCheck $baseArch
            $full = "$tmp-full"
            if (Test-Path -LiteralPath $full) { Remove-Item -LiteralPath $full -Recurse -Force }
            $null = New-Item -ItemType Directory -Path $full -Force
            Expand-BackupArchive $baseArch $full
            $fullMan = Get-BackupManifest $full
            foreach ($f in @(Get-ChildItem -LiteralPath $tmp -Recurse -File -Force)) {
                $rel = $f.FullName.Substring($tmp.Length).TrimStart('\', '/')
                $d = Join-Path $full $rel
                $dd = Split-Path -Path $d -Parent
                if (-not (Test-Path -LiteralPath $dd)) { $null = New-Item -ItemType Directory -Path $dd -Force }
                Copy-Item -LiteralPath $f.FullName -Destination $d -Force
            }
            foreach ($x in @($man.Deleted)) {
                if (-not (Test-SafeRelPath $x)) { continue }
                $p = [System.IO.Path]::GetFullPath((Join-Path $full $x))
                if (-not $p.StartsWith(([System.IO.Path]::GetFullPath($full).TrimEnd('\') + '\'), [StringComparison]::OrdinalIgnoreCase)) { continue }
                if (Test-Path -LiteralPath $p -PathType Leaf) { Remove-Item -LiteralPath $p -Force }
            }
            if ($man.Type -eq 'File') {
                $names = @{}
                foreach ($i in @($fullMan.Items) + @($man.Items)) { if ($man.Deleted -notcontains $i.Name) { $names[$i.Name] = $i } }
                $man.Items = @($names.Values | Sort-Object Name)
            }
            Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
            Rename-Item -LiteralPath $full -NewName (Split-Path -Path $tmp -Leaf)
            Write-Log "  Полная копия и изменения объединены, файлов: $(@(Get-ChildItem -LiteralPath $tmp -Recurse -File -Force).Count)" OK
        }

        $jobName = $RestoreJob
        if (-not $jobName) { $jobName = $man.Job }
        $job = $null
        if ($jobName) { $job = @($Script:Cfg.Jobs | Where-Object { [string]$_.Name -eq $jobName }) | Select-Object -First 1 }
        $type = $man.Type
        if ($job) {
            $type = [string]$job._Type
            if ($man.Type -and $man.Type -ne $type) {
                # Раньше программа молча брала тип копии и пыталась подключиться к серверу другого типа
                throw "Тип копии ($($man.Type)) не совпадает с типом задания '$jobName' ($type). Восстановление остановлено: выберите задание того же типа (-RestoreJob) или восстановите вручную."
            }
        }
        if (-not $jobName) { $jobName = [System.IO.Path]::GetFileNameWithoutExtension($arch) -replace '_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$', '' }
        $res.Name = "Восстановление: $jobName"
        $res.Type = $type
        if (-not $job -and @('MySQL', 'PostgreSQL', 'MSSQL') -contains $type) {
            throw "Не найдено задание '$jobName' в настройках - не к чему подключаться. Укажите задание (-RestoreJob), где заданы сервер, логин и пароль."
        }
        $items = @($man.Items)
        $want = @($RestoreItems | ForEach-Object { "$_" -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($want.Count -gt 0 -and $type -ne 'File') {
            $items = @($items | Where-Object { $want -contains $_.Name })
            foreach ($w in $want) { if (-not ($man.Items | Where-Object { $_.Name -eq $w })) { Write-Log "  База '$w' в этой копии отсутствует. Есть: $(($man.Items | ForEach-Object { $_.Name }) -join ', ')" ERROR; $Script:ErrorCount++ } }
        }
        if ($items.Count -eq 0) { throw 'Нечего восстанавливать: выбранных баз нет в копии' }
        Write-Log "  Тип: $type, задание: $jobName, к восстановлению: $(($items | ForEach-Object { $_.Name }) -join ', ')" OK
        switch ($type) {
            'MySQL'      { Restore-MySql $job $tmp $items $res }
            'PostgreSQL' { Restore-PostgreSql $job $tmp $items $res }
            'MSSQL'      { Restore-MsSql $job $tmp $items $res }
            'OneC'       { Restore-OneC $job $jobName $tmp $man $res }
            default      { Restore-Files $jobName $tmp $man $res }
        }
        if ($res.DbFailed.Count -gt 0) { $res.Status = if ($res.DbOk.Count -gt 0) { 'PARTIAL' } else { 'ERROR' } }
    } catch {
        $res.Status = 'ERROR'
        $res.Message = $_.Exception.Message
        Write-ErrorDetails $_ 'Восстановление завершилось с ошибкой'
    } finally {
        $sw.Stop()
        $res.Seconds = [Math]::Round($sw.Elapsed.TotalSeconds, 0)
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

function Get-RestoreListJson {
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("dbbk_list_{0}" -f [guid]::NewGuid().ToString('N'))
    $null = New-Item -ItemType Directory -Path $tmp -Force
    try {
        Expand-BackupArchive $RestoreArchive $tmp -ManifestOnly
        $m = Get-BackupManifest $tmp
        return (ConvertTo-Json -InputObject ([ordered]@{ Ok = $true; Job = $m.Job; Type = $m.Type; Stamp = $m.Stamp; Items = @($m.Items | ForEach-Object { $_.Name }) }) -Compress)
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

# ---------------------------------------------------------------------------
# Встроенное шифрование (AES-256 + HMAC-SHA256) - если нет ни WinRAR, ни 7-Zip
# ---------------------------------------------------------------------------
$Script:EncMagic = 'DBBKENC1'

# ---------------------------------------------------------------------------
# Шифрование копий без внешних архиваторов (файл .enc, AES-256 + HMAC)
# ---------------------------------------------------------------------------

function Get-EncKeys([string]$Password, [byte[]]$Salt) {
    $kdf = New-Object System.Security.Cryptography.Rfc2898DeriveBytes($Password, $Salt, 200000)
    try { $k = $kdf.GetBytes(64) } finally { $kdf.Dispose() }
    $enc = New-Object byte[] 32; $mac = New-Object byte[] 32
    [Array]::Copy($k, 0, $enc, 0, 32); [Array]::Copy($k, 32, $mac, 0, 32)
    return @{ Enc = $enc; Mac = $mac }
}

function Protect-BackupFile([string]$InPath, [string]$OutPath, [string]$Password) {
    $salt = New-Object byte[] 16; $iv = New-Object byte[] 16
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try { $rng.GetBytes($salt); $rng.GetBytes($iv) } finally { $rng.Dispose() }
    $keys = Get-EncKeys $Password $salt
    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.KeySize = 256; $aes.Mode = 'CBC'; $aes.Padding = 'PKCS7'; $aes.Key = $keys.Enc; $aes.IV = $iv
    $tr = $aes.CreateEncryptor()
    $hmac = New-Object System.Security.Cryptography.HMACSHA256(, $keys.Mac)
    $in = [System.IO.File]::OpenRead($InPath)
    $out = [System.IO.File]::Create($OutPath)
    try {
        $hdr = [byte[]]([System.Text.Encoding]::ASCII.GetBytes($Script:EncMagic) + $salt + $iv)
        $out.Write($hdr, 0, $hdr.Length)
        [void]$hmac.TransformBlock($hdr, 0, $hdr.Length, $null, 0)
        $buf = New-Object byte[] (1MB)
        $obuf = New-Object byte[] (1MB + 32)
        $done = $false
        while (-not $done) {
            $n = $in.Read($buf, 0, $buf.Length)
            if ($n -gt 0 -and $in.Position -lt $in.Length) {
                $m = $tr.TransformBlock($buf, 0, $n, $obuf, 0)
                $out.Write($obuf, 0, $m); [void]$hmac.TransformBlock($obuf, 0, $m, $null, 0)
            } else {
                $last = $tr.TransformFinalBlock($buf, 0, [Math]::Max(0, $n))
                $out.Write($last, 0, $last.Length); [void]$hmac.TransformBlock($last, 0, $last.Length, $null, 0)
                $done = $true
            }
        }
        [void]$hmac.TransformFinalBlock((New-Object byte[] 0), 0, 0)
        $out.Write($hmac.Hash, 0, 32)
    } finally { $in.Dispose(); $out.Dispose(); $tr.Dispose(); $aes.Dispose(); $hmac.Dispose() }
}

function Unprotect-BackupFile([string]$InPath, [string]$OutPath, [string]$Password, [switch]$CheckOnly) {
    if (-not $Password) { throw 'Копия зашифрована: укажите пароль архива в разделе «Папка и хранение копий»' }
    $in = [System.IO.File]::OpenRead($InPath)
    try {
        if ($in.Length -lt 40 + 16 + 32) { throw 'Зашифрованная копия повреждена: файл слишком короткий' }
        $hdr = New-Object byte[] 40
        [void]$in.Read($hdr, 0, 40)
        if ([System.Text.Encoding]::ASCII.GetString($hdr, 0, 8) -ne $Script:EncMagic) { throw 'Файл не является зашифрованной копией этой программы' }
        $salt = New-Object byte[] 16; $iv = New-Object byte[] 16
        [Array]::Copy($hdr, 8, $salt, 0, 16); [Array]::Copy($hdr, 24, $iv, 0, 16)
        $keys = Get-EncKeys $Password $salt
        $dataLen = $in.Length - 40 - 32
        # 1. Проверка подписи: неверный пароль или повреждение видны сразу
        $hmac = New-Object System.Security.Cryptography.HMACSHA256(, $keys.Mac)
        [void]$hmac.TransformBlock($hdr, 0, 40, $null, 0)
        $buf = New-Object byte[] (1MB)
        [int64]$left = $dataLen
        while ($left -gt 0) {
            $n = $in.Read($buf, 0, [int][Math]::Min($buf.Length, $left))
            if ($n -le 0) { throw 'Зашифрованная копия повреждена: файл обрезан' }
            [void]$hmac.TransformBlock($buf, 0, $n, $null, 0)
            $left -= $n
        }
        [void]$hmac.TransformFinalBlock((New-Object byte[] 0), 0, 0)
        $tag = New-Object byte[] 32
        [void]$in.Read($tag, 0, 32)
        $ok = $true
        for ($i = 0; $i -lt 32; $i++) { if ($tag[$i] -ne $hmac.Hash[$i]) { $ok = $false } }
        $hmac.Dispose()
        if (-not $ok) { throw 'Неверный пароль архива или копия повреждена (подпись не совпадает)' }
        if ($CheckOnly) { return }
        # 2. Расшифровка
        $aes = [System.Security.Cryptography.Aes]::Create()
        $aes.KeySize = 256; $aes.Mode = 'CBC'; $aes.Padding = 'PKCS7'; $aes.Key = $keys.Enc; $aes.IV = $iv
        $tr = $aes.CreateDecryptor()
        $out = [System.IO.File]::Create($OutPath)
        try {
            [void]$in.Seek(40, 'Begin')
            $obuf = New-Object byte[] (1MB + 32)
            $left = $dataLen
            while ($left -gt 0) {
                $want = [int][Math]::Min($buf.Length, $left)
                $n = $in.Read($buf, 0, $want)
                $left -= $n
                if ($left -gt 0) {
                    $m = $tr.TransformBlock($buf, 0, $n, $obuf, 0)
                    $out.Write($obuf, 0, $m)
                } else {
                    $last = $tr.TransformFinalBlock($buf, 0, $n)
                    $out.Write($last, 0, $last.Length)
                }
            }
        } finally { $out.Dispose(); $tr.Dispose(); $aes.Dispose() }
    } finally { $in.Dispose() }
}

# ---------------------------------------------------------------------------
# Облако: Яндекс Диск / WebDAV, S3, SFTP (через WinSCP), rclone (Google Drive и др.)
# ---------------------------------------------------------------------------
$Script:Cloud = $null
$Script:CloudReady = $false
$Script:CloudFailed = $false

# ---------------------------------------------------------------------------
# Облако, SFTP и rclone: выгрузка копий и ротация в облачном хранилище
# ---------------------------------------------------------------------------

function Get-CloudTitle([string]$Kind) {
    switch ($Kind) {
        'yandex' { 'Яндекс Диск' } 'webdav' { 'WebDAV' } 's3' { 'S3' } 'sftp' { 'SFTP' } 'rclone' { 'rclone' } default { $Kind }
    }
}

function ConvertTo-CloudName([string]$Name) { return (ConvertTo-Latin $Name) }

function Join-CloudPath {
    $parts = @($args | ForEach-Object { "$_" -split '/' } | Where-Object { $_ })
    return ($parts -join '/')
}

function Copy-StreamLimited($Src, $Dst, [int]$LimitKBps) {
    $buf = New-Object byte[] 262144
    [int64]$sent = 0
    $tw = [System.Diagnostics.Stopwatch]::StartNew()
    while (($n = $Src.Read($buf, 0, $buf.Length)) -gt 0) {
        $Dst.Write($buf, 0, $n)
        $sent += $n
        if ($LimitKBps -gt 0) {
            $ahead = ($sent * 1000.0 / ($LimitKBps * 1024)) - $tw.ElapsedMilliseconds
            if ($ahead -gt 20) { Start-Sleep -Milliseconds ([int]$ahead) }
        }
    }
}

function Get-WebErrorText($Err) {
    $ex = $Err.Exception
    while ($ex -and -not ($ex -is [System.Net.WebException]) -and $ex.InnerException) { $ex = $ex.InnerException }
    $code = 0; $body = ''
    if ($ex -is [System.Net.WebException] -and $ex.Response) {
        try { $code = [int]$ex.Response.StatusCode } catch { }
        try { $sr = New-Object System.IO.StreamReader($ex.Response.GetResponseStream()); $body = $sr.ReadToEnd(); $sr.Dispose() } catch { }
    }
    $msg = $Err.Exception.Message
    if ($body -match '<Code>([^<]+)</Code>') {
        $c = $Matches[1]
        $hint = switch ($c) {
            'SignatureDoesNotMatch' { 'неверный секретный ключ (Secret Key)' }
            'InvalidAccessKeyId' { 'неверный ключ доступа (Access Key)' }
            'NoSuchBucket' { 'бакет не найден - создайте его в панели облака или проверьте имя' }
            'AccessDenied' { 'нет прав на бакет или папку' }
            'AuthorizationHeaderMalformed' { 'неверный регион (Region)' }
            default { '' }
        }
        $msg = "$c" + $(if ($hint) { " - $hint" } else { '' })
        if ($body -match '<Message>([^<]+)</Message>') { $msg += " ($($Matches[1]))" }
    } elseif ($code -eq 401) { $msg = 'неверный логин или пароль (401). Для Яндекс Диска нужен пароль приложения, а не обычный пароль' }
    elseif ($code -eq 403) { $msg = 'доступ запрещён (403)' }
    elseif ($code -eq 507) { $msg = 'в облаке закончилось место (507)' }
    elseif ($code -eq 404) { $msg = 'не найдено (404)' }
    return [pscustomobject]@{ Code = $code; Text = $msg }
}

# ---------- WebDAV ----------
function New-DavRequest([string]$Path, [string]$Method) {
    $c = $Script:Cloud
    $segs = @($Path -split '/' | Where-Object { $_ } | ForEach-Object { [Uri]::EscapeDataString($_) })
    $url = $c.Url.TrimEnd('/') + '/' + ($segs -join '/')
    $req = [System.Net.HttpWebRequest]::Create($url)
    $req.Method = $Method
    $req.PreAuthenticate = $true
    $tok = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes("$($c.User):$($c.Password)"))
    $req.Headers['Authorization'] = "Basic $tok"
    $req.Timeout = 300000; $req.ReadWriteTimeout = 600000
    $req.UserAgent = 'DbBackup/' + $Script:Version
    return $req
}

function Invoke-Dav([string]$Path, [string]$Method, [string]$Body = $null, [hashtable]$Headers = @{}) {
    $req = New-DavRequest $Path $Method
    foreach ($k in $Headers.Keys) { $req.Headers[$k] = $Headers[$k] }
    if ($null -ne $Body) {
        $b = [System.Text.Encoding]::UTF8.GetBytes($Body)
        $req.ContentType = 'application/xml; charset=utf-8'
        $req.ContentLength = $b.Length
        $s = $req.GetRequestStream(); $s.Write($b, 0, $b.Length); $s.Close()
    }
    $resp = $req.GetResponse()
    try {
        $sr = New-Object System.IO.StreamReader($resp.GetResponseStream())
        $txt = $sr.ReadToEnd(); $sr.Dispose()
        return [pscustomobject]@{ Code = [int]$resp.StatusCode; Body = $txt }
    } finally { $resp.Close() }
}

function Get-DavList([string]$Dir) {
    $body = '<?xml version="1.0" encoding="utf-8"?><d:propfind xmlns:d="DAV:"><d:prop><d:getcontentlength/><d:resourcetype/></d:prop></d:propfind>'
    try { $r = Invoke-Dav "$Dir/" 'PROPFIND' $body @{ Depth = '1' } }
    catch { $e = Get-WebErrorText $_; if ($e.Code -eq 404) { return @() } throw }
    $x = [xml]$r.Body
    $ns = New-Object System.Xml.XmlNamespaceManager($x.NameTable); $ns.AddNamespace('d', 'DAV:')
    $list = New-Object System.Collections.Generic.List[object]
    $self = ($Dir.Trim('/') -split '/')[-1]
    $first = $true
    foreach ($resp in $x.SelectNodes('//d:response', $ns)) {
        $href = [Uri]::UnescapeDataString($resp.SelectSingleNode('d:href', $ns).InnerText).TrimEnd('/')
        $name = ($href -split '/')[-1]
        if ($first) { $first = $false; if ($name -eq $self -or -not $name) { continue } }
        $isDir = $null -ne $resp.SelectSingleNode('.//d:resourcetype/d:collection', $ns)
        $lenN = $resp.SelectSingleNode('.//d:getcontentlength', $ns)
        $len = -1; if ($lenN -and $lenN.InnerText) { $len = [int64]$lenN.InnerText }
        $list.Add([pscustomobject]@{ Name = $name; IsDir = $isDir; Size = $len })
    }
    return $list.ToArray()
}

# ---------- S3 (подпись AWS Signature V4) ----------
function Get-Sha256Hex([byte[]]$Bytes) {
    $h = [System.Security.Cryptography.SHA256]::Create()
    try { return (($h.ComputeHash($Bytes) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $h.Dispose() }
}
function Get-HmacBytes([byte[]]$Key, [string]$Data) {
    $h = New-Object System.Security.Cryptography.HMACSHA256(, $Key)
    try { return $h.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Data)) } finally { $h.Dispose() }
}
function ConvertTo-S3Enc([string]$s) { return [Uri]::EscapeDataString($s) -replace '!', '%21' -replace "'", '%27' -replace '\(', '%28' -replace '\)', '%29' -replace '\*', '%2A' }

function Invoke-S3 {
    param([string]$Method, [string]$Key = '', [hashtable]$Query = @{}, [string]$FilePath = $null)
    $c = $Script:Cloud
    $u = [Uri]($c.Url.TrimEnd('/'))
    $segs = @($c.Bucket) + @($Key -split '/' | Where-Object { $_ })
    $canonUri = '/' + (($segs | ForEach-Object { ConvertTo-S3Enc $_ }) -join '/')
    if ($Key -eq '' -and $Method -eq 'GET') { $canonUri += '/' }
    $qk = @($Query.Keys | Sort-Object { $_ } -Culture ([Globalization.CultureInfo]::InvariantCulture))
    [Array]::Sort($qk, [StringComparer]::Ordinal)
    $canonQuery = (@($qk | ForEach-Object { (ConvertTo-S3Enc $_) + '=' + (ConvertTo-S3Enc ([string]$Query[$_])) }) -join '&')
    $payload = 'e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855'
    if ($FilePath) { $payload = (Get-FileHash -LiteralPath $FilePath -Algorithm SHA256).Hash.ToLowerInvariant() }
    $now = [DateTime]::UtcNow
    $amz = $now.ToString('yyyyMMddTHHmmssZ', [Globalization.CultureInfo]::InvariantCulture)
    $day = $now.ToString('yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
    $hostH = $u.Authority
    $canonHeaders = "host:$hostH`nx-amz-content-sha256:$payload`nx-amz-date:$amz`n"
    $signed = 'host;x-amz-content-sha256;x-amz-date'
    $canonReq = "$Method`n$canonUri`n$canonQuery`n$canonHeaders`n$signed`n$payload"
    $scope = "$day/$($c.Region)/s3/aws4_request"
    $sts = "AWS4-HMAC-SHA256`n$amz`n$scope`n" + (Get-Sha256Hex ([System.Text.Encoding]::UTF8.GetBytes($canonReq)))
    $k = Get-HmacBytes ([System.Text.Encoding]::UTF8.GetBytes('AWS4' + $c.SecretKey)) $day
    $k = Get-HmacBytes $k $c.Region; $k = Get-HmacBytes $k 's3'; $k = Get-HmacBytes $k 'aws4_request'
    $sig = ((Get-HmacBytes $k $sts) | ForEach-Object { $_.ToString('x2') }) -join ''
    $url = "$($u.Scheme)://$hostH$canonUri"
    if ($canonQuery) { $url += "?$canonQuery" }
    $req = [System.Net.HttpWebRequest]::Create($url)
    $req.Method = $Method
    $req.Headers['x-amz-date'] = $amz
    $req.Headers['x-amz-content-sha256'] = $payload
    $req.Headers['Authorization'] = "AWS4-HMAC-SHA256 Credential=$($c.AccessKey)/$scope, SignedHeaders=$signed, Signature=$sig"
    $req.Timeout = 300000; $req.ReadWriteTimeout = 600000
    if ($FilePath) {
        $len = (Get-Item -LiteralPath $FilePath).Length
        $req.ContentLength = $len
        $req.AllowWriteStreamBuffering = $false
        $req.SendChunked = $false
        $src = [System.IO.File]::OpenRead($FilePath)
        try { $dst = $req.GetRequestStream(); try { Copy-StreamLimited $src $dst $c.MaxSpeedKBps } finally { $dst.Close() } } finally { $src.Dispose() }
    } elseif ($Method -eq 'PUT') { $req.ContentLength = 0 }
    $resp = $req.GetResponse()
    try {
        $sr = New-Object System.IO.StreamReader($resp.GetResponseStream()); $txt = $sr.ReadToEnd(); $sr.Dispose()
        return [pscustomobject]@{ Code = [int]$resp.StatusCode; Body = $txt; Length = $resp.ContentLength }
    } finally { $resp.Close() }
}

function Get-S3Objects([string]$Prefix, [switch]$Delimit) {
    $all = New-Object System.Collections.Generic.List[object]
    $token = $null
    do {
        $q = @{ 'list-type' = '2'; 'prefix' = $Prefix }
        if ($Delimit) { $q['delimiter'] = '/' }
        if ($token) { $q['continuation-token'] = $token }
        $r = Invoke-S3 -Method GET -Query $q
        $x = [xml]$r.Body
        $res = $x.DocumentElement
        # Узлы читаются через XPath: в строгом режиме обращение к отсутствующему элементу (пустой список) даёт ошибку
        $val = { param($n, [string]$name) $c = $n.SelectSingleNode("*[local-name()='$name']"); if ($c) { [string]$c.InnerText } else { '' } }
        foreach ($o in @($res.SelectNodes("*[local-name()='Contents']"))) { $all.Add([pscustomobject]@{ Key = (& $val $o 'Key'); Size = [int64](& $val $o 'Size'); IsDir = $false }) }
        foreach ($p in @($res.SelectNodes("*[local-name()='CommonPrefixes']"))) { $all.Add([pscustomobject]@{ Key = (& $val $p 'Prefix').TrimEnd('/'); Size = 0; IsDir = $true }) }
        $token = $null
        if ((& $val $res 'IsTruncated') -eq 'true') { $token = & $val $res 'NextContinuationToken' }
    } while ($token)
    return $all.ToArray()
}

# ---------- SFTP через WinSCP ----------
function Find-WinScp {
    $p = Find-Tool 'WinSCP'
    if ($p -and $p -like '*.exe') { $com = [System.IO.Path]::ChangeExtension($p, '.com'); if (Test-Path -LiteralPath $com) { return $com } }
    if ($p) { return $p }
    foreach ($d in @(${env:ProgramFiles(x86)}, $env:ProgramFiles, $env:ProgramW6432, "$env:LOCALAPPDATA\Programs")) {
        if (-not $d) { continue }
        $f = Join-Path $d 'WinSCP\WinSCP.com'
        if (Test-Path -LiteralPath $f) { return $f }
    }
    return $null
}

function Invoke-WinScp([string[]]$Commands, [switch]$AllowFail, [string]$XmlLog) {
    $c = $Script:Cloud
    $hostKey = ([string]$c.HostKey).Trim()
    if (-not $hostKey -or $hostKey -eq '*' -or $hostKey -notmatch '^[A-Za-z0-9:+/=_., -]{16,512}$') {
        throw 'SFTP: подключение запрещено без проверенного отпечатка SSH-ключа сервера. Укажите его в поле «Отпечаток ключа сервера»; режим доверия любому ключу отключён.'
    }
    if ([string]$c.Host -match '[\s`"/@?#]' -or [string]$c.Host -notmatch '^[A-Za-z0-9.:-]+$') {
        throw 'SFTP: адрес сервера содержит недопустимые символы. Укажите DNS-имя или IP-адрес без схемы и пути.'
    }
    if ([int]$c.Port -lt 1 -or [int]$c.Port -gt 65535) { throw 'SFTP: порт должен быть в диапазоне от 1 до 65535.' }
    if ([string]$c.KeyFile -match '[`"\r\n]') { throw 'SFTP: путь к файлу ключа содержит недопустимые символы.' }
    $exe = Find-WinScp
    if (-not $exe) { throw 'Для SFTP нужна бесплатная программа WinSCP (https://winscp.net). Установите её или укажите путь к WinSCP.com в разделе «Папка и хранение копий».' }
    $url = 'sftp://' + [Uri]::EscapeDataString($c.User)
    if ($c.Password) { $url += ':' + [Uri]::EscapeDataString($c.Password) }
    $hostForUrl = [string]$c.Host
    if ($hostForUrl.Contains(':') -and -not $hostForUrl.StartsWith('[')) { $hostForUrl = "[$hostForUrl]" }
    $url += "@$hostForUrl`:$($c.Port)/"
    $open = "open `"$url`" -hostkey=`"$hostKey`""
    if ($c.KeyFile) { $open += " -privatekey=`"$($c.KeyFile)`"" }
    $open += ' -timeout=30'
    $script = @('option batch abort', 'option confirm off', $open) + $Commands + @('exit')
    $sf = Join-Path $Script:WorkRoot ('winscp_{0}.txt' -f [guid]::NewGuid().ToString('N'))
    [System.IO.File]::WriteAllLines($sf, [string[]]$script, $Script:Utf8NoBom)
    try {
        $ra = '/ini=nul /script="{0}"' -f $sf
        if ($XmlLog) { $ra += ' /xmllog="{0}"' -f $XmlLog }
        $r = Invoke-External -FilePath $exe -RawArgs $ra -TimeoutSec 14400
    } finally { Remove-Item -LiteralPath $sf -Force -ErrorAction SilentlyContinue }
    $txt = ($r.StdOut + "`n" + $r.StdErr)
    if ($r.ExitCode -ne 0 -and -not $AllowFail) {
        $lines = @($txt -split "`r?`n" | Where-Object { $_.Trim() -and $_ -notmatch '^(Searching|Connecting|Authenticating|Using username|Session started|Active session|Authenticated)' } | Select-Object -Last 6)
        $m = Hide-Secrets ($lines -join ' | ')
        if ($txt -match 'Access denied|Authentication failed') { $m = "неверный логин или пароль SFTP. $m" }
        elseif ($txt -match 'Host key') { $m = "ключ сервера не совпадает с указанным (возможна подмена сервера). $m" }
        throw "SFTP: ошибка WinSCP (код $($r.ExitCode)): $m"
    }
    return $txt
}

function Get-SftpList([string]$Dir) {
    $xf = Join-Path $Script:WorkRoot ('winscp_ls_{0}.xml' -f [guid]::NewGuid().ToString('N'))
    $txt = ''
    $list = New-Object System.Collections.Generic.List[object]
    try {
        $txt = Invoke-WinScp @("ls `"/$($Dir.Trim('/'))/`"") -AllowFail -XmlLog $xf
        if (Test-Path -LiteralPath $xf) {
            $xd = New-Object System.Xml.XmlDocument
            $xd.Load($xf)
            foreach ($fn in @($xd.SelectNodes("//*[local-name()='ls']//*[local-name()='file']"))) {
                $nn = $fn.SelectSingleNode("*[local-name()='filename']"); $tn = $fn.SelectSingleNode("*[local-name()='type']"); $sn = $fn.SelectSingleNode("*[local-name()='size']")
                if (-not $nn) { continue }
                $n = [string]$nn.GetAttribute('value')
                if ($n -eq '.' -or $n -eq '..' -or -not $n) { continue }
                $t = ''; if ($tn) { $t = [string]$tn.GetAttribute('value') }
                $sz = [int64]0; if ($sn) { [void][int64]::TryParse([string]$sn.GetAttribute('value'), [ref]$sz) }
                $list.Add([pscustomobject]@{ Name = $n; IsDir = ($t -eq 'd' -or $t -eq 'D'); Size = $sz })
            }
        }
    } catch {
        Write-Log "  SFTP: не удалось разобрать список файлов (XML): $($_.Exception.Message)" DEBUG
    } finally { Remove-Item -LiteralPath $xf -Force -ErrorAction SilentlyContinue }
    if ($list.Count -gt 0) { return $list.ToArray() }
    foreach ($l in ($txt -split "`r?`n")) {
        if ($l -match '^([-dl])[rwxsStT-]{9}\S*\s+(?:\d+\s+)?\S+\s+\S+\s+(\d+)\s+.+\s(\S+)\s*$') {
            $n = $Matches[3]
            if ($n -eq '.' -or $n -eq '..') { continue }
            $list.Add([pscustomobject]@{ Name = $n; IsDir = ($Matches[1] -eq 'd'); Size = [int64]$Matches[2] })
        }
    }
    return $list.ToArray()
}

# ---------- rclone ----------
function Invoke-Rclone([string[]]$Arguments, [switch]$AllowFail) {
    $exe = Get-RequiredTool 'rclone' 'Установите rclone (https://rclone.org) и один раз настройте подключение командой «rclone config».'
    $a = @($Arguments) + @('--retries', '3', '--low-level-retries', '10')
    if ($Script:Cloud.MaxSpeedKBps -gt 0) { $a += @('--bwlimit', "$($Script:Cloud.MaxSpeedKBps)k") }
    $r = Invoke-External -FilePath $exe -Arguments $a -TimeoutSec 14400
    if ($r.ExitCode -ne 0 -and -not $AllowFail) {
        $m = (@(($r.StdErr + "`n" + $r.StdOut) -split "`r?`n" | Where-Object { $_.Trim() } | Select-Object -Last 4) -join ' | ')
        if ($m -match "didn't find section in config file") { $m = "в rclone нет подключения с таким именем - настройте его командой «rclone config». $m" }
        throw "rclone (код $($r.ExitCode)): $m"
    }
    return $r
}

function Get-RclonePath([string]$Rel) {
    $base = $Script:Cloud.Remote.TrimEnd('/')
    if ($Rel) { return "$base/$($Rel.Trim('/'))" }
    return $base
}

# ---------- Общие операции ----------
function Get-CloudRel([string]$Rel) { return (Join-CloudPath $Script:Cloud.RemoteDir $Rel) }

function New-CloudDir([string]$Rel) {
    $c = $Script:Cloud
    $full = Get-CloudRel $Rel
    switch ($c.Kind) {
        { $_ -eq 'webdav' -or $_ -eq 'yandex' } {
            $cur = ''
            foreach ($p in @($full -split '/' | Where-Object { $_ })) {
                $cur = Join-CloudPath $cur $p
                try { [void](Invoke-Dav "$cur/" 'MKCOL') }
                catch {
                    $e = Get-WebErrorText $_
                    if ($e.Code -ne 405 -and $e.Code -ne 301 -and $e.Code -ne 409) { throw "не удалось создать папку '$cur': $($e.Text)" }
                    if ($e.Code -eq 409) { throw "не удалось создать папку '$cur': $($e.Text)" }
                }
            }
        }
        's3' { }
        'sftp' {
            $cur = ''
            $cmds = @('option batch continue')
            foreach ($p in @($full -split '/' | Where-Object { $_ })) { $cur = "$cur/$p"; $cmds += "mkdir `"$cur`"" }
            [void](Invoke-WinScp $cmds -AllowFail)
        }
        'rclone' { [void](Invoke-Rclone @('mkdir', (Get-RclonePath $full))) }
    }
}

function Send-CloudFile([string]$Local, [string]$RelDir) {
    $c = $Script:Cloud
    $name = ConvertTo-CloudName ([System.IO.Path]::GetFileName($Local))
    $dir = Get-CloudRel $RelDir
    $remote = Join-CloudPath $dir $name
    $size = (Get-Item -LiteralPath $Local).Length
    $title = Get-CloudTitle $c.Kind
    Write-Log "  ${title}: выгрузка $([System.IO.Path]::GetFileName($Local)) ($(Format-Size $size)) -> /$remote"
    $Script:CloudSizeChecked = $false
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    Invoke-WithRetry -What "$title выгрузка '$name'" -Retries 3 -DelaySec 15 -Action {
        $got = -1
        switch ($c.Kind) {
            { $_ -eq 'webdav' -or $_ -eq 'yandex' } {
                $req = New-DavRequest $remote 'PUT'
                $req.ContentLength = $size; $req.AllowWriteStreamBuffering = $false; $req.SendChunked = $false
                $src = [System.IO.File]::OpenRead($Local)
                try { $dst = $req.GetRequestStream(); try { Copy-StreamLimited $src $dst $c.MaxSpeedKBps } finally { $dst.Close() } } finally { $src.Dispose() }
                try { $req.GetResponse().Close() } catch { throw "$((Get-WebErrorText $_).Text)" }
                $it = @(Get-DavList $dir | Where-Object { $_.Name -eq $name })
                if ($it.Count -gt 0) { $got = $it[0].Size }
            }
            's3' {
                if ($size -gt 5GB) { throw 'файл больше 5 ГБ - для таких файлов выберите вариант «rclone» (он умеет загружать по частям)' }
                try { [void](Invoke-S3 -Method PUT -Key $remote -FilePath $Local) } catch { throw "$((Get-WebErrorText $_).Text)" }
                try { $h = Invoke-S3 -Method HEAD -Key $remote; $got = $h.Length } catch { throw "файл не найден после выгрузки: $((Get-WebErrorText $_).Text)" }
            }
            'sftp' {
                $cmds = @("put -nopermissions -nopreservetime -transfer=binary `"$Local`" `"/$remote`"")
                if ($c.MaxSpeedKBps -gt 0) { $cmds = @("put -nopermissions -nopreservetime -transfer=binary -speed=$($c.MaxSpeedKBps) `"$Local`" `"/$remote`"") }
                [void](Invoke-WinScp $cmds)
                $it = @(Get-SftpList $dir | Where-Object { $_.Name -eq $name })
                if ($it.Count -gt 0) { $got = $it[0].Size }
            }
            'rclone' {
                [void](Invoke-Rclone @('copyto', $Local, (Get-RclonePath $remote)))
                $r = Invoke-Rclone @('lsjson', (Get-RclonePath $remote)) -AllowFail
                try { $j = @($r.StdOut | ConvertFrom-Json); if ($j.Count -gt 0) { $got = [int64]$j[0].Size } } catch { }
            }
        }
        $Script:CloudSizeChecked = ($got -ge 0)
        if ($got -lt 0) { Write-Log "  ${title}: размер файла в облаке не удалось узнать - сверка пропущена" WARN }
        elseif ($got -ne $size) { throw "размер в облаке ($got) не совпадает с локальным ($size)" }
    }
    $sw.Stop()
    $speed = 0; if ($sw.Elapsed.TotalSeconds -gt 0) { $speed = [int64]($size / $sw.Elapsed.TotalSeconds) }
    $chk = 'размер совпадает'; if (-not $Script:CloudSizeChecked) { $chk = 'размер не сверялся' }
    Write-Log "  ${title}: файл выгружен, $chk, $([Math]::Round($sw.Elapsed.TotalSeconds,1)) с ($(Format-Size $speed)/с)" OK
}

function Get-CloudList([string]$RelDir) {
    $c = $Script:Cloud
    $dir = Get-CloudRel $RelDir
    switch ($c.Kind) {
        { $_ -eq 'webdav' -or $_ -eq 'yandex' } { return @(Get-DavList $dir) }
        's3' {
            $pre = "$dir/"
            return @(Get-S3Objects -Prefix $pre -Delimit | ForEach-Object { [pscustomobject]@{ Name = $_.Key.Substring($pre.Length).TrimEnd('/'); IsDir = $_.IsDir; Size = $_.Size } } | Where-Object { $_.Name })
        }
        'sftp' { return @(Get-SftpList $dir) }
        'rclone' {
            $r = Invoke-Rclone @('lsf', (Get-RclonePath $dir)) -AllowFail
            if ($r.ExitCode -ne 0) { return @() }
            return @($r.StdOut -split "`r?`n" | Where-Object { $_.Trim() } | ForEach-Object { [pscustomobject]@{ Name = $_.Trim().TrimEnd('/'); IsDir = $_.Trim().EndsWith('/'); Size = -1 } })
        }
    }
}

function Remove-CloudItem([string]$RelPath, [bool]$IsDir) {
    $c = $Script:Cloud
    $full = Get-CloudRel $RelPath
    switch ($c.Kind) {
        { $_ -eq 'webdav' -or $_ -eq 'yandex' } { [void](Invoke-Dav $(if ($IsDir) { "$full/" } else { $full }) 'DELETE') }
        's3' {
            if ($IsDir) { foreach ($o in @(Get-S3Objects -Prefix "$full/")) { [void](Invoke-S3 -Method DELETE -Key $o.Key) } }
            else { [void](Invoke-S3 -Method DELETE -Key $full) }
        }
        'sftp' { [void](Invoke-WinScp @("rm `"/$full`"")) }
        'rclone' { if ($IsDir) { [void](Invoke-Rclone @('purge', (Get-RclonePath $full))) } else { [void](Invoke-Rclone @('deletefile', (Get-RclonePath $full))) } }
    }
}

function Initialize-Cloud {
    $cl = Get-Opt $Script:Cfg 'Cloud' $null
    if (-not $cl -or -not (Get-Bool $cl 'Enabled' $false)) { return }
    $kind = ([string](Get-Opt $cl 'Kind' 'yandex')).ToLowerInvariant()
    $url = [string](Get-Opt $cl 'Url' '')
    if ($kind -eq 'yandex' -and -not $url) { $url = 'https://webdav.yandex.ru' }
    $Script:Cloud = [pscustomobject]@{
        Kind          = $kind
        Url           = $url
        User          = [string](Get-Opt $cl 'User' '')
        Password      = (Resolve-Secret ([string](Get-Opt $cl 'Password' '')) 'Cloud.Password')
        Bucket        = [string](Get-Opt $cl 'Bucket' '')
        Region        = [string](Get-Opt $cl 'Region' 'us-east-1')
        AccessKey     = [string](Get-Opt $cl 'AccessKey' '')
        SecretKey     = (Resolve-Secret ([string](Get-Opt $cl 'SecretKey' '')) 'Cloud.SecretKey')
        Host          = [string](Get-Opt $cl 'Host' '')
        Port          = [int](Get-Opt $cl 'Port' 22)
        KeyFile       = [string](Get-Opt $cl 'KeyFile' '')
        HostKey       = [string](Get-Opt $cl 'HostKey' '')
        Remote        = [string](Get-Opt $cl 'Remote' '')
        RemoteDir     = ([string](Get-Opt $cl 'RemoteDir' 'backups')).Trim('/')
        RetentionDays = [int](Get-Opt $cl 'RetentionDays' 30)
        MaxSpeedKBps  = [int](Get-Opt $cl 'MaxSpeedKBps' 0)
        UploadLogs    = (Get-Bool $cl 'UploadLogs' $true)
    }
    if (-not $Script:Cloud.Region) { $Script:Cloud.Region = 'us-east-1' }
    $c = $Script:Cloud
    $title = Get-CloudTitle $kind
    Write-Log "Проверка облака ($title)..."
    switch ($kind) {
        { $_ -eq 'webdav' -or $_ -eq 'yandex' } {
            if (-not $c.Url -or -not $c.User) { throw "${title}: укажите адрес, логин и пароль" }
            try { [Uri]$c.Url | Out-Null } catch { throw "${title}: неверный адрес '$($c.Url)'" }
            $hh = ([Uri]$c.Url).Host; $pp = ([Uri]$c.Url).Port
            Test-RemoteHost -HostName $hh -Port $pp -What $title
        }
        's3' {
            if (-not $c.Url -or -not $c.Bucket -or -not $c.AccessKey -or -not $c.SecretKey) { throw 'S3: укажите адрес (endpoint), бакет, Access Key и Secret Key' }
            Test-RemoteHost -HostName ([Uri]$c.Url).Host -Port ([Uri]$c.Url).Port -What 'S3'
            try { [void](Invoke-S3 -Method GET -Query @{ 'list-type' = '2'; 'max-keys' = '1' }) } catch { throw "S3: нет доступа к бакету '$($c.Bucket)': $((Get-WebErrorText $_).Text)" }
            Write-Log "  Бакет '$($c.Bucket)' доступен" OK
        }
        'sftp' {
            if (-not $c.Host -or -not $c.User) { throw 'SFTP: укажите сервер и логин' }
            if (-not ([string]$c.HostKey).Trim() -or ([string]$c.HostKey).Trim() -eq '*' -or ([string]$c.HostKey).Trim() -notmatch '^[A-Za-z0-9:+/=_., -]{16,512}$') {
                throw 'SFTP: укажите проверенный отпечаток SSH-ключа сервера. Подключение без проверки подлинности сервера запрещено.'
            }
            Test-RemoteHost -HostName $c.Host -Port $c.Port -What 'SFTP'
        }
        'rclone' {
            if (-not $c.Remote -or $c.Remote -notmatch ':') { throw 'rclone: укажите подключение в виде имя:папка, например gdrive:Backups' }
            [void](Get-RequiredTool 'rclone' 'Установите rclone (https://rclone.org).')
        }
        default { throw "Облако: неизвестный тип '$kind'. Допустимо: yandex, webdav, s3, sftp, rclone" }
    }
    New-CloudDir ''
    # Проверка записи: тестовый файл записывается и удаляется
    $probe = Join-Path $Script:WorkRoot ('cloud_probe_{0}.txt' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
    [System.IO.File]::WriteAllText($probe, "probe $(Get-Date -Format o)", $Script:Utf8NoBom)
    try {
        Send-CloudFile $probe ''
        Remove-CloudItem ([System.IO.Path]::GetFileName($probe)) $false
        Write-Log "  ${title}: вход, создание папки, запись и удаление файла - успешно" OK
    } finally { Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue }
    $Script:CloudReady = $true
}

function Send-JobToCloud([string[]]$Files, [string]$Safe, [string]$SubDir, [string]$BaseDir) {
    $rel = ConvertTo-CloudName $Safe
    if ($SubDir) { $rel = Join-CloudPath $rel $SubDir }
    New-CloudDir $rel
    $made = @{}
    foreach ($f in $Files) {
        $target = $rel
        if ($SubDir -and $BaseDir) {
            $rd = [System.IO.Path]::GetDirectoryName($f.Substring($BaseDir.Length).TrimStart('\', '/'))
            if ($rd) {
                $target = Join-CloudPath $rel (($rd -split '[\\/]' | ForEach-Object { ConvertTo-CloudName $_ }) -join '/')
                if (-not $made.ContainsKey($target)) { New-CloudDir $target; $made[$target] = $true }
            }
        }
        Send-CloudFile $f $target
    }
}

function Remove-OldCloudBackups([string]$Safe, $Chains = $null) {
    $c = $Script:Cloud
    if ($c.RetentionDays -le 0 -and -not $Script:Gfs) { return }
    $rel = ConvertTo-CloudName $Safe
    $items = @(Get-CloudList $rel)
    $stamps = @($items | ForEach-Object { if ($_.Name -match $Script:StampRegex) { $Matches[1] } } | Sort-Object -Unique -Descending)
    $del = @(Select-StampsToDelete -Stamps $stamps -Days $c.RetentionDays -MinKeep ([int](Get-Opt $Script:Cfg 'MinKeepCount' 3)) -Gfs $Script:Gfs -Skip $Script:RunStamp -Chains $Chains)
    foreach ($it in $items) {
        if ($it.Name -notmatch $Script:StampRegex -or $del -notcontains $Matches[1]) { continue }
        try { Remove-CloudItem (Join-CloudPath $rel $it.Name) $it.IsDir; Write-Log "  $(Get-CloudTitle $c.Kind): удалена старая копия $rel/$($it.Name)" }
        catch { Write-Log "  $(Get-CloudTitle $c.Kind): не удалось удалить '$rel/$($it.Name)': $($_.Exception.Message)" WARN }
    }
}

# ---------------------------------------------------------------------------
# Хранение: какие копии удалить (с учётом копий «только изменения»)
# ---------------------------------------------------------------------------
function Select-StampsToDelete {
    param([string[]]$Stamps, [int]$Days, [int]$MinKeep, $Gfs = $null, [string]$Skip = '', $Chains = $null)
    if ($Days -le 0 -and -not $Gfs) { return @() }
    $limit = (Get-Date).AddDays(-$Days)
    $sorted = @($Stamps | Where-Object { $_ } | Sort-Object -Unique -Descending)
    $keep = @($sorted | Select-Object -First $MinKeep)
    if ($Gfs) { $keep = @($keep) + @(Get-GfsKeep $sorted $Gfs) }
    $del = New-Object System.Collections.Generic.List[string]
    foreach ($s in $sorted) {
        if ($s -eq $Skip -or $keep -contains $s) { continue }
        $d = Get-StampDate $s
        if ($null -eq $d) { continue }
        if (-not $Gfs -and $d -ge $limit) { continue }
        $del.Add($s)
    }
    if ($Chains -and $Chains.Count -gt 0) {
        # Копия «только изменения» бесполезна без своей полной копии - полную не удаляем, пока жива хоть одна зависимая
        foreach ($k in @($Chains.Keys)) {
            $base = [string]$Chains[$k]
            if (-not $del.Contains($k) -and $del.Contains($base)) { [void]$del.Remove($base) }
        }
    }
    return $del.ToArray()
}

# ---------------------------------------------------------------------------
# Дифференциальные копии: цепочки «полная + изменения»
# ---------------------------------------------------------------------------

function Get-ChainsPath([string]$Safe) { return (Join-Path (Join-Path $Script:BackupRoot $Safe) '_chains.json') }

function Read-Chains([string]$Safe) {
    $h = @{}
    if (-not $Script:BackupRoot) { return $h }
    $p = Get-ChainsPath $Safe
    if (Test-Path -LiteralPath $p) {
        try { $o = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json; foreach ($pr in $o.PSObject.Properties) { $h[$pr.Name] = [string]$pr.Value } } catch { }
    }
    return $h
}

function Save-Chain([string]$Safe, [string]$Stamp, [string]$Base) {
    $h = Read-Chains $Safe
    $h[$Stamp] = $Base
    # Убираем записи о копиях, которых больше нет
    $dir = Join-Path $Script:BackupRoot $Safe
    foreach ($k in @($h.Keys)) { if ($k -ne $Stamp -and -not (Find-BackupByStamp $dir $k)) { $h.Remove($k) } }
    Write-FileAtomic (Get-ChainsPath $Safe) (ConvertTo-Json -InputObject $h)
}

function Find-BackupByStamp([string]$Dir, [string]$Stamp) {
    if (-not $Stamp -or -not (Test-Path -LiteralPath $Dir)) { return $null }
    $f = @(Get-ChildItem -LiteralPath $Dir -Force -ErrorAction SilentlyContinue | Where-Object {
            ((-not $_.PSIsContainer) -and $_.Name -match ('_' + [regex]::Escape($Stamp) + '\.(7z|zip|rar|enc)$')) -or ($_.PSIsContainer -and $_.Name -eq $Stamp)
        } | Select-Object -First 1)
    if ($f.Count -gt 0) { return $f[0].FullName }
    return $null
}

function Get-LatestBackup([string]$Dir) {
    if (-not (Test-Path -LiteralPath $Dir)) { return $null }
    $c = @(Get-ChildItem -LiteralPath $Dir -Force -ErrorAction SilentlyContinue | Where-Object {
            ((-not $_.PSIsContainer) -and $_.Name -match '_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}\.(7z|zip|rar|enc)$') -or ($_.PSIsContainer -and $_.Name -match '^\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$')
        } | Sort-Object { if ($_.Name -match $Script:StampRegex) { $Matches[1] } } -Descending)
    if ($c.Count -gt 0) { return $c[0].FullName }
    return $null
}

# ---------------------------------------------------------------------------
# Копии «только изменения» (разностные): для файлов и SQL Server
# ---------------------------------------------------------------------------
function Get-DiffBase($Job, [string]$Type) {
    if (-not (Get-Bool $Job 'Differential' $false)) { return $null }
    $safe = Get-SafeName ([string]$Job.Name)
    $jobDir = Join-Path $Script:BackupRoot $safe
    $p = Join-Path $jobDir '_diffbase.json'
    if (-not (Test-Path -LiteralPath $p)) { Write-Log '  Режим «только изменения»: полной копии ещё нет - сейчас делается полная'; return $null }
    try { $b = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json } catch { Write-Log '  Описание полной копии повреждено - делается новая полная' WARN; return $null }
    if ([string]$b.Type -ne $Type) { return $null }
    $fullDays = [int](Get-Opt $Job 'FullEveryDays' 7)
    $d = Get-StampDate ([string]$b.Stamp)
    if ($null -eq $d -or $d -lt (Get-Date).AddDays(-$fullDays)) { Write-Log "  Режим «только изменения»: с полной копии прошло больше $fullDays дн. - сейчас делается новая полная"; return $null }
    if (-not (Find-BackupByStamp $jobDir ([string]$b.Stamp))) { Write-Log "  Полная копия от $($b.Stamp) не найдена в папке - сейчас делается новая полная" WARN; return $null }
    Write-Log "  Режим «только изменения»: копируется только то, что изменилось после полной копии от $(([datetime](Get-StampDate ([string]$b.Stamp))).ToString('dd.MM.yyyy HH:mm'))" OK
    return $b
}

function Save-DiffBase($Job, [string]$Type, $Index) {
    $safe = Get-SafeName ([string]$Job.Name)
    $p = Join-Path (Join-Path $Script:BackupRoot $safe) '_diffbase.json'
    $o = [ordered]@{ Type = $Type; Stamp = $Script:RunStamp; Index = $Index }
    Write-FileAtomic $p (ConvertTo-Json -InputObject $o -Depth 4 -Compress)
    Write-Log '  Эта полная копия будет основой для следующих копий «только изменения»' DEBUG
}

# ---------------------------------------------------------------------------
# Прогноз свободного места
# ---------------------------------------------------------------------------
function Get-FreeBytes([string]$Path) {
    $root = [System.IO.Path]::GetPathRoot($Path)
    if (-not $root -or $root.StartsWith('\\')) { return -1 }
    try { return (New-Object System.IO.DriveInfo($root)).AvailableFreeSpace } catch { return -1 }
}

function Test-SpaceForecast([string]$JobName, [string]$JobDir) {
    if (-not $Script:PrevState -or -not $Script:PrevState.ContainsKey($JobName)) { return }
    $s = $Script:PrevState[$JobName]
    $size = [int64]0; $raw = [int64]0
    if ($s.PSObject.Properties['LastSize']) { $size = [int64]$s.LastSize }
    if ($s.PSObject.Properties['LastRaw']) { $raw = [int64]$s.LastRaw }
    if ($size -le 0) { return }
    $minB = [int64]([double](Get-Opt $Script:Cfg 'MinFreeSpaceGB' 5) * 1GB)
    $jr = [System.IO.Path]::GetPathRoot($JobDir); $wr = [System.IO.Path]::GetPathRoot($Script:WorkRoot)
    $needJob = [int64]($size * 1.1)
    $needWork = [int64]($raw * 1.1)
    $freeJob = Get-FreeBytes $JobDir
    if ($freeJob -lt 0) { return }
    if ($jr -eq $wr) {
        if ($freeJob -lt ($needJob + $needWork)) {
            throw "Не хватит места на диске ${jr}: для этой копии нужно примерно $(Format-Size ($needJob + $needWork)) (по размеру прошлой копии), а свободно $(Format-Size $freeJob). Освободите место или уменьшите срок хранения копий."
        }
    } else {
        if ($freeJob -lt $needJob) { throw "Не хватит места на диске ${jr}: нужно примерно $(Format-Size $needJob), свободно $(Format-Size $freeJob)" }
        $fw = Get-FreeBytes $Script:WorkRoot
        if ($fw -ge 0 -and $fw -lt $needWork) { throw "Не хватит места на диске $wr (временная папка): нужно примерно $(Format-Size $needWork), свободно $(Format-Size $fw)" }
    }
    $runs = [Math]::Floor(($freeJob - $minB - $needWork) / [Math]::Max(1, $size))
    if ($runs -lt 7) {
        $m = "Место на диске $jr заканчивается: свободно $(Format-Size $freeJob), копий задания «$JobName» поместится ещё примерно $([Math]::Max(0, $runs)). Освободите место или уменьшите срок хранения."
        Write-Log "  $m" WARN
        $Script:ReportNotes.Add($m)
    } elseif ($runs -gt 1000) {
        Write-Log "  Места на диске $jr хватит больше чем на 1000 таких копий (свободно $(Format-Size $freeJob))" OK
    } else {
        Write-Log "  Места на диске $jr хватит примерно на $runs таких копий (свободно $(Format-Size $freeJob))" OK
    }
}

# ---------------------------------------------------------------------------
# История запусков (для недельной сводки)
# ---------------------------------------------------------------------------

function Get-HistoryPath([string]$LogDir) { return (Join-Path $LogDir '_history.json') }

function Read-History([string]$LogDir) {
    $p = Get-HistoryPath $LogDir
    if (-not (Test-Path -LiteralPath $p)) { return @() }
    try { $o = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return @() }
    # Windows PowerShell 5.1 отдаёт JSON-массив одним объектом - раскладываем (в том числе вложенные массивы старых версий)
    $list = New-Object System.Collections.ArrayList
    $stack = New-Object System.Collections.Stack
    $stack.Push($o)
    while ($stack.Count -gt 0) {
        $x = $stack.Pop()
        if ($null -eq $x) { continue }
        if ($x -is [System.Array]) { for ($i = $x.Count - 1; $i -ge 0; $i--) { $stack.Push($x[$i]) } }
        elseif ($x.PSObject.Properties['Stamp']) { [void]$list.Add($x) }
    }
    return $list.ToArray()
}

function Add-History([string]$Kind) {
    if ($TestOnly -or $FtpOnly -or -not $Script:LogDir) { return }
    try {
        $list = New-Object System.Collections.ArrayList
        foreach ($h in @(Read-History $Script:LogDir)) { if ($h) { [void]$list.Add($h) } }
        $jobs = @($Script:Results | Where-Object { $_.Status -ne 'SKIPPED' } | ForEach-Object { [ordered]@{ Name = $_.Name; Status = $_.Status; Size = $_.SizeBytes } })
        [void]$list.Add([ordered]@{ Stamp = $Script:RunStamp; Kind = $Kind; Exit = $Script:ExitCode; Jobs = $jobs })
        while ($list.Count -gt 500) { $list.RemoveAt(0) }
        Write-FileAtomic (Get-HistoryPath $Script:LogDir) (ConvertTo-Json -InputObject @($list) -Depth 5 -Compress)
    } catch { Write-Log "Не удалось записать историю запусков: $($_.Exception.Message)" WARN }
}

function Get-DirSize([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return [int64]0 }
    $s = (@(Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue) | Measure-Object Length -Sum).Sum
    if ($null -eq $s) { return [int64]0 }
    return [int64]$s
}

function Invoke-WeeklyReport {
    $logDir = Get-StorageLogDir
    $root = Split-Path -Path $logDir -Parent
    $hist = @(Read-History $logDir)
    $st = Read-State $logDir
    $since = (Get-Date).AddDays(-7)
    $inWeek = @($hist | Where-Object { $_ -and ($d = Get-StampDate ([string]$_.Stamp)) -and $d -ge $since })
    $runs = @($inWeek | Where-Object { $_.Kind -eq 'backup' })
    $ok = @($runs | Where-Object { [int]$_.Exit -eq 0 }).Count
    $warn = @($runs | Where-Object { [int]$_.Exit -eq 1 }).Count
    $bad = @($runs | Where-Object { [int]$_.Exit -ge 2 }).Count
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("Компьютер: $env:COMPUTERNAME")
    [void]$sb.AppendLine("Период: $($since.ToString('dd.MM.yyyy')) - $((Get-Date).ToString('dd.MM.yyyy'))")
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("Запусков: $($runs.Count), успешно: $ok, с предупреждениями: $warn, с ошибками: $bad")
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('По заданиям:')
    $problems = 0
    foreach ($j in @($Script:Cfg.Jobs)) {
        if (-not (Get-Bool $j 'Enabled' $true)) { continue }
        $n = [string]$j.Name
        $safe = Get-SafeName $n
        $jr = @($runs | ForEach-Object { @($_.Jobs) } | Where-Object { $_ -and [string]$_.Name -eq $n })
        $jok = @($jr | Where-Object { $_.Status -eq 'OK' -or $_.Status -eq 'PARTIAL' }).Count
        $dir = Join-Path $root $safe
        $copies = @(Get-ChildItem -LiteralPath $dir -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $Script:StampRegex -and $_.Name -notmatch '\.sha256$' }).Count
        $last = '-'
        $s = $st[$n]
        if ($s -and $s.PSObject.Properties['LastSuccess'] -and $s.LastSuccess) { $last = ([datetime]::ParseExact([string]$s.LastSuccess, 'yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)).ToString('dd.MM.yyyy HH:mm') }
        $line = "- ${n}: успешных копий $jok из $($jr.Count), последняя успешная: $last, хранится копий: $copies ($(Format-Size (Get-DirSize $dir)))"
        if ($jr.Count -eq 0 -or $jok -lt $jr.Count) { $problems++ }
        [void]$sb.AppendLine($line)
    }
    $ver = @($inWeek | Where-Object { $_.Kind -eq 'verify' } | Select-Object -Last 1)
    [void]$sb.AppendLine('')
    if ($ver.Count -gt 0) {
        $vd = (Get-StampDate ([string]$ver[0].Stamp)).ToString('dd.MM.yyyy HH:mm')
        if ([int]$ver[0].Exit -le 1) { [void]$sb.AppendLine("Плановая проверка копий ($vd): копии восстанавливаются, всё в порядке") }
        else { $problems++; [void]$sb.AppendLine("Плановая проверка копий ($vd): ЕСТЬ ПРОБЛЕМЫ - см. отчёт в папке «Логи»") }
    } else { [void]$sb.AppendLine('Плановая проверка копий за неделю не выполнялась') }
    $total = Get-DirSize $root
    $free = Get-FreeBytes $root
    $line = "Место: все копии занимают $(Format-Size $total)"
    if ($free -ge 0) {
        $line += ", на диске $([System.IO.Path]::GetPathRoot($root)) свободно $(Format-Size $free)"
        $sumWeek = [int64](@($runs | ForEach-Object { @($_.Jobs) } | Where-Object { $_ } | Measure-Object -Property Size -Sum).Sum)
        if ($sumWeek -gt 0) {
            $daysLeft = [Math]::Floor($free / ($sumWeek / 7.0))
            if ($daysLeft -gt 3650) { $line += ', при нынешнем темпе места хватит больше чем на 10 лет' }
            else { $line += ", при нынешнем темпе хватит примерно на $daysLeft дн." }
        }
    }
    [void]$sb.AppendLine($line)
    $head = if ($problems -eq 0 -and $bad -eq 0) { 'Сводка бэкапа за неделю: всё в порядке' } else { 'Сводка бэкапа за неделю: ЕСТЬ ПРОБЛЕМЫ' }
    Write-Log $head
    foreach ($l in ($sb.ToString() -split "`r?`n")) { if ($l) { Write-Log $l } }
    $r = Send-Notification $head $sb.ToString()
    if ($r.Configured -eq 0) { Write-Log 'Уведомления не настроены (Telegram или почта) - сводку отправить некуда' WARN; return 1 }
    if ($r.Failed -gt 0) { return 2 }
    return 0
}

# ---------------------------------------------------------------------------
# Плановая проверка: последняя копия каждого задания восстанавливается во временную базу
# ---------------------------------------------------------------------------
# Разбор списка -JobName. Значение можно передать отдельными элементами или
# одной строкой через запятую — так имена склеивает интерфейс при запуске
# нескольких заданий. Сначала проверяется разделение по запятым: если ВСЕ
# части существуют как имена заданий, считается, что передан список имён.
# Это закрывает случай, когда имя самого задания содержит запятую: пока все
# части после разделения — настоящие задания, интерфейсный список имён
# однозначен. Если список не сходится, но вся строка целиком совпадает с
# именем задания, берётся это имя. Иначе возвращаются части — сообщение
# об ошибке назовёт конкретное отсутствующее задание.
function Resolve-WantedJobNames([string[]]$Raw, [string[]]$AllNames) {
    $wanted = New-Object System.Collections.Generic.List[string]
    foreach ($r in @($Raw)) {
        if ([string]::IsNullOrWhiteSpace($r)) { continue }
        $raw = $r.Trim()
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($p in ($raw -split ',')) {
            $t = $p.Trim()
            if ($t) { [void]$parts.Add($t) }
        }
        if ($parts.Count -eq 0) { continue }
        $allExact = $true
        foreach ($p in $parts) {
            if ($AllNames -notcontains $p) { $allExact = $false; break }
        }
        if ($allExact -and $parts.Count -gt 1) { foreach ($p in $parts) { [void]$wanted.Add($p) } }
        elseif ($AllNames -contains $raw) { [void]$wanted.Add($raw) }
        else { foreach ($p in $parts) { [void]$wanted.Add($p) } }
    }
    return $wanted.ToArray()
}

function Invoke-VerifyLatest {
    $script:RestoreVerify = $true
    $script:RestoreItems = @()
    $script:RestoreTarget = ''
    $wanted = @(Resolve-WantedJobNames -Raw $JobName -AllNames @($Script:Cfg.Jobs | ForEach-Object { [string]$_.Name }))
    foreach ($j in @($Script:Cfg.Jobs)) {
        $n = [string]$j.Name
        if ($wanted.Count -gt 0 -and $wanted -notcontains $n) { continue }
        if ($wanted.Count -eq 0 -and -not (Get-Bool $j 'Enabled' $true)) { continue }
        $latest = Get-LatestBackup (Join-Path $Script:BackupRoot (Get-SafeName $n))
        if (-not $latest) {
            Write-Log "Задание «$n»: копий ещё нет - проверять нечего" WARN
            $Script:Results.Add([pscustomobject]@{ Name = "Проверка копии: $n"; Type = [string]$j._Type; Status = 'ERROR'; DbOk = (New-Object System.Collections.Generic.List[string]); DbFailed = (New-Object System.Collections.Generic.List[string]); SizeBytes = [int64]0; RawBytes = [int64]0; Ftp = '-'; Copy = '-'; Cloud = '-'; Seconds = 0; Message = 'копий ещё нет'; Files = $null; Kind = 'full'; BaseStamp = ''; Deleted = @(); Index = $null })
            continue
        }
        $script:RestoreArchive = $latest
        $script:RestoreJob = $n
        Invoke-Restore
        $r = $Script:Results[$Script:Results.Count - 1]
        $r.Name = "Проверка копии: $n ($([System.IO.Path]::GetFileName($latest)))"
    }
}

function Send-VerifyReport {
    $nc = Get-NotifyConfig
    if (-not $nc.TgOn -and -not $nc.EmailOn) { return }
    if ($nc.When -eq 'problems' -and $Script:ExitCode -eq 0) { return }
    $head = if ($Script:ExitCode -le 1) { 'Проверка копий: всё в порядке' } else { 'Проверка копий: ЕСТЬ ПРОБЛЕМЫ' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("Компьютер: $env:COMPUTERNAME, $(Get-Date -Format 'dd.MM.yyyy HH:mm')")
    [void]$sb.AppendLine('Последняя копия каждого задания восстановлена во временную базу и удалена.')
    [void]$sb.AppendLine('')
    foreach ($r in $Script:Results) {
        [void]$sb.AppendLine("$($r.Name): $(Get-StatusRu $r.Status)")
        if ($r.Message) { [void]$sb.AppendLine("  причина: $($r.Message)") }
    }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("Подробный лог: $($Script:LogFile)")
    [void](Send-Notification $head $sb.ToString())
}

# ---------------------------------------------------------------------------
# 1С: копия файла базы 1Cv8.1CD и отключение пользователей серверной базы
# ---------------------------------------------------------------------------

function Test-IsAdmin {
    try { return ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) } catch { return $false }
}

function Copy-ViaShadow([string]$Src, [string]$Dst) {
    $vol = [System.IO.Path]::GetPathRoot($Src)
    if (-not $vol -or $vol.StartsWith('\\')) { throw 'теневая копия возможна только для локального диска этого компьютера' }
    if (-not (Test-IsAdmin)) { throw 'для копирования занятого файла нужна теневая копия тома, а для неё программа должна работать от имени администратора' }
    Write-Log "  Файл занят - создаётся теневая копия тома $vol (VSS)..."
    $r = (Get-WmiObject -List Win32_ShadowCopy).Create($vol, 'ClientAccessible')
    if ($r.ReturnValue -ne 0) { throw "не удалось создать теневую копию тома $vol (код $($r.ReturnValue))" }
    $sc = Get-WmiObject Win32_ShadowCopy | Where-Object { $_.ID -eq $r.ShadowID }
    try {
        $link = Join-Path $Script:WorkRoot ('vss_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        $o = & cmd.exe /c mklink /d "$link" "$($sc.DeviceObject)\" 2>&1
        if ($LASTEXITCODE -ne 0) { throw "не удалось открыть теневую копию: $o" }
        try {
            Copy-Item -LiteralPath (Join-Path $link $Src.Substring($vol.Length)) -Destination $Dst -Force
        } finally { & cmd.exe /c rmdir "$link" 2>&1 | Out-Null }
        Write-Log '  Файл скопирован из теневой копии (согласованное состояние на момент снимка)' OK
    } finally { try { $sc.Delete() } catch { } }
}

function Invoke-OneCFileCopy($Job, [string]$Path, [string]$RunDir, $JobResult) {
    $src = Join-Path $Path '1Cv8.1CD'
    $dst = Join-Path $RunDir '1Cv8.1CD'
    if ($TestOnly) {
        try { $fs = [System.IO.File]::Open($src, 'Open', 'Read', 'ReadWrite'); $fs.Dispose(); Write-Log '  Файл базы читается' OK }
        catch { Write-Log "  Файл базы сейчас открыт без права чтения: $($_.Exception.Message)" WARN }
        return
    }
    $before = Get-Item -LiteralPath $src
    Write-Log "  [$Path] копирование файла базы 1Cv8.1CD ($(Format-Size $before.Length))..."
    try {
        $copied = $false
        try {
            $in = [System.IO.File]::Open($src, 'Open', 'Read', 'Read')
            try { $out = [System.IO.File]::Create($dst); try { $in.CopyTo($out, 4MB) } finally { $out.Dispose() } } finally { $in.Dispose() }
            $copied = $true
        } catch [System.IO.IOException] {
            Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue
            Write-Log '  Файл базы занят: в базе работают пользователи' WARN
            try { Copy-ViaShadow $src $dst }
            catch { throw "Файл базы 1С занят (в базе работают пользователи), а $($_.Exception.Message). Варианты: выполнять копию ночью, когда все вышли из 1С; запускать программу от имени администратора; или выбрать выгрузку .dt." }
        }
        if ($copied) {
            $after = Get-Item -LiteralPath $src
            if ($after.LastWriteTimeUtc -ne $before.LastWriteTimeUtc -or $after.Length -ne $before.Length) { throw 'файл базы изменился во время копирования - копия может быть несогласованной. Выполняйте копию, когда в базе нет пользователей.' }
        }
        $fs = [System.IO.File]::OpenRead($dst)
        try { $hdr = New-Object byte[] 6; [void]$fs.Read($hdr, 0, 6) } finally { $fs.Dispose() }
        if ([System.Text.Encoding]::ASCII.GetString($hdr) -ne '1CDBMS') { throw 'скопированный файл не похож на базу 1С (нет заголовка 1CDBMS)' }
        $len = Test-BackupFile $dst "[$Path]"
        Write-Log "  [$Path] файл базы скопирован: $(Format-Size $len), заголовок базы 1С верный" OK
        $JobResult.DbOk.Add($Path)
        $JobResult.Files.Add([pscustomobject]@{ Name = $Path; File = '1Cv8.1CD' })
    } catch {
        Write-ErrorDetails $_ "  [$Path] ошибка копирования файла базы 1С"
        $JobResult.DbFailed.Add($Path)
        Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue
    }
}

function Get-RacArgs($Job) {
    $a = @()
    $cu = [string](Get-Opt $Job 'ClusterUser' '')
    if ($cu) {
        $a += "--cluster-user=$cu"
        $cp = Resolve-Secret ([string](Get-Opt $Job 'ClusterPassword' '')) "$($Job.Name).ClusterPassword"
        if ($cp) { $a += "--cluster-pwd=$cp" }
    }
    return , $a
}

function Invoke-Rac($Job, [string[]]$Arguments, [string]$What) {
    $rac = $Script:RacExe
    $ras = [string](Get-Opt $Job 'RasServer' '')
    $r = Invoke-External -FilePath $rac -Arguments (@($ras) + $Arguments) -TimeoutSec 120
    if ($r.ExitCode -ne 0) { throw "rac ($What): $((($r.StdErr + ' ' + $r.StdOut).Trim() -split "`r?`n" | Select-Object -First 3) -join ' ')" }
    return $r.StdOut
}

function ConvertFrom-RacList([string]$Text) {
    $list = New-Object System.Collections.Generic.List[object]
    $cur = $null
    foreach ($l in ($Text -split "`r?`n")) {
        if (-not $l.Trim()) { if ($cur) { $list.Add([pscustomobject]$cur); $cur = $null }; continue }
        if ($l -match '^\s*([\w-]+)\s*:\s*(.*)$') { if (-not $cur) { $cur = [ordered]@{} }; $cur[$Matches[1]] = $Matches[2].Trim().Trim('"') }
    }
    if ($cur) { $list.Add([pscustomobject]$cur) }
    return $list.ToArray()
}

function Lock-OneCSessions($Job, [string]$Exe) {
    $rac = [string](Get-Opt $Job 'RacPath' '')
    if (-not $rac) { $rac = Join-Path (Split-Path -Path $Exe -Parent) 'rac.exe' }
    if (-not (Test-Path -LiteralPath $rac)) { throw "Для отключения пользователей нужна утилита rac.exe (входит в платформу 1С). Не найдена: $rac" }
    $Script:RacExe = $rac
    $srv = ([string]$Job.Server).Trim()
    $srvHost = ($srv -split '[:,]')[0]
    if (-not (Get-Opt $Job 'RasServer' '')) { $Job | Add-Member -NotePropertyName 'RasServer' -NotePropertyValue "${srvHost}:1545" -Force }
    $ras = [string]$Job.RasServer
    $rh = ($ras -split ':')[0]; $rp = 1545; if ($ras -match ':(\d+)$') { $rp = [int]$Matches[1] }
    Test-RemoteHost -HostName $rh -Port $rp -What 'служба администрирования 1С (RAS)'
    $auth = Get-RacArgs $Job
    $clusters = @(ConvertFrom-RacList (Invoke-Rac $Job @('cluster', 'list') 'список кластеров'))
    if ($clusters.Count -eq 0) { throw 'rac: кластеры 1С не найдены' }
    $cl = [string]$clusters[0].cluster
    $ibs = @(ConvertFrom-RacList (Invoke-Rac $Job (@('infobase', 'summary', 'list', "--cluster=$cl") + $auth) 'список баз'))
    $ib = @($ibs | Where-Object { [string]$_.name -eq ([string]$Job.Ref).Trim() } | Select-Object -First 1)
    if ($ib.Count -eq 0) { throw "rac: база '$($Job.Ref)' не найдена в кластере. Есть: $(($ibs | ForEach-Object { $_.name }) -join ', ')" }
    $ibId = [string]$ib[0].infobase
    $code = [string](Get-Opt $Job 'UnlockCode' '')
    if (-not $code) { $code = 'bk' + (Get-Random -Minimum 100000 -Maximum 999999) }
    $wait = [int](Get-Opt $Job 'KickWaitMin' 5)
    $msg = [string](Get-Opt $Job 'KickMessage' 'Резервное копирование базы. Пожалуйста, сохраните данные и выйдите из программы.')
    $from = (Get-Date).AddMinutes($wait).ToString('yyyy-MM-ddTHH:mm:ss')
    # Блокировка с датой окончания: если программа будет убита или пропадёт питание, база сама разблокируется
    $to = (Get-Date).AddMinutes($wait).AddSeconds([int](Get-Opt $Job 'TimeoutSec' 14400)).AddHours(1).ToString('yyyy-MM-ddTHH:mm:ss')
    $ibAuth = @()
    $u = [string](Get-Opt $Job 'User' '')
    if ($u) { $ibAuth += "--infobase-user=$u"; $p = Resolve-Secret ([string](Get-Opt $Job 'Password' '')) "$($Job.Name).Password"; if ($p) { $ibAuth += "--infobase-pwd=$p" } }
    [void](Invoke-Rac $Job (@('infobase', 'update', "--cluster=$cl", "--infobase=$ibId") + $auth + $ibAuth + @('--sessions-deny=on', "--denied-from=$from", "--denied-to=$to", "--denied-message=$msg", "--permission-code=$code", '--scheduled-jobs-deny=on')) 'блокировка сеансов')
    $Script:OneCLock = [pscustomobject]@{ Job = $Job; Cluster = $cl; Infobase = $ibId; Auth = $auth; IbAuth = $ibAuth; Code = $code }
    Write-Log "  Вход в базу заблокирован с $from, пользователи получили предупреждение: «$msg»" OK
    if ($wait -gt 0) { Write-Log "  Ожидание $wait мин., пока пользователи сохранят данные..."; Start-Sleep -Seconds ($wait * 60) }
    $sess = @(ConvertFrom-RacList (Invoke-Rac $Job (@('session', 'list', "--cluster=$cl", "--infobase=$ibId") + $auth) 'список сеансов'))
    foreach ($s in $sess) {
        try { [void](Invoke-Rac $Job (@('session', 'terminate', "--cluster=$cl", "--session=$($s.session)") + $auth) 'завершение сеанса'); Write-Log "  Завершён сеанс пользователя $($s.'user-name') ($($s.'app-id'))" }
        catch { Write-Log "  Не удалось завершить сеанс $($s.session): $($_.Exception.Message)" WARN }
    }
    Write-Log "  Сеансов было: $($sess.Count), все завершены" OK
    return $code
}

function Unlock-OneCSessions($Job) {
    $l = $Script:OneCLock
    if (-not $l) { return }
    if (-not $Job) { $Job = $l.Job }
    try {
        [void](Invoke-Rac $Job (@('infobase', 'update', "--cluster=$($l.Cluster)", "--infobase=$($l.Infobase)") + $l.Auth + $l.IbAuth + @('--sessions-deny=off', '--scheduled-jobs-deny=off', '--denied-message=', '--permission-code=')) 'снятие блокировки')
        Write-Log '  Блокировка входа в базу снята' OK
    } catch { Write-Log "  НЕ УДАЛОСЬ снять блокировку входа в базу: $($_.Exception.Message). Снимите её в консоли администрирования 1С!" ERROR }
    $Script:OneCLock = $null
}

# ---------------------------------------------------------------------------
# Основной блок
# ---------------------------------------------------------------------------
if ($ListTools) {
    # Служебный режим для графического интерфейса: какие утилиты найдены
    $Script:Cfg = $null
    if (Test-Path -LiteralPath $ConfigPath) {
        try { $Script:Cfg = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $Script:Cfg = $null }
    }
    $found = [ordered]@{}
    foreach ($t in @('mysql', 'mysqldump', 'psql', 'pg_dump', 'pg_restore', 'pg_dumpall', 'sqlcmd', '7z', 'rar', '1cv8', 'WinSCP', 'rclone')) {
        $path = Find-Tool $t
        if (-not $path -and $Script:ToolAliases.ContainsKey($t)) {
            foreach ($a in $Script:ToolAliases[$t]) { $path = Find-Tool $a; if ($path) { break } }
        }
        $found[$t] = $path
    }
    [Console]::Out.WriteLine('###JSON###' + (ConvertTo-Json -InputObject $found -Compress))
    exit 0
}

if ($RestoreList) {
    # Служебный режим для графического интерфейса: что лежит в копии
    try {
        $Script:Cfg = $null
        if (Test-Path -LiteralPath $ConfigPath) { $Script:Cfg = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json }
        $json = Get-RestoreListJson
        [Console]::Out.WriteLine('###JSON###' + $json)
        exit 0
    } catch {
        [Console]::Out.WriteLine('###JSON###' + (ConvertTo-Json -InputObject ([ordered]@{ Ok = $false; Error = $_.Exception.Message }) -Compress))
        exit 2
    }
}

if ($TestNotify -or $CheckStale -or $WeeklyReport) {
    # Проверка уведомлений и контроль «давно не было копий» - без записи в журнал запусков
    $code = 0
    try {
        $Script:Cfg = Import-BackupConfig $ConfigPath
        if ($WeeklyReport) {
            $code = Invoke-WeeklyReport
        } elseif ($TestNotify) {
            $r = Send-Notification 'Проверка уведомлений резервного копирования' "Это проверочное сообщение с компьютера $env:COMPUTERNAME ($(Get-Date -Format 'dd.MM.yyyy HH:mm')).`nЕсли вы его видите - уведомления настроены правильно."
            if ($r.Configured -eq 0) { Write-Log 'Уведомления не включены: включите Telegram или почту' ERROR; $code = 2 }
            elseif ($r.Failed -gt 0) { $code = 2 }
        } else {
            $code = Invoke-StaleCheck
        }
    } catch {
        Write-Log $_.Exception.Message ERROR
        $code = 2
    }
    exit $code
}

$mutex = $null
$mutexOwned = $false
try {
    if ($Restore) { $Script:Mode = 'restore' }
    if ($VerifyLatest) { $Script:Mode = 'verify' }
    Write-Log ('#' * 78)
    $modeText = ''
    if ($TestOnly) { $modeText = '  [РЕЖИМ ПРОВЕРКИ]' }
    if ($Restore) { $modeText = '  [ВОССТАНОВЛЕНИЕ]' }
    if ($VerifyLatest) { $modeText = '  [ПЛАНОВАЯ ПРОВЕРКА КОПИЙ]' }
    Write-Log "Универсальное резервное копирование БД v$($Script:Version)$modeText"
    Write-Log ('#' * 78)

    # Тайминги этапов: по логу видно, куда ушло время на слабой машине
    # (чтение настроек, хранилище, службы, итоги) - помогает диагностировать
    # тормоза без перехвата машины.
    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    $Script:Cfg = Import-BackupConfig $ConfigPath
    Write-Log ("Этап «чтение настроек»: {0:N2} с" -f $phaseSw.Elapsed.TotalSeconds)
    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    Initialize-Storage
    Write-Log ("Этап «подготовка хранилища»: {0:N2} с" -f $phaseSw.Elapsed.TotalSeconds)
    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    # Защита от одновременного запуска
    foreach ($mn in @('Global\UniversalDbBackupScript', 'Local\UniversalDbBackupScript')) {
        try { $mutex = New-Object System.Threading.Mutex($false, $mn); break } catch { $mutex = $null }
    }
    if ($mutex) {
        try { $mutexOwned = $mutex.WaitOne(0) }
        catch {
            # Предыдущий запуск завершился аварийно и не освободил mutex - продолжаем
            if ($_.Exception -is [System.Threading.AbandonedMutexException] -or $_.Exception.InnerException -is [System.Threading.AbandonedMutexException]) {
                $mutexOwned = $true
                Write-Log 'Предыдущий запуск был прерван аварийно (mutex освобождён принудительно)' WARN
            } else { throw }
        }
        if (-not $mutexOwned) { throw 'Скрипт уже выполняется (другой экземпляр). Повторный запуск отменён.' }
    } else {
        Write-Log 'Не удалось создать защиту от повторного запуска (mutex)' WARN
    }

    Initialize-WorkDir
    try { $Script:PrevState = Read-State $Script:LogDir } catch { $Script:PrevState = $null }
    $ret = Get-Opt $Script:Cfg 'Retention' $null
    if ($ret -and ([string](Get-Opt $ret 'Mode' 'days')).ToLowerInvariant() -eq 'gfs') {
        $Script:Gfs = [pscustomobject]@{
            Daily = [int](Get-Opt $ret 'Daily' 7); Weekly = [int](Get-Opt $ret 'Weekly' 4)
            Monthly = [int](Get-Opt $ret 'Monthly' 12); Yearly = [int](Get-Opt $ret 'Yearly' 0)
        }
    }

    $os = [Environment]::OSVersion.VersionString
    Write-Log "Компьютер: $env:COMPUTERNAME, пользователь: $env:USERDOMAIN\$env:USERNAME, ОС: $os, PowerShell: $($PSVersionTable.PSVersion)"
    if ($PSVersionTable.PSVersion.Major -lt 5) { throw 'Требуется PowerShell 5.1 или новее' }

    Write-Log 'Проверка локального хранилища...'
    Test-WriteAccess $Script:BackupRoot
    Write-Log '  Права на запись в папку резервных копий есть' OK
    Test-FreeSpace $Script:BackupRoot

    $hasPw = [bool](Get-Opt $Script:Cfg 'ArchivePassword' '')
    if (Get-Bool $Script:Cfg 'Compress' $true) {
        $fmt = ([string](Get-Opt $Script:Cfg 'ArchiveFormat' 'auto')).ToLowerInvariant()
        if (@('auto', 'rar', '7z', 'zip') -notcontains $fmt) { throw "ArchiveFormat: неизвестный формат '$fmt'. Допустимо: auto, rar, 7z, zip" }
        if ($fmt -eq 'auto' -or $fmt -eq 'rar') { $Script:Rar = Find-Tool 'rar' }
        if ($fmt -eq 'auto' -or $fmt -eq '7z') { $Script:SevenZip = Find-Tool '7z' }
        if ($fmt -eq 'rar' -and -not $Script:Rar) { throw 'Выбран формат RAR, но WinRAR не найден (нужен rar.exe из папки WinRAR). Установите WinRAR (https://www.win-rar.com) или выберите другой формат.' }
        if ($fmt -eq '7z' -and -not $Script:SevenZip) { throw 'Выбран формат архива 7z, но 7-Zip не найден. Установите 7-Zip (https://www.7-zip.org) или выберите формат ZIP.' }
        $pwText = ''
        if ($Script:Rar) {
            $Script:Archiver = 'rar'
            if ($hasPw) { $pwText = ', шифрование AES-256 паролем (имена файлов скрыты)' }
            Write-Log "Сжатие: WinRAR ($($Script:Rar))$pwText" OK
        } elseif ($Script:SevenZip) {
            $Script:Archiver = '7z'
            if ($hasPw) { $pwText = ', шифрование AES-256 паролем' }
            if ($fmt -eq 'auto') { Write-Log "Сжатие: WinRAR не найден, используется 7-Zip ($($Script:SevenZip))$pwText" OK }
            else { Write-Log "Сжатие: 7-Zip ($($Script:SevenZip))$pwText" OK }
        } else {
            $Script:Archiver = 'zip'
            if ($hasPw) { $pwText = ', затем встроенное шифрование AES-256 (файл .enc)' }
            if ($fmt -eq 'zip') { Write-Log "Сжатие: встроенный ZIP (выбрано в настройках)$pwText" }
            else { Write-Log "Сжатие: WinRAR и 7-Zip не найдены, используется встроенный ZIP$pwText" }
        }
    } elseif ($hasPw) {
        Write-Log 'Пароль архива задан, но сжатие выключено - копии хранятся папками БЕЗ шифрования' WARN
    }
    if ($Restore) {
        Invoke-Restore
        throw [System.OperationCanceledException]::new('restore-done')
    }
    if ($VerifyLatest) {
        Write-Log 'Последняя копия каждого задания будет восстановлена во временную базу и удалена'
        Invoke-VerifyLatest
        throw [System.OperationCanceledException]::new('verify-done')
    }
    if ($Script:Gfs) {
        Write-Log "Хранение копий: умное (дней: $($Script:Gfs.Daily), недель: $($Script:Gfs.Weekly), месяцев: $($Script:Gfs.Monthly), лет: $($Script:Gfs.Yearly))"
    } else {
        Write-Log "Хранение копий: $([int](Get-Opt $Script:Cfg 'RetentionDays' 14)) дн. (но не меньше $([int](Get-Opt $Script:Cfg 'MinKeepCount' 3)) последних)"
    }

    if ($SkipFtp) {
        Write-Log 'FTP пропущен (параметр -SkipFtp)'
    } else {
        try { Initialize-Ftp }
        catch {
            $Script:FtpReady = $false
            Write-ErrorDetails $_ 'FTP недоступен - копии будут сохранены только локально'
        }
    }
    try { Initialize-CopyTo }
    catch {
        $Script:CopyReady = $false
        $Script:CopyFailed = $true
        Write-ErrorDetails $_ 'Папка для дополнительной копии недоступна - копии будут без неё'
    }
    try { Initialize-Cloud }
    catch {
        $Script:CloudReady = $false
        $Script:CloudFailed = $true
        Write-ErrorDetails $_ 'Облако недоступно - копии будут без выгрузки в облако'
    }

    Write-Log ("Этап «службы и проверки»: {0:N2} с" -f $phaseSw.Elapsed.TotalSeconds)
    $jobsToRun = @($Script:Cfg.Jobs)
    if ($FtpOnly) { $jobsToRun = @(); Write-Log 'Режим проверки хранилищ (FTP и сетевая папка): задания не выполняются' }
    # Имена можно передать и через запятую одной строкой (так их передаёт
    # powershell -File и так их склеивает интерфейс при нескольких заданиях)
    $allNames = @($Script:Cfg.Jobs | ForEach-Object { [string]$_.Name })
    $wanted = @(Resolve-WantedJobNames -Raw $JobName -AllNames $allNames)
    if ($wanted.Count -gt 0 -and -not $FtpOnly) {
        foreach ($w in $wanted) {
            if (-not ($jobsToRun | Where-Object { [string]$_.Name -eq $w })) { throw "Задание '$w' не найдено в конфиге" }
        }
        $jobsToRun = @($jobsToRun | Where-Object { $wanted -contains [string]$_.Name })
        $Script:ForceEnabled = $true
        Write-Log "Выбраны задания: $($wanted -join ', ')"
    }
    $idx = 0
    $retries = [int](Get-Opt $Script:Cfg 'JobRetries' 1)
    $retryDelay = [double](Get-Opt $Script:Cfg 'JobRetryDelayMin' 5)
    if ($TestOnly) { $retries = 0 }
    foreach ($job in $jobsToRun) {
        $idx++
        $errBefore = $Script:ErrorCount
        $attempt = 0
        while ($true) {
            Invoke-BackupJob -Job $job -Index $idx -Total $jobsToRun.Count
            $last = $Script:Results[$Script:Results.Count - 1]
            if ($last.Status -ne 'ERROR' -or $attempt -ge $retries) { break }
            $attempt++
            Write-Log "Задание «$($job.Name)» завершилось с ошибкой. Повтор $attempt из $retries через $retryDelay мин..." WARN
            Start-Sleep -Seconds ([int]($retryDelay * 60))
            $Script:Results.RemoveAt($Script:Results.Count - 1)
        }
        if ($attempt -gt 0 -and $last.Status -ne 'ERROR') {
            Write-Log "Задание «$($job.Name)» выполнено со второй попытки (повтор $attempt) - ошибки предыдущей попытки не считаются" OK
            $Script:ErrorCount = $errBefore
            $Script:ReportNotes.Add("Задание «$($job.Name)» удалось выполнить только после повтора ($attempt) - проверьте лог ошибок, причина сбоя могла остаться.")
        }
    }

    # Очистка старых логов
    $logDays = [int](Get-Opt $Script:Cfg 'LogRetentionDays' 60)
    Remove-OldLocalBackups -Dir $Script:LogDir -Days $logDays -MinKeep 10 -Skip $Script:RunStamp
} catch [System.OperationCanceledException] {
    # Восстановление или проверка выполнены - переходим к итогам
} catch {
    $Script:Fatal = $true
    if (-not $Script:LogFile) {
        try { Initialize-Storage } catch { Write-Host "Не удалось создать папку логов: $($_.Exception.Message)" -ForegroundColor Red }
    }
    Write-ErrorDetails $_ 'КРИТИЧЕСКАЯ ОШИБКА - выполнение остановлено'
} finally {
    # ---- Итоги ----
    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    $dur = (Get-Date) - $Script:StartTime
    Write-Log ('#' * 78)
    Write-Log 'ИТОГИ'
    Write-Log ('#' * 78)
    foreach ($r in $Script:Results) {
        $lvl = switch ($r.Status) { 'OK' { 'OK' } 'TEST-OK' { 'OK' } 'SKIPPED' { 'INFO' } 'PARTIAL' { 'WARN' } default { 'ERROR' } }
        $cloudSt = '-'; if ($r.PSObject.Properties['Cloud']) { $cloudSt = $r.Cloud }
        Write-Log ('{0,-28} {1,-10} {2,-8} успешно: {3,-3} ошибок: {4,-3} размер: {5,-12} FTP: {6,-7} сеть: {7,-7} облако: {8,-7} время: {9} с' -f `
                $r.Name, $r.Type, $r.Status, $r.DbOk.Count, $r.DbFailed.Count, (Format-Size $r.SizeBytes), $r.Ftp, $r.Copy, $cloudSt, $r.Seconds) $lvl
        if ($r.DbFailed.Count -gt 0) { Write-Log "    не скопировано: $($r.DbFailed -join ', ')" ERROR }
        if ($r.Message) { Write-Log "    причина: $($r.Message)" ERROR }
    }

    $hasErrors = $Script:Fatal -or $Script:ErrorCount -gt 0 -or
        @($Script:Results | Where-Object { $_.Status -eq 'ERROR' -or $_.Ftp -eq 'ОШИБКА' -or $_.Copy -eq 'ОШИБКА' -or ($_.PSObject.Properties['Cloud'] -and $_.Cloud -eq 'ОШИБКА') }).Count -gt 0
    if ($Script:Fatal) { $Script:ExitCode = 3 }
    elseif ($hasErrors) { $Script:ExitCode = 2 }
    elseif ($Script:WarnCount -gt 0 -or @($Script:Results | Where-Object { $_.Status -eq 'PARTIAL' }).Count -gt 0) { $Script:ExitCode = 1 }
    else { $Script:ExitCode = 0 }

    $summary = "Завершено за $([int]$dur.TotalMinutes) мин $($dur.Seconds) с. Ошибок: $($Script:ErrorCount), предупреждений: $($Script:WarnCount). Код выхода: $($Script:ExitCode)"
    switch ($Script:ExitCode) {
        0 { Write-Log "$summary - ВСЁ УСПЕШНО" OK }
        1 { Write-Log "$summary - ЕСТЬ ПРЕДУПРЕЖДЕНИЯ" WARN }
        default { Write-Log "$summary - ЕСТЬ ОШИБКИ, см. $($Script:ErrLogFile)" ERROR }
    }

    # ---- Выгрузка логов на FTP ----
    if ($Script:FtpReady -and $Script:Ftp.UploadLogs -and $Script:LogFile) {
        try {
            $logRemote = "$($Script:Ftp.RemoteDir)/Logs"
            New-FtpDirectory $logRemote
            Write-Log "Выгрузка логов на FTP: $logRemote"
            # Лог продолжает дописываться во время выгрузки, поэтому выгружаем его снимок
            $snapDir = Join-Path ([System.IO.Path]::GetTempPath()) "dbbk_logs_$($Script:RunStamp)"
            $null = New-Item -ItemType Directory -Path $snapDir -Force
            try {
                foreach ($lf in @($Script:ErrLogFile, $Script:LogFile)) {
                    if ($lf -and (Test-Path -LiteralPath $lf)) {
                        Write-Log "  Выгружается снимок лога: $([System.IO.Path]::GetFileName($lf))"
                        $snap = Join-Path $snapDir ([System.IO.Path]::GetFileName($lf))
                        Copy-Item -LiteralPath $lf -Destination $snap -Force
                        Send-FtpFile $snap $logRemote
                    }
                }
            } finally {
                Remove-Item -LiteralPath $snapDir -Recurse -Force -ErrorAction SilentlyContinue
            }
            if ($Script:Ftp.RetentionDays -gt 0) {
                Remove-OldFtpBackups -RemoteDir $logRemote -Days ([int](Get-Opt $Script:Cfg 'LogRetentionDays' 60)) -MinKeep 10
            }
        } catch {
            Write-ErrorDetails $_ 'Не удалось выгрузить лог на FTP'
            if ($Script:ExitCode -lt 2) { $Script:ExitCode = 2 }
        }
    }

    # ---- Выгрузка логов в облако ----
    if ($Script:CloudReady -and $Script:Cloud.UploadLogs -and $Script:LogFile) {
        $snapDir = Join-Path ([System.IO.Path]::GetTempPath()) "dbbk_clogs_$($Script:RunStamp)"
        try {
            $null = New-Item -ItemType Directory -Path $snapDir -Force
            New-CloudDir 'Logs'
            foreach ($lf in @($Script:ErrLogFile, $Script:LogFile)) {
                if ($lf -and (Test-Path -LiteralPath $lf)) {
                    $snap = Join-Path $snapDir ([System.IO.Path]::GetFileName($lf))
                    Copy-Item -LiteralPath $lf -Destination $snap -Force
                    Send-CloudFile $snap 'Logs'
                }
            }
            Write-Log 'Логи выгружены в облако (папка Logs)' OK
        } catch {
            Write-ErrorDetails $_ 'Не удалось выгрузить лог в облако'
            if ($Script:ExitCode -lt 2) { $Script:ExitCode = 2 }
        } finally { Remove-Item -LiteralPath $snapDir -Recurse -Force -ErrorAction SilentlyContinue }
    }

    if ($Script:OneCLock) { try { Unlock-OneCSessions $null } catch { } }
    if ($Script:Mode -eq 'backup') { Save-State; Add-History 'backup' }
    if ($Script:Mode -eq 'verify') {
        Add-History 'verify'
        try { Send-VerifyReport } catch { Write-Log "Не удалось отправить уведомление: $($_.Exception.Message)" WARN }
    }
    try { Send-RunReport } catch { Write-Log "Не удалось отправить уведомление: $($_.Exception.Message)" WARN }
    if ($Script:CopyDrive) { Remove-PSDrive -Name $Script:CopyDrive -Scope Script -Force -ErrorAction SilentlyContinue }
    Write-Log ("Этап «итоги, отчёт и уведомления»: {0:N2} с" -f $phaseSw.Elapsed.TotalSeconds)

    if ($mutex) {
        if ($mutexOwned) { try { $mutex.ReleaseMutex() } catch { } }
        $mutex.Dispose()
    }
}
# Закрываем писатель лога перед завершением (AutoFlush и так записал
# строки, это просто аккуратное освобождение файла).
try { if ($Script:LogWriter) { $Script:LogWriter.Dispose(); $Script:LogWriter = $null } } catch { }
exit $Script:ExitCode
