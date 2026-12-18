# ===========================================================================
# Discovery.ps1 - безопасное обнаружение баз данных и источников данных.
#
# Модуль только читает: службы, реестр, каталоги, файлы списков 1С и, при
# наличии сохранённых учётных данных, список баз на найденном сервере.
# Он ничего не меняет на серверах, не подбирает пароли и не создаёт задания.
#
# Все функции совместимы с Windows PowerShell 5.1. Часть проверок
# (службы, реестр) имеет смысл только на Windows; на других ОС они
# безопасно возвращают пустой результат, поэтому логику можно тестировать.
# ===========================================================================

# Виды источников, которые умеет искать программа.
$Script:DiscoveryKinds = @('MySQL', 'MariaDB', 'PostgreSQL', 'MSSQL', 'OneC', 'File')

# Служебные базы, которые не нужно предлагать к резервному копированию.
$Script:DiscoverySystemDb = @(
    'information_schema', 'performance_schema', 'mysql', 'sys',
    'postgres', 'template0', 'template1',
    'master', 'model', 'msdb', 'tempdb'
)

function New-FoundDb {
    param(
        [string]$Name,
        [string]$Kind,
        [string]$Location,
        [string]$Status = 'Найдена',
        [string]$Source = '',
        [string]$Path = '',
        [string]$Server = '',
        [int]$Port = 0,
        [string]$Instance = '',
        [string]$Database = ''
    )
    return [pscustomobject]@{
        Name       = $Name
        Kind       = $Kind
        Location   = $Location
        Status     = $Status
        Source     = $Source
        Path       = $Path
        Server     = $Server
        Port       = $Port
        Instance   = $Instance
        Database   = $Database
        DetectedAt = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
    }
}

# Устойчивый ключ, по которому одна и та же база не добавляется дважды.
function Get-FoundDbKey($Item) {
    if ($null -eq $Item) { return '' }
    $kind = ([string]$Item.Kind).Trim().ToLowerInvariant()
    # MariaDB и MySQL обслуживаются одним типом задания, но ключи не смешиваем:
    # это разные серверы, даже если тип задания общий.
    if ([string]$Item.Path) {
        $p = ([string]$Item.Path).Trim().TrimEnd('\', '/').ToLowerInvariant()
        return "$kind|path|$p"
    }
    $srv = ([string]$Item.Server).Trim().ToLowerInvariant()
    if ([string]$Item.Instance) { $srv = $srv + '\' + ([string]$Item.Instance).Trim().ToLowerInvariant() }
    $port = 0
    try { $port = [int]$Item.Port } catch { $port = 0 }
    return "$kind|srv|$srv|$port|$(([string]$Item.Database).Trim().ToLowerInvariant())"
}

# Разбор файла списка информационных баз 1С (ibases.v8i).
# Формат: секции [Имя], внутри строка Connect=File="путь"; или
# Connect=Srvr="сервер";Ref="имя базы";. Ничего не изменяем, только читаем.
function Read-1CListFile {
    param([string]$Path)
    $found = New-Object System.Collections.ArrayList
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return @() }
    $text = ''
    try { $text = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8) } catch { return @() }
    $section = ''
    foreach ($raw in ($text -split "\r?\n")) {
        $line = $raw.Trim()
        if (-not $line) { continue }
        if ($line -match '^\[(.+)\]$') { $section = $Matches[1].Trim(); continue }
        if ($line -match '^Connect\s*=\s*(.+)$') {
            $connect = $Matches[1].Trim()
            $name = $section
            if ($connect -match 'File\s*=\s*"([^"]+)"') {
                $p = $Matches[1]
                if (-not $name) { $name = [System.IO.Path]::GetFileNameWithoutExtension($p.TrimEnd('\', '/')) }
                $st = 'Найдена из списка 1С'
                try { if (-not (Test-Path -LiteralPath $p)) { $st = 'В списке 1С, папка не найдена' } } catch { }
                [void]$found.Add((New-FoundDb -Name $name -Kind 'OneC' -Location $p -Status $st -Source '1С: список баз' -Path $p))
            } else {
                # Разбираем Srvr и Ref независимо: $Matches перезаписывается
                # каждым совпадением, поэтому используем [regex]::Match.
                $mSrv = [regex]::Match($connect, 'Srvr\s*=\s*"([^"]+)"')
                $mRef = [regex]::Match($connect, 'Ref\s*=\s*"([^"]+)"')
                if (-not $mSrv.Success -or -not $mRef.Success) { continue }
                $srv = $mSrv.Groups[1].Value
                $ref = $mRef.Groups[1].Value
                if (-not $name) { $name = $ref }
                [void]$found.Add((New-FoundDb -Name $name -Kind 'OneC' -Location "$srv\$ref" -Status 'Найдена из списка 1С' -Source '1С: список баз' -Server $srv -Database $ref))
            }
        }
    }
    return @($found.ToArray())
}

# Поиск папок с файловой базой 1С (1Cv8.1CD). Глубина и число каталогов
# ограничены, чтобы полное сканирование диска не превращалось в бесконечное.
# Определение файловой базы по заголовку, а не по расширению: .db или .dbf без верной сигнатуры
# базой не считаются (иначе в список попадал бы любой файл с таким расширением).
function Get-FileDbKind([string]$FilePath) {
    $ext = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    if (@('.sqlite', '.sqlite3', '.db', '.db3', '.s3db', '.sdb', '.mdb', '.accdb', '.dbf') -notcontains $ext) { return '' }
    $fs = $null
    try {
        $fs = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $len = $fs.Length
        if ($len -lt 32) { return '' }
        $h = New-Object byte[] 32
        $n = $fs.Read($h, 0, 32)
        if ($n -lt 32) { return '' }
        if ($ext -eq '.dbf') {
            $v = $h[0]
            $okVer = @(0x02, 0x03, 0x04, 0x05, 0x30, 0x31, 0x32, 0x43, 0x63, 0x83, 0x8B, 0xCB, 0xF5, 0xFB) -contains $v
            $hdrLen = [int]$h[8] + 256 * [int]$h[9]
            $recLen = [int]$h[10] + 256 * [int]$h[11]
            if ($okVer -and $h[2] -ge 1 -and $h[2] -le 12 -and $h[3] -ge 1 -and $h[3] -le 31 -and $hdrLen -ge 33 -and $recLen -ge 1 -and $len -ge $hdrLen) {
                $rest = $len - $hdrLen
                if (($rest % $recLen) -le 1) { return 'DBF' }
            }
            return ''
        }
        if (@('.mdb', '.accdb') -contains $ext) {
            $sig = [System.Text.Encoding]::ASCII.GetString($h, 4, 15)
            if ($sig -eq 'Standard Jet DB' -or $sig -eq 'Standard ACE DB') { return 'Access' }
            return ''
        }
        $sq = [System.Text.Encoding]::ASCII.GetString($h, 0, 15)
        if ($sq -eq 'SQLite format 3' -and $h[15] -eq 0) { return 'SQLite' }
        return ''
    } catch { return '' } finally { if ($fs) { $fs.Dispose() } }
}

function Find-1CFileBases {
    param(
        [string[]]$Roots,
        [int]$MaxDepth = 3,
        [int]$MaxDirs = 5000
    )
    $found = New-Object System.Collections.ArrayList
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $visited = 0
    foreach ($root in @($Roots)) {
        if (-not $root) { continue }
        if (-not (Test-Path -LiteralPath $root)) { continue }
        $queue = New-Object System.Collections.Queue
        $queue.Enqueue([pscustomobject]@{ Path = $root; Depth = 0 })
        while ($queue.Count -gt 0 -and $visited -lt $MaxDirs) {
            $cur = $queue.Dequeue()
            $visited++
            $dir = [string]$cur.Path
            if (-not $seen.Add($dir)) { continue }
            try {
                $marker = Join-Path $dir '1Cv8.1CD'
                if (Test-Path -LiteralPath $marker) {
                    $name = Split-Path -Leaf $dir
                    if (-not $name) { $name = $dir }
                    $key = (Get-FoundDbKey (New-FoundDb -Name $name -Kind 'OneC' -Location $dir -Path $dir))
                    if (-not $seen.Contains('K:' + $key)) {
                        [void]$seen.Add('K:' + $key)
                        [void]$found.Add((New-FoundDb -Name $name -Kind 'OneC' -Location $dir -Status 'Найдена на диске' -Source 'Файловая база 1С' -Path $dir))
                    }
                }
            } catch { }
            # SQLite / Access / DBF в этой папке (по заголовку файла). Одна запись на папку.
            try {
                $kinds = New-Object 'System.Collections.Generic.SortedSet[string]'
                $cnt = 0
                foreach ($ff in [System.IO.Directory]::EnumerateFiles($dir)) {
                    if (++$cnt -gt 300) { break }
                    $fk = Get-FileDbKind $ff
                    if ($fk) { [void]$kinds.Add($fk) }
                }
                if ($kinds.Count -gt 0) {
                    $fname = Split-Path -Leaf $dir
                    if (-not $fname) { $fname = $dir }
                    $kindText = ($kinds -join ', ')
                    $fkey = (Get-FoundDbKey (New-FoundDb -Name $fname -Kind 'File' -Location $dir -Path $dir))
                    if (-not $seen.Contains('K:' + $fkey)) {
                        [void]$seen.Add('K:' + $fkey)
                        [void]$found.Add((New-FoundDb -Name ($fname + ' (' + $kindText + ')') -Kind 'File' -Location $dir -Status 'Найдена на диске (копируется как файл: закройте программу, использующую базу)' -Source ('Файловая база ' + $kindText) -Path $dir))
                    }
                }
            } catch { }
            if ([int]$cur.Depth -ge $MaxDepth) { continue }
            try {
                foreach ($sub in [System.IO.Directory]::EnumerateDirectories($dir)) {
                    # Пропускаем служебные и скрытые системные каталоги.
                    $leaf = [System.IO.Path]::GetFileName($sub)
                    if ($leaf -match '^(\$Recycle\.Bin|System Volume Information|Windows|WinSxS|node_modules|\.git)$') { continue }
                    $queue.Enqueue([pscustomobject]@{ Path = $sub; Depth = ([int]$cur.Depth + 1) })
                }
            } catch { }
        }
    }
    return @($found.ToArray())
}

# Папки в корне локальных дисков с типичными именами (1C, Base, Базы,
# Бухгалтерия и т.п.). Так находятся каталоги вроде C:\1CBase, которые
# не входят в стандартные места установки. Смотрим только верхний уровень
# и только имена по шаблону - весь диск не обходим.
function Test-LooksLikeBaseFolder([string]$Name) {
    if (-not $Name) { return $false }
    $n = $Name.ToLowerInvariant()
    foreach ($t in @('1c', '1с', 'base', 'bases', 'баз', 'бух', 'backup', 'бэкап', 'резерв')) {
        if ($n.Contains($t)) { return $true }
    }
    return $false
}

function Get-DriveHints {
    $out = New-Object System.Collections.ArrayList
    if ($env:OS -ne 'Windows_NT') { return @() }
    try {
        $drives = @([System.IO.DriveInfo]::GetDrives() | Where-Object { $_.DriveType -eq 'Fixed' -and $_.IsReady })
    } catch { return @() }
    foreach ($d in $drives) {
        try {
            $dirs = @(Get-ChildItem -LiteralPath $d.RootDirectory.FullName -Directory -ErrorAction SilentlyContinue)
        } catch { continue }
        foreach ($dir in $dirs) {
            if (Test-LooksLikeBaseFolder ([string]$dir.Name)) { [void]$out.Add([string]$dir.FullName) }
        }
    }
    return @($out.ToArray())
}

# Каталоги, которые проверяются по умолчанию. Полный перебор всех дисков
# не выполняется: только типичные места установки и папки пользователя.
function Get-DiscoveryRoots {
    param([string[]]$Extra = @())
    $list = New-Object System.Collections.ArrayList
    $add = {
        param($p)
        if (-not $p) { return }
        try {
            if (Test-Path -LiteralPath $p) {
                $full = (Resolve-Path -LiteralPath $p).Path
                foreach ($x in $list) { if ($x -eq $full) { return } }
                [void]$list.Add($full)
            }
        } catch { }
    }
    # Каталоги установки программ сюда не входят: файловые базы там не лежат,
    # а обход Program Files на каждом запуске заметно замедлил бы поиск.
    # Порядок важен: лимит числа просмотренных папок общий, поэтому сначала
    # идут папки, выбранные пользователем, и типичные каталоги с базами,
    # а общие папки документов - в конце.
    foreach ($p in @($Extra)) { & $add $p }
    if ($env:SystemDrive) {
        & $add (Join-Path $env:SystemDrive '1C')
        & $add (Join-Path $env:SystemDrive 'Base')
        & $add (Join-Path $env:SystemDrive 'Bases')
    }
    foreach ($p in @(Get-DriveHints)) { & $add $p }
    & $add $env:PUBLIC
    & $add ([Environment]::GetFolderPath('MyDocuments'))
    return @($list.ToArray())
}

# Службы Windows: MySQL, MariaDB, PostgreSQL, MSSQL. Только чтение.
function Get-DbServiceHints {
    $result = New-Object System.Collections.ArrayList
    if ($env:OS -ne 'Windows_NT') { return @() }
    try {
        $svc = @(Get-Service -ErrorAction Stop)
    } catch { return @() }
    foreach ($s in $svc) {
        $n = [string]$s.Name
        $kind = ''
        $port = 0
        $instance = ''
        if ($n -match '^(MySQL)(\d*)$') { $kind = 'MySQL'; $port = 3306 }
        elseif ($n -match '^MariaDB') { $kind = 'MariaDB'; $port = 3306 }
        elseif ($n -match '^postgresql-x64-(\d+)$' -or $n -match '^postgresql-(\d+)$' -or $n -match '^pgsql') { $kind = 'PostgreSQL'; $port = 5432 }
        # У именованного экземпляра порт динамический, поэтому порт не проверяем.
        elseif ($n -match '^MSSQL\$(.+)$') { $kind = 'MSSQL'; $port = 0; $instance = $Matches[1] }
        elseif ($n -match '^MSSQLSERVER$') { $kind = 'MSSQL'; $port = 1433 }
        if (-not $kind) { continue }
        $running = ("$($s.Status)" -eq 'Running')
        $status = if ($running) { 'Сервер найден' } else { 'Служба остановлена' }
        $loc = 'localhost'
        if ($instance) { $loc = "localhost\$instance" }
        [void]$result.Add((New-FoundDb -Name $n -Kind $kind -Location $loc -Status $status -Source 'Служба Windows' -Server 'localhost' -Port $port -Instance $instance))
    }
    return @($result.ToArray())
}

# Каталоги установки серверов: на случай, если служба не зарегистрирована, но
# сервер установлен. Проверяются только конкретные пути, без глубокого обхода.
function Get-InstallHints {
    $result = New-Object System.Collections.ArrayList
    if ($env:OS -ne 'Windows_NT') { return @() }
    $roots = @()
    if ($env:ProgramFiles) { $roots += [string]$env:ProgramFiles }
    if (${env:ProgramFiles(x86)}) { $roots += [string]${env:ProgramFiles(x86)} }
    foreach ($pf in $roots) {
        $sets = @(
            @{ Dir = (Join-Path $pf 'MySQL'); Filter = 'MySQL Server*'; Exe = 'bin\mysqld.exe'; Kind = 'MySQL' },
            @{ Dir = (Join-Path $pf 'MariaDB'); Filter = 'MariaDB*'; Exe = 'bin\mysqld.exe'; Kind = 'MariaDB' },
            @{ Dir = (Join-Path $pf 'PostgreSQL'); Filter = '*'; Exe = 'bin\pg_ctl.exe'; Kind = 'PostgreSQL' }
        )
        foreach ($set in $sets) {
            try {
                if (-not (Test-Path -LiteralPath $set.Dir)) { continue }
                $dirs = @(Get-ChildItem -LiteralPath $set.Dir -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like $set.Filter })
            } catch { continue }
            foreach ($d in $dirs) {
                $exe = Join-Path $d.FullName $set.Exe
                if (-not (Test-Path -LiteralPath $exe)) { continue }
                [void]$result.Add((New-FoundDb -Name $d.Name -Kind $set.Kind -Location 'localhost' -Status 'Установлен, служба не запущена' -Source 'Каталог установки' -Server 'localhost'))
            }
        }
        try {
            $ms = Join-Path $pf 'Microsoft SQL Server'
            if (Test-Path -LiteralPath $ms) {
                $dirs = @(Get-ChildItem -LiteralPath $ms -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'MSSQL*' })
                foreach ($d in $dirs) {
                    $exe = Join-Path $d.FullName 'MSSQL\Binn\sqlservr.exe'
                    if (-not (Test-Path -LiteralPath $exe)) { continue }
                    $inst = ''
                    if ($d.Name -match '\.(.+)$') { $inst = $Matches[1]; if ($inst -eq 'MSSQLSERVER') { $inst = '' } }
                    $loc = 'localhost'
                    if ($inst) { $loc = "localhost\$inst" }
                    [void]$result.Add((New-FoundDb -Name $d.Name -Kind 'MSSQL' -Location $loc -Status 'Установлен, служба не запущена' -Source 'Каталог установки' -Server 'localhost' -Port 0 -Instance $inst))
                }
            }
        } catch { }
    }
    return @($result.ToArray())
}

# Экземпляры SQL Server из реестра - на случай, когда служба называется иначе.
function Get-SqlServerInstances {
    $result = New-Object System.Collections.ArrayList
    if ($env:OS -ne 'Windows_NT') { return @() }
    try {
        $base = 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL'
        if (-not (Test-Path $base)) { return @() }
        $props = Get-ItemProperty -Path $base -ErrorAction Stop
        foreach ($p in $props.PSObject.Properties) {
            if ($p.Name -like 'PS*') { continue }
            $inst = if ($p.Name -eq 'MSSQLSERVER') { '' } else { $p.Name }
            $loc = if ($inst) { "localhost\$inst" } else { 'localhost' }
            $port = if ($inst) { 0 } else { 1433 }
            [void]$result.Add((New-FoundDb -Name $(if ($inst) { "MSSQL`$$inst" } else { 'MSSQLSERVER' }) -Kind 'MSSQL' -Location $loc -Status 'Сервер найден' -Source 'Реестр' -Server 'localhost' -Port $port -Instance $inst))
        }
    } catch { }
    return @($result.ToArray())
}

# Клиентская утилита для чтения списка баз. Если её нет, обнаружение
# сервера всё равно показывается, но список баз получить нельзя.
function Get-DiscoveryClient([string]$Kind) {
    $names = switch ($Kind) {
        'MySQL' { @('mysql.exe', 'mysql') }
        'MariaDB' { @('mysql.exe', 'mysql', 'mariadb.exe', 'mariadb') }
        'PostgreSQL' { @('psql.exe', 'psql') }
        'MSSQL' { @('sqlcmd.exe', 'sqlcmd') }
        default { @() }
    }
    foreach ($n in $names) {
        try {
            $c = Get-Command -Name $n -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($c) { return [string]$c.Source }
        } catch { }
    }
    # Не в PATH: стандартные каталоги установки (самая свежая версия)
    $pfs = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ }
    $pats = switch ($Kind) {
        'MySQL' { @('MySQL\*\bin\mysql.exe') }
        'MariaDB' { @('MariaDB*\bin\mysql.exe', 'MariaDB*\bin\mariadb.exe', 'MySQL\*\bin\mysql.exe') }
        'PostgreSQL' { @('PostgreSQL\*\bin\psql.exe') }
        'MSSQL' { @('Microsoft SQL Server\Client SDK\ODBC\*\Tools\Binn\sqlcmd.exe', 'Microsoft SQL Server\*\Tools\Binn\sqlcmd.exe') }
        default { @() }
    }
    foreach ($pf in $pfs) {
        foreach ($pt in $pats) {
            try {
                $hit = @(Get-Item -Path (Join-Path $pf $pt) -ErrorAction SilentlyContinue | Sort-Object FullName -Descending | Select-Object -First 1)
                if ($hit.Count -gt 0) { return [string]$hit[0].FullName }
            } catch { }
        }
    }
    return ''
}
function Invoke-DiscoveryProcess {
    param([string]$FilePath, [string[]]$Arguments, [hashtable]$Environment = @{}, [int]$TimeoutSec = 25)
    $out = ''
    $err = ''
    $code = -1
    $timedOut = $false
    $p = $null
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $FilePath
        # Аргументы собираем по правилам CommandLineToArgvW
        $parts = foreach ($a in @($Arguments)) {
            $s = [string]$a
            if ($s -eq '') { '""' }
            elseif ($s -match '[\s"]') { '"' + (($s -replace '(\\*)"', '$1$1\"') -replace '(\\+)$', '$1$1') + '"' }
            else { $s }
        }
        $psi.Arguments = ($parts -join ' ')
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.RedirectStandardInput = $true     # клиент не сможет ждать ввода пароля с консоли
        $utf8 = New-Object System.Text.UTF8Encoding($false)
        $psi.StandardOutputEncoding = $utf8
        $psi.StandardErrorEncoding = $utf8
        foreach ($k in @($Environment.Keys)) { $psi.EnvironmentVariables[[string]$k] = [string]$Environment[$k] }
        $p = New-Object System.Diagnostics.Process
        $p.StartInfo = $psi
        [void]$p.Start()
        $p.StandardInput.Close()
        $so = $p.StandardOutput.ReadToEndAsync()
        $se = $p.StandardError.ReadToEndAsync()
        if (-not $p.WaitForExit($TimeoutSec * 1000)) {
            $timedOut = $true
            try { $p.Kill() } catch { }
            [void]$p.WaitForExit(5000)
        }
        if (-not $timedOut) { [void]$p.WaitForExit() }
        try { $out = [string]$so.Result } catch { $out = '' }
        try { $err = [string]$se.Result } catch { $err = '' }
        if ($timedOut) { $code = -2; $err = 'нет ответа за ' + $TimeoutSec + ' с' } else { $code = $p.ExitCode }
    } catch {
        $err = $_.Exception.Message
        $code = -1
    } finally {
        if ($p) { try { $p.Dispose() } catch { } }
    }
    return [pscustomobject]@{ Code = $code; Output = $out; Error = $err; TimedOut = $timedOut }
}

function Get-ServerDatabases {
    param($Item, $Credential)
    $kind = [string]$Item.Kind
    $hostName = [string]$Item.Server
    if (-not $hostName) { $hostName = 'localhost' }
    $port = 0
    try { $port = [int]$Item.Port } catch { $port = 0 }
    $client = Get-DiscoveryClient $kind
    if (-not $client) {
        return [pscustomobject]@{ Ok = $false; Names = @(); Error = 'не найден клиент для чтения списка баз' }
    }
    $user = ''
    $pass = ''
    if ($Credential) { $user = [string]$Credential.User; $pass = [string]$Credential.Password }
    $res = $null
    if ($kind -eq 'MySQL' -or $kind -eq 'MariaDB') {
        if (-not $user) { return [pscustomobject]@{ Ok = $false; Names = @(); Error = 'нужны учётные данные' } }
        $a = @('--host=' + $hostName)
        if ($port -gt 0) { $a += ('--port=' + $port) }
        $a += @('--user=' + $user, '--connect-timeout=10', '--default-character-set=utf8mb4', '--batch', '--skip-column-names', '-e', 'SHOW DATABASES')
        $envs = @{}
        if ($pass) { $envs['MYSQL_PWD'] = $pass }
        $res = Invoke-DiscoveryProcess -FilePath $client -Arguments $a -Environment $envs
    } elseif ($kind -eq 'PostgreSQL') {
        if (-not $user) { return [pscustomobject]@{ Ok = $false; Names = @(); Error = 'нужны учётные данные' } }
        $a = @('-w', '-h', $hostName)   # -w: никогда не спрашивать пароль в консоли (иначе опрос зависал)
        if ($port -gt 0) { $a += @('-p', [string]$port) }
        $a += @('-U', $user, '-d', 'postgres', '-t', '-A', '-c', 'SELECT datname FROM pg_database WHERE NOT datistemplate')
        $envs = @{ PGCONNECT_TIMEOUT = '10'; PGCLIENTENCODING = 'UTF8' }
        if ($pass) { $envs['PGPASSWORD'] = $pass }
        $res = Invoke-DiscoveryProcess -FilePath $client -Arguments $a -Environment $envs
    } elseif ($kind -eq 'MSSQL') {
        $srv = $hostName
        if ([string]$Item.Instance) { $srv = $srv + '\' + [string]$Item.Instance }
        # -b: при ошибке запроса код возврата ненулевой (иначе текст ошибки принимался бы за имена баз)
        $a = @('-S', $srv, '-b', '-l', '10', '-f', '65001', '-h', '-1', '-W', '-Q', 'SET NOCOUNT ON; SELECT name FROM sys.databases WHERE database_id > 4')
        $envs = @{}
        if (-not $user) { $a += '-E' }
        else {
            # Пароль передаётся через SQLCMDPASSWORD, а не в командной строке
            $a += @('-U', $user)
            $envs['SQLCMDPASSWORD'] = $pass
        }
        $res = Invoke-DiscoveryProcess -FilePath $client -Arguments $a -Environment $envs
    } else {
        return [pscustomobject]@{ Ok = $false; Names = @(); Error = 'неизвестный тип' }
    }
    if (-not $res -or [int]$res.Code -ne 0) {
        $msg = ''
        if ($res) { $msg = ([string]$res.Error).Trim(); if (-not $msg) { $msg = ([string]$res.Output).Trim() } }
        if (-not $msg) { $msg = 'клиент не вернул список баз' }
        if ($msg.Length -gt 160) { $msg = $msg.Substring(0, 160) }
        $msg = ($msg -split "\r?\n")[0]
        return [pscustomobject]@{ Ok = $false; Names = @(); Error = $msg }
    }
    $names = New-Object System.Collections.ArrayList
    foreach ($line in (([string]$res.Output) -split "\r?\n")) {
        $v = $line.Trim()
        if (-not $v) { continue }
        if ($Script:DiscoverySystemDb -contains $v.ToLowerInvariant()) { continue }
        if (-not ($names -contains $v)) { [void]$names.Add($v) }
    }
    return [pscustomobject]@{ Ok = $true; Names = @($names.ToArray()); Error = '' }
}

# Быстрая проверка ранее найденного источника: существует ли путь или отвечает ли порт.
# Полное сканирование диска при этом не выполняется. Возвращает статус; подтверждённые раньше
# свойства («нужны учётные данные», «нет клиента») не превращаются в «Найдена».
function Get-QuickStatus($Item) {
    $old = [string]$Item.Status
    $bad = ($old -like 'Недоступна*' -or $old -like 'Не найдена*' -or $old -like 'Сервер не отвечает*' -or $old -like 'Сервер отвечает*')
    if ([string]$Item.Path) {
        $exists = $false
        try { $exists = [bool](Test-Path -LiteralPath ([string]$Item.Path)) } catch { }
        if (-not $exists) { return 'Недоступна: путь не найден или недоступен' }
        if ($bad -or -not $old) { return 'Найдена' }
        return $old
    }
    $hostName = [string]$Item.Server
    if (-not $hostName) { return 'Требуется ручная проверка' }
    $port = 0
    try { $port = [int]$Item.Port } catch { $port = 0 }
    if ($port -le 0) {
        # Именованный экземпляр / кластер 1С: порт неизвестен, живость без входа не проверить.
        # Прежний статус сохраняем и не выдаём его за свежеподтверждённый.
        if ($old) { return $old }
        return 'Требуется ручная проверка'
    }
    $client = New-Object System.Net.Sockets.TcpClient
    $alive = $false
    try {
        $iar = $client.BeginConnect($hostName, $port, $null, $null)
        if ($iar.AsyncWaitHandle.WaitOne(700)) { $client.EndConnect($iar); $alive = $true }
    } catch { $alive = $false } finally { try { $client.Close() } catch { } }
    if (-not $alive) { return 'Сервер не отвечает (остановлен или порт закрыт)' }
    if ($bad -or -not $old) {
        # Порт открыт, но базы на нём без входа не подтвердить
        if ([string]$Item.Database) { return 'Найдена' }
        return 'Сервер отвечает - требуется полная проверка'
    }
    return $old
}

function Test-FoundDbAlive($Item) {
    if ($null -eq $Item) { return $false }
    $s = Get-QuickStatus $Item
    return -not ($s -like 'Недоступна*' -or $s -like 'Сервер не отвечает*')
}

# Объединение результатов с кэшем. В режиме Full отсутствующие источники
# помечаются как «Не найдена», но не удаляются: задания не трогаем.
# В режиме Quick статусы непроверенных источников сохраняются как есть.
function Merge-FoundItems {
    param($Existing, $New, [string]$Mode = 'Full')
    $map = [ordered]@{}
    foreach ($e in @($Existing)) {
        if ($null -eq $e) { continue }
        $k = Get-FoundDbKey $e
        if (-not $k) { continue }
        $map[$k] = $e
    }
    foreach ($n in @($New)) {
        if ($null -eq $n) { continue }
        $k = Get-FoundDbKey $n
        if (-not $k) { continue }
        $map[$k] = $n
    }
    if ($Mode -eq 'Full') {
        $newKeys = @{}
        foreach ($n in @($New)) { if ($n) { $newKeys[(Get-FoundDbKey $n)] = $true } }
        foreach ($k in @($map.Keys)) {
            if ($newKeys.ContainsKey($k)) { continue }
            $old = $map[$k]
            $copy = New-FoundDb -Name $old.Name -Kind $old.Kind -Location $old.Location -Status 'Не найдена' -Source $old.Source -Path $old.Path -Server $old.Server -Port $old.Port -Instance $old.Instance -Database $old.Database
            $map[$k] = $copy
        }
    }
    $list = New-Object System.Collections.ArrayList
    foreach ($k in @($map.Keys)) {
        if ($map[$k]) { [void]$list.Add($map[$k]) }
    }
    $arr = @($list.ToArray())
    if ($arr.Count -gt 1) {
        $arr = @($arr | Sort-Object -Property Kind, Name)
    }
    return $arr
}

# Основная точка входа. Возвращает массив найденных источников.
# Ничего не изменяет на диске и на серверах.
function Invoke-Discovery {
    param(
        [ValidateSet('Quick', 'Full')][string]$Mode = 'Quick',
        [string[]]$Roots = @(),
        [array]$Known = @(),
        [array]$Connections = @(),
        [int]$MaxDepth = 3,
        [int]$MaxDirs = 5000
    )
    $result = New-Object System.Collections.ArrayList
    $now = Get-Date

    if ($Mode -eq 'Quick') {
        # Быстрый режим: проверяем только то, что уже было найдено раньше.
        foreach ($k in @($Known)) {
            if ($null -eq $k) { continue }
            $status = Get-QuickStatus $k
            [void]$result.Add((New-FoundDb -Name $k.Name -Kind $k.Kind -Location $k.Location -Status $status -Source $k.Source -Path $k.Path -Server $k.Server -Port $k.Port -Instance $k.Instance -Database $k.Database))
        }
        return @($result.ToArray())
    }

    # Полное сканирование: службы и реестр (Windows), затем файловые базы.
    $servers = New-Object System.Collections.ArrayList
    foreach ($s in @(Get-DbServiceHints)) { [void]$servers.Add($s) }
    foreach ($s in @(Get-SqlServerInstances)) { [void]$servers.Add($s) }
    # Каталоги установки добавляем только для тех типов, которые не нашлись
    # как служба или экземпляр в реестре, чтобы не показывать сервер дважды.
    $knownKinds = @($servers | ForEach-Object { [string]$_.Kind })
    foreach ($h in @(Get-InstallHints)) {
        if ($knownKinds -contains [string]$h.Kind) { continue }
        [void]$servers.Add($h)
        $knownKinds += [string]$h.Kind
    }

    # Убираем дубли серверов, найденных и службой, и реестром.
    $uniq = [ordered]@{}
    foreach ($s in $servers) {
        $k = (Get-FoundDbKey $s)
        if (-not $uniq.Contains($k)) { $uniq[$k] = $s }
    }
    foreach ($srv in @($uniq.Values)) {
        $cred = $null
        foreach ($c in @($Connections)) {
            if ($null -eq $c) { continue }
            $ck = [string]$c.Kind
            $sk = [string]$srv.Kind
            if ($ck -eq 'MySQL' -and $sk -eq 'MariaDB') { $ok = $true } elseif ($ck -eq 'MariaDB' -and $sk -eq 'MySQL') { $ok = $true } else { $ok = ($ck -eq $sk) }
            if (-not $ok) { continue }
            $ch = ([string]$c.Host).Trim().ToLowerInvariant()
            $sh = ([string]$srv.Server).Trim().ToLowerInvariant()
            $local = @('localhost', '127.0.0.1', '.', '::1')
            if ($env:COMPUTERNAME) { $local += ([string]$env:COMPUTERNAME).ToLowerInvariant() }
            if (-not ($ch -eq $sh -or ($local -contains $ch -and $local -contains $sh))) { continue }
            if ([int]$c.Port -gt 0 -and [int]$srv.Port -gt 0 -and [int]$c.Port -ne [int]$srv.Port) { continue }
            $cred = $c
            break
        }
        if (([string]$srv.Status) -notlike '*найден*') {
            [void]$result.Add((New-FoundDb -Name $srv.Name -Kind ([string]$srv.Kind) -Location $srv.Location -Status ([string]$srv.Status) -Source $srv.Source -Server ([string]$srv.Server) -Port ([int]$srv.Port) -Instance ([string]$srv.Instance)))
            continue
        }
        $dbList = Get-ServerDatabases -Item $srv -Credential $cred
        if ($dbList.Ok -and @($dbList.Names).Count -gt 0) {
            foreach ($db in @($dbList.Names)) {
                $loc = [string]$srv.Location
                [void]$result.Add((New-FoundDb -Name ([string]$db) -Kind ([string]$srv.Kind) -Location $loc -Status 'Найдена' -Source ('Сервер: ' + $srv.Source) -Server ([string]$srv.Server) -Port ([int]$srv.Port) -Instance ([string]$srv.Instance) -Database ([string]$db)))
            }
        } else {
            $st = if ($cred) { 'Не удалось получить список баз: ' + [string]$dbList.Error } else { 'Сервер найден — нужны учётные данные' }
            if ($st.Length -gt 180) { $st = $st.Substring(0, 180) }
            [void]$result.Add((New-FoundDb -Name $srv.Name -Kind ([string]$srv.Kind) -Location $srv.Location -Status $st -Source $srv.Source -Server ([string]$srv.Server) -Port ([int]$srv.Port) -Instance ([string]$srv.Instance)))
        }
    }

    # Файловые базы 1С: список зарегистрированных баз и поиск по каталогам.
    $listCandidates = New-Object System.Collections.ArrayList
    if ($env:APPDATA) { [void]$listCandidates.Add((Join-Path $env:APPDATA '1C\1CEStart\ibases.v8i')) }
    if ($env:LOCALAPPDATA) { [void]$listCandidates.Add((Join-Path $env:LOCALAPPDATA '1C\1CEStart\ibases.v8i')) }
    if ($env:ProgramData) { [void]$listCandidates.Add((Join-Path $env:ProgramData '1C\1CEStart\ibases.v8i')) }
    foreach ($lf in @($listCandidates)) {
        foreach ($item in @(Read-1CListFile -Path $lf)) { [void]$result.Add($item) }
    }
    $scanRoots = @($Roots)
    if ($scanRoots.Count -eq 0) { $scanRoots = @(Get-DiscoveryRoots) }
    foreach ($item in @(Find-1CFileBases -Roots $scanRoots -MaxDepth $MaxDepth -MaxDirs $MaxDirs)) { [void]$result.Add($item) }

    # Убираем повторы внутри одного прохода.
    $final = [ordered]@{}
    foreach ($r in @($result)) {
        $k = Get-FoundDbKey $r
        if (-not $k) { continue }
        if ($final.Contains($k)) {
            # Более информативный статус важнее: «Найдена» вместо «из списка».
            if ($r.Status -like 'Найдена*' -and $final[$k].Status -notlike 'Найдена*') { $final[$k] = $r }
        } else { $final[$k] = $r }
    }
    $arr = @($final.Values)
    if ($arr.Count -gt 1) { $arr = @($arr | Sort-Object -Property Kind, Name) }
    return $arr
}
