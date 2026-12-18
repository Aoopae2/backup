# Проверка механизмов безопасности движка (версия 1.3.2.1): маскировка паролей, безопасные пути,
# уникальные имена дампов, ротация, атомарная запись, распознавание файловых баз по заголовку.
# Функции берутся из настоящих файлов проекта (через разбор AST). Требуется Windows PowerShell 5.1 или новее.
param([string]$ProjectDir = (Split-Path $PSScriptRoot -Parent))

$ErrorActionPreference = 'Stop'
$script:Pass = 0
$script:Fail = 0
$script:Log = New-Object System.Collections.Generic.List[string]
function Check([string]$Name, [bool]$Ok, [string]$Details = '') {
    if ($Ok) { $script:Pass++; $script:Log.Add("PASS  $Name") }
    else { $script:Fail++; $script:Log.Add("FAIL  $Name  $Details") }
}
function Get-FunctionText([string]$File, [string[]]$Names) {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $ProjectDir $File), [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) { throw "Ошибки разбора $File" }
    $found = @{}
    foreach ($fn in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $found[$fn.Name] = $fn.Extent.Text }
    $parts = @()
    foreach ($n in $Names) {
        if (-not $found.ContainsKey($n)) { throw "Функция $n не найдена в $File" }
        $parts += $found[$n]
    }
    return ($parts -join "`n`n")
}
function Get-ScriptVarLine([string]$File, [string]$VarName) {
    $line = (Get-Content -LiteralPath (Join-Path $ProjectDir $File) -Encoding UTF8 | Where-Object { $_ -match ('^\$Script:' + $VarName + '\s*=') } | Select-Object -First 1)
    if (-not $line) { throw "Переменная $VarName не найдена в $File" }
    return $line
}

$script:Logs = New-Object System.Collections.Generic.List[string]
function Write-Log { param($Text, $Level = 'INFO') $script:Logs.Add("$Level $Text") }
$Script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$Script:Secrets = New-Object System.Collections.Generic.List[string]
$Script:UsedNames = @{}
Invoke-Expression (Get-ScriptVarLine 'Backup-Databases.ps1' 'StampRegex')
Invoke-Expression (Get-ScriptVarLine 'Backup-Databases.ps1' 'BackupNameRegex')
. ([scriptblock]::Create((Get-FunctionText 'Backup-Databases.ps1' @('Register-Secret', 'Hide-Secrets', 'Write-FileAtomic', 'Get-UniqueFileName', 'Test-SafeRelPath', 'Get-StampDate', 'Get-GfsKeep', 'Select-StampsToDelete', 'Remove-OldLocalBackups', 'Get-MySqlTlsOptionLine'))))
. ([scriptblock]::Create((Get-FunctionText 'Discovery.ps1' @('Get-FileDbKind'))))

$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('dbbk_safety_' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $tmp -Force
try {
    # --- 1. Маскировка секретов
    Register-Secret 'P@ss word"1'
    $masked = Hide-Secrets 'ошибка: вход с паролем P@ss word"1 отклонён'
    Check 'пароль с пробелом и кавычкой скрыт в тексте' ($masked -notmatch 'P@ss' -and $masked -match '\*\*\*\*\*') $masked
    Register-Secret 'ab'
    Check 'слишком короткий секрет не регистрируется (не портит лог)' ((Hide-Secrets 'abcabc') -eq 'abcabc')
    Register-Secret 'пароль/с:символами'
    Check 'URL-кодированная форма пароля тоже скрыта' ((Hide-Secrets ([Uri]::EscapeDataString('пароль/с:символами'))) -match '\*\*\*\*\*')
    # --- TLS options: MySQL and MariaDB clients do not share the same option spelling on all supported versions
    Check 'MariaDB требует TLS через совместимый параметр ssl=1' ((Get-MySqlTlsOptionLine 'mariadb-dump Ver 10.19 Distrib 10.11.8-MariaDB') -match '(?m)^ssl=1$')
    Check 'MySQL 8 требует TLS через ssl-mode=REQUIRED' ((Get-MySqlTlsOptionLine 'mysqldump Ver 8.0.36 for Win64') -match '(?m)^ssl-mode=REQUIRED$')
    Check 'MySQL 5.6 использует параметр старого клиента ssl=1' ((Get-MySqlTlsOptionLine 'mysqldump Ver 10.13 Distrib 5.6.51') -match '(?m)^ssl=1$')
    $unknownVersionRejected = $false
    try { [void](Get-MySqlTlsOptionLine 'unknown client build') } catch { $unknownVersionRejected = $true }
    Check 'неизвестная версия клиента не получает случайный TLS-параметр' $unknownVersionRejected

    # --- 2. Безопасные относительные пути
    foreach ($ok in @('a.sql', 'dir\b.sql', 'dir/b.sql', 'База 1.sql')) { Check "путь допустим: $ok" (Test-SafeRelPath $ok) }
    foreach ($bad in @('..\x', 'a\..\..\x', 'C:\Windows\x', '\\srv\share\x', '/etc/passwd', '', 'a:b')) { Check "путь отвергнут: '$bad'" (-not (Test-SafeRelPath $bad)) }

    # --- 3. Уникальные имена дампов (две базы -> одно безопасное имя)
    $u1 = Get-UniqueFileName $tmp 'my_db' '.sql'
    $u2 = Get-UniqueFileName $tmp 'my_db' '.sql'
    $u3 = Get-UniqueFileName $tmp 'my_db' '.sql'
    Check 'имена дампов не совпадают' ($u1 -ne $u2 -and $u2 -ne $u3 -and $u1 -ne $u3) "$u1 $u2 $u3"
    Check 'первое имя без суффикса' ($u1 -eq 'my_db.sql')

    # --- 4. Атомарная запись
    $f = Join-Path $tmp 'state.json'
    Write-FileAtomic $f '{"a":1}'
    Write-FileAtomic $f '{"a":2}'
    Check 'атомарная запись: итоговое содержимое' ((Get-Content -LiteralPath $f -Raw) -eq '{"a":2}')
    Check 'атомарная запись: временный файл не остался' (-not (Test-Path -LiteralPath "$f.tmp"))

    # --- 5. Ротация: удаляются самые старые, хранится MinKeep, чужие файлы и .partial не трогаются
    $job = Join-Path $tmp 'job'
    $null = New-Item -ItemType Directory -Path $job
    $stamps = @()
    for ($i = 1; $i -le 6; $i++) { $stamps += (Get-Date).AddDays(-30 - $i).ToString('yyyy-MM-dd_HH-mm-ss') }   # 6 старых копий
    foreach ($s in $stamps) {
        [System.IO.File]::WriteAllText((Join-Path $job "Job_$s.zip"), 'x')
        [System.IO.File]::WriteAllText((Join-Path $job "Job_$s.sha256"), 'x')
    }
    $own = Join-Path $job 'Заметки_2020-01-01_00-00-00.txt'      # чужой файл с похожим именем
    [System.IO.File]::WriteAllText($own, 'мои заметки')
    $part = Join-Path $job ('.partial-' + (Get-Date).AddDays(-90).ToString('yyyy-MM-dd_HH-mm-ss'))
    $null = New-Item -ItemType Directory -Path $part
    $current = (Get-Date).ToString('yyyy-MM-dd_HH-mm-ss')
    [System.IO.File]::WriteAllText((Join-Path $job "Job_$current.zip"), 'x')
    Remove-OldLocalBackups -Dir $job -Days 14 -MinKeep 3 -Skip $current -NameRegex $Script:BackupNameRegex
    $left = @(Get-ChildItem -LiteralPath $job -Filter '*.zip' | Sort-Object Name | ForEach-Object { $_.Name })
    $expectKeep = @($stamps | Sort-Object -Descending | Select-Object -First 3) + @($current)
    Check 'ротация: осталось MinKeep самых новых старых копий + текущая' ($left.Count -eq 4) ($left -join ', ')
    foreach ($s in $expectKeep) { Check "ротация: сохранена копия $s" (Test-Path -LiteralPath (Join-Path $job "Job_$s.zip")) }
    $oldest = $stamps | Sort-Object | Select-Object -First 1
    Check 'ротация: самая старая копия удалена вместе с контрольной суммой' ((-not (Test-Path -LiteralPath (Join-Path $job "Job_$oldest.zip"))) -and (-not (Test-Path -LiteralPath (Join-Path $job "Job_$oldest.sha256"))))
    Check 'ротация: чужой файл не тронут' (Test-Path -LiteralPath $own)
    Check 'ротация: временная папка .partial не тронута' (Test-Path -LiteralPath $part)

    # --- 6. Ротация не удаляет ничего, если срок не вышел
    $job2 = Join-Path $tmp 'job2'; $null = New-Item -ItemType Directory -Path $job2
    foreach ($d in 1..4) { [System.IO.File]::WriteAllText((Join-Path $job2 ("J_" + (Get-Date).AddDays(-$d).ToString('yyyy-MM-dd_HH-mm-ss') + '.zip')), 'x') }
    Remove-OldLocalBackups -Dir $job2 -Days 14 -MinKeep 1 -Skip '' -NameRegex $Script:BackupNameRegex
    Check 'ротация: свежие копии не удаляются' (@(Get-ChildItem -LiteralPath $job2).Count -eq 4)

    # --- 7. Имена копий: регулярное выражение ротации
    Check 'имя копии распознаётся' ('Job_2026-01-02_03-04-05.zip' -match $Script:BackupNameRegex)
    Check 'папка копии распознаётся' ('2026-01-02_03-04-05' -match $Script:BackupNameRegex)
    Check 'временная папка не распознаётся' ('.partial-2026-01-02_03-04-05' -notmatch $Script:BackupNameRegex)
    Check 'чужой файл не распознаётся' ('notes_2026-01-02_03-04-05.txt' -notmatch $Script:BackupNameRegex)

    # --- 8. Файловые базы: определение по заголовку
    $sq = Join-Path $tmp 'a.db'
    $b = New-Object byte[] 100; [System.Text.Encoding]::ASCII.GetBytes('SQLite format 3').CopyTo($b, 0); [System.IO.File]::WriteAllBytes($sq, $b)
    Check 'SQLite распознан по заголовку' ((Get-FileDbKind $sq) -eq 'SQLite')
    $fake = Join-Path $tmp 'b.db'; [System.IO.File]::WriteAllBytes($fake, (New-Object byte[] 100))
    Check 'файл .db без сигнатуры не считается базой' ((Get-FileDbKind $fake) -eq '')
    $mdb = Join-Path $tmp 'c.mdb'
    $b = New-Object byte[] 100; [System.Text.Encoding]::ASCII.GetBytes('Standard Jet DB').CopyTo($b, 4); [System.IO.File]::WriteAllBytes($mdb, $b)
    Check 'Access распознан по заголовку' ((Get-FileDbKind $mdb) -eq 'Access')
    $dbf = Join-Path $tmp 'd.dbf'
    $b = New-Object byte[] (32 + 1 + 10 * 3); $b[0] = 3; $b[1] = 24; $b[2] = 5; $b[3] = 17; $b[8] = 33; $b[10] = 10   # заголовок 33 байта, запись 10, 3 записи
    [System.IO.File]::WriteAllBytes($dbf, $b)
    Check 'DBF распознан по заголовку' ((Get-FileDbKind $dbf) -eq 'DBF')
    $fdbf = Join-Path $tmp 'e.dbf'; [System.IO.File]::WriteAllBytes($fdbf, (New-Object byte[] 64))
    Check 'файл .dbf с неверным заголовком не считается базой' ((Get-FileDbKind $fdbf) -eq '')
}
finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

$script:Log | ForEach-Object { Write-Host $_ }
Write-Host ("`nИтого: PASS={0} FAIL={1}" -f $script:Pass, $script:Fail)
if ($script:Fail -gt 0) { exit 1 } else { exit 0 }
