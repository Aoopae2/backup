# Проверка логики основного скрипта: единый путь хранения и защита настроек.
param([string]$ProjectDir = (Split-Path $PSScriptRoot -Parent))

$ErrorActionPreference = 'Stop'
$script:Pass = 0
$script:Fail = 0
$script:Skip = 0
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

$Script:Cfg = $null
$Script:DefaultRoot = 'Бэкапы баз данных'
$script:Logs = New-Object System.Collections.Generic.List[string]
function Write-Log { param($Text, $Level = 'INFO') $script:Logs.Add("$Level $Text") }
. ([scriptblock]::Create((Get-FunctionText 'Backup-Databases.ps1' @('Get-SafeName', 'Get-Opt', 'Get-Bool', 'Get-DesktopPath', 'Get-JobType', 'ConvertTo-BackupRoot', 'Get-ConfiguredBackupRoot', 'Get-StorageLogDir', 'Import-BackupConfig'))))

$tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('dbbk_be_' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $tmpRoot -Force
$Utf8Bom = New-Object System.Text.UTF8Encoding($true)

try {
    # 1. Единый путь: BackupRootPath главнее старой схемы
    $Script:Cfg = [pscustomobject]@{ BackupRootPath = '/e/Backups'; DesktopPath = '/desk'; BackupRootName = 'Копии' }
    Check 'основной скрипт: путь из BackupRootPath' ((Get-ConfiguredBackupRoot) -eq '/e/Backups') (Get-ConfiguredBackupRoot)
    Check 'основной скрипт: логи внутри основной папки' ((Get-StorageLogDir) -eq (Join-Path '/e/Backups' 'Логи')) (Get-StorageLogDir)
    # Разовая папка ручного запуска имеет приоритет, но конфиг не меняется
    $Script:BackupRootOverride = '/tmp/dbbk_override'
    Check 'основной скрипт: разовая папка важнее конфига' ((Get-ConfiguredBackupRoot) -eq '/tmp/dbbk_override') (Get-ConfiguredBackupRoot)
    Check 'основной скрипт: конфиг при этом не изменён' ($Script:Cfg.BackupRootPath -eq '/e/Backups')
    $Script:BackupRootOverride = ''
    Check 'раскрытие переменных окружения в пути' ((ConvertTo-BackupRoot '%TMPDIR%/x').EndsWith('/x')) (ConvertTo-BackupRoot '%TMPDIR%/x')
    Check 'пустой путь -> пустая строка' ((ConvertTo-BackupRoot '') -eq '') (ConvertTo-BackupRoot '')

    # 2. Старая схема, если BackupRootPath пуст
    $Script:Cfg = [pscustomobject]@{ BackupRootPath = ''; DesktopPath = '/desk'; BackupRootName = 'Копии' }
    $legacy = Get-ConfiguredBackupRoot
    Check 'основной скрипт: старая схема при пустом BackupRootPath' ($legacy -eq (Join-Path '/desk' 'Копии')) $legacy

    # 3. Демонстрационный файл отвергается
    $demo = Join-Path $tmpRoot 'demo.json'
    [System.IO.File]::WriteAllText($demo, (ConvertTo-Json -Depth 6 -InputObject @{ ExampleConfig = $true; Jobs = @(@{ Name = 'a'; Type = 'MySQL' }) }), $Utf8Bom)
    $msg = ''
    try { [void](Import-BackupConfig $demo) } catch { $msg = $_.Exception.Message }
    Check 'демо-конфигурация отклонена' ($msg -match 'демонстрацион') $msg

    # 4. Неизвестный тип задания не превращается в MySQL
    $bad = Join-Path $tmpRoot 'bad.json'
    [System.IO.File]::WriteAllText($bad, (ConvertTo-Json -Depth 6 -InputObject @{ BackupRootPath = '/e/B'; Jobs = @(@{ Name = 'j'; Type = 'Oracle' }) }), $Utf8Bom)
    $msg2 = ''
    try { [void](Import-BackupConfig $bad) } catch { $msg2 = $_.Exception.Message }
    Check 'неизвестный тип отклонён с понятным текстом' ($msg2 -match 'неизвестный Type' -and $msg2 -match 'Oracle') $msg2

    # 5. Обычная конфигурация проходит проверку
    $good = Join-Path $tmpRoot 'good.json'
    $cfgGood = @{
        BackupRootPath = '/e/B'; MinFreeSpaceGB = 5
        Jobs           = @(@{ Name = 'b1'; Type = 'mysql'; Host = 'localhost'; Port = 3306; User = 'root'; Databases = @('*') })
    }
    [System.IO.File]::WriteAllText($good, (ConvertTo-Json -Depth 8 -InputObject $cfgGood), $Utf8Bom)
    $okMsg = ''
    $res = $null
    try { $res = Import-BackupConfig $good } catch { $okMsg = $_.Exception.Message }
    if ($okMsg) { Write-Host ($script:Logs -join "`n") }
    Check 'корректная конфигурация принимается' ([string]::IsNullOrEmpty($okMsg)) $okMsg
}
finally {
    Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue
}
$script:Log | ForEach-Object { Write-Host $_ }
Write-Host ""
Write-Host ("ИТОГО: пройдено {0}, провалено {1}" -f $script:Pass, $script:Fail)
if ($script:Fail -gt 0) { exit 1 }
exit 0
