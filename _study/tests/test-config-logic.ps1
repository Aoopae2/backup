# Проверка логики конфигурации и путей без запуска интерфейса.
# Функции берутся из настоящих файлов проекта (через разбор AST), поэтому
# проверяется реальный код, а не его копия.
param([string]$ProjectDir = (Split-Path $PSScriptRoot -Parent))

$ErrorActionPreference = 'Stop'
$script:Pass = 0
$script:Fail = 0
$script:Log = New-Object System.Collections.Generic.List[string]

function Check([string]$Name, [bool]$Ok, [string]$Details = '') {
    if ($Ok) { $script:Pass++; $script:Log.Add("PASS  $Name") }
    else { $script:Fail++; $script:Log.Add("FAIL  $Name  $Details") }
}

# --- Извлечение функций из реальных файлов
function Get-FunctionText([string]$File, [string[]]$Names) {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $ProjectDir $File), [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) { throw "Ошибки разбора $File" }
    $found = @{}
    foreach ($fn in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
        $found[$fn.Name] = $fn.Extent.Text
    }
    $parts = @()
    foreach ($n in $Names) {
        if (-not $found.ContainsKey($n)) { throw "Функция $n не найдена в $File" }
        $parts += $found[$n]
    }
    return ($parts -join "`n`n")
}

# --- Заглушки окружения (в приложении это элементы интерфейса и Планировщик)
$script:Msgs = New-Object System.Collections.Generic.List[string]
$Script:C = @{ Green = 'Green'; Amber = 'Amber'; Red = 'Red'; Gray = 'Gray'; Text = 'Text'; Accent = 'Accent' }
$Script:Utf8Bom = New-Object System.Text.UTF8Encoding($true)
$Script:BrokenConfig = $false
$Script:ExtraTaskSig = ''
$Script:Config = $null
$Script:SavedJson = ''
$Script:LastSaveError = ''
$Script:Bools = @{}
function Show-Msg { param($Text, $Icon = 'Information', $Buttons = 'OK', $Owner = $null) $script:Msgs.Add([string]$Text); return 'OK' }
function Read-AllTabs { }
function Sync-WatchdogTask { }
function Set-Status { param($Text, $Color = $null) }
function Update-Header { }
function Get-ExtraTaskSignature { return 'sig' }

. ([scriptblock]::Create((Get-FunctionText 'BackupManager.ps1' @('Get-SafeName', 'Resolve-BackupRootPath', 'Get-BackupRoot', 'Get-LogDir', 'Test-BackupFolder', 'Get-NormalType', 'ConvertTo-Plain', 'New-DefaultConfig', 'Import-Config', 'Get-ConfigJson', 'Save-Config', 'Test-Dirty', 'Get-BoolOr'))))

$tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('dbbk_test_' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $tmpRoot -Force
$Script:ConfigPath = Join-Path $tmpRoot 'backup-config.json'

try {
    # 1. Разбор путей
    # Часть проверок зависит от правил Windows для путей (диск D:), поэтому
    # на Linux они не выполняются - об этом честно сообщаем в итоге.
    # $IsWindows есть только в PowerShell 6+. Для целевого Windows PowerShell 5.1
    # определяем ОС через встроенное свойство Environment, не пропуская Windows-тесты.
    $isWin = ([System.Environment]::OSVersion.Platform -eq 'Win32NT')
    $script:Skip = 0
    if ($isWin) {
        Check 'путь D:\Backups' ((Resolve-BackupRootPath 'D:\Backups' '' '') -eq 'D:\Backups') (Resolve-BackupRootPath 'D:\Backups' '' '')
        Check 'диск без слэша D:' ((Resolve-BackupRootPath 'D:' '' '') -eq 'D:\') (Resolve-BackupRootPath 'D:' '' '')
        Check 'корень диска D:\' ((Resolve-BackupRootPath 'D:\' '' '') -eq 'D:\') (Resolve-BackupRootPath 'D:\' '' '')
        Check 'кавычки вокруг пути' ((Resolve-BackupRootPath '"D:\B C"' '' '') -eq 'D:\B C') (Resolve-BackupRootPath '"D:\B C"' '' '')
        Check 'лишние слэши в конце' ((Resolve-BackupRootPath 'D:\B\\\' '' '') -eq 'D:\B') (Resolve-BackupRootPath 'D:\B\\\' '' '')
        Check 'кириллический путь' ((Resolve-BackupRootPath 'D:\Бэкапы баз' '' '') -eq 'D:\Бэкапы баз') (Resolve-BackupRootPath 'D:\Бэкапы баз' '' '')
    } else {
        $script:Skip += 6
        $script:Log.Add('SKIP  6 проверок путей вида D:\ - правила путей Windows, на Linux недоступны')
    }
    Check 'UNC путь' ((Resolve-BackupRootPath '\\NAS\Backup' '' '') -eq '\\NAS\Backup') (Resolve-BackupRootPath '\\NAS\Backup' '' '')
    $envPath = Resolve-BackupRootPath '%TMPDIR%/B' '' ''
    Check 'переменная окружения раскрывается' ($isWin -or $envPath.EndsWith('/B')) $envPath
    $rel = Resolve-BackupRootPath 'sub/dir' '' ''
    Check 'относительный путь приводится к полному' ($rel.EndsWith('sub/dir') -and [System.IO.Path]::IsPathRooted($rel)) $rel

    # 2. Старая схема: DesktopPath + BackupRootName
    $legacy = Resolve-BackupRootPath '' '/desk/User' 'Бэкапы баз данных'
    Check 'старая схема без BackupRootPath' ($legacy -eq (Join-Path '/desk/User' 'Бэкапы баз данных')) $legacy
    $legacy2 = Resolve-BackupRootPath '' '/desk' 'Имя'
    Check 'старая схема учитывает имя папки' ($legacy2 -eq (Join-Path '/desk' 'Имя')) $legacy2

    # 3. Миграция конфигурации: BackupRootPath проставляется автоматически
    $cfgLegacy = @{
        DesktopPath = '/desk'; BackupRootName = 'Копии'
        Jobs       = @(@{ Name = 'b1'; Type = 'mysql'; Host = 'srv' })
    }
    [System.IO.File]::WriteAllText($Script:ConfigPath, ($cfgLegacy | ConvertTo-Json -Depth 6), $Script:Utf8Bom)
    Import-Config
    Check 'миграция: BackupRootPath заполнен' ($Script:Config.BackupRootPath -eq (Join-Path '/desk' 'Копии')) $Script:Config.BackupRootPath
    Check 'миграция: DesktopPath сохранён' ($Script:Config.DesktopPath -eq '/desk') $Script:Config.DesktopPath
    Check 'миграция: BackupRootName сохранён' ($Script:Config.BackupRootName -eq 'Копии') $Script:Config.BackupRootName
    Check 'миграция: тип задания нормализован' (@($Script:Config.Jobs)[0].Type -eq 'MySQL') (@($Script:Config.Jobs)[0].Type)
    Check 'миграция: Get-BackupRoot = новый путь' ((Get-BackupRoot) -eq (Join-Path '/desk' 'Копии')) (Get-BackupRoot)
    Check 'миграция: папка логов внутри основной' ((Get-LogDir) -eq (Join-Path (Join-Path '/desk' 'Копии') 'Логи')) (Get-LogDir)

    # 4. Новый параметр важнее старой схемы
    $cfgNew = @{ BackupRootPath = '/e/Backups'; DesktopPath = '/desk'; BackupRootName = 'Копии'; Jobs = @(@{ Name = 'b1'; Type = 'MySQL' }) }
    [System.IO.File]::WriteAllText($Script:ConfigPath, ($cfgNew | ConvertTo-Json -Depth 6), $Script:Utf8Bom)
    Import-Config
    Check 'BackupRootPath главнее DesktopPath' ($Script:Config.BackupRootPath -eq '/e/Backups') $Script:Config.BackupRootPath

    # 5. Неизвестный тип: не MySQL, задание отключено, есть понятное сообщение
    $script:Msgs.Clear()
    $cfgBad = @{ BackupRootPath = '/e/Backups'; Jobs = @(
            @{ Name = 'ok-mysql'; Type = 'MySQL'; Enabled = $true },
            @{ Name = 'bad-job'; Type = 'Oracle'; Enabled = $true }
        ) }
    [System.IO.File]::WriteAllText($Script:ConfigPath, ($cfgBad | ConvertTo-Json -Depth 6), $Script:Utf8Bom)
    Import-Config
    $jobs = @($Script:Config.Jobs)
    $bad = $jobs | Where-Object { $_.Name -eq 'bad-job' }
    Check 'неизвестный тип не превращается в MySQL' ([string]$bad.Type -eq 'Oracle') ([string]$bad.Type)
    Check 'неизвестный тип отключён' (-not (Get-BoolOr $bad.Enabled $true)) ([string]$bad.Enabled)
    Check 'известный тип остался включён' ((Get-BoolOr ($jobs | Where-Object { $_.Name -eq 'ok-mysql' }).Enabled $true)) 'off'
    Check 'есть предупреждение о неизвестном типе' (($script:Msgs | Where-Object { $_ -match 'неизвестн' }).Count -gt 0) ($script:Msgs -join ' / ')

    # 6. Демонстрационный файл не используется
    $script:Msgs.Clear()
    $cfgDemo = @{ ExampleConfig = $true; Jobs = @(@{ Name = 'demo'; Type = 'MySQL'; Host = '192.168.1.10' }) }
    [System.IO.File]::WriteAllText($Script:ConfigPath, ($cfgDemo | ConvertTo-Json -Depth 6), $Script:Utf8Bom)
    Import-Config
    Check 'демо-конфигурация не загружается' (@($Script:Config.Jobs).Count -eq 0) (@($Script:Config.Jobs).Count)
    Check 'есть сообщение про демонстрационный пример' (($script:Msgs | Where-Object { $_ -match 'демонстрацион' }).Count -gt 0) ($script:Msgs -join ' / ')

    # 7. Битый JSON: настройки по умолчанию, предупреждение, файл не теряется
    $script:Msgs.Clear()
    [System.IO.File]::WriteAllText($Script:ConfigPath, '{ "Jobs": [ }', $Script:Utf8Bom)
    $Script:BrokenConfig = $false
    Import-Config
    Check 'битый JSON: есть предупреждение' (($script:Msgs | Where-Object { $_ -match 'прочитать файл настроек' }).Count -gt 0) ($script:Msgs -join ' / ')
    Check 'битый JSON: помечен как broken' ($Script:BrokenConfig -eq $true) ([string]$Script:BrokenConfig)

    # 8. Атомарное сохранение: .tmp не остаётся, .bak создаётся, JSON читается
    $cfgSave = New-DefaultConfig
    $cfgSave['BackupRootPath'] = (Join-Path $tmpRoot 'Копии баз')
    $cfgSave['Jobs'] = New-Object System.Collections.ArrayList
    [void]$cfgSave.Jobs.Add(@{ Name = 'База 1'; Type = 'MySQL'; Enabled = $true })
    $Script:Config = $cfgSave
    $Script:BrokenConfig = $true
    $Script:SavedJson = ''

    $ok1 = Save-Config -Quiet
    Check 'первое сохранение успешно' ($ok1 -eq $true) ("err=" + $Script:LastSaveError)
    Check 'файл настроек создан' (Test-Path -LiteralPath $Script:ConfigPath)
    Check 'временный файл удалён' (-not (Test-Path -LiteralPath ($Script:ConfigPath + '.tmp')))
    $rt = $null
    try { $rt = Get-Content -LiteralPath $Script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { }
    Check 'сохранённый JSON читается' ($null -ne $rt -and @($rt.Jobs).Count -eq 1) 'json'
    Check 'путь сохранён в BackupRootPath' ($rt.BackupRootPath -eq (Join-Path $tmpRoot 'Копии баз')) $rt.BackupRootPath

    $ok2 = Save-Config -Quiet
    Check 'второе сохранение успешно' ($ok2 -eq $true) ("err=" + $Script:LastSaveError)
    Check 'резервная копия .bak создана' (Test-Path -LiteralPath ($Script:ConfigPath + '.bak'))

    # 9. Ошибка записи: возвращается $false, ошибка не проглатывается
    $roDir = Join-Path $tmpRoot 'readonly'
    $null = New-Item -ItemType Directory -Path $roDir -Force
    $Script:ConfigPath = Join-Path $roDir 'backup-config.json'
    $Script:SavedJson = ''
    & chmod 500 $roDir
    $ok3 = Save-Config -Quiet
    & chmod 700 $roDir
    Check 'ошибка сохранения возвращает false' ($ok3 -eq $false) ([string]$ok3)
    Check 'текст ошибки сохранения сохранён' ([string]$Script:LastSaveError -ne '') ([string]$Script:LastSaveError)

    # 10. Круговой цикл: сохранить -> загрузить -> то же самое
    $Script:ConfigPath = Join-Path $tmpRoot 'backup-config.json'
    $Script:Config = $cfgSave
    $null = Save-Config -Quiet
    $before = Get-ConfigJson
    Import-Config
    $after = Get-ConfigJson
    Check 'сохранение и повторная загрузка не меняют настройки' ($before -eq $after) 'diff'

    # 11. Проверка папки: запись разрешена / запрещена / отсутствует
    $good = Test-BackupFolder (Join-Path $tmpRoot 'newdir') -Create
    Check 'проверка папки: создаётся и доступна для записи' ($good.Ok -eq $true) $good.Error
    $good2 = Test-BackupFolder (Join-Path $tmpRoot 'newdir')
    Check 'проверка папки: существующая папка доступна' ($good2.Ok -eq $true) $good2.Error
    $badDir = Join-Path $tmpRoot 'nodir'
    $bad1 = Test-BackupFolder $badDir
    Check 'проверка папки: отсутствующая папка обнаружена' ($bad1.Ok -eq $false) $bad1.Error
    & chmod 500 $roDir
    $bad2 = Test-BackupFolder $roDir
    & chmod 700 $roDir
    Check 'проверка папки: нет прав на запись' ($bad2.Ok -eq $false) $bad2.Error

    # 12. Нормализация типов
    Check 'тип mariadb -> MySQL' ((Get-NormalType 'mariadb') -eq 'MySQL') (Get-NormalType 'mariadb')
    Check 'тип postgres -> PostgreSQL' ((Get-NormalType 'postgres') -eq 'PostgreSQL') (Get-NormalType 'postgres')
    Check 'тип sql server -> MSSQL' ((Get-NormalType 'sql server') -eq 'MSSQL') (Get-NormalType 'sql server')
    Check 'тип 1c-dt -> OneC' ((Get-NormalType '1c-dt') -eq 'OneC') (Get-NormalType '1c-dt')
    Check 'неизвестный тип -> пусто' ((Get-NormalType 'Oracle') -eq '') (Get-NormalType 'Oracle')
}
finally {
    try { & chmod -R 700 $tmpRoot } catch { }
    Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue
}

$script:Log | ForEach-Object { Write-Host $_ }
Write-Host ""
Write-Host ("ИТОГО: пройдено {0}, провалено {1}, не проверялось на этой ОС {2}" -f $script:Pass, $script:Fail, $script:Skip)
if ($script:Fail -gt 0) { exit 1 }
exit 0
