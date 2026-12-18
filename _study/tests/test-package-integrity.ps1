# Проверка состава, ссылок между файлами и синтаксиса пакета на Windows PowerShell 5.1.
param([string]$ProjectDir = (Split-Path $PSScriptRoot -Parent))
$ErrorActionPreference = 'Stop'
$ProjectDir = [System.IO.Path]::GetFullPath($ProjectDir)
Add-Type -AssemblyName System.Drawing
$pass = 0; $fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Detail = '') {
    if ($Ok) { $script:pass++; Write-Host "PASS  $Name" }
    else { $script:fail++; Write-Host "FAIL  $Name  $Detail" }
}

$required = @(
    'Start-Backupper.cmd', 'Start-Diagnostics.cmd', 'BackupManager.ps1',
    'Backup-Databases.ps1', 'BackupTray.ps1', 'Discovery.ps1',
    'Install-BackupTask.ps1', 'README.md', 'AUDIT-REPORT.md',
    'backup-config.example.json', 'assets\Backupper.ico', 'tools\pslint.py',
    'tests\test-backend-logic.ps1', 'tests\test-config-logic.ps1', 'tests\test-engine-safety.ps1',
    'tests\test-tray-logic.ps1', 'tests\test-discovery-logic.ps1', 'tests\test-main-list-logic.ps1',
    'tests\test-ui-audit.ps1', 'tests\test-log-reader.ps1', 'tests\test-package-integrity.ps1'
)
foreach ($rel in $required) {
    Check "файл пакета: $rel" (Test-Path -LiteralPath (Join-Path $ProjectDir $rel) -PathType Leaf)
}

# Parser API shipped with Windows PowerShell 5.1: parse every script, including tests.
$psFiles = @(Get-ChildItem -LiteralPath $ProjectDir -Recurse -Filter '*.ps1' -File)
foreach ($file in $psFiles) {
    $tokens = $null; $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$parseErrors)
    $detail = (@($parseErrors | ForEach-Object { "line $($_.Extent.StartLineNumber): $($_.Message)" }) -join '; ')
    Check "PowerShell parse: $($file.FullName.Substring($ProjectDir.Length).TrimStart([char[]]@('\', '/')))" (@($parseErrors).Count -eq 0) $detail
}

# Check static references formed relative to each script's own directory.
# backup-config.json is deliberately user-created and is not shipped in the ZIP.
$missing = New-Object System.Collections.Generic.List[string]
foreach ($file in $psFiles) {
    $source = [System.IO.File]::ReadAllText($file.FullName)
    foreach ($m in [regex]::Matches($source, '(?i)Join-Path\s+\$PSScriptRoot\s+''([^'']+)''')) {
        $rel = $m.Groups[1].Value
        if ($rel -ieq 'backup-config.json') { continue }
        $target = Join-Path $file.DirectoryName $rel
        if (-not (Test-Path -LiteralPath $target)) {
            $line = ($source.Substring(0, $m.Index) -split "`n").Count
            $missing.Add("$($file.Name):$line -> $rel")
        }
    }
}
Check 'относительные ссылки Join-Path PSScriptRoot разрешаются' ($missing.Count -eq 0) ($missing -join '; ')

$examplePath = Join-Path $ProjectDir 'backup-config.example.json'
try {
    $example = [System.IO.File]::ReadAllText($examplePath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    Check 'JSON примера конфигурации читается' ($null -ne $example)
    Check 'пример конфигурации заблокирован от рабочего запуска' ($example.ExampleConfig -eq $true)
} catch { Check 'JSON примера конфигурации читается' $false $_.Exception.Message }

$icoPath = Join-Path $ProjectDir 'assets\Backupper.ico'
try {
    $ico = New-Object -TypeName System.Drawing.Icon -ArgumentList $icoPath
    Check 'иконка Backupper.ico открывается GDI+' ($null -ne $ico)
    $ico.Dispose()
} catch { Check 'иконка Backupper.ico открывается GDI+' $false $_.Exception.Message }

$launcher = [System.IO.File]::ReadAllText((Join-Path $ProjectDir 'Start-Backupper.cmd'))
$diagnostics = [System.IO.File]::ReadAllText((Join-Path $ProjectDir 'Start-Diagnostics.cmd'))
foreach ($mandatory in @('BackupManager.ps1', 'Backup-Databases.ps1', 'Discovery.ps1')) {
    Check "launcher проверяет $mandatory" ($launcher.Contains($mandatory))
    Check "diagnostics проверяет $mandatory" ($diagnostics.Contains($mandatory))
}
Check 'diagnostics заранее проверяет наличие Windows PowerShell 5.1' ($diagnostics -match '(?i)if not exist .*WindowsPowerShell.*powershell.exe')

$manager = [System.IO.File]::ReadAllText((Join-Path $ProjectDir 'BackupManager.ps1'))
$backend = [System.IO.File]::ReadAllText((Join-Path $ProjectDir 'Backup-Databases.ps1'))
$readme = [System.IO.File]::ReadAllText((Join-Path $ProjectDir 'README.md'))
Check 'главный модуль загружает Discovery.ps1' ($manager -match '(?im)^\s*\.\s*\(Join-Path\s+\$PSScriptRoot\s+''Discovery\.ps1''\)')
Check 'внутренний идентификатор задачи Планировщика не менялся' ($manager.Contains("`$Script:TaskName   = 'Резервное копирование баз данных'"))
Check 'SFTP в backend требует закреплённый HostKey' ($backend -match '(?s)function Invoke-WinScp.*?отпечатка SSH-ключа сервера')
Check 'SFTP больше не принимает любой ключ через -hostkey=*' ($backend -notmatch '(?i)-hostkey=\*')
Check 'проверка SFTP-конфигурации запрещает пустой HostKey' ($backend -match '(?s)''sftp''\s*\{.*?HostKey.*?подключение')
Check 'UI не предлагает считать HostKey необязательным' ($manager -match 'Обязательно: отпечаток SSH-ключа сервера')
Check 'UI проверяет HostKey перед тестом SFTP' ($manager -match '(?s)''sftp''\s*\{.*?HostKey.*?подключение небезопасно')
Check 'ACL рабочей папки проверяется, ошибка останавливает операцию' ($backend -match '(?s)Initialize-WorkDir.*?AreAccessRulesProtected.*?Резервное копирование остановлено')
Check 'README описывает отказ SFTP без host key' ($readme -match '(?s)Требования безопасности SFTP.*?Пустое значение.*?отказу до подключения')
Check 'SQL Server не отключает проверку сертификата по умолчанию' ($backend -notmatch 'Get-Bool \$Job ''TrustServerCertificate'' \$true' -and $backend -match 'Get-Bool \$Job ''TrustServerCertificate'' \$false')
Check 'UI предлагает явную настройку доверия сертификату SQL Server' ($manager -match 'TrustServerCertificate.*?\$false' -and $manager -match 'Доверять сертификату сервера без проверки')
Check 'UI предоставляет TLS-параметр MySQL/PostgreSQL' ($manager -match 'Требовать шифрование TLS.*?\$j\.UseSsl')
Check 'TLS-настройка различает семейства MySQL и MariaDB' ($backend -match '(?s)function Get-MySqlTlsOptionLine.*?MariaDB.*?ssl=1.*?ssl-mode=REQUIRED')
Check 'резервирование определяет версию mysql и запрещает смешивать семейства' ($backend -match '(?s)function Invoke-MySqlJob.*?mysqlClientVer.*?isMariaDbDump.*?isMariaDbClient.*?разным семейств')
Check 'восстановление выбирает TLS-параметр по версии mysql' ($backend -match '(?s)function Restore-MySql.*?mysqlClientVer.*?Get-MySqlTlsOptionLine')
Check 'README документирует все 9 тестовых сценариев' (([regex]::Matches($readme, 'tests\\test-[a-z-]+\.ps1')).Count -ge 9)

Write-Host "ИТОГО: пройдено $pass, провалено $fail"
if ($fail -gt 0) { exit 1 }
exit 0
