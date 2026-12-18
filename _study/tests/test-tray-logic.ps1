# Проверка, что значок в трее ищет копии там же, где их сохраняет программа.
param([string]$ProjectDir = (Split-Path $PSScriptRoot -Parent))

$ErrorActionPreference = 'Stop'
$script:Pass = 0; $script:Fail = 0
$script:Log = New-Object System.Collections.Generic.List[string]
function Check([string]$Name, [bool]$Ok, [string]$Details = '') {
    if ($Ok) { $script:Pass++; $script:Log.Add("PASS  $Name") } else { $script:Fail++; $script:Log.Add("FAIL  $Name  $Details") }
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
. ([scriptblock]::Create((Get-FunctionText 'BackupTray.ps1' @('Get-SafeName', 'Get-Cfg', 'ConvertTo-BackupRoot', 'Get-Root'))))

$tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('dbbk_tray_' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $tmpRoot -Force
$ConfigPath = Join-Path $tmpRoot 'backup-config.json'
$Utf8Bom = New-Object System.Text.UTF8Encoding($true)
try {
    [System.IO.File]::WriteAllText($ConfigPath, (ConvertTo-Json -InputObject @{ BackupRootPath = '/e/Backups'; DesktopPath = '/desk'; BackupRootName = 'Копии' }), $Utf8Bom)
    Check 'трей: путь из BackupRootPath' ((Get-Root) -eq '/e/Backups') (Get-Root)

    [System.IO.File]::WriteAllText($ConfigPath, (ConvertTo-Json -InputObject @{ BackupRootPath = '/e/Backups/'; DesktopPath = '/desk' }), $Utf8Bom)
    Check 'трей: лишний слэш в конце убирается' ((Get-Root) -eq '/e/Backups') (Get-Root)

    [System.IO.File]::WriteAllText($ConfigPath, (ConvertTo-Json -InputObject @{ DesktopPath = '/desk'; BackupRootName = 'Копии' }), $Utf8Bom)
    Check 'трей: старая схема без BackupRootPath' ((Get-Root) -eq (Join-Path '/desk' 'Копии')) (Get-Root)

    [System.IO.File]::WriteAllText($ConfigPath, (ConvertTo-Json -InputObject @{ BackupRootPath = '\\NAS\Backup'; }), $Utf8Bom)
    Check 'трей: UNC путь' ((Get-Root) -eq '\\NAS\Backup') (Get-Root)

    [System.IO.File]::WriteAllText($ConfigPath, '{ битый json', $Utf8Bom)
    $r = Get-Root
    Check 'трей: битый конфиг не ломает программу' ([bool]$r) $r
}
finally { Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue }
$script:Log | ForEach-Object { Write-Host $_ }
Write-Host ""
Write-Host ("ИТОГО: пройдено {0}, провалено {1}" -f $script:Pass, $script:Fail)
if ($script:Fail -gt 0) { exit 1 }
exit 0
