# Проверка инкрементального чтения UTF-8-лога без запуска Windows Forms.
param([string]$ProjectDir = (Split-Path $PSScriptRoot -Parent))
$ErrorActionPreference = 'Stop'
$pass = 0; $fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Detail = '') {
    if ($Ok) { $script:pass++; Write-Host "PASS  $Name" }
    else { $script:fail++; Write-Host "FAIL  $Name  $Detail" }
}

$path = Join-Path $ProjectDir 'BackupManager.ps1'
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$errors)
Check 'синтаксис BackupManager.ps1' ($errors.Count -eq 0) (($errors | ForEach-Object { $_.Message }) -join '; ')
$fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Read-LogDelta' }, $true)
Check 'функция Read-LogDelta найдена' ($null -ne $fn)
if ($null -eq $fn) { exit 1 }
. ([scriptblock]::Create($fn.Extent.Text))

$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('dbbk_log_' + [guid]::NewGuid().ToString('N') + '.log')
try {
    # BOM создаётся один раз; последующие записи идут без повторного BOM.
    [System.IO.File]::WriteAllBytes($tmp, [byte[]](0xEF, 0xBB, 0xBF))
    $decoder = [System.Text.Encoding]::UTF8.GetDecoder()
    $offset = [long]0
    $pending = ''
    $line = '2026-12-14 14:00:00.123 [INFO ] Проверка — тест'
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($line + "`r`n")
    $split = -1
    for ($i = 0; $i -lt $bytes.Length - 1; $i++) {
        if ($bytes[$i] -ge 0xC0 -and $bytes[$i] -le 0xF4) { $split = $i + 1; break }
    }
    if ($split -lt 1) { throw 'Не удалось найти многобайтный UTF-8 символ для теста.' }
    $fs = [System.IO.File]::Open($tmp, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
    try { $fs.Write($bytes, 0, $split) } finally { $fs.Dispose() }
    $r1 = Read-LogDelta -Path $tmp -Offset $offset -Decoder $decoder -Pending $pending
    $offset = $r1.Offset; $pending = $r1.Pending; $decoder = $r1.Decoder
    Check 'частичная UTF-8 последовательность не ломает чтение' (@($r1.Lines).Count -eq 0)

    $fs = [System.IO.File]::Open($tmp, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
    try { $fs.Write($bytes, $split, $bytes.Length - $split) } finally { $fs.Dispose() }
    $r2 = Read-LogDelta -Path $tmp -Offset $offset -Decoder $decoder -Pending $pending
    $offset = $r2.Offset; $pending = $r2.Pending; $decoder = $r2.Decoder
    Check 'строка собирается после поступления остатка байтов' (@($r2.Lines).Count -eq 1 -and $r2.Lines[0] -eq $line) (($r2.Lines -join '|') + '; pending=' + $pending)

    $line2 = '2026-12-14 14:00:01.456 [WARN ] Следующая строка'
    $append = [System.Text.Encoding]::UTF8.GetBytes($line2 + "`r`n")
    $fs = [System.IO.File]::Open($tmp, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
    try { $fs.Write($append, 0, $append.Length) } finally { $fs.Dispose() }
    $r3 = Read-LogDelta -Path $tmp -Offset $offset -Decoder $decoder -Pending $pending
    Check 'повторный вызов читает только новую строку' (@($r3.Lines).Count -eq 1 -and $r3.Lines[0] -eq $line2) (($r3.Lines -join '|'))
    Check 'смещение соответствует длине файла' ($r3.Offset -eq (Get-Item -LiteralPath $tmp).Length) ("offset=$($r3.Offset), length=$((Get-Item -LiteralPath $tmp).Length)")
}
finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
Write-Host "ИТОГО: пройдено $pass, провалено $fail"
if ($fail -gt 0) { exit 1 }
exit 0
