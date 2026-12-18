#Requires -Version 5.1
<#
.SYNOPSIS
    Регистрирует задачу в Планировщике Windows для автоматического запуска Backup-Databases.ps1.

.EXAMPLE
    # Каждый день в 02:00, только когда пользователь вошёл в систему
    .\Install-BackupTask.ps1 -Time 02:00

.EXAMPLE
    # Каждый день в 23:30, даже если никто не вошёл в систему (спросит пароль Windows)
    .\Install-BackupTask.ps1 -Time 23:30 -RunWhenLoggedOff

.EXAMPLE
    # По будням в 01:00
    .\Install-BackupTask.ps1 -Time 01:00 -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday

.EXAMPLE
    # Удалить задачу
    .\Install-BackupTask.ps1 -Remove
#>
[CmdletBinding()]
param(
    [string]$Time = '02:00',
    [string]$TaskName = 'Резервное копирование баз данных',
    [switch]$Weekly,
    [ValidateSet('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday')]
    [string[]]$DaysOfWeek = @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'),
    [switch]$RunWhenLoggedOff,
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'backup-config.json'),
    [switch]$Remove
)

$ErrorActionPreference = 'Stop'

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-Host 'Запустите PowerShell от имени администратора.' -ForegroundColor Red
    exit 1
}

if ($Remove) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    Write-Host "Задача '$TaskName' удалена." -ForegroundColor Green
    exit 0
}

$script = Join-Path $PSScriptRoot 'Backup-Databases.ps1'
if (-not (Test-Path -LiteralPath $script)) { throw "Не найден $script" }
if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "Не найден конфиг $ConfigPath. Запустите Start-Backupper.cmd и пройдите мастер первоначальной настройки (или создайте конфиг в меню «Хранение»). Не копируйте backup-config.example.json: в нём демонстрационные серверы и задания." }

try {
    $cfgCheck = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
} catch {
    throw "Файл конфигурации $ConfigPath повреждён или не является JSON: $($_.Exception.Message)"
}
if ($cfgCheck.PSObject.Properties['ExampleConfig'] -and $cfgCheck.ExampleConfig -eq $true) {
    throw "Файл $ConfigPath - демонстрационный пример (ExampleConfig = true). Настройте реальные задания в программе, иначе задача будет запускать копирование по тестовым адресам."
}

try { $at = [datetime]::ParseExact($Time, 'HH:mm', $null) } catch { throw "Неверный формат времени '$Time'. Используйте ЧЧ:ММ, например 02:00" }

$arg = "-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$script`" -ConfigPath `"$ConfigPath`""
$powerShellExe = Join-Path $PSHOME 'powershell.exe'
if (-not (Test-Path -LiteralPath $powerShellExe -PathType Leaf)) { throw "Не найден исполняемый файл Windows PowerShell: $powerShellExe" }
$action = New-ScheduledTaskAction -Execute $powerShellExe -Argument $arg -WorkingDirectory $PSScriptRoot

if ($Weekly) { $trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $DaysOfWeek -At $at }
else { $trigger = New-ScheduledTaskTrigger -Daily -At $at }

$settings = New-ScheduledTaskSettingsSet `
    -StartWhenAvailable `
    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Hours 12) `
    -MultipleInstances IgnoreNew `
    -WakeToRun

$user = "$env:USERDOMAIN\$env:USERNAME"
$rootInfo = ''
if ($cfgCheck.PSObject.Properties['BackupRootPath'] -and $cfgCheck.BackupRootPath) { $rootInfo = " Копии и логи: $($cfgCheck.BackupRootPath)." }
else { $rootInfo = " Копии и логи: папка на рабочем столе пользователя $user (старая схема, задайте «Основную папку» в программе)." }
$desc = "Автоматическое резервное копирование БД. Скрипт: $script.$rootInfo"

if ($RunWhenLoggedOff) {
    $cred = Get-Credential -UserName $user -Message "Пароль Windows для $user (нужен, чтобы задача работала без входа в систему)"
    Register-ScheduledTask -TaskName $TaskName -Description $desc -Action $action -Trigger $trigger -Settings $settings `
        -User $cred.UserName -Password $cred.GetNetworkCredential().Password -RunLevel Highest -Force | Out-Null
} else {
    $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Highest
    Register-ScheduledTask -TaskName $TaskName -Description $desc -Action $action -Trigger $trigger -Settings $settings `
        -Principal $principal -Force | Out-Null
}

Write-Host "Задача '$TaskName' создана: запуск $(if ($Weekly) { "по дням: $($DaysOfWeek -join ', ')" } else { 'ежедневно' }) в $Time от имени $user." -ForegroundColor Green
Write-Host 'Проверить вручную:  Start-ScheduledTask -TaskName "' -NoNewline; Write-Host $TaskName -NoNewline; Write-Host '"'
Write-Host 'Результат последнего запуска (0 - успех, 1 - предупреждения, 2 - ошибки, 3 - критическая ошибка):'
Write-Host '  (Get-ScheduledTaskInfo -TaskName "' -NoNewline; Write-Host $TaskName -NoNewline; Write-Host '").LastTaskResult'
