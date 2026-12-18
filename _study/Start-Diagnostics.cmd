@echo off
chcp 65001 >nul
title Запуск с диагностикой
set "DBK_DIR=%~dp0"
echo Папка программы: %DBK_DIR%
echo.
if not exist "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" (
  echo ОШИБКА: не найден Windows PowerShell 5.1:
  echo %SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe
  goto end
)
if not exist "%DBK_DIR%BackupManager.ps1" (
  echo ОШИБКА: рядом нет файла BackupManager.ps1. Распакуйте архив целиком и запускайте из распакованной папки.
  goto end
)
if not exist "%DBK_DIR%Backup-Databases.ps1" (
  echo ОШИБКА: рядом нет файла Backup-Databases.ps1. Распакуйте архив целиком и запускайте из распакованной папки.
  goto end
)
if not exist "%DBK_DIR%Discovery.ps1" (
  echo ОШИБКА: рядом нет файла Discovery.ps1. Распакуйте архив целиком и запускайте из распакованной папки.
  goto end
)
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -Command "'PowerShell: ' + $PSVersionTable.PSVersion; 'Windows: ' + [Environment]::OSVersion.VersionString; Get-ExecutionPolicy -List | Format-Table -AutoSize | Out-String; Get-ChildItem -LiteralPath $env:DBK_DIR -File | Unblock-File -ErrorAction SilentlyContinue"
echo Запуск программы. Это окно не закрывайте - если будет ошибка, она появится здесь.
echo.
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -STA -File "%DBK_DIR%BackupManager.ps1"
echo.
echo Программа завершилась, код: %errorlevel%
if exist "%TEMP%\Backupper-error.log" echo Подробности ошибки: %TEMP%\Backupper-error.log
:end
echo.
echo Сделайте снимок этого окна или скопируйте текст, если нужна помощь.
pause
