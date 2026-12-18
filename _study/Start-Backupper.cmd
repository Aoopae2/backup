@echo off
chcp 65001 >nul
set "DBK_DIR=%~dp0"
if not exist "%DBK_DIR%BackupManager.ps1" goto nofiles
if not exist "%DBK_DIR%Backup-Databases.ps1" goto nofiles
if not exist "%DBK_DIR%Discovery.ps1" goto nofiles
if not exist "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" goto nops
rem Снять пометку (один раз - дальше запуск быстрее) «файл из Интернета», иначе Windows может заблокировать скрипты
if not exist "%DBK_DIR%.unblocked" (
  "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath $env:DBK_DIR -File | Unblock-File -ErrorAction SilentlyContinue" >nul 2>&1
  echo 1>"%DBK_DIR%.unblocked" 2>nul
)
start "" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%DBK_DIR%BackupManager.ps1"
exit /b 0

:nofiles
echo.
echo  Рядом с этим файлом нет файлов программы:
echo  %DBK_DIR%
echo.
echo  Скорее всего, программа запущена прямо из ZIP-архива.
echo  Распакуйте архив: щёлкните по нему правой кнопкой - «Извлечь все...»,
echo  откройте распакованную папку и запустите этот файл оттуда.
echo.
pause
exit /b 1

:nops
echo.
echo  Не найден Windows PowerShell: %SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe
echo  Требуется Windows 10 или Windows 11 с Windows PowerShell 5.1.
echo.
pause
exit /b 1
