# Проверка логики обнаружения баз данных: разбор списка 1С, поиск файловых
# баз, ключи дедупликации, слияние с кэшем и быстрая проверка источников.
# Тесты не требуют Windows и не обращаются к реальным серверам.
param([string]$ProjectDir = (Split-Path $PSScriptRoot -Parent))

$ErrorActionPreference = 'Stop'
$script:Pass = 0; $script:Fail = 0
$script:Log = New-Object System.Collections.Generic.List[string]
function Check([string]$Name, [bool]$Ok, [string]$Details = '') {
    if ($Ok) { $script:Pass++; $script:Log.Add("PASS  $Name") } else { $script:Fail++; $script:Log.Add("FAIL  $Name  $Details") }
}

. (Join-Path $ProjectDir 'Discovery.ps1')

$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('dbbk_disc_' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $tmp -Force

try {
    # --- Поиск файловых баз 1С ---
    $b1 = Join-Path $tmp 'Бухгалтерия'
    $null = New-Item -ItemType Directory -Path $b1 -Force
    Set-Content -LiteralPath (Join-Path $b1 '1Cv8.1CD') -Value 'x'
    $b2 = Join-Path $tmp 'Склад\Данные'
    $null = New-Item -ItemType Directory -Path $b2 -Force
    Set-Content -LiteralPath (Join-Path $b2 '1Cv8.1CD') -Value 'x'
    $empty = Join-Path $tmp 'Документы'
    $null = New-Item -ItemType Directory -Path $empty -Force
    Set-Content -LiteralPath (Join-Path $empty 'readme.txt') -Value 'x'

    $found = @(Find-1CFileBases -Roots @($tmp) -MaxDepth 3 -MaxDirs 500)
    Check 'файловые базы 1С: найдены две' ($found.Count -eq 2) "count=$($found.Count)"
    Check 'файловые базы 1С: тип OneC' (@($found | Where-Object { $_.Kind -ne 'OneC' }).Count -eq 0)
    Check 'файловые базы 1С: путь указывает на папку' (@($found | Where-Object { $_.Path -eq $b1 }).Count -eq 1)
    Check 'файловые базы 1С: папка без 1CD не найдена' (@($found | Where-Object { $_.Path -eq $empty }).Count -eq 0)

    # Глубина: база глубже лимита не должна находиться
    $deep = Join-Path $tmp 'У1\У2\Глубоко'
    $null = New-Item -ItemType Directory -Path $deep -Force
    Set-Content -LiteralPath (Join-Path $deep '1Cv8.1CD') -Value 'x'
    $shallow = @(Find-1CFileBases -Roots @($tmp) -MaxDepth 1 -MaxDirs 500)
    Check 'глубина поиска соблюдается' (@($shallow | Where-Object { $_.Path -eq $deep }).Count -eq 0) "count=$($shallow.Count)"

    # Служебные каталоги пропускаются
    $win = Join-Path $tmp 'Windows\База'
    $null = New-Item -ItemType Directory -Path $win -Force
    Set-Content -LiteralPath (Join-Path $win '1Cv8.1CD') -Value 'x'
    $noWin = @(Find-1CFileBases -Roots @($tmp) -MaxDepth 3 -MaxDirs 500)
    Check 'каталог Windows не сканируется' (@($noWin | Where-Object { $_.Path -eq $win }).Count -eq 0)

    # Ограничение числа каталогов
    $limited = @(Find-1CFileBases -Roots @($tmp) -MaxDepth 3 -MaxDirs 1)
    Check 'лимит каталогов работает' ($limited.Count -eq 0) "count=$($limited.Count)"

    # --- Разбор списка баз 1С ---
    $ib = Join-Path $tmp 'ibases.v8i'
    $lines = @(
        '[Бухгалтерия]',
        'Connect=File="C:\Bases\Бухгалтерия";',
        'ID=1',
        '[Серверная]',
        'Connect=Srvr="srv1";Ref="Склад";'
    )
    [System.IO.File]::WriteAllText($ib, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    $list = @(Read-1CListFile -Path $ib)
    Check 'список 1С: две базы' ($list.Count -eq 2) "count=$($list.Count)"
    $fbase = @($list | Where-Object { $_.Name -eq 'Бухгалтерия' })[0]
    Check 'список 1С: файловая база' ($fbase -and $fbase.Path -eq 'C:\Bases\Бухгалтерия')
    Check 'список 1С: отсутствующая папка помечена' ($fbase -and $fbase.Status -eq 'В списке 1С, папка не найдена') "status=$($fbase.Status)"
    $sbase = @($list | Where-Object { $_.Name -eq 'Серверная' })[0]
    Check 'список 1С: серверная база' ($sbase -and $sbase.Server -eq 'srv1' -and $sbase.Database -eq 'Склад')

    $ib2 = Join-Path $tmp 'bad.v8i'
    [System.IO.File]::WriteAllText($ib2, "[X]`r`nConnect=Srvr=`"s`";`r`n", (New-Object System.Text.UTF8Encoding($true)))
    Check 'список 1С: строка без Ref игнорируется' (@(Read-1CListFile -Path $ib2).Count -eq 0)
    Check 'список 1С: отсутствующий файл' (@(Read-1CListFile -Path (Join-Path $tmp 'нет.v8i')).Count -eq 0)

    # --- Ключи дедупликации ---
    $k1 = New-FoundDb -Name 'Бухгалтерия' -Kind 'OneC' -Location 'C:\Bases\Бухгалтерия' -Path 'C:\Bases\Бухгалтерия'
    $k2 = New-FoundDb -Name 'Бухгалтерия' -Kind 'OneC' -Location 'c:\bases\бухгалтерия\' -Path 'c:\bases\бухгалтерия\'
    Check 'ключ: регистр и слэш не важны' ((Get-FoundDbKey $k1) -eq (Get-FoundDbKey $k2))
    $d1 = New-FoundDb -Name 'a' -Kind 'MySQL' -Location 'localhost:3306' -Server 'localhost' -Port 3306 -Database 'db1'
    $d2 = New-FoundDb -Name 'b' -Kind 'MySQL' -Location 'localhost:3306' -Server 'localhost' -Port 3306 -Database 'db2'
    Check 'ключ: разные базы различаются' ((Get-FoundDbKey $d1) -ne (Get-FoundDbKey $d2))
    $d3 = New-FoundDb -Name 'a' -Kind 'MySQL' -Location 'LOCALHOST:3306' -Server 'LOCALHOST' -Port 3306 -Database 'DB1'
    Check 'ключ: регистр базы и сервера не важен' ((Get-FoundDbKey $d1) -eq (Get-FoundDbKey $d3))

    # --- Слияние с кэшем ---
    $old = @(
        (New-FoundDb -Name 'Старая' -Kind 'File' -Location 'D:\old' -Path 'D:\old'),
        $k2
    )
    $new = @($k2 | ForEach-Object { New-FoundDb -Name 'Бухгалтерия' -Kind 'OneC' -Location $_.Location -Status 'Найдена' -Path $_.Path })
    $merged = @(Merge-FoundItems -Existing $old -New $new -Mode 'Full')
    Check 'слияние: количество без повторов' ($merged.Count -eq 2) "count=$($merged.Count)"
    $st = @($merged | Where-Object { $_.Name -eq 'Старая' })[0]
    Check 'слияние: пропавшая база помечена «Не найдена»' ($st -and $st.Status -eq 'Не найдена') "status=$($st.Status)"
    $fb = @($merged | Where-Object { $_.Name -eq 'Бухгалтерия' })[0]
    Check 'слияние: найденная база обновлена' ($fb -and $fb.Status -eq 'Найдена')
    $mergedQuick = @(Merge-FoundItems -Existing $old -New @() -Mode 'Quick')
    Check 'слияние: быстрый режим не помечает пропавшие' (@($mergedQuick | Where-Object { $_.Name -eq 'Старая' -and $_.Status -eq 'Не найдена' }).Count -eq 0)

    # --- Быстрая проверка источника ---
    $alive = New-FoundDb -Name 'Живая' -Kind 'OneC' -Location $b1 -Path $b1
    Check 'проверка: существующий путь доступен' (Test-FoundDbAlive $alive)
    Check 'проверка: отсутствующий путь недоступен' (-not (Test-FoundDbAlive (New-FoundDb -Name 'x' -Kind 'File' -Location 'D:\no' -Path 'D:\no')))
    Check 'проверка: закрытый порт недоступен' (-not (Test-FoundDbAlive (New-FoundDb -Name 's' -Kind 'MySQL' -Location '127.0.0.1:1' -Server '127.0.0.1' -Port 1)))

    # --- Полное сканирование на тестовом каталоге ---
    $full = @(Invoke-Discovery -Mode Full -Roots @($tmp) -MaxDepth 2 -MaxDirs 500)
    Check 'полное сканирование: файловые базы найдены' (@($full | Where-Object { $_.Kind -eq 'OneC' }).Count -ge 1)
    $dup = @(Invoke-Discovery -Mode Full -Roots @($tmp, $tmp) -MaxDepth 2 -MaxDirs 500)
    Check 'полное сканирование: без дублей' ($dup.Count -eq $full.Count) "a=$($full.Count) b=$($dup.Count)"

    # --- Быстрое сканирование ---
    $known = @(
        (New-FoundDb -Name 'Живая' -Kind 'OneC' -Location $b1 -Path $b1),
        (New-FoundDb -Name 'Мёртвая' -Kind 'OneC' -Location 'D:\gone' -Path 'D:\gone')
    )
    $quick = @(Invoke-Discovery -Mode Quick -Known $known)
    Check 'быстрое сканирование: доступная база найдена' (@($quick | Where-Object { $_.Name -eq 'Живая' -and $_.Status -eq 'Найдена' }).Count -eq 1)
    Check 'быстрое сканирование: недоступная помечена' (@($quick | Where-Object { $_.Name -eq 'Мёртвая' -and $_.Status -eq 'Недоступна' }).Count -eq 1)

    # --- Список 1С и поиск на диске: побеждает статус «найдена» ---
    $appdataOld = $env:APPDATA
    try {
        $fakeApp = Join-Path $tmp 'appdata'
        $null = New-Item -ItemType Directory -Path $fakeApp -Force
        $listDir = Join-Path $fakeApp '1C\1CEStart'
        $null = New-Item -ItemType Directory -Path $listDir -Force
        $listFile = Join-Path $listDir 'ibases.v8i'
        [System.IO.File]::WriteAllText($listFile, ("[Бухгалтерия]`r`nConnect=File=`"$b1`";`r`n"), (New-Object System.Text.UTF8Encoding($true)))
        $env:APPDATA = $fakeApp
        $mix = @(Invoke-Discovery -Mode Full -Roots @($tmp) -MaxDepth 3 -MaxDirs 500)
        $one = @($mix | Where-Object { $_.Kind -eq 'OneC' -and $_.Path -eq $b1 })
        Check 'список 1С не перекрывает найденную базу' ($one.Count -eq 1 -and $one[0].Status -like 'Найдена*') "n=$($one.Count) st=$($one.Status)"
    } finally { $env:APPDATA = $appdataOld }

    # --- Имена папок с базами ---
    Check 'имя 1CBase распознаётся' (Test-LooksLikeBaseFolder '1CBase')
    Check 'имя «Мои базы» распознаётся' (Test-LooksLikeBaseFolder 'Мои базы')
    Check 'имя «Бухгалтерия» распознаётся' (Test-LooksLikeBaseFolder 'Бухгалтерия')
    Check 'обычная папка не распознаётся' (-not (Test-LooksLikeBaseFolder 'Документы'))
    Check 'пустое имя не распознаётся' (-not (Test-LooksLikeBaseFolder ''))

    # --- Каталоги установки серверов ---
    if ($env:OS -ne 'Windows_NT') {
        Check 'каталоги установки: на не-Windows пусто' (@(Get-InstallHints).Count -eq 0)
    }
    Check 'каталоги поиска без Program Files' (@($roots | Where-Object { $_ -like '*Program Files*' }).Count -eq 0)

    # --- Служебные базы ---
    Check 'служебные базы исключаются' (($Script:DiscoverySystemDb -contains 'mysql') -and ($Script:DiscoverySystemDb -contains 'postgres') -and ($Script:DiscoverySystemDb -contains 'master'))

    # --- Каталоги поиска ---
    $roots = @(Get-DiscoveryRoots -Extra @($tmp))
    Check 'каталоги поиска: дополнительная папка подключена' ($roots -contains (Resolve-Path -LiteralPath $tmp).Path)
    Check 'каталоги поиска: папка пользователя первая' ($roots[0] -eq (Resolve-Path -LiteralPath $tmp).Path)
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

foreach ($l in $script:Log) { Write-Host $l }
Write-Host ''
Write-Host "ИТОГО: пройдено $($script:Pass), провалено $($script:Fail)"
if ($script:Fail -gt 0) { exit 1 }
