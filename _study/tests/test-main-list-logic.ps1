# Проверка логики главного списка баз: галочки, сопоставление с заданиями,
# разовый выбор папки. Функции берутся из настоящего BackupManager.ps1.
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

$Script:C = @{ Green = 'Green'; Amber = 'Amber'; Red = 'Red'; Gray = 'Gray'; Text = 'Text'; Accent = 'Accent' }
function Get-FoundJobType([string]$Kind) { return $Kind }
function Get-BoolOr { param($v, $d = $false) if ($null -eq $v) { return $d } return [bool]$v }

. ([scriptblock]::Create((Get-FunctionText 'BackupManager.ps1' @('Get-RuPlural', 'Get-DbTypeShort', 'Get-FoundWhat', 'Get-MainTypeTitle', 'Get-JobWhat', 'Set-JobEnabled', 'Get-JobForFound', 'Get-JobTarget', 'Get-MainDbRows'))))
# Настоящий движок обнаружения: проверяем не макет, а реальный проход
# Discovery.ps1 по каталогам с файлами 1Cv8.1CD.
. (Join-Path $ProjectDir 'Discovery.ps1')

# 1. Склонение для кнопки запуска
Check 'склонение: 1 база' ((Get-RuPlural 1 'база' 'базы' 'баз') -eq 'база')
Check 'склонение: 3 базы' ((Get-RuPlural 3 'база' 'базы' 'баз') -eq 'базы')
Check 'склонение: 5 баз' ((Get-RuPlural 5 'база' 'базы' 'баз') -eq 'баз')
Check 'склонение: 11 баз' ((Get-RuPlural 11 'база' 'базы' 'баз') -eq 'баз')
Check 'склонение: 21 база' ((Get-RuPlural 21 'база' 'базы' 'баз') -eq 'база')
Check 'склонение: 24 базы' ((Get-RuPlural 24 'база' 'базы' 'баз') -eq 'базы')

# 2. Короткие названия типов для колонки
Check 'тип MySQL' ((Get-DbTypeShort 'MySQL') -eq 'MySQL')
Check 'тип MariaDB' ((Get-DbTypeShort 'MariaDB') -eq 'MariaDB')
Check 'тип PostgreSQL' ((Get-DbTypeShort 'PostgreSQL') -eq 'PostgreSQL')
Check 'тип MS SQL' ((Get-DbTypeShort 'MSSQL') -eq 'MS SQL')
Check 'тип 1С' ((Get-DbTypeShort 'OneC') -eq '1С')
Check 'тип файлов' ((Get-DbTypeShort 'File') -eq 'Файлы')

# 3. Включение и выключение задания в разных представлениях конфигурации
$jo = [pscustomobject]@{ Name = 'A'; Enabled = $true }
Set-JobEnabled $jo $false
Check 'выключение PSCustomObject' ($jo.Enabled -eq $false)
Set-JobEnabled $jo $true
Check 'включение PSCustomObject' ($jo.Enabled -eq $true)
$jd = [ordered]@{ Name = 'B'; Enabled = $false }
Set-JobEnabled $jd $true
Check 'включение словаря' ($jd['Enabled'] -eq $true)

# 4. Сопоставление найденной базы с существующим заданием
$jMy = [pscustomobject]@{ Name = 'Alpha'; Type = 'MySQL'; Host = 'srv1'; Port = 3306; Databases = @('alpha') }
$jWild = [pscustomobject]@{ Name = 'All'; Type = 'MySQL'; Host = 'srv2'; Port = 0; Databases = @('*') }
$jPort = [pscustomobject]@{ Name = 'Port'; Type = 'MySQL'; Host = 'srv3'; Port = 3307; Databases = @('pdb') }
$j1cSrv = [pscustomobject]@{ Name = 'BUH'; Type = 'OneC'; BaseKind = 'Server'; Server = 'srv1c'; Ref = 'buh' }
$j1cFile = [pscustomobject]@{ Name = 'File1C'; Type = 'OneC'; BaseKind = 'File'; BasePath = 'C:\Base\Buh' }
$jFile = [pscustomobject]@{ Name = 'Docs'; Type = 'File'; SourcePath = 'D:\Docs' }
$Script:Config = [pscustomobject]@{ Jobs = @($jMy, $jWild, $jPort, $j1cSrv, $j1cFile, $jFile) }

$f = [pscustomobject]@{ Kind = 'MySQL'; Server = 'srv1'; Port = 3306; Database = 'alpha'; Path = '' }
Check 'найдена база -> задание' ([object]::ReferenceEquals((Get-JobForFound $f), $jMy))
$f2 = [pscustomobject]@{ Kind = 'MySQL'; Server = 'srv1'; Port = 3306; Database = 'beta'; Path = '' }
Check 'другая база того же сервера не совпадает' ($null -eq (Get-JobForFound $f2))
$f3 = [pscustomobject]@{ Kind = 'MySQL'; Server = 'srv2'; Port = 3306; Database = 'anydb'; Path = '' }
Check 'задание со всеми базами совпадает' ([object]::ReferenceEquals((Get-JobForFound $f3), $jWild))
$f4 = [pscustomobject]@{ Kind = 'MySQL'; Server = 'srv3'; Port = 3306; Database = 'pdb'; Path = '' }
Check 'несовпадение порта исключает задание' ($null -eq (Get-JobForFound $f4))
$f5 = [pscustomobject]@{ Kind = 'OneC'; Server = 'srv1c'; Database = 'buh'; Path = '' }
Check 'серверная 1С -> задание' ([object]::ReferenceEquals((Get-JobForFound $f5), $j1cSrv))
$f6 = [pscustomobject]@{ Kind = 'OneC'; Server = ''; Database = ''; Path = 'C:\Base\Buh\' }
Check 'файловая 1С -> задание (без слэша на конце)' ([object]::ReferenceEquals((Get-JobForFound $f6), $j1cFile))
$f7 = [pscustomobject]@{ Kind = 'File'; Server = ''; Database = ''; Path = 'D:\Docs' }
Check 'файловое задание -> задание' ([object]::ReferenceEquals((Get-JobForFound $f7), $jFile))
$f8 = [pscustomobject]@{ Kind = 'PostgreSQL'; Server = 'srv9'; Database = 'x'; Path = '' }
Check 'неизвестная база без задания' ($null -eq (Get-JobForFound $f8))

# 4б. Строки главного списка: найденные базы и задания без дублей
$jManual = [pscustomobject]@{ Name = 'Manual'; Type = 'MySQL'; Host = 'srv7'; Port = 3306; Databases = @('mdb'); Enabled = $true }
$Script:Config = [pscustomobject]@{ Jobs = @($jMy, $jManual) }
$Script:FoundItems = @($f, $f2)
$rows = @(Get-MainDbRows)
Check 'строки: найдено две базы и одно ручное задание' ($rows.Count -eq 3) "count=$($rows.Count)"
Check 'строки: первая база связана с заданием' ([object]::ReferenceEquals($rows[0].Job, $jMy))
Check 'строки: вторая база без задания' ($null -eq $rows[1].Job)
Check 'строки: статус найденной базы' ($rows[0].Status -eq 'Найдена')
Check 'строки: ручное задание отдельной строкой' ($rows[2].Name -eq 'Manual' -and $rows[2].Status -eq 'Настроено вручную')
Check 'строки: тип и расположение заполнены' ($rows[0].Type -eq 'MySQL' -and $rows[0].Location -eq 'srv1:3306')
Check 'строки: что копируется заполнено' ($rows[0].What -eq 'alpha')

# 4в. Все поддерживаемые типы найденных баз автоматически попадают в строки
$fPg = [pscustomobject]@{ Kind = 'PostgreSQL'; Server = 'pg1'; Port = 5432; Database = 'pgdb'; Path = ''; Name = 'PG'; Status = 'Найдена'; Location = 'pg1:5432' }
$fMs = [pscustomobject]@{ Kind = 'MSSQL'; Server = 'ms1'; Port = 1433; Database = 'msdb'; Path = ''; Name = 'MS'; Status = 'Найдена'; Location = 'ms1:1433' }
$f1cFile = [pscustomobject]@{ Kind = 'OneC'; Server = ''; Port = 0; Database = ''; Path = 'C:\1CBase\BUH'; Name = 'BUH'; Status = 'Найдена'; Location = 'C:\1CBase\BUH' }
$f1cSrv = [pscustomobject]@{ Kind = 'OneC'; Server = '1csrv'; Port = 1541; Database = 'buh'; Path = ''; Name = 'BUH_SRV'; Status = 'Найдена'; Location = '1csrv\buh' }
$fFile = [pscustomobject]@{ Kind = 'File'; Server = ''; Port = 0; Database = ''; Path = 'D:\Docs'; Name = 'Docs'; Status = 'Найдена'; Location = 'D:\Docs' }
$Script:Config = [pscustomobject]@{ Jobs = @() }
$Script:FoundItems = @($f, $fPg, $fMs, $f1cFile, $f1cSrv, $fFile)
$allRows = @(Get-MainDbRows)
Check 'все шесть найденных баз попали в главный список' ($allRows.Count -eq 6) "count=$($allRows.Count)"
Check 'PostgreSQL показан в списке' (@($allRows | Where-Object { $_.Type -eq 'PostgreSQL' }).Count -eq 1)
Check 'MS SQL показан в списке' (@($allRows | Where-Object { $_.Type -eq 'MS SQL' }).Count -eq 1)
Check 'файловая база 1С показана в списке' (@($allRows | Where-Object { $_.Type -eq '1С' -and $_.Name -eq 'BUH' }).Count -eq 1)
Check 'серверная 1С показана в списке' (@($allRows | Where-Object { $_.Type -eq '1С' -and $_.Name -eq 'BUH_SRV' }).Count -eq 1)
Check 'файловая база показана в списке' (@($allRows | Where-Object { $_.Type -eq 'Файловая база' -and $_.Name -eq 'Docs' }).Count -eq 1)
Check 'тип файловой базы читаемый' ((@($allRows | Where-Object { $_.Name -eq 'Docs' })[0].Type) -eq 'Файловая база')
Check 'что копируется у файловой базы' ((@($allRows | Where-Object { $_.Name -eq 'Docs' })[0].What) -eq 'Файловая база')
Check 'что копируется у серверной 1С' ((@($allRows | Where-Object { $_.Name -eq 'BUH_SRV' })[0].What) -eq 'База 1С: buh')

# 4г. Повторный поиск не создаёт второй строки, а выключенное задание
# остаётся выключенным (галочка после перезапуска читается из Enabled).
$jOff = [pscustomobject]@{ Name = 'alpha'; Type = 'MySQL'; Host = 'srv1'; Port = 3306; Databases = @('alpha'); Enabled = $false }
$Script:Config = [pscustomobject]@{ Jobs = @($jOff) }
$Script:FoundItems = @($f)
$again = @(Get-MainDbRows)
Check 'повторный поиск: одна строка без дубля задания' ($again.Count -eq 1) "count=$($again.Count)"
Check 'повторный поиск: строка связана с тем же заданием' ([object]::ReferenceEquals($again[0].Job, $jOff))
Check 'выключенная галочка остаётся выключенной' (-not (Get-BoolOr $again[0].Job.Enabled $true))

# 4д. База без достаточных настроек всё равно показывается, но с честным статусом
$fSrvOnly = [pscustomobject]@{ Kind = 'MySQL'; Server = 'srv9'; Port = 3306; Database = ''; Path = ''; Name = 'MySQL srv9'; Status = 'Сервер найден — нужны учётные данные'; Location = 'srv9:3306' }
$Script:Config = [pscustomobject]@{ Jobs = @() }
$Script:FoundItems = @($fSrvOnly)
$srvRows = @(Get-MainDbRows)
Check 'база без настроек не скрыта из списка' ($srvRows.Count -eq 1) "count=$($srvRows.Count)"
Check 'база без настроек помечена «Требуется настройка»' ($srvRows[0].Status -eq 'Требуется настройка')
Check 'база без настроек не выбирается автоматически' (-not $srvRows[0].CanSelect)

# 4е. Реальный Discovery -> JSON фонового задания -> строки главного списка.
# Создаём шесть отдельных файловых баз 1С, как отдельные папки на диске.
$realRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('dbbk-real-disc-' + [guid]::NewGuid().ToString('N'))
$baseNames = @('BO_Demo', 'FO_Demo', 'TM', 'TM_Demo', 'МеталлКонтакт', 'УТ11')
try {
    $null = New-Item -ItemType Directory -Path $realRoot -Force
    foreach ($bn in $baseNames) {
        $bd = Join-Path $realRoot $bn
        $null = New-Item -ItemType Directory -Path $bd -Force
        $null = New-Item -ItemType File -Path (Join-Path $bd '1Cv8.1CD') -Force
    }
    $realFound = @(Invoke-Discovery -Mode Full -Roots @($realRoot) -MaxDepth 3 -MaxDirs 20000)
    Check 'реальный Discovery нашёл все шесть файловых баз' ($realFound.Count -eq 6) "count=$($realFound.Count)"
    $realJson = $realFound | ConvertTo-Json -Depth 6 -Compress
    $realParsed = @($realJson | ConvertFrom-Json)
    Check 'результат Discovery переживает JSON фонового задания' ($realParsed.Count -eq 6) "count=$($realParsed.Count)"
    $Script:Config = [pscustomobject]@{ Jobs = @() }
    $Script:FoundItems = @($realParsed)
    $realRows = @(Get-MainDbRows)
    Check 'все шесть реально найденных баз попали в главный список' ($realRows.Count -eq 6) "count=$($realRows.Count)"
    $realNames = @($realRows | ForEach-Object { [string]$_.Name } | Sort-Object)
    $expectNames = @($baseNames | Sort-Object)
    Check 'в главном списке те же шесть имён баз' (($realNames -join '|') -eq ($expectNames -join '|')) ($realNames -join ',')
    Check 'найденные файловые базы имеют путь' (@($realRows | Where-Object { [string]$_.Location }).Count -eq 6)
} finally {
    try { Remove-Item -LiteralPath $realRoot -Recurse -Force -ErrorAction SilentlyContinue } catch { }
}

# 5. Статическая проверка интерфейса и запуска
$src = [System.IO.File]::ReadAllText((Join-Path $ProjectDir 'BackupManager.ps1'))
Check 'список с галочками' ($src -match '\$lvOv = New-Ctl ListView' -and $src -match '\$lvOv\.CheckBoxes = \$true')
Check 'колонка выбора присутствует' ($src -match '\$lvOv\.CheckBoxes = \$true')
$mainCols = [regex]::Match($src, '\$lvOv = New-Ctl ListView[\s\S]{0,1200}?\$lvOv\.Columns\.Add\(''Резервировать''[\s\S]{0,400}?''Название''[\s\S]{0,300}?''Тип''[\s\S]{0,300}?''Компьютер / папка''[\s\S]{0,300}?''Что копируется''[\s\S]{0,300}?''Статус''').Success
Check 'колонки главного списка в нужном порядке' $mainCols
Check 'счётчик всех найденных баз' ($src.Contains('Всего найдено баз: '))
Check 'счётчик выбранных для резервирования' ($src.Contains('Выбрано для резервирования: '))
Check 'кнопка обновления списка на главном' ($src.Contains("New-Button 'Обновить список'"))
Check 'кнопка добавить базу вручную' ($src.Contains("New-Button 'Добавить базу вручную'"))
Check 'кнопка изменить базу на главном' ($src.Contains("New-Button 'Изменить базу'"))
Check 'кнопка удалить задание на главном' ($src.Contains("New-Button 'Удалить задание'"))
Check 'кнопка проверить подключение на главном' ($src.Contains("New-Button 'Проверить подключение'"))
Check 'доступность действий зависит от строки' ($src -match 'function Update-MainActions' -and $src -match 'Add_SelectedIndexChanged\(\{ Update-MainActions \}\)')
Check 'единая тема таблиц применяется ко всем спискам' ($src -match 'function Initialize-ListViewTheme' -and $src -match 'function Initialize-AllListViews' -and $src -match 'Initialize-AllListViews \$main')
Check 'шапки таблиц рисуются тёмными' ($src -match 'Add_DrawColumnHeader' -and $src.Contains('$g.FillRectangle($headerBrush'))
Check 'в таблицах нет сетки и рамок' ($src.Contains('$list.GridLines = $false') -and $src.Contains("`$list.BorderStyle = 'None'"))
Check 'чередование строк включено' ($src -match 'function Set-ListViewBanding' -and $src -match 'Set-ListViewBanding \$lvOv')
Check 'наведение на строку оформлено' ($src -match 'Add_MouseMove' -and $src -match 'Add_MouseLeave')
# Регрессия главной ошибки: DrawItem не должен перекрывать текст подэлементов.
Check 'DrawItem не перекрывает текст строк' (-not ($src -match '\$list\.Add_DrawItem'))
Check 'DrawSubItem отдаёт текст штатной отрисовке' ($src -match '\$list\.Add_DrawSubItem\(\{ param\(\$s, \$e\) \$e\.DrawDefault = \$true')
Check 'фон строки задаётся через BackColor строки и подэлементов' ($src -match 'function Set-ListViewRowBack' -and $src -match 'Set-ListViewRowBack \$it' -and $src -match '\$si\.BackColor = \$Color')
# Полная тёмная тема: все формы, диалоги и динамические элементы.
Check 'единая функция тёмной темы всех контролов' ($src -match 'function Apply-DarkTheme')
Check 'тема применяется ко всему главному окну' ($src -match 'Apply-DarkTheme \$main')
Check 'тема применяется к формам при показе' ($src -match 'Add_Shown\(\{ param\(\$s, \$e\) Apply-DarkTheme \$s \}\)')
Check 'все формы по умолчанию тёмные' ($src -match '\$c\.BackColor = \$Script:C\.Page' -and $src -match 'if \(\$Type -eq ''Form''\)')
Check 'сообщения показываются в своём тёмном окне' ($src -match 'function Show-DarkMessage' -and $src -match 'Show-DarkMessage -Text \$Text')
Check 'тёмная тема прогресса и календаря' ($src -match 'function Set-ProgressBarDark' -and $src -match 'CalendarMonthBackground')
Check 'тёмная тема ссылок и списков' ($src -match 'System\.Windows\.Forms\.LinkLabel' -and $src -match 'CheckedListBox')
Check 'последняя колонка заполняет ширину' ($src -match 'function Fit-ListViewLastColumn' -and $src -match 'Add_Resize\(\{ Fit-ListViewLastColumn')
$discText = Get-FunctionText 'BackupManager.ps1' @('Complete-DiscoveryScan')
Check 'поиск обновляет главный список до карточек' ($discText.IndexOf('try { Update-MainList') -ge 0 -and $discText.IndexOf('try { Update-MainList') -lt $discText.IndexOf('try { Update-Overview'))
Check 'ошибка обновления главного списка не скрывается' ($discText -match '\$mainError' -and $discText -match 'Set-FoundStatus.*главный список')
Check 'старт показывает кэш в главном списке' ($src -match 'Read-DiscoveryCache[\s\S]{0,600}?Update-MainList')
Check 'кнопка выбрать все' ($src.Contains("New-Button 'Выбрать все'"))
Check 'кнопка снять выделение' ($src.Contains("New-Button 'Снять выделение'"))
Check 'галочка сохраняется сразу' ($src -match '\$lvOv\.Add_ItemChecked[\s\S]{0,2500}Save-Config -Quiet')
Check 'создание задания из найденной базы' ($src -match '\$lvOv\.Add_ItemChecked[\s\S]{0,1500}New-JobFromFound')
Check 'массовый выбор без дублей' ($src -match 'function Invoke-SelectAllDbs' -and $src -match 'New-JobFromFound')
Check 'задание «все базы» не выключается одной галочкой' ($src.Contains('настроено на все базы сервера'))
Check 'текст кнопки с количеством' ($src.Contains('Запустить для отмеченных баз ($sel $b)'))
Check 'диалог выбора папки' ($src.Contains('FolderBrowserDialog'))
Check 'проверка папки на запись' ($src -match 'Test-BackupFolder \$dest -Create')
Check 'подтверждение перед запуском' ($src -match 'Show-Msg \$msg .Question. .YesNo.')
Check 'запуск только выбранных' ($src -match "'-JobName'")
Check 'разовая папка без изменения настроек' ($src.Contains("'-BackupRootOverride', `$dest"))
Check 'отмена не запускает копирование' ($src -match 'Запуск отменён')

$be = [System.IO.File]::ReadAllText((Join-Path $ProjectDir 'Backup-Databases.ps1'))
Check 'движок принимает разовую папку' ($be -match '\[string\]\$BackupRootOverride =')
Check 'движок использует её в корне копий' ($be -match 'function Get-ConfiguredBackupRoot \{[\s\S]{0,300}\$Script:BackupRootOverride')
Check 'параметр не меняет конфигурацию' (-not ($be -match '\$Script:Cfg\.BackupRootPath\s*=\s*\$BackupRootOverride'))

# Итог
foreach ($l in $script:Log) { Write-Host $l }
Write-Host ""
$skip = 0
Write-Host "ИТОГО: пройдено $($script:Pass), провалено $($script:Fail), пропущено $skip"
if ($script:Fail -gt 0) { exit 1 }
