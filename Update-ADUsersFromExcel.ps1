<#
.SYNOPSIS
    Массовое обновление учётных записей Active Directory по штатному списку из Excel.

.DESCRIPTION
    Скрипт читает выгрузку штатного расписания (Excel без заголовков) и для каждого сотрудника:
      * записывает в AD подразделение (Department), должность (Title) и организацию (Company);
      * переносит учётную запись в OU своего подразделения.

    Формат листа:
      * строка-заголовок подразделения: в колонке A «Название подразделения с ДД.ММ.ГГГГ [года]»;
      * строки сотрудников ниже неё: колонка B - ФИО (пометки в скобках отбрасываются),
        колонка F - должность.

    Все изменения можно сначала посмотреть без записи в AD: запустите с ключом -WhatIf.

.EXAMPLE
    .\Update-ADUsersFromExcel.ps1 -ExcelFile .\staff.xlsx -SearchBase "OU=Departments,OU=Users,DC=example,DC=local" -Company "Example LLC" -WhatIf
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$ExcelFile,

    # OU, внутри которой ищутся OU подразделений
    [Parameter(Mandatory)]
    [string]$SearchBase,

    [Parameter(Mandatory)]
    [string]$Company
)

Import-Module ActiveDirectory
Import-Module ImportExcel

# Название подразделения в Excel -> имя OU в AD, если они не совпадают
# (например, OU когда-то создали с опечаткой или сокращением).
$OUMap = @{
    "Отдел информационных технологий" = "Отдел ИТ"
}

# Название подразделения в Excel -> значение атрибута Department.
# Нужно, когда название длиннее 64 символов (предел атрибута Department в AD).
$DepartmentMap = @{
    "Служба технического обслуживания и ремонта инженерного оборудования зданий и сооружений" = "Служба ТО и ремонта инженерного оборудования"
}

# Экранирование значения для фильтра Get-AD*: апостроф в имени (О'Нил) иначе ломает фильтр
function ConvertTo-FilterValue([string]$Value) {
    return $Value -replace "'", "''"
}

$rows = Import-Excel $ExcelFile -NoHeader

$CurrentDepartment = $null
$TargetOU = $null

foreach ($row in $rows) {
    # Пустые строки
    if ([string]::IsNullOrWhiteSpace($row.P1) -and [string]::IsNullOrWhiteSpace($row.P2)) {
        continue
    }

    # Строка-заголовок подразделения: «Название с ДД.ММ.ГГГГ [года]»
    if ($row.P1 -match "^.+с \d{2}\.\d{2}\.\d{4}( года)?$") {
        $CurrentDepartment = ($row.P1 -replace '\s+с\s+\d{2}\.\d{2}\.\d{4}( года)?$', '').Trim()

        Write-Host ""
        Write-Host "===== $CurrentDepartment =====" -ForegroundColor Cyan

        # OU подразделения ищется только внутри $SearchBase
        $OUToFind = $CurrentDepartment
        if ($OUMap.ContainsKey($CurrentDepartment)) {
            $OUToFind = $OUMap[$CurrentDepartment]
        }
        Write-Host "Ищу OU: [$OUToFind]" -ForegroundColor Cyan

        $OU = @(Get-ADOrganizationalUnit `
                -SearchBase $SearchBase `
                -Filter "Name -eq '$(ConvertTo-FilterValue $OUToFind)'")

        if ($OU.Count -ne 1) {
            Write-Host "Ошибка поиска OU для: $CurrentDepartment. Найдено: $($OU.Count)" -ForegroundColor Red
            $TargetOU = $null
            continue
        }

        $OU | Format-Table Name, DistinguishedName
        $TargetOU = $OU[0].DistinguishedName
        Write-Host "OU найдена." -ForegroundColor Green
        continue
    }

    # Сотрудники до первого заголовка подразделения и строки без ФИО пропускаются
    if ([string]::IsNullOrWhiteSpace($CurrentDepartment) -or [string]::IsNullOrWhiteSpace($row.P2)) {
        continue
    }

    # ФИО без пометок в скобках («Иванов Иван Иванович (декрет)» -> «Иванов Иван Иванович»)
    $Name = ($row.P2 -replace '\s*\([^)]*\)', '').Trim()

    # Должность: переносы строк и неразрывные пробелы из ячеек Excel -> обычные пробелы
    $Title = $row.P6
    if ($Title) {
        $Title = $Title -replace "`r", ""
        $Title = $Title -replace "`n", " "
        $Title = $Title.Replace([char]160, ' ')
        $Title = $Title.Trim()
    }

    # Поиск учётной записи по полному имени
    $Users = @(Get-ADUser `
            -Filter "Name -eq '$(ConvertTo-FilterValue $Name)'" `
            -Properties DistinguishedName)

    if ($Users.Count -eq 0) {
        Write-Host "НЕ НАЙДЕН: $Name" -ForegroundColor Red
        continue
    }
    if ($Users.Count -gt 1) {
        Write-Host "НЕСКОЛЬКО ПОЛЬЗОВАТЕЛЕЙ: $Name" -ForegroundColor Yellow
        continue
    }
    $User = $Users[0]

    # Что записывать в Department
    $DepartmentToWrite = $CurrentDepartment
    if ($DepartmentMap.ContainsKey($CurrentDepartment)) {
        $DepartmentToWrite = $DepartmentMap[$CurrentDepartment]
    }

    # Атрибут Department в AD не длиннее 64 символов
    if ($DepartmentToWrite.Length -gt 64) {
        Write-Host "Слишком длинный Department ($($DepartmentToWrite.Length)): $DepartmentToWrite" -ForegroundColor Red
        continue
    }

    # Обновление атрибутов (с -WhatIf только показывает, что было бы сделано)
    Set-ADUser $User `
        -Department $DepartmentToWrite `
        -Title $Title `
        -Company $Company

    # Перенос в OU подразделения, только если она найдена
    if ($TargetOU) {
        if (-not $User.DistinguishedName.EndsWith($TargetOU)) {
            Move-ADObject `
                -Identity $User.DistinguishedName `
                -TargetPath $TargetOU

            Write-Host "OK: $Name -> $CurrentDepartment" -ForegroundColor Green
        }
        else {
            Write-Host "Уже в нужной OU: $Name" -ForegroundColor DarkYellow
        }
    }
}

Write-Host ""
Write-Host "=========== ГОТОВО ===========" -ForegroundColor Cyan
