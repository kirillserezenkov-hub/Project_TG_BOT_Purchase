param([string]$JsonPath, [string]$Action = "send")

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# корень проекта = папка над db/
$root = Split-Path -Parent $PSScriptRoot
$dbPath = Join-Path $root "data\Закупки.accdb"
$json = Get-Content -Raw -Encoding UTF8 $JsonPath | ConvertFrom-Json

function Q([string]$v) {
    if ($null -eq $v) { return "''" }
    return "'" + ($v -replace "'", "''") + "'"
}

$engine = New-Object -ComObject DAO.DBEngine.120
$db = $engine.OpenDatabase($dbPath)

$db.TableDefs.Refresh()
try {
    $td0 = $db.TableDefs.Item("Заявки")
    $fld0 = $td0.Fields.Item("Статус")
    $fld0.ValidationRule = "In ('Принята','Отправлена на доработку','КП отправлены','Закрыта')"
    $fld0.ValidationText = "Допустимо: Принята, Отправлена на доработку, КП отправлены, Закрыта"
} catch { }

if ($Action -eq "listjson") {
    $rows = @()
    $rs = $db.OpenRecordset("SELECT * FROM [Заявки] ORDER BY [НомерПорядка] DESC")
    while (-not $rs.EOF) {
        $rows += [pscustomobject]@{
            num       = [int]$rs.Fields.Item("НомерПорядка").Value
            file      = [string]$rs.Fields.Item("НаименованиеЗаявки").Value
            status    = [string]$rs.Fields.Item("Статус").Value
            dept      = [string]$rs.Fields.Item("Подразделение").Value
            applicant = [string]$rs.Fields.Item("Заявитель").Value
            plates    = [int]$rs.Fields.Item("Пластины").Value
            packages  = [int]$rs.Fields.Item("Корпуса").Value
            trans     = [int]$rs.Fields.Item("Транзисторы").Value
            chem      = [int]$rs.Fields.Item("Химикаты").Value
        }
        $rs.MoveNext()
    }
    $rs.Close()
    ConvertTo-Json -InputObject @($rows) -Compress
    $db.Close()
    exit 0
}

if ($Action -eq "close") {
    $file = [string]$json.file
    $rs = $db.OpenRecordset("SELECT TOP 1 * FROM [Заявки] WHERE [НаименованиеЗаявки]=" + (Q $file) + " ORDER BY [НомерПорядка] DESC")
    if ($rs.EOF -or $rs.BOF) { Write-Output "NOT FOUND"; $rs.Close(); $db.Close(); exit 1 }
    $dept = [string]$rs.Fields.Item("Подразделение").Value
    $appl = [string]$rs.Fields.Item("Заявитель").Value
    $d1   = [string]$rs.Fields.Item("ДатаЗаявки").Value
    $due  = [string]$rs.Fields.Item("ТребуемыйСрок").Value
    $cont = [string]$rs.Fields.Item("Контакт").Value
    $pl = [int]$rs.Fields.Item("Пластины").Value
    $pk = [int]$rs.Fields.Item("Корпуса").Value
    $tr = [int]$rs.Fields.Item("Транзисторы").Value
    $ch = [int]$rs.Fields.Item("Химикаты").Value
    $rs.Close()
    $maxNum = 0
    $rs = $db.OpenRecordset("SELECT MAX([НомерПорядка]) AS M FROM [Заявки]")
    if (-not $rs.EOF -and -not $rs.BOF) {
        $v = $rs.Fields.Item("M").Value
        if ($null -ne $v -and $v -isnot [System.DBNull]) { $maxNum = [int]$v }
    }
    $rs.Close()
    $num = $maxNum + 1
    $sql = "INSERT INTO [Заявки] ([НомерПорядка],[НаименованиеЗаявки],[Подразделение],[Заявитель]," +
           "[ДатаЗаявки],[ТребуемыйСрок],[Контакт],[Пластины],[Корпуса],[Транзисторы],[Химикаты]," +
           "[Статус],[ИмяФайла],[ДатаПолучения]) VALUES (" +
           "$num, $(Q $file), $(Q $dept), $(Q $appl), $(Q $d1), $(Q $due), $(Q $cont), " +
           "$pl, $pk, $tr, $ch, 'Закрыта', $(Q $file), Now())"
    try { $db.Execute($sql) } catch {
        Write-Output ("CLOSE FAILED: " + $_.Exception.Message); $db.Close(); exit 1
    }
    Write-Output ("OK number=" + $num)
    $db.Close()
    exit 0
}

function Table-Exists([string]$name) {
    foreach ($td in $db.TableDefs) {
        if ($td.Name -eq $name) { return $true }
    }
    return $false
}

if (-not (Table-Exists "Заявки")) {
    $ddl = "CREATE TABLE [Заявки] (" +
        "[КодЗаявки] AUTOINCREMENT, [НомерПорядка] LONG, [НаименованиеЗаявки] TEXT(255), " +
        "[Подразделение] TEXT(255), [Заявитель] TEXT(255), [ДатаЗаявки] TEXT(50), " +
        "[ТребуемыйСрок] TEXT(255), [Контакт] TEXT(255), [Пластины] LONG, [Корпуса] LONG, " +
        "[Транзисторы] LONG, [Химикаты] LONG, [Статус] TEXT(50), [ИмяФайла] TEXT(255), " +
        "[ДатаПолучения] DATETIME)"
    $db.Execute($ddl)
    Write-Output "TABLE CREATED"
} else {
    Write-Output "TABLE EXISTS"
}

# правило для поля «Статус»
try {
    $td = $db.TableDefs.Item("Заявки")
    $fld = $td.Fields.Item("Статус")
    $fld.ValidationRule = "In ('Принята','Отправлена на доработку','КП отправлены','Закрыта')"
    $fld.ValidationText = "Допустимо: Принята, Отправлена на доработку, КП отправлены, Закрыта"
    Write-Output ("RULE: " + $fld.ValidationRule)
} catch {
    Write-Output ("RULE SKIP: " + $_.Exception.Message)
}

$maxNum = 0
$rs = $db.OpenRecordset("SELECT MAX([НомерПорядка]) AS M FROM [Заявки]")
if (-not $rs.EOF -and -not $rs.BOF) {
    $v = $rs.Fields.Item("M").Value
    if ($null -ne $v -and $v -isnot [System.DBNull]) { $maxNum = [int]$v }
}
$rs.Close()
$num = $maxNum + 1

$sql = "INSERT INTO [Заявки] ([НомерПорядка],[НаименованиеЗаявки],[Подразделение],[Заявитель]," +
       "[ДатаЗаявки],[ТребуемыйСрок],[Контакт],[Пластины],[Корпуса],[Транзисторы],[Химикаты]," +
       "[Статус],[ИмяФайла],[ДатаПолучения]) VALUES (" +
       "$num, $(Q $json.name), $(Q $json.dept), $(Q $json.applicant), $(Q $json.date), " +
       "$(Q $json.due), $(Q $json.contact), $([int]$json.plates), $([int]$json.packages), " +
       "$([int]$json.transistors), $([int]$json.chemicals), $(Q $json.status), " +
       "$(Q $json.file), Now())"

try {
    $db.Execute($sql)
} catch {
    Write-Output ("INSERT FAILED: " + $_.Exception.Message)
    $db.Close()
    exit 1
}

$total = 0
$rs = $db.OpenRecordset("SELECT COUNT(*) AS C FROM [Заявки]")
if (-not $rs.EOF) { $total = [int]$rs.Fields.Item("C").Value }
$rs.Close()

Write-Output ("OK number=" + $num + " total=" + $total)

$rs = $db.OpenRecordset("SELECT TOP 1 [НаименованиеЗаявки],[Заявитель],[Статус],[Пластины] FROM [Заявки] ORDER BY [НомерПорядка] DESC")
if (-not $rs.EOF) {
    Write-Output ("READBACK name=" + $rs.Fields.Item("НаименованиеЗаявки").Value +
                  " | applicant=" + $rs.Fields.Item("Заявитель").Value +
                  " | status=" + $rs.Fields.Item("Статус").Value +
                  " | plates=" + $rs.Fields.Item("Пластины").Value)
}
$rs.Close()
$db.Close()
