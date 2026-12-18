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

$exists = $false
foreach ($td in $db.TableDefs) { if ($td.Name -eq "ЗапросыКП") { $exists = $true } }

if (-not $exists) {
    $ddl = "CREATE TABLE [ЗапросыКП] (" +
        "[КодЗапроса] AUTOINCREMENT, [НомерПорядка] LONG, [НомерЗаявки] LONG, " +
        "[НаименованиеЗаявки] TEXT(255), [Позиция] TEXT(255), [Характеристики] TEXT(255), " +
        "[Поставщик] TEXT(255), [Email] TEXT(255), [Тема] TEXT(255), [ThreadID] TEXT(120), " +
        "[ДатаОтправки] DATETIME, [Статус] TEXT(50), [ДатаОтвета] DATETIME, [ОтветОт] TEXT(255))"
    $db.Execute($ddl)
    Write-Output "TABLE CREATED"
}

$db.TableDefs.Refresh()
try {
    $td = $db.TableDefs.Item("ЗапросыКП")
    $fld = $td.Fields.Item("Статус")
    $fld.ValidationRule = "In ('Отправлен','Получен ответ')"
    $fld.ValidationText = "Допустимо: Отправлен, Получен ответ"
} catch {
    Write-Output ("RULE SKIP: " + $_.Exception.Message)
}

if ($Action -eq "send") {
    $maxNum = 0
    $rs = $db.OpenRecordset("SELECT MAX([НомерПорядка]) AS M FROM [ЗапросыКП]")
    if (-not $rs.EOF -and -not $rs.BOF) {
        $v = $rs.Fields.Item("M").Value
        if ($null -ne $v -and $v -isnot [System.DBNull]) { $maxNum = [int]$v }
    }
    $rs.Close()
    $num = $maxNum + 1
    $sentSql = "Now()"
    if ($json.sent_date) {
        try { $sentSql = "#" + ([datetime]$json.sent_date).ToString("yyyy-MM-dd HH:mm:ss") + "#" } catch { $sentSql = "Now()" }
    }
    $sql = "INSERT INTO [ЗапросыКП] ([НомерПорядка],[НомерЗаявки],[НаименованиеЗаявки],[Позиция]," +
           "[Характеристики],[Поставщик],[Email],[Тема],[ThreadID],[ДатаОтправки],[Статус]) VALUES (" +
           "$num, $([int]$json.req_number), $(Q $json.file), $(Q $json.position), " +
           "$(Q $json.tz), $(Q $json.supplier), $(Q $json.email), $(Q $json.subject), " +
           "$(Q $json.thread_id), " + $sentSql + ", 'Отправлен')"
    try { $db.Execute($sql) } catch {
        Write-Output ("INSERT FAILED: " + $_.Exception.Message); $db.Close(); exit 1
    }
    Write-Output ("OK number=" + $num)
}
elseif ($Action -eq "reply") {
    $tid = [string]$json.thread_id
    $from = [string]$json.from_addr
    $when = $json.date
    $dateSql = "Now()"
    if ($when) {
        try { $dateSql = "#" + ([datetime]$when).ToString("yyyy-MM-dd HH:mm:ss") + "#" } catch { $dateSql = "Now()" }
    }
    $sql = "UPDATE [ЗапросыКП] SET [Статус]='Получен ответ', [ДатаОтвета]=" + $dateSql +
           ", [ОтветОт]=" + (Q $from) + " WHERE [ThreadID]=" + (Q $tid) +
           " AND [Статус]='Отправлен'"
    $db.Execute($sql)
    Write-Output ("REPLY ok thread=" + $tid)
}
elseif ($Action -eq "listjson") {
    $rows = @()
    $rs = $db.OpenRecordset("SELECT * FROM [ЗапросыКП] ORDER BY [НомерЗаявки], [НомерПорядка]")
    while (-not $rs.EOF) {
        $d = ""
        $da = ""
        try { if ($rs.Fields.Item("ДатаОтправки").Value -isnot [System.DBNull]) {
            $d = ([datetime]$rs.Fields.Item("ДатаОтправки").Value).ToString("dd.MM.yyyy HH:mm") } } catch {}
        try { if ($rs.Fields.Item("ДатаОтвета").Value -isnot [System.DBNull]) {
            $da = ([datetime]$rs.Fields.Item("ДатаОтвета").Value).ToString("dd.MM.yyyy HH:mm") } } catch {}
        $rows += [pscustomobject]@{
            num      = [int]$rs.Fields.Item("НомерПорядка").Value
            req      = [int]$rs.Fields.Item("НомерЗаявки").Value
            file     = [string]$rs.Fields.Item("НаименованиеЗаявки").Value
            supplier = [string]$rs.Fields.Item("Поставщик").Value
            position = [string]$rs.Fields.Item("Позиция").Value
            status   = [string]$rs.Fields.Item("Статус").Value
            thread   = [string]$rs.Fields.Item("ThreadID").Value
            sent     = $d
            replied  = $da
            from     = [string]$rs.Fields.Item("ОтветОт").Value
        }
        $rs.MoveNext()
    }
    $rs.Close()
    ConvertTo-Json -InputObject @($rows) -Compress
}
elseif ($Action -eq "list") {
    $rs = $db.OpenRecordset("SELECT * FROM [ЗапросыКП] ORDER BY [НомерПорядка]")
    while (-not $rs.EOF) {
        Write-Output ([string]$rs.Fields.Item("НомерПорядка").Value + " | " +
            $rs.Fields.Item("Поставщик").Value + " | " +
            $rs.Fields.Item("Позиция").Value + " | " +
            $rs.Fields.Item("Статус").Value)
        $rs.MoveNext()
    }
    $rs.Close()
}

$db.Close()
