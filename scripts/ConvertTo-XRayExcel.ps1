<#
.SYNOPSIS
  X-Ray コンソールの「Raw data」JSON を Excel に変換する (1 JSON ファイル = 1 シート)。
.DESCRIPTION
  input\json フォルダ内の *.json を読み込み、X-Ray トレース詳細画面に近い構成
  (サマリ / セグメントタイムライン / エラー / 詳細属性) で 1 ファイル 1 シートに出力する。
  先頭に一覧用 Index シートを付ける (-NoIndex で省略可)。
  AWS への接続は一切行わない。ローカルの JSON と Excel(COM) のみ使用。
#>
[CmdletBinding()]
param(
    [string]$InputDir,
    [string]$OutputPath,
    [int]$Buckets = 0,
    [switch]$NoIndex,
    [switch]$Visible
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'XRayCommon.ps1')

$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $InputDir) { $InputDir = Join-Path $root 'input\json' }
if (-not $OutputPath) { $OutputPath = Join-Path $root ('output\XRay_Trace_{0:yyyyMMdd_HHmmss}.xlsx' -f (Get-Date)) }
if ($Buckets -le 0) { $Buckets = [int]$cfg.TimelineBuckets }
if ($Buckets -lt 10) { $Buckets = 10 }
if ($Buckets -gt 200) { $Buckets = 200 }

# 列定義 (タイムライン表)
$ColNo = 1; $ColTimelineStart = 13   # M列からガント
$StatusColors = @{
    'OK'       = (ConvertTo-ExcelColor 91 155 213)
    'Fault'    = (ConvertTo-ExcelColor 230 80 80)
    'Error'    = (ConvertTo-ExcelColor 255 165 0)
    'Throttle' = (ConvertTo-ExcelColor 255 217 102)
}
$HeaderColor = ConvertTo-ExcelColor 31 78 121
$SectionColor = ConvertTo-ExcelColor 221 235 247
$LabelColor = ConvertTo-ExcelColor 242 242 242

function Format-Ms {
    param([double]$Ms)
    if ($Ms -ge 1000) { return ('{0:0.###}s' -f ($Ms / 1000.0)) }
    return ('{0:0.#}ms' -f $Ms)
}

function Write-SectionTitle {
    param($Ws, [int]$Row, [string]$Text)
    $rng = $Ws.Range($Ws.Cells.Item($Row, 1), $Ws.Cells.Item($Row, 12))
    $rng.Interior.Color = $SectionColor
    $rng.Font.Bold = $true
    $Ws.Cells.Item($Row, 1).Value2 = $Text
}

function Set-HeaderStyle {
    param($Range)
    $Range.Interior.Color = $HeaderColor
    $Range.Font.Color = (ConvertTo-ExcelColor 255 255 255)
    $Range.Font.Bold = $true
}

function Get-OverallStatus {
    param($Nodes)
    $order = @('Fault', 'Throttle', 'Error')
    foreach ($s in $order) { if (@($Nodes | Where-Object { $_.Status -eq $s }).Count -gt 0) { return $s } }
    return 'OK'
}

function Write-TraceSheet {
    param($Ws, $Model, [int]$BucketCount)

    $nodes = $Model.Nodes.ToArray()
    $segCount = @($nodes | Where-Object { $_.Kind -eq 'Segment' }).Count
    $subCount = $nodes.Count - $segCount
    $faults = @($nodes | Where-Object { $_.Status -eq 'Fault' }).Count
    $errors = @($nodes | Where-Object { $_.Status -eq 'Error' }).Count
    $throttles = @($nodes | Where-Object { $_.Status -eq 'Throttle' }).Count
    $overall = Get-OverallStatus $nodes
    $rootNode = $null
    if ($Model.Roots.Count -gt 0) { $rootNode = @($Model.Roots | Sort-Object Start)[0] } elseif ($nodes.Count -gt 0) { $rootNode = $nodes[0] }
    $services = (@($nodes | Where-Object { $_.Kind -eq 'Segment' } | ForEach-Object { $_.Name } | Select-Object -Unique) -join ', ')
    $total = [double]$Model.TotalMs

    # 列幅
    $widths = @(5, 42, 12, 30, 10, 8, 8, 11, 11, 45, 18, 18)
    for ($i = 0; $i -lt $widths.Count; $i++) { $Ws.Columns.Item($i + 1).ColumnWidth = $widths[$i] }
    for ($b = 0; $b -lt $BucketCount; $b++) { $Ws.Columns.Item($ColTimelineStart + $b).ColumnWidth = 2.3 }

    # ---- タイトル
    $Ws.Cells.Item(1, 1).Value2 = [string](ConvertTo-CellText ("X-Ray トレース詳細: " + $Model.TraceId))
    $Ws.Cells.Item(1, 1).Font.Bold = $true
    $Ws.Cells.Item(1, 1).Font.Size = 14

    # ---- サマリ
    $jsonDur = ''
    if ($null -ne $Model.JsonDuration) { $jsonDur = [math]::Round($Model.JsonDuration * 1000.0, 3) }
    $summary = New-Object System.Collections.Generic.List[object]
    $summary.Add(@('ソースファイル', (ConvertTo-CellText $Model.SourceName)))
    $summary.Add(@('トレースID', (ConvertTo-CellText $Model.TraceId)))
    $summary.Add(@('開始時刻 (ローカル)', (ConvertTo-LocalTimeText $Model.TraceStart)))
    $summary.Add(@('開始時刻 (UTC)', (ConvertTo-LocalTimeText $Model.TraceStart -Utc)))
    $summary.Add(@('Duration[ms] (JSONのDuration)', $jsonDur))
    $summary.Add(@('Duration[ms] (セグメントから算出)', [math]::Round($total, 3)))
    $summary.Add(@('ステータス', $overall))
    $summary.Add(@('セグメント数 / サブセグメント数', "$segCount / $subCount"))
    $summary.Add(@('Fault / Error / Throttle', "$faults / $errors / $throttles"))
    $summary.Add(@('ルート セグメント', (ConvertTo-CellText $rootNode.Name)))
    $summary.Add(@('ルート HTTP メソッド', (ConvertTo-CellText $rootNode.Method)))
    $summary.Add(@('ルート URL', (ConvertTo-CellText $rootNode.Resource)))
    $summary.Add(@('ルート HTTP ステータス', $rootNode.HttpStatus))
    $summary.Add(@('関与サービス(セグメント名)', (ConvertTo-CellText $services)))
    $summary.Add(@('LimitExceeded', (ConvertTo-ScalarText $Model.LimitExceeded)))

    Write-SectionTitle -Ws $Ws -Row 3 -Text '■ トレース サマリ'
    $sumStart = 4
    [void](Write-Rows -Ws $Ws -Row $sumStart -Col 2 -Rows $summary -AsText)
    $lblRng = $Ws.Range($Ws.Cells.Item($sumStart, 2), $Ws.Cells.Item($sumStart + $summary.Count - 1, 2))
    $lblRng.Interior.Color = $LabelColor
    $lblRng.Font.Bold = $true
    $valRng = $Ws.Range($Ws.Cells.Item($sumStart, 3), $Ws.Cells.Item($sumStart + $summary.Count - 1, 3))
    $valRng.HorizontalAlignment = -4131   # xlLeft
    $Ws.Range($Ws.Cells.Item($sumStart, 2), $Ws.Cells.Item($sumStart + $summary.Count - 1, 2)).Borders.LineStyle = 1
    $statusRow = $sumStart + 6
    $Ws.Cells.Item($statusRow, 3).Interior.Color = $StatusColors[$overall]

    # ---- タイムライン
    $row = $sumStart + $summary.Count + 1
    Write-SectionTitle -Ws $Ws -Row $row -Text '■ セグメント タイムライン (X-Rayの「Segments timeline」相当)'
    $row++
    $hdr = @('No', '名前', '種別', 'Origin / Namespace', 'ステータス', 'Method', 'HTTP', '開始[ms]', '所要[ms]', 'URL / 操作 / リソース', 'ID', '親ID')
    $hdrCells = New-Object System.Collections.Generic.List[object]
    $line = New-Object System.Collections.Generic.List[object]
    foreach ($h in $hdr) { $line.Add($h) }
    for ($b = 0; $b -lt $BucketCount; $b++) {
        if ($b % 5 -eq 0) { $line.Add((Format-Ms ($total * $b / $BucketCount))) } else { $line.Add($null) }
    }
    $hdrCells.Add($line.ToArray())
    $hdrRng = Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $hdrCells
    Set-HeaderStyle $hdrRng
    $tlHeaderRow = $row
    $row++
    $tlFirst = $row

    $tlRows = New-Object System.Collections.Generic.List[object]
    $no = 1
    foreach ($n in $nodes) {
        $startMs = $null; $durMs = $null
        if ($null -ne $Model.TraceStart -and $null -ne $n.Start) { $startMs = [math]::Round(($n.Start - $Model.TraceStart) * 1000.0, 3) }
        if ($null -ne $n.Start -and $null -ne $n.End) { $durMs = [math]::Round(($n.End - $n.Start) * 1000.0, 3) }
        $prefix = ''
        if ($n.Depth -gt 0) { $prefix = (' ' * (($n.Depth - 1) * 2)) + '└ ' }
        $tlRows.Add(@($no, (ConvertTo-CellText ($prefix + $n.Name)), $n.Kind, (ConvertTo-CellText $n.Origin), $n.Status,
                (ConvertTo-CellText $n.Method), $n.HttpStatus, $startMs, $durMs, (ConvertTo-CellText $n.Resource),
                (ConvertTo-CellText $n.Id), (ConvertTo-CellText $n.ParentId)))
        $no++
    }
    if ($tlRows.Count -gt 0) {
        [void](Write-Rows -Ws $Ws -Row $tlFirst -Col 1 -Rows $tlRows -AsText)
        $tlLast = $tlFirst + $tlRows.Count - 1
        $Ws.Range($Ws.Cells.Item($tlFirst, 8), $Ws.Cells.Item($tlLast, 9)).NumberFormat = '#,##0.0'
        $Ws.Range($Ws.Cells.Item($tlHeaderRow, 1), $Ws.Cells.Item($tlLast, 12)).Borders.LineStyle = 1
        $i = 0
        foreach ($n in $nodes) {
            $r = $tlFirst + $i
            $color = $StatusColors[$n.Status]
            if ($n.Status -ne 'OK') { $Ws.Cells.Item($r, 5).Interior.Color = $color }
            if ($n.Kind -eq 'Segment') { $Ws.Range($Ws.Cells.Item($r, 1), $Ws.Cells.Item($r, 12)).Font.Bold = $true }
            if ($null -ne $n.Start -and $total -gt 0) {
                $s = ($n.Start - $Model.TraceStart) * 1000.0
                if ($null -ne $n.End) { $e = ($n.End - $Model.TraceStart) * 1000.0 } else { $e = $total }
                $b0 = [int][math]::Floor($s / $total * $BucketCount)
                $b1 = [int][math]::Ceiling($e / $total * $BucketCount) - 1
                if ($b0 -lt 0) { $b0 = 0 }
                if ($b0 -gt $BucketCount - 1) { $b0 = $BucketCount - 1 }
                if ($b1 -lt $b0) { $b1 = $b0 }
                if ($b1 -gt $BucketCount - 1) { $b1 = $BucketCount - 1 }
                $Ws.Range($Ws.Cells.Item($r, $ColTimelineStart + $b0), $Ws.Cells.Item($r, $ColTimelineStart + $b1)).Interior.Color = $color
            } elseif ($null -ne $n.Start) {
                $Ws.Cells.Item($r, $ColTimelineStart).Interior.Color = $color
            }
            $i++
        }
        $row = $tlLast + 1
    }
    $row++

    # ---- エラー / 例外
    Write-SectionTitle -Ws $Ws -Row $row -Text '■ エラー / 例外 (Fault・Error・Throttle のセグメント)'
    $row++
    $eh = New-Object System.Collections.Generic.List[object]
    $eh.Add(@('No', '名前', '種別', '例外タイプ / ステータス', 'メッセージ'))
    Set-HeaderStyle (Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $eh -AsText)
    $row++
    $errRows = New-Object System.Collections.Generic.List[object]
    $en = 1
    foreach ($n in $nodes) {
        foreach ($e in @(Get-NodeErrorRows $n)) {
            $errRows.Add(@($en, (ConvertTo-CellText $n.Name), $n.Kind, (ConvertTo-CellText $e.Type), (ConvertTo-CellText $e.Message)))
            if ($e.Stack) { $errRows.Add(@($null, $null, $null, 'スタック(上位8)', (ConvertTo-CellText $e.Stack))) }
            $en++
        }
    }
    if ($errRows.Count -eq 0) { $errRows.Add(@($null, 'エラーはありません', $null, $null, $null)) }
    [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $errRows -AsText)
    $row += $errRows.Count + 1

    # ---- 詳細 (HTTP / AWS / SQL / annotations / metadata ...)
    Write-SectionTitle -Ws $Ws -Row $row -Text '■ 詳細属性 (http / aws / annotations / metadata / sql など、全セグメント・サブセグメント)'
    $row++
    $dh = New-Object System.Collections.Generic.List[object]
    $dh.Add(@('No', '名前', '種別', 'キー', '値'))
    Set-HeaderStyle (Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $dh -AsText)
    $row++
    $detailRows = New-Object System.Collections.Generic.List[object]
    $dn = 1
    foreach ($n in $nodes) {
        foreach ($kv in @(Get-NodeDetailRows $n)) {
            $detailRows.Add(@($dn, (ConvertTo-CellText $n.Name), $n.Kind, (ConvertTo-CellText $kv[0]), (ConvertTo-CellText $kv[1])))
            $dn++
        }
    }
    if ($detailRows.Count -gt 0) { [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $detailRows -AsText) }

    return [pscustomobject]@{
        TraceId = $Model.TraceId; Start = (ConvertTo-LocalTimeText $Model.TraceStart); TotalMs = [math]::Round($total, 3)
        Segments = $segCount; Subsegments = $subCount; Faults = $faults; Errors = $errors; Throttles = $throttles
        Status = $overall; RootUrl = $rootNode.Resource
    }
}

# ================================================================ main
if (-not (Test-Path -LiteralPath $InputDir)) { throw "入力フォルダがありません: $InputDir" }
$files = @(Get-ChildItem -LiteralPath $InputDir -Filter '*.json' -File | Sort-Object Name)
if ($files.Count -eq 0) {
    Write-Host "JSONファイルが見つかりません: $InputDir" -ForegroundColor Yellow
    Write-Host 'X-Rayトレース詳細の「Raw data」をコピーし、1_SaveRawJsonFromClipboard.bat で保存するか、手動で *.json として配置してください。'
    exit 1
}

$outDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

Write-Host ("対象JSON: {0} 件  (入力: {1})" -f $files.Count, $InputDir)

# 先にJSONを解析 (Excelは解析成功分があるときだけ起動)
$models = New-Object System.Collections.Generic.List[object]
$failed = New-Object System.Collections.Generic.List[string]
foreach ($f in $files) {
    try {
        $text = [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
        $parsed = ConvertFrom-JsonText $text
        $traces = Get-TraceObjects $parsed
        $idx = 1
        foreach ($t in $traces) {
            $name = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
            if ($traces.Count -gt 1) { $name = "${name}_$idx" }
            $m = New-XRayTraceModel -TraceInfo $t -SourceName $f.Name
            if ($m.Nodes.Count -eq 0) { throw 'セグメントが含まれていません。' }
            $models.Add([pscustomobject]@{ SheetBase = $name; Model = $m })
            $idx++
        }
        Write-Host ("  [解析OK] {0}" -f $f.Name)
    } catch {
        $failed.Add($f.Name)
        Write-Host ("  [解析NG] {0} : {1}" -f $f.Name, $_.Exception.Message) -ForegroundColor Red
    }
}
if ($models.Count -eq 0) { Write-Host '出力可能なトレースがありません。' -ForegroundColor Red; exit 2 }

$xl = $null; $wb = $null
try {
    $xl = New-ExcelApplication
    $xl.SheetsInNewWorkbook = 1
    $wb = $xl.Workbooks.Add()
    $used = New-Object 'System.Collections.Generic.HashSet[string]'
    $indexRows = New-Object System.Collections.Generic.List[object]
    $firstSheet = $wb.Worksheets.Item(1)
    $indexSheet = $null
    $sheetNames = New-Object System.Collections.Generic.List[string]
    if (-not $NoIndex) { $indexSheet = $firstSheet; $indexSheet.Name = 'Index'; [void]$used.Add('index') }

    $k = 0
    foreach ($item in $models) {
        if ($k -eq 0 -and $NoIndex) {
            $ws = $firstSheet
        } else {
            $ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
        }
        $sheetName = ConvertTo-SafeSheetName -Name $item.SheetBase -Used $used
        $ws.Name = $sheetName
        $info = Write-TraceSheet -Ws $ws -Model $item.Model -BucketCount $Buckets
        $info | Add-Member -NotePropertyName Sheet -NotePropertyValue $sheetName
        $info | Add-Member -NotePropertyName Source -NotePropertyValue $item.Model.SourceName
        $indexRows.Add($info)
        Write-Host ("  [出力] シート '{0}' : {1}" -f $sheetName, $item.Model.TraceId)
        $k++
    }

    if ($null -ne $indexSheet) {
        $indexSheet.Columns.Item(1).ColumnWidth = 5
        $indexSheet.Cells.Item(1, 1).Value2 = 'X-Ray トレース一覧 (Index)'
        $indexSheet.Cells.Item(1, 1).Font.Bold = $true
        $indexSheet.Cells.Item(1, 1).Font.Size = 14
        $hdr = New-Object System.Collections.Generic.List[object]
        $hdr.Add(@('No', 'シート', 'ソースファイル', 'トレースID', '開始時刻', '所要[ms]', 'ステータス', 'Seg数', 'Sub数', 'Fault', 'Error', 'Throttle', 'ルートURL'))
        Set-HeaderStyle (Write-Rows -Ws $indexSheet -Row 3 -Col 1 -Rows $hdr -AsText)
        $rows = New-Object System.Collections.Generic.List[object]
        $n = 1
        foreach ($i in $indexRows) {
            $rows.Add(@($n, $i.Sheet, (ConvertTo-CellText $i.Source), (ConvertTo-CellText $i.TraceId), $i.Start, $i.TotalMs, $i.Status,
                    $i.Segments, $i.Subsegments, $i.Faults, $i.Errors, $i.Throttles, (ConvertTo-CellText $i.RootUrl)))
            $n++
        }
        [void](Write-Rows -Ws $indexSheet -Row 4 -Col 1 -Rows $rows -AsText)
        for ($j = 0; $j -lt $indexRows.Count; $j++) {
            $r = 4 + $j
            [void]$indexSheet.Hyperlinks.Add($indexSheet.Cells.Item($r, 2), '', ("'{0}'!A1" -f $indexRows[$j].Sheet), '', [string]$indexRows[$j].Sheet)
            $st = $indexRows[$j].Status
            if ($st -ne 'OK') { $indexSheet.Cells.Item($r, 7).Interior.Color = $StatusColors[$st] }
        }
        $indexSheet.Range($indexSheet.Cells.Item(3, 1), $indexSheet.Cells.Item(3 + $indexRows.Count, 13)).Borders.LineStyle = 1
        $indexSheet.Range($indexSheet.Cells.Item(4, 6), $indexSheet.Cells.Item(3 + $indexRows.Count, 6)).NumberFormat = '#,##0.0'
        $iw = @(5, 32, 36, 40, 24, 12, 12, 7, 7, 7, 7, 9, 60)
        for ($c = 0; $c -lt $iw.Count; $c++) { $indexSheet.Columns.Item($c + 1).ColumnWidth = $iw[$c] }
    }

    $wb.Worksheets.Item(1).Activate()
    $wb.SaveAs($OutputPath, 51)
    Write-Host ''
    Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
    if ($failed.Count -gt 0) { Write-Host ("解析できなかったファイル: {0}" -f ($failed -join ', ')) -ForegroundColor Yellow }
} finally {
    Close-ExcelApplication -Excel $xl -Workbook $wb
}
if ($Visible) { Start-Process -FilePath $OutputPath }
