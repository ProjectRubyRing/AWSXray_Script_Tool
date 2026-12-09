<#
.SYNOPSIS
  X-Ray ツールの自動テスト (Excel 不要)。Windows PowerShell 5.1 / PowerShell 7 のどちらでも動く。
.DESCRIPTION
  解析ロジック (分類・自己時間・バケット計算・JSON 読み込み) と、
  Excel 出力 (tests\MockExcel.cs の模擬 Excel に書き出した内容) を検証する。
  実行: powershell -ExecutionPolicy Bypass -File tests\Run-Tests.ps1
#>
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts\XRayCommon.ps1'.Replace('\', [IO.Path]::DirectorySeparatorChar))
. (Join-Path $root 'scripts\XRayTraceWorkbook.ps1'.Replace('\', [IO.Path]::DirectorySeparatorChar))
if (-not ('XRayMock.Application' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'MockExcel.cs') }

$script:pass = 0; $script:fail = 0
function It {
    param([string]$Name, [scriptblock]$Body)
    try { & $Body; $script:pass++; Write-Host ("  [PASS] {0}" -f $Name) -ForegroundColor Green }
    catch { $script:fail++; Write-Host ("  [FAIL] {0}`n         {1}" -f $Name, $_.Exception.Message) -ForegroundColor Red }
}
function Assert-Equal { param($Expected, $Actual, [string]$What = '')
    if ($Expected -is [double] -or $Actual -is [double]) {
        if ([math]::Abs([double]$Expected - [double]$Actual) -gt 1e-6) { throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual) }
    } elseif ($Expected -ne $Actual) { throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual) }
}
function Assert-True { param($Cond, [string]$What) if (-not $Cond) { throw "$What : expected true" } }
function Join-Root { param([string]$Rel) return (Join-Path $root ($Rel.Replace('\', [IO.Path]::DirectorySeparatorChar))) }

function Get-Model {
    param([string]$Json, [string]$Name = 'test.json')
    $traces = Get-TraceObjects (ConvertFrom-JsonText $Json)
    $m = New-XRayTraceModel -TraceInfo $traces[0] -SourceName $Name
    [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs 50)
    return $m
}
function Get-Node { param($Model, [string]$Id) return @($Model.Nodes | Where-Object { $_.Id -eq $Id })[0] }
function New-Doc {
    # サブセグメントの配列から 1 セグメントの Raw data JSON を作る
    param($Subsegments, [double]$End = 1.0)
    $doc = @{ id = 'seg0'; name = 'svc'; trace_id = '1-00000000-000000000000000000000000'; start_time = 1000.0; end_time = 1000.0 + $End; subsegments = $Subsegments }
    return (@{ Id = '1-00000000-000000000000000000000000'; Segments = @(@{ Id = 'seg0'; Document = $doc }) } | ConvertTo-Json -Depth 30)
}

Write-Host ("PowerShell {0} / JSON parser: {1}" -f $PSVersionTable.PSVersion, $(if ($PSVersionTable.PSVersion.Major -lt 6) { 'JavaScriptSerializer' } else { 'ConvertFrom-Json -AsHashtable' }))

Write-Host 'JSON / モデル'
It 'Raw data (Document が文字列) を読み込める' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    Assert-Equal 9 $m.Nodes.Count 'nodes'
    Assert-Equal 912.0 ([math]::Round($m.TotalMs, 3)) 'total'
}
It '埋め込みサブセグメントの親IDを補う' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_ok_object_doc.json')))
    Assert-Equal '1111222233334444' (Get-Node $m '1111222233335551').ParentId 'parent id'
}
It '開始時刻の無いルートは末尾に並ぶ' {
    $j = '{"Segments":[{"Document":{"id":"x","name":"nostart"}},{"Document":{"id":"y","name":"ok","start_time":10,"end_time":11}}]}'
    $m = Get-Model $j
    Assert-Equal 'y' $m.Nodes[0].Id 'first node'
}

Write-Host '分類 (Java / DB クエリ / DB 借り受け / DB 初期接続)'
$syn = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_java_db_synthetic.json')))
It 'getConnection は DB借り受け、その中の Driver.connect は DB初期接続' {
    Assert-Equal 'DbBorrow' (Get-Node $syn 'a000000000000011').Category 'borrow'
    Assert-Equal 'DbConnect' (Get-Node $syn 'a000000000000012').Category 'connect'
    Assert-True ((Get-Node $syn 'a000000000000011').Note -like '*初期接続*') 'borrow note'
}
It 'sql 属性のあるサブセグメントは DBクエリ、ローカル処理は Java処理' {
    Assert-Equal 'DbQuery' (Get-Node $syn 'a000000000000013').Category 'query'
    Assert-Equal 'App' (Get-Node $syn 'a000000000000010').Category 'local'
    Assert-Equal 'App' (Get-Node $syn 'b000000000000001').Category 'downstream segment'
    Assert-Equal 'Remote' (Get-Node $syn 'a000000000000018').Category 'SQS'
}
It '遅い借り受けは「推定」と注記し、初期接続とは数えない' {
    $n = Get-Node $syn 'b000000000000010'
    Assert-True $n.SlowBorrow 'slow flag'
    Assert-True ($n.Note -like '*推定*') 'note'
    Assert-Equal 1 $syn.Analysis.Stats['DbConnect'].Count 'connect count'
    Assert-Equal 1 $syn.Analysis.SlowBorrows 'slow borrows'
    Assert-Equal 4 $syn.Analysis.DbEvents.Count 'events'
}
It 'HTTP 呼び出し内の connect は DB初期接続にしない' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    Assert-Equal 'Remote' (Get-Node $m 'b000000000000014').Category 'http connect'
    Assert-Equal 0 $m.Analysis.Stats['DbConnect'].Count 'connect count'
    Assert-Equal 'DbQuery' (Get-Node $m 'b000000000000012').Category 'DynamoDB'
    Assert-Equal 'Init' (Get-Node $m 'b000000000000011').Category 'Lambda init'
    Assert-Equal 'Remote' (Get-Node $m '70de5b6f19ff9a0a').Category 'API Gateway'
}
It 'クエリ名に connect を含んでも SQL 文があれば DBクエリ' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'mydb.connect'; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2; sql = @{ sanitized_query = 'SELECT connect FROM t' } }))
    Assert-Equal 'DbQuery' (Get-Node $m 's1').Category 'query'
}
It 'OpenTelemetry 形式 (annotation の db_system / metadata の code.function) を認識する' {
    $m = Get-Model (New-Doc @(
            @{ id = 's1'; name = 'SELECT orders'; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2; annotations = @{ db_system = 'postgresql' } },
            @{ id = 's2'; name = 'HikariDataSource'; start_time = 1000.3; end_time = 1000.31; metadata = @{ default = @{ 'code.namespace' = 'com.zaxxer.hikari.HikariDataSource'; 'code.function' = 'getConnection' } } }
        ))
    Assert-Equal 'DbQuery' (Get-Node $m 's1').Category 'otel query'
    Assert-Equal 'DbBorrow' (Get-Node $m 's2').Category 'otel borrow'
}
It 'db.system 付きの getConnection (新しい OpenTelemetry エージェント) も DB借り受け' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'HikariDataSource.getConnection'; start_time = 1000.1; end_time = 1000.101; metadata = @{ default = @{ 'db.system' = 'postgresql'; 'code.function' = 'getConnection' } } }))
    Assert-Equal 'DbBorrow' (Get-Node $m 's1').Category 'borrow with db.system'
}
It 'DB の文脈が無い connect は初期接続にしない (例: 名前だけの connect)' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'connect'; start_time = 1000.1; end_time = 1000.2 }))
    Assert-Equal 'App' (Get-Node $m 's1').Category 'plain connect'
}

Write-Host '自己時間 / バケット'
It '自己時間 = 所要 - 子の区間の和集合' {
    Assert-Equal 7.0 ([math]::Round((Get-Node $syn 'a000000000000001').SelfMs, 3)) 'order-service'
    Assert-Equal 30.6 ([math]::Round((Get-Node $syn 'a000000000000010').SelfMs, 3)) 'OrderResource.create'
    Assert-Equal 7.0 ([math]::Round((Get-Node $syn 'a000000000000011').SelfMs, 3)) 'borrow minus connect'
}
It '重なる子区間は二重に引かない' {
    $m = Get-Model (New-Doc @(
            @{ id = 'a'; name = 'a'; start_time = 1000.1; end_time = 1000.5 },
            @{ id = 'b'; name = 'b'; start_time = 1000.3; end_time = 1000.6 }
        ))
    Assert-Equal 500.0 ([math]::Round((Get-Node $m 'seg0').SelfMs, 3)) 'self'
}
It 'バケット境界ちょうどで 1 列はみ出さない' {
    $r = Get-XRayBucketRange 0 500 1000 40
    Assert-Equal 0 $r[0] 'b0'; Assert-Equal 19 $r[1] 'b1'
    $r = Get-XRayBucketRange 100 (100 + 0.3 * 1000 / 3 * 3) 1000 10
    Assert-Equal 1 $r[0] 'b0'; Assert-Equal 3 $r[1] 'b1'
    $r = Get-XRayBucketRange 999.99 1000 1000 40
    Assert-Equal 39 $r[0] 'last'; Assert-Equal 39 $r[1] 'last'
}
It '全体行は各列で最も長い分類を選ぶ' {
    $codes = Get-XRayCompositeCodes $syn 40
    Assert-Equal (Get-XRayCategoryDef 'DbConnect').Code $codes[2] 'col 2 (8-91ms)'
    Assert-Equal (Get-XRayCategoryDef 'DbQuery').Code $codes[24] 'col 24 (inventory UPDATE)'
}

Write-Host 'エラー / 共通'
It 'OK で例外なしのノードはエラー一覧に出さない / OK でも例外があれば出す' {
    $m = Get-Model (New-Doc @(
            @{ id = 'ok'; name = 'ok'; start_time = 1000.1; end_time = 1000.2 },
            @{ id = 'ex'; name = 'ex'; start_time = 1000.3; end_time = 1000.4; cause = @{ exceptions = @(@{ type = 'SQLException'; message = 'retry'; stack = @(@{ label = 'run' }) }) } }
        ))
    Assert-Equal 0 @(Get-NodeErrorRows (Get-Node $m 'ok')).Count 'ok rows'
    $rows = @(Get-NodeErrorRows (Get-Node $m 'ex'))
    Assert-Equal 1 $rows.Count 'ex rows'
    Assert-Equal 'run' $rows[0].Stack 'stack without path'
}
It 'シート名: 予約名 History と 31 文字超を回避' {
    $used = New-Object 'System.Collections.Generic.HashSet[string]'
    Assert-Equal 'History_' (ConvertTo-SafeSheetName -Name 'history' -Used $used) 'history'
    Assert-Equal 31 (ConvertTo-SafeSheetName -Name ('x' * 40) -Used $used).Length 'len'
}
It 'ミリ秒表記はロケールに依存しない' {
    $old = [Threading.Thread]::CurrentThread.CurrentCulture
    try {
        [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]'de-DE'
        Assert-Equal '1.25s' (Format-XRayMs 1250) 'sec'
        Assert-Equal '12.5ms' (Format-XRayMs 12.5) 'ms'
    } finally { [Threading.Thread]::CurrentThread.CurrentCulture = $old }
}
It '相対パスを絶対パスにする (Excel の SaveAs 用)' {
    Assert-True ([IO.Path]::IsPathRooted((Resolve-ToolPath 'out.xlsx'))) 'rooted'
}

Write-Host 'Excel 出力 (模擬 Excel)'
It 'Write-Rows: 数値だけの列は数値のまま、混在列は文字列にする' {
    $xl = New-Object XRayMock.Application; $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add(@('No', '値')); $rows.Add(@(1, 'a')); $rows.Add(@(2, 3.5))
    [void](Write-Rows -Ws $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1)
    Assert-True ($ws.Cells.Item(2, 1).Value2 -is [double]) 'numeric column stays numeric'
    Assert-Equal 'General' $ws.Cells.Item(2, 1).NumberFormat 'numeric format'
    Assert-Equal '3.5' $ws.Cells.Item(3, 2).Value2 'mixed column as text'
    Assert-Equal '@' $ws.Cells.Item(1, 1).NumberFormat 'header text'
}
$outDir = Join-Path ([IO.Path]::GetTempPath()) ('xray_test_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $outDir | Out-Null
try {
    It 'ConvertTo-XRayExcel.ps1 をサンプルで最後まで実行できる' {
        $inDir = Join-Root 'samples'
        $out = Join-Path $outDir 'trace.json'
        & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') -InputDir $inDir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $j = [IO.File]::ReadAllText($out)
        Assert-True ($j.Contains('"name":"Index"')) 'index sheet'
        Assert-True ($j.Contains('DB初期接続')) 'connect label'
        Assert-True ($j.Contains('借り受け中に初期接続が発生')) 'borrow note'
    }
    It 'Format-TraceList.ps1 をサンプルで最後まで実行できる' {
        $out = Join-Path $outDir 'list.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath (Join-Root 'samples') -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        Assert-True ([IO.File]::ReadAllText($out).Contains('TableStyleMedium1')) 'monotone table'
    }
    It '名前・注記・URL/SQL の列幅が内容 (長い DB エンドポイント・注記) を収める' {
        $models = New-Object System.Collections.Generic.List[object]
        $models.Add([pscustomobject]@{ SheetBase = 'syn'; Model = $syn })
        $xl = New-Object XRayMock.Application
        $wb = Export-XRayTraceWorkbook -Excel $xl -Models $models -OutputPath (Join-Path $outDir 'w.json') -Buckets 40 *>&1 | Where-Object { $_ -is [XRayMock.Workbook] } | Select-Object -First 1
        $ws = $wb.Worksheets.Item('syn')
        $longName = '  └ ' + (Get-Node $syn 'a000000000000013').Name
        Assert-True ($ws.ColWidths[2] -ge (Get-XRayTextWidth $longName)) ("name col {0} < {1}" -f $ws.ColWidths[2], (Get-XRayTextWidth $longName))
        $note = (Get-Node $syn 'b000000000000010').Note
        $noteCol = $script:ColTimeline + 40
        Assert-True ($ws.ColWidths[$noteCol] -ge (Get-XRayTextWidth $note)) ("note col {0} < {1}" -f $ws.ColWidths[$noteCol], (Get-XRayTextWidth $note))
        Assert-True ($ws.ColWidths[$noteCol + 3] -ge (Get-XRayTextWidth (Get-Node $syn 'a000000000000014').Resource)) 'sql col'
    }
    It '大きなトレース (2,000 サブセグメント) でも COM 呼び出しがノード数に比例しない' {
        $subs = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt 2000; $i++) {
            $s = 1000.0 + $i * 0.0005
            if ($i % 2 -eq 0) { $subs.Add(@{ id = "q$i"; name = 'db@host'; namespace = 'remote'; start_time = $s; end_time = $s + 0.0004; sql = @{ sanitized_query = 'SELECT 1' } }) }
            else { $subs.Add(@{ id = "j$i"; name = "work$i"; start_time = $s; end_time = $s + 0.0004 }) }
        }
        $m = Get-Model (New-Doc $subs 1.2)
        $models = New-Object System.Collections.Generic.List[object]
        $models.Add([pscustomobject]@{ SheetBase = 'big'; Model = $m })
        [XRayMock.Application]::ResetCallCount()
        $xl = New-Object XRayMock.Application
        $sw = [Diagnostics.Stopwatch]::StartNew()
        [void](Export-XRayTraceWorkbook -Excel $xl -Models $models -OutputPath (Join-Path $outDir 'big.json') -Buckets 40 *>&1)
        $calls = [XRayMock.Application]::CallCount
        Write-Host ("         COM 呼び出し {0} 回 / {1:0.0} 秒 (2,001 ノード)" -f $calls, $sw.Elapsed.TotalSeconds)
        Assert-True ($calls -lt 1500) "COM calls ($calls)"
    }
} finally {
    Remove-Item -LiteralPath $outDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ''
Write-Host ("結果: {0} 件成功 / {1} 件失敗" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
exit 0
