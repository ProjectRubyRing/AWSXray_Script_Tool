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
    if (($null -eq $Expected) -ne ($null -eq $Actual)) { throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual) }
    if ($Expected -is [double] -or $Actual -is [double]) {
        if ([math]::Abs([double]$Expected - [double]$Actual) -gt 1e-6) { throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual) }
    } elseif ($Expected -ne $Actual) { throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual) }
}
function Assert-True { param($Cond, [string]$What) if (-not $Cond) { throw "$What : expected true" } }
function Join-Root { param([string]$Rel) return (Join-Path $root ($Rel.Replace('\', [IO.Path]::DirectorySeparatorChar))) }
# リンクは HYPERLINK 関数として書き込む (模擬 Excel は数式を計算しないので、数式の文字列から読む)
$script:LinkFormulaRegex = '^=HYPERLINK\("((?:[^"]|"")*)","((?:[^"]|"")*)"\)$'
function Get-CellText {
    # セルに表示される文字列 (HYPERLINK 関数なら表示名)
    param($Value)
    $m = [regex]::Match([string]$Value, $script:LinkFormulaRegex)
    if ($m.Success) { return $m.Groups[2].Value.Replace('""', '"') }
    return [string]$Value
}
function Get-SheetLinks {
    # シートのリンク一覧: r, c, address (URL), sub (ブック内のリンク先。'#' の後ろ), text (表示名)
    param($Sheet)
    foreach ($cell in $Sheet.cells) {
        if (-not $cell.isFormula) { continue }
        $m = [regex]::Match([string]$cell.v, $script:LinkFormulaRegex)
        if (-not $m.Success) { continue }
        $loc = $m.Groups[1].Value.Replace('""', '"')
        $address = $loc; $sub = ''
        if ($loc.StartsWith('#')) { $address = ''; $sub = $loc.Substring(1) }
        [pscustomobject]@{ r = $cell.r; c = $cell.c; address = $address; sub = $sub; text = $m.Groups[2].Value.Replace('""', '"') }
    }
}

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

[void](ConvertFrom-JsonText '{}')
Write-Host ("PowerShell {0} / JSON parser: {1}" -f $PSVersionTable.PSVersion, $script:JsonParserKind)

Write-Host 'JSON / モデル'
It 'JSON の日時らしい文字列・キーの大文字小文字・小数の表記をそのまま保つ (PowerShell 7 でも)' {
    $o = ConvertFrom-JsonText '{"ts":"2026-12-10T04:45:00.123Z","Id":"upper","id":"lower","n":1765281100.42,"i":7,"a":[1,"x",{"k":null}],"b":true}'
    Assert-Equal '2026-12-10T04:45:00.123Z' $o['ts'] 'date-like string'
    Assert-True ($o['ts'] -is [string]) 'string type'
    Assert-Equal 'upper' $o['Id'] 'Id'
    Assert-Equal 'lower' $o['id'] 'id'
    Assert-Equal '1765281100.42' (ConvertTo-ScalarText $o['n']) 'decimal text'
    Assert-Equal 7 (ConvertTo-Double $o['i']) 'int'
    Assert-Equal 3 @($o['a']).Count 'array'
    Assert-True ($o['a'][2] -is [System.Collections.IDictionary]) 'nested object'
    Assert-True ($o['b'] -is [bool]) 'bool'
    $arr = ConvertFrom-JsonText '[{"id":"x"}]'
    Assert-True ($arr -is [array]) 'top-level array stays array'
    Assert-Equal 1 $arr.Count 'one element'
}
It 'Raw data (Document が文字列) を読み込める' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    Assert-Equal 9 $m.Nodes.Count 'nodes'
    Assert-Equal 912.0 ([math]::Round($m.TotalMs, 3)) 'total'
}
It '壊れた Segment.Document の位置と理由をエラーに残す' {
    $j = '{"Id":"1-a","Segments":[{"Id":"s1","Document":"{\"id\":\"s1\",\"start_time\":1,\"end_time\":2}"},{"Id":"s2","Document":"{\"id\":\"s2\",\"start_ti"}]}'
    $t = Get-TraceObjects (ConvertFrom-JsonText $j)
    Assert-True ($t[0].Error -like 'Segments`[1`] の解析に失敗しました: *') ("error: " + $t[0].Error)
    Assert-True ($t[0].Error.Length -gt 'Segments[1] の解析に失敗しました: '.Length) 'has inner reason'
    $t2 = Get-TraceObjects (ConvertFrom-JsonText '{"Segments":[{"Document":{"name":"noid"}}]}')
    Assert-True ($t2[0].Error -like '*id がありません*') ("error: " + $t2[0].Error)
}
It 'Segment の外側と Document の ID が違う場合はそのトレースだけを拒否する' {
    $ts = Get-TraceObjects (ConvertFrom-JsonText '{"Traces":[{"Id":"bad","Segments":[{"Id":"a","Document":{"id":"b"}}]},{"Id":"good","Segments":[{"Id":"c","Document":{"id":"c"}}]}]}')
    Assert-True ($ts[0].Error -like '*不一致*') 'mismatched segment'
    Assert-Equal 0 $ts[0].Docs.Count
    Assert-Equal 1 $ts[1].Docs.Count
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

It '独立セグメントは trace_id ごとに分離し、ID 不明分とも混ぜない' {
    $j = '[{"trace_id":"1-a","id":"a","start_time":10,"end_time":11},{"trace_id":"1-b","id":"b","start_time":100,"end_time":101},{"trace_id":"1-a","id":"a2","start_time":10,"end_time":10.5},{"id":"unknown","start_time":1,"end_time":2}]'
    $t = Get-TraceObjects (ConvertFrom-JsonText $j)
    Assert-Equal 3 $t.Count
    Assert-Equal '1-a' $t[0].TraceId
    Assert-Equal 2 $t[0].Docs.Count
    Assert-Equal 1000.0 (New-XRayTraceModel $t[0]).TotalMs
    Assert-Equal '1-b' $t[1].TraceId
    Assert-Equal '' $t[2].TraceId
}
It '子セグメントの HTTP 503 と処理中のノードを OK としない' {
    $m = Get-Model (New-Doc @(
        @{ id = 'remote'; name = 'downstream'; start_time = 1000.1; end_time = 1000.2; http = @{ response = @{ status = 503 } } },
        @{ id = 'pending'; name = 'pending'; start_time = 1000.3; in_progress = $true }
    ))
    Assert-Equal 'Fault' (Get-Node $m 'remote').Status
    Assert-Equal 'Pending' (Get-Node $m 'pending').Status
    Assert-Equal 'Fault' (Get-OverallStatus $m.Nodes)
    Assert-Equal 0 @(Get-NodeErrorRows (Get-Node $m 'pending')).Count
}
It 'JSON の小数 (decimal) を最も近い double に変換する (Windows PowerShell 5.1 でも PowerShell 7 と同じ値)' {
    # .NET Framework の decimal → double 変換はエポック秒の約 4% で 1 ulp ずれる。期待値は正しく丸めた double のビット列
    $cases = @(
        @('1799059647.5900419', 4745332611069887295), @('1756914450.4423789', 4745155841300910064),
        @('1831200597.6625827', 4745467419985340353), @('1789236944.3233815', 4745291411666285128),
        @('1765281035.3999999', 4745190933301664153), @('1765281035.24', 4745190933300993065)
    )
    foreach ($c in $cases) {
        $v = ConvertTo-Double ([decimal]::Parse($c[0], [Globalization.CultureInfo]::InvariantCulture))
        Assert-Equal ([long]$c[1]) ([BitConverter]::DoubleToInt64Bits($v)) $c[0]
    }
    Assert-Equal 1765281035.0 (ConvertTo-Double ([decimal]1765281035)) 'integral decimal'
    Assert-Equal -1.5 (ConvertTo-Double ([decimal]-1.5)) 'negative'
    Assert-Equal 1e20 (ConvertTo-Double ([decimal]::Parse('100000000000000000000.5', [Globalization.CultureInfo]::InvariantCulture))) 'beyond 2^53'
    # サンプルの Initialization (0.24 → 0.3999999) の所要はエディションによらず同じ double
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    $expected = ([BitConverter]::Int64BitsToDouble(4745190933301664153) - [BitConverter]::Int64BitsToDouble(4745190933300993065)) * 1000.0
    Assert-Equal ([BitConverter]::DoubleToInt64Bits($expected)) ([BitConverter]::DoubleToInt64Bits((Get-Node $m 'b000000000000011').DurationMs)) 'Initialization duration bits'
}
It '逆転した時刻と非有限値を時間集計に含めない' {
    $m = Get-Model '{"id":"a","start_time":10,"end_time":11,"subsegments":[{"id":"bad","start_time":999,"end_time":9}]}'
    Assert-Equal 1000.0 $m.TotalMs
    Assert-Equal $null (Get-Node $m 'bad').DurationMs
    Assert-Equal $null (ConvertTo-Double 'NaN')
    Assert-Equal $null (ConvertTo-Double 'Infinity')
}
It 'parent_id が循環参照していてもクラッシュせず全ノードを出力する' {
    $j = '{"Segments":[{"Document":{"id":"a","parent_id":"b","name":"svc-a","start_time":10,"end_time":11}},{"Document":{"id":"b","parent_id":"a","name":"svc-b","start_time":10.1,"end_time":10.9}}]}'
    $m = Get-Model $j
    Assert-Equal 2 $m.Nodes.Count 'cyclic nodes'
    Assert-Equal 1 $m.Roots.Count 'broken cycle root'
}

It '復元した階層と表示上の親IDが一致し、孤立・循環を注記する' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"r","subsegments":[{"id":"embedded","parent_id":"wrong"}]}},{"Document":{"id":"orphan","parent_id":"missing"}},{"Document":{"id":"cycle","parent_id":"cycle"}}]}'
    Assert-Equal 'r' (Get-Node $m 'embedded').ParentId
    Assert-True ((Get-Node $m 'embedded').Note -like '*不一致*') 'mismatch'
    Assert-True ((Get-Node $m 'orphan').Note -like '*存在しない*') 'orphan'
    Assert-True ((Get-Node $m 'cycle').Note -like '*循環*') 'cycle'
}
It '独立ドキュメントの長い親子関係は途中の埋め込みノードを含めて循環を切る' {
    $docs = foreach ($i in 0..799) {
        $parent = if ($i -eq 0) { 'n799' } elseif ($i -eq 1) { 'embedded' } else { 'n' + ($i - 1) }
        @{ id = "n$i"; parent_id = $parent }
    }
    $docs[0].subsegments = @(@{ id = 'embedded' })
    $m = New-XRayTraceModel ([pscustomobject]@{ Docs = $docs; TraceId = 'chain' })
    Assert-Equal 801 $m.Nodes.Count
    Assert-Equal 1 $m.Roots.Count
    Assert-Equal 'n799' $m.Roots[0].Id 'same edge is cut as in input order'
    Assert-True ($m.Roots[0].HierarchyNote -like '*循環*') 'cycle'
    Assert-Equal 800 $m.Nodes[800].Depth
    Assert-Equal 'n798' $m.Nodes[800].Id
}
It '未完了の子が重なる場合は親の自己時間を欠測にする' {
    $m = Get-Model '{"id":"a","start_time":1000,"end_time":1001,"subsegments":[{"id":"pending","start_time":1000.2,"in_progress":true},{"id":"measured","start_time":1000.5,"end_time":1000.7}]}'
    Assert-Equal 1000.0 (Get-Node $m 'a').DurationMs
    Assert-True ($null -eq (Get-Node $m 'a').SelfMs) 'parent self unknown'
    Assert-Equal 200.0 (Get-Node $m 'measured').SelfMs
    Assert-Equal 2 $m.Analysis.SelfMissing
    Assert-True ((Get-Node $m 'a').Note -like '*自己時間は未集計*') 'visible note'
    $other = Get-Model '{"id":"a","start_time":1,"end_time":2,"subsegments":[{"id":"pending","start_time":3,"in_progress":true}]}'
    Assert-Equal 1000.0 (Get-Node $other 'a').SelfMs
}
It 'タイムラインのバーは表示用の丸めに引きずられない' {
    $m = Get-Model '{"id":"a","start_time":1,"end_time":1.000002,"subsegments":[{"id":"later","start_time":1.0000014,"end_time":1.0000016}]}'
    $n = Get-Node $m 'later'
    $r = Get-XRayTimelineRow $n $m 10
    $bars = @($r[8..17])
    Assert-True ($null -ne $bars[7]) 'bucket at true start'
    Assert-True ($null -eq $bars[5]) 'not at rounded start'
    Assert-Equal 0.001 $r[5] 'display rounded as before'
}

It '重複 ID と異なる trace_id を含むトレースを拒否する' {
    foreach ($json in @(
        '{"Segments":[{"Document":{"id":"a","start_time":1,"end_time":2}},{"Document":{"id":"a","start_time":1,"end_time":2}}]}',
        '{"Segments":[{"Document":{"id":"a","trace_id":"first"}},{"Document":{"id":"b","trace_id":"second"}}]}',
        '{"Id":"outer","Segments":[{"Document":{"id":"a","subsegments":[{"id":"b","trace_id":"other"}]}}]}',
        '{"Id":"trace-a","Segments":[{"Document":{"id":"a","trace_id":"trace-b","start_time":1,"end_time":2}}]}'
    )) {
        $threw = $false
        try { [void](Get-Model $json) } catch { $threw = $true }
        Assert-True $threw 'ambiguous model rejected'
    }
}
It '混在 JSON の不正要素および未取得トレースを黙って捨てない' {
    $t = Get-TraceObjects (ConvertFrom-JsonText '[{"trace_id":"a","id":"a","start_time":1,"end_time":2},42,{"Traces":[],"UnprocessedTraceIds":["b"]}]')
    Assert-Equal 3 $t.Count
    Assert-Equal 2 @($t | Where-Object { $_.Error }).Count
}
It 'Segments の無いトレースは「セグメントなし」として扱い、不正な Segment と報告しない' {
    $t = Get-TraceObjects (ConvertFrom-JsonText '{"Traces":[{"Id":"1-a"},{"Id":"1-b","Segments":null}]}')
    Assert-Equal 2 $t.Count
    foreach ($x in $t) {
        Assert-True ($null -eq $x.Error) ('no parse error: ' + $x.Error)
        Assert-Equal 0 $x.Docs.Count 'no documents'
    }
}
It '多数のノード (4,000) でも構築と解析の時間がノード数の 2 乗で増えない' {
    # [pscustomobject] はハッシュ値がすべて同じため、ノードをハッシュテーブルのキーにすると検索が線形になる
    # (Windows PowerShell 5.1 では 4,000 ノードの解析に 40 秒以上かかっていた)
    $subs = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt 1333; $i++) {
        $s = 1000.0 + $i * 0.0005
        $subs.Add(@{ id = "b$i"; name = 'HikariDataSource.getConnection'; start_time = $s; end_time = $s + 0.0004; subsegments = @(
            @{ id = "c$i"; name = 'Driver.connect'; start_time = $s + 0.0001; end_time = $s + 0.0002 },
            @{ id = "q$i"; name = 'db'; namespace = 'remote'; start_time = $s + 0.0002; end_time = $s + 0.0003; sql = @{ sanitized_query = 'SELECT 1' } }) })
    }
    $traces = Get-TraceObjects (ConvertFrom-JsonText (New-Doc $subs 1.0))
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $m = New-XRayTraceModel -TraceInfo $traces[0] -SourceName 'big'
    [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs 50)
    $sec = $sw.Elapsed.TotalSeconds
    Write-Host ("         モデル作成と解析 {0:0.0} 秒 ({1} ノード)" -f $sec, $m.Nodes.Count)
    Assert-Equal 4000 $m.Nodes.Count 'nodes'
    Assert-Equal 1333 $m.Analysis.Stats.DbBorrow.Events 'borrows'
    Assert-Equal 1333 $m.Analysis.Stats.DbConnect.Events 'connects'
    Assert-Equal 1333 $m.Analysis.Stats.DbQuery.Events 'queries'
    Assert-Equal 'b0' $m.Nodes[1].Id 'children in start order'
    Assert-Equal 'c0' $m.Nodes[2].Id 'pre-order (child before next sibling)'
    Assert-True ((Get-Node $m 'b700').Note -like '*借り受け中に初期接続*') 'connect below borrow'
    Assert-True ($sec -lt 30) ("model + analysis took {0:0.0} s" -f $sec)
}
It 'namespace=aws でも sql / db.* / JDBC の借り受けは DB に分類し、DynamoDB クライアント名と S3 は分けて扱う' {
    $m = Get-Model (New-Doc @(
            @{ id = 'q'; name = 'RDS'; namespace = 'aws'; start_time = 1000.1; end_time = 1000.2; sql = @{ sanitized_query = 'SELECT 1' } },
            @{ id = 'd'; name = 'ExecuteStatement'; namespace = 'aws'; start_time = 1000.3; end_time = 1000.4; metadata = @{ default = @{ 'db.statement' = 'SELECT 1'; 'db.system' = 'postgresql' } } },
            @{ id = 'b'; name = 'HikariDataSource.getConnection'; namespace = 'aws'; start_time = 1000.5; end_time = 1000.55; metadata = @{ default = @{ 'db.system' = 'postgresql' } } },
            @{ id = 'dyn'; name = 'AmazonDynamoDBv2'; namespace = 'aws'; start_time = 1000.6; end_time = 1000.7 },
            @{ id = 's3'; name = 'S3'; namespace = 'aws'; start_time = 1000.8; end_time = 1000.9; aws = @{ operation = 'GetObject' } }
        ))
    Assert-Equal 'DbQuery' (Get-Node $m 'q').Category 'aws sql'
    Assert-Equal 'DbQuery' (Get-Node $m 'd').Category 'aws db.statement'
    Assert-Equal 'DbBorrow' (Get-Node $m 'b').Category 'aws borrow with db.system'
    Assert-Equal 'DbQuery' (Get-Node $m 'dyn').Category 'dynamo client name'
    Assert-Equal 'Remote' (Get-Node $m 's3').Category 's3 stays remote'
}
It 'cause の作業ディレクトリと残りのスタックは詳細属性に残り、例外 ID の参照は解決する' {
    $frames = (1..34 | ForEach-Object { '{"label":"f' + $_ + '","path":"App.java","line":' + $_ + '}' }) -join ','
    $json = '{"id":"p","name":"parent","start_time":1,"end_time":2,"fault":true,"cause":"ex01","subsegments":[{"id":"c","name":"child","start_time":1.1,"end_time":1.2,"fault":true,"cause":{"working_directory":"/var/task","exceptions":[{"id":"ex01","type":"Ex","message":"boom\nline","remote":true,"stack":[' + $frames + ']}]}}]}'
    $m = Get-Model $json
    $idx = Get-XRayExceptionIndex $m.Nodes
    $parentRows = @(Get-NodeErrorRows (Get-Node $m 'p') $idx)
    Assert-Equal 1 $parentRows.Count 'resolved reference'
    Assert-Equal 'Ex' $parentRows[0].Type
    Assert-True ($parentRows[0].Message -like 'boom line*cause 参照: ex01*') $parentRows[0].Message
    Assert-True ($parentRows[0].Stack -like 'f1 (App.java:1)*f32 (App.java:32)*他 2 フレーム*') 'first 32 frames and remainder'
    $childRows = @(Get-NodeDetailRows (Get-Node $m 'c'))
    Assert-True (@($childRows | Where-Object { $_[0] -eq 'cause.working_directory' -and $_[1] -eq '/var/task' }).Count -eq 1) 'working_directory kept'
    Assert-True (@($childRows | Where-Object { $_[0] -eq 'cause.exceptions[0].stack[33].label' -and $_[1] -eq 'f34' }).Count -eq 1) 'frame 34 kept in details'
    Assert-Equal 'true' (@($childRows | Where-Object { $_[0] -eq 'cause.exceptions[0].remote' })[0][1]) 'remote flag kept'
    $fast = Get-XRayTraceIdFast -TraceInfo (Get-TraceObjects (ConvertFrom-JsonText '{"Id":"1-00000000-000000000000000000000000","Segments":[{"Document":{"id":"a","trace_id":"1-00000000-000000000000000000000000"}}]}'))[0]
    Assert-Equal '1-00000000-000000000000000000000000' $fast 'fast id'
    $dup = $false
    try { Get-XRayTraceIdFast -TraceInfo (Get-TraceObjects (ConvertFrom-JsonText '{"id":"a","start_time":1,"subsegments":[{"id":"a"}]}'))[0] | Out-Null } catch { $dup = $_.Exception.Message -like '*重複*' }
    Assert-True $dup 'fast path rejects duplicate ids'
}
It '詳細ブックのコンソールリンクは完全なトレース ID のときだけ付く' {
    $m = Get-Model '{"Id":"1-675714fb-3a1b2c3d4e5f60718293a4b5","Segments":[{"Document":{"id":"a","name":"svc","trace_id":"1-675714fb-3a1b2c3d4e5f60718293a4b5","start_time":1,"end_time":2}}]}'
    $models = New-Object System.Collections.Generic.List[object]
    $models.Add([pscustomobject]@{ SheetBase = 'svc'; Model = $m })
    $linkDir = Join-Path ([IO.Path]::GetTempPath()) ('xray_link_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $linkDir | Out-Null
    try {
        $linkPath = Join-Path $linkDir 'console-link.json'
        $xl = New-Object XRayMock.Application
        [void](Export-XRayTraceWorkbook -Excel $xl -Models $models -OutputPath $linkPath -Buckets 40 -Region 'ap-northeast-1')
        $detail = ([IO.File]::ReadAllText($linkPath) | ConvertFrom-Json).sheets[1]
        $console = @(Get-SheetLinks $detail | Where-Object { $_.text -eq 'コンソール' })
        Assert-Equal 1 $console.Count 'detail console link'
        Assert-Equal 'https://ap-northeast-1.console.aws.amazon.com/cloudwatch/home?region=ap-northeast-1#xray:traces/1-675714fb-3a1b2c3d4e5f60718293a4b5' $console[0].address 'console url'
        Assert-Equal $null (Get-XRayConsoleTraceUrl 'ap-northeast-1' '1-pending') 'invalid id has no url'
        Assert-Equal $null (Get-XRayConsoleTraceUrl 'bad/path' $m.TraceId) 'invalid region has no url'
    } finally { Remove-Item -LiteralPath $linkDir -Recurse -Force -ErrorAction SilentlyContinue }
}
It 'DB の子でも明示的 HTTP 呼び出しは Remote として扱う' {
    $m = Get-Model (New-Doc @(@{ id = 'db'; name = 'query'; sql = @{ sanitized_query = 'SELECT 1' }; start_time = 1000.1; end_time = 1000.3; subsegments = @(@{ id = 'http'; name = 'connect'; start_time = 1000.1; end_time = 1000.2; http = @{ request = @{ method = 'GET'; url = 'https://example.com' } } }) }))
    Assert-Equal 'Remote' (Get-Node $m 'http').Category
}
It '推論された DynamoDB セグメントを Java 時間や追加のクエリとして数えない' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"app","start_time":0,"end_time":1,"subsegments":[{"id":"call","name":"DynamoDB","namespace":"aws","start_time":0.1,"end_time":0.9}]}},{"Document":{"id":"inferred","parent_id":"call","inferred":true,"origin":"AWS::DynamoDB::Table","start_time":0.1,"end_time":0.9,"trace_id":"tx"}}]}'
    Assert-Equal 'tx' $m.TraceId
    Assert-Equal 'DbQuery' (Get-Node $m 'inferred').Category
    Assert-Equal 1 $m.Analysis.Stats.DbQuery.Events
    Assert-Equal 800.0 $m.Analysis.Stats.DbQuery.SelfMs
    Assert-Equal 200.0 $m.Analysis.Stats.App.SelfMs
}
It '入れ子でも SQL が異なる場合は別の操作として数える' {
    $m = Get-Model '{"id":"r","start_time":0,"end_time":1,"subsegments":[{"id":"outer","start_time":0.1,"end_time":0.9,"sql":{"sanitized_query":"SELECT 1"},"subsegments":[{"id":"same","start_time":0.2,"end_time":0.3,"sql":{"sanitized_query":"SELECT 1"}},{"id":"other","start_time":0.4,"end_time":0.5,"sql":{"sanitized_query":"UPDATE t SET v = 1"}}]}]}'
    Assert-Equal 2 $m.Analysis.Stats.DbQuery.Events
    Assert-Equal 900.0 $m.Analysis.Stats.DbQuery.DurationMs
    Assert-True ((Get-Node $m 'same').Note -like '*外側*') 'same SQL wrapper'
    Assert-True ((Get-Node $m 'other').Note -notlike '*外側*') 'different SQL not suppressed'
}
It '入れ子の内側にある呼び出し元の推論セグメントは、注記に一番外側のノードを示す' {
    # A (SELECT 1) > B (同じ SQL。A の内側) > C (B を呼び出し元とする推論セグメント)。C は B ではなく A の内側と書く
    $m = Get-Model '{"Segments":[{"Document":{"id":"app","start_time":0,"end_time":1,"subsegments":[{"id":"A","name":"db","namespace":"remote","start_time":0.1,"end_time":0.9,"sql":{"sanitized_query":"SELECT 1"},"subsegments":[{"id":"B","name":"db","namespace":"remote","start_time":0.2,"end_time":0.8,"sql":{"sanitized_query":"SELECT 1"}}]}]}},{"Document":{"id":"C","parent_id":"B","inferred":true,"name":"db","start_time":0.2,"end_time":0.8}}]}'
    Assert-Equal 1 $m.Analysis.Stats.DbQuery.Events 'one operation'
    $a = (Get-Node $m 'A').Row
    Assert-True ((Get-Node $m 'B').Note -like ('*(No.{0})*' -f $a)) ('nested note: ' + (Get-Node $m 'B').Note)
    Assert-True ((Get-Node $m 'C').Note -like ('*(No.{0})*' -f $a)) ('inferred note: ' + (Get-Node $m 'C').Note)
}
It 'Apache Commons DBCP の借り受けと Lambda サービスの初期化を識別する' {
    $m = Get-Model '{"id":"s","origin":"AWS::Lambda","start_time":1,"subsegments":[{"id":"init","name":"Initialization"},{"id":"pool","name":"org.apache.commons.dbcp2.BasicDataSource.getConnection"}]}'
    Assert-Equal 'Init' (Get-Node $m 'init').Category
    Assert-Equal 'DbBorrow' (Get-Node $m 'pool').Category
}
It 'Java の init / restore と ObjectPool・JCache を DB 借り受けや Lambda 初期化にしない' {
    $m = Get-Model (New-Doc @(
            @{ id = 'ji'; name = 'init'; start_time = 1000.1; end_time = 1000.2 },
            @{ id = 'jr'; name = 'restore'; start_time = 1000.21; end_time = 1000.3 },
            @{ id = 'lam'; name = 'Initialization'; start_time = 1000.31; end_time = 1000.4 },
            @{ id = 'p'; name = 'org.apache.commons.pool2.impl.GenericObjectPool.borrowObject'; start_time = 1000.41; end_time = 1000.5 },
            @{ id = 'j'; name = 'com.example.JCache.getConnection'; start_time = 1000.51; end_time = 1000.6 },
            @{ id = 'c'; name = 'com.example.ConnectionPool.getConnection'; start_time = 1000.61; end_time = 1000.7 },
            @{ id = 'o'; name = 'HikariDataSource.getConnection'; start_time = 1000.71; end_time = 1000.8; metadata = @{ default = @{ 'db.system' = 'postgresql'; 'db.operation' = 'getConnection' } } }
        ))
    Assert-Equal 'App' (Get-Node $m 'ji').Category 'java init'
    Assert-Equal 'App' (Get-Node $m 'jr').Category 'java restore'
    Assert-Equal 'Init' (Get-Node $m 'lam').Category 'lambda Initialization'
    Assert-Equal 'App' (Get-Node $m 'p').Category 'generic object pool'
    Assert-Equal 'App' (Get-Node $m 'j').Category 'jcache'
    Assert-Equal 'DbBorrow' (Get-Node $m 'c').Category 'connection pool'
    Assert-Equal 'DbBorrow' (Get-Node $m 'o').Category 'borrow with db.operation'
    Assert-Equal 2 $m.Analysis.Stats['DbBorrow'].Events 'only the two real borrows'
}
It '推論セグメントでも SQL が違う場合は別操作として数える' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"app","start_time":0,"end_time":1,"subsegments":[{"id":"call","name":"db","namespace":"remote","start_time":0.1,"end_time":0.4,"sql":{"sanitized_query":"SELECT 1"}}]}},{"Document":{"id":"inf","parent_id":"call","inferred":true,"name":"db","start_time":0.1,"end_time":0.4,"sql":{"sanitized_query":"UPDATE t SET a = 1"}}}]}'
    Assert-Equal 'DbQuery' (Get-Node $m 'inf').Category
    Assert-Equal 2 $m.Analysis.Stats.DbQuery.Events
    Assert-True ((Get-Node $m 'inf').Note -notlike '*外側*') 'different SQL is not nested'
}
It 'エポック秒で記録された借り受けをしきい値ちょうどと直前で区別する' {
    $m = Get-Model '{"id":"r","start_time":1765281100,"end_time":1765281101,"subsegments":[{"id":"at","name":"HikariDataSource.getConnection","start_time":1765281100,"end_time":1765281100.05},{"id":"before","name":"HikariDataSource.getConnection","start_time":1765281100,"end_time":1765281100.0499999}]}'
    Assert-True (Get-Node $m 'at').SlowBorrow '50ms'
    Assert-True (-not (Get-Node $m 'before').SlowBorrow) 'below 50ms'
    Assert-Equal 1 $m.Analysis.SlowBorrows
}
It '同一モデルを再解析した際に SlowBorrow が残らない' {
    $m = Get-Model (New-Doc @(@{ id = 'borrow'; name = 'HikariDataSource.getConnection'; start_time = 1000.1; end_time = 1000.2 }))
    Assert-True (Get-Node $m 'borrow').SlowBorrow 'initial slow'
    [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs 1000)
    Assert-Equal 0 $m.Analysis.SlowBorrows
}
It '別サービスで観測された初期接続を呼び出し元の借り受け理由にしない' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"a","subsegments":[{"id":"pool","name":"DataSource.getConnection","start_time":1,"end_time":2}]}},{"Document":{"id":"b","parent_id":"pool","subsegments":[{"id":"c","name":"Driver.connect","start_time":1.2,"end_time":1.5}]}}]}'
    Assert-True (Get-Node $m 'pool').SlowBorrow 'upstream borrow cause unknown'
    Assert-Equal 1 $m.Analysis.Stats.DbConnect.Events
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
    Assert-Equal 1 $syn.Analysis.Stats['DbConnect'].Events 'connect count'
    Assert-Equal 1 $syn.Analysis.SlowBorrows 'slow borrows'
    Assert-Equal 4 $syn.Analysis.DbEvents.Count 'events'
}
It '入れ子の getConnection / connect (ラッパー DataSource → Hikari、createPoolEntry → Driver.connect) は 1 回と数える' {
    $m = Get-Model (New-Doc @(
        @{ id = 'w'; name = 'LazyConnectionDataSourceProxy.getConnection'; start_time = 1000.1; end_time = 1000.3; subsegments = @(
            @{ id = 'h'; name = 'HikariDataSource.getConnection'; start_time = 1000.11; end_time = 1000.29; subsegments = @(
                @{ id = 'pe'; name = 'HikariPool.createPoolEntry'; start_time = 1000.12; end_time = 1000.28; subsegments = @(
                    @{ id = 'dc'; name = 'PgDriver.connect'; start_time = 1000.13; end_time = 1000.27 }) }) }) },
        @{ id = 'q'; name = 'db@host'; namespace = 'remote'; start_time = 1000.4; end_time = 1000.5; sql = @{ sanitized_query = 'SELECT 1' }; subsegments = @(
            @{ id = 'ql'; name = 'ResultSet.next'; start_time = 1000.41; end_time = 1000.49 }) }
    ))
    Assert-Equal 'DbBorrow' (Get-Node $m 'h').Category 'inner borrow category'
    Assert-Equal 'DbConnect' (Get-Node $m 'dc').Category 'inner connect category'
    $st = $m.Analysis.Stats
    Assert-Equal 1 $st['DbBorrow'].Events 'borrow events'
    Assert-Equal 2 $st['DbBorrow'].Count 'borrow nodes'
    Assert-Equal 200.0 ([math]::Round($st['DbBorrow'].DurationMs, 3)) 'borrow total = outer only'
    Assert-Equal 1 $st['DbConnect'].Events 'connect events'
    Assert-Equal 160.0 ([math]::Round($st['DbConnect'].DurationMs, 3)) 'connect total = outer only'
    Assert-Equal 1 $st['DbQuery'].Events 'query events'
    Assert-Equal 100.0 ([math]::Round($st['DbQuery'].DurationMs, 3)) 'query total'
    Assert-Equal 0 $m.Analysis.SlowBorrows 'connect recorded -> not a slow-borrow estimate'
    $m2 = Get-Model (New-Doc @(
        @{ id = 'w'; name = 'LazyConnectionDataSourceProxy.getConnection'; start_time = 1000.1; end_time = 1000.3; subsegments = @(
            @{ id = 'h'; name = 'HikariDataSource.getConnection'; start_time = 1000.11; end_time = 1000.29 }) }))
    Assert-Equal 1 $m2.Analysis.SlowBorrows 'nested slow borrow counted once'
    Assert-Equal 1 $m2.Analysis.Stats['DbBorrow'].Events 'nested borrow events'
    Assert-True ((Get-Node $m 'h').Note -like '*No.2*') ("inner note: " + (Get-Node $m 'h').Note)
    Assert-True (-not ((Get-Node $m 'w').Note -like '*内側*')) 'outer has no nested note'
}
It 'HTTP 呼び出し内の connect は DB初期接続にしない' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    Assert-Equal 'Remote' (Get-Node $m 'b000000000000014').Category 'http connect'
    Assert-Equal 0 $m.Analysis.Stats['DbConnect'].Events 'connect count'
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

It 'HTTP クライアントや HTTP コネクションプールの getConnection を DB 借り受けと誤認しない' {
    $m = Get-Model (New-Doc @(
            @{ id = 's1'; name = 'ApacheHttpClient.getConnection'; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2 },
            @{ id = 's2'; name = 'HttpConnectionPool.getConnection'; start_time = 1000.2; end_time = 1000.3 },
            @{ id = 's3'; name = 'PoolingHttpClientConnectionManager.getConnection'; namespace = 'remote'; start_time = 1000.3; end_time = 1000.4 }
        ))
    Assert-Equal 'Remote' (Get-Node $m 's1').Category
    Assert-Equal 'App' (Get-Node $m 's2').Category
    Assert-Equal 'Remote' (Get-Node $m 's3').Category
    Assert-Equal 0 $m.Analysis.DbEvents.Count
}
It 'DB借り受けの孫ノードに初期接続がある場合も「借り受け中に初期接続が発生」と判定する' {
    $m = Get-Model (New-Doc @(
            @{
                id = 'b1'; name = 'HikariDataSource.getConnection'; start_time = 1000.1; end_time = 1000.2
                subsegments = @(
                    @{
                        id = 'mid'; name = 'PoolHelper.prepare'; start_time = 1000.11; end_time = 1000.19
                        subsegments = @(
                            @{ id = 'c1'; name = 'Driver.connect'; start_time = 1000.12; end_time = 1000.18 }
                        )
                    }
                )
            }
        ))
    Assert-Equal 'DbBorrow' (Get-Node $m 'b1').Category 'borrow'
    Assert-Equal 'DbConnect' (Get-Node $m 'c1').Category 'grandchild connect'
    Assert-True ((Get-Node $m 'b1').Note -like '*初期接続*') 'grandchild connect note'
    Assert-Equal $false (Get-Node $m 'b1').SlowBorrow 'not slow borrow estimate'
}
It 'JBoss IronJacamar の各クラス名や引数付きメソッド名でも DB借り受け・初期接続を分類できる' {
    $m = Get-Model (New-Doc @(
            @{
                id = 'jb1'; name = 'WrapperDataSource.getConnection(String, String)'; start_time = 1000.1; end_time = 1000.2
                subsegments = @(
                    @{ id = 'jb2'; name = 'TxConnectionManager.getManagedConnection'; start_time = 1000.11; end_time = 1000.19
                       subsegments = @(
                           @{ id = 'jb3'; name = 'LocalManagedConnectionFactory.createManagedConnection'; start_time = 1000.12; end_time = 1000.18 }
                       )
                    }
                )
            }
        ))
    Assert-Equal 'DbBorrow' (Get-Node $m 'jb1').Category 'WrapperDataSource.getConnection(String, String)'
    Assert-Equal 'DbBorrow' (Get-Node $m 'jb2').Category 'TxConnectionManager.getManagedConnection'
    Assert-Equal 'DbConnect' (Get-Node $m 'jb3').Category 'LocalManagedConnectionFactory.createManagedConnection'
    Assert-Equal 1 $m.Analysis.Stats['DbBorrow'].Events 'nested DbBorrow counted once'
    Assert-Equal 1 $m.Analysis.Stats['DbConnect'].Events 'DbConnect counted once'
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
It 'シート名: 予約名 History と 31 文字超と制御文字を回避' {
    $used = New-Object 'System.Collections.Generic.HashSet[string]'
    Assert-Equal 'History_' (ConvertTo-SafeSheetName -Name 'history' -Used $used) 'history'
    Assert-Equal 31 (ConvertTo-SafeSheetName -Name ('x' * 40) -Used $used).Length 'len'
    Assert-Equal 'a_b' (ConvertTo-SafeSheetName -Name ("a`nb") -Used $used) 'ctrl char'
}
It 'セルと重複したシート名を短縮してもサロゲートペアを分断しない' {
    $emoji = [char]::ConvertFromUtf32(0x1f600)
    $used = [System.Collections.Generic.HashSet[string]]::new()
    $base = 'a' * 30
    Assert-Equal $base (ConvertTo-SafeSheetName ($base + $emoji) $used)
    $short = 'b' * 28
    [void](ConvertTo-SafeSheetName ($short + $emoji) $used)
    Assert-Equal ($short + '_2') (ConvertTo-SafeSheetName ($short + $emoji) $used)
    $text = 'x' * 31999
    Assert-True ((ConvertTo-CellText ($text + $emoji)) -ceq ($text + '...(truncated)')) 'valid text'
}
It '詳細属性はキー昇順に展開され、SingleLine 指定で改行がスペースになる' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = "q`n1"; start_time = 1000.1; end_time = 1000.2; annotations = @{ z = 1; a = 2 } }))
    $rows = @(Get-NodeDetailRows (Get-Node $m 's1'))
    Assert-Equal 'annotations.a' $rows[0][0] 'sorted first key'
    Assert-Equal 'annotations.z' $rows[1][0] 'sorted second key'
    Assert-Equal 'SELECT 1 FROM t' (ConvertTo-CellText "SELECT 1`r`nFROM`tt" -SingleLine) 'single line'
}
It 'ミリ秒表記はロケールに依存しない' {
    $old = [Threading.Thread]::CurrentThread.CurrentCulture
    try {
        [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]'de-DE'
        Assert-Equal '1.25s' (Format-XRayMs 1250) 'sec'
        Assert-Equal '12.5ms' (Format-XRayMs 12.5) 'ms'
        # '0.#' の丸めで 1000 になる値は "1000ms" ではなく秒で書く
        Assert-Equal '999.9ms' (Format-XRayMs 999.94) 'just below 1 s'
        Assert-Equal '1s' (Format-XRayMs 999.96) 'rounds up to 1 s'
    } finally { [Threading.Thread]::CurrentThread.CurrentCulture = $old }
}
It 'テキスト読み込み: UTF-8 (BOM 有無)・UTF-16 はそのまま、Shift_JIS は文字化けさせずに読む' {
    $dir = Join-Path ([IO.Path]::GetTempPath()) ('xray_enc_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $dir | Out-Null
    try {
        $text = "トレース ID`t状態`r`n1-00000000-000000000000000000000000`t障害"
        $sjis = [Text.Encoding]::GetEncoding(932)
        $cases = @(
            @{ Name = 'utf8.txt'; Bytes = (New-Object Text.UTF8Encoding($false)).GetBytes($text) },
            @{ Name = 'utf8bom.txt'; Bytes = ([byte[]](0xEF, 0xBB, 0xBF) + (New-Object Text.UTF8Encoding($false)).GetBytes($text)) },
            @{ Name = 'utf16.txt'; Bytes = ([byte[]](0xFF, 0xFE) + [Text.Encoding]::Unicode.GetBytes($text)) },
            @{ Name = 'sjis.txt'; Bytes = $sjis.GetBytes($text) }
        )
        foreach ($c in $cases) {
            $p = Join-Path $dir $c.Name
            [IO.File]::WriteAllBytes($p, [byte[]]$c.Bytes)
            $read = Read-ToolTextFile -Path $p -Fallback $sjis -WarningAction SilentlyContinue
            Assert-Equal $text $read $c.Name
        }
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
}
It '相対パスを絶対パスにする (Excel の SaveAs 用)' {
    Assert-True ([IO.Path]::IsPathRooted((Resolve-ToolPath 'out.xlsx'))) 'rooted'
}

It '辞書の存在しないキーは $null (直接参照の前提: Dictionary / Hashtable / JSON パーサーの戻り値)' {
    $d = [System.Collections.Generic.Dictionary[string, object]]::new()
    $d['a'] = 1
    Assert-True ($null -eq $d['missing']) 'generic dictionary'
    Assert-True ($null -eq @{}['missing']) 'hashtable'
    $o = ConvertFrom-JsonText '{"a":{"b":1}}'
    Assert-True ($null -eq $o['x']) 'parser root'
    Assert-True ($null -eq $o['a']['y']) 'parser nested'
}
It '詳細属性のキー順は Sort-Object と同じ (カルチャ依存・大文字小文字を区別しない)' {
    $d = @{}
    foreach ($k in @('b', 'A', 'a_b', 'aB', 'Zeta', '_x', 'http', 'HTTP2', '10', '9', 'é', 'e')) { $d[$k] = 1 }
    $expected = @($d.Keys | Sort-Object { [string]$_ }) -join '|'
    Assert-Equal $expected ((Get-XRaySortedKeys $d) -join '|')
}
It 'メタデータの Keys / Count 属性で分類や詳細属性の展開が壊れない' {
    $m = Get-Model '{"id":"root","start_time":1000,"end_time":1001,"subsegments":[{"id":"child","start_time":1000,"end_time":1001,"metadata":{"Keys":"namespace","default":{"Keys":"value","Count":0,"db_system":"postgresql"}}}]}'
    $node = Get-Node $m 'child'
    Assert-Equal 'DbQuery' $node.Category
    $details = @{}
    foreach ($row in (Get-NodeDetailRows $node)) { $details[$row[0]] = $row[1] }
    Assert-Equal 'value' $details['metadata.default.Keys']
    Assert-Equal '0' $details['metadata.default.Count']
    Assert-Equal 'postgresql' $details['metadata.default.db_system']
    Assert-Equal 'namespace' $details['metadata.Keys']
}
It '設定ファイルを Import-PowerShellDataFile に頼らずに読み、BOM なし UTF-8 の日本語コメントでも崩れない・式は実行しない' {
    $dir = Join-Path ([IO.Path]::GetTempPath()) ('xray_cfg_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $dir | Out-Null
    try {
        $cfg = Read-ToolDataFile -Path (Join-Root 'config.psd1')
        Assert-Equal 'ap-northeast-1' $cfg['Region'] 'shipped config'
        Assert-Equal $true $cfg['ClipboardSound'] 'shipped sound setting'
        # Windows PowerShell 5.1 は BOM なしのスクリプトを ANSI で読むため、UTF-8 の日本語コメントが次の行を巻き込んで設定が消えることがある
        $p = Join-Path $dir 'utf8.psd1'
        [IO.File]::WriteAllText($p, "@{`r`n    # リージョンを東京にする`r`n    Region = 'us-west-2'`r`n    # 一覧の並び順`r`n    TraceListSortBy = 'ResponseTime'`r`n}`r`n", (New-Object Text.UTF8Encoding($false)))
        $u = Read-ToolDataFile -Path $p
        Assert-Equal 'us-west-2' $u['Region'] 'value after a Japanese comment'
        Assert-Equal 'ResponseTime' $u['TraceListSortBy'] 'second value'
        $bad = Join-Path $dir 'expr.psd1'
        [IO.File]::WriteAllText($bad, "@{ Region = (Get-Date).ToString() }")
        $threw = $false
        try { [void](Read-ToolDataFile -Path $bad) } catch { $threw = $true }
        Assert-True $threw 'expressions are not evaluated'
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
}
It '設定の真偽値は文字列 (''false'' など) で書いても意図どおりに読む' {
    Assert-Equal $false (ConvertTo-ToolBool -Value 'false' -Name 'OpenOutput') "'false'"
    Assert-Equal $false (ConvertTo-ToolBool -Value '$false' -Name 'OpenOutput') "'`$false'"
    Assert-Equal $false (ConvertTo-ToolBool -Value 0 -Name 'OpenOutput') '0'
    Assert-Equal $true (ConvertTo-ToolBool -Value 'True' -Name 'OpenOutput') "'True'"
    Assert-Equal $true (ConvertTo-ToolBool -Value $true -Name 'OpenOutput') '$true'
    $threw = $false
    try { [void](ConvertTo-ToolBool -Value 'maybe' -Name 'OpenOutput') } catch { $threw = $_.Exception.Message -like '*OpenOutput*' }
    Assert-True $threw 'invalid value rejected with the setting name'
}
It 'トレース ID 名のファイルはシート名を ID の末尾 24 桁にする (コンソールの省略表示と同じ末尾)' {
    Assert-Equal '3a1b2c3d4e5f60718293a4b5' (Get-XRaySheetBaseName '1-675714fb-3a1b2c3d4e5f60718293a4b5') 'saved by 1_'
    Assert-Equal '3a1b2c3d4e5f60718293a4b5' (Get-XRaySheetBaseName '1-675714fb-3a1b2c3d4e5f60718293a4b5_0a1b2c3d') 'second version of the same trace'
    Assert-Equal 'slow_case_A' (Get-XRaySheetBaseName 'slow_case_A') 'user file name kept'
    Assert-Equal 'traces_20261212_101010' (Get-XRaySheetBaseName 'traces_20261212_101010') 'multi-trace file name kept'
}
It 'クリップボード自動取り込み: 更新番号があれば同じ内容のコピーし直しも取り込み、直後の重複通知は無視する' {
    $t0 = [datetime]'2026-12-12T10:00:00'
    Assert-True (Test-XRayClipboardImport -Text 'a' -LastText $null -LastAt ([datetime]::MinValue) -Now $t0) 'first copy'
    Assert-True (Test-XRayClipboardImport -Text 'b' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(0.5)) 'changed content'
    Assert-True (-not (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(10))) 'same content without sequence numbers'
    Assert-True (-not (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(1) -UseSequence)) 'second update of one copy'
    Assert-True (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(3) -UseSequence) 'copied again'
    Assert-True (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0 -Force) 'Enter'
}
It 'クリップボード監視の Windows API (更新番号) を使える' {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) { return }
    Assert-True (Initialize-XRayClipboardWatch) 'C# helper compiled'
    Assert-True ([XRayTool.ClipboardWatch]::SequenceNumber() -is [uint32]) 'sequence number'
}
It 'クリップボードの内容を Raw data / トレース一覧 / その他 に判定する' {
    Assert-Equal 'json' (Get-ClipboardContentKind '  {"Id":"1-a","Segments":[]}')
    Assert-Equal 'json' (Get-ClipboardContentKind 'Raw data [JSON] [{"id":"a"}] Copied!')
    Assert-Equal 'tracelist' (Get-ClipboardContentKind ([IO.File]::ReadAllText((Join-Root 'samples\sample_tracelist_tab.txt'))))
    Assert-Equal 'tracelist' (Get-ClipboardContentKind ("ID`tStatus`n...cf1fcaa6065bc2f6c06c6684`tOK"))
    Assert-Equal 'tracelist' (Get-ClipboardContentKind ('"Trace ID","Status"' + "`n" + '"1-67571503-00112233445566778899aabe","OK"'))
    Assert-Equal $null (Get-ClipboardContentKind 'see https://example.com/1-67571503-00112233445566778899aabe for details')
    Assert-Equal $null (Get-ClipboardContentKind 'hello')
    Assert-Equal $null (Get-ClipboardContentKind '   ')
}
Write-Host 'Excel 出力 (模擬 Excel)'
It 'ブックの作成後に Excel の既定のシート数を戻す' {
    $xl = New-Object XRayMock.Application
    $xl.SheetsInNewWorkbook = 3
    $wb = New-XRayWorkbook $xl 2
    Assert-Equal 2 $wb.Worksheets.Count
    Assert-Equal 3 $xl.SheetsInNewWorkbook
}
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
It 'Write-Rows: 先頭が '' の値を保ち、数式の列には数式と文字列を書き分ける' {
    # Excel は文字列の先頭の ' を「文字列の印」として取り除く (模擬 Excel も同じ動作)
    $xl = New-Object XRayMock.Application; $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add(@('値', 'リンク'))
    $rows.Add(@("'quoted", (New-XRayLinkFormula 'https://example.com/?q="a"' 'id "1"')))
    $rows.Add(@('=1+1', '2025-12-09'))
    $rows.Add(@("''two", "'apos"))
    [void](Write-Rows -Ws $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1 -FormulaColumns @(1))
    Assert-Equal "'quoted" $ws.Cells.Item(2, 1).Value2 'leading apostrophe kept'
    Assert-Equal '=1+1' $ws.Cells.Item(3, 1).Value2 'formula-like text stays text'
    Assert-Equal '@' $ws.Cells.Item(3, 1).NumberFormat 'text column'
    Assert-Equal "''two" $ws.Cells.Item(4, 1).Value2 'two apostrophes kept'
    Assert-Equal '=HYPERLINK("https://example.com/?q=""a""","id ""1""")' $ws.Cells.Item(2, 2).Value2 'link formula with escaped quotes'
    Assert-Equal 'General' $ws.Cells.Item(2, 2).NumberFormat 'formula column is General'
    Assert-Equal '2025-12-09' $ws.Cells.Item(3, 2).Value2 'plain text in a formula column is written as text (not a date)'
    Assert-Equal "'apos" $ws.Cells.Item(4, 2).Value2 'apostrophe kept in a formula column'
    Assert-Equal '@' $ws.Cells.Item(1, 2).NumberFormat 'header stays text'
    Assert-Equal $null (New-XRayLinkFormula ('https://example.com/' + ('x' * 300)) 'long') 'link longer than 255 characters'
}
It '離れた範囲を 255 文字以内の複数範囲の番地にまとめ、範囲ごとに書式を付ける' {
    $xl = New-Object XRayMock.Application; $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
    $areas = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt 60; $i++) { $areas.Add([int[]]@((100000 + $i * 2), 1, (100000 + $i * 2), 215)) }
    $ranges = Get-XRayAreaRanges $ws $areas
    Assert-True ($ranges.Count -ge 2) 'split to stay within the address length limit'
    $n = 0
    foreach ($r in $ranges) {
        if ($null -ne $r.Areas) { $n += $r.Areas.Count } else { $n++ }
        $b = $r.Borders.Item(8); $b.LineStyle = 1
    }
    Assert-Equal 60 $n 'all areas'
    Assert-True ($null -ne $ws.Cell(100000, 1).Sides[1]) 'first area'
    Assert-True ($null -ne $ws.Cell(100118, 215).Sides[1]) 'last area'
    Assert-True ($null -eq $ws.Cell(100001, 1).Sides[1]) 'rows between areas untouched'
    Assert-Equal 'HG100000' (Get-XRayAddress 100000 215) 'A1 address'
    Assert-Equal 'XFD1048576' (Get-XRayAddress 1048576 16384) 'last cell'
}
$outDir = Join-Path ([IO.Path]::GetTempPath()) ('xray_test_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $outDir | Out-Null
try {
    It 'Index の外部入力は = や HYPERLINK で始まっても文字列として書く' {
        $models = New-Object System.Collections.Generic.List[object]
        foreach ($id in @('=1+1', '=HYPERLINK("https://example.com","text")')) {
            $m = Get-Model '{"id":"root","start_time":1,"end_time":1}'
            $m.TraceId = $id
            $models.Add([pscustomobject]@{ SheetBase = 'literal'; Model = $m })
        }
        $path = Join-Path $outDir 'literal.json'
        [void](Export-XRayTraceWorkbook -Excel (New-Object XRayMock.Application) -Models $models -OutputPath $path -Region 'ap-northeast-1' -Buckets 10 *>&1)
        $idx = ([IO.File]::ReadAllText($path) | ConvertFrom-Json).sheets[0]
        foreach ($row in 6, 7) {
            $idCell = $idx.cells | Where-Object { $_.r -eq $row -and $_.c -eq 3 }
            Assert-Equal $models[$row-6].Model.TraceId $idCell.v 'literal preserved'
            Assert-True (-not $idCell.isFormula) 'untrusted input'
            Assert-True ($idx.cells | Where-Object { $_.r -eq $row -and $_.c -eq 2 }).isFormula 'generated sheet link'
            Assert-Equal 0 ($idx.cells | Where-Object { $_.r -eq $row -and $_.c -eq 5 }).v 'measured zero'
        }
    }
    It 'Pending のみのトレースをエラーなく出力でき、ステータス色が正しく設定される' {
        $m = Get-Model '{"Id":"1-pending","Segments":[{"Document":{"id":"p1","name":"pending-svc","start_time":1000.0,"in_progress":true}}]}'
        $models = New-Object System.Collections.Generic.List[object]
        $models.Add([pscustomobject]@{ SheetBase = 'pending'; Model = $m })
        $xl = New-Object XRayMock.Application
        $wb = Export-XRayTraceWorkbook -Excel $xl -Models $models -OutputPath (Join-Path $outDir 'pending.json') -Buckets 40 *>&1 | Where-Object { $_ -is [XRayMock.Workbook] } | Select-Object -First 1
        $ws = $wb.Worksheets.Item('pending')
        $theme = Get-XRayTheme
        Assert-Equal $theme.StatusFill['Pending'] $ws.Tab.ColorValue 'pending tab color'
        Assert-Equal $null $wb.Worksheets.Item('Index').Cells.Item(6, 5).Value2 'unknown total'
        Assert-Equal '算出不可' $ws.Cells.Item(9, 3).Value2 'duration not zero'
        Assert-Equal 0 @($ws.Data.Values | Where-Object { $_.Value -eq '入口セグメントのステータス' }).Count 'same status is not repeated'
        Assert-True ($null -eq $wb.Worksheets.Item('Index').Cells.Item(6, 7).Value2) 'missing App self time in Index'
        $data = [IO.File]::ReadAllText((Join-Path $outDir 'pending.json')) | ConvertFrom-Json
        $detail = $data.sheets[1]
        $timeline = $detail.cells | Where-Object { $_.v -eq 'セグメント タイムライン' }
        $links = @(Get-SheetLinks $detail)
        $link = $links | Where-Object { $_.sub -eq ("'pending'!A{0}" -f $timeline.r) }
        Assert-Equal 4 $link.r 'timeline navigation at the top'
        Assert-Equal 'タイムライン' $link.text 'link label'
        Assert-Equal 4 $detail.splitRow 'navigation stays visible'
        Assert-Equal 2 $detail.splitCol 'name and number stay visible'
        Assert-Equal 1 @($links | Where-Object { $_.sub -eq "'Index'!A1" }).Count 'back to Index'
        Assert-Equal 0 @($detail.links).Count 'no per-cell Hyperlinks.Add (COM calls)'
        $indexLinks = @(Get-SheetLinks $data.sheets[0])
        Assert-Equal 1 $indexLinks.Count 'index link to the trace sheet'
        Assert-Equal "'pending'!A1" $indexLinks[0].sub 'index link target'
        Assert-Equal 'pending' $indexLinks[0].text 'index link label'
    }
    It '配下だけが Fault のとき、入口セグメントのステータスを別に示す' {
        $m = Get-Model (New-Doc @(@{ id = 'down'; name = 'pay'; namespace = 'remote'; start_time = 1000.2; end_time = 1000.4; fault = $true; http = @{ response = @{ status = 500 } } }))
        Assert-Equal 'OK' (Get-Node $m 'seg0').Status 'root stays OK'
        Assert-Equal 'Fault' (Get-OverallStatus $m.Nodes) 'worst node'
        $xl = New-Object XRayMock.Application
        $wb = $xl.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $label = @($ws.Data.GetEnumerator() | Where-Object { $_.Value.Value -eq '入口セグメントのステータス' })
        Assert-Equal 1 $label.Count 'root status row'
        Assert-Equal 'OK' $ws.Cell(([long]$label[0].Key -shr 20), 3).Value 'root value'
        Assert-Equal (Get-XRayTheme).Faint $ws.Cell(([long]$label[0].Key -shr 20), 3).FontColor 'OK is not painted as a fault'
    }
    It '長い詳細属性キーがあっても自己[ms]列(H列)が極端に広がらない' {
        $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'svc'; start_time = 1000.1; end_time = 1000.2; metadata = @{ default = @{ ('very_long_metadata_key_' + ('x' * 60)) = 'val' } } }))
        $models = New-Object System.Collections.Generic.List[object]
        $models.Add([pscustomobject]@{ SheetBase = 'longkey'; Model = $m })
        $xl = New-Object XRayMock.Application
        $wb = Export-XRayTraceWorkbook -Excel $xl -Models $models -OutputPath (Join-Path $outDir 'longkey.json') -Buckets 40 *>&1 | Where-Object { $_ -is [XRayMock.Workbook] } | Select-Object -First 1
        $ws = $wb.Worksheets.Item('longkey')
        Assert-True ($ws.ColWidths[8] -le 18.0) ("H col width {0} > 18" -f $ws.ColWidths[8])
    }
    It '未完了の DB 接続の時間をゼロと表示せず、完了分の合計・最大を示す' {
        $m = Get-Model (New-Doc @(
            @{ id = 'p'; name = 'Driver.connect'; start_time = 1000.1; in_progress = $true },
            @{ id = 'b'; name = 'DataSource.getConnection'; start_time = 1000.4; in_progress = $true },
            @{ id = 'c'; name = 'Driver.connect'; start_time = 1000.2; end_time = 1000.3 }
        ))
        $xl = New-Object XRayMock.Application
        $wb = $xl.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $values = @($ws.Data.Values | ForEach-Object { $_.Value })
        Assert-True ($values -contains '1 件   所要時間の記録なし') 'missing borrow duration'
        Assert-True ($values -contains '2 件   合計 100.0 ms   最大 100.0 ms   (時間を集計できたのは 1 件)') 'partial connection durations'
    }
    It 'サマリの ms の文字列と内訳の最大は、タイムライン・Index のセル (3 桁に丸めた値) と同じ表示になる' {
        # エポック秒の差で 151.25 ms が 151.2498... になる。'{0:#,##0.0}' -f では 151.2 だが、セル (151.25) を Excel は 151.3 と表示する
        $m = Get-Model '{"Id":"1-00000000-000000000000000000000000","Duration":0.15125,"Segments":[{"Document":{"id":"a","name":"svc","start_time":1765281035.24,"end_time":1765281035.39125,"subsegments":[{"id":"b","name":"HikariDataSource.getConnection","start_time":1765281035.24,"end_time":1765281035.39125}]}}]}'
        Assert-True ($m.TotalMs -lt 151.25) ('raw total carries epoch noise: {0:R}' -f $m.TotalMs)
        Assert-Equal '151.3' (Format-XRayMsText $m.TotalMs) 'text rounded like the cell'
        Assert-Equal '' (Format-XRayMsText $null) 'missing value'
        Assert-Equal 151.25 (Get-XRayTimelineRow (Get-Node $m 'b') $m 10)[6] 'timeline cell'
        $xl = New-Object XRayMock.Application
        $wb = $xl.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $values = @($ws.Data.Values | ForEach-Object { $_.Value })
        Assert-True ($values -contains '151.3 ms') 'summary total'
        Assert-Equal 0 @($values | Where-Object { $_ -is [string] -and $_ -like '*151.2 ms*' }).Count 'no text shown as 151.2'
        Assert-True ($values -contains '1 件   合計 151.3 ms   最大 151.3 ms   (うち 50ms 以上: 1 件)') 'borrow summary'
        # 内訳の「最大」もタイムラインの所要と同じ値 (丸め前の 151.2498... ではない)
        $borrowKey = @($ws.Data.GetEnumerator() | Where-Object { $_.Value.Value -eq (Get-XRayCategoryDef 'DbBorrow').Description })[0].Key
        Assert-Equal 151.25 $ws.Cell(([long]$borrowKey -shr 20), 8).Value 'breakdown max'
    }
    It '集計の平均応答は丸めずに書き込む (偶数丸めで 10.25 を 10.2 にしない・エディションで結果を変えない)' {
        $p = Join-Path $outDir 'avg-midpoint.csv'
        [IO.File]::WriteAllLines($p, @(
            'Trace ID,HTTP method,URL,Response time',
            '1-67571503-00112233445566778899aac1,GET,/avg,10 ms',
            '1-67571503-00112233445566778899aac2,GET,/avg,10.5 ms'
        ))
        $out = Join-Path $outDir 'avg-midpoint.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $p -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $avgCell = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[1].cells | Where-Object { $_.r -eq 2 -and $_.c -eq 6 }
        Assert-Equal 10.25 ([double]$avgCell.v) 'average kept (Excel shows 10.3, as AVERAGE of the list does)'
        Assert-Equal '#,##0.0_)' $avgCell.nf 'one decimal by the number format'
        # 平均は総和 / 件数 = Excel の AVERAGE (逐次平均では 10,6,34,8 が 14.499999999999998)。総和があふれる値でも平均を出し、キーは崩れない
        # (数値の列 Response time [ms] には上限が無いので、1e308 が 2 件で総和があふれる)
        $big = '1' + ('0' * 308)
        [IO.File]::WriteAllLines($p, @(
            'Trace ID,HTTP method,URL,Response time [ms]',
            '1-67571503-00112233445566778899aac1,GET,/exact,10', '1-67571503-00112233445566778899aac2,GET,/exact,6',
            '1-67571503-00112233445566778899aac3,GET,/exact,34', '1-67571503-00112233445566778899aac4,GET,/exact,8',
            "1-67571503-00112233445566778899aac7,GET,/huge,$big", "1-67571503-00112233445566778899aac8,GET,/huge,$big"
        ))
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $p -OutputPath $out -Force -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $rows = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[1].cells
        $exact = $rows | Where-Object { $_.r -eq 2 -and $_.c -eq 6 }
        Assert-Equal 'GET /exact' ($rows | Where-Object { $_.r -eq 2 -and $_.c -eq 1 }).v 'first key'
        Assert-Equal '14.5' ([string]$exact.v) 'exact average'
        Assert-Equal 'GET /huge' ($rows | Where-Object { $_.r -eq 3 -and $_.c -eq 1 }).v 'key of the overflow fallback row'
        $huge = [double]($rows | Where-Object { $_.r -eq 3 -and $_.c -eq 6 }).v
        Assert-True ($huge -gt 9.9e307 -and $huge -lt 1.1e308) ('overflow fallback average: {0}' -f $huge)
    }
    It 'ConvertTo-XRayExcel.ps1 をサンプルで最後まで実行できる' {
        $inDir = Join-Root 'samples'
        $out = Join-Path $outDir 'trace.json'
        & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') -InputDir $inDir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $j = [IO.File]::ReadAllText($out)
        Assert-True ($j.Contains('"name":"Index"')) 'index sheet'
        Assert-True ($j.Contains('DB初期接続')) 'connect label'
        Assert-True ($j.Contains('借り受け中に初期接続が発生')) 'borrow note'
        # タイムライン表の「名前」見出しが空にならない (NameTitle 未指定で空文字が渡る不具合の回帰)
        $jo = $j | ConvertFrom-Json
        $titleCells = @($jo.sheets[1].cells | Where-Object { $_.c -eq 2 -and $_.v -like '名前 (親子関係を*' })
        Assert-True ($titleCells.Count -ge 1) 'timeline name header'
    }
    It '.bat は CRLF 改行 (LF だけだと cmd.exe が行を誤認することがある)' {
        foreach ($bat in @(Get-ChildItem -LiteralPath $root -Filter '*.bat' -File)) {
            $b = [IO.File]::ReadAllBytes($bat.FullName)
            for ($i = 0; $i -lt $b.Length; $i++) {
                if ($b[$i] -eq 10 -and ($i -eq 0 -or $b[$i - 1] -ne 13)) { throw ('{0}: LF without CR at byte {1}' -f $bat.Name, $i) }
            }
            Assert-True ($b.Length -gt 0 -and $b[$b.Length - 1] -eq 10) ('{0} ends with a newline' -f $bat.Name)
            # PowerShell 7 のウィンドウから実行しても Windows PowerShell 5.1 のコマンドを読めるよう、PSModulePath を空にしてから起動する
            $text = [IO.File]::ReadAllText($bat.FullName)
            Assert-True ($text.Contains("`r`nsetlocal`r`n")) ('{0}: setlocal' -f $bat.Name)
            Assert-True ($text.IndexOf('set "PSModulePath="') -ge 0 -and $text.IndexOf('set "PSModulePath="') -lt $text.IndexOf('powershell.exe')) ('{0}: PSModulePath cleared before powershell.exe' -f $bat.Name)
        }
    }
    It '取得直後 (input\json が無い) でも既定の入力フォルダを作って案内し、例外にしない' {
        $tool = Join-Path $outDir 'freshclone'
        New-Item -ItemType Directory -Path $tool | Out-Null
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $log = & (Join-Path (Join-Path $tool 'scripts') 'ConvertTo-XRayExcel.ps1') -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-String
        Assert-Equal 1 $LASTEXITCODE 'exit code (no JSON yet)'
        Assert-True (Test-Path -LiteralPath (Join-Path (Join-Path $tool 'input') 'json') -PathType Container) 'input\json created'
        Assert-True ($log.Contains('JSONファイルが見つかりません')) 'guidance shown'
    }
    It 'トレース ID が省略表記 (...cfifcaa6065bc2f6c06c6684) でもトレース一覧を整形できる (見出しあり/なし・日本語見出し)' {
        $ell = [string][char]0x2026
        $cases = @(
            @{ Name = 'abbr_header_en.txt'; Text = "Trace ID`tTrace status`tTimestamp (Age)`tResponse code`tResponse time`tDuration`tHTTP method`tURL address`tClient IP`r`n...cfifcaa6065bc2f6c06c6684`tOK`t1.5 min (2025-12-09 20:50:35)`t200`t912 ms`t912 ms`tPOST`thttps://example.com/a`t203.0.113.10`r`n" },
            @{ Name = 'abbr_noheader.txt'; Text = "...cfifcaa6065bc2f6c06c6684`tOK`t1.5 min (2025-12-09 20:50:35)`t200`t912 ms`t912 ms`tPOST`thttps://example.com/a`t203.0.113.10`r`n" },
            @{ Name = 'abbr_header_ja.txt'; Text = "トレース ID`tステータス`tタイムスタンプ (経過時間)`tレスポンスコード`tレスポンスタイム`t所要時間`tHTTP メソッド`tURL`tクライアント IP`r`n${ell}cfifcaa6065bc2f6c06c6684`t正常`t1.5 min (2025-12-09 20:50:35)`t200`t912 ms`t912 ms`tPOST`thttps://example.com/a`t203.0.113.10`r`n" },
            @{ Name = 'abbr_id.csv'; Text = "ID,Status,Response time`r`n...cfifcaa6065bc2f6c06c6684,OK,912 ms`r`n" }
        )
        foreach ($cs in $cases) {
            $in = Join-Path $outDir $cs.Name
            $out = Join-Path $outDir ($cs.Name + '.json')
            [IO.File]::WriteAllText($in, $cs.Text, (New-Object Text.UTF8Encoding($false)))
            & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $in -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-Null
            Assert-True (Test-Path -LiteralPath $out) ($cs.Name + ' output created')
            $sh = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0]
            $id = @($sh.cells | Where-Object { $_.r -eq 2 -and $_.c -eq 2 })[0].v
            Assert-True ($id -like '*cfifcaa6065bc2f6c06c6684') ($cs.Name + ' displayed id kept: ' + $id)
            Assert-True ($id.StartsWith('...') -or $id.StartsWith($ell)) ($cs.Name + ' ellipsis kept')
            Assert-Equal 'OK' (@($sh.cells | Where-Object { $_.r -eq 2 -and $_.c -eq 3 })[0].v -replace '正常', 'OK') ($cs.Name + ' status')
            Assert-Equal 'ID表記' (@($sh.cells | Where-Object { $_.r -eq 1 -and $_.c -eq 14 })[0].v) ($cs.Name + ' note column')
            Assert-True ((@($sh.cells | Where-Object { $_.r -eq 2 -and $_.c -eq 14 })[0].v) -like '省略表記 (完全な ID は不明*') ($cs.Name + ' note')
            Assert-Equal 0 @(Get-SheetLinks $sh).Count ($cs.Name + ' no console link for abbreviated id')
        }
    }
    It '省略表記と完全な ID が混在しても両方出力し、リンクは完全な ID と一意に一致した省略表記にだけ付ける' {
        $in = Join-Path $outDir 'abbr_mixed.txt'
        $out = Join-Path $outDir 'abbr_mixed.json'
        [IO.File]::WriteAllText($in, (@(
            "Trace ID`tTrace status`tResponse time`tHTTP method`tURL address",
            "1-675714fb-3a1b2c3d4e5f60718293a4b5`tFault`t912 ms`tPOST`thttps://example.com/a",
            "...4e5f60718293a4b5`tFault`t912 ms`tPOST`thttps://example.com/a",
            "...cfifcaa6065bc2f6c06c6684`tOK`t356 ms`tGET`thttps://example.com/b",
            "1-675714ff-aabbcc...`tError`t12 ms`tGET`thttps://example.com/c"
        ) -join "`r`n"))
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $in -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-Null
        $sh = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0]
        $ids = @($sh.cells | Where-Object { $_.r -gt 1 -and $_.c -eq 2 } | Sort-Object r | ForEach-Object { Get-CellText $_.v })
        Assert-Equal 4 $ids.Count 'rows'
        Assert-Equal '...4e5f60718293a4b5' $ids[1] 'abbreviated kept'
        Assert-Equal '1-675714ff-aabbcc...' $ids[3] 'trailing ellipsis kept'
        $notes = @($sh.cells | Where-Object { $_.r -gt 1 -and $_.c -eq 14 } | Sort-Object r | ForEach-Object { [string]$_.v })
        Assert-Equal '' $notes[0] 'full id: no note'
        Assert-True ($notes[1] -like '*完全な ID: 1-675714fb-3a1b2c3d4e5f60718293a4b5*同じ一覧*') ('resolved from list: ' + $notes[1])
        Assert-True ($notes[2] -like '省略表記 (完全な ID は不明*') ('unknown: ' + $notes[2])
        $links = @(Get-SheetLinks $sh | Sort-Object r)
        Assert-Equal 2 $links.Count 'links: full + uniquely resolved'
        Assert-Equal 2 $links[0].r 'link row full'
        Assert-Equal 3 $links[1].r 'link row resolved abbreviated'
        Assert-True ($links[1].address.EndsWith('/1-675714fb-3a1b2c3d4e5f60718293a4b5')) ('resolved link: ' + $links[1].address)
    }
    It '省略記号・大文字小文字・省略の位置が異なっても一意の候補だけをリンクする' {
        $tool = (New-Item -ItemType Directory -Path (Join-Path $outDir 'id-positions')).FullName
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $csv = Join-Path $tool 'short.csv'
        $out = Join-Path $tool 'short.json'
        $id1 = '1-12345678-0000000000000000abcdefab'
        $id2 = '1-abcdefab-1111111111111111abcdefab'
        [IO.File]::WriteAllLines($csv, @('Trace ID,Status', "$id1,OK", "$id2,OK",
            '1-12345678...,OK', '1-ABCDEFAB⋯EFAB,OK', '…abcdefab,OK', '...0ABCDEFAB,OK', '…0abcdefab,OK'))
        & (Join-Path $tool 'scripts\Format-TraceList.ps1') -InputPath $csv -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $sheet = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0]
        $links = @(Get-SheetLinks $sheet | Sort-Object r)
        Assert-Equal '2,3,4,5,7,8' ($links.r -join ',')
        Assert-True ($links[2].address.EndsWith($id1)) 'prefix'
        Assert-True ($links[3].address.EndsWith($id2)) 'middle ellipsis'
        Assert-True ($links[4].address.EndsWith($id1) -and $links[5].address.EndsWith($id1)) 'suffix'
        Assert-True (($sheet.cells | Where-Object { $_.r -eq 6 -and $_.c -eq 14 }).v -like '*候補が 2 件*') 'ambiguous'
    }
    It '一覧の一部のファイルに有効なデータがない場合は警告し、正常分を返す' {
        $bad = Join-Path $outDir 'no-records.txt'
        foreach ($body in @('unrecognized', 'Trace ID,Status')) {
            [IO.File]::WriteAllText($bad, $body)
            $out = Join-Path $outDir ($body + '.json')
            $files = @($bad, (Join-Root 'samples\sample_tracelist_tab.txt'))
            $log = & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $files -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-String
            Assert-Equal 3 $LASTEXITCODE 'partial result'
            Assert-True ($log.Contains('no-records.txt') -and $log.Contains('有効な行がありません')) 'missing records warning'
            $sheet = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0]
            Assert-Equal 4 @(Get-SheetLinks $sheet).Count 'valid file'
        }
    }
    It 'Format-TraceList.ps1 をサンプルで最後まで実行できる' {
        $out = Join-Path $outDir 'list.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath (Join-Root 'samples') -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        Assert-True ([IO.File]::ReadAllText($out).Contains('TableStyleMedium1')) 'monotone table'
        # 長い URL に合わせて URL 列(Col 7)が 60 より広く自動調整されること
        Assert-True ($j.sheets[0].colWidths.'7' -ge 68) ("url col width {0}" -f $j.sheets[0].colWidths.'7')
    }
    It 'Format-TraceList.ps1 で時刻(20:50:35)をIPv6と誤認せず、カンマ付き時間や分を解析できる' {
        $txt = Join-Path $outDir 'edge_list.txt'
        $out = Join-Path $outDir 'edge_list.json'
        [IO.File]::WriteAllLines($txt, @(
            "1-67571503-00112233445566778899aab1`tOK`t3 min ago`t20:50:35`t200`t1,250 ms`t1.5 min`tGET`thttps://example.com/a`t2001:db8::1",
            "1-67571503-00112233445566778899aab2`tOK`t20:50:36`t200`t< 1 ms`t2.5 s`tGET`thttps://example.com/b"
        ))
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $txt -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        $cells = $j.sheets[0].cells
        Assert-Equal 1250 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 9 }).v 'comma ms'
        Assert-Equal 90000 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 10 }).v 'min to ms'
        Assert-Equal '2001:db8::1' ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 11 }).v 'real ipv6'
        Assert-Equal 1 ($cells | Where-Object { $_.r -eq 3 -and $_.c -eq 9 }).v '< 1 ms'
        Assert-Equal '' ($cells | Where-Object { $_.r -eq 3 -and $_.c -eq 11 }).v 'time not misclassified as ipv6'
    }
    It 'CSV は先頭/途中の空行・引用符付き URL・列順の変更・欠落値を正しく扱う' {
        $csv = Join-Path $outDir 'input.csv'
        $lines = @(
            '',
            'Duration,Trace ID,URL address,Response time,HTTP method,Response code,Trace status',
            '2 s,1-67571503-00112233445566778899aabe,"https://example.com/Orders?q=a,b",14 ms,GET,503,Fault',
            '',
            '3 s,1-67571503-00112233445566778899aabf,https://example.com/orders,,GET,200,OK',
            ''
        )
        [IO.File]::WriteAllLines($csv, $lines)
        $out = Join-Path $outDir 'csv.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $csv -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        $cells = $j.sheets[0].cells
        Assert-Equal 'https://example.com/Orders?q=a,b' ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 7 }).v 'quoted URL'
        Assert-Equal 14 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 9 }).v 'response ms'
        Assert-Equal 2000 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 10 }).v 'duration ms'
        Assert-Equal $null ($cells | Where-Object { $_.r -eq 3 -and $_.c -eq 9 }).v 'missing response ms'
        Assert-Equal 2 @($j.sheets[1].cells | Where-Object { $_.r -gt 1 -and $_.c -eq 1 -and $_.v }).Count 'case-sensitive URL groups'
    }
    It '未知列と不正時間を保持し、有効応答件数を集計する' {
        $csv = Join-Path $outDir 'invalid-time.csv'
        $out = Join-Path $outDir 'invalid-time.json'
        [IO.File]::WriteAllLines($csv, @(
            'Trace ID,Custom,Response time [ms],Duration [ms],HTTP method,URL',
            '1-67571503-00112233445566778899aabe,keep,-10,20,GET,https://example.com/',
            '1-67571503-00112233445566778899aabf,keep,10,20,GET,https://example.com/'
        ))
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $csv -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        Assert-Equal 3 $LASTEXITCODE
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        Assert-Equal $null ($j.sheets[0].cells | Where-Object { $_.r -eq 2 -and $_.c -eq 9 }).v
        Assert-Equal 20 ($j.sheets[0].cells | Where-Object { $_.r -eq 2 -and $_.c -eq 10 }).v
        Assert-Equal 1 ($j.sheets[1].cells | Where-Object { $_.r -eq 2 -and $_.c -eq 10 }).v
        Assert-True (($j.sheets[0].cells | Where-Object { $_.r -eq 2 -and $_.c -eq 12 }).v -match 'keep') 'unknown column retained'
    }
    It 'Base64 エンコードで入力ファイル自身を破壊しない' {
        $src = Join-Path $outDir 'same-path.xlsx'
        [IO.File]::WriteAllText($src, 'original')
        $threw = $false
        try { & (Join-Root 'scripts\Encode-XlsxToBase64.ps1') -InputPath $src -OutputPath $src -Force }
        catch { $threw = $true }
        Assert-True $threw 'same path rejected'
        Assert-Equal 'original' ([IO.File]::ReadAllText($src))
    }
    It 'ヘッダーなしの複数行形式では URL 内のトレースIDで行を分割しない' {
        $input = Join-Path $outDir 'multiline.txt'
        $out = Join-Path $outDir 'multiline.json'
        [IO.File]::WriteAllLines($input, @('1-67571503-00112233445566778899aabe', 'OK', '14 ms', 'https://example.com/1-67571503-00112233445566778899aabf', '200'))
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $input -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        Assert-Equal 1 @($j.sheets[0].cells | Where-Object { $_.r -gt 1 -and $_.c -eq 2 -and $_.v }).Count 'trace rows'
        Assert-Equal 200 ($j.sheets[0].cells | Where-Object { $_.r -eq 2 -and $_.c -eq 8 }).v 'HTTP code'
    }
    It '壊れたトレースの後にある正常トレースも出力し、部分失敗を終了コード 3 で返す' {
        $inDir = Join-Path $outDir 'mixed'
        [void][IO.Directory]::CreateDirectory($inDir)
        [IO.File]::WriteAllText((Join-Path $inDir 'mixed.json'), '{"Traces":[{"Id":"bad","Segments":[{"Document":"{"}]},{"Id":"good","Segments":[{"Document":{"id":"good","start_time":1,"end_time":2}}]}]}')
        $out = Join-Path $outDir 'partial.json'
        & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') -InputDir $inDir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        Assert-Equal 3 $LASTEXITCODE 'partial exit status'
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        Assert-Equal 2 $j.sheets.Count 'index + one trace'
        Assert-Equal 'mixed_2' $j.sheets[1].name
    }
    It 'NoDetails は属性だけを省略し、Index とタイムラインを残す' {
        $inDir = Join-Path $outDir 'nodetails-in'
        [void][IO.Directory]::CreateDirectory($inDir)
        [IO.File]::WriteAllText((Join-Path $inDir 'trace.json'), '{"id":"a","name":"app","start_time":1,"end_time":2,"metadata":{"default":{"unused_attribute":"value_only_in_details"}}}')
        $out = Join-Path $outDir 'nodetails.json'
        & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') -InputDir $inDir -OutputPath $out -NoDetails -ExcelFactory { New-Object XRayMock.Application }
        $j = [IO.File]::ReadAllText($out)
        Assert-True ($j.Contains('"name":"Index"')) 'index kept'
        Assert-True ($j.Contains('セグメント タイムライン')) 'timeline kept'
        Assert-True ($j.Contains('詳細属性 (省略)')) 'omission labeled'
        Assert-True (-not $j.Contains('value_only_in_details')) 'attribute omitted'
    }
    It 'タイムランキングは欠測を末尾に置き、同値は入力順、集計は全行を使用する' {
        $p = Join-Path $outDir 'ranking.csv'
        [IO.File]::WriteAllLines($p, @(
           'Trace ID,Trace status,HTTP method,URL,Response time,Duration',
           '1-67571503-00112233445566778899aaa1,OK,GET,/path,10 ms,100 ms',
           '1-67571503-00112233445566778899aaa2,Fault,GET,/path,90 ms,20 ms',
           '1-67571503-00112233445566778899aaa3,Error,GET,/path,,800 ms',
           '1-67571503-00112233445566778899aaa4,Throttle,GET,/path,90 ms,90 ms'
        ))
        $outil = Join-Root 'scripts\Format-TraceList.ps1'
        foreach ($sort in @('ResponseTime','Duration')) {
            $out = Join-Path $outDir ($sort + '.json')
            & $outil -InputPath $p -OutputPath $out -SortBy $sort -ExcelFactory { New-Object XRayMock.Application }
            $j = Get-Content -Raw -LiteralPath $out -Encoding UTF8 | ConvertFrom-Json
            $ids = @($j.sheets[0].cells | Where-Object { $_.r -gt 1 -and $_.c -eq 2 } | Sort-Object r | ForEach-Object { $t = Get-CellText $_.v; $t.Substring($t.Length - 1) })
            if ($sort -eq 'ResponseTime') { Assert-Equal '2413' ($ids -join '') }
            else { Assert-Equal '3142' ($ids -join '') }
            $stats = @($j.sheets[1].cells | Where-Object { $_.r -eq 2 -and $_.c -ge 2 } | Sort-Object c | ForEach-Object { $_.v })
            Assert-Equal '4,1,1,1' ($stats[0..3] -join ',') 'count/status'
            # 平均は丸めずに書き込む (表示は表示形式で 63.3)
            Assert-Equal (190.0 / 3) ([double]$stats[4]) 'average'
            Assert-Equal '10,90,90,3' ($stats[5..8] -join ',') 'min/p95/max/valid'
        }
    }
    It 'Force でも SaveAs が失敗すれば既存レポートを保持する' {
        $out = Join-Path $outDir 'force-safe.xlsx'
        [IO.File]::WriteAllText($out, 'original')
        $threw = $false
        try {
            Write-XRayReportFile -OutputPath $out -Force -ExcelFactory { New-Object XRayMock.Application } -WriteWorkbook {
                param($xl, $savePath)
                [IO.File]::WriteAllText($savePath, 'partial')
                throw 'simulated save failure'
            }
        } catch { $threw = $true }
        Assert-True $threw 'simulated failure reported'
        Assert-Equal 'original' ([IO.File]::ReadAllText($out))
        Assert-Equal 0 @(Get-ChildItem -LiteralPath $outDir -Force -Filter '.xray-*').Count
        Write-XRayReportFile -OutputPath $out -Force -ExcelFactory { New-Object XRayMock.Application } -WriteWorkbook {
            param($xl, $savePath)
            [IO.File]::WriteAllText($savePath, 'success')
            return $xl.Workbooks.Add()
        }
        Assert-Equal 'success' ([IO.File]::ReadAllText($out))
    }
    It '既存レポートを無指定で上書きしない' {
        $out = Join-Path $outDir 'existing.xlsx'
        [IO.File]::WriteAllText($out, 'keep')
        $threw = $false
        try { & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath (Join-Root 'samples') -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } }
        catch { $threw = $true }
        Assert-True $threw 'existing path rejected'
        Assert-Equal 'keep' ([IO.File]::ReadAllText($out))
    }
    It '書き込みロック中の既存レポートは Force でも保持し、別名で保存する' {
        $out = Join-Path $outDir 'locked.xlsx'
        [IO.File]::WriteAllText($out, 'keep')
        $handle = [IO.File]::OpenRead($out)
        try {
            $alt = Write-XRayReportFile -OutputPath $out -Force -ExcelFactory { New-Object XRayMock.Application } -WriteWorkbook {
                param($xl, $savePath)
                [IO.File]::WriteAllText($savePath, 'new')
                return $xl.Workbooks.Add()
            }
            Assert-True ($out -ne $alt) 'alternate'
            Assert-Equal 'new' ([IO.File]::ReadAllText($alt))
        } finally { $handle.Dispose() }
        Assert-Equal 'keep' ([IO.File]::ReadAllText($out))
    }
    It '解析開始後に同名レポートができても上書きせず、作成した結果は別名で残す' {
        $out = Join-Path $outDir 'competing.xlsx'
        $warn = $null
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath (Join-Root 'samples\sample_tracelist_tab.txt') -OutputPath $out -ExcelFactory {
            [IO.File]::WriteAllText($out, 'first-writer')
            New-Object XRayMock.Application
        } -WarningVariable warn -WarningAction SilentlyContinue | Out-Null
        Assert-Equal 'first-writer' ([IO.File]::ReadAllText($out))
        $alt = @(Get-ChildItem $outDir -Filter 'competing_*.xlsx')
        Assert-Equal 1 $alt.Count 'alternate output'
        Assert-True ([IO.File]::ReadAllText($alt[0].FullName).Contains('"sheets"')) 'alternate holds the report'
        Assert-True (@($warn | Where-Object { "$_" -like '*別名で保存*' }).Count -eq 1) 'warned about alternate name'
        Assert-Equal 0 @(Get-ChildItem $outDir -Force -Filter '.xray-*.xlsx').Count
    }
    It '省略 ID の照合には Raw data が表す ID を使い、ファイル名とメタデータ中の別 ID を混ぜない' {
        $tool = Join-Path $outDir 'id-search'
        $raw = (New-Item -ItemType Directory -Path (Join-Path $tool 'input\json') -Force).FullName
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $id = '1-00000000-1111111111111111abcdefab'
        $otherId = '1-00000000-2222222222222222abcdefab'
        $doc = @{ id = 's'; metadata = @{ default = @{ trace_id = $otherId } } }
        $json = @{ Id = $id; Segments = @(@{ Document = ($doc | ConvertTo-Json -Depth 8) }) } | ConvertTo-Json -Depth 8
        [IO.File]::WriteAllText((Join-Path $raw "$otherId.json"), $json)
        $csv = Join-Path $tool 'list.csv'
        [IO.File]::WriteAllLines($csv, @('Trace ID,Status','...abcdefab,OK'))
        $out = Join-Path $tool 'report.json'
        & (Join-Path $tool 'scripts\Format-TraceList.ps1') -InputPath $csv -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        $sh = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0]
        $shLinks = @(Get-SheetLinks $sh)
        Assert-Equal 1 $shLinks.Count
        Assert-True ($shLinks[0].address.EndsWith($id)) 'validated trace envelope'

        $second = @{ Id = $otherId; Segments = @(@{ Document = @{ id = 't' } }) } | ConvertTo-Json -Depth 8
        [IO.File]::WriteAllText((Join-Path $raw 'notepad.txt'), $second)
        $ambiguousOut = Join-Path $tool 'ambiguous.json'
        & (Join-Path $tool 'scripts\Format-TraceList.ps1') -InputPath $csv -OutputPath $ambiguousOut -ExcelFactory { New-Object XRayMock.Application }
        $ambiguous = ([IO.File]::ReadAllText($ambiguousOut) | ConvertFrom-Json).sheets[0]
        Assert-Equal 0 @(Get-SheetLinks $ambiguous).Count 'the raw .txt adds a second matching ID'
        Assert-True (($ambiguous.cells | Where-Object { $_.r -eq 2 -and $_.c -eq 14 }).v -like '*一致する候補が 2 件*') 'ambiguity reported'
    }
    It 'クリップボードから同じトレースを再保存しても前回の JSON を残し、先頭の角括弧ラベルも除去できる' {
        $stash = Join-Path $outDir 'clipboard'
        [void][IO.Directory]::CreateDirectory($stash)
        $id = '1-67571503-00112233445566778899aabe'
        $dest = Join-Path $stash ($id + '.json')
        [IO.File]::WriteAllText($dest, 'original')
        function Get-Clipboard { param([switch]$Raw) 'Raw data [JSON] {"trace_id":"1-67571503-00112233445566778899aabe","id":"a","start_time":1,"end_time":2} Copied!' }
        & (Join-Root 'scripts\Save-RawJsonFromClipboard.ps1') -OutputDir $stash -Once
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 'original' ([IO.File]::ReadAllText($dest))
        Assert-Equal 2 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count
    }
    It '壊れた配列を部分保存せず、画面ラベル付き配列は全体を保存する' {
        $stash = Join-Path $outDir 'clip-array'
        $segment = '{"trace_id":"t","id":"a","start_time":1}'
        function Get-Clipboard { param([switch]$Raw) $clip }
        foreach ($clip in @("[$segment,42]", "[$segment", ('{"Traces":[{"Segments":[' + $segment + ']}]'))) {
            & (Join-Root 'scripts\Save-RawJsonFromClipboard.ps1') -Once -OutputDir $stash
            Assert-Equal 1 $LASTEXITCODE 'invalid clipboard rejected'
        }
        Assert-Equal 0 @(Get-ChildItem $stash -File).Count
        $clip = "Raw data [JSON] [$segment] Copied!"
        & (Join-Root 'scripts\Save-RawJsonFromClipboard.ps1') -Once -OutputDir $stash
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal "[$segment]" ([IO.File]::ReadAllText((Join-Path $stash 't.json')))
    }
    It '同じ省略 ID の別リクエストと日本語の HTTP 列を保持し、壊れた CSV が混在しても正常分を出力する' {
        $dir = (New-Item -ItemType Directory -Path (Join-Path $outDir 'pages')).FullName
        [IO.File]::WriteAllText((Join-Path $dir 'a.csv'), "bad,header`r`n1,2")
        $header = "トレース ID`tHTTP メソッド`tURL アドレス`t応答時間"
        $lines = @($header, "...abcdefab`tGET`t/items`t2 ms", $header, "...abcdefab`tGET`t/items`t4 ms")
        [IO.File]::WriteAllLines((Join-Path $dir 'b.tsv'), $lines)
        $out = Join-Path $outDir 'pages.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $dir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        Assert-Equal 3 $LASTEXITCODE
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        $cells = $j.sheets[1].cells | Where-Object r -eq 2
        Assert-Equal 'GET /items' ($cells | Where-Object c -eq 1).v
        Assert-Equal 2 ($cells | Where-Object c -eq 2).v
        Assert-Equal 3 ($cells | Where-Object c -eq 6).v
        $out = Join-Path $outDir 'pages-valid.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath (Join-Path $dir 'b.tsv') -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        Assert-Equal 0 $LASTEXITCODE 'repeated page header is valid'
    }
    It '異なる内容の既存ファイルはバックアップしてから復元する' {
        $restore = Join-Root 'scripts\Restore-XlsxFromBase64.ps1'
        $orig = Join-Root 'XRay_Guide.xlsx'
        $out = Join-Path $outDir 'restored.xlsx'
        $base64 = Join-Root 'XRay_Guide.xlsx.base64.txt'
        [IO.File]::WriteAllText($out, 'backup content')
        & $restore -InputPath $base64 -OutputPath $out
        $hash = (Get-FileHash -LiteralPath $orig).Hash
        Assert-Equal $hash (Get-FileHash -LiteralPath $out).Hash
        $bak = @(Get-ChildItem -LiteralPath $outDir -Filter 'restored.xlsx.*.bak')
        Assert-Equal 1 $bak.Count
        Assert-Equal 'backup content' ([IO.File]::ReadAllText($bak[0].FullName))
    }
    It 'Base64 と復元の Force は置換後も同じアクセス権を保ち、バックアップを残さない' {
        $base64 = Join-Path $outDir 'force.b64.txt'
        $out = Join-Path $outDir 'force-guide.xlsx'
        [IO.File]::WriteAllText($base64, 'old')
        [IO.File]::WriteAllText($out, 'old')
        if ($env:OS -eq 'Windows_NT') { $before = (Get-Acl -LiteralPath $out).Sddl }
        & (Join-Root 'scripts\Encode-XlsxToBase64.ps1') -OutputPath $base64 -Force *>&1 | Out-Null
        & (Join-Root 'scripts\Restore-XlsxFromBase64.ps1') -InputPath $base64 -OutputPath $out -Force *>&1 | Out-Null
        Assert-Equal (Get-FileHash -LiteralPath (Join-Root 'XRay_Guide.xlsx')).Hash (Get-FileHash -LiteralPath $out).Hash
        if ($env:OS -eq 'Windows_NT') { Assert-Equal $before (Get-Acl -LiteralPath $out).Sddl }
        Assert-Equal 0 @(Get-ChildItem $outDir -Filter 'force-guide.xlsx.*.bak').Count
    }
    It '新規復元・同一内容の再実行・破損データ拒否・相対パスでの往復を検証する' {
        $restore = Join-Root 'scripts\Restore-XlsxFromBase64.ps1'
        $encode = Join-Root 'scripts\Encode-XlsxToBase64.ps1'
        $base64 = Join-Root 'XRay_Guide.xlsx.base64.txt'
        $out = Join-Path $outDir 'new-guide.xlsx'
        $hash = (Get-FileHash -LiteralPath (Join-Root 'XRay_Guide.xlsx')).Hash
        & $restore -InputPath $base64 -OutputPath $out
        Assert-Equal $hash (Get-FileHash -LiteralPath $out).Hash
        $mtime = [IO.File]::GetLastWriteTimeUtc($out)
        & $restore -InputPath $base64 -OutputPath $out
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal $mtime ([IO.File]::GetLastWriteTimeUtc($out))
        Assert-Equal 0 @(Get-ChildItem -LiteralPath $outDir -Filter 'new-guide.xlsx.*.bak').Count
        $bad = Join-Path $outDir 'broken.base64.txt'
        [IO.File]::WriteAllText($bad, 'UEsAAA==')
        & $restore -InputPath $bad -OutputPath $out -Force
        Assert-Equal 3 $LASTEXITCODE 'invalid ZIP exit status'
        Assert-Equal $hash (Get-FileHash -LiteralPath $out).Hash
        Push-Location $outDir
        try {
            & $encode -InputPath 'new-guide.xlsx' -OutputPath 'sub\reencoded.b64.txt' | Out-Null
            & $restore -InputPath 'sub\reencoded.b64.txt' -OutputPath 'sub\restored2.xlsx' -Force | Out-Null
            Assert-Equal $hash (Get-FileHash -LiteralPath (Join-Path $outDir 'sub\restored2.xlsx')).Hash 'relative encode/restore'
        } finally { Pop-Location }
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
    It 'クリップボード自動取り込み: Raw data と一覧を判定して保存し、同じ内容は二重に保存しない' {
        $stash = Join-Path $outDir 'watch-json'
        $listDir = Join-Path $outDir 'watch-list'
        $raw = [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json'))
        $list = [IO.File]::ReadAllText((Join-Root 'samples\sample_tracelist_tab.txt'))
        # 呼び出し先のスクリプトから動的スコープで見える参照型に、コピー内容の並びと読み出し位置を持たせる
        $clip = @{ Seq = @('unrelated text', $raw, $raw, $list, ("  $raw`r`n"), $list, ''); Pos = 0 }
        $log = & (Join-Root 'scripts\Save-RawJsonFromClipboard.ps1') -OutputDir $stash -TraceListDir $listDir -PollMs 100 -MaxPolls 7 -ClipboardProvider {
            $v = $clip.Seq[[math]::Min($clip.Pos, $clip.Seq.Count - 1)]; $clip.Pos++; $v
        } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 1 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count 'one json despite repeated copies'
        $saved = @(Get-ChildItem -LiteralPath $listDir -Filter 'tracelist_*.txt')
        Assert-Equal 1 $saved.Count 'one trace list'
        Assert-Equal 2 @($log | Where-Object { $_ -like '*保存済みです*' }).Count 'duplicates reported'
        # 保存した一覧はそのまま 3_FormatTraceList で読める
        $out = Join-Path $outDir 'watch-list.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $listDir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $orig = Join-Path $outDir 'watch-orig.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath (Join-Root 'samples\sample_tracelist_tab.txt') -OutputPath $orig -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $a = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0].cells | Where-Object { $_.c -ne 13 } | ForEach-Object { '{0},{1}={2}' -f $_.r, $_.c, $_.v }
        $b = ([IO.File]::ReadAllText($orig) | ConvertFrom-Json).sheets[0].cells | Where-Object { $_.c -ne 13 } | ForEach-Object { '{0},{1}={2}' -f $_.r, $_.c, $_.v }
        Assert-Equal ($b -join ';') ($a -join ';') 'same rows as the original text (except source column)'
    }
    It 'ドラッグ＆ドロップ: 位置引数のファイル・フォルダを変換し、.txt の Raw data も読み、同じ内容は 1 回だけ変換する' {
        $dd = (New-Item -ItemType Directory -Path (Join-Path $outDir 'drop dir 日本語') -Force).FullName
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_fault.json') -Destination (Join-Path $dd 'a.json')
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_fault.json') -Destination (Join-Path $dd 'copy of a.json')
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_ok_object_doc.json') -Destination (Join-Path $dd 'notepad.txt')
        $single = Join-Path $outDir 'single.json'
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_java_db_synthetic.json') -Destination $single
        $out = Join-Path $outDir 'dropped.json'
        $log = & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') $dd $single -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 0 $LASTEXITCODE
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        Assert-Equal 4 $j.sheets.Count 'index + a + notepad + single'
        Assert-True (@($log | Where-Object { $_ -like '*スキップ*copy of a.json*' }).Count -eq 1) 'identical file skipped'
    }
    It 'ドラッグ＆ドロップ: 一覧の複数ファイルを位置引数で受け取る / Raw data を一覧として渡すと案内する' {
        $out = Join-Path $outDir 'list-dd.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') (Join-Root 'samples\sample_tracelist_tab.txt') (Join-Root 'samples\sample_tracelist_multiline.txt') -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        $sources = @($j.sheets[0].cells | Where-Object { $_.r -gt 1 -and $_.c -eq 13 } | ForEach-Object { $_.v } | Select-Object -Unique)
        Assert-Equal 2 $sources.Count 'rows from both files'
        $rawList = Join-Path $outDir 'raw-as-list.txt'
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_ok_object_doc.json') -Destination $rawList
        $log = & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $rawList -OutputPath (Join-Path $outDir 'raw-as-list.json') -ExcelFactory { New-Object XRayMock.Application } -WarningAction SilentlyContinue 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 2 $LASTEXITCODE
        Assert-True (@($log | Where-Object { $_ -like '*2_ConvertJsonToExcel.bat*' }).Count -ge 1) 'guidance for Raw data'
    }
    It '見出しなし一覧の「エラー率」はステータスにしない' {
        $txt = Join-Path $outDir 'error-rate.txt'
        $out = Join-Path $outDir 'error-rate.json'
        [IO.File]::WriteAllLines($txt, @("1-67571503-00112233445566778899aab9`tエラー率`tError`t200`t10 ms`tGET`thttps://example.com/a"))
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $txt -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } | Out-Null
        $cells = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0].cells
        Assert-Equal 'Error' ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 3 }).v 'real status kept'
        Assert-True (($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 12 }).v -match 'エラー率') 'metric text kept in other'
    }
    It 'トレース一覧のテキストを Raw data として渡すと、JSON の解析エラーではなく 3_FormatTraceList.bat を案内する' {
        $dir = (New-Item -ItemType Directory -Path (Join-Path $outDir 'list-as-raw')).FullName
        Copy-Item -LiteralPath (Join-Root 'samples\sample_tracelist_tab.txt') -Destination $dir
        $log = & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') -InputDir $dir -OutputPath (Join-Path $outDir 'list-as-raw.json') -ExcelFactory { New-Object XRayMock.Application } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 2 $LASTEXITCODE 'nothing to convert'
        Assert-True (@($log | Where-Object { $_ -like '*トレース一覧のようです*3_FormatTraceList.bat*' }).Count -eq 1) 'guidance for a trace list'
    }
    It 'Raw data を入力フォルダに保存せずクリップボードだけから Excel に変換する' {
        $tool = (New-Item -ItemType Directory -Path (Join-Path $outDir 'clipboard-only')).FullName
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $convert = Join-Path $tool 'scripts\ConvertTo-XRayExcel.ps1'
        $out = Join-Path $tool 'report.json'
        $clip = 'Raw data [JSON] ' + [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')) + ' Copied!'
        function Get-Clipboard { param([switch]$Raw) $clip }
        & $convert -Clipboard -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $report = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        Assert-Equal 2 $report.sheets.Count
        Assert-Equal '3a1b2c3d4e5f60718293a4b5' $report.sheets[1].name
        Assert-True (-not (Test-Path -LiteralPath (Join-Path $tool 'input'))) 'no saved clipboard'
        $bad = Join-Path $tool 'bad.json'
        $message = ''
        try { & $convert -Clipboard -Path $tool -OutputPath $bad -ExcelFactory { throw 'unexpected Excel' } }
        catch { $message = $_.Exception.Message }
        Assert-True ($message -like '*同時に指定できません*') 'ambiguous input rejected'
        foreach ($clip in @('Raw data [JSON] [{"id":"broken","start_time":1}', 'unrelated text', '')) {
            & $convert -Clipboard -OutputPath $bad -ExcelFactory { throw 'should not start Excel' } *>&1 | Out-Null
            Assert-Equal 2 $LASTEXITCODE
            Assert-True (-not (Test-Path -LiteralPath $bad)) 'no partial workbook'
        }
        $clip = '{"Traces":[{"Id":"a","Segments":[{"Document":{"id":"s"}}]},{"Id":"b","Segments":[]}]}'
        & $convert -Clipboard -OutputPath $bad -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-Null
        Assert-Equal 3 $LASTEXITCODE
        Assert-Equal 2 ([IO.File]::ReadAllText($bad) | ConvertFrom-Json).sheets.Count
    }
    It 'CSV をクリップボードから直接または保存経由で取り込み、引用符付き URL と数値列を保持する' {
        $id = '1-67571503-00112233445566778899aabe'
        $clip = "Response time [ms],Trace ID,URL,Duration [ms]" + [Environment]::NewLine + ('12,{0},"https://example.test/a,b",50' -f $id)
        $listDir = Join-Path $outDir 'csv-clip'
        & (Join-Root 'scripts\Save-RawJsonFromClipboard.ps1') -Once -OutputDir (Join-Path $outDir 'csv-raw') -TraceListDir $listDir -ClipboardProvider { $clip }
        Assert-Equal 0 $LASTEXITCODE 'clipboard save'
        foreach ($mode in @('file', 'clipboard')) {
            $out = Join-Path $outDir "$mode-from-clipboard.json"
            if ($mode -eq 'file') {
                & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $listDir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
            } else {
                function Get-Clipboard { param([switch]$Raw) $clip }
                & (Join-Root 'scripts\Format-TraceList.ps1') -Clipboard -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
            }
            Assert-Equal 0 $LASTEXITCODE "${mode}: CSV converted"
            $cells = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0].cells
            Assert-Equal 'https://example.test/a,b' ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 7 }).v 'quoted URL'
            Assert-Equal 12 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 9 }).v 'response time'
            Assert-Equal 50 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 10 }).v 'duration'
        }
    }
    It 'TSV のクリップボード保存で最終行の末尾の空欄を保持する' {
        $id = '1-67571503-00112233445566778899aabe'
        $clip = "Trace ID`tResponse time`tDuration`r`n$id`t15 ms`t`r`n"
        $listDir = Join-Path $outDir 'tsv-clip'
        & (Join-Root 'scripts\Save-RawJsonFromClipboard.ps1') -Once -OutputDir (Join-Path $outDir 'tsv-raw') -TraceListDir $listDir -ClipboardProvider { $clip }
        Assert-Equal 0 $LASTEXITCODE
        $saved = Get-ChildItem -LiteralPath $listDir -File
        Assert-Equal $clip ([IO.File]::ReadAllText($saved.FullName)) 'trailing empty TSV field'
        $out = Join-Path $outDir 'tsv-clip.json'
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $listDir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application }
        Assert-Equal 0 $LASTEXITCODE
        $cells = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0].cells
        Assert-Equal 15 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 9 }).v
        Assert-True ($null -eq ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 10 }).v) 'duration missing'
    }
    It '明示指定した入力の一部がない場合も正常分を出力し、部分失敗を返す' {
        $missing = Join-Path $outDir 'missing.txt'
        $raw = Join-Root 'samples\sample_trace_fault.json'
        $list = Join-Root 'samples\sample_tracelist_tab.txt'
        $detailsOut = Join-Path $outDir 'missing-detail.json'
        & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') -Path @($missing, $raw) -OutputPath $detailsOut -ExcelFactory { New-Object XRayMock.Application }
        Assert-Equal 3 $LASTEXITCODE 'raw partial exit'
        Assert-True (Test-Path -LiteralPath $detailsOut) 'raw partial workbook'
        foreach ($bad in @($missing, $raw)) {
            $listOut = Join-Path $outDir ('mixed-' + [IO.Path]::GetFileName($bad) + '.json')
            & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath @($list, $bad) -OutputPath $listOut -ExcelFactory { New-Object XRayMock.Application }
            Assert-Equal 3 $LASTEXITCODE 'list partial exit'
            Assert-True (Test-Path -LiteralPath $listOut) 'list partial workbook'
        }
    }
    It 'トレース ID 名で保存した Raw data は ID の末尾 24 桁のシートになり、同じ ID の別版は _2 になる' {
        $dir = (New-Item -ItemType Directory -Path (Join-Path $outDir 'idnames')).FullName
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_fault.json') -Destination (Join-Path $dir '1-675714fb-3a1b2c3d4e5f60718293a4b5.json')
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_ok_object_doc.json') -Destination (Join-Path $dir '1-675714fb-3a1b2c3d4e5f60718293a4b5_0a1b2c3d.json')
        $out = Join-Path $outDir 'idnames.json'
        & (Join-Root 'scripts\ConvertTo-XRayExcel.ps1') -InputDir $dir -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-Null
        $j = [IO.File]::ReadAllText($out) | ConvertFrom-Json
        Assert-Equal 'Index,3a1b2c3d4e5f60718293a4b5,3a1b2c3d4e5f60718293a4b5_2' (@($j.sheets | ForEach-Object { $_.name }) -join ',')
        $links = @(Get-SheetLinks $j.sheets[0] | Sort-Object r, c)
        $sheetLinks = @($links | Where-Object { $_.sub -like "'3a1b2c3d4e5f60718293a4b5*!A1" })
        Assert-Equal "'3a1b2c3d4e5f60718293a4b5_2'!A1" $sheetLinks[1].sub 'index links to the renamed sheets'
        $consoleLinks = @($links | Where-Object { $_.address -like 'https://*.console.aws.amazon.com/*#xray:traces/1-675714fb-3a1b2c3d4e5f60718293a4b5' })
        Assert-Equal 1 $consoleLinks.Count 'index trace id opens the console'
    }
    It '一覧の上やページの間にコピーされたタイトル行があっても、見出しの列名で読む' {
        $txt = Join-Path $outDir 'titled.txt'
        $out = Join-Path $outDir 'titled.json'
        # 見出しが無いと推測処理になり、先に出てくる時間 (この例では Duration) を応答時間と取り違える
        [IO.File]::WriteAllText($txt, ("トレース (1,000+)`r`nフィルタ: http.method = ""POST""`r`n" +
            "Trace ID`tDuration`tResponse time`tHTTP method`tURL address`r`n" +
            "1-67571503-00112233445566778899aab1`t2.5 s`t12 ms`tPOST`thttps://example.com/a`r`n" +
            "トレース (1,000+)`r`n" +
            "1-67571503-00112233445566778899aab2`t3 s`t15 ms`tPOST`thttps://example.com/a`r`n"), (New-Object Text.UTF8Encoding($false)))
        & (Join-Root 'scripts\Format-TraceList.ps1') -InputPath $txt -OutputPath $out -ExcelFactory { New-Object XRayMock.Application } *>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE 'title lines are not invalid rows'
        $cells = ([IO.File]::ReadAllText($out) | ConvertFrom-Json).sheets[0].cells
        Assert-Equal 12 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 9 }).v 'response time by header'
        Assert-Equal 2500 ($cells | Where-Object { $_.r -eq 2 -and $_.c -eq 10 }).v 'duration by header'
        Assert-Equal 15 ($cells | Where-Object { $_.r -eq 3 -and $_.c -eq 9 }).v 'second page'
    }
    It '詳細属性のノードの区切り線は 400 ノードを超えても引く (複数範囲にまとめて COM 呼び出しを抑える)' {
        $subs = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt 450; $i++) { $s = 1000.0 + $i * 0.001; $subs.Add(@{ id = "n$i"; name = "work$i"; start_time = $s; end_time = $s + 0.0005; annotations = @{ k = $i; tenant = 'acme' } }) }
        $m = Get-Model (New-Doc $subs 1.0)
        $models = New-Object System.Collections.Generic.List[object]
        $models.Add([pscustomobject]@{ SheetBase = 'groups'; Model = $m })
        $xl = New-Object XRayMock.Application
        [XRayMock.Application]::ResetCallCount()
        [void](Export-XRayTraceWorkbook -Excel $xl -Models $models -OutputPath (Join-Path $outDir 'groups.json') -Buckets 40 *>&1)
        $sheet = ([IO.File]::ReadAllText((Join-Path $outDir 'groups.json')) | ConvertFrom-Json).sheets[1]
        $keyHeader = @($sheet.cells | Where-Object { $_.c -eq 4 -and $_.v -eq 'キー' })[0].r
        $groupRows = @($sheet.cells | Where-Object { $_.c -eq 1 -and $_.r -gt $keyHeader -and $null -ne $_.v } | ForEach-Object { $_.r } | Sort-Object)
        Assert-Equal 450 $groupRows.Count 'one group per node with attributes'
        $withTop = @($sheet.cells | Where-Object { $_.c -eq 1 -and $_.r -gt ($keyHeader + 1) -and $null -ne $_.bd -and $null -ne $_.bd[1] })
        Assert-Equal 449 $withTop.Count 'separator above every group except the first'
    }
    It 'Excel が保存できない長さの出力パスは Excel を起動する前に分かりやすく拒否する' {
        $long = Join-Path $outDir (('d' * 120) + '\' + ('e' * 100) + '.xlsx')
        $state = @{ Started = $false }
        $threw = $null
        try {
            Write-XRayReportFile -OutputPath $long -ExcelFactory { $state.Started = $true; New-Object XRayMock.Application } -WriteWorkbook { param($xl, $savePath) }
        } catch { $threw = $_.Exception.Message }
        Assert-True ($threw -like '*パスが長すぎます*218*') ("message: $threw")
        Assert-True (-not $state.Started) 'Excel not started'
    }
    It '元の出力パスが Excel の上限に達していても別名は上限内になる' {
        $path = Join-Path $outDir (('x' * (218 - (Join-Path $outDir '.xlsx').Length)) + '.xlsx')
        $alternate = Get-AlternateOutputPath $path
        Assert-Equal 218 $path.Length
        Assert-True ($alternate.Length -le 218) 'alternate within Excel path limit'
        Assert-Equal $outDir (Split-Path -Parent $alternate)
        Assert-True ($alternate -match '_\d{6}_\d{3}\.xlsx$') 'retains timestamp and extension'
    }
} finally {
    Remove-Item -LiteralPath $outDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ''
Write-Host ("結果: {0} 件成功 / {1} 件失敗" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
exit 0
