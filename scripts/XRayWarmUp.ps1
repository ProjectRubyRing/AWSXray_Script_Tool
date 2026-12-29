# XRayWarmUp.ps1 - 変換で使う関数を、裏のランスペースで小さなデータを使って 1 回動かしておく (XRayNative.ps1 の Start-XRayWarmUp が起動する)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 性能: PowerShell は関数を初めて動かすときに、構文木をコンパイルし、文ごとに呼び出し方を決める。小さな入力では、この時間が処理時間の半分近くを占めていた。
#   その結果は、同じファイルから作った関数ならランスペースが違っても共有されるので、表側が設定や JSON を読んでいる間に、後の工程を先に通しておく。
#   ここで作ったものはすべて捨て、出力には関わらない。途中で失敗しても、表側が従来どおり自分で初回を実行するだけで、結果は変わらない。
#
#  Ready:  表側がスクリプトを読み終えた合図 (Open-XRayWarmUpGate)。表側が先に読むことで、裏は同じ構文木を使える (同時に読むと別々になり、共有されない)
#  Native: C# のコンパイルの状況 (Start-XRayNativeCompile の IAsyncResult)。$null ならコンパイル済み
#  Part:   Map = トレースマップの組み立て・配置・図形 / Book = ブックの保存、詳細シートの図以外、Index / List = ブックの保存だけ (一覧の整形用)
param([Threading.WaitHandle]$Ready, $Native, [ValidateSet('Map', 'Book', 'List')][string]$Part)
$ErrorActionPreference = 'Stop'

# 最初のコマンドで起きるモジュールの読み込みの準備 (プロセスで 1 回だけ。0.2〜0.4 秒) を、表側がスクリプトを読み込んでいる間に済ませる
[void](Join-Path 'a' 'b')
[void](Get-Date)
if ($null -ne $Ready -and -not $Ready.WaitOne(30000)) { return }
. "$PSScriptRoot\XRayNative.ps1"
. "$PSScriptRoot\XRayCommon.ps1"
if ($Part -ne 'List') { . "$PSScriptRoot\XRayTraceWorkbook.ps1" }

function Wait-WarmUpNative {
    # C# のコンパイルが終わるのを待つ。戻り値: C# の型を使えるか (使えない環境では、ここで続けても意味がない。裏でコンパイルをやり直さない)
    if ($null -ne $Native -and -not $Native.IsCompleted) {
        try { [void]([System.IAsyncResult]$Native).AsyncWaitHandle.WaitOne(30000) }
        catch { for ($i = 0; $i -lt 6000 -and -not $Native.IsCompleted; $i++) { [Threading.Thread]::Sleep(5) } }
    }
    $script:XlsxSerializerReady = $null
    return ($null -ne ('XRayTool.XlsxSheetWriter' -as [type]) -and (Initialize-XlsxSerializer))
}

function ConvertTo-WarmUpDocument {
    # @{} を、JSON を読んだときと同じ Dictionary<string, object> にする
    param($Source)
    $doc = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($key in $Source.Keys) {
        $value = $Source[$key]
        if ($value -is [hashtable]) { $value = ConvertTo-WarmUpDocument $value }
        elseif ($value -is [array]) { $value = [object[]]@(foreach ($x in $value) { if ($x -is [hashtable]) { ConvertTo-WarmUpDocument $x } else { $x } }) }
        $doc[[string]$key] = $value
    }
    return $doc
}

function New-WarmUpModel {
    # よくある構成の小さなトレース: フロント → バック → DB、フロント → DB・SQS、クライアントから直接の DB 呼び出し、プール借り受け、例外、属性
    $db = 'db@proxy.example.ap-northeast-1.rds.amazonaws.com'
    $traceId = '1-00000000-000000000000000000000001'
    $docs = [System.Collections.Generic.List[object]]::new()
    foreach ($source in @(
            @{ id = 'a1'; name = 'front'; trace_id = $traceId; origin = 'AWS::ECS::Container'; start_time = 1000.0d; end_time = 1001.5d
                http = @{ request = @{ method = 'GET'; url = 'https://example.com/' }; response = @{ status = 200 } }; annotations = @{ tenant = 'a'; count = 1 }; metadata = @{ default = @{ key = 'value' } }
                subsegments = @(
                    @{ id = 'a2'; name = 'HikariDataSource.getConnection'; start_time = 1000.01d; end_time = 1000.08d }
                    @{ id = 'a3'; name = $db; namespace = 'remote'; start_time = 1000.1d; end_time = 1000.2d; sql = @{ sanitized_query = 'SELECT 1'; url = 'jdbc:postgresql://example/db' } }
                    @{ id = 'a4'; name = 'back'; namespace = 'remote'; start_time = 1000.3d; end_time = 1001.3d; fault = $true
                        http = @{ request = @{ method = 'POST'; url = 'http://back/' }; response = @{ status = 500 } }
                        cause = @{ exceptions = @(@{ id = 'e1'; type = 'Error'; message = 'message'; stack = @(@{ path = 'a.java'; line = 1; label = 'run' }) }) } }
                    @{ id = 'a5'; name = 'SQS'; namespace = 'aws'; start_time = 1001.31d; end_time = 1001.33d; aws = @{ operation = 'SendMessage' } }) }
            @{ id = 'b1'; parent_id = 'a4'; name = 'back'; trace_id = $traceId; origin = 'AWS::ECS::Container'; start_time = 1000.31d; end_time = 1001.29d; fault = $true
                subsegments = @(
                    @{ id = 'b2'; name = $db; namespace = 'remote'; start_time = 1000.4d; end_time = 1000.9d; sql = @{ sanitized_query = 'SELECT 2' } }
                    @{ id = 'b3'; name = $db; namespace = 'remote'; start_time = 1000.91d; end_time = 1001.2d; sql = @{ sanitized_query = 'SELECT 3' } }) }
            @{ id = 'c1'; name = $db; namespace = 'remote'; trace_id = $traceId; origin = 'AWS::ECS::Container'; start_time = 1000.02d; end_time = 1000.05d; sql = @{ sanitized_query = 'SELECT 4' } }
        )) { $docs.Add((ConvertTo-WarmUpDocument $source)) }
    $model = New-XRayTraceModel -TraceInfo ([pscustomobject]@{ TraceId = $traceId; Duration = 1.5; LimitExceeded = $false; Docs = $docs; Error = $null }) -SourceName 'warm-up.json'
    [void](Invoke-XRayTraceAnalysis -Model $model -SlowBorrowMs 50)
    return $model
}

$T = Get-XRayTheme
if ($Part -eq 'Map') {
    # 組み立てと配置は C# を使わないので、コンパイルを待たずに始める
    $script:XlsxSerializerReady = $false
    $graph = New-XRayTraceMapGraph (New-WarmUpModel)
    [void](Get-XRayTraceMapLayout $graph)
    if (-not (Wait-WarmUpNative)) { return }
    $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
    $ws = Add-XlsxWorksheet -Workbook $wb -Name 'Map'
    [void](Write-XRayTraceMapSection -Ws $ws -Graph $graph -Row 5 -LastCol 54 -Theme $T)
    Save-XlsxWorkbook -Workbook $wb -Stream ([IO.MemoryStream]::new())
    return
}

# 表のあるシートを 1 枚書いて保存する (表側が最後に行う工程なので、先に済ませる)
if (-not (Wait-WarmUpNative)) { return }
$wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
$ws = Add-XlsxWorksheet -Workbook $wb -Name 'List'
$names = [string[]]@('No', 'ID', 'Status', 'ms')
$rows = [System.Collections.Generic.List[object]]::new()
$rows.Add([object[]]$names)
$rows.Add(@(1, (New-XRayLinkFormula 'https://example.com/' 'link'), 'Fault', 2.5))
$rows.Add(@(2, 'text', $null, $null))
$area = Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1 -FormulaColumns @(1)
Set-XlsxStyle -Sheet $ws -R1 1 -C1 1 -R2 1 -C2 4 -Bold $true -FillColor $T.Ink -FontColor $T.White -HAlign 'center'
Set-XlsxStyle -Sheet $ws -R1 2 -C1 4 -R2 3 -C2 4 -NumFmt '#,##0.0_)'
Set-XlsxBorder -Sheet $ws -R1 1 -C1 1 -R2 3 -C2 4 -EdgeMask 8 -Style 'thin' -Color $T.Rule
Add-XlsxTable -Sheet $ws -Name 'WarmUp' -R1 $area.R1 -C1 $area.C1 -R2 $area.R2 -C2 $area.C2 -ColumnNames $names -Style 'TableStyleMedium1'
Add-XlsxConditionalFormat -Sheet $ws -Areas @([int[]]@(2, 3, 3, 3)) -Rules @([pscustomobject]@{ Operator = 3; Value = 'Fault'; Fill = $T.StatusFill['Fault']; FontColor = $T.White; Bold = $true })
Set-XlsxColumnWidth -Sheet $ws -Col 2 -Width ([math]::Max((Get-XRayFitWidth $names 10 40 3), (Get-XRayHeaderWidth 'ID')))
Set-XlsxView -Sheet $ws -SplitRow 1
Save-XlsxWorkbook -Workbook $wb -Stream ([IO.MemoryStream]::new())
if ($Part -eq 'List') { return }

# 詳細シート (図は Map の側で動かす) と Index
$list = [System.Collections.Generic.List[object]]::new()
$list.Add([pscustomobject]@{ SheetBase = 'warm-up'; Model = (New-WarmUpModel) })
[void](Export-XRayTraceWorkbook -Models $list -Buckets 40 -Region 'ap-northeast-1' -NoTraceMap -Stream ([IO.MemoryStream]::new()))
