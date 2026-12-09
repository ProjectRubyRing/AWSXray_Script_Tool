<#
.SYNOPSIS
  X-Ray コンソールの「トレース一覧」をコピー&ペーストしたテキストを整形して Excel に出力する。
.DESCRIPTION
  入力: input\tracelist\*.txt (*.tsv, *.csv も可)。ファイルが無い場合はクリップボードを使用。
        -Clipboard 指定でクリップボードを強制使用。
  列は内容から自動判別するため、コンソールの表示言語(英語/日本語)や列順が違っても動作する。
    トレースID (1-xxxxxxxx-xxxxxxxxxxxxxxxxxxxxxxxx) / ステータス (OK, Error, Fault, Throttle)
    タイムスタンプ / 経過時間(Age) / レスポンスコード(3桁) / HTTPメソッド / URL / クライアントIP /
    時間 (ms|s 付き: 1つ目=レスポンスタイム, 2つ目=Duration) / 残りは「その他」
  出力: 「トレース一覧」シート(フィルタ付きテーブル、トレース詳細画面へのリンク付き)と、
        「集計」シート(メソッド+URLパス別の件数・エラー数・応答時間)。
#>
[CmdletBinding()]
param(
    [string]$InputPath,
    [string]$OutputPath,
    [string]$Region,
    [switch]$Clipboard,
    # テスト用: Excel.Application の代わりに使うオブジェクトを返すスクリプトブロック (通常は指定しない)
    [scriptblock]$ExcelFactory,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'XRayCommon.ps1')

$inputWasExplicit = $PSBoundParameters.ContainsKey('InputPath')
$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $Region) { $Region = [string]$cfg.Region }
if (-not $InputPath) { $InputPath = Join-Path (Join-Path $root 'input') 'tracelist' }
if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_TraceList_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
$OutputPath = Resolve-ToolPath $OutputPath
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "既存の出力を上書きしません。別名を指定するか -Force を使ってください: $OutputPath" }

$IdRegex = '1-[0-9a-fA-F]{8}-[0-9a-fA-F]{24}'
$StatusRegex = '^(OK|Error|Fault|Throttle|Throttled|Pending|Partial|正常|エラー|障害|エラー率|スロットル)$'
$TimestampRegex = '\d{4}-\d{2}-\d{2}[ T]\d{1,2}:\d{2}(:\d{2})?(\.\d+)?'
$AgeRegex = '^\d+(\.\d+)?\s*(sec|secs|second|seconds|min|mins|minute|minutes|hr|hrs|hour|hours|day|days|秒|分|時間|日)(\s*ago|前)?$'
$TimeRegex = '^(\d+(\.\d+)?)\s*(ms|µs|μs|us|s)$'
$MethodRegex = '^(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)$'
$Ipv4Regex = '^\d{1,3}(\.\d{1,3}){3}$'
$Ipv6Regex = '^[0-9a-fA-F:]+:[0-9a-fA-F:]+$'

function Split-LineCells {
    param([string]$Line)
    $cells = $Line -split "`t"
    if ($cells.Count -eq 1 -and $Line -match '\S\s{2,}\S') { $cells = $Line -split '\s{2,}' }
    return $cells
}

function ConvertTo-Ms {
    param([string]$Text)
    $m = [regex]::Match($Text.Trim(), $TimeRegex)
    if (-not $m.Success) { return $null }
    $v = ConvertTo-Double $m.Groups[1].Value
    if ($null -eq $v) { return $null }
    switch ($m.Groups[3].Value) {
        's' { return $v * 1000.0 }
        'ms' { return $v }
        default { return $v / 1000.0 }
    }
}

function Read-TraceListRecords {
    param([string[]]$Lines, [string]$Source)
    $records = New-Object System.Collections.Generic.List[object]
    $cur = $null
    foreach ($line in $Lines) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $cells = @(Split-LineCells $line)
        if (@($cells | Where-Object { $_.Trim() -match ('^' + $IdRegex + '$') }).Count -gt 0) {
            $cur = [pscustomobject]@{ Cells = (New-Object System.Collections.Generic.List[string]); Source = $Source }
            $records.Add($cur)
        }
        if ($null -eq $cur) { continue }   # ヘッダ行などID出現前は読み飛ばす
        foreach ($c in $cells) {
            $t = $c.Trim()
            if ($t) { $cur.Cells.Add($t) }
        }
    }
    return $records
}

function ConvertTo-TraceEntry {
    param($Record)
    $e = [ordered]@{
        TraceId = ''; Status = ''; Timestamp = ''; Age = ''; Method = ''; Url = ''; Code = $null
        ResponseMs = $null; DurationMs = $null; ClientIp = ''; Other = ''; Source = $Record.Source
    }
    $others = New-Object System.Collections.Generic.List[string]
    $times = New-Object System.Collections.Generic.List[double]
    foreach ($cell in $Record.Cells) {
        $c = $cell
        if (-not $e.TraceId) {
            $m = [regex]::Match($c, ('^' + $IdRegex + '$'))
            if ($m.Success) {
                $e.TraceId = $m.Value.ToLowerInvariant()
                continue
            }
        }
        $mAge = [regex]::Match($c, '^(.*?)\s*\((' + $TimestampRegex + '[^)]*)\)$')
        if ($mAge.Success -and -not $e.Timestamp) {
            $e.Age = $mAge.Groups[1].Value.Trim()
            $e.Timestamp = $mAge.Groups[2].Value.Trim()
            continue
        }
        if ($c -match $StatusRegex -and -not $e.Status) { $e.Status = $c; continue }
        if ($c -match ('^' + $TimestampRegex) -and -not $e.Timestamp) { $e.Timestamp = $c; continue }
        if ($c -match $AgeRegex -and -not $e.Age) { $e.Age = $c; continue }
        $ms = ConvertTo-Ms $c
        if ($null -ne $ms -and $times.Count -lt 2) { $times.Add($ms); continue }
        if ($c -match '^[1-5]\d{2}$' -and $null -eq $e.Code) { $e.Code = [int]$c; continue }
        if ($c -match $MethodRegex -and -not $e.Method) { $e.Method = $c.ToUpperInvariant(); continue }
        if (($c -match $Ipv4Regex -or $c -match $Ipv6Regex) -and -not $e.ClientIp) { $e.ClientIp = $c; continue }
        if ($c -match '^(https?://|/)' -and -not $e.Url) { $e.Url = $c; continue }
        $others.Add($c)
    }
    if ($times.Count -ge 1) { $e.ResponseMs = $times[0] }
    if ($times.Count -ge 2) { $e.DurationMs = $times[1] }
    $e.Other = ($others -join ' ; ')
    return [pscustomobject]$e
}

# CSV / 見出し付き TSV は列名でマッピングする。位置や値の見た目では推測しない。
$TraceListHeaders = @{
    'Trace ID' = 'TraceId'; 'トレース ID' = 'TraceId'; 'トレースID' = 'TraceId'
    'Trace status' = 'Status'; 'Status' = 'Status'; 'ステータス' = 'Status'; 'トレースステータス' = 'Status'
    'Timestamp (Age)' = 'Timestamp'; 'Timestamp' = 'Timestamp'; 'タイムスタンプ' = 'Timestamp'; 'タイムスタンプ (経過時間)' = 'Timestamp'
    'Age' = 'Age'; '経過時間' = 'Age'
    'Response code' = 'Code'; 'レスポンスコード' = 'Code'; 'HTTP status code' = 'Code'
    'Response time' = 'ResponseMs'; 'レスポンスタイム' = 'ResponseMs'; '応答時間' = 'ResponseMs'
    'Response time [ms]' = 'ResponseMsNumber'; 'レスポンスタイム[ms]' = 'ResponseMsNumber'
    'Duration' = 'DurationMs'; '所要時間' = 'DurationMs'; 'Duration [ms]' = 'DurationMsNumber'; 'Duration[ms]' = 'DurationMsNumber'
    'HTTP method' = 'Method'; 'HTTPメソッド' = 'Method'; 'メソッド' = 'Method'
    'URL address' = 'Url'; 'URL' = 'Url'; 'URL アドレス' = 'Url'
    'Client IP' = 'ClientIp'; 'クライアント IP' = 'ClientIp'; 'クライアントIP' = 'ClientIp'
}

function Read-TabularTraceEntries {
    param([string]$Text, [string]$Source, [string]$Delimiter)
    if ($PSVersionTable.PSVersion.Major -le 5) { Add-Type -AssemblyName Microsoft.VisualBasic }
    $reader = [IO.StringReader]::new($Text)
    $parser = $null
    try {
        $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
        $parser.SetDelimiters($Delimiter)
        $header = $parser.ReadFields()
        $fields = @($header | ForEach-Object { $TraceListHeaders[$_.Trim()] })
        if (@($fields | Where-Object { $_ -eq 'TraceId' }).Count -ne 1) {
            throw "Trace ID 列を1つ含む見出しが必要です: $Source"
        }
        $seenFields = @{}
        foreach ($field in $fields) {
            if (-not $field) { continue }
            $key = $field -replace 'Number$'
            if ($seenFields.ContainsKey($key)) { throw "同じ意味の列が複数あります ($key): $Source" }
            $seenFields[$key] = $true
        }
        $invalid = 0
        while (-not $parser.EndOfData) {
            $values = $parser.ReadFields()
            if ($values.Count -ne $header.Count) { $invalid++; continue }
            $e = ConvertTo-TraceEntry ([pscustomobject]@{ Source = $Source; Cells = @() })
            $other = New-Object 'System.Collections.Generic.List[string]'
            for ($i = 0; $i -lt $values.Count; $i++) {
                $v = $values[$i]
                if (-not $v) { continue }
                switch ($fields[$i]) {
                    'TraceId' { if ($v -match ('^' + $IdRegex + '$')) { $e.TraceId = $v.ToLowerInvariant() } }
                    'Code' { if ($v -match '^[1-5]\d{2}$') { $e.Code = [int]$v } }
                    'Method' { $e.Method = $v.ToUpperInvariant() }
                    'ResponseMs' { $e.ResponseMs = ConvertTo-Ms $v }
                    'DurationMs' { $e.DurationMs = ConvertTo-Ms $v }
                    'ResponseMsNumber' { $e.ResponseMs = ConvertTo-Double $v }
                    'DurationMsNumber' { $e.DurationMs = ConvertTo-Double $v }
                    'Timestamp' {
                        $m = [regex]::Match($v, '^(.*?)\s*\((' + $TimestampRegex + '[^)]*)\)$')
                        if ($m.Success) {
                            $e.Timestamp = $m.Groups[2].Value.Trim()
                            if (-not $e.Age) { $e.Age = $m.Groups[1].Value.Trim() }
                        } else { $e.Timestamp = $v }
                    }
                    default {
                        if ($fields[$i]) { $e.($fields[$i]) = $v }
                        else { $other.Add($v) }
                    }
                }
            }
            if (-not $e.TraceId) { $invalid++; continue }
            $e.Other = $other -join ' ; '
            $e
        }
        if ($invalid -gt 0) { Write-Warning "$Source : 列数または Trace ID が不正な $invalid 行を除外しました。" }
    } finally {
        if ($null -ne $parser) { $parser.Dispose() }
        $reader.Dispose()
    }
}

function Read-TraceListEntries {
    param([string]$Text, [string]$Source, [switch]$Csv)
    if ($Csv) { Read-TabularTraceEntries -Text $Text -Source $Source -Delimiter ','; return }
    $lines = $Text -split "\r?\n"
    $first = $lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 1
    if ($first -and $first.Contains("`t")) {
        foreach ($label in ($first -split "`t")) {
            if ($TraceListHeaders[$label.Trim().Trim('"')] -eq 'TraceId') {
                Read-TabularTraceEntries -Text $Text -Source $Source -Delimiter "`t"
                return
            }
        }
    }
    foreach ($r in (Read-TraceListRecords -Lines $lines -Source $Source)) { ConvertTo-TraceEntry $r }
}

function Get-UrlKey {
    param([string]$Url)
    if (-not $Url) { return '(URLなし)' }
    $u = $Url
    $q = $u.IndexOf('?')
    if ($q -ge 0) { $u = $u.Substring(0, $q) }
    return $u
}

# ================================================================ 入力
$useClipboard = [bool]$Clipboard
$fileList = @()
if (-not $useClipboard) {
    if (Test-Path -LiteralPath $InputPath -PathType Container) {
        $fileList = @(Get-ChildItem -LiteralPath $InputPath -File | Where-Object { $_.Extension -in '.txt', '.tsv', '.csv' } | Sort-Object Name)
    } elseif (Test-Path -LiteralPath $InputPath -PathType Leaf) {
        $fileList = @(Get-Item -LiteralPath $InputPath)
    }
    if ($fileList.Count -eq 0) {
        if ($inputWasExplicit) { throw "指定した入力に対象ファイルがありません: $InputPath" }
        $useClipboard = $true
    }
}

$parsedEntries = if ($useClipboard) {
    $text = Get-Clipboard -Raw
    if ([string]::IsNullOrWhiteSpace($text)) {
        Write-Host "入力がありません。$InputPath にトレース一覧を貼り付けた .txt を置くか、一覧をコピーしてください。" -ForegroundColor Yellow
        exit 1
    }
    Write-Host '入力: クリップボード'
    Read-TraceListEntries -Text $text -Source '(clipboard)'
} else {
    foreach ($f in $fileList) {
        Write-Host ("入力: {0}" -f $f.FullName)
        $t = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
        Read-TraceListEntries -Text $t -Source $f.Name -Csv:($f.Extension -eq '.csv')
    }
}
if (@($parsedEntries).Count -eq 0) {
    Write-Host 'トレースID (1-xxxxxxxx-xxxxxxxxxxxxxxxxxxxxxxxx) を持つ行が見つかりませんでした。' -ForegroundColor Red
    exit 2
}

$entries = New-Object System.Collections.Generic.List[object]
$seen = @{}
$dups = 0
foreach ($e in $parsedEntries) {
    if (-not $e.TraceId) { continue }
    if ($seen.ContainsKey($e.TraceId)) { $dups++; continue }
    $seen[$e.TraceId] = $true
    $entries.Add($e)
}
Write-Host ("トレース: {0} 件 (重複除外 {1} 件)" -f $entries.Count, $dups)

# ================================================================ 集計
$groups = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
foreach ($e in $entries) {
    $key = '{0} {1}' -f $e.Method, (Get-UrlKey $e.Url)
    if (-not $groups.ContainsKey($key)) { $groups[$key] = New-Object System.Collections.Generic.List[object] }
    $groups[$key].Add($e)
}
$summaryRows = New-Object System.Collections.Generic.List[object]
$summaryRows.Add(@('メソッド + URL(クエリ除く)', '件数', 'Fault', 'Error', 'Throttle', '平均応答[ms]', '最小[ms]', 'P95[ms]', '最大[ms]'))
foreach ($k in ($groups.Keys | Sort-Object { - $groups[$_].Count }, { $_ })) {
    $g = $groups[$k].ToArray()
    $rt = @($g | Where-Object { $null -ne $_.ResponseMs } | ForEach-Object { [double]$_.ResponseMs } | Sort-Object)
    $avg = $null; $min = $null; $max = $null; $p95 = $null
    if ($rt.Count -gt 0) {
        $avg = [math]::Round((($rt | Measure-Object -Average).Average), 1)
        $min = $rt[0]; $max = $rt[$rt.Count - 1]
        $p95 = $rt[[math]::Min($rt.Count - 1, [int][math]::Ceiling(0.95 * $rt.Count) - 1)]
    }
    $summaryRows.Add(@($k, $g.Count,
            @($g | Where-Object { $_.Status -match '^(Fault|障害)$' }).Count,
            @($g | Where-Object { $_.Status -match '^(Error|エラー)$' }).Count,
            @($g | Where-Object { $_.Status -match '^(Throttle|Throttled|スロットル)$' }).Count,
            $avg, $min, $p95, $max))
}

# ================================================================ Excel 出力
$outDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$T = Get-XRayTheme
$xl = $null; $wb = $null
try {
    if ($ExcelFactory) { $xl = & $ExcelFactory } else { $xl = New-ExcelApplication }
    $xl.SheetsInNewWorkbook = 2
    $wb = $xl.Workbooks.Add()
    Set-XRayWorkbookFont $wb $T
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'トレース一覧'

    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add(@('No', 'トレースID', 'ステータス', 'タイムスタンプ', '経過(Age)', 'メソッド', 'URL', 'レスポンスコード', 'レスポンスタイム[ms]', 'Duration[ms]', 'クライアントIP', 'その他', 'ソース'))
    $no = 1
    foreach ($e in $entries) {
        $rows.Add(@($no, $e.TraceId, $e.Status, (ConvertTo-CellText $e.Timestamp), (ConvertTo-CellText $e.Age), $e.Method, (ConvertTo-CellText $e.Url),
                $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, (ConvertTo-CellText $e.Other), (ConvertTo-CellText $e.Source)))
        $no++
    }
    # 見出し行を除いて列の種類を判定する (数値列は数値のまま書き込み、並べ替え・集計できるようにする)
    $rng = Write-Rows -Ws $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1
    $last = $rows.Count
    $ws.Range($ws.Cells.Item(2, 9), $ws.Cells.Item($last, 10)).NumberFormat = '#,##0.0'
    $ws.Range($ws.Cells.Item(2, 8), $ws.Cells.Item($last, 8)).NumberFormat = '0'
    $lo = $ws.ListObjects.Add(1, $rng, [System.Reflection.Missing]::Value, 1)
    $lo.Name = 'TraceList'
    $lo.TableStyle = 'TableStyleMedium1'   # モノトーン (黒の見出し + 淡いグレーの縞)

    # コンソールのトレース詳細へのリンク
    $base = 'https://{0}.console.aws.amazon.com/cloudwatch/home?region={0}#xray:traces/' -f $Region
    for ($i = 0; $i -lt $entries.Count; $i++) {
        $cell = $ws.Cells.Item($i + 2, 2)
        [void]$ws.Hyperlinks.Add($cell, ($base + $entries[$i].TraceId), '', 'X-Rayトレース詳細を開く', [string]$entries[$i].TraceId)
    }

    # 条件付き書式 (ステータス / レスポンスコード)。英語・日本語どちらの表記でも色を付ける
    $statusRng = $ws.Range($ws.Cells.Item(2, 3), $ws.Cells.Item($last, 3))
    $pairs = @(
        @('Fault', 'Fault'), @('障害', 'Fault'),
        @('Error', 'Error'), @('エラー', 'Error'),
        @('Throttle', 'Throttle'), @('Throttled', 'Throttle'), @('スロットル', 'Throttle')
    )
    foreach ($p in $pairs) {
        [void](Add-XRayValueFormat -Range $statusRng -Value $p[0] -Fill $T.StatusFill[$p[1]] -FontColor $T.White -Bold)
    }
    $statusRng.HorizontalAlignment = -4108
    $codeRng = $ws.Range($ws.Cells.Item(2, 8), $ws.Cells.Item($last, 8))
    [void](Add-XRayValueFormat -Range $codeRng -Value 500 -Operator 7 -Fill $null -FontColor $T.StatusFill['Fault'] -Bold)   # 7 = xlGreaterEqual
    $codeRng.HorizontalAlignment = -4108

    $w = @(6, 38, 11, 22, 12, 10, 60, 16, 20, 14, 18, 30, 28)
    for ($c = 0; $c -lt $w.Count; $c++) { $ws.Columns.Item($c + 1).ColumnWidth = [double]$w[$c] }
    Set-XRaySheetView -Workbook $wb -Ws $ws -SplitRow 1

    # 集計シート
    $ws2 = $wb.Worksheets.Item(2)
    $ws2.Name = '集計'
    $rng2 = Write-Rows -Ws $ws2 -Row 1 -Col 1 -Rows $summaryRows -AsText -HeaderRows 1
    $n2 = $summaryRows.Count
    if ($n2 -ge 2) { $ws2.Range($ws2.Cells.Item(2, 6), $ws2.Cells.Item($n2, 9)).NumberFormat = '#,##0.0' }
    $lo2 = $ws2.ListObjects.Add(1, $rng2, [System.Reflection.Missing]::Value, 1)
    $lo2.Name = 'TraceSummary'
    $lo2.TableStyle = 'TableStyleMedium1'
    if ($n2 -ge 2) {
        $errCols = $ws2.Range($ws2.Cells.Item(2, 3), $ws2.Cells.Item($n2, 5))
        [void](Add-XRayValueFormat -Range $errCols -Value 0 -Operator 5 -Fill $null -FontColor $T.StatusFill['Fault'] -Bold)   # 5 = xlGreater
    }
    $w2 = @(70, 8, 8, 8, 10, 14, 10, 10, 10)
    for ($c = 0; $c -lt $w2.Count; $c++) { $ws2.Columns.Item($c + 1).ColumnWidth = [double]$w2[$c] }
    Set-XRaySheetView -Workbook $wb -Ws $ws2 -SplitRow 1

    $ws.Activate()
    $wb.SaveAs($OutputPath, 51)
    Write-Host ''
    Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
    Write-Host ('次の手順: 気になるトレースIDのリンクを開き、Raw data をコピー → 1_SaveRawJsonFromClipboard.bat → 2_ConvertJsonToExcel.bat')
} finally {
    Close-ExcelApplication -Excel $xl -Workbook $wb
}
