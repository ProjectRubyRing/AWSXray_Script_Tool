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
# 位置指定の引数はすべて -InputPath (ドラッグ＆ドロップしたファイル・フォルダ) として受け取る
[CmdletBinding(PositionalBinding = $false)]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)][string[]]$InputPath,
    [string]$OutputPath,
    [string]$Region,
    [switch]$Clipboard,
    # テスト用: Excel.Application の代わりに使うオブジェクトを返すスクリプトブロック (通常は指定しない)
    [scriptblock]$ExcelFactory,
    [switch]$Force,
    [ValidateSet('InputOrder', 'ResponseTime', 'Duration')][string]$SortBy,
    [switch]$NoOpen
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'XRayCommon.ps1')

$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $PSBoundParameters.ContainsKey('SortBy')) { $SortBy = [string]$cfg.TraceListSortBy }
if ($SortBy -notin @('InputOrder', 'ResponseTime', 'Duration')) { throw 'TraceListSortBy は InputOrder、ResponseTime、Duration のいずれかを指定してください。' }
if (-not $Region) { $Region = [string]$cfg.Region }
$Region = $Region.Trim()
if (-not $script:RegionRx.IsMatch($Region)) { throw "AWS リージョン名が不正です: $Region" }
$InputPath = @($InputPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim().Trim('"') })
$inputWasExplicit = $InputPath.Count -gt 0
if (-not $inputWasExplicit) { $InputPath = @(Join-Path (Join-Path $root 'input') 'tracelist') }
if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_TraceList_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
$OutputPath = Resolve-ToolPath $OutputPath
if (-not $ExcelFactory -and [IO.Path]::GetExtension($OutputPath) -ne '.xlsx') { throw '出力には .xlsx ファイルを指定してください。' }
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "既存の出力を上書きしません。別名を指定するか -Force を使ってください: $OutputPath" }

# トレース ID の判定 ($IdRegex / $EllipsisChars / Get-TraceIdKind) と Split-LineCells は XRayCommon.ps1 にある (クリップボード取り込みと共用)
# 「エラー率」はステータス値ではない (サービスマップの指標名)。見出しなしの行でステータス欄を先に埋めない。
$StatusRegex = '^(OK|Error|Fault|Throttle|Throttled|Pending|Partial|正常|エラー|障害|スロットル)$'
$TimestampRegex = '\d{4}-\d{2}-\d{2}[ T]\d{1,2}:\d{2}(:\d{2})?(\.\d+)?'
$AgeRegex = '^\d+(\.\d+)?\s*(sec|secs|second|seconds|min|mins|minute|minutes|hr|hrs|hour|hours|day|days|秒|分|時間|日)(\s*ago|前)?$'
$TimeRegex = '^(?:<\s*)?(\d{1,3}(?:,\d{3})*|\d+)(\.\d+)?\s*(ms|µs|μs|us|s|sec|secs|min|mins)$'
$MethodRegex = '^(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)$'

function Test-IpAddress {
    # IPv4 / IPv6 を厳密に判定する。時刻表記 (20:50:35) や単一整数を IP と誤認しないようにする。
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $false }
    $t = $Text.Trim()
    if (-not ($t.Contains('.') -or $t.Contains(':'))) { return $false }
    if ($t.Contains('.') -and -not $t.Contains(':') -and ($t -notmatch '^\d{1,3}(\.\d{1,3}){3}$')) { return $false }
    if ($t.Contains(':') -and -not $t.Contains('.')) {
        # 時刻 (HH:MM:SS) はコロン区切り3要素のため、IPv6 はコロン3つ以上または '::' を必須にする
        $colonCount = ($t.Length - $t.Replace(':', '').Length)
        if ($colonCount -lt 3 -and -not $t.Contains('::')) { return $false }
    }
    $ip = $null
    return [System.Net.IPAddress]::TryParse($t, [ref]$ip)
}

# 性能: 行・セルごとに使う正規表現は一度だけ作る
$TimeRx = [regex]::new($TimeRegex, 'IgnoreCase, CultureInvariant')
$TimestampInCellRx = [regex]::new('^(.*?)\s*\((' + $TimestampRegex + '[^)]*)\)$')

function ConvertTo-Ms {
    param([string]$Text)
    $m = $TimeRx.Match($Text.Trim())
    if (-not $m.Success) { return $null }
    # ConvertTo-Double と同じ解釈 (InvariantCulture)。関数を呼ばずに直接変換する (性能)
    $v = 0.0
    if (-not [double]::TryParse($m.Groups[1].Value.Replace(',', '') + $m.Groups[2].Value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $null }
    if ([double]::IsNaN($v) -or [double]::IsInfinity($v) -or $v -lt 0 -or $v -gt ([double]::MaxValue / 60000.0)) { return $null }
    $unit = $m.Groups[3].Value.ToLowerInvariant()
    if ($unit -eq 'ms') { return $v }
    if ($unit -eq 's' -or $unit -eq 'sec' -or $unit -eq 'secs') { return $v * 1000.0 }
    if ($unit -eq 'min' -or $unit -eq 'mins') { return $v * 60000.0 }
    return $v / 1000.0   # µs / μs / us
}

function Read-TraceListRecords {
    param([string[]]$Lines, [string]$Source)
    $records = [System.Collections.Generic.List[object]]::new()
    $cur = $null
    foreach ($line in $Lines) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $cells = @(Split-LineCells $line)
        # 性能: 行ごとのパイプライン (Where-Object) は起動コストが大きいため foreach で最初の一致だけを探す
        $hasId = $false
        foreach ($cellText in $cells) { if ($null -ne (Get-TraceIdKind $cellText)) { $hasId = $true; break } }
        if ($hasId) {
            $cur = [pscustomobject]@{ Cells = ([System.Collections.Generic.List[string]]::new()); Source = $Source }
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

function New-TraceEntry {
    # 一覧の 1 行 (空の値で初期化)
    param([string]$Source)
    return [pscustomobject]@{
        TraceId = ''; Status = ''; Timestamp = ''; Age = ''; Method = ''; Url = ''; Code = $null
        ResponseMs = $null; DurationMs = $null; ClientIp = ''; Other = ''; Source = $Source
        IdAbbreviated = $false; IdNote = ''; ResolvedId = ''
    }
}

$TimestampStartRx = [regex]::new('^' + $TimestampRegex, 'IgnoreCase, CultureInvariant')   # -match と同じく大文字小文字を区別しない

function ConvertTo-TraceEntry {
    param($Record)
    $e = [ordered]@{
        TraceId = ''; Status = ''; Timestamp = ''; Age = ''; Method = ''; Url = ''; Code = $null
        ResponseMs = $null; DurationMs = $null; ClientIp = ''; Other = ''; Source = $Record.Source
        IdAbbreviated = $false; IdNote = ''; ResolvedId = ''
    }
    $others = [System.Collections.Generic.List[string]]::new()
    $times = [System.Collections.Generic.List[double]]::new()
    # 単位が Age と時間の両方に該当する値は、コードより前にあり後続の時間値が2個以上ある場合だけ Age と推定する。
    $remainingTimes = 0
    $cellTimes = [object[]]::new($Record.Cells.Count)
    for ($i = 0; $i -lt $Record.Cells.Count; $i++) {
        $cellTimes[$i] = ConvertTo-Ms $Record.Cells[$i]
        if ($null -ne $cellTimes[$i]) { $remainingTimes++ }
    }
    for ($i = 0; $i -lt $Record.Cells.Count; $i++) {
        $c = $Record.Cells[$i]
        if (-not $e.TraceId) {
            $kind = Get-TraceIdKind $c
            if ($kind -eq 'full') {
                $e.TraceId = $c.Trim().ToLowerInvariant()
                continue
            }
            if ($kind -eq 'abbreviated') {
                # 表示された省略表記をそのまま残す (完全な ID は分からないので作り出さない)
                $e.TraceId = $c.Trim()
                $e.IdAbbreviated = $true
                continue
            }
        }
        $mAge = $TimestampInCellRx.Match($c)
        if ($mAge.Success -and -not $e.Timestamp) {
            $e.Age = $mAge.Groups[1].Value.Trim()
            $e.Timestamp = $mAge.Groups[2].Value.Trim()
            continue
        }
        if ($c -match $StatusRegex -and -not $e.Status) { $e.Status = $c; continue }
        if (-not $e.Timestamp -and $TimestampStartRx.IsMatch($c)) { $e.Timestamp = $c; continue }
        $ms = $cellTimes[$i]
        if ($null -ne $ms) { $remainingTimes-- }
        if ($c -match $AgeRegex -and -not $e.Age -and ($null -eq $ms -or ($null -eq $e.Code -and $remainingTimes -ge 2))) { $e.Age = $c; continue }
        if ($null -ne $ms -and $times.Count -lt 2) {
            $times.Add($ms)
            if ($c -match '^<') { $others.Add(('時間{0}: {1} (上限値で集計)' -f $times.Count, $c)) }
            continue
        }
        if ($c -match '^[1-5]\d{2}$' -and $null -eq $e.Code) { $e.Code = [int]$c; continue }
        if ($c -match $MethodRegex -and -not $e.Method) { $e.Method = $c.ToUpperInvariant(); continue }
        if ((Test-IpAddress $c) -and -not $e.ClientIp) { $e.ClientIp = $c; continue }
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
    'Trace ID' = 'TraceId'; 'トレース ID' = 'TraceId'; 'トレースID' = 'TraceId'; 'ID' = 'TraceId'
    'Trace status' = 'Status'; 'Status' = 'Status'; 'ステータス' = 'Status'; 'トレースステータス' = 'Status'
    'Timestamp (Age)' = 'Timestamp'; 'Timestamp' = 'Timestamp'; 'タイムスタンプ' = 'Timestamp'; 'タイムスタンプ (経過時間)' = 'Timestamp'
    'Age' = 'Age'; '経過時間' = 'Age'
    'Response code' = 'Code'; 'レスポンスコード' = 'Code'; 'HTTP status code' = 'Code'
    'Response time' = 'ResponseMs'; 'レスポンスタイム' = 'ResponseMs'; '応答時間' = 'ResponseMs'
    'Response time [ms]' = 'ResponseMsNumber'; 'レスポンスタイム[ms]' = 'ResponseMsNumber'
    'Duration' = 'DurationMs'; '所要時間' = 'DurationMs'; 'Duration [ms]' = 'DurationMsNumber'; 'Duration[ms]' = 'DurationMsNumber'
    'HTTP method' = 'Method'; 'HTTPメソッド' = 'Method'; 'HTTP メソッド' = 'Method'; 'メソッド' = 'Method'
    'URL address' = 'Url'; 'URL' = 'Url'; 'URL アドレス' = 'Url'
    'Client IP' = 'ClientIp'; 'クライアント IP' = 'ClientIp'; 'クライアントIP' = 'ClientIp'
}

$script:TraceListInvalidRows = 0

function ConvertTo-TraceListMsNumber {
    param([string]$Text)
    if ($Text -match '^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$') {
        $num = ConvertTo-Double ($Text -replace ',', '')
        if ($null -ne $num -and $num -ge 0) { return $num }
    }
    return ConvertTo-Ms $Text
}

function Read-TabularTraceEntries {
    param([string]$Text, [string]$Source, [string]$Delimiter)
    if ($PSVersionTable.PSVersion.Major -le 5) { Add-Type -AssemblyName Microsoft.VisualBasic }
    $reader = [IO.StringReader]::new($Text)
    $parser = $null
    try {
        $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
        $parser.SetDelimiters($Delimiter)
        # 先頭の空行をスキップして見出し行を取得する
        $header = $null
        while (-not $parser.EndOfData) {
            $cand = $parser.ReadFields()
            if ($null -ne $cand -and @($cand | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -gt 0) {
                $header = $cand
                break
            }
        }
        if ($null -eq $header) { throw "見出し行が見つかりません: $Source" }
        # 既知でない列も空のプレースホルダーを保持し、後続列の位置をずらさない。
        $fields = @($header | ForEach-Object { [string]$TraceListHeaders[$_.Trim()] })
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
        $idColumn = [array]::IndexOf($fields, 'TraceId')
        # 列ごとの判定は行ごとに繰り返さず、先に決めておく (性能): 'Number' を除いた意味 / 数値の検証対象か / 上限表記 (< 1 ms) の対象か
        $baseFields = [string[]]::new($fields.Count); $checked = [bool[]]::new($fields.Count); $isTime = [bool[]]::new($fields.Count)
        for ($i = 0; $i -lt $fields.Count; $i++) {
            $baseFields[$i] = $fields[$i] -replace 'Number$'
            $isTime[$i] = $baseFields[$i] -eq 'ResponseMs' -or $baseFields[$i] -eq 'DurationMs'
            $checked[$i] = $isTime[$i] -or $baseFields[$i] -eq 'Code'
        }
        while (-not $parser.EndOfData) {
            try { $values = $parser.ReadFields() }
            catch [Microsoft.VisualBasic.FileIO.MalformedLineException] { $invalid++; continue }
            if ($null -eq $values) { continue }
            $blank = $true
            foreach ($v in $values) { if (-not [string]::IsNullOrWhiteSpace($v)) { $blank = $false; break } }
            if ($blank) { continue }
            # 区切り文字の無い 1 項目だけの行 (ページごとに一緒にコピーされた表のタイトルなど) はデータではないので読み飛ばす
            if ($values.Count -eq 1 -and $header.Count -gt 1 -and $null -eq (Get-TraceIdKind $values[0])) { continue }
            if ($values.Count -ne $header.Count) { $invalid++; continue }
            # 複数ページを追記したファイルには途中にも同じ見出しが入る。
            if ($values[$idColumn] -eq $header[$idColumn] -and [Collections.StructuralComparisons]::StructuralEqualityComparer.Equals($values, $header)) { continue }
            $e = New-TraceEntry $Source
            $other = [System.Collections.Generic.List[string]]::new()
            for ($i = 0; $i -lt $values.Count; $i++) {
                $v = $values[$i].Trim()
                if (-not $v) { continue }
                switch ($fields[$i]) {
                    'TraceId' {
                        $kind = Get-TraceIdKind $v
                        if ($kind -eq 'full') { $e.TraceId = $v.Trim().ToLowerInvariant() }
                        elseif ($kind -eq 'abbreviated') { $e.TraceId = $v.Trim(); $e.IdAbbreviated = $true }
                    }
                    'Code' { if ($v -match '^[1-5]\d{2}$') { $e.Code = [int]$v } }
                    'Method' { $e.Method = $v.ToUpperInvariant() }
                    'ResponseMs' { $e.ResponseMs = ConvertTo-Ms $v }
                    'DurationMs' { $e.DurationMs = ConvertTo-Ms $v }
                    'ResponseMsNumber' { $e.ResponseMs = ConvertTo-TraceListMsNumber $v }
                    'DurationMsNumber' { $e.DurationMs = ConvertTo-TraceListMsNumber $v }
                    'Timestamp' {
                        $m = $TimestampInCellRx.Match($v)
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
                if ($checked[$i] -and $null -eq $e.($baseFields[$i])) {
                    $other.Add(('不正な {0}: {1}' -f $header[$i], $v))
                    $script:TraceListInvalidRows++
                    Write-Warning ('{0}: 不正な {1} を欠測値として扱います。' -f $Source, $header[$i])
                } elseif ($isTime[$i] -and $v.StartsWith('<', [StringComparison]::Ordinal)) {
                    $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                }
            }
            if (-not $e.TraceId) { $invalid++; continue }
            $e.Other = $other -join ' ; '
            $e
        }
        $script:TraceListInvalidRows += $invalid
        if ($invalid -gt 0) { Write-Warning "$Source : 引用符・列数・Trace ID のいずれかが不正な $invalid 行を除外しました。" }
    } finally {
        if ($null -ne $parser) { $parser.Dispose() }
        $reader.Dispose()
    }
}

function Find-TraceListHeader {
    # 見出し行 (Trace ID 列を含む、区切り文字のある行) を探す。戻り値: @(行の位置, 区切り文字) / 見つからなければ $null
    # 表の上に一緒にコピーされたタイトル行 (例: "トレース (1,000+)") やフィルタ式の行は読み飛ばす。
    # 最初のデータ行 (トレース ID のセルがある行) より後は探さない (見出しなしの一覧の推測処理を変えない)。
    param([string[]]$Lines, [string[]]$Delimiters)
    $limit = [math]::Min($Lines.Count, 50)
    for ($i = 0; $i -lt $limit; $i++) {
        $line = $Lines[$i]
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        foreach ($delimiter in $Delimiters) {
            if (-not $line.Contains($delimiter)) { continue }
            foreach ($label in $line.Split([char]$delimiter)) {
                if ($TraceListHeaders[$label.Trim().Trim('"')] -eq 'TraceId') { return , @($i, $delimiter) }
            }
        }
        $cells = @(Split-LineCells $line)
        if ($cells.Count -eq 1 -and $line.Contains(',')) { $cells = $line -split ',' }
        foreach ($cell in $cells) { if ($null -ne (Get-TraceIdKind ($cell.Trim().Trim('"')))) { return $null } }
    }
    return $null
}

function Read-TraceListEntries {
    param([string]$Text, [string]$Source, [switch]$Csv)
    $lines = $Text -split "\r?\n"
    # クリップボード経由で .txt に保存された CSV も、見出しがあれば列名で読む。.csv はカンマ区切りだけ
    $delimiters = @("`t", ',')
    if ($Csv) { $delimiters = @(',') }
    $found = Find-TraceListHeader -Lines $lines -Delimiters $delimiters
    if ($null -ne $found) {
        $body = $Text
        if ($found[0] -gt 0) { $body = $lines[$found[0]..($lines.Count - 1)] -join "`n" }
        Read-TabularTraceEntries -Text $body -Source $Source -Delimiter $found[1]
        return
    }
    # .csv は見出し必須 (見出しが無い場合は Read-TabularTraceEntries が理由を示して失敗する)
    if ($Csv) { Read-TabularTraceEntries -Text $Text -Source $Source -Delimiter ','; return }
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
$failedFiles = 0
if (-not $useClipboard) {
    # 複数のファイル・フォルダを受け付ける (bat へのドラッグ＆ドロップ)。フォルダは直下の *.txt / *.tsv / *.csv
    $fileList = @(foreach ($ip in $InputPath) {
            if (Test-Path -LiteralPath $ip -PathType Container) {
                Get-ChildItem -LiteralPath $ip -File | Where-Object { $_.Extension -in '.txt', '.tsv', '.csv' } | Sort-Object Name
            } elseif (Test-Path -LiteralPath $ip -PathType Leaf) {
                Get-Item -LiteralPath $ip
            } elseif ($inputWasExplicit) {
                $failedFiles++
                Write-Warning "見つかりません: $ip"
            }
        })
    if ($fileList.Count -eq 0) {
        if ($inputWasExplicit) { throw ("指定した入力に対象ファイルがありません: {0}" -f ($InputPath -join ', ')) }
        # input\ は Git の管理対象外のため、取得直後は既定の input\tracelist が無い。次回から .txt を置けるよう作っておく。
        if (-not (Test-Path -LiteralPath $InputPath[0])) { New-Item -ItemType Directory -Path $InputPath[0] -Force | Out-Null }
        $useClipboard = $true
    }
}

$rawJsonInputs = 0
$parsedEntries = if ($useClipboard) {
    $text = Get-Clipboard -Raw
    if ([string]::IsNullOrWhiteSpace($text)) {
        Write-Host "入力がありません。$InputPath にトレース一覧を貼り付けた .txt を置くか、一覧をコピーしてください。" -ForegroundColor Yellow
        exit 1
    }
    Write-Host '入力: クリップボード'
    if ((Get-ClipboardContentKind $text) -eq 'json') { $rawJsonInputs++ }
    else { Read-TraceListEntries -Text $text -Source '(clipboard)' }
} else {
    foreach ($f in $fileList) {
        Write-Host ("入力: {0}" -f $f.FullName)
        try {
            $t = Read-ToolTextFile -Path $f.FullName
            if ((Get-ClipboardContentKind $t) -eq 'json') {
                $rawJsonInputs++
                $failedFiles++
                Write-Warning ('{0} は Raw data (JSON) のようです。input\json に置いて 2_ConvertJsonToExcel.bat で変換してください。' -f $f.Name)
                continue
            }
            $fileEntries = Read-TraceListEntries -Text $t -Source $f.Name -Csv:($f.Extension -eq '.csv')
            if ($null -eq $fileEntries) {
                $failedFiles++
                Write-Warning ('{0} に有効な行がありません。トレース ID を含む範囲をコピーしてください。' -f $f.Name)
                continue
            }
            $fileEntries
        } catch {
            $failedFiles++
            Write-Warning ('{0} の読み込みを続行できません: {1}' -f $f.Name, $_.Exception.Message)
        }
    }
}

$entries = [System.Collections.Generic.List[object]]::new()
$seen = @{}
$dups = 0
foreach ($e in $parsedEntries) {
    if (-not $e.TraceId) { continue }
    if (-not $e.IdAbbreviated) {
        if ($seen.ContainsKey($e.TraceId)) { $dups++; continue }
        $seen[$e.TraceId] = $true
    }
    $entries.Add($e)
}
if ($entries.Count -eq 0) {
    Write-Host '有効なトレース ID を持つ行が見つかりませんでした。' -ForegroundColor Red
    if ($rawJsonInputs -gt 0) {
        # よくある取り違え: トレース詳細の Raw data (JSON) を一覧として渡した
        Write-Host '入力はトレース詳細の Raw data (JSON) のようです。1_SaveRawJsonFromClipboard.bat で保存し、2_ConvertJsonToExcel.bat で Excel にしてください。' -ForegroundColor Yellow
    } else {
        Write-Host 'X-Ray コンソールの「トレース」一覧で、トレース ID の列を含めて表の行を選択してコピーしてください。' -ForegroundColor Yellow
    }
    exit 2
}
Write-Host ("トレース: {0} 件 (完全な ID の重複除外 {1} 件)" -f $entries.Count, $dups)

# ================================================================ 省略表記のトレース ID
# 表示された省略表記はそのまま残し、「ID表記」列に省略であることと、一意に対応する完全な ID が見つかったかを書く。
# 候補は同じ一覧と、保存済み Raw data が表すトレース。任意のファイル名や metadata の参照先 ID は根拠にならない。
$abbrevCount = @($entries | Where-Object { $_.IdAbbreviated }).Count
if ($abbrevCount -gt 0) {
    $known = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $entries) {
        if (-not $e.IdAbbreviated -and $e.TraceId -match ('^' + $IdRegex + '$')) { $known[$e.TraceId.ToLowerInvariant()] = '同じ一覧' }
    }
    $jsonDir = Join-Path (Join-Path $root 'input') 'json'
    if (Test-Path -LiteralPath $jsonDir -PathType Container) {
        foreach ($jf in (Get-ChildItem -LiteralPath $jsonDir -File -ErrorAction Continue)) {
            if ($jf.Extension -notin @('.json', '.txt')) { continue }
            if ($jf.Length -gt 50MB) { Write-Warning ("ID 照合を省略しました (50 MB 超): {0}" -f $jf.Name); continue }
            try {
                $traces = Get-TraceObjects (ConvertFrom-JsonText (Read-ToolTextFile -Path $jf.FullName))
            } catch { Write-Warning ("ID を読み取れません: {0}" -f $jf.Name); continue }
            foreach ($trace in $traces) {
                if ($trace.Error -or $trace.Docs.Count -eq 0) { continue }
                try { $id = Get-XRayTraceIdFast -TraceInfo $trace }
                catch { Write-Warning ("ID の整合性を確認できません: {0}" -f $jf.Name); continue }
                if ($id -match ('^' + $IdRegex + '$') -and -not $known.ContainsKey($id)) {
                    $known[$id.ToLowerInvariant()] = 'input\json'
                }
            }
        }
    }
    # 同じ列幅では見える先頭・末尾の長さが共通。長さの組ごとに既知 ID を一度だけ走査する。
    # Get-TraceIdKind で検証済みの表記だけを照合し、同じ表記の別行は出力時に残す。
    $patterns = @{}
    $lookups = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $entries) {
        if (-not $e.IdAbbreviated) { continue }
        $parts = $script:EllipsisRx.Split($e.TraceId)
        $left = $parts[0].Length; $right = $parts[1].Length
        $patterns["$left-$right"] = @($left, $right)
        $lookups[($parts -join '...')] = [pscustomobject]@{ Hits = 0; Id = '' }
    }
    foreach ($pattern in $patterns.Values) {
        $left = $pattern[0]; $right = $pattern[1]
        foreach ($candidate in $known.Keys) {
            $key = $candidate.Substring(0, $left) + '...' + $candidate.Substring($candidate.Length - $right)
            $hit = $lookups[$key]
            if ($null -ne $hit) { $hit.Hits++; $hit.Id = $candidate }
        }
    }
    foreach ($e in $entries) {
        if (-not $e.IdAbbreviated) { continue }
        $hit = $lookups[$script:EllipsisRx.Replace($e.TraceId, '...')]
        if ($hit.Hits -eq 1) {
            $e.ResolvedId = $hit.Id
            $e.IdNote = ('省略表記 (完全な ID: {0} — {1} の ID と一意に一致。リンクはこの ID で作成)' -f $hit.Id, $known[$hit.Id])
        } elseif ($hit.Hits -gt 1) {
            $e.IdNote = ('省略表記 (完全な ID は不明: 一致する候補が {0} 件。リンクなし)' -f $hit.Hits)
        } else {
            $e.IdNote = '省略表記 (完全な ID は不明。リンクなし)'
        }
    }
    Write-Host ("省略表記のトレース ID: {0} 件 (表示のまま出力します。リンクは、完全な ID と一意に一致した場合だけ付けます)" -f $abbrevCount) -ForegroundColor Yellow
}

# ================================================================ 集計
$groups = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
foreach ($e in $entries) {
    $key = ('{0} {1}' -f $e.Method, (Get-UrlKey $e.Url)).Trim()
    if (-not $groups.ContainsKey($key)) {
        $groups[$key] = [pscustomobject]@{
            Count = 0; Fault = 0; Error = 0; Throttle = 0
            Times = [System.Collections.Generic.List[double]]::new()
            Sum = 0.0
        }
    }
    $g = $groups[$key]
    $g.Count++
    switch -Regex ($e.Status) {
        '^(Fault|障害)$' { $g.Fault++ }
        '^(Error|エラー)$' { $g.Error++ }
        '^(Throttle|Throttled|スロットル)$' { $g.Throttle++ }
    }
    if ($null -ne $e.ResponseMs) {
        $g.Times.Add($e.ResponseMs)
        $g.Sum += $e.ResponseMs
    }
}
$summaryRows = [System.Collections.Generic.List[object]]::new()
$summaryRows.Add(@('メソッド + URL(クエリ除く)', '件数', 'Fault', 'Error', 'Throttle', '平均応答[ms]', '最小[ms]', 'P95[ms]', '最大[ms]', '応答時間有効件数'))
foreach ($k in ($groups.Keys | Sort-Object { - $groups[$_].Count }, { $_ })) {
    $g = $groups[$k]
    $rt = $g.Times
    $avg = $null; $min = $null; $max = $null; $p95 = $null
    if ($rt.Count -gt 0) {
        # 平均 = 総和 / 件数 (Excel の AVERAGE と同じ計算。一覧の応答時間は整数 ms が多く、総和は誤差なく求まる)。
        # 逐次平均 (avg += (x - avg) / n) は 1 件ごとに丸め誤差が入る (13.5 → 13.500000000000002)。総和があふれる場合だけ逐次平均にする。
        $avg = $g.Sum / $rt.Count
        if ([double]::IsInfinity($avg)) {
            # ($k は外側のループのキーなので使わない)
            $avg = 0.0; $n = 0
            foreach ($x in $rt) { $n++; $avg += ($x - $avg) / $n }
        }
        # 平均は丸めずに書き込み、表示形式 (#,##0.0) で Excel に四捨五入させる。
        # [math]::Round(x, 1) は偶数丸めで 10.25 → 10.2 (Excel の AVERAGE の表示は 10.3) になり、
        # さらに Windows PowerShell 5.1 と 7 で結果が異なる (12.35 → 12.4 / 12.3) ため使わない。
        $rt.Sort()
        $min = $rt[0]; $max = $rt[$rt.Count - 1]
        $p95 = $rt[[int][math]::Ceiling(0.95 * $rt.Count) - 1]
    }
    $summaryRows.Add(@($k, $g.Count, $g.Fault, $g.Error, $g.Throttle, $avg, $min, $p95, $max, $rt.Count))
}

if ($SortBy -ne 'InputOrder') {
    $timeProperty = if ($SortBy -eq 'ResponseTime') { 'ResponseMs' } else { 'DurationMs' }
    # Sort-Object -Stable は Windows PowerShell 5.1 に無いため、入力位置を第 3 キーにする。
    $ranked = for ($i = 0; $i -lt $entries.Count; $i++) {
        $entry = $entries[$i]
        [pscustomobject]@{ Missing = $null -eq $entry.$timeProperty; Time = $entry.$timeProperty; Order = $i; Entry = $entry }
    }
    $entries = @($ranked | Sort-Object Missing, @{ Expression = 'Time'; Descending = $true }, Order | ForEach-Object { $_.Entry })
}

# ================================================================ Excel 出力
$outDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$OutputPath = Write-XRayReportFile -OutputPath $OutputPath -Force:$Force -ExcelFactory $ExcelFactory -WriteWorkbook {
    param($xl, $savePath)
    $T = Get-XRayTheme
    $wb = New-XRayWorkbook $xl 2
    Set-XRayWorkbookFont $wb $T
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'トレース一覧'

    $rows = [System.Collections.Generic.List[object]]::new()
    $headerRow = @('No', 'トレースID', 'ステータス', 'タイムスタンプ', '経過(Age)', 'メソッド', 'URL', 'レスポンスコード', 'レスポンスタイム[ms]', 'Duration[ms]', 'クライアントIP', 'その他', 'ソース')
    # 省略表記の ID があるときだけ「ID表記」列を末尾に付ける (通常の出力の列構成は変えない)
    $withIdNote = $abbrevCount -gt 0
    if ($withIdNote) { $headerRow += 'ID表記' }
    $rows.Add($headerRow)
    # トレース ID の列はコンソールのトレース詳細へのリンク (HYPERLINK 関数)。行ごとの Hyperlinks.Add は COM 呼び出しが多く、
    # 3,000 行で 15 秒以上かかっていたため、数式としてまとめて書き込む。表示はコピーした ID の表記のまま。
    # 省略表記の ID では正しい詳細画面を開けない。完全な ID と一意に一致した場合だけ、その ID でリンクを付ける
    # リンク先は Get-XRayConsoleTraceUrl (詳細ブックの「コンソール」と同じ URL)
    # 列幅を決める文字列も同じ走査で集める (行数 x 列数の ForEach-Object を回さない)
    $urlTexts = [System.Collections.Generic.List[string]]::new(); $urlTexts.Add('URL')
    $ipTexts = [System.Collections.Generic.List[string]]::new(); $ipTexts.Add('クライアントIP')
    $otherTexts = [System.Collections.Generic.List[string]]::new(); $otherTexts.Add('その他')
    $srcTexts = [System.Collections.Generic.List[string]]::new(); $srcTexts.Add('ソース')
    $noteTexts = [System.Collections.Generic.List[string]]::new(); $noteTexts.Add('ID表記')
    $rx = $script:XRayAnyCtrlRegex
    $no = 1
    foreach ($e in $entries) {
        $idCell = $e.TraceId
        $linkId = $null
        if (-not $e.IdAbbreviated) { $linkId = $e.TraceId } elseif ($e.ResolvedId) { $linkId = $e.ResolvedId }
        if ($linkId) {
            $traceUrl = Get-XRayConsoleTraceUrl $Region $linkId
            if ($traceUrl) {
                $formula = New-XRayLinkFormula $traceUrl ([string]$e.TraceId)
                if ($formula) { $idCell = $formula }
            }
        }
        # ConvertTo-CellText -SingleLine と同じ (性能: 整形が必要な値だけ関数を呼ぶ)
        $texts = @($e.Timestamp, $e.Age, $e.Url, $e.Other, $e.Source, $e.IdNote)
        for ($k = 0; $k -lt $texts.Count; $k++) {
            $s = [string]$texts[$k]
            if ($s.Length -gt 32000 -or $rx.IsMatch($s)) { $s = ConvertTo-CellText $s -SingleLine }
            $texts[$k] = $s
        }
        $line = @($no, $idCell, $e.Status, $texts[0], $texts[1], $e.Method, $texts[2],
                $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $texts[3], $texts[4])
        if ($withIdNote) { $line += $texts[5]; $noteTexts.Add([string]$e.IdNote) }
        $rows.Add($line)
        $urlTexts.Add([string]$e.Url); $ipTexts.Add([string]$e.ClientIp); $otherTexts.Add([string]$e.Other); $srcTexts.Add([string]$e.Source)
        $no++
    }
    # 見出し行を除いて列の種類を判定する (数値列は数値のまま書き込み、並べ替え・集計できるようにする)。トレース ID の列は数式
    $rng = Write-Rows -Ws $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1 -FormulaColumns @(1)
    $last = $rows.Count
    (Get-XRayRange $ws 2 9 $last 10).NumberFormat = '#,##0.0_)'
    (Get-XRayRange $ws 2 8 $last 8).NumberFormat = '0'
    $hdrMs = Get-XRayRange $ws 1 9 1 10
    $hdrMs.HorizontalAlignment = -4152
    $hdrMs.IndentLevel = 1
    $lo = $ws.ListObjects.Add(1, $rng, [System.Reflection.Missing]::Value, 1)
    $lo.Name = 'TraceList'
    $lo.TableStyle = 'TableStyleMedium1'   # モノトーン (黒の見出し + 淡いグレーの縞)

    # 条件付き書式 (ステータス / レスポンスコード)。英語・日本語どちらの表記でも色を付ける
    $statusRng = Get-XRayRange $ws 2 3 $last 3
    $pairs = @(
        @('Fault', 'Fault'), @('障害', 'Fault'),
        @('Error', 'Error'), @('エラー', 'Error'),
        @('Throttle', 'Throttle'), @('Throttled', 'Throttle'), @('スロットル', 'Throttle'),
        @('Pending', 'Pending'), @('Partial', 'Pending')
    )
    foreach ($p in $pairs) {
        [void](Add-XRayValueFormat -Range $statusRng -Value $p[0] -Fill $T.StatusFill[$p[1]] -FontColor $T.White -Bold)
    }
    # No・ステータス・メソッド・レスポンスコードの列は中央ぞろえ (複数範囲の番地で 1 回に設定)
    $ws.Range(('A1:A{0},C1:C{0},F1:F{0},H1:H{0}' -f $last)).HorizontalAlignment = -4108
    $codeRng = Get-XRayRange $ws 2 8 $last 8
    [void](Add-XRayValueFormat -Range $codeRng -Value 500 -Operator 7 -Fill $null -FontColor $T.StatusFill['Fault'] -Bold)   # 7 = xlGreaterEqual

    # 列幅を内容に合わせて自動調整 (長い URL やその他・ソース名が途中で切れないように)
    $urlW = Get-XRayFitWidth $urlTexts 30 110 3
    $ipW = Get-XRayFitWidth $ipTexts 16 42 3
    $otherW = Get-XRayFitWidth $otherTexts 14 60 3
    $srcW = Get-XRayFitWidth $srcTexts 18 48 3
    $w = @(6, 38, 12, 22, 12, 10, $urlW, 18, 22, 15, $ipW, $otherW, $srcW)
    if ($withIdNote) { $w += (Get-XRayFitWidth $noteTexts 20 80 3) }
    # 見出しはテーブルのフィルタ ボタン・右寄せの字下げ・太字の分まで収める
    for ($c = 0; $c -lt $w.Count; $c++) { $w[$c] = [math]::Max([double]$w[$c], (Get-XRayHeaderWidth ([string]$rows[0][$c]))) }
    for ($c = 0; $c -lt $w.Count; $c++) { $ws.Columns.Item($c + 1).ColumnWidth = [double]$w[$c] }
    Set-XRaySheetView -Workbook $wb -Ws $ws -SplitRow 1

    # 集計シート
    $ws2 = $wb.Worksheets.Item(2)
    $ws2.Name = '集計'
    $rng2 = Write-Rows -Ws $ws2 -Row 1 -Col 1 -Rows $summaryRows -AsText -HeaderRows 1
    $n2 = $summaryRows.Count
    if ($n2 -ge 2) {
        (Get-XRayRange $ws2 2 2 $n2 5).NumberFormat = '#,##0_)'
        (Get-XRayRange $ws2 2 6 $n2 9).NumberFormat = '#,##0.0_)'
        $hdr2 = Get-XRayRange $ws2 1 2 1 9
        $hdr2.HorizontalAlignment = -4152
        $hdr2.IndentLevel = 1
    }
    $lo2 = $ws2.ListObjects.Add(1, $rng2, [System.Reflection.Missing]::Value, 1)
    $lo2.Name = 'TraceSummary'
    $lo2.TableStyle = 'TableStyleMedium1'
    if ($n2 -ge 2) {
        $errCols = Get-XRayRange $ws2 2 3 $n2 5
        [void](Add-XRayValueFormat -Range $errCols -Value 0 -Operator 5 -Fill $null -FontColor $T.StatusFill['Fault'] -Bold)   # 5 = xlGreater
    }
    $keyW = Get-XRayFitWidth (@($summaryRows | ForEach-Object { $_[0] })) 36 110 3
    $w2 = @($keyW, 10, 10, 10, 12, 16, 12, 12, 12, 24)
    for ($c = 0; $c -lt $w2.Count; $c++) { $w2[$c] = [math]::Max([double]$w2[$c], (Get-XRayHeaderWidth ([string]$summaryRows[0][$c]))) }
    for ($c = 0; $c -lt $w2.Count; $c++) { $ws2.Columns.Item($c + 1).ColumnWidth = [double]$w2[$c] }
    Set-XRaySheetView -Workbook $wb -Ws $ws2 -SplitRow 1

    $ws.Activate()
    $wb.SaveAs($savePath, 51)
    return , $wb
}
Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
if (-not $NoOpen -and -not $ExcelFactory -and [bool]$cfg.OpenOutput) { Open-XRayOutput $OutputPath }
Write-Host '1 件の詳細を見るには、トレース ID のリンク先で Raw data をコピーし、2_ConvertJsonToExcel_Clipboard.bat を実行します。'
if ($script:TraceListInvalidRows -gt 0) {
    Write-Warning ('入力に不正な行または項目が {0} 件ありました。集計は有効なデータのみです。' -f $script:TraceListInvalidRows)
}
if ($script:TraceListInvalidRows -gt 0 -or $failedFiles -gt 0) { exit 3 }
exit 0
