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
    [switch]$Force,
    [ValidateSet('InputOrder', 'ResponseTime', 'Duration')][string]$SortBy,
    [switch]$NoOpen
)

$ErrorActionPreference = 'Stop'
# 性能: C# のコンパイルと、関数の初回の実行を裏で始めておき、その間に残りのスクリプトを読み込む (XRayNative.ps1、XRayWarmUp.ps1)
. "$PSScriptRoot\XRayNative.ps1"
Start-XRayNativeCompile
Start-XRayWarmUp 'List'
. "$PSScriptRoot\XRayCommon.ps1"
Open-XRayWarmUpGate

$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $PSBoundParameters.ContainsKey('SortBy')) { $SortBy = ([string]$cfg.TraceListSortBy).Trim() }
if ($SortBy -notin @('InputOrder', 'ResponseTime', 'Duration')) { throw 'TraceListSortBy は InputOrder、ResponseTime、Duration のいずれかを指定してください。' }
if (-not $Region) { $Region = [string]$cfg.Region }
$Region = $Region.Trim()
if (-not $script:RegionRx.IsMatch($Region)) { throw "AWS リージョン名が不正です: $Region" }
$InputPath = @($InputPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim().Trim('"') })
$inputWasExplicit = $InputPath.Count -gt 0
if (-not $inputWasExplicit) { $InputPath = @(Join-Path (Join-Path $root 'input') 'tracelist') }
if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_TraceList_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
$OutputPath = Resolve-ToolPath $OutputPath
if ([IO.Path]::GetExtension($OutputPath) -ne '.xlsx') { throw '出力には .xlsx ファイルを指定してください。' }
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "同じ名前のファイルが既にあります。別の名前を指定するか、上書きする場合は -Force を付けてください: $OutputPath" }

# トレース ID の判定 ($IdRegex / $EllipsisChars / Get-TraceIdKind) と Split-LineCells は XRayCommon.ps1 にある (クリップボード取り込みと共用)
# 「エラー率」はステータス値ではない (サービスマップの指標名)。見出しなしの行でステータス欄を先に埋めない。
$StatusRegex = '^(OK|Error|Fault|Throttle|Throttled|Pending|Partial|正常|エラー|障害|スロットル|スロットリング|保留中|部分的)\z'
$TimestampRegex = '\d{4}-\d{2}-\d{2}[ T]\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?'
$AgeRegex = '^\d+(\.\d+)?\s*(sec|secs|second|seconds|min|mins|minute|minutes|hr|hrs|hour|hours|day|days|秒|分|時間|日)(\s*ago|前)?\z'
$TimeRegex = '^(?:<\s*)?(\d{1,3}(?:,\d{3})*|\d+)(\.\d+)?\s*(ms|ミリ秒|µs|μs|us|マイクロ秒|s|sec|secs|second|seconds|秒|min|mins|minute|minutes|分)\z'
$MethodRegex = '^(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)\z'
# AWS コンソールの一覧で値が無いセルに表示されるハイフン / ダッシュ表記 (負の数値 -10 等とは区別する)
$DashPlaceholderRx = [regex]::new('^(?:-|–|—|--)\z')

function Test-IpAddress {
    # IPv4 / IPv6 を厳密に判定する。時刻表記 (20:50:35) や単一整数を IP と誤認しないようにする。
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $false }
    $t = $Text.Trim()
    if (-not ($t.Contains('.') -or $t.Contains(':'))) { return $false }
    if ($t.Contains('.') -and -not $t.Contains(':') -and ($t -notmatch '^\d{1,3}(\.\d{1,3}){3}\z')) { return $false }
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
$TimestampInCellRx = [regex]::new('^(.*?)\s*\((' + $TimestampRegex + '[^)]*)\)\z')
$TimestampFirstInCellRx = [regex]::new('^(' + $TimestampRegex + '[^()]*?)\s*\(([^)]+)\)\z')
# タイムスタンプ直後の括弧内が経過時間かタイムゾーン表記 (UTC / JST / UTC+09:00 など) かを見分ける
$ParenAgeRx = [regex]::new('^(?:(?:<\s*)?\d+(?:\.\d+)?\s*(?:ms|ミリ秒|µs|μs|us|マイクロ秒|s|sec|secs|second|seconds|min|mins|minute|minutes|hr|hrs|hour|hours|day|days|秒|分|時間|日)(?:\s*(?:ago|前))?|just\s+now|直前|たった今)\z', 'IgnoreCase, CultureInvariant')

function ConvertTo-Ms {
    param([string]$Text)
    $m = $TimeRx.Match($Text.Trim())
    if (-not $m.Success) { return $null }
    # ConvertTo-Double と同じ解釈 (InvariantCulture)。関数を呼ばずに直接変換する (性能)
    $v = 0.0
    if (-not [double]::TryParse($m.Groups[1].Value.Replace(',', '') + $m.Groups[2].Value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $null }
    if ([double]::IsNaN($v) -or [double]::IsInfinity($v) -or $v -lt 0 -or $v -gt ([double]::MaxValue / 60000.0)) { return $null }
    $unit = $m.Groups[3].Value.ToLowerInvariant()
    if ($unit -eq 'ms' -or $unit -eq 'ミリ秒') { return $v }
    if ($unit -eq 's' -or $unit -eq 'sec' -or $unit -eq 'secs' -or $unit -eq 'second' -or $unit -eq 'seconds' -or $unit -eq '秒') { return $v * 1000.0 }
    if ($unit -eq 'min' -or $unit -eq 'mins' -or $unit -eq 'minute' -or $unit -eq 'minutes' -or $unit -eq '分') { return $v * 60000.0 }
    return $v / 1000.0   # µs / μs / us / マイクロ秒
}

# 時間の表記 → ミリ秒 (変換できた表記だけ)。一覧では同じ表記が何度も出るので、同じ文字列を解析し直さない
$MsCache = [System.Collections.Generic.Dictionary[string, double]]::new([StringComparer]::Ordinal)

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
    # 一覧の 1 行 (空の値で初期化)。C# 型を使えるときは [pscustomobject] の作成負荷を避ける
    param([string]$Source)
    if ($script:XlsxSerializerReady) {
        $entry = [XRayTool.TraceListEntry]::new()
        $entry.Source = $Source
        return $entry
    }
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
        if ($DashPlaceholderRx.IsMatch($c)) { continue }
        $mAge = $TimestampInCellRx.Match($c)
        if ($mAge.Success -and -not $e.Timestamp) {
            $agePart = $mAge.Groups[1].Value.Trim()
            if (-not $e.Age -and $agePart) { $e.Age = $agePart }
            $e.Timestamp = $mAge.Groups[2].Value.Trim()
            continue
        }
        $mTsFirst = $TimestampFirstInCellRx.Match($c)
        if ($mTsFirst.Success -and -not $e.Timestamp) {
            $parenVal = $mTsFirst.Groups[2].Value.Trim()
            if ($ParenAgeRx.IsMatch($parenVal)) {
                $e.Timestamp = $mTsFirst.Groups[1].Value.Trim()
                if (-not $e.Age) { $e.Age = $parenVal }
            } else {
                $e.Timestamp = $c
            }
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
        if ($c -match '^[1-5]\d{2}\z' -and $null -eq $e.Code) { $e.Code = [int]$c; continue }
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
# 見出しは空白を除いて比べる (「トレース ID」と「トレースID」、「HTTP メソッド」と「HTTPメソッド」など、コンソールの表示言語や時期による表記の差を同じとみなす)
function ConvertTo-TraceListHeaderKey { param([string]$Label) return ($Label.Trim().Trim('"') -replace '\s+', '') }
$TraceListHeaders = @{}
foreach ($names in @(
        @('TraceId', 'Trace ID', 'トレース ID', 'ID'),
        @('Status', 'Trace status', 'Status', 'ステータス', 'トレースステータス', 'トレースのステータス'),
        @('Timestamp', 'Timestamp (Age)', 'Timestamp', 'Start time', 'タイムスタンプ', 'タイムスタンプ (経過時間)', '開始時刻'),
        @('Age', 'Age', '経過時間', '経過(Age)', '経過時間(Age)'),
        @('Code', 'Response code', 'レスポンスコード', 'HTTP status code', 'HTTP status', 'Status code', 'ステータスコード', 'HTTP ステータスコード', 'レスポンス'),
        @('ResponseMs', 'Response time', 'レスポンスタイム', 'レスポンス時間', '応答時間'),
        @('ResponseMsNumber', 'Response time [ms]', 'Response time (ms)', 'レスポンスタイム[ms]', 'レスポンスタイム (ms)', '応答時間[ms]', '応答時間 (ms)'),
        @('DurationMs', 'Duration', '所要時間', '期間', '所要時間(Duration)'),
        @('DurationMsNumber', 'Duration [ms]', 'Duration (ms)', '所要時間[ms]', '所要時間 (ms)', '所要時間(Duration)[ms]', '所要時間(Duration) (ms)'),
        @('Method', 'HTTP method', 'Method', 'HTTP メソッド', 'メソッド'),
        @('Url', 'URL address', 'URL', 'URI', 'URL アドレス'),
        @('ClientIp', 'Client IP', 'クライアント IP', 'クライアント IP アドレス')
    )) {
    for ($i = 1; $i -lt $names.Count; $i++) { $TraceListHeaders[(ConvertTo-TraceListHeaderKey $names[$i])] = $names[0] }
}

$script:TraceListInvalidRows = 0

function ConvertTo-TraceListMsNumber {
    param([string]$Text)
    if ($Text -match '^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?\z') {
        $num = ConvertTo-Double ($Text -replace ',', '')
        if ($null -ne $num -and $num -ge 0) { return $num }
    }
    return ConvertTo-Ms $Text
}

function Split-TsvLineFields {
    # ブラウザからコピーした TSV には CSV 引用符規則に従わない「"」が含まれることがある。
    # タブ区切りでは TextFieldParser に頼らず行単位で分割し、正しく引用符で囲まれたセルだけ外す。
    # (「"」の無い行は、呼び出し側が分割だけで済ませる)
    param([string]$Line)
    $raw = $Line.Split([char]"`t")
    for ($i = 0; $i -lt $raw.Count; $i++) {
        $s = $raw[$i].Trim()
        if ($s.Length -ge 2 -and $s[0] -eq '"' -and $s[$s.Length - 1] -eq '"') {
            $inner = $s.Substring(1, $s.Length - 2)
            $balanced = $true
            $p = 0
            while ($p -lt $inner.Length) {
                if ($inner[$p] -eq '"') {
                    if ($p + 1 -lt $inner.Length -and $inner[$p + 1] -eq '"') { $p += 2; continue }
                    $balanced = $false
                    break
                }
                $p++
            }
            if ($balanced) { $s = $inner.Replace('""', '"') }
        }
        $raw[$i] = $s
    }
    return , $raw
}

function Test-SameHeaderRow {
    param([string[]]$Values, [string[]]$Header)
    if ($Values.Count -ne $Header.Count) { return $false }
    for ($i = 0; $i -lt $Header.Count; $i++) {
        if (-not [string]::Equals($Values[$i].Trim(), $Header[$i].Trim(), [StringComparison]::OrdinalIgnoreCase)) { return $false }
    }
    return $true
}

function Read-TabularTraceEntries {
    param([string]$Text, [string]$Source, [string]$Delimiter)
    $isTsv = ($Delimiter -eq "`t")
    $tsvLines = $null; $tsvPos = 0
    $reader = $null; $parser = $null
    try {
        if ($isTsv) {
            $tsvLines = $Text -split "\r?\n"
        } else {
            if ($PSVersionTable.PSVersion.Major -le 5) { Add-Type -AssemblyName Microsoft.VisualBasic }
            $reader = [IO.StringReader]::new($Text)
            $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
            $parser.SetDelimiters($Delimiter)
        }
        # 先頭の空行をスキップして見出し行を取得する
        $header = $null
        if ($isTsv) {
            while ($tsvPos -lt $tsvLines.Count) {
                $ln = $tsvLines[$tsvPos]; $tsvPos++
                if ([string]::IsNullOrWhiteSpace($ln)) { continue }
                $header = Split-TsvLineFields $ln
                break
            }
        } else {
            while (-not $parser.EndOfData) {
                $cand = $parser.ReadFields()
                if ($null -ne $cand -and @($cand | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -gt 0) {
                    $header = $cand
                    break
                }
            }
        }
        if ($null -eq $header) { throw "見出し行が見つかりません: $Source" }
        # 既知でない列も空のプレースホルダーを保持し、後続列の位置をずらさない。
        $fields = @($header | ForEach-Object { [string]$TraceListHeaders[(ConvertTo-TraceListHeaderKey $_)] })
        if (@($fields | Where-Object { $_ -eq 'TraceId' }).Count -ne 1) {
            throw "Trace ID 列を1つ含む見出しが必要です: $Source"
        }
        $seenFields = @{}
        foreach ($field in $fields) {
            if (-not $field) { continue }
            $key = $field -replace 'Number\z'
            if ($seenFields.ContainsKey($key)) { throw "同じ意味の列が複数あります ($key): $Source" }
            $seenFields[$key] = $true
        }
        $invalid = 0
        $tab = [char]"`t"
        $rxFullId = $script:IdFullRx
        $idColumn = [array]::IndexOf($fields, 'TraceId')
        $idHeader = $header[$idColumn].Trim()
        $useEntryClass = Initialize-XlsxSerializer
        while ($true) {
            if ($isTsv) {
                if ($tsvPos -ge $tsvLines.Count) { break }
                $ln = $tsvLines[$tsvPos]; $tsvPos++
                if ([string]::IsNullOrWhiteSpace($ln)) { continue }
                # 性能: 引用符の無い行 (ほとんどの行) は分割するだけでよい (前後の空白は下で除く)
                if ($ln.IndexOf([char]'"') -ge 0) {
                    $values = Split-TsvLineFields $ln
                    $blank = $true
                    foreach ($v in $values) { if (-not [string]::IsNullOrWhiteSpace($v)) { $blank = $false; break } }
                    if ($blank) { continue }
                } else { $values = $ln.Split($tab) }
            } else {
                if ($parser.EndOfData) { break }
                try { $values = $parser.ReadFields() }
                catch [Microsoft.VisualBasic.FileIO.MalformedLineException] { $invalid++; continue }
                if ($null -eq $values) { continue }
                $blank = $true
                foreach ($v in $values) { if (-not [string]::IsNullOrWhiteSpace($v)) { $blank = $false; break } }
                if ($blank) { continue }
            }
            # 区切り文字の無い 1 項目だけの行 (ページごとに一緒にコピーされた表のタイトルなど) はデータではないので読み飛ばす
            if ($values.Count -eq 1 -and $header.Count -gt 1 -and $null -eq (Get-TraceIdKind $values[0])) { continue }
            if ($values.Count -ne $header.Count) { $invalid++; continue }
            # 複数ページを追記したファイルには途中にも同じ見出しが入る。
            $idVal = $values[$idColumn].Trim()
            if ($idVal -eq $idHeader -and (Test-SameHeaderRow $values $header)) { continue }
            # トレース ID が不正・空の行は他列の警告を出す前に除外する (除外行に対する誤警告・二重計上を防ぐ)
            $traceIdVal = ''
            $idAbbrev = $false
            if ($rxFullId.IsMatch($idVal)) { $traceIdVal = $idVal.ToLowerInvariant() }
            elseif ((Get-TraceIdKind $idVal) -eq 'abbreviated') { $traceIdVal = $idVal; $idAbbrev = $true }
            else { $invalid++; continue }

            if ($useEntryClass) {
                $e = [XRayTool.TraceListEntry]::new()
                $e.Source = $Source
            } else {
                $e = New-TraceEntry $Source
            }
            $e.TraceId = $traceIdVal
            $e.IdAbbreviated = $idAbbrev
            $other = $null
            for ($i = 0; $i -lt $values.Count; $i++) {
                if ($i -eq $idColumn) { continue }
                $v = $values[$i].Trim()
                if (-not $v) { continue }
                # AWS コンソールで値が無いセルのハイフン表記 ("-" / "—" 等) は欠測として扱う (未知列はそのまま保持)
                $field = $fields[$i]
                if ($field -and $v.Length -le 2 -and ($v -ceq '-' -or $v -ceq '--' -or $v -ceq '–' -or $v -ceq '—')) { continue }
                if ($field -eq 'ResponseMs') {
                    $ms = $MsCache[$v]
                    if ($null -eq $ms) { $ms = ConvertTo-Ms $v; if ($null -ne $ms) { $MsCache[$v] = $ms } }
                    if ($null -eq $ms) {
                        if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                        $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                        $script:TraceListInvalidRows++
                        Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                    } else {
                        $e.ResponseMs = $ms
                        if ($v[0] -eq '<') {
                            if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                            $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                        }
                    }
                } elseif ($field -eq 'DurationMs') {
                    $ms = $MsCache[$v]
                    if ($null -eq $ms) { $ms = ConvertTo-Ms $v; if ($null -ne $ms) { $MsCache[$v] = $ms } }
                    if ($null -eq $ms) {
                        if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                        $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                        $script:TraceListInvalidRows++
                        Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                    } else {
                        $e.DurationMs = $ms
                        if ($v[0] -eq '<') {
                            if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                            $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                        }
                    }
                } else {
                    switch ($field) {
                        'Status' { $e.Status = $v }
                        'Age' { $e.Age = $v }
                        'Method' { $e.Method = $v.ToUpperInvariant() }
                        'Url' { $e.Url = $v }
                        'ClientIp' { $e.ClientIp = $v }
                        'Code' {
                            if ($v -match '^[1-5]\d{2}\z') { $e.Code = [int]$v }
                            else {
                                if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                                $script:TraceListInvalidRows++
                                Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                            }
                        }
                        'ResponseMsNumber' {
                            $ms = ConvertTo-TraceListMsNumber $v
                            if ($null -eq $ms) {
                                if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                                $script:TraceListInvalidRows++
                                Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                            } else {
                                $e.ResponseMs = $ms
                                if ($v[0] -eq '<') {
                                    if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                    $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                                }
                            }
                        }
                        'DurationMsNumber' {
                            $ms = ConvertTo-TraceListMsNumber $v
                            if ($null -eq $ms) {
                                if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                                $script:TraceListInvalidRows++
                                Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                            } else {
                                $e.DurationMs = $ms
                                if ($v[0] -eq '<') {
                                    if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                    $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                                }
                            }
                        }
                        'Timestamp' {
                            if ($v.IndexOf([char]'(') -ge 0) {
                                $mIn = $TimestampInCellRx.Match($v)
                                if ($mIn.Success) {
                                    $e.Timestamp = $mIn.Groups[2].Value.Trim()
                                    $agePart = $mIn.Groups[1].Value.Trim()
                                    if (-not $e.Age -and $agePart) { $e.Age = $agePart }
                                } else {
                                    $mFirst = $TimestampFirstInCellRx.Match($v)
                                    if ($mFirst.Success) {
                                        $parenVal = $mFirst.Groups[2].Value.Trim()
                                        if ($ParenAgeRx.IsMatch($parenVal)) {
                                            $e.Timestamp = $mFirst.Groups[1].Value.Trim()
                                            if (-not $e.Age) { $e.Age = $parenVal }
                                        } else { $e.Timestamp = $v }
                                    } else { $e.Timestamp = $v }
                                }
                            } else { $e.Timestamp = $v }
                        }
                        default {
                            if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                            $other.Add($v)
                        }
                    }
                }
            }
            if ($null -ne $other) { $e.Other = $other -join ' ; ' }
            $e
        }
        $script:TraceListInvalidRows += $invalid
        if ($invalid -gt 0) { Write-Warning "$Source : 引用符・列の数・トレース ID のいずれかが正しくない $invalid 行を除きました。" }
    } finally {
        if ($null -ne $parser) { $parser.Dispose() }
        if ($null -ne $reader) { $reader.Dispose() }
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
                if ($TraceListHeaders[(ConvertTo-TraceListHeaderKey $label)] -eq 'TraceId') { return , @($i, $delimiter) }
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

# ================================================================ 入力
$useClipboard = [bool]$Clipboard
$fileList = @()
$failedFiles = 0
if (-not $useClipboard) {
    # 複数のファイル・フォルダを受け付ける (bat へのドラッグ＆ドロップ)。フォルダは直下の *.txt / *.tsv / *.csv (同一パスは重複除外)
    $seenInputPaths = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $fileList = @(foreach ($ip in $InputPath) {
            $fullIp = Resolve-ToolPath $ip
            if (Test-Path -LiteralPath $fullIp -PathType Container) {
                foreach ($fi in @(Get-ChildItem -LiteralPath $fullIp -File | Where-Object { $_.Extension -in '.txt', '.tsv', '.csv' } | Sort-Object Name)) {
                    if ($seenInputPaths.Add($fi.FullName)) { $fi }
                }
            } elseif (Test-Path -LiteralPath $fullIp -PathType Leaf) {
                $fi = Get-Item -LiteralPath $fullIp
                if ($seenInputPaths.Add($fi.FullName)) { $fi }
            } elseif ($inputWasExplicit) {
                $failedFiles++
                Write-Warning "ファイルまたはフォルダが見つかりません: $ip"
            }
        })
    if ($fileList.Count -eq 0) {
        if ($inputWasExplicit) { throw ("指定した場所に、読み込めるファイル (*.txt / *.tsv / *.csv) がありません: {0}" -f ($InputPath -join ', ')) }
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
    else { Read-TraceListEntries -Text $text -Source 'クリップボード' }
} else {
    foreach ($f in $fileList) {
        Write-Host ("入力: {0}" -f $f.FullName)
        try {
            $fileText = Read-ToolTextFile -Path $f.FullName
            if ((Get-ClipboardContentKind $fileText) -eq 'json') {
                $rawJsonInputs++
                $failedFiles++
                Write-Warning ('{0} は Raw data (JSON) のようです。input\json に置いて 2_ConvertJsonToExcel.bat で変換してください。' -f $f.Name)
                continue
            }
            $fileEntries = Read-TraceListEntries -Text $fileText -Source $f.Name -Csv:($f.Extension -eq '.csv')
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
$dupText = ''; if ($dups -gt 0) { $dupText = ' (同じトレース ID の {0} 行を除きました)' -f $dups }
Write-Host ('トレース: {0} 件{1}' -f $entries.Count, $dupText)

# ================================================================ 省略表記のトレース ID
# 表示された省略表記はそのまま残し、「ID表記」列に省略であることと、一意に対応する完全な ID が見つかったかを書く。
# 候補は同じ一覧と、保存済み Raw data が表すトレース。任意のファイル名や metadata の参照先 ID は根拠にならない。
$abbrevCount = @($entries | Where-Object { $_.IdAbbreviated }).Count
if ($abbrevCount -gt 0) {
    $known = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $entries) {
        if (-not $e.IdAbbreviated -and $script:IdFullRx.IsMatch($e.TraceId)) { $known[$e.TraceId.ToLowerInvariant()] = '同じ一覧' }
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
                if ($id -and $script:IdFullRx.IsMatch($id) -and -not $known.ContainsKey($id)) {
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
    foreach ($pattern in $patterns.get_Values()) {
        $left = $pattern[0]; $right = $pattern[1]
        foreach ($candidate in $known.get_Keys()) {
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
    # メソッド + URL (クエリ文字列を除く。クエリのみの URL も「(URLなし)」として扱う)
    $u = ([string]$e.Url).Trim()
    $q = $u.IndexOf([char]'?')
    if ($q -ge 0) { $u = $u.Substring(0, $q).Trim() }
    if (-not $u) { $u = '(URLなし)' }
    $key = ([string]$e.Method + ' ' + $u).Trim()
    $g = $groups[$key]
    if ($null -eq $g) {
        $g = [pscustomobject]@{
            Count = 0; Fault = 0; Error = 0; Throttle = 0
            Times = [System.Collections.Generic.List[double]]::new()
            Sum = 0.0
        }
        $groups[$key] = $g
    }
    $g.Count++
    $st = $e.Status
    if ($st -match '^(?:Fault|障害)\z') { $g.Fault++ }
    elseif ($st -match '^(?:Error|エラー)\z') { $g.Error++ }
    elseif ($st -match '^(?:Throttle|Throttled|スロットル|スロットリング)\z') { $g.Throttle++ }
    if ($null -ne $e.ResponseMs) {
        $g.Times.Add($e.ResponseMs)
        $g.Sum += $e.ResponseMs
    }
}
$summaryRows = [System.Collections.Generic.List[object]]::new()
$summaryRows.Add(@('メソッド + URL (クエリ文字列を除く)', '件数', 'Fault', 'Error', 'Throttle', '平均応答[ms]', '最小[ms]', 'P95[ms]', '最大[ms]', '応答時間の集計件数'))
foreach ($k in ($groups.get_Keys() | Sort-Object { - $groups[$_].Count }, { $_ })) {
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

if ($SortBy -ne 'InputOrder' -and $entries.Count -gt 1) {
    $timeProperty = if ($SortBy -eq 'ResponseTime') { 'ResponseMs' } else { 'DurationMs' }
    $arr = $entries.ToArray()
    $keys = [object[]]::new($arr.Count)
    for ($i = 0; $i -lt $arr.Count; $i++) {
        $val = $arr[$i].$timeProperty
        if ($null -eq $val) {
            $keys[$i] = [System.Tuple[int, double, int]]::new(1, 0.0, $i)
        } else {
            $keys[$i] = [System.Tuple[int, double, int]]::new(0, -[double]$val, $i)
        }
    }
    [Array]::Sort($keys, $arr)
    $entries = $arr
}

# ================================================================ Excel 出力 (OpenXML .xlsx 直接生成)
$outDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$OutputPath = Write-XRayReportFile -OutputPath $OutputPath -Force:$Force -WriteWorkbook {
    param($savePath)
    $T = Get-XRayTheme
    $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
    $ws = Add-XlsxWorksheet -Workbook $wb -Name 'トレース一覧'

    $headerRow = @('No', 'トレースID', 'ステータス', 'タイムスタンプ', '経過時間(Age)', 'メソッド', 'URL', 'レスポンスコード', 'レスポンスタイム[ms]', '所要時間(Duration)[ms]', 'クライアントIP', 'その他', 'ソース')
    # 省略表記の ID があるときだけ「ID表記」列を末尾に付ける (通常の出力の列構成は変えない)
    $withIdNote = $abbrevCount -gt 0
    if ($withIdNote) { $headerRow += 'ID表記' }
    $rx = $script:XRayAnyCtrlRegex
    # リンク先は ID の部分だけが行ごとに違う (URL の組み立てと検査は 1 回だけ)。リンクを付ける ID は、読み込んだときに完全な形式と確かめて小文字にしてある
    $sampleId = '1-00000000-000000000000000000000000'
    $urlPrefix = (Get-XRayConsoleTraceUrl $Region $sampleId).Replace($sampleId, '')
    $useNativeLink = [bool]$script:XlsxSerializerReady
    $no = 0
    $dataRows = @(foreach ($e in $entries) {
            $no++
            $idStr = [string]$e.TraceId
            $idCell = $idStr
            $linkId = $null
            if (-not $e.IdAbbreviated) { $linkId = $idStr } elseif ($e.ResolvedId) { $linkId = $e.ResolvedId }
            if ($linkId) {
                $loc = $urlPrefix + $linkId
                if ($useNativeLink -and $loc.Length -le 255 -and $idStr.Length -le 255 -and $idStr -notmatch $rx) {
                    $idCell = [XRayTool.LinkFormula]::new($loc, $idStr, '=HYPERLINK("' + $loc + '","' + $idStr.Replace('"', '""') + '")')
                } else {
                    $formula = New-XRayLinkFormula $loc $idStr
                    if ($formula) { $idCell = $formula }
                }
            }
            if ($useNativeLink) {
                $ts = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Timestamp)
                $ag = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Age)
                $ul = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Url)
                $ot = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Other)
                $sr = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Source)
                if ($withIdNote) {
                    $nt = [XRayTool.TraceNode]::CleanSingleLine([string]$e.IdNote)
                    , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr, $nt)
                } else {
                    , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr)
                }
            } else {
                $ts = [string]$e.Timestamp; if ($ts.Length -gt 32000 -or $ts -match $rx) { $ts = ConvertTo-CellText $ts -SingleLine }
                $ag = [string]$e.Age; if ($ag.Length -gt 32000 -or $ag -match $rx) { $ag = ConvertTo-CellText $ag -SingleLine }
                $ul = [string]$e.Url; if ($ul.Length -gt 32000 -or $ul -match $rx) { $ul = ConvertTo-CellText $ul -SingleLine }
                $ot = [string]$e.Other; if ($ot.Length -gt 32000 -or $ot -match $rx) { $ot = ConvertTo-CellText $ot -SingleLine }
                $sr = [string]$e.Source; if ($sr.Length -gt 32000 -or $sr -match $rx) { $sr = ConvertTo-CellText $sr -SingleLine }
                if ($withIdNote) {
                    $nt = [string]$e.IdNote; if ($nt.Length -gt 32000 -or $nt -match $rx) { $nt = ConvertTo-CellText $nt -SingleLine }
                    , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr, $nt)
                } else {
                    , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr)
                }
            }
        })
    $rows = [object[]]::new($dataRows.Count + 1)
    $rows[0] = $headerRow
    if ($dataRows.Count -gt 0) { [Array]::Copy($dataRows, 0, $rows, 1, $dataRows.Count) }
    $rng = Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1 -FormulaColumns @(1)
    $last = $rows.Count
    Set-XlsxStyle -Sheet $ws -R1 2 -C1 9 -R2 $last -C2 10 -NumFmt '#,##0.0_)'
    Set-XlsxStyle -Sheet $ws -R1 2 -C1 8 -R2 $last -C2 8 -NumFmt '0'
    Set-XlsxStyle -Sheet $ws -R1 1 -C1 9 -R2 1 -C2 10 -HAlign 'right' -Indent 1
    Add-XlsxTable -Sheet $ws -Name 'TraceList' -R1 $rng.R1 -C1 $rng.C1 -R2 $rng.R2 -C2 $rng.C2 -ColumnNames ([string[]]$headerRow) -Style 'TableStyleMedium1'

    # 条件付き書式 (ステータス / レスポンスコード)。状態の定義 (XRayStatusDefs) の表示名と別名 (英語・日本語の表記) に、その状態の塗りを付ける
    $statusRules = [System.Collections.Generic.List[object]]::new()
    $statusWords = [System.Collections.Generic.List[string]]::new()
    foreach ($sd in (Get-XRayStatusDefs)) {
        foreach ($word in @($sd.Key) + @($sd.Aliases)) {
            $statusWords.Add($word)
            if ($null -eq $sd.Rgb) { continue }
            $statusRules.Add([pscustomobject]@{ Operator = 3; Value = $word; Fill = $T.StatusFill[$sd.Key]; FontColor = $T.White; Bold = $true })
        }
    }
    Add-XlsxConditionalFormat -Sheet $ws -Areas @([int[]]@(2, 3, $last, 3)) -Rules $statusRules
    Set-XlsxStyle -Sheet $ws -R1 1 -C1 1 -R2 $last -C2 1 -HAlign 'center'
    Set-XlsxStyle -Sheet $ws -R1 1 -C1 3 -R2 $last -C2 3 -HAlign 'center'
    Set-XlsxStyle -Sheet $ws -R1 1 -C1 6 -R2 $last -C2 6 -HAlign 'center'
    Set-XlsxStyle -Sheet $ws -R1 1 -C1 8 -R2 $last -C2 8 -HAlign 'center'
    Add-XlsxConditionalFormat -Sheet $ws -Areas @([int[]]@(2, 8, $last, 8)) -Rules @(
        [pscustomobject]@{ Operator = 7; Value = 500; Fill = $null; FontColor = $T.StatusFill['Fault']; Bold = $true }
    )

    # 列幅 (見出しの行も含めて測る)
    $urlW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[6] }) 30 110 3
    $ipW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[10] }) 16 42 3
    $otherW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[11] }) 14 60 3
    $srcW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[12] }) 18 48 3
    # ステータス列: 出し得る状態の表記 (異常は条件付き書式で太字になる。スロットリング・Throttled・部分的 など) が切れない幅。下で見出しの幅とも比べる
    $statusW = Get-XRayFitWidth $statusWords 12 30 3 -Bold
    $w = @(6, 38, $statusW, 22, 12, 10, $urlW, 18, 22, 15, $ipW, $otherW, $srcW)
    if ($withIdNote) { $w += (Get-XRayFitWidth @(foreach ($r in $rows) { $r[13] }) 20 80 3) }
    for ($c = 0; $c -lt $w.Count; $c++) { $w[$c] = [math]::Max([double]$w[$c], (Get-XRayHeaderWidth ([string]$rows[0][$c]))) }
    for ($c = 0; $c -lt $w.Count; $c++) { Set-XlsxColumnWidth -Sheet $ws -Col ($c + 1) -Width ([double]$w[$c]) }
    Set-XlsxView -Sheet $ws -SplitRow 1

    # 集計シート
    $ws2 = Add-XlsxWorksheet -Workbook $wb -Name '集計'
    $rng2 = Write-XlsxRows -Sheet $ws2 -Row 1 -Col 1 -Rows $summaryRows -AsText -HeaderRows 1
    $n2 = $summaryRows.Count
    if ($n2 -ge 2) {
        Set-XlsxStyle -Sheet $ws2 -R1 2 -C1 2 -R2 $n2 -C2 5 -NumFmt '#,##0_)'
        Set-XlsxStyle -Sheet $ws2 -R1 2 -C1 6 -R2 $n2 -C2 9 -NumFmt '#,##0.0_)'
        Set-XlsxStyle -Sheet $ws2 -R1 2 -C1 10 -R2 $n2 -C2 10 -NumFmt '#,##0_)'
        Set-XlsxStyle -Sheet $ws2 -R1 1 -C1 2 -R2 1 -C2 10 -HAlign 'right' -Indent 1
    }
    Add-XlsxTable -Sheet $ws2 -Name 'TraceSummary' -R1 $rng2.R1 -C1 $rng2.C1 -R2 $rng2.R2 -C2 $rng2.C2 -ColumnNames ([string[]]$summaryRows[0]) -Style 'TableStyleMedium1'
    if ($n2 -ge 2) {
        Add-XlsxConditionalFormat -Sheet $ws2 -Areas @([int[]]@(2, 3, $n2, 5)) -Rules @(
            [pscustomobject]@{ Operator = 5; Value = 0; Fill = $null; FontColor = $T.StatusFill['Fault']; Bold = $true }
        )
    }
    $keyW = Get-XRayFitWidth (@($summaryRows | ForEach-Object { $_[0] })) 36 110 3
    $w2 = @($keyW, 10, 10, 10, 12, 16, 12, 12, 12, 24)
    for ($c = 0; $c -lt $w2.Count; $c++) { $w2[$c] = [math]::Max([double]$w2[$c], (Get-XRayHeaderWidth ([string]$summaryRows[0][$c]))) }
    for ($c = 0; $c -lt $w2.Count; $c++) { Set-XlsxColumnWidth -Sheet $ws2 -Col ($c + 1) -Width ([double]$w2[$c]) }
    Set-XlsxView -Sheet $ws2 -SplitRow 1

    $wb.ActiveSheetIndex = 0
    Save-XlsxWorkbook -Workbook $wb -Path $savePath
}
Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
if (-not $NoOpen -and [bool]$cfg.OpenOutput) { Open-XRayOutput $OutputPath }
Write-Host '1 件の詳細を見るには、トレース ID のリンク先で Raw data をコピーし、2_ConvertJsonToExcel_Clipboard.bat を実行します。'
if ($script:TraceListInvalidRows -gt 0) {
    Write-Warning ('読み取れない行または値が {0} 件ありました。集計には、読み取れたデータだけを使っています。' -f $script:TraceListInvalidRows)
}
if ($script:TraceListInvalidRows -gt 0 -or $failedFiles -gt 0) { exit 3 }
exit 0
