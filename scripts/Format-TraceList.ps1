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
if ($Region -notmatch '^[a-z]{2}(?:-[a-z]+)+-\d+$') { throw "AWS リージョン名が不正です: $Region" }
$InputPath = @($InputPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim().Trim('"') })
$inputWasExplicit = $InputPath.Count -gt 0
if (-not $inputWasExplicit) { $InputPath = @(Join-Path (Join-Path $root 'input') 'tracelist') }
if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_TraceList_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
$OutputPath = Resolve-ToolPath $OutputPath
if (-not $ExcelFactory -and [IO.Path]::GetExtension($OutputPath) -ne '.xlsx') { throw '出力には .xlsx ファイルを指定してください。' }
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "既存の出力を上書きしません。別名を指定するか -Force を使ってください: $OutputPath" }

# トレース ID の判定 ($IdRegex / $EllipsisChars / Get-TraceIdKind) と Split-LineCells は XRayCommon.ps1 にある (クリップボード取り込みと共用)
$StatusRegex = '^(OK|Error|Fault|Throttle|Throttled|Pending|Partial|正常|エラー|障害|エラー率|スロットル)$'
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

function ConvertTo-Ms {
    param([string]$Text)
    $m = [regex]::Match($Text.Trim(), $TimeRegex, 'IgnoreCase')
    if (-not $m.Success) { return $null }
    $numStr = ($m.Groups[1].Value -replace ',', '') + $m.Groups[2].Value
    $v = ConvertTo-Double $numStr
    if ($null -eq $v -or $v -lt 0 -or $v -gt ([double]::MaxValue / 60000.0)) { return $null }
    switch ($m.Groups[3].Value.ToLowerInvariant()) {
        'min' { return $v * 60000.0 }
        'mins' { return $v * 60000.0 }
        's' { return $v * 1000.0 }
        'sec' { return $v * 1000.0 }
        'secs' { return $v * 1000.0 }
        'ms' { return $v }
        default { return $v / 1000.0 }
    }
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
        $mAge = [regex]::Match($c, '^(.*?)\s*\((' + $TimestampRegex + '[^)]*)\)$')
        if ($mAge.Success -and -not $e.Timestamp) {
            $e.Age = $mAge.Groups[1].Value.Trim()
            $e.Timestamp = $mAge.Groups[2].Value.Trim()
            continue
        }
        if ($c -match $StatusRegex -and -not $e.Status) { $e.Status = $c; continue }
        if ($c -match ('^' + $TimestampRegex) -and -not $e.Timestamp) { $e.Timestamp = $c; continue }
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
        while (-not $parser.EndOfData) {
            try { $values = $parser.ReadFields() }
            catch [Microsoft.VisualBasic.FileIO.MalformedLineException] { $invalid++; continue }
            if ($null -eq $values) { continue }
            $blank = $true
            foreach ($v in $values) { if (-not [string]::IsNullOrWhiteSpace($v)) { $blank = $false; break } }
            if ($blank) { continue }
            if ($values.Count -ne $header.Count) { $invalid++; continue }
            # 複数ページを追記したファイルには途中にも同じ見出しが入る。
            if ($values[$idColumn] -eq $header[$idColumn] -and [Collections.StructuralComparisons]::StructuralEqualityComparer.Equals($values, $header)) { continue }
            $e = ConvertTo-TraceEntry ([pscustomobject]@{ Source = $Source; Cells = @() })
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
                $field = $fields[$i] -replace 'Number$'
                if ($field -in @('ResponseMs', 'DurationMs', 'Code') -and $null -eq $e.$field) {
                    $other.Add(('不正な {0}: {1}' -f $header[$i], $v))
                    $script:TraceListInvalidRows++
                    Write-Warning ('{0}: 不正な {1} を欠測値として扱います。' -f $Source, $header[$i])
                } elseif ($field -in @('ResponseMs', 'DurationMs') -and $v -match '^<') {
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

function Read-TraceListEntries {
    param([string]$Text, [string]$Source, [switch]$Csv)
    if ($Csv) { Read-TabularTraceEntries -Text $Text -Source $Source -Delimiter ','; return }
    $lines = $Text -split "\r?\n"
    foreach ($first in $lines) {
        if ([string]::IsNullOrWhiteSpace($first)) { continue }
        # クリップボード経由で .txt に保存された CSV も、見出しがあれば列名で読む。
        foreach ($delimiter in @("`t", ',')) {
            if (-not $first.Contains($delimiter)) { continue }
            foreach ($label in $first.Split([char]$delimiter)) {
                if ($TraceListHeaders[$label.Trim().Trim('"')] -eq 'TraceId') {
                    Read-TabularTraceEntries -Text $Text -Source $Source -Delimiter $delimiter
                    return
                }
            }
        }
        break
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
            Read-TraceListEntries -Text $t -Source $f.Name -Csv:($f.Extension -eq '.csv')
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
                try { $id = (New-XRayTraceModel -TraceInfo $trace).TraceId }
                catch { Write-Warning ("ID の整合性を確認できません: {0}" -f $jf.Name); continue }
                if ($id -match ('^' + $IdRegex + '$') -and -not $known.ContainsKey($id)) {
                    $known[$id.ToLowerInvariant()] = 'input\json'
                }
            }
        }
    }
    foreach ($e in $entries) {
        if (-not $e.IdAbbreviated) { continue }
        $parts = @([regex]::Split($e.TraceId, $EllipsisChars))
        $prefix = ''; $suffix = ''
        if ($parts.Count -ge 2) {
            if ($parts[0]) { $prefix = $parts[0] }
            if ($parts[$parts.Count - 1]) { $suffix = $parts[$parts.Count - 1] }
        }
        $cands = @()
        # 表示されている部分が短すぎると偶然一致しやすいので、8 文字以上のときだけ照合する
        if (($prefix.Length + $suffix.Length) -ge 8) {
            $cands = @(foreach ($candidate in $known.Keys) {
                if ($candidate.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase) -and
                    $candidate.EndsWith($suffix, [StringComparison]::OrdinalIgnoreCase)) { $candidate }
            })
        }
        if ($cands.Count -eq 1) {
            $e.ResolvedId = $cands[0]
            $e.IdNote = ('省略表記 (完全な ID: {0} — {1} の ID と一意に一致。リンクはこの ID で作成)' -f $cands[0], $known[$cands[0]])
        } elseif ($cands.Count -gt 1) {
            $e.IdNote = ('省略表記 (完全な ID は不明: 一致する候補が {0} 件。リンクなし)' -f $cands.Count)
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
            Average = 0.0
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
        # ストリーミング平均: 大きな値でも、単純な総和のオーバーフローを避ける。
        $g.Average += ($e.ResponseMs - $g.Average) / $g.Times.Count
    }
}
$summaryRows = [System.Collections.Generic.List[object]]::new()
$summaryRows.Add(@('メソッド + URL(クエリ除く)', '件数', 'Fault', 'Error', 'Throttle', '平均応答[ms]', '最小[ms]', 'P95[ms]', '最大[ms]', '応答時間有効件数'))
foreach ($k in ($groups.Keys | Sort-Object { - $groups[$_].Count }, { $_ })) {
    $g = $groups[$k]
    $rt = $g.Times
    $avg = $null; $min = $null; $max = $null; $p95 = $null
    if ($rt.Count -gt 0) {
        $rt.Sort()
        $avg = [math]::Round($g.Average, 1)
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
    $no = 1
    foreach ($e in $entries) {
        $line = @($no, $e.TraceId, $e.Status, (ConvertTo-CellText $e.Timestamp -SingleLine), (ConvertTo-CellText $e.Age -SingleLine), $e.Method, (ConvertTo-CellText $e.Url -SingleLine),
                $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, (ConvertTo-CellText $e.Other -SingleLine), (ConvertTo-CellText $e.Source -SingleLine))
        if ($withIdNote) { $line += (ConvertTo-CellText $e.IdNote -SingleLine) }
        $rows.Add($line)
        $no++
    }
    # 見出し行を除いて列の種類を判定する (数値列は数値のまま書き込み、並べ替え・集計できるようにする)
    $rng = Write-Rows -Ws $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1
    $last = $rows.Count
    $ws.Range($ws.Cells.Item(2, 9), $ws.Cells.Item($last, 10)).NumberFormat = '#,##0.0_)'
    $ws.Range($ws.Cells.Item(2, 8), $ws.Cells.Item($last, 8)).NumberFormat = '0'
    $ws.Range($ws.Cells.Item(1, 9), $ws.Cells.Item(1, 10)).HorizontalAlignment = -4152
    $ws.Range($ws.Cells.Item(1, 9), $ws.Cells.Item(1, 10)).IndentLevel = 1
    $lo = $ws.ListObjects.Add(1, $rng, [System.Reflection.Missing]::Value, 1)
    $lo.Name = 'TraceList'
    $lo.TableStyle = 'TableStyleMedium1'   # モノトーン (黒の見出し + 淡いグレーの縞)

    # コンソールのトレース詳細へのリンク
    $base = 'https://{0}.console.aws.amazon.com/cloudwatch/home?region={0}#xray:traces/' -f $Region
    for ($i = 0; $i -lt $entries.Count; $i++) {
        # 省略表記の ID では正しい詳細画面を開けない。完全な ID と一意に一致した場合だけ、その ID でリンクを付ける
        $linkId = $entries[$i].TraceId
        if ($entries[$i].IdAbbreviated) {
            if (-not $entries[$i].ResolvedId) { continue }
            $linkId = $entries[$i].ResolvedId
        }
        $cell = $ws.Cells.Item($i + 2, 2)
        [void]$ws.Hyperlinks.Add($cell, ($base + $linkId), '', 'X-Rayトレース詳細を開く', [string]$entries[$i].TraceId)
    }

    # 条件付き書式 (ステータス / レスポンスコード)。英語・日本語どちらの表記でも色を付ける
    $statusRng = $ws.Range($ws.Cells.Item(2, 3), $ws.Cells.Item($last, 3))
    $pairs = @(
        @('Fault', 'Fault'), @('障害', 'Fault'),
        @('Error', 'Error'), @('エラー', 'Error'),
        @('Throttle', 'Throttle'), @('Throttled', 'Throttle'), @('スロットル', 'Throttle'),
        @('Pending', 'Pending'), @('Partial', 'Pending')
    )
    foreach ($p in $pairs) {
        [void](Add-XRayValueFormat -Range $statusRng -Value $p[0] -Fill $T.StatusFill[$p[1]] -FontColor $T.White -Bold)
    }
    $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($last, 1)).HorizontalAlignment = -4108
    $ws.Range($ws.Cells.Item(1, 3), $ws.Cells.Item($last, 3)).HorizontalAlignment = -4108
    $ws.Range($ws.Cells.Item(1, 6), $ws.Cells.Item($last, 6)).HorizontalAlignment = -4108
    $codeRng = $ws.Range($ws.Cells.Item(2, 8), $ws.Cells.Item($last, 8))
    [void](Add-XRayValueFormat -Range $codeRng -Value 500 -Operator 7 -Fill $null -FontColor $T.StatusFill['Fault'] -Bold)   # 7 = xlGreaterEqual
    $ws.Range($ws.Cells.Item(1, 8), $ws.Cells.Item($last, 8)).HorizontalAlignment = -4108

    # 列幅を内容に合わせて自動調整 (長い URL やその他・ソース名が途中で切れないように)
    $urlW = Get-XRayFitWidth (@('URL') + @($entries | ForEach-Object { $_.Url })) 30 110 3
    $ipW = Get-XRayFitWidth (@('クライアントIP') + @($entries | ForEach-Object { $_.ClientIp })) 16 42 3
    $otherW = Get-XRayFitWidth (@('その他') + @($entries | ForEach-Object { $_.Other })) 14 60 3
    $srcW = Get-XRayFitWidth (@('ソース') + @($entries | ForEach-Object { $_.Source })) 18 48 3
    $w = @(6, 38, 12, 22, 12, 10, $urlW, 18, 22, 15, $ipW, $otherW, $srcW)
    if ($withIdNote) { $w += (Get-XRayFitWidth (@('ID表記') + @($entries | ForEach-Object { $_.IdNote })) 20 80 3) }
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
        $ws2.Range($ws2.Cells.Item(2, 2), $ws2.Cells.Item($n2, 5)).NumberFormat = '#,##0_)'
        $ws2.Range($ws2.Cells.Item(2, 6), $ws2.Cells.Item($n2, 9)).NumberFormat = '#,##0.0_)'
        $ws2.Range($ws2.Cells.Item(1, 2), $ws2.Cells.Item(1, 9)).HorizontalAlignment = -4152
        $ws2.Range($ws2.Cells.Item(1, 2), $ws2.Cells.Item(1, 9)).IndentLevel = 1
    }
    $lo2 = $ws2.ListObjects.Add(1, $rng2, [System.Reflection.Missing]::Value, 1)
    $lo2.Name = 'TraceSummary'
    $lo2.TableStyle = 'TableStyleMedium1'
    if ($n2 -ge 2) {
        $errCols = $ws2.Range($ws2.Cells.Item(2, 3), $ws2.Cells.Item($n2, 5))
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
Write-Host '次の手順: 気になるトレースIDのリンクを開き、Raw data をコピー → 1_SaveRawJsonFromClipboard.bat → 2_ConvertJsonToExcel.bat'
if ($script:TraceListInvalidRows -gt 0) {
    Write-Warning ('入力に不正な行または項目が {0} 件ありました。集計は有効なデータのみです。' -f $script:TraceListInvalidRows)
}
if ($script:TraceListInvalidRows -gt 0 -or $failedFiles -gt 0) { exit 3 }
exit 0
