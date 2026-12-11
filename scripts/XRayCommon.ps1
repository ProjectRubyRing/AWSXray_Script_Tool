# XRayCommon.ps1 - X-Ray調査ツール共通関数 (dot-source して使用)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

function Get-ToolRoot {
    return (Split-Path -Parent $PSScriptRoot)
}

function Get-ToolConfig {
    $cfg = @{ Region = 'ap-northeast-1'; TimelineBuckets = 40; SlowBorrowMs = 50; TraceListSortBy = 'InputOrder'; OpenOutput = $true }
    $path = Join-Path (Get-ToolRoot) 'config.psd1'
    if (Test-Path -LiteralPath $path) {
        $user = Import-PowerShellDataFile -LiteralPath $path
        foreach ($k in $user.Keys) { $cfg[$k] = $user[$k] }
    }
    return $cfg
}

# ---------------------------------------------------------------- JSON
function Resolve-ToolPath {
    # 相対パスを PowerShell のカレントフォルダ基準の絶対パスにする。
    # Excel の SaveAs や .NET の [IO.File] は PowerShell のカレントと異なるディレクトリを基準にするため、必ず絶対パスで渡す。
    param([Parameter(Mandatory)][string]$Path)
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function Get-ToolAnsiEncoding {
    # Windows の「ANSI」文字コード (日本語 Windows では CP932 / Shift_JIS)
    if ($PSVersionTable.PSEdition -eq 'Desktop') { return [System.Text.Encoding]::Default }
    try { return [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage) }
    catch { return [System.Text.Encoding]::GetEncoding(932) }
}

function Read-ToolTextFile {
    # テキストファイルを読む。BOM があればその文字コード、無ければ UTF-8 として厳密に読み、
    # UTF-8 として不正なバイト列なら ANSI (メモ帳の「ANSI」保存。日本語 Windows では Shift_JIS) として読み直す。
    # ([IO.File]::ReadAllText(path, UTF8) は不正なバイトを黙って U+FFFD に置き換え、日本語の見出しや値が文字化けする)
    param([Parameter(Mandatory)][string]$Path, [System.Text.Encoding]$Fallback)
    return (ConvertFrom-ToolTextBytes -Bytes ([IO.File]::ReadAllBytes($Path)) -Path $Path -Fallback $Fallback)
}

function ConvertFrom-ToolTextBytes {
    param([byte[]]$Bytes, [string]$Path, [System.Text.Encoding]$Fallback)
    $n = $Bytes.Length
    if ($n -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $n - 3) }
    if ($n -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $n - 2) }
    if ($n -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) { return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $n - 2) }
    $strict = [System.Text.UTF8Encoding]::new($false, $true)
    try { return $strict.GetString($bytes) } catch [System.Text.DecoderFallbackException] { Write-Verbose $_.Exception.Message }
    if ($null -eq $Fallback) { $Fallback = Get-ToolAnsiEncoding }
    Write-Warning ('{0} は UTF-8 ではないため {1} として読み込みました。文字化けする場合は UTF-8 で保存し直してください。' -f $Path, $Fallback.WebName)
    return $Fallback.GetString($bytes)
}

$script:JsonParserKind = $null
$script:XRayJsonReaderSource = @'
using System;
using System.Collections.Generic;
using System.Text.Json;
namespace XRayTool {
    // JSON を Dictionary<string,object> / object[] / long / decimal / double / string / bool / null に変換する。
    // 文字列は書かれたまま (日時に変換しない)。キーは大文字小文字を区別し、重複キーは後勝ち。
    public static class JsonReader {
        public static object Parse(string text) {
            var opt = new JsonDocumentOptions { MaxDepth = 1000, AllowTrailingCommas = true, CommentHandling = JsonCommentHandling.Skip };
            using (var doc = JsonDocument.Parse(text, opt)) { return Convert(doc.RootElement); }
        }
        static object Convert(JsonElement e) {
            switch (e.ValueKind) {
                case JsonValueKind.Object:
                    var d = new Dictionary<string, object>(StringComparer.Ordinal);
                    foreach (var p in e.EnumerateObject()) { d[p.Name] = Convert(p.Value); }
                    return d;
                case JsonValueKind.Array:
                    var list = new List<object>();
                    foreach (var x in e.EnumerateArray()) { list.Add(Convert(x)); }
                    return list.ToArray();
                case JsonValueKind.String: return e.GetString();
                case JsonValueKind.Number:
                    long n; if (e.TryGetInt64(out n)) { return n; }
                    decimal m; if (e.TryGetDecimal(out m)) { return m; }
                    return e.GetDouble();
                case JsonValueKind.True: return true;
                case JsonValueKind.False: return false;
                default: return null;
            }
        }
    }
}
'@
function ConvertFrom-JsonText {
    # Windows PowerShell 5.1: JavaScriptSerializer を使用 (大文字小文字違いのキーや巨大JSONでも失敗しにくい)
    # PowerShell 7 以降: JavaScriptSerializer (System.Web.Extensions) が無いため System.Text.Json (下の XRayTool.JsonReader) を使う。
    #   C# をコンパイルできない環境に限り ConvertFrom-Json -AsHashtable に戻す (7.4 以前では日時らしい文字列が変換される)。
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)
    if ($null -eq $script:JsonParserKind) {
        $script:JsonParserKind = 'Hashtable'
        # Windows PowerShell 5.1 の .NET Framework 専用。PowerShell 7 では
        # Add-Type が成功しても依存型が実行時にロードできない場合がある。
        if ($PSVersionTable.PSEdition -eq 'Desktop') {
            Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
            $script:JsonParserKind = 'JavaScriptSerializer'
        } else {
            # PowerShell 7.0〜7.4 の ConvertFrom-Json は日時らしい文字列を DateTime に変換してしまう
            # (例: "2026-12-10T04:45:00.123Z" → "12/10/2026 04:45:00"。ミリ秒とタイムゾーンが消える)。
            # System.Text.Json で値を書かれたまま (5.1 の JavaScriptSerializer と同じ形) 読む。
            # C# のコンパイルが使えない環境 (制約付き言語モードなど) では ConvertFrom-Json に戻す。
            try {
                if (-not ('XRayTool.JsonReader' -as [type])) { Add-Type -TypeDefinition $script:XRayJsonReaderSource -ErrorAction Stop }
                $script:JsonParserKind = 'SystemTextJson'
            } catch { Write-Verbose $_.Exception.Message }
        }
    }
    if ($script:JsonParserKind -eq 'JavaScriptSerializer') {
        $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
        $ser.MaxJsonLength = [int]::MaxValue
        $ser.RecursionLimit = 1000
        try { return , $ser.DeserializeObject($Text) }
        catch {
            # JavaScriptSerializer の例外には入力の全文が含まれることがある。
            throw 'JSON を解析できません。括弧や引用符、コピーした範囲を確認してください。'
        }
    }
    if ($script:JsonParserKind -eq 'SystemTextJson') { return , [XRayTool.JsonReader]::Parse($Text) }
    $p = @{ AsHashtable = $true; Depth = 1000 }
    # 日時らしい文字列を DateTime に変換させない (PowerShell 7.5 以降)
    if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { $p['DateKind'] = 'String' }
    return , (ConvertFrom-Json -InputObject $Text -NoEnumerate @p)
}

function Get-Val {
    param($Dict, [string]$Key)
    if (($Dict -is [System.Collections.IDictionary]) -and $Dict.ContainsKey($Key)) { return $Dict[$Key] }
    return $null
}

function Test-Truthy {
    param($Value)
    if ($Value -is [bool]) { return $Value }
    return $false
}

function ConvertTo-Double {
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [bool]) { return $null }
    if ($Value -is [string]) {
        if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
        $parsed = 0.0
        $ok = [double]::TryParse(
            $Value.Trim(),
            [System.Globalization.NumberStyles]::Float,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [ref]$parsed
        )
        if (-not $ok -or [double]::IsNaN($parsed) -or [double]::IsInfinity($parsed)) { return $null }
        return $parsed
    }
    try {
        $number = [double]$Value
        if ([double]::IsNaN($number) -or [double]::IsInfinity($number)) { return $null }
        return $number
    } catch { return $null }
}

function ConvertTo-ScalarText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [bool]) { if ($Value) { return 'true' } else { return 'false' } }
    if ($Value -is [System.IFormattable]) { return $Value.ToString($null, [System.Globalization.CultureInfo]::InvariantCulture) }
    return [string]$Value
}

# ---------------------------------------------------------------- トレース ID・トレース一覧テキスト
$script:IdRegex = '1-[0-9a-fA-F]{8}-[0-9a-fA-F]{24}'
# コンソールの一覧で列幅が狭いと、トレース ID の先頭が「...」(または '…') で省略されて表示される (例: ...cfifcaa6065bc2f6c06c6684)。
# コピーしたテキストにも省略記号がそのまま入るため、省略表記もトレース ID として受け付ける。
# 省略記号の位置は先頭・末尾・途中のいずれも許す。表示されている部分は 16 進数とは限らない (コンソールの描画・書体による) ので
# 英数字とハイフンを許し、省略記号を除いた長さが 8 文字以上のものだけを対象にする。
$script:EllipsisChars = '(?:\.{3}|' + [string][char]0x2026 + '|' + [string][char]0x22EF + ')'
$script:AbbrevIdRegex = '^(?:(?:' + $EllipsisChars + ')[0-9A-Za-z\-]+|[0-9A-Za-z\-]+(?:' + $EllipsisChars + ')|[0-9A-Za-z\-]+(?:' + $EllipsisChars + ')[0-9A-Za-z\-]+)$'
function Get-TraceIdKind {
    # 戻り値: 'full' (完全な ID) / 'abbreviated' (コンソールで省略表示された ID) / $null (トレース ID ではない)
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $t = $Text.Trim()
    if ($t -match ('^' + $IdRegex + '$')) { return 'full' }
    if ($t -match $AbbrevIdRegex) {
        $body = [regex]::Replace($t, $EllipsisChars, '')
        if ($body.Length -ge 8 -and $body.Length -lt 35 -and ($body -match '\d' -or $body -match '^[a-f-]+$')) { return 'abbreviated' }
    }
    return $null
}

function Split-LineCells {
    param([string]$Line)
    $cells = $Line -split "`t"
    if ($cells.Count -eq 1 -and $Line -match '\S\s{2,}\S') { $cells = $Line -split '\s{2,}' }
    return $cells
}

function Get-ClipboardContentKind {
    # クリップボードの内容を判定する。戻り値: 'json' (X-Ray Raw data らしい JSON) / 'tracelist' (トレース一覧の表) / $null (どちらでもない)
    # 判定だけを行い、JSON の妥当性の検査は保存処理で行う。
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $t = $Text.Trim() -replace '^[^\[\]{}]*\[JSON\]\s*', ''
    if ($t.StartsWith('{') -or $t.StartsWith('[')) { return 'json' }
    # 一覧: いずれかの行のセルがトレース ID (完全 / 省略表記) そのもの。URL や本文中の ID だけでは一覧とみなさない
    $n = 0
    foreach ($line in ($t -split "\r?\n")) {
        if ($n -ge 2000) { break }
        $n++
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $cells = @(Split-LineCells $line)
        if ($cells.Count -eq 1 -and $line.Contains(',')) { $cells = $line -split ',' }   # CSV
        foreach ($cell in $cells) {
            $kind = Get-TraceIdKind ($cell.Trim().Trim('"'))
            if ($null -ne $kind) { return 'tracelist' }
        }
    }
    if ($t.Contains('{') -and $t.Contains('"')) { return 'json' }
    return $null
}

# ---------------------------------------------------------------- X-Ray モデル
. (Join-Path $PSScriptRoot 'XRayAnalysis.ps1')

function Get-TraceObjects {
    # 入力JSON(ルート)から トレース単位の情報を取り出す
    # 対応形式: Raw data({Id,Duration,Segments:[{Id,Document}]}) / BatchGetTraces({Traces:[...]}) / セグメントドキュメント単体 / それらの配列
    param($Root)
    $result = [System.Collections.Generic.List[object]]::new()

    $addTrace = {
        param($t)
        if ($t -isnot [System.Collections.IDictionary]) {
            $result.Add([pscustomobject]@{
                    TraceId       = ''
                    Duration      = $null
                    LimitExceeded = $null
                    Docs          = ([System.Collections.Generic.List[object]]::new())
                    Error         = 'トレース要素が JSON オブジェクトではありません。'
                })
            return
        }
        $docs = [System.Collections.Generic.List[object]]::new()
        $parseError = $null
        $segIndex = 0
        try {
            foreach ($seg in @(Get-Val $t 'Segments')) {
                if ($seg -isnot [System.Collections.IDictionary]) { throw 'Segment が JSON オブジェクトではありません。' }
                if ($seg.ContainsKey('Document')) { $d = Get-Val $seg 'Document' } else { $d = $seg }
                if ($d -is [string]) { $d = ConvertFrom-JsonText $d }
                if ($d -isnot [System.Collections.IDictionary]) { throw 'Segment.Document が JSON オブジェクトではありません。' }
                if ([string]::IsNullOrWhiteSpace([string](Get-Val $d 'id'))) { throw 'Segment.Document に id がありません。' }
                $docs.Add($d)
                $segIndex++
            }
        } catch {
            # どのセグメントで何が起きたかを残す (例: Raw data のコピーが途中で切れて Document の JSON が壊れている)
            $parseError = ('Segments[{0}] の解析に失敗しました: {1}' -f $segIndex, $_.Exception.Message)
            $docs.Clear()
        }
        $result.Add([pscustomobject]@{
                TraceId       = [string](Get-Val $t 'Id')
                Duration      = ConvertTo-Double (Get-Val $t 'Duration')
                LimitExceeded = (Get-Val $t 'LimitExceeded')
                Docs          = $docs
                Error         = $parseError
            })
    }

    $items = @($Root)

    # 独立したセグメントの配列は trace_id ごとに分ける (ID 不明分は別扱い)。
    $looseTraces = [ordered]@{}
    foreach ($item in $items) {
        if ($item -isnot [System.Collections.IDictionary]) { & $addTrace $item; continue }
        if ($item.ContainsKey('Traces')) {
            foreach ($t in @($item['Traces'])) { & $addTrace $t }
            foreach ($tid in @(Get-Val $item 'UnprocessedTraceIds')) {
                if ($null -ne $tid) {
                    $result.Add([pscustomobject]@{ TraceId = [string]$tid; Duration = $null; LimitExceeded = $null; Docs = @(); Error = 'UnprocessedTraceIds: トレース未取得' })
                }
            }
        } elseif ($item.ContainsKey('Segments')) {
            & $addTrace $item
        } elseif ($item.ContainsKey('start_time') -or $item.ContainsKey('trace_id')) {
            $tid = [string](Get-Val $item 'trace_id')
            if (-not $looseTraces.Contains($tid)) {
                $looseTraces[$tid] = [System.Collections.Generic.List[object]]::new()
            }
            $looseTraces[$tid].Add($item)
        } else {
            $result.Add([pscustomobject]@{ TraceId = ''; Duration = $null; LimitExceeded = $null; Docs = @(); Error = '認識できないトレース要素です。' })
        }
    }
    foreach ($entry in $looseTraces.GetEnumerator()) {
        $result.Add([pscustomobject]@{ TraceId = [string]$entry.Key; Duration = $null; LimitExceeded = $null; Docs = $entry.Value; Error = $null })
    }
    if ($result.Count -eq 0) { throw 'X-Rayトレース形式(Segments / Traces / セグメントドキュメント)として認識できません。' }
    return , $result
}

function New-XRayNode {
    param($Doc, [string]$Kind, $Parent, $Nodes)

    # 性能: ノードごとに 20 回以上呼ぶ参照は Get-Val / Test-Truthy (PowerShell 関数呼び出し) を使わずに直接引く。
    # 辞書の存在しないキーは $null を返す (Hashtable / Dictionary とも)。入れ子は IDictionary のときだけ引く。
    $D = [System.Collections.IDictionary]
    $id = [string]$Doc['id']
    if ([string]::IsNullOrWhiteSpace($id)) { throw 'セグメント ID がありません。' }
    $http = $Doc['http']; $req = $null; $resp = $null
    if ($http -is $D) { $req = $http['request']; $resp = $http['response'] }
    if ($req -isnot $D) { $req = $null }
    if ($resp -isnot $D) { $resp = $null }
    $httpStatus = $null
    $rawStatus = $null; if ($null -ne $resp) { $rawStatus = $resp['status'] }
    if ($null -ne $rawStatus -and $rawStatus -isnot [bool]) {
        try { $httpStatus = [int]$rawStatus } catch { $httpStatus = $null }
    }

    $fault = $Doc['fault'] -is [bool] -and $Doc['fault']
    $err = $Doc['error'] -is [bool] -and $Doc['error']
    $thr = $Doc['throttle'] -is [bool] -and $Doc['throttle']
    $inProgress = $Doc['in_progress'] -is [bool] -and $Doc['in_progress']
    if ($null -ne $httpStatus) {
        if ($httpStatus -ge 500) { $fault = $true }
        elseif ($httpStatus -eq 429) { $thr = $true; $err = $true }
        elseif ($httpStatus -ge 400) { $err = $true }
    }
    $status = 'OK'
    if ($fault) { $status = 'Fault' } elseif ($thr) { $status = 'Throttle' } elseif ($err) { $status = 'Error' } elseif ($inProgress) { $status = 'Pending' }

    $origin = $Doc['origin']
    if (-not $origin) { $origin = $Doc['namespace'] }

    $aws = $Doc['aws']; if ($aws -isnot $D) { $aws = $null }
    $sql = $Doc['sql']; if ($sql -isnot $D) { $sql = $null }
    $resource = $null; if ($null -ne $req) { $resource = $req['url'] }
    if (-not $resource -and $null -ne $aws) {
        $op = $aws['operation']
        if ($op) {
            $target = $aws['table_name']
            if (-not $target) { $target = $aws['queue_url'] }
            if (-not $target) { $target = $aws['bucket_name'] }
            if (-not $target) { $target = $aws['function_name'] }
            $resource = [string]$op
            if ($target) { $resource = "$op ($target)" }
        }
    }
    if (-not $resource -and $null -ne $sql) { $resource = $sql['sanitized_query'] }
    if (-not $resource -and $null -ne $sql) { $resource = $sql['url'] }
    if (-not $resource) { $resource = $Doc['resource_arn'] }

    $parentId = [string]$Doc['parent_id']
    # 埋め込みサブセグメントは parent_id を持たないので、親ノードの ID を表示用に補う
    $hierarchyNote = ''
    if ($null -ne $Parent) {
        if ($parentId -and $parentId -ne $Parent.Id) {
            $hierarchyNote = "埋め込み先と parent_id が不一致 (入力値: $parentId)。埋め込み先を親として表示"
        }
        $parentId = $Parent.Id
    }
    $method = ''; if ($null -ne $req) { $method = [string]$req['method'] }

    $node = [pscustomobject]@{
        Id            = $id
        ParentId      = $parentId
        Name          = [string]$Doc['name']
        Kind          = $Kind
        Origin        = [string]$origin
        Start         = ConvertTo-Double $Doc['start_time']
        End           = ConvertTo-Double $Doc['end_time']
        InProgress    = $inProgress
        Status        = $status
        Method        = $method
        HttpStatus    = $httpStatus
        Resource      = [string]$resource
        Doc           = $Doc
        Children      = ([System.Collections.Generic.List[object]]::new())
        Parent        = $Parent
        Depth         = 0
        Order         = $Nodes.Count
        Row           = 0
        Category      = $null
        CategoryCode  = 0
        DurationMs    = $null
        SelfMs        = $null
        SelfIntervals = $null
        Note          = ''
        SlowBorrow    = $false
        SelfIncomplete = $false
        HierarchyNote = $hierarchyNote
    }
    $Nodes.Add($node)
    $subs = $Doc['subsegments']
    if ($null -eq $subs) { return $node }
    foreach ($sub in @($subs)) {
        if ($sub -is $D) {
            $child = New-XRayNode -Doc $sub -Kind 'Subsegment' -Parent $node -Nodes $Nodes
            $node.Children.Add($child)
        } elseif ($null -ne $sub) { throw 'subsegments に不正な要素があります。' }
    }
    return $node
}

function Add-FlatNode {
    param($Node, [int]$Depth, $Out, $Visited)
    if (-not $Visited.Add($Node)) { return }
    $Node.Depth = $Depth
    $Out.Add($Node)
    if ($Node.Children.Count -eq 0) { return }
    $kids = $Node.Children.ToArray()
    # 子が 2 つ以上のときだけ並べ替える (Sort-Object の起動コストが大きいため)。開始時刻の無いノードは末尾へ、同時刻は元の出現順を維持
    if ($kids.Count -gt 1) { $kids = @($kids | Sort-Object @{ Expression = { $null -eq $_.Start } }, Start, Order) }
    foreach ($c in $kids) { Add-FlatNode -Node $c -Depth ($Depth + 1) -Out $Out -Visited $Visited }
}

function Test-IsAncestor {
    param($CandidateAncestor, $Node)
    $cur = $Node
    $guard = [System.Collections.Generic.HashSet[object]]::new()
    while ($null -ne $cur -and $guard.Add($cur)) {
        if ([object]::ReferenceEquals($cur, $CandidateAncestor)) { return $true }
        $cur = $cur.Parent
    }
    return $false
}

function New-XRayTraceModel {
    param($TraceInfo, [string]$SourceName)

    if ($TraceInfo.Error) { throw $TraceInfo.Error }
    $nodes = [System.Collections.Generic.List[object]]::new()
    $tops = [System.Collections.Generic.List[object]]::new()
    foreach ($doc in $TraceInfo.Docs) {
        $kind = 'Segment'
        if ((Get-Val $doc 'type') -eq 'subsegment') { $kind = 'Subsegment' }
        $tops.Add((New-XRayNode -Doc $doc -Kind $kind -Parent $null -Nodes $nodes))
    }

    $idMap = @{}
    $traceId = $TraceInfo.TraceId
    foreach ($n in $nodes) {
        $docTraceId = [string](Get-Val $n.Doc 'trace_id')
        if ($docTraceId) {
            if ($traceId -and $traceId -ne $docTraceId) { throw 'トレース ID とセグメントの trace_id が一致しません。' }
            $traceId = $docTraceId
        }
        if ($idMap.ContainsKey($n.Id)) { throw ('セグメント ID が重複しています (二重集計防止): {0}' -f $n.Id) }
        $idMap[$n.Id] = $n
    }

    $roots = [System.Collections.Generic.List[object]]::new()
    foreach ($t in $tops) {
        if ($t.ParentId -and $idMap.ContainsKey($t.ParentId)) {
            $p = $idMap[$t.ParentId]
            # 自己参照や循環参照 (A -> B -> A) を作らないよう祖先チェックを行う
            if (-not (Test-IsAncestor -CandidateAncestor $t -Node $p)) {
                $t.Parent = $p
                $p.Children.Add($t)
                continue
            }
            $t.HierarchyNote = '循環を回避するため parent_id とのリンクを切断'
        } elseif ($t.ParentId) {
            $t.HierarchyNote = '親セグメントが入力に存在しないためルートとして表示'
        }
        $roots.Add($t)
    }

    $flat = [System.Collections.Generic.List[object]]::new()
    $visited = [System.Collections.Generic.HashSet[object]]::new()
    # 開始時刻の無いノードは末尾へ (Sort-Object は $null を先頭に並べるため)。同時刻は元の出現順を維持
    foreach ($r in @($roots | Sort-Object @{ Expression = { $null -eq $_.Start } }, Start, Order)) { Add-FlatNode -Node $r -Depth 0 -Out $flat -Visited $visited }
    foreach ($n in $nodes) { if (-not $visited.Contains($n)) { Add-FlatNode -Node $n -Depth 0 -Out $flat -Visited $visited } }

    $traceStart = $null; $traceEnd = $null
    foreach ($n in $flat) {
        if ($null -eq $n.Start -or ($null -ne $n.End -and $n.End -lt $n.Start)) { continue }
        $end = $n.End
        if ($null -eq $end) { $end = $n.Start }
        if ($null -eq $traceStart -or $n.Start -lt $traceStart) { $traceStart = $n.Start }
        if ($null -eq $traceEnd -or $end -gt $traceEnd) { $traceEnd = $end }
    }
    $totalMs = 0.0
    if ($null -ne $traceStart -and $null -ne $traceEnd) { $totalMs = ($traceEnd - $traceStart) * 1000.0 }

    return [pscustomobject]@{
        SourceName    = $SourceName
        TraceId       = $traceId
        JsonDuration  = $TraceInfo.Duration
        LimitExceeded = $TraceInfo.LimitExceeded
        Nodes         = $flat
        Roots         = $roots
        TraceStart    = $traceStart
        TotalMs       = $totalMs
    }
}

function ConvertTo-LocalTimeText {
    param($Epoch, [switch]$Utc)
    if ($null -eq $Epoch) { return '' }
    $ms = [math]::Round($Epoch * 1000)
    if ($ms -lt -62135596800000 -or $ms -gt 253402300799999) { return '' }
    $dt = [DateTimeOffset]::FromUnixTimeMilliseconds([long]$ms).UtcDateTime
    if (-not $Utc) { $dt = $dt.ToLocalTime() }
    return $dt.ToString('yyyy-MM-dd HH:mm:ss.fff', [System.Globalization.CultureInfo]::InvariantCulture)
}

$script:XRayKeyComparer = [StringComparer]::CurrentCultureIgnoreCase
function Get-XRaySortedKeys {
    # 辞書のキーを文字列として昇順に並べる (Sort-Object と同じ「カルチャ依存・大文字小文字を区別しない」順)。
    # 性能: Sort-Object のパイプラインは 1 回ごとの起動コストが大きく、属性の多いトレースで支配的だった。
    param($Dict)
    # ユーザー属性に Keys や Count があっても辞書本体のプロパティを参照する。
    $keys = [string[]]::new($Dict.psbase.Count)
    $i = 0
    foreach ($k in $Dict.psbase.Keys) { $keys[$i] = [string]$k; $i++ }
    if ($keys.Count -gt 1) { [Array]::Sort($keys, $script:XRayKeyComparer) }
    return , $keys
}

function Add-FlatRows {
    # 辞書/配列を「キーパス, 値」の行へ展開する (キーは昇順ソートして出力を決定的にする)
    param([string]$Prefix, $Value, $Rows)
    if ($Value -is [System.Collections.IDictionary]) {
        if ($Value.psbase.Count -eq 0) { $Rows.Add(@($Prefix, '{}')); return }
        foreach ($k in (Get-XRaySortedKeys $Value)) {
            $p = $k
            if ($Prefix) { $p = "$Prefix.$k" }
            $v = $Value[$k]
            # 文字列・数値などの末端は再帰呼び出しせずに追加する (関数呼び出しの回数を減らす)
            if (($v -is [System.Collections.IEnumerable]) -and -not ($v -is [string])) { Add-FlatRows -Prefix $p -Value $v -Rows $Rows }
            else { $Rows.Add(@($p, (ConvertTo-ScalarText $v))) }
        }
    } elseif (($Value -is [System.Collections.IEnumerable]) -and -not ($Value -is [string])) {
        $items = @($Value)
        if ($items.Count -eq 0) { $Rows.Add(@($Prefix, '[]')); return }
        $complex = $false
        foreach ($it in $items) {
            if (($it -is [System.Collections.IDictionary]) -or (($it -is [System.Collections.IEnumerable]) -and -not ($it -is [string]))) { $complex = $true; break }
        }
        if (-not $complex) {
            $texts = [string[]]::new($items.Count)
            for ($i = 0; $i -lt $items.Count; $i++) { $texts[$i] = ConvertTo-ScalarText $items[$i] }
            $Rows.Add(@($Prefix, ($texts -join ', ')))
        } else {
            for ($i = 0; $i -lt $items.Count; $i++) { Add-FlatRows -Prefix "$Prefix[$i]" -Value $items[$i] -Rows $Rows }
        }
    } else {
        $Rows.Add(@($Prefix, (ConvertTo-ScalarText $Value)))
    }
}

function Get-NodeDetailRows {
    param($Node)
    $skip = @('id', 'parent_id', 'name', 'start_time', 'end_time', 'subsegments', 'trace_id', 'type', 'cause')
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($k in (Get-XRaySortedKeys $Node.Doc)) {
        if ($skip -contains $k) { continue }
        $v = $Node.Doc[$k]
        if (($v -is [System.Collections.IEnumerable]) -and -not ($v -is [string])) { Add-FlatRows -Prefix $k -Value $v -Rows $rows }
        else { $rows.Add(@($k, (ConvertTo-ScalarText $v))) }
    }
    return $rows
}

function Get-NodeErrorRows {
    # 戻り値: @{ Type; Message; Stack } の配列。異常ノードと、例外が記録されたノード (ステータスOKでも) が対象。
    param($Node)
    $out = [System.Collections.Generic.List[object]]::new()
    $cause = Get-Val $Node.Doc 'cause'
    $hasExceptions = ($cause -is [System.Collections.IDictionary]) -and (@(Get-Val $cause 'exceptions' | Where-Object { $_ -is [System.Collections.IDictionary] }).Count -gt 0)
    if ($Node.Status -in @('OK', 'Pending') -and -not $hasExceptions) { return }
    $found = $false
    if ($cause -is [System.Collections.IDictionary]) {
        foreach ($ex in @(Get-Val $cause 'exceptions')) {
            if ($ex -isnot [System.Collections.IDictionary]) { continue }
            $found = $true
            $frames = @()
            foreach ($f in @(Get-Val $ex 'stack' | Select-Object -First 8)) {
                if ($f -is [System.Collections.IDictionary]) {
                    $loc = [string](Get-Val $f 'path')
                    $ln = Get-Val $f 'line'
                    if ($null -ne $ln) { $loc = '{0}:{1}' -f $loc, $ln }
                    $label = [string](Get-Val $f 'label')
                    if ($loc) { $frames += ('{0} ({1})' -f $label, $loc) } else { $frames += $label }
                }
            }
            $type = [string](Get-Val $ex 'type')
            if (-not $type) { $type = $Node.Status }
            $message = [regex]::Replace([string](Get-Val $ex 'message'), '\s+', ' ').Trim()
            $out.Add([pscustomobject]@{
                    Type    = $type
                    Message = $message
                    Stack   = ($frames -join ' <- ')
                })
        }
    }
    if (-not $found) {
        $msg = ''
        if ($null -ne $Node.HttpStatus) { $msg = "HTTP $($Node.HttpStatus)" }
        if ($cause -is [string]) { $msg = ("$msg cause=$cause").Trim() }
        $out.Add([pscustomobject]@{ Type = $Node.Status; Message = $msg; Stack = '' })
    }
    return $out.ToArray()
}

# ---------------------------------------------------------------- Excel 共通
function New-ExcelApplication {
    try {
        $xl = New-Object -ComObject Excel.Application
    } catch {
        throw "Excelを起動できませんでした。Windows版Excelがインストールされているか確認してください。 詳細: $($_.Exception.Message)"
    }
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false
    return $xl
}

function Close-ExcelApplication {
    param($Excel, $Workbook)
    try { if ($null -ne $Workbook) { $Workbook.Close($false) } } catch { Write-Verbose $_.Exception.Message }
    try { if ($null -ne $Excel) { $Excel.Quit() } } catch { Write-Verbose $_.Exception.Message }
    foreach ($o in @($Workbook, $Excel)) {
        if ($null -ne $o -and [System.Runtime.InteropServices.Marshal]::IsComObject($o)) { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

function New-XRayWorkbook {
    param($Excel, [int]$SheetCount)
    # SheetsInNewWorkbook は Excel のユーザー設定。対象ブックを作った時点で元に戻す。
    $original = $Excel.SheetsInNewWorkbook
    try {
        $Excel.SheetsInNewWorkbook = $SheetCount
        return , $Excel.Workbooks.Add()
    } finally { $Excel.SheetsInNewWorkbook = $original }
}

$script:ExcelMaxPathLength = 218   # Excel がブックを保存・開けるパスの最大長 (フォルダ + ファイル名)

function Get-AlternateOutputPath {
    # 出力先が使えない (Excel で開いている等) ときの代わりのファイル名: <名前>_<時刻>.xlsx
    param([string]$Path)
    $dir = Split-Path -Parent $Path
    $stem = [IO.Path]::GetFileNameWithoutExtension($Path)
    $ext = [IO.Path]::GetExtension($Path)
    $suffix = '_{0:HHmmss_fff}{1}' -f (Get-Date), $ext
    $maxStem = $script:ExcelMaxPathLength - (Join-Path $dir $suffix).Length
    if ($maxStem -lt 0) { throw '別名で保存できるパスの長さを超えています。-OutputPath で短いパスを指定してください。' }
    if ($stem.Length -gt $maxStem) {
        if ($maxStem -gt 0 -and [char]::IsHighSurrogate($stem[$maxStem - 1])) { $maxStem-- }
        $stem = $stem.Substring(0, $maxStem)
    }
    return (Join-Path $dir ($stem + $suffix))
}

function Write-XRayReportFile {
    # 戻り値: 実際に書き出したパス (通常は OutputPath。置換できなかったときは別名)
    param([string]$OutputPath, [switch]$Force, [scriptblock]$ExcelFactory, [scriptblock]$WriteWorkbook)
    # SaveAs が失敗しても既存レポートを残す。ブックを閉じてから同一フォルダ内で公開する。
    # 作業ファイル名は短くする (Excel はフォルダを含めて 218 文字を超えるパスに保存できない)。
    $savePath = Join-Path (Split-Path -Parent $OutputPath) ('.xray-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.xlsx')
    $longest = [math]::Max($savePath.Length, $OutputPath.Length)
    if ($longest -gt $script:ExcelMaxPathLength) {
        throw ('出力先のパスが長すぎます ({0} 文字。Excel の上限は {1} 文字)。ツールのフォルダを C:\XRayTool など短い場所へ移すか、-OutputPath で短いパスを指定してください: {2}' -f $longest, $script:ExcelMaxPathLength, $OutputPath)
    }
    $final = $OutputPath
    try {
        $xl = $null; $wb = $null
        try {
            if ($ExcelFactory) { $xl = & $ExcelFactory } else { $xl = New-ExcelApplication }
            $wb = & $WriteWorkbook $xl $savePath
        } finally { Close-ExcelApplication -Excel $xl -Workbook $wb }
        try {
            if ($Force -and [IO.File]::Exists($OutputPath)) {
                [IO.File]::Replace($savePath, $OutputPath, [System.Management.Automation.Language.NullString]::Value)
            } else { [IO.File]::Move($savePath, $OutputPath) }
        } catch [System.IO.IOException], [System.UnauthorizedAccessException] {
            # 既存の出力を Excel で開いたまま -Force で上書きしようとした場合など。作成済みの結果は捨てずに別名で残す。
            $final = Get-AlternateOutputPath $OutputPath
            [IO.File]::Move($savePath, $final)
            Write-Warning ('{0} を置き換えられませんでした (Excel で開いている可能性があります)。別名で保存しました: {1}' -f $OutputPath, $final)
        }
    } finally {
        if ([IO.File]::Exists($savePath)) { [IO.File]::Delete($savePath) }
    }
    return $final
}

function Open-XRayOutput {
    # 出力したブックを既定のアプリ (Excel) で開く。開けなくても出力は成功しているので警告だけにする。
    param([string]$Path)
    try {
        Invoke-Item -LiteralPath $Path
        Write-Host '出力したブックを Excel で開きます。(自動で開かない設定: config.psd1 の OpenOutput = $false)' -ForegroundColor DarkGray
    } catch {
        Write-Warning ('出力したブックを開けませんでした ({0})。エクスプローラーで開いてください: {1}' -f $_.Exception.Message, $Path)
    }
}

# セル文字列の整形が必要か (制御文字・改行・タブ) を関数呼び出しなしで判定するための正規表現
$script:XRayCtrlRegex = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F]')
$script:XRayAnyCtrlRegex = [regex]::new('[\x00-\x1F]')

function ConvertTo-CellText {
    # 長すぎないよう / 制御文字を除去してセル用文字列にする (数式化は Write-Rows -AsText で防止)
    # -SingleLine: 改行やタブを単一スペースに置換し、1行表示のセルで2行目以降が隠れるのを防ぐ
    param($Value, [switch]$SingleLine)
    if ($null -eq $Value) { return '' }
    $s = [string]$Value
    # 大半の値は整形不要。正規表現の置換を 2 回走らせずに返す
    if ($s.Length -le 32000 -and -not $script:XRayAnyCtrlRegex.IsMatch($s)) { return $s }
    $s = $script:XRayCtrlRegex.Replace($s, '')
    if ($SingleLine) { $s = [regex]::Replace($s, '[\r\n\t]+', ' ') }
    if ($s.Length -gt 32000) { $s = $s.Substring(0, 32000) + '...(truncated)' }
    return $s
}

function Get-XRayTextWidth {
    # 表示幅の目安 (Excel の列幅の単位 = 半角 1 文字)。全角・日本語は 2、太字は少し広めに見積もる
    param([string]$Text, [switch]$Bold)
    if (-not $Text) { return 0.0 }
    $asciiLength = [regex]::Replace($Text, '[^\x00-\x7F]+', '').Length
    $w = 2.0 * $Text.Length - $asciiLength
    if ($Bold) { $w *= 1.08 }
    return $w
}

function Get-XRayHeaderWidth {
    # 見出しセルが切れない最小幅。太字・右寄せの字下げ・フィルタ ボタン (▼) の分の余白を含む。
    param([string]$Text, [double]$Extra = 4.5)
    return [double][math]::Ceiling((Get-XRayTextWidth $Text -Bold) + $Extra)
}

function Get-XRayFitWidth {
    # 値の一覧から、切れずに読める列幅を決める (最小・最大でクランプ)
    param($Texts, [double]$Min, [double]$Max, [double]$Pad = 2.5, [switch]$Bold)
    $m = 0.0
    foreach ($t in $Texts) {
        $w = Get-XRayTextWidth ([string]$t) -Bold:$Bold
        if ($w + $Pad -ge $Max) { return $Max }
        if ($w -gt $m) { $m = $w }
    }
    $w = [math]::Ceiling($m + $Pad)
    if ($w -lt $Min) { $w = $Min }
    if ($w -gt $Max) { $w = $Max }
    return [double]$w
}

$script:GeneralFormat = $null
function Set-XRayGeneralFormat {
    # 「標準」書式にする。日本語版 Excel では NumberFormat = 'General' が COM エラーになる環境があるため、
    # 'General' → 'G/標準' (日本語ロケールの標準書式) の順に試し、成功した書式を覚えて以後はそれを使う。
    param($Range)
    if ($null -ne $script:GeneralFormat) { $Range.NumberFormat = $script:GeneralFormat; return }
    $jaGeneral = 'G/' + [string][char]0x6A19 + [char]0x6E96   # G/標準
    $lastErr = $null
    foreach ($f in @('General', $jaGeneral)) {
        try { $Range.NumberFormat = $f; $script:GeneralFormat = $f; return } catch { $lastErr = $_ }
    }
    throw $lastErr
}

function Write-Rows {
    # object[] の配列を (Row,Col) 起点で一括書き込みし、書き込んだ Range を返す
    # -AsText: 数式・日付・TRUE/FALSE への自動変換を防ぐため文字列書式 ('@') にする。
    #   ただし数値だけの列は数値のまま残す (文字列書式のセルに数値を入れると文字列として格納され、
    #   後から数値書式を当てても効かず、並べ替えも文字列順になるため)。
    #   文字列と数値が混在する列は、数値も文字列にして '@' で書き込む。
    # -HeaderRows: 先頭 n 行を見出しとして扱い、列の判定から除外する (見出しは常に文字列)。
    param($Ws, [int]$Row, [int]$Col, $Rows, [switch]$AsText, [int]$HeaderRows = 0)
    # 注意: この環境では @(List[object]) が失敗するため ToArray() を使う
    if ($Rows -is [System.Collections.Generic.List[object]]) { $list = $Rows.ToArray() } else { $list = @($Rows) }
    if ($list.Count -eq 0) { return $null }
    $maxC = 0
    foreach ($r in $list) { if ($r.Count -gt $maxC) { $maxC = $r.Count } }
    if ($maxC -eq 0) { return $null }
    if ($Row -lt 1 -or $Col -lt 1 -or ([long]$Row + $list.Count - 1) -gt 1048576 -or ([long]$Col + $maxC - 1) -gt 16384) { throw 'Excel の行数・列数上限を超えています。入力を分割してください。' }
    $arr = [object[,]]::new($list.Count, $maxC)
    for ($i = 0; $i -lt $list.Count; $i++) {
        $r = $list[$i]
        for ($j = 0; $j -lt $r.Count; $j++) {
            $v = $r[$j]
            if ($null -eq $v) { continue }
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
            if (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal]) -or ($v -is [single])) { $v = [double]$v }
            if ($v -is [string] -and ($v.Length -gt 32000 -or $script:XRayCtrlRegex.IsMatch($v))) { $v = ConvertTo-CellText $v }
            $arr[$i, $j] = $v
        }
    }
    $rng = $Ws.Range($Ws.Cells.Item($Row, $Col), $Ws.Cells.Item($Row + $list.Count - 1, $Col + $maxC - 1))
    if ($AsText) {
        $kinds = [string[]]::new($maxC)
        for ($j = 0; $j -lt $maxC; $j++) {
            $hasNum = $false; $hasOther = $false
            for ($i = $HeaderRows; $i -lt $list.Count; $i++) {
                $v = $arr[$i, $j]
                if ($null -eq $v) { continue }
                if ($v -is [double]) { $hasNum = $true } else { $hasOther = $true }
            }
            if ($hasNum -and -not $hasOther) { $kinds[$j] = 'num' } else { $kinds[$j] = 'text' }
            for ($i = 0; $i -lt $list.Count; $i++) {
                $v = $arr[$i, $j]
                if ($null -eq $v -or $v -is [string]) { continue }
                if ($kinds[$j] -eq 'text' -or $i -lt $HeaderRows) { $arr[$i, $j] = ConvertTo-ScalarText $v }
            }
        }
        $dataRow = $Row + $HeaderRows
        $lastRow = $Row + $list.Count - 1
        if ($HeaderRows -gt 0) {
            $Ws.Range($Ws.Cells.Item($Row, $Col), $Ws.Cells.Item($dataRow - 1, $Col + $maxC - 1)).NumberFormat = '@'
        }
        if ($dataRow -le $lastRow) {
            # 同じ種類の連続した列はまとめて 1 回で書式設定する (COM 呼び出しを減らす)
            $j = 0
            while ($j -lt $maxC) {
                $k = $j
                while ($k + 1 -lt $maxC -and $kinds[$k + 1] -eq $kinds[$j]) { $k++ }
                $fmtRng = $Ws.Range($Ws.Cells.Item($dataRow, $Col + $j), $Ws.Cells.Item($lastRow, $Col + $k))
                if ($kinds[$j] -eq 'text') { $fmtRng.NumberFormat = '@' } else { Set-XRayGeneralFormat $fmtRng }
                $j = $k + 1
            }
        }
    }
    $rng.Value2 = $arr
    return , $rng
}

function ConvertTo-ExcelColor {
    param([int]$R, [int]$G, [int]$B)
    return ($R + ($G * 256) + ($B * 65536))
}

function Format-XRayMs {
    # ミリ秒を短い表記にする (ロケールに依存しないよう InvariantCulture で整形)
    param([double]$Ms)
    $ci = [System.Globalization.CultureInfo]::InvariantCulture
    if ($Ms -ge 1000) { return ($Ms / 1000.0).ToString('0.###', $ci) + 's' }
    return $Ms.ToString('0.#', $ci) + 'ms'
}

# ---------------------------------------------------------------- 出力 Excel 共通のモノトーン テーマ
function Get-XRayTheme {
    $c = { param($r, $g, $b) ConvertTo-ExcelColor $r $g $b }
    return @{
        Font        = 'Meiryo UI'
        FontSize    = 10
        Ink         = (& $c 38 38 38)       # 本文
        Sub         = (& $c 118 118 118)    # 補足テキスト
        Faint       = (& $c 166 166 166)
        White       = (& $c 255 255 255)
        HeaderFill  = (& $c 38 38 38)       # 表ヘッダ (黒)
        LabelFill   = (& $c 243 243 243)    # 項目名
        GroupFill   = (& $c 246 246 246)    # セグメント行 (サービスの区切り)
        Rule        = (& $c 191 191 191)    # 罫線 (濃)
        Hair        = (& $c 228 228 228)    # 罫線 (淡)
        Tick        = (& $c 236 236 236)    # タイムラインの目盛り線
        InProgress  = (& $c 222 222 222)
        StatusFill  = @{
            'Fault'    = (& $c 158 42 43)
            'Error'    = (& $c 180 105 31)
            'Throttle' = (& $c 141 122 30)
            'Pending'  = (& $c 118 118 118)
        }
    }
}

function Set-XRayWorkbookFont {
    # ブックの既定フォント (標準スタイル) を揃える。失敗しても出力は続ける。
    param($Workbook, $Theme)
    # 組み込みスタイル名は日本語版 Excel では「標準」の場合があるため両方試す
    foreach ($styleName in @('Normal', '標準')) {
        try {
            $f = $Workbook.Styles.Item($styleName).Font
            $f.Name = $Theme.Font
            $f.Size = $Theme.FontSize
            return
        } catch { Write-Verbose $_.Exception.Message }
    }
}

function Set-XRaySheetView {
    # 目盛線を消し、必要なら行・列を固定する (ウィンドウ操作が使えない環境では無視)
    param($Workbook, $Ws, [int]$SplitRow = 0, [int]$SplitColumn = 0, [int]$Zoom = 0)
    try {
        $Ws.Activate()
        $win = $Workbook.Windows.Item(1)
        $win.DisplayGridlines = $false
        if ($Zoom -gt 0) { $win.Zoom = $Zoom }
        if ($SplitRow -gt 0 -or $SplitColumn -gt 0) {
            $win.FreezePanes = $false
            $win.SplitRow = $SplitRow
            $win.SplitColumn = $SplitColumn
            $win.FreezePanes = $true
        }
    } catch { Write-Verbose $_.Exception.Message }
}

function Add-XRayValueFormat {
    # 範囲に「セルの値 = Value」の条件付き書式 (塗り + 文字色) を追加する。
    # 行ごとに書式を当てるより COM 呼び出しが桁違いに少なく、大きなトレースでも速い。
    param($Range, $Value, $Fill, $FontColor, [switch]$Bold, [int]$Operator = 3)
    $formula = $null
    if ($Value -is [string]) { $formula = '="' + $Value.Replace('"', '""') + '"' } else { $formula = '=' + [string]$Value }
    $fc = $Range.FormatConditions.Add(1, $Operator, $formula)   # 1 = xlCellValue
    if ($null -ne $Fill) { $fc.Interior.Color = $Fill }
    if ($null -ne $FontColor) { $fc.Font.Color = $FontColor }
    if ($Bold) { $fc.Font.Bold = $true }
    return $fc
}

function ConvertTo-SafeSheetName {
    param([string]$Name, $Used)
    $n = ($Name -replace '[\x00-\x1F\\/\?\*\[\]:'']', '_').Trim()
    $n = $n.Trim("'")
    if (-not $n) { $n = 'Sheet' }
    # "History" は Excel の予約名でシート名に使えない
    if ($n -ieq 'History') { $n = 'History_' }
    if ($n.Length -gt 31) { $n = $n.Substring(0, 31) }
    $base = $n; $i = 2
    while ($Used -contains $n.ToLowerInvariant()) {
        $suffix = "_$i"
        $n = $base
        if ($n.Length + $suffix.Length -gt 31) { $n = $n.Substring(0, 31 - $suffix.Length) }
        $n = $n + $suffix
        $i++
    }
    [void]$Used.Add($n.ToLowerInvariant())
    return $n
}
