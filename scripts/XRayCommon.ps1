# XRayCommon.ps1 - X-Ray調査ツール共通関数 (dot-source して使用)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

function Get-ToolRoot {
    return (Split-Path -Parent $PSScriptRoot)
}

function Read-ToolDataFile {
    # 設定ファイル (.psd1) を読む。Import-PowerShellDataFile と同じく定数だけを許し、式やコマンドは実行しない (SafeGetValue)。
    # Import-PowerShellDataFile は Windows PowerShell 5.1 ではスクリプト モジュールの関数で、PowerShell 7 のウィンドウから .bat を
    # 実行した場合など PSModulePath が PowerShell 7 のモジュールを指していると「コマンドが見つからない」で失敗するため、構文解析で直接読む。
    # 文字コードは Read-ToolTextFile で判定する (BOM なしの UTF-8 で日本語のコメントを書き足しても文字化けで設定が崩れない)。
    param([Parameter(Mandatory)][string]$Path)
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseInput((Read-ToolTextFile -Path $Path), [ref]$tokens, [ref]$errors)
    if ($null -ne $errors -and $errors.Count -gt 0) { throw ('{0} の書き方が正しくありません ({1} 行目): {2}' -f $Path, $errors[0].Extent.StartLineNumber, $errors[0].Message) }
    $hash = $ast.Find({ param($a) $a -is [System.Management.Automation.Language.HashtableAst] }, $false)
    if ($null -eq $hash) { throw ('{0} に @{{ ... }} の設定がありません。' -f $Path) }
    return $hash.SafeGetValue()
}

function Get-ToolConfig {
    $cfg = @{ Region = 'ap-northeast-1'; TimelineBuckets = 40; SlowBorrowMs = 50; TraceListSortBy = 'InputOrder'; OpenOutput = $true; ClipboardSound = $true }
    $path = Join-Path (Get-ToolRoot) 'config.psd1'
    if (Test-Path -LiteralPath $path) {
        $user = Read-ToolDataFile -Path $path
        foreach ($k in $user.Keys) { $cfg[$k] = $user[$k] }
    }
    # 真偽の設定を 'false' のような文字列で書いても意図どおりにする ([bool]'false' は空でない文字列なので $true になる)
    foreach ($k in @('OpenOutput', 'ClipboardSound')) { $cfg[$k] = ConvertTo-ToolBool -Value $cfg[$k] -Name $k }
    return $cfg
}

function ConvertTo-ToolBool {
    param($Value, [string]$Name)
    if ($Value -is [bool]) { return $Value }
    if ($null -eq $Value) { return $false }
    $s = ([string]$Value).Trim()
    if ($s -match '^(?:true|\$true|1|yes|on)$') { return $true }
    if ($s -match '^(?:false|\$false|0|no|off|)$') { return $false }
    throw ('config.psd1 の {0} には $true または $false を指定してください (指定値: {1})' -f $Name, $s)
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

$script:DecimalTwo53 = [decimal]9007199254740992   # 2^53: これ未満の整数は double で正確に表せる
function ConvertTo-Double {
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [bool]) { return $null }
    if ($Value -is [decimal]) {
        # JSON の小数は decimal で読まれる (5.1 の JavaScriptSerializer / 7 の System.Text.Json)。Windows PowerShell 5.1 (.NET Framework) の
        # decimal → double 変換は最も近い double にならないことがある (エポック秒の時刻で約 4% が 1 ulp = 約 0.24 µs ずれ、
        # PowerShell 7 と所要・割合などの計算結果が変わっていた)。文字列を経由する double.Parse もまれに 1 ulp ずれる。
        # 整数部 (2^53 未満なら double で正確) と小数部に分けて変換し、和で 1 回だけ丸める (どちらのエディションでも最も近い double になる)。
        $int = [decimal]::Truncate($Value)
        if ($int -ne $Value -and [math]::Abs($int) -lt $script:DecimalTwo53) { return [double]$int + [double]($Value - $int) }
        return [double]$Value
    }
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
# 性能: 一覧の行・セルごとに使うため、正規表現は一度だけ作る (-match と同じく大文字小文字を区別しない)
$script:IdFullRx = [regex]::new('^' + $script:IdRegex + '$', 'IgnoreCase, CultureInvariant')
$script:RegionRx = [regex]::new('^[a-z]{2}(?:-[a-z]+)+-[0-9]+\z', 'IgnoreCase, CultureInvariant')
$script:AbbrevIdRx = [regex]::new($script:AbbrevIdRegex, 'IgnoreCase, CultureInvariant')
$script:EllipsisRx = [regex]::new($script:EllipsisChars)
$script:HexBodyRx = [regex]::new('^[a-f-]+$', 'IgnoreCase, CultureInvariant')
function Get-TraceIdKind {
    # 戻り値: 'full' (完全な ID) / 'abbreviated' (コンソールで省略表示された ID) / $null (トレース ID ではない)
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $t = $Text.Trim()
    if ($script:IdFullRx.IsMatch($t)) { return 'full' }
    if ($script:AbbrevIdRx.IsMatch($t)) {
        $body = $script:EllipsisRx.Replace($t, '')
        if ($body.Length -ge 8 -and $body.Length -lt 35 -and ($body -match '\d' -or $script:HexBodyRx.IsMatch($body))) { return 'abbreviated' }
    }
    return $null
}

function Get-XRayConsoleTraceUrl {
    # トレース詳細 (CloudWatch コンソールの X-Ray トレース) を開く URL。完全な X-Ray 形式の ID だけ。
    # 省略表記や不正な ID から URL は作らない (開いた先が別トレースや検索エラーになる)。
    param([string]$Region, [string]$TraceId)
    if ([string]::IsNullOrWhiteSpace($Region) -or [string]::IsNullOrWhiteSpace($TraceId)) { return $null }
    $id = $TraceId.Trim()
    if (-not $script:IdFullRx.IsMatch($id) -or -not $script:RegionRx.IsMatch($Region.Trim())) { return $null }
    return ('https://{0}.console.aws.amazon.com/cloudwatch/home?region={0}#xray:traces/{1}' -f $Region.Trim(), $id.ToLowerInvariant())
}

function Get-XRaySheetBaseName {
    # トレースのシート名の元にする文字列。1_SaveRawJsonFromClipboard が付けるファイル名 (<トレースID>.json) は 35 文字あり、
    # シート名の上限 (31 文字) で末尾が切れていた。コンソールの一覧は ID の先頭を省略して末尾を表示する (例: ...6065bc2f6c06c6684) ため、
    # ファイル名がトレース ID で始まるときは ID の末尾 24 桁 (乱数部) をシート名にする。それ以外のファイル名はそのまま使う。
    param([string]$Stem)
    $m = [regex]::Match($Stem, '^1-[0-9A-Fa-f]{8}-([0-9A-Fa-f]{24})(?:_|$)')
    if ($m.Success) { return $m.Groups[1].Value }
    return $Stem
}

function Split-LineCells {
    param([string]$Line)
    $cells = $Line -split "`t"
    if ($cells.Count -eq 1 -and $Line -match '\S\s{2,}\S') { $cells = $Line -split '\s{2,}' }
    return $cells
}

function Get-XRayClipboardJsonText {
    # 外側の括弧を維持する。切れた配列の中のオブジェクトだけを正常な入力として採用しない。
    param([string]$Text)
    $trim = $Text.Trim() -replace '^[^\[\]{}]*\[JSON\]\s*', ''
    $brackets = [char[]]'{}[]'
    $start = $trim.IndexOfAny($brackets)
    if ($start -lt 0) { throw 'JSON が見つかりません。Raw data 全体をコピーしてください。' }
    return $trim.Substring($start, $trim.LastIndexOfAny($brackets) - $start + 1)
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

# ---------------------------------------------------------------- クリップボードの監視 (1_SaveRawJsonFromClipboard)
# Windows API を C# 経由で使う。C# をコンパイルできない環境では使わず、従来の方法 (内容を読んで比べる) で動く。
#  - GetClipboardSequenceNumber: クリップボードが変わるたびに増える番号。番号が変わったときだけ内容を読む
#    (数 MB の Raw data を 0.5 秒ごとに読み直さない。同じ内容をコピーし直したことも分かる)。
#  - 簡易編集モードの無効化: 従来のコンソールでは、ウィンドウ内をクリックすると選択モードになって画面への出力が止まり、
#    その間は取り込みも止まる (気付かずにコピーした Raw data を取りこぼす)。取り込み中だけ無効にし、終了時に戻す。
$script:XRayClipboardWatchSource = @'
using System;
using System.Runtime.InteropServices;
namespace XRayTool {
    public static class ClipboardWatch {
        [DllImport("user32.dll")] static extern uint GetClipboardSequenceNumber();
        [DllImport("kernel32.dll")] static extern IntPtr GetStdHandle(int handle);
        [DllImport("kernel32.dll")] static extern bool GetConsoleMode(IntPtr handle, out uint mode);
        [DllImport("kernel32.dll")] static extern bool SetConsoleMode(IntPtr handle, uint mode);
        public static uint SequenceNumber() { return GetClipboardSequenceNumber(); }
        // 戻り値: 変更前のモード (変更しなかったときは -1)
        public static long DisableQuickEdit() {
            IntPtr h = GetStdHandle(-10);
            uint mode;
            if (h == IntPtr.Zero || h == new IntPtr(-1) || !GetConsoleMode(h, out mode)) return -1;
            if ((mode & 0x40u) == 0) return -1;
            if (!SetConsoleMode(h, (mode & ~0x40u) | 0x80u)) return -1;
            return mode;
        }
        public static void RestoreConsoleMode(long mode) {
            if (mode < 0) return;
            SetConsoleMode(GetStdHandle(-10), (uint)mode);
        }
    }
}
'@
function Test-XRayClipboardImport {
    # 自動取り込みで、読み取ったクリップボードの内容を取り込むか。
    # 内容が変わったとき・Enter (Force) のときに取り込む。更新番号で変化を調べているとき (UseSequence) は、
    # 同じ内容をコピーし直したときも取り込む (保存済みなら「保存済みです」と表示する)。
    # ただし 1 回のコピーで番号が続けて変わることがあるため、直前 (2 秒以内) に処理した内容と同じなら取り込まない。
    param([string]$Text, $LastText, [datetime]$LastAt, [datetime]$Now, [switch]$UseSequence, [switch]$Force)
    if ($Force) { return $true }
    if (-not [string]::Equals($Text, $LastText, [StringComparison]::Ordinal)) { return $true }
    return [bool]($UseSequence -and ($Now - $LastAt).TotalSeconds -ge 2)
}

function Initialize-XRayClipboardWatch {
    # 戻り値: 更新番号を使えるか
    try {
        if (-not ('XRayTool.ClipboardWatch' -as [type])) { Add-Type -TypeDefinition $script:XRayClipboardWatchSource -ErrorAction Stop }
        [void][XRayTool.ClipboardWatch]::SequenceNumber()
        return $true
    } catch {
        Write-Verbose ('クリップボードの更新番号を使えません (内容を比べて変化を調べます): {0}' -f $_.Exception.Message)
        return $false
    }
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
            # Segments が無い・null のトレースは「セグメントなし」として扱う (@($null) は要素 1 個の配列になり、不正な Segment と誤って報告していた)
            $segments = Get-Val $t 'Segments'
            if ($null -eq $segments) { $segments = @() }
            foreach ($seg in @($segments)) {
                if ($seg -isnot [System.Collections.IDictionary]) { throw 'Segment が JSON オブジェクトではありません。' }
                if ($seg.ContainsKey('Document')) { $d = Get-Val $seg 'Document' } else { $d = $seg }
                if ($d -is [string]) { $d = ConvertFrom-JsonText $d }
                if ($d -isnot [System.Collections.IDictionary]) { throw 'Segment.Document が JSON オブジェクトではありません。' }
                if ([string]::IsNullOrWhiteSpace([string](Get-Val $d 'id'))) { throw 'Segment.Document に id がありません。' }
                if ($seg.ContainsKey('Document') -and $seg['Id'] -and $seg['Id'] -ne $d['id']) {
                    throw 'Segment.Id と Document.id が不一致です。'
                }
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
    # Doc とその subsegments (入れ子) を親子関係つきのノードにして Nodes に追加する。戻り値: Doc のノード。
    # 性能: ノードごとの再帰呼び出し (PowerShell の関数呼び出しは重い) をせず、スタックで深さ優先にたどる。
    #   Order (Nodes に追加した順) と Children の並びは再帰で作った場合と同じ (前順・入力の出現順)。
    #   ノードごとに 20 回以上行う参照は Get-Val / Test-Truthy を使わずに直接引く。
    #   辞書の存在しないキーは $null を返す (Hashtable / Dictionary とも)。入れ子は IDictionary のときだけ引く。
    param($Doc, [string]$Kind, $Parent, $Nodes)
    $IDict = [System.Collections.IDictionary]
    $stack = [System.Collections.Generic.Stack[object]]::new()
    $stack.Push(@($Doc, $Kind, $Parent))
    $first = $null
    while ($stack.Count -gt 0) {
        $item = $stack.Pop()
        $src = $item[0]; $srcKind = $item[1]; $par = $item[2]
        $id = [string]$src['id']
        if ([string]::IsNullOrWhiteSpace($id)) { throw 'セグメント ID がありません。' }
        $http = $src['http']; $req = $null; $resp = $null
        if ($http -is $IDict) { $req = $http['request']; $resp = $http['response'] }
        if ($req -isnot $IDict) { $req = $null }
        if ($resp -isnot $IDict) { $resp = $null }
        $httpStatus = $null
        $rawStatus = $null; if ($null -ne $resp) { $rawStatus = $resp['status'] }
        if ($null -ne $rawStatus -and $rawStatus -isnot [bool]) {
            try { $httpStatus = [int]$rawStatus } catch { $httpStatus = $null }
        }

        $fault = $src['fault'] -is [bool] -and $src['fault']
        $err = $src['error'] -is [bool] -and $src['error']
        $thr = $src['throttle'] -is [bool] -and $src['throttle']
        $inProgress = $src['in_progress'] -is [bool] -and $src['in_progress']
        if ($null -ne $httpStatus) {
            if ($httpStatus -ge 500) { $fault = $true }
            elseif ($httpStatus -eq 429) { $thr = $true; $err = $true }
            elseif ($httpStatus -ge 400) { $err = $true }
        }
        $status = 'OK'
        if ($fault) { $status = 'Fault' } elseif ($thr) { $status = 'Throttle' } elseif ($err) { $status = 'Error' } elseif ($inProgress) { $status = 'Pending' }

        $origin = $src['origin']
        if (-not $origin) { $origin = $src['namespace'] }

        $aws = $src['aws']; if ($aws -isnot $IDict) { $aws = $null }
        $sql = $src['sql']; if ($sql -isnot $IDict) { $sql = $null }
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
        if (-not $resource) { $resource = $src['resource_arn'] }

        $parentId = [string]$src['parent_id']
        # 埋め込みサブセグメントは parent_id を持たないので、親ノードの ID を表示用に補う
        $hierarchyNote = ''
        if ($null -ne $par) {
            if ($parentId -and $parentId -ne $par.Id) {
                $hierarchyNote = "埋め込み先と parent_id が不一致 (入力値: $parentId)。埋め込み先を親として表示"
            }
            $parentId = $par.Id
        }
        $method = ''; if ($null -ne $req) { $method = [string]$req['method'] }

        $node = [pscustomobject]@{
            Id            = $id
            ParentId      = $parentId
            Name          = [string]$src['name']
            Kind          = $srcKind
            Origin        = [string]$origin
            Start         = ConvertTo-Double $src['start_time']
            End           = ConvertTo-Double $src['end_time']
            InProgress    = $inProgress
            Status        = $status
            Method        = $method
            HttpStatus    = $httpStatus
            Resource      = [string]$resource
            Doc           = $src
            Children      = ([System.Collections.Generic.List[object]]::new())
            Parent        = $par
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
        if ($null -eq $first) { $first = $node } else { $par.Children.Add($node) }
        $subs = $src['subsegments']
        if ($null -eq $subs) { continue }
        # 逆順に積み、入力の順に取り出す (子の追加順・Order を再帰版と同じにする)
        $list = @($subs)
        for ($k = $list.Count - 1; $k -ge 0; $k--) {
            $sub = $list[$k]
            if ($sub -is $IDict) { $stack.Push(@($sub, 'Subsegment', $node)) }
            elseif ($null -ne $sub) { throw 'subsegments に不正な要素があります。' }
        }
    }
    return $first
}

function Get-XRaySortedNodes {
    # ノードの配列を開始時刻順に並べて返す。開始時刻の無いノードは末尾、同時刻は出現順 (Order)。
    # 性能: Sort-Object は 1 回ごとの起動コストが大きく、子が 2 つ以上のノードが多いトレースで支配的だった。
    #   キーを (開始時刻, Order) の Tuple にして Array.Sort で並べる (Order は一意なので並びは決定的)。
    param([object[]]$Items)
    if ($Items.Count -gt 1) {
        $keys = [object[]]::new($Items.Count)
        for ($i = 0; $i -lt $Items.Count; $i++) {
            $s = $Items[$i].Start
            if ($null -eq $s) { $s = [double]::PositiveInfinity }
            $keys[$i] = [System.Tuple[double, int]]::new([double]$s, [int]$Items[$i].Order)
        }
        [Array]::Sort($keys, $Items)
    }
    return , $Items
}

function Add-FlatNode {
    # Node とその子孫を親子順 (前順) に Out へ追加し、深さ (Depth) を付ける。子は開始時刻順に並べる。
    # Visited: ノードの Order で引く bool 配列 (出力済みの印)。
    # 性能: 再帰呼び出しをせずスタックでたどる。ノード ([pscustomobject]) は HashSet で管理しない (ハッシュ値がすべて同じ)。
    param($Node, [int]$Depth, $Out, [bool[]]$Visited)
    $stack = [System.Collections.Generic.Stack[object]]::new()
    $stack.Push(@($Node, $Depth))
    while ($stack.Count -gt 0) {
        $item = $stack.Pop()
        $n = $item[0]
        if ($Visited[$n.Order]) { continue }
        $Visited[$n.Order] = $true
        $level = [int]$item[1]
        $n.Depth = $level
        $Out.Add($n)
        if ($n.Children.Count -eq 0) { continue }
        $kids = $n.Children.ToArray()
        if ($kids.Count -gt 1) { $kids = Get-XRaySortedNodes $kids }
        for ($i = $kids.Count - 1; $i -ge 0; $i--) { $stack.Push(@($kids[$i], ($level + 1))) }
    }
}

function Get-XRayTraceIdFast {
    # トレース ID の取得と、ID 重複・trace_id 不整合の検査だけを行う。New-XRayTraceModel と同じ理由で拒否する。
    # クリップボード保存と一覧の省略 ID 照合は、Excel 用のノード (HTTP・リソース・時刻) を作る必要がない。
    param($TraceInfo)
    if ($TraceInfo.Error) { throw $TraceInfo.Error }
    $traceId = [string]$TraceInfo.TraceId
    $seen = @{}
    $IDict = [System.Collections.IDictionary]
    $stack = [System.Collections.Generic.Stack[object]]::new()
    foreach ($doc in $TraceInfo.Docs) { if ($doc -is $IDict) { $stack.Push($doc) } }
    while ($stack.Count -gt 0) {
        $src = $stack.Pop()
        $id = [string]$src['id']
        if ([string]::IsNullOrWhiteSpace($id)) { throw 'セグメント ID がありません。' }
        if ($seen.ContainsKey($id)) { throw ('セグメント ID が重複しています (二重集計防止): {0}' -f $id) }
        $seen[$id] = $true
        $docTraceId = [string]$src['trace_id']
        if ($docTraceId) {
            if ($traceId -and $traceId -ne $docTraceId) { throw 'トレース ID とセグメントの trace_id が一致しません。' }
            $traceId = $docTraceId
        }
        $subs = $src['subsegments']
        if ($null -eq $subs) { continue }
        $list = @($subs)
        for ($k = 0; $k -lt $list.Count; $k++) {
            $sub = $list[$k]
            if ($sub -is $IDict) { $stack.Push($sub) }
            elseif ($null -ne $sub) { throw 'subsegments に不正な要素があります。' }
        }
    }
    return $traceId
}

function Get-XRayExceptionIndex {
    # トレース内の cause.exceptions[].id → 例外オブジェクト。別セグメントの "cause": "<id>" 参照を解決する。
    param($Nodes)
    $map = @{}
    $IDict = [System.Collections.IDictionary]
    foreach ($n in $Nodes) {
        $cause = $n.Doc['cause']
        if ($cause -isnot $IDict) { continue }
        $list = $cause['exceptions']
        if ($null -eq $list) { continue }
        foreach ($ex in @($list)) {
            if ($ex -isnot $IDict) { continue }
            $id = [string]$ex['id']
            if ($id -and -not $map.ContainsKey($id)) { $map[$id] = $ex }
        }
    }
    return $map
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
    # 埋め込みの親は必ず子より先に登録される。各ノードが属する木の根を Order で管理する。
    $component = [int[]]::new($nodes.Count)
    $traceId = $TraceInfo.TraceId
    foreach ($n in $nodes) {
        if ($null -eq $n.Parent) { $component[$n.Order] = $n.Order }
        else { $component[$n.Order] = $component[$n.Parent.Order] }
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
            # 未接続の $t は自分の木の根。同じ木への接続だけが循環になる。
            # 経路を圧縮するのは判定用の配列のみ。表示・自己時間用の親は変更しない。
            $rootOrder = $p.Order
            while ($component[$rootOrder] -ne $rootOrder) {
                $component[$rootOrder] = $component[$component[$rootOrder]]
                $rootOrder = $component[$rootOrder]
            }
            if ($rootOrder -ne $t.Order) {
                $component[$t.Order] = $rootOrder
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
    # 出力済みの印はノードの Order (0 始まりの出現順) で引く
    $visited = [bool[]]::new($nodes.Count)
    # 開始時刻の無いノードは末尾へ。同時刻は元の出現順を維持
    foreach ($r in (Get-XRaySortedNodes $roots.ToArray())) { Add-FlatNode -Node $r -Depth 0 -Out $flat -Visited $visited }
    foreach ($n in $nodes) { if (-not $visited[$n.Order]) { Add-FlatNode -Node $n -Depth 0 -Out $flat -Visited $visited } }

    $traceStart = $null; $traceEnd = $null; $hasDuration = $false
    foreach ($n in $flat) {
        if ($null -eq $n.Start -or ($null -ne $n.End -and $n.End -lt $n.Start)) { continue }
        $end = $n.End
        if ($null -eq $end) { $end = $n.Start }
        else { $hasDuration = $true }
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
        HasDuration   = $hasDuration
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

# 詳細属性に出さないキー (タイムラインの列に出すもの)。cause はエラー欄が要約だけなので、working_directory や
# 9 フレーム目以降を失わないよう詳細属性に残す。大文字小文字は区別しない
$script:XRayDetailSkipKeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@('id', 'parent_id', 'name', 'start_time', 'end_time', 'subsegments', 'trace_id', 'type'), [StringComparer]::OrdinalIgnoreCase)

function Get-NodeDetailRows {
    # ノードの属性 (http / aws / sql / annotations / metadata など) を「キー.パス, 値」の行に展開する。
    # 辞書のキーは昇順 (Get-XRaySortedKeys と同じ順。出力を決定的にする)、配列は [i] で展開し、値だけの配列は「, 」でつなぐ。
    # 性能: 入れ子ごとの再帰呼び出しと値ごとの ConvertTo-ScalarText 呼び出し (属性の多いトレースで数秒かかっていた) をせず、
    #   スタックで前順にたどり、値の文字列化もこの中で行う (ConvertTo-ScalarText と同じ規則)。
    param($Node)
    $rows = [System.Collections.Generic.List[object]]::new()
    $IDict = [System.Collections.IDictionary]; $IEnum = [System.Collections.IEnumerable]
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $cmp = $script:XRayKeyComparer
    $skip = $script:XRayDetailSkipKeys
    $doc = $Node.Doc
    $top = [System.Collections.Generic.List[string]]::new()
    foreach ($k in (Get-XRaySortedKeys $doc)) { if (-not $skip.Contains($k)) { $top.Add($k) } }
    # 展開中の入れ子 (辞書・配列) をフレームとして積む: @(接頭辞, キーまたは要素の配列, 次の位置, 辞書, 0=辞書 / 1=配列)。
    # 末端の値はフレームを作らずにその場で行にする。
    $frames = [System.Collections.Generic.Stack[object]]::new()
    $frames.Push([object[]]@('', $top.ToArray(), 0, $doc, 0))
    while ($frames.Count -gt 0) {
        $f = $frames.Peek()
        $list = $f[1]; $pos = $f[2]
        if ($pos -ge $list.Count) { [void]$frames.Pop(); continue }
        $f[2] = $pos + 1
        if ($f[4] -eq 0) {
            $k = $list[$pos]
            $p = $k; if ($f[0]) { $p = $f[0] + '.' + $k }
            $v = $f[3][$k]
        } else {
            $p = $f[0] + '[' + $pos + ']'
            $v = $list[$pos]
        }
        if ($v -is $IDict) {
            $cnt = $v.psbase.Count
            if ($cnt -eq 0) { $rows.Add(@($p, '{}')); continue }
            # ユーザー属性に Keys や Count があっても辞書本体のプロパティを参照する
            $ks = [string[]]::new($cnt); $j = 0
            foreach ($key in $v.psbase.Keys) { $ks[$j] = [string]$key; $j++ }
            if ($cnt -gt 1) { [Array]::Sort($ks, $cmp) }
            $frames.Push([object[]]@($p, $ks, 0, $v, 0))
        } elseif ($v -is $IEnum -and $v -isnot [string]) {
            $items = @($v)
            if ($items.Count -eq 0) { $rows.Add(@($p, '[]')); continue }
            $complex = $false
            foreach ($it in $items) { if ($it -is $IEnum -and $it -isnot [string]) { $complex = $true; break } }
            if ($complex) { $frames.Push([object[]]@($p, $items, 0, $null, 1)); continue }
            $texts = [string[]]::new($items.Count)
            for ($j = 0; $j -lt $items.Count; $j++) {
                $x = $items[$j]
                if ($null -eq $x) { $texts[$j] = '' }
                elseif ($x -is [string]) { $texts[$j] = $x }
                elseif ($x -is [bool]) { if ($x) { $texts[$j] = 'true' } else { $texts[$j] = 'false' } }
                elseif ($x -is [System.IFormattable]) { $texts[$j] = $x.ToString($null, $inv) }
                else { $texts[$j] = [string]$x }
            }
            $rows.Add(@($p, ($texts -join ', ')))
        } else {
            if ($null -eq $v) { $t = '' }
            elseif ($v -is [string]) { $t = $v }
            elseif ($v -is [bool]) { if ($v) { $t = 'true' } else { $t = 'false' } }
            elseif ($v -is [System.IFormattable]) { $t = $v.ToString($null, $inv) }
            else { $t = [string]$v }
            $rows.Add(@($p, $t))
        }
    }
    return $rows
}

function Get-NodeErrorRows {
    # 戻り値: @{ Type; Message; Stack } の配列。異常ノードと、例外が記録されたノード (ステータスOKでも) が対象。
    # ExceptionIndex: Get-XRayExceptionIndex の結果。cause が例外 ID の文字列なら、その例外の内容を出す。
    param($Node, $ExceptionIndex)
    $out = [System.Collections.Generic.List[object]]::new()
    $cause = $Node.Doc['cause']
    $referencedId = $null
    if ($cause -is [string] -and $ExceptionIndex -is [System.Collections.IDictionary] -and $ExceptionIndex.ContainsKey($cause)) {
        $referencedId = $cause
        $cause = @{ exceptions = @($ExceptionIndex[$cause]) }
    }
    $hasExceptions = $false
    if ($cause -is [System.Collections.IDictionary]) {
        $exList = $cause['exceptions']
        if ($null -ne $exList) {
            foreach ($ex in @($exList)) { if ($ex -is [System.Collections.IDictionary]) { $hasExceptions = $true; break } }
        }
    }
    $causeText = $Node.Doc['cause'] -is [string] -and -not [string]::IsNullOrWhiteSpace([string]$Node.Doc['cause'])
    if ($Node.Status -in @('OK', 'Pending') -and -not $hasExceptions -and -not $causeText) { return }
    $found = $false
    if ($cause -is [System.Collections.IDictionary]) {
        $exList = $cause['exceptions']
        if ($null -eq $exList) { $exList = @() }
        foreach ($ex in @($exList)) {
            if ($ex -isnot [System.Collections.IDictionary]) { continue }
            $found = $true
            $frames = [System.Collections.Generic.List[string]]::new()
            $stack = $ex['stack']
            $stackItems = @()
            if ($null -ne $stack) { $stackItems = @($stack) }
            # エラー欄は読みやすさのため 32 フレームまで。残りは詳細属性の cause に残る
            $limit = 32
            if ($stackItems.Count -lt $limit) { $limit = $stackItems.Count }
            for ($fi = 0; $fi -lt $limit; $fi++) {
                $f = $stackItems[$fi]
                if ($f -isnot [System.Collections.IDictionary]) { continue }
                $loc = [string]$f['path']
                $ln = $f['line']
                if ($null -ne $ln -and $ln -isnot [bool]) { $loc = '{0}:{1}' -f $loc, $ln }
                $label = [string]$f['label']
                if ($loc) { $frames.Add(('{0} ({1})' -f $label, $loc)) } else { $frames.Add($label) }
            }
            if ($stackItems.Count -gt 32) { $frames.Add(('… 他 {0} フレーム (詳細属性の cause を参照)' -f ($stackItems.Count - 32))) }
            $type = [string]$ex['type']
            if (-not $type) { $type = $Node.Status }
            $message = [regex]::Replace([string]$ex['message'], '\s+', ' ').Trim()
            if ($referencedId) { $message = ('{0} (cause 参照: {1})' -f $message, $referencedId).Trim() }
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

# ---------------------------------------------------------------- セル番地 (A1 形式)
# COM 呼び出しはプロセス間通信のため 1 回ごとに約 1 ms かかる。Range(Cells.Item(), Cells.Item()) は 1 つの範囲に 5 回の呼び出しになるので、
# 番地の文字列 (例: "B4:H20") で Range を 1 回で取得する (実測で約 9 倍速い)。番地の文字列は R1C1 参照形式の設定やロケールに関係なく A1 形式で解釈される。
$script:XRayColumnNames = & {
    $names = [string[]]::new(1025)
    for ($c = 1; $c -le 1024; $c++) {
        $n = $c; $name = ''
        while ($n -gt 0) { $r = ($n - 1) % 26; $name = [string][char](65 + $r) + $name; $n = [int][math]::Floor(($n - 1) / 26) }
        $names[$c] = $name
    }
    return , $names
}

function Get-XRayColumnName {
    param([int]$Column)
    if ($Column -ge 1 -and $Column -le 1024) { return $script:XRayColumnNames[$Column] }
    if ($Column -lt 1 -or $Column -gt 16384) { throw ('Excel の列番号の範囲外です: {0}' -f $Column) }
    $n = $Column; $name = ''
    while ($n -gt 0) { $r = ($n - 1) % 26; $name = [string][char](65 + $r) + $name; $n = [int][math]::Floor(($n - 1) / 26) }
    return $name
}

function Get-XRayAddress {
    # (行, 列) または (行1, 列1, 行2, 列2) を A1 形式の番地にする。行2 が 0 以下なら 1 セルの番地。
    param([int]$R1, [int]$C1, [int]$R2 = 0, [int]$C2 = 0)
    if ($R1 -lt 1 -or $R1 -gt 1048576 -or $R2 -gt 1048576) { throw ('Excel の行番号の範囲外です: {0} / {1}' -f $R1, $R2) }
    $names = $script:XRayColumnNames
    if ($C1 -ge 1 -and $C1 -le 1024) { $a = $names[$C1] } else { $a = Get-XRayColumnName $C1 }
    if ($R2 -le 0) { return $a + $R1 }
    if ($C2 -ge 1 -and $C2 -le 1024) { $b = $names[$C2] } else { $b = Get-XRayColumnName $C2 }
    return $a + $R1 + ':' + $b + $R2
}

function Get-XRayCell { param($Ws, [int]$R, [int]$C) return , $Ws.Range((Get-XRayAddress $R $C)) }
function Get-XRayRange { param($Ws, [int]$R1, [int]$C1, [int]$R2, [int]$C2) return , $Ws.Range((Get-XRayAddress $R1 $C1 $R2 $C2)) }

function Get-XRayAreaRanges {
    # 離れた複数の範囲 (@(行1, 列1, 行2, 列2) の一覧) を「,」区切りの番地にまとめた Range の一覧にする。
    # 同じ書式 (条件付き書式・塗り・罫線) を範囲ごとに設定するより COM 呼び出しが少ない。番地の文字列は 255 文字までなので分けて返す。
    param($Ws, $Areas)
    $out = [System.Collections.Generic.List[object]]::new()
    $sb = [System.Text.StringBuilder]::new()
    foreach ($a in $Areas) {
        $addr = Get-XRayAddress $a[0] $a[1] $a[2] $a[3]
        if ($sb.Length -gt 0 -and ($sb.Length + 1 + $addr.Length) -gt 250) { $out.Add($Ws.Range($sb.ToString())); [void]$sb.Clear() }
        if ($sb.Length -gt 0) { [void]$sb.Append(',') }
        [void]$sb.Append($addr)
    }
    if ($sb.Length -gt 0) { $out.Add($Ws.Range($sb.ToString())) }
    return , $out
}

function New-XRayLinkFormula {
    # HYPERLINK 関数の数式を作る。リンク先は URL、またはブック内の "#'シート名'!A1"。
    # Hyperlinks.Add はリンク 1 件ごとに COM を 3 回以上呼び (実測 1 件 4 ms 前後)、数千行の一覧で十数秒かかっていたため、
    # 数式を Write-Rows -FormulaColumns でまとめて書き込む。リンクの書式 (青・下線) は Excel が自動で付ける。
    # 数式中の文字列は 255 文字までなので、超える場合は $null (リンクなし) を返す。
    param([string]$Location, [string]$Text)
    if ([string]::IsNullOrEmpty($Location) -or $Location.Length -gt 255 -or $Text.Length -gt 255) { return $null }
    # 入力に同じ数式文字列があっても区別できるよう、生成したリンクだけに型名を持たせる。
    return [pscustomobject]@{
        PSTypeName = 'XRay.LinkFormula'
        Formula = '=HYPERLINK("' + $Location.Replace('"', '""') + '","' + $Text.Replace('"', '""') + '")'
    }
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
    if ($stem.Length -gt $maxStem) { $stem = Get-XRayTextPrefix $stem $maxStem }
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
                & (Join-Path $PSScriptRoot 'Replace-XRayFile.ps1') -TempPath $savePath -OutputPath $OutputPath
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

function Get-XRayTextPrefix {
    param([string]$Text, [int]$Length)
    if ($Text.Length -le $Length) { return $Text }
    if ($Length -gt 0 -and [char]::IsHighSurrogate($Text[$Length - 1])) { $Length-- }
    return $Text.Substring(0, $Length)
}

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
    if ($s.Length -gt 32000) { $s = (Get-XRayTextPrefix $s 32000) + '...(truncated)' }
    return $s
}

$script:XRayNonAsciiRegex = [regex]::new('[^\x00-\x7F]')

function Get-XRayTextWidth {
    # 表示幅の目安 (Excel の列幅の単位 = 半角 1 文字)。全角・日本語は 2、太字は少し広めに見積もる
    param([string]$Text, [switch]$Bold)
    if (-not $Text) { return 0.0 }
    $w = [double]$Text.Length
    if ($script:XRayNonAsciiRegex.IsMatch($Text)) { $w += $Text.Length - $script:XRayNonAsciiRegex.Replace($Text, '').Length }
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
    # 性能: 値ごとに Get-XRayTextWidth を呼ばず、同じ計算をここで行う (数千ノードで数秒かかっていた)
    $rx = $script:XRayNonAsciiRegex
    $boldFactor = 1.0; if ($Bold) { $boldFactor = 1.08 }
    $m = 0.0
    foreach ($t in $Texts) {
        $s = [string]$t
        $w = [double]$s.Length
        if ($w -gt 0 -and $rx.IsMatch($s)) { $w += $s.Length - $rx.Replace($s, '').Length }
        $w *= $boldFactor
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
    # -FormulaColumns: 数式を書き込む列 (Col から数えた 0 始まりの位置。-AsText と使う)。データ行は「標準」書式にし、
    #   New-XRayLinkFormula で生成したリンクだけ数式として書き込む。入力由来の文字列は必ず先頭に ' を付けて
    #   文字列として書き込む (日付や数値に自動変換させない)。
    # 文字列の先頭の ' は Excel が「文字列として扱う印」として取り除く (文字列書式のセルでも同じ)。先頭が ' の値は ' をもう 1 つ付けて元の値を保つ。
    param($Ws, [int]$Row, [int]$Col, $Rows, [switch]$AsText, [int]$HeaderRows = 0, [int[]]$FormulaColumns)
    # 注意: この環境では @(List[object]) が失敗するため ToArray() を使う
    if ($Rows -is [System.Collections.Generic.List[object]]) { $list = $Rows.ToArray() } else { $list = @($Rows) }
    $rowCount = $list.Count
    if ($rowCount -eq 0) { return $null }
    $maxC = 0
    foreach ($r in $list) { if ($r.Count -gt $maxC) { $maxC = $r.Count } }
    if ($maxC -eq 0) { return $null }
    if ($Row -lt 1 -or $Col -lt 1 -or ([long]$Row + $rowCount - 1) -gt 1048576 -or ([long]$Col + $maxC - 1) -gt 16384) { throw 'Excel の行数・列数上限を超えています。入力を分割してください。' }
    $isFormula = [bool[]]::new($maxC)
    if ($null -ne $FormulaColumns) { foreach ($fc in $FormulaColumns) { if ($fc -ge 0 -and $fc -lt $maxC) { $isFormula[$fc] = $true } } }
    # 列の種類の判定用 (データ行のみ): 数値 / 文字列 / その他 (真偽値など) があるか
    $hasNum = [bool[]]::new($maxC); $hasStr = [bool[]]::new($maxC); $hasObj = [bool[]]::new($maxC)
    $arr = [object[,]]::new($rowCount, $maxC)
    $ctrl = $script:XRayCtrlRegex
    $quote = [char]39
    # 性能: 数十万セルを回すため、最も多い文字列を最初に判定し、整形が必要な値だけ関数を呼ぶ
    for ($i = 0; $i -lt $rowCount; $i++) {
        $r = $list[$i]
        $isData = $i -ge $HeaderRows
        $n = $r.Count
        for ($j = 0; $j -lt $n; $j++) {
            $v = $r[$j]
            if ($null -eq $v) { continue }
            if ($isData -and $isFormula[$j] -and $v.PSObject.TypeNames[0] -eq 'XRay.LinkFormula') {
                $arr[$i, $j] = $v.Formula
                continue
            }
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
            if ($v -is [string]) {
                if ($v.Length -gt 32000 -or $ctrl.IsMatch($v)) { $v = ConvertTo-CellText $v }
                if ($isData -and $isFormula[$j]) {
                    $v = "'" + $v
                } else {
                    if ($v.Length -gt 0 -and $v[0] -eq $quote) { $v = "'" + $v }
                    if ($isData) { $hasStr[$j] = $true }
                }
            } elseif (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal]) -or ($v -is [single])) {
                $v = [double]$v
                if ($isData) { $hasNum[$j] = $true }
            } elseif ($isData) { $hasObj[$j] = $true }
            $arr[$i, $j] = $v
        }
    }
    $lastRow = $Row + $rowCount - 1
    $rng = $Ws.Range((Get-XRayAddress $Row $Col $lastRow ($Col + $maxC - 1)))
    if ($AsText) {
        $kinds = [string[]]::new($maxC)
        for ($j = 0; $j -lt $maxC; $j++) {
            if ($isFormula[$j]) { $kinds[$j] = 'formula' }
            elseif ($hasNum[$j] -and -not $hasStr[$j] -and -not $hasObj[$j]) { $kinds[$j] = 'num' }
            else { $kinds[$j] = 'text' }
            # 見出し行は常に文字列。文字列の列にある数値・真偽値などは文字列にする (変換の要らない列はデータ行を回らない)
            $upto = $HeaderRows
            if ($kinds[$j] -eq 'text' -and ($hasNum[$j] -or $hasObj[$j])) { $upto = $rowCount }
            if ($upto -gt $rowCount) { $upto = $rowCount }
            for ($i = 0; $i -lt $upto; $i++) {
                $v = $arr[$i, $j]
                if ($null -eq $v -or $v -is [string]) { continue }
                $arr[$i, $j] = ConvertTo-ScalarText $v
            }
        }
        $dataRow = $Row + $HeaderRows
        if ($HeaderRows -gt 0) {
            (Get-XRayRange $Ws $Row $Col ($dataRow - 1) ($Col + $maxC - 1)).NumberFormat = '@'
        }
        if ($dataRow -le $lastRow) {
            # 同じ種類の連続した列はまとめて 1 回で書式設定する (COM 呼び出しを減らす)。数式の列は「標準」
            $j = 0
            while ($j -lt $maxC) {
                $k = $j
                while ($k + 1 -lt $maxC -and $kinds[$k + 1] -eq $kinds[$j]) { $k++ }
                $fmtRng = Get-XRayRange $Ws $dataRow ($Col + $j) $lastRow ($Col + $k)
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
    if ($Ms -lt 1000) {
        $t = $Ms.ToString('0.#', $ci)
        # 999.95 以上は '0.#' の丸めで "1000" になる。目盛りに "1000ms" と "1.25s" が混在しないよう秒の表記にする
        if ([double]::Parse($t, $ci) -lt 1000) { return $t + 'ms' }
    }
    return ($Ms / 1000.0).ToString('0.###', $ci) + 's'
}

function Format-XRayMsText {
    # ミリ秒の値を、セル (表示形式 #,##0.0) と同じ表示の文字列にする (サマリなど文中に書く値に使う)。
    # セルには [math]::Round(値, 3) を書き込み、Excel は 15 桁の 10 進数として四捨五入して表示する (151.25 → 151.3)。
    # '{0:#,##0.0}' -f 値 は丸め前の値 (エポック秒の差による 1e-4 ms 程度の誤差を含む。例: 151.2499) を 2 進数のまま丸めるため、
    # サマリの文字列 (151.2) とタイムライン・Index のセル (151.3) が 0.1 ms 食い違うことがあった。
    # [decimal] へのキャストは PowerShell 7 では 2 進数の値をそのまま (12.3499999...) 変換するため、15 桁の文字列を経由する。
    param($Ms)
    if ($null -eq $Ms) { return '' }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $r = [math]::Round([double]$Ms, 3)
    try { $d = [decimal]::Parse($r.ToString('G15', $inv), [System.Globalization.NumberStyles]::Float, $inv) }
    catch { return $r.ToString('#,##0.0', [System.Globalization.CultureInfo]::CurrentCulture) }
    # decimal の書式は中間値を 0 から遠い方へ丸める (Excel の表示と同じ)。区切り文字は従来の -f と同じく現在のカルチャ
    return $d.ToString('#,##0.0', [System.Globalization.CultureInfo]::CurrentCulture)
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
    if ($null -ne $FontColor -or $Bold) {
        $font = $fc.Font   # Font の取得も COM 呼び出しなので 1 回にする
        if ($null -ne $FontColor) { $font.Color = $FontColor }
        if ($Bold) { $font.Bold = $true }
    }
    return $fc
}

function ConvertTo-SafeSheetName {
    param([string]$Name, $Used)
    $n = ($Name -replace '[\x00-\x1F\\/\?\*\[\]:'']', '_').Trim()
    $n = $n.Trim("'")
    if (-not $n) { $n = 'Sheet' }
    # "History" は Excel の予約名でシート名に使えない
    if ($n -ieq 'History') { $n = 'History_' }
    if ($n.Length -gt 31) { $n = Get-XRayTextPrefix $n 31 }
    $base = $n; $i = 2
    while ($Used -contains $n.ToLowerInvariant()) {
        $suffix = "_$i"
        $n = $base
        if ($n.Length + $suffix.Length -gt 31) { $n = Get-XRayTextPrefix $n (31 - $suffix.Length) }
        $n = $n + $suffix
        $i++
    }
    [void]$Used.Add($n.ToLowerInvariant())
    return $n
}
