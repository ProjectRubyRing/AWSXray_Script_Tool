# XRayCommon.ps1 - X-Ray調査ツール共通関数 (dot-source して使用)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

if (-not $script:XlsxSerializerSource) { . "$PSScriptRoot\XRayNative.ps1" }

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
    $stmts = $ast.EndBlock.Statements
    if ($null -ne $ast.BeginBlock -or $null -ne $ast.ProcessBlock -or $null -eq $stmts -or $stmts.Count -ne 1) {
        throw ('{0} には @{{ ... }} の設定だけを記述してください。' -f $Path)
    }
    $pipe = $stmts[0] -as [System.Management.Automation.Language.PipelineAst]
    $expr = if ($null -ne $pipe -and $pipe.PipelineElements.Count -eq 1) { $pipe.PipelineElements[0] -as [System.Management.Automation.Language.CommandExpressionAst] } else { $null }
    $hash = if ($null -ne $expr) { $expr.Expression -as [System.Management.Automation.Language.HashtableAst] } else { $null }
    if ($null -eq $hash) { throw ('{0} に @{{ ... }} の設定がありません。' -f $Path) }
    try { return $hash.SafeGetValue() }
    catch { throw ('{0} には定数 (文字列・数値・$true/$false・配列) のみ指定できます: {1}' -f $Path, $_.Exception.Message) }
}

function Get-ToolConfig {
    $cfg = @{
        Region = 'ap-northeast-1'; TimelineBuckets = 40; SlowBorrowMs = 50; TraceListSortBy = 'InputOrder'; OpenOutput = $true; ClipboardSound = $true; TraceMap = $true
        FrontServices = @(); BackServices = @(); ClientServices = @()
    }
    $path = Join-Path (Get-ToolRoot) 'config.psd1'
    if (Test-Path -LiteralPath $path) {
        $user = Read-ToolDataFile -Path $path
        foreach ($k in $user.get_Keys()) { $cfg[$k] = $user[$k] }
    }
    # 真偽の設定を 'false' のような文字列で書いても意図どおりにする ([bool]'false' は空でない文字列なので $true になる)
    foreach ($k in @('OpenOutput', 'ClipboardSound', 'TraceMap')) { $cfg[$k] = ConvertTo-ToolBool -Value $cfg[$k] -Name $k }
    foreach ($k in @('TimelineBuckets', 'SlowBorrowMs')) {
        $number = ConvertTo-Double $cfg[$k]
        if ($null -eq $number) { throw ('config.psd1 の {0} には数値を指定してください (指定値: {1})' -f $k, $cfg[$k]) }
        $cfg[$k] = $number
    }
    foreach ($k in @('FrontServices', 'BackServices', 'ClientServices')) { $cfg[$k] = ConvertTo-ToolNameList -Value $cfg[$k] -Name $k }
    return $cfg
}

function ConvertTo-ToolNameList {
    # サービス名の一覧の設定 (例: @('*front*', 'web-app')) を文字列の配列にする。1 つだけなら 'web-app' のように配列にしなくてもよい。空・$null は指定なし
    param($Value, [string]$Name)
    $names = @(foreach ($v in @($Value)) {
            if ($null -eq $v) { continue }
            if ($v -isnot [string]) { throw ('config.psd1 の {0} には、サービス名を @(''front-app'', ''*-web'') の形で指定してください (指定値: {1})' -f $Name, $v) }
            if ($v.Trim()) { $v.Trim() }
        })
    return , [string[]]$names
}

function ConvertTo-ToolBool {
    param($Value, [string]$Name)
    if ($Value -is [bool]) { return $Value }
    if ($null -eq $Value) { return $false }
    $s = ([string]$Value).Trim()
    if ($s -match '^(?:true|\$true|1|yes|on)\z') { return $true }
    if ($s -match '^(?:false|\$false|0|no|off|)\z') { return $false }
    throw ('config.psd1 の {0} には $true または $false を指定してください (指定値: {1})' -f $Name, $s)
}

# ---------------------------------------------------------------- JSON
function Resolve-ToolPath {
    # 相対パスを PowerShell のカレントフォルダ基準の絶対パスにする。
    # .NET の [IO.File] は PowerShell のカレントと異なるディレクトリを基準にするため、必ず絶対パスで渡す。
    # ワイルドカード文字 ([ ] や `) を含むファイル名をそのまま扱うため GetUnresolvedProviderPathFromPSPath は使わない。
    param([Parameter(Mandatory)][string]$Path)
    if ([IO.Path]::IsPathRooted($Path)) {
        if ($Path -match '^[A-Za-z]:[^\\/]') {
            return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        }
        # "\フォルダ\ファイル" (ドライブ名なし) も、.NET のカレントではなく PowerShell のカレントのドライブを基準にする
        if ([IO.Path]::DirectorySeparatorChar -eq '\' -and $Path -match '^[\\/](?![\\/])') {
            $drive = [IO.Path]::GetPathRoot($ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath)
            return [IO.Path]::GetFullPath([IO.Path]::Combine($drive, $Path.TrimStart([char[]]'\/')))
        }
        return [IO.Path]::GetFullPath($Path)
    }
    return [IO.Path]::GetFullPath([IO.Path]::Combine($ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath, $Path))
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
    if ($n -ge 4 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE -and $Bytes[2] -eq 0x00 -and $Bytes[3] -eq 0x00) { return [System.Text.Encoding]::UTF32.GetString($Bytes, 4, $n - 4) }
    if ($n -ge 4 -and $Bytes[0] -eq 0x00 -and $Bytes[1] -eq 0x00 -and $Bytes[2] -eq 0xFE -and $Bytes[3] -eq 0xFF) { return ([System.Text.UTF32Encoding]::new($true, $true)).GetString($Bytes, 4, $n - 4) }
    if ($n -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { return [System.Text.Encoding]::UTF8.GetString($Bytes, 3, $n - 3) }
    if ($n -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($Bytes, 2, $n - 2) }
    if ($n -ge 2 -and $Bytes[0] -eq 0xFE -and $Bytes[1] -eq 0xFF) { return [System.Text.Encoding]::BigEndianUnicode.GetString($Bytes, 2, $n - 2) }
    $strict = [System.Text.UTF8Encoding]::new($false, $true)
    try { return $strict.GetString($Bytes) } catch [System.Text.DecoderFallbackException] { Write-Verbose $_.Exception.Message }
    if ($null -eq $Fallback) { $Fallback = Get-ToolAnsiEncoding }
    Write-Warning ('{0} は UTF-8 ではないため {1} として読み込みました。文字化けする場合は UTF-8 で保存し直してください。' -f $Path, $Fallback.WebName)
    return $Fallback.GetString($Bytes)
}

$script:JsonParserKind = $null
function ConvertFrom-JsonText {
    # Windows PowerShell 5.1: JavaScriptSerializer を使用 (大文字小文字違いのキーや巨大JSONでも失敗しにくい)
    # PowerShell 7 以降: JavaScriptSerializer (System.Web.Extensions) が無いため System.Text.Json (XRayNative.ps1 の XRayTool.JsonReader) を使う。
    #   C# をコンパイルできない環境に限り ConvertFrom-Json -AsHashtable に戻す (7.4 以前では日時らしい文字列が変換される)。
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)
    if ($null -eq $script:JsonParserKind) {
        $script:JsonParserKind = 'Hashtable'
        Wait-XRayNativeCompile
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
                if (-not ('XRayTool.JsonReader' -as [type])) {
                    # 裏でコンパイルしていないとき: Excel の書き出しの C# もこの後で必ず使うので、1 回のコンパイルにまとめる (2 回に分けると約 0.2 秒長い)
                    if (-not ('XRayTool.XlsxSheetWriter' -as [type])) {
                        try { Add-Type -TypeDefinition ($script:XRayJsonReaderSource + "`n" + $script:XlsxSerializerSource) -ErrorAction Stop } catch { Write-Verbose $_.Exception.Message }
                    }
                    if (-not ('XRayTool.JsonReader' -as [type])) { Add-Type -TypeDefinition $script:XRayJsonReaderSource -ErrorAction Stop }
                }
                $script:JsonParserKind = 'SystemTextJson'
            } catch { Write-Verbose $_.Exception.Message }
        }
    }
    if ($script:JsonParserKind -eq 'JavaScriptSerializer') {
        $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
        $ser.MaxJsonLength = [int]::MaxValue
        $ser.RecursionLimit = 1000
        # JavaScriptSerializer は "\/Date(12345)\/" を文字列ではなく DateTime に変換してしまう。
        # RFC 8259 上で同一文字を表す "\u002fDate(" に置き換えて PowerShell 7 (System.Text.Json) と結果を揃える。
        $inputJson = $Text
        if ($inputJson.IndexOf('\/Date(', [StringComparison]::Ordinal) -ge 0) {
            $inputJson = [regex]::Replace($inputJson, '(?<!\\)((?:\\\\)*)\\/Date\(', '$1\u002fDate(')
        }
        try { return , $ser.DeserializeObject($inputJson) }
        catch {
            # JavaScriptSerializer の例外には入力の全文が含まれることがある。位置 "(123)" だけを取り出す
            $where = ''
            $m = [regex]::Match($_.Exception.GetBaseException().Message, '\((\d+)\)')
            if ($m.Success) { $where = ' ({0} 文字目付近)' -f $m.Groups[1].Value }
            throw (Get-XRayJsonErrorText $where)
        }
    }
    if ($script:JsonParserKind -eq 'SystemTextJson') {
        try { return , [XRayTool.JsonReader]::Parse($Text) }
        catch {
            # 英語の例外 (PowerShell の呼び出しエラーの文も付く) をそのまま見せず、5.1 と同じ文に位置を添える
            $ex = $_.Exception.GetBaseException()
            $where = ''
            if ($ex -is [System.Text.Json.JsonException] -and $null -ne $ex.LineNumber) { $where = ' ({0} 行目の {1} バイト目付近)' -f ($ex.LineNumber + 1), ($ex.BytePositionInLine + 1) }
            throw (Get-XRayJsonErrorText $where)
        }
    }
    $p = @{ AsHashtable = $true; Depth = 1000 }
    # 日時らしい文字列を DateTime に変換させない (PowerShell 7.5 以降)
    if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { $p['DateKind'] = 'String' }
    try { return , (ConvertFrom-Json -InputObject $Text -NoEnumerate @p) }
    catch { throw (Get-XRayJsonErrorText '') }
}

function Get-XRayJsonErrorText {
    # JSON を読めなかったときの案内。Where: 位置の説明 (分からなければ空)
    param([string]$Where)
    return ('JSON を解析できません{0}。コピーが途中で切れていないか、括弧や引用符が欠けていないかを確認してください。' -f $Where)
}

function Get-Val {
    param($Dict, [string]$Key)
    if (($Dict -is [System.Collections.IDictionary]) -and $Dict.ContainsKey($Key)) { return $Dict[$Key] }
    return $null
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
$script:AbbrevIdRegex = '^(?:(?:' + $EllipsisChars + ')[0-9A-Za-z\-]+|[0-9A-Za-z\-]+(?:' + $EllipsisChars + ')|[0-9A-Za-z\-]+(?:' + $EllipsisChars + ')[0-9A-Za-z\-]+)\z'
# 性能: 一覧の行・セルごとに使うため、正規表現は一度だけ作る (-match と同じく大文字小文字を区別しない)
$script:IdFullRx = [regex]::new('^' + $script:IdRegex + '\z', 'IgnoreCase, CultureInvariant')
$script:RegionRx = [regex]::new('^[a-z]{2}(?:-[a-z]+)+-[0-9]+\z', 'IgnoreCase, CultureInvariant')
$script:AbbrevIdRx = [regex]::new($script:AbbrevIdRegex, 'IgnoreCase, CultureInvariant')
$script:EllipsisRx = [regex]::new($script:EllipsisChars)
$script:HexBodyRx = [regex]::new('^[a-f-]+\z', 'IgnoreCase, CultureInvariant')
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
    $m = [regex]::Match($Stem, '^1-[0-9A-Fa-f]{8}-([0-9A-Fa-f]{24})(?:_|\z)')
    if ($m.Success) { return $m.Groups[1].Value }
    return $Stem
}

function Split-LineCells {
    param([string]$Line)
    $cells = $Line -split "`t"
    if ($cells.Count -eq 1 -and $Line -match '\S\s{2,}\S') { $cells = $Line -split '\s{2,}' }
    return $cells
}

$script:JsonArrayValueStartRx = [regex]::new('^\s*(?:[\{\["\-0-9\]]|true\b|false\b|null\b)', 'CultureInvariant')
$script:JsonKeyLineRx = [regex]::new('^\s*"[^"]+"\s*:', 'CultureInvariant')

function Get-XRayClipboardJsonText {
    # 外側の括弧を維持する。切れた配列の中のオブジェクトだけを正常な入力として採用しない。
    # 画面ラベル (例: "Raw data [JSON] {...} [Copy]" / "Raw data [Copied] {...}") の角括弧はスキップする。
    param([string]$Text)
    $trim = $Text.Trim([char[]]@(' ', "`t", "`r", "`n", [char]0xFEFF))
    $trim = $trim -replace '^[^\[\]{}]*\[JSON\]\s*', ''
    $len = $trim.Length
    $start = -1
    $pos = 0
    while ($pos -lt $len) {
        $idx = $trim.IndexOfAny([char[]]@('{', '['), $pos)
        if ($idx -lt 0) { break }
        if ($trim[$idx] -eq '{') { $start = $idx; break }
        # 整形された配列のインデント・改行が長くても先頭の JSON 値を見落とさないよう、空白を読み飛ばしてから判定する
        $ws = $idx + 1
        while ($ws -lt $len -and [char]::IsWhiteSpace($trim[$ws])) { $ws++ }
        $after = if ($ws -lt $len) { $trim.Substring($ws, [math]::Min(6, $len - $ws)) } else { '' }
        if ($script:JsonArrayValueStartRx.IsMatch($after)) { $start = $idx; break }
        $pos = $idx + 1
    }
    if ($start -lt 0) { throw 'JSON が見つかりません。Raw data 全体をコピーしてください。' }
    $openCh = $trim[$start]
    $closeCh = if ($openCh -eq '{') { '}' } else { ']' }
    $end = $trim.LastIndexOf($closeCh)
    if ($closeCh -eq ']') {
        while ($end -gt $start) {
            $openBefore = $trim.LastIndexOf('[', $end)
            if ($openBefore -gt $start) {
                $segAfter = $trim.Substring($openBefore + 1, $end - $openBefore - 1)
                if ($segAfter -match '^[A-Za-z0-9 _\-]+\z' -and $segAfter -notmatch '^\s*(?:true|false|null|\-?\d+(?:\.\d+)?)\s*\z') {
                    $end = $trim.LastIndexOf(']', $openBefore - 1)
                    continue
                }
            }
            break
        }
    }
    if ($end -le $start) {
        $anyEnd = $trim.LastIndexOfAny([char[]]@('}', ']'))
        if ($anyEnd -gt $start) { return $trim.Substring($start, $anyEnd - $start + 1) }
        return $trim.Substring($start)
    }
    return $trim.Substring($start, $end - $start + 1)
}

function Get-ClipboardContentKind {
    # クリップボードの内容を判定する。戻り値: 'json' (X-Ray Raw data らしい JSON) / 'tracelist' (トレース一覧の表) / $null (どちらでもない)
    # 判定だけを行い、JSON の妥当性の検査は保存処理で行う。
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $t = $Text.Trim([char[]]@(' ', "`t", "`r", "`n", [char]0xFEFF)) -replace '^[^\[\]{}]*\[JSON\]\s*', ''
    if ($t.StartsWith('{') -or $t.StartsWith('[')) { return 'json' }
    # 一覧: いずれかの行のセルがトレース ID (完全 / 省略表記) そのもの。URL や本文中の ID だけでは一覧とみなさない。
    # 見出し ("Raw data" 等) の後に JSON 本体が続く場合、JSON 内の整形済みキーや UnprocessedTraceIds 配列を一覧と誤認しない。
    # 見るのは先頭の 2,000 行だけ (数 MB の文字列でも全体を行に分けない)
    $n = 0
    $sawJsonLine = $false
    $reader = [IO.StringReader]::new($t)
    while ($n -lt 2000 -and $null -ne ($line = $reader.ReadLine())) {
        $n++
        if ($line -notmatch '\S') { continue }
        $lt = $line.Trim()
        if ($lt.StartsWith('{') -or ($lt.StartsWith('[') -and $script:JsonArrayValueStartRx.IsMatch($lt.Substring(1)))) {
            $sawJsonLine = $true
            break
        }
        if ($script:JsonKeyLineRx.IsMatch($lt)) { continue }
        $cells = @(Split-LineCells $line)
        if ($cells.Count -eq 1 -and $line.Contains(',')) { $cells = $line -split ',' }   # CSV
        foreach ($cell in $cells) {
            $kind = Get-TraceIdKind ($cell.Trim().Trim('"'))
            if ($null -ne $kind) { return 'tracelist' }
        }
    }
    if ($sawJsonLine) { return 'json' }
    if ($t.Contains('{') -and $t.Contains('"')) { return 'json' }
    return $null
}

function Test-XRayRawDataText {
    # X-Ray の Raw data に出てくるキー (Document の中では \"start_time\": のようにエスケープされる) を含むか。
    # 自動取り込み中にコピーした他の JSON やプログラムの一部を、「取り込めない Raw data」として警告しないために使う
    # (途中で切れた Raw data にもこれらのキーや X-Ray 形式の Id は残るので、そちらは従来どおり知らせる)
    param([string]$Text)
    return ($Text -cmatch '\\*"(?:Segments|Traces|UnprocessedTraceIds|Document|trace_id|start_time|subsegments|LimitExceeded)\\*"\s*:' -or
        $Text -cmatch '\\*"Id\\*"\s*:\s*\\*"1-[0-9a-fA-F]{8}-[0-9a-fA-F]{24}\\*"')
}

# ---------------------------------------------------------------- クリップボードの監視 (1_SaveRawJsonFromClipboard)
# Windows API を C# 経由で使う。C# をコンパイルできない環境では使わず、従来の方法 (内容を読んで比べる) で動く。
#  - GetClipboardSequenceNumber: クリップボードが変わるたびに増える番号。番号が変わったときだけ内容を読む
#    (数 MB の Raw data を 0.5 秒ごとに読み直さない。同じ内容をコピーし直したことも分かる)。
#  - TryReadText: 自動取り込みでは Get-Clipboard ではなく Win32 API で CF_UNICODETEXT だけを読む (理由は C# のコメント)。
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
        [DllImport("user32.dll", SetLastError = true)] static extern bool OpenClipboard(IntPtr owner);
        [DllImport("user32.dll")] static extern bool CloseClipboard();
        [DllImport("user32.dll")] static extern IntPtr GetClipboardData(uint format);
        [DllImport("kernel32.dll")] static extern IntPtr GlobalLock(IntPtr mem);
        [DllImport("kernel32.dll")] static extern bool GlobalUnlock(IntPtr mem);
        [DllImport("kernel32.dll")] static extern UIntPtr GlobalSize(IntPtr mem);
        const uint CF_UNICODETEXT = 13;
        public static uint SequenceNumber() { return GetClipboardSequenceNumber(); }
        // クリップボードのテキストを読む (自動取り込み用)。Get-Clipboard (Windows PowerShell 5.1 では WinForms/OLE) を使わない:
        //  - OLE の初期化をしない (メッセージを処理しない監視ループのスレッドに OLE の隠しウィンドウを作らない)
        //  - ブラウザが書き込み中でクリップボードを開けないときは、空文字ではなく null を返す
        //    (Get-Clipboard は空文字を返すため、更新番号だけ進んでコピーを取りこぼしていた)
        //  - クリップボードを開いている時間を、テキストを 1 回コピーするだけに抑える。待つのは attempts x delayMs まで
        // 戻り値: テキスト (テキストが無いときは "")、開けなかったときは null
        public static string TryReadText(int attempts, int delayMs) {
            if (attempts < 1) attempts = 1;
            if (delayMs < 0) delayMs = 0;
            for (int i = 0; i < attempts; i++) {
                if (i > 0) System.Threading.Thread.Sleep(delayMs);
                if (!OpenClipboard(IntPtr.Zero)) continue;
                try {
                    IntPtr h = GetClipboardData(CF_UNICODETEXT);
                    if (h == IntPtr.Zero) return "";
                    IntPtr p = GlobalLock(h);
                    if (p == IntPtr.Zero) return "";
                    try { return CopyText(p, (long)GlobalSize(h).ToUInt64()); }
                    finally { GlobalUnlock(h); }
                } finally {
                    CloseClipboard();
                }
            }
            return null;
        }
        // UTF-16 のメモリから最初の NUL まで (NUL が無ければ確保サイズまで) を文字列にする。確保サイズを超えて読まない。
        public static string CopyText(IntPtr p, long bytes) {
            if (p == IntPtr.Zero || bytes < 2) return "";
            long maxChars = bytes / 2;
            if (maxChars > int.MaxValue) maxChars = int.MaxValue;
            char[] buf = new char[(int)maxChars];
            Marshal.Copy(p, buf, 0, buf.Length);
            int len = Array.IndexOf(buf, '\0');
            if (len < 0) len = buf.Length;
            return new string(buf, 0, len);
        }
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
            uint m = (uint)mode;
            if ((m & 0x40u) != 0) m |= 0x80u;
            SetConsoleMode(GetStdHandle(-10), m);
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
        # 同じセッションに古い定義 (TryReadText が無い) が読み込み済みのときは Get-Clipboard で読む
        $script:XRayClipboardDirectRead = $null -ne [XRayTool.ClipboardWatch].GetMethod('TryReadText')
        return $true
    } catch {
        Write-Verbose ('クリップボードの更新番号を使えません (内容を比べて変化を調べます): {0}' -f $_.Exception.Message)
        return $false
    }
}

# ---------------------------------------------------------------- X-Ray モデル & OpenXML
. "$PSScriptRoot\XRayAnalysis.ps1"
. "$PSScriptRoot\XRayXlsx.ps1"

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
                if ($seg.ContainsKey('Document') -and $null -ne $seg['Id'] -and '' -ne [string]$seg['Id'] -and [string]$seg['Id'] -ne [string]$d['id']) {
                    throw 'Segment.Id と Document.id が一致しません。'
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
            $tracesVal = $item['Traces']
            if ($null -eq $tracesVal) { $tracesVal = @() }
            foreach ($t in @($tracesVal)) { & $addTrace $t }
            $unproc = Get-Val $item 'UnprocessedTraceIds'
            if ($null -ne $unproc) {
                foreach ($tid in @($unproc)) {
                    if ($null -ne $tid) {
                        $result.Add([pscustomobject]@{ TraceId = [string]$tid; Duration = $null; LimitExceeded = $null; Docs = @(); Error = 'UnprocessedTraceIds: トレース未取得' })
                    }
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
    if ($result.Count -eq 0) { throw 'X-Ray のトレース (Segments / Traces / セグメント ドキュメント) として認識できません。' }
    return , $result
}

function New-XRayNode {
    # Doc とその subsegments (入れ子) を親子関係つきのノードにして Nodes に追加する。戻り値: Doc のノード。
    # 性能: ノードごとの再帰呼び出し (PowerShell の関数呼び出しは重い) をせず、スタックで深さ優先にたどる。
    #   Order (Nodes に追加した順) と Children の並びは再帰で作った場合と同じ (前順・入力の出現順)。
    #   ノードごとに 20 回以上行う参照は Get-Val を使わずに直接引く。
    #   辞書の存在しないキーは $null を返す (Hashtable / Dictionary とも)。入れ子は IDictionary のときだけ引く。
    #   スタックは連結リスト @(ドキュメント, 種類, 親ノード, 次の要素) にする (PowerShell 7 はメソッド呼び出しが 1 回 数〜十数 µs かかる)。
    param($Doc, [string]$Kind, $Parent, $Nodes)
    $IDict = [System.Collections.IDictionary]
    $IList = [System.Collections.IList]
    $two53 = $script:DecimalTwo53
    $useNodeClass = Initialize-XlsxSerializer   # C# のノード型を使えるか (使えない環境では [pscustomobject])
    if ($useNodeClass -and $Doc -is [System.Collections.Generic.Dictionary[string, object]]) {
        return ([XRayTool.TraceNode]::BuildTree($Doc, $Kind, $Parent, $Nodes))
    }
    $next = @($Doc, $Kind, $Parent, $null)
    $first = $null
    while ($null -ne $next) {
        $src = $next[0]; $srcKind = $next[1]; $par = $next[2]; $next = $next[3]
        $id = [string]$src['id']
        if ($id -notmatch '\S') { throw 'セグメント ID がありません。' }
        $http = $src['http']; $req = $null; $resp = $null
        if ($http -is $IDict) { $req = $http['request']; $resp = $http['response'] }
        if ($req -isnot $IDict) { $req = $null }
        if ($resp -isnot $IDict) { $resp = $null }
        $httpStatus = $null
        $rawStatus = $null; if ($null -ne $resp) { $rawStatus = $resp['status'] }
        if ($null -ne $rawStatus -and $rawStatus -isnot [bool]) {
            if ($rawStatus -is [string]) {
                $rs = $rawStatus.Trim()
                if ($rs -match '^[1-5]\d{2}\z') { $httpStatus = [int]$rs }
            } elseif (($rawStatus -is [int]) -or ($rawStatus -is [long])) {
                if ($rawStatus -ge 100 -and $rawStatus -le 599) { $httpStatus = [int]$rawStatus }
            } elseif (($rawStatus -is [decimal]) -or ($rawStatus -is [double]) -or ($rawStatus -is [single])) {
                $d = [double]$rawStatus
                if (-not [double]::IsNaN($d) -and -not [double]::IsInfinity($d) -and $d -eq [math]::Truncate($d) -and $d -ge 100 -and $d -le 599) {
                    $httpStatus = [int]$d
                }
            }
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
        $resource = $null
        if ($null -ne $req -and $req['url'] -isnot $IDict -and [string]$req['url'] -match '\S') { $resource = [string]$req['url'] }
        if (-not $resource -and $null -ne $aws) {
            $op = $aws['operation']
            if ($op -isnot $IDict -and [string]$op -match '\S') {
                $target = $null
                if ($aws['table_name'] -isnot $IDict -and [string]$aws['table_name'] -match '\S') { $target = [string]$aws['table_name'] }
                if (-not $target -and $aws['table_names'] -is $IList -and $aws['table_names'].Count -gt 0) {
                    $joined = $aws['table_names'] -join ', '
                    if ($joined -match '\S') { $target = $joined }
                }
                if (-not $target -and $aws['queue_url'] -isnot $IDict -and [string]$aws['queue_url'] -match '\S') { $target = [string]$aws['queue_url'] }
                if (-not $target -and $aws['bucket_name'] -isnot $IDict -and [string]$aws['bucket_name'] -match '\S') {
                    $bucket = [string]$aws['bucket_name']
                    $objKey = $aws['key']
                    $target = if ($objKey -isnot $IDict -and [string]$objKey -match '\S') { "$bucket/$objKey" } else { $bucket }
                }
                foreach ($tk in 'function_name', 'topic_arn', 'stream_name', 'state_machine_arn') {
                    if (-not $target -and $aws[$tk] -isnot $IDict -and [string]$aws[$tk] -match '\S') { $target = [string]$aws[$tk] }
                }
                $resource = [string]$op
                if ($target) { $resource = "$op ($target)" }
            }
        }
        if (-not $resource -and $null -ne $sql -and $sql['sanitized_query'] -isnot $IDict -and [string]$sql['sanitized_query'] -match '\S') { $resource = [string]$sql['sanitized_query'] }
        if (-not $resource -and $null -ne $sql -and $sql['url'] -isnot $IDict -and [string]$sql['url'] -match '\S') { $resource = [string]$sql['url'] }
        if (-not $resource) {
            # OpenTelemetry 形式の DB クエリ文字列 (metadata / annotations の db.query.text / db.statement) も表示する
            $meta = $src['metadata']
            if ($meta -is $IDict) {
                foreach ($mns in $meta.get_Keys()) {
                    $md = $meta[$mns]
                    if ($md -isnot $IDict) { continue }
                    $q = $md['db.query.text']
                    if ($q -is $IDict -or [string]$q -notmatch '\S') { $q = $md['db.statement'] }
                    if ($q -and $q -isnot $IDict -and [string]$q -match '\S') { $resource = [string]$q; break }
                }
            }
            if (-not $resource) {
                $ann = $src['annotations']
                if ($ann -is $IDict) {
                    $q = $ann['db_query_text']
                    if ($q -is $IDict -or [string]$q -notmatch '\S') { $q = $ann['db_statement'] }
                    if ($q -and $q -isnot $IDict -and [string]$q -match '\S') { $resource = [string]$q }
                }
            }
        }
        if (-not $resource -and $src['resource_arn'] -isnot $IDict -and [string]$src['resource_arn'] -match '\S') { $resource = [string]$src['resource_arn'] }

        $parentId = [string]$src['parent_id']
        # 埋め込みサブセグメントは parent_id を持たないので、親ノードの ID を表示用に補う
        $hierarchyNote = ''
        if ($null -ne $par) {
            if ($parentId -and $parentId -ne $par.Id) {
                $hierarchyNote = "親ノードの ID と parent_id が不一致 (記載値: $parentId) のため、埋め込み先の親ノード配下に表示"
            }
            $parentId = $par.Id
        }
        $method = ''; if ($null -ne $req) { $method = [string]$req['method'] }

        # 開始・終了 (エポック秒)。JSON の小数 (decimal) は ConvertTo-Double と同じ方法で最も近い double にする (関数を呼ばずにその場で変換)
        $times = @($src['start_time'], $src['end_time'])
        for ($ti = 0; $ti -lt 2; $ti++) {
            $tv = $times[$ti]
            if ($null -eq $tv) { continue }
            if ($tv -is [decimal]) {
                $whole = [decimal]::Truncate($tv)
                if ($whole -ne $tv -and $whole -lt $two53 -and $whole -gt - $two53) { $times[$ti] = [double]$whole + [double]($tv - $whole) }
                else { $times[$ti] = [double]$tv }
            } else { $times[$ti] = ConvertTo-Double $tv }
        }

        if ($useNodeClass) {
            # 既定値 (Depth・Row・CategoryCode = 0、Note = ''、Children = 空、その他は $null / $false) は型の側にある
            $node = [XRayTool.TraceNode]::new()
            $node.Id = $id; $node.ParentId = $parentId; $node.Name = [string]$src['name']; $node.Kind = $srcKind; $node.Origin = [string]$origin
            $node.Start = $times[0]; $node.End = $times[1]; $node.InProgress = $inProgress; $node.Status = $status
            $node.Method = $method; $node.HttpStatus = $httpStatus; $node.Resource = [string]$resource
            $node.Doc = $src; $node.Parent = $par; $node.Order = $Nodes.Count; $node.HierarchyNote = $hierarchyNote
        } else {
            $node = [pscustomobject]@{
                Id = $id; ParentId = $parentId; Name = [string]$src['name']; Kind = $srcKind; Origin = [string]$origin
                Start = $times[0]; End = $times[1]; InProgress = $inProgress; Status = $status
                Method = $method; HttpStatus = $httpStatus; Resource = [string]$resource
                Doc = $src; Children = ([System.Collections.Generic.List[object]]::new()); Parent = $par
                Depth = 0; Order = $Nodes.Count; Row = 0; Category = $null; CategoryCode = 0
                DurationMs = $null; SelfMs = $null; SelfIntervals = $null; Note = ''; SlowBorrow = $false; SelfIncomplete = $false
                HierarchyNote = $hierarchyNote
            }
        }
        $Nodes.Add($node)
        if ($null -eq $first) { $first = $node } else { $par.Children.Add($node) }
        $subs = $src['subsegments']
        if ($null -eq $subs) { continue }
        # 逆順に積み、入力の順に取り出す (子の追加順・Order を再帰版と同じにする)
        $list = @($subs)
        for ($k = $list.Count - 1; $k -ge 0; $k--) {
            $sub = $list[$k]
            if ($sub -is $IDict) { $next = @($sub, 'Subsegment', $node, $next) }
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
    # すでに順に並んでいれば (大半のトレース) 並べ替えない
    $sorted = $true
    for ($i = 1; $i -lt $Items.Count; $i++) {
        $s = $Items[$i - 1].Start; $t = $Items[$i].Start
        if ($null -eq $s) { $s = [double]::PositiveInfinity }
        if ($null -eq $t) { $t = [double]::PositiveInfinity }
        if ($s -gt $t -or ($s -eq $t -and $Items[$i - 1].Order -gt $Items[$i].Order)) { $sorted = $false; break }
    }
    if (-not $sorted) {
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
    # 性能: 再帰呼び出しをせずスタック (連結リスト @(ノード, 深さ, 次の要素)) でたどる。
    #   ノードは HashSet で管理しない ([pscustomobject] はハッシュ値がすべて同じ)。
    param($Node, [int]$Depth, $Out, [bool[]]$Visited)
    $next = @($Node, $Depth, $null)
    while ($null -ne $next) {
        $n = $next[0]; $level = $next[1]; $next = $next[2]
        if ($Visited[$n.Order]) { continue }
        $Visited[$n.Order] = $true
        $n.Depth = $level
        $Out.Add($n)
        $cnt = $n.Children.Count
        if ($cnt -eq 0) { continue }
        if ($cnt -eq 1) { $next = @($n.Children[0], ($level + 1), $next); continue }
        $kids = Get-XRaySortedNodes $n.Children.ToArray()
        for ($i = $kids.Count - 1; $i -ge 0; $i--) { $next = @($kids[$i], ($level + 1), $next) }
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
        if ($seen.ContainsKey($id)) { throw ('同じセグメント ID が 2 つ以上あり、時間を正しく集計できません: {0}' -f $id) }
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
        $docTraceId = [string]$n.Doc['trace_id']
        if ($docTraceId) {
            if ($traceId -and $traceId -ne $docTraceId) { throw 'トレース ID とセグメントの trace_id が一致しません。' }
            $traceId = $docTraceId
        }
        if ($null -ne $idMap[$n.Id]) { throw ('同じセグメント ID が 2 つ以上あり、時間を正しく集計できません: {0}' -f $n.Id) }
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
            $t.HierarchyNote = 'parent_id の参照が循環しているため、循環箇所を切り離して最上位に表示'
        } elseif ($t.ParentId) {
            $t.HierarchyNote = '親セグメント (parent_id) が Raw data 内に存在しないため、最上位に表示'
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
    $ms = [math]::Round([double]$Epoch * 1000)
    if ([double]::IsNaN($ms) -or [double]::IsInfinity($ms) -or $ms -lt -62135596800000 -or $ms -gt 253402300799999) { return '' }
    $dt = [DateTimeOffset]::FromUnixTimeMilliseconds([long]$ms).UtcDateTime
    if (-not $Utc) { $dt = $dt.ToLocalTime() }
    return $dt.ToString('yyyy-MM-dd HH:mm:ss.fff', [System.Globalization.CultureInfo]::InvariantCulture)
}

$script:XRayKeyComparer = [StringComparer]::CurrentCultureIgnoreCase
function Get-XRaySortedKeys {
    # 辞書のキーを文字列として昇順に並べる (Sort-Object と同じ「カルチャ依存・大文字小文字を区別しない」順)。
    # 性能: Sort-Object のパイプラインは 1 回ごとの起動コストが大きく、属性の多いトレースで支配的だった。
    param($Dict)
    # ユーザー属性に Keys や Count があっても辞書本体のプロパティを参照する (.get_Keys() / .get_Count() は .psbase の PSObject ラップを避ける)。
    $keys = [string[]]::new($Dict.get_Count())
    $i = 0
    foreach ($k in $Dict.get_Keys()) { $keys[$i] = [string]$k; $i++ }
    if ($keys.Count -gt 1) { [Array]::Sort($keys, $script:XRayKeyComparer) }
    return , $keys
}

# 詳細属性に出さないキー (タイムラインの列に出すもの)。cause はエラー欄が要約だけなので、working_directory や
# 9 フレーム目以降を失わないよう詳細属性に残す。大文字小文字は区別しない
$script:XRayDetailSkipKeys = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($skipKey in 'id', 'parent_id', 'name', 'start_time', 'end_time', 'subsegments', 'trace_id', 'type') { $script:XRayDetailSkipKeys[$skipKey] = $true }

function Get-NodeDetailRows {
    # ノード 1 つの属性を「キー.パス, 値」の行に展開する
    param($Node)
    return (Expand-XRayDetailRows @($Node))[0]
}

function Expand-XRayDetailRows {
    # 各ノードの属性 (http / aws / sql / annotations / metadata など) を「キー.パス, 値」の行に展開する。戻り値: ノードごとの行の配列。
    # 辞書のキーは昇順 (Get-XRaySortedKeys と同じ順。出力を決定的にする)、配列は [i] で展開し、値だけの配列は「, 」でつなぐ。
    # 性能: 属性の多いトレースでは数万行になるので、C# (XRayTool.DetailFlattener) が使えればそれで展開する。下の PowerShell 版は同じ規則で、
    #   C# をコンパイルできない環境と、JSON パーサー以外から来た辞書 (Hashtable) に使う。入れ子ごとの再帰・値ごとの関数呼び出しはせず、
    #   前順にたどって行をループの出力として集める。値の文字列化は ConvertTo-ScalarText と同じ規則 (整数と decimal は [string] へのキャストで
    #   同じ結果になるが、double は PowerShell 7 のキャストが 15 桁に丸めるため ToString を使う)。
    param($Nodes)
    $IDict = [System.Collections.IDictionary]; $IEnum = [System.Collections.IEnumerable]
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $cmp = $script:XRayKeyComparer
    $skip = $script:XRayDetailSkipKeys
    $useNative = Initialize-XlsxSerializer
    $result = $null
    if ($useNative) { $result = [XRayTool.DetailFlattener]::FlattenAll($Nodes, $skip, $cmp) }
    else { $result = [object[]]::new($Nodes.Count) }
    for ($ni = 0; $ni -lt $Nodes.Count; $ni++) {
        if ($null -ne $result[$ni]) { continue }
        $dict = $Nodes[$ni].Doc
        if ($useNative -and $dict -is [System.Collections.Generic.Dictionary[string, object]]) {
            $result[$ni] = [XRayTool.DetailFlattener]::Flatten($dict, $skip, $cmp)
            continue
        }
        # 展開中の入れ子: prefix (接頭辞)、list (キーまたは要素の配列)、pos (次の位置)、dict (辞書。配列のときは $null)。
        # 外側の入れ子は up に @(prefix, list, pos, dict, up) の連結リストで残す
        $prefix = ''; $pos = 0; $up = $null
        $list = @(foreach ($k in (Get-XRaySortedKeys $dict)) { if (-not $skip[$k]) { $k } })
        $rows = @(while ($true) {
                if ($pos -ge $list.Count) {
                    if ($null -eq $up) { break }
                    $prefix = $up[0]; $list = $up[1]; $pos = $up[2]; $dict = $up[3]; $up = $up[4]
                    continue
                }
                if ($null -ne $dict) {
                    $k = $list[$pos]
                    $p = $k; if ($prefix) { $p = $prefix + '.' + $k }
                    $v = $dict[$k]
                } else {
                    $p = $prefix + '[' + $pos + ']'
                    $v = $list[$pos]
                }
                $pos++
                if ($null -eq $v) { , @($p, ''); continue }
                if ($v -is [string]) { , @($p, $v); continue }
                if ($v -is [bool]) { if ($v) { , @($p, 'true') } else { , @($p, 'false') }; continue }
                if ($v -is $IDict) {
                    $cnt = $v.get_Count()
                    if ($cnt -eq 0) { , @($p, '{}'); continue }
                    # ユーザー属性に Keys や Count があっても辞書本体のプロパティを参照する
                    $ks = [string[]]::new($cnt); $j = 0
                    foreach ($key in $v.get_Keys()) { $ks[$j] = [string]$key; $j++ }
                    if ($cnt -gt 1) { [Array]::Sort($ks, $cmp) }
                    $up = @($prefix, $list, $pos, $dict, $up)
                    $prefix = $p; $list = $ks; $pos = 0; $dict = $v
                } elseif ($v -is $IEnum) {
                    $items = @($v)
                    if ($items.Count -eq 0) { , @($p, '[]'); continue }
                    $complex = $false
                    foreach ($it in $items) { if ($it -is $IEnum -and $it -isnot [string]) { $complex = $true; break } }
                    if ($complex) {
                        $up = @($prefix, $list, $pos, $dict, $up)
                        $prefix = $p; $list = $items; $pos = 0; $dict = $null
                        continue
                    }
                    $texts = [string[]]::new($items.Count)
                    for ($j = 0; $j -lt $items.Count; $j++) {
                        $x = $items[$j]
                        if ($null -eq $x) { $texts[$j] = '' }
                        elseif ($x -is [string] -or $x -is [int] -or $x -is [long] -or $x -is [decimal]) { $texts[$j] = [string]$x }
                        elseif ($x -is [bool]) { if ($x) { $texts[$j] = 'true' } else { $texts[$j] = 'false' } }
                        elseif ($x -is [System.IFormattable]) { $texts[$j] = $x.ToString($null, $inv) }
                        else { $texts[$j] = [string]$x }
                    }
                    , @($p, ($texts -join ', '))
                } elseif ($v -isnot [int] -and $v -isnot [long] -and $v -isnot [decimal] -and $v -is [System.IFormattable]) { , @($p, $v.ToString($null, $inv)) }
                else { , @($p, [string]$v) }
            })
        $result[$ni] = $rows
    }
    return , $result
}

function Get-NodeErrorRows {
    # 戻り値: @{ Type; Message; Stack; Recorded; CauseId } の配列。異常ノードと、例外が記録されたノード (ステータスが OK でも) が対象。
    # Recorded: 例外の内容が記録されているか。$false の行は Type が状態、Message が HTTP ステータス (無ければ空) になる
    # CauseId: 参照先の例外 ID だけが記録されていて、その内容が同じトレースに無いときの ID (それ以外は空)
    # ExceptionIndex: Get-XRayExceptionIndex の結果。cause が例外 ID の文字列なら、その例外の内容を出す。
    param($Node, $ExceptionIndex)
    $out = [System.Collections.Generic.List[object]]::new()
    $cause = $Node.Doc['cause']
    $referencedId = $null
    if ($cause -is [string]) {
        $trimmedCause = $cause.Trim()
        if ($trimmedCause -and $ExceptionIndex -is [System.Collections.IDictionary] -and $ExceptionIndex.ContainsKey($trimmedCause)) {
            $referencedId = $trimmedCause
            $cause = @{ exceptions = @($ExceptionIndex[$trimmedCause]) }
        }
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
            $type = ([string]$ex['type']).Trim()
            if (-not $type) { $type = '(例外の種類記載なし)' }
            $message = [regex]::Replace([string]$ex['message'], '\s+', ' ').Trim()
            if ($referencedId) { $message = ('{0} (cause 参照: {1})' -f $message, $referencedId).Trim() }
            $out.Add([pscustomobject]@{
                    Type     = $type
                    Message  = $message
                    Stack    = ($frames -join ' <- ')
                    Recorded = $true
                    CauseId  = ''
                })
        }
    }
    if (-not $found) {
        $msg = ''
        if ($null -ne $Node.HttpStatus) { $msg = "HTTP $($Node.HttpStatus)" }
        $causeId = ''
        if ($cause -is [string]) { $causeId = $cause.Trim() }
        $out.Add([pscustomobject]@{ Type = $Node.Status; Message = $msg; Stack = ''; Recorded = $false; CauseId = $causeId })
    }
    return $out.ToArray()
}

# ---------------------------------------------------------------- セル番地 (A1 形式) & Excel 出力共通
$script:XRayColumnNames = & {
    # 27 列目からは、1 つ上の桁の列名 (A, B, …) + A〜Z。性能: 読み込みのたびに作るので、列ごとの割り算や関数の呼び出しをしない
    $names = [string[]]::new(1025)
    $letters = [char[]]'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    $prefix = ''; $upper = 0; $c = 1
    while ($c -le 1024) {
        foreach ($letter in $letters) { if ($c -le 1024) { $names[$c] = $prefix + $letter; $c++ } }
        $upper++; $prefix = $names[$upper]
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

function New-XRayLinkFormula {
    # HYPERLINK 関数の数式を作る。リンク先は URL、またはブック内の "#'シート名'!A1"。
    # テーブルの並べ替え・フィルタ後も各行のリンクがずれないよう HYPERLINK 関数を使う。
    # 数式中の文字列は 255 文字までなので、超える場合は $null (リンクなし) を返す。
    param([string]$Location, [string]$Text)
    if ([string]::IsNullOrEmpty($Location)) { return $null }
    $loc = $script:XRayAnyCtrlRegex.Replace($Location, '')
    $txt = $script:XRayAnyCtrlRegex.Replace(([string]$Text), ' ')
    if ([string]::IsNullOrEmpty($loc) -or $loc.Length -gt 255 -or $txt.Length -gt 255) { return $null }
    # 入力に同じ数式文字列があっても区別できるよう、生成したリンクだけに専用の型を持たせる。
    $formula = '=HYPERLINK("' + $loc.Replace('"', '""') + '","' + $txt.Replace('"', '""') + '")'
    if ($script:XlsxSerializerReady) {
        return [XRayTool.LinkFormula]::new($loc, $txt, $formula)
    }
    return [pscustomobject]@{
        PSTypeName = 'XRay.LinkFormula'
        Location   = $loc
        Text       = $txt
        Formula    = $formula
    }
}

$script:ExcelMaxPathLength = 218   # Excel がブックを開けるパスの最大長 (フォルダ + ファイル名)

function Get-AlternateOutputPath {
    # 出力先が使えない (Excel で開いている等) ときの代わりのファイル名: <名前>_<時刻>.xlsx
    param([string]$Path)
    $dir = Split-Path -Parent $Path
    $stem = [IO.Path]::GetFileNameWithoutExtension($Path)
    $ext = [IO.Path]::GetExtension($Path)
    $suffix = '_{0:HHmmss_fff}{1}' -f (Get-Date), $ext
    $maxStem = $script:ExcelMaxPathLength - (Join-Path $dir $suffix).Length
    if ($maxStem -lt 0) { throw '別名で保存できるパスの長さを超えています。-OutputPath で短いパスを指定してください。' }
    $baseStem = if ($stem.Length -gt $maxStem) { Get-XRayTextPrefix $stem $maxStem } else { $stem }
    $cand = Join-Path $dir ($baseStem + $suffix)
    if ([IO.File]::Exists($cand)) {
        $suffix = '_{0:HHmmss_fff}_{1}{2}' -f (Get-Date), [guid]::NewGuid().ToString('N').Substring(0, 4), $ext
        $maxStem = $script:ExcelMaxPathLength - (Join-Path $dir $suffix).Length
        if ($maxStem -lt 0) { throw '別名で保存できるパスの長さを超えています。-OutputPath で短いパスを指定してください。' }
        $baseStem = if ($stem.Length -gt $maxStem) { Get-XRayTextPrefix $stem $maxStem } else { $stem }
        $cand = Join-Path $dir ($baseStem + $suffix)
    }
    return $cand
}

function Write-XRayReportFile {
    # 戻り値: 実際に書き出したパス (通常は OutputPath。置換できなかったときは別名)
    param([string]$OutputPath, [switch]$Force, [scriptblock]$WriteWorkbook)
    # 書き込みが失敗しても既存レポートを残す。同一フォルダの作業ファイルへ書き終えてから公開する。
    # Excel はフォルダを含めて 218 文字を超えるパスを開けないため事前に検証する。
    $savePath = Join-Path (Split-Path -Parent $OutputPath) ('.xray-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.xlsx')
    $longest = [math]::Max($savePath.Length, $OutputPath.Length)
    if ($longest -gt $script:ExcelMaxPathLength) {
        throw ('出力先のパスが長すぎます ({0} 文字。Excel の上限は {1} 文字)。ツールのフォルダを C:\XRayTool など短い場所へ移すか、-OutputPath で短いパスを指定してください: {2}' -f $longest, $script:ExcelMaxPathLength, $OutputPath)
    }
    $final = $OutputPath
    try {
        & $WriteWorkbook $savePath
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
    # 長すぎないよう / 制御文字を除去してセル用文字列にする (数式化は Write-XlsxRows -AsText で防止)
    # -SingleLine: 改行やタブを単一スペースに置換し、1行表示のセルで2行目以降が隠れるのを防ぐ
    param($Value, [switch]$SingleLine)
    if ($null -eq $Value) { return '' }
    $s = [string]$Value
    # 大半の値は整形不要。正規表現の置換を 2 回走らせずに返す (既に 32000 文字で切り詰め済みの文字列も再切り詰めしない)
    $alreadyTrunc = $s.Length -le 32014 -and $s.EndsWith('...(truncated)', [StringComparison]::Ordinal)
    if (($s.Length -le 32000 -or $alreadyTrunc) -and -not $script:XRayAnyCtrlRegex.IsMatch($s)) { return $s }
    $s = $script:XRayCtrlRegex.Replace($s, '')
    if ($SingleLine) { $s = [regex]::Replace($s, '[\r\n\t]+', ' ') }
    if ($s.Length -gt 32000 -and -not ($s.Length -le 32014 -and $s.EndsWith('...(truncated)', [StringComparison]::Ordinal))) {
        $s = (Get-XRayTextPrefix $s 32000) + '...(truncated)'
    }
    return $s
}

$script:XRayNonAsciiRegex = [regex]::new('[^\x00-\x7F]')

function Get-XRayTextWidth {
    # 表示幅の目安 (Excel の列幅の単位 = 半角 1 文字)。全角・日本語は 2、太字は少し広めに見積もる
    param([string]$Text, [switch]$Bold)
    if (-not $Text) { return 0.0 }
    if ($script:XlsxSerializerReady) { return [XRayTool.XlsxTextMetrics]::GetTextWidth($Text, [bool]$Bold) }
    $w = [double]$Text.Length
    if ($Text -match $script:XRayNonAsciiRegex) { $w += $Text.Length - ($Text -replace $script:XRayNonAsciiRegex, '').Length }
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
    if ($script:XlsxSerializerReady -and $Texts -is [System.Collections.IList]) {
        return [XRayTool.XlsxTextMetrics]::GetFitWidth($Texts, $Min, $Max, $Pad, [bool]$Bold)
    }
    # 性能: 値ごとに Get-XRayTextWidth を呼ばず、同じ計算をここで行う (数千ノードで数秒かかっていた)
    $rx = $script:XRayNonAsciiRegex
    $boldFactor = 1.0; if ($Bold) { $boldFactor = 1.08 }
    $m = 0.0
    foreach ($t in $Texts) {
        $s = [string]$t
        $w = [double]$s.Length
        if ($s -match $rx) { $w += $s.Length - ($s -replace $rx, '').Length }
        $w *= $boldFactor
        if ($w + $Pad -ge $Max) { return $Max }
        if ($w -gt $m) { $m = $w }
    }
    $w = [math]::Ceiling($m + $Pad)
    if ($w -lt $Min) { $w = $Min }
    if ($w -gt $Max) { $w = $Max }
    return [double]$w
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

# ミリ秒の 3 つの表し方 (式は変えない。違いは tests/Run-Tests.ps1 の「ミリ秒の 3 つの表記」で 151.25 ms を使って確かめる)
#  - セル (タイムライン・内訳・Index): [math]::Round(値, 3) を書き込み、表示形式 #,##0.0 で見せる (151.25 → セルの値 151.25、表示 151.3)
#  - 文章 (サマリの「所要時間」「所要合計」など): Format-XRayMsText。セルと同じ表示 (151.25 → 151.3)
#  - 図の概数 (トレースマップの円の中・矢印): Format-XRayMapMs (XRayTraceMap.ps1)。10 ms 未満は小数 2 桁まで、
#    10 ms 以上は整数ミリ秒、999.5 ms 以上は秒 (151.25 → 151 ms)。正確な値はタイムラインにあると図の注記に書く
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

# ---------------------------------------------------------------- 状態 (ステータス) の定義
# 詳細シートと Index の状態の条件付き書式、一覧シートの状態の色、トレースマップの枠の色と凡例は、この 1 つの表から作る。
#  Key:     詳細シートと Index のセルの値 (X-Ray の状態)。並びはトレースマップの凡例とドーナツの順
#  Aliases: 一覧シートで同じ色にする別の表記 (コンソールの表示言語や表記の違い)
#  Rgb:     セルの塗り (OK は塗らない)。テーマの StatusFill もここから作る
#  Map:     トレースマップの枠の色 (テーマのキー)。$null ならセルの塗りと同じ色
#  Legend:  トレースマップの凡例の文。Dash: トレースマップの枠を破線にする
#  Rank:    重さ (大きいほど重い。ノードやエッジをまとめるときは最も重い状態にする)
$script:XRayStatusDefs = @(
    [pscustomobject]@{ Key = 'OK';       Aliases = @('正常');                                    Rgb = $null;            Map = 'MapOk'; Legend = '正常 (OK)';                  Dash = $false; Rank = 0 }
    [pscustomobject]@{ Key = 'Error';    Aliases = @('エラー');                                  Rgb = @(180, 105, 31);  Map = $null;   Legend = 'エラー (Error・4xx)';        Dash = $false; Rank = 2 }
    [pscustomobject]@{ Key = 'Throttle'; Aliases = @('Throttled', 'スロットル', 'スロットリング'); Rgb = @(141, 122, 30);  Map = $null;   Legend = 'スロットル (Throttle・429)'; Dash = $false; Rank = 3 }
    [pscustomobject]@{ Key = 'Fault';    Aliases = @('障害');                                    Rgb = @(158, 42, 43);   Map = $null;   Legend = '障害 (Fault・5xx)';          Dash = $false; Rank = 4 }
    [pscustomobject]@{ Key = 'Pending';  Aliases = @('Partial', '保留中', '部分的');              Rgb = @(118, 118, 118); Map = 'Faint'; Legend = '処理中 (破線)';              Dash = $true;  Rank = 1 }
)
$script:XRayStatusByKey = @{}
foreach ($sd in $script:XRayStatusDefs) { $script:XRayStatusByKey[$sd.Key] = $sd }

function Get-XRayStatusDefs { return $script:XRayStatusDefs }

function Get-XRayStatusDef {
    param([string]$Key)
    return $script:XRayStatusByKey[$Key]
}

# ---------------------------------------------------------------- 出力 Excel 共通のモノトーン テーマ
function Get-XRayTheme {
    $c = { param($r, $g, $b) ConvertTo-ExcelColor $r $g $b }
    # 状態の塗り (Fault / Error / Throttle / Pending) は状態の定義から作る
    $statusFill = @{}
    foreach ($sd in $script:XRayStatusDefs) {
        if ($null -ne $sd.Rgb) { $statusFill[$sd.Key] = & $c $sd.Rgb[0] $sd.Rgb[1] $sd.Rgb[2] }
    }
    # 呼び出し元の役割の色 (XRayRoleDefs)。Tint はその色を白で薄めた色 (サービスの円の中と、応答待ちの帯)
    $roleFill = @{}; $roleTint = @{}; $roleWait = @{}
    foreach ($rd in (Get-XRayRoleDefs)) {
        $r0 = $rd.Rgb[0]; $g0 = $rd.Rgb[1]; $b0 = $rd.Rgb[2]
        $roleFill[$rd.Key] = & $c $r0 $g0 $b0
        $roleTint[$rd.Key] = & $c ([int](255 - (255 - $r0) * 0.10)) ([int](255 - (255 - $g0) * 0.10)) ([int](255 - (255 - $b0) * 0.10))
        $roleWait[$rd.Key] = & $c ([int](255 - (255 - $r0) * 0.35)) ([int](255 - (255 - $g0) * 0.35)) ([int](255 - (255 - $b0) * 0.35))
    }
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
        InProgress  = (& $c 222 222 222)
        MapOk       = (& $c 46 125 50)      # トレースマップの正常 (コンソールの緑の枠に合わせる)
        MapInferred = (& $c 234 234 234)    # トレースマップの記録のない呼び出し先 (推論ノード) の塗り
        MapCanvas   = (& $c 248 248 248)    # トレースマップの地 (図の領域の背景。名前や数字の背景も同じ色)
        MapEdge     = (& $c 140 140 140)    # トレースマップの矢印 (正常)
        MapTrack    = (& $c 226 226 226)    # トレースマップの時間の帯の地 (トレースの開始〜終了)
        MapBusy     = (& $c 107 107 107)    # トレースマップの時間の帯 (DB 以外の呼び出し先・AWS のサービス)
        StatusFill  = $statusFill           # 状態の塗り (XRayStatusDefs の Rgb)
        RoleFill    = $roleFill             # 呼び出し元の役割の色 (XRayRoleDefs の Rgb)
        RoleTint    = $roleTint
        RoleWait    = $roleWait
    }
}

function ConvertTo-SafeSheetName {
    param([string]$Name, $Used)
    $n = ($Name -replace '[\x00-\x1F\x7F\\/\?\*\[\]:'']', '_').Trim()
    if (-not $n) { $n = 'Sheet' }
    # "History" は Excel の予約名でシート名に使えない
    if ($n -ieq 'History') { $n = 'History_' }
    if ($n.Length -gt 31) { $n = Get-XRayTextPrefix $n 31 }
    $base = $n; $i = 2
    $hasUsed = { param($key) if ($Used -is [System.Collections.Generic.HashSet[string]]) { return $Used.Contains($key) } return ($Used -contains $key) }
    while (& $hasUsed $n.ToLowerInvariant()) {
        $suffix = "_$i"
        $n = $base
        if ($n.Length + $suffix.Length -gt 31) { $n = Get-XRayTextPrefix $n (31 - $suffix.Length) }
        $n = $n + $suffix
        $i++
    }
    [void]$Used.Add($n.ToLowerInvariant())
    return $n
}
