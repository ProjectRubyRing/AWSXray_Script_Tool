# XRayCore.ps1 - X-Ray 調査ツール コアライブラリ (JSON 解析・モデル化・処理分類・OpenXML .xlsx 生成・トレースマップ描画)
# XRayTool.ps1 および tests\Run-Tests.ps1 から dot-source して使用する。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

if (-not $script:XlsxSerializerSource) { . "$PSScriptRoot\XRayTool.ps1" }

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

# ================================================================ 処理分類・自己時間 (旧 XRayAnalysis.ps1)
# XRayAnalysis.ps1 - トレースの処理分類 (アプリ / DB クエリ / DB プール借り受け / DB 初期接続 など) と自己時間の算出
# XRayCommon.ps1 から dot-source される。Excel には依存しない (単体テスト可能)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

# ---------------------------------------------------------------- 分類定義
# Code はタイムラインのセルに書き込む値 (条件付き書式で色を付ける)。Rgb はモノトーン基調の中で区別できる落ち着いた色。
# Label は分類の表示名 (タイムライン・内訳の分類の列。条件付き書式もこの文字列で色を付ける)。
# Description は内訳の「内容」の列 (固定表示の名前の列 B に入るため短くする。詳しい説明は README とガイド)。
# IndexTitle は Index の自己時間の列の見出し (Index の分類の列はこの表の順にループして作る)。
# App はサービス自身の処理 (Java に限らない。Lambda の関数セグメント AWS::Lambda::Function を含む)。
# API Gateway や Lambda サービス (AWS::Lambda) のセグメントは Remote (XRayManagedOriginRegex)。
$script:XRayCategoryDefs = @(
    [pscustomobject]@{ Key = 'App';       Code = 1; Label = 'アプリ処理'; Rgb = @(107, 107, 107); Description = 'アプリ自身の処理 (Lambda 関数を含む)'; IndexTitle = 'アプリ[ms]' }
    [pscustomobject]@{ Key = 'DbQuery';   Code = 2; Label = 'DBクエリ';   Rgb = @(43, 93, 140);   Description = 'SQL などの DB 呼び出し';               IndexTitle = 'DBクエリ[ms]' }
    [pscustomobject]@{ Key = 'DbBorrow';  Code = 3; Label = 'DB借り受け'; Rgb = @(192, 138, 46);  Description = 'コネクションプールからの借り受け';     IndexTitle = 'DB借り受け[ms]' }
    [pscustomobject]@{ Key = 'DbConnect'; Code = 4; Label = 'DB初期接続'; Rgb = @(122, 78, 140);  Description = 'DB への物理接続の新規作成';            IndexTitle = 'DB初期接続[ms]' }
    [pscustomobject]@{ Key = 'Remote';    Code = 5; Label = '外部/AWS';   Rgb = @(181, 181, 181); Description = 'HTTP・AWS SDK 呼び出し / AWS サービス'; IndexTitle = '外部/AWS[ms]' }
    [pscustomobject]@{ Key = 'Init';      Code = 6; Label = '初期化';     Rgb = @(140, 123, 107); Description = 'Lambda の初期化 (コールドスタート)';  IndexTitle = '初期化[ms]' }
)
$script:XRayInProgressCode = 9

# ---------------------------------------------------------------- 呼び出し元の役割 (トレースマップの色分け)
# DB への呼び出しを「どこから呼んだか」で色分けする。サービスの円の札・DB への矢印・時間の内訳は、すべてこの表の色と名前を使う。
#  Front:   入口のリクエストを最初に受けるサービス / Back: 他のサービスから呼ばれるサービス / Client: どのサービスも通らない、クライアントからの直接の呼び出し
#  Other:   役割が決まらない呼び出し元 (API Gateway などの AWS のサービス、呼び出し元の記録がないもの)
# Rgb: 互いに・状態の色 (緑・橙・黄土・赤)・分類の色・灰色の線と見分けがつき、色覚の違い (1 型・2 型) があっても区別でき、
#   白い文字を載せても読める組を計算で選んだ (OKLab の距離: 互いに 15 以上、色覚の違いを模擬しても 10 以上。白文字とのコントラスト比 4.5 以上)。
# Dash: 色だけに頼らないよう、クライアントからの直接の呼び出しは破線にする (図には必ず「フロント → DB」などの文字も添える)
$script:XRayRoleDefs = @(
    [pscustomobject]@{ Key = 'Front';  Label = 'フロント';     Rgb = @(19, 90, 228);  Dash = $false }
    [pscustomobject]@{ Key = 'Back';   Label = 'バック';       Rgb = @(216, 27, 122); Dash = $false }
    [pscustomobject]@{ Key = 'Client'; Label = 'クライアント'; Rgb = @(0, 128, 160);  Dash = $true }
    [pscustomobject]@{ Key = 'Other';  Label = 'その他';       Rgb = @(90, 90, 90);   Dash = $false }
)
$script:XRayRoleByKey = @{}
foreach ($rd in $script:XRayRoleDefs) { $script:XRayRoleByKey[$rd.Key] = $rd }
function Get-XRayRoleDefs { return $script:XRayRoleDefs }

function Get-XRayCategoryDefs { return $script:XRayCategoryDefs }

$script:XRayCategoryByKey = @{}
$script:XRayCategoryCodeByKey = @{}
$script:XRayCategoryLabelByKey = @{}
foreach ($d in $script:XRayCategoryDefs) {
    $script:XRayCategoryByKey[$d.Key] = $d
    $script:XRayCategoryCodeByKey[$d.Key] = $d.Code
    $script:XRayCategoryLabelByKey[$d.Key] = $d.Label
}

function Get-XRayCategoryDef {
    param([string]$Key)
    return $script:XRayCategoryByKey[$Key]
}

# クラス名やメソッド名の前置き (例: "com.zaxxer.hikari.HikariDataSource.", "## ", "Driver ") を許す
$script:XRayNamePrefix = '^(?:#+\s*)?(?:[\w$<>]+(?:\.|#|::|\s+))*'
$script:XRayConnectRegex = $script:XRayNamePrefix + '(?:connect|reconnect|forceConnect|initialConnect|createConnection|newConnection|openConnection|establishConnection|createPhysicalConnection|getPhysicalConnection|createManagedConnection|createPoolEntry|addConnection)(?:\([^)]*\))?\z'
$script:XRayBorrowRegex = $script:XRayNamePrefix + '(?:getConnection|borrowConnection|borrowObject|acquireConnection|getPooledConnection|reserveConnection|checkoutConnection|getManagedConnection|allocateConnection)(?:\([^)]*\))?\z'
# pool / jca は英数字の区切りでのみ見る。ObjectPool、JCache、commons.pool2 の部分文字列では DB とみなさない。
# ConnectionPool / JDBC pool のように接続プールと分かる語は対象に残す。
$script:XRayDbContextRegex = '(?i)jdbc|sql|datasource|data\s*source|(?:^|[^a-z])db(?:[^a-z]|$)|database|(?:connection|jdbc|sql|db)\s*pool|(?:^|[^a-z0-9])pool(?:[^a-z0-9]|$)|hikari|c3p0|dbcp|agroal|r2dbc|ironjacamar|(?:^|[^a-z0-9])jca(?:[^a-z0-9]|$)|managedconnection(?:factory)?|connectionmanager|rds|aurora|postgres|pgjdbc|mysql|mariadb|oracle|sqlserver|mssql|driver'
$script:XRayNonDbContextRegex = '(?i)http|jetty|netty|grpc|webdriver|chromedriver|thread\s*pool'
# 大文字小文字は区別する。Java の init / restore メソッドを Lambda の初期化と取り違えない。
$script:XRayInitRegex = '^(?:Initialization|Init|Restore|Cold\s*Start)\z'
# AWS::AppRunner::Service は含めない: App Runner で動く利用者自身のアプリが発行するセグメントの origin (ECS・EKS のコンテナと同じ)
$script:XRayManagedOriginRegex = '^AWS::(?:ApiGateway|CloudFront|Lambda\z|ElasticLoadBalancing|AppSync|StepFunctions|SNS|SQS|EventBridge)'

# 性能: ノードごとに何度も使う正規表現は一度だけ作る (毎回パターン文字列とオプションから引かない)。
# 大文字小文字の無視はカルチャに依存させない (トルコ語ロケールの I/ı などで判定が変わらないように)。
$script:XRayRxIgnoreCase = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant'
$script:XRayConnectRx = [regex]::new($script:XRayConnectRegex, $script:XRayRxIgnoreCase)
$script:XRayBorrowRx = [regex]::new($script:XRayBorrowRegex, $script:XRayRxIgnoreCase)
$script:XRayDbContextRx = [regex]::new($script:XRayDbContextRegex, $script:XRayRxIgnoreCase)
$script:XRayNonDbContextRx = [regex]::new($script:XRayNonDbContextRegex, $script:XRayRxIgnoreCase)
$script:XRayInitRx = [regex]::new($script:XRayInitRegex, [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
$script:XRayManagedOriginRx = [regex]::new($script:XRayManagedOriginRegex)
# 分類で参照する属性キー (db.* / code.*)。X-Ray の annotation キーはドットを使えない (OpenTelemetry の "db.system" は "db_system")
$script:XRayAttrKeyRx = [regex]::new('^(?:db|code)[._]', $script:XRayRxIgnoreCase)

function Test-XRayCallSegment {
    # 呼び出しそのものを表すセグメントか (呼び出し先であって、サービスではない)。Category を付けた後のノードに使う。
    #  - X-Ray が補った推論セグメント (inferred)
    #  - 親の無い呼び出し: OpenTelemetry の CLIENT スパンなどは、親が無いとサブセグメントではなくセグメントとして記録される。
    #    namespace (aws / remote) はサブセグメントの項目なので、サービスのセグメントには付かない。
    #    origin は呼び出しを記録した側 (コンテナなど) の種類で、呼び出し先の種類ではない
    param($Node)
    $doc = $Node.Doc
    if ($doc['inferred'] -is [bool] -and $doc['inferred']) { return $true }
    $ns = [string]$doc['namespace']
    return $ns -eq 'aws' -or $ns -eq 'remote' -or ($Node.Category -eq 'DbQuery' -and $Node.Children.Count -eq 0)
}

function Get-XRayRecorderName {
    # 呼び出しを記録したサービスの名前: OpenTelemetry のリソース属性 service.name (X-Ray では metadata の otel.resource.service.name になる)。無ければ空文字
    param($Node)
    $meta = $Node.Doc['metadata']
    if ($meta -isnot [System.Collections.IDictionary]) { return '' }
    foreach ($ns in $meta.get_Keys()) {
        $values = $meta[$ns]
        if ($values -isnot [System.Collections.IDictionary]) { continue }
        $name = $values['otel.resource.service.name']
        if ($name -is [string] -and $name.Trim()) { return $name.Trim() }
    }
    return ''
}

function Get-XRayAttributeIndexes {
    # annotations / metadata のうち、分類と SQL の照合に使う db.* / code.* の キー→値 を、ノードごとに 1 段の索引にする
    # (キーは小文字、'_' は '.'。値は $null にならない)。戻り値: ノードの順の索引の配列
    # 性能: 分類に関係しないキーは正規化・登録しない (OpenTelemetry のスパンは属性が多く、数千ノードで数秒かかっていた)。
    #   annotations / metadata の無いノードは空の索引を共有する。ノードごとに関数を呼ばない。
    #   .get_Keys() を使い、.psbase による PSObject ラップを避ける (数千ノードで 1 秒以上短縮)。
    param($Nodes)
    $IDict = [System.Collections.IDictionary]
    $rx = $script:XRayAttrKeyRx
    $empty = @{}
    $count = $Nodes.Count
    $indexes = [object[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $doc = $Nodes[$i].Doc
        $sources = @()
        $ann = $doc['annotations']
        if ($ann -is $IDict) { $sources += , $ann }
        $meta = $doc['metadata']
        if ($meta -is $IDict) {
            foreach ($ns in $meta.get_Keys()) {
                $m = $meta[$ns]
                if ($m -is $IDict) { $sources += , $m }
            }
        }
        $idx = $empty
        foreach ($src in $sources) {
            foreach ($k in $src.get_Keys()) {
                $ks = [string]$k
                if ($ks -notmatch $rx) { continue }
                $v = $src[$k]
                if ($null -eq $v -or $v -is $IDict -or ($v -is [string] -and [string]::IsNullOrWhiteSpace($v))) { continue }
                if ($idx -eq $empty) { $idx = @{} }
                $nk = $ks.ToLowerInvariant().Replace('_', '.')
                if ($null -eq $idx[$nk]) { $idx[$nk] = $v }
            }
        }
        $indexes[$i] = $idx
    }
    return , $indexes
}

$script:XRayDynamoNameRx = [regex]::new('^(?:amazon ?)?dynamodb(?:v2)?\z', $script:XRayRxIgnoreCase)

function Set-XRayNodeCategories {
    # 各ノードに分類キー (App / DbQuery / DbBorrow / DbConnect / Remote / Init) を付ける。Indexes: Get-XRayAttributeIndexes の結果
    # トレースに書かれている事実 (サブセグメント名・sql 属性・db.* 属性・namespace) だけで判定し、推測で DB 処理を作り出さない。
    # 親の分類を使うので、Nodes は親が子より先に並んでいること (New-XRayTraceModel の並び)。
    # 性能: ノードごとに関数を呼ばず (Windows PowerShell 5.1 は 1 回 数十 µs)、分類が決まったら次のノードへ進む。辞書は直接引き、
    #   正規表現は -match で照合する (PowerShell 7 は IsMatch・ContainsKey・Add などのメソッド呼び出しが 1 回 数〜十数 µs かかる)
    param($Nodes, $Indexes)
    $IDict = [System.Collections.IDictionary]
    $IList = [System.Collections.IList]
    $rxManaged = $script:XRayManagedOriginRx; $rxNonDb = $script:XRayNonDbContextRx; $rxDb = $script:XRayDbContextRx
    $rxConnect = $script:XRayConnectRx; $rxBorrow = $script:XRayBorrowRx; $rxInit = $script:XRayInitRx
    $rxDynamo = $script:XRayDynamoNameRx
    $count = $Nodes.Count
    :nextNode for ($i = 0; $i -lt $count; $i++) {
        $n = $Nodes[$i]
        $attr = $Indexes[$i]
        $doc = $n.Doc
        $name = [string]$n.Name
        $trimmedName = $name.Trim()
        # 名前の候補: サブセグメント名、code.function / code.function.name、code.namespace + '.' + 関数名
        $cands = @(); $cns = ''
        if ($name) { $cands = @($trimmedName) }
        $hasQueryText = $false; $hasDbAttr = $false
        if ($attr.Count -gt 0) {
            $cns = [string]$attr['code.namespace']
            $fn = [string]$attr['code.function']
            if (-not $fn) { $fn = [string]$attr['code.function.name'] }
            if ($fn) { $cands += $fn; if ($cns) { $cands += ($cns + '.' + $fn) } }
            # 空文字や空白だけの db.statement 等で getConnection を DB クエリに誤分類しない ($null を先に弾いて不要な正規表現評価を避ける)
            $hasQueryText = ($null -ne $attr['db.statement'] -and [string]$attr['db.statement'] -match '\S') -or
                ($null -ne $attr['db.query.text'] -and [string]$attr['db.query.text'] -match '\S')
            $hasDbAttr = $hasQueryText -or
                ($null -ne $attr['db.system'] -and [string]$attr['db.system'] -match '\S') -or
                ($null -ne $attr['db.system.name'] -and [string]$attr['db.system.name'] -match '\S') -or
                ($null -ne $attr['db.operation'] -and [string]$attr['db.operation'] -match '\S') -or
                ($null -ne $attr['db.operation.name'] -and [string]$attr['db.operation.name'] -match '\S') -or
                ($null -ne $attr['db.name'] -and [string]$attr['db.name'] -match '\S') -or
                ($null -ne $attr['db.namespace'] -and [string]$attr['db.namespace'] -match '\S')
        }
        # X-Ray の sql 属性 (本文または preparation) と、文そのもの (db.statement / db.query.text) はクエリ。
        # db.operation だけの getConnection は借り受けのままにする (操作名が SELECT とは限らない)。
        $sql = $doc['sql']
        if ($sql -is $IDict -and $sql.get_Count() -gt 0) {
            $hasDbAttr = $true
            if (($null -ne $sql['sanitized_query'] -and [string]$sql['sanitized_query'] -match '\S') -or $sql['preparation']) { $hasQueryText = $true }
        }
        $parent = $n.Parent
        $parentCat = $null
        if ($null -ne $parent) { $parentCat = $parent.Category }

        $aws = $doc['aws']
        $awsOperation = $null; $awsTable = $null
        if ($aws -is $IDict) {
            $awsOperation = $aws['operation']
            $awsTable = $aws['table_name']
            if (-not $awsTable -and $aws['table_names'] -is $IList -and $aws['table_names'].Count -gt 0) { $awsTable = $aws['table_names'][0] }
        }

        if ($n.Kind -eq 'Segment') {
            $n.Category = 'App'
            if ($doc['inferred'] -is [bool] -and $doc['inferred']) {
                # X-Ray が下流に補った推論セグメント (親が無い SQL / RDS の推論セグメントも含める)
                $n.Category = 'Remote'
                if ($hasDbAttr -or $awsTable -or $n.Origin -like 'AWS::DynamoDB*' -or $n.Origin -like 'Database::*' -or $n.Origin -like 'AWS::RDS*' -or $parentCat -eq 'DbQuery') { $n.Category = 'DbQuery' }
            }
            elseif ($n.Origin -and $n.Origin -match $rxManaged) { $n.Category = 'Remote' }
            elseif ($hasDbAttr) { $n.Category = 'DbQuery' }
            else {
                # 親の無い呼び出しがセグメントとして記録されたもの (Test-XRayCallSegment)
                $segNs = [string]$doc['namespace']
                if ($segNs -eq 'aws' -or $segNs -eq 'remote') {
                    $n.Category = 'Remote'
                    if ($segNs -eq 'aws' -and ($awsTable -or $trimmedName -match $rxDynamo)) { $n.Category = 'DbQuery' }
                }
            }
            continue
        }

        $ns = [string]$doc['namespace']
        $httpUrl = $null; $httpMethod = $null
        $http = $doc['http']
        if ($http -is $IDict) {
            $httpRequest = $http['request']
            if ($httpRequest -is $IDict) { $httpUrl = $httpRequest['url']; $httpMethod = $httpRequest['method'] }
        }

        # DynamoDB は sql / db.* が無くても DB クエリ。HTTP リクエストが一緒に付いていても Remote にしない。
        # 旧 SDK のサブセグメント名は AmazonDynamoDBv2 / Amazon DynamoDB。table_name / table_names があれば名前が違っても同じ。
        if ($ns -eq 'aws' -and ($awsTable -or $trimmedName -match $rxDynamo)) { $n.Category = 'DbQuery'; continue }
        # 明示的な HTTP 呼び出しは、親が DB でも DB 接続と誤認しない。sql / db.* がある呼び出しは下で DB クエリにする。
        if (-not $hasDbAttr -and ($httpUrl -or $httpMethod)) { $n.Category = 'Remote'; continue }
        # namespace=aws でも sql / db.* / getConnection / connect はここで Remote にせず、下の DB 判定へ進む。
        # (RDS Data API や aws 名前空間付きの SQL 計装を外部呼び出しに落とさない)
        $inDbContext = $hasDbAttr -or $parentCat -eq 'DbBorrow' -or $parentCat -eq 'DbConnect' -or $parentCat -eq 'DbQuery'
        if (-not $hasDbAttr) {
            $isNonDb = $false
            foreach ($c in $cands) { if ($c -match $rxNonDb) { $isNonDb = $true; break } }
            if (-not $isNonDb -and $cns -and $cns -match $rxNonDb) { $isNonDb = $true }
            if ($isNonDb) { $inDbContext = $false }
            elseif (-not $inDbContext) {
                foreach ($c in $cands) { if ($c -match $rxDb) { $inDbContext = $true; break } }
                if (-not $inDbContext -and $cns -and $cns -match $rxDb) { $inDbContext = $true }
            }
        }
        if ($inDbContext -and -not $hasQueryText) {
            # inDbContext は sql / db.* / 親の DB 分類 / JDBC らしい名前が無いと真にならない。namespace=aws だけでは借り受けにしない。
            foreach ($c in $cands) { if ($c -match $rxConnect) { $n.Category = 'DbConnect'; continue nextNode } }
            foreach ($c in $cands) { if ($c -match $rxBorrow) { $n.Category = 'DbBorrow'; continue nextNode } }
        }
        if ($hasDbAttr) { $n.Category = 'DbQuery'; continue }
        # 外部呼び出し / DB クエリの内側にある名前だけのサブセグメントは親の分類を引き継ぐ (Lambda サービスの直下の Initialization などは初期化)
        $inherit = -not $ns -and ($parentCat -eq 'Remote' -or $parentCat -eq 'DbQuery')
        if (-not $ns -and (-not $inherit -or ($null -ne $parent -and $parent.Origin -eq 'AWS::Lambda')) -and $trimmedName -match $rxInit) { $n.Category = 'Init'; continue }
        if ($inherit) { $n.Category = $parentCat; continue }
        if ($ns -eq 'remote' -or $ns -eq 'aws' -or $httpUrl -or $awsOperation) { $n.Category = 'Remote'; continue }
        $n.Category = 'App'
    }
}

function Get-XRayBucketRange {
    # 区間 [StartMs, EndMs] (トレース先頭からの相対ms) が占めるタイムライン列の範囲 (0 始まり) を返す。最低 1 列。
    param([double]$StartMs, [double]$EndMs, [double]$TotalMs, [int]$Buckets)
    if ($TotalMs -le 0) { return @(0, 0) }
    $eps = 1e-9
    $b0 = [int][math]::Floor($StartMs / $TotalMs * $Buckets + $eps)
    $b1 = [int][math]::Ceiling($EndMs / $TotalMs * $Buckets - $eps) - 1
    if ($b0 -lt 0) { $b0 = 0 }
    if ($b0 -gt $Buckets - 1) { $b0 = $Buckets - 1 }
    if ($b1 -lt $b0) { $b1 = $b0 }
    if ($b1 -gt $Buckets - 1) { $b1 = $Buckets - 1 }
    return @($b0, $b1)
}

function Get-XRayQuerySignatures {
    # DB クエリのノードごとの SQL / DynamoDB 操作 (それ以外のノードは $null)。
    # 明示的に別の SQL / 操作が記録されている場合だけ、同じ分類の入れ子でも別操作として扱うために使う。
    param($Nodes, $Indexes)
    $IDict = [System.Collections.IDictionary]
    $count = $Nodes.Count
    $sigs = [object[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $Nodes[$i]
        if ($n.Category -ne 'DbQuery') { continue }
        $sql = ''
        $sqlDoc = $n.Doc['sql']
        if ($sqlDoc -is $IDict) { $sql = ([string]$sqlDoc['sanitized_query']).Trim() }
        if (-not $sql) {
            $attr = $Indexes[$i]
            $sql = ([string]$attr['db.query.text']).Trim()
            if (-not $sql) { $sql = ([string]$attr['db.statement']).Trim() }
        }
        if ($sql) { $sigs[$i] = 'sql:' + $sql; continue }
        $aws = $n.Doc['aws']
        if ($aws -is $IDict) {
            $op = [string]$aws['operation']
            if ($op) {
                $tbl = [string]$aws['table_name']
                if (-not $tbl -and $aws['table_names'] -is [System.Collections.IList] -and $aws['table_names'].Count -gt 0) { $tbl = $aws['table_names'] -join ',' }
                $sigs[$i] = 'aws:' + $op + ':' + $tbl
            }
        }
    }
    return , $sigs
}

function Test-XRaySlowBorrow {
    param($Node, [double]$ThresholdMs)
    if ($null -eq $Node.DurationMs) { return $false }
    # エポック秒同士を double で引くと 50ms が 49.999952ms になる場合がある。
    # しきい値付近では元の十進表記で比較する。表示用の丸めでは直前の値も該当してしまう。
    if ([math]::Abs($Node.DurationMs - $ThresholdMs) -lt 0.001) {
        $style = [Globalization.NumberStyles]::Float
        $inv = [Globalization.CultureInfo]::InvariantCulture
        $start = [decimal]0; $end = [decimal]0
        if ([decimal]::TryParse((ConvertTo-ScalarText $Node.Doc['start_time']), $style, $inv, [ref]$start) -and
            [decimal]::TryParse((ConvertTo-ScalarText $Node.Doc['end_time']), $style, $inv, [ref]$end)) {
            try { return (($end - $start) * [decimal]1000) -ge [decimal]$ThresholdMs } catch { Write-Verbose $_.Exception.Message }
        }
    }
    return $Node.DurationMs -ge $ThresholdMs
}

function Invoke-XRayTraceAnalysis {
    # モデルの各ノードに Category / CategoryCode / SelfMs / SelfIntervals / DurationMs / Note を付け、
    # 分類別の集計と DB 接続イベント一覧を Model.Analysis に格納する。
    param($Model, [double]$SlowBorrowMs = 50)
    $nodes = $Model.Nodes
    $count = $nodes.Count
    # 性能: ノード ([pscustomobject]) をハッシュテーブルや HashSet のキーにしない。[pscustomobject] のハッシュ値はすべて同じなので、
    # キーが増えるほど検索が線形に遅くなる (Windows PowerShell 5.1 では 4,000 ノードで 40 秒以上かかっていた)。
    # ノードの位置 (Row - 1。この関数の最初に振る) で引く配列を使う。
    $byKey = $script:XRayCategoryByKey
    # 属性の索引は分類と SQL の照合で使うため 1 ノード 1 回だけ作る
    $attrs = Get-XRayAttributeIndexes $nodes
    Set-XRayNodeCategories $nodes $attrs
    $selfDone = $false
    if ($script:XlsxSerializerReady -and $count -gt 0) {
        $selfDone = [XRayTool.TraceNode]::ComputeSelfTimes($nodes, $script:XRayCategoryCodeByKey)
    }
    if (-not $selfDone) {
        for ($i = 0; $i -lt $count; $i++) {
            $n = $nodes[$i]
            $n.Row = $i + 1
            $n.CategoryCode = $byKey[$n.Category].Code
            $n.DurationMs = $null
            $n.SelfMs = $null
            $n.SelfIntervals = $null
            $n.SlowBorrow = $false
            $n.SelfIncomplete = $false
            if ($null -ne $n.Start -and $null -ne $n.End -and $n.End -ge $n.Start) { $n.DurationMs = ($n.End - $n.Start) * 1000.0 }
        }

        # 自己時間 = 親の区間から、親の区間に切り詰めた子の区間の和集合を除いた部分。
        # 子の区間を開始時刻順に並べて先頭から重なりをたどる (和集合を作ってから差を取るのと同じ結果)。
        for ($i = 0; $i -lt $count; $i++) {
            $n = $nodes[$i]
            if ($null -eq $n.DurationMs) { continue }
            $kids = $n.Children
            $kc = $kids.Count
            if ($kc -eq 0) {
                $n.SelfMs = $n.DurationMs
                if ($n.DurationMs -gt 0) { $n.SelfIntervals = ,@($n.Start, $n.End) }
                continue
            }
            $ns = [double]$n.Start; $ne = [double]$n.End
            $starts = [double[]]::new($kc); $ends = [double[]]::new($kc); $m = 0
            $inOrder = $true
            foreach ($c in $kids) {
                $cs = $c.Start; $ce = $c.End
                if ($null -ne $cs -and $null -ne $ce -and $ce -lt $cs) {
                    # 子の開始・終了が逆転している場合、親と重なる範囲を確定できないため未集計とする。
                    $n.SelfIncomplete = $true
                    break
                }
                if (($null -ne $cs -and $cs -ge $ne) -or ($null -ne $ce -and $ce -le $ns)) { continue }
                if ($null -eq $cs -or $null -eq $ce) {
                    # 不明な区間をトレース末尾で補うと、親の自己時間を実測値のように誤表示する。
                    $n.SelfIncomplete = $true
                    break
                }
                $s = [double]$cs; if ($s -lt $ns) { $s = $ns }
                $e = [double]$ce; if ($e -gt $ne) { $e = $ne }
                if ($e -gt $s) {
                    if ($m -gt 0 -and $s -lt $starts[$m - 1]) { $inOrder = $false }
                    $starts[$m] = $s; $ends[$m] = $e; $m++
                }
            }
            if ($n.SelfIncomplete) { continue }
            if (-not $inOrder) { [Array]::Sort($starts, $ends, 0, $m) }
            $cursor = $ns
            $sum = 0.0
            $n.SelfIntervals = @(
                for ($k = 0; $k -lt $m; $k++) {
                    if ($starts[$k] -gt $cursor) { , @($cursor, $starts[$k]); $sum += ($starts[$k] - $cursor) }
                    if ($ends[$k] -gt $cursor) { $cursor = $ends[$k] }
                }
                if ($ne -gt $cursor) { , @($cursor, $ne); $sum += ($ne - $cursor) }
            )
            $n.SelfMs = $sum * 1000.0
        }
    }

    # 同じ分類の入れ子は 1 回の操作とみなす (例: ラッパー DataSource.getConnection の内側の HikariDataSource.getConnection、
    # createPoolEntry の内側の Driver.connect、SQL サブセグメントの内側のローカル処理)。
    # 件数・合計所要・最大所要は一番外側だけで数え、二重に数えない (自己時間は元々重ならないのでそのまま)。
    # outer[i]: ノード i が内側にあるときの一番外側のノード ($null なら外側)。sigs[i]: DB クエリの SQL / 操作
    $outer = [object[]]::new($count)
    $sigs = Get-XRayQuerySignatures $nodes $attrs
    # 性能: 子サブセグメントのループ内で毎回 Test-XRayCallSegment 関数を呼ばないよう、Segment ノードだけ先に配列へ記録する
    $isCallSeg = [bool[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        if ($n.Kind -eq 'Segment') {
            $isCallSeg[$i] = Test-XRayCallSegment $n
            # X-Ray が下流に補った推論セグメントは呼び出し元と同じ操作を表す。
            # 呼び出し元自体が入れ子の内側なら、その一番外側を指す (注記の No. が内側のノードを指さないように。件数は従来どおり)
            $inferred = $n.Doc['inferred']
            if ($inferred -is [bool] -and $inferred -and $n.Parent -and $n.Parent.Category -eq $n.Category) {
                $pi = $n.Parent.Row - 1
                $o = $n.Parent
                if ($null -ne $outer[$pi]) { $o = $outer[$pi] }
                # 呼び出し元と SQL / AWS 操作が明示的に違う推論セグメントは別操作にする
                $different = $false
                if ($n.Category -eq 'DbQuery' -and $sigs[$i]) {
                    $oi = $o.Row - 1
                    if (($sigs[$pi] -and $sigs[$pi] -cne $sigs[$i]) -or ($sigs[$oi] -and $sigs[$oi] -cne $sigs[$i])) { $different = $true }
                }
                if (-not $different) { $outer[$i] = $o }
            }
            continue
        }
        $p = $n.Parent
        while ($null -ne $p) {
            $isSeg = $p.Kind -eq 'Segment'
            # 通常のサービスセグメントはサービス境界なので超えない。ただし呼び出し単独のセグメント (OTel CLIENT スパンなど) は外側の同一操作として検査する
            if ($isSeg -and -not $isCallSeg[$p.Row - 1]) { break }
            if ($p.Category -eq $n.Category) {
                $pi = $p.Row - 1
                $o = $p
                if ($null -ne $outer[$pi]) { $o = $outer[$pi] }
                if ($n.Category -eq 'DbQuery' -and $sigs[$i]) {
                    $oi = $o.Row - 1
                    if (($sigs[$pi] -and $sigs[$pi] -cne $sigs[$i]) -or ($sigs[$oi] -and $sigs[$oi] -cne $sigs[$i])) { break }
                }
                $outer[$i] = $o
                break
            }
            if ($isSeg) { break }
            $p = $p.Parent
        }
    }

    # 親子順の逆にたどり、借り受けごとの部分木の再走査を避ける。別サービスの接続は親に伝播させない。
    $connectBelow = [bool[]]::new($count)
    for ($i = $count - 1; $i -ge 0; $i--) {
        $n = $nodes[$i]
        if ($n.Parent -and $n.Kind -ne 'Segment' -and ($n.Category -eq 'DbConnect' -or $connectBelow[$i])) {
            $connectBelow[$n.Parent.Row - 1] = $true
        }
    }

    # 注記 (事実ベース / 推定は「推定」と明記)
    $events = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        $cat = $n.Category
        $notes = @()
        if ($n.HierarchyNote) { $notes += $n.HierarchyNote }
        if ($n.Kind -eq 'Segment' -and $null -eq $n.Parent -and -not $n.ParentId -and $isCallSeg[$i]) {
            # トレースマップでは Client からの直接の呼び出しになる。どこから呼んだかの手がかりとして、記録したサービスの名前を添える
            $note = 'どのサービスの処理にも属さない呼び出し (親の記録がなく、呼び出し単独でセグメントとして記録)'
            $recorder = Get-XRayRecorderName $n
            if ($recorder) { $note += '。記録したサービス: ' + $recorder }
            $notes += $note
        }
        if ($n.SelfIncomplete) { $notes += '子ノードの時刻に欠落または矛盾があるため、自己時間を計算できません' }
        if ($null -ne $outer[$i] -and ($cat -eq 'DbQuery' -or $cat -eq 'DbBorrow' -or $cat -eq 'DbConnect')) {
            $notes += ('外側の{0} (No.{1}) に含まれる処理 (件数・所要合計は外側で 1 回として集計)' -f $byKey[$cat].Label, $outer[$i].Row)
        }
        if ($null -eq $n.Start) {
            $notes += '開始時刻を確認できないため、所要時間と自己時間を計算できません'
        } elseif ($null -eq $n.End) {
            if ($n.InProgress) { $notes += '処理中のため終了時刻は未確定です。薄いグレーの区間は集計に含めません' }
            else { $notes += '終了時刻を確認できません。薄いグレーの区間は集計に含めません' }
        } elseif ($n.End -lt $n.Start) {
            $notes += '終了時刻が開始時刻より前のため、所要時間と自己時間を計算できません'
        }
        if ($cat -eq 'DbConnect') {
            $notes += 'DB への物理接続の新規作成と推定 (名前・属性による分類。接続成否や RDS Proxy〜DB 実体間の接続確立までは判別できません)'
            $events.Add($n)
        } elseif ($cat -eq 'DbBorrow') {
            if ($connectBelow[$i]) {
                $notes += '借り受け中に初期接続が発生 (配下スパンからの推定)'
            } elseif (Test-XRaySlowBorrow $n $SlowBorrowMs) {
                $notes += ('借り受けが {0} ms 以上 (推定: 物理接続の新規作成またはプールの空き待ち)' -f $SlowBorrowMs)
                $n.SlowBorrow = $true
            }
            $events.Add($n)
        }
        $n.Note = $notes -join ' / '
    }

    $stats = [ordered]@{}
    foreach ($d in $script:XRayCategoryDefs) {
        # Count/SelfMs: 全ノード (処理時間の内訳用)。Events/DurationMs/MaxMs: 同じ分類の入れ子を除いた外側のノードだけ (操作の回数と所要)
        $stats[$d.Key] = [pscustomobject]@{ Key = $d.Key; Count = 0; Events = 0; TimedEvents = 0; SelfCount = 0; SelfMs = 0.0; DurationMs = 0.0; MaxMs = $null }
    }
    $slow = 0; $selfMissing = 0; $missingChildTimes = 0
    $queries = [System.Collections.Generic.List[object]]::new()   # DB クエリ (同じ分類の入れ子は外側だけ)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        $st = $stats[$n.Category]
        $st.Count++
        if ($null -ne $n.SelfMs) {
            $st.SelfCount++
            $st.SelfMs += $n.SelfMs
        } else {
            $selfMissing++
            if ($n.SelfIncomplete) { $missingChildTimes++ }
        }
        if ($null -ne $outer[$i]) { continue }
        if ($n.SlowBorrow) { $slow++ }
        if ($n.Category -eq 'DbQuery') { $queries.Add($n) }
        $st.Events++
        if ($null -ne $n.DurationMs) {
            $st.TimedEvents++
            $st.DurationMs += $n.DurationMs
            if ($null -eq $st.MaxMs -or $n.DurationMs -gt $st.MaxMs) { $st.MaxMs = $n.DurationMs }
        }
    }
    $selfTotal = 0.0
    foreach ($k in $stats.get_Keys()) { $selfTotal += $stats[$k].SelfMs }
    $Model | Add-Member -Force -NotePropertyName Analysis -NotePropertyValue ([pscustomobject]@{
            Stats        = $stats
            SelfTotalMs  = $selfTotal
            SelfMissing  = $selfMissing
            MissingChildTimes = $missingChildTimes
            DbEvents     = $events
            DbQueries    = $queries
            SlowBorrows  = $slow
            SlowBorrowMs = $SlowBorrowMs
        })
    return $Model
}

function Get-XRayCompositeCodes {
    # タイムライン各列で「最も長く自己時間を占めた分類」のコードを返す (0 = 何も記録されていない)
    param($Model, [int]$Buckets)
    $total = [double]$Model.TotalMs
    if ($script:XlsxSerializerReady) {
        $nativeCodes = [XRayTool.TimelineBuilder]::BuildCompositeCodes($Model.Nodes, $total, $Model.TraceStart, $Buckets)
        if ($null -ne $nativeCodes) { return , $nativeCodes }
    }
    $codes = [int[]]::new($Buckets)
    if ($total -le 0 -or $null -eq $Model.TraceStart) { return , $codes }
    $cov = [double[,]]::new($Buckets, 10)
    $t0 = [double]$Model.TraceStart
    $eps = 1e-9
    $lastBucket = $Buckets - 1
    # 列の境界 (ms)。edge[b]〜edge[b + 1] が列 b
    $edge = [double[]]::new($Buckets + 1)
    for ($b = 0; $b -le $Buckets; $b++) { $edge[$b] = $total * $b / $Buckets }
    foreach ($n in $Model.Nodes) {
        if ($null -eq $n.SelfIntervals) { continue }
        $code = $n.CategoryCode
        foreach ($iv in $n.SelfIntervals) {
            $s = ($iv[0] - $t0) * 1000.0; $e = ($iv[1] - $t0) * 1000.0
            if ($e -le $s) { continue }
            # Get-XRayBucketRange と同じ計算 (性能のため区間ごとの関数呼び出しをしない)
            $b0 = [int][math]::Floor($s / $total * $Buckets + $eps)
            $b1 = [int][math]::Ceiling($e / $total * $Buckets - $eps) - 1
            if ($b0 -lt 0) { $b0 = 0 }
            if ($b0 -gt $lastBucket) { $b0 = $lastBucket }
            if ($b1 -lt $b0) { $b1 = $b0 }
            if ($b1 -gt $lastBucket) { $b1 = $lastBucket }
            for ($b = $b0; $b -le $b1; $b++) {
                # 区間と列の重なり
                $lo = $edge[$b]; if ($s -gt $lo) { $lo = $s }
                $hi = $edge[$b + 1]; if ($e -lt $hi) { $hi = $e }
                if ($hi -gt $lo) { $cov[$b, $code] += $hi - $lo }
            }
        }
    }
    for ($b = 0; $b -lt $Buckets; $b++) {
        $best = 0; $bestV = 0.0
        for ($c = 1; $c -lt 10; $c++) { if ($cov[$b, $c] -gt $bestV) { $bestV = $cov[$b, $c]; $best = $c } }
        $codes[$b] = $best
    }
    return , $codes
}


# ================================================================ OpenXML (.xlsx) 直接生成エンジン (旧 XRayXlsx.ps1)
# XRayXlsx.ps1 - 外部依存なしの OpenXML (.xlsx) 直接生成エンジン (XRayCommon.ps1 から dot-source して使用)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 特徴:
#  - Excel COM (Excel.Application) を起動せず、.NET 標準の System.IO.Compression.ZipArchive で本物の .xlsx を生成する。
#  - Windows PowerShell 5.1 / PowerShell 7 のどちらでも同じ .xlsx を高速に生成でき、COM の 0x80080005・
#    他ブック編集中の RPC_E_CALL_REJECTED・ロケール依存書式・先頭アポストロフィ除去などの問題を根本解消する。
#  - シートデータの XML 書き出しには C# (XRayNative.ps1) の高速シリアライザを使用し、C# コンパイルが制限された
#    環境 (AppLocker 等) でも純 PowerShell (.NET BCL のみ) へ自動でフォールバックして同一の .xlsx を生成する。

# 性能: Add-Type -AssemblyName は 1 回目に 0.2〜0.3 秒かかる (コンパイラなどの読み込み)。必要なのは .NET 標準のアセンブリだけなので直接読み込む。
# PowerShell 7 は型名から自動で読み込むので、この行では何もしない
if (-not ('System.IO.Compression.ZipArchive' -as [type])) {
    [void][System.Reflection.Assembly]::Load('System.IO.Compression, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089')
}

$script:XlsxXmlEscapeRx = [regex]::new('_x([0-9A-Fa-f]{4})_')
# XML 1.0 で使えない文字 (制御文字・U+FFFE / U+FFFF・片方だけのサロゲート)
$script:XlsxInvalidCharRx = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:XlsxHexCache = @{}   # 色 (Excel の整数値) → "RRGGBB"。図形・書式で同じ十数色を何度も使う
$script:XlsxSerializerReady = $null

# ---------------------------------------------------------------- 図形 (DrawingML)
# 位置はシート左上からのピクセル (96 dpi) で指定し、保存時に列幅・行の高さからセル + オフセットの位置へ換算する。
# 円や文字枠は左上のセルだけに固定して大きさを EMU で持つ (oneCellAnchor)。列幅の見積もりが実際と少し違っても円が楕円にならない。
$script:XlsxEmuPerPx = 9525
# 列幅 (文字数) → ピクセルの換算に使う、ブックの標準フォントの最大数字幅 (Excel の定義: 数字 0〜9 の幅の最大。96 dpi の整数ピクセル)。
# フォントの数字の幅 (1 em に対する割合) から求める。System.Drawing で実測しないので、実行する PC のフォントで出力が変わらない。
#  Meiryo UI: 0.621 em (図の字幅表 XRayMapGlyphW の数字と同じ)。10 pt (13.33 px) で 8.28 → 8 px
#  Calibri:   0.507 em。11 pt (14.67 px) で 7.44 → 7 px (Excel の既定のブックと同じ)
# 数字の幅が分からないフォントは 8 px とする。
$script:XlsxDigitEm = @{ 'Meiryo UI' = 0.621; 'Calibri' = 0.507 }
$script:XlsxMaxDigitWidth = 8

function Get-XlsxMaxDigitWidth {
    param([string]$FontName, [double]$FontSize)
    $em = $script:XlsxDigitEm[[string]$FontName]
    if ($null -eq $em -or $FontSize -le 0) { return [double]$script:XlsxMaxDigitWidth }
    return [double][math]::Max(1.0, [math]::Round($em * $FontSize * 96.0 / 72.0, [MidpointRounding]::AwayFromZero))
}

function Get-XlsxColumnPixels {
    # 列幅 (文字数) → ピクセル。OOXML の列幅 (表示幅 + 0.71) を Excel と同じ式で換算する (最大数字幅はブックの標準フォントから求めた値)
    param($Sheet, [int]$Col)
    $mdw = $script:XlsxMaxDigitWidth
    if ($null -ne $Sheet.Workbook -and $Sheet.Workbook.MaxDigitWidth -gt 0) { $mdw = [double]$Sheet.Workbook.MaxDigitWidth }
    $w = 8.43
    if ($Sheet.ColWidths.ContainsKey($Col)) { $w = [double]$Sheet.ColWidths[$Col] + 0.71 }
    return [double][math]::Truncate(((256.0 * $w + [math]::Truncate(128.0 / $mdw)) / 256.0) * $mdw)
}

function Get-XlsxRowPixels {
    param($Sheet, [int]$Row)
    $pt = 15.0
    if ($Sheet.RowHeights.ContainsKey($Row)) { $pt = [double]$Sheet.RowHeights[$Row] }
    return $pt * 96.0 / 72.0
}

function New-XlsxAnchorGrid {
    # 列の左端・行の上端のピクセル位置 (見積もり) を、MaxX / MaxY を超えるところまで前もって求める
    param($Sheet, [double]$MaxX, [double]$MaxY)
    $cols = [System.Collections.Generic.List[double]]::new(); $cols.Add(0.0)
    $acc = 0.0; $c = 1
    while ($acc -le $MaxX -and $c -le 16384) { $acc += Get-XlsxColumnPixels $Sheet $c; $cols.Add($acc); $c++ }
    $rows = [System.Collections.Generic.List[double]]::new(); $rows.Add(0.0)
    $acc = 0.0; $r = 1
    while ($acc -le $MaxY -and $r -le 1048576) { $acc += Get-XlsxRowPixels $Sheet $r; $rows.Add($acc); $r++ }
    return [pscustomobject]@{ Cols = $cols.ToArray(); Rows = $rows.ToArray() }
}

function Get-XlsxGridIndex {
    # Edges (昇順の境界) のうち、Value を含む区間の番号 (0 始まり) を二分探索で求める
    param([double[]]$Edges, [double]$Value)
    $lo = 0; $hi = $Edges.Count - 2
    if ($hi -lt 0) { return 0 }
    if ($Value -ge $Edges[$hi + 1]) { return $hi }
    while ($lo -lt $hi) {
        $mid = [int][math]::Floor(($lo + $hi + 1) / 2)
        if ($Edges[$mid] -le $Value) { $lo = $mid } else { $hi = $mid - 1 }
    }
    return $lo
}

function ConvertTo-XlsxAnchor {
    # シート上のピクセル位置 → @(列 0 始まり, 列内オフセット EMU, 行 0 始まり, 行内オフセット EMU)
    param($Sheet, [double]$X, [double]$Y, $Grid = $null)
    if ($X -lt 0) { $X = 0 }
    if ($Y -lt 0) { $Y = 0 }
    if ($null -eq $Grid) { $Grid = New-XlsxAnchorGrid $Sheet $X $Y }
    $ci = Get-XlsxGridIndex $Grid.Cols $X
    $ri = Get-XlsxGridIndex $Grid.Rows $Y
    $colOff = [long][math]::Round(($X - $Grid.Cols[$ci]) * $script:XlsxEmuPerPx)
    $rowOff = [long][math]::Round(($Y - $Grid.Rows[$ri]) * $script:XlsxEmuPerPx)
    return @($ci, $colOff, $ri, $rowOff)
}

function Get-XlsxColumnLeft {
    # 列 (1 始まり) の左端のピクセル位置 (見積もり)。性能: 幅の計算は列ごとに Get-XlsxColumnPixels を呼ばず、同じ幅は 1 回だけ計算する
    param($Sheet, [int]$Col)
    $acc = 0.0
    $widths = $Sheet.ColWidths
    $known = @{}
    for ($c = 1; $c -lt $Col; $c++) {
        $w = $widths[$c]
        if ($null -eq $w) { $w = -1.0 }
        $px = $known[$w]
        if ($null -eq $px) { $px = Get-XlsxColumnPixels $Sheet $c; $known[$w] = $px }
        $acc += $px
    }
    return $acc
}

function Get-XlsxRowTop {
    param($Sheet, [int]$Row)
    $acc = 0.0
    for ($r = 1; $r -lt $Row; $r++) { $acc += Get-XlsxRowPixels $Sheet $r }
    return $acc
}

function Add-XlsxShapeGroup {
    # 図形のグループを追加する。グループ全体を 1 つのセル (Col, Row: 1 始まり) の左上 + オフセット (ピクセル) に固定し、大きさを EMU で持つ。
    # 子の図形は -Sheet にこのグループを渡して Add-XlsxShape / Add-XlsxPath / Add-XlsxConnector で追加し、位置はグループの左上からのピクセルで指定する。
    # 子どうしの位置関係は列幅・行の高さの見積もりに左右されない (Excel の実際の列幅・表示倍率・DPI が見積もりと違っても、円と矢印がずれない)。
    param($Sheet, [int]$Col = 1, [int]$Row = 1, [double]$OffsetX = 0, [double]$OffsetY = 0, [double]$Width = 0, [double]$Height = 0,
        [string]$Name = 'Group', [string]$Description = '')
    if ($Sheet.Kind -eq 'Group') { throw 'グループの入れ子には対応していません。' }
    if ($Col -lt 1 -or $Col -gt 16384 -or $Row -lt 1 -or $Row -gt 1048576) { throw ('Excel のセル範囲外です: ({0},{1})' -f $Row, $Col) }
    $g = [pscustomobject]@{
        Kind = 'Group'; Col = $Col; Row = $Row; OffsetX = [math]::Max(0.0, $OffsetX); OffsetY = [math]::Max(0.0, $OffsetY)
        Width = $Width; Height = $Height; Name = $Name; Description = $Description
        Shapes = [System.Collections.Generic.List[object]]::new()
    }
    $Sheet.Shapes.Add($g)
    return $g
}

function New-XlsxShapeObject {
    # 図形 1 つの入れ物。C# の型 (XRayNative.ps1 の XRayTool.XlsxShape) を使えるときはその型、使えない環境では同じ項目を持つ [pscustomobject]。
    # 位置と大きさは入れ物 (シートまたはグループ) の左上からのピクセル
    param([string]$Kind, [string]$Name, [string]$Description)
    if ($script:XlsxSerializerReady) {
        $s = [XRayTool.XlsxShape]::new()
        $s.Kind = $Kind; $s.Name = $Name; $s.Description = $Description
        return $s
    }
    return [pscustomobject]@{
        Kind = $Kind; Name = $Name; Description = $Description
        X = 0.0; Y = 0.0; Width = 0.0; Height = 0.0; Geometry = ''; Adjust = $null                 # Shape: 図形の種類と調整値 @(名前, 値, 名前, 値, …)
        FillRgb = $null; FillAlpha = 1.0; LineRgb = $null; LineWidth = 1.0; LineDash = $false; Arrow = $false
        Ops = $null; Pts = $null                                                                   # Path / Bars / Connector: 命令 (M L C Z) と座標の並び
        RunTexts = $null; RunSizes = $null; RunBolds = $null; RunRgbs = $null; RunLines = $null    # 文字の並び (RunLines: 何行目か)
        LineCount = 0; LineSpacing = 0.0; HAlign = 'ctr'; VAnchor = 'ctr'; FontName = ''
    }
}

function Add-XlsxShape {
    # 図形 (楕円・四角・角丸四角・円弧の帯) を追加する。Sheet はシート、または Add-XlsxShapeGroup のグループ (位置はグループの左上から)。
    # FillColor / LineColor が $null なら塗り・線なし。FillAlpha: 塗りの不透明度 (0〜1)。
    # Adjust: 図形の調整値 (名前 → 値)。例: blockArc (円弧の帯) は adj1 = 開始角、adj2 = 終了角 (1/60000 度。3 時の方向が 0 で時計回り)、
    #   adj3 = 帯の太さ (図形の短辺に対する割合 × 100000)。
    # Paragraphs: 1 要素 = 1 行。@{ Text; Size (pt); Bold; Color }、または 1 行に色や太さの違う文字を並べる @{ Runs = @(@{ Text; Size; Bold; Color }, ...) }
    # LineSpacing: 行の間隔 (ポイント。0 ならフォントに任せる)。隣の図形と行の高さをそろえる表に使う
    param($Sheet, [double]$X, [double]$Y, [double]$Width, [double]$Height, [string]$Geometry = 'rect',
        $FillColor = $null, [double]$FillAlpha = 1.0, $LineColor = $null, [double]$LineWidth = 1.0, [switch]$LineDash,
        $Adjust = $null,
        $Paragraphs = @(), [string]$HAlign = 'ctr', [string]$VAnchor = 'ctr', [string]$FontName = '', [double]$LineSpacing = 0,
        [string]$Name = 'Shape', [string]$Description = '')
    $hexOf = $script:XlsxHexCache
    $s = New-XlsxShapeObject 'Shape' $Name $Description
    $s.X = $X; $s.Y = $Y; $s.Width = $Width; $s.Height = $Height
    if ($Geometry -notin @('rect', 'ellipse', 'roundRect', 'blockArc')) { $Geometry = 'rect' }
    $s.Geometry = $Geometry
    if ($null -ne $Adjust) {
        # 保存する XML の順序を決定的にする (Hashtable の列挙順に依存しない)
        $keys = [string[]]@($Adjust.Keys)
        [Array]::Sort($keys, [StringComparer]::Ordinal)
        $s.Adjust = [object[]]@(foreach ($k in $keys) { $k; [long]$Adjust[$k] })
    }
    if ($null -ne $FillColor) { $hex = $hexOf[$FillColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $FillColor }; $s.FillRgb = $hex; $s.FillAlpha = $FillAlpha }
    if ($null -ne $LineColor) { $hex = $hexOf[$LineColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $LineColor }; $s.LineRgb = $hex; $s.LineWidth = $LineWidth; $s.LineDash = [bool]$LineDash }
    $lines = @($Paragraphs)
    if ($lines.Count -gt 0) {
        $runTotal = 0
        for ($li = 0; $li -lt $lines.Count; $li++) {
            $p = $lines[$li]
            $runs = $p.Runs
            if ($null -eq $runs) { $runTotal++ } else { $runTotal += @($runs).Count }
        }
        $texts = [string[]]::new($runTotal); $sizes = [double[]]::new($runTotal)
        $bolds = [bool[]]::new($runTotal); $rgbs = [string[]]::new($runTotal); $at = [int[]]::new($runTotal)
        $ri = 0
        for ($li = 0; $li -lt $lines.Count; $li++) {
            # 1 行の文字の並び。Runs が無ければ行そのものを 1 つの並びとみなす
            $p = $lines[$li]
            $runs = $p.Runs; if ($null -eq $runs) { $runs = @($p) }
            foreach ($r in $runs) {
                $size = 9.0; if ($r.Size) { $size = [double]$r.Size } elseif ($p.Size) { $size = [double]$p.Size }
                $hex = $null
                if ($null -ne $r.Color) { $hex = $hexOf[$r.Color]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $r.Color } }
                $texts[$ri] = [string]$r.Text; $sizes[$ri] = $size; $bolds[$ri] = [bool]$r.Bold; $rgbs[$ri] = $hex; $at[$ri] = $li
                $ri++
            }
        }
        $s.RunTexts = $texts; $s.RunSizes = $sizes; $s.RunBolds = $bolds; $s.RunRgbs = $rgbs; $s.RunLines = $at
        $s.LineCount = $lines.Count; $s.LineSpacing = $LineSpacing
        if ($HAlign -notin @('l', 'ctr', 'r')) { $HAlign = 'ctr' }
        if ($VAnchor -notin @('t', 'ctr', 'b')) { $VAnchor = 'ctr' }
        $s.HAlign = $HAlign; $s.VAnchor = $VAnchor; $s.FontName = $FontName
    }
    $Sheet.Shapes.Add($s)
}

function Add-XlsxConnector {
    # 直線の矢印 (X1,Y1 → X2,Y2。終点に矢じり) を追加する
    param($Sheet, [double]$X1, [double]$Y1, [double]$X2, [double]$Y2, $LineColor = 0, [double]$LineWidth = 1.0,
        [switch]$NoArrow, [string]$Name = 'Connector', [string]$Description = '')
    $s = New-XlsxShapeObject 'Connector' $Name $Description
    $s.Pts = [double[]]@($X1, $Y1, $X2, $Y2); $s.LineRgb = ConvertTo-XlsxRgbHex $LineColor; $s.LineWidth = $LineWidth; $s.Arrow = -not $NoArrow
    $Sheet.Shapes.Add($s)
}

function Add-XlsxPath {
    # 線 (直線と 3 次ベジェ曲線の連なり) を追加する。終点に矢じりを付ける (-NoArrow で付けない)。
    # Commands: @('M', x, y) / @('L', x, y) / @('C', x1, y1, x2, y2, x, y) / @('Z') の並び (ピクセル。先頭は M)。List[object] などの入れ物に入れて渡す。
    # FillColor を渡すと、Z で閉じた形を塗りつぶす。LineColor が $null なら輪郭線を描かない
    param($Sheet, $Commands, $LineColor = 0, [double]$LineWidth = 1.0, [switch]$NoArrow, [switch]$LineDash, $FillColor = $null,
        [string]$Name = 'Path', [string]$Description = '')
    if ($script:XlsxSerializerReady -and $Commands -is [System.Collections.IList]) {
        $lHex = $null
        if ($null -ne $LineColor) { $lHex = $script:XlsxHexCache[$LineColor]; if ($null -eq $lHex) { $lHex = ConvertTo-XlsxRgbHex $LineColor } }
        $fHex = $null
        if ($null -ne $FillColor) { $fHex = $script:XlsxHexCache[$FillColor]; if ($null -eq $fHex) { $fHex = ConvertTo-XlsxRgbHex $FillColor } }
        $Sheet.Shapes.Add([XRayTool.XlsxShape]::CreatePath($Commands, $lHex, $LineWidth, (-not $NoArrow), [bool]$LineDash, $fHex, $Name, $Description))
        return
    }
    $ops = ''
    $pts = [double[]]@(foreach ($c in $Commands) {
            $op = [string]$c[0]
            $n = switch ($op) { 'M' { 2 } 'L' { 2 } 'C' { 6 } 'Z' { 0 } default { -1 } }
            if ($n -lt 0 -or $c.Count -ne $n + 1) { throw ('線の指定が正しくありません: {0}' -f ($c -join ' ')) }
            if ($ops -eq '' -and $op -ne 'M') { throw '線の指定は M (始点) から始めてください。' }
            $ops += $op
            for ($i = 1; $i -le $n; $i++) { [double]$c[$i] }
        })
    if ($ops.Length -lt 2) { throw '線には始点と 1 つ以上の線分が必要です。' }
    $s = New-XlsxShapeObject 'Path' $Name $Description
    $s.Ops = $ops; $s.Pts = $pts; $s.Arrow = -not $NoArrow
    if ($null -ne $LineColor) { $hex = $script:XlsxHexCache[$LineColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $LineColor }; $s.LineRgb = $hex; $s.LineWidth = $LineWidth; $s.LineDash = [bool]$LineDash }
    if ($null -ne $FillColor) { $hex = $script:XlsxHexCache[$FillColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $FillColor }; $s.FillRgb = $hex }
    $Sheet.Shapes.Add($s)
}

function Add-XlsxBars {
    # 塗りつぶした四角をまとめて 1 つの図形として追加する (輪郭線・文字なし)。Rects: 左, 上, 右, 下 の並び (ピクセル)。
    # 性能: 四角が何百あっても図形は 1 つで、四角ごとのオブジェクトを作らない
    param($Sheet, [double[]]$Rects, $FillColor, [string]$Name = 'Bars', [string]$Description = '')
    if ($Rects.Count -lt 4 -or $Rects.Count % 4 -ne 0) { throw '四角は 左, 上, 右, 下 の 4 つの値の並びで指定してください。' }
    $s = New-XlsxShapeObject 'Bars' $Name $Description
    $s.Pts = $Rects; $s.FillRgb = ConvertTo-XlsxRgbHex $FillColor
    $Sheet.Shapes.Add($s)
}

function Get-XlsxShapeBounds {
    # 図形の外接矩形 @(左, 上, 右, 下) (入れ物の左上からのピクセル)。線は制御点も含める (曲線は制御点の凸包の内側にある)
    param($Shape)
    if ($Shape.Kind -eq 'Shape') { return @($Shape.X, $Shape.Y, ($Shape.X + $Shape.Width), ($Shape.Y + $Shape.Height)) }
    $pts = $Shape.Pts
    $l = $pts[0]; $t = $pts[1]; $r = $l; $b = $t
    for ($i = 2; $i -lt $pts.Count; $i += 2) {
        $x = $pts[$i]; $y = $pts[$i + 1]
        if ($x -lt $l) { $l = $x } elseif ($x -gt $r) { $r = $x }
        if ($y -lt $t) { $t = $y } elseif ($y -gt $b) { $b = $y }
    }
    if ($Shape.Kind -eq 'Path' -and $null -ne $Shape.LineRgb) {
        # 水平・垂直の線でも大きさが 0 にならないよう、線の太さの分だけ広げる (輪郭線の無い塗りだけの形は広げない)
        $pad = [math]::Max(2.0, [double]$Shape.LineWidth * 96.0 / 72.0)
        return @(($l - $pad), ($t - $pad), ($r + $pad), ($b + $pad))
    }
    return @($l, $t, $r, $b)
}

function Get-XlsxLineXml {
    param([string]$Rgb, [double]$Width, [bool]$Dash, [bool]$Arrow, [bool]$Round)
    if (-not $Rgb) { return '<a:ln><a:noFill/></a:ln>' }
    $x = '<a:ln w="' + [long]($Width * 12700) + '"'
    if ($Round) { $x += ' cap="rnd"' }
    $x += '><a:solidFill><a:srgbClr val="' + $Rgb + '"/></a:solidFill>'
    if ($Dash) { $x += '<a:prstDash val="dash"/>' }
    if ($Round) { $x += '<a:round/>' }
    if ($Arrow) { $x += '<a:tailEnd type="triangle" w="med" len="med"/>' }
    return $x + '</a:ln>'
}

function Get-XlsxFillXml {
    param([string]$Rgb, [double]$Alpha = 1.0)
    if (-not $Rgb) { return '<a:noFill/>' }
    if ($Alpha -lt 1.0) { return '<a:solidFill><a:srgbClr val="' + $Rgb + '"><a:alpha val="' + [long]([math]::Max(0.0, $Alpha) * 100000) + '"/></a:srgbClr></a:solidFill>' }
    return '<a:solidFill><a:srgbClr val="' + $Rgb + '"/></a:solidFill>'
}

function Get-XlsxAnchorXml {
    # A: @(列 0 始まり, 列内オフセット EMU, 行 0 始まり, 行内オフセット EMU)
    param([string]$Tag, $A)
    return '<xdr:' + $Tag + '><xdr:col>' + $A[0] + '</xdr:col><xdr:colOff>' + $A[1] + '</xdr:colOff><xdr:row>' + $A[2] + '</xdr:row><xdr:rowOff>' + $A[3] + '</xdr:rowOff></xdr:' + $Tag + '>'
}

function Get-XlsxShapeXml {
    # 図形 1 つ (xdr:sp / xdr:cxnSp) の XML。C# の XlsxDrawingWriter.Append と同じ XML を作る (C# をコンパイルできない環境用。同じになることをテストで確かめる)。
    # BaseX / BaseY: 図形の座標の原点 (シートまたはグループの左上) のシート上のピクセル位置 (a:xfrm の値にだけ使う)
    # [long]$x は最も近い整数への丸め (中間は偶数。C# の Convert.ToInt64 と同じ)
    param($Shape, [double]$BaseX, [double]$BaseY, [int]$Id)
    $emu = $script:XlsxEmuPerPx
    $kind = $Shape.Kind
    $props = '<xdr:cNvPr id="' + $Id + '" name="' + (ConvertTo-XlsxXmlText $Shape.Name -Attribute) + '" descr="' + (ConvertTo-XlsxXmlText $Shape.Description -Attribute) + '"/>'
    $bd = Get-XlsxShapeBounds $Shape
    $left = $bd[0]; $top = $bd[1]
    $cx = [long](($bd[2] - $left) * $emu); $cy = [long](($bd[3] - $top) * $emu)
    $frame = '<a:off x="' + [long](($BaseX + $left) * $emu) + '" y="' + [long](($BaseY + $top) * $emu) + '"/><a:ext cx="' + $cx + '" cy="' + $cy + '"/></a:xfrm>'
    $pts = $Shape.Pts
    if ($kind -eq 'Connector') {
        $flip = ''
        if ($pts[2] -lt $pts[0]) { $flip += ' flipH="1"' }
        if ($pts[3] -lt $pts[1]) { $flip += ' flipV="1"' }
        return '<xdr:cxnSp macro=""><xdr:nvCxnSpPr>' + $props + '<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm' + $flip + '>' + $frame +
            '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>' + (Get-XlsxLineXml $Shape.LineRgb $Shape.LineWidth $false $Shape.Arrow $false) + '</xdr:spPr></xdr:cxnSp>'
    }
    $x = '<xdr:sp macro="" textlink=""><xdr:nvSpPr>' + $props + '<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm>' + $frame
    if ($kind -ne 'Shape') {
        # 線・塗りの形: 座標は外接矩形の左上からの EMU (パスの座標系 = 図形の大きさ)。塗りがなければ開いた線 (fill="none")
        $pathFill = ' fill="none"'; if ($Shape.FillRgb) { $pathFill = '' }
        $x += '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="' + $cx + '" h="' + $cy + '"' + $pathFill + '>'
        if ($kind -eq 'Bars') {
            for ($i = 0; $i -lt $pts.Count; $i += 4) {
                $x0 = [string][long](($pts[$i] - $left) * $emu); $y0 = [string][long](($pts[$i + 1] - $top) * $emu)
                $x1 = [string][long](($pts[$i + 2] - $left) * $emu); $y1 = [string][long](($pts[$i + 3] - $top) * $emu)
                $x += '<a:moveTo><a:pt x="' + $x0 + '" y="' + $y0 + '"/></a:moveTo><a:lnTo><a:pt x="' + $x1 + '" y="' + $y0 + '"/></a:lnTo><a:lnTo><a:pt x="' + $x1 + '" y="' + $y1 +
                    '"/></a:lnTo><a:lnTo><a:pt x="' + $x0 + '" y="' + $y1 + '"/></a:lnTo><a:close/>'
            }
        } else {
            $i = 0
            foreach ($op in $Shape.Ops.ToCharArray()) {
                if ($op -eq 'Z') { $x += '<a:close/>'; continue }
                $tag = 'lnTo'; $n = 1
                if ($op -eq 'M') { $tag = 'moveTo' } elseif ($op -eq 'C') { $tag = 'cubicBezTo'; $n = 3 }
                $x += '<a:' + $tag + '>'
                for ($k = 0; $k -lt $n; $k++) { $x += '<a:pt x="' + [long](($pts[$i] - $left) * $emu) + '" y="' + [long](($pts[$i + 1] - $top) * $emu) + '"/>'; $i += 2 }
                $x += '</a:' + $tag + '>'
            }
        }
        return $x + '</a:path></a:pathLst></a:custGeom>' + (Get-XlsxFillXml $Shape.FillRgb) + (Get-XlsxLineXml $Shape.LineRgb $Shape.LineWidth $Shape.LineDash $Shape.Arrow $true) + '</xdr:spPr></xdr:sp>'
    }
    $x += '<a:prstGeom prst="' + $Shape.Geometry + '"><a:avLst>'
    if ($null -ne $Shape.Adjust) { for ($i = 0; $i -lt $Shape.Adjust.Count; $i += 2) { $x += '<a:gd name="' + $Shape.Adjust[$i] + '" fmla="val ' + $Shape.Adjust[$i + 1] + '"/>' } }
    $x += '</a:avLst></a:prstGeom>' + (Get-XlsxFillXml $Shape.FillRgb $Shape.FillAlpha) + (Get-XlsxLineXml $Shape.LineRgb $Shape.LineWidth $Shape.LineDash $false $false) + '</xdr:spPr>'
    if ($Shape.LineCount -gt 0) {
        $x += '<xdr:txBody><a:bodyPr vertOverflow="overflow" horzOverflow="overflow" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="' + $Shape.VAnchor + '" anchorCtr="0" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
        $font = ''
        if ($Shape.FontName) {
            $face = ConvertTo-XlsxXmlText $Shape.FontName -Attribute
            $font = '<a:latin typeface="' + $face + '"/><a:ea typeface="' + $face + '"/><a:cs typeface="' + $face + '"/>'
        }
        $paraHead = '<a:p><a:pPr algn="' + $Shape.HAlign + '"/>'
        if ($Shape.LineSpacing -gt 0) { $paraHead = '<a:p><a:pPr algn="' + $Shape.HAlign + '"><a:lnSpc><a:spcPts val="' + [long]($Shape.LineSpacing * 100) + '"/></a:lnSpc></a:pPr>' }
        $i = 0
        for ($li = 0; $li -lt $Shape.LineCount; $li++) {
            $x += $paraHead
            $size = 9.0
            while ($i -lt $Shape.RunTexts.Count -and $Shape.RunLines[$i] -eq $li) {
                $size = $Shape.RunSizes[$i]
                if ($Shape.RunTexts[$i]) {
                    $x += '<a:r><a:rPr lang="ja-JP" altLang="en-US" sz="' + [long]($size * 100) + '"'
                    if ($Shape.RunBolds[$i]) { $x += ' b="1"' }
                    $x += '>'
                    if ($Shape.RunRgbs[$i]) { $x += '<a:solidFill><a:srgbClr val="' + $Shape.RunRgbs[$i] + '"/></a:solidFill>' }
                    $x += $font + '</a:rPr><a:t>' + (ConvertTo-XlsxXmlText $Shape.RunTexts[$i]) + '</a:t></a:r>'
                }
                $i++
            }
            $x += '<a:endParaRPr lang="ja-JP" altLang="en-US" sz="' + [long]($size * 100) + '"/></a:p>'
        }
        $x += '</xdr:txBody>'
    }
    return $x + '</xdr:sp>'
}

function Get-XlsxDrawingXml {
    # シートの図形を DrawingML (xl/drawings/drawingN.xml) にする。Native: 図形の XML を C# (XRayTool.XlsxDrawingWriter) で書く
    param($Sheet, [switch]$Native)
    $emu = $script:XlsxEmuPerPx
    $sb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">')
    $id = 2
    # グループ以外の図形は、シート上のピクセル位置を列幅・行の高さの見積もりからセル + オフセットへ換算する
    $maxX = 0.0; $maxY = 0.0
    foreach ($sh in $Sheet.Shapes) {
        if ($sh.Kind -eq 'Group') { continue }
        $bd = Get-XlsxShapeBounds $sh
        if ($bd[2] -gt $maxX) { $maxX = $bd[2] }
        if ($bd[3] -gt $maxY) { $maxY = $bd[3] }
    }
    $grid = New-XlsxAnchorGrid $Sheet $maxX $maxY
    foreach ($sh in $Sheet.Shapes) {
        if ($sh.Kind -eq 'Group') {
            # グループは左上のセルにだけ固定する (oneCellAnchor)。子の座標系 (chOff / chExt) はグループの大きさと同じにして拡大縮小しない
            $w = [double]$sh.Width; $h = [double]$sh.Height
            $typed = $null
            if ($Native) {
                $typed = [XRayTool.XlsxShape[]]$sh.Shapes.ToArray()
                $ext = [XRayTool.XlsxDrawingWriter]::Extent($typed, $w, $h); $w = $ext[0]; $h = $ext[1]
            } else {
                foreach ($child in $sh.Shapes) {
                    $bd = Get-XlsxShapeBounds $child
                    if ($bd[2] -gt $w) { $w = $bd[2] }
                    if ($bd[3] -gt $h) { $h = $bd[3] }
                }
            }
            $gx = (Get-XlsxColumnLeft $Sheet $sh.Col) + $sh.OffsetX
            $gy = (Get-XlsxRowTop $Sheet $sh.Row) + $sh.OffsetY
            $ext = 'cx="' + [long]($w * $emu) + '" cy="' + [long]($h * $emu) + '"'
            $off = 'x="' + [long]($gx * $emu) + '" y="' + [long]($gy * $emu) + '"'
            [void]$sb.Append('<xdr:oneCellAnchor>' + (Get-XlsxAnchorXml 'from' @(($sh.Col - 1), [long]($sh.OffsetX * $emu), ($sh.Row - 1), [long]($sh.OffsetY * $emu))) +
                '<xdr:ext ' + $ext + '/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="' + $id + '" name="' + (ConvertTo-XlsxXmlText ([string]$sh.Name) -Attribute) +
                '" descr="' + (ConvertTo-XlsxXmlText ([string]$sh.Description) -Attribute) + '"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>' +
                '<xdr:grpSpPr><a:xfrm><a:off ' + $off + '/><a:ext ' + $ext + '/><a:chOff ' + $off + '/><a:chExt ' + $ext + '/></a:xfrm></xdr:grpSpPr>')
            $id++
            if ($Native) { [XRayTool.XlsxDrawingWriter]::Append($sb, $typed, $gx, $gy, $id); $id += $typed.Count }
            else { foreach ($child in $sh.Shapes) { [void]$sb.Append((Get-XlsxShapeXml $child $gx $gy $id)); $id++ } }
            [void]$sb.Append('</xdr:grpSp><xdr:clientData/></xdr:oneCellAnchor>')
            continue
        }
        if ($sh.Kind -ne 'Shape') {
            $bd = Get-XlsxShapeBounds $sh
            [void]$sb.Append('<xdr:twoCellAnchor editAs="oneCell">' + (Get-XlsxAnchorXml 'from' (ConvertTo-XlsxAnchor $Sheet $bd[0] $bd[1] $grid)) +
                (Get-XlsxAnchorXml 'to' (ConvertTo-XlsxAnchor $Sheet $bd[2] $bd[3] $grid)) + (Get-XlsxShapeXml $sh 0 0 $id) + '<xdr:clientData/></xdr:twoCellAnchor>')
            $id++
            continue
        }
        [void]$sb.Append('<xdr:oneCellAnchor>' + (Get-XlsxAnchorXml 'from' (ConvertTo-XlsxAnchor $Sheet $sh.X $sh.Y $grid)) +
            '<xdr:ext cx="' + [long]($sh.Width * $emu) + '" cy="' + [long]($sh.Height * $emu) + '"/>' + (Get-XlsxShapeXml $sh 0 0 $id) + '<xdr:clientData/></xdr:oneCellAnchor>')
        $id++
    }
    [void]$sb.Append('</xdr:wsDr>')
    return $sb.ToString()
}

function Initialize-XlsxSerializer {
    param([switch]$ForcePowerShell)
    if ($ForcePowerShell) { return $false }
    if ($null -ne $script:XlsxSerializerReady) { return $script:XlsxSerializerReady }
    Wait-XRayNativeCompile
    try {
        if (-not ('XRayTool.XlsxSheetWriter' -as [type])) {
            Add-Type -TypeDefinition $script:XlsxSerializerSource -ErrorAction Stop
        }
        $script:XlsxSerializerReady = $true
    } catch {
        Write-Verbose ('C# OpenXML シリアライザを使えないため PowerShell 実装を使用します: {0}' -f $_.Exception.Message)
        $script:XlsxSerializerReady = $false
    }
    return $script:XlsxSerializerReady
}

function ConvertTo-XlsxRgbHex {
    param($Color)
    if ($null -eq $Color) { return $null }
    if ($Color -is [string]) {
        $s = $Color.Trim().TrimStart('#')
        if ($s.Length -eq 8) { $s = $s.Substring(2) }
        if ($s.Length -eq 6) { return $s.ToUpperInvariant() }
        return $null
    }
    $v = [int]$Color
    if ($v -lt 0) { return $null }
    $hex = $script:XlsxHexCache[$v]
    if ($null -eq $hex) {
        $hex = '{0:X2}{1:X2}{2:X2}' -f ($v -band 0xFF), (($v -shr 8) -band 0xFF), (($v -shr 16) -band 0xFF)
        $script:XlsxHexCache[$v] = $hex
    }
    return $hex
}

function ConvertTo-XlsxXmlText {
    # XML 1.0 で使えない文字を除き、& < > (属性は " も) をエスケープする (C# の CleanXmlText / EscapeXml / EscapeSharedString と同じ結果)
    # 性能: 1 文字ずつ調べない (ほとんどの文字列は書き換えが要らない)
    param([string]$Text, [switch]$Attribute, [switch]$SharedString)
    if (-not $Text) { return '' }
    $s = $Text
    if ($s -match $script:XlsxInvalidCharRx) { $s = $script:XlsxInvalidCharRx.Replace($s, '') }
    if ($SharedString -and $s.IndexOf('_x', [StringComparison]::Ordinal) -ge 0) {
        $s = $script:XlsxXmlEscapeRx.Replace($s, '_x005F_x$1_')
    }
    if ($s -match '[&<>"]') {
        $s = $s.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
        if ($Attribute) { $s = $s.Replace('"', '&quot;') }
    }
    return $s
}

function New-XlsxWorkbook {
    param([string]$DefaultFontName = 'Meiryo UI', [double]$DefaultFontSize = 10)
    [void](Initialize-XlsxSerializer)   # 書式の操作を最初から C# の型で作れるようにする
    return [pscustomobject]@{
        DefaultFontName  = $DefaultFontName
        DefaultFontSize  = $DefaultFontSize
        # 列幅のピクセル換算に使う最大数字幅 (ブックを作るときに 1 回だけ決める)
        MaxDigitWidth    = (Get-XlsxMaxDigitWidth $DefaultFontName $DefaultFontSize)
        Sheets           = [System.Collections.Generic.List[object]]::new()
        ActiveSheetIndex = 0
    }
}

function Add-XlsxWorksheet {
    param($Workbook, [Parameter(Mandatory)][string]$Name)
    if ($Name.Length -gt 31) { throw ('シート名が 31 文字を超えています: {0}' -f $Name) }
    $ws = [pscustomobject]@{
        Workbook           = $Workbook
        Name               = $Name
        TabColor           = $null
        ShowGridLines      = $false
        SplitRow           = 0
        SplitColumn        = 0
        FreezePanes        = $false
        ColWidths          = [System.Collections.Generic.Dictionary[int, double]]::new()
        RowHeights         = [System.Collections.Generic.Dictionary[int, double]]::new()
        CustomHeightRows   = [System.Collections.Generic.HashSet[int]]::new()
        RowBlocks          = [System.Collections.Generic.List[object]]::new()
        SingleCells        = [System.Collections.Generic.List[object]]::new()
        StyleOps           = [System.Collections.Generic.List[object]]::new()
        BorderOps          = [System.Collections.Generic.List[object]]::new()
        ConditionalFormats = [System.Collections.Generic.List[object]]::new()
        Tables             = [System.Collections.Generic.List[object]]::new()
        AutoFilterRef      = $null
        MergeCells         = [System.Collections.Generic.List[string]]::new()
        Shapes             = [System.Collections.Generic.List[object]]::new()
        MaxRow             = 0
        MaxCol             = 0
    }
    $Workbook.Sheets.Add($ws)
    return $ws
}

function Set-XlsxColumnWidth {
    param($Sheet, [int]$Col, [double]$Width, [int]$EndCol = 0)
    if ($EndCol -le 0) { $EndCol = $Col }
    for ($c = $Col; $c -le $EndCol; $c++) {
        $Sheet.ColWidths[$c] = $Width
    }
}

function Set-XlsxRowHeight {
    param($Sheet, [int]$Row, [double]$Height, [bool]$CustomHeight = $true)
    $Sheet.RowHeights[$Row] = $Height
    if ($CustomHeight) { [void]$Sheet.CustomHeightRows.Add($Row) }
    else { [void]$Sheet.CustomHeightRows.Remove($Row) }
    if ($Row -gt $Sheet.MaxRow) { $Sheet.MaxRow = $Row }
}

function Set-XlsxRowHeights {
    # 連続する行に同じ高さを付ける (Set-XlsxRowHeight を行ごとに呼ばない)
    param($Sheet, [int]$R1, [int]$R2, [double]$Height)
    $heights = $Sheet.RowHeights; $custom = $Sheet.CustomHeightRows
    for ($r = $R1; $r -le $R2; $r++) { $heights[$r] = $Height; [void]$custom.Add($r) }
    if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
}

function Set-XlsxView {
    param($Sheet, [int]$SplitRow = 0, [int]$SplitColumn = 0, [bool]$ShowGridLines = $false)
    $Sheet.ShowGridLines = $ShowGridLines
    $Sheet.SplitRow = $SplitRow
    $Sheet.SplitColumn = $SplitColumn
    $Sheet.FreezePanes = ($SplitRow -gt 0 -or $SplitColumn -gt 0)
}

function Set-XlsxCell {
    param($Sheet, [int]$Row, [int]$Col, $Value, [switch]$AsText)
    if ($Row -lt 1 -or $Row -gt 1048576 -or $Col -lt 1 -or $Col -gt 16384) { throw ('Excel のセル範囲外です: ({0},{1})' -f $Row, $Col) }
    if ($Row -gt $Sheet.MaxRow) { $Sheet.MaxRow = $Row }
    if ($Col -gt $Sheet.MaxCol) { $Sheet.MaxCol = $Col }
    if ($null -eq $Value) { return }
    $kind = [byte]1; $str = $null; $num = 0.0; $disp = $null
    if ($Value -is [string]) {
        $str = $Value
        if ($str.Length -gt 32000 -or $str -match $script:XRayCtrlRegex) { $str = ConvertTo-CellText $str }
    } elseif (($script:XlsxSerializerReady -and $Value -is [XRayTool.LinkFormula]) -or $Value.PSObject.TypeNames[0] -eq 'XRay.LinkFormula') {
        $kind = [byte]3
        $f = [string]$Value.Formula
        if ($f.StartsWith('=')) { $f = $f.Substring(1) }
        $str = $f
        $disp = [string]$Value.Text
    } else {
        $v = $Value
        if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
        if (-not $AsText -and (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal]) -or ($v -is [single]))) {
            $d = [double]$v
            if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return }
            $kind = [byte]2
            $num = $d
        } else {
            $kind = [byte]1
            $str = ConvertTo-CellText (ConvertTo-ScalarText $v)
        }
    }
    $Sheet.SingleCells.Add([pscustomobject]@{
        Row = $Row; Col = $Col; Kind = $kind; Str = $str; Num = $num; Display = $disp
    })
    if ($AsText -and $kind -eq 1) {
        Set-XlsxStyle -Sheet $Sheet -R1 $Row -C1 $Col -R2 $Row -C2 $Col -NumFmt '@'
    }
}

function Write-XlsxRows {
    # object[] の配列を (Row, Col) 起点でシートに追加する。戻り値: @{ R1; C1; R2; C2; Ref }
    param($Sheet, [int]$Row, [int]$Col, $Rows, [switch]$AsText, [int]$HeaderRows = 0, [int[]]$FormulaColumns)
    if ($Rows -is [object[]]) { $list = $Rows }
    elseif ($Rows -is [System.Collections.Generic.List[object]]) { $list = $Rows.ToArray() }
    else { $list = @($Rows) }
    $rowCount = $list.Count
    if ($rowCount -eq 0) { return $null }

    # 性能: C# が使えるときは最大列数・セルの走査・型判定・ブロック構築を 1 回の C# 呼び出しで行う (数万行で数十倍高速)。
    # PowerShell の PSCustomObject が混在したときは null を返し、下の PowerShell 実装へフォールバックする。
    $built = $null
    if ($script:XlsxSerializerReady) {
        $built = [XRayTool.XlsxRowBlockBuilder]::Build($list, $Row, $Col, [bool]$AsText, $HeaderRows, $FormulaColumns)
    }
    if ($null -ne $built) {
        $maxC = $built.Block.ColCount
        $lastRow = $Row + $rowCount - 1
        $lastCol = $Col + $maxC - 1
        if ($AsText) {
            $dataRow = $Row + $HeaderRows
            if ($HeaderRows -gt 0) {
                Set-XlsxStyle -Sheet $Sheet -R1 $Row -C1 $Col -R2 ($dataRow - 1) -C2 $lastCol -NumFmt '@'
            }
            if ($dataRow -le $lastRow) {
                $ck = $built.ColKinds
                $j = 0
                while ($j -lt $maxC) {
                    $k = $j
                    while ($k + 1 -lt $maxC -and $ck[$k + 1] -eq $ck[$j]) { $k++ }
                    $nf = if ($ck[$j] -eq 0) { '@' } else { 'General' }
                    Set-XlsxStyle -Sheet $Sheet -R1 $dataRow -C1 ($Col + $j) -R2 $lastRow -C2 ($Col + $k) -NumFmt $nf
                    $j = $k + 1
                }
            }
        }
        $Sheet.RowBlocks.Add($built.Block)
        if ($lastRow -gt $Sheet.MaxRow) { $Sheet.MaxRow = $lastRow }
        if ($lastCol -gt $Sheet.MaxCol) { $Sheet.MaxCol = $lastCol }
        return [pscustomobject]@{
            R1 = $Row; C1 = $Col; R2 = $lastRow; C2 = $lastCol
            Ref = Get-XRayAddress $Row $Col $lastRow $lastCol
        }
    }

    $maxC = 0
    foreach ($r in $list) { if ($r.Count -gt $maxC) { $maxC = $r.Count } }
    if ($maxC -eq 0) { return $null }
    if ($Row -lt 1 -or $Col -lt 1 -or ([long]$Row + $rowCount - 1) -gt 1048576 -or ([long]$Col + $maxC - 1) -gt 16384) {
        throw 'Excel の行数・列数上限を超えています。入力を分割してください。'
    }
    $isFormula = [bool[]]::new($maxC)
    if ($null -ne $FormulaColumns) { foreach ($fc in $FormulaColumns) { if ($fc -ge 0 -and $fc -lt $maxC) { $isFormula[$fc] = $true } } }
    $hasNum = [bool[]]::new($maxC); $hasStr = [bool[]]::new($maxC); $hasObj = [bool[]]::new($maxC)

    $kinds = [byte[,]]::new($rowCount, $maxC)
    $strs = [string[,]]::new($rowCount, $maxC)
    $nums = [double[,]]::new($rowCount, $maxC)
    $disps = [string[,]]::new($rowCount, $maxC)
    $ctrl = $script:XRayCtrlRegex
    $minDouble = [double]::MinValue; $maxDouble = [double]::MaxValue

    # 性能: セルの数だけ回るので、関数もメソッドも呼ばない (PowerShell 7 はメソッド呼び出しが 1 回 数〜十数 µs かかる)
    for ($i = 0; $i -lt $rowCount; $i++) {
        $r = $list[$i]
        $isData = $i -ge $HeaderRows
        $n = $r.Count
        for ($j = 0; $j -lt $n; $j++) {
            $v = $r[$j]
            if ($null -eq $v) { continue }
            if ($isData -and $isFormula[$j] -and (($script:XlsxSerializerReady -and $v -is [XRayTool.LinkFormula]) -or $v.PSObject.TypeNames[0] -eq 'XRay.LinkFormula')) {
                $f = [string]$v.Formula
                if ($f.StartsWith('=')) { $f = $f.Substring(1) }
                $kinds[$i, $j] = [byte]3
                $strs[$i, $j] = $f
                $disps[$i, $j] = [string]$v.Text
                continue
            }
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
            if ($v -is [string]) {
                if ($v.Length -gt 32000 -or $v -match $ctrl) { $v = ConvertTo-CellText $v }
                $kinds[$i, $j] = [byte]1
                $strs[$i, $j] = $v
                if ($isData -and -not $isFormula[$j]) { $hasStr[$j] = $true }
            } elseif (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal]) -or ($v -is [single])) {
                $d = [double]$v
                if ($d -ge $minDouble -and $d -le $maxDouble) {   # NaN と無限大は空のセルにする
                    $kinds[$i, $j] = [byte]2
                    $nums[$i, $j] = $d
                    if ($isData) { $hasNum[$j] = $true }
                }
            } else {
                $kinds[$i, $j] = [byte]1
                $strs[$i, $j] = ConvertTo-CellText (ConvertTo-ScalarText $v)
                if ($isData) { $hasObj[$j] = $true }
            }
        }
    }

    $lastRow = $Row + $rowCount - 1
    $lastCol = $Col + $maxC - 1
    if ($AsText) {
        $colKinds = [string[]]::new($maxC)
        for ($j = 0; $j -lt $maxC; $j++) {
            if ($isFormula[$j]) { $colKinds[$j] = 'formula' }
            elseif ($hasNum[$j] -and -not $hasStr[$j] -and -not $hasObj[$j]) { $colKinds[$j] = 'num' }
            else { $colKinds[$j] = 'text' }
            $upto = $HeaderRows
            if ($colKinds[$j] -eq 'text' -and $hasNum[$j]) { $upto = $rowCount }
            if ($upto -gt $rowCount) { $upto = $rowCount }
            for ($i = 0; $i -lt $upto; $i++) {
                if ($kinds[$i, $j] -eq 2) {
                    $kinds[$i, $j] = [byte]1
                    $strs[$i, $j] = ConvertTo-ScalarText $nums[$i, $j]
                    $nums[$i, $j] = 0.0
                }
            }
        }
        $dataRow = $Row + $HeaderRows
        if ($HeaderRows -gt 0) {
            Set-XlsxStyle -Sheet $Sheet -R1 $Row -C1 $Col -R2 ($dataRow - 1) -C2 $lastCol -NumFmt '@'
        }
        if ($dataRow -le $lastRow) {
            $j = 0
            while ($j -lt $maxC) {
                $k = $j
                while ($k + 1 -lt $maxC -and $colKinds[$k + 1] -eq $colKinds[$j]) { $k++ }
                $nf = if ($colKinds[$j] -eq 'text') { '@' } else { 'General' }
                Set-XlsxStyle -Sheet $Sheet -R1 $dataRow -C1 ($Col + $j) -R2 $lastRow -C2 ($Col + $k) -NumFmt $nf
                $j = $k + 1
            }
        }
    }

    $Sheet.RowBlocks.Add([pscustomobject]@{
        Row = $Row; Col = $Col; RowCount = $rowCount; ColCount = $maxC
        Kinds = $kinds; Strs = $strs; Nums = $nums; Displays = $disps
    })
    if ($lastRow -gt $Sheet.MaxRow) { $Sheet.MaxRow = $lastRow }
    if ($lastCol -gt $Sheet.MaxCol) { $Sheet.MaxCol = $lastCol }
    return [pscustomobject]@{
        R1 = $Row; C1 = $Col; R2 = $lastRow; C2 = $lastCol
        Ref = Get-XRayAddress $Row $Col $lastRow $lastCol
    }
}

function Set-XlsxStyle {
    param(
        $Sheet,
        [int]$R1 = 0, [int]$C1 = 1, [int]$R2 = 0, [int]$C2 = 0,
        [int[]]$Rows,
        [string]$FontName = $null,
        [double]$FontSize = 0,
        $Bold = $null,
        $Italic = $null,
        $Underline = $null,
        $FontColor = $null,
        $FillColor = $null,
        [string]$NumFmt = $null,
        [string]$HAlign = $null,
        [string]$VAlign = $null,
        $WrapText = $null,
        [int]$Indent = -1
    )
    $rowSet = $null
    if ($C1 -lt 1) { $C1 = 1 }
    if ($C2 -le 0) { $C2 = $C1 }
    if ($PSBoundParameters.ContainsKey('Rows')) {
        if ($null -eq $Rows -or $Rows.Count -eq 0) { return }
        $rowSet = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($rr in $Rows) {
            if ($rr -lt 1) { continue }
            [void]$rowSet.Add($rr)
            if ($rr -gt $Sheet.MaxRow) { $Sheet.MaxRow = $rr }
        }
        if ($rowSet.Count -eq 0) { return }
        $R1 = 0; $R2 = 0
    } else {
        if ($R1 -lt 1) { return }
        if ($R2 -le 0) { $R2 = $R1 }
        if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
    # -1 = 指定なし (前の操作のまま)、0 = なし、1 = あり
    $boldInt = -1; if ($null -ne $Bold) { $boldInt = [int][bool]$Bold }
    $italInt = -1; if ($null -ne $Italic) { $italInt = [int][bool]$Italic }
    $undInt = -1; if ($null -ne $Underline) { $undInt = [int][bool]$Underline }
    $wrapInt = -1; if ($null -ne $WrapText) { $wrapInt = [int][bool]$WrapText }
    # 性能: 1 シートで 100 回ほど呼ばれる。色の 16 進表記は計算済みのもの (XlsxHexCache) を使う
    $fontRgb = $null
    if ($null -ne $FontColor) { $fontRgb = $script:XlsxHexCache[$FontColor]; if ($null -eq $fontRgb) { $fontRgb = ConvertTo-XlsxRgbHex $FontColor } }
    $fillRgb = $null
    if ($null -ne $FillColor) { $fillRgb = $script:XlsxHexCache[$FillColor]; if ($null -eq $fillRgb) { $fillRgb = ConvertTo-XlsxRgbHex $FillColor } }
    # 空文字 (指定なし) はそのまま残す (書き出すときに $null と同じ「指定なし」として扱う)
    if ($script:XlsxSerializerReady) {
        # 性能: C# の型を使えるときは最初からその型で作る (保存するときに作り直さない)
        $op = [XRayTool.XlsxStyleOp]::new()
        $op.R1 = $R1; $op.C1 = $C1; $op.R2 = $R2; $op.C2 = $C2; $op.RowSet = $rowSet
        $op.FontName = $FontName; $op.FontSize = $FontSize; $op.Bold = $boldInt; $op.Italic = $italInt; $op.Underline = $undInt
        $op.FontRgb = $fontRgb; $op.FillRgb = $fillRgb; $op.NumFmt = $NumFmt; $op.HAlign = $HAlign; $op.VAlign = $VAlign; $op.Wrap = $wrapInt; $op.Indent = $Indent
        $Sheet.StyleOps.Add($op)
        return
    }
    $Sheet.StyleOps.Add([pscustomobject]@{
        R1 = $R1; C1 = $C1; R2 = $R2; C2 = $C2; RowSet = $rowSet
        FontName = $FontName; FontSize = $FontSize; Bold = $boldInt; Italic = $italInt; Underline = $undInt
        FontRgb = $fontRgb; FillRgb = $fillRgb; NumFmt = $NumFmt; HAlign = $HAlign; VAlign = $VAlign; Wrap = $wrapInt; Indent = $Indent
    })
}

function Set-XlsxBorder {
    # EdgeMask: 1=Left, 2=Right, 4=Top, 8=Bottom, 16=InsideHorizontal, 32=InsideVertical
    param(
        $Sheet,
        [int]$R1 = 0, [int]$C1 = 1, [int]$R2 = 0, [int]$C2 = 0,
        [int[]]$Rows,
        [int]$EdgeMask,
        [string]$Style = 'hair',
        $Color
    )
    $rowSet = $null
    if ($C1 -lt 1) { $C1 = 1 }
    if ($C2 -le 0) { $C2 = $C1 }
    if ($PSBoundParameters.ContainsKey('Rows')) {
        if ($null -eq $Rows -or $Rows.Count -eq 0) { return }
        $rowSet = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($rr in $Rows) {
            if ($rr -lt 1) { continue }
            [void]$rowSet.Add($rr)
            if ($rr -gt $Sheet.MaxRow) { $Sheet.MaxRow = $rr }
        }
        if ($rowSet.Count -eq 0) { return }
        $R1 = 0; $R2 = 0
    } else {
        if ($R1 -lt 1) { return }
        if ($R2 -le 0) { $R2 = $R1 }
        if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
    $rgb = $null
    if ($null -ne $Color) { $rgb = $script:XlsxHexCache[$Color]; if ($null -eq $rgb) { $rgb = ConvertTo-XlsxRgbHex $Color } }
    if ($script:XlsxSerializerReady) {
        $op = [XRayTool.XlsxBorderOp]::new()
        $op.R1 = $R1; $op.C1 = $C1; $op.R2 = $R2; $op.C2 = $C2; $op.RowSet = $rowSet; $op.EdgeMask = $EdgeMask; $op.Style = $Style; $op.Rgb = $rgb
        $Sheet.BorderOps.Add($op)
        return
    }
    $Sheet.BorderOps.Add([pscustomobject]@{ R1 = $R1; C1 = $C1; R2 = $R2; C2 = $C2; RowSet = $rowSet; EdgeMask = $EdgeMask; Style = $Style; Rgb = $rgb })
}

function ConvertTo-XlsxCfRules {
    # 条件付き書式の規則 @{ Operator; Value; Fill; FontColor; Bold } の一覧を、書き出す形 @{ Operator; Formula; FillRgb; FontRgb; Bold } にする
    param($Rules)
    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($rule in $Rules) {
        $opName = switch ($rule.Operator) {
            3 { 'equal' }
            5 { 'greaterThan' }
            7 { 'greaterThanOrEqual' }
            default { [string]$rule.Operator }
        }
        $v = $rule.Value
        $formula = if ($v -is [string]) { '"' + $v.Replace('"', '""') + '"' } else { ConvertTo-ScalarText $v }
        $list.Add([pscustomobject]@{ Operator = $opName; Formula = $formula; FillRgb = (ConvertTo-XlsxRgbHex $rule.Fill); FontRgb = (ConvertTo-XlsxRgbHex $rule.FontColor); Bold = [bool]$rule.Bold })
    }
    return , $list
}

function Add-XlsxConditionalFormat {
    # Areas: @(r1, c1, r2, c2) の 1 範囲、またはその一覧。Rules: @{ Operator; Value; Fill; FontColor; Bold } の一覧、または ConvertTo-XlsxCfRules の結果
    # (同じ規則を多くのシートに付けるときは、変換した結果を渡して使い回す)
    param($Sheet, $Areas, $Rules)
    if ($null -eq $Areas -or $Areas.Count -eq 0 -or $null -eq $Rules -or $Rules.Count -eq 0) { return }
    $refs = [System.Collections.Generic.List[string]]::new()
    if ($Areas[0] -is [int] -or $Areas[0] -is [long]) {
        $refs.Add((Get-XRayAddress $Areas[0] $Areas[1] $Areas[2] $Areas[3]))
    } else {
        foreach ($a in $Areas) { $refs.Add((Get-XRayAddress $a[0] $a[1] $a[2] $a[3])) }
    }
    $ruleList = $Rules
    if ($null -eq $Rules[0].Formula) { $ruleList = ConvertTo-XlsxCfRules $Rules }
    $Sheet.ConditionalFormats.Add([pscustomobject]@{
        SqRef = ($refs -join ' ')
        Rules = $ruleList
    })
}

function Add-XlsxTable {
    param($Sheet, [string]$Name, [int]$R1, [int]$C1, [int]$R2, [int]$C2, [string[]]$ColumnNames, [string]$Style = 'TableStyleMedium1', [bool]$RowStripes = $true)
    $Sheet.Tables.Add([pscustomobject]@{
        Name        = $Name
        R1          = $R1; C1 = $C1; R2 = $R2; C2 = $C2
        Ref         = (Get-XRayAddress $R1 $C1 $R2 $C2)
        ColumnNames = $ColumnNames
        Style       = $Style
        RowStripes  = $RowStripes
    })
}

function Set-XlsxAutoFilter {
    param($Sheet, [int]$R1, [int]$C1, [int]$R2, [int]$C2)
    $Sheet.AutoFilterRef = Get-XRayAddress $R1 $C1 $R2 $C2
}

function Add-XlsxMergeCell {
    # セル範囲を結合する。表示されるのは左上のセルの値と書式 (範囲の他のセルには値を書かない)。
    # 結合した範囲は Excel が行の高さを自動で合わせないため、折り返す文字を入れるときは行の高さを指定する。
    param($Sheet, [int]$R1, [int]$C1, [int]$R2 = 0, [int]$C2 = 0)
    if ($R2 -lt $R1) { $R2 = $R1 }
    if ($C2 -lt $C1) { $C2 = $C1 }
    if ($R1 -eq $R2 -and $C1 -eq $C2) { return }
    if ($R1 -lt 1 -or $C1 -lt 1 -or $R2 -gt 1048576 -or $C2 -gt 16384) { throw ('Excel のセル範囲外です: ({0},{1})-({2},{3})' -f $R1, $C1, $R2, $C2) }
    $Sheet.MergeCells.Add((Get-XRayAddress $R1 $C1 $R2 $C2))
    if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
}

# ---------------------------------------------------------------- PowerShell フォールバック用スタイルレジストリ & シートライタ
function New-PsStyleRegistry {
    param([string]$DefaultFontName, [double]$DefaultFontSize)
    $reg = [pscustomobject]@{
        DefaultFontName   = $(if ($DefaultFontName) { $DefaultFontName } else { 'Meiryo UI' })
        DefaultFontSize   = $(if ($DefaultFontSize -gt 0) { $DefaultFontSize } else { 10.0 })
        CustomNumFmts     = [System.Collections.Generic.List[object]]::new()
        NumFmtMap         = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        NextNumFmtId      = 164
        FontXmls          = [System.Collections.Generic.List[string]]::new()
        FontMap           = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        FillXmls          = [System.Collections.Generic.List[string]]::new()
        FillMap           = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        BorderXmls        = [System.Collections.Generic.List[string]]::new()
        BorderMap         = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        XfXmls            = [System.Collections.Generic.List[string]]::new()
        XfMap             = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        DxfXmls           = [System.Collections.Generic.List[string]]::new()
        DxfMap            = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        SharedStrings     = [System.Collections.Generic.List[string]]::new()
        SsMap             = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        SharedStringCount = [long]0
    }
    $reg.NumFmtMap[''] = 0; $reg.NumFmtMap['General'] = 0; $reg.NumFmtMap['0'] = 1; $reg.NumFmtMap['@'] = 49
    [void](Get-PsFontId $reg $reg.DefaultFontName $reg.DefaultFontSize $false $false $false $null)
    $reg.FillXmls.Add('<fill><patternFill patternType="none"/></fill>')
    $reg.FillXmls.Add('<fill><patternFill patternType="gray125"/></fill>')
    $reg.FillMap[''] = 0
    $reg.BorderXmls.Add('<border><left/><right/><top/><bottom/><diagonal/></border>')
    $reg.BorderMap[''] = 0
    [void](Get-PsXfId $reg 0 0 0 0 $null $null $false 0)
    return $reg
}

function Get-PsNumFmtId {
    param($Reg, [string]$Fmt)
    if ([string]::IsNullOrEmpty($Fmt)) { return 0 }
    $id = 0
    if ($Reg.NumFmtMap.TryGetValue($Fmt, [ref]$id)) { return $id }
    $id = $Reg.NextNumFmtId++
    $Reg.NumFmtMap[$Fmt] = $id
    $Reg.CustomNumFmts.Add([pscustomobject]@{ Key = $id; Value = $Fmt })
    return $id
}

function Get-PsFontId {
    param($Reg, [string]$Name, [double]$Size, [bool]$Bold, [bool]$Italic, [bool]$Underline, [string]$Rgb)
    if ([string]::IsNullOrEmpty($Name)) { $Name = $Reg.DefaultFontName }
    if ($Size -le 0) { $Size = $Reg.DefaultFontSize }
    $szStr = $Size.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
    $key = "$Name|$szStr|$([int]$Bold)$([int]$Italic)$([int]$Underline)|$Rgb"
    $id = 0
    if ($Reg.FontMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<font>')
    if ($Bold) { [void]$sb.Append('<b/>') }
    if ($Italic) { [void]$sb.Append('<i/>') }
    if ($Underline) { [void]$sb.Append('<u/>') }
    [void]$sb.Append('<sz val="').Append($szStr).Append('"/>')
    if ($Rgb) { [void]$sb.Append('<color rgb="FF').Append($Rgb).Append('"/>') }
    [void]$sb.Append('<name val="').Append((ConvertTo-XlsxXmlText $Name -Attribute)).Append('"/></font>')
    $id = $Reg.FontXmls.Count
    $Reg.FontMap[$key] = $id
    $Reg.FontXmls.Add($sb.ToString())
    return $id
}

function Get-PsFillId {
    param($Reg, [string]$Rgb)
    if ([string]::IsNullOrEmpty($Rgb)) { return 0 }
    $id = 0
    if ($Reg.FillMap.TryGetValue($Rgb, [ref]$id)) { return $id }
    $id = $Reg.FillXmls.Count
    $Reg.FillMap[$Rgb] = $id
    $Reg.FillXmls.Add('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $Rgb + '"/><bgColor indexed="64"/></patternFill></fill>')
    return $id
}

function Get-PsBorderId {
    param($Reg, [string]$Ls, [string]$Lc, [string]$Rs, [string]$Rc, [string]$Ts, [string]$Tc, [string]$Bs, [string]$Bc)
    if (-not $Ls -and -not $Rs -and -not $Ts -and -not $Bs) { return 0 }
    $key = "${Ls}:${Lc}|${Rs}:${Rc}|${Ts}:${Tc}|${Bs}:${Bc}"
    $id = 0
    if ($Reg.BorderMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<border>')
    foreach ($side in @(@('left', $Ls, $Lc), @('right', $Rs, $Rc), @('top', $Ts, $Tc), @('bottom', $Bs, $Bc))) {
        if (-not $side[1]) { [void]$sb.Append('<').Append($side[0]).Append('/>') }
        else {
            [void]$sb.Append('<').Append($side[0]).Append(' style="').Append($side[1]).Append('">')
            if ($side[2]) { [void]$sb.Append('<color rgb="FF').Append($side[2]).Append('"/>') }
            [void]$sb.Append('</').Append($side[0]).Append('>')
        }
    }
    [void]$sb.Append('<diagonal/></border>')
    $id = $Reg.BorderXmls.Count
    $Reg.BorderMap[$key] = $id
    $Reg.BorderXmls.Add($sb.ToString())
    return $id
}

function Get-PsXfId {
    param($Reg, [int]$NumFmtId, [int]$FontId, [int]$FillId, [int]$BorderId, [string]$HAlign, [string]$VAlign, [bool]$Wrap, [int]$Indent)
    $key = "$NumFmtId|$FontId|$FillId|$BorderId|$HAlign|$VAlign|$([int]$Wrap)|$Indent"
    $id = 0
    if ($Reg.XfMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<xf numFmtId="')
    [void]$sb.Append($NumFmtId).Append('" fontId="').Append($FontId).Append('" fillId="').Append($FillId).Append('" borderId="').Append($BorderId).Append('" xfId="0"')
    if ($NumFmtId -ne 0) { [void]$sb.Append(' applyNumberFormat="1"') }
    if ($FontId -ne 0) { [void]$sb.Append(' applyFont="1"') }
    if ($FillId -ne 0) { [void]$sb.Append(' applyFill="1"') }
    if ($BorderId -ne 0) { [void]$sb.Append(' applyBorder="1"') }
    $hasAlign = (-not [string]::IsNullOrEmpty($HAlign)) -or (-not [string]::IsNullOrEmpty($VAlign)) -or $Wrap -or ($Indent -gt 0)
    if ($hasAlign) {
        [void]$sb.Append(' applyAlignment="1"><alignment')
        if ($HAlign) { [void]$sb.Append(' horizontal="').Append($HAlign).Append('"') }
        if ($VAlign) { [void]$sb.Append(' vertical="').Append($VAlign).Append('"') }
        if ($Wrap) { [void]$sb.Append(' wrapText="1"') }
        if ($Indent -gt 0) { [void]$sb.Append(' indent="').Append($Indent).Append('"') }
        [void]$sb.Append('/></xf>')
    } else {
        [void]$sb.Append('/>')
    }
    $id = $Reg.XfXmls.Count
    $Reg.XfMap[$key] = $id
    $Reg.XfXmls.Add($sb.ToString())
    return $id
}

function Get-PsDxfId {
    param($Reg, [string]$FillRgb, [string]$FontRgb, [bool]$Bold)
    $key = "$FillRgb|$FontRgb|$([int]$Bold)"
    $id = 0
    if ($Reg.DxfMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<dxf>')
    if ($Bold -or $FontRgb) {
        [void]$sb.Append('<font>')
        if ($Bold) { [void]$sb.Append('<b/><i val="0"/>') }
        if ($FontRgb) { [void]$sb.Append('<color rgb="FF').Append($FontRgb).Append('"/>') }
        [void]$sb.Append('</font>')
    }
    if ($FillRgb) { [void]$sb.Append('<fill><patternFill><bgColor rgb="FF').Append($FillRgb).Append('"/></patternFill></fill>') }
    [void]$sb.Append('</dxf>')
    $id = $Reg.DxfXmls.Count
    $Reg.DxfMap[$key] = $id
    $Reg.DxfXmls.Add($sb.ToString())
    return $id
}

function Get-PsOpRowLists {
    # 操作 (スタイル・罫線) の一覧から、行ごとに当たる操作の番号の一覧を作る (C# の WriteSheetData の前処理と同じ)。
    # 一覧の中は追加順のまま (後の操作が前の操作を上書きする順序を変えない)。行の範囲 (R1〜R2) か行の集合 (RowSet)
    param($Ops, [int]$MaxRow)
    $byRow = [object[]]::new($MaxRow + 1)
    for ($i = 0; $i -lt $Ops.Count; $i++) {
        $op = $Ops[$i]
        if ($null -ne $op.RowSet) {
            foreach ($rr in $op.RowSet) {
                if ($rr -lt 1 -or $rr -gt $MaxRow) { continue }
                $l = $byRow[$rr]
                if ($null -eq $l) { $l = [System.Collections.Generic.List[int]]::new(); $byRow[$rr] = $l }
                $l.Add($i)
            }
        } else {
            $r2 = [math]::Min($MaxRow, [int]$op.R2)
            for ($rr = [math]::Max(1, [int]$op.R1); $rr -le $r2; $rr++) {
                $l = $byRow[$rr]
                if ($null -eq $l) { $l = [System.Collections.Generic.List[int]]::new(); $byRow[$rr] = $l }
                $l.Add($i)
            }
        }
    }
    return , $byRow
}

function Resolve-PsXfId {
    # 行 Row の列 Col のセルのスタイル番号 (C# の ResolveXf と同じ)。当たる操作を追加順に重ねる (後の操作が前の操作を上書きする)
    param($Reg, [int]$Row, [int]$Col, [bool]$Formula, $RowStyles, $RowBorders, $StyleOps, $BorderOps)
    $fontName = $null; $fontSize = 0.0; $bold = $false; $italic = $false; $underline = $false
    $fontRgb = $null; $fillRgb = $null; $numFmt = $null; $hAlign = $null; $vAlign = $null
    $wrap = $false; $indent = 0
    if ($Formula) { $underline = $true; $fontRgb = '0563C1' }
    if ($null -ne $RowStyles) {
        foreach ($i in $RowStyles) {
            $op = $StyleOps[$i]
            if ($Col -lt $op.C1 -or $Col -gt $op.C2) { continue }
            if (-not [string]::IsNullOrEmpty($op.FontName)) { $fontName = $op.FontName }
            if ($op.FontSize -gt 0) { $fontSize = $op.FontSize }
            if ($op.Bold -ge 0) { $bold = ($op.Bold -eq 1) }
            if ($op.Italic -ge 0) { $italic = ($op.Italic -eq 1) }
            if ($op.Underline -ge 0) { $underline = ($op.Underline -eq 1) }
            if (-not [string]::IsNullOrEmpty($op.FontRgb)) { $fontRgb = $op.FontRgb }
            if (-not [string]::IsNullOrEmpty($op.FillRgb)) { $fillRgb = $op.FillRgb }
            if (-not [string]::IsNullOrEmpty($op.NumFmt)) { $numFmt = $op.NumFmt }
            if (-not [string]::IsNullOrEmpty($op.HAlign)) { $hAlign = $op.HAlign }
            if (-not [string]::IsNullOrEmpty($op.VAlign)) { $vAlign = $op.VAlign }
            if ($op.Wrap -ge 0) { $wrap = ($op.Wrap -eq 1) }
            if ($op.Indent -ge 0) { $indent = $op.Indent }
        }
    }
    $ls = $null; $lc = $null; $rs = $null; $rc = $null; $ts = $null; $tc = $null; $bs = $null; $bc = $null
    if ($null -ne $RowBorders) {
        foreach ($i in $RowBorders) {
            $op = $BorderOps[$i]
            if ($Col -lt $op.C1 -or $Col -gt $op.C2) { continue }
            $m = $op.EdgeMask
            if ((($m -band 1) -ne 0) -and $Col -eq $op.C1) { $ls = $op.Style; $lc = $op.Rgb }
            if ((($m -band 2) -ne 0) -and $Col -eq $op.C2) { $rs = $op.Style; $rc = $op.Rgb }
            if ((($m -band 4) -ne 0) -and ($null -ne $op.RowSet -or $Row -eq $op.R1)) { $ts = $op.Style; $tc = $op.Rgb }
            if ((($m -band 8) -ne 0) -and ($null -ne $op.RowSet -or $Row -eq $op.R2)) { $bs = $op.Style; $bc = $op.Rgb }
            if ((($m -band 16) -ne 0) -and $null -eq $op.RowSet -and $Row -lt $op.R2) { $bs = $op.Style; $bc = $op.Rgb }
            if ((($m -band 32) -ne 0) -and $Col -lt $op.C2) { $rs = $op.Style; $rc = $op.Rgb }
        }
    }
    $nfId = Get-PsNumFmtId $Reg $numFmt
    $fId = Get-PsFontId $Reg $fontName $fontSize $bold $italic $underline $fontRgb
    $flId = Get-PsFillId $Reg $fillRgb
    $bId = Get-PsBorderId $Reg $ls $lc $rs $rc $ts $tc $bs $bc
    return (Get-PsXfId $Reg $nfId $fId $flId $bId $hAlign $vAlign $wrap $indent)
}

function Write-XlsxSheetDataPs {
    # C# の XlsxSheetWriter.WriteSheetData と同じ処理で、同じ XML を書く (C# をコンパイルできない環境用)
    param($Writer, $Reg, $Sheet)
    $maxRow = $Sheet.MaxRow
    $maxCol = $Sheet.MaxCol
    $singleByRow = [System.Collections.Generic.Dictionary[int, object]]::new()
    foreach ($sc in $Sheet.SingleCells) {
        $l = $null
        if (-not $singleByRow.TryGetValue($sc.Row, [ref]$l)) { $l = [System.Collections.Generic.List[object]]::new(); $singleByRow[$sc.Row] = $l }
        $l.Add($sc)
    }
    $styleOps = $Sheet.StyleOps.ToArray()
    $borderOps = $Sheet.BorderOps.ToArray()
    $inv = [Globalization.CultureInfo]::InvariantCulture

    # 性能: 行ごとに当たる行ブロック・スタイル操作・罫線操作を前もって一覧にする (各行で全操作を走査しない)
    $blocksByRow = [object[]]::new($maxRow + 1)
    foreach ($b in $Sheet.RowBlocks) {
        $r2 = [math]::Min($maxRow, $b.Row + $b.RowCount - 1)
        for ($rr = [math]::Max(1, $b.Row); $rr -le $r2; $rr++) {
            $l = $blocksByRow[$rr]
            if ($null -eq $l) { $l = [System.Collections.Generic.List[object]]::new(); $blocksByRow[$rr] = $l }
            $l.Add($b)
        }
    }
    $stylesByRow = Get-PsOpRowLists $styleOps $maxRow
    $bordersByRow = Get-PsOpRowLists $borderOps $maxRow

    # 性能: 当たる操作 (と上・下・内側の横罫線が付くか) が同じ行は、書き出す列と列ごとのスタイル番号を共有する (C# と同じ)
    $caches = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    $sig = [Text.StringBuilder]::new()
    $slotKind = [byte[]]::new($maxCol + 1)
    $slotStr = [string[]]::new($maxCol + 1)
    $slotNum = [double[]]::new($maxCol + 1)
    $slotDisp = [string[]]::new($maxCol + 1)
    $hasSlot = [bool[]]::new($maxCol + 1)
    # 性能: セルごとに関数を呼ばない (列名は前もって作り、共有文字列はその場で登録する)
    $colNames = [string[]]::new($maxCol + 1)
    for ($c = 1; $c -le $maxCol; $c++) { $colNames[$c] = Get-XRayColumnName $c }
    $ssMap = $Reg.SsMap
    $ssList = $Reg.SharedStrings
    $ssCount = 0

    $Writer.Write('<sheetData>')
    for ($r = 1; $r -le $maxRow; $r++) {
        $rStyles = $stylesByRow[$r]
        $rBorders = $bordersByRow[$r]
        [void]$sig.Clear()
        if ($null -ne $rStyles) { foreach ($i in $rStyles) { [void]$sig.Append($i).Append(',') } }
        [void]$sig.Append('|')
        if ($null -ne $rBorders) {
            foreach ($i in $rBorders) {
                $op = $borderOps[$i]
                $m = $op.EdgeMask
                $f = 0
                if ((($m -band 4) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R1)) { $f = $f -bor 1 }
                if ((($m -band 8) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R2)) { $f = $f -bor 2 }
                if ((($m -band 16) -ne 0) -and $null -eq $op.RowSet -and $r -lt $op.R2) { $f = $f -bor 4 }
                [void]$sig.Append($i).Append(':').Append($f).Append(',')
            }
        }
        $key = $sig.ToString()
        $cache = $null
        if (-not $caches.TryGetValue($key, [ref]$cache)) {
            $act = [bool[]]::new($maxCol + 1)
            $cMin = $maxCol + 1; $cMax = 0
            $xfA = [int[]]::new($maxCol + 1); $xfB = [int[]]::new($maxCol + 1)
            for ($c = 0; $c -le $maxCol; $c++) { $xfA[$c] = -1; $xfB[$c] = -1 }
            if ($null -ne $rStyles) {
                foreach ($i in $rStyles) {
                    $op = $styleOps[$i]
                    if (-not [string]::IsNullOrEmpty($op.FillRgb)) {
                        for ($c = $op.C1; $c -le $op.C2; $c++) { $act[$c] = $true }
                        if ($op.C1 -lt $cMin) { $cMin = $op.C1 }
                        if ($op.C2 -gt $cMax) { $cMax = $op.C2 }
                    }
                }
            }
            if ($null -ne $rBorders) {
                foreach ($i in $rBorders) {
                    $op = $borderOps[$i]
                    $m = $op.EdgeMask
                    $horiz = ((($m -band 4) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R1)) -or
                             ((($m -band 8) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R2)) -or
                             ((($m -band 16) -ne 0) -and $null -eq $op.RowSet -and $r -lt $op.R2)
                    if ($horiz -or (($m -band 32) -ne 0)) {
                        for ($c = $op.C1; $c -le $op.C2; $c++) { $act[$c] = $true }
                        if ($op.C1 -lt $cMin) { $cMin = $op.C1 }
                        if ($op.C2 -gt $cMax) { $cMax = $op.C2 }
                    } else {
                        if (($m -band 1) -ne 0) { $act[$op.C1] = $true; if ($op.C1 -lt $cMin) { $cMin = $op.C1 }; if ($op.C1 -gt $cMax) { $cMax = $op.C1 } }
                        if (($m -band 2) -ne 0) { $act[$op.C2] = $true; if ($op.C2 -lt $cMin) { $cMin = $op.C2 }; if ($op.C2 -gt $cMax) { $cMax = $op.C2 } }
                    }
                }
            }
            $cache = [pscustomobject]@{ Active = $act; MinC = $cMin; MaxC = $cMax; Xf = $xfA; XfFormula = $xfB }
            $caches[$key] = $cache
        }
        $active = $cache.Active
        $xfPlain = $cache.Xf
        $xfFormula = $cache.XfFormula
        $rBlocks = $blocksByRow[$r]
        $rSingles = $null
        [void]$singleByRow.TryGetValue($r, [ref]$rSingles)

        $minC = $cache.MinC; $maxC = $cache.MaxC
        if ($null -ne $rBlocks) {
            foreach ($b in $rBlocks) {
                $ri = $r - $b.Row
                for ($j = 0; $j -lt $b.ColCount; $j++) {
                    $k = $b.Kinds[$ri, $j]
                    if ($k -eq 0) { continue }
                    $c = $b.Col + $j
                    $slotKind[$c] = $k; $slotStr[$c] = $b.Strs[$ri, $j]; $slotNum[$c] = $b.Nums[$ri, $j]; $slotDisp[$c] = $b.Displays[$ri, $j]
                    $hasSlot[$c] = $true
                    if ($c -lt $minC) { $minC = $c }
                    if ($c -gt $maxC) { $maxC = $c }
                }
            }
        }
        if ($null -ne $rSingles) {
            foreach ($sc in $rSingles) {
                $c = $sc.Col
                $slotKind[$c] = $sc.Kind; $slotStr[$c] = $sc.Str; $slotNum[$c] = $sc.Num; $slotDisp[$c] = $sc.Display
                $hasSlot[$c] = $true
                if ($c -lt $minC) { $minC = $c }
                if ($c -gt $maxC) { $maxC = $c }
            }
        }

        $ht = 0.0
        $hasHt = $Sheet.RowHeights.TryGetValue($r, [ref]$ht)
        if ($maxC -eq 0 -and -not $hasHt) { continue }

        $Writer.Write('<row r="'); $Writer.Write($r); $Writer.Write('"')
        if ($hasHt) {
            $Writer.Write(' ht="'); $Writer.Write($ht.ToString('R', $inv)); $Writer.Write('"')
            if ($Sheet.CustomHeightRows.Contains($r)) { $Writer.Write(' customHeight="1"') }
        }
        if ($maxC -eq 0) { $Writer.Write('/>'); continue }
        $Writer.Write('>')

        $rText = [string]$r
        for ($c = $minC; $c -le $maxC; $c++) {
            $has = $hasSlot[$c]
            if (-not $has -and -not $active[$c]) { continue }
            $kind = 0
            if ($has) { $kind = $slotKind[$c] }
            if ($kind -eq 3) { $xfs = $xfFormula } else { $xfs = $xfPlain }
            $xfId = $xfs[$c]
            if ($xfId -lt 0) {
                $xfId = Resolve-PsXfId -Reg $Reg -Row $r -Col $c -Formula ($kind -eq 3) -RowStyles $rStyles -RowBorders $rBorders -StyleOps $styleOps -BorderOps $borderOps
                $xfs[$c] = $xfId
            }
            if ($xfId -ne 0) { $head = '<c r="' + $colNames[$c] + $rText + '" s="' + $xfId + '"' } else { $head = '<c r="' + $colNames[$c] + $rText + '"' }
            if ($kind -eq 0) {
                $Writer.Write($head + '/>')
            } elseif ($kind -eq 1) {
                # 共有文字列の登録 (登録済みの文字列は同じ番号。出現回数は最後に SharedStringCount へ足す)
                $s = $slotStr[$c]
                if ($null -eq $s) { $s = '' }
                $ssCount++
                $ssId = 0
                if (-not $ssMap.TryGetValue($s, [ref]$ssId)) { $ssId = $ssList.Count; $ssMap[$s] = $ssId; $ssList.Add($s) }
                $Writer.Write($head + ' t="s"><v>' + $ssId + '</v></c>')
            } elseif ($kind -eq 2) {
                $d = $slotNum[$c]
                if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) {
                    $Writer.Write($head + '/>')
                } else {
                    if ($d -eq 0.0) { $d = 0.0 }
                    $Writer.Write($head + '><v>' + $d.ToString('R', $inv) + '</v></c>')
                }
            } elseif ($kind -eq 3) {
                $Writer.Write($head + ' t="str"><f>' + (ConvertTo-XlsxXmlText $slotStr[$c]) + '</f><v>' + (ConvertTo-XlsxXmlText ([string]$slotDisp[$c])) + '</v></c>')
            }
            $hasSlot[$c] = $false
        }
        $Writer.Write('</row>')
    }
    $Writer.Write('</sheetData>')
    $Reg.SharedStringCount += $ssCount
}

function Write-XlsxZipEntry {
    param($Zip, [string]$EntryName, [string]$Content)
    $entry = $Zip.CreateEntry($EntryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $sw = [IO.StreamWriter]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
    try { $sw.Write($Content) } finally { $sw.Dispose() }
}

function Save-XlsxWorkbook {
    # ブックを Path のファイルに書き出す。Stream を渡すと、ファイルの代わりにそこへ書く (書き終えると閉じる)
    param($Workbook, [string]$Path, [switch]$ForcePowerShell, [IO.Stream]$Stream)
    if (-not $Path -and $null -eq $Stream) { throw 'ブックの保存先を指定してください。' }
    if ($Workbook.Sheets.Count -eq 0) { throw 'シートが 1 つもないブックは保存できません。' }
    $useCs = Initialize-XlsxSerializer -ForcePowerShell:$ForcePowerShell
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $reg = if ($useCs) { [XRayTool.XlsxStyleRegistry]::new($Workbook.DefaultFontName, $Workbook.DefaultFontSize) }
           else { New-PsStyleRegistry $Workbook.DefaultFontName $Workbook.DefaultFontSize }

    $tableOverrides = [System.Collections.Generic.List[string]]::new()
    $nextTableId = 1
    $nextDrawingId = 1

    $fs = $Stream
    if ($null -eq $fs) { $fs = [IO.File]::Create($Path) }
    try {
        $zip = [System.IO.Compression.ZipArchive]::new($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            # 1. 各シートとテーブルを先に書き出し、共有文字列・スタイル・dxf を確定させる
            $utf8NoBom = [Text.UTF8Encoding]::new($false)
            for ($si = 0; $si -lt $Workbook.Sheets.Count; $si++) {
                $ws = $Workbook.Sheets[$si]
                $sheetNo = $si + 1
                $pendingEntries = [System.Collections.Generic.List[object]]::new()
                $sheetEntry = $zip.CreateEntry("xl/worksheets/sheet$sheetNo.xml", [System.IO.Compression.CompressionLevel]::Optimal)
                $sw = [IO.StreamWriter]::new($sheetEntry.Open(), $utf8NoBom, 65536)
                try {
                    $sw.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
                    $sw.Write('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
                    if ($ws.TabColor) {
                        $sw.Write('<sheetPr><tabColor rgb="FF'); $sw.Write($ws.TabColor); $sw.Write('"/></sheetPr>')
                    }
                    $dimR = if ($ws.MaxRow -gt 0) { $ws.MaxRow } else { 1 }
                    $dimC = if ($ws.MaxCol -gt 0) { $ws.MaxCol } else { 1 }
                    $sw.Write('<dimension ref="A1:'); $sw.Write((Get-XRayAddress $dimR $dimC)); $sw.Write('"/>')

                    # sheetViews (目盛線・枠固定)
                    $sw.Write('<sheetViews><sheetView')
                    if (-not $ws.ShowGridLines) { $sw.Write(' showGridLines="0"') }
                    if ($si -eq $Workbook.ActiveSheetIndex) { $sw.Write(' tabSelected="1"') }
                    $sw.Write(' workbookViewId="0">')
                    if ($ws.FreezePanes) {
                        $tlCell = Get-XRayAddress ($ws.SplitRow + 1) ($ws.SplitColumn + 1)
                        if ($ws.SplitRow -gt 0 -and $ws.SplitColumn -gt 0) {
                            $sw.Write('<pane xSplit="'); $sw.Write($ws.SplitColumn); $sw.Write('" ySplit="'); $sw.Write($ws.SplitRow)
                            $sw.Write('" topLeftCell="'); $sw.Write($tlCell); $sw.Write('" activePane="bottomRight" state="frozen"/>')
                            $trCell = Get-XRayAddress 1 ($ws.SplitColumn + 1)
                            $blCell = Get-XRayAddress ($ws.SplitRow + 1) 1
                            $sw.Write('<selection pane="topRight" activeCell="'); $sw.Write($trCell); $sw.Write('" sqref="'); $sw.Write($trCell); $sw.Write('"/>')
                            $sw.Write('<selection pane="bottomLeft" activeCell="'); $sw.Write($blCell); $sw.Write('" sqref="'); $sw.Write($blCell); $sw.Write('"/>')
                            $sw.Write('<selection pane="bottomRight" activeCell="'); $sw.Write($tlCell); $sw.Write('" sqref="'); $sw.Write($tlCell); $sw.Write('"/>')
                        } elseif ($ws.SplitRow -gt 0) {
                            $sw.Write('<pane ySplit="'); $sw.Write($ws.SplitRow)
                            $sw.Write('" topLeftCell="'); $sw.Write($tlCell); $sw.Write('" activePane="bottomLeft" state="frozen"/>')
                            $sw.Write('<selection pane="bottomLeft" activeCell="'); $sw.Write($tlCell); $sw.Write('" sqref="'); $sw.Write($tlCell); $sw.Write('"/>')
                        } elseif ($ws.SplitColumn -gt 0) {
                            $sw.Write('<pane xSplit="'); $sw.Write($ws.SplitColumn)
                            $sw.Write('" topLeftCell="'); $sw.Write($tlCell); $sw.Write('" activePane="topRight" state="frozen"/>')
                            $sw.Write('<selection pane="topRight" activeCell="'); $sw.Write($tlCell); $sw.Write('" sqref="'); $sw.Write($tlCell); $sw.Write('"/>')
                        }
                    }
                    $sw.Write('</sheetView></sheetViews>')
                    $sw.Write('<sheetFormatPr defaultRowHeight="15"/>')

                    # cols (隣接する同じ幅をまとめる)
                    if ($ws.ColWidths.Count -gt 0) {
                        $colKeys = [int[]]::new($ws.ColWidths.Count)
                        $ws.ColWidths.Keys.CopyTo($colKeys, 0)
                        [Array]::Sort($colKeys)
                        $sw.Write('<cols>')
                        $ci = 0
                        while ($ci -lt $colKeys.Count) {
                            $cStart = $colKeys[$ci]
                            $cEnd = $cStart
                            $wVal = $ws.ColWidths[$cStart]
                            while ($ci + 1 -lt $colKeys.Count -and $colKeys[$ci + 1] -eq ($cEnd + 1) -and $ws.ColWidths[$colKeys[$ci + 1]] -eq $wVal) {
                                $ci++
                                $cEnd = $colKeys[$ci]
                            }
                            # Excel の OOXML 列幅は表示幅に余白 (~0.71) を足した値として解釈される
                            $ooW = ([math]::Round($wVal + 0.71, 4)).ToString('R', $inv)
                            $sw.Write('<col min="'); $sw.Write($cStart); $sw.Write('" max="'); $sw.Write($cEnd)
                            $sw.Write('" width="'); $sw.Write($ooW); $sw.Write('" customWidth="1"/>')
                            $ci++
                        }
                        $sw.Write('</cols>')
                    }

                    # sheetData
                    if ($useCs) {
                        $csBlocks = [XRayTool.XlsxRowBlock[]]::new($ws.RowBlocks.Count)
                        for ($i = 0; $i -lt $ws.RowBlocks.Count; $i++) {
                            $b = $ws.RowBlocks[$i]
                            if ($b -is [XRayTool.XlsxRowBlock]) { $csBlocks[$i] = $b; continue }
                            $cb = [XRayTool.XlsxRowBlock]::new()
                            $cb.Row = $b.Row; $cb.Col = $b.Col; $cb.RowCount = $b.RowCount; $cb.ColCount = $b.ColCount
                            $cb.Kinds = $b.Kinds; $cb.Strs = $b.Strs; $cb.Nums = $b.Nums; $cb.Displays = $b.Displays
                            $csBlocks[$i] = $cb
                        }
                        $csSingles = [XRayTool.XlsxSingleCell[]]::new($ws.SingleCells.Count)
                        for ($i = 0; $i -lt $ws.SingleCells.Count; $i++) {
                            $sc = $ws.SingleCells[$i]
                            $cs = [XRayTool.XlsxSingleCell]::new()
                            $cs.Row = $sc.Row; $cs.Col = $sc.Col; $cs.Kind = $sc.Kind; $cs.Str = $sc.Str; $cs.Num = $sc.Num; $cs.Display = $sc.Display
                            $csSingles[$i] = $cs
                        }
                        $csStyles = [XRayTool.XlsxStyleOp[]]::new($ws.StyleOps.Count)
                        for ($i = 0; $i -lt $ws.StyleOps.Count; $i++) {
                            $op = $ws.StyleOps[$i]
                            if ($op -is [XRayTool.XlsxStyleOp]) { $csStyles[$i] = $op; continue }
                            $co = [XRayTool.XlsxStyleOp]::new()
                            $co.R1 = $op.R1; $co.C1 = $op.C1; $co.R2 = $op.R2; $co.C2 = $op.C2; $co.RowSet = $op.RowSet
                            $co.FontName = $op.FontName; $co.FontSize = $op.FontSize
                            $co.Bold = $op.Bold; $co.Italic = $op.Italic; $co.Underline = $op.Underline
                            $co.FontRgb = $op.FontRgb; $co.FillRgb = $op.FillRgb; $co.NumFmt = $op.NumFmt
                            $co.HAlign = $op.HAlign; $co.VAlign = $op.VAlign; $co.Wrap = $op.Wrap; $co.Indent = $op.Indent
                            $csStyles[$i] = $co
                        }
                        $csBorders = [XRayTool.XlsxBorderOp[]]::new($ws.BorderOps.Count)
                        for ($i = 0; $i -lt $ws.BorderOps.Count; $i++) {
                            $op = $ws.BorderOps[$i]
                            if ($op -is [XRayTool.XlsxBorderOp]) { $csBorders[$i] = $op; continue }
                            $cb = [XRayTool.XlsxBorderOp]::new()
                            $cb.R1 = $op.R1; $cb.C1 = $op.C1; $cb.R2 = $op.R2; $cb.C2 = $op.C2; $cb.RowSet = $op.RowSet
                            $cb.EdgeMask = $op.EdgeMask; $cb.Style = $op.Style; $cb.Rgb = $op.Rgb
                            $csBorders[$i] = $cb
                        }
                        [XRayTool.XlsxSheetWriter]::WriteSheetData($sw, $reg, $ws.MaxRow, $ws.MaxCol, $csBlocks, $csSingles, $csStyles, $csBorders, $ws.RowHeights, $ws.CustomHeightRows)
                    } else {
                        Write-XlsxSheetDataPs -Writer $sw -Reg $reg -Sheet $ws
                    }

                    # autoFilter (テーブルが無いシートのみ)
                    if ($ws.AutoFilterRef -and $ws.Tables.Count -eq 0) {
                        $sw.Write('<autoFilter ref="'); $sw.Write($ws.AutoFilterRef); $sw.Write('"/>')
                    }

                    # mergeCells (スキーマの順序: autoFilter の後、conditionalFormatting の前)
                    if ($null -ne $ws.MergeCells -and $ws.MergeCells.Count -gt 0) {
                        $sw.Write('<mergeCells count="'); $sw.Write($ws.MergeCells.Count); $sw.Write('">')
                        foreach ($mref in $ws.MergeCells) { $sw.Write('<mergeCell ref="'); $sw.Write($mref); $sw.Write('"/>') }
                        $sw.Write('</mergeCells>')
                    }

                    # conditionalFormatting
                    $priority = 1
                    foreach ($cf in $ws.ConditionalFormats) {
                        $sw.Write('<conditionalFormatting sqref="'); $sw.Write($cf.SqRef); $sw.Write('">')
                        foreach ($rule in $cf.Rules) {
                            $dxfId = if ($useCs) { $reg.GetDxfId($rule.FillRgb, $rule.FontRgb, $rule.Bold) }
                                     else { Get-PsDxfId $reg $rule.FillRgb $rule.FontRgb $rule.Bold }
                            $sw.Write('<cfRule type="cellIs" dxfId="'); $sw.Write($dxfId)
                            $sw.Write('" priority="'); $sw.Write($priority)
                            $sw.Write('" stopIfTrue="1" operator="'); $sw.Write($rule.Operator); $sw.Write('"><formula>')
                            $sw.Write((ConvertTo-XlsxXmlText $rule.Formula))
                            $sw.Write('</formula></cfRule>')
                            $priority++
                        }
                        $sw.Write('</conditionalFormatting>')
                    }

                    $sw.Write('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
                    # 文字列として書いた数字 (HTTP ステータス・属性の値・ID など) に、Excel の「数値が文字列として保存されています」の印 (緑の三角) を付けない
                    $sw.Write('<ignoredErrors><ignoredError sqref="A1:'); $sw.Write((Get-XRayAddress $dimR $dimC)); $sw.Write('" numberStoredAsText="1"/></ignoredErrors>')

                    # drawing (図形) と tableParts。シートのリレーションは 1 つの .rels にまとめる
                    $relsSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
                    $relCount = 0
                    if ($ws.Shapes.Count -gt 0) {
                        $did = $nextDrawingId++
                        $relCount++
                        $drid = "rId$relCount"
                        $sw.Write('<drawing r:id="'); $sw.Write($drid); $sw.Write('"/>')
                        [void]$relsSb.Append('<Relationship Id="').Append($drid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing').Append($did).Append('.xml"/>')
                        $pendingEntries.Add(@("xl/drawings/drawing$did.xml", (Get-XlsxDrawingXml -Sheet $ws -Native:$useCs)))
                        $tableOverrides.Add('<Override PartName="/xl/drawings/drawing' + $did + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
                    }
                    if ($ws.Tables.Count -gt 0) {
                        $sw.Write('<tableParts count="'); $sw.Write($ws.Tables.Count); $sw.Write('">')
                        for ($ti = 0; $ti -lt $ws.Tables.Count; $ti++) {
                            $tb = $ws.Tables[$ti]
                            $tid = $nextTableId++
                            $relCount++
                            $rid = "rId$relCount"
                            $sw.Write('<tablePart r:id="'); $sw.Write($rid); $sw.Write('"/>')
                            [void]$relsSb.Append('<Relationship Id="').Append($rid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table').Append($tid).Append('.xml"/>')

                            $tbSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
                            $tName = ConvertTo-XlsxXmlText $tb.Name -Attribute
                            [void]$tbSb.Append('<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="').Append($tid)
                            [void]$tbSb.Append('" name="').Append($tName).Append('" displayName="').Append($tName)
                            [void]$tbSb.Append('" ref="').Append($tb.Ref).Append('" totalsRowShown="0">')
                            [void]$tbSb.Append('<autoFilter ref="').Append($tb.Ref).Append('"/>')
                            [void]$tbSb.Append('<tableColumns count="').Append($tb.ColumnNames.Count).Append('">')
                            for ($tc = 0; $tc -lt $tb.ColumnNames.Count; $tc++) {
                                [void]$tbSb.Append('<tableColumn id="').Append($tc + 1).Append('" name="').Append((ConvertTo-XlsxXmlText $tb.ColumnNames[$tc] -Attribute)).Append('"/>')
                            }
                            [void]$tbSb.Append('</tableColumns>')
                            $stripes = if ($tb.RowStripes) { '1' } else { '0' }
                            [void]$tbSb.Append('<tableStyleInfo name="').Append((ConvertTo-XlsxXmlText $tb.Style -Attribute)).Append('" showFirstColumn="0" showLastColumn="0" showRowStripes="').Append($stripes).Append('" showColumnStripes="0"/></table>')
                            $pendingEntries.Add(@("xl/tables/table$tid.xml", $tbSb.ToString()))
                            $tableOverrides.Add('<Override PartName="/xl/tables/table' + $tid + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>')
                        }
                        $sw.Write('</tableParts>')
                    }
                    if ($relCount -gt 0) {
                        [void]$relsSb.Append('</Relationships>')
                        $pendingEntries.Add(@("xl/worksheets/_rels/sheet$sheetNo.xml.rels", $relsSb.ToString()))
                    }
                    $sw.Write('</worksheet>')
                } finally { $sw.Dispose() }
                foreach ($pe in $pendingEntries) {
                    Write-XlsxZipEntry $zip $pe[0] $pe[1]
                }
            }

            # 2. xl/sharedStrings.xml
            $ssEntry = $zip.CreateEntry('xl/sharedStrings.xml', [System.IO.Compression.CompressionLevel]::Optimal)
            $sw = [IO.StreamWriter]::new($ssEntry.Open(), $utf8NoBom, 65536)
            try {
                if ($useCs) {
                    [XRayTool.XlsxSheetWriter]::WriteSharedStrings($sw, $reg)
                } else {
                    $sw.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
                    $sw.Write('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="')
                    $sw.Write($reg.SharedStringCount)
                    $sw.Write('" uniqueCount="')
                    $sw.Write($reg.SharedStrings.Count)
                    $sw.Write('">')
                    foreach ($s in $reg.SharedStrings) {
                        $sw.Write('<si><t xml:space="preserve">')
                        $sw.Write((ConvertTo-XlsxXmlText $s -SharedString))
                        $sw.Write('</t></si>')
                    }
                    $sw.Write('</sst>')
                }
            } finally { $sw.Dispose() }

            # 3. xl/styles.xml
            $stSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
            if ($reg.CustomNumFmts.Count -gt 0) {
                [void]$stSb.Append('<numFmts count="').Append($reg.CustomNumFmts.Count).Append('">')
                foreach ($nf in $reg.CustomNumFmts) {
                    [void]$stSb.Append('<numFmt numFmtId="').Append($nf.Key).Append('" formatCode="').Append((ConvertTo-XlsxXmlText $nf.Value -Attribute)).Append('"/>')
                }
                [void]$stSb.Append('</numFmts>')
            }
            [void]$stSb.Append('<fonts count="').Append($reg.FontXmls.Count).Append('">')
            foreach ($x in $reg.FontXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</fonts>')
            [void]$stSb.Append('<fills count="').Append($reg.FillXmls.Count).Append('">')
            foreach ($x in $reg.FillXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</fills>')
            [void]$stSb.Append('<borders count="').Append($reg.BorderXmls.Count).Append('">')
            foreach ($x in $reg.BorderXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</borders>')
            [void]$stSb.Append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
            [void]$stSb.Append('<cellXfs count="').Append($reg.XfXmls.Count).Append('">')
            foreach ($x in $reg.XfXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</cellXfs>')
            [void]$stSb.Append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
            [void]$stSb.Append('<dxfs count="').Append($reg.DxfXmls.Count).Append('">')
            foreach ($x in $reg.DxfXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</dxfs>')
            [void]$stSb.Append('<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
            [void]$stSb.Append('</styleSheet>')
            Write-XlsxZipEntry $zip 'xl/styles.xml' $stSb.ToString()

            # 4. xl/workbook.xml & xl/_rels/workbook.xml.rels
            $wbSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
            [void]$wbSb.Append('<bookViews><workbookView activeTab="').Append($Workbook.ActiveSheetIndex).Append('"/></bookViews><sheets>')
            $wbRelsSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
            $ctSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')

            for ($si = 0; $si -lt $Workbook.Sheets.Count; $si++) {
                $sheetNo = $si + 1
                $rid = "rId$sheetNo"
                $sName = ConvertTo-XlsxXmlText $Workbook.Sheets[$si].Name -Attribute
                [void]$wbSb.Append('<sheet name="').Append($sName).Append('" sheetId="').Append($sheetNo).Append('" r:id="').Append($rid).Append('"/>')
                [void]$wbRelsSb.Append('<Relationship Id="').Append($rid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet').Append($sheetNo).Append('.xml"/>')
                [void]$ctSb.Append('<Override PartName="/xl/worksheets/sheet').Append($sheetNo).Append('.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            }
            $sRid = $Workbook.Sheets.Count + 1
            [void]$wbRelsSb.Append('<Relationship Id="rId').Append($sRid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
            [void]$wbRelsSb.Append('<Relationship Id="rId').Append($sRid + 1).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
            [void]$wbRelsSb.Append('</Relationships>')
            [void]$wbSb.Append('</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
            foreach ($ov in $tableOverrides) { [void]$ctSb.Append($ov) }
            [void]$ctSb.Append('</Types>')

            Write-XlsxZipEntry $zip 'xl/workbook.xml' $wbSb.ToString()
            Write-XlsxZipEntry $zip 'xl/_rels/workbook.xml.rels' $wbRelsSb.ToString()
            Write-XlsxZipEntry $zip '[Content_Types].xml' $ctSb.ToString()
            Write-XlsxZipEntry $zip '_rels/.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}


# ================================================================ トレースモデル・共通出力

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
                if ($rs -match '^[1-5][0-9]{2}\z') { $httpStatus = [int]$rs }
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
    param($Node, $ExceptionIndex, [switch]$NoDetails)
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
            if ($stackItems.Count -gt 32) {
                $where = if ($NoDetails) { '元の Raw data' } else { '詳細属性' }
                $frames.Add(('… 他 {0} フレーム ({1} の cause を参照)' -f ($stackItems.Count - 32), $where))
            }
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
                Invoke-XRayReplaceFile -TempPath $savePath -OutputPath $OutputPath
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


# ================================================================ トレースマップ (旧 XRayTraceMap.ps1)
# XRayTraceMap.ps1 - X-Ray コンソールの「トレースマップ」(サービス間の呼び出し図) を Raw data から組み立てて描く
# XRayTraceWorkbook.ps1 から dot-source される。図の組み立て (グラフ・配置・線の経路) は Excel に依存しない (単体テスト可能)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# コンソールのトレースマップと同じ考え方で図にし、DB への呼び出し元と処理時間が分かるように描き足す。
#  - 円: セグメント (サービス) を「名前 + 種類 (origin)」でまとめたもの。入口の前に Client を置く。
#    入口のリクエストを最初に受けるサービスに「フロント」、他のサービスから呼ばれるサービスに「バック」の札を付ける (Set-XRayTraceMapRoles)。
#  - 円柱: DB (SQL・DynamoDB など)。灰色の円: それ以外の、下流のセグメントが記録されていない呼び出し先 (SQS、外部 HTTP など)。
#  - 矢印: 呼び出し元 → 呼び出し先。DB への矢印は呼び出し元の役割 (フロント / バック / クライアントから直接) の色で太く描き、
#    「フロント → DB」と回数・所要を必ず添える。親の無い DB 呼び出し (呼び出しそのものがセグメントとして記録されたもの) は Client からの直接の呼び出しにする。
#  - 円の枠 = 状態の内訳 (コンソールと同じく OK / Error / Throttle / Fault / 処理中 の割合で塗り分ける。色と凡例は状態の定義 XRayStatusDefs)。
#    円の中 = 所要の合計と回数 (概数)。名前の下の帯 = トレース全体のうち、いつ処理していたか。
#  - DB のプール借り受け・物理接続、ローカルのサブセグメントはコンソールと同じく図に含めない (サービスの「DB 接続」の時間とタイムラインで確認する)。
#
# 配置 (階層型レイアウト。Sugiyama 法):
#  1. 深さ優先で循環 (戻りエッジ) を見つけて除き、最長経路で左から右の層を決める。
#  2. 2 層以上をまたぐエッジは、間の層に通過点 (ダミー) を置く。線が途中のノードを貫かず、通過点の位置で迂回する。
#  3. 層の中の並びは、隣の層の位置の平均 (重心) と隣どうしの入れ替えで、交差の最も少ない並びを使う。
#  4. 呼び出し先の左に、入ってくる矢印ごとの「車線」(数字の高さ + 間隔) を積み、その高さをノードの占める範囲に含めてから縦の位置を決める。
#     つながる相手の位置の平均に近づけながら、重ならない間隔と図の高さの範囲を守る (線をなるべく水平にする)。
#     ぶつかるときはサービスの位置を優先し、長い線は通れる 1 つの高さにそろえる。
#  5. 列の間は左から「曲がる場所 → 数字の場所 → 矢印の先」の順に区切る。線が上下に動くのは曲がる場所だけで、数字の場所では車線を水平に進む。
#     車線どうし・通過点・名前は縦に重ならないので、数字が他の線・名前・数字に重なることがなく、すべての数字を描ける。

# 状態の重さ (状態の定義 XRayStatusDefs の Rank。OK < Pending < Error < Throttle < Fault)
$script:XRayMapStatusRank = @{}
foreach ($sd in (Get-XRayStatusDefs)) { $script:XRayMapStatusRank[$sd.Key] = $sd.Rank }

function Get-XRayMapWorseStatus {
    param([string]$A, [string]$B)
    if ([string]::IsNullOrEmpty($A)) { return $B }
    if ([string]::IsNullOrEmpty($B)) { return $A }
    if ($script:XRayMapStatusRank[$B] -gt $script:XRayMapStatusRank[$A]) { return $B }
    return $A
}

function Get-XRayMapInferredType {
    # 推論ノードの種類 (コンソールの表記に合わせる)
    param($Node)
    $ns = [string]$Node.Doc['namespace']
    $name = [string]$Node.Name
    if ($ns -eq 'aws') {
        # 旧 SDK (AWS SDK for Java v1 など) の名前は AmazonDynamoDBv2・AmazonSQS・Amazon S3・AWSLambda など
        switch -regex ($name) {
            '^(?i)(?:amazon ?)?dynamodb(?:v2)?$' { return 'AWS::DynamoDB::Table' }
            '^(?i)(?:amazon ?)?sqs$' { return 'AWS::SQS::Queue' }
            '^(?i)(?:amazon ?)?sns$' { return 'AWS::SNS::Topic' }
            '^(?i)(?:amazon ?)?s3$' { return 'AWS::S3::Bucket' }
            '^(?i)(?:aws ?)?lambda$' { return 'AWS::Lambda' }
            '^(?i)(?:amazon ?)?kinesis$' { return 'AWS::Kinesis::Stream' }
            '^(?i)(?:sfn|stepfunctions|states)$' { return 'AWS::StepFunctions::StateMachine' }
            '^(?i)(?:eventbridge|events)$' { return 'AWS::Events' }
        }
        if ($name -match '^[A-Za-z0-9]+$') { return 'AWS::' + $name }
        return 'AWS'
    }
    if ($Node.Doc['sql'] -is [System.Collections.IDictionary] -or $Node.Category -eq 'DbQuery') { return 'Database::SQL' }
    return 'remote'
}

# ---------------------------------------------------------------- 呼び出し元の役割 (フロント / バック / クライアント)
# 名前の中の語で決める規則。語の区切りは記号・数字・大文字の始まり (order-front、OrderFrontService、APIFront)。
# frontend / backend は続けて書いた名前 (orderbackend) でも、front / back は後ろに container・app・api などが続く名前 (frontcontainer) でも見つける。
# feedback・callback・backup・backoffice のような別の語や、「フィードバック」「バックアップ」は含めない
$script:XRayFrontNameRx = [regex]::new('(?:^|[^a-z])(?:front(?:containers?|app|api|web|service|server|svc)?|bff)(?:[^a-z]|\z)|frontend|storefront|フロント', 'IgnoreCase, CultureInvariant')
$script:XRayBackNameRx = [regex]::new('(?:^|[^a-z])back(?:containers?|app|api|web|service|server|svc)?(?![\W_]*office)(?:[^a-z]|\z)|backend|(?<!フィード|コール|ロール|フォール|プレイ|キャッシュ)バック(?!アップ|グラウンド|オフィス|ログ)', 'IgnoreCase, CultureInvariant')
$script:XRayNameWordRx = [regex]::new('(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])', 'CultureInvariant')
$script:XRayClientNameRx = [regex]::new('^(?:client|クライアント)\z', 'IgnoreCase, CultureInvariant')

function Get-XRayServiceRoleByName {
    # サービス名から役割を決める: 設定 (config.psd1 の FrontServices / BackServices / ClientServices。ワイルドカード可) → 名前の中の語。
    # 名前から決められなければ空文字 (呼び出しの順で決める)。RoleNames: @{ Front = @(名前の型, ...); Back = @(...); Client = @(...) }
    param([string]$Name, $RoleNames)
    if ($null -ne $RoleNames) {
        foreach ($role in 'Front', 'Back', 'Client') {
            foreach ($pattern in @($RoleNames[$role])) { if ($pattern -and $Name -like $pattern) { return $role } }
        }
    }
    if ($script:XRayClientNameRx.IsMatch($Name.Trim())) { return 'Client' }
    $words = $script:XRayNameWordRx.Replace($Name, ' ')
    $front = $script:XRayFrontNameRx.IsMatch($words); $back = $script:XRayBackNameRx.IsMatch($words)
    if ($front -and -not $back) { return 'Front' }
    if ($back -and -not $front) { return 'Back' }
    return ''
}

function Set-XRayTraceMapRoles {
    # サービスのノードに役割 (Role) を付け、DB へのエッジに呼び出し元の役割 (Access) を付ける。
    #  - 名前で決まるサービスはその役割。決まらないサービスは、入口からたどって最初に届くものがフロント、残り (他のサービスから呼ばれるもの) がバック。
    #    API Gateway・Lambda サービスなど AWS のサービスと、呼び出し先だけのノードには役割を付けず、その先へたどる。
    #  - 入口は Client。Client の先にサービスが無いとき (入口のセグメントの親が記録されていないトレース) は、最も早く始まったサービスを入口とみなす。
    param($Graph, $RoleNames)
    $nodes = $Graph.Nodes; $edges = $Graph.Edges
    $cnt = $nodes.Count
    $out = [object[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) { $out[$i] = [System.Collections.Generic.List[int]]::new() }
    foreach ($e in $edges) { $out[$e.From].Add($e.To) }
    $isApp = [bool[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) {
        $g = $nodes[$i]
        if ($g.Kind -eq 'Client') { $g.Role = 'Client'; continue }
        if ($g.Kind -ne 'Service' -or $g.Managed -or $g.Partial) { continue }
        $isApp[$i] = $true
        $g.Role = Get-XRayServiceRoleByName $g.Name $RoleNames
    }
    $seen = [bool[]]::new($cnt)
    $queue = [System.Collections.Generic.Queue[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { if ($nodes[$i].Kind -eq 'Client') { $seen[$i] = $true; $queue.Enqueue($i) } }
    $found = $false
    while ($queue.Count -gt 0) {
        $v = $queue.Dequeue()
        foreach ($t in $out[$v]) {
            if ($seen[$t]) { continue }
            $seen[$t] = $true
            if ($isApp[$t] -and $nodes[$t].Role -ne 'Client') {
                $found = $true
                if (-not $nodes[$t].Role) { $nodes[$t].Role = 'Front' }
            } else { $queue.Enqueue($t) }
        }
    }
    if (-not $found) {
        $first = $null
        for ($i = 0; $i -lt $cnt; $i++) {
            if ($isApp[$i] -and $nodes[$i].Role -ne 'Client' -and ($null -eq $first -or $nodes[$i].FirstStart -lt $first.FirstStart)) { $first = $nodes[$i] }
        }
        if ($null -ne $first -and -not $first.Role) { $first.Role = 'Front' }
    }
    for ($i = 0; $i -lt $cnt; $i++) { if ($isApp[$i] -and -not $nodes[$i].Role) { $nodes[$i].Role = 'Back' } }
    foreach ($e in $edges) {
        if (-not $nodes[$e.To].IsDb) { continue }
        $e.Access = 'Other'
        if ($nodes[$e.From].Role) { $e.Access = $nodes[$e.From].Role }
    }
}

function New-XRayTraceMapGraph {
    # 戻り値: @{ Nodes; Edges; TotalMs; Parts; RoleOf }。Nodes[0] は Client (入口が無いトレースでは Client を含めない)。
    #  Parts:  自己時間を場所 (フロント自身・バック自身・DB への呼び出し元ごと・外部など) に分けた一覧 (XRayMapPartDefs の順)
    #  RoleOf: モデルのノードの Order → そのノードが動いているサービスの役割 (DB などへの呼び出しは呼び出し元の役割。決まらなければ Other)
    # RoleNames: 設定で指定したサービス名 (Get-XRayServiceRoleByName)
    # 性能: スパンの数だけ回るループの中では関数・スクリプトブロックを呼ばない (円と矢印を新しく作るときだけ呼ぶ)。
    #   状態ごとの回数だけを数え、最も重い状態 (Status) は最後に 1 回だけ求める
    param($Model, $RoleNames = $null)
    $flat = $Model.Nodes.ToArray()
    $IDict = [System.Collections.IDictionary]
    $size = $flat.Count
    foreach ($x in $flat) { if ($x.Order -ge $size) { $size = $x.Order + 1 } }
    $owner = [object[]]::new($size)          # Order → 所属するセグメント (孤立したサブセグメントの木はその根)
    $isCall = [bool[]]::new($size)           # 下流への呼び出しを表すサブセグメントか (コンソールが推論ノードを作る対象)
    $outerCall = [object[]]::new($size)      # 同じセグメントの中で一番外側の下流呼び出し (自分が一番外側なら自分、呼び出しの外なら $null)
    $hasSegChild = [bool[]]::new($size)      # 下流のセグメントが記録されている呼び出し
    # DB は解析済みの件数と同じ単位で描く。接続の借り受けや初期接続にも sql や namespace が付く場合がある。
    $isQueryEvent = [bool[]]::new($size)
    foreach ($query in $Model.Analysis.DbQueries) { $isQueryEvent[$query.Order] = $true }
    # フラットな一覧は親が子より先に並ぶ (前順)
    foreach ($x in $flat) {
        $o = $x.Order
        $p = $x.Parent
        if ($x.Kind -eq 'Segment') {
            if ($null -ne $p -and $x.Doc['inferred'] -is [bool] -and $x.Doc['inferred']) {
                $pOwn = $owner[$p.Order]
                if ($isQueryEvent[$o] -and $p.Category -eq 'DbQuery') {
                    # 推論セグメントに別の SQL / 操作が明記された場合は親の呼び出しを置き換えない。
                    $owner[$o] = $pOwn
                    $isCall[$o] = $true
                    $outerCall[$o] = $x
                    continue
                }
                if ($null -ne $pOwn -and $pOwn.Kind -eq 'Segment' -and $outerCall[$pOwn.Order] -eq $pOwn) {
                    # 親の無い呼び出しセグメント (OTel CLIENT スパン等) の配下に推論セグメントが付いた場合も、同じ 1 回の呼び出しとしてまとめる
                    $owner[$o] = $pOwn
                    $outerCall[$o] = $outerCall[$p.Order]
                    continue
                }
            }
            $owner[$o] = $x
            # 親の無い呼び出しそのものがセグメントとして記録された場合 (OTel の CLIENT スパンなど)、
            # その内側のサブセグメントは同じ呼び出しの一部であり、呼び出し先からの新たな下流呼び出しにしない
            if (Test-XRayCallSegment $x) { $outerCall[$o] = $x }
            if ($null -ne $p) {
                $hasSegChild[$p.Order] = $true
                # 呼び出しの入れ子 (AWS SDK の呼び出しの中の HTTP 呼び出しなど) の内側に下流のセグメントがあるときは、
                # 外側の呼び出しも「記録がある」とみなす (1 回の呼び出しを、サービスと記録のない呼び出し先の 2 つに描かない)
                $oc = $outerCall[$p.Order]
                if ($null -ne $oc) { $hasSegChild[$oc.Order] = $true }
            }
            continue
        }
        $isCall[$o] = $isQueryEvent[$o]
        if ($x.Category -eq 'Remote') {
            # 親から分類を引き継いだだけのローカル処理には新しい矢印を作らない。
            $ns = [string]$x.Doc['namespace']
            $http = $x.Doc['http']; $aws = $x.Doc['aws']
            $isCall[$o] = $ns -eq 'aws' -or $ns -eq 'remote' -or
                ($http -is $IDict -and $http['request'] -is $IDict -and ($http['request']['url'] -or $http['request']['method'])) -or
                ($aws -is $IDict -and $aws['operation'])
        }
        if ($null -eq $p) {
            $owner[$o] = $x
            if ($isCall[$o]) { $outerCall[$o] = $x }
            continue
        }
        $po = $p.Order
        $own = $owner[$po]
        if ($null -eq $own) { $own = $p; while ($own.Kind -ne 'Segment' -and $null -ne $own.Parent) { $own = $own.Parent } }   # 念のため (親が後にあるとき)
        $owner[$o] = $own
        if ($p.Kind -ne 'Segment' -or $null -ne $outerCall[$po]) { $outerCall[$o] = $outerCall[$po] }
        if ($isQueryEvent[$o] -or ($isCall[$o] -and $null -eq $outerCall[$o])) { $outerCall[$o] = $x }
    }

    $nodes = [System.Collections.Generic.List[object]]::new()
    # サービス名は大文字小文字を区別する (@{} は区別しないので使わない)
    $nodeByKey = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    $edges = [System.Collections.Generic.List[object]]::new()
    $edgeByKey = @{}
    $newNode = {
        param([string]$key, [string]$name, [string]$type, [string]$kind, [int]$order)
        $g = [pscustomobject]@{
            Index = $nodes.Count; Key = $key; Name = $name; Type = $type; Kind = $kind; FirstOrder = $order; FirstStart = [double]::MaxValue
            IsDb = $false; Managed = $false; Partial = $false; Role = ''
            Count = 0; TotalMs = 0.0; TimedCount = 0; MaxMs = $null; Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'
            OwnMs = 0.0; OwnMissing = $false; ConnectMs = 0.0; Callees = 0
            Spans = [System.Collections.Generic.List[object]]::new(); OwnSpans = [System.Collections.Generic.List[object]]::new()
            Layer = 0; Position = 0; X = 0.0; Y = 0.0
        }
        $nodes.Add($g); $nodeByKey[$key] = $g
        return $g
    }
    $newEdge = {
        param([string]$key, $from, $to)
        $e = [pscustomobject]@{
            From = $from.Index; To = $to.Index; Access = ''; Count = 0; TotalMs = 0.0; TimedCount = 0; MaxMs = $null
            Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'; Back = $false
        }
        $edges.Add($e); $edgeByKey[$key] = $e
        $from.Callees++
        return $e
    }

    # 呼び出し元の側のノード: Client (親の無いセグメントの呼び出し元) と、親の記録がないものの呼び出し元
    $client = $null; $unknown = $null
    foreach ($r in $Model.Roots) { if ($r.Kind -eq 'Segment' -and -not $r.ParentId) { $client = & $newNode 'C|Client' 'Client' '' 'Client' -1; break } }
    foreach ($r in $Model.Roots) { if ($r.Kind -ne 'Segment' -or $r.ParentId) { $unknown = & $newNode 'C|Unknown' '(呼び出し元の記録なし)' '' 'Unknown' -1; break } }

    # セグメントのノード。出現順 (タイムラインと同じ親子順) に作る。
    $svcOf = [object[]]::new($size)
    foreach ($x in $flat) {
        if ($owner[$x.Order] -ne $x) { continue }
        $doc = $x.Doc
        $type = [string]$x.Origin
        $kind = 'Service'; $partial = $false
        if ($x.Kind -ne 'Segment') {
            # 所属するセグメントの記録がないサブセグメント: 呼び出しなら呼び出し先、そうでなければどこかのサービスの処理の一部
            if ($isCall[$x.Order]) { $kind = 'Inferred' } else { $partial = $true }
        } elseif ($outerCall[$x.Order] -eq $x) { $kind = 'Inferred' }
        # 種類: 推論セグメントは origin が呼び出し先の種類。それ以外の呼び出しの origin は記録した側の種類なので使わない
        if ($kind -eq 'Inferred' -and (-not $type -or $doc['inferred'] -isnot [bool] -or -not $doc['inferred'])) { $type = Get-XRayMapInferredType $x }
        $isDb = $kind -eq 'Inferred' -and $x.Category -eq 'DbQuery'
        # 同じ DB は、推論セグメントの有無や呼び出しの記録のされ方が違っても 1 つにまとめる (名前だけで見分ける)
        if ($isDb) { $key = 'D|' + $x.Name } elseif ($kind -eq 'Inferred') { $key = 'I|' + $x.Name + '|' + $type } else { $key = 'S|' + $x.Name + '|' + $type }
        $g = $nodeByKey[$key]
        if ($null -eq $g) {
            $g = & $newNode $key ([string]$x.Name) $type $kind $x.Order
            $g.IsDb = $isDb; $g.Partial = $partial
            $g.Managed = $kind -eq 'Service' -and $x.Category -eq 'Remote'
        }
        $g.Count++
        $ms = $x.DurationMs
        if ($null -ne $ms) { $g.TotalMs += $ms; $g.TimedCount++; if ($null -eq $g.MaxMs -or $ms -gt $g.MaxMs) { $g.MaxMs = $ms } }
        if ($null -ne $x.Start -and $x.Start -lt $g.FirstStart) { $g.FirstStart = $x.Start }
        $st = $x.Status
        if ($st -eq 'Fault') { $g.Faults++ } elseif ($st -eq 'Error') { $g.Errors++ } elseif ($st -eq 'Throttle') { $g.Throttles++ } elseif ($st -eq 'Pending') { $g.Pendings++ }
        $svcOf[$x.Order] = $g
    }

    $calleeOf = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)   # 種類の判定に使う値 (DB か・namespace) + 名前 → 呼び出し先のノード (同じ呼び出し先の種類を毎回求めない)
    $edgeOf = [object[]]::new($size)         # 呼び出し (サブセグメント) とその先のセグメントの Order → エッジ
    foreach ($x in $flat) {
        $o = $x.Order
        $p = $x.Parent
        $st = $x.Status
        $ms = $x.DurationMs
        if ($owner[$o] -eq $x) {
            # セグメント: 呼び出し元 (親サブセグメントの所属セグメント) からのエッジ
            $target = $svcOf[$o]
            if ($null -eq $p) {
                $src = $unknown
                if ($x.Kind -eq 'Segment' -and -not $x.ParentId) { $src = $client }
                if ($null -eq $src) { continue }
            } else {
                $src = $svcOf[$owner[$p.Order].Order]
                if ($null -eq $src) { continue }
                if ($src -eq $target) { $target.Spans.Add(@($x.Start, $x.End, $null)); continue }   # 同じサービスどうしの呼び出しは矢印にしない (コンソールと同じ)
                if ($p.Kind -eq 'Subsegment') {
                    if ($null -ne $p.DurationMs) { $ms = $p.DurationMs }
                    $st = Get-XRayMapWorseStatus $p.Status $st
                }
            }
        } else {
            # サブセグメント: 下流セグメントが記録されていない呼び出しだけを呼び出し先のノードにする (入れ子の呼び出しは外側で 1 回)
            if (-not $isCall[$o] -or $outerCall[$o] -ne $x -or $hasSegChild[$o]) { continue }
            $src = $svcOf[$owner[$o].Order]
            if ($null -eq $src) { continue }
            $isDb = $isQueryEvent[$o]
            if ($isDb -and $src.Kind -eq 'Inferred') {
                # 親のない DB 呼び出しの中に別のクエリがあっても、DB 自身を呼び出し元にしない。
                $incoming = $edgeOf[$owner[$o].Order]
                if ($null -ne $incoming) { $src = $nodes[$incoming.From] }
            }
            $callKey = '|'; if ($isDb) { $callKey = 'db|' }
            $callKey += [string]$x.Doc['namespace'] + '|' + $x.Name
            $target = $calleeOf[$callKey]
            if ($null -eq $target) {
                $type = Get-XRayMapInferredType $x
                if ($isDb) { $key = 'D|' + $x.Name } else { $key = 'I|' + $x.Name + '|' + $type }
                $target = $nodeByKey[$key]
                if ($null -eq $target) { $target = & $newNode $key ([string]$x.Name) $type 'Inferred' $o; $target.IsDb = $isDb }
                $calleeOf[$callKey] = $target
            }
            if ($src -eq $target) { continue }
            $target.Count++
            if ($null -ne $ms) { $target.TotalMs += $ms; $target.TimedCount++; if ($null -eq $target.MaxMs -or $ms -gt $target.MaxMs) { $target.MaxMs = $ms } }
            if ($null -ne $x.Start -and $x.Start -lt $target.FirstStart) { $target.FirstStart = $x.Start }
            if ($st -eq 'Fault') { $target.Faults++ } elseif ($st -eq 'Error') { $target.Errors++ } elseif ($st -eq 'Throttle') { $target.Throttles++ } elseif ($st -eq 'Pending') { $target.Pendings++ }
        }
        $edgeKey = [string]$src.Index + '>' + $target.Index
        $e = $edgeByKey[$edgeKey]
        if ($null -eq $e) { $e = & $newEdge $edgeKey $src $target }
        $e.Count++
        if ($null -ne $ms) { $e.TotalMs += $ms; $e.TimedCount++; if ($null -eq $e.MaxMs -or $ms -gt $e.MaxMs) { $e.MaxMs = $ms } }
        if ($st -eq 'Fault') { $e.Faults++ } elseif ($st -eq 'Error') { $e.Errors++ } elseif ($st -eq 'Throttle') { $e.Throttles++ } elseif ($st -eq 'Pending') { $e.Pendings++ }
        $edgeOf[$o] = $e
        if ($null -ne $p -and $owner[$o] -eq $x -and $p.Kind -ne 'Segment') {
            $edgeOf[$p.Order] = $e
            $oc = $outerCall[$p.Order]
            if ($null -ne $oc) { $edgeOf[$oc.Order] = $e }
        }
        # 時間の帯に描く区間 (呼び出し先のノードは、どの呼び出し元からの区間かをエッジで持つ)
        $target.Spans.Add(@($x.Start, $x.End, $e))
    }
    foreach ($g in $nodes) { $g.Status = Get-XRayMapWorstOf $g }
    foreach ($e in $edges) { $e.Status = Get-XRayMapWorstOf $e }
    $graph = [pscustomobject]@{ Nodes = $nodes; Edges = $edges; TotalMs = [double]$Model.TotalMs; HasDuration = $Model.HasDuration; TraceStart = $Model.TraceStart; Parts = $null; RoleOf = $null }
    Set-XRayTraceMapRoles $graph $RoleNames

    # 自己時間を場所に分ける: サービスの中の処理はそのサービスへ、呼び出し (とその中の処理) は呼び出し先へ。
    # 下流のセグメントが記録されている呼び出しの自己時間 (呼び出し側の所要 - 呼び出し先の所要) は、サービス間の通信などの時間
    $partMs = @{}; $partMissing = @{}
    $roleOf = [string[]]::new($size)
    foreach ($x in $flat) {
        $o = $x.Order
        $svc = $svcOf[$owner[$o].Order]
        $oc = $outerCall[$o]
        $ms = $x.SelfMs
        if ($svc.Kind -eq 'Service') { $roleOf[$o] = $svc.Role }
        if ($svc.Kind -eq 'Service' -and $null -eq $oc) {
            if ($svc.Role) { $part = 'Own' + $svc.Role } elseif ($svc.Managed) { $part = 'OwnManaged' } else { $part = 'OwnOther' }
            if ($null -eq $ms) { $svc.OwnMissing = $true }
            else {
                $svc.OwnMs += $ms
                if ($x.Category -eq 'DbBorrow' -or $x.Category -eq 'DbConnect') { $svc.ConnectMs += $ms }
            }
            if ($null -ne $x.SelfIntervals) { foreach ($iv in $x.SelfIntervals) { $svc.OwnSpans.Add($iv) } }
        } else {
            if ($null -ne $oc) { $e = $edgeOf[$oc.Order] } else { $e = $edgeOf[$owner[$o].Order] }
            $part = 'Net'
            if ($null -ne $e) {
                $target = $nodes[$e.To]
                if ($target.IsDb) { $part = 'Db' + $e.Access } elseif ($target.Kind -eq 'Inferred') { $part = 'External' }
                if ($svc.Kind -ne 'Service') { $roleOf[$o] = $nodes[$e.From].Role }
            }
        }
        if (-not $roleOf[$o]) { $roleOf[$o] = 'Other' }
        if ($null -eq $ms) { $partMissing[$part] = 1 + $partMissing[$part] } else { $partMs[$part] = $ms + $partMs[$part] }
    }
    $partCount = @{}
    foreach ($e in $edges) {
        $target = $nodes[$e.To]
        if ($target.IsDb) { $part = 'Db' + $e.Access } elseif ($target.Kind -eq 'Inferred') { $part = 'External' } else { continue }
        $partCount[$part] = $e.Count + $partCount[$part]
    }
    $graph.Parts = @(foreach ($pd in $script:XRayMapPartDefs) {
            if ($null -eq $partMs[$pd.Key] -and $null -eq $partMissing[$pd.Key] -and $null -eq $partCount[$pd.Key]) { continue }
            [pscustomobject]@{ Key = $pd.Key; Kind = $pd.Kind; Role = $pd.Role; Ms = $partMs[$pd.Key]; Missing = [int]$partMissing[$pd.Key]; Count = [int]$partCount[$pd.Key] }
        })
    $graph.RoleOf = $roleOf
    return $graph
}

# 「どこで時間がかかったか」の行 (この順に並べる)。Kind: Own (サービスの中) / Db (DB への呼び出し) / Other (それ以外)
$script:XRayMapPartDefs = @(
    [pscustomobject]@{ Key = 'OwnFront';   Kind = 'Own';   Role = 'Front' }
    [pscustomobject]@{ Key = 'OwnBack';    Kind = 'Own';   Role = 'Back' }
    [pscustomobject]@{ Key = 'OwnClient';  Kind = 'Own';   Role = 'Client' }
    [pscustomobject]@{ Key = 'DbFront';    Kind = 'Db';    Role = 'Front' }
    [pscustomobject]@{ Key = 'DbBack';     Kind = 'Db';    Role = 'Back' }
    [pscustomobject]@{ Key = 'DbClient';   Kind = 'Db';    Role = 'Client' }
    [pscustomobject]@{ Key = 'DbOther';    Kind = 'Db';    Role = 'Other' }
    [pscustomobject]@{ Key = 'External';   Kind = 'Other'; Role = '' }
    [pscustomobject]@{ Key = 'OwnManaged'; Kind = 'Other'; Role = '' }
    [pscustomobject]@{ Key = 'Net';        Kind = 'Other'; Role = '' }
    [pscustomobject]@{ Key = 'OwnOther';   Kind = 'Other'; Role = '' }
)

function Get-XRayMapRoleUnitName {
    # 役割の呼び名: 「フロントコンテナ」。その役割のサービスがすべて Lambda 関数なら「フロント関数」
    param($Graph, [string]$Role)
    $label = $script:XRayRoleByKey[$Role].Label
    if ($Role -ne 'Front' -and $Role -ne 'Back') { return $label }
    $any = $false; $allLambda = $true
    foreach ($g in $Graph.Nodes) {
        if ($g.Kind -ne 'Service' -or $g.Role -ne $Role) { continue }
        $any = $true
        if ($g.Type -notlike 'AWS::Lambda*') { $allLambda = $false }
    }
    if ($any -and $allLambda) { return $label + '関数' }
    return $label + 'コンテナ'
}

function Get-XRayMapAccessTitle {
    # DB への矢印に書く見出し (呼び出し元 → DB)
    param([string]$Access, $From = $null)
    if ($Access -eq 'Client') { return 'クライアント → DB (直接)' }
    if ($Access -eq 'Front' -or $Access -eq 'Back') { return $script:XRayRoleByKey[$Access].Label + ' → DB' }
    if ($null -ne $From -and $From.Managed) { return 'AWS サービス → DB' }
    return '呼び出し元不明 → DB'
}

function Get-XRayMapPartLabel {
    # 「どこで時間がかかったか」の行の名前
    param($Graph, $Part)
    if ($Part.Kind -eq 'Own') { return (Get-XRayMapRoleUnitName $Graph $Part.Role) + '自身の処理' }
    if ($Part.Kind -eq 'Db') {
        if ($Part.Role -eq 'Other') { return 'その他 → DB' }
        return (Get-XRayMapAccessTitle $Part.Role)
    }
    switch ($Part.Key) {
        'External'   { return '外部・AWS の呼び出し' }
        'OwnManaged' { return 'AWS サービス自身の処理' }
        'Net'        { return 'サービス間の通信など' }
        default      { return '所属サービス不明の処理' }
    }
}

function Copy-XRayTraceMapGraph {
    # 配置用にグラフを複製する (元のグラフのノード・エッジの Index や層は変えない)
    param($Graph)
    $nodes = [System.Collections.Generic.List[object]]::new()
    foreach ($x in $Graph.Nodes) { $nodes.Add($x.PSObject.Copy()) }
    $edges = [System.Collections.Generic.List[object]]::new()
    foreach ($e in $Graph.Edges) { $edges.Add($e.PSObject.Copy()) }
    return [pscustomobject]@{ Nodes = $nodes; Edges = $edges; TotalMs = $Graph.TotalMs; HasDuration = $Graph.HasDuration; TraceStart = $Graph.TraceStart; Parts = $Graph.Parts; Layers = @() }
}

function Set-XRayTraceMapLayers {
    # 左から右へ層 (Layer) を割り当てる。循環するエッジは Back = $true にして層の計算から外す。
    # 戻り値: 層ごとのノードの一覧 (層の中は出現順)
    param($Graph)
    $nodes = $Graph.Nodes; $edges = $Graph.Edges
    $cnt = $nodes.Count
    if ($cnt -eq 0) { return , @() }
    $out = [object[]]::new($cnt); $inDeg = [int[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) { $out[$i] = [System.Collections.Generic.List[object]]::new() }
    foreach ($e in $edges) { $e.Back = $false; $out[$e.From].Add($e); $inDeg[$e.To]++ }
    # 深さ優先で戻りエッジを見つける (0=未訪問, 1=訪問中, 2=完了)。呼び出し元のないノード (Client) から始める
    $state = [int[]]::new($cnt)
    $starts = [System.Collections.Generic.List[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { if ($inDeg[$i] -eq 0) { $starts.Add($i) } }
    for ($i = 0; $i -lt $cnt; $i++) { $starts.Add($i) }
    foreach ($s in $starts) {
        if ($state[$s] -ne 0) { continue }
        $stack = [System.Collections.Generic.Stack[object]]::new()
        $stack.Push(@($s, 0)); $state[$s] = 1
        while ($stack.Count -gt 0) {
            $top = $stack.Pop()
            $v = [int]$top[0]; $k = [int]$top[1]
            if ($k -lt $out[$v].Count) {
                $stack.Push(@($v, ($k + 1)))
                $e = $out[$v][$k]
                if ($state[$e.To] -eq 1) { $e.Back = $true }
                elseif ($state[$e.To] -eq 0) { $state[$e.To] = 1; $stack.Push(@($e.To, 0)) }
            } else {
                $state[$v] = 2
            }
        }
    }
    # 最長経路で層を決める (Kahn 法)
    $deg = [int[]]::new($cnt)
    foreach ($e in $edges) { if (-not $e.Back) { $deg[$e.To]++ } }
    $queue = [System.Collections.Generic.Queue[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { $nodes[$i].Layer = 0; if ($deg[$i] -eq 0) { $queue.Enqueue($i) } }
    while ($queue.Count -gt 0) {
        $v = $queue.Dequeue()
        foreach ($e in $out[$v]) {
            if ($e.Back) { continue }
            if ($nodes[$e.To].Layer -lt $nodes[$v].Layer + 1) { $nodes[$e.To].Layer = $nodes[$v].Layer + 1 }
            $deg[$e.To]--
            if ($deg[$e.To] -eq 0) { $queue.Enqueue($e.To) }
        }
    }
    # Client 以外の始点 (呼び出し元の記録がないノード) は、呼び出し先の直前の層へ寄せる (長い矢印を作らない)
    $hasPred = [bool[]]::new($cnt)
    foreach ($e in $edges) { if (-not $e.Back) { $hasPred[$e.To] = $true } }
    for ($i = 0; $i -lt $cnt; $i++) {
        if ($hasPred[$i] -or $nodes[$i].Kind -eq 'Client') { continue }
        $min = [int]::MaxValue
        foreach ($e in $out[$i]) { if (-not $e.Back -and $nodes[$e.To].Layer -lt $min) { $min = $nodes[$e.To].Layer } }
        if ($min -ne [int]::MaxValue -and $min - 1 -gt $nodes[$i].Layer) { $nodes[$i].Layer = $min - 1 }
    }
    # 層ごとに出現順で並べる
    $maxLayer = 0
    foreach ($g in $nodes) { if ($g.Layer -gt $maxLayer) { $maxLayer = $g.Layer } }
    $layers = [object[]]::new($maxLayer + 1)
    for ($l = 0; $l -le $maxLayer; $l++) { $layers[$l] = [System.Collections.Generic.List[object]]::new() }
    foreach ($g in $nodes) { $layers[$g.Layer].Add($g) }
    for ($l = 0; $l -le $maxLayer; $l++) {
        $items = $layers[$l].ToArray()
        if ($items.Count -gt 1) {
            $keys = [object[]]::new($items.Count)
            for ($i = 0; $i -lt $items.Count; $i++) { $keys[$i] = [System.Tuple[int, int]]::new([int]$items[$i].FirstOrder, [int]$items[$i].Index) }
            [Array]::Sort($keys, $items)
        }
        for ($i = 0; $i -lt $items.Count; $i++) { $items[$i].Position = $i }
        $layers[$l] = [System.Collections.Generic.List[object]]::new([object[]]$items)
    }
    return , $layers
}

# ---------------------------------------------------------------- 文字の幅
# Meiryo UI の文字幅 (1 em = 1000。ASCII 0x20〜0x7E)。図のラベルの省略位置と文字枠の大きさを決めるための見積もり。
# かなは約 0.82 em (太字 0.9 em)、漢字・全角記号は 1 em。実際の表示幅は Excel の描画で数 % 変わるため、文字枠には余白を持たせる。
$script:XRayMapGlyphW = [int[]]@(
    340, 379, 449, 804, 621, 1032, 727, 259, 439, 439, 621, 804, 349, 439, 349, 449, 621, 621, 621, 621, 621, 621, 621, 621, 621, 621,
    430, 430, 804, 804, 804, 531, 1020, 678, 673, 672, 749, 618, 571, 728, 743, 403, 444, 661, 557, 831, 741, 762, 596, 762, 683, 635,
    636, 729, 683, 1001, 669, 631, 651, 439, 621, 439, 804, 621, 621, 580, 608, 507, 608, 577, 335, 607, 618, 254, 329, 551, 254, 959,
    618, 594, 608, 608, 413, 498, 379, 618, 566, 833, 556, 566, 506, 600, 439, 600, 804)
$script:XRayMapGlyphWBold = [int[]]@(
    332, 385, 537, 833, 677, 1141, 828, 296, 492, 492, 677, 833, 347, 468, 347, 594, 677, 677, 677, 677, 677, 677, 677, 677, 677, 677,
    404, 404, 833, 833, 833, 582, 1003, 740, 731, 688, 790, 653, 616, 775, 806, 509, 507, 743, 603, 908, 810, 801, 687, 801, 750, 674,
    661, 783, 729, 1051, 729, 702, 673, 492, 677, 492, 833, 677, 677, 630, 666, 547, 666, 620, 391, 666, 680, 305, 374, 625, 305, 1026,
    680, 649, 666, 666, 470, 550, 426, 680, 609, 895, 641, 609, 567, 652, 500, 652, 833)

# 文字列 → 幅 (1 em = 1000)。標準と太字で分ける。同じ種類名・見出し・数字が何度も出てくるので覚えておく
$script:XRayMapEmCache = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
$script:XRayMapEmCacheBold = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
function Measure-XRayMapText {
    # 文字列の表示幅の見積もり (ピクセル。96 dpi・倍率 100%)。Size: ポイント
    param([string]$Text, [double]$Size, [switch]$Bold)
    if (-not $Text) { return 0.0 }
    $cache = $script:XRayMapEmCache; $tbl = $script:XRayMapGlyphW; $kana = 816
    if ($Bold) { $cache = $script:XRayMapEmCacheBold; $tbl = $script:XRayMapGlyphWBold; $kana = 900 }
    $em = $cache[$Text]
    if ($null -ne $em) { return $em * $Size / 750.0 }
    if ($script:XlsxSerializerReady) {
        $em = [XRayTool.MapTextMetrics]::MeasureEm($Text, [bool]$Bold)
        $cache[$Text] = $em
        return $em * $Size / 750.0
    }
    $em = 0
    foreach ($ch in $Text.ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 0x20 -and $c -le 0x7E) { $em += $tbl[$c - 0x20] }
        elseif ($c -ge 0xDC00 -and $c -le 0xDFFF) { continue }   # 下位サロゲート (上位サロゲートで 1 文字と数えた)
        elseif ($c -eq 0xB7) { $em += 350 }
        elseif ($c -ge 0x3040 -and $c -le 0x30FF) { $em += $kana }
        elseif ($c -lt 0x2000) { $em += 620 }
        else { $em += 1000 }
    }
    $cache[$Text] = $em
    # em / 1000 x ポイント x 96 / 72
    return $em * $Size / 750.0
}

function Get-XRayMapCharWidths {
    # 文字 (UTF-16 の 1 単位) ごとの幅 (1 em = 1000) の配列。Measure-XRayMapText と同じ見積もりで、省略・折り返しの位置を決めるのに使う。
    # サロゲート ペアは上位側に 1 文字分の幅を持たせ、下位側は 0 (ペアを分けない)
    param([string]$Text, [bool]$Bold)
    if ($script:XlsxSerializerReady) { return , [XRayTool.MapTextMetrics]::CharWidths($Text, $Bold) }
    $tbl = $script:XRayMapGlyphW; $kana = 816
    if ($Bold) { $tbl = $script:XRayMapGlyphWBold; $kana = 900 }
    $out = [int[]]::new($Text.Length)
    $i = 0
    foreach ($ch in $Text.ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 0x20 -and $c -le 0x7E) { $out[$i] = $tbl[$c - 0x20] }
        elseif ($c -ge 0xDC00 -and $c -le 0xDFFF) { $out[$i] = 0 }
        elseif ($c -eq 0xB7) { $out[$i] = 350 }
        elseif ($c -ge 0x3040 -and $c -le 0x30FF) { $out[$i] = $kana }
        elseif ($c -lt 0x2000) { $out[$i] = 620 }
        else { $out[$i] = 1000 }
        $i++
    }
    return , $out
}

function Get-XRayMapLineHeight {
    # Excel 16.0 の Meiryo UI で 7.5 pt の 1 行は約 12.4 pt。折り返し行にも行間を含めてからピクセルに換算する。
    param([double]$Size)
    return $Size * 4.0 / 3.0 * 1.7
}

function Get-XRayMapFitText {
    # 図のラベル用に、幅 MaxWidth (ピクセル) に収まるよう末尾を「…」で省略する (全文は図形の代替テキストとタイムラインにある)
    param([string]$Text, [double]$Size, [double]$MaxWidth, [switch]$Bold)
    if ($script:XlsxSerializerReady) { return [XRayTool.MapTextMetrics]::FitText($Text, $Size, $MaxWidth, [bool]$Bold) }
    $s = [string](ConvertTo-CellText $Text -SingleLine)
    if ((Measure-XRayMapText $s $Size -Bold:$Bold) -le $MaxWidth) { return $s }
    $ell = [string][char]0x2026
    $budget = $MaxWidth - (Measure-XRayMapText $ell $Size -Bold:$Bold)
    # 性能: 1 文字ごとに Measure-XRayMapText を呼ばず、文字ごとの幅を先に求めて足していく
    $em = Get-XRayMapCharWidths $s ([bool]$Bold)
    $w = 0.0
    $i = 0
    while ($i -lt $em.Count) {
        $cw = $em[$i] * $Size / 750.0
        if ($w + $cw -gt $budget) { break }
        $w += $cw; $i++
        while ($i -lt $em.Count -and $em[$i] -eq 0) { $i++ }   # 下位サロゲートは上位と一緒に進める
    }
    return $s.Substring(0, $i).TrimEnd() + $ell
}

function Get-XRayMapTextBoxWidth {
    # 文字枠の幅: 文字の幅の見積もりに、Excel の描画の差を見込んだ余白 (12 px か 8 % の大きい方) を足す
    param([double]$TextWidth)
    return [math]::Ceiling($TextWidth + [math]::Max(12.0, $TextWidth * 0.08))
}

# 折り返してよい区切り (この文字の後ろで改行する)
$script:XRayMapBreakChars = @{}
foreach ($breakChar in [char[]]' 、。:.-_@/') { $script:XRayMapBreakChars[$breakChar] = $true }
$script:XRayMapSplitCache = [System.Collections.Generic.Dictionary[string, string[]]]::new([StringComparer]::Ordinal)

function Split-XRayMapText {
    # 文字枠の幅 (余白込み) に合わせ、句読点やホスト名・サービス名の区切りで折り返す。
    # (区切りが行の後半に無いときは文字の途中で改行する。サロゲート ペアは分けない)
    # 結果は覚えておく (複数のトレースに同じサービス名・種類が何度も出てくる)
    param([string]$Text, [double]$Size, [double]$MaxBoxWidth, [switch]$Bold)
    if (-not $Text) { return , [string[]]@() }
    $cacheKey = [string]$Size + '|' + $MaxBoxWidth + '|' + [int][bool]$Bold + '|' + $Text
    $known = $script:XRayMapSplitCache[$cacheKey]
    if ($null -ne $known) { return , $known }
    if ($script:XlsxSerializerReady) {
        $splitArr = [XRayTool.MapTextMetrics]::SplitText($Text, $Size, $MaxBoxWidth, [bool]$Bold)
        $script:XRayMapSplitCache[$cacheKey] = $splitArr
        return , $splitArr
    }
    # 性能: 1 文字ごとに幅と文字枠の計算の関数を呼ばない (Windows PowerShell 5.1 は 1 回の呼び出しに数十 µs かかる)。
    #   文字枠の幅 = ceil(w + max(12, w * 0.08)) (Get-XRayMapTextBoxWidth)。これが上限を超えるのは、w + max(12, w * 0.08) が上限の整数部を超えるとき
    $limit = [math]::Floor($MaxBoxWidth)
    $em = Get-XRayMapCharWidths $Text ([bool]$Bold)
    $sum = 0
    foreach ($e in $em) { $sum += $e }
    $w = $sum * $Size / 750.0
    $pad = $w * 0.08; if ($pad -lt 12.0) { $pad = 12.0 }
    if ($w + $pad -le $limit) {
        $script:XRayMapSplitCache[$cacheKey] = [string[]]@($Text)
        return , $script:XRayMapSplitCache[$cacheKey]
    }
    $lines = [System.Collections.Generic.List[string]]::new()
    $breaks = $script:XRayMapBreakChars
    $rest = $Text; $base = 0   # base: rest の先頭の、Text の中の位置
    while ($rest.Length -gt 0) {
        # 収まる最長の文字数
        $n = $rest.Length
        $i = 0; $w = 0.0
        while ($i -lt $n) {
            $cw = $em[$base + $i] * $Size / 750.0
            if ($i -gt 0) {
                $sum = $w + $cw
                $pad = $sum * 0.08; if ($pad -lt 12.0) { $pad = 12.0 }
                if ($sum + $pad -gt $limit) { break }
            }
            $w += $cw; $i++
            while ($i -lt $n -and $em[$base + $i] -eq 0) { $i++ }   # 下位サロゲートは上位と一緒に進める
        }
        if ($i -eq $n) { $lines.Add($rest); break }
        $cut = $i
        $half = [math]::Floor($i / 2)
        for ($j = $i; $j -gt $half -and $j -gt 1; $j--) {
            if ($breaks[$rest[$j - 1]]) { $cut = $j; break }
            if ($j -lt $n -and $rest[$j] -eq '(') { $cut = $j; break }
        }
        if ($cut -gt 1 -and $cut -lt $n -and [char]::IsHighSurrogate($rest[$cut - 1]) -and [char]::IsLowSurrogate($rest[$cut])) { $cut-- }
        $lines.Add($rest.Substring(0, $cut).TrimEnd())
        $rest = $rest.Substring($cut).TrimStart()
        $base += $n - $rest.Length
    }
    $script:XRayMapSplitCache[$cacheKey] = $lines.ToArray()
    return , $script:XRayMapSplitCache[$cacheKey]
}

# ---------------------------------------------------------------- 数値の表記
function Format-XRayMapMs {
    param($Ms)
    if ($null -eq $Ms) { return '-' }
    $ci = [System.Globalization.CultureInfo]::InvariantCulture
    $v = [double]$Ms
    if ($v -lt 10) { return $v.ToString('0.##', $ci) + ' ms' }
    if ($v -lt 999.5) { return $v.ToString('0', $ci) + ' ms' }
    return ($v / 1000.0).ToString('0.##', $ci) + ' s'
}

function Get-XRayMapAverage {
    param($Item)
    if ($Item.TimedCount -le 0) { return $null }
    return $Item.TotalMs / $Item.TimedCount
}

function Get-XRayMapStatusText {
    # 異常の内訳 (例: "Fault 1 / 3")。すべて OK なら空。すべて処理中のときも空 (回数と所要の側に「処理中」と書くため)。-NoTotal: 「/ 回数」を付けない
    param($Item, [switch]$NoTotal)
    if ($Item.Pendings -eq $Item.Count) { return '' }
    $parts = [System.Collections.Generic.List[string]]::new()
    if ($Item.Faults -gt 0) { $parts.Add(('Fault {0}' -f $Item.Faults)) }
    if ($Item.Throttles -gt 0) { $parts.Add(('Throttle {0}' -f $Item.Throttles)) }
    if ($Item.Errors -gt 0) { $parts.Add(('Error {0}' -f $Item.Errors)) }
    if ($Item.Pendings -gt 0) { $parts.Add(('処理中 {0}' -f $Item.Pendings)) }
    if ($parts.Count -eq 0) { return '' }
    $text = $parts -join ' · '
    if (-not $NoTotal -and $Item.Count -gt 1) { $text += (' / {0}' -f $Item.Count) }
    return $text
}

function Get-XRayMapWorstOf {
    # 内訳から最も重い状態 (Fault > Throttle > Error > Pending > OK)
    param($Item)
    if ($Item.Faults -gt 0) { return 'Fault' }
    if ($Item.Throttles -gt 0) { return 'Throttle' }
    if ($Item.Errors -gt 0) { return 'Error' }
    if ($Item.Pendings -gt 0) { return 'Pending' }
    return 'OK'
}

function Get-XRayMapStatsText {
    # 回数と所要 (例: "4 回 · 計 44 ms (平均 11 ms)"。1 回なら "11 ms")。-AlwaysCount: 1 回でも "1 回 · 11 ms" と書く
    param($Item, [switch]$AlwaysCount)
    $avg = Get-XRayMapAverage $Item
    $unknown = '所要不明'; if ($Item.Pendings -gt 0 -and $Item.Pendings -eq $Item.Count) { $unknown = '処理中' }
    if ($Item.Count -gt 1) {
        if ($null -eq $avg) { return ('{0} 回 · {1}' -f $Item.Count, $unknown) }
        $more = ''; if ($Item.TimedCount -lt $Item.Count) { $more = ' 以上' }   # 処理中などで所要の分からない呼び出しがある
        return ('{0} 回 · 計 {1}{2} (平均 {3})' -f $Item.Count, (Format-XRayMapMs $Item.TotalMs), $more, (Format-XRayMapMs $avg))
    }
    $text = $unknown
    if ($null -ne $avg) { $text = Format-XRayMapMs $avg }
    if ($AlwaysCount) { return ('{0} 回 · {1}' -f $Item.Count, $text) }
    return $text
}

function Get-XRayMapOwnText {
    # サービス自身の処理時間 (下流の呼び出しを除いた自己時間の合計)。下流の呼び出しも DB 接続も無いサービスは所要と同じになるので書かない
    param($Node)
    if ($Node.Kind -ne 'Service' -or $Node.Partial -or $Node.OwnMissing) { return '' }
    if ($Node.Callees -eq 0 -and $Node.ConnectMs -le 0) { return '' }
    $text = '自身の処理 ' + (Format-XRayMapMs $Node.OwnMs)
    if ($Node.ConnectMs -gt 0) { $text += ' (うち DB 接続 ' + (Format-XRayMapMs $Node.ConnectMs) + ')' }
    return $text
}

# ---------------------------------------------------------------- 配置
function Get-XRayMapStyle {
    # 図の寸法 (ピクセル) と文字の大きさ (ポイント)。Large: 1 層 3 ノードまで (名前は円の下)。Compact: それ以上 (小さな円、名前は円の右)
    #  PairStep: 往復の呼び出し (A → B と B → A) の 2 本の線の間隔 / LaneGap: 呼び出し先の左に積む車線の間隔
    #  CurveW: 列の間で線が曲がる場所の最小の幅 / EndW: 数字の右から呼び出し先までの幅 (矢じりと、円の縁へ寄せる曲線)
    #  Slack: 縦の位置を決めるときに、最も高い層より上下へはみ出してよい量 (線を水平にするための遊び。最後に詰める)
    param([string]$Style)
    if ($Style -eq 'Large') {
        return @{
            Style = 'Large'; R = 30.0; Ring = 4.0; ClientR = 20.0; NameSize = 9.0; SubSize = 7.0; InnerSize = 8.5; CountSize = 7.0; ClientSize = 7.0; CallSize = 7.5
            NameMaxW = 170.0; SubMaxW = 190.0; LabelGap = 4.0; Sep = 14.0; DummyHalf = 7.0; DummySep = 8.0; DummyW = 14.0; Slack = 60.0
            PadX = 12.0; PadY = 12.0; PortStep = 8.0; PairStep = 20.0; LaneGap = 6.0; CurveW = 56.0; EndW = 30.0
            DbHalfW = 33.0; DbHalfH = 36.0; DbCap = 7.0; StripW = 130.0; StripH = 5.0; TagH = 16.0
        }
    }
    return @{
        Style = 'Compact'; R = 12.0; Ring = 3.0; ClientR = 12.0; NameSize = 8.0; SubSize = 7.0; InnerSize = 0.0; CountSize = 0.0; ClientSize = 8.0; CallSize = 7.0
        NameMaxW = 220.0; SubMaxW = 280.0; LabelGap = 6.0; Sep = 8.0; DummyHalf = 5.0; DummySep = 4.0; DummyW = 14.0; Slack = 40.0
        PadX = 12.0; PadY = 10.0; PortStep = 6.0; PairStep = 16.0; LaneGap = 5.0; CurveW = 56.0; EndW = 24.0
        DbHalfW = 12.0; DbHalfH = 14.0; DbCap = 4.0; StripW = 150.0; StripH = 4.0; TagH = 0.0
    }
}

function New-XRayMapRun {
    # 図の文字の並び 1 つ。Role: Ink (本文) / Sub (補足) / Status (ノード・エッジの状態の色) / 呼び出し元の役割の Key (その役割の色)
    param([string]$Text, [double]$Size, [bool]$Bold, [string]$Role)
    return [pscustomobject]@{ Text = $Text; Size = $Size; Bold = $Bold; Role = $Role }
}

function New-XRayMapInnerRun {
    # 円の中の 1 行。円の内側の幅 MaxWidth (ピクセル) に収まらないときは、文字を MinSize (pt) まで 0.5 pt ずつ小さくし、
    # それでも収まらなければ末尾を「…」で省略する (全文は円の代替テキストにある)。値の単位 (ms / s) を残すため、省略より先に文字を小さくする
    param([string]$Text, [double]$Size, [bool]$Bold, [string]$Role, [double]$MaxWidth, [double]$MinSize = 6.0)
    $sz = $Size
    while ($sz -gt $MinSize -and (Measure-XRayMapText $Text $sz -Bold:$Bold) -gt $MaxWidth) { $sz = [math]::Max($MinSize, $sz - 0.5) }
    $t = $Text
    if ((Measure-XRayMapText $t $sz -Bold:$Bold) -gt $MaxWidth) { $t = Get-XRayMapFitText $t $sz $MaxWidth -Bold:$Bold }
    return (New-XRayMapRun $t $sz $Bold $Role)
}

# AWS のエンドポイント名 (orderdb@orders-proxy.proxy-xxxx.ap-northeast-1.rds.amazonaws.com) を、見分ける部分と、長く共通する残りに分ける
$script:XRayMapEndpointRx = [regex]::new('^((?:[^@]*@)?[^.@]+)(\..+\.amazonaws\.com(?:\.cn)?)\z', 'IgnoreCase, CultureInvariant')

function New-XRayMapNodeVisual {
    # ノードの形・大きさ・中の文字・名前の行と、ノードが占める範囲 (中心から上 Up / 下 Down、列の幅 ColW) を決める。
    # LaneSpan: 左に積む車線の高さの合計 (DB の円柱はこの高さまで伸ばし、どの矢印も水平に届くようにする)
    param($Node, $P, [double]$LaneSpan = 0.0, [double]$TotalMs = 0.0)
    $compact = $P.Style -eq 'Compact'
    $kind = $Node.Kind
    $caller = $kind -eq 'Client' -or $kind -eq 'Unknown'
    $role = [string]$Node.Role
    $roleLabel = ''; if ($role) { $roleLabel = $script:XRayRoleByKey[$role].Label }
    $shape = 'Circle'; $halfW = $P.R; $halfH = $P.R
    if ($caller) { $halfW = $P.ClientR; $halfH = $P.ClientR }
    elseif ($Node.IsDb) { $shape = 'Cylinder'; $halfW = $P.DbHalfW; $halfH = [math]::Max($P.DbHalfH, $LaneSpan / 2.0 + 2.0) }
    $inner = [System.Collections.Generic.List[object]]::new()
    $lines = [System.Collections.Generic.List[object]]::new()
    if ($caller) {
        if ($kind -eq 'Unknown') {
            $lines.Add(@(New-XRayMapRun '呼び出し元の記録なし' $P.SubSize $true 'Sub'))
            if (-not $compact) { $inner.Add((New-XRayMapRun '?' $P.InnerSize $true 'Sub')) }
        } elseif ($compact) { $lines.Add(@(New-XRayMapRun $roleLabel $P.ClientSize $true $role)) }
        else { $inner.Add((New-XRayMapRun 'Client' $P.ClientSize $true 'Sub')) }
    } else {
        $statusText = ''; if ($Node.Status -ne 'OK') { $statusText = Get-XRayMapStatusText $Node }
        $avg = Get-XRayMapAverage $Node
        $avgText = Format-XRayMapMs $avg; $sumText = $avgText; if ($Node.Count -gt 1) { $sumText = Format-XRayMapMs $Node.TotalMs }
        $name = ConvertTo-CellText $Node.Name -SingleLine
        $tail = ''
        $m = $script:XRayMapEndpointRx.Match($name)
        if ($m.Success) { $name = $m.Groups[1].Value; $tail = $m.Groups[2].Value }
        foreach ($part in (Split-XRayMapText $name $P.NameSize $P.NameMaxW -Bold)) { $lines.Add(@(New-XRayMapRun $part $P.NameSize $true 'Ink')) }
        if ($compact -and $roleLabel) {
            # 小さな円では札の代わりに、名前の後ろへ役割を書く
            $last = $lines.Count - 1
            $lines[$last] = @($lines[$last][0], (New-XRayMapRun ('  ' + $roleLabel) $P.SubSize $true $role))
        }
        if ($tail) { foreach ($part in (Split-XRayMapText $tail $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub')) } }
        $type = ConvertTo-CellText $Node.Type -SingleLine
        $own = Get-XRayMapOwnText $Node
        if (-not $compact) {
            # 中に書ける幅: 枠の内側の直径の 9 割 (文字の行は円の中心より上下にずれるので、楕円の左右が欠ける分を見込む)
            $innerW = 0.9 * 2.0 * ($halfW - $P.Ring)
            $head = $avgText.Replace(' ', '')
            if ($null -eq $avg) { $head = '不明'; if ($Node.Pendings -eq $Node.Count) { $head = '処理中' } }
            elseif ($Node.Count -gt 1) {
                $head = '計' + $sumText.Replace(' ', '')
                if ($Node.TimedCount -lt $Node.Count) { $head += '以上' }
            }
            $inner.Add((New-XRayMapInnerRun $head $P.InnerSize $true 'Ink' $innerW))
            $inner.Add((New-XRayMapInnerRun ('{0} 回' -f $Node.Count) $P.CountSize $false 'Sub' $innerW))
            if ($type) { foreach ($part in (Split-XRayMapText $type $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub')) } }
            # 1 行に入らなければ「(うち DB 接続 …)」を次の行に分ける (数字と単位の間で折り返さない)
            $ownLines = @($own)
            if ($own -and (Measure-XRayMapText $own $P.SubSize) + 12.0 -gt $P.StripW + 12.0) { $ownLines = @($own -replace ' \(', "`n(" -split "`n") }
            foreach ($part in $ownLines) { if ($part) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Ink')) } }
            if ($Node.Count -gt 1 -and $null -ne $avg) {
                $lines.Add(@(New-XRayMapRun ('平均 {0} · 最大 {1}' -f $avgText, (Format-XRayMapMs $Node.MaxMs)) $P.SubSize $false 'Ink'))
            }
            if ($statusText) { foreach ($part in (Split-XRayMapText $statusText $P.SubSize $P.SubMaxW -Bold)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $true 'Status')) } }
        } else {
            # 所要を太字で先に書き、回数・平均・種類・異常の内訳を続ける。1 行に入らない種類は独立した行に折り返す
            $time = '所要不明'; $rest = ''
            if ($null -ne $avg) { $time = $avgText } elseif ($Node.Pendings -eq $Node.Count) { $time = '処理中' }
            if ($Node.Count -gt 1) {
                $rest = ' · {0} 回' -f $Node.Count
                if ($null -ne $avg) {
                    $time = '計 ' + $sumText; if ($Node.TimedCount -lt $Node.Count) { $time += ' 以上' }
                    $rest += ' (平均 {0})' -f $avgText
                }
            }
            $bad = ''; if ($statusText) { $bad = ' · ' + $statusText }
            $fixedW = (Measure-XRayMapText ($time + $bad) $P.SubSize -Bold) + (Measure-XRayMapText $rest $P.SubSize)
            $typeAlone = $false
            if ($type) {
                if ($fixedW + (Measure-XRayMapText (' · ' + $type) $P.SubSize) -le $P.SubMaxW) { $rest += ' · ' + $type } else { $typeAlone = $true }
            }
            $runs = @(New-XRayMapRun $time $P.SubSize $true 'Ink')
            if ($rest) { $runs += New-XRayMapRun $rest $P.SubSize $false 'Sub' }
            if ($bad) { $runs += New-XRayMapRun $bad $P.SubSize $true 'Status' }
            $lines.Add($runs)
            if ($typeAlone) { foreach ($part in (Split-XRayMapText $type $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub')) } }
            if ($own) { foreach ($part in (Split-XRayMapText $own $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Ink')) } }
        }
    }
    $labelW = 0.0; $textH = 0.0
    foreach ($ln in $lines) {
        $w = 0.0; $h = 0.0
        foreach ($run in $ln) {
            $w += Measure-XRayMapText $run.Text $run.Size -Bold:$run.Bold
            $lh = $run.Size * 4.0 / 3.0 * 1.7   # Get-XRayMapLineHeight と同じ計算
            if ($lh -gt $h) { $h = $lh }
        }
        if ($w -gt $labelW) { $labelW = $w }
        $textH += $h
    }
    if ($lines.Count -gt 0) { $labelW = Get-XRayMapTextBoxWidth $labelW; $textH = [math]::Ceiling($textH + 2.0) }
    # 時間の帯は名前の枠の下に続ける (名前の枠の高さ LabelH に含める)
    $strip = -not $caller -and $TotalMs -gt 0 -and ($Node.TimedCount -gt 0 -or $Node.Pendings -gt 0)
    $labelH = $textH
    if ($strip) { $labelH = $textH + $P.StripH + 4.0; if ($labelW -lt $P.StripW) { $labelW = $P.StripW } }
    # 役割の札 (大きな円だけ。円の上に置く)
    $tag = $null
    if (-not $compact -and $roleLabel) { $tag = [pscustomobject]@{ Text = $roleLabel; Role = $role; X = 0.0; Y = 0.0; Width = [math]::Ceiling((Measure-XRayMapText $roleLabel 7.0 -Bold) + 16.0); Height = $P.TagH } }
    $lane = $LaneSpan / 2.0
    if ($compact) {
        $up = [math]::Max([math]::Max($halfH, $labelH / 2.0), $lane) + 1.0; $down = $up
        $colW = 2 * $halfW
        if ($lines.Count -gt 0) { $colW = 2 * $halfW + $P.LabelGap + $labelW }
    } else {
        $up = $halfH + 2.0
        if ($null -ne $tag) { $up += $tag.Height + 3.0 }
        $down = $halfH + 2.0
        if ($lines.Count -gt 0) { $down = $halfH + $P.LabelGap + $labelH + 2.0 }
        if ($lane -gt $up) { $up = $lane }
        if ($lane -gt $down) { $down = $lane }
        $colW = [math]::Max(2 * $halfW, $labelW)
        if ($null -ne $tag -and $tag.Width -gt $colW) { $colW = $tag.Width }
    }
    return [pscustomobject]@{
        Node = $Node; Description = (Get-XRayMapNodeDescription $Node); Shape = $shape; R = $halfW; HalfH = $halfH; Cap = $P.DbCap; Ring = $P.Ring
        Inner = $inner.ToArray(); Lines = $lines.ToArray(); Tag = $tag
        LabelW = $labelW; LabelH = $labelH; TextH = $textH; Up = $up; Down = $down; ColW = $colW
        X = 0.0; Y = 0.0; LabelX = 0.0; LabelY = 0.0; EndScale = 1.0; Strip = $strip; StripX = 0.0; StripY = 0.0; StripParts = $null
    }
}

function New-XRayMapEdgeLabel {
    # 矢印に付ける数字 (呼び出し側から見た回数と所要)。戻り値: @{ Title; Text; Status; Width; Height } / $null (書かない)
    #  - DB への矢印: 必ず書く。1 行目 (Title) に「フロント → DB」、2 行目に回数・所要の合計と平均。
    #    同じ役割の複数のサービスが同じ DB を呼ぶとき (Named) は「バック (stock-api) → DB」とサービス名も書く (線をたどらなくても分かるように)
    #  - それ以外: 呼び出し先の円と同じ値になる矢印には書かない。呼び出し側の時間が呼び出し先の所要と違うとき (差は通信など) と、
    #    状態が違うとき (呼び出し側だけが時間切れで失敗したなど)、複数の呼び出し元から呼ばれる円への矢印にだけ書く
    param($Edge, $From, $To, [int]$InDegree, $P, [bool]$Named)
    $status = ''; if ($Edge.Status -ne 'OK') { $status = Get-XRayMapStatusText $Edge -NoTotal }
    if ($To.IsDb) {
        $size = $P.CallSize
        $title = Get-XRayMapAccessTitle $Edge.Access $From
        if ($Named -and $From.Kind -eq 'Service') { $title = $title.Replace(' → DB', (' ({0}) → DB' -f (Get-XRayMapFitText $From.Name $size 130.0 -Bold))) }
        $text = Get-XRayMapStatsText $Edge -AlwaysCount
        $w = Measure-XRayMapText $text $size
        if ($status) { $w += Measure-XRayMapText (' · ' + $status) $size -Bold }
        $w = [math]::Max($w, (Measure-XRayMapText $title $size -Bold))
        return [pscustomobject]@{ Title = $title; Text = $text; Status = $status; Size = $size; Width = [math]::Ceiling($w * 1.04 + 16.0); Height = [math]::Ceiling(2 * (Get-XRayMapLineHeight $size) + 4.0) }
    }
    $sameState = $Edge.Faults -eq $To.Faults -and $Edge.Errors -eq $To.Errors -and $Edge.Throttles -eq $To.Throttles -and $Edge.Pendings -eq $To.Pendings
    $same = $sameState -and $Edge.Count -eq $To.Count -and (Format-XRayMapMs $Edge.TotalMs) -eq (Format-XRayMapMs $To.TotalMs) -and $Edge.TimedCount -eq $To.TimedCount
    if ($InDegree -lt 2 -and $same) { return $null }
    if ($InDegree -lt 2 -and $sameState) { $status = '' }
    if ($InDegree -lt 2 -and $Edge.Count -eq 1) { $text = '呼び出し側 ' + (Get-XRayMapStatsText $Edge) } else { $text = Get-XRayMapStatsText $Edge -AlwaysCount }
    $w = Measure-XRayMapText $text 7.0
    if ($status) { $w += Measure-XRayMapText (' · ' + $status) 7.0 -Bold }
    return [pscustomobject]@{ Title = ''; Text = $text; Status = $status; Size = 7.0; Width = [math]::Ceiling($w * 1.04 + 8.0); Height = [math]::Ceiling((Get-XRayMapLineHeight 7.0)) }
}

function Set-XRayMapLayerOrder {
    # 層の並びを、隣の層 (Nb: 前の層または次の層のつながり) の位置の平均 (重心) の順にする。
    # 隣のないノードは今の位置を保つ。同じ値は今の並びを保つ (結果を決定的にする)。
    param($Ids, $Nb, [int[]]$Pos)
    $k = $Ids.Count
    if ($k -le 1) { return }
    $arr = $Ids.ToArray()
    $keys = [object[]]::new($k)
    for ($i = 0; $i -lt $k; $i++) {
        $v = $arr[$i]
        $key = [double]$Pos[$v]
        if ($Nb[$v].Count -gt 0) {
            $s = 0.0
            foreach ($w in $Nb[$v]) { $s += $Pos[$w] }
            $key = $s / $Nb[$v].Count
        }
        $keys[$i] = [System.Tuple[double, int]]::new($key, $Pos[$v])
    }
    [Array]::Sort($keys, $arr)
    $Ids.Clear(); $Ids.AddRange([int[]]$arr)
    for ($i = 0; $i -lt $k; $i++) { $Pos[$arr[$i]] = $i }
}

function Set-XRayMapLayerY {
    # 層の中の並び順を保ったまま、各頂点の縦位置 Y を希望の位置 Desired に近づける。
    # 隣どうしの間隔 (下の広がり + 間隔 + 上の広がり) と図の上下 (Top / Bottom) を守る、重み付きの二乗誤差が最小の位置
    # (間隔の分をずらすと単調回帰になる。プール隣接違反アルゴリズムで解き、上下の範囲で切り詰める)。
    # ノードの重みを通過点より大きくし、ぶつかるときは長い線の側が譲る (サービスの連なりが波打たない)
    param([int[]]$Ids, [double[]]$Desired, [double[]]$Up, [double[]]$Down, [bool[]]$IsDummy, [double]$Sep, [double]$DummySep, [double]$Top, [double]$Bottom, [double[]]$Y)
    if ($script:XlsxSerializerReady) {
        [XRayTool.MapLayoutHelper]::SetLayerY($Ids, $Desired, $Up, $Down, $IsDummy, $Sep, $DummySep, $Top, $Bottom, $Y)
        return
    }
    $k = $Ids.Count
    if ($k -eq 0) { return }
    $G = [double[]]::new($k)
    for ($i = 1; $i -lt $k; $i++) {
        $a = $Ids[$i - 1]; $b = $Ids[$i]
        $s = $Sep; if ($IsDummy[$a] -or $IsDummy[$b]) { $s = $DummySep }
        $G[$i] = $G[$i - 1] + $Down[$a] + $s + $Up[$b]
    }
    # ブロックごとの 個数 / 重みの合計 / 重み付きの平均
    $size = [int[]]::new($k); $weight = [double[]]::new($k); $mean = [double[]]::new($k); $nb = 0
    for ($i = 0; $i -lt $k; $i++) {
        $size[$nb] = 1; $mean[$nb] = $Desired[$i] - $G[$i]
        $weight[$nb] = 20.0; if ($IsDummy[$Ids[$i]]) { $weight[$nb] = 1.0 }
        $nb++
        while ($nb -gt 1 -and $mean[$nb - 2] -gt $mean[$nb - 1]) {
            $w = $weight[$nb - 2] + $weight[$nb - 1]
            $mean[$nb - 2] = ($mean[$nb - 2] * $weight[$nb - 2] + $mean[$nb - 1] * $weight[$nb - 1]) / $w
            $weight[$nb - 2] = $w; $size[$nb - 2] += $size[$nb - 1]; $nb--
        }
    }
    $minQ = $Top + $Up[$Ids[0]]
    $maxQ = $Bottom - $Down[$Ids[$k - 1]] - $G[$k - 1]
    if ($maxQ -lt $minQ) { $maxQ = $minQ }
    $i = 0
    for ($b = 0; $b -lt $nb; $b++) {
        $q = $mean[$b]
        if ($q -lt $minQ) { $q = $minQ } elseif ($q -gt $maxQ) { $q = $maxQ }
        for ($j = 0; $j -lt $size[$b]; $j++) { $Y[$Ids[$i]] = $q + $G[$i]; $i++ }
    }
}

function Set-XRayMapLongLines {
    # 2 つ以上の通過点が続く長い線を、通れるなら 1 つの高さにそろえる (層ごとに 1 段ずつ折れないように)。
    # それぞれの通過点が動ける範囲 (層の中の上下の隣との間) の共通部分のうち、今の高さの平均に最も近い位置にする
    param($Chains, $Order, [int[]]$Pos, $Layer, [bool[]]$IsDummy, [double[]]$Up, [double[]]$Down, $P, [double[]]$Y)
    foreach ($ch in $Chains) {
        $count = $ch.Ids.Count - 2
        if ($count -lt 2) { continue }
        $low = [double]::MinValue; $high = [double]::MaxValue; $sum = 0.0
        for ($i = 1; $i -le $count; $i++) {
            $v = $ch.Ids[$i]; $ids = $Order[$Layer[$v]]; $at = $Pos[$v]
            if ($at -gt 0) { $a = $ids[$at - 1]; $edge = $Y[$a] + $Down[$a] + $P.DummySep + $Up[$v]; if ($edge -gt $low) { $low = $edge } }
            if ($at -lt $ids.Count - 1) { $a = $ids[$at + 1]; $edge = $Y[$a] - $Up[$a] - $P.DummySep - $Down[$v]; if ($edge -lt $high) { $high = $edge } }
            $sum += $Y[$v]
        }
        if ($low -gt $high) { continue }
        $level = [math]::Max($low, [math]::Min($high, $sum / $count))
        for ($i = 1; $i -le $count; $i++) { $Y[$ch.Ids[$i]] = $level }
    }
}

function Move-XRayMapVertices {
    # 各層の頂点を、つながる相手の高さの平均に近づける (掃引)。Directions の順に、1: 前の層に合わせる / -1: 次の層に合わせる / 0: 両方。
    # 高さは頂点の中心ではなく、その線の車線の高さで比べる (数字の付いた矢印も水平に近づく)。
    # ノードは隣のノードに合わせ、通過点 (長い線) は気にしない (呼び出しの連なりをまっすぐ保ち、長い線の側を曲げる)。
    # 隣が通過点だけのノード (長い線でだけつながる) と通過点自身は、線の前後に同じ重さで合わせる (長い線をまっすぐにする)。
    # Y (頂点の高さ) を書き換える
    param([int[]]$Directions, $Order, $Pred, $Succ, $SuccLane, $LaneOff, [bool[]]$IsDummy, [double[]]$Up, [double[]]$Down, $P, [double]$Top, [double]$Bottom, [double[]]$Y)
    $nLayers = $Order.Count
    foreach ($dir in $Directions) {
        for ($step = 0; $step -lt $nLayers; $step++) {
            $l = $step; if ($dir -lt 0) { $l = $nLayers - 1 - $step }
            $ids = $Order[$l]
            $k = $ids.Count
            $desired = [double[]]::new($k)
            for ($i = 0; $i -lt $k; $i++) {
                $v = $ids[$i]
                $free = $IsDummy[$v]
                $s = 0.0; $c = 0
                if ($dir -ge 0) {
                    $list = $Pred[$v]; $offs = $LaneOff[$v]; $hasReal = $false
                    if (-not $free) { foreach ($w in $list) { if (-not $IsDummy[$w]) { $hasReal = $true; break } } }
                    for ($j = 0; $j -lt $list.Count; $j++) {
                        $w = $list[$j]
                        if ($hasReal -and $IsDummy[$w]) { continue }
                        $s += $Y[$w] - $offs[$j]; $c++
                    }
                }
                if ($dir -le 0) {
                    $list = $Succ[$v]; $at = $SuccLane[$v]; $hasReal = $false
                    if (-not $free) { foreach ($w in $list) { if (-not $IsDummy[$w]) { $hasReal = $true; break } } }
                    for ($j = 0; $j -lt $list.Count; $j++) {
                        $w = $list[$j]
                        if ($hasReal -and $IsDummy[$w]) { continue }
                        $s += $Y[$w] + $LaneOff[$w][$at[$j]]; $c++
                    }
                }
                if ($c -gt 0) { $desired[$i] = $s / $c } else { $desired[$i] = $Y[$v] }
            }
            if ($k -eq 1) {
                # 1 つだけの層は、上下の範囲に収めるだけでよい
                $v = $ids[0]; $at = $desired[0]; $max = [math]::Max($Top + $Up[$v], $Bottom - $Down[$v])
                if ($at -gt $max) { $at = $max }; if ($at -lt $Top + $Up[$v]) { $at = $Top + $Up[$v] }
                $Y[$v] = $at
            } else { Set-XRayMapLayerY -Ids $ids.ToArray() -Desired $desired -Up $Up -Down $Down -IsDummy $IsDummy -Sep $P.Sep -DummySep $P.DummySep -Top $Top -Bottom $Bottom -Y $Y }
        }
    }
}

function Get-XRayMapPortOffsets {
    # ノードの右側に並べる接続点の縦の位置 (ノードの中心からのずれ。ピクセル)。Partners: 並べた順の線の相手 (頂点の番号)、
    # Desired: それぞれの線が水平に出られる位置 (相手の車線の高さ - ノードの中心)。
    # 間隔 (同じ相手との 2 本 = 往復の呼び出しは PairStep、それ以外は Step) と範囲 (± MaxHalf) を守りながら、希望の位置に最も近づける
    # (まっすぐ進める線は一直線になり、上下の相手へ向かう線はその方向へ寄る)。並べた幅が範囲を超えるときは、間隔の比を保って縮める
    param([int[]]$Partners, [double[]]$Desired, [double]$Step, [double]$PairStep, [double]$MaxHalf = [double]::MaxValue)
    if ($script:XlsxSerializerReady) { return , [XRayTool.MapLayoutHelper]::GetPortOffsets($Partners, $Desired, $Step, $PairStep, $MaxHalf) }
    $k = $Partners.Count
    $at = [double[]]::new($k)
    for ($j = 1; $j -lt $k; $j++) {
        $gapY = $Step
        if ($Partners[$j] -eq $Partners[$j - 1]) { $gapY = $PairStep }
        $at[$j] = $at[$j - 1] + $gapY
    }
    if ($k -eq 0) { return , $at }
    $span = $at[$k - 1]
    if ($span -gt 2.0 * $MaxHalf) {
        $scale = 2.0 * [math]::Max(0.0, $MaxHalf) / $span
        for ($j = 0; $j -lt $k; $j++) { $at[$j] = $at[$j] * $scale }
        $span = $at[$k - 1]
    }
    # 間隔の分をずらすと単調回帰になる (Set-XRayMapLayerY と同じ解き方)
    $sum = [double[]]::new($k); $cnt = [int[]]::new($k); $mean = [double[]]::new($k); $nb = 0
    for ($j = 0; $j -lt $k; $j++) {
        $want = [math]::Max( - $MaxHalf, [math]::Min($MaxHalf, $Desired[$j])) - $at[$j]
        $sum[$nb] = $want; $cnt[$nb] = 1; $mean[$nb] = $want; $nb++
        while ($nb -gt 1 -and $mean[$nb - 2] -gt $mean[$nb - 1]) {
            $sum[$nb - 2] += $sum[$nb - 1]; $cnt[$nb - 2] += $cnt[$nb - 1]; $mean[$nb - 2] = $sum[$nb - 2] / $cnt[$nb - 2]; $nb--
        }
    }
    $j = 0
    for ($b = 0; $b -lt $nb; $b++) {
        $base = [math]::Max( - $MaxHalf, [math]::Min($MaxHalf - $span, $mean[$b]))
        for ($m = 0; $m -lt $cnt[$b]; $m++) { $at[$j] += $base; $j++ }
    }
    return , $at
}

function Get-XRayMapCrossings {
    # 隣り合う層の間で交差する線分の組の数。上の層の並びの順に線分をたどり、それまでの線分のうち下の層の位置がより下にあるものを数える
    # (転倒数。フェニック木で O(線分の数 × log(層の大きさ))。端点を共有する線分は交差と数えない)
    param($Order, $Succ, [int[]]$Pos)
    $total = 0
    for ($l = 0; $l -lt $Order.Count - 1; $l++) {
        $size = $Order[$l + 1].Count
        # 片側が 1 点なら全ての線が端点を共有し、交差しない。
        if ($Order[$l].Count -le 1 -or $size -le 1) { continue }
        $tree = [int[]]::new($size + 1); $seen = 0
        foreach ($u in $Order[$l]) {
            foreach ($w in $Succ[$u]) {
                $upTo = 0; $i = $Pos[$w] + 1
                while ($i -gt 0) { $upTo += $tree[$i]; $i -= $i -band ( - $i) }
                $total += $seen - $upTo
            }
            foreach ($w in $Succ[$u]) {
                $i = $Pos[$w] + 1
                while ($i -le $size) { $tree[$i]++; $i += $i -band ( - $i) }
                $seen++
            }
        }
    }
    return $total
}

function Switch-XRayMapNeighbors {
    # 層の中の隣どうしを、交差が減るなら入れ替える (重心の並べ替えで残った交差を減らす)。戻り値: 減らした交差の数
    param($Order, $Pred, $Succ, [int[]]$Pos)
    $gain = 0
    foreach ($ids in $Order) {
        for ($i = 0; $i -lt $ids.Count - 1; $i++) {
            $v = $ids[$i]; $w = $ids[$i + 1]
            $diff = 0
            foreach ($nb in @($Pred, $Succ)) {
                foreach ($a in $nb[$v]) {
                    $pa = $Pos[$a]
                    foreach ($b in $nb[$w]) { if ($pa -gt $Pos[$b]) { $diff++ } elseif ($pa -lt $Pos[$b]) { $diff-- } }
                }
            }
            if ($diff -gt 0) { $ids[$i] = $w; $ids[$i + 1] = $v; $Pos[$w] = $i; $Pos[$v] = $i + 1; $gain += $diff }
        }
    }
    return $gain
}

function Get-XRayMapStripRuns {
    # 時間の区間 @(開始, 終了) (エポック秒。終了が無ければトレースの終わりまで) を、幅 Width (px) の帯の上で塗る範囲 @(左, 右, 左, 右, …) にする。
    # 短い区間も 1.5 px は塗り、重なり・隙間が 1 px 未満の区間はまとめる (何百回の呼び出しでも範囲の数は帯の幅までに収まる)
    param($Spans, [double]$Start, [double]$TotalMs, [double]$Width)
    if ($script:XlsxSerializerReady -and $Spans -is [System.Collections.IList]) {
        return , [XRayTool.MapLayoutHelper]::GetStripRuns($Spans, $Start, $TotalMs, $Width)
    }
    $lo = [double[]]::new($Spans.Count); $hi = [double[]]::new($Spans.Count); $m = 0
    $scale = $Width * 1000.0 / $TotalMs
    foreach ($sp in $Spans) {
        $s = $sp[0]; $e = $sp[1]
        if ($null -eq $s -or ($null -ne $e -and $e -lt $s)) { continue }
        $x0 = ($s - $Start) * $scale
        $x1 = $Width; if ($null -ne $e) { $x1 = ($e - $Start) * $scale }
        if ($x0 -lt 0) { $x0 = 0.0 }
        if ($x1 -lt $x0 + 1.5) { $x1 = $x0 + 1.5 }
        if ($x1 -gt $Width) { $x1 = $Width; if ($x0 -gt $x1 - 1.5) { $x0 = $x1 - 1.5 } }
        $lo[$m] = $x0; $hi[$m] = $x1; $m++
    }
    if ($m -gt 1) { [Array]::Sort($lo, $hi, 0, $m) }
    $runs = [System.Collections.Generic.List[double]]::new()
    for ($i = 0; $i -lt $m; $i++) {
        $last = $runs.Count - 1
        if ($last -gt 0 -and $lo[$i] -lt $runs[$last] + 1.0) { if ($hi[$i] -gt $runs[$last]) { $runs[$last] = $hi[$i] } }
        else { $runs.Add($lo[$i]); $runs.Add($hi[$i]) }
    }
    return , $runs.ToArray()
}

function Get-XRayTraceMapLayout {
    # 図の配置 (ピクセル。図の左上が 0,0)。コンソールと同じく左から右へ呼び出しの順に並べる。
    # 1 層 LargeRows 個までなら大きな円 (名前は円の下)。それより多ければ小さな円 (名前は円の右) で全ノードを縦に並べる。
    # 戻り値: @{ Graph (図に描くグラフ。ノードに Layer / Position / X / Y); Style; Width; Height; Nodes (円・名前の位置); Paths (線); Branches (分岐の縦線); EdgeLabels }
    param($Graph, [int]$LargeRows = 3)
    if ($LargeRows -lt 1) { $LargeRows = 1 }
    $g = Copy-XRayTraceMapGraph $Graph
    $g.Layers = Set-XRayTraceMapLayers $g
    $maxCount = 0
    foreach ($ly in $g.Layers) { if ($ly.Count -gt $maxCount) { $maxCount = $ly.Count } }
    $styleName = 'Large'
    if ($maxCount -gt $LargeRows) { $styleName = 'Compact' }
    $P = Get-XRayMapStyle $styleName
    $compact = $styleName -eq 'Compact'
    $nodes = $g.Nodes; $edges = $g.Edges
    $n = $nodes.Count
    $nLayers = $g.Layers.Count
    $layout = [pscustomobject]@{
        Graph = $g; Layers = $g.Layers; Style = $styleName; Params = $P; Width = 200.0; Height = 2 * $P.PadY + 2 * $P.R
        Nodes = [object[]]@()
        Branches = [System.Collections.Generic.List[object]]::new()
        Paths = [System.Collections.Generic.List[object]]::new(); EdgeLabels = [System.Collections.Generic.List[object]]::new()
    }
    if ($n -eq 0) { return $layout }

    # ---- 頂点と線の連なり: 2 層以上をまたぐエッジは間の層に通過点 (ダミー) を置く。戻りエッジは向きを逆にして同じように通す (描くときに元の向きへ戻す)。
    # 頂点の番号はノードが 0〜n-1、通過点が n 以降。vPred[v] の並びが、頂点 v の左の車線の番号になる (vSuccLane: 次の頂点の側の車線の番号)
    $vLayer = [System.Collections.Generic.List[int]]::new()
    $vPred = [System.Collections.Generic.List[object]]::new(); $vSucc = [System.Collections.Generic.List[object]]::new(); $vSuccLane = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $n; $i++) {
        $vLayer.Add([int]$nodes[$i].Layer)
        $vPred.Add([System.Collections.Generic.List[int]]::new()); $vSucc.Add([System.Collections.Generic.List[int]]::new()); $vSuccLane.Add([System.Collections.Generic.List[int]]::new())
    }
    $inDeg = [int[]]::new($n)
    $sameRole = @{}   # DB と役割の組 → その役割で呼んでいるサービスの数
    foreach ($e in $edges) { $inDeg[$e.To]++; if ($e.Access) { $sameRole[[string]$e.To + $e.Access] = 1 + $sameRole[[string]$e.To + $e.Access] } }
    $chains = [System.Collections.Generic.List[object]]::new()
    $laneH = [object[]]::new($n); $laneSpan = [double[]]::new($n); $rightOf = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $laneH[$i] = [System.Collections.Generic.List[double]]::new(); $rightOf[$i] = [System.Collections.Generic.List[int]]::new() }
    foreach ($e in $edges) {
        if ($e.From -eq $e.To) { continue }
        $a = [int]$e.From; $b = [int]$e.To; $rev = $false
        if ($nodes[$b].Layer -lt $nodes[$a].Layer) { $a = [int]$e.To; $b = [int]$e.From; $rev = $true }
        $ids = [System.Collections.Generic.List[int]]::new(); $ids.Add($a)
        $prev = $a
        for ($l = $nodes[$a].Layer + 1; $l -lt $nodes[$b].Layer; $l++) {
            $d = $vLayer.Count
            $vLayer.Add($l)
            $vPred.Add([System.Collections.Generic.List[int]]::new()); $vSucc.Add([System.Collections.Generic.List[int]]::new()); $vSuccLane.Add([System.Collections.Generic.List[int]]::new())
            $vSucc[$prev].Add($d); $vSuccLane[$prev].Add(0); $vPred[$d].Add($prev)
            $ids.Add($d); $prev = $d
        }
        # 車線の高さ: 数字があればその高さ + 間隔、無ければ線の間隔だけ
        $label = New-XRayMapEdgeLabel $e $nodes[$e.From] $nodes[$e.To] $inDeg[$e.To] $P ($sameRole[[string]$e.To + $e.Access] -gt 1)
        $h = $P.PortStep + 2.0; if ($null -ne $label) { $h = $label.Height + $P.LaneGap }
        $lane = $vPred[$b].Count
        $vSucc[$prev].Add($b); $vSuccLane[$prev].Add($lane); $vPred[$b].Add($prev)
        $laneH[$b].Add($h); $laneSpan[$b] += $h
        $ids.Add($b)
        $rightOf[$a].Add($chains.Count)
        $chains.Add([pscustomobject]@{ Edge = $e; Ids = $ids.ToArray(); Reversed = $rev; Label = $label; Lane = $lane })
    }
    $vn = $vLayer.Count
    $isDummy = [bool[]]::new($vn)
    for ($v = $n; $v -lt $vn; $v++) { $isDummy[$v] = $true }

    # ---- ノードの見た目 (円・円柱の大きさ、名前の行、占める範囲)
    $vis = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $vis[$i] = New-XRayMapNodeVisual $nodes[$i] $P $laneSpan[$i] $g.TotalMs }

    # ---- 層の中の並び: ノードは層の出現順、ダミーはその後ろから始め、重心で上下に並べ替えて交差の最も少ない並びを使う。残った交差は隣どうしの入れ替えで減らす
    $order = [object[]]::new($nLayers)
    for ($l = 0; $l -lt $nLayers; $l++) { $order[$l] = [System.Collections.Generic.List[int]]::new() }
    foreach ($ly in $g.Layers) { foreach ($gn in $ly) { $order[$gn.Layer].Add([int]$gn.Index) } }
    for ($v = $n; $v -lt $vn; $v++) { $order[$vLayer[$v]].Add($v) }
    $pos = [int[]]::new($vn)
    for ($l = 0; $l -lt $nLayers; $l++) { for ($i = 0; $i -lt $order[$l].Count; $i++) { $pos[$order[$l][$i]] = $i } }
    $saveOrder = {
        $snap = [object[]]::new($nLayers)
        for ($l = 0; $l -lt $nLayers; $l++) { $snap[$l] = $order[$l].ToArray() }
        return , $snap
    }
    for ($l = 1; $l -lt $nLayers; $l++) { Set-XRayMapLayerOrder $order[$l] $vPred $pos }
    $best = & $saveOrder
    $bestCross = Get-XRayMapCrossings $order $vSucc $pos
    for ($it = 0; $it -lt 7 -and $bestCross -gt 0; $it++) {
        if ($it % 2 -eq 0) { for ($l = $nLayers - 2; $l -ge 0; $l--) { Set-XRayMapLayerOrder $order[$l] $vSucc $pos } }
        else { for ($l = 1; $l -lt $nLayers; $l++) { Set-XRayMapLayerOrder $order[$l] $vPred $pos } }
        $c = Get-XRayMapCrossings $order $vSucc $pos
        if ($c -lt $bestCross) { $bestCross = $c; $best = & $saveOrder }
    }
    for ($l = 0; $l -lt $nLayers; $l++) {
        $order[$l].Clear(); $order[$l].AddRange([int[]]$best[$l])
        for ($i = 0; $i -lt $order[$l].Count; $i++) { $pos[$order[$l][$i]] = $i }
    }
    for ($it = 0; $it -lt 6 -and $bestCross -gt 0; $it++) {
        $gain = Switch-XRayMapNeighbors $order $vPred $vSucc $pos
        if ($gain -le 0) { break }
        $bestCross -= $gain
    }

    # ---- 右側の接続点: 小さな円では名前の右端から線を出す。6 本以上に分かれるときは縦線 (分岐) を引き、そこから各宛先の高さへ水平に伸ばす
    # (DB への矢印は、役割の色の別の縦線に分ける)。
    # それより少なければ、接続点を並べた幅がノードの帯 (Up / Down) に収まるよう先に帯を広げる (線が同じ列の他の名前や円を横切らない)。
    # 並べる順は縦の位置が決まってから決めるが、同じ相手の 2 本は必ず隣り合うので、並べた幅は順序によらない
    $useBus = [bool[]]::new($n)
    if ($compact) {
        for ($i = 0; $i -lt $n; $i++) {
            $k = $rightOf[$i].Count
            if ($k -le 1) { continue }
            $reversed = $false
            $partners = [int[]]::new($k)
            for ($j = 0; $j -lt $k; $j++) { $ch = $chains[$rightOf[$i][$j]]; $partners[$j] = $ch.Ids[1]; if ($ch.Reversed) { $reversed = $true } }
            if ($k -ge 6 -and -not $reversed) { $useBus[$i] = $true; continue }
            [Array]::Sort($partners)
            $offs = Get-XRayMapPortOffsets $partners ([double[]]::new($k)) $P.PortStep $P.PairStep
            $need = ($offs[$k - 1] - $offs[0]) / 2.0 + 2.0   # 並べた幅の半分 + 線の太さの分の余白
            if ($need -gt $vis[$i].Up) { $vis[$i].Up = $need; $vis[$i].Down = $need }
        }
    }

    # ---- 縦の位置: 各層を積み上げた高さの最大を図の高さにし、つながる相手の位置の平均に近づける (上下の掃引を繰り返す)
    $up = [double[]]::new($vn); $dn = [double[]]::new($vn)
    for ($v = 0; $v -lt $vn; $v++) {
        if ($v -lt $n) { $up[$v] = $vis[$v].Up; $dn[$v] = $vis[$v].Down } else { $up[$v] = $P.DummyHalf; $dn[$v] = $P.DummyHalf }
    }
    $extent = [double[]]::new($nLayers)
    $content = 0.0
    for ($l = 0; $l -lt $nLayers; $l++) {
        $ids = $order[$l]
        $ext = 0.0
        for ($i = 0; $i -lt $ids.Count; $i++) {
            $ext += $up[$ids[$i]] + $dn[$ids[$i]]
            if ($i -gt 0) { if ($isDummy[$ids[$i]] -or $isDummy[$ids[$i - 1]]) { $ext += $P.DummySep } else { $ext += $P.Sep } }
        }
        $extent[$l] = $ext
        if ($ext -gt $content) { $content = $ext }
    }
    $top = $P.PadY - $P.Slack; $bottom = $P.PadY + $content + $P.Slack
    $Y = [double[]]::new($vn)
    for ($l = 0; $l -lt $nLayers; $l++) {
        $ids = $order[$l].ToArray()
        $yy = $P.PadY + ($content - $extent[$l]) / 2.0
        for ($i = 0; $i -lt $ids.Count; $i++) {
            if ($i -gt 0) { if ($isDummy[$ids[$i]] -or $isDummy[$ids[$i - 1]]) { $yy += $P.DummySep } else { $yy += $P.Sep } }
            $yy += $up[$ids[$i]]
            $Y[$ids[$i]] = $yy
            $yy += $dn[$ids[$i]]
        }
    }
    # 車線の縦の位置 (呼び出し先の中心からのずれ): 相手の高さの順に上から積む (同じ相手の 2 本はエッジの順)
    $laneOff = [object[]]::new($vn)
    for ($v = 0; $v -lt $vn; $v++) { $laneOff[$v] = [double[]]::new($vPred[$v].Count) }
    $setLanes = {
        for ($i = 0; $i -lt $n; $i++) {
            $k = $vPred[$i].Count
            if ($k -le 1) { continue }
            $keys = [object[]]::new($k); $idx = [int[]]::new($k)
            for ($j = 0; $j -lt $k; $j++) { $keys[$j] = [System.Tuple[double, int]]::new($Y[$vPred[$i][$j]], $j); $idx[$j] = $j }
            [Array]::Sort($keys, $idx)
            $at = - $laneSpan[$i] / 2.0
            foreach ($j in $idx) { $h = $laneH[$i][$j]; $laneOff[$i][$j] = $at + $h / 2.0; $at += $h }
        }
    }
    $sweep = @{ Order = $order; Pred = $vPred; Succ = $vSucc; SuccLane = $vSuccLane; LaneOff = $laneOff; IsDummy = $isDummy; Up = $up; Down = $dn; P = $P; Top = $top; Bottom = $bottom; Y = $Y }
    Move-XRayMapVertices -Directions @(-1, 1, -1, 1, -1, 1) @sweep
    & $setLanes
    Move-XRayMapVertices -Directions @(-1, 1, 0) @sweep
    Set-XRayMapLongLines $chains $order $pos $vLayer $isDummy $up $dn $P $Y
    # 使わなかった上下の遊びを詰める (いちばん上のノードを上の余白に合わせる)
    $top = [double]::MaxValue; $bottom = 0.0
    for ($v = 0; $v -lt $vn; $v++) { if ($Y[$v] - $up[$v] -lt $top) { $top = $Y[$v] - $up[$v] } }
    for ($v = 0; $v -lt $vn; $v++) { $Y[$v] += $P.PadY - $top; if ($Y[$v] + $dn[$v] -gt $bottom) { $bottom = $Y[$v] + $dn[$v] } }
    & $setLanes

    # ---- 線の両端の高さ: 左端はノードの右側の接続点 (相手の車線の高さの順に上から並べる)、右端は車線の高さを円の縁に寄せた位置 (円柱は車線のまま水平に届く)
    $cn = $chains.Count
    $startOff = [double[]]::new($cn); $endOff = [double[]]::new($cn)
    for ($i = 0; $i -lt $n; $i++) {
        $k = $rightOf[$i].Count
        if ($k -gt 1 -and -not $useBus[$i]) {
            $keys = [object[]]::new($k); $arr = $rightOf[$i].ToArray()
            for ($j = 0; $j -lt $k; $j++) {
                $ch = $chains[$arr[$j]]; $w = $ch.Ids[1]
                $wy = $Y[$w]; if ($ch.Ids.Count -eq 2) { $wy += $laneOff[$w][$ch.Lane] }
                $keys[$j] = [System.Tuple[double, int]]::new($wy, $arr[$j])
            }
            [Array]::Sort($keys, $arr)
            $partners = [int[]]::new($k); $desired = [double[]]::new($k)
            for ($j = 0; $j -lt $k; $j++) { $partners[$j] = $chains[$arr[$j]].Ids[1]; $desired[$j] = $keys[$j].Item1 - $Y[$i] }
            # 円の縁に置く接続点は円の高さの 65 % の範囲、名前の右端の接続点は (広げた) 帯の内側に並べる。
            # 名前の右端では中央の近くに寄せる (帯の端まで広げると、すぐ上や下のノードから出る線と近づき、どのノードの線か見分けにくい)
            $maxHalf = 0.65 * $vis[$i].R
            if ($compact) {
                $maxHalf = [math]::Min($vis[$i].Up, $vis[$i].Down) - 2.0
                for ($j = 0; $j -lt $k; $j++) { $desired[$j] = [math]::Max(-0.4 * $maxHalf, [math]::Min(0.4 * $maxHalf, $desired[$j])) }
            }
            $offs = Get-XRayMapPortOffsets $partners $desired $P.PortStep $P.PairStep $maxHalf
            for ($j = 0; $j -lt $k; $j++) { $startOff[$arr[$j]] = $offs[$j] }
        }
        $far = 0.0
        foreach ($off in $laneOff[$i]) { if ([math]::Abs($off) -gt $far) { $far = [math]::Abs($off) } }
        if ($vis[$i].Shape -eq 'Circle' -and $far -gt 0.7 * $vis[$i].R) { $vis[$i].EndScale = 0.7 * $vis[$i].R / $far }
    }

    # ---- 列の間の区切り: 縦線の場所 (gBus) → 曲がる場所 (gCurve) → 数字の場所 (gLabel) → 矢印の先 (gEnd)
    $gBus = [int[]]::new($nLayers); $gDy = [double[]]::new($nLayers); $gLabel = [double[]]::new($nLayers); $gEnd = [double[]]::new($nLayers)
    # 縦線の番号 (列の間の左から)。[ノード * 2]: DB 以外、[ノード * 2 + 1]: DB への矢印。使わなければ -1
    $busSlot = [int[]]::new($n * 2)
    for ($i = 0; $i -lt $n; $i++) {
        $busSlot[$i * 2] = -1; $busSlot[$i * 2 + 1] = -1
        if (-not $useBus[$i]) { continue }
        $l = $vLayer[$i]
        foreach ($toDb in 0, 1) {
            foreach ($ci in $rightOf[$i]) { if ([int]$nodes[$chains[$ci].Edge.To].IsDb -eq $toDb) { $busSlot[$i * 2 + $toDb] = $gBus[$l]; $gBus[$l]++; break } }
        }
    }
    for ($ci = 0; $ci -lt $cn; $ci++) {
        $ch = $chains[$ci]; $ids = $ch.Ids; $lastAt = $ids.Count - 1
        $y0 = $Y[$ids[0]] + $startOff[$ci]
        for ($s = 0; $s -lt $lastAt; $s++) {
            $l = $vLayer[$ids[$s]]; $w = $ids[$s + 1]
            $y1 = $Y[$w]; if ($s -eq $lastAt - 1) { $y1 += $laneOff[$w][$ch.Lane] }
            if ($s -gt 0 -or -not $useBus[$ids[0]]) { $dist = [math]::Abs($y1 - $y0); if ($dist -gt $gDy[$l]) { $gDy[$l] = $dist } }
            $y0 = $y1
        }
        $b = $ids[$lastAt]; $l = $vLayer[$b] - 1
        $off = $laneOff[$b][$ch.Lane]
        $endOff[$ci] = $off * $vis[$b].EndScale
        $need = 20.0; if ([math]::Abs($off - $endOff[$ci]) -gt 0.5) { $need = $P.EndW }
        if ($need -gt $gEnd[$l]) { $gEnd[$l] = $need }
        if ($null -ne $ch.Label -and $ch.Label.Width -gt $gLabel[$l]) { $gLabel[$l] = $ch.Label.Width }
    }

    # ---- 横の位置: 列の幅 (名前の幅) と列の間
    $colW = [double[]]::new($nLayers)
    for ($v = 0; $v -lt $vn; $v++) {
        $w = $P.DummyW; if ($v -lt $n) { $w = $vis[$v].ColW }
        if ($w -gt $colW[$vLayer[$v]]) { $colW[$vLayer[$v]] = $w }
    }
    $colLeft = [double[]]::new($nLayers); $colRight = [double[]]::new($nLayers)
    $gapCurve0 = [double[]]::new($nLayers); $gapCurve1 = [double[]]::new($nLayers); $gapLabel1 = [double[]]::new($nLayers)
    $xx = $P.PadX
    for ($l = 0; $l -lt $nLayers; $l++) {
        $colLeft[$l] = $xx; $xx += $colW[$l]; $colRight[$l] = $xx
        if ($l -eq $nLayers - 1) { break }
        if ($gBus[$l] -gt 0) { $xx += 10.0 + 9.0 * $gBus[$l] }
        $gapCurve0[$l] = $xx
        # 上下に大きく動く線ほど、曲がる場所を広く取る (急な傾きで線が詰まって見えないように)
        if ($gDy[$l] -gt 1.0) { $xx += [math]::Min(140.0, [math]::Max($P.CurveW, 34.0 + 0.24 * $gDy[$l])) } else { $xx += 36.0 }
        $gapCurve1[$l] = $xx
        if ($gLabel[$l] -gt 0) { $xx += $gLabel[$l] + 10.0 }
        $gapLabel1[$l] = $xx
        $xx += $gEnd[$l]
    }
    $width = $xx + $P.PadX
    $height = $bottom + $P.PadY
    $traceStart = $g.TraceStart
    for ($i = 0; $i -lt $n; $i++) {
        $vs = $vis[$i]; $l = $vLayer[$i]
        $vx = ($colLeft[$l] + $colRight[$l]) / 2.0; if ($compact) { $vx = $colLeft[$l] + $vs.R }
        $vy = $Y[$i]
        $vs.X = $vx; $vs.Y = $vy
        if ($compact) { $vs.LabelX = $vx + $vs.R + $P.LabelGap; $vs.LabelY = $vy - $vs.LabelH / 2.0; $vs.StripX = $vs.LabelX + 1.0; $vs.StripY = $vs.LabelY + $vs.TextH + 1.0 }
        else { $vs.LabelX = $vx - $vs.LabelW / 2.0; $vs.LabelY = $vy + $vs.HalfH + $P.LabelGap; $vs.StripX = $vx - $P.StripW / 2.0; $vs.StripY = $vs.LabelY + $vs.TextH + 2.0 }
        if ($null -ne $vs.Tag) { $vs.Tag.X = $vx - $vs.Tag.Width / 2.0; $vs.Tag.Y = $vy - $vs.HalfH - 3.0 - $vs.Tag.Height }
        $nodes[$i].X = $vx; $nodes[$i].Y = $vy; $nodes[$i].Position = $pos[$i]
        if (-not $vs.Strip) { continue }
        # 時間の帯: サービスは「処理していた時間 (濃い色)」と「呼び出し先の応答待ち (薄い色)」、DB は呼び出し元の役割ごとの色、それ以外は灰色
        $node = $vs.Node; $stripW = $P.StripW
        $parts = [System.Collections.Generic.List[object]]::new()
        if ($node.Kind -eq 'Service') {
            $parts.Add([pscustomobject]@{ Tone = 'Wait'; Role = $node.Role; Runs = (Get-XRayMapStripRuns $node.Spans $traceStart $g.TotalMs $stripW) })
            if ($node.OwnSpans.Count -gt 0) { $parts.Add([pscustomobject]@{ Tone = 'Fill'; Role = $node.Role; Runs = (Get-XRayMapStripRuns $node.OwnSpans $traceStart $g.TotalMs $stripW) }) }
        } elseif ($node.IsDb) {
            foreach ($rd in $script:XRayRoleDefs) {
                $mine = [System.Collections.Generic.List[object]]::new()
                foreach ($sp in $node.Spans) { if ($null -ne $sp[2] -and $sp[2].Access -eq $rd.Key) { $mine.Add($sp) } }
                if ($mine.Count -gt 0) { $parts.Add([pscustomobject]@{ Tone = 'Fill'; Role = $rd.Key; Runs = (Get-XRayMapStripRuns $mine $traceStart $g.TotalMs $stripW) }) }
            }
        } else { $parts.Add([pscustomobject]@{ Tone = 'Fill'; Role = ''; Runs = (Get-XRayMapStripRuns $node.Spans $traceStart $g.TotalMs $stripW) }) }
        $vs.StripParts = $parts.ToArray()
    }

    # ---- 分岐の縦線 (呼び出し元の名前の右端から水平に出て、宛先の高さの範囲を縦に結ぶ)
    $busX = [double[]]::new($n * 2); $busY = [double[]]::new($n * 2)
    for ($i = 0; $i -lt $n; $i++) {
        if (-not $useBus[$i]) { continue }
        # 縦線が 2 本あるときは、名前の右端から出る線も上下に離す
        $apart = 0.0; if ($busSlot[$i * 2] -ge 0 -and $busSlot[$i * 2 + 1] -ge 0) { $apart = 3.5 }
        foreach ($toDb in 0, 1) { $busX[$i * 2 + $toDb] = $colRight[$vLayer[$i]] + 10.0 + 9.0 * $busSlot[$i * 2 + $toDb]; $busY[$i * 2 + $toDb] = $Y[$i] + $apart * (2 * $toDb - 1) }
        if ($busSlot[$i * 2] -lt 0) { continue }   # DB への矢印だけ: 縦線は矢印の側で描く
        $cx = $busX[$i * 2]; $cy = $busY[$i * 2]
        $y0 = $cy; $y1 = $cy
        foreach ($ci in $rightOf[$i]) {
            $ch = $chains[$ci]; $w = $ch.Ids[1]
            if ($nodes[$ch.Edge.To].IsDb) { continue }
            $wy = $Y[$w]; if ($ch.Ids.Count -eq 2) { $wy += $laneOff[$w][$ch.Lane] }
            if ($wy -lt $y0) { $y0 = $wy }
            if ($wy -gt $y1) { $y1 = $wy }
        }
        $layout.Branches.Add([pscustomobject]@{
            From = $nodes[$i]
            Commands = @(@('M', ($vis[$i].LabelX + $vis[$i].LabelW + 2.0), $cy), @('L', $cx, $cy), @('M', $cx, $y0), @('L', $cx, $y1))
        })
    }

    # ---- 線の経路: 列の中と数字の場所は水平に進み、曲がる場所だけで上下に動く (3 次ベジェ曲線。両端は水平)。
    # 高さの差が 3 px 未満なら曲げずにまっすぐ進み、呼び出し先の縁に少しずれて届かせる (車線と通過点の間隔はそれより広いので、隣の線や数字とは重ならない)。
    # 区間は @('L', x0, y0, x1, y1) / @('C', x0, y0, 制御点 1, 制御点 2, x1, y1)
    for ($ci = 0; $ci -lt $cn; $ci++) {
        $ch = $chains[$ci]; $ids = $ch.Ids; $lastAt = $ids.Count - 1
        $e = $ch.Edge
        $a = $ids[0]; $b = $ids[$lastAt]
        $segs = [System.Collections.Generic.List[object]]::new()
        $va = $vis[$a]
        $cy = $Y[$a] + $startOff[$ci]
        if ($useBus[$a]) {
            # 分岐の縦線から水平に出る。DB への矢印は、呼び出し元からたどれるよう縦線も含めて役割の色で描く
            $w = $ids[1]
            $wy = $Y[$w]; if ($lastAt -eq 1) { $wy += $laneOff[$w][$ch.Lane] }
            $cx = $busX[$a * 2]
            if ($nodes[$b].IsDb) {
                $cx = $busX[$a * 2 + 1]; $cy = $busY[$a * 2 + 1]
                $segs.Add(@('L', ($va.LabelX + $va.LabelW + 2.0), $cy, $cx, $cy))
                if ([math]::Abs($wy - $cy) -gt 0.01) { $segs.Add(@('L', $cx, $cy, $cx, $wy)) }
            }
            $cy = $wy
        } elseif ($compact) { $cx = $va.LabelX + $va.LabelW + 2.0 }
        else { $cx = $va.X + [math]::Sqrt([math]::Max(0.0, $va.R * $va.R - $startOff[$ci] * $startOff[$ci])) + 1.5 }
        for ($s = 0; $s -lt $lastAt; $s++) {
            $l = $vLayer[$ids[$s]]; $w = $ids[$s + 1]
            $wy = $Y[$w]; if ($s -eq $lastAt - 1) { $wy += $laneOff[$w][$ch.Lane] }
            if ([math]::Abs($wy - $cy) -ge 3.0) {
                $x0 = $gapCurve0[$l]; $x1 = $gapCurve1[$l]; $mid = ($x1 - $x0) / 2.0
                if ($x0 - $cx -gt 0.01) { $segs.Add(@('L', $cx, $cy, $x0, $cy)) } else { $x0 = $cx }
                $segs.Add(@('C', $x0, $cy, ($x0 + $mid), $cy, ($x1 - $mid), $wy, $x1, $wy))
                $cx = $x1; $cy = $wy
            }
        }
        $vb = $vis[$b]; $l = $vLayer[$b] - 1
        $laneY = $cy   # 数字を置く高さ (呼び出し先の車線)
        $ey = $Y[$b] + $endOff[$ci]
        if ($vb.Shape -eq 'Cylinder' -or [math]::Abs($ey - $cy) -lt 3.0) { $ey = $cy }
        if ($vb.Shape -eq 'Cylinder') { $ex = $vb.X - $vb.R - 1.5 }
        else { $ex = $vb.X - [math]::Sqrt([math]::Max(0.0, $vb.R * $vb.R - ($ey - $Y[$b]) * ($ey - $Y[$b]))) - 1.5 }
        if ($ey -ne $cy) {
            # 車線から円の縁へ寄せる (数字の右から列の左端まで。列の中では名前に触れない高さを水平に進む)
            $x0 = $gapLabel1[$l]; $x1 = [math]::Min($ex, $colLeft[$l + 1]); $mid = ($x1 - $x0) / 2.0
            if ($x0 - $cx -gt 0.01) { $segs.Add(@('L', $cx, $cy, $x0, $cy)) }
            $segs.Add(@('C', $x0, $cy, ($x0 + $mid), $cy, ($x1 - $mid), $ey, $x1, $ey))
            $cx = $x1; $cy = $ey
        }
        if ($ex - $cx -gt 0.01) { $segs.Add(@('L', $cx, $cy, $ex, $cy)) }
        $cmds = [System.Collections.Generic.List[object]]::new()
        if ($ch.Reversed) {
            # 戻りエッジ: 層の順に組んだ経路を逆にたどる (矢じりを本来の呼び出し先に付ける)
            $sg = $segs[$segs.Count - 1]
            $cmds.Add(@('M', $sg[$sg.Count - 2], $sg[$sg.Count - 1]))
            for ($j = $segs.Count - 1; $j -ge 0; $j--) {
                $sg = $segs[$j]
                if ($sg[0] -eq 'L') { $cmds.Add(@('L', $sg[1], $sg[2])) } else { $cmds.Add(@('C', $sg[5], $sg[6], $sg[3], $sg[4], $sg[1], $sg[2])) }
            }
        } else {
            $cmds.Add(@('M', $segs[0][1], $segs[0][2]))
            foreach ($sg in $segs) { if ($sg[0] -eq 'L') { $cmds.Add(@('L', $sg[3], $sg[4])) } else { $cmds.Add(@('C', $sg[3], $sg[4], $sg[5], $sg[6], $sg[7], $sg[8])) } }
        }
        $layout.Paths.Add([pscustomobject]@{ Edge = $e; From = $nodes[$e.From]; To = $nodes[$e.To]; Commands = $cmds; Status = $e.Status; Reversed = $ch.Reversed })

        # 数字: 車線の上、数字の場所の右端にそろえて置く
        $label = $ch.Label
        if ($null -eq $label) { continue }
        $layout.EdgeLabels.Add([pscustomobject]@{
            X = $gapLabel1[$l] - 4.0 - $label.Width; Y = $laneY - $label.Height / 2.0; Width = $label.Width; Height = $label.Height
            Title = $label.Title; Text = $label.Text; Status = $label.Status; Size = $label.Size; Access = $e.Access; StatusOf = $e.Status; To = $e.To
            Description = ('{0} → {1}' -f $nodes[$e.From].Name, $nodes[$e.To].Name)
        })
    }
    # 同じ DB への数字の枠は幅をそろえる (縦に並ぶ枠の左右の端が一直線になる)
    $widest = @{}
    foreach ($lb in $layout.EdgeLabels) { if ($lb.Title -and $lb.Width -gt [double]$widest[$lb.To]) { $widest[$lb.To] = $lb.Width } }
    foreach ($lb in $layout.EdgeLabels) { if ($lb.Title) { $lb.X -= $widest[$lb.To] - $lb.Width; $lb.Width = $widest[$lb.To] } }

    $layout.Width = [math]::Ceiling([math]::Max(200.0, $width))
    $layout.Height = [math]::Ceiling($height)
    $layout.Nodes = $vis
    return $layout
}

# ---------------------------------------------------------------- 描画
function Get-XRayMapStatusColor {
    # 枠・矢印・文字の状態の色 (状態の定義 XRayStatusDefs の Map。無ければセルの塗りと同じ色。知らない状態は OK の色)
    param([string]$Status, $Theme)
    $sd = Get-XRayStatusDef $Status
    if ($null -eq $sd) { return $Theme.MapOk }
    if ($sd.Map) { return $Theme[$sd.Map] }
    return $Theme.StatusFill[$sd.Key]
}

function Get-XRayMapRunColor {
    param([string]$Role, [string]$Status, $Theme)
    if ($Role -eq 'Ink') { return $Theme.Ink }
    if ($Role -eq 'Status') {
        if ($Status -eq 'OK' -or $Status -eq 'Pending') { return $Theme.Sub }
        return (Get-XRayMapStatusColor $Status $Theme)
    }
    if ($Theme.RoleFill.ContainsKey($Role)) { return $Theme.RoleFill[$Role] }
    return $Theme.Sub
}

function ConvertTo-XRayMapParagraphs {
    # 図の文字の行 (並びの配列) を Add-XlsxShape の Paragraphs にする
    param($Lines, [string]$Status, $Theme)
    $ink = $Theme.Ink; $sub = $Theme.Sub
    $paras = @(foreach ($ln in $Lines) {
            $runs = @(foreach ($r in $ln) {
                    if ($r.Role -eq 'Ink') { $color = $ink } elseif ($r.Role -eq 'Sub') { $color = $sub } else { $color = Get-XRayMapRunColor $r.Role $Status $Theme }
                    @{ Text = $r.Text; Size = $r.Size; Bold = $r.Bold; Color = $color }
                })
            @{ Runs = $runs }
        })
    return , $paras
}

function Get-XRayMapNodeDescription {
    # 円・名前の代替テキスト (図では省く値も含めて書く)
    param($Node)
    if ($Node.Kind -eq 'Client') { return 'Client (トレースの入口への呼び出し元)' }
    if ($Node.Kind -eq 'Unknown') { return '呼び出し元の記録なし (親のセグメントが Raw data に無い呼び出し)' }
    $d = $Node.Name
    if ($Node.Type) { $d = '{0} ({1})' -f $Node.Name, $Node.Type }
    if ($Node.Role) { $d += ' [' + $script:XRayRoleByKey[$Node.Role].Label + ']' }
    $d += ' — ' + (Get-XRayMapStatsText $Node)
    if ($Node.Count -gt 1 -and $null -ne $Node.MaxMs) { $d += '、最大 ' + (Format-XRayMapMs $Node.MaxMs) }
    $own = Get-XRayMapOwnText $Node
    if ($own) { $d += ' · ' + $own }
    $st = Get-XRayMapStatusText $Node
    if ($st) { $d += ' · ' + $st }
    return $d
}

function Get-XRayMapStatusParts {
    # 状態ごとの回数 (塗り分けの順は状態の定義 XRayStatusDefs の順)。戻り値: @(回数, 状態) の並び (0 回の状態は含めない)
    param($Node)
    $counts = @{ 'Error' = $Node.Errors; 'Throttle' = $Node.Throttles; 'Fault' = $Node.Faults; 'Pending' = $Node.Pendings }
    $counts['OK'] = [math]::Max(0, $Node.Count - $Node.Faults - $Node.Errors - $Node.Throttles - $Node.Pendings)
    $parts = [System.Collections.Generic.List[object]]::new()
    foreach ($sd in (Get-XRayStatusDefs)) { if ($counts[$sd.Key] -gt 0) { $parts.Add(@($counts[$sd.Key], $sd.Key)) } }
    if ($parts.Count -eq 0) { $parts.Add(@(1, 'OK')) }
    return , $parts
}

function Add-XRayMapRing {
    # ノードの円。枠は状態の内訳 (OK・Error・Throttle・Fault・処理中) の割合で塗り分ける (1 種類だけなら太い枠の円)
    param($Target, $Visual, $Theme)
    $T = $Theme
    $g = $Visual.Node
    $R = $Visual.R; $w = $Visual.Ring
    $cx = $Visual.X; $cy = $Visual.Y
    $desc = $Visual.Description
    $paras = @()
    if ($Visual.Inner.Count -gt 0) {
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($innerRun in $Visual.Inner) { $list.Add(@($innerRun)) }
        $paras = ConvertTo-XRayMapParagraphs $list.ToArray() $g.Status $T
    }
    $name = 'Node {0}' -f $g.Index
    if ($g.Kind -eq 'Client' -or $g.Kind -eq 'Unknown') {
        if ($g.Kind -eq 'Client') { $name = 'Node Client' }
        Add-XlsxShape -Sheet $Target -X ($cx - $R) -Y ($cy - $R) -Width (2 * $R) -Height (2 * $R) -Geometry 'ellipse' -FillColor $T.LabelFill -LineColor $T.Faint -LineWidth 1.25 -LineDash:($g.Kind -eq 'Unknown') -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
        return
    }
    $fill = $T.White
    if ($g.Kind -eq 'Inferred') { $fill = $T.MapInferred } elseif ($g.Role) { $fill = $T.RoleTint[$g.Role] }
    $parts = Get-XRayMapStatusParts $g
    if ($parts.Count -eq 1) {
        $st = $parts[0][1]
        $gr = $R - $w / 2.0
        $sdef = Get-XRayStatusDef $st
        $dash = $null -ne $sdef -and $sdef.Dash
        Add-XlsxShape -Sheet $Target -X ($cx - $gr) -Y ($cy - $gr) -Width (2 * $gr) -Height (2 * $gr) -Geometry 'ellipse' -FillColor $fill -LineColor (Get-XRayMapStatusColor $st $T) -LineWidth ($w * 0.75) -LineDash:$dash -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
        return
    }
    # 内側の円 (文字) を先に描き、その上に枠の円弧を重ねる。内側の円は円弧の下に少し潜らせて隙間を作らない
    $ir = $R - $w + 0.75
    Add-XlsxShape -Sheet $Target -X ($cx - $ir) -Y ($cy - $ir) -Width (2 * $ir) -Height (2 * $ir) -Geometry 'ellipse' -FillColor $fill -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
    $total = 0.0
    foreach ($pc in $parts) { $total += $pc[0] }
    $cum = 0.0
    $thick = [long][math]::Round($w / (2 * $R) * 100000)
    foreach ($pc in $parts) {
        # 12 時の方向から時計回り (DrawingML の角度は 3 時の方向が 0、時計回り、1/60000 度)
        $a1 = [long][math]::Round(((270.0 + 360.0 * $cum / $total) % 360.0) * 60000)
        $cum += $pc[0]
        $a2 = [long][math]::Round(((270.0 + 360.0 * $cum / $total) % 360.0) * 60000)
        if ($a1 -eq $a2) { continue }
        Add-XlsxShape -Sheet $Target -X ($cx - $R) -Y ($cy - $R) -Width (2 * $R) -Height (2 * $R) -Geometry 'blockArc' -FillColor (Get-XRayMapStatusColor $pc[1] $T) -Adjust @{ adj1 = $a1; adj2 = $a2; adj3 = $thick } -Name ('{0} {1}' -f $name, $pc[1]) -Description ('{0}: {1} / {2}' -f $pc[1], $pc[0], $g.Count)
    }
}

function Get-XRayMapCylinderCommands {
    # 円柱の輪郭 (閉じた形)。X, Y: 中心。上下の丸みは楕円の弧 (3 次ベジェ曲線で近似)、Cap: 弧の高さ
    param([double]$X, [double]$Y, [double]$HalfW, [double]$HalfH, [double]$Cap)
    $kx = 0.5523 * $HalfW; $ky = 0.5523 * $Cap
    $left = $X - $HalfW; $right = $X + $HalfW; $top = $Y - $HalfH; $bottom = $Y + $HalfH
    return @(
        @('M', $left, ($top + $Cap)),
        @('C', $left, ($top + $Cap - $ky), ($X - $kx), $top, $X, $top), @('C', ($X + $kx), $top, $right, ($top + $Cap - $ky), $right, ($top + $Cap)),
        @('L', $right, ($bottom - $Cap)),
        @('C', $right, ($bottom - $Cap + $ky), ($X + $kx), $bottom, $X, $bottom), @('C', ($X - $kx), $bottom, $left, ($bottom - $Cap + $ky), $left, ($bottom - $Cap)),
        @('Z')
    )
}

function Get-XRayMapCylinderOutline {
    # 円柱の輪郭を、上の中央から時計回りに割合 Shares (合計 1) で分けた線の並び (状態の内訳の塗り分け用)。弧は折れ線で近似する
    param([double]$X, [double]$Y, [double]$HalfW, [double]$HalfH, [double]$Cap, [double[]]$Shares)
    $px = [System.Collections.Generic.List[double]]::new(); $py = [System.Collections.Generic.List[double]]::new()
    $top = $Y - $HalfH + $Cap; $bottom = $Y + $HalfH - $Cap
    foreach ($q in @(@(90, 0, $top), @(0, -90, $bottom), @(-90, -180, $bottom), @(-180, -270, $top))) {
        for ($i = 0; $i -le 8; $i++) {
            $rad = ($q[0] + ($q[1] - $q[0]) * $i / 8.0) * [math]::PI / 180.0
            $px.Add($X + $HalfW * [math]::Cos($rad)); $py.Add($q[2] - $Cap * [math]::Sin($rad))
        }
    }
    $len = [double[]]::new($px.Count)
    for ($i = 1; $i -lt $px.Count; $i++) { $len[$i] = $len[$i - 1] + [math]::Sqrt([math]::Pow($px[$i] - $px[$i - 1], 2) + [math]::Pow($py[$i] - $py[$i - 1], 2)) }
    $whole = $len[$px.Count - 1]
    $out = [System.Collections.Generic.List[object]]::new()
    $from = 0.0; $i = 1; $sx = $px[0]; $sy = $py[0]
    foreach ($share in $Shares) {
        $to = [math]::Min($whole, $from + $share * $whole)
        $cmds = [System.Collections.Generic.List[object]]::new()
        $cmds.Add(@('M', $sx, $sy))
        while ($i -lt $px.Count -and $len[$i] -le $to) { if ($len[$i] -gt $from) { $cmds.Add(@('L', $px[$i], $py[$i])) }; $i++ }
        if ($i -lt $px.Count) {
            $rate = 0.0; if ($len[$i] -gt $len[$i - 1]) { $rate = ($to - $len[$i - 1]) / ($len[$i] - $len[$i - 1]) }
            $sx = $px[$i - 1] + ($px[$i] - $px[$i - 1]) * $rate; $sy = $py[$i - 1] + ($py[$i] - $py[$i - 1]) * $rate
            $cmds.Add(@('L', $sx, $sy))
        }
        if ($cmds.Count -gt 1) { $out.Add($cmds) } else { $out.Add($null) }
        $from = $to
    }
    return , $out
}

function Add-XRayMapCylinder {
    # DB の円柱。輪郭は円の枠と同じく状態の内訳で塗り分ける
    param($Target, $Visual, $Theme)
    $T = $Theme
    $g = $Visual.Node
    $line = [math]::Max(2.0, $Visual.Ring - 1.0)
    $halfW = $Visual.R - $line / 2.0; $halfH = $Visual.HalfH - $line / 2.0; $cap = $Visual.Cap
    $cx = $Visual.X; $cy = $Visual.Y
    $name = 'Node {0}' -f $g.Index
    $parts = Get-XRayMapStatusParts $g
    $body = Get-XRayMapCylinderCommands $cx $cy $halfW $halfH $cap
    $rimColor = $T.MapEdge
    if ($parts.Count -eq 1) {
        $sdef = Get-XRayStatusDef $parts[0][1]
        $rimColor = Get-XRayMapStatusColor $parts[0][1] $T
        Add-XlsxPath -Sheet $Target -Commands $body -FillColor $T.MapInferred -LineColor $rimColor -LineWidth ($line * 0.75) -LineDash:($null -ne $sdef -and $sdef.Dash) -NoArrow -Name $name -Description $Visual.Description
    } else {
        Add-XlsxPath -Sheet $Target -Commands $body -FillColor $T.MapInferred -LineColor $null -NoArrow -Name $name -Description $Visual.Description
        $total = 0.0
        foreach ($pc in $parts) { $total += $pc[0] }
        $shares = [double[]]@(foreach ($pc in $parts) { $pc[0] / $total })
        $pieces = Get-XRayMapCylinderOutline $cx $cy $halfW $halfH $cap $shares
        for ($i = 0; $i -lt $pieces.Count; $i++) {
            if ($null -eq $pieces[$i]) { continue }
            Add-XlsxPath -Sheet $Target -Commands $pieces[$i] -LineColor (Get-XRayMapStatusColor $parts[$i][1] $T) -LineWidth ($line * 0.75) -NoArrow -Name ('{0} {1}' -f $name, $parts[$i][1]) -Description ('{0}: {1} / {2}' -f $parts[$i][1], $parts[$i][0], $g.Count)
        }
    }
    # 上の面の手前の縁
    $kx = 0.5523 * $halfW; $ky = 0.5523 * $cap; $rimY = $cy - $halfH + $cap
    Add-XlsxPath -Sheet $Target -LineColor $rimColor -LineWidth 1.0 -NoArrow -Name ($name + ' rim') -Commands @(
        @('M', ($cx - $halfW), $rimY), @('C', ($cx - $halfW), ($rimY + $ky), ($cx - $kx), ($rimY + $cap), $cx, ($rimY + $cap)), @('C', ($cx + $kx), ($rimY + $cap), ($cx + $halfW), ($rimY + $ky), ($cx + $halfW), $rimY)
    )
    if ($Visual.Inner.Count -eq 0) { return }
    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($innerRun in $Visual.Inner) { $list.Add(@($innerRun)) }
    $textTop = $rimY + $cap
    Add-XlsxShape -Sheet $Target -X ($cx - $halfW) -Y $textTop -Width (2 * $halfW) -Height ($cy + $halfH - 1.0 - $textTop) -Geometry 'rect' -Paragraphs (ConvertTo-XRayMapParagraphs $list.ToArray() $g.Status $T) -FontName $T.Font -Name ($name + ' text')
}

function Get-XRayMapToneColor {
    # 時間の帯の色。Tone: Fill (処理していた時間) / Wait (呼び出し先の応答待ち)。役割が無ければ灰色
    param([string]$Tone, [string]$Role, $Theme)
    if ($Tone -eq 'Wait') { if ($Role) { return $Theme.RoleWait[$Role] } return $Theme.Rule }
    if ($Role) { return $Theme.RoleFill[$Role] }
    return $Theme.MapBusy
}

function Add-XRayMapStrips {
    # すべてのノードの時間の帯を、色ごとに 1 つの図形 (塗りつぶした四角の集まり) にして描く (ノードが何百あっても図形は数個で済む)
    param($Target, $Layout, $Theme)
    $height = $Layout.Params.StripH; $width = $Layout.Params.StripW
    $track = [System.Collections.Generic.List[double]]::new()
    $byTone = [ordered]@{}   # 'Wait|Front' など → 四角 (左, 上, 右, 下) の並び。応答待ち (薄い色) を先に、処理中 (濃い色) を後に描く
    foreach ($tone in 'Wait', 'Fill') {
        foreach ($vs in $Layout.Nodes) {
            if (-not $vs.Strip) { continue }
            $left = $vs.StripX; $top = $vs.StripY; $bottom = $top + $height
            if ($tone -eq 'Wait') { $track.AddRange([double[]]@($left, $top, ($left + $width), $bottom)) }
            foreach ($part in $vs.StripParts) {
                $runs = $part.Runs
                if ($part.Tone -ne $tone -or $runs.Count -eq 0) { continue }
                $key = $tone + '|' + $part.Role
                if ($null -eq $byTone[$key]) { $byTone[$key] = [System.Collections.Generic.List[double]]::new() }
                $byTone[$key].AddRange([double[]]@(for ($i = 0; $i -lt $runs.Count; $i += 2) { $left + $runs[$i]; $top; $left + $runs[$i + 1]; $bottom }))
            }
        }
    }
    if ($track.Count -eq 0) { return }
    Add-XlsxBars -Sheet $Target -Rects $track.ToArray() -FillColor $Theme.MapTrack -Name 'Time track' -Description '時間の帯の地 (トレースの開始〜終了)'
    foreach ($key in $byTone.get_Keys()) {
        $tone, $role = $key -split '\|'
        $desc = '処理していた時間'; if ($tone -eq 'Wait') { $desc = '呼び出し先の応答を待っていた時間' }
        Add-XlsxBars -Sheet $Target -Rects $byTone[$key].ToArray() -FillColor (Get-XRayMapToneColor $tone $role $Theme) -Name ('Time ' + ($tone + ' ' + $role).Trim()) -Description $desc
    }
}

function Add-XRayTraceMapShapes {
    # 配置済みの図を図形として描く。Target: シート、または Add-XlsxShapeGroup のグループ (座標はその左上から)
    param($Target, $Layout, $Theme)
    $T = $Theme
    $canvas = $T.MapCanvas
    $compact = $Layout.Style -eq 'Compact'
    # 線 (円・名前の下に描く)。DB への矢印は呼び出し元の役割の色で太く、他の線より上に描く (異常は矢印の数字と円柱の枠で示す)
    foreach ($branch in $Layout.Branches) {
        Add-XlsxPath -Sheet $Target -Commands $branch.Commands -LineColor $T.MapEdge -LineWidth 1.5 -NoArrow -Name ('Branch {0}' -f $branch.From.Index) -Description ($branch.From.Name + ' からの分岐')
    }
    foreach ($toDb in $false, $true) {
        foreach ($pth in $Layout.Paths) {
            if (($pth.Edge.Access -ne '') -ne $toDb) { continue }
            $color = $T.MapEdge; $width = 1.5; $dash = $false
            if ($toDb) { $rd = $script:XRayRoleByKey[$pth.Edge.Access]; $color = $T.RoleFill[$rd.Key]; $width = 2.25; $dash = $rd.Dash }
            elseif ($pth.Status -ne 'OK' -and $pth.Status -ne 'Pending') { $color = Get-XRayMapStatusColor $pth.Status $T }
            $desc = '{0} → {1}: {2}' -f $pth.From.Name, $pth.To.Name, (Get-XRayMapStatsText $pth.Edge -AlwaysCount)
            if ($pth.Edge.Count -gt 1 -and $null -ne $pth.Edge.MaxMs) { $desc += '、最大 ' + (Format-XRayMapMs $pth.Edge.MaxMs) }
            $st = Get-XRayMapStatusText $pth.Edge
            if ($st) { $desc += ' · ' + $st }
            Add-XlsxPath -Sheet $Target -Commands $pth.Commands -LineColor $color -LineWidth $width -LineDash:$dash -Name ('Edge {0}-{1}' -f $pth.Edge.From, $pth.Edge.To) -Description $desc
        }
    }
    # 名前と円・円柱、役割の札
    foreach ($vs in $Layout.Nodes) {
        $g = $vs.Node
        if ($vs.Lines.Count -gt 0) {
            $halign = 'ctr'; if ($compact) { $halign = 'l' }
            Add-XlsxShape -Sheet $Target -X $vs.LabelX -Y $vs.LabelY -Width $vs.LabelW -Height $vs.TextH -Geometry 'rect' -FillColor $canvas -Paragraphs (ConvertTo-XRayMapParagraphs $vs.Lines $g.Status $T) -HAlign $halign -VAnchor 't' -FontName $T.Font -Name ('Label {0}' -f $g.Index) -Description $vs.Description
        }
        if ($vs.Shape -eq 'Cylinder') { Add-XRayMapCylinder -Target $Target -Visual $vs -Theme $T } else { Add-XRayMapRing -Target $Target -Visual $vs -Theme $T }
        if ($null -ne $vs.Tag) {
            Add-XlsxShape -Sheet $Target -X $vs.Tag.X -Y $vs.Tag.Y -Width $vs.Tag.Width -Height $vs.Tag.Height -Geometry 'roundRect' -Adjust @{ adj = 50000 } -FillColor $T.RoleFill[$vs.Tag.Role] -Paragraphs @(@{ Text = $vs.Tag.Text; Size = 7.0; Bold = $true; Color = $T.White }) -FontName $T.Font -Name ('Role {0}' -f $g.Index) -Description ('役割: ' + $vs.Tag.Text)
        }
    }
    Add-XRayMapStrips -Target $Target -Layout $Layout -Theme $T
    # 矢印の数字 (線の上に重ねる)。DB への呼び出しは役割の色の枠で囲み、1 行目に「呼び出し元 → DB」を書く
    foreach ($lb in $Layout.EdgeLabels) {
        $runs = [System.Collections.Generic.List[object]]::new()
        $runs.Add(@{ Text = $lb.Text; Size = $lb.Size; Color = $T.Ink })
        if ($lb.Status) { $runs.Add(@{ Text = (' · ' + $lb.Status); Size = $lb.Size; Bold = $true; Color = (Get-XRayMapRunColor 'Status' $lb.StatusOf $T) }) }
        if ($lb.Title) {
            $color = $T.RoleFill[$lb.Access]
            $paras = @(@{ Runs = @(@{ Text = $lb.Title; Size = $lb.Size; Bold = $true; Color = $color }) }, @{ Runs = $runs.ToArray() })
            Add-XlsxShape -Sheet $Target -X $lb.X -Y $lb.Y -Width $lb.Width -Height $lb.Height -Geometry 'roundRect' -Adjust @{ adj = 14000 } -FillColor $T.White -LineColor $color -LineWidth 1.25 -LineDash:($script:XRayRoleByKey[$lb.Access].Dash) -Paragraphs $paras -FontName $T.Font -Name 'DB call' -Description $lb.Description
        } else {
            Add-XlsxShape -Sheet $Target -X $lb.X -Y $lb.Y -Width $lb.Width -Height $lb.Height -Geometry 'rect' -FillColor $canvas -Paragraphs @(@{ Runs = $runs.ToArray() }) -FontName $T.Font -Name 'Edge label' -Description $lb.Description
        }
    }
}

function New-XRayMapTextItem {
    # 凡例・時間の表の文字枠 1 つ。幅は文字の幅 + 余白で、右端が MaxWidth を超える文は折り返して行を増やす (Extra: 1 行のときより高くなった分)
    param([double]$X, [double]$Y, [string]$Text, [double]$Size, [bool]$Bold, $Color, [string]$Name, [double]$MaxWidth, [double]$MinHeight = 13.0)
    $lines = Split-XRayMapText $Text $Size ($MaxWidth - $X) -Bold:$Bold
    $w = 0.0
    foreach ($ln in $lines) {
        $bw = Get-XRayMapTextBoxWidth (Measure-XRayMapText $ln $Size -Bold:$Bold)
        if ($bw -gt $w) { $w = $bw }
    }
    $lineHeight = [math]::Ceiling((Get-XRayMapLineHeight $Size))
    $MinHeight = [math]::Max($MinHeight, $lineHeight)
    $extra = ($lines.Count - 1) * $lineHeight
    return [pscustomobject]@{ Kind = 'Text'; X = $X; Y = $Y; Width = $w; Height = ($MinHeight + $extra); Extra = $extra; Lines = $lines; Spacing = 0.0; Size = $Size; Bold = $Bold; Color = $Color; Align = 'l'; Name = $Name }
}

function Get-XRayMapItemsSize {
    # 文字枠・見本の並びの大きさ (左上が 0,0)
    param($Items)
    $right = 0.0; $bottom = 0.0
    foreach ($it in $Items) {
        if ($it.X + $it.Width -gt $right) { $right = $it.X + $it.Width }
        if ($it.Y + $it.Height -gt $bottom) { $bottom = $it.Y + $it.Height }
    }
    return @([math]::Ceiling($right), [math]::Ceiling($bottom))
}

function Get-XRayTraceMapTimeLayout {
    # 「どこで時間がかかったか」: 自己時間を場所 (フロントの中・バックの中・DB への呼び出し元ごと・外部など) に分けた表。
    # 図の矢印の色の説明も兼ねる (行の左に、図と同じ色・線の見本を置く)。幅は MaxWidth に収め、余った幅をバーに使う。
    # 戻り値: @{ Width; Height; Items } / $null (時間を求められないトレース)
    param($Graph, $Theme, [double]$MaxWidth = 460.0)
    # 開始時刻だけが複数あれば、帯の描画範囲 (TotalMs) が正でも所要時間は不明。
    if (-not $Graph.HasDuration -or $Graph.TotalMs -le 0 -or $null -eq $Graph.Parts -or $Graph.Parts.Count -eq 0) { return $null }
    $T = $Theme
    $size = 7.5; $lineH = 20.0
    $items = [System.Collections.Generic.List[object]]::new()
    $title = New-XRayMapTextItem 0.0 2.0 ('どこで時間がかかったか (全体 {0})' -f (Format-XRayMapMs $Graph.TotalMs)) 8.5 $true $T.Ink 'Time title' $MaxWidth 16.0
    $items.Add($title)
    $y = $title.Y + $title.Height + 4.0

    # 列 (名前・回数・時間・割合)。列ごとに 1 つの文字枠にし、行の間隔を固定して見本・バーと高さをそろえる。残りの幅をバーに使う
    $cols = @(
        [pscustomobject]@{ Name = 'name';  Align = 'l'; Bold = $false; Color = $T.Ink; Lines = @(); Width = 0.0 }
        [pscustomobject]@{ Name = 'count'; Align = 'r'; Bold = $false; Color = $T.Sub; Lines = @(); Width = 0.0 }
        [pscustomobject]@{ Name = 'value'; Align = 'r'; Bold = $true;  Color = $T.Ink; Lines = @(); Width = 0.0 }
        [pscustomobject]@{ Name = 'rate';  Align = 'r'; Bold = $false; Color = $T.Sub; Lines = @(); Width = 0.0 }
    )
    $sum = 0.0; $missing = 0
    foreach ($part in $Graph.Parts) {
        $count = ''; if ($part.Count -gt 0) { $count = '{0} 回' -f $part.Count }
        $time = '算出不可'; $rate = ''
        if ($null -ne $part.Ms) {
            $time = Format-XRayMapMs $part.Ms
            $share = $part.Ms / $Graph.TotalMs * 100.0
            $rate = '{0:0}%' -f $share; if ($part.Ms -gt 0 -and $share -lt 1) { $rate = '1% 未満' }
            $sum += $part.Ms
        }
        $missing += $part.Missing
        $cells = @((Get-XRayMapPartLabel $Graph $part), $count, $time, $rate)
        for ($c = 0; $c -lt 4; $c++) {
            $col = $cols[$c]; $col.Lines += $cells[$c]
            $w = Measure-XRayMapText $cells[$c] $size -Bold:$col.Bold
            if ($w -gt $col.Width) { $col.Width = $w }
        }
    }
    $x = 26.0   # 見本 (円・矢印) の幅
    foreach ($col in $cols) {
        if ($col.Width -le 0) { continue }
        $w = [math]::Ceiling($col.Width * 1.06 + 4.0)
        $items.Add([pscustomobject]@{ Kind = 'Text'; X = $x; Y = $y; Width = $w; Height = ($lineH * $col.Lines.Count); Extra = 0.0; Lines = [string[]]$col.Lines; Spacing = ($lineH * 0.75); Size = $size; Bold = $col.Bold; Color = $col.Color; Align = $col.Align; Name = ('Time ' + $col.Name) })
        $x += $w + 8.0
    }
    $barW = [math]::Min(170.0, $MaxWidth - $x - 2.0)
    $scale = [math]::Max($sum, $Graph.TotalMs)
    foreach ($part in $Graph.Parts) {
        $mid = $y + $lineH / 2.0
        $color = $T.MapBusy; if ($part.Role) { $color = $T.RoleFill[$part.Role] }
        if ($part.Kind -eq 'Db') {
            $items.Add([pscustomobject]@{ Kind = 'Arrow'; X = 1.0; Y = ($mid - 4.0); Width = 19.0; Height = 8.0; Color = $color; Dash = $script:XRayRoleByKey[$part.Role].Dash; Name = ('Time key ' + $part.Key) })
        } else {
            $fill = $T.MapInferred; if ($part.Role) { $fill = $T.RoleTint[$part.Role] }
            $items.Add([pscustomobject]@{ Kind = 'Ring'; X = 5.0; Y = ($mid - 5.5); Width = 11.0; Height = 11.0; Fill = $fill; Line = $color; Dash = $false; Name = ('Time key ' + $part.Key) })
        }
        if ($barW -ge 24.0 -and $null -ne $part.Ms -and $part.Ms -gt 0) {
            # サービスの中の時間は薄い色、DB への呼び出しは濃い色 (同じ役割の 2 行を見分ける)
            $barColor = $color; if ($part.Kind -eq 'Own') { $barColor = $T.RoleWait[$part.Role] }
            $items.Add([pscustomobject]@{ Kind = 'Bar'; X = $x; Y = ($mid - 4.5); Width = [math]::Max(1.5, $barW * $part.Ms / $scale); Height = 9.0; Color = $barColor; Name = ('Time bar ' + $part.Key) })
        }
        $y += $lineH
    }
    $notes = @()
    if ($sum -gt $Graph.TotalMs * 1.01) { $notes += '並行して動く処理があるため、合計は全体の時間を超えます。' }
    if ($missing -gt 0) { $notes += '自己時間を計算できない処理 {0} 件は除いています。' -f $missing }
    foreach ($note in $notes) {
        $tb = New-XRayMapTextItem 0.0 ($y + 1.0) $note 7.0 $false $T.Sub 'Time note' $MaxWidth
        $items.Add($tb); $y += $tb.Height + 1.0
    }
    $box = Get-XRayMapItemsSize $items
    return [pscustomobject]@{ Width = $box[0]; Height = ($box[1] + 2.0); Items = $items; Shapes = $null; ShapesNative = $false }
}

$script:XRayMapLegendCache = @{}
function Get-XRayTraceMapLegendLayout {
    # 図の見方 (円の枠の状態・円柱・灰色の円・時間の帯・数字の意味・ノード数) の位置と大きさ (左上が 0,0。ピクセル)。
    # 状態の項目は状態の定義 (XRayStatusDefs) の順。文字枠の幅は文字の幅の見積もり + 余白 (Get-XRayMapTextBoxWidth) で、固定の幅にしない。
    # 固定列 (A〜B 列) の中に置くため、幅 MaxWidth を超えないよう状態の 2 列を 1 列にし、長い文は折り返す (行を増やす)。
    # 戻り値: @{ Width; Height; Items }。Items は Kind = 'Ring' / 'Can' / 'Bar' / 'Arrow' (見本) と 'Text' (文字枠)
    # 幅・円の大きさ・件数・全体の時間が同じトレースでは、同じものを使い回す (配色は 1 種類)
    param($Layout, $Theme, [int]$Services, [int]$Calls, [double]$MaxWidth = 300.0)
    $total = Format-XRayMapMs $Layout.Graph.TotalMs
    $cacheKey = $Layout.Style + '|' + $MaxWidth + '|' + $Services + '|' + $Calls + '|' + $total
    $known = $script:XRayMapLegendCache[$cacheKey]
    if ($null -ne $known) { return $known }
    $T = $Theme
    $items = [System.Collections.Generic.List[object]]::new()
    $textH = [math]::Ceiling((Get-XRayMapLineHeight 7.5))
    $lineH = $textH + 2.0
    $ringTop = ($textH - 10.0) / 2.0
    $ringW = 15.0   # 円 (10 px) と文字の間
    $y = 2.0
    $title = New-XRayMapTextItem 0.0 $y '図の見方 (円・円柱の枠 = 状態の内訳)' 7.5 $true $T.Sub 'Legend title' $MaxWidth 14.0
    $items.Add($title)
    $y += $lineH + $title.Extra

    # 状態: 2 列に並べ、A〜B 列に入らなければ 1 列
    $sdefs = @(Get-XRayStatusDefs)
    $texts = [object[]]::new($sdefs.Count)
    for ($i = 0; $i -lt $sdefs.Count; $i++) {
        $sd = $sdefs[$i]
        $tc = Get-XRayMapStatusColor $sd.Key $T
        if ($T.StatusFill.ContainsKey($sd.Key)) { $tc = $T.StatusFill[$sd.Key] }   # 処理中の文字は読める濃さ (セルの塗りと同じ灰色)
        $texts[$i] = [pscustomobject]@{ Def = $sd; Text = $sd.Legend; Color = $tc; Width = (Get-XRayMapTextBoxWidth (Measure-XRayMapText $sd.Legend 7.5)) }
    }
    $colW0 = 0.0; $colW1 = 0.0
    for ($i = 0; $i -lt $texts.Count; $i++) {
        if ($i % 2 -eq 0) { $colW0 = [math]::Max($colW0, $texts[$i].Width) } else { $colW1 = [math]::Max($colW1, $texts[$i].Width) }
    }
    $cols = 2
    $x1 = 2.0 + $ringW + $colW0 + 6.0
    if ($x1 + $ringW + $colW1 -gt $MaxWidth) { $cols = 1 }
    for ($i = 0; $i -lt $texts.Count; $i++) {
        $col = $i % $cols; $row = [math]::Floor($i / $cols)
        $x0 = 2.0; if ($col -eq 1) { $x0 = $x1 }
        $y0 = $y + $row * $lineH
        $sd = $texts[$i].Def
        $items.Add([pscustomobject]@{ Kind = 'Ring'; X = $x0; Y = ($y0 + $ringTop); Width = 10.0; Height = 10.0; Fill = $T.White; Line = (Get-XRayMapStatusColor $sd.Key $T); Dash = [bool]$sd.Dash; Name = ('Legend ' + $sd.Key) })
        $items.Add((New-XRayMapTextItem ($x0 + $ringW) $y0 $texts[$i].Text 7.5 $false $texts[$i].Color ('Legend text ' + $sd.Key) $MaxWidth))
    }
    $y += [math]::Ceiling($texts.Count / $cols) * $lineH

    # 形の意味: 円柱と灰色の円。見本の右に文を置く
    $items.Add([pscustomobject]@{ Kind = 'Can'; X = 2.0; Y = ($y + $ringTop - 1.0); Width = 10.0; Height = 12.0; Fill = $T.MapInferred; Line = $T.MapOk; Name = 'Legend db' })
    $tb = New-XRayMapTextItem (2.0 + $ringW) $y '円柱: DB。矢印の色 = 呼び出し元 (フロント・バック・クライアント)' 7.5 $false $T.Sub 'Legend db text' $MaxWidth
    $items.Add($tb); $y += $lineH + $tb.Extra
    $items.Add([pscustomobject]@{ Kind = 'Ring'; X = 2.0; Y = ($y + $ringTop); Width = 10.0; Height = 10.0; Fill = $T.MapInferred; Line = $T.MapOk; Dash = $false; Name = 'Legend inferred' })
    $tb = New-XRayMapTextItem (2.0 + $ringW) $y '灰色の円: 下流の記録がない呼び出し先' 7.5 $false $T.Sub 'Legend inferred text' $MaxWidth
    $items.Add($tb); $y += $lineH + $tb.Extra

    # 時間の帯と数字の意味
    $how = '円・円柱の中: 所要の合計と回数'
    if ($Layout.Style -eq 'Compact') { $how = '名前の下: 所要の合計・回数・種類' }
    foreach ($note in @(
            $how, ('名前の下の帯: いつ動いていたか (左端 0 ms 〜 右端 {0})。濃い色は自身の処理、薄い色は呼び出し先の応答待ち' -f $total),
            '自身の処理: 下流の呼び出しを除いた、そのサービスだけの時間', '矢印の数字: 呼び出し側で測った値 (DB 以外は円と同じなら省略)')) {
        $tb = New-XRayMapTextItem 2.0 $y $note 7.0 $false $T.Sub 'Legend note' $MaxWidth
        $items.Add($tb)
        $y += $tb.Height + 1.0
    }
    $counts = New-XRayMapTextItem 2.0 ($y + 1.0) ('ノード {0} / 呼び出し {1} 回' -f $Services, $Calls) 7.5 $true $T.Ink 'Legend counts' $MaxWidth 14.0
    $items.Add($counts)
    $box = Get-XRayMapItemsSize $items
    $legend = [pscustomobject]@{ Width = $box[0]; Height = ($box[1] + 2.0); Items = $items; Shapes = $null; ShapesNative = $false }
    $script:XRayMapLegendCache[$cacheKey] = $legend
    return $legend
}

function Add-XRayTraceMapItems {
    # 図の見方・時間の表を図形で描く。Target: シートまたはグループ (左上が 0,0)。Spec: Get-XRayTraceMapLegendLayout / Get-XRayTraceMapTimeLayout の戻り値
    # 作った図形は Spec に覚えておき、同じ Spec を使う次のシートではそのまま追加する (C# 版と PowerShell 版の型が一致するときだけ再利用する)
    param($Target, $Spec, $Theme)
    $isNative = [bool]$script:XlsxSerializerReady
    if ($null -ne $Spec.Shapes -and $Spec.ShapesNative -eq $isNative) { $Target.Shapes.AddRange($Spec.Shapes); return }
    $before = $Target.Shapes.Count
    $font = $Theme.Font
    foreach ($it in $Spec.Items) {
        switch ($it.Kind) {
            'Ring' { Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width $it.Width -Height $it.Height -Geometry 'ellipse' -FillColor $it.Fill -LineColor $it.Line -LineWidth 2.0 -LineDash:$it.Dash -Name $it.Name }
            'Can' { Add-XlsxPath -Sheet $Target -Commands (Get-XRayMapCylinderCommands ($it.X + $it.Width / 2.0) ($it.Y + $it.Height / 2.0) ($it.Width / 2.0) ($it.Height / 2.0) 2.5) -FillColor $it.Fill -LineColor $it.Line -LineWidth 1.5 -NoArrow -Name $it.Name }
            'Bar' { Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width $it.Width -Height $it.Height -Geometry 'rect' -FillColor $it.Color -Name $it.Name }
            'Arrow' {
                $mid = $it.Y + $it.Height / 2.0
                Add-XlsxPath -Sheet $Target -Commands @(@('M', $it.X, $mid), @('L', ($it.X + $it.Width), $mid)) -LineColor $it.Color -LineWidth 2.25 -LineDash:$it.Dash -Name $it.Name
            }
            'Text' {
                $paras = [System.Collections.Generic.List[object]]::new()
                foreach ($ln in $it.Lines) { $paras.Add(@{ Text = $ln; Size = $it.Size; Bold = $it.Bold; Color = $it.Color }) }
                Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width $it.Width -Height $it.Height -Geometry 'rect' -HAlign $it.Align -VAnchor 't' -LineSpacing $it.Spacing -Paragraphs $paras.ToArray() -FontName $font -Name $it.Name
            }
        }
    }
    $Spec.Shapes = [object[]]$Target.Shapes.GetRange($before, $Target.Shapes.Count - $before).ToArray()
    $Spec.ShapesNative = $isNative
}


# ================================================================ トレース詳細ブック・Index 出力 (旧 XRayTraceWorkbook.ps1)
# XRayTraceWorkbook.ps1 - Raw data JSON の解析結果を OpenXML (.xlsx) として書き出す
# ConvertTo-XRayExcel.ps1 から dot-source される。XRayXlsx.ps1 を用いて直接 .xlsx を生成する (Excel COM 不要)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 書式の方針
#  - モノトーン基調 (黒・グレー・白)。色は「分類」と「異常ステータス」だけに使う。
#  - 範囲単位の書式と条件付き書式で色を付ける。


# 列の配置 (トレースシート)
$script:ColNo = 1; $script:ColName = 2; $script:ColCat = 3; $script:ColStatus = 4; $script:ColHttp = 5
$script:ColStart = 6; $script:ColDur = 7; $script:ColSelf = 8; $script:ColTimeline = 9
$script:XRayDetailCfRules = $null   # 詳細シートの条件付き書式の規則 (分類・状態・バー)。配色は 1 種類なので使い回す
# 詳細属性の長いキーを折り返すときの行数の上限と、折り返した 1 行の高さ (ポイント。Meiryo UI 10 pt)
$script:XRayDetailKeyMaxLines = 6
$script:XRayWrapLinePt = 14.4

function Set-XRayHairlines {
    # 範囲 (R1..R2, C1..C2) の行間に淡い横罫線、下端に濃い罫線を引く
    param($Ws, [int]$R1, [int]$C1, [int]$R2, [int]$C2, $Theme, [switch]$NoBottom)
    if ($R2 -gt $R1) {
        Set-XlsxBorder -Sheet $Ws -R1 $R1 -C1 $C1 -R2 $R2 -C2 $C2 -EdgeMask 16 -Style 'hair' -Color $Theme.Hair
    }
    if (-not $NoBottom) {
        Set-XlsxBorder -Sheet $Ws -R1 $R1 -C1 $C1 -R2 $R2 -C2 $C2 -EdgeMask 8 -Style 'thin' -Color $Theme.Rule
    }
}

function Set-XRayHeaderRow {
    param($Ws, [int]$Row, [int]$C1, [int]$C2, $Theme)
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $C1 -R2 $Row -C2 $C2 -FillColor $Theme.HeaderFill -FontColor $Theme.White -Bold $true -VAlign 'center'
}

function Set-XRayNumericHeader {
    # 数値列の見出しを右寄せにして、値 (右に半角 1 つ分の余白: 書式 _)) と右端をそろえる
    param($Ws, [int]$Row, [int]$C1, [int]$C2)
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $C1 -R2 $Row -C2 $C2 -HAlign 'right' -Indent 1
}

function Write-XRaySectionTitle {
    # 見出し: 太字の黒文字 + 下に細い黒罫線 (塗りなし)
    param($Ws, [int]$Row, [string]$Text, [string]$Note, [int]$LastCol, $Theme)
    Set-XlsxCell -Sheet $Ws -Row $Row -Col 1 -Value $Text -AsText
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 1 -R2 $Row -C2 1 -Bold $true -FontSize 12
    if ($Note) {
        Set-XlsxCell -Sheet $Ws -Row $Row -Col $script:ColTimeline -Value $Note -AsText
        Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $script:ColTimeline -R2 $Row -C2 $script:ColTimeline -FontColor $Theme.Sub -FontSize 9
    }
    Set-XlsxBorder -Sheet $Ws -R1 $Row -C1 1 -R2 $Row -C2 $LastCol -EdgeMask 8 -Style 'thin' -Color $Theme.Ink
    Set-XlsxRowHeight -Sheet $Ws -Row $Row -Height 22
}

function Get-XRayCategoryRules {
    param($Theme)
    $rules = [System.Collections.Generic.List[object]]::new()
    foreach ($d in (Get-XRayCategoryDefs)) {
        $fill = ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]
        $font = $Theme.White
        if ($d.Key -eq 'Remote') { $font = $Theme.Ink }
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $d.Label; Fill = $fill; FontColor = $font; Bold = $true })
    }
    return , $rules
}

function Get-XRayStatusRules {
    # 詳細シートと Index の状態の列の条件付き書式 (状態の定義 XRayStatusDefs から作る)。
    # 塗りのある状態 (Error・Throttle・Fault・Pending) は塗り + 白の太字、塗りのない OK は薄い文字
    param($Theme)
    $rules = [System.Collections.Generic.List[object]]::new()
    foreach ($sd in (Get-XRayStatusDefs)) {
        if ($null -eq $sd.Rgb) { continue }
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $sd.Key; Fill = $Theme.StatusFill[$sd.Key]; FontColor = $Theme.White; Bold = $true })
    }
    foreach ($sd in (Get-XRayStatusDefs)) {
        if ($null -ne $sd.Rgb) { continue }
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $sd.Key; Fill = $null; FontColor = $Theme.Faint; Bold = $false })
    }
    return , $rules
}

function Get-XRayBarRules {
    param($Theme)
    $rules = [System.Collections.Generic.List[object]]::new()
    foreach ($d in (Get-XRayCategoryDefs)) {
        $col = ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $d.Code; Fill = $col; FontColor = $col; Bold = $false })
    }
    $rules.Add([pscustomobject]@{ Operator = 3; Value = $script:XRayInProgressCode; Fill = $Theme.InProgress; FontColor = $Theme.InProgress; Bold = $false })
    return , $rules
}

function Get-XRayTimelineRow {
    # ノード 1 つ分のタイムラインの行
    param($Node, $Model, [int]$Buckets)
    return , (Get-XRayTimelineRows @($Node) $Model $Buckets)[0]
}

function Get-XRayTimelineRows {
    # 各ノードのタイムラインの行 (左表 8 列 + バー + 右表 6 列) の配列
    # 性能: ノードごとに関数を呼ばず (Windows PowerShell 5.1 は 1 回 数十 µs)、ConvertTo-CellText / Get-XRayBucketRange と同じ処理をここで行う
    param($Nodes, $Model, [int]$Buckets)
    if ($script:XlsxSerializerReady -and $Nodes -is [System.Collections.IList]) {
        $nativeRows = [XRayTool.TimelineBuilder]::BuildTimelineRows($Nodes, [double]$Model.TotalMs, $Model.TraceStart, $Buckets, $script:XRayCategoryLabelByKey, $script:XRayCategoryCodeByKey, $script:XRayInProgressCode)
        if ($null -ne $nativeRows) { return , $nativeRows }
    }
    $total = [double]$Model.TotalMs
    $t0 = $Model.TraceStart
    $hasStart = $null -ne $t0
    $rx = $script:XRayAnyCtrlRegex
    $byKey = $script:XRayCategoryByKey
    $pendingCode = $script:XRayInProgressCode
    $lastBucket = $Buckets - 1
    $width = 8 + $Buckets + 6
    $count = $Nodes.Count
    $result = [object[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $Nodes[$i]
        $def = $byKey[$n.Category]
        $vals = [object[]]::new($width)
        $durationMs = $n.DurationMs
        $name = [string]$n.Name
        if ($n.Depth -gt 0) { $name = ('  ' * ($n.Depth - 1)) + '└ ' + $name }
        if ($name.Length -gt 32000 -or $name -match $rx) { $name = ConvertTo-CellText $name -SingleLine }
        $vals[0] = $n.Row
        $vals[1] = $name
        $vals[2] = $def.Label
        $vals[3] = $n.Status
        if ($null -ne $n.HttpStatus) { $vals[4] = [string]$n.HttpStatus }
        if ($null -ne $durationMs) { $vals[6] = [math]::Round($durationMs, 3) }
        if ($null -ne $n.SelfMs) { $vals[7] = [math]::Round($n.SelfMs, 3) }

        if ($hasStart -and $null -ne $n.Start) {
            # バーの位置は表示用の丸め前の区間で決める。
            $startMs = ($n.Start - $t0) * 1000.0
            $vals[5] = [math]::Round($startMs, 3)
            if ($null -eq $n.End -or $null -ne $durationMs) {
                $code = $def.Code
                if ($total -gt 0) {
                    # 処理中 (end_time なし) はトレース終端まで
                    $endMs = $total
                    if ($null -ne $durationMs) { $endMs = ($n.End - $t0) * 1000.0 }
                    # Get-XRayBucketRange と同じ計算
                    $b0 = [int][math]::Floor($startMs / $total * $Buckets + 1e-9)
                    $b1 = [int][math]::Ceiling($endMs / $total * $Buckets - 1e-9) - 1
                    if ($b0 -lt 0) { $b0 = 0 }
                    if ($b0 -gt $lastBucket) { $b0 = $lastBucket }
                    if ($b1 -lt $b0) { $b1 = $b0 }
                    if ($b1 -gt $lastBucket) { $b1 = $lastBucket }
                    if ($null -ne $durationMs) {
                        for ($b = $b0; $b -le $b1; $b++) { $vals[8 + $b] = $code }
                    } else {
                        # 処理中: 開始列は分類色、以降トレース終端まで薄色
                        $vals[8 + $b0] = $code
                        for ($b = $b0 + 1; $b -le $b1; $b++) { $vals[8 + $b] = $pendingCode }
                    }
                } else {
                    $vals[8] = $code
                }
            }
        }
        $k = 8 + $Buckets
        foreach ($text in @($n.Note, $n.Origin, $n.Method, $n.Resource, $n.Id, $n.ParentId)) {
            $s = [string]$text
            if ($s.Length -gt 32000 -or $s -match $rx) { $s = ConvertTo-CellText $s -SingleLine }
            $vals[$k] = $s; $k++
        }
        $result[$i] = $vals
    }
    return , $result
}

function Get-XRayTimelineHeader {
    param([double]$TotalMs, [int]$Buckets, [string]$NameTitle = '名前 (親子関係を └ で表示)')
    $line = [System.Collections.Generic.List[object]]::new()
    foreach ($h in @('No', $NameTitle, '分類', '状態', 'HTTP', '開始[ms]', '所要[ms]', '自己[ms]')) { $line.Add($h) }
    $step = 5; if ($Buckets -gt 60) { $step = 10 }
    for ($b = 0; $b -lt $Buckets; $b++) {
        # 所要が 0 のときは先頭のみ 0ms を表示し、同じ目盛りを繰り返さない。右端 3 列未満は隣の「注記」と衝突しないよう省略。
        if ($TotalMs -le 0) {
            if ($b -eq 0) { $line.Add('0ms') } else { $line.Add($null) }
        } elseif ($b % $step -eq 0 -and ($Buckets - $b) -ge 3) {
            $line.Add((Format-XRayMs ($TotalMs * $b / $Buckets)))
        } else {
            $line.Add($null)
        }
    }
    foreach ($h in @('注記', 'Origin / Namespace', 'Method', 'URL / SQL / 操作', 'ID', '親ID')) { $line.Add($h) }
    return , $line.ToArray()
}

function Write-XRayTimelineTable {
    # ヘッダ + 行 を書き、書式を整える。戻り値: @{ First; Last } (データ行の範囲)
    # RoleOf: ノードの Order → 呼び出し元の役割 (New-XRayTraceMapGraph)。サービスと DB の行の名前を、トレースマップと同じ役割の色で書く
    param($Ws, [int]$Row, $Rows, $Model, [int]$Buckets, $Theme, [string]$NameTitle, [switch]$Composite, $RoleOf)
    $lastCol = $script:ColTimeline + $Buckets + 5
    $hdr = [System.Collections.Generic.List[object]]::new()
    if ([string]::IsNullOrEmpty($NameTitle)) { $NameTitle = '名前 (親子関係を └ で表示)' }
    $hdr.Add((Get-XRayTimelineHeader $Model.TotalMs $Buckets $NameTitle))
    [void](Write-XlsxRows -Sheet $Ws -Row $Row -Col 1 -Rows $hdr -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $Row -C1 1 -C2 $lastCol -Theme $Theme
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $script:ColTimeline -R2 $Row -C2 ($script:ColTimeline + $Buckets - 1) -Bold $false -FontSize 8
    Set-XlsxRowHeight -Sheet $Ws -Row $Row -Height 20
    $first = $Row + 1
    if ($Rows.Count -eq 0) { return [pscustomobject]@{ First = $first; Last = $Row } }
    [void](Write-XlsxRows -Sheet $Ws -Row $first -Col 1 -Rows $Rows -AsText)
    $last = $first + $Rows.Count - 1
    Set-XRayHairlines $Ws $first 1 $last $lastCol $Theme
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $script:ColStart -R2 $last -C2 $script:ColSelf -NumFmt '#,##0.0_)'
    Set-XRayNumericHeader $Ws $Row $script:ColStart $script:ColSelf
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $script:ColCat -R2 $last -C2 $script:ColHttp -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 1 -R2 $last -C2 1 -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $script:ColTimeline -R2 $last -C2 ($script:ColTimeline + $Buckets - 1) -NumFmt ';;;'
    # 目盛り線
    $step = 5; if ($Buckets -gt 60) { $step = 10 }
    for ($b = 0; $b -lt $Buckets; $b += $step) {
        $bc = $script:ColTimeline + $b
        Set-XlsxBorder -Sheet $Ws -R1 $first -C1 $bc -R2 $last -C2 $bc -EdgeMask 1 -Style 'hair' -Color $Theme.Rule
    }
    $tlEndCol = $script:ColTimeline + $Buckets - 1
    Set-XlsxBorder -Sheet $Ws -R1 $first -C1 $tlEndCol -R2 $last -C2 $tlEndCol -EdgeMask 2 -Style 'hair' -Color $Theme.Rule
    $after = $script:ColTimeline + $Buckets
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $after -R2 $last -C2 $after -FontColor (ConvertTo-ExcelColor 90 90 90)
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 ($after + 4) -R2 $last -C2 ($after + 5) -FontColor $Theme.Sub -FontSize 9
    # セグメント行 (サービスの区切り) は太字 + 淡いグレー。サービスと DB の行の名前は役割の色 (役割の決まらないものは普通の文字色)
    $segRows = [System.Collections.Generic.List[int]]::new()
    $roleRows = @{}
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        if ($Composite -and $i -eq 0) { continue }
        $r = $Rows[$i]
        if ($r.Count -eq 0 -or $null -eq $r[0]) { continue }
        $node = $Model.Nodes[[int]$r[0] - 1]
        $isSegment = $node.Kind -eq 'Segment'
        if ($isSegment) { $segRows.Add($first + $i) }
        if ($null -eq $RoleOf -or (-not $isSegment -and $node.Category -ne 'DbQuery' -and $node.Category -ne 'DbBorrow' -and $node.Category -ne 'DbConnect')) { continue }
        $role = $RoleOf[$node.Order]
        if ($role -eq 'Other') { continue }
        if ($null -eq $roleRows[$role]) { $roleRows[$role] = [System.Collections.Generic.List[int]]::new() }
        $roleRows[$role].Add($first + $i)
    }
    foreach ($rd in (Get-XRayRoleDefs)) {
        if ($null -ne $roleRows[$rd.Key]) { Set-XlsxStyle -Sheet $Ws -Rows $roleRows[$rd.Key].ToArray() -C1 $script:ColName -C2 $script:ColName -FontColor $Theme.RoleFill[$rd.Key] }
    }
    if ($segRows.Count -gt 0) {
        Set-XlsxStyle -Sheet $Ws -Rows $segRows.ToArray() -C1 1 -C2 $script:ColSelf -FillColor $Theme.GroupFill -Bold $true
    }
    if ($Composite) {
        Set-XlsxStyle -Sheet $Ws -R1 $first -C1 1 -R2 $first -C2 $script:ColSelf -Italic $true -FontColor $Theme.Sub
    }
    return [pscustomobject]@{ First = $first; Last = $last }
}

function Write-XRayTraceMapSection {
    # トレースマップの見出しと図を Row から書く。戻り値: @{ FirstRow; LastRow; Layout; Services; Calls; Height (図の行の高さ。ピクセル) }
    # 図形は 3 つのグループに分ける: 時間の表 (どこで時間がかかったか) と図の見方は固定列 (A〜B 列) の中、図は C 列から右 (横にスクロールすると下の詳細と一緒に動く)。
    # 固定列の境界をまたぐ図形は横スクロールで分断されるため、どのグループも境界をまたがない。
    # 図の円・矢印・名前は 1 つのグループの中で位置を決めるため、列幅の見積もりや表示倍率が実際と違っても互いにずれない。
    param($Ws, $Graph, [int]$Row, [int]$LastCol, $Theme)
    $T = $Theme
    $layout = Get-XRayTraceMapLayout $Graph
    $calls = 0
    foreach ($e in $Graph.Edges) { $calls += $e.Count }
    $services = 0
    foreach ($g in $Graph.Nodes) { if ($g.Kind -ne 'Client' -and $g.Kind -ne 'Unknown') { $services++ } }
    $first = $Row + 1
    $rowPt = 15.0
    $rowPx = $rowPt * 96.0 / 72.0
    # 固定列の中 (A 列の左端から 6 px): 時間の表の下に図の見方を置く。図の方が低いときは、幅があれば左右に並べて行を増やさない。
    # A〜B 列の幅の見積もりに収まるよう、大きさを決めてからグループを作る
    $colC = Get-XlsxColumnLeft $Ws 3
    $panelW = $colC - 6.0 - 4.0
    $legendSpec = Get-XRayTraceMapLegendLayout -Layout $layout -Theme $T -Services $services -Calls $calls -MaxWidth ([math]::Min(360.0, $panelW))
    $timeSpec = Get-XRayTraceMapTimeLayout -Graph $layout.Graph -Theme $T -MaxWidth ([math]::Min(520.0, $panelW))
    $legendX = 6.0; $legendY = 4.0; $panelH = $legendSpec.Height + 4.0
    if ($null -ne $timeSpec) {
        $legendY = 4.0 + $timeSpec.Height + 8.0; $panelH = $legendY + $legendSpec.Height
        if ($panelH -gt $layout.Height + 60.0 -and $panelW -ge 340.0 + 24.0 + 300.0) {
            $legendSpec = Get-XRayTraceMapLegendLayout -Layout $layout -Theme $T -Services $services -Calls $calls -MaxWidth 300.0
            $timeSpec = Get-XRayTraceMapTimeLayout -Graph $layout.Graph -Theme $T -MaxWidth ([math]::Min(520.0, $panelW - 24.0 - $legendSpec.Width))
            $legendX = 6.0 + $timeSpec.Width + 24.0; $legendY = 4.0; $panelH = [math]::Max($timeSpec.Height, $legendSpec.Height) + 4.0
        }
    }
    # 縮小して印刷・PDF にすると、Excel は行の高さだけを丸める (図形はそのままの比で縮む)。縦に長い図でも下の表に重ならないよう、高さの 2.5 % の余裕を取る
    $mapRows = [int][math]::Ceiling([math]::Max($panelH * 1.025 + 6.0, $layout.Height * 1.025 + 2.0) / $rowPx)
    $height = $mapRows * $rowPx
    $note = 'このトレースの Raw data から、X-Ray コンソールのトレースマップを再現した呼び出し図です。図の数字は概数 (10 ms 以上は整数ミリ秒、1 秒以上は秒) のため、正確な値はタイムラインで確認してください。' +
        'DB のプール借り受け・初期接続は矢印にせず、サービスの「自身の処理 (うち DB 接続)」の時間に含めています。'
    Write-XRaySectionTitle -Ws $Ws -Row $Row -Text 'トレースマップ' -Note $note -LastCol $LastCol -Theme $T
    if ($null -ne $timeSpec) {
        $timeGroup = Add-XlsxShapeGroup -Sheet $Ws -Col 1 -Row $first -OffsetX 6 -OffsetY 4 -Width $timeSpec.Width -Height $timeSpec.Height -Name 'Trace map time' -Description 'どこで時間がかかったか (場所ごとの自己時間)'
        Add-XRayTraceMapItems -Target $timeGroup -Spec $timeSpec -Theme $T
    }
    # 図の見方の左上のセル: 左右に並べるときは B 列の中、上下に並べるときは下の行から始まる
    $legendCol = 1; $legendOffX = $legendX
    $colB = Get-XlsxColumnLeft $Ws 2
    if ($legendX -ge $colB) { $legendCol = 2; $legendOffX = $legendX - $colB }
    $legendRow = [int][math]::Floor($legendY / $rowPx)
    $legend = Add-XlsxShapeGroup -Sheet $Ws -Col $legendCol -Row ($first + $legendRow) -OffsetX $legendOffX -OffsetY ($legendY - $legendRow * $rowPx) -Width $legendSpec.Width -Height $legendSpec.Height -Name 'Trace map legend' -Description 'トレースマップの見方'
    Add-XRayTraceMapItems -Target $legend -Spec $legendSpec -Theme $T
    $last = $first + $mapRows - 1
    Set-XlsxRowHeights -Sheet $Ws -R1 $first -R2 $last -Height $rowPt
    # 図の地: 図と凡例の領域を淡いグレーで塗る (図が詳細の列より広いときは図の右端まで)
    $mapLeft = $colC + 6.0
    $canvasCol = $LastCol
    $acc = Get-XlsxColumnLeft $Ws ($LastCol + 1)
    while ($acc -lt $mapLeft + $layout.Width + 8.0 -and $canvasCol -lt 16384) { $canvasCol++; $acc += Get-XlsxColumnPixels $Ws $canvasCol }
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 1 -R2 $last -C2 $canvasCol -FillColor $T.MapCanvas
    # 図の領域の下端
    Set-XlsxBorder -Sheet $Ws -R1 $last -C1 1 -R2 $last -C2 $canvasCol -EdgeMask 8 -Style 'thin' -Color $T.Rule
    if ($layout.Nodes.Count -gt 0) {
        $map = Add-XlsxShapeGroup -Sheet $Ws -Col 3 -Row $first -OffsetX 6 -OffsetY 0 -Width $layout.Width -Height $layout.Height -Name 'Trace map' -Description ('トレースマップ: ノード {0} / 呼び出し {1} 回' -f $services, $calls)
        Add-XRayTraceMapShapes -Target $map -Layout $layout -Theme $T
    } else {
        # 図にできるノードがない (空のグループは Excel が修復対象にするため作らない)
        Set-XlsxCell -Sheet $Ws -Row $first -Col 3 -Value 'トレースマップに表示できるサービスや呼び出しがありません (タイムラインを参照してください)' -AsText
        Set-XlsxStyle -Sheet $Ws -R1 $first -C1 3 -FontColor $T.Sub -FontSize 9
    }
    return [pscustomobject]@{ FirstRow = $first; LastRow = $last; Layout = $layout; Services = $services; Calls = $calls; Height = $height }
}

function Write-TraceSheet {
    param($Wb, $Ws, $Model, [int]$BucketCount, $Theme, [switch]$NoDetails, [switch]$NoIndex, [string]$Region, [switch]$NoTraceMap, $RoleNames = $null)
    $T = $Theme
    $NB = $BucketCount
    $nodes = $Model.Nodes.ToArray()
    $an = $Model.Analysis
    $byKey = $script:XRayCategoryByKey
    $rx = $script:XRayAnyCtrlRegex
    $rootNode = $null
    $segRoots = [System.Collections.Generic.List[object]]::new()
    foreach ($r in $Model.Roots) {
        if ($r.Kind -eq 'Segment' -and $null -ne $r.Start) { $segRoots.Add($r) }
    }
    if ($segRoots.Count -gt 0) {
        # 入口は最も早く始まったサービス。呼び出しそのものがセグメントとして記録されたもの (親の無い DB 呼び出しなど) は、サービスより先に始まっていても入口にしない
        $sortedSegRoots = Get-XRaySortedNodes $segRoots.ToArray()
        foreach ($r in $sortedSegRoots) { if (-not (Test-XRayCallSegment $r)) { $rootNode = $r; break } }
        if ($null -eq $rootNode) { $rootNode = $sortedSegRoots[0] }
    } elseif ($nodes.Count -gt 0) {
        $rootNode = $nodes[0]
    }
    $total = [double]$Model.TotalMs
    $measuredMs = $null
    $durationText = '算出不可'
    if ($Model.HasDuration) {
        $measuredMs = [math]::Round($total, 3)
        $durationText = (Format-XRayMsText $total) + ' ms'
    }
    $after = $script:ColTimeline + $NB
    $lastCol = $after + 5

    # ---- ノードの集計・タイムラインの行・列幅を決める文字列 (名前・注記・Origin・URL/SQL) を 1 回の走査で作る。
    # nodeRows[i] はノード i (No は i + 1) の行。タイムラインと DB 接続イベントの両方の表で使う
    $segCount = 0; $faults = 0; $errors = 0; $throttles = 0; $pendings = 0
    $breakdownTotalLabel = '合計 (自己時間の和)'
    $nodeRows = Get-XRayTimelineRows $nodes $Model $NB
    $nameTexts = [object[]]::new($nodes.Count); $noteTexts = [object[]]::new($nodes.Count)
    $originTexts = [object[]]::new($nodes.Count); $resTexts = [object[]]::new($nodes.Count)
    for ($i = 0; $i -lt $nodes.Count; $i++) {
        $n = $nodes[$i]
        if ($n.Kind -eq 'Segment') { $segCount++ }
        $s = $n.Status
        if ($s -eq 'Fault') { $faults++ } elseif ($s -eq 'Error') { $errors++ } elseif ($s -eq 'Throttle') { $throttles++ } elseif ($s -eq 'Pending') { $pendings++ }
        $nodeRow = $nodeRows[$i]
        $nameTexts[$i] = $nodeRow[1]; $noteTexts[$i] = $nodeRow[8 + $NB]; $originTexts[$i] = $nodeRow[9 + $NB]; $resTexts[$i] = $nodeRow[11 + $NB]
    }
    $subCount = $nodes.Count - $segCount
    $overall = 'OK'
    if ($faults -gt 0) { $overall = 'Fault' } elseif ($throttles -gt 0) { $overall = 'Throttle' } elseif ($errors -gt 0) { $overall = 'Error' } elseif ($pendings -gt 0) { $overall = 'Pending' }

    # ---- 列幅
    $noW = 5.0
    if ($nodes.Count -ge 1000) { $noW = 7.0 } elseif ($nodes.Count -ge 100) { $noW = 6.0 }
    # 名前の列 B には、見出しと内訳の「内容」も入る
    $nameTexts += @('名前 (親子関係を └ で表示)', $breakdownTotalLabel) + @(foreach ($d in (Get-XRayCategoryDefs)) { $d.Description })
    $nameW = Get-XRayFitWidth $nameTexts 38 110 3 -Bold
    $noteW = Get-XRayFitWidth ($noteTexts + '注記') 20 90 3
    $originW = Get-XRayFitWidth ($originTexts + 'Origin / Namespace') 20 44 3
    $resW = Get-XRayFitWidth ($resTexts + 'URL / SQL / 操作') 30 110 3
    $detailByNode = $null
    $keyMax = 0.0
    # 詳細属性のキーの表示幅 (同じキーは 1 回だけ測る)
    $keyWidths = [System.Collections.Generic.Dictionary[string, double]]::new([StringComparer]::Ordinal)
    if (-not $NoDetails) {
        $detailByNode = Expand-XRayDetailRows $nodes
        if ($script:XlsxSerializerReady) {
            $keyMax = [XRayTool.DetailFlattener]::MeasureKeyWidths($detailByNode, $keyWidths)
        } else {
            foreach ($kvs in $detailByNode) {
                foreach ($kv in $kvs) {
                    $ks = $kv[0]
                    if ($null -ne $keyWidths[$ks]) { continue }
                    $w = Get-XRayTextWidth $ks
                    $keyWidths[$ks] = $w
                    if ($w -gt $keyMax) { $keyMax = $w }
                }
            }
        }
    }
    # H 列 (タイムラインの自己[ms]・内訳の最大所要[ms]) は見出し「最大所要[ms]」(太字・右寄せの字下げ) が切れない幅。
    # 詳細属性のキーは D〜H 列に書くので、長いキーがあれば H 列を 18 まで広げる。それでも入らないキーは D〜H を結合して折り返す
    $hW = [math]::Max(11.0, [math]::Ceiling((Get-XRayTextWidth '最大所要[ms]' -Bold) + 2.5))
    $spanBase = 9 + 7 + 11 + 11   # D〜G
    if ($keyMax + 3 -gt $spanBase + $hW) { $hW = [math]::Min(18.0, [math]::Max($hW, [math]::Ceiling($keyMax + 3 - $spanBase))) }
    $keyAvail = $spanBase + $hW - 1.0   # D〜H に 1 行で入るキーの幅
    $widths = @($noW, $nameW, 13, 9, 7, 11, 11, $hW)
    for ($i = 0; $i -lt $widths.Count; $i++) { Set-XlsxColumnWidth -Sheet $Ws -Col ($i + 1) -Width ([double]$widths[$i]) }
    Set-XlsxColumnWidth -Sheet $Ws -Col $script:ColTimeline -EndCol ($after - 1) -Width 1.9
    $tailW = @($noteW, $originW, 8, $resW, 18, 18)
    for ($i = 0; $i -lt $tailW.Count; $i++) { Set-XlsxColumnWidth -Sheet $Ws -Col ($after + $i) -Width ([double]$tailW[$i]) }

    # ---- タイトル
    Set-XlsxCell -Sheet $Ws -Row 1 -Col 1 -Value 'AWS X-Ray  トレース詳細' -AsText
    Set-XlsxStyle -Sheet $Ws -R1 1 -C1 1 -FontSize 9 -FontColor $T.Sub -Bold $true
    Set-XlsxCell -Sheet $Ws -Row 2 -Col 1 -Value ([string](ConvertTo-CellText $Model.TraceId -SingleLine)) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 2 -C1 1 -FontSize 18 -Bold $true -FontColor $T.Ink
    Set-XlsxRowHeight -Sheet $Ws -Row 2 -Height 30
    $rootText = ''; $rootUrl = ''
    if ($null -ne $rootNode) {
        $rootText = ('{0} {1}' -f $rootNode.Method, (ConvertTo-CellText $rootNode.Resource -SingleLine)).Trim()
        # Resource には SQL や AWS の操作名も入る。Index の URL 欄には実際のリクエスト URL だけを載せる。
        $http = $rootNode.Doc['http']
        if ($http -is [System.Collections.IDictionary] -and $http['request'] -is [System.Collections.IDictionary]) {
            $url = $http['request']['url']
            if ($url -is [string] -and $url.Trim()) { $rootUrl = ConvertTo-CellText $url -SingleLine }
        }
    }
    $subtitle = @((ConvertTo-LocalTimeText $Model.TraceStart), $durationText, $overall, $rootText) | Where-Object { $_ }
    Set-XlsxCell -Sheet $Ws -Row 3 -Col 1 -Value ([string](ConvertTo-CellText ($subtitle -join '   ·   ') -SingleLine)) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 3 -C1 1 -FontColor $T.Sub

    # ---- トレースマップ (図と凡例の下に 1 行空けてサマリを置く)。呼び出しのグラフは、図を描かないときもサマリの DB クエリの呼び出し元に使う
    $row = 5
    $graph = New-XRayTraceMapGraph $Model $RoleNames
    # 経由したサービス: 図でサービスの円になるものだけ (DB や SQS などの呼び出し先は、推論セグメントがあっても含めない)
    $serviceSeen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $serviceNames = @(foreach ($g in $graph.Nodes) { if ($g.Kind -eq 'Service' -and -not $g.Partial -and $serviceSeen.Add([string]$g.Name)) { [string]$g.Name } })
    if (-not $NoTraceMap) {
        $map = Write-XRayTraceMapSection -Ws $Ws -Graph $graph -Row $row -LastCol $lastCol -Theme $T
        $row = $map.LastRow + 2
    }

    # ---- サマリ
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'サマリ' -LastCol $lastCol -Theme $T
    $row++
    $jsonDur = '(JSON に記載なし)'
    if ($null -ne $Model.JsonDuration) { $jsonDur = (Format-XRayMsText ($Model.JsonDuration * 1000.0)) + ' ms' }
    $st = $an.Stats
    $fmtStat = {
        param($s)
        if ($s.Events -eq 0) { return '記録なし' }
        if ($s.TimedEvents -eq 0) { return ('{0} 件   所要時間の記録なし' -f $s.Events) }
        # 所要合計・最大所要は外側のノードの所要時間 (自己時間ではない。自己時間は「処理時間の内訳」)
        $text = '{0} 件   所要合計 {1} ms   最大所要 {2} ms' -f $s.Events, (Format-XRayMsText $s.DurationMs), (Format-XRayMsText $s.MaxMs)
        if ($s.TimedEvents -lt $s.Events) { $text += ('   (時間を集計できたのは {0} 件)' -f $s.TimedEvents) }
        return $text
    }
    $borrowText = & $fmtStat $st['DbBorrow']
    # 数えるのは「しきい値以上かかり、内側に初期接続の記録がない」借り受けだけ。「{0} ms 以上」だけでは、初期接続を伴う借り受けも含むように読めて件数が合わない
    if ($an.SlowBorrows -gt 0) { $borrowText += ('   (うち {0} ms 以上かかり、初期接続の記録がないもの: {1} 件)' -f $an.SlowBorrowMs, $an.SlowBorrows) }
    $connectText = & $fmtStat $st['DbConnect']
    $summary = [System.Collections.Generic.List[object]]::new()
    $summary.Add(@($null, 'ソースファイル', (ConvertTo-CellText $Model.SourceName -SingleLine)))
    $summary.Add(@($null, '開始時刻 (ローカル)', (ConvertTo-LocalTimeText $Model.TraceStart)))
    $summary.Add(@($null, '開始時刻 (UTC)', (ConvertTo-LocalTimeText $Model.TraceStart -Utc)))
    $summary.Add(@($null, '所要時間 (セグメントから算出)', $durationText))
    $summary.Add(@($null, '所要時間 (JSON の Duration)', $jsonDur))
    $statusRowOffset = $summary.Count
    $summary.Add(@($null, 'ステータス', $overall))
    $rootStatusOffset = -1
    if ($null -ne $rootNode -and $rootNode.Status -ne $overall) {
        $rootStatusOffset = $summary.Count
        $summary.Add(@($null, '入口セグメントのステータス', $rootNode.Status))
    }
    if ($an.SelfMissing -gt 0) {
        $excluded = '時刻の欠落や矛盾により {0} 件を集計から除外しました (自身の時刻が原因 {1} 件、子ノードの時刻が原因 {2} 件)' -f $an.SelfMissing, ($an.SelfMissing - $an.MissingChildTimes), $an.MissingChildTimes
        $summary.Add(@($null, '自己時間の集計範囲', $excluded))
    }
    $summary.Add(@($null, 'セグメント / サブセグメント', "$segCount / $subCount"))
    $summary.Add(@($null, 'Fault / Error / Throttle / 処理中 (ノード数)', "$faults / $errors / $throttles / $pendings"))
    if ($null -ne $rootNode) {
        $rootLine = $rootText
        if ($null -ne $rootNode.HttpStatus) { $rootLine = ('{0}   →  {1}' -f $rootLine, $rootNode.HttpStatus).Trim() }
        $summary.Add(@($null, '入口セグメント', (ConvertTo-CellText ('{0}   {1}' -f $rootNode.Name, $rootLine) -SingleLine)))
    }
    $summary.Add(@($null, '経由したサービス (セグメント名)', (ConvertTo-CellText ($serviceNames -join ', ') -SingleLine)))
    $summary.Add(@($null, 'DB クエリ', (& $fmtStat $st['DbQuery'])))
    # DB クエリを呼び出し元 (フロント / バック / クライアントから直接) ごとに分ける。数え方は「DB クエリ」と同じ (同じ分類の入れ子は外側で 1 回)
    $accessRows = [System.Collections.Generic.List[object]]::new()
    $byAccess = @{}
    foreach ($n in $an.DbQueries) {
        $access = $graph.RoleOf[$n.Order]
        $as = $byAccess[$access]
        if ($null -eq $as) { $as = [pscustomobject]@{ Events = 0; TimedEvents = 0; DurationMs = 0.0; MaxMs = $null }; $byAccess[$access] = $as }
        $as.Events++
        if ($null -ne $n.DurationMs) {
            $as.TimedEvents++; $as.DurationMs += $n.DurationMs
            if ($null -eq $as.MaxMs -or $n.DurationMs -gt $as.MaxMs) { $as.MaxMs = $n.DurationMs }
        }
    }
    foreach ($rd in (Get-XRayRoleDefs)) {
        if ($null -eq $byAccess[$rd.Key]) { continue }
        $from = switch ($rd.Key) { 'Client' { 'クライアントから直接' } 'Other' { 'その他から (AWS サービス・呼び出し元不明)' } default { (Get-XRayMapRoleUnitName $graph $rd.Key) + 'から' } }
        $accessRows.Add(@($summary.Count, $rd.Key))
        $summary.Add(@($null, ('　うち ' + $from), (& $fmtStat $byAccess[$rd.Key])))
    }
    $summary.Add(@($null, 'DB プール借り受け', $borrowText))
    $connectRowOffset = $summary.Count
    $summary.Add(@($null, 'DB 初期接続', $connectText))
    # LimitExceeded: トレースがサイズの上限を超えたか (AWS の API リファレンス Trace)。超えた分が欠けていることは多いが、値からは断定できない
    $limitText = '(JSON に記載なし)'
    if ($Model.LimitExceeded -is [bool]) { $limitText = 'なし'; if ($Model.LimitExceeded) { $limitText = 'あり (一部のセグメントが欠けている可能性があります)' } }
    elseif ($null -ne $Model.LimitExceeded) { $limitText = ConvertTo-CellText (ConvertTo-ScalarText $Model.LimitExceeded) -SingleLine }
    $summary.Add(@($null, 'サイズ上限の超過 (LimitExceeded)', $limitText))
    [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $summary -AsText)
    $sLast = $row + $summary.Count - 1
    Set-XlsxStyle -Sheet $Ws -R1 $row -C1 2 -R2 $sLast -C2 2 -FontColor $T.Sub
    Set-XRayHairlines $Ws $row 2 $sLast ($after - 1) $T -NoBottom
    $sr = $row + $statusRowOffset
    if ($overall -ne 'OK' -and $T.StatusFill.ContainsKey($overall)) {
        Set-XlsxStyle -Sheet $Ws -R1 $sr -C1 3 -Bold $true -FillColor $T.StatusFill[$overall] -FontColor $T.White -HAlign 'center'
    } else {
        Set-XlsxStyle -Sheet $Ws -R1 $sr -C1 3 -Bold $true
    }
    if ($rootStatusOffset -ge 0) {
        $rr = $row + $rootStatusOffset
        if ($rootNode.Status -ne 'OK' -and $T.StatusFill.ContainsKey($rootNode.Status)) {
            Set-XlsxStyle -Sheet $Ws -R1 $rr -C1 3 -Bold $true -HAlign 'center' -FillColor $T.StatusFill[$rootNode.Status] -FontColor $T.White
        } else {
            Set-XlsxStyle -Sheet $Ws -R1 $rr -C1 3 -Bold $true -HAlign 'center' -FontColor $T.Faint
        }
    }
    foreach ($ar in $accessRows) { Set-XlsxStyle -Sheet $Ws -R1 ($row + $ar[0]) -C1 2 -FontColor $T.RoleFill[$ar[1]] -Bold $true }
    if ($st['DbConnect'].Events -gt 0) {
        $d = Get-XRayCategoryDef 'DbConnect'
        Set-XlsxStyle -Sheet $Ws -R1 ($row + $connectRowOffset) -C1 3 -Bold $true -FontColor (ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2])
    }
    $row = $sLast + 2

    # ---- 処理時間の内訳 (自己時間)
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text '処理時間の内訳 (自己時間)' -Note '自己時間は、各ノードの所要時間から子ノードが動いていた時間を除いた値です。並行処理があると合計がトレースの所要時間を超えることがあります。割合は自己時間の合計に対する比率です。件数はノード数、最大所要は 1 回の所要時間の最大値です。' -LastCol $lastCol -Theme $T
    $row++
    $bh = [System.Collections.Generic.List[object]]::new()
    $bh.Add(@($null, '内容', '分類', $null, '件数', '自己[ms]', '割合', '最大所要[ms]', '自己時間の割合'))
    [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $bh -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $row -C1 1 -C2 ($after - 1) -Theme $T
    $row++
    $bFirst = $row
    $brows = [System.Collections.Generic.List[object]]::new()
    $selfTotal = [double]$an.SelfTotalMs
    $hasSelfTime = $an.SelfMissing -lt $nodes.Count
    foreach ($d in (Get-XRayCategoryDefs)) {
        $s = $st[$d.Key]
        $pct = $null
        $selfMs = $null
        if ($s.SelfCount -gt 0) {
            $selfMs = [math]::Round($s.SelfMs, 3)
            if ($selfTotal -gt 0) { $pct = $s.SelfMs / $selfTotal }
        }
        $maxMs = $null
        if ($null -ne $s.MaxMs) { $maxMs = [math]::Round($s.MaxMs, 3) }
        $line = [System.Collections.Generic.List[object]]::new()
        $line.Add($null); $line.Add($d.Description); $line.Add($d.Label); $line.Add($null)
        $line.Add($s.Count)
        $line.Add($selfMs); $line.Add($pct); $line.Add($maxMs)
        $n = 0
        if ($null -ne $pct) { $n = [int][math]::Round($pct * $NB) }
        if ($n -eq 0 -and $s.SelfMs -gt 0) { $n = 1 }
        for ($b = 0; $b -lt $NB; $b++) { if ($b -lt $n) { $line.Add($d.Code) } else { $line.Add($null) } }
        $brows.Add($line.ToArray())
    }
    $totPct = $null; if ($selfTotal -gt 0) { $totPct = 1.0 }
    $totalValue = $null
    if ($hasSelfTime) { $totalValue = [math]::Round($selfTotal, 3) }
    $brows.Add(@($null, $breakdownTotalLabel, $null, $null, $nodes.Count, $totalValue, $totPct, $null))
    [void](Write-XlsxRows -Sheet $Ws -Row $bFirst -Col 1 -Rows $brows -AsText)
    $bLast = $bFirst + $brows.Count - 1
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 $script:ColTimeline -R2 $bLast -C2 ($after - 1) -NumFmt ';;;'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 2 -R2 ($bLast - 1) -C2 2 -FontColor $T.Sub
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 5 -R2 $bLast -C2 5 -NumFmt '0_)'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 6 -R2 $bLast -C2 6 -NumFmt '#,##0.0_)'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 7 -R2 $bLast -C2 7 -NumFmt '0.0%_)'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 8 -R2 $bLast -C2 8 -NumFmt '#,##0.0_)'
    Set-XRayNumericHeader $Ws ($bFirst - 1) 5 8
    Set-XlsxStyle -Sheet $Ws -R1 ($bFirst - 1) -C1 $script:ColTimeline -Indent 1
    Set-XlsxStyle -Sheet $Ws -R1 ($bFirst - 1) -C1 3 -R2 $bLast -C2 3 -HAlign 'center'
    Set-XRayHairlines $Ws $bFirst 1 $bLast ($after - 1) $T
    Set-XlsxStyle -Sheet $Ws -R1 $bLast -C1 1 -R2 $bLast -C2 ($after - 1) -Bold $true
    Set-XlsxBorder -Sheet $Ws -R1 $bLast -C1 1 -R2 $bLast -C2 ($after - 1) -EdgeMask 4 -Style 'thin' -Color $T.Rule
    $catAreas = [System.Collections.Generic.List[object]]::new()
    $statusAreas = [System.Collections.Generic.List[object]]::new()
    $barAreas = [System.Collections.Generic.List[object]]::new()
    $catAreas.Add([int[]]@($bFirst, $script:ColCat, ($bLast - 1), $script:ColCat))
    $barAreas.Add([int[]]@($bFirst, $script:ColTimeline, ($bLast - 1), ($after - 1)))
    $row = $bLast + 2

    # ---- DB 接続イベント
    $dbSection = $row
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'DB 接続イベント (プール借り受け・初期接続)' -Note 'トレースに記録された getConnection / connect などのサブセグメントだけを表示します (記録のない接続を推測で補いません)。' -LastCol $lastCol -Theme $T
    $row++
    $evRows = [System.Collections.Generic.List[object]]::new()
    foreach ($n in $an.DbEvents) { $evRows.Add($nodeRows[$n.Row - 1]) }
    if ($evRows.Count -eq 0) {
        $none = [System.Collections.Generic.List[object]]::new()
        $none.Add(@($null, '記録なし'))
        $none.Add(@($null, 'このトレースには DB プール借り受け (getConnection など) や物理接続 (connect など) のサブセグメントが記録されていません。'))
        $none.Add(@($null, '※ 標準の SQL 計装 (X-Ray SDK for Java の TracingDataSource など) はクエリのみを記録します。借り受け・初期接続を計測するにはデータソースや接続プールへの追加計装が必要です (詳細は README「DB 接続の表示」を参照)。'))
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $none -AsText)
        Set-XlsxStyle -Sheet $Ws -R1 $row -C1 2 -Bold $true
        Set-XlsxStyle -Sheet $Ws -R1 ($row + 1) -C1 2 -R2 ($row + 2) -C2 2 -FontColor $T.Sub
        $row = $row + 4
    } else {
        $ev = Write-XRayTimelineTable -Ws $Ws -Row $row -Rows $evRows -Model $Model -Buckets $NB -Theme $T -NameTitle '名前' -RoleOf $graph.RoleOf
        $catAreas.Add([int[]]@($ev.First, $script:ColCat, $ev.Last, $script:ColCat))
        $statusAreas.Add([int[]]@($ev.First, $script:ColStatus, $ev.Last, $script:ColStatus))
        $barAreas.Add([int[]]@($ev.First, $script:ColTimeline, $ev.Last, ($after - 1)))
        $row = $ev.Last + 2
    }

    # ---- タイムライン
    $timelineSection = $row
    $catNames = (@(Get-XRayCategoryDefs) | ForEach-Object { $_.Label }) -join '・'
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'セグメント タイムライン' -Note ('バーの色は処理の分類 ({0})、薄いグレーは終了時刻が不明な区間です。サービス名と DB 名の色は、トレースマップと同じく呼び出し元を示します。' -f $catNames) -LastCol $lastCol -Theme $T
    $row++
    $tlRows = [System.Collections.Generic.List[object]]::new()
    $comp = Get-XRayCompositeCodes $Model $NB
    $compLine = [object[]]::new(8 + $NB)
    $compLine[1] = '全体 (各時点で最も時間を占めた処理)'
    if ($null -ne $Model.TraceStart) { $compLine[5] = 0.0 }
    $compLine[6] = $measuredMs
    for ($b = 0; $b -lt $NB; $b++) { if ($comp[$b] -gt 0) { $compLine[8 + $b] = $comp[$b] } }
    $tlRows.Add($compLine)
    $tlRows.AddRange($nodeRows)
    $tl = Write-XRayTimelineTable -Ws $Ws -Row $row -Rows $tlRows -Model $Model -Buckets $NB -Theme $T -Composite -RoleOf $graph.RoleOf
    $tlHeaderRow = $row
    Set-XlsxBorder -Sheet $Ws -R1 $tl.First -C1 1 -R2 $tl.First -C2 $lastCol -EdgeMask 8 -Style 'thin' -Color $T.Rule
    $catAreas.Add([int[]]@($tl.First, $script:ColCat, $tl.Last, $script:ColCat))
    $statusAreas.Add([int[]]@($tl.First, $script:ColStatus, $tl.Last, $script:ColStatus))
    $barAreas.Add([int[]]@($tl.First, $script:ColTimeline, $tl.Last, ($after - 1)))
    $row = $tl.Last + 2

    # ---- エラー / 例外
    $errorSection = $row
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'エラー / 例外' -Note 'Fault・Error・Throttle のノード、および例外 (cause) が記録されたノードの一覧です (ステータスが OK でも例外記録があれば表示します)。No はタイムラインと対応しています。' -LastCol $lastCol -Theme $T
    $row++
    $eh = [System.Collections.Generic.List[object]]::new()
    $eh.Add(@('No', '名前', '分類', '状態', '例外の種類とメッセージ (次の行にスタックを先頭から最大 32 フレーム表示)'))
    [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $eh -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $row -C1 1 -C2 $lastCol -Theme $T
    $row++
    $errRows = [System.Collections.Generic.List[object]]::new()
    $IDict = [System.Collections.IDictionary]
    $exIndex = Get-XRayExceptionIndex $nodes
    foreach ($n in $nodes) {
        $nodeCause = $n.Doc['cause']
        if (($n.Status -eq 'OK' -or $n.Status -eq 'Pending') -and $nodeCause -isnot $IDict -and $nodeCause -isnot [string]) { continue }
        foreach ($e in @(Get-NodeErrorRows $n $exIndex -NoDetails:$NoDetails)) {
            if ($e.Recorded) {
                $msg = $e.Type
                if ($e.Message) { $msg = '{0} : {1}' -f $e.Type, $e.Message }
            } else {
                # 状態は隣の列にあるので繰り返さず、例外が記録されていないことを書く ("Fault" だけだと例外の名前に見える)
                $msg = '(例外の記録なし)'
                if ($e.CauseId) { $msg = '例外 ID {0} を参照 (このトレースに内容の記録なし)' -f $e.CauseId }
                if ($e.Message) { $msg = '{0} {1}' -f $e.Message, $msg }
            }
            $errRows.Add(@($n.Row, (ConvertTo-CellText $n.Name -SingleLine), $byKey[$n.Category].Label, $n.Status, (ConvertTo-CellText $msg -SingleLine)))
            if ($e.Stack) { $errRows.Add(@($null, $null, $null, $null, $null, (ConvertTo-CellText ('at ' + $e.Stack) -SingleLine))) }
        }
    }
    $eFirst = $row
    if ($errRows.Count -eq 0) {
        $errRows.Add(@($null, '記録されたエラー・例外はありません'))
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $errRows -AsText)
        Set-XlsxStyle -Sheet $Ws -R1 $row -C1 2 -FontColor $T.Sub
    } else {
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $errRows -AsText)
        $eLast = $row + $errRows.Count - 1
        Set-XRayHairlines $Ws $eFirst 1 $eLast $lastCol $T
        Set-XlsxStyle -Sheet $Ws -R1 $eFirst -C1 6 -R2 $eLast -C2 6 -FontColor $T.Sub -FontSize 9 -Italic $true
        Set-XlsxStyle -Sheet $Ws -R1 $eFirst -C1 3 -R2 $eLast -C2 4 -HAlign 'center'
        Set-XlsxStyle -Sheet $Ws -R1 $eFirst -C1 1 -R2 $eLast -C2 1 -HAlign 'center'
        $catAreas.Add([int[]]@($eFirst, 3, $eLast, 3))
        $statusAreas.Add([int[]]@($eFirst, 4, $eLast, 4))
    }
    $row += $errRows.Count + 1

    # ---- 詳細属性
    $detailSection = $row
    if ($NoDetails) {
        Write-XRaySectionTitle -Ws $Ws -Row $row -Text '詳細属性 (省略)' -Note '-NoDetails 指定により展開を省略しています。属性の確認には元の Raw data を参照するか、-NoDetails を外して再変換してください。' -LastCol $lastCol -Theme $T
    } else {
        Write-XRaySectionTitle -Ws $Ws -Row $row -Text '詳細属性' -Note 'http / aws / sql / annotations / metadata / cause などの全属性を「キー.パス」形式で展開しています。No はタイムラインと対応しています。' -LastCol $lastCol -Theme $T
        $row++
        $dh = [System.Collections.Generic.List[object]]::new()
        $dh.Add(@('No', '名前', '分類', 'キー', $null, $null, $null, $null, '値'))
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $dh -AsText -HeaderRows 1)
        Set-XRayHeaderRow -Ws $Ws -Row $row -C1 1 -C2 $lastCol -Theme $T
        $row++
        $needWrapCheck = $keyMax -gt $keyAvail
        $builtDetail = $null
        if ($script:XlsxSerializerReady) {
            $builtDetail = [XRayTool.DetailFlattener]::BuildDetailSection($nodes, $detailByNode, $script:XRayCategoryLabelByKey, $row, $keyAvail, $script:XRayDetailKeyMaxLines, $needWrapCheck, $keyWidths)
        }
        if ($null -ne $builtDetail) {
            if ($null -ne $builtDetail.Block) {
                $dFirst = $row
                $dLast = $dFirst + $builtDetail.Block.RowCount - 1
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 1 -R2 $dLast -C2 1 -NumFmt 'General'
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 2 -R2 $dLast -C2 9 -NumFmt '@'
                $Ws.RowBlocks.Add($builtDetail.Block)
                if ($dLast -gt $Ws.MaxRow) { $Ws.MaxRow = $dLast }
                if (9 -gt $Ws.MaxCol) { $Ws.MaxCol = 9 }
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 2 -R2 $dLast -C2 2 -Bold $true
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 4 -R2 $dLast -C2 4 -FontColor $T.Sub
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 3 -R2 $dLast -C2 3 -HAlign 'center'
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 1 -R2 $dLast -C2 1 -HAlign 'center'
                $catAreas.Add([int[]]@($dFirst, 3, $dLast, 3))
                if ($builtDetail.SepRows.Count -gt 0) {
                    Set-XlsxBorder -Sheet $Ws -Rows $builtDetail.SepRows -C1 1 -C2 $lastCol -EdgeMask 4 -Style 'hair' -Color $T.Hair
                }
                if ($builtDetail.WrapAbsRows.Count -gt 0) {
                    for ($wi = 0; $wi -lt $builtDetail.WrapAbsRows.Count; $wi++) {
                        $wr = $builtDetail.WrapAbsRows[$wi]
                        Add-XlsxMergeCell -Sheet $Ws -R1 $wr -C1 $script:ColStatus -C2 $script:ColSelf
                        Set-XlsxRowHeight -Sheet $Ws -Row $wr -Height ([math]::Max(15.0, $builtDetail.WrapLines[$wi] * $script:XRayWrapLinePt))
                    }
                    Set-XlsxStyle -Sheet $Ws -Rows $builtDetail.WrapAbsRows -C1 1 -C2 $script:ColTimeline -VAlign 'top'
                    Set-XlsxStyle -Sheet $Ws -Rows $builtDetail.WrapAbsRows -C1 $script:ColStatus -C2 $script:ColStatus -WrapText $true
                }
            }
        } else {
            # 行はループの出力として集める (PowerShell 7 では List への Add が 1 回 十数 µs かかる)。detailCount は集めた行の数
            $detailCount = 0
            $groupRows = [System.Collections.Generic.List[int]]::new()
            # D〜H に 1 行で入らないキーの行 (detailRows の位置) と折り返した行数。値 (I 列から右へ表示) の手前でキーが切れないよう、D〜H を結合して折り返す
            $wrapRows = [System.Collections.Generic.List[int]]::new()
            $wrapLines = [System.Collections.Generic.List[int]]::new()
            $detailRows = @(for ($ni = 0; $ni -lt $nodes.Count; $ni++) {
                    $n = $nodes[$ni]
                    $firstOfNode = $true
                    foreach ($kv in $detailByNode[$ni]) {
                        $key = [string]$kv[0]; $val = [string]$kv[1]
                        if ($key.Length -gt 32000 -or $key -match $rx) { $key = ConvertTo-CellText $key -SingleLine }
                        if ($val.Length -gt 32000 -or $val -match $rx) { $val = ConvertTo-CellText $val -SingleLine }
                        if ($needWrapCheck) {
                            $kw = $keyWidths[$key]
                            if ($null -eq $kw) { $kw = Get-XRayTextWidth $key }
                            if ($kw -gt $keyAvail) {
                                $wrapRows.Add($detailCount)
                                $wrapLines.Add([int][math]::Min($script:XRayDetailKeyMaxLines, [math]::Ceiling($kw / $keyAvail)))
                            }
                        }
                        if ($firstOfNode) {
                            $nm = [string]$n.Name
                            if ($nm.Length -gt 32000 -or $nm -match $rx) { $nm = ConvertTo-CellText $nm -SingleLine }
                            $groupRows.Add($detailCount)
                            , @($n.Row, $nm, $byKey[$n.Category].Label, $key, $null, $null, $null, $null, $val)
                            $firstOfNode = $false
                        } else {
                            , @($null, $null, $null, $key, $null, $null, $null, $null, $val)
                        }
                        $detailCount++
                    }
                })
            if ($detailRows.Count -gt 0) {
                $dFirst = $row
                [void](Write-XlsxRows -Sheet $Ws -Row $dFirst -Col 1 -Rows $detailRows -AsText)
                $dLast = $dFirst + $detailRows.Count - 1
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 2 -R2 $dLast -C2 2 -Bold $true
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 4 -R2 $dLast -C2 4 -FontColor $T.Sub
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 3 -R2 $dLast -C2 3 -HAlign 'center'
                Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 1 -R2 $dLast -C2 1 -HAlign 'center'
                $catAreas.Add([int[]]@($dFirst, 3, $dLast, 3))
                # ノード間の区切り線 (OpenXML 直接生成では件数上限なく高速に適用できる)
                $sepRows = [System.Collections.Generic.List[int]]::new()
                foreach ($g in $groupRows) { if ($g -gt 0) { $sepRows.Add($dFirst + $g) } }
                if ($sepRows.Count -gt 0) {
                    Set-XlsxBorder -Sheet $Ws -Rows $sepRows.ToArray() -C1 1 -C2 $lastCol -EdgeMask 4 -Style 'hair' -Color $T.Hair
                }
                # 長いキー: D〜H を結合して折り返し、行の高さを折り返した行数に合わせる (結合したセルは Excel が高さを自動で合わせない)。
                # 行数は XRayDetailKeyMaxLines までにし、それを超える分はセルの中に残す (セルの値は常に全文)
                if ($wrapRows.Count -gt 0) {
                    $wrapAbs = [int[]]::new($wrapRows.Count)
                    for ($wi = 0; $wi -lt $wrapRows.Count; $wi++) {
                        $wr = $dFirst + $wrapRows[$wi]
                        $wrapAbs[$wi] = $wr
                        Add-XlsxMergeCell -Sheet $Ws -R1 $wr -C1 $script:ColStatus -C2 $script:ColSelf
                        Set-XlsxRowHeight -Sheet $Ws -Row $wr -Height ([math]::Max(15.0, $wrapLines[$wi] * $script:XRayWrapLinePt))
                    }
                    Set-XlsxStyle -Sheet $Ws -Rows $wrapAbs -C1 1 -C2 $script:ColTimeline -VAlign 'top'
                    Set-XlsxStyle -Sheet $Ws -Rows $wrapAbs -C1 $script:ColStatus -C2 $script:ColStatus -WrapText $true
                }
            }
        }
    }

    # 条件付き書式 (各セクションの範囲をまとめて 1 グループとして設定)。規則はどのシートでも同じなので 1 回だけ作る
    if ($null -eq $script:XRayDetailCfRules) { $script:XRayDetailCfRules = @((ConvertTo-XlsxCfRules (Get-XRayCategoryRules $T)), (ConvertTo-XlsxCfRules (Get-XRayStatusRules $T)), (ConvertTo-XlsxCfRules (Get-XRayBarRules $T))) }
    Add-XlsxConditionalFormat -Sheet $Ws -Areas $catAreas -Rules $script:XRayDetailCfRules[0]
    Add-XlsxConditionalFormat -Sheet $Ws -Areas $statusAreas -Rules $script:XRayDetailCfRules[1]
    Add-XlsxConditionalFormat -Sheet $Ws -Areas $barAreas -Rules $script:XRayDetailCfRules[2]

    # 上部のリンク (Index へ戻る・各セクションへ移動・コンソール)
    $sheetRef = "#'" + $Ws.Name.Replace("'", "''") + "'!A"
    $links = [System.Collections.Generic.List[object]]::new()
    if (-not $NoIndex) { $links.Add((New-XRayLinkFormula "#'Index'!A1" 'Index に戻る')) } else { $links.Add($null) }
    $links.Add((New-XRayLinkFormula ($sheetRef + $timelineSection) 'タイムライン'))
    $links.Add((New-XRayLinkFormula ($sheetRef + $dbSection) 'DB接続'))
    $links.Add((New-XRayLinkFormula ($sheetRef + $errorSection) '例外'))
    if (-not $NoDetails) { $links.Add((New-XRayLinkFormula ($sheetRef + $detailSection) '詳細属性')) } else { $links.Add($null) }
    $consoleUrl = Get-XRayConsoleTraceUrl $Region $Model.TraceId
    if ($consoleUrl) { $links.Add((New-XRayLinkFormula $consoleUrl 'コンソール')) }
    $formulaCols = [int[]]::new($links.Count)
    for ($li = 0; $li -lt $links.Count; $li++) { $formulaCols[$li] = $li }
    $linkRows = [System.Collections.Generic.List[object]]::new()
    $linkRows.Add($links.ToArray())
    [void](Write-XlsxRows -Sheet $Ws -Row 4 -Col 2 -Rows $linkRows -AsText -FormulaColumns $formulaCols)

    if ($overall -ne 'OK' -and $T.StatusFill.ContainsKey($overall)) {
        $Ws.TabColor = ConvertTo-XlsxRgbHex $T.StatusFill[$overall]
    }
    Set-XlsxView -Sheet $Ws -SplitColumn 2

    # Index の分類ごとの自己時間 (3 桁に丸める)。ノードが 0 件の分類は 0、ノードはあるが自己時間を算出できない分類は空欄 ($null)
    $indexSelfMs = @{}
    foreach ($d in (Get-XRayCategoryDefs)) {
        $s = $st[$d.Key]
        $indexSelfMs[$d.Key] = $null
        if ($s.Count -eq 0 -or $s.SelfCount -gt 0) { $indexSelfMs[$d.Key] = [math]::Round($s.SelfMs, 3) }
    }
    return [pscustomobject]@{
        TraceId = $Model.TraceId; Start = (ConvertTo-LocalTimeText $Model.TraceStart); TotalMs = $measuredMs
        Segments = $segCount; Subsegments = $subCount; Faults = $faults; Errors = $errors; Throttles = $throttles; Pendings = $pendings
        Status = $overall; RootUrl = $rootUrl
        SelfMs = $indexSelfMs; DbConnects = $st['DbConnect'].Events
        TimelineRow = $tlHeaderRow
    }
}

function Write-IndexSheet {
    param($Wb, $Ws, $IndexRows, $Theme, [string]$Region)
    $T = $Theme
    Set-XlsxCell -Sheet $Ws -Row 1 -Col 1 -Value 'AWS X-Ray  トレース一覧' -AsText
    Set-XlsxStyle -Sheet $Ws -R1 1 -C1 1 -FontSize 9 -FontColor $T.Sub -Bold $true
    Set-XlsxCell -Sheet $Ws -Row 2 -Col 1 -Value ('{0} トレース' -f $IndexRows.Count) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 2 -C1 1 -FontSize 18 -Bold $true
    Set-XlsxRowHeight -Sheet $Ws -Row 2 -Height 30
    Set-XlsxCell -Sheet $Ws -Row 3 -Col 1 -Value ('作成 {0:yyyy-MM-dd HH:mm}   ·   シート名をクリックすると各トレース詳細へ移動します (トレースIDはコンソールを開きます)   ·   所要[ms] は経過時間、分類ごとの [ms] は自己時間の合計です。空欄は、その分類の処理はあるものの自己時間を算出できなかったことを示します。DB初期接続[件] は物理接続の新規作成と判定された件数です。' -f (Get-Date)) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 3 -C1 1 -FontColor $T.Sub

    # 列: トレースの情報 → 分類ごとの自己時間 (分類の定義 XRayCategoryDefs の順。見出しは IndexTitle) → DB 初期接続の件数 → ノード数 → URL・ファイル
    $noW = 5.0
    if ($IndexRows.Count -ge 1000) { $noW = 7.0 } elseif ($IndexRows.Count -ge 100) { $noW = 6.0 }
    $urlW = Get-XRayFitWidth (@('入口の URL') + @($IndexRows | ForEach-Object { $_.RootUrl })) 30 110 3
    $srcW = Get-XRayFitWidth (@('ソースファイル') + @($IndexRows | ForEach-Object { $_.Source })) 20 60 3
    $shW = Get-XRayFitWidth (@('シート') + @($IndexRows | ForEach-Object { $_.Sheet })) 16 34 3
    $heads = [System.Collections.Generic.List[string]]::new()
    $iw = [System.Collections.Generic.List[double]]::new()
    foreach ($h in @(@('No', $noW), @('シート', $shW), @('トレースID', 38), @('開始時刻 (ローカル)', 23), @('所要[ms]', 11), @('状態', 9))) { $heads.Add($h[0]); $iw.Add($h[1]) }
    $defs = @(Get-XRayCategoryDefs)
    $selfCol1 = $heads.Count + 1
    foreach ($d in $defs) { $heads.Add($d.IndexTitle); $iw.Add(12) }
    $selfCol2 = $heads.Count
    $connectCol = $heads.Count + 1
    $heads.Add('DB初期接続[件]'); $iw.Add(12)
    foreach ($h in @(@('セグメント', 6), @('サブセグメント', 6), @('Fault', 7), @('Error', 7), @('Throttle', 9), @('処理中', 8))) { $heads.Add($h[0]); $iw.Add($h[1]) }
    $faultCol = $heads.Count - 3
    $pendingCol = $heads.Count
    $heads.Add('入口の URL'); $iw.Add($urlW)
    $heads.Add('ソースファイル'); $iw.Add($srcW)
    $ncol = $heads.Count

    $hr = 5
    $hdr = [System.Collections.Generic.List[object]]::new()
    $hdr.Add($heads.ToArray())
    [void](Write-XlsxRows -Sheet $Ws -Row $hr -Col 1 -Rows $hdr -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $hr -C1 1 -C2 $ncol -Theme $T
    Set-XlsxRowHeight -Sheet $Ws -Row $hr -Height 22
    for ($k = 0; $k -lt $iw.Count; $k++) { $iw[$k] = [math]::Max([double]$iw[$k], (Get-XRayHeaderWidth $heads[$k])) }
    for ($k = 0; $k -lt $iw.Count; $k++) { Set-XlsxColumnWidth -Sheet $Ws -Col ($k + 1) -Width ([double]$iw[$k]) }
    if ($IndexRows.Count -eq 0) {
        Set-XlsxView -Sheet $Ws -SplitRow $hr
        return
    }
    $rows = [System.Collections.Generic.List[object]]::new()
    $n = 1
    foreach ($i in $IndexRows) {
        $sheetLink = New-XRayLinkFormula ("#'" + ([string]$i.Sheet).Replace("'", "''") + "'!A1") ([string]$i.Sheet)
        if (-not $sheetLink) { $sheetLink = [string]$i.Sheet }
        $idText = ConvertTo-CellText $i.TraceId -SingleLine
        $idCell = [string]$idText
        $traceUrl = Get-XRayConsoleTraceUrl $Region $i.TraceId
        if ($traceUrl) {
            $idLink = New-XRayLinkFormula $traceUrl $idText
            if ($idLink) { $idCell = $idLink }
        }
        $line = [System.Collections.Generic.List[object]]::new()
        foreach ($v in @($n, $sheetLink, $idCell, $i.Start, $i.TotalMs, $i.Status)) { $line.Add($v) }
        foreach ($d in $defs) { $line.Add($i.SelfMs[$d.Key]) }
        $line.Add($i.DbConnects)
        foreach ($v in @($i.Segments, $i.Subsegments, $i.Faults, $i.Errors, $i.Throttles, $i.Pendings)) { $line.Add($v) }
        $line.Add((ConvertTo-CellText $i.RootUrl -SingleLine))
        $line.Add((ConvertTo-CellText $i.Source -SingleLine))
        $rows.Add($line.ToArray())
        $n++
    }
    $first = $hr + 1
    [void](Write-XlsxRows -Sheet $Ws -Row $first -Col 1 -Rows $rows -AsText -FormulaColumns @(1, 2))
    $last = $first + $rows.Count - 1
    Set-XRayHairlines $Ws $first 1 $last $ncol $T
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 2 -R2 $last -C2 2 -FontColor $T.Ink
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 5 -R2 $last -C2 5 -NumFmt '#,##0.0_)'
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $selfCol1 -R2 $last -C2 $selfCol2 -NumFmt '#,##0.0_)'
    Set-XRayNumericHeader $Ws $hr 5 5
    Set-XRayNumericHeader $Ws $hr $selfCol1 $selfCol2
    Set-XlsxStyle -Sheet $Ws -R1 $hr -C1 1 -R2 $last -C2 1 -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $hr -C1 6 -R2 $last -C2 6 -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $hr -C1 $connectCol -R2 $last -C2 $pendingCol -HAlign 'center'
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, 6, $last, 6)) -Rules (Get-XRayStatusRules $T)
    # 初期接続が 1 件以上なら紫 (件数の列)
    $d = Get-XRayCategoryDef 'DbConnect'
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, $connectCol, $last, $connectCol)) -Rules @(
        [pscustomobject]@{ Operator = 5; Value = 0; Fill = (ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]); FontColor = $T.White; Bold = $true }
    )
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, $faultCol, $last, ($faultCol + 2))) -Rules @(
        [pscustomobject]@{ Operator = 5; Value = 0; Fill = $null; FontColor = $T.StatusFill['Fault']; Bold = $true }
    )
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, $pendingCol, $last, $pendingCol)) -Rules @(
        [pscustomobject]@{ Operator = 5; Value = 0; Fill = $null; FontColor = $T.StatusFill['Pending']; Bold = $true }
    )
    Set-XlsxAutoFilter -Sheet $Ws -R1 $hr -C1 1 -R2 $last -C2 $ncol
    Set-XlsxView -Sheet $Ws -SplitRow $hr
}

function Export-XRayTraceWorkbook {
    # Models: @{ SheetBase; Model } の一覧。OpenXML (.xlsx) として OutputPath へ書き出す (Stream を渡すと、ファイルの代わりにそこへ書く)。
    # RoleNames: 設定で指定したフロント・バック・クライアントのサービス名 @{ Front; Back; Client } (指定が無ければ名前と呼び出しの順で決める)
    param($Models, [string]$OutputPath, [int]$Buckets, [switch]$NoIndex, [switch]$NoDetails, [string]$Region, [switch]$ForcePowerShell, [switch]$NoTraceMap, $RoleNames = $null, [IO.Stream]$Stream)
    $T = Get-XRayTheme
    $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
    $used = [System.Collections.Generic.HashSet[string]]::new()
    $indexRows = [System.Collections.Generic.List[object]]::new()
    $indexSheet = $null
    if (-not $NoIndex) {
        $indexSheet = Add-XlsxWorksheet -Workbook $wb -Name 'Index'
        [void]$used.Add('index')
    }

    foreach ($item in $Models) {
        $sheetName = ConvertTo-SafeSheetName -Name $item.SheetBase -Used $used
        $ws = Add-XlsxWorksheet -Workbook $wb -Name $sheetName
        $info = Write-TraceSheet -Wb $wb -Ws $ws -Model $item.Model -BucketCount $Buckets -Theme $T -NoDetails:$NoDetails -NoIndex:$NoIndex -Region $Region -NoTraceMap:$NoTraceMap -RoleNames $RoleNames
        $info | Add-Member -NotePropertyName Sheet -NotePropertyValue $sheetName
        $info | Add-Member -NotePropertyName Source -NotePropertyValue $item.Model.SourceName
        $indexRows.Add($info)
        Write-Host ("  [出力] シート '{0}' : {1}" -f $sheetName, $item.Model.TraceId)
    }
    if ($null -ne $indexSheet) { Write-IndexSheet -Wb $wb -Ws $indexSheet -IndexRows $indexRows -Theme $T -Region $Region }
    $wb.ActiveSheetIndex = 0
    Save-XlsxWorkbook -Workbook $wb -Path $OutputPath -ForcePowerShell:$ForcePowerShell -Stream $Stream
    return $wb
}


# ================================================================ 初回実行ウォームアップ (旧 XRayWarmUp.ps1)
function Wait-WarmUpNative {
    param($Native)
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

function Invoke-XRayWarmUp {
    param([Threading.WaitHandle]$Ready, $Native, [ValidateSet('Map', 'Book', 'List')][string]$Part)
    if ($null -ne $Ready -and -not $Ready.WaitOne(30000)) { return }
    $T = Get-XRayTheme
    if ($Part -eq 'Map') {
        # 組み立てと配置は C# を使わないので、コンパイルを待たずに始める
        $script:XlsxSerializerReady = $false
        $graph = New-XRayTraceMapGraph (New-WarmUpModel)
        [void](Get-XRayTraceMapLayout $graph)
        if (-not (Wait-WarmUpNative $Native)) { return }
        $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
        $ws = Add-XlsxWorksheet -Workbook $wb -Name 'Map'
        [void](Write-XRayTraceMapSection -Ws $ws -Graph $graph -Row 5 -LastCol 54 -Theme $T)
        Save-XlsxWorkbook -Workbook $wb -Stream ([IO.MemoryStream]::new())
        return
    }

    # 表のあるシートを 1 枚書いて保存する (表側が最後に行う工程なので、先に済ませる)
    if (-not (Wait-WarmUpNative $Native)) { return }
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
}
