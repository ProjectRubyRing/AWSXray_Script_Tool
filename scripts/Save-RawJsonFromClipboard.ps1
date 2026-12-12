<#
.SYNOPSIS
  クリップボードの X-Ray「Raw data」JSON とトレース一覧を input フォルダに保存する。
.DESCRIPTION
  既定 (自動取り込み): 起動したままブラウザでコピー (Ctrl+C) するだけで、内容を判定して保存する。
    - トレース詳細の Raw data (JSON)  → input\json\<トレースID>.json
    - トレース一覧の表 (行を選択してコピー) → input\tracelist\tracelist_<日時>.txt
    - 同じ内容は二重に保存しない (コピーし直しや Enter の押し直しで重複しない)。
    - Enter で現在のクリップボードを取り込み直す。q で終了。
  終了時、この実行で保存したファイルがあれば、それだけを Excel にするか尋ねる (-ConvertOnExit。Enter / Y で作成)。
  input フォルダに残っている以前のファイルは含めない。2_ / 3_ の .bat を別に起動する必要がない。
  -Manual: 従来どおり Enter を押したときだけ取り込む (終了時の Excel 化は同じ)。-Once: 1 回だけ取り込んで終了 (Excel 化は尋ねない)。
  自動取り込み中は、保存したときと取り込めなかったとき (JSON が途中で切れている等) に Windows の通知音を鳴らし、
  ウィンドウのタイトルに件数を表示する (ブラウザを見たまま結果が分かるように)。音は config.psd1 の ClipboardSound または -NoSound で止める。
  AWS への接続は行わない (クリップボードを読むだけ)。Excel 化はローカルの ConvertTo-XRayExcel.ps1 / Format-TraceList.ps1 を呼ぶ。
#>
[CmdletBinding()]
param(
    [string]$OutputDir,
    [string]$TraceListDir,
    [switch]$Once,
    [switch]$Manual,
    [ValidateRange(100, 10000)][int]$PollMs = 500,
    [switch]$NoSound,
    # 終了時に、この実行で保存したファイルだけを Excel にするか: Ask (尋ねる。既定) / Yes (尋ねずに作る) / No (作らない)
    [ValidateSet('Ask', 'Yes', 'No')][string]$ConvertOnExit = 'Ask',
    # 終了時に作る Excel の出力先フォルダ (既定: ツールの output フォルダ)
    [string]$ReportDir,
    # テスト用: クリップボードの代わりに文字列を返すスクリプトブロックと、自動取り込みの最大ポーリング回数 (通常は指定しない)
    [scriptblock]$ClipboardProvider,
    [int]$MaxPolls = 0,
    # テスト用: 終了時の Excel 化で Excel.Application の代わりに使うオブジェクトを返すスクリプトブロック (通常は指定しない)
    [scriptblock]$ExcelFactory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'XRayCommon.ps1')

$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $OutputDir) { $OutputDir = Join-Path (Join-Path $root 'input') 'json' }
if (-not $TraceListDir) { $TraceListDir = Join-Path (Join-Path $root 'input') 'tracelist' }
$OutputDir = Resolve-ToolPath $OutputDir
$TraceListDir = Resolve-ToolPath $TraceListDir
if (-not (Test-Path -LiteralPath $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null }

function Read-ClipboardText {
    if ($ClipboardProvider) { return [string](& $ClipboardProvider) }
    # 他のアプリがクリップボードを開いている瞬間は失敗するので、呼び出し側で次の機会に読み直す
    return [string](Get-Clipboard -Raw)
}

function Find-SameContentFile {
    # フォルダ内に同じバイト列のファイルがあればそのパスを返す (サイズが同じファイルだけ比較する)
    param([string]$Dir, [byte[]]$Bytes, [string]$Filter)
    foreach ($f in @(Get-ChildItem -LiteralPath $Dir -Filter $Filter -File -ErrorAction SilentlyContinue)) {
        if ($f.Length -ne $Bytes.Length) { continue }
        $other = [IO.File]::ReadAllBytes($f.FullName)
        if ([Collections.StructuralComparisons]::StructuralEqualityComparer.Equals($other, $Bytes)) { return $f.FullName }
    }
    return $null
}

function Save-NewFile {
    # 既存ファイルを上書きせずに保存する。同名があれば短いサフィックスを付ける。戻り値: 保存したパス
    param([string]$Dir, [string]$Stem, [string]$Ext, [byte[]]$Bytes)
    $path = Join-Path $Dir ($Stem + $Ext)
    $temp = Join-Path $Dir ('.xray-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        # 変換スクリプトが書き込み途中の .json / .txt を読まないよう、書き終えてから公開する。
        [IO.File]::WriteAllBytes($temp, $Bytes)
        try { [IO.File]::Move($temp, $path) }
        catch [IO.IOException] {
            if (-not [IO.File]::Exists($path)) { throw }
            $suffix = [guid]::NewGuid().ToString('N').Substring(0, 8)
            $path = Join-Path $Dir ("${Stem}_$suffix$Ext")
            [IO.File]::Move($temp, $path)
        }
    } finally {
        if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    }
    return $path
}

function Save-RawJsonText {
    # 戻り値: 'saved' / 'duplicate' / 'invalid'
    param([string]$Text)
    # 外側の括弧を維持する。解析失敗後に内側の配列やオブジェクトを拾うと、欠損データを正常として保存してしまう。
    $trim = $Text.Trim() -replace '^[^\[\]{}]*\[JSON\]\s*', ''
    $brackets = [char[]]'{}[]'
    $start = $trim.IndexOfAny($brackets)
    if ($start -lt 0) {
        Write-Host '  JSONが見つかりません({ ... } または [ ... ] が見つかりません)。Raw data 全体をコピーしてください。' -ForegroundColor Yellow
        return 'invalid'
    }
    $json = $trim.Substring($start, $trim.LastIndexOfAny($brackets) - $start + 1)
    $traceId = $null
    try {
        $traces = Get-TraceObjects (ConvertFrom-JsonText $json)
        foreach ($trace in $traces) {
            if ($trace.Error) { throw $trace.Error }
            if ($trace.Docs.Count -eq 0) { throw 'セグメントが含まれていません。' }
            $model = New-XRayTraceModel -TraceInfo $trace
            $traceId = $model.TraceId
        }
    } catch {
        Write-Host ("  X-RayのJSONとして解釈できません: {0}" -f $_.Exception.Message) -ForegroundColor Red
        Write-Host '  Raw data の表示欄で Ctrl+A → Ctrl+C を使い、先頭の { から末尾の } まで全体をコピーしてください。' -ForegroundColor Yellow
        return 'invalid'
    }

    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    $same = Find-SameContentFile -Dir $OutputDir -Bytes $bytes -Filter '*.json'
    if ($same) {
        Write-Host ("  保存済みです (同じ内容): {0}" -f $same) -ForegroundColor DarkGray
        return 'duplicate'
    }
    if ($traces.Count -gt 1) { $traceId = 'traces_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    if (-not $traceId) { $traceId = 'trace_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    $safe = ($traceId -replace '[^0-9A-Za-z\-_]', '_')
    $existsSameId = Test-Path -LiteralPath (Join-Path $OutputDir ($safe + '.json'))
    $path = Save-NewFile -Dir $OutputDir -Stem $safe -Ext '.json' -Bytes $bytes
    $script:SessionJson.Add($path)
    Write-Host ("  [Raw data] 保存しました: {0}" -f $path) -ForegroundColor Green
    if ($existsSameId) {
        Write-Host '  同じトレース ID で内容の異なるファイルがあります (処理中だったトレースの更新版など)。不要な方は削除してください。' -ForegroundColor Yellow
    }
    return 'saved'
}

function Save-TraceListText {
    param([string]$Text)
    # 一覧はメモ帳でも開けるよう UTF-8 (BOM 付き) で保存する。改行は CRLF に揃える。
    # タブは空欄の区切りなので、先頭と末尾では改行と BOM だけを除く。
    $body = ($Text.Trim([char[]]@("`r", "`n", [char]0xFEFF)) -split "\r?\n") -join "`r`n"
    $enc = [Text.UTF8Encoding]::new($true)
    $bytes = [byte[]]($enc.GetPreamble() + $enc.GetBytes($body + "`r`n"))
    # 一覧のフォルダは一覧を取り込んだときだけ作る
    if (-not (Test-Path -LiteralPath $TraceListDir)) { New-Item -ItemType Directory -Path $TraceListDir -Force | Out-Null }
    $same = Find-SameContentFile -Dir $TraceListDir -Bytes $bytes -Filter '*.txt'
    if ($same) {
        Write-Host ("  保存済みです (同じ内容): {0}" -f $same) -ForegroundColor DarkGray
        return 'duplicate'
    }
    $path = Save-NewFile -Dir $TraceListDir -Stem ('tracelist_{0:yyyyMMdd_HHmmss_fff}' -f (Get-Date)) -Ext '.txt' -Bytes $bytes
    $script:SessionLists.Add($path)
    Write-Host ("  [トレース一覧] 保存しました: {0}" -f $path) -ForegroundColor Green
    Write-Host '  一覧の Excel 化: 3_FormatTraceList.bat (input\tracelist のファイルをまとめて整形)' -ForegroundColor DarkGray
    return 'saved'
}

function Import-ClipboardText {
    # 戻り値: 'json' / 'tracelist' (保存した種類) / 'duplicate' / 'invalid' / 'ignored'
    param([string]$Text, [switch]$Quiet)
    if ([string]::IsNullOrWhiteSpace($Text)) {
        if (-not $Quiet) { Write-Host '  クリップボードが空です。X-Rayの Raw data またはトレース一覧をコピーしてください。' -ForegroundColor Yellow }
        return 'ignored'
    }
    $kind = Get-ClipboardContentKind $Text
    if ($kind -eq 'tracelist') {
        $r = Save-TraceListText $Text
        if ($r -eq 'saved') { return 'tracelist' }
        return $r
    }
    if ($kind -eq 'json') {
        $r = Save-RawJsonText $Text
        if ($r -eq 'saved') { return 'json' }
        return $r
    }
    if (-not $Quiet) {
        Write-Host '  X-Ray の Raw data (JSON) でもトレース一覧でもないため取り込みません。' -ForegroundColor Yellow
    } else {
        Write-Host '  (X-Ray のデータではないコピーを無視しました)' -ForegroundColor DarkGray
    }
    return 'ignored'
}

$script:Counts = @{ json = 0; tracelist = 0 }
function Add-Count { param([string]$Result) if ($script:Counts.ContainsKey($Result)) { $script:Counts[$Result]++ } }
function Get-CountText { return ('Raw data {0} 件 / 一覧 {1} 件' -f $script:Counts['json'], $script:Counts['tracelist']) }

# この実行で保存したファイル (終了時の Excel 化の対象。input フォルダの以前のファイルは含めない)
$script:SessionJson = [System.Collections.Generic.List[string]]::new()
$script:SessionLists = [System.Collections.Generic.List[string]]::new()

function Read-YesNo {
    # Enter / Y で $true。キー入力を読めない環境では $false (作らない)
    param([string]$Message, [switch]$UseKey)
    Write-Host $Message -ForegroundColor Cyan -NoNewline
    if ($UseKey) {
        try {
            while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) }   # 取り込み中に押されたキーは捨てる
            $k = [Console]::ReadKey($true)
            Write-Host ''
            return ($k.Key -eq [ConsoleKey]::Enter -or $k.KeyChar -eq 'y' -or $k.KeyChar -eq 'Y')
        } catch {
            Write-Host ''
            return $false
        }
    }
    $a = Read-Host
    return ([string]::IsNullOrWhiteSpace($a) -or $a.Trim() -match '^[yY]')
}

function Invoke-SessionConversion {
    # この実行で保存した一覧・Raw data だけを Excel にする。戻り値: 終了コード (0 = 成功または作らなかった)
    param([switch]$UseKey)
    $lists = @($script:SessionLists | Where-Object { [IO.File]::Exists($_) })
    $json = @($script:SessionJson | Where-Object { [IO.File]::Exists($_) })
    if ($lists.Count + $json.Count -eq 0) { return 0 }
    $hint = '  Excel にするときは 3_FormatTraceList.bat (一覧) / 2_ConvertJsonToExcel.bat (Raw data) を実行してください。'
    $mode = $ConvertOnExit
    # テスト (ClipboardProvider 指定) ではキー入力を待たない
    if ($mode -eq 'Ask' -and $ClipboardProvider) { $mode = 'No' }
    if ($mode -eq 'No') { Write-Host $hint -ForegroundColor DarkGray; return 0 }
    if ($mode -eq 'Ask') {
        $q = '今回保存した 一覧 {0} 件 / Raw data {1} 件 だけを Excel にしますか? [Enter / Y: する   N: しない] ' -f $lists.Count, $json.Count
        if (-not (Read-YesNo $q -UseKey:$UseKey)) { Write-Host $hint -ForegroundColor DarkGray; return 0 }
    }
    $common = @{}
    if ($ExcelFactory) { $common['ExcelFactory'] = $ExcelFactory }
    $outDir = $null
    if ($ReportDir) { $outDir = Resolve-ToolPath $ReportDir }
    $rc = 0
    # 一覧を先に作る (一覧のリンクから続けて Raw data を開けるように)
    $jobs = @(
        @{ Files = $lists; Script = 'Format-TraceList.ps1'; PathParam = 'InputPath'; Prefix = 'XRay_TraceList' },
        @{ Files = $json; Script = 'ConvertTo-XRayExcel.ps1'; PathParam = 'Path'; Prefix = 'XRay_Trace' }
    )
    foreach ($job in $jobs) {
        if ($job.Files.Count -eq 0) { continue }
        $p = @{} + $common
        $p[$job.PathParam] = [string[]]$job.Files
        if ($outDir) { $p['OutputPath'] = Join-Path $outDir ('{0}_{1:yyyyMMdd_HHmmss_fff}.xlsx' -f $job.Prefix, (Get-Date)) }
        try {
            $global:LASTEXITCODE = 0
            # 呼び出し先の出力は画面に出し、この関数の戻り値 (終了コード) に混ぜない
            & (Join-Path $PSScriptRoot $job.Script) @p | Out-Host
            if ($LASTEXITCODE -ne 0) { $rc = $LASTEXITCODE }
        } catch {
            Write-Host ("  Excel にできませんでした: {0}" -f $_.Exception.Message) -ForegroundColor Red
            $rc = 1
        }
    }
    return $rc
}

# 自動取り込み用の Windows API (クリップボードの更新番号・簡易編集モードの無効化) は XRayCommon.ps1 の Initialize-XRayClipboardWatch
$script:SoundOn = $false
function Invoke-WatchSound {
    # 保存できたとき / 取り込めなかったとき (JSON が途中で切れている等) に Windows の通知音を鳴らす
    param([string]$Result)
    if (-not $script:SoundOn) { return }
    try {
        if ($Result -eq 'json' -or $Result -eq 'tracelist') { [System.Media.SystemSounds]::Asterisk.Play() }
        elseif ($Result -eq 'invalid') { [System.Media.SystemSounds]::Hand.Play() }
    } catch { Write-Verbose $_.Exception.Message }
}

function Set-WatchTitle {
    # ブラウザを見ながらでも件数が分かるよう、ウィンドウのタイトル (タスクバー) に表示する
    param([string]$Title)
    try { $Host.UI.RawUI.WindowTitle = $Title } catch { Write-Verbose $_.Exception.Message }
}

Write-Host '=== X-Ray Raw data / トレース一覧 をクリップボードから保存 ==='
Write-Host ("保存先: {0}" -f $OutputDir)
Write-Host ("        {0} (トレース一覧)" -f $TraceListDir)
if ($Once) {
    $r = Import-ClipboardText (Read-ClipboardText)
    if ($r -in @('json', 'tracelist', 'duplicate')) { exit 0 } else { exit 1 }
}

# 自動取り込みはキー入力をブロックせずに調べる必要がある。入力がリダイレクトされている・ISE などで使えない場合は手動モードにする。
$canWatch = -not $Manual
if ($canWatch -and -not $ClipboardProvider) {
    try { [void][Console]::KeyAvailable } catch { $canWatch = $false }
}

if (-not $canWatch) {
    Write-Host 'X-Ray のトレース詳細で Raw data (またはトレース一覧) をコピー(Ctrl+C)してから Enter を押してください。'
    Write-Host '(終了するときは q を入力して Enter)'
    while ($true) {
        $in = Read-Host ('[{0}] コピーしたら Enter (終了: q + Enter)' -f (Get-CountText))
        if ($in -match '^[qQ]') { break }
        try { Add-Count (Import-ClipboardText (Read-ClipboardText)) }
        catch { Write-Warning ('取り込みに失敗しました: {0}' -f $_.Exception.Message) }
    }
    Write-Host ("終了: {0} を保存しました。" -f (Get-CountText))
    exit (Invoke-SessionConversion)
}

$useSequence = $false
if (-not $ClipboardProvider) {
    $useSequence = Initialize-XRayClipboardWatch
    $script:SoundOn = [bool]$cfg.ClipboardSound -and -not $NoSound
}
$quickEditMode = -1
if ($useSequence) { try { $quickEditMode = [XRayTool.ClipboardWatch]::DisableQuickEdit() } catch { Write-Verbose $_.Exception.Message } }
$originalTitle = $null
try { $originalTitle = $Host.UI.RawUI.WindowTitle } catch { Write-Verbose $_.Exception.Message }

Write-Host ''
Write-Host '自動取り込み中: ブラウザで Raw data やトレース一覧をコピー(Ctrl+C)するだけで保存します。この画面に戻る必要はありません。' -ForegroundColor Cyan
Write-Host '  Enter: 今のクリップボードを取り込み直す    q: 終了 (今回保存した分だけを続けて Excel にできます)' -ForegroundColor Cyan
if ($script:SoundOn) { Write-Host '  保存すると通知音が鳴り、取り込めなかったときは警告音が鳴ります (止める: config.psd1 の ClipboardSound = $false)' -ForegroundColor DarkGray }
$last = $null        # 最後に処理したクリップボードの文字列
$lastAt = [datetime]::MinValue
$lastSeq = $null     # 最後に読んだクリップボードの更新番号
$polls = 0
$force = $false
$quit = $false
try {
    Set-WatchTitle ('X-Ray 取り込み中 - {0} (q で終了)' -f (Get-CountText))
    while (-not $quit) {
        if (-not $ClipboardProvider) {
            while ([Console]::KeyAvailable) {
                $key = [Console]::ReadKey($true)
                if ($key.KeyChar -eq 'q' -or $key.KeyChar -eq 'Q' -or $key.Key -eq [ConsoleKey]::Escape) { $quit = $true; break }
                if ($key.Key -eq [ConsoleKey]::Enter) { $force = $true }
            }
            if ($quit) { break }
        }
        # 更新番号を使えるときは、番号が変わったときだけクリップボードを読む
        $seq = $null
        $changed = $true
        if ($useSequence -and -not $force) {
            $seq = [XRayTool.ClipboardWatch]::SequenceNumber()
            $changed = $seq -ne $lastSeq
        }
        if ($changed) {
            $text = $null
            # 他のアプリがクリップボードを開いている瞬間は失敗する。番号は更新せず、次の機会に読み直す
            try { $text = Read-ClipboardText } catch { Write-Verbose $_.Exception.Message }
            if ($null -ne $text) {
                if ($null -ne $seq) { $lastSeq = $seq }
                # 内容が同じでも、更新番号が変わった (コピーし直した) ときは取り込み直す (判定は Test-XRayClipboardImport)
                if (Test-XRayClipboardImport -Text $text -LastText $last -LastAt $lastAt -Now (Get-Date) -UseSequence:$useSequence -Force:$force) {
                    $last = $text
                    $lastAt = Get-Date
                    if ($force -or -not [string]::IsNullOrWhiteSpace($text)) {
                        Write-Host ('{0:HH:mm:ss} クリップボードが変わりました' -f (Get-Date))
                        try {
                            $result = Import-ClipboardText $text -Quiet:(-not $force)
                            Add-Count $result
                            Invoke-WatchSound $result
                            Write-Host ('  [{0}]' -f (Get-CountText)) -ForegroundColor DarkGray
                            Set-WatchTitle ('X-Ray 取り込み中 - {0} (q で終了)' -f (Get-CountText))
                        } catch {
                            Invoke-WatchSound 'invalid'
                            Write-Warning ('取り込みに失敗しました。原因を解消し、Enter で同じ内容を再試行できます。詳細: {0}' -f $_.Exception.Message)
                        }
                    }
                }
                $force = $false
            }
        }
        $polls++
        if ($MaxPolls -gt 0 -and $polls -ge $MaxPolls) { break }
        Start-Sleep -Milliseconds $PollMs
    }
} finally {
    if ($quickEditMode -ge 0) { try { [XRayTool.ClipboardWatch]::RestoreConsoleMode($quickEditMode) } catch { Write-Verbose $_.Exception.Message } }
    if ($null -ne $originalTitle) { Set-WatchTitle $originalTitle }
}
Write-Host ("終了: {0} を保存しました。" -f (Get-CountText))
exit (Invoke-SessionConversion -UseKey)
