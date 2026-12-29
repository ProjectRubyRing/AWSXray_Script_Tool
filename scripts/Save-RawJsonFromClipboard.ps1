<#
.SYNOPSIS
  クリップボードの X-Ray「Raw data」JSON とトレース一覧を input フォルダに保存する。
.DESCRIPTION
  既定 (自動取り込み): 起動したままブラウザでコピー (Ctrl+C) するだけで、内容を判定して保存する。
    - トレース詳細の Raw data (JSON)  → input\json\<トレースID>.json
    - トレース一覧の表 (行を選択してコピー) → input\tracelist\tracelist_<日時>.txt
    - 同じ内容は二重に保存しない (コピーし直しや Enter の押し直しで重複しない)。
    - Enter で現在のクリップボードを取り込み直す。q で終了。
  -Manual: 従来どおり Enter を押したときだけ取り込む。-Once: 1 回だけ取り込んで終了。
  自動取り込み中は、保存したとき、同じ内容が保存済みのとき、取り込めなかったとき (JSON が途中で切れている等) に
  それぞれ違う Windows の通知音を鳴らし、ウィンドウのタイトルに件数を表示する (ブラウザを見たまま結果が分かるように)。
  音は config.psd1 の ClipboardSound または -NoSound で止める。
  AWS への接続は行わない (クリップボードを読むだけ)。
#>
[CmdletBinding()]
param(
    [string]$OutputDir,
    [string]$TraceListDir,
    [switch]$Once,
    [switch]$Manual,
    [ValidateRange(100, 10000)][int]$PollMs = 500,
    [switch]$NoSound,
    # テスト用: クリップボードの代わりに文字列を返すスクリプトブロックと、自動取り込みの最大ポーリング回数 (通常は指定しない)
    [scriptblock]$ClipboardProvider,
    [int]$MaxPolls = 0,
    # テスト用: ClipboardProvider と組み合わせ、クリップボードの更新番号の代わりに数値を返すスクリプトブロック (通常は指定しない)
    [scriptblock]$SequenceProvider
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\XRayCommon.ps1"

$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $OutputDir) { $OutputDir = Join-Path (Join-Path $root 'input') 'json' }
if (-not $TraceListDir) { $TraceListDir = Join-Path (Join-Path $root 'input') 'tracelist' }
$OutputDir = Resolve-ToolPath $OutputDir
$TraceListDir = Resolve-ToolPath $TraceListDir
if (-not (Test-Path -LiteralPath $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null }

function Read-ClipboardText {
    # 戻り値: クリップボードの文字列。自動取り込み (-Watch) で他のアプリ (書き込み中のブラウザ等) がクリップボードを
    # 開いていて読めないときは $null を返し、呼び出し側が更新番号を進めずに次の機会に読み直す。
    param([switch]$Watch)
    if ($ClipboardProvider) {
        $v = & $ClipboardProvider
        if ($Watch -and $null -eq $v) { return $null }
        return [string]$v
    }
    # Get-Clipboard は読めなかったときも空文字を返す (失敗と区別できない)。自動取り込みでは Win32 API で直接読む。
    if ($Watch -and $script:XRayClipboardDirectRead) { return [XRayTool.ClipboardWatch]::TryReadText(3, 20) }
    return [string](Get-Clipboard -Raw)
}

function Find-SameContentFile {
    # フォルダ内に同じバイト列のファイルがあればそのパスを返す (サイズが同じファイルだけ比較する)
    param([string]$Dir, [byte[]]$Bytes, [string]$Filter)
    # StructuralEqualityComparer は 1 バイトずつ比較するため数 MB で 0.5 秒以上かかり、その間は監視ループが止まる。
    # Base64 文字列 (バイト列と 1 対 1) の序数比較で、同じ結果をまとめて比較する。
    $key = $null
    foreach ($f in @(Get-ChildItem -LiteralPath $Dir -Filter $Filter -File -ErrorAction SilentlyContinue)) {
        if ($f.Length -ne $Bytes.Length) { continue }
        $other = [IO.File]::ReadAllBytes($f.FullName)
        if ($other.Length -ne $Bytes.Length) { continue }
        if ($null -eq $key) { $key = [Convert]::ToBase64String($Bytes) }
        if ([string]::Equals($key, [Convert]::ToBase64String($other), [StringComparison]::Ordinal)) { return $f.FullName }
    }
    return $null
}

function Save-NewFile {
    # 既存ファイルを上書きせずに保存する。同名があれば短いサフィックスを付ける。戻り値: 保存したパス
    param([string]$Dir, [string]$Stem, [string]$Ext, [byte[]]$Bytes)
    if ($Stem.Length -gt 100) { $Stem = $Stem.Substring(0, 100) }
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
    $traceId = $null
    try {
        $json = Get-XRayClipboardJsonText $Text
        $traces = Get-TraceObjects (ConvertFrom-JsonText $json)
        foreach ($trace in $traces) {
            if ($trace.Error) { throw $trace.Error }
            if ($trace.Docs.Count -eq 0) { throw 'セグメントが含まれていません。' }
            $traceId = Get-XRayTraceIdFast -TraceInfo $trace
        }
    } catch {
        Write-Host ("  Raw data (JSON) として読み取れません: {0}" -f $_.Exception.Message) -ForegroundColor Red
        Write-Host '  Raw data の表示欄で Ctrl+A → Ctrl+C を使い、先頭の { から末尾の } まで全体をコピーしてください。' -ForegroundColor Yellow
        return 'invalid'
    }

    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    $same = Find-SameContentFile -Dir $OutputDir -Bytes $bytes -Filter '*.json'
    if (-not $same) { $same = Find-SameContentFile -Dir $OutputDir -Bytes $bytes -Filter '*.txt' }
    if ($same) {
        Write-Host ("  保存済みです (同じ内容): {0}" -f $same) -ForegroundColor DarkGray
        return 'duplicate'
    }
    if ($traces.Count -gt 1) { $traceId = 'traces_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    if (-not $traceId) { $traceId = 'trace_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    $safe = ($traceId -replace '[^0-9A-Za-z\-_]', '_')
    if ($safe.Length -gt 100) { $safe = $safe.Substring(0, 100) }
    $existsSameId = Test-Path -LiteralPath (Join-Path $OutputDir ($safe + '.json'))
    $path = Save-NewFile -Dir $OutputDir -Stem $safe -Ext '.json' -Bytes $bytes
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
    Write-Host ("  [トレース一覧] 保存しました: {0}" -f $path) -ForegroundColor Green
    Write-Host '  一覧の Excel 化: 3_FormatTraceList.bat (input\tracelist のファイルをまとめて整形)' -ForegroundColor DarkGray
    return 'saved'
}

function Import-ClipboardText {
    # 戻り値: 'json' / 'tracelist' (保存した種類) / 'duplicate' / 'invalid' / 'ignored'
    param([string]$Text, [switch]$Quiet)
    if ([string]::IsNullOrWhiteSpace($Text)) {
        if (-not $Quiet) { Write-Host '  クリップボードが空です。X-Ray の Raw data またはトレース一覧をコピーしてください。' -ForegroundColor Yellow }
        return 'ignored'
    }
    $kind = Get-ClipboardContentKind $Text
    # 自動取り込みでは、X-Ray のキーを含まない JSON やプログラムの一部 ({ や " を含むコピー) は「その他」として無視する (警告音も鳴らさない)
    if ($Quiet -and $kind -eq 'json' -and -not (Test-XRayRawDataText $Text)) { $kind = $null }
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

# 自動取り込み用の Windows API (クリップボードの更新番号・簡易編集モードの無効化) は XRayCommon.ps1 の Initialize-XRayClipboardWatch
$script:SoundOn = $false
function Invoke-WatchSound {
    # 保存できたとき / 取り込めなかったとき (JSON が途中で切れている等) に Windows の通知音を鳴らす
    param([string]$Result)
    if (-not $script:SoundOn) { return }
    try {
        if ($Result -eq 'json' -or $Result -eq 'tracelist') { [System.Media.SystemSounds]::Asterisk.Play() }
        elseif ($Result -eq 'duplicate') { [System.Media.SystemSounds]::Exclamation.Play() }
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
    exit 0
}

$useSequence = $false
$script:XRayClipboardDirectRead = $false
if (-not $ClipboardProvider) {
    $useSequence = Initialize-XRayClipboardWatch
    $script:SoundOn = [bool]$cfg.ClipboardSound -and -not $NoSound
} elseif ($SequenceProvider) {
    $useSequence = $true
}
$quickEditMode = -1
if ($useSequence -and -not $ClipboardProvider) { try { $quickEditMode = [XRayTool.ClipboardWatch]::DisableQuickEdit() } catch { Write-Verbose $_.Exception.Message } }
$originalTitle = $null
try { $originalTitle = $Host.UI.RawUI.WindowTitle } catch { Write-Verbose $_.Exception.Message }

Write-Host ''
Write-Host '自動取り込み中: ブラウザで Raw data やトレース一覧をコピー(Ctrl+C)するだけで保存します。この画面に戻る必要はありません。' -ForegroundColor Cyan
Write-Host '  Enter: 今のクリップボードを取り込み直す    q: 終了' -ForegroundColor Cyan
if ($script:SoundOn) { Write-Host '  保存すると通知音、保存済みの内容は別の音、取り込めなかったときは警告音が鳴ります (止める: config.psd1 の ClipboardSound = $false)' -ForegroundColor DarkGray }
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
        if ($useSequence) {
            $seq = if ($SequenceProvider) { [uint32](& $SequenceProvider) } else { [XRayTool.ClipboardWatch]::SequenceNumber() }
            if (-not $force) { $changed = $seq -ne $lastSeq }
        }
        if ($changed) {
            $text = $null
            # 他のアプリ (書き込み中のブラウザ等) がクリップボードを開いている瞬間は読めない ($null)。番号は更新せず、次の機会に読み直す
            try { $text = Read-ClipboardText -Watch } catch { Write-Verbose $_.Exception.Message }
            if ($null -ne $text) {
                if ($null -ne $seq) { $lastSeq = $seq }
                # 内容が同じでも、更新番号が変わった (コピーし直した) ときは取り込み直す (判定は Test-XRayClipboardImport)
                if (Test-XRayClipboardImport -Text $text -LastText $last -LastAt $lastAt -Now (Get-Date) -UseSequence:$useSequence -Force:$force) {
                    $last = $text
                    $lastAt = Get-Date
                    if ($force -or -not [string]::IsNullOrWhiteSpace($text)) {
                        $watchMsg = if ($force) { 'クリップボードを再取り込みします' } else { 'クリップボードが変わりました' }
                        Write-Host ('{0:HH:mm:ss} {1}' -f (Get-Date), $watchMsg)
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
exit 0
