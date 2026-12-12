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
  自動取り込み中は、保存したときと取り込めなかったとき (JSON が途中で切れている等) に Windows の通知音を鳴らし、
  ウィンドウのタイトルに件数を表示する (ブラウザを見たまま結果が分かるように)。音は config.psd1 の ClipboardSound または -NoSound で止める。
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
    [int]$MaxPolls = 0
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
    exit 0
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
Write-Host '  Enter: 今のクリップボードを取り込み直す    q: 終了' -ForegroundColor Cyan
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
exit 0
