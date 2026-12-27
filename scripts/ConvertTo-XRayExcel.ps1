<#
.SYNOPSIS
  X-Ray コンソールの「Raw data」JSON を Excel に変換する (1 トレース = 1 シート)。
.DESCRIPTION
  input\json フォルダ内の *.json (メモ帳で保存した *.txt も可) を読み込み、トレースごとに 1 シートを出力する。
  ファイルやフォルダを 2_ConvertJsonToExcel.bat にドラッグ＆ドロップすると、それだけを変換する (-Path)。
  -Clipboard はクリップボードの Raw data だけを変換する。input\json を読み書きしない。
  同じ内容のファイルは 1 回だけ変換する。作成したブックは既定で Excel で開く (config.psd1 の OpenOutput / -NoOpen)。
  シート上部にトレースマップ (X-Ray コンソールのトレースマップを再現した呼び出し図) を描く (-NoTraceMap / config.psd1 の TraceMap で省略可)。
  シート構成: サマリ / 処理時間の内訳 (自己時間) / DB 接続イベント / セグメント タイムライン / エラー・例外 / 詳細属性
  タイムラインは処理の分類 (アプリ処理 / DBクエリ / DB借り受け / DB初期接続 / 外部・AWS / 初期化) で色分けする。
  アプリ処理はサービス自身の処理 (Java に限らない。Lambda の関数セグメントを含む。API Gateway や Lambda サービス自体は外部/AWS)。
  先頭に一覧用 Index シートを付ける (-NoIndex で省略可)。
  AWS への接続は一切行わない。ローカルの JSON から直接 .xlsx を生成し、Windows の Excel で開く。
#>
# 位置指定の引数はすべて -Path (ドラッグ＆ドロップしたファイル) として受け取る
[CmdletBinding(PositionalBinding = $false)]
param(
    [string]$InputDir,
    [switch]$Clipboard,
    # 変換するファイルまたはフォルダ (ドラッグ＆ドロップ用。指定すると InputDir の代わりに使う)
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)][string[]]$Path,
    [string]$OutputPath,
    [int]$Buckets = 0,
    [double]$SlowBorrowMs = -1,
    [switch]$NoIndex,
    [switch]$Visible,
    [switch]$Force,
    [switch]$NoDetails,
    # トレース詳細シートの上部にトレースマップ (サービス間の呼び出し図) を描かない
    [switch]$NoTraceMap,
    [switch]$NoOpen
)

$ErrorActionPreference = 'Stop'
# 性能: C# のコンパイルと、関数の初回の実行を裏で始めておき、その間に残りのスクリプトを読み込む (XRayNative.ps1、XRayWarmUp.ps1)。
# ここでは Join-Path などのコマンドを使わない (最初のコマンドで起きるモジュールの読み込みに 0.2〜0.4 秒かかり、裏で始めるのがその分遅れる)
. "$PSScriptRoot\XRayNative.ps1"
Start-XRayNativeCompile
Start-XRayWarmUp 'Map', 'Book'
. "$PSScriptRoot\XRayCommon.ps1"
. "$PSScriptRoot\XRayTraceWorkbook.ps1"
Open-XRayWarmUpGate

$inputWasExplicit = $PSBoundParameters.ContainsKey('InputDir')
if ($Clipboard -and ($inputWasExplicit -or $PSBoundParameters.ContainsKey('Path'))) {
    throw '-Clipboard と -InputDir または -Path は同時に指定できません。'
}
$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $script:RegionRx.IsMatch(([string]$cfg.Region).Trim())) { throw 'config.psd1 の Region に正しい AWS リージョン名を指定してください。' }
if (-not $InputDir) { $InputDir = Join-Path (Join-Path $root 'input') 'json' }
if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_Trace_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
$OutputPath = Resolve-ToolPath $OutputPath
if ([IO.Path]::GetExtension($OutputPath) -ne '.xlsx') { throw '出力には .xlsx ファイルを指定してください。' }
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "同じ名前のファイルが既にあります。別の名前を指定するか、上書きする場合は -Force を付けてください: $OutputPath" }
if ($Buckets -le 0) { $Buckets = [int][math]::Max(10.0, [math]::Min(200.0, [math]::Round([double]$cfg.TimelineBuckets))) }
if ($Buckets -lt 10) { $Buckets = 10 }
if ($Buckets -gt 200) { $Buckets = 200 }
if ($SlowBorrowMs -lt 0) { $SlowBorrowMs = [double]$cfg.SlowBorrowMs }
if ($SlowBorrowMs -lt 0) { $SlowBorrowMs = 0 }

# ================================================================ main
$files = [System.Collections.Generic.List[object]]::new()
$inputLabel = $InputDir
$failed = [System.Collections.Generic.List[string]]::new()
$isJsonLike = { param($f) $f.Extension -in @('.json', '.txt') }
if ($Clipboard) {
    $inputLabel = 'クリップボード'
    $files.Add([pscustomobject]@{ Name = 'クリップボード' })
} elseif ($Path) {
    # ドラッグ＆ドロップ / 明示指定: ファイルはそのまま、フォルダは直下の *.json / *.txt (同一パスは重複除外)
    $inputLabel = ($Path -join ', ')
    $seenPaths = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $Path) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        $full = Resolve-ToolPath $p.Trim().Trim('"')
        if (Test-Path -LiteralPath $full -PathType Container) {
            foreach ($f in @(Get-ChildItem -LiteralPath $full -File | Where-Object { & $isJsonLike $_ } | Sort-Object Name)) {
                if ($seenPaths.Add($f.FullName)) { $files.Add($f) }
            }
        } elseif (Test-Path -LiteralPath $full -PathType Leaf) {
            $item = Get-Item -LiteralPath $full
            if ($seenPaths.Add($item.FullName)) { $files.Add($item) }
        } else {
            $failed.Add($full)
            Write-Warning "ファイルまたはフォルダが見つかりません: $full"
        }
    }
    if ($files.Count -eq 0) { Write-Host '変換できるファイル (*.json / *.txt) がありません。' -ForegroundColor Yellow; exit 1 }
} else {
    if (-not (Test-Path -LiteralPath $InputDir)) {
        # input\ は Git の管理対象外 (.gitignore) のため、取得直後は既定の input\json が存在しない。既定のときは作って案内する。
        if ($inputWasExplicit) { throw "入力フォルダがありません: $InputDir" }
        New-Item -ItemType Directory -Path $InputDir -Force | Out-Null
        Write-Host ("入力フォルダを作成しました: {0}" -f $InputDir)
    }
    # メモ帳で「名前を付けて保存」すると既定で .txt になるため、*.txt も Raw data として読む
    foreach ($f in @(Get-ChildItem -LiteralPath $InputDir -File | Where-Object { & $isJsonLike $_ } | Sort-Object Name)) { $files.Add($f) }
    if ($files.Count -eq 0) {
        Write-Host "JSON ファイルが見つかりません: $InputDir" -ForegroundColor Yellow
        Write-Host 'X-Ray のトレース詳細で「Raw data」をコピーし、1_SaveRawJsonFromClipboard.bat で保存するか、*.json ファイルとしてこのフォルダに置いてください。'
        Write-Host '(ファイルやフォルダを 2_ConvertJsonToExcel.bat にドラッグ＆ドロップしても変換できます)'
        exit 1
    }
}

$outDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

Write-Host ("対象の JSON: {0} 件  (入力: {1})" -f $files.Count, $inputLabel)

# 先にJSONを解析 (解析成功分があるときだけブックを書き出す)
$models = [System.Collections.Generic.List[object]]::new()
$seenHashes = @{}
$seenTraceIds = @{}
$sha = [System.Security.Cryptography.SHA256]::Create()
try {
    foreach ($f in $files) {
        try {
            if ($Clipboard) {
                $clip = Get-Clipboard -Raw
                if ([string]::IsNullOrWhiteSpace($clip)) {
                    throw 'クリップボードが空です。X-Ray のトレース詳細で「Raw data」全体をコピーしてから再実行してください。'
                }
                if ((Get-ClipboardContentKind $clip) -eq 'tracelist') {
                    throw 'トレース一覧のようです。3_FormatTraceList_Clipboard.bat で整形してください。'
                }
                $text = Get-XRayClipboardJsonText $clip
            } else {
                $bytes = [IO.File]::ReadAllBytes($f.FullName)
                $text = ConvertFrom-ToolTextBytes -Bytes $bytes -Path $f.FullName
                # BOM の有無や UTF-16 / ANSI で保存し直しただけの同じ Raw data は 1 回だけ変換する
                if ($files.Count -gt 1) {
                    $hash = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text)))
                    if ($seenHashes.ContainsKey($hash)) {
                        Write-Host ("  [スキップ] {0} : {1} と同じ内容" -f $f.Name, $seenHashes[$hash]) -ForegroundColor DarkGray
                        continue
                    }
                    $seenHashes[$hash] = $f.Name
                }
            }
            # よくある取り違え: トレース一覧 (input\tracelist 用) を Raw data として渡した。JSON の解析エラーではなく正しい手順を案内する
            if (-not $Clipboard -and (Get-ClipboardContentKind $text) -eq 'tracelist') {
                $failed.Add($f.Name)
                Write-Host ("  [読み込み失敗] {0} : トレース一覧のようです。input\tracelist に置いて 3_FormatTraceList.bat で整形してください。" -f $f.Name) -ForegroundColor Red
                continue
            }
            $parsed = ConvertFrom-JsonText $text
            $traces = Get-TraceObjects $parsed
            $idx = 1
            $okCount = 0
            foreach ($t in $traces) {
                # <トレースID>.json (1_ の保存名) は ID の末尾 24 桁をシート名にする (コンソールの一覧の省略表示と同じ末尾で探せる)
                $name = Get-XRaySheetBaseName ([System.IO.Path]::GetFileNameWithoutExtension($f.Name))
                if ($traces.Count -gt 1) { $name = "${name}_$idx" }
                $idx++
                try {
                    if ($t.Error) { throw $t.Error }
                    $m = New-XRayTraceModel -TraceInfo $t -SourceName $f.Name
                    if ($m.Nodes.Count -eq 0) { throw 'セグメントが含まれていません。' }
                    if ($Clipboard -and $script:IdFullRx.IsMatch([string]$m.TraceId)) {
                        $name = Get-XRaySheetBaseName $m.TraceId
                    }
                    [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs $SlowBorrowMs)
                    if ($m.TraceId -and $seenTraceIds.ContainsKey($m.TraceId)) {
                        # 内容が異なる同一トレース (処理中に取得した版と完了後の版など)。どちらも出力し、取り違えないよう知らせる
                        Write-Warning ('{0} : トレース {1} は {2} にもあります (内容が異なるため両方出力します)。' -f $f.Name, $m.TraceId, $seenTraceIds[$m.TraceId])
                    } elseif ($m.TraceId) { $seenTraceIds[$m.TraceId] = $f.Name }
                    $models.Add([pscustomobject]@{ SheetBase = $name; Model = $m })
                    $okCount++
                } catch {
                    $failed.Add(('{0} ({1})' -f $f.Name, $t.TraceId))
                    Write-Warning ('{0} : トレース {1} : {2}' -f $f.Name, $t.TraceId, $_.Exception.Message)
                }
            }
            if ($okCount -gt 0) { Write-Host ("  [読み込み] {0} ({1}/{2} トレース)" -f $f.Name, $okCount, $traces.Count) }
        } catch {
            $failed.Add($f.Name)
            Write-Host ("  [読み込み失敗] {0} : {1}" -f $f.Name, $_.Exception.Message) -ForegroundColor Red
        }
    }
} finally {
    $sha.Dispose()
}
if ($models.Count -eq 0) { Write-Host '読み込めたトレースがないため、ブックを作成しませんでした。理由は上のメッセージを確認してください。' -ForegroundColor Red; exit 2 }

$OutputPath = Write-XRayReportFile -OutputPath $OutputPath -Force:$Force -WriteWorkbook {
    param($savePath)
    [void](Export-XRayTraceWorkbook -Models $models -OutputPath $savePath -Buckets $Buckets -NoIndex:$NoIndex -NoDetails:$NoDetails -NoTraceMap:($NoTraceMap -or -not [bool]$cfg.TraceMap) -Region ([string]$cfg.Region) `
            -RoleNames @{ Front = $cfg.FrontServices; Back = $cfg.BackServices; Client = $cfg.ClientServices })
}
Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
if ($failed.Count -gt 0) { Write-Host ("処理できなかった入力: {0}" -f ($failed -join ', ')) -ForegroundColor Yellow }
# -Visible は従来の引数 (常に開く)
if ($Visible -or (-not $NoOpen -and [bool]$cfg.OpenOutput)) { Open-XRayOutput $OutputPath }
if ($failed.Count -gt 0) { exit 3 }
exit 0
