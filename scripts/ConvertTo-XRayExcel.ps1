<#
.SYNOPSIS
  X-Ray コンソールの「Raw data」JSON を Excel に変換する (1 トレース = 1 シート)。
.DESCRIPTION
  input\json フォルダ内の *.json を読み込み、トレースごとに 1 シートを出力する。
  シート構成: サマリ / 処理時間の内訳 (自己時間) / DB 接続イベント / セグメント タイムライン / エラー・例外 / 詳細属性
  タイムラインは処理の分類 (Java処理 / DBクエリ / DB借り受け / DB初期接続 / 外部・AWS / 初期化) で色分けする。
  先頭に一覧用 Index シートを付ける (-NoIndex で省略可)。
  AWS への接続は一切行わない。ローカルの JSON と Excel(COM) のみ使用。
#>
[CmdletBinding()]
param(
    [string]$InputDir,
    [string]$OutputPath,
    [int]$Buckets = 0,
    [double]$SlowBorrowMs = -1,
    [switch]$NoIndex,
    [switch]$Visible,
    # テスト用: Excel.Application の代わりに使うオブジェクトを返すスクリプトブロック (通常は指定しない)
    [scriptblock]$ExcelFactory,
    [switch]$Force,
    [switch]$NoDetails
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'XRayCommon.ps1')
. (Join-Path $PSScriptRoot 'XRayTraceWorkbook.ps1')

$inputWasExplicit = $PSBoundParameters.ContainsKey('InputDir')
$root = Get-ToolRoot
$cfg = Get-ToolConfig
if (-not $InputDir) { $InputDir = Join-Path (Join-Path $root 'input') 'json' }
if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_Trace_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
$OutputPath = Resolve-ToolPath $OutputPath
if (-not $ExcelFactory -and [IO.Path]::GetExtension($OutputPath) -ne '.xlsx') { throw '出力には .xlsx ファイルを指定してください。' }
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "既存の出力を上書きしません。別名を指定するか -Force を使ってください: $OutputPath" }
if ($Buckets -le 0) { $Buckets = [int]$cfg.TimelineBuckets }
if ($Buckets -lt 10) { $Buckets = 10 }
if ($Buckets -gt 200) { $Buckets = 200 }
if ($SlowBorrowMs -lt 0) { $SlowBorrowMs = [double]$cfg.SlowBorrowMs }
if ($SlowBorrowMs -lt 0) { $SlowBorrowMs = 0 }

# ================================================================ main
if (-not (Test-Path -LiteralPath $InputDir)) {
    # input\ は Git の管理対象外 (.gitignore) のため、取得直後は既定の input\json が存在しない。既定のときは作って案内する。
    if ($inputWasExplicit) { throw "入力フォルダがありません: $InputDir" }
    New-Item -ItemType Directory -Path $InputDir -Force | Out-Null
    Write-Host ("入力フォルダを作成しました: {0}" -f $InputDir)
}
$files = @(Get-ChildItem -LiteralPath $InputDir -Filter '*.json' -File | Sort-Object Name)
if ($files.Count -eq 0) {
    Write-Host "JSONファイルが見つかりません: $InputDir" -ForegroundColor Yellow
    Write-Host 'X-Rayトレース詳細の「Raw data」をコピーし、1_SaveRawJsonFromClipboard.bat で保存するか、手動で *.json として配置してください。'
    exit 1
}

$outDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

Write-Host ("対象JSON: {0} 件  (入力: {1})" -f $files.Count, $InputDir)

# 先にJSONを解析 (Excelは解析成功分があるときだけ起動)
$models = New-Object System.Collections.Generic.List[object]
$failed = New-Object System.Collections.Generic.List[string]
foreach ($f in $files) {
    try {
        $text = Read-ToolTextFile -Path $f.FullName
        $parsed = ConvertFrom-JsonText $text
        $traces = Get-TraceObjects $parsed
        $idx = 1
        $okCount = 0
        foreach ($t in $traces) {
            $name = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
            if ($traces.Count -gt 1) { $name = "${name}_$idx" }
            $idx++
            try {
                if ($t.Error) { throw $t.Error }
                $m = New-XRayTraceModel -TraceInfo $t -SourceName $f.Name
                if ($m.Nodes.Count -eq 0) { throw 'セグメントが含まれていません。' }
                [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs $SlowBorrowMs)
                $models.Add([pscustomobject]@{ SheetBase = $name; Model = $m })
                $okCount++
            } catch {
                $failed.Add(('{0} ({1})' -f $f.Name, $t.TraceId))
                Write-Warning ('{0} : トレース {1} : {2}' -f $f.Name, $t.TraceId, $_.Exception.Message)
            }
        }
        if ($okCount -gt 0) { Write-Host ("  [解析OK] {0} ({1}/{2} トレース)" -f $f.Name, $okCount, $traces.Count) }
    } catch {
        $failed.Add($f.Name)
        Write-Host ("  [解析NG] {0} : {1}" -f $f.Name, $_.Exception.Message) -ForegroundColor Red
    }
}
if ($models.Count -eq 0) { Write-Host '出力可能なトレースがありません。' -ForegroundColor Red; exit 2 }

Write-XRayReportFile -OutputPath $OutputPath -Force:$Force -ExcelFactory $ExcelFactory -WriteWorkbook {
    param($xl, $savePath)
    Export-XRayTraceWorkbook -Excel $xl -Models $models -OutputPath $savePath -Buckets $Buckets -NoIndex:$NoIndex -NoDetails:$NoDetails
}
Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
if ($failed.Count -gt 0) { Write-Host ("解析できなかったファイル: {0}" -f ($failed -join ', ')) -ForegroundColor Yellow }
if ($Visible) { Start-Process -FilePath $OutputPath }
if ($failed.Count -gt 0) { exit 3 }
exit 0
