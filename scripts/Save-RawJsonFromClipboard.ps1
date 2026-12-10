<#
.SYNOPSIS
  クリップボードの X-Ray「Raw data」JSON を input\json\<トレースID>.json として保存する。
.DESCRIPTION
  X-Ray トレース詳細画面の Raw data をコピー(Ctrl+C)してから実行する。
  Enter を押すたびにクリップボードを取り込むので、トレースを開いてはコピーして連続保存できる。
  q + Enter で終了。-Once を付けると 1 回だけ保存して終了。
#>
[CmdletBinding()]
param(
    [string]$OutputDir,
    [switch]$Once
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'XRayCommon.ps1')

$root = Get-ToolRoot
if (-not $OutputDir) { $OutputDir = Join-Path (Join-Path $root 'input') 'json' }
$OutputDir = Resolve-ToolPath $OutputDir
if (-not (Test-Path -LiteralPath $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

function Save-ClipboardJson {
    $text = Get-Clipboard -Raw
    if ([string]::IsNullOrWhiteSpace($text)) {
        Write-Host '  クリップボードが空です。X-Rayの Raw data をコピーしてください。' -ForegroundColor Yellow
        return $false
    }
    # 外側の括弧を維持する。解析失敗後に内側の配列やオブジェクトを拾うと、欠損データを正常として保存してしまう。
    $trim = $text.Trim() -replace '^[^\[\]{}]*\[JSON\]\s*', ''
    $brackets = [char[]]'{}[]'
    $start = $trim.IndexOfAny($brackets)
    if ($start -lt 0) {
        Write-Host '  JSONが見つかりません({ ... } または [ ... ] が見つかりません)。Raw data 全体をコピーしてください。' -ForegroundColor Yellow
        return $false
    }

    $json = $trim.Substring($start, $trim.LastIndexOfAny($brackets) - $start + 1)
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
        return $false
    }

    if ($traces.Count -gt 1) { $traceId = 'traces_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    if (-not $traceId) { $traceId = 'trace_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    $safe = ($traceId -replace '[^0-9A-Za-z\-_]', '_')
    $path = Resolve-ToolPath (Join-Path $OutputDir ($safe + '.json'))
    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    while ($true) {
        try { $file = [IO.File]::Open($path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write); break }
        catch [IO.IOException] {
            if (-not [IO.File]::Exists($path)) { throw }
            $suffix = [guid]::NewGuid().ToString('N').Substring(0, 8)
            $path = Resolve-ToolPath (Join-Path $OutputDir ("${safe}_$suffix.json"))
        }
    }
    $written = $false
    try { $file.Write($bytes, 0, $bytes.Length); $file.Flush(); $written = $true }
    finally {
        $file.Dispose()
        if (-not $written) { [IO.File]::Delete($path) }
    }
    Write-Host ("  保存しました: {0}" -f $path) -ForegroundColor Green
    return $true
}

Write-Host '=== X-Ray Raw data JSON をクリップボードから保存 ==='
Write-Host ("保存先: {0}" -f $OutputDir)
if ($Once) {
    if (Save-ClipboardJson) { exit 0 } else { exit 1 }
}
Write-Host 'X-Ray のトレース詳細で Raw data をコピー(Ctrl+C)してから Enter を押してください。'
Write-Host '(終了するときは q を入力して Enter)'
$count = 0
while ($true) {
    $in = Read-Host ('[{0}件保存済] コピーしたら Enter (終了: q + Enter)' -f $count)
    if ($in -match '^[qQ]') { break }
    if (Save-ClipboardJson) { $count++ }
}
Write-Host ("終了: {0} 件保存しました。" -f $count)
