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

function Get-JsonCandidates {
    # クリップボード文字列から JSON 候補を取り出す。
    # 先頭に "Raw data [JSON] { ... }" のような角括弧ラベルが混ざっていても { ... } を正しく抽出できるようにする。
    param([string]$Trimmed)
    $cands = New-Object System.Collections.Generic.List[string]
    if ($Trimmed.StartsWith('{') -or $Trimmed.StartsWith('[')) { $cands.Add($Trimmed) }
    foreach ($pair in @(@('{', '}'), @('[', ']'))) {
        $open = $Trimmed.IndexOf([char]$pair[0])
        $close = $Trimmed.LastIndexOf([char]$pair[1])
        if ($open -ge 0 -and $close -gt $open) {
            $sub = $Trimmed.Substring($open, $close - $open + 1)
            if (-not $cands.Contains($sub)) { $cands.Add($sub) }
        }
    }
    return , $cands
}

function Save-ClipboardJson {
    $text = Get-Clipboard -Raw
    if ([string]::IsNullOrWhiteSpace($text)) {
        Write-Host '  クリップボードが空です。X-Rayの Raw data をコピーしてください。' -ForegroundColor Yellow
        return $false
    }
    $trim = $text.Trim()
    $cands = Get-JsonCandidates $trim
    if ($cands.Count -eq 0) {
        Write-Host '  JSONが見つかりません({ ... } または [ ... ] が見つかりません)。Raw data 全体をコピーしてください。' -ForegroundColor Yellow
        return $false
    }

    $json = $null
    $traces = $null
    $lastErr = $null
    foreach ($cand in $cands) {
        try {
            $parsed = ConvertFrom-JsonText $cand
            $t = Get-TraceObjects $parsed
            foreach ($trace in $t) {
                if ($trace.Error) { throw $trace.Error }
                if ($trace.Docs.Count -eq 0) { throw 'セグメントが含まれていません。' }
                [void](New-XRayTraceModel -TraceInfo $trace)
            }
            $json = $cand
            $traces = $t
            break
        } catch {
            $lastErr = $_.Exception.Message
        }
    }
    if ($null -eq $traces) {
        Write-Host ("  X-RayのJSONとして解釈できません: {0}" -f $lastErr) -ForegroundColor Red
        return $false
    }

    $traceId = [string]$traces[0].TraceId
    if (-not $traceId -and $traces[0].Docs.Count -gt 0) { $traceId = [string](Get-Val $traces[0].Docs[0] 'trace_id') }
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
