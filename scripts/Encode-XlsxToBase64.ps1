<#
.SYNOPSIS
  Excel ファイル(.xlsx)を Base64 テキストにする (配布・持ち込み用)。
.DESCRIPTION
  既定: <ツールのルート>\XRay_Guide.xlsx → <ツールのルート>\XRay_Guide.xlsx.base64.txt (76文字で折り返し)
  復元は Restore-XlsxFromBase64.ps1 (または 4_RestoreExcelFromBase64.bat)。
#>
[CmdletBinding()]
param(
    [string]$InputPath,
    [string]$OutputPath,
    [int]$LineLength = 76
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (-not $InputPath) { $InputPath = Join-Path $root 'XRay_Guide.xlsx' }
if (-not $OutputPath) { $OutputPath = $InputPath + '.base64.txt' }
if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) { throw "入力ファイルがありません: $InputPath" }
if ($LineLength -lt 4) { throw 'LineLength は4以上にしてください。' }
$LineLength = $LineLength - ($LineLength % 4)

$bytes = [System.IO.File]::ReadAllBytes($InputPath)
$b64 = [System.Convert]::ToBase64String($bytes)
$sb = New-Object System.Text.StringBuilder
for ($i = 0; $i -lt $b64.Length; $i += $LineLength) {
    [void]$sb.Append($b64.Substring($i, [Math]::Min($LineLength, $b64.Length - $i))).Append("`r`n")
}
[System.IO.File]::WriteAllText($OutputPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding $false))
Write-Host ("作成しました: {0}" -f $OutputPath) -ForegroundColor Green
Write-Host ("元ファイル SHA256: {0}" -f (Get-FileHash -LiteralPath $InputPath -Algorithm SHA256).Hash)
