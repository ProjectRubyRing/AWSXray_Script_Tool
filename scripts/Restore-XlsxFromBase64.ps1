<#
.SYNOPSIS
  Base64 テキストファイルから Excel ファイル(.xlsx)を復元する。
.DESCRIPTION
  既定: <ツールのルート>\XRay_Guide.xlsx.base64.txt  →  <ツールのルート>\XRay_Guide.xlsx
  このスクリプトは単体で動作する (他のファイルに依存しない)。
  Base64 テキストは改行・空白が入っていても復元できる。
.EXAMPLE
  .\Restore-XlsxFromBase64.ps1
.EXAMPLE
  .\Restore-XlsxFromBase64.ps1 -InputPath C:\work\guide.base64.txt -OutputPath C:\work\guide.xlsx -Force
#>
[CmdletBinding()]
param(
    [string]$InputPath,
    [string]$OutputPath,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (-not $InputPath) { $InputPath = Join-Path $root 'XRay_Guide.xlsx.base64.txt' }
if (-not $OutputPath) { $OutputPath = Join-Path $root 'XRay_Guide.xlsx' }

if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
    Write-Host "Base64ファイルが見つかりません: $InputPath" -ForegroundColor Red
    exit 1
}

$text = [System.IO.File]::ReadAllText($InputPath)
$clean = [regex]::Replace($text, '[^A-Za-z0-9+/=]', '')
if ($clean.Length -eq 0 -or ($clean.Length % 4) -ne 0) {
    Write-Host 'Base64として不正です(文字数が4の倍数ではありません)。ファイルが途中で切れていないか確認してください。' -ForegroundColor Red
    exit 2
}
try {
    $bytes = [System.Convert]::FromBase64String($clean)
} catch {
    Write-Host ("Base64のデコードに失敗しました: {0}" -f $_.Exception.Message) -ForegroundColor Red
    exit 2
}
# xlsx は ZIP 形式 (先頭 'PK')
if ($bytes.Length -lt 4 -or $bytes[0] -ne 0x50 -or $bytes[1] -ne 0x4B) {
    Write-Host '復元データが xlsx(ZIP) 形式ではありません。Base64ファイルの内容を確認してください。' -ForegroundColor Red
    exit 3
}

if ((Test-Path -LiteralPath $OutputPath) -and -not $Force) {
    $backup = '{0}.{1:yyyyMMdd_HHmmss}.bak' -f $OutputPath, (Get-Date)
    Move-Item -LiteralPath $OutputPath -Destination $backup
    Write-Host ("既存ファイルを退避しました: {0}" -f $backup) -ForegroundColor Yellow
}
$dir = Split-Path -Parent $OutputPath
if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
[System.IO.File]::WriteAllBytes($OutputPath, $bytes)

$hash = (Get-FileHash -LiteralPath $OutputPath -Algorithm SHA256).Hash
Write-Host ("復元しました: {0} ({1:N0} bytes)" -f $OutputPath, $bytes.Length) -ForegroundColor Green
Write-Host ("SHA256: {0}" -f $hash)
