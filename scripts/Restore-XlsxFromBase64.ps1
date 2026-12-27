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

function Get-Sha256Hex {
    # Get-FileHash と同じ SHA256 (大文字の 16 進)。Get-FileHash は Windows PowerShell 5.1 ではスクリプト モジュールの関数で、
    # PowerShell 7 のウィンドウから実行した場合など PSModulePath が PowerShell 7 のモジュールを指していると使えないため、.NET で計算する。
    param([string]$Path)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $fs = [IO.File]::OpenRead($Path)
        try { return [BitConverter]::ToString($sha.ComputeHash($fs)).Replace('-', '') } finally { $fs.Dispose() }
    } finally { $sha.Dispose() }
}
function Resolve-LocalPath {
    param([string]$Path)
    if ([IO.Path]::DirectorySeparatorChar -eq '\' -and $Path -match '^[\\/](?![\\/])') {
        # ドライブ名のない "\フォルダ\ファイル" は、PowerShell のカレントのドライブを基準にする
        $drive = [IO.Path]::GetPathRoot($ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath)
        return [IO.Path]::GetFullPath([IO.Path]::Combine($drive, $Path.TrimStart([char[]]'\/')))
    }
    if ([IO.Path]::IsPathRooted($Path) -and $Path -notmatch '^[A-Za-z]:[^\\/]') { return [IO.Path]::GetFullPath($Path) }
    if ([IO.Path]::IsPathRooted($Path)) { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path) }
    return [IO.Path]::GetFullPath([IO.Path]::Combine($ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath, $Path))
}
if (-not $InputPath) { $InputPath = Join-Path $root 'XRay_Guide.xlsx.base64.txt' }
if (-not $OutputPath) { $OutputPath = Join-Path $root 'XRay_Guide.xlsx' }
$InputPath = Resolve-LocalPath $InputPath
$OutputPath = Resolve-LocalPath $OutputPath

if ([string]::Equals($InputPath, $OutputPath, [StringComparison]::OrdinalIgnoreCase)) { throw '入力と出力に同じパスは指定できません。' }
if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
    Write-Host "Base64ファイルが見つかりません: $InputPath" -ForegroundColor Red
    exit 1
}

try {
    # FromBase64String は改行と空白を許可。不正文字は黙って削除しない。
    $bytes = [Convert]::FromBase64String([IO.File]::ReadAllText($InputPath))
} catch {
    Write-Host ("Base64のデコードに失敗しました: {0}" -f $_.Exception.Message) -ForegroundColor Red
    exit 2
}

try {
    Add-Type -AssemblyName System.IO.Compression
    $stream = [IO.MemoryStream]::new($bytes, $false)
    try {
        $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach ($required in @('[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml')) {
                if ($null -eq $zip.GetEntry($required)) { throw "必要な部品がありません: $required" }
            }
        } finally { $zip.Dispose() }
    } finally { $stream.Dispose() }
} catch {
    Write-Host ("復元したデータが Excel ファイル (.xlsx) の形式になっていません: {0}" -f $_.Exception.Message) -ForegroundColor Red
    exit 3
}

$dir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
# 同じディレクトリで書き込みを完了してから置換。失敗時に既存ファイルを退避先へ移動したままにしない。
$tmp = Join-Path $dir ('.xray-' + [guid]::NewGuid().ToString('N') + '.tmp')
try {
    [IO.File]::WriteAllBytes($tmp, $bytes)
    $hash = Get-Sha256Hex $tmp
    if ([IO.File]::Exists($OutputPath)) {
        if ((Get-Sha256Hex $OutputPath) -eq $hash) {
            Write-Host ("復元済み: {0} (SHA256: {1})" -f $OutputPath, $hash)
            exit 0
        }
        $backup = [System.Management.Automation.Language.NullString]::Value
        if (-not $Force) {
            $backup = '{0}.{1:yyyyMMdd_HHmmss_fff}.{2}.bak' -f $OutputPath, (Get-Date), [guid]::NewGuid().ToString('N').Substring(0, 8)
        }
        $replace = Join-Path $PSScriptRoot 'Replace-XRayFile.ps1'
        if (Test-Path -LiteralPath $replace -PathType Leaf) {
            & $replace -TempPath $tmp -OutputPath $OutputPath -BackupPath $backup
        } else {
            # 復元スクリプトだけを配布した場合も従来どおり動作する。
            [IO.File]::Replace($tmp, $OutputPath, $backup)
        }
        if (-not $Force) {
            Write-Host ("既存ファイルを退避しました: {0}" -f $backup) -ForegroundColor Yellow
        }
    } else {
        [IO.File]::Move($tmp, $OutputPath)
    }
} catch [System.IO.IOException], [UnauthorizedAccessException] {
    throw ("{0} に復元できません。Excel で開いている場合は閉じてください。既存ファイルの置換が制限されている場合は -OutputPath で新しいファイル名を指定してください。" -f $OutputPath)
} finally {
    if ([IO.File]::Exists($tmp)) { [IO.File]::Delete($tmp) }
}

$hash = Get-Sha256Hex $OutputPath
Write-Host ("復元しました: {0} ({1:N0} bytes)" -f $OutputPath, $bytes.Length) -ForegroundColor Green
Write-Host ("SHA256: {0}" -f $hash)
exit 0
