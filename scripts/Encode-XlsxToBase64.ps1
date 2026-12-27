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
    [int]$LineLength = 76,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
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
$root = Split-Path -Parent $PSScriptRoot
if (-not $InputPath) { $InputPath = Join-Path $root 'XRay_Guide.xlsx' }
$InputPath = Resolve-LocalPath $InputPath
if (-not $OutputPath) { $OutputPath = $InputPath + '.base64.txt' }
$OutputPath = Resolve-LocalPath $OutputPath
if ([string]::Equals($InputPath, $OutputPath, [StringComparison]::OrdinalIgnoreCase)) { throw '入力と出力に同じパスは指定できません。' }
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw '同じ名前のファイルが既にあります。上書きする場合は -Force を付けてください。' }
if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) { throw "入力ファイルがありません: $InputPath" }
if ($LineLength -lt 4) { throw 'LineLength は4以上にしてください。' }
$LineLength = $LineLength - ($LineLength % 4)

$outDir = Split-Path -Parent $OutputPath
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$bytes = [System.IO.File]::ReadAllBytes($InputPath)
$b64 = [System.Convert]::ToBase64String($bytes)
$sb = New-Object System.Text.StringBuilder
for ($i = 0; $i -lt $b64.Length; $i += $LineLength) {
    [void]$sb.Append($b64.Substring($i, [Math]::Min($LineLength, $b64.Length - $i))).Append("`r`n")
}
$tmp = Join-Path $outDir ('.xray-' + [guid]::NewGuid().ToString('N') + '.tmp')
try {
    [IO.File]::WriteAllText($tmp, $sb.ToString(), (New-Object System.Text.UTF8Encoding $false))
    if ($Force -and [IO.File]::Exists($OutputPath)) {
        $replace = Join-Path $PSScriptRoot 'Replace-XRayFile.ps1'
        if (Test-Path -LiteralPath $replace -PathType Leaf) {
            & $replace -TempPath $tmp -OutputPath $OutputPath
        } else {
            [IO.File]::Replace($tmp, $OutputPath, [System.Management.Automation.Language.NullString]::Value)
        }
    } else { [IO.File]::Move($tmp, $OutputPath) }
} finally { if ([IO.File]::Exists($tmp)) { [IO.File]::Delete($tmp) } }
Write-Host ("作成しました: {0}" -f $OutputPath) -ForegroundColor Green
# SHA256 は .NET で計算する (Get-FileHash は Windows PowerShell 5.1 ではスクリプト モジュールの関数で、PSModulePath が
# PowerShell 7 のモジュールを指していると使えない)。$bytes は上で読み込んだ元ファイルの内容
$sha = [System.Security.Cryptography.SHA256]::Create()
try { $hex = [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-', '') } finally { $sha.Dispose() }
Write-Host ("元ファイル SHA256: {0}" -f $hex)
exit 0
