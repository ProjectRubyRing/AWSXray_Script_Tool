# 同じフォルダに書き終えた一時ファイルを、既存ファイルと置き換える。
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$TempPath,
    [Parameter(Mandatory)][string]$OutputPath,
    [string]$BackupPath
)

$ErrorActionPreference = 'Stop'
$backup = [System.Management.Automation.Language.NullString]::Value
if ($BackupPath) { $backup = $BackupPath }
try {
    [IO.File]::Replace($TempPath, $OutputPath, $backup)
} catch [UnauthorizedAccessException] {
    # Windows では ACL を引き継ぐ権限がない場合、同じ権限のファイル同士でも置換できない。
    # 両者が通常ファイルで、所有者・グループ・アクセス権が既に一致し、追加ストリームも
    # ない場合に限り、メタデータの統合エラーを許容して再試行する。削除や権限変更はしない。
    $originalError = $_
    $retry = $false
    try {
        if ($env:OS -eq 'Windows_NT' -and
            [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($TempPath)) -ieq [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($OutputPath)) -and
            (-not $BackupPath -or -not [IO.File]::Exists($BackupPath))) {
            $acl = (Get-Acl -LiteralPath $OutputPath).Sddl
            $retry = $acl -and $acl -ceq (Get-Acl -LiteralPath $TempPath).Sddl
            $allowedAttrMask = [int]([IO.FileAttributes]::Normal -bor [IO.FileAttributes]::Archive -bor [IO.FileAttributes]::NotContentIndexed)
            $outAttr = [IO.File]::GetAttributes($OutputPath)
            $tmpAttr = [IO.File]::GetAttributes($TempPath)
            if ($outAttr -ne $tmpAttr -or (([int]$outAttr) -band (-bnot $allowedAttrMask)) -ne 0) {
                $retry = $false
            }
            if ($retry) {
                foreach ($path in @($OutputPath, $TempPath)) {
                    $streams = @(Get-Item -LiteralPath $path -Stream '*')
                    if ($streams.Count -ne 1 -or $streams[0].Stream -cne ':$DATA') {
                        $retry = $false
                        break
                    }
                }
            }
        }
    } catch {
        Write-Verbose $_.Exception.Message
        throw $originalError
    }
    if (-not $retry) { throw }
    [IO.File]::Replace($TempPath, $OutputPath, $backup, $true)
}
