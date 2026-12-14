# 同じフォルダに書き終えた一時ファイルを、既存ファイルと置き換える。
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$TempPath,
    [Parameter(Mandatory)][string]$OutputPath,
    [string]$BackupPath
)

$ErrorActionPreference = 'Stop'

function Test-XRayMatchingWindowsFiles {
    param([string]$Source, [string]$Destination)
    try {
        if ($env:OS -ne 'Windows_NT' -or
            [IO.Path]::GetDirectoryName($Source) -ine [IO.Path]::GetDirectoryName($Destination)) { return $false }
        $mask = [int]([IO.FileAttributes]::Normal -bor [IO.FileAttributes]::Archive -bor [IO.FileAttributes]::NotContentIndexed)
        $sourceAttr = [IO.File]::GetAttributes($Source)
        $destAttr = [IO.File]::GetAttributes($Destination)
        if ($sourceAttr -ne $destAttr -or (([int]$destAttr) -band (-bnot $mask)) -ne 0) { return $false }
        # 監査 ACL も取得できる場合は含めて一致を確認する。読めない場合は統合を飛ばさない。
        $sections = [System.Security.AccessControl.AccessControlSections]::All
        $destAcl = (Get-Acl -LiteralPath $Destination -Audit -ErrorAction Stop).GetSecurityDescriptorSddlForm($sections)
        if (-not $destAcl -or $destAcl -cne (Get-Acl -LiteralPath $Source -Audit -ErrorAction Stop).GetSecurityDescriptorSddlForm($sections)) { return $false }
        foreach ($path in @($Destination, $Source)) {
            $streams = @(Get-Item -LiteralPath $path -Stream '*')
            if ($streams.Count -ne 1 -or $streams[0].Stream -cne ':$DATA') { return $false }
        }
        return $true
    } catch {
        Write-Verbose $_.Exception.Message
        return $false
    }
}

$TempPath = [IO.Path]::GetFullPath($TempPath)
$OutputPath = [IO.Path]::GetFullPath($OutputPath)
# ReplaceFile は同じ DACL でも継承 ACE を明示 ACE として追加することがある。
# バックアップ不要で、既に同じメタデータを持つ通常ファイルだけは、
# 同じディレクトリ内で名前を置き換え、ACL を再統合しない。
if (-not $BackupPath -and (Test-XRayMatchingWindowsFiles $TempPath $OutputPath)) {
    if (-not ('XRay.WindowsFileRename' -as [type])) {
        Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
namespace XRay {
    public static class WindowsFileRename {
        [DllImport("kernel32.dll", EntryPoint = "MoveFileExW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool MoveFileEx(string source, string destination, uint flags);

        public static void Replace(string source, string destination) {
            const uint MOVEFILE_REPLACE_EXISTING = 1;
            if (!MoveFileEx(source, destination, MOVEFILE_REPLACE_EXISTING)) {
                var error = new Win32Exception(Marshal.GetLastWin32Error());
                if (error.NativeErrorCode == 5) throw new UnauthorizedAccessException(error.Message, error);
                throw new IOException(error.Message, error);
            }
        }
    }
}
'@
    }
    [IO.File]::SetCreationTimeUtc($TempPath, [IO.File]::GetCreationTimeUtc($OutputPath))
    [XRay.WindowsFileRename]::Replace($TempPath, $OutputPath)
    return
}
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
