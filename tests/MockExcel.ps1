# MockExcel.ps1 - テスト/プレビュー用の Excel COM 模擬を読み込み、New-ExcelApplication を差し替える。
# 本番の .bat からは使わない。tests\Run-Tests.ps1 / tests\Export-Preview.ps1 から dot-source する。
if (-not ('XRayMock.Application' -as [type])) {
    Add-Type -Path (Join-Path $PSScriptRoot 'MockExcel.cs')
}
function New-ExcelApplication {
    return (New-Object XRayMock.Application)
}
