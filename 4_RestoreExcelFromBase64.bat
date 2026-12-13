@echo off
setlocal
rem Restore XRay_Guide.xlsx from XRay_Guide.xlsx.base64.txt
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
rem setlocal: do not change the directory or variables of a calling command prompt.
rem PSModulePath is cleared because a PowerShell 7 window passes its own module path on, and then
rem Windows PowerShell 5.1 cannot load some of its own commands (Import-PowerShellDataFile, Get-FileHash).
cd /d "%~dp0"
set "PSModulePath="
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Restore-XlsxFromBase64.ps1" %*
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
