@echo off
setlocal
rem Convert only the X-Ray Raw data in the clipboard to Excel without saving a JSON file.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
rem setlocal: do not change the directory or variables of a calling command prompt.
rem PSModulePath is cleared because a PowerShell 7 window passes its own module path on, and then
rem Windows PowerShell 5.1 cannot load some of its own commands (Import-PowerShellDataFile, Get-FileHash).
cd /d "%~dp0"
set "PSModulePath="
rem Prefer an installed PowerShell 7 if present (faster JSON/script runtime). Windows PowerShell 5.1 works identically.
set "XRAY_PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%LOCALAPPDATA%\Microsoft\WindowsApps\pwsh.exe" set "XRAY_PS=%LOCALAPPDATA%\Microsoft\WindowsApps\pwsh.exe"
if exist "%ProgramFiles%\PowerShell\7\pwsh.exe" set "XRAY_PS=%ProgramFiles%\PowerShell\7\pwsh.exe"
"%XRAY_PS%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\ConvertTo-XRayExcel.ps1" -Clipboard %*
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
