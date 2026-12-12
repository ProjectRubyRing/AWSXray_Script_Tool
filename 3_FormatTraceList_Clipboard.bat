@echo off
setlocal
rem Format the X-Ray trace list currently in the clipboard into Excel
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
rem setlocal: do not change the directory or variables of a calling command prompt.
rem PSModulePath is cleared because a PowerShell 7 window passes its own module path on, and then
rem Windows PowerShell 5.1 cannot load some of its own commands (Import-PowerShellDataFile, Get-FileHash).
cd /d "%~dp0"
set "PSModulePath="
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Format-TraceList.ps1" -Clipboard
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
