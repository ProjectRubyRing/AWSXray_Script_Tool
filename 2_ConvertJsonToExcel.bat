@echo off
setlocal
rem Convert every JSON in input\json to one Excel workbook (1 trace = 1 sheet) in output\ and open it.
rem Drag and drop JSON files or folders onto this file to convert only those.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
rem setlocal: do not change the directory or variables of a calling command prompt.
rem PSModulePath is cleared because a PowerShell 7 window passes its own module path on, and then
rem Windows PowerShell 5.1 cannot load some of its own commands (Import-PowerShellDataFile, Get-FileHash).
cd /d "%~dp0"
set "PSModulePath="
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\ConvertTo-XRayExcel.ps1" %*
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
