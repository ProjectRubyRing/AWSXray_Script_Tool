@echo off
setlocal
rem Format pasted X-Ray trace lists (input\tracelist\*.txt, or the clipboard if none) into Excel and open it.
rem Drag and drop .txt / .tsv / .csv files or folders onto this file to format only those.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
rem setlocal: do not change the directory or variables of a calling command prompt.
rem PSModulePath is cleared because a PowerShell 7 window passes its own module path on, and then
rem Windows PowerShell 5.1 cannot load some of its own commands (Import-PowerShellDataFile, Get-FileHash).
cd /d "%~dp0"
set "PSModulePath="
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Format-TraceList.ps1" %*
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
