@echo off
rem Format pasted X-Ray trace lists (input\tracelist\*.txt, or the clipboard if none) into Excel and open it.
rem Drag and drop .txt / .tsv / .csv files or folders onto this file to format only those.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Format-TraceList.ps1" %*
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
