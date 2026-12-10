@echo off
rem Convert every JSON in input\json to one Excel workbook (1 trace = 1 sheet) in output\ and open it.
rem Drag and drop JSON files or folders onto this file to convert only those.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\ConvertTo-XRayExcel.ps1" %*
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
