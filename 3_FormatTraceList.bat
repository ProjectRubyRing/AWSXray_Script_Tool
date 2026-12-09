@echo off
rem Format a pasted X-Ray trace list (input\tracelist\*.txt, or clipboard if none) into Excel
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Format-TraceList.ps1"
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
