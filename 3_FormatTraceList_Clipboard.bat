@echo off
rem Format the X-Ray trace list currently in the clipboard into Excel
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Format-TraceList.ps1" -Clipboard
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
