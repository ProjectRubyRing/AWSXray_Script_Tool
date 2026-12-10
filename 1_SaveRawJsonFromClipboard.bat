@echo off
rem Watch the clipboard and save every copied X-Ray "Raw data" JSON (input\json) or trace list (input\tracelist).
rem Keep this window open and just press Ctrl+C in the browser. Press q to quit.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Save-RawJsonFromClipboard.ps1"
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
