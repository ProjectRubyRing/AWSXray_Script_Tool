@echo off
rem Restore XRay_Guide.xlsx from XRay_Guide.xlsx.base64.txt
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Restore-XlsxFromBase64.ps1"
set "XRAY_RC=%ERRORLEVEL%"
echo.
pause
exit /b %XRAY_RC%
