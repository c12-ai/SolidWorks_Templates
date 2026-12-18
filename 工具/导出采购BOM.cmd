@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0C12_BOM.ps1"
set "result=%errorlevel%"
pause
exit /b %result%
