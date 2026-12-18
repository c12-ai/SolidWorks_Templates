@echo off
pushd "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0C12_restore.ps1" %*
set EXITCODE=%ERRORLEVEL%
echo.
echo Press any key to close this window.
pause >nul
popd
exit /b %EXITCODE%
