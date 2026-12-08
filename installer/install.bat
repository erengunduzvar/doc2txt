@echo off
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" %*
set "EXIT_CODE=%ERRORLEVEL%"
echo.
if not "%EXIT_CODE%"=="0" (
    echo Kurulum sirasinda bir hata olustu ^(kod: %EXIT_CODE%^).
)
pause
exit /b %EXIT_CODE%
