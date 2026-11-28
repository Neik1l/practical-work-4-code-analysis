@echo off
chcp 65001 >nul
cd /d "%~dp0"
wsl -d Ubuntu --cd "%CD%" -- bash tools/demo_apps.sh
set "RESULT=%ERRORLEVEL%"
echo.
echo Exit code: %RESULT%
pause
exit /b %RESULT%
