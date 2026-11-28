@echo off
chcp 65001 >nul
cd /d "%~dp0"
wsl -d Ubuntu --cd "%CD%" -- bash tools/run_all.sh
set "RESULT=%ERRORLEVEL%"
echo.
echo Exit code: %RESULT%
pause
exit /b %RESULT%
