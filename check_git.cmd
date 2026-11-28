@echo off
chcp 65001 >nul
cd /d "%~dp0"
git status --short
git log --oneline -8
pause
