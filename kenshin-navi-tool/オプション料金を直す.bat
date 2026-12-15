@echo off
rem Fix option fee rows (T_RYOUKIN REN 2-98 and 99) as written in the instruction csv (preview, then y)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0option_fix.ps1"
pause
