@echo off
rem Niijima checkup: fix course fee rows (T_RYOUKIN REN 1 and 99) to the amounts in form\ryoukin_niijima_2026.csv (preview, then y)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0ryoukin_fix.ps1"
pause
