@echo off
rem Niijima checkup: count examinees per billing target for the expense invoice (read-only)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0niijima_zappi.ps1"
pause
