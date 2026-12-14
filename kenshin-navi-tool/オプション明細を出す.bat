@echo off
rem Niijima: list options per company and person (read-only). Detail CSV with names stays in out folder
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0option_meisai.ps1"
pause
