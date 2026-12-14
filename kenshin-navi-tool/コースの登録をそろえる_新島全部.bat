@echo off
rem Align course registration of all Niijima companies to the model company (preview, then y)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0course_fix.ps1" -AllNiijima
pause
