@echo off
rem Align course registration (name, kind, fee) of one Niijima company to the model company (preview, then y)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0course_fix.ps1" -Dantai 0000000016
pause
