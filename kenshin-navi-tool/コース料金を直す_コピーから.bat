@echo off
cd /d "%~dp0"
powershell -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0course_ryoukin_fix.ps1" -Clip
pause
