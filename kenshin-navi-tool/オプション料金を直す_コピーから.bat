@echo off
rem Fix option fee rows from the instruction table copied to the clipboard (preview, then y)
cd /d "%~dp0"
powershell -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0option_fix.ps1" -Clip
pause
