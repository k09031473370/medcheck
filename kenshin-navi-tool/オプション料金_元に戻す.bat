@echo off
rem Undo an option_fix run (choose the record)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0option_fix.ps1" -Undo ask
pause
