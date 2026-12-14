@echo off
rem Undo a ryoukin_fix run (choose the record)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0ryoukin_fix.ps1" -Undo ask
pause
