@echo off
rem Undo a course_fix run (choose the record)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0course_fix.ps1" -Undo ask
pause
