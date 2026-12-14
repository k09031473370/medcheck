@echo off
rem Add template 305 (back side: clinic guidance instead of seikyo text). 301 is not changed
chcp 932 >nul
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0place_305.ps1"
pause
