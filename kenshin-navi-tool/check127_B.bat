@echo off
rem Niijima: details of course B (read-only, no names)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0check127.ps1" -Code B -Compare A
