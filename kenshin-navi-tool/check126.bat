@echo off
rem Niijima: survey for unifying course names (read-only, no names)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0check126.ps1"
