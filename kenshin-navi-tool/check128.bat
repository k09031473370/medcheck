@echo off
rem Niijima: fecal occult blood option billing survey (read-only, no names)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0check128.ps1"
