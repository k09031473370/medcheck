@echo off
rem Niijima checkup: compare price and items of courses that have the same code but different names (read-only, no names)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0check125.ps1"
