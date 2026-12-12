@echo off
rem Niijima checkup: count Kyokai Kenpo members and their courses (read-only, no names)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0check124.ps1"
