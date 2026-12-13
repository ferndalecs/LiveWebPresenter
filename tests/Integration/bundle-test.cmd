@echo off
cd /d "%~dp0"
powershell.exe -WindowStyle Minimized -NoProfile -ExecutionPolicy Bypass -File "%~dp0Test-Bundle.ps1" -RestoreDev
