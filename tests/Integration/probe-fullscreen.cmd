@echo off
cd /d "%~dp0"
powershell.exe -WindowStyle Minimized -NoProfile -ExecutionPolicy Bypass -File "%~dp0Probe-FullScreen.ps1"
