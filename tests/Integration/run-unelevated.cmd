@echo off
rem Runs an integration script as a standard (unelevated) user. Usage: run-unelevated.cmd Smoke.ps1
rem When started from an elevated prompt, launch it through Explorer instead:  explorer.exe "%~dp0run-unelevated.cmd"
cd /d "%~dp0"
set SCRIPT=%1
if "%SCRIPT%"=="" set SCRIPT=Smoke.ps1
powershell.exe -WindowStyle Minimized -NoProfile -ExecutionPolicy Bypass -File "%~dp0%SCRIPT%"
