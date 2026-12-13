@echo off
rem Runs the full integration suite as a standard (unelevated) user.
rem From an elevated prompt:  explorer.exe "<repo>\tests\Integration\run-integration.cmd"
cd /d "%~dp0"
powershell.exe -WindowStyle Minimized -NoProfile -ExecutionPolicy Bypass -File "%~dp0Run-IntegrationTests.ps1" %*
