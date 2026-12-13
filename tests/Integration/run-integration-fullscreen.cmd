@echo off
rem Full suite plus full-screen and Presenter View runs (takes over the display(s) for about a minute).
cd /d "%~dp0"
powershell.exe -WindowStyle Minimized -NoProfile -ExecutionPolicy Bypass -File "%~dp0Run-IntegrationTests.ps1" -FullScreen
