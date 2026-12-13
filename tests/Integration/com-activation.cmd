@echo off
rem COM activation check in 64-bit and 32-bit PowerShell, as a standard user.
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Test-ComActivation.ps1"
%SystemRoot%\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Test-ComActivation.ps1"
