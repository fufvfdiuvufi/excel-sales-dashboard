@echo off
rem Runs Import-CsvFolder.ps1 in this folder. The policy option applies to this run only.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Import-CsvFolder.ps1" %*
echo.
pause
