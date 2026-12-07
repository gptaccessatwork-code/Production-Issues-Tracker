@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0PIT Release Tools.ps1" %*
if errorlevel 1 echo Update did not complete.
pause
