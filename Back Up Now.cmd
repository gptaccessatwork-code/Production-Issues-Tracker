@echo off
cd /d "%~dp0"
"%~dp0PIT Backup.exe"
if errorlevel 1 pause
