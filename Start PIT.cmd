@echo off
cd /d "%~dp0"
"%~dp0PIT Server.exe"
if errorlevel 1 pause
