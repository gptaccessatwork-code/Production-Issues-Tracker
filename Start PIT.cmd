@echo off
cd /d "%~dp0"
if not exist "production_issues.db" (
    echo For real data, place a PIT database named production_issues.db in this folder.
    choice /c YN /m "Create a database with sample SPS data here"
    if errorlevel 2 exit /b 0
    "%~dp0PIT Server.exe" --init-sample-db
    if errorlevel 1 (
        pause
        exit /b 1
    )
)
if not exist "pit_settings.json" (
    "%~dp0PIT Server.exe" --set-admin-password --host 127.0.0.1
    if errorlevel 1 (
        pause
        exit /b 1
    )
)
echo Open the address shown below.
"%~dp0PIT Server.exe" %*
if errorlevel 1 pause
