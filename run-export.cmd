@echo off
setlocal
cd /d "%~dp0"

echo Microsoft 365 People Skills Export
echo.

set "PYTHON_COMMAND=python"
where python >nul 2>&1
if errorlevel 1 (
    where py >nul 2>&1
    if errorlevel 1 (
        echo Python 3 is required. Install it from https://www.python.org/downloads/
        goto :failed
    )
    set "PYTHON_COMMAND=py -3"
)

where az >nul 2>&1
if errorlevel 1 (
    echo Azure CLI is required. Install it from https://aka.ms/installazurecliwindows
    goto :failed
)

if not exist ".venv\Scripts\python.exe" (
    echo Setting up the exporter for first use...
    %PYTHON_COMMAND% -m venv .venv
    if errorlevel 1 goto :failed
)

".venv\Scripts\python.exe" -c "import msal, requests" >nul 2>&1
if errorlevel 1 (
    echo Installing required components...
    ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt
    if errorlevel 1 goto :failed
)

call az account show >nul 2>&1
if errorlevel 1 (
    echo Sign in with your Microsoft 365 work account...
    call az login
    if errorlevel 1 goto :failed
)

set "USER_ARGUMENTS=%*"
if "%~1"=="" (
    if exist ".\users.txt" (
        echo Exporting confirmed People Skills for users in users.txt...
        set "USER_ARGUMENTS=--users-file .\users.txt"
    ) else (
        echo Exporting confirmed People Skills for all member users...
    )
) else (
    echo Exporting confirmed People Skills with the supplied options...
)

".venv\Scripts\python.exe" ".\scripts\export_m365_people_skills.py" --auth-method azure-cli --output-csv ".\people-skills.csv" --output-json ".\people-skills.json" --max-users 0 --user-page-size 999 --skip-empty-skill-users --user-filter "userType eq 'Member'" %USER_ARGUMENTS%
if errorlevel 1 goto :failed

echo.
echo Export complete: %CD%\people-skills.csv
if "%~1"=="" pause
exit /b 0

:failed
echo.
echo Export failed. Review the message above or contact your Microsoft 365 administrator.
if "%~1"=="" pause
exit /b 1