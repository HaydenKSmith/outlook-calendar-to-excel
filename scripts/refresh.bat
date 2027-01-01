@echo off
REM Refresh the Excel schedule from a CSV or ICS export dropped in sample_data\exports.
REM Double-click this file, or run it from a command prompt.
setlocal
cd /d "%~dp0\.."

where python >nul 2>&1
if errorlevel 1 (
    echo Python was not found on PATH. Install Python 3.10 or later and try again.
    pause
    exit /b 1
)

python -m outlook_schedule refresh --source export
set EXITCODE=%ERRORLEVEL%
echo.
if not "%EXITCODE%"=="0" (
    echo Refresh failed.
) else (
    echo Refresh finished. Open output\production_schedule.xlsx
)
pause
exit /b %EXITCODE%
