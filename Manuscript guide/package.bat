@echo off
echo Running Manuscript Guide installer build script...
powershell -ExecutionPolicy Bypass -File "%~dp0build_installer.ps1" %*
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Build failed with error code %ERRORLEVEL%.
    pause
    exit /b %ERRORLEVEL%
)
echo.
pause
