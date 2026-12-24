@echo off
setlocal
echo Close Excel before installing the S3 pilot.
if exist "%~dp0bin\Setup.exe" (
    "%~dp0bin\Setup.exe" install
) else (
    "%~dp0Setup.exe" install
)
if errorlevel 1 (
    echo Installation failed. Check the message above.
    pause
    exit /b 1
)
echo Open Excel and choose S3 - Import CSVs.
pause
