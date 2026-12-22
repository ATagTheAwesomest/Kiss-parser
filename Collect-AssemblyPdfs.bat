@echo off
rem Collects assembly PDFs (8-digit number in the file name) from a job folder into one folder. Double-click to run.
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\Collect-AssemblyPdfs.ps1"
echo.
pause
