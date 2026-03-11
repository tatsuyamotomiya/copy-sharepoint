@echo off
setlocal

rem ====== Edit values ======
set "LOCAL_FILE=C:\Temp\sample.pdf"
set "SITE_URL=https://contoso.sharepoint.com/sites/Sales"
set "LIBRARY_PATH=Shared Documents/Reports"
rem =========================

set "SCRIPT_DIR=%~dp0"

cscript //nologo "%SCRIPT_DIR%CopySharePointCli.vbs" "%LOCAL_FILE%" "%SITE_URL%" "%LIBRARY_PATH%"
set "EXIT_CODE=%ERRORLEVEL%"

if not "%EXIT_CODE%"=="0" (
    echo Copy failed. ExitCode=%EXIT_CODE%
    exit /b %EXIT_CODE%
)

echo Copy completed.
exit /b 0
