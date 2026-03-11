@echo off
setlocal

rem ====== Edit values ======
set "LOCAL_FILE=C:\Temp\sample.txt"
set "SITE_URL=https://nttdocomo.sharepoint.com/sites/DT_RNW"
set "LIBRARY_PATH=Shared Documents/00.共通/社員/20.事業部施策（社員）/99.個別/20260311_本宮暫定"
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
