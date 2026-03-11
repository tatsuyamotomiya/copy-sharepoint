@echo off
setlocal

rem ====== Edit values ======
set "LOCAL_FILE=C:\Temp\sample.txt"
set "SITE_URL=https://nttdocomo.sharepoint.com/sites/DT_RNW"
set "LIBRARY_PATH=Shared%%20Documents/00.%%E5%%85%%B1%%E9%%80%%9A/%%E7%%A4%%BE%%E5%%93%%A1/20.%%E4%%BA%%8B%%E6%%A5%%AD%%E9%%83%%A8%%E6%%96%%BD%%E7%%AD%%96%%EF%%BC%%88%%E7%%A4%%BE%%E5%%93%%A1%%EF%%BC%%89/99.%%E5%%80%%8B%%E5%%88%%A5/20260311_%%E6%%9C%%AC%%E5%%AE%%AE%%E6%%9A%%AB%%E5%%AE%%9A"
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
