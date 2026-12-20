@echo off
cd /d "%~dp0"

if not exist "build_drive.txt" (
    if exist "WinRegPgm.xlam" (
        echo %~d0>build_drive.txt
    ) else (
        cscript //nologo Install_WinReg.vbs && echo %~d0>build_drive.txt
    )
)

set /p LAST_DRV=<build_drive.txt
if /i not "%LAST_DRV%"=="%~d0" (cscript //nologo Install_WinReg.vbs && echo %~d0>build_drive.txt)

cscript //nologo Run_WinReg_Job.vbs LANG:EN "ARG:%~1" "ARG:%~2" "ARG:%~3" J4300OnToAccDB
if errorlevel 1 exit /b 1
