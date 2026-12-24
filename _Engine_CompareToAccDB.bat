@echo off
chcp 65001 > nul
cd /d "%~dp0"

if not exist "build_drive.txt" (
    cscript //nologo Install_WinReg.vbs && echo %~d0>build_drive.txt
)
set /p LAST_DRV=<build_drive.txt
if /i not "%LAST_DRV%"=="%~d0" (
    cscript //nologo Install_WinReg.vbs && echo %~d0>build_drive.txt
)

cscript //nologo Run_WinReg_Job.vbs LANG:EN "ARG:%~1" "ARG:%~2" J4302FullCCToAccDB
if errorlevel 1 exit /b 1
