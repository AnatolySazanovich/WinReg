@echo off
chcp 1251 > nul
cd /d "%~dp0"

set DWH_LANG=EN

echo ============================================================================
echo    SQL-ization of the Windows Registry at point 1 (Excel environment)
echo ============================================================================

cscript //nologo Run_WinReg_Job.vbs ^
    LANG:%DWH_LANG% ^
    J3111ReCreate5Tables ^
    J3121RegToKeysVals1 ^
    J3131KeysValsToKVals1

if errorlevel 1 goto :ERR

echo ============================================================================
echo    Point 1 COMPLETED SUCCESSFULLY!
echo ============================================================================
exit /b 0

:ERR
echo [CRITICAL ERROR] SQL-ization of the Windows Registry at point 1 aborted!
pause
exit /b 1
