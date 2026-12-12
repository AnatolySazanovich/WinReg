@echo off
chcp 1251 > nul
cd /d "%~dp0"

:: Configuration: pause duration (sec) between snapshots and output language (EN or RU)
set PAUSE_SEC=10
set DWH_LANG=EN

echo ============================================================================
echo   WINREG DWH: REGISTRY ANALYSIS PIPELINE IN A SINGLE EXCEL SESSION
echo ============================================================================

cscript //nologo Run_WinReg_Job.vbs ^
    LANG:%DWH_LANG% ^
    J3111ReCreate5Tables ^
    J3121RegToKeysVals1 ^
    WAIT:%PAUSE_SEC% ^
    J3122RegToKeysVals2 ^
    J3131KeysValsToKVals1 ^
    J3132KeysValsToKVals2 ^
    J3141KValsToCCKVals

if errorlevel 1 goto :ERR

echo ============================================================================
echo   PIPELINE COMPLETED SUCCESSFULLY! Report ready: TS_RG_CCKVals.xlsx
echo ============================================================================
exit /b 0

:ERR
echo [CRITICAL ERROR] Pipeline execution aborted!
pause
exit /b 1

