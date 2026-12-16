@echo off
chcp 1251 > nul
cd /d "%~dp0"

set DWH_LANG=EN

echo ============================================================================
echo    Comparison of points 1 and 2 
echo ============================================================================

cscript //nologo Run_WinReg_Job.vbs ^
    LANG:%DWH_LANG% ^
    J3141KValsToCCKVals 
    
	
if errorlevel 1 goto :ERR

echo ============================================================================
echo   Comparison of points 1 and 2 COMPLETED SUCCESSFULLY! Report ready: TS_RG_CCKVals.xlsx
echo ============================================================================
exit /b 0

:ERR
echo [CRITICAL ERROR]  Comparison of points 1 and 2 aborted!
pause
exit /b 1

