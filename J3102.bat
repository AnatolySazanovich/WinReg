@echo off
chcp 1251 > nul
cd /d "%~dp0"

set DWH_LANG=EN

echo ============================================================================
echo    SQL-ization of the Windows Registry at point 2. Target environment for an Excel workbook 
echo ============================================================================

cscript //nologo Run_WinReg_Job.vbs ^
    LANG:%DWH_LANG% ^
    J3122RegToKeysVals2 ^
    J3132KeysValsToKVals2 
	
if errorlevel 1 goto :ERR

echo ============================================================================
echo   The Windows Registry at point 2 has been SQL-ized. Target environment for an Excel workbook
echo ============================================================================
exit /b 0

:ERR
echo [CRITICAL ERROR] SQL-ization of the Windows Registry at point 2 aborted!
pause
exit /b 1

