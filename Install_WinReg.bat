@echo off
cd /d "%~dp0"
echo ============================================================================
echo   WINREG DWH: BUILDING AND REGISTERING EXCEL ADD-INS (.XLAM)
echo ============================================================================
cscript //nologo Install_WinReg.vbs
if errorlevel 1 (
    echo [ERROR] Installation failed!
    pause
    exit /b 1
)
echo ============================================================================
echo   INSTALLATION COMPLETED SUCCESSFULLY!
echo ============================================================================
exit /b 0
