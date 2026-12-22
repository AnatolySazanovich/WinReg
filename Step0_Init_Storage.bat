@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo [STEP 0] Initializing clean PNTS (Excel) and DWH (AccDB)...
cscript //nologo Run_WinReg_Job.vbs LANG:EN J4299InitStorage
if errorlevel 1 exit /b 1
