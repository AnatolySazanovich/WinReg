@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo [TEST 0] Initializing clean PNTS (Excel) and DWH (AccDB)...
call Step0_Init_Storage.bat
if errorlevel 1 exit /b 1
