@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo [STEP 1] Capturing live registry of %COMPUTERNAME% as IPNT=1...
call _Engine_OnToDWH.bat 1 "%COMPUTERNAME%_Live"
if errorlevel 1 exit /b 1


