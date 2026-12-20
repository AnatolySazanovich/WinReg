@echo off
cd /d "%~dp0"
echo [STEP 2] Capturing full live registry of %COMPUTERNAME% as IPNT=2 into AccDB...
call _Engine_OnToDWH.bat 2 "%COMPUTERNAME%_Live" APPEND

