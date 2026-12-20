@echo off
cd /d "%~dp0"
echo [STEP 1] Capturing full live registry of %COMPUTERNAME% as IPNT=1 into AccDB...
call _Engine_OnToDWH.bat 1 "%COMPUTERNAME%_Live" RECREATE

