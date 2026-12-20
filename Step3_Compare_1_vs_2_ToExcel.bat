@echo off
cd /d "%~dp0"
echo [STEP 3] Comparing IPNT=1 vs IPNT=2 from AccDB and exporting differences to Excel...
call _Engine_CompareToExcel.bat 1 2
exit /b %errorlevel%
