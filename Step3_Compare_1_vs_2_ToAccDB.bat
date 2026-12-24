@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo [STEP 3] Comparing IPNT=1 vs IPNT=2 and saving full CC table to AccDB...
call _Engine_CompareToAccDB.bat 1 2
exit /b %errorlevel%
