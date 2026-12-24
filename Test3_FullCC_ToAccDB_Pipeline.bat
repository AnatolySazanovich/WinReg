@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo [TEST 3] Verifying IPNT=1 and IPNT=2 and building full CC table in AccDB...
call Step3_Compare_1_vs_2_ToAccDB.bat
if errorlevel 1 exit /b 1
