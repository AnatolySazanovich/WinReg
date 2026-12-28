@echo off
chcp 65001 > nul
cd /d "%~dp0"

:: ============================================================================
:: [EN] TEST 4 (Symmetric ON vs LL Cross-Check on the same hive list):
::      Saves fresh hives, loads IPNT=1 via ON and IPNT=2 via LL using
::      matching semicolon-separated lists, then builds full CC in AccDB.
:: [RU] ТЕСТ 4 (Симметричная кросс-проверка ON vs LL на общем списке кустов):
::      Сохраняет свежие кусты, грузит IPNT=1 (ON) и IPNT=2 (LL) по общему
::      списку через ';', затем строит полную таблицу CC в AccDB.
:: ============================================================================

if not exist "Hives" mkdir "Hives"

set "HIVE_DIR=%~dp0Hives\"
set "MOUNTS=HKLM\SYSTEM;HKLM\SAM;HKU\.DEFAULT"
set "FILES=%HIVE_DIR%SYSTEM.hiv;%HIVE_DIR%SAM.hiv;%HIVE_DIR%DEFAULT.hiv"

reg save "HKLM\SYSTEM" "%HIVE_DIR%SYSTEM.hiv" /y
if errorlevel 1 exit /b 1
reg save "HKLM\SAM" "%HIVE_DIR%SAM.hiv" /y
if errorlevel 1 exit /b 1
reg save "HKU\.DEFAULT" "%HIVE_DIR%DEFAULT.hiv" /y
if errorlevel 1 exit /b 1

call Step0_Init_Storage.bat
if errorlevel 1 exit /b 1

cscript //nologo Run_WinReg_Job.vbs LANG:EN "ARG:1" "ARG:ON Symmetric Hives" "ARG:%MOUNTS%" J4300OnToAccDB
if errorlevel 1 exit /b 1

cscript //nologo Run_WinReg_Job.vbs LANG:EN "ARG:2" "ARG:%FILES%" "ARG:%MOUNTS%" "ARG:ACCDB" J4301LLOfflineHive
if errorlevel 1 exit /b 1

echo [TEST 4] Verifying IPNT=1 and IPNT=2 and building full CC table in AccDB...
call Step3_Compare_1_vs_2_ToAccDB.bat
if errorlevel 1 exit /b 1

echo.
echo [SUCCESS / УСПЕХ] Test4_On_vs_LL_SameHives completed! Report: DWH_Registry_AccDB_CC\TS_RG_CC.accdb
