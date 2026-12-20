@echo off
chcp 65001 > nul
cd /d "%~dp0"

:: ============================================================================
:: [EN] TEST 2 (LL-Engine Full Pipeline):
::      1. Extract first binary SYSTEM hive (IPNT=1, RECREATE AccDB DWH)
::      2. Extract second binary SYSTEM hive (IPNT=2, APPEND AccDB DWH)
::      3. Perform streaming 3D comparison and export differences to Excel
::
:: [RU] ТЕСТ 2 (Полный конвейер LL-движка):
::      1. Разбор первого бинарного куста SYSTEM (IPNT=1, пересоздание AccDB DWH)
::      2. Разбор второго бинарного куста SYSTEM (IPNT=2, дозапись в AccDB DWH)
::      3. Потоковое 3D-сравнение и выгрузка расхождений в Excel (TS_RG_CC.xlsx)
:: ============================================================================

call Step1_LL_Hive1_ToDWH.bat
if errorlevel 1 exit /b 1

call Step2_LL_Hive2_ToDWH.bat
if errorlevel 1 exit /b 1

call Step3_Compare_1_vs_2_ToExcel.bat

if errorlevel 1 exit /b 1

echo.
echo [SUCCESS / УСПЕХ] Test2_LL_Full_Pipeline completed! Report: DWH_Registry_Excel_CC\TS_RG_CC.xlsx
