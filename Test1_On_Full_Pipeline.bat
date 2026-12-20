@echo off
chcp 65001 > nul
cd /d "%~dp0"

:: ============================================================================
:: [EN] TEST 1 (ON-Engine Full Pipeline):
::      1. Capture full live registry snapshot IPNT=1 (RECREATE AccDB DWH)
::      2. Capture full live registry snapshot IPNT=2 (APPEND AccDB DWH)
::      3. Perform streaming 3D comparison and export differences to Excel
::
:: [RU] ТЕСТ 1 (Полный конвейер ON-движка):
::      1. Снятие полного снимка живого реестра IPNT=1 (пересоздание AccDB DWH)
::      2. Снятие полного снимка живого реестра IPNT=2 (дозапись в AccDB DWH)
::      3. Потоковое 3D-сравнение и выгрузка расхождений в Excel (TS_RG_CC.xlsx)
:: ============================================================================

call Step1_On_PC1_Snapshot1.bat
if errorlevel 1 exit /b 1

call Step2_On_PC2_Snapshot2.bat
if errorlevel 1 exit /b 1

call Step3_Compare_1_vs_2_ToExcel.bat
if errorlevel 1 exit /b 1

echo.
echo [SUCCESS / УСПЕХ] Test1_On_Full_Pipeline completed! Report: DWH_Registry_Excel_CC\TS_RG_CC.xlsx
