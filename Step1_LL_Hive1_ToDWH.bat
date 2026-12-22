@echo off
chcp 65001 > nul
cd /d "%~dp0"

REM ============================================================================
REM [EN] STEP 1 (LL-Engine): Dump live HKLM\SYSTEM hive to Hives\SYSTEM_PC1.hiv
REM      and extract it into AccDB DWH as snapshot IPNT=1.
REM      NOTE: Saving HKLM\SYSTEM requires running this .bat as Administrator.
REM      Alternative: copy an offline System32\config\SYSTEM file into
REM      Hives\SYSTEM_PC1.hiv before running this script.
REM
REM [RU] ШАГ 1 (LL-движок): Выгрузка куста HKLM\SYSTEM в Hives\SYSTEM_PC1.hiv
REM      и низкоуровневый разбор в AccDB DWH как контрольная точка IPNT=1.
REM      ПРИМЕЧАНИЕ: Для выполнения 'reg save HKLM\SYSTEM' запустите батник
REM      от имени Администратора.
REM      Альтернатива: заранее скопируйте файл System32\config\SYSTEM с
REM      неактивного диска в папку Hives\SYSTEM_PC1.hiv перед запуском.
REM ============================================================================

net session >nul 2>&1
if errorlevel 1 (
    echo [ERROR / ОШИБКА] Run this script as Administrator.
    exit /b 1
)

if not exist "%~dp0Hives" mkdir "%~dp0Hives"
set "HIVE_TARGET=%~dp0Hives\SYSTEM_PC1.hiv"

echo [STEP 1 / ШАГ 1] Exporting HKLM\SYSTEM to %HIVE_TARGET% ...
reg save HKLM\SYSTEM "%HIVE_TARGET%" /y
if errorlevel 1 (
    echo [ERROR / ОШИБКА] reg save failed. Aborting.
    exit /b 1
)

if not exist "%HIVE_TARGET%" (
    echo [ERROR / ОШИБКА] Hive file was not created: %HIVE_TARGET%. Aborting.
    exit /b 1
)

echo [STEP 1 / ШАГ 1] Extracting binary hive into AccDB as IPNT=1...
call _Engine_LLToDWH.bat 1 "%HIVE_TARGET%" "HKLM\SYSTEM" RECREATE
if errorlevel 1 exit /b 1

