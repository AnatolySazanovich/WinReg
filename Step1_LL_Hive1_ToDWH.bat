@echo off
chcp 65001 > nul
cd /d "%~dp0"

:: ============================================================================
:: [EN] STEP 1 (LL-Engine): Dump live HKLM\SYSTEM hive to Hives\SYSTEM_PC1.hiv
::      and extract it into AccDB DWH as snapshot IPNT=1.
::      NOTE: Saving HKLM\SYSTEM requires running this .bat as Administrator.
::      Alternative: copy an offline System32\config\SYSTEM file into Hives\SYSTEM_PC1.hiv
::      before running this script.
::
:: [RU] ШАГ 1 (LL-движок): Выгрузка куста HKLM\SYSTEM в Hives\SYSTEM_PC1.hiv
::      и низкоуровневый разбор в AccDB DWH как контрольная точка IPNT=1.
::      ПРИМЕЧАНИЕ: Для выполнения 'reg save HKLM\SYSTEM' запустите батник от имени Администратора.
::      Альтернатива: заранее скопируйте файл System32\config\SYSTEM с неактивного диска
::      в папку Hives\SYSTEM_PC1.hiv перед запуском.
:: ============================================================================

if not exist "%~dp0Hives" mkdir "%~dp0Hives"

set HIVE_TARGET=%~dp0Hives\SYSTEM_PC1.hiv

echo [STEP 1 / ШАГ 1] Exporting HKLM\SYSTEM to %HIVE_TARGET% ...
reg save HKLM\SYSTEM "%HIVE_TARGET%" /y

if errorlevel 1 (
    echo.
    echo [WARN] Failed to export live HKLM\SYSTEM. Run as Administrator, or place an offline SYSTEM file into:
    echo        %HIVE_TARGET%
    echo [ВНИМАНИЕ] Не удалось выгрузить HKLM\SYSTEM. Запустите от имени Администратора или скопируйте файл SYSTEM вручную в:
    echo            %HIVE_TARGET%
    if not exist "%HIVE_TARGET%" (
        exit /b %errorlevel%
    )
)

echo [STEP 1 / ШАГ 1] Extracting binary hive into AccDB as IPNT=1...
call _Engine_LLToDWH.bat 1 "%HIVE_TARGET%" "HKLM\SYSTEM" RECREATE

