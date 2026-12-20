@echo off
chcp 65001 > nul
cd /d "%~dp0"

:: ============================================================================
:: [EN] STEP 2 (LL-Engine): Dump live HKLM\SYSTEM hive to Hives\SYSTEM_PC2.hiv
::      and append it into AccDB DWH as snapshot IPNT=2 (mode: APPEND).
::      NOTE: Saving HKLM\SYSTEM requires running this .bat as Administrator.
::      Alternative: copy an offline System32\config\SYSTEM file from PC2 into
::      Hives\SYSTEM_PC2.hiv before running this script.
::
:: [RU] ШАГ 2 (LL-движок): Выгрузка куста HKLM\SYSTEM в Hives\SYSTEM_PC2.hiv
::      и дозапись в AccDB DWH как контрольная точка IPNT=2 (режим: APPEND).
::      ПРИМЕЧАНИЕ: Для выполнения 'reg save HKLM\SYSTEM' запустите батник от имени Администратора.
::      Альтернатива: заранее скопируйте файл System32\config\SYSTEM со второго ПК
::      в папку Hives\SYSTEM_PC2.hiv перед запуском.
:: ============================================================================

if not exist "%~dp0Hives" mkdir "%~dp0Hives"

set HIVE_TARGET=%~dp0Hives\SYSTEM_PC2.hiv

echo [STEP 2 / ШАГ 2] Exporting HKLM\SYSTEM to %HIVE_TARGET% ...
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

echo [STEP 2 / ШАГ 2] Appending binary hive into AccDB as IPNT=2...
call _Engine_LLToDWH.bat 2 "%HIVE_TARGET%" "HKLM\SYSTEM" APPEND

