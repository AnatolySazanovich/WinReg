@echo off
chcp 1251 > nul
cd /d "%~dp0"

:: Настройка длительности паузы (в секундах) между базовым и контрольным снимками реестра
set PAUSE_SEC=10

echo ============================================================================
echo   WINREG DWH: ПОТОК ЗАДАНИЙ АНАЛИЗА РЕЕСТРА В ЕДИНОМ СЕАНСЕ EXCEL
echo ============================================================================

cscript //nologo Run_WinReg_Job.vbs ^
    J3111ReCreate5Tables ^
    J3121RegToKeysVals1 ^
    WAIT:%PAUSE_SEC% ^
    J3122RegToKeysVals2 ^
    J3131KeysValsToKVals1 ^
    J3132KeysValsToKVals2 ^
    J3141KValsToCCKVals

if errorlevel 1 goto :ERR

echo ============================================================================
echo   ПОТОК ЗАДАНИЙ УСПЕШНО ЗАВЕРШЕН! Отчет готов: TS_RG_CCKVals.xlsx
echo ============================================================================
exit /b 0

:ERR
echo [КРИТИЧЕСКИЙ СБОЙ] Выполнение потока заданий прервано!
pause
exit /b 1
