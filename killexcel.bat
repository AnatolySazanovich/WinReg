@echo off
chcp 65001 > nul

REM ============================================================================
REM [EN] Forcefully terminates all running/hung EXCEL.EXE processes.
REM      WARNING: Save all open Excel workbooks before running this script!
REM
REM [RU] Принудительное завершение всех запущенных/зависших процессов EXCEL.EXE.
REM      ВНИМАНИЕ: Сохраните все открытые книги Excel перед запуском скрипта!
REM ============================================================================

echo [KILL-EXCEL] Terminating all EXCEL.EXE instances...
taskkill /f /im EXCEL.EXE 2>nul

if errorlevel 1 (
    echo [INFO] No running EXCEL.EXE processes found. / Активные процессы EXCEL.EXE не найдены.
) else (
    echo [OK] All EXCEL.EXE processes terminated. / Все процессы EXCEL.EXE завершены.
)
