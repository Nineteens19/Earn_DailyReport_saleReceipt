@echo off
REM ============================================================
REM  Daily Sales Receipt to ExcelGLJNL Runner Script (Windows)
REM  Self-contained Portable Environment
REM ============================================================

setlocal enabledelayedexpansion

REM Set working directory to the script folder
cd /d "%~dp0"

echo ============================================================
echo  Starting Daily Sales Receipt to ExcelGLJNL Conversion...
echo ============================================================

REM 1. Set Path to prioritize local embedded Python runtime
if exist "%~dp0python\python.exe" (
    echo [INFO] Using Embedded Python Runtime at: .\python\python.exe
    set "PYTHONHOME=%~dp0python"
    set "PYTHONPATH=%~dp0python;%~dp0python\Lib\site-packages;%~dp0python\site-packages"
    set "PATH=%~dp0python;%~dp0python\Scripts;%PATH%"
    set "PYTHON_CMD=%~dp0python\python.exe"
    goto :RUN_PYTHON
)

if exist "%~dp0runtime\python.exe" (
    echo [INFO] Using Embedded Python Runtime at: .\runtime\python.exe
    set "PYTHONHOME=%~dp0runtime"
    set "PYTHONPATH=%~dp0runtime;%~dp0runtime\Lib\site-packages;%~dp0runtime\site-packages"
    set "PATH=%~dp0runtime;%~dp0runtime\Scripts;%PATH%"
    set "PYTHON_CMD=%~dp0runtime\python.exe"
    goto :RUN_PYTHON
)

REM 2. Check for Standalone EXE
if exist "convert_receipts.exe" (
    echo [INFO] Running standalone executable: convert_receipts.exe
    convert_receipts.exe %*
    goto :CHECK_RESULT
)

REM 3. Fallback to System Python
python --version >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    set "PYTHON_CMD=python"
    goto :RUN_PYTHON
)

python3 --version >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    set "PYTHON_CMD=python3"
    goto :RUN_PYTHON
)

py --version >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    set "PYTHON_CMD=py"
    goto :RUN_PYTHON
)

echo.
echo [ERROR] ไม่พบ Python หรือตัวรันโปรแกรมในเครื่องนี้
pause
exit /b 1

:RUN_PYTHON
"%PYTHON_CMD%" convert_receipts.py %*

:CHECK_RESULT
if %ERRORLEVEL% EQU 0 (
    echo ============================================================
    echo  [DONE] Conversion completed successfully!
    echo  Output files:
    echo    - RV\ExcelGLJNL.xlsx
    echo    - RV\GLJNL.TXT
    echo ============================================================
) else (
    echo ============================================================
    echo  [ERROR] Conversion failed! Exit Code: %ERRORLEVEL%
    echo ============================================================
)

echo.
echo Press any key to exit...
pause >nul
