@echo off
chcp 65001 >nul 2>&1
set PYTHONIOENCODING=utf-8

REM Auto-detect Python: try py launcher first, then common paths
set PYTHON=
for %%p in (py python3 python) do (
    where %%p >nul 2>&1
    if not errorlevel 1 (
        %%p -c "import sys; exit(0 if sys.version_info >= (3,8) else 1)" >nul 2>&1
        if not errorlevel 1 set PYTHON=%%p && goto :found
    )
)

REM Fallback: check known install locations
for %%d in (
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
    "C:\Python312\python.exe"
    "C:\Python311\python.exe"
) do (
    if exist %%d set PYTHON=%%d && goto :found
)

echo [ERROR] Python 3.8+ not found
exit /b 1

:found
"%PYTHON%" "D:\Desktop\anymd.py" %*
