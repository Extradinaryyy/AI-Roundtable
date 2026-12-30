@echo off
setlocal
set "SCRIPT_DIR=%~dp0"
cd /d "%SCRIPT_DIR%"
set "PYTHONUTF8=1"
set "PY_EXE="
set "PY_ARGS="

if exist "%LOCALAPPDATA%\Python\bin\python.exe" (
    "%LOCALAPPDATA%\Python\bin\python.exe" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
    if not errorlevel 1 set "PY_EXE=%LOCALAPPDATA%\Python\bin\python.exe"
)
if defined PY_EXE goto :run

for /d %%D in ("%LOCALAPPDATA%\Python\pythoncore-*") do (
    if not defined PY_EXE if exist "%%~fD\python.exe" (
        "%%~fD\python.exe" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
        if not errorlevel 1 set "PY_EXE=%%~fD\python.exe"
    )
)
if defined PY_EXE goto :run

py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
if not errorlevel 1 (
    set "PY_EXE=py"
    set "PY_ARGS=-3"
    goto :run
)

python -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
if not errorlevel 1 (
    set "PY_EXE=python"
    goto :run
)

echo [ERROR] Python 3.10+ not found.
pause
exit /b 1

:run
"%PY_EXE%" %PY_ARGS% "%SCRIPT_DIR%web_ui.py" %*
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" (
    echo.
    echo [ERROR] AI Council Web UI exited with code %RC%.
    pause
)
exit /b %RC%
