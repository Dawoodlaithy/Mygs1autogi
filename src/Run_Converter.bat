@echo off
setlocal
cd /d "%~dp0"
set "UV_CACHE_DIR=%~dp0.cache\uv"
set "PYTHONDONTWRITEBYTECODE=1"
uv run --project "%~dp0." python "%~dp0main.py"
if errorlevel 1 (
    echo.
    echo Converter could not start. Check that uv and Python with Tkinter are installed.
    pause
    exit /b 1
)
endlocal
