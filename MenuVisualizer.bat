@echo off
:: ============================================================================
:: MenuVisualizer.bat — One-Click Standalone Desktop Launcher
:: ============================================================================
:: Double-click this file to launch the POS Menu Visualizer as a native
:: desktop window on Windows. No command typing required!
:: Optional test/sample flag: MenuVisualizer.bat --samples
:: ============================================================================

setlocal
cd /d "%~dp0"

if exist ".venv\Scripts\pythonw.exe" (
    start "" ".venv\Scripts\pythonw.exe" main.py %*
) else if exist ".venv\Scripts\python.exe" (
    start "" ".venv\Scripts\python.exe" main.py %*
) else (
    echo.
    echo ============================================================================
    echo [ERROR] Virtual environment not found in .venv!
    echo Please make sure the project dependencies are installed.
    echo ============================================================================
    echo.
    pause
)
