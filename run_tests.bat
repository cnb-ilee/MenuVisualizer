@echo off
:: ============================================================================
:: run_tests.bat — One-Click Automated Test Runner
:: ============================================================================
:: Double-click this file or run it in the terminal to execute the full
:: test suite across all parsers, converters, audit engines, and web APIs.
:: ============================================================================

setlocal
cd /d "%~dp0"

echo ============================================================================
echo   RUNNING FULL POS MENU VISUALIZER TEST SUITE
echo ============================================================================
echo.

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" tests\run_all.py
) else (
    python tests\run_all.py
)

echo.
echo ============================================================================
pause
