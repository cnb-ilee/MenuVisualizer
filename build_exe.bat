@echo off
setlocal
echo ==========================================================
echo Building MenuVisualizer Standalone Executable (.exe)
echo ==========================================================

if not exist ".venv\Scripts\pyinstaller.exe" (
    echo Installing PyInstaller in virtual environment...
    .\.venv\Scripts\python -m pip install pyinstaller
)

echo Cleaning previous builds...
if exist "dist" rmdir /s /q "dist"
if exist "build" rmdir /s /q "build"

echo Compiling executable with PyInstaller...
.\.venv\Scripts\pyinstaller --clean MenuVisualizer.spec

if %ERRORLEVEL% EQU 0 (
    echo.
    echo ==========================================================
    echo Build SUCCESSFUL!
    echo Executable location: dist\MenuVisualizer.exe
    echo ==========================================================
) else (
    echo.
    echo [ERROR] PyInstaller build failed with error code %ERRORLEVEL%.
)
endlocal
