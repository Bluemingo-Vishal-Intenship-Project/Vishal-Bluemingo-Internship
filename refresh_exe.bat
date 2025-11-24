@echo off
echo Refreshing desktop_app.exe with latest changes...
echo.

cd /d "%~dp0"

REM Try pyinstaller first, if not found try python -m PyInstaller
pyinstaller desktop_app.spec --clean --noconfirm 2>nul
if errorlevel 1 (
    echo Trying with python -m PyInstaller...
    python -m PyInstaller desktop_app.spec --clean --noconfirm
)

echo.
if exist dist\desktop_app.exe (
    echo ========================================
    echo SUCCESS! Exe refreshed successfully!
    echo Location: dist\desktop_app.exe
    echo ========================================
) else (
    echo ========================================
    echo ERROR: Build failed!
    echo Make sure PyInstaller is installed:
    echo   pip install pyinstaller
    echo ========================================
)

pause


