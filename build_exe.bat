@echo off
echo ========================================
echo Building Email Automation System EXE
echo ========================================
echo.

REM Clean previous build
echo Cleaning previous build...
if exist build rmdir /s /q build
if exist dist\desktop_app.exe del /q dist\desktop_app.exe

echo.
echo Building executable...
pyinstaller desktop_app.spec --clean --noconfirm

echo.
if exist dist\desktop_app.exe (
    echo ========================================
    echo Build successful!
    echo Executable location: dist\desktop_app.exe
    echo ========================================
) else (
    echo ========================================
    echo Build failed! Check errors above.
    echo ========================================
)

pause


