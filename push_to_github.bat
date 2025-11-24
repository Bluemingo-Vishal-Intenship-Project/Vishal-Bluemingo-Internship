@echo off
echo ========================================
echo Pushing Email Automation System to GitHub
echo ========================================
echo.
echo IMPORTANT: You need a Personal Access Token!
echo.
echo If you don't have one:
echo 1. Go to: https://github.com/settings/tokens
echo 2. Click "Generate new token (classic)"
echo 3. Name it: "Email Automation"
echo 4. Select scope: "repo" (check the box)
echo 5. Click "Generate token"
echo 6. COPY THE TOKEN (you won't see it again!)
echo.
echo ========================================
echo.
pause

cd /d "%~dp0"

echo.
echo Pushing to GitHub...
echo When prompted:
echo   - Username: Enter your GitHub username
echo   - Password: Paste your Personal Access Token (NOT your GitHub password!)
echo.

git push -u origin main

if errorlevel 1 (
    echo.
    echo ========================================
    echo PUSH FAILED!
    echo ========================================
    echo.
    echo Common issues:
    echo 1. Used GitHub password instead of token
    echo    Solution: Use Personal Access Token as password
    echo.
    echo 2. Token doesn't have "repo" scope
    echo    Solution: Create new token with "repo" scope checked
    echo.
    echo 3. Don't have write access to repository
    echo    Solution: Contact repository owner
    echo.
    echo Get help: See GITHUB_SETUP.md for detailed instructions
    echo ========================================
) else (
    echo.
    echo ========================================
    echo SUCCESS! 
    echo ========================================
    echo.
    echo Your code is now on GitHub!
    echo Repository: https://github.com/Bluemingo-Vishal-Intenship-Project/Vishal-Bluemingo-Internship
    echo.
    echo Others can now:
    echo - Clone your repository
    echo - Install dependencies: pip install -r requirements.txt
    echo - Copy config.example.py to config.py
    echo - Add their credentials
    echo - Run: python desktop_app.py
    echo ========================================
)

echo.
pause


