@echo off
REM Git repository setup script
REM Run this after installing Git

echo ========================================
echo Setting up Git repository...
echo ========================================
echo.

REM Check if git is available
where git >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Git is not installed or not in PATH.
    echo.
    echo Please install Git from: https://git-scm.com/download/win
    echo Or use GitHub Desktop: https://desktop.github.com/
    echo.
    pause
    exit /b 1
)

echo [1/4] Initializing Git repository...
git init
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to initialize Git repository
    pause
    exit /b 1
)

echo.
echo [2/4] Adding files to repository...
git add .
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to add files
    pause
    exit /b 1
)

echo.
echo [3/4] Creating initial commit...
git commit -m "Initial commit: PowerPoint automation pipeline"
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Failed to create commit
    echo Note: If this is your first time using Git, you may need to configure:
    echo   git config --global user.name "Your Name"
    echo   git config --global user.email "your.email@example.com"
    pause
    exit /b 1
)

echo.
echo [4/4] Repository setup complete!
echo.
echo ========================================
echo Next steps:
echo ========================================
echo.
echo 1. Create a repository on GitHub/GitLab/Bitbucket
echo 2. Add the remote repository:
echo    git remote add origin <your-repo-url>
echo 3. Push your code:
echo    git push -u origin main
echo    (or 'master' if your default branch is master)
echo.
echo Files included in repository:
echo   - All Python source files (.py)
echo   - config.example.json (template)
echo   - requirements.txt
echo   - README.md
echo   - .gitignore
echo.
echo Files excluded (as per .gitignore):
echo   - config.json (personal config)
echo   - pp_test.pptx (test files)
echo   - *_refined.pptx (output files)
echo   - __pycache__/ (Python cache)
echo.
pause
