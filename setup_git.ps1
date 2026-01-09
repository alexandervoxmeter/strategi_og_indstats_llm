# Git Repository Setup Script
# Run this in PowerShell after Git is installed and terminal is restarted

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Setting up Git repository..." -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Check if git is available
try {
    $gitVersion = git --version 2>&1
    Write-Host "[OK] Git found: $gitVersion" -ForegroundColor Green
} catch {
    Write-Host "[ERROR] Git is not found in PATH" -ForegroundColor Red
    Write-Host ""
    Write-Host "Please:" -ForegroundColor Yellow
    Write-Host "1. Make sure Git is installed" -ForegroundColor Yellow
    Write-Host "2. Restart your terminal/PowerShell" -ForegroundColor Yellow
    Write-Host "3. Or use Git Bash instead" -ForegroundColor Yellow
    Write-Host ""
    exit 1
}

Write-Host ""
Write-Host "[1/4] Initializing Git repository..." -ForegroundColor Yellow
git init
if ($LASTEXITCODE -ne 0) {
    Write-Host "[ERROR] Failed to initialize Git repository" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "[2/4] Adding files to repository..." -ForegroundColor Yellow
git add .
if ($LASTEXITCODE -ne 0) {
    Write-Host "[ERROR] Failed to add files" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "[3/4] Checking what will be committed..." -ForegroundColor Yellow
git status --short

Write-Host ""
Write-Host "[4/4] Creating initial commit..." -ForegroundColor Yellow
git commit -m "Initial commit: PowerPoint automation pipeline"
if ($LASTEXITCODE -ne 0) {
    Write-Host "[WARNING] Commit failed. This might be because:" -ForegroundColor Yellow
    Write-Host "  - Git user name/email not configured" -ForegroundColor Yellow
    Write-Host "  - No changes to commit" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "If you need to configure Git, run:" -ForegroundColor Cyan
    Write-Host "  git config --global user.name `"Your Name`"" -ForegroundColor Cyan
    Write-Host "  git config --global user.email `"your.email@example.com`"" -ForegroundColor Cyan
    exit 1
}

Write-Host ""
Write-Host "[SUCCESS] Repository setup complete!" -ForegroundColor Green
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Next steps:" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "1. Create a repository on GitHub/GitLab/Bitbucket" -ForegroundColor Yellow
Write-Host "2. Add the remote repository:" -ForegroundColor Yellow
Write-Host "   git remote add origin <your-repo-url>" -ForegroundColor Cyan
Write-Host "3. Push your code:" -ForegroundColor Yellow
Write-Host "   git push -u origin main" -ForegroundColor Cyan
Write-Host "   (or 'master' if your default branch is master)" -ForegroundColor Gray
Write-Host ""
Write-Host "Files included:" -ForegroundColor Green
Write-Host "  - All Python source files (.py)" -ForegroundColor Gray
Write-Host "  - config.example.json (template)" -ForegroundColor Gray
Write-Host "  - requirements.txt" -ForegroundColor Gray
Write-Host "  - README.md" -ForegroundColor Gray
Write-Host "  - .gitignore" -ForegroundColor Gray
Write-Host ""
Write-Host "Files excluded:" -ForegroundColor Red
Write-Host "  - config.json (personal config)" -ForegroundColor Gray
Write-Host "  - pp_test.pptx (test files)" -ForegroundColor Gray
Write-Host "  - *_refined.pptx (output files)" -ForegroundColor Gray
Write-Host "  - __pycache__/ (Python cache)" -ForegroundColor Gray
Write-Host ""
