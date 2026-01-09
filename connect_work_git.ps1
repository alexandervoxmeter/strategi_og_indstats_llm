# Script to connect local repository to work Git server
# This will help you add a remote and push your code

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Connect to Work Git Repository" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Check if git is available
try {
    $gitVersion = git --version 2>&1
    Write-Host "[OK] Git found: $gitVersion" -ForegroundColor Green
} catch {
    Write-Host "[ERROR] Git is not found" -ForegroundColor Red
    Write-Host "Please restart your terminal after installing Git" -ForegroundColor Yellow
    exit 1
}

# Check if we're in a git repository
$isGitRepo = git rev-parse --git-dir 2>$null
if (-not $isGitRepo) {
    Write-Host "[ERROR] Not in a Git repository" -ForegroundColor Red
    Write-Host "Please run setup_git.ps1 first" -ForegroundColor Yellow
    exit 1
}

Write-Host ""
Write-Host "Current Git configuration:" -ForegroundColor Yellow
$userName = git config user.name
$userEmail = git config user.email
Write-Host "  Name:  $userName" -ForegroundColor Gray
Write-Host "  Email: $userEmail" -ForegroundColor Gray
Write-Host ""

if (-not $userName -or -not $userEmail) {
    Write-Host "[WARNING] Git user name/email not configured" -ForegroundColor Yellow
    Write-Host ""
    $configure = Read-Host "Would you like to configure it now? (y/n)"
    if ($configure -eq 'y' -or $configure -eq 'Y') {
        $name = Read-Host "Enter your full name"
        $email = Read-Host "Enter your work email"
        git config --global user.name $name
        git config --global user.email $email
        Write-Host "[OK] Git configured" -ForegroundColor Green
        Write-Host ""
    }
}

# Check existing remotes
Write-Host "Checking existing remotes..." -ForegroundColor Yellow
$remotes = git remote -v
if ($remotes) {
    Write-Host "Existing remotes:" -ForegroundColor Yellow
    Write-Host $remotes -ForegroundColor Gray
    Write-Host ""
    $replace = Read-Host "Remote 'origin' already exists. Replace it? (y/n)"
    if ($replace -eq 'y' -or $replace -eq 'Y') {
        git remote remove origin
        Write-Host "[OK] Removed existing 'origin' remote" -ForegroundColor Green
    } else {
        Write-Host "Keeping existing remote. Exiting." -ForegroundColor Yellow
        exit 0
    }
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Repository URL Information" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "You need to create a repository on your work Git server first." -ForegroundColor Yellow
Write-Host ""
Write-Host "Common Git server URLs:" -ForegroundColor Yellow
Write-Host "  Azure DevOps: https://dev.azure.com/org/project/_git/repo" -ForegroundColor Gray
Write-Host "  GitHub:       https://github.com/org/repo.git" -ForegroundColor Gray
Write-Host "  GitLab:       https://gitlab.com/org/repo.git" -ForegroundColor Gray
Write-Host "  Bitbucket:    https://bitbucket.org/org/repo.git" -ForegroundColor Gray
Write-Host ""

$repoUrl = Read-Host "Enter your repository URL"

if (-not $repoUrl) {
    Write-Host "[ERROR] No URL provided" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "[1/3] Adding remote repository..." -ForegroundColor Yellow
git remote add origin $repoUrl
if ($LASTEXITCODE -ne 0) {
    Write-Host "[ERROR] Failed to add remote" -ForegroundColor Red
    exit 1
}
Write-Host "[OK] Remote added" -ForegroundColor Green

Write-Host ""
Write-Host "[2/3] Verifying remote..." -ForegroundColor Yellow
git remote -v
Write-Host ""

Write-Host "[3/3] Ready to push!" -ForegroundColor Yellow
Write-Host ""
$pushNow = Read-Host "Would you like to push your code now? (y/n)"

if ($pushNow -eq 'y' -or $pushNow -eq 'Y') {
    Write-Host ""
    Write-Host "Pushing to remote repository..." -ForegroundColor Yellow
    Write-Host "You may be prompted for credentials..." -ForegroundColor Gray
    Write-Host ""
    
    git push -u origin master
    if ($LASTEXITCODE -eq 0) {
        Write-Host ""
        Write-Host "[SUCCESS] Code pushed successfully!" -ForegroundColor Green
        Write-Host ""
        Write-Host "Your colleague can now clone the repository:" -ForegroundColor Cyan
        Write-Host "  git clone $repoUrl" -ForegroundColor Gray
    } else {
        Write-Host ""
        Write-Host "[ERROR] Push failed" -ForegroundColor Red
        Write-Host "Common issues:" -ForegroundColor Yellow
        Write-Host "  - Authentication failed (check credentials)" -ForegroundColor Gray
        Write-Host "  - Repository doesn't exist (create it first)" -ForegroundColor Gray
        Write-Host "  - Network issues" -ForegroundColor Gray
        Write-Host ""
        Write-Host "You can try pushing manually later with:" -ForegroundColor Yellow
        Write-Host "  git push -u origin master" -ForegroundColor Cyan
    }
} else {
    Write-Host ""
    Write-Host "Remote added. Push when ready with:" -ForegroundColor Yellow
    Write-Host "  git push -u origin master" -ForegroundColor Cyan
}

Write-Host ""
