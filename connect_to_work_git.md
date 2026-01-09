# Connecting to Work Git Repository

## Step 1: Create Repository on Your Work Git Server

### If using Azure DevOps:
1. Go to your Azure DevOps organization: https://dev.azure.com
2. Navigate to your project
3. Click "Repos" → "Files"
4. Click "New repository" or "Import repository"
5. Name it (e.g., `automatisering_strategi_indsats`)
6. **Don't** initialize with README (you already have one)
7. Copy the repository URL (looks like: `https://dev.azure.com/yourorg/yourproject/_git/reponame`)

### If using GitHub Enterprise:
1. Go to your GitHub Enterprise instance
2. Click "New repository"
3. Name it (e.g., `automatisering_strategi_indsats`)
4. **Don't** initialize with README
5. Copy the repository URL

### If using GitLab:
1. Go to your GitLab instance
2. Click "New project" → "Create blank project"
3. Name it (e.g., `automatisering_strategi_indsats`)
4. **Don't** initialize with README
5. Copy the repository URL

## Step 2: Configure Git (if not already done)

Run these commands with your work credentials:

```bash
git config --global user.name "Your Full Name"
git config --global user.email "your.work.email@company.com"
```

## Step 3: Add Remote and Push

Once you have the repository URL, run:

```bash
# Add the remote repository
git remote add origin <your-repository-url>

# Push your code
git push -u origin master
```

## Quick Setup Script

Alternatively, run `connect_work_git.ps1` and it will guide you through the process.
