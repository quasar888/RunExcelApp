# Navigate to your VTSO directory
cd C:\Users\Cle\source\repos\VTSO

# Create a .gitignore file for PowerPoint app
@"
# PowerShell temporary files
*.ps1~
*.psm1~
*.psd1~
*.pssproj
*.user
*.suo

# Compiled code
*.exe
*.dll
*.pdb

# Office temporary files
~$*.pptx
*.pptx
!RunPowerPointApp.pptx

# User-specific files
*.user
*.userosscache
*.sln.docstates

# Build results
[Dd]ebug/
[Rr]elease/
x64/
build/
[Bb]in/
[Oo]bj/

# Visual Studio files
.vs/
*.csproj.user
*.vcxproj.filters
*.sln
*.csproj
!*.ps1
"@ | Out-File -FilePath .gitignore -Encoding UTF8

# Check if Git is installed
git --version

# If Git is installed, proceed
if ($LASTEXITCODE -eq 0) {
    # Initialize Git repository (if not already initialized)
    if (-not (Test-Path .git)) {
        git init
    }
    
    # Add all files
    git add .
    
    # Create commit
    git commit -m "Add RunPowerPointApp.ps1 with PowerPoint Interop automation"
    
    # Add the remote repository
    git remote add origin https://github.com/quasar888/RunPowerPointApp.git
    
    # Push to GitHub
    Write-Host "Pushing to GitHub repository: https://github.com/quasar888/RunPowerPointApp.git" -ForegroundColor Green
    git push -u origin main
    
    # If push fails due to branch name, try master
    if ($LASTEXITCODE -ne 0) {
        Write-Host "Trying with 'master' branch..." -ForegroundColor Yellow
        git push -u origin master
    }
} else {
    Write-Host "Git is not installed. Please install Git from: https://git-scm.com/download/win" -ForegroundColor Red
}