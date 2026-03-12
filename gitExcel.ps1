# Navigate to VTSO directory
cd C:\Users\Cle\source\repos\VTSO

# Create a .gitignore file to exclude temporary and user-specific files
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
~$*.xlsx
~$*.pptx
*.xlsx
*.pptx
!RunExcelApp.xlsx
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

# Initialize repository
git init

# Add all files
git add .

# Create commit
git commit -m "Initial commit: RunExcelApp PowerShell script with Excel Interop automation"

echo ""
echo "Now create a repository on GitHub named 'RunExcelApp'"
echo "Go to: https://github.com/new"
echo ""
$repoUrl = Read-Host "Enter your GitHub repository URL (e.g., https://github.com/quasar888/RunExcelApp.git)"

# Add remote
git remote add origin $repoUrl

# Push to GitHub
git push -u origin main

# If push fails due to branch name, try master
if ($LASTEXITCODE -ne 0) {
    Write-Host "Trying with 'master' branch instead of 'main'..." -ForegroundColor Yellow
    git push -u origin master
}