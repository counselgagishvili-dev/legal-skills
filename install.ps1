# Installs the skills in this folder into Claude (%USERPROFILE%\.claude\skills).
# Usage: double-click install.cmd, or run: powershell -ExecutionPolicy Bypass -File install.ps1
# -Target lets you install somewhere else (used for testing).
param([string]$Target = (Join-Path $env:USERPROFILE '.claude\skills'))

$ErrorActionPreference = 'Stop'
$source = Join-Path $PSScriptRoot 'skills'
New-Item -ItemType Directory -Force -Path $Target | Out-Null

foreach ($skill in Get-ChildItem -LiteralPath $source -Directory) {
    $dest = Join-Path $Target $skill.Name
    if (Test-Path -LiteralPath $dest) {
        # Ask before replacing an existing skill with the same name; keep the old one as a backup.
        $answer = Read-Host "Skill '$($skill.Name)' is already installed. Replace it? The old one is kept as a backup. (Y/N)"
        if ($answer -notmatch '^[Yy]') { Write-Host "Skipped: $($skill.Name)"; continue }
        $backup = "$dest.backup-$(Get-Date -Format 'yyyy-MM-dd-HHmmss')"
        Move-Item -LiteralPath $dest -Destination $backup
        Write-Host "Old version saved as: $backup"
    }
    Copy-Item -LiteralPath $skill.FullName -Destination $dest -Recurse
    Write-Host "Installed: $($skill.Name)"
}

Write-Host ''
Write-Host 'Done. Restart the Claude app, then type /sort-dump or /intake.'
