$repoRoot = Split-Path -Parent $PSScriptRoot
$releaseDir = Join-Path $repoRoot 'release'
if (-not (Test-Path $releaseDir)) {
    New-Item -ItemType Directory -Path $releaseDir -Force | Out-Null
}
$zipPath = Join-Path $releaseDir 'desktop-file-organizer-release.zip'
if (Test-Path $zipPath) { Remove-Item $zipPath -Force }
Compress-Archive -Path (Join-Path $repoRoot 'DesktopFileOrganizer.ps1'), (Join-Path $repoRoot 'run_organizer.bat'), (Join-Path $repoRoot 'README.md'), (Join-Path $repoRoot 'docs') -DestinationPath $zipPath
Write-Host "Created: $zipPath"
