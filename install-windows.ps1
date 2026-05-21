# install-windows.ps1
#
# One-click installer for the Rich Notes PowerPoint add-in (Windows).
# Run this once; restart PowerPoint; the Rich Notes button appears on the Home tab.
#
# How it works:
#   1. Downloads the latest manifest.xml from GitHub Pages
#   2. Saves it to a folder under %LOCALAPPDATA%
#   3. Registers that folder as a Trusted Add-in Catalog via the registry
#      (`HKCU:\Software\Microsoft\Office\16.0\WEF\Developer\<id>`)
#   4. Prompts the user to restart PowerPoint
#
# Stop: no long-running processes are left behind. Closing this window after
# completion is safe.

$ErrorActionPreference = 'Stop'

$ManifestUrl = 'https://scottriff.github.io/ppt-rich-notes/manifest.xml'
$InstallDir  = Join-Path $env:LOCALAPPDATA 'ppt-rich-notes'
$ManifestPath = Join-Path $InstallDir 'manifest.xml'
$RegistryKey = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'

Write-Host ''
Write-Host '======================================================' -ForegroundColor Cyan
Write-Host '  Rich Notes PowerPoint Add-in - Installing...' -ForegroundColor Cyan
Write-Host '======================================================' -ForegroundColor Cyan
Write-Host ''

# Step 1 - prepare install folder
if (-not (Test-Path $InstallDir)) {
    New-Item -ItemType Directory -Path $InstallDir -Force | Out-Null
}
Write-Host ('  Install folder: {0}' -f $InstallDir) -ForegroundColor Gray

# Step 2 - download manifest from GitHub Pages
Write-Host '  Downloading manifest...' -ForegroundColor Gray
try {
    Invoke-WebRequest -Uri $ManifestUrl -OutFile $ManifestPath -UseBasicParsing
}
catch {
    Write-Host ''
    Write-Host '  Manifest download failed.' -ForegroundColor Red
    Write-Host ('  URL: {0}' -f $ManifestUrl) -ForegroundColor Yellow
    Write-Host ('  Error: {0}' -f $_.Exception.Message) -ForegroundColor Yellow
    Write-Host ''
    Write-Host '  Likely causes:' -ForegroundColor Yellow
    Write-Host '    - No internet connection' -ForegroundColor Yellow
    Write-Host '    - GitHub Pages not yet enabled on the repo' -ForegroundColor Yellow
    Write-Host '    - Corporate firewall blocking github.io' -ForegroundColor Yellow
    Write-Host ''
    Read-Host 'Press Enter to close'
    exit 1
}
Write-Host '  Manifest saved.' -ForegroundColor Green

# Step 3 - register as a Trusted Add-in Catalog
# Office reads `HKCU\...\WEF\Developer\<arbitrary-id>` to discover sideloaded
# manifests. We use a stable folder path so re-running the script overwrites
# the existing registration instead of creating duplicates.
if (-not (Test-Path $RegistryKey)) {
    New-Item -Path $RegistryKey -Force | Out-Null
}
$registrationId = 'PptRichNotes'
$valueName = $registrationId
New-ItemProperty -Path $RegistryKey -Name $valueName -Value $InstallDir -PropertyType String -Force | Out-Null
Write-Host '  Registered with Office.' -ForegroundColor Green

Write-Host ''
Write-Host '======================================================' -ForegroundColor Green
Write-Host '  Install complete.' -ForegroundColor Green
Write-Host '' -ForegroundColor Green
Write-Host '  NEXT STEPS:' -ForegroundColor Green
Write-Host '    1. Close PowerPoint completely (if open).' -ForegroundColor Green
Write-Host '    2. Reopen PowerPoint with any deck.' -ForegroundColor Green
Write-Host '    3. The Rich Notes button appears on the Home tab,' -ForegroundColor Green
Write-Host '       in a group on the right side of the ribbon.' -ForegroundColor Green
Write-Host '======================================================' -ForegroundColor Green
Write-Host ''
Write-Host '  To update the add-in later: just re-run this script.' -ForegroundColor Gray
Write-Host '  To uninstall: delete the registry value at' -ForegroundColor Gray
Write-Host ('    {0}\{1}' -f $RegistryKey, $valueName) -ForegroundColor Gray
Write-Host ''
Read-Host 'Press Enter to close'
