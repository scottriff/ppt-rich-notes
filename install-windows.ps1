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

# Step 3 - register with Office's WEF sideloader.
# Critical: Office expects (a) the registry VALUE NAME to be the manifest's <Id> GUID,
# and (b) the VALUE DATA to be the full path to the manifest.xml FILE (not the folder).
# Using a non-GUID name or a folder path causes Office to silently ignore the entry —
# the add-in installs without errors but never appears on the ribbon.
if (-not (Test-Path $RegistryKey)) {
    New-Item -Path $RegistryKey -Force | Out-Null
}
try {
    [xml]$manifestXml = Get-Content $ManifestPath
    $ns = New-Object System.Xml.XmlNamespaceManager($manifestXml.NameTable)
    $ns.AddNamespace('o', 'http://schemas.microsoft.com/office/appforoffice/1.1')
    $manifestId = $manifestXml.SelectSingleNode('/o:OfficeApp/o:Id', $ns).InnerText
}
catch {
    Write-Host '  Could not read <Id> from manifest. Aborting.' -ForegroundColor Red
    Write-Host ('  Error: {0}' -f $_.Exception.Message) -ForegroundColor Yellow
    Read-Host 'Press Enter to close'
    exit 1
}

# Aggressive cleanup: remove ANY existing WEF/Developer value whose name or data
# references this add-in. Handles upgrades from any prior installer iteration,
# folder-path-vs-file-path mismatches, trailing slashes, and case differences.
$existingValues = Get-Item -Path $RegistryKey -ErrorAction SilentlyContinue
if ($existingValues) {
    foreach ($valueName in $existingValues.GetValueNames()) {
        $valueData = $existingValues.GetValue($valueName)
        $valueDataStr = if ($valueData) { $valueData.ToString().Trim().TrimEnd('\') } else { '' }
        $matchByName = $valueName -ieq 'PptRichNotes' -or $valueName -ieq $manifestId
        $matchByData = $valueDataStr -ilike '*ppt-rich-notes*'
        if ($matchByName -or $matchByData) {
            Write-Host ('  Removing prior entry: {0}' -f $valueName) -ForegroundColor Gray
            Remove-ItemProperty -Path $RegistryKey -Name $valueName -ErrorAction SilentlyContinue
        }
    }
}

# Register with manifest GUID as value name + file path as value data.
New-ItemProperty -Path $RegistryKey -Name $manifestId -Value $ManifestPath -PropertyType String -Force | Out-Null
Write-Host ('  Registered with Office. Manifest Id: {0}' -f $manifestId) -ForegroundColor Green

# Step 4 - PowerPoint must be fully restarted to pick up the new registry entry.
# Office's WEF loader scans HKCU\...\WEF\Developer only at process start; any
# already-running POWERPNT.EXE will miss the new add-in. Offer to close them.
$pptProcs = @(Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue)
if ($pptProcs.Count -gt 0) {
    Write-Host ''
    Write-Host ('  PowerPoint is currently running ({0} process{1}).' -f $pptProcs.Count, ($(if ($pptProcs.Count -eq 1) {''} else {'es'}))) -ForegroundColor Yellow
    Write-Host '  The add-in will NOT appear on the ribbon until you fully close + reopen PowerPoint.' -ForegroundColor Yellow
    Write-Host ''
    $resp = Read-Host '  Close PowerPoint now? (saves are NOT triggered — save your decks first!) [y/N]'
    if ($resp -match '^[Yy]') {
        # Re-fetch in case user saved in the meantime
        Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Milliseconds 800
        $stillRunning = @(Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue)
        if ($stillRunning.Count -eq 0) {
            Write-Host '  PowerPoint closed.' -ForegroundColor Green
        } else {
            Write-Host ('  Could not close {0} PowerPoint process(es). Close them manually via Task Manager.' -f $stillRunning.Count) -ForegroundColor Red
        }
    } else {
        Write-Host '  OK — close PowerPoint yourself before testing.' -ForegroundColor Gray
    }
}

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
Write-Host ('    {0}\{1}' -f $RegistryKey, $manifestId) -ForegroundColor Gray
Write-Host ''
Read-Host 'Press Enter to close'
