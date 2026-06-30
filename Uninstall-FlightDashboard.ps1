#Requires -Version 5.1
<#
.SYNOPSIS
    Uninstalls Flight Dashboard from this machine.

.DESCRIPTION
    Removes the program files, desktop shortcut, and registry entry created
    by Install-FlightDashboard.ps1.  Optionally removes the RAPIDAPI_KEY
    environment variable.  No administrator rights are required.

.EXAMPLE
    .\Uninstall-FlightDashboard.ps1
#>

Set-StrictMode -Off
$ErrorActionPreference = 'SilentlyContinue'

$PRODUCT_NAME = "Flight Dashboard"
$REG_KEY      = "HKCU:\Software\FlightDashboard"

# -----------------------------------------------------------------
#  Helpers
# -----------------------------------------------------------------
function Write-Header {
    Write-Host ""
    Write-Host "  ============================================" -ForegroundColor Cyan
    Write-Host "    $PRODUCT_NAME  --  Uninstaller" -ForegroundColor Cyan
    Write-Host "  ============================================" -ForegroundColor Cyan
    Write-Host ""
}

function Write-OK   { param([string]$M); Write-Host "  [+] $M" -ForegroundColor Green }
function Write-Skip { param([string]$M); Write-Host "  [-] $M" -ForegroundColor DarkGray }
function Write-Warn { param([string]$M); Write-Host "  [!] $M" -ForegroundColor Yellow }

# -----------------------------------------------------------------
#  Banner
# -----------------------------------------------------------------
Write-Header

# -----------------------------------------------------------------
#  Read installation record
# -----------------------------------------------------------------
$record = Get-ItemProperty -Path $REG_KEY -ErrorAction SilentlyContinue

if (-not $record -or -not $record.InstallPath) {
    Write-Warn "No installation record found in registry."
    Write-Host "  If you installed manually, remove the program folder and" -ForegroundColor Gray
    Write-Host "  desktop shortcut by hand." -ForegroundColor Gray
    Write-Host ""
    Read-Host "  Press Enter to exit"
    exit 0
}

$installPath  = $record.InstallPath
$shortcutPath = $record.ShortcutPath

# -----------------------------------------------------------------
#  Confirm
# -----------------------------------------------------------------
Write-Host "  The following will be removed:" -ForegroundColor Gray
Write-Host ""
Write-Host "    Program folder : $installPath" -ForegroundColor White
Write-Host "    Desktop shortcut : $shortcutPath" -ForegroundColor White
Write-Host "    Registry entry : HKCU\Software\FlightDashboard" -ForegroundColor White
Write-Host ""
Write-Host "  Continue with uninstall? (y/N) : " -ForegroundColor White -NoNewline
$yn = Read-Host
if ($yn -notmatch '^[Yy]') {
    Write-Host ""
    Write-Host "  Uninstall cancelled." -ForegroundColor Yellow
    Write-Host ""
    Read-Host "  Press Enter to exit"
    exit 0
}

Write-Host ""

# -----------------------------------------------------------------
#  Remove desktop shortcut
# -----------------------------------------------------------------
if ($shortcutPath -and (Test-Path $shortcutPath)) {
    Remove-Item -Path $shortcutPath -Force
    Write-OK "Desktop shortcut removed."
} else {
    Write-Skip "Desktop shortcut not found (already removed)."
}

# -----------------------------------------------------------------
#  Remove program folder
# -----------------------------------------------------------------
if (Test-Path $installPath) {
    # If the shell is currently inside the install folder, step out first
    $here = (Get-Location).Path
    if ($here -like "$installPath*") {
        Set-Location $env:USERPROFILE
    }
    try {
        Remove-Item -Path $installPath -Recurse -Force
        Write-OK "Program folder removed: $installPath"
    } catch {
        Write-Warn "Could not fully remove program folder: $_"
        Write-Host "  You may need to delete it manually: $installPath" -ForegroundColor Gray
    }
} else {
    Write-Skip "Program folder not found (already removed)."
}

# -----------------------------------------------------------------
#  Remove registry entry
# -----------------------------------------------------------------
Remove-Item -Path $REG_KEY -Recurse -Force -ErrorAction SilentlyContinue
Write-OK "Registry entry removed."

# -----------------------------------------------------------------
#  Optionally remove API key
# -----------------------------------------------------------------
$existingKey = [System.Environment]::GetEnvironmentVariable("RAPIDAPI_KEY", "User")
if ($existingKey) {
    Write-Host ""
    Write-Host "  Your RAPIDAPI_KEY environment variable is still saved on this machine." -ForegroundColor Gray
    Write-Host "  Remove it? Only say Yes if you have no other apps using it. (y/N) : " -ForegroundColor White -NoNewline
    $yn = Read-Host
    if ($yn -match '^[Yy]') {
        [System.Environment]::SetEnvironmentVariable("RAPIDAPI_KEY", $null, "User")
        Write-OK "RAPIDAPI_KEY environment variable removed."
    } else {
        Write-Skip "RAPIDAPI_KEY kept."
    }
}

# -----------------------------------------------------------------
#  Done
# -----------------------------------------------------------------
Write-Host ""
Write-Host "  ============================================" -ForegroundColor Green
Write-Host "    $PRODUCT_NAME has been uninstalled." -ForegroundColor Green
Write-Host "  ============================================" -ForegroundColor Green
Write-Host ""
Read-Host "  Press Enter to exit"
