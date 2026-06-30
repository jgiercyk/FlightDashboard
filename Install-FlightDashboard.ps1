#Requires -Version 5.1
<#
.SYNOPSIS
    Installs Flight Dashboard on this machine.

.DESCRIPTION
    Copies the dashboard scripts to the chosen install location, saves your
    RapidAPI key as a permanent User environment variable, and creates a
    desktop shortcut.  No administrator rights are required.

.EXAMPLE
    .\Install-FlightDashboard.ps1
#>

Set-StrictMode -Off
$ErrorActionPreference = 'Stop'

$PRODUCT_NAME    = "Flight Dashboard"
$REG_KEY         = "HKCU:\Software\FlightDashboard"
$DEFAULT_INSTALL = Join-Path $env:LOCALAPPDATA "FlightDashboard"

$INSTALL_FILES = @(
    "Start-FlightServer.ps1"
    "Get-FlightData.ps1"
    "Test-FlightApiFields.ps1"
    "Uninstall-FlightDashboard.ps1"
    "README.md"
)

# -----------------------------------------------------------------
#  Helpers
# -----------------------------------------------------------------
function Write-Header {
    Write-Host ""
    Write-Host "  ============================================" -ForegroundColor Cyan
    Write-Host "    $PRODUCT_NAME  --  Installer" -ForegroundColor Cyan
    Write-Host "  ============================================" -ForegroundColor Cyan
    Write-Host ""
}

function Write-Step  { param([string]$M); Write-Host "  [ ] $M ..." -ForegroundColor White }
function Write-OK    { param([string]$M); Write-Host "  [+] $M"     -ForegroundColor Green }
function Write-Warn  { param([string]$M); Write-Host "  [!] $M"     -ForegroundColor Yellow }
function Write-Info  { param([string]$M); Write-Host "      $M"     -ForegroundColor DarkGray }

function Prompt-Input {
    param([string]$Label, [string]$Default = "")
    $hint = if ($Default) { " [$Default]" } else { "" }
    Write-Host "  $Label$hint : " -ForegroundColor White -NoNewline
    $val = Read-Host
    if ([string]::IsNullOrWhiteSpace($val) -and $Default) { return $Default }
    return $val.Trim()
}

# -----------------------------------------------------------------
#  Banner
# -----------------------------------------------------------------
Write-Header

# -----------------------------------------------------------------
#  Verify source files exist
# -----------------------------------------------------------------
$srcDir = $PSScriptRoot
$missing = $INSTALL_FILES | Where-Object { $_ -ne "Uninstall-FlightDashboard.ps1" -and -not (Test-Path (Join-Path $srcDir $_)) }
if ($missing) {
    Write-Host "  ERROR: The following source files were not found in:" -ForegroundColor Red
    Write-Host "         $srcDir" -ForegroundColor Red
    $missing | ForEach-Object { Write-Host "           - $_" -ForegroundColor Red }
    Write-Host ""
    Write-Host "  Run this installer from the Flight Dashboard distribution folder." -ForegroundColor Yellow
    Write-Host ""
    Read-Host "  Press Enter to exit"
    exit 1
}

# -----------------------------------------------------------------
#  Check for existing installation
# -----------------------------------------------------------------
$existing = Get-ItemProperty -Path $REG_KEY -ErrorAction SilentlyContinue
if ($existing -and $existing.InstallPath) {
    Write-Warn "$PRODUCT_NAME is already installed at:"
    Write-Info $existing.InstallPath
    Write-Host ""
    Write-Host "  Reinstall / upgrade to a new location? (y/N) : " -ForegroundColor White -NoNewline
    $yn = Read-Host
    if ($yn -notmatch '^[Yy]') {
        Write-Host ""
        Write-Host "  Installation cancelled." -ForegroundColor Yellow
        Write-Host ""
        Read-Host "  Press Enter to exit"
        exit 0
    }
    Write-Host ""
}

# -----------------------------------------------------------------
#  Install location
# -----------------------------------------------------------------
Write-Host "  Where would you like to install $PRODUCT_NAME?" -ForegroundColor Gray
Write-Host "  (Press Enter to accept the default)" -ForegroundColor DarkGray
Write-Host ""
$installPath = Prompt-Input -Label "Install folder" -Default $DEFAULT_INSTALL
$installPath = $installPath.Trim('"').Trim("'")
Write-Host ""

# -----------------------------------------------------------------
#  API Key
# -----------------------------------------------------------------
Write-Host "  ---- RapidAPI Key ----------------------------------------" -ForegroundColor DarkGray
Write-Host "  You need a free RapidAPI key with AeroDataBox access." -ForegroundColor Gray
Write-Host ""
Write-Host "  How to get one (free, no credit card required):" -ForegroundColor Gray
Write-Host "    1. Go to https://rapidapi.com and sign up or log in." -ForegroundColor Gray
Write-Host "    2. Search for AeroDataBox and open the API page." -ForegroundColor Gray
Write-Host "    3. Click Pricing and subscribe to the Basic / Free plan." -ForegroundColor Gray
Write-Host "    4. Copy the X-RapidAPI-Key value from any code snippet." -ForegroundColor Gray
Write-Host ""

$existingKey = [System.Environment]::GetEnvironmentVariable("RAPIDAPI_KEY", "User")
$apiKey = ""

if ($existingKey) {
    $hint = if ($existingKey.Length -gt 8) { "..." + $existingKey.Substring($existingKey.Length - 8) } else { $existingKey }
    Write-Host "  An existing RAPIDAPI_KEY is saved on this machine (ends with $hint)." -ForegroundColor DarkGray
    Write-Host "  Keep existing key? (Y/n) : " -ForegroundColor White -NoNewline
    $yn = Read-Host
    if ($yn -notmatch '^[Nn]') {
        $apiKey = $existingKey
        Write-OK "Using existing key."
    }
}

while (-not $apiKey) {
    $apiKey = Prompt-Input -Label "Paste your RapidAPI key"
    if ($apiKey.Length -lt 20) {
        Write-Warn "That key looks too short -- RapidAPI keys are typically 50+ characters."
        Write-Host "  Try again? (Y/n) : " -ForegroundColor White -NoNewline
        $yn = Read-Host
        if ($yn -match '^[Nn]') { break }
        $apiKey = ""
    }
}

if (-not $apiKey) {
    Write-Warn "No API key provided. You can set it later:"
    Write-Info '[System.Environment]::SetEnvironmentVariable("RAPIDAPI_KEY","your-key","User")'
}

Write-Host ""

# -----------------------------------------------------------------
#  Perform installation
# -----------------------------------------------------------------
Write-Step "Creating install directory"
try {
    New-Item -ItemType Directory -Force -Path $installPath | Out-Null
    Write-OK "Directory ready: $installPath"
} catch {
    Write-Host "  ERROR: Could not create directory: $installPath" -ForegroundColor Red
    Write-Host "         $_" -ForegroundColor Red
    Read-Host "  Press Enter to exit"
    exit 1
}

Write-Step "Copying program files"
foreach ($f in $INSTALL_FILES) {
    $src = Join-Path $srcDir $f
    if (Test-Path $src) {
        Copy-Item -Path $src -Destination $installPath -Force
        Write-Info $f
    }
}
# Copy the Modules folder (required -- Start-FlightServer.ps1 dot-sources all four modules)
$modulesSrc = Join-Path $srcDir "Modules"
if (Test-Path $modulesSrc) {
    Copy-Item -Path $modulesSrc -Destination $installPath -Recurse -Force
    Write-Info "Modules\"
} else {
    Write-Warn "Modules\ folder not found in source -- dashboard will fail to start"
}

# Also copy this installer so the user can re-run it from the install folder
Copy-Item -Path $PSCommandPath -Destination $installPath -Force
Write-Info (Split-Path $PSCommandPath -Leaf)

Write-Step "Saving RAPIDAPI_KEY environment variable"
if ($apiKey) {
    [System.Environment]::SetEnvironmentVariable("RAPIDAPI_KEY", $apiKey, "User")
    Write-OK "RAPIDAPI_KEY saved (User scope -- takes effect in new sessions)"
} else {
    Write-Warn "Skipped -- set RAPIDAPI_KEY manually before launching"
}

Write-Step "Creating desktop shortcut"
$serverScript  = Join-Path $installPath "Start-FlightServer.ps1"
$desktopPath   = [System.Environment]::GetFolderPath("Desktop")
$shortcutPath  = Join-Path $desktopPath "Flight Dashboard.lnk"
try {
    $shell    = New-Object -ComObject WScript.Shell
    $lnk      = $shell.CreateShortcut($shortcutPath)
    $lnk.TargetPath       = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    $lnk.Arguments        = "-ExecutionPolicy Bypass -File `"$serverScript`""
    $lnk.WorkingDirectory = $installPath
    $lnk.Description      = "Flight Dashboard -- AeroDataBox live flight data"
    $lnk.WindowStyle      = 7   # minimized
    $lnk.IconLocation     = "$env:SystemRoot\System32\imageres.dll,36"
    $lnk.Save()
    Write-OK "Shortcut: $shortcutPath"
} catch {
    Write-Warn "Could not create shortcut: $_"
}

Write-Step "Recording installation in registry"
try {
    if (-not (Test-Path $REG_KEY)) { New-Item -Path $REG_KEY -Force | Out-Null }
    Set-ItemProperty -Path $REG_KEY -Name "InstallPath"  -Value $installPath
    Set-ItemProperty -Path $REG_KEY -Name "ShortcutPath" -Value $shortcutPath
    Set-ItemProperty -Path $REG_KEY -Name "Version"      -Value "1.0"
    Set-ItemProperty -Path $REG_KEY -Name "InstalledAt"  -Value (Get-Date -Format "yyyy-MM-dd HH:mm")
    Write-OK "Registry entry written (HKCU\Software\FlightDashboard)"
} catch {
    Write-Warn "Could not write registry entry: $_"
}

# -----------------------------------------------------------------
#  Done
# -----------------------------------------------------------------
Write-Host ""
Write-Host "  ============================================" -ForegroundColor Green
Write-Host "    Installation complete!" -ForegroundColor Green
Write-Host "  ============================================" -ForegroundColor Green
Write-Host ""
Write-Host "  Installed to : $installPath" -ForegroundColor White
Write-Host "  Shortcut     : $shortcutPath" -ForegroundColor White
Write-Host ""
Write-Host "  Double-click 'Flight Dashboard' on your desktop to launch." -ForegroundColor Cyan
Write-Host ""
Write-Host "  NOTE: If you plan to run from a terminal instead of the shortcut," -ForegroundColor Yellow
Write-Host "  open a new terminal window first so the environment variable is" -ForegroundColor Yellow
Write-Host "  picked up.  The desktop shortcut works immediately." -ForegroundColor Yellow
Write-Host ""
Read-Host "  Press Enter to exit"
