#Requires -Version 5.1
<#
.SYNOPSIS
    Generates "Flight Dashboard User Guide.docx" in C:\FlightDataCollector
#>

$outPath = Join-Path $PSScriptRoot "Flight Dashboard User Guide.docx"

# ---- Launch Word ----
Write-Host "  Starting Word..." -ForegroundColor Cyan
try {
    $word = New-Object -ComObject Word.Application -ErrorAction Stop
} catch {
    Write-Host "ERROR: Microsoft Word must be installed to generate a .docx file." -ForegroundColor Red
    exit 1
}

$word.Visible = $false
$doc = $word.Documents.Add()
$sel = $word.Selection

# Constants
$wdColorAutomatic = -16777216
$wdGrayBG         = 15921906   # #F2F2F2 -- code block background
$wdHdrBG          = 14277081   # #D9D9D9 -- table header background
$wdStory          = 6          # EndKey unit = whole story

# ---- Helpers ----
function goEnd  { [void]$sel.EndKey($wdStory) }

function h1([string]$t) {
    $sel.Style = $doc.Styles("Heading 1"); $sel.TypeText($t); $sel.TypeParagraph() }
function h2([string]$t) {
    $sel.Style = $doc.Styles("Heading 2"); $sel.TypeText($t); $sel.TypeParagraph() }
function h3([string]$t) {
    $sel.Style = $doc.Styles("Heading 3"); $sel.TypeText($t); $sel.TypeParagraph() }
function body([string]$t) {
    $sel.Style = $doc.Styles("Normal"); $sel.TypeText($t); $sel.TypeParagraph() }
function blank {
    $sel.Style = $doc.Styles("Normal"); $sel.TypeParagraph() }
function bul([string]$t) {
    $sel.Style = $doc.Styles("List Bullet"); $sel.TypeText($t); $sel.TypeParagraph() }
function num([string]$t) {
    $sel.Style = $doc.Styles("List Number"); $sel.TypeText($t); $sel.TypeParagraph() }

function code([string[]]$lines) {
    foreach ($ln in $lines) {
        $sel.Style = $doc.Styles("Normal")
        $sel.Font.Name = "Consolas"; $sel.Font.Size = 10
        $sel.ParagraphFormat.LeftIndent  = 28
        $sel.ParagraphFormat.RightIndent = 28
        $sel.ParagraphFormat.Shading.BackgroundPatternColor = $wdGrayBG
        $sel.TypeText($ln); $sel.TypeParagraph()
    }
    # Reset paragraph formatting
    $sel.Style = $doc.Styles("Normal")
    $sel.Font.Name = "Calibri"; $sel.Font.Size = 11
    $sel.ParagraphFormat.LeftIndent  = 0
    $sel.ParagraphFormat.RightIndent = 0
    $sel.ParagraphFormat.Shading.BackgroundPatternColor = $wdColorAutomatic
}

function note([string]$t) {
    $sel.Style = $doc.Styles("Normal")
    $sel.Font.Italic = 1
    $sel.ParagraphFormat.LeftIndent = 28
    $sel.TypeText($t); $sel.TypeParagraph()
    $sel.Font.Italic = 0
    $sel.ParagraphFormat.LeftIndent = 0
}

function addTable([string[][]]$data) {
    goEnd
    $rows = $data.Count
    $cols = $data[0].Count
    $tbl  = $doc.Tables.Add($sel.Range, $rows, $cols)
    $tbl.Style = "Table Grid"
    [void]$tbl.AutoFitBehavior(1)   # wdAutoFitContent

    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $cell = $tbl.Cell($r + 1, $c + 1)
            $cell.Range.Text = $data[$r][$c]
            if ($r -eq 0) {
                $cell.Range.Font.Bold = 1
                $cell.Shading.BackgroundPatternColor = $wdHdrBG
            }
        }
    }
    goEnd; $sel.TypeParagraph()
}

# ==========================================================================
#  DOCUMENT CONTENT
# ==========================================================================
Write-Host "  Writing content..." -ForegroundColor Cyan

# ---- Cover / Title ----
$sel.Style = $doc.Styles("Title")
$sel.TypeText("Flight Dashboard")
$sel.TypeParagraph()

$sel.Style = $doc.Styles("Subtitle")
$sel.TypeText("User Guide  |  AeroDataBox via RapidAPI")
$sel.TypeParagraph()

blank
body "A local web dashboard that displays live departure and arrival data for any airport. Runs entirely on your Windows machine with no cloud accounts required beyond the API key."
blank

# ---- What It Does ----
h1 "What It Does"
bul "Shows upcoming departures and arrivals for one or more airports in a dark-mode browser dashboard"
bul "Color-codes flights by urgency -- within 60 min, 30 min, and 15 min"
bul "Auto-refreshes on a configurable schedule"
bul "Saves your preferred airports so they load automatically every time"
bul "Supports multiple airports simultaneously across tabbed views"
bul "Runs locally -- no cloud accounts or subscriptions beyond the API key"

# ---- Requirements ----
h1 "Requirements"
bul "Windows 10 or Windows 11"
bul "PowerShell 5.1 (included with Windows -- no install needed)"
bul "A modern browser (Edge, Chrome, or Firefox)"
bul "A free RapidAPI account with AeroDataBox access (details in Step 1)"

# ---- Step 1: API Key ----
h1 "Step 1 -- Get a Free API Key"
body "Flight data is provided by AeroDataBox via RapidAPI. A free plan is available that covers typical personal use with no credit card required."
blank
body "How to get your key:"
num "Go to https://rapidapi.com and create a free account, or log in."
num "In the search bar, search for AeroDataBox."
num "Click the AeroDataBox API listed under the publisher aedbx."
num "Click Pricing and subscribe to the Basic / Free plan. No credit card is required."
num "After subscribing, click any endpoint (e.g., Flights at airport by IATA) and look at the code snippet panel on the right side of the page."
num "Copy the value shown for X-RapidAPI-Key. It looks like: a1b2c3d4e5msh..."
blank
note "Important: Keep your key private. Anyone with your key can consume your free monthly quota."

# ---- Step 2: Install ----
h1 "Step 2 -- Install"
body "Right-click Install-FlightDashboard.ps1 and choose Run with PowerShell, or open a PowerShell window and run:"
code @('cd "path\to\FlightDashboard-Setup"', '.\Install-FlightDashboard.ps1')
body "No administrator rights are required."
blank
body "The installer will:"
num "Ask where to install (default: AppData\Local\FlightDashboard)."
num "Ask for your RapidAPI key and save it as a permanent environment variable."
num "Copy the program files to the install location."
num "Create a Flight Dashboard shortcut on your desktop."

# ---- Step 3: Launch ----
h1 "Step 3 -- Launch"
body "Double-click the Flight Dashboard icon on your desktop."
blank
bul "A small console window appears briefly (minimized), then your browser opens automatically."
bul "The dashboard loads with your saved default airports pre-selected."
bul "Click Refresh or wait for auto-refresh."
blank
body "To close: close the browser tab or window. The background server shuts down automatically within a few seconds."

# ---- Using the Dashboard ----
h1 "Using the Dashboard"

h2 "Top Bar Controls"
addTable @(
    @("Control",             "Description"),
    @("Airports checkboxes", "Toggle which airports are included in the current fetch"),
    @("+ GMU, CLT ...",      "Type extra IATA codes (comma-separated) for a one-time fetch"),
    @("Hours dropdown",      "Look-ahead window: 3 h / 6 h / 12 h / 24 h / 48 h / 72 h"),
    @("Auto every",          "Enable auto-refresh and choose the interval (1 min to 30 min)"),
    @("Settings",            "Add or remove airports from your saved defaults"),
    @("Refresh",             "Manually trigger a data fetch right now")
)

h2 "Tabs"
bul "Up Next -- All flights across selected airports departing or arriving within the next 60 minutes, with direction and airport filter controls."
bul "Airport tabs (GMU, GSP, etc.) -- Per-airport view with collapsible Departures and Arrivals tables. Click any section header to expand or collapse it."

h2 "Color Key"
addTable @(
    @("Color",        "Meaning"),
    @("Orange",       "Flight within 60 minutes"),
    @("Red",          "Flight within 30 minutes"),
    @("Bold red",     "Flight within 15 minutes"),
    @("Gray / dimmed","Flight already departed or arrived")
)

h2 "Up Next Tab Filters"
body "The Up Next tab provides filter controls that re-render the table instantly without re-fetching data:"
bul "Show -- Both / Departures / Arrivals. Filters by flight direction."
bul "Airport -- One checkbox per airport (shown when more than one airport is selected)."

h2 "Airport Tabs"
body "Each queried airport gets its own tab. The tab shows:"
bul "Departures table with columns: Time, To, Flight, Airline, Aircraft, Status, Terminal, Gate, Minutes, Delay."
bul "Arrivals table with columns: Time, From, Flight, Airline, Aircraft, Status, Terminal, Gate, Baggage, Minutes, Delay."
body "Click the Departures or Arrivals section header to collapse that section and save screen space."

h2 "Saving Default Airports"
body "Default airports are the ones pre-checked in the top bar every time the dashboard opens."
num "Click Settings in the top bar."
num "Click the x on any chip to remove that airport from your defaults."
num "Type a 3-letter IATA code and press Enter (or click + Add) to add a new airport."
num "Click Save & Reload to apply and save the changes."
blank
body "Defaults are written to config.json in the install folder and persist across program restarts."

# ---- Airport Codes ----
h1 "Common Airport Codes"
body "Use standard 3-letter IATA codes. A full searchable list is at https://www.iata.org/en/publications/directories/code-search/"
blank
addTable @(
    @("Code", "Airport"),
    @("GSP",  "Greenville-Spartanburg International"),
    @("GMU",  "Greenville Downtown Airport"),
    @("GYH",  "Donaldson Field, Greer SC"),
    @("CLT",  "Charlotte Douglas International"),
    @("ATL",  "Hartsfield-Jackson Atlanta International"),
    @("JFK",  "John F. Kennedy International, New York"),
    @("ORD",  "O'Hare International, Chicago"),
    @("DFW",  "Dallas/Fort Worth International"),
    @("LAX",  "Los Angeles International"),
    @("MIA",  "Miami International")
)

# ---- Troubleshooting ----
h1 "Troubleshooting"

h3 "RAPIDAPI_KEY environment variable is not set"
body "The API key is missing. Open PowerShell and run:"
code @('[System.Environment]::SetEnvironmentVariable("RAPIDAPI_KEY","your-key-here","User")')
body "Then restart the dashboard via the desktop shortcut. Open a new PowerShell window if running from a terminal."

h3 "Browser opens but shows no flights or a fetch error"
bul "Confirm your RapidAPI subscription is active at rapidapi.com under My Apps."
bul "Check that your free monthly quota has not been exceeded."
bul "Try a major hub airport (ATL, CLT) to rule out a coverage gap for smaller fields."

h3 "Could not start listener on port 8080"
body "Another program is using port 8080. Launch on a different port:"
code @('cd "%LOCALAPPDATA%\FlightDashboard"', 'powershell -ExecutionPolicy Bypass -File Start-FlightServer.ps1 -Port 9090')

h3 "Times look wrong"
body "Use Settings > Time display to switch between your local machine time, airport local time, or UTC. The default is your machine's local time."

h3 "Dashboard stops refreshing or shows stale data"
body "The server shuts down if it detects the browser has been inactive for more than 2 minutes (no heartbeat). Close and reopen the dashboard via the desktop shortcut to restart it."

# ---- Uninstalling ----
h1 "Uninstalling"
body "Run the uninstaller from PowerShell:"
code @('powershell -ExecutionPolicy Bypass -File "%LOCALAPPDATA%\FlightDashboard\Uninstall-FlightDashboard.ps1"')
body "Or double-click Uninstall-FlightDashboard.ps1 in the install folder."
blank
body "The uninstaller removes the program folder, desktop shortcut, and registry record, and offers to remove the RAPIDAPI_KEY environment variable. Choose No on the key prompt if you use the key with other applications."

# ---- Files Installed ----
h1 "Files Installed"
addTable @(
    @("File",                          "Purpose"),
    @("Start-FlightServer.ps1",        "Main dashboard -- what the desktop shortcut launches"),
    @("Get-FlightData.ps1",            "Export flight data to an Excel spreadsheet"),
    @("Test-FlightApiFields.ps1",      "Inspect raw API response fields for any airport"),
    @("Uninstall-FlightDashboard.ps1", "Removes the installation"),
    @("README.md",                     "Quick-reference user guide (plain text)"),
    @("config.json",                   "Saved airport and window preferences (created on first Settings save)"),
    @("Modules\",                      "Internal PowerShell modules -- required; do not delete or modify")
)

# ==========================================================================
#  SAVE
# ==========================================================================
Write-Host "  Saving document..." -ForegroundColor Cyan
if (Test-Path $outPath) { Remove-Item $outPath -Force }
$doc.SaveAs2($outPath, 16)   # 16 = wdFormatDocumentDefault (.docx)
$doc.Close($false)
$word.Quit()

[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sel)
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
[GC]::Collect()
[GC]::WaitForPendingFinalizers()

Write-Host ""
Write-Host "  Created: $outPath" -ForegroundColor Green
Write-Host ""
