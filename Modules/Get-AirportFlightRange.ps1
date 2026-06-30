#Requires -Version 5.1
<#
.SYNOPSIS
    Prompts for an airport IATA code and a date/time range, then shows every
    departure and arrival returned by AeroDataBox in Out-GridView.

.PARAMETER Airport
    IATA code (e.g. GSP).  Prompted if omitted.

.PARAMETER Date
    Date to query (YYYY-MM-DD).  Defaults to today.

.PARAMETER FromTime
    Start of window in HH:mm local airport time.  Default 00:00.

.PARAMETER ToTime
    End of window in HH:mm local airport time.  Default 23:59.

.EXAMPLE
    .\Get-AirportFlightRange.ps1
    .\Get-AirportFlightRange.ps1 -Airport GSP -Date 2026-05-22 -FromTime 06:00 -ToTime 20:00
#>
param(
    [string]$Airport   = "",
    [string]$Date      = "",
    [string]$FromTime  = "",
    [string]$ToTime    = ""
)

Set-StrictMode -Off
$ErrorActionPreference = "Stop"

. $PSScriptRoot\FlightDashboard-Shared.ps1

# -----------------------------------------------------------------
#  API credentials
# -----------------------------------------------------------------
$API_KEY = $env:RAPIDAPI_KEY
if (-not $API_KEY) { $API_KEY = [System.Environment]::GetEnvironmentVariable("RAPIDAPI_KEY","User") }
if (-not $API_KEY) {
    Write-Host "ERROR: RAPIDAPI_KEY is not set." -ForegroundColor Red; exit 1
}
$API_HOST     = "aerodatabox.p.rapidapi.com"
$API_BASE_URL = "https://aerodatabox.p.rapidapi.com"
$HEADERS      = @{ "x-rapidapi-key" = $API_KEY; "x-rapidapi-host" = $API_HOST }

# -----------------------------------------------------------------
#  Prompt helper
# -----------------------------------------------------------------
function Read-Prompt([string]$Label, [string]$Default) {
    $hint = if ($Default) { " [$Default]" } else { "" }
    Write-Host "  $Label$hint : " -NoNewline -ForegroundColor White
    $v = (Read-Host).Trim()
    if ([string]::IsNullOrWhiteSpace($v) -and $Default) { return $Default }
    return $v
}

# -----------------------------------------------------------------
#  Gather inputs
# -----------------------------------------------------------------
Write-Host ""
Write-Host "  AeroDataBox -- Airport Flight Range Query" -ForegroundColor Cyan
Write-Host ""

if (-not $Airport) { $Airport = Read-Prompt "Airport IATA code (e.g. GSP, ATL, DFW)" "" }
$airportCode = $Airport.Trim().ToUpper()
if ($airportCode -notmatch '^[A-Z]{3,4}$') {
    Write-Host "  ERROR: '$airportCode' is not a valid IATA code." -ForegroundColor Red; exit 1
}

$today = Get-Date -Format "yyyy-MM-dd"
if (-not $Date) { $Date = Read-Prompt "Date (YYYY-MM-DD)" $today }
if ($Date -notmatch '^\d{4}-\d{2}-\d{2}$') {
    Write-Host "  ERROR: Date must be YYYY-MM-DD." -ForegroundColor Red; exit 1
}

if (-not $FromTime) { $FromTime = Read-Prompt "From time HH:mm (airport local)" "00:00" }
if (-not $ToTime)   { $ToTime   = Read-Prompt "To time   HH:mm (airport local)" "23:59" }

if ($FromTime -notmatch '^\d{2}:\d{2}$') { $FromTime = "00:00" }
if ($ToTime   -notmatch '^\d{2}:\d{2}$') { $ToTime   = "23:59" }

$fromDT = "${Date}T${FromTime}"
$toDT   = "${Date}T${ToTime}"

Write-Host ""
$apTz = Get-AirportTz $airportCode
Write-Host "  Airport  : $airportCode   Timezone: $($apTz.Id)" -ForegroundColor DarkGray
Write-Host "  Window   : $fromDT  ->  $toDT  (airport local time)" -ForegroundColor DarkGray
Write-Host ""

# -----------------------------------------------------------------
#  Chunked API calls (AeroDataBox max ~12 h per request)
# -----------------------------------------------------------------
$MAX_CHUNK_HOURS = 12
$fmt = "yyyy-MM-ddTHH:mm"

# Parse from/to as airport-local Unspecified datetimes
$fromLocal = [datetime]::ParseExact($fromDT, $fmt, $null)
$toLocal   = [datetime]::ParseExact($toDT,   $fmt, $null)

if ($toLocal -le $fromLocal) {
    Write-Host "  ERROR: To-time must be after From-time." -ForegroundColor Red; exit 1
}

$depRows = [System.Collections.Generic.List[PSObject]]::new()
$arrRows = [System.Collections.Generic.List[PSObject]]::new()
$chunkNum  = 0
$chunkFrom = $fromLocal

while ($chunkFrom -lt $toLocal) {
    $chunkTo = $chunkFrom.AddHours($MAX_CHUNK_HOURS)
    if ($chunkTo -gt $toLocal) { $chunkTo = $toLocal }
    $chunkNum++

    $fromEnc = $chunkFrom.ToString($fmt).Replace(":", "%3A")
    $toEnc   = $chunkTo.ToString($fmt).Replace(":", "%3A")

    $url = "$API_BASE_URL/flights/airports/iata/$airportCode/$fromEnc/$toEnc" +
           "?withLeg=true&direction=Both&withCancelled=true&withCodeshared=true" +
           "&withCargo=true&withPrivate=true&withLocation=false"

    Write-Host "  [chunk $chunkNum] $($chunkFrom.ToString($fmt)) -> $($chunkTo.ToString($fmt))" -ForegroundColor DarkGray

    try {
        $resp = Invoke-RestMethod -Uri $url -Method GET -Headers $HEADERS -ErrorAction Stop
    } catch {
        $sc = 0; try { $sc = [int]$_.Exception.Response.StatusCode } catch {}
        Write-Host "    ERROR HTTP $sc : $($_.Exception.Message)" -ForegroundColor Red
        $chunkFrom = $chunkTo; continue
    }

    $deps = if ($resp.departures) { @($resp.departures) } else { @() }
    $arrs = if ($resp.arrivals)   { @($resp.arrivals)   } else { @() }
    Write-Host "    -> $($deps.Count) dep, $($arrs.Count) arr" -ForegroundColor Green

    foreach ($f in $deps) {
        $flat = ConvertTo-FlatObject -Obj $f
        if ("$($flat['status'])" -in @("Departed","Arrived","Cancelled","CanceledUncertain")) { continue }
        $effLocal = if ($flat["departure.revisedTime.local"]) { $flat["departure.revisedTime.local"] } else { $flat["departure.scheduledTime.local"] }
        $effUtc   = if ($flat["departure.revisedTime.utc"])   { $flat["departure.revisedTime.utc"]   } else { $flat["departure.scheduledTime.utc"]   }
        $minUntil = ""
        if ($effUtc -and $effUtc.Length -ge 16) {
            try {
                $clean    = $effUtc.Substring(0,[Math]::Min(19,$effUtc.Length)).Replace(" ","T").TrimEnd("Z")
                $dt       = [datetime]::Parse($clean)
                $minUntil = [int][Math]::Round(($dt - [datetime]::UtcNow).TotalMinutes)
            } catch {}
        }
        $row = [ordered]@{
            Direction       = "Departure"
            Airport         = $airportCode
            EffectiveLocal  = $effLocal
            EffectiveUTC    = $effUtc
            MinutesFromNow  = $minUntil
        }
        foreach ($k in $flat.Keys) { $row[$k] = $flat[$k] }
        $depRows.Add([PSCustomObject]$row)
    }

    foreach ($f in $arrs) {
        $flat = ConvertTo-FlatObject -Obj $f
        if ("$($flat['status'])" -in @("Departed","Arrived","Cancelled","CanceledUncertain")) { continue }
        $effLocal = if ($flat["arrival.revisedTime.local"]) { $flat["arrival.revisedTime.local"] } else { $flat["arrival.scheduledTime.local"] }
        $effUtc   = if ($flat["arrival.revisedTime.utc"])   { $flat["arrival.revisedTime.utc"]   } else { $flat["arrival.scheduledTime.utc"]   }
        $minUntil = ""
        if ($effUtc -and $effUtc.Length -ge 16) {
            try {
                $clean    = $effUtc.Substring(0,[Math]::Min(19,$effUtc.Length)).Replace(" ","T").TrimEnd("Z")
                $dt       = [datetime]::Parse($clean)
                $minUntil = [int][Math]::Round(($dt - [datetime]::UtcNow).TotalMinutes)
            } catch {}
        }
        $row = [ordered]@{
            Direction       = "Arrival"
            Airport         = $airportCode
            EffectiveLocal  = $effLocal
            EffectiveUTC    = $effUtc
            MinutesFromNow  = $minUntil
        }
        foreach ($k in $flat.Keys) { $row[$k] = $flat[$k] }
        $arrRows.Add([PSCustomObject]$row)
    }

    if ($chunkFrom.AddHours($MAX_CHUNK_HOURS) -lt $toLocal) { Start-Sleep -Milliseconds 2500 }
    $chunkFrom = $chunkTo
}

# -----------------------------------------------------------------
#  Sort and send to Out-GridView
# -----------------------------------------------------------------
$sorted = [System.Collections.Generic.List[PSObject]]::new()
foreach ($r in ($depRows | Sort-Object EffectiveUTC)) { $sorted.Add($r) }
foreach ($r in ($arrRows | Sort-Object EffectiveUTC)) { $sorted.Add($r) }

Write-Host ""
Write-Host "  $($depRows.Count) departures + $($arrRows.Count) arrivals = $($sorted.Count) total rows" -ForegroundColor Cyan

if ($sorted.Count -eq 0) { Write-Host "  No flights returned." -ForegroundColor Yellow; exit 0 }

$title = "$airportCode  |  $fromDT -> $toDT  |  $($sorted.Count) flights"
Write-Host "  Opening Out-GridView ..." -ForegroundColor Green
Write-Host ""
$sorted | Out-GridView -Title $title
