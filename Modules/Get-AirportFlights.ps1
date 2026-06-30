#Requires -Version 5.1
<#
.SYNOPSIS
    Prompts for an airport IATA code and displays all arrivals and departures
    in Out-GridView with every field returned by the AeroDataBox API.

.PARAMETER Airport
    IATA airport code. Prompted interactively if omitted.

.PARAMETER LookBackHours
    Hours before now to include (default 6).

.PARAMETER LookAheadHours
    Hours ahead of now to include (default 12).

.EXAMPLE
    .\Get-AirportFlights.ps1
    .\Get-AirportFlights.ps1 -Airport GSP
    .\Get-AirportFlights.ps1 -Airport DFW -LookBackHours 3 -LookAheadHours 6
#>
param(
    [string]$Airport       = "",
    [int]$LookBackHours    = -1,
    [int]$LookAheadHours   = -1
)

. $PSScriptRoot\FlightDashboard-Shared.ps1

$API_KEY = $env:RAPIDAPI_KEY
if (-not $API_KEY) {
    $API_KEY = [System.Environment]::GetEnvironmentVariable('RAPIDAPI_KEY', 'User')
}
if (-not $API_KEY) {
    Write-Host "ERROR: RAPIDAPI_KEY environment variable is not set." -ForegroundColor Red
    exit 1
}
$API_HOST     = "aerodatabox.p.rapidapi.com"
$API_BASE_URL = "https://aerodatabox.p.rapidapi.com"
$HEADERS      = @{ "x-rapidapi-key" = $API_KEY; "x-rapidapi-host" = $API_HOST }

# -----------------------------------------------------------------
#  Prompt
# -----------------------------------------------------------------
Write-Host ""
Write-Host "  AeroDataBox -- Airport Flight Lookup" -ForegroundColor Cyan
Write-Host ""

if (-not $Airport) {
    Write-Host "  Airport IATA code (e.g. GSP, ATL, DFW) : " -NoNewline -ForegroundColor White
    $Airport = (Read-Host).Trim()
}
$airportCode = $Airport.Trim().ToUpper()
if ($airportCode -notmatch '^[A-Z]{3,4}$') {
    Write-Host "  ERROR: '$airportCode' is not a valid IATA code." -ForegroundColor Red; exit 1
}

if ($LookBackHours -lt 0) {
    Write-Host "  Look-back hours before now        [6]  : " -NoNewline -ForegroundColor White
    $backInput = (Read-Host).Trim()
    $lookBack  = if ($backInput -match '^\d+$') { [int]$backInput } else { 6 }
} else { $lookBack = $LookBackHours }

if ($LookAheadHours -lt 0) {
    Write-Host "  Look-ahead hours from now        [12]  : " -NoNewline -ForegroundColor White
    $aheadInput = (Read-Host).Trim()
    $lookAhead  = if ($aheadInput -match '^\d+$') { [int]$aheadInput } else { 12 }
} else { $lookAhead = $LookAheadHours }

# -----------------------------------------------------------------
#  Build time window (UTC -> airport local for API query)
# -----------------------------------------------------------------
$MAX_CHUNK_HOURS = 12
$fmt     = "yyyy-MM-ddTHH:mm"
$nowUtc  = [datetime]::UtcNow
$fromUtc = $nowUtc.AddHours(-$lookBack)
$toUtc   = $nowUtc.AddHours($lookAhead)

$apTz = Get-AirportTz $airportCode

Write-Host ""
Write-Host "  Querying $airportCode  |  window: now-${lookBack}h to now+${lookAhead}h  |  tz: $($apTz.Id)" -ForegroundColor DarkGray
Write-Host ""

# -----------------------------------------------------------------
#  Chunked API calls (max 12h per call)
# -----------------------------------------------------------------
$depRows = [System.Collections.Generic.List[PSObject]]::new()
$arrRows = [System.Collections.Generic.List[PSObject]]::new()
$chunkNum = 0
$chunkStart = $fromUtc

while ($chunkStart -lt $toUtc) {
    $chunkEnd = $chunkStart.AddHours($MAX_CHUNK_HOURS)
    if ($chunkEnd -gt $toUtc) { $chunkEnd = $toUtc }
    $chunkNum++

    $fromLocal = [TimeZoneInfo]::ConvertTimeFromUtc($chunkStart, $apTz).ToString($fmt)
    $toLocal   = [TimeZoneInfo]::ConvertTimeFromUtc($chunkEnd,   $apTz).ToString($fmt)
    $fromEnc   = $fromLocal.Replace(":", "%3A")
    $toEnc     = $toLocal.Replace(":", "%3A")

    $url = "$API_BASE_URL/flights/airports/iata/$airportCode/$fromEnc/$toEnc" +
           "?withLeg=true&direction=Both&withCancelled=true&withCodeshared=true&withCargo=true&withPrivate=true&withLocation=false"

    Write-Host "  [chunk $chunkNum] $fromLocal -> $toLocal" -ForegroundColor DarkGray

    try {
        $resp = Invoke-RestMethod -Uri $url -Method GET -Headers $HEADERS -ErrorAction Stop
    } catch {
        $sc = 0; try { $sc = [int]$_.Exception.Response.StatusCode } catch {}
        Write-Host "    ERROR HTTP $sc : $($_.Exception.Message)" -ForegroundColor Red
        $chunkStart = $chunkEnd; continue
    }

    $deps = if ($resp.departures) { @($resp.departures) } else { @() }
    $arrs = if ($resp.arrivals)   { @($resp.arrivals)   } else { @() }
    Write-Host "    -> $($deps.Count) departures, $($arrs.Count) arrivals" -ForegroundColor Green

    foreach ($f in $deps) {
        $flat = ConvertTo-FlatObject -Obj $f
        $row  = [ordered]@{
            _Direction      = "Departure"
            _HomeAirport    = $airportCode
            _EffectiveLocal = if ($flat["departure.revisedTime.local"])   { $flat["departure.revisedTime.local"] }   else { $flat["departure.scheduledTime.local"] }
            _EffectiveUtc   = if ($flat["departure.revisedTime.utc"])     { $flat["departure.revisedTime.utc"] }     else { $flat["departure.scheduledTime.utc"] }
            _MinutesUntil   = ""
        }
        # Compute minutes until
        $utcStr = $row._EffectiveUtc
        if ($utcStr -and $utcStr -ne "(null)" -and $utcStr.Length -ge 16) {
            try {
                $clean = $utcStr.Substring(0, [Math]::Min(19, $utcStr.Length)).Replace(" ", "T").TrimEnd("Z")
                $dt    = [datetime]::Parse($clean)
                $row._MinutesUntil = [int][Math]::Round(($dt - [datetime]::UtcNow).TotalMinutes)
            } catch {}
        }
        foreach ($k in $flat.Keys) { $row[$k] = $flat[$k] }
        $depRows.Add([PSCustomObject]$row)
    }

    foreach ($f in $arrs) {
        $flat = ConvertTo-FlatObject -Obj $f
        $row  = [ordered]@{
            _Direction      = "Arrival"
            _HomeAirport    = $airportCode
            _EffectiveLocal = if ($flat["arrival.revisedTime.local"])   { $flat["arrival.revisedTime.local"] }   else { $flat["arrival.scheduledTime.local"] }
            _EffectiveUtc   = if ($flat["arrival.revisedTime.utc"])     { $flat["arrival.revisedTime.utc"] }     else { $flat["arrival.scheduledTime.utc"] }
            _MinutesUntil   = ""
        }
        $utcStr = $row._EffectiveUtc
        if ($utcStr -and $utcStr -ne "(null)" -and $utcStr.Length -ge 16) {
            try {
                $clean = $utcStr.Substring(0, [Math]::Min(19, $utcStr.Length)).Replace(" ", "T").TrimEnd("Z")
                $dt    = [datetime]::Parse($clean)
                $row._MinutesUntil = [int][Math]::Round(($dt - [datetime]::UtcNow).TotalMinutes)
            } catch {}
        }
        foreach ($k in $flat.Keys) { $row[$k] = $flat[$k] }
        $arrRows.Add([PSCustomObject]$row)
    }

    # Rate-limit guard between chunks
    if ($chunkStart.AddHours($MAX_CHUNK_HOURS) -lt $toUtc) { Start-Sleep -Milliseconds 2500 }
    $chunkStart = $chunkEnd
}

# -----------------------------------------------------------------
#  Combine and send to Out-GridView
# -----------------------------------------------------------------
$allRows = [System.Collections.Generic.List[PSObject]]::new()
foreach ($r in ($depRows | Sort-Object { $_._EffectiveUtc })) { $allRows.Add($r) }
foreach ($r in ($arrRows | Sort-Object { $_._EffectiveUtc })) { $allRows.Add($r) }

$total = $allRows.Count
Write-Host ""
Write-Host "  Total: $($depRows.Count) departures + $($arrRows.Count) arrivals = $total rows" -ForegroundColor Cyan

if ($total -eq 0) {
    Write-Host "  No flights returned." -ForegroundColor Yellow; exit 0
}

Write-Host "  Opening Out-GridView ..." -ForegroundColor Green
Write-Host ""
$allRows | Out-GridView -Title "$airportCode Flights  |  now-${lookBack}h to now+${lookAhead}h  |  $(Get-Date -Format 'yyyy-MM-dd HH:mm') local"
