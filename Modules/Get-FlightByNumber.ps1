#Requires -Version 5.1
<#
.SYNOPSIS
    Looks up one or more flights by IATA flight number and shows all raw API
    data in Out-GridView.

.PARAMETER FlightNumbers
    Comma-delimited IATA flight numbers (e.g. "AA3986,DL123").

.PARAMETER Date
    Date to search (YYYY-MM-DD). Defaults to today UTC.

.EXAMPLE
    .\Get-FlightByNumber.ps1 -FlightNumbers "AA3986"
    .\Get-FlightByNumber.ps1 "AA3986,UA500" -Date "2026-05-22"
#>
param(
    [Parameter(Mandatory)][string]$FlightNumbers,
    [string]$Date = ([datetime]::UtcNow.ToString("yyyy-MM-dd"))
)

. $PSScriptRoot\FlightDashboard-Shared.ps1

$API_KEY = $env:RAPIDAPI_KEY
if (-not $API_KEY) {
    Write-Host "ERROR: RAPIDAPI_KEY environment variable is not set." -ForegroundColor Red
    Write-Host "       Run: [System.Environment]::SetEnvironmentVariable('RAPIDAPI_KEY','your-key','User')" -ForegroundColor Yellow
    exit 1
}
$API_HOST     = "aerodatabox.p.rapidapi.com"
$API_BASE_URL = "https://aerodatabox.p.rapidapi.com"
$HEADERS      = @{ "x-rapidapi-key" = $API_KEY; "x-rapidapi-host" = $API_HOST }

# -----------------------------------------------------------------
#  Main
# -----------------------------------------------------------------
$numbers = $FlightNumbers -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ }
$allRows = [System.Collections.Generic.List[PSObject]]::new()

Write-Host ""
Write-Host "  Flight Lookup -- AeroDataBox via RapidAPI" -ForegroundColor Cyan
Write-Host "  Date: $Date   Flights: $($numbers -join ', ')" -ForegroundColor DarkGray
Write-Host ""

foreach ($num in $numbers) {
    # Endpoint: GET /flights/number/{flightNumber}/{fromDateTime}/{toDateTime}
    # searchBy must be "number" (not "iata"). Times are UTC in YYYY-MM-DDTHH:mm format.
    $fromStr = "${Date}T00:00"
    $toStr   = "${Date}T23:59"
    $url = "$API_BASE_URL/flights/number/$num/${fromStr}/${toStr}?withAircraftImage=false&withLocation=false"

    Write-Host "[>] $num  ->  $url" -ForegroundColor White

    try {
        $resp = Invoke-RestMethod -Uri $url -Method GET -Headers $HEADERS -ErrorAction Stop
    } catch {
        $sc = 0; try { $sc = [int]$_.Exception.Response.StatusCode } catch {}
        Write-Host "    ERROR HTTP $sc : $($_.Exception.Message)" -ForegroundColor Red
        # Read the response body — RapidAPI puts the quota/rate reason here
        try {
            $stream = $_.Exception.Response.GetResponseStream()
            $reader = New-Object System.IO.StreamReader($stream)
            $body   = $reader.ReadToEnd()
            if ($body) { Write-Host "    Response body: $body" -ForegroundColor Yellow }
        } catch {}
        # Read useful rate-limit headers
        try {
            $hdrs = $_.Exception.Response.Headers
            foreach ($h in @('X-RateLimit-Requests-Limit','X-RateLimit-Requests-Remaining','X-RateLimit-Requests-Reset','Retry-After')) {
                $v = $hdrs[$h]; if ($v) { Write-Host "    $h : $v" -ForegroundColor Yellow }
            }
        } catch {}
        $allRows.Add([PSCustomObject]@{ _FlightQueried=$num; _Error="HTTP $sc  $($_.Exception.Message)" })
        continue
    }

    # Response is typically an array of flight-leg objects
    $flights = if ($resp -is [array]) { $resp }
               elseif ($resp -is [System.Collections.IEnumerable] -and $resp -isnot [string]) { @($resp) }
               elseif ($resp.PSObject.Properties['flights']) { @($resp.flights) }
               else { @($resp) }

    Write-Host "    -> $(@($flights).Count) leg(s)" -ForegroundColor Green

    foreach ($f in $flights) {
        $flat = ConvertTo-FlatObject -Obj $f
        # Prepend query metadata
        $row = [ordered]@{ _FlightQueried = $num; _Date = $Date }
        foreach ($k in $flat.Keys) { $row[$k] = $flat[$k] }
        $allRows.Add([PSCustomObject]$row)
    }
}

Write-Host ""

if ($allRows.Count -eq 0) {
    Write-Host "No results returned." -ForegroundColor Yellow
    exit 0
}

Write-Host "[+] $($allRows.Count) row(s) -- opening Out-GridView ..." -ForegroundColor Green
Write-Host ""
$allRows | Out-GridView -Title "Flight Lookup: $($numbers -join ', ')  |  $Date"
