#Requires -Version 5.1
# FlightServer-Api.ps1  —  AeroDataBox API layer: throttle, airport schedule, flight-by-number
# Dot-sourced by Start-FlightServer.ps1; shares $script: state with caller.

function Update-ApiStatsFromHeaders {
    param($Headers)
    try {
        $ul = $Headers['X-RateLimit-API-Units-Limit'];     if ($ul) { $script:ApiStats.UnitsLimit     = [int]$ul }
        $ur = $Headers['X-RateLimit-API-Units-Remaining']; if ($ur) { $script:ApiStats.UnitsRemaining = [int]$ur }
        $rs = $Headers['X-RateLimit-API-Units-Reset'];     if ($rs) { $script:ApiStats.UnitsReset     = [int]$rs }
        $bc = $Headers['x-magicapi-billing']
        if ($bc -match 'API=(\d+)') { $script:ApiStats.LastCallCost = [int]$Matches[1] }
        $script:ApiStats.LastHeaderTime = [datetime]::UtcNow
    } catch {}
}

# Reads the body of a WebException response and checks for RapidAPI quota messages.
# Sets $script:QuotaExhausted if the account's monthly API Units are used up.
# Returns the body string (empty if unreadable).
function Read-ErrorBody {
    param($Ex)
    $body = ''
    try {
        $stream = $Ex.Response.GetResponseStream()
        $body   = (New-Object System.IO.StreamReader($stream)).ReadToEnd()
    } catch {}
    if ($body -match 'MONTHLY quota|monthly.*quota|exceeded.*quota|quota.*exceeded') {
        $script:QuotaExhausted.Value   = $true
        $script:QuotaExhausted.Message = ($body | ConvertFrom-Json -ErrorAction SilentlyContinue).message
        if (-not $script:QuotaExhausted.Message) { $script:QuotaExhausted.Message = "Monthly API quota exhausted." }
        Write-Host "  [QUOTA] $($script:QuotaExhausted.Message)" -ForegroundColor Red
        # Mark enrichment done so the runspace exits cleanly
        if ($null -ne $script:EnrichState) { $script:EnrichState['Status'] = 'quota' }
    }
    return $body
}

function Invoke-AeroDataBox {
    param(
        [string]$AirportCode,
        [string]$FromStr,
        [string]$ToStr,
        [string]$CodeType = "iata"
    )

    $MIN_INTERVAL_MS = 2500
    # Shared atomic throttle — blocks until the gate allows another call
    [System.Threading.Monitor]::Enter($script:ApiThrottle)
    try {
        $elapsed = ([datetime]::UtcNow - $script:ApiThrottle.LastCall).TotalMilliseconds
        if ($elapsed -lt $MIN_INTERVAL_MS) {
            $waitMs = [int]($MIN_INTERVAL_MS - $elapsed)
            Write-Host "    (throttle: ${waitMs}ms)" -ForegroundColor DarkGray
            Start-Sleep -Milliseconds $waitMs
        }
        $script:ApiThrottle.LastCall = [datetime]::UtcNow
    } finally {
        [System.Threading.Monitor]::Exit($script:ApiThrottle)
    }

    $fromEnc = $FromStr.Replace(":", "%3A")
    $toEnc   = $ToStr.Replace(":", "%3A")
    $url = "$($script:API_BASE_URL)/flights/airports/$CodeType/$AirportCode/$fromEnc/$toEnc" +
           "?withLeg=true&direction=Both&withCancelled=true&withCodeshared=true&withCargo=true&withPrivate=true&withLocation=false"

    $headers = @{
        "x-rapidapi-key"  = $script:API_KEY
        "x-rapidapi-host" = $script:API_HOST
    }

    $MAX_RETRIES   = 4
    $retryDelaySec = 5

    # Track this airport-schedule API call
    $today2 = [datetime]::Now.ToString("yyyy-MM-dd")
    if ($script:ApiStats.DailyDate -ne $today2) {
        $script:ApiStats.DailyDate = $today2; $script:ApiStats.DailyAirport = 0; $script:ApiStats.DailyFbn = 0
    }
    $script:ApiStats.AirportCalls++; $script:ApiStats.DailyAirport++

    for ($attempt = 1; $attempt -le $MAX_RETRIES; $attempt++) {
        if ($script:QuotaExhausted.Value) { return $null }
        try {
            $wr = Invoke-WebRequest -Uri $url -Method GET -Headers $headers -UseBasicParsing -ErrorAction Stop
            # Capture live unit-quota data from RapidAPI response headers
            Update-ApiStatsFromHeaders $wr.Headers
            return ($wr.Content | ConvertFrom-Json)
        }
        catch {
            $statusCode = 0
            try { $statusCode = [int]$_.Exception.Response.StatusCode } catch {}
            if ($statusCode -eq 429) {
                $body = Read-ErrorBody $_.Exception
                if ($script:QuotaExhausted.Value) { return $null }   # monthly quota -- stop retrying
                if ($attempt -lt $MAX_RETRIES) {
                    Write-Host "    429 rate-limit (attempt $attempt) -- backing off ${retryDelaySec}s..." -ForegroundColor Yellow
                    Start-Sleep -Seconds $retryDelaySec
                    $retryDelaySec *= 2
                    $script:ApiThrottle.LastCall = [datetime]::UtcNow
                    continue
                }
            }
            Write-Host "    API error (HTTP $statusCode): $($_.Exception.Message)" -ForegroundColor Red
            return $null
        }
    }
    return $null
}

function Invoke-ChunkedQuery {
    param(
        [string]$AirportCode,
        [string]$CodeType,
        [datetime]$FromUtc,
        [datetime]$ToUtc
    )

    $MAX_CHUNK_HOURS = 12
    $fmt      = "yyyy-MM-ddTHH:mm"
    $combined = [PSCustomObject]@{ departures = @(); arrivals = @() }
    $chunkNum = 0

    $chunkStart = $FromUtc
    while ($chunkStart -lt $ToUtc) {
        $chunkEnd = $chunkStart.AddHours($MAX_CHUNK_HOURS)
        if ($chunkEnd -gt $ToUtc) { $chunkEnd = $ToUtc }
        $chunkNum++

        # Convert UTC chunk bounds to the airport's local time for the API query.
        # AeroDataBox expects local airport time in its URL parameters.
        $apTz    = Get-AirportTz $AirportCode
        $fromStr = [TimeZoneInfo]::ConvertTimeFromUtc($chunkStart, $apTz).ToString($fmt)
        $toStr   = [TimeZoneInfo]::ConvertTimeFromUtc($chunkEnd,   $apTz).ToString($fmt)
        $tzLabel = $apTz.Id
        Write-Host "    [$chunkNum] $CodeType/$AirportCode  $fromStr -> $toStr ($tzLabel)" -ForegroundColor DarkGray

        $response = Invoke-AeroDataBox -AirportCode $AirportCode -FromStr $fromStr -ToStr $toStr -CodeType $CodeType
        $depArr   = Get-ResponseArray $response "departures"
        $arrArr   = Get-ResponseArray $response "arrivals"
        if (@($depArr).Count -gt 0) { $combined.departures += $depArr }
        if (@($arrArr).Count -gt 0) { $combined.arrivals   += $arrArr }
        Write-Host "        chunk: $(@($depArr).Count) dep, $(@($arrArr).Count) arr" -ForegroundColor DarkGray

        $chunkStart = $chunkEnd
    }

    return $combined
}

function Get-AirportFlights {
    param(
        [string]$IataCode,
        [datetime]$FromUtc,
        [datetime]$ToUtc
    )
    $result = Invoke-ChunkedQuery -AirportCode $IataCode -CodeType "iata" -FromUtc $FromUtc -ToUtc $ToUtc
    Write-Host "    $IataCode : $(@($result.departures).Count) departures, $(@($result.arrivals).Count) arrivals" -ForegroundColor White
    return $result
}

function Invoke-FlightByNumber {
    # Calls /flights/number/{num}/{from}/{to} and caches successful results for 20 min.
    # Uses the shared $script:ApiThrottle gate (also used by Invoke-AeroDataBox and the
    # enrichment runspace) to ensure all API calls are serialised at ≥2 500 ms apart.
    # Returns an array of flight-leg objects (empty on error or no data).
    param([string]$FlightNumber, [string]$FromDate, [string]$ToDate)

    $cacheKey = "${FlightNumber}_${FromDate}_${ToDate}"
    $cached   = $script:FlightByNumberCache[$cacheKey]
    if ($cached -and [datetime]::UtcNow -lt $cached.expires) { return ,$cached.legs }

    # Shared atomic throttle gate (same object used by Invoke-AeroDataBox and the runspace)
    $MIN_INTERVAL_MS = 2500
    [System.Threading.Monitor]::Enter($script:ApiThrottle)
    try {
        $elapsed = ([datetime]::UtcNow - $script:ApiThrottle.LastCall).TotalMilliseconds
        if ($elapsed -lt $MIN_INTERVAL_MS) { Start-Sleep -Milliseconds ([int]($MIN_INTERVAL_MS - $elapsed)) }
        $script:ApiThrottle.LastCall = [datetime]::UtcNow
    } finally {
        [System.Threading.Monitor]::Exit($script:ApiThrottle)
    }

    $fromEnc = "${FromDate}T00:00".Replace(":", "%3A")
    $toEnc   = "${ToDate}T23:59".Replace(":", "%3A")
    $url     = "$($script:API_BASE_URL)/flights/number/$FlightNumber/$fromEnc/$toEnc" +
               "?withAircraftImage=false&withLocation=false"
    $headers = @{ "x-rapidapi-key" = $script:API_KEY; "x-rapidapi-host" = $script:API_HOST }

    # Track this FBN API call
    $today2 = [datetime]::Now.ToString("yyyy-MM-dd")
    if ($script:ApiStats.DailyDate -ne $today2) {
        $script:ApiStats.DailyDate = $today2; $script:ApiStats.DailyAirport = 0; $script:ApiStats.DailyFbn = 0
    }
    $script:ApiStats.FbnCalls++; $script:ApiStats.DailyFbn++

    try {
        $wr   = Invoke-WebRequest -Uri $url -Method GET -Headers $headers -UseBasicParsing -ErrorAction Stop
        $resp = $wr.Content | ConvertFrom-Json
        # Capture live unit-quota data
        Update-ApiStatsFromHeaders $wr.Headers
        $legs = if ($resp -is [array]) { @($resp) } elseif ($null -ne $resp) { @($resp) } else { @() }
        $script:FlightByNumberCache[$cacheKey] = @{ legs = $legs; expires = [datetime]::UtcNow.AddMinutes(60) }
        Write-Host "        [FBN] $FlightNumber -> $($legs.Count) leg(s)" -ForegroundColor DarkGray
        return ,$legs
    } catch {
        $sc = 0; try { $sc = [int]$_.Exception.Response.StatusCode } catch {}
        if ($sc -eq 429) {
            Read-ErrorBody $_.Exception | Out-Null
            Write-Host "        [FBN] 429 $FlightNumber" -ForegroundColor Yellow
        } else {
            Write-Host "        [FBN] HTTP $sc $FlightNumber" -ForegroundColor DarkGray
        }
        if ($sc -ne 429) {
            $script:FlightByNumberCache[$cacheKey] = @{ legs = @(); expires = [datetime]::UtcNow.AddMinutes(3) }
        }
        return ,@()
    }
}
