#Requires -Version 5.1
# FlightServer-Fetch.ps1  —  Airport schedule fetch, response assembly, background FBN enrichment runspace
# Dot-sourced by Start-FlightServer.ps1; shares $script: state with caller.

# -----------------------------------------------------------------
#  Fast airport-only fetch (no FBN calls) — used by the two-phase
#  background-enrichment path.  Returns per-airport raw PSObjects
#  plus metadata needed for a subsequent enrichment pass.
# -----------------------------------------------------------------
function Get-RawFlightData {
    param([string[]]$Airports, [int]$Hours)

    if ($script:QuotaExhausted.Value) {
        Write-Host "  [QUOTA] Skipping API calls — monthly quota exhausted." -ForegroundColor Red
        return @{ airports=@(); hours=$Hours; fbnFromDate=''; fbnToDate=''; fbnNumSet=@(); generatedAt=[datetime]::Now.ToString('o'); requestId='quota' }
    }

    $LOOKBACK_HOURS  = 8              # catches delays up to 8 h while staying within one 12-h API chunk
    $FBN_MIN_MINUTES = -120           # include recently-departed/arrived (covers return-to-gate detection)
    $FBN_MAX_MINUTES = $Hours * 60    # ... out to the full API lookahead window

    $reqId = (($Airports | Sort-Object) -join ',') + "_$Hours"

    # 5-minute schedule cache — prevents redundant airport API calls on rapid refreshes
    $sc = $script:ScheduleCache[$reqId]
    if ($sc -and [datetime]::UtcNow -lt $sc.expires) {
        $remaining = [int](($sc.expires - [datetime]::UtcNow).TotalSeconds)
        Write-Host "  [Cache] Schedule cache hit for $reqId (${remaining}s remaining)" -ForegroundColor DarkGray
        return $sc.data
    }

    $nowUtc      = [datetime]::UtcNow
    $fromUtc     = $nowUtc.AddHours(-$LOOKBACK_HOURS)
    $toUtc       = $nowUtc.AddHours($Hours)
    $fbnFromDate = $fromUtc.ToString("yyyy-MM-dd")
    $fbnToDate   = $toUtc.ToString("yyyy-MM-dd")


    $apDataList = [System.Collections.Generic.List[object]]::new()
    $numSet     = [System.Collections.Generic.HashSet[string]]::new()

    foreach ($ap in $Airports) {
        $ap = $ap.Trim().ToUpper()
        if ($ap -notmatch '^[A-Z]{3}$') { continue }

        Write-Host "[>] Fetching $ap  (lookback ${LOOKBACK_HOURS}h + ${Hours}h ahead) ..." -ForegroundColor Cyan
        $response = Get-AirportFlights -IataCode $ap -FromUtc $fromUtc -ToUtc $toUtc
        if ($null -eq $response) { Write-Host "    WARNING: No response for $ap" -ForegroundColor Yellow; continue }

        $depList = Get-ResponseArray $response "departures"
        $arrList = Get-ResponseArray $response "arrivals"

        $keptDeps = [System.Collections.Generic.List[PSObject]]::new()
        foreach ($f in $depList) {
            $status = "$($f.status)"
            if (-not ("$($f.number)" -or "$($f.departure.scheduledTime.utc)")) { continue }
            if ($status -in @("Unknown","") -and -not "$($f.airline.iata)" -and -not "$($f.number)") { continue }
            $min = Get-RawMinutesUntil -Flight $f -Direction "Departure"
            if ($null -ne $min -and $min -lt -480) { continue }  # more than 8 h past expected — not relevant
            $keptDeps.Add($f)
        }

        $keptArrs = [System.Collections.Generic.List[PSObject]]::new()
        foreach ($f in $arrList) {
            $status = "$($f.status)"
            if (-not ("$($f.number)" -or "$($f.arrival.scheduledTime.utc)")) { continue }
            if ($status -in @("Unknown","") -and -not "$($f.airline.iata)" -and -not "$($f.number)") { continue }
            $min = Get-RawMinutesUntil -Flight $f -Direction "Arrival"
            if ($null -ne $min -and $min -lt -480) { continue }  # more than 8 h past expected — not relevant
            $keptArrs.Add($f)
        }

        Write-Host "    $ap : $($keptDeps.Count) dep, $($keptArrs.Count) arr (after filter)" -ForegroundColor White

        # Collect flight numbers for FBN enrichment, with codeshare deduplication.
        # Two flights sharing the same scheduled time + same other-end airport are
        # codeshares of the same physical operation — only enrich one of them.
        $seenDepSig = [System.Collections.Generic.HashSet[string]]::new()
        $seenArrSig = [System.Collections.Generic.HashSet[string]]::new()

        foreach ($f in $keptDeps) {
            if ("$($f.status)" -in @("Cancelled","CanceledUncertain")) { continue }
            $min = Get-RawMinutesUntil -Flight $f -Direction "Departure"
            if ($null -eq $min -or ($min -ge $FBN_MIN_MINUTES -and $min -le $FBN_MAX_MINUTES)) {
                $n = ("$($f.number)" -replace '\s+','').ToUpper()
                if ($n) {
                    $sig = "$($f.departure.scheduledTime.utc)_$($f.arrival.airport.iata)"
                    if ($seenDepSig.Add($sig)) { [void]$numSet.Add($n) }
                }
            }
        }
        foreach ($f in $keptArrs) {
            if ("$($f.status)" -in @("Cancelled","CanceledUncertain")) { continue }
            $min = Get-RawMinutesUntil -Flight $f -Direction "Arrival"
            if ($null -eq $min -or ($min -ge $FBN_MIN_MINUTES -and $min -le $FBN_MAX_MINUTES)) {
                $n = ("$($f.number)" -replace '\s+','').ToUpper()
                if ($n) {
                    $sig = "$($f.departure.airport.iata)_$($f.arrival.scheduledTime.utc)"
                    if ($seenArrSig.Add($sig)) { [void]$numSet.Add($n) }
                }
            }
        }

        $apDataList.Add(@{ code = $ap; deps = @($keptDeps); arrs = @($keptArrs) })
    }

    $result = @{
        airports     = @($apDataList)
        hours        = $Hours
        fbnFromDate  = $fbnFromDate
        fbnToDate    = $fbnToDate
        fbnNumSet    = @($numSet)
        generatedAt  = [datetime]::Now.ToString("o")
        requestId    = $reqId
    }

    # Cache the schedule result for 5 minutes
    $script:ScheduleCache[$reqId] = @{ data = $result; expires = [datetime]::UtcNow.AddMinutes(5) }
    return $result
}

# -----------------------------------------------------------------
#  Build a JSON-serialisable result from raw per-airport data.
#  When UseCache=$true each flight is enriched from $script:FlightByNumberCache.
# -----------------------------------------------------------------
function Build-FlightResponse {
    param($RawData, [bool]$UseCache = $false)

    $departures = [System.Collections.Generic.List[object]]::new()
    $arrivals   = [System.Collections.Generic.List[object]]::new()
    $fd = $RawData.fbnFromDate; $td = $RawData.fbnToDate

    foreach ($apData in $RawData.airports) {
        $ap = $apData.code
        foreach ($f in $apData.deps) {
            $fbnLeg = $null
            if ($UseCache) {
                $n = ("$($f.number)" -replace '\s+','').ToUpper()
                if ($n) {
                    $cv      = $script:FlightByNumberCache["${n}_${fd}_${td}"]
                    $nearUtc = ConvertTo-UtcTime "$($f.departure.scheduledTime.utc)"
                    $fbnLeg  = Find-FbnLeg -Legs (@(if ($cv) { $cv.legs } else { @() })) -HomeAirport $ap -Direction "Departure" -NearUtc $(if ($nearUtc) { $nearUtc } else { [datetime]::MinValue })
                }
            }
            $departures.Add((ConvertTo-FlightJson -Flight $f -HomeAirport $ap -Direction "Departure" -FbnLeg $fbnLeg))
        }
        foreach ($f in $apData.arrs) {
            $fbnLeg = $null
            if ($UseCache) {
                $n = ("$($f.number)" -replace '\s+','').ToUpper()
                if ($n) {
                    $cv      = $script:FlightByNumberCache["${n}_${fd}_${td}"]
                    $nearUtc = ConvertTo-UtcTime "$($f.arrival.scheduledTime.utc)"
                    $fbnLeg  = Find-FbnLeg -Legs (@(if ($cv) { $cv.legs } else { @() })) -HomeAirport $ap -Direction "Arrival" -NearUtc $(if ($nearUtc) { $nearUtc } else { [datetime]::MinValue })
                }
            }
            $arrivals.Add((ConvertTo-FlightJson -Flight $f -HomeAirport $ap -Direction "Arrival" -FbnLeg $fbnLeg))
        }
    }

    $depSorted = @($departures | Sort-Object { $_["sortKey"] })
    $arrSorted = @($arrivals   | Sort-Object { $_["sortKey"] })

    return @{
        departures   = $depSorted
        arrivals     = $arrSorted
        totalFlights = $depSorted.Count + $arrSorted.Count
        airports     = @($RawData.airports | ForEach-Object { $_.code })
        hours        = $RawData.hours
        generatedAt  = $RawData.generatedAt
        enriched     = $UseCache
    }
}

# -----------------------------------------------------------------
#  Start a runspace that fills $script:FlightByNumberCache in the
#  background so the main HTTP loop stays responsive.
# -----------------------------------------------------------------
function Start-FbnRunspace {
    param([string[]]$NumList, [string]$FromDate, [string]$ToDate, [string]$RequestId)

    # Clean up a finished runspace
    if ($script:EnrichHandle -and $script:EnrichHandle.IsCompleted) {
        try { $script:EnrichPS.EndInvoke($script:EnrichHandle) } catch {}
        try { $script:EnrichPS.Dispose() }                        catch {}
        try { $script:EnrichRS.Close(); $script:EnrichRS.Dispose() } catch {}
        $script:EnrichPS = $null; $script:EnrichHandle = $null; $script:EnrichRS = $null
    }

    # If a runspace is still running just update the target RequestId and return;
    # when it finishes the cache will be as fresh as possible for the new raw data.
    if ($script:EnrichPS) {
        Write-Host "  [Enrich] Previous runspace still running; deferring new enrichment" -ForegroundColor DarkGray
        $script:EnrichState['RequestId'] = $RequestId
        return
    }

    $script:EnrichState['Status']    = 'running'
    $script:EnrichState['RequestId'] = $RequestId

    $rs = [runspacefactory]::CreateRunspace()
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('NumList',  $NumList)
    $rs.SessionStateProxy.SetVariable('FromDate', $FromDate)
    $rs.SessionStateProxy.SetVariable('ToDate',   $ToDate)
    $rs.SessionStateProxy.SetVariable('ApiKey',   $script:API_KEY)
    $rs.SessionStateProxy.SetVariable('ApiHost',  $script:API_HOST)
    $rs.SessionStateProxy.SetVariable('ApiBase',  $script:API_BASE_URL)
    $rs.SessionStateProxy.SetVariable('Cache',    $script:FlightByNumberCache)
    $rs.SessionStateProxy.SetVariable('State',    $script:EnrichState)
    $rs.SessionStateProxy.SetVariable('Throttle', $script:ApiThrottle)
    $rs.SessionStateProxy.SetVariable('Quota',    $script:QuotaExhausted)
    $rs.SessionStateProxy.SetVariable('Stats',    $script:ApiStats)

    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript({
        $MIN_MS = 2500
        foreach ($num in $NumList) {
            if ($Quota.Value) { $State['Status'] = 'quota'; return }
            $key    = "${num}_${FromDate}_${ToDate}"
            $cached = $Cache[$key]
            if ($cached -and [datetime]::UtcNow -lt $cached.expires) { continue }
            # Shared throttle gate — blocks if the main thread just made a call
            [System.Threading.Monitor]::Enter($Throttle)
            try {
                $elapsed = ([datetime]::UtcNow - $Throttle.LastCall).TotalMilliseconds
                if ($elapsed -lt $MIN_MS) { Start-Sleep -Milliseconds ([int]($MIN_MS - $elapsed)) }
                $Throttle.LastCall = [datetime]::UtcNow
            } finally {
                [System.Threading.Monitor]::Exit($Throttle)
            }
            # Track FBN call from runspace
            try {
                $today2 = [datetime]::Now.ToString("yyyy-MM-dd")
                if ($Stats.DailyDate -ne $today2) { $Stats.DailyDate = $today2; $Stats.DailyAirport = 0; $Stats.DailyFbn = 0 }
                $Stats.FbnCalls++; $Stats.DailyFbn++
            } catch {}
            try {
                $wr   = Invoke-WebRequest -Uri "$ApiBase/flights/number/$num/${FromDate}/${ToDate}?withAircraftImage=false&withLocation=false" `
                            -Method GET -Headers @{ 'x-rapidapi-key' = $ApiKey; 'x-rapidapi-host' = $ApiHost } -UseBasicParsing -ErrorAction Stop
                $r    = $wr.Content | ConvertFrom-Json
                $legs = if ($r -is [array]) { @($r) } elseif ($null -ne $r) { @($r) } else { @() }
                $Cache[$key] = @{ legs = $legs; expires = [datetime]::UtcNow.AddMinutes(60) }
                try {
                    $h = $wr.Headers
                    $ul = $h['X-RateLimit-API-Units-Limit'];     if ($ul) { $Stats.UnitsLimit     = [int][string]$ul }
                    $ur = $h['X-RateLimit-API-Units-Remaining']; if ($ur) { $Stats.UnitsRemaining = [int][string]$ur }
                    $rs = $h['X-RateLimit-API-Units-Reset'];     if ($rs) { $Stats.UnitsReset     = [int][string]$rs }
                    $bc = $h['x-magicapi-billing']
                    if ("$bc" -match 'API=(\d+)') { $Stats.LastCallCost = [int]$Matches[1] }
                    $Stats.LastHeaderTime = [datetime]::UtcNow
                } catch {}
            } catch {
                $sc = 0; try { $sc = [int]$_.Exception.Response.StatusCode } catch {}
                if ($sc -eq 429) {
                    # Check if it's a quota exhaustion — read the body
                    try {
                        $stream = $_.Exception.Response.GetResponseStream()
                        $body   = (New-Object System.IO.StreamReader($stream)).ReadToEnd()
                        if ($body -match 'MONTHLY quota|monthly.*quota|exceeded.*quota|quota.*exceeded') {
                            $Quota.Value   = $true
                            $Quota.Message = 'Monthly API quota exhausted.'
                            $State['Status'] = 'quota'
                            return
                        }
                    } catch {}
                } else {
                    $Cache[$key] = @{ legs = @(); expires = [datetime]::UtcNow.AddMinutes(3) }
                }
            }
        }
        $State['Status'] = 'done'
    })

    $script:EnrichHandle = $ps.BeginInvoke()
    $script:EnrichPS     = $ps
    $script:EnrichRS     = $rs
    Write-Host "  [Enrich] Runspace started for $($NumList.Count) flight(s)" -ForegroundColor DarkGray
}
