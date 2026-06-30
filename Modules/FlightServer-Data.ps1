#Requires -Version 5.1
# FlightServer-Data.ps1  —  Flight data transformation: time parsing, FBN leg matching, JSON conversion
# Dot-sourced by Start-FlightServer.ps1; shares $script: state with caller.

function Get-ResponseArray {
    param($Response, [string]$Property)
    if ($null -eq $Response) { return ,[object[]]@() }
    $prop = $Response.PSObject.Properties[$Property]
    if ($null -eq $prop -or $null -eq $prop.Value) { return ,[object[]]@() }
    return ,[object[]]@($prop.Value)
}

function ConvertTo-AirportUtc {
    # Converts a DateTime (airport-local, always treated as Unspecified) to UTC.
    # ConvertTo-EffectiveTime already forces Kind=Unspecified, but we guard again
    # here so ConvertTimeToUtc never throws an ArgumentException for Kind=Utc.
    param([datetime]$LocalTime, [string]$IataCode)
    $unspec = [datetime]::SpecifyKind($LocalTime, [System.DateTimeKind]::Unspecified)
    $tz     = Get-AirportTz $IataCode
    try   { return [TimeZoneInfo]::ConvertTimeToUtc($unspec, $tz) }
    catch { return $unspec.Add(-$tz.BaseUtcOffset) }  # DST-ambiguous fallback
}

function ConvertTo-UtcTime {
    # AeroDataBox UTC format: "2026-05-22 17:07Z" (17 chars). Strip to 16 chars to
    # remove the Z; DateTime.Parse then treats it as unspecified, not UTC->local.
    param([string]$TimeStr)
    if ([string]::IsNullOrWhiteSpace($TimeStr)) { return $null }
    $clean = $TimeStr.Substring(0, [Math]::Min(16, $TimeStr.Length))
    $dt = [datetime]::MinValue
    try   { $dt = [datetime]::Parse($clean, $null, [System.Globalization.DateTimeStyles]::None) }
    catch { return $null }
    return [datetime]::SpecifyKind($dt, [System.DateTimeKind]::Utc)
}

function ConvertTo-LocalDisplayTime {
    # AeroDataBox local format: "2026-05-22T13:07-04:00". Strip to 16 chars to
    # remove the timezone offset; preserves the clock value without any conversion.
    param([string]$TimeStr)
    if ([string]::IsNullOrWhiteSpace($TimeStr)) { return $null }
    $clean = $TimeStr.Substring(0, [Math]::Min(16, $TimeStr.Length))
    $dt = [datetime]::MinValue
    try   { $dt = [datetime]::Parse($clean, $null, [System.Globalization.DateTimeStyles]::None) }
    catch { return $null }
    return [datetime]::SpecifyKind($dt, [System.DateTimeKind]::Unspecified)
}

function Find-FbnLeg {
    # Returns the leg whose home-end matches HomeAirport.
    # When a flight number visits the same airport more than once in a day,
    # NearUtc picks the leg whose scheduled time is closest to the airport-schedule entry.
    param([object[]]$Legs, [string]$HomeAirport, [string]$Direction, [datetime]$NearUtc = [datetime]::MinValue)

    $candidates = @()
    foreach ($leg in $Legs) {
        if ($Direction -eq "Departure") {
            if ($leg.departure -and $leg.departure.airport -and "$($leg.departure.airport.iata)" -eq $HomeAirport) { $candidates += $leg }
        } else {
            if ($leg.arrival  -and $leg.arrival.airport  -and "$($leg.arrival.airport.iata)"  -eq $HomeAirport) { $candidates += $leg }
        }
    }
    if ($candidates.Count -eq 0) { return $null }
    if ($candidates.Count -eq 1 -or $NearUtc -eq [datetime]::MinValue) { return $candidates[0] }

    # Multiple legs touch the same airport — return the one nearest in scheduled time
    $best = $null; $bestDiff = [double]::MaxValue
    foreach ($leg in $candidates) {
        $ts = if ($Direction -eq "Departure") { "$($leg.departure.scheduledTime.utc)" } else { "$($leg.arrival.scheduledTime.utc)" }
        $t  = ConvertTo-UtcTime $ts
        if ($t) {
            $diff = [Math]::Abs(($t - $NearUtc).TotalMinutes)
            if ($diff -lt $bestDiff) { $bestDiff = $diff; $best = $leg }
        }
    }
    return $(if ($best) { $best } else { $candidates[0] })
}

function Get-RawMinutesUntil {
    # Computes minutesUntil from raw airport-API flight data without a full ConvertTo-FlightJson call.
    param([PSObject]$Flight, [string]$Direction)
    $utcRaw = if ($Direction -eq "Departure") {
        if (-not [string]::IsNullOrWhiteSpace("$($Flight.departure.revisedTime.utc)"))  { "$($Flight.departure.revisedTime.utc)"  }
        else { "$($Flight.departure.scheduledTime.utc)" }
    } else {
        if (-not [string]::IsNullOrWhiteSpace("$($Flight.arrival.revisedTime.utc)"))    { "$($Flight.arrival.revisedTime.utc)"    }
        else { "$($Flight.arrival.scheduledTime.utc)" }
    }
    if ([string]::IsNullOrWhiteSpace($utcRaw)) { return $null }
    $clean = $utcRaw.Substring(0, [Math]::Min(16, $utcRaw.Length))
    try   { return [int][Math]::Round(([datetime]::Parse($clean) - [datetime]::UtcNow).TotalMinutes) }
    catch { return $null }
}

function ConvertTo-FlightJson {
    param(
        [PSObject]$Flight,
        [string]$HomeAirport,
        [string]$Direction,
        [PSObject]$FbnLeg = $null   # optional flight-by-number leg; its data supercedes airport-range data
    )

    $dep = $Flight.departure
    $arr = $Flight.arrival
    $al  = $Flight.airline

    # ------------------------------------------------------------------
    #  Effective time  (FBN supercedes airport-range per user requirement)
    #
    #  Arrivals:   FBN.predictedTime > airport.revisedTime > FBN.scheduledTime > airport.scheduledTime
    #  Departures: airport.revisedTime > FBN.scheduledTime > airport.scheduledTime
    #  (FBN has no revisedTime for departures; airport has no predictedTime for arrivals)
    # ------------------------------------------------------------------
    $utcStr   = $null
    $localStr = $null

    if ($Direction -eq "Arrival") {
        $fbnPredUtc   = if ($FbnLeg -and $FbnLeg.arrival -and $FbnLeg.arrival.predictedTime)   { "$($FbnLeg.arrival.predictedTime.utc)"   } else { $null }
        $fbnPredLocal = if ($FbnLeg -and $FbnLeg.arrival -and $FbnLeg.arrival.predictedTime)   { "$($FbnLeg.arrival.predictedTime.local)" } else { $null }
        $fbnSchUtc    = if ($FbnLeg -and $FbnLeg.arrival -and $FbnLeg.arrival.scheduledTime)   { "$($FbnLeg.arrival.scheduledTime.utc)"   } else { $null }
        $fbnSchLocal  = if ($FbnLeg -and $FbnLeg.arrival -and $FbnLeg.arrival.scheduledTime)   { "$($FbnLeg.arrival.scheduledTime.local)" } else { $null }
        if     (-not [string]::IsNullOrWhiteSpace($fbnPredUtc))     { $utcStr=$fbnPredUtc;          $localStr=$fbnPredLocal }
        elseif (-not [string]::IsNullOrWhiteSpace($arr.revisedTime.utc))  { $utcStr=$arr.revisedTime.utc;  $localStr=$arr.revisedTime.local }
        elseif (-not [string]::IsNullOrWhiteSpace($fbnSchUtc))      { $utcStr=$fbnSchUtc;           $localStr=$fbnSchLocal }
        else                                                          { $utcStr=$arr.scheduledTime.utc; $localStr=$arr.scheduledTime.local }
    } else {
        $fbnSchUtc   = if ($FbnLeg -and $FbnLeg.departure -and $FbnLeg.departure.scheduledTime) { "$($FbnLeg.departure.scheduledTime.utc)"   } else { $null }
        $fbnSchLocal = if ($FbnLeg -and $FbnLeg.departure -and $FbnLeg.departure.scheduledTime) { "$($FbnLeg.departure.scheduledTime.local)" } else { $null }
        if     (-not [string]::IsNullOrWhiteSpace($dep.revisedTime.utc))  { $utcStr=$dep.revisedTime.utc;  $localStr=$dep.revisedTime.local }
        elseif (-not [string]::IsNullOrWhiteSpace($fbnSchUtc))      { $utcStr=$fbnSchUtc;           $localStr=$fbnSchLocal }
        else                                                          { $utcStr=$dep.scheduledTime.utc; $localStr=$dep.scheduledTime.local }
    }

    $effUtcTime   = ConvertTo-UtcTime $utcStr
    $effLocalTime = ConvertTo-LocalDisplayTime $localStr
    if (-not $effLocalTime -and $effUtcTime) {
        $apTz = Get-AirportTz $HomeAirport
        $effLocalTime = [datetime]::SpecifyKind([TimeZoneInfo]::ConvertTimeFromUtc($effUtcTime, $apTz), [System.DateTimeKind]::Unspecified)
    }

    $minUntil    = if ($effUtcTime)   { [int][Math]::Round(($effUtcTime - [datetime]::UtcNow).TotalMinutes) } else { $null }
    $timeDisplay = if ($effLocalTime) { $effLocalTime.ToString("h:mm tt") } else { "" }
    $sortKey     = if ($effUtcTime)   { $effUtcTime.ToString("o") } else { "9999" }

    # Compute delay from revised/predicted vs scheduled times — the integer .delay
    # field from the airport schedule API is never populated by AeroDataBox.
    $minDelayed = 0
    try {
        if ($Direction -eq "Departure") {
            $schDt = ConvertTo-UtcTime "$($dep.scheduledTime.utc)"
            $revDt = ConvertTo-UtcTime "$($dep.revisedTime.utc)"
            if ($schDt -and $revDt) {
                $diff = [int][Math]::Round(($revDt - $schDt).TotalMinutes)
                if ($diff -gt 0) { $minDelayed = $diff }
            }
        } else {
            # Arrivals: FBN predictedTime is the best source; fall back to revisedTime
            $schDt = $null; $lateDt = $null
            if ($FbnLeg -and $FbnLeg.arrival) {
                $schDt  = ConvertTo-UtcTime "$($FbnLeg.arrival.scheduledTime.utc)"
                $lateDt = ConvertTo-UtcTime "$($FbnLeg.arrival.predictedTime.utc)"
            }
            if (-not ($schDt -and $lateDt)) {
                $schDt  = ConvertTo-UtcTime "$($arr.scheduledTime.utc)"
                $lateDt = ConvertTo-UtcTime "$($arr.revisedTime.utc)"
            }
            if ($schDt -and $lateDt) {
                $diff = [int][Math]::Round(($lateDt - $schDt).TotalMinutes)
                if ($diff -gt 0) { $minDelayed = $diff }
            }
        }
    } catch {}

    # Status: expose both sources; merged status used for urgency/filtering
    $airportStatus = "$($Flight.status)"
    $flightStatus  = if ($FbnLeg -and "$($FbnLeg.status)") { "$($FbnLeg.status)" } else { "" }
    $status = if ($flightStatus) { $flightStatus } else { $airportStatus }

    # Airline name: FBN supercedes
    $airlineName = if ($al) { "$($al.name)" } else { "" }
    if ($FbnLeg -and $FbnLeg.airline -and -not [string]::IsNullOrWhiteSpace("$($FbnLeg.airline.name)")) { $airlineName = "$($FbnLeg.airline.name)" }

    # Aircraft model: FBN supercedes; reg comes from airport-range only (FBN never has it)
    $acModel = "$($Flight.aircraft.model)"
    if ($FbnLeg -and $FbnLeg.aircraft -and -not [string]::IsNullOrWhiteSpace("$($FbnLeg.aircraft.model)")) { $acModel = "$($FbnLeg.aircraft.model)" }

    # Other-end airport: FBN supercedes
    $otherAp   = if ($Direction -eq "Departure") { "$($arr.airport.iata)" } else { "$($dep.airport.iata)" }
    $otherName = if ($Direction -eq "Departure") { "$($arr.airport.name)" } else { "$($dep.airport.name)" }
    if ($FbnLeg) {
        $fbnOther = if ($Direction -eq "Departure") { $FbnLeg.arrival.airport } else { $FbnLeg.departure.airport }
        if ($fbnOther -and -not [string]::IsNullOrWhiteSpace("$($fbnOther.iata)")) { $otherAp   = "$($fbnOther.iata)" }
        if ($fbnOther -and -not [string]::IsNullOrWhiteSpace("$($fbnOther.name)")) { $otherName = "$($fbnOther.name)" }
    }

    # Diversion detection (must be after $otherAp is resolved)
    $diverted   = ($airportStatus -eq "Diverted") -or ($flightStatus -eq "Diverted")
    $divertedTo = ""
    if ($diverted -and $Direction -eq "Departure" -and $FbnLeg -and $FbnLeg.arrival -and $FbnLeg.arrival.airport) {
        $fbnDest = "$($FbnLeg.arrival.airport.iata)"
        if ($fbnDest -and $fbnDest -ne $otherAp) { $divertedTo = $fbnDest }
    }

    [ordered]@{
        homeAirport      = $HomeAirport
        direction        = $Direction
        flightNumber     = "$($Flight.number)"
        airline          = $airlineName
        aircraftType     = $acModel
        aircraftReg      = "$($Flight.aircraft.reg)"
        otherAirport     = $otherAp
        otherAirportName = $otherName
        effectiveTime    = $timeDisplay
        sortKey          = $sortKey
        minutesUntil     = $minUntil
        minutesDelayed   = $minDelayed
        status           = $status
        flightStatus     = $flightStatus
        airportStatus    = $airportStatus
        terminal         = if ($Direction -eq "Departure") { "$($dep.terminal)" } else { "$($arr.terminal)" }
        gate             = if ($Direction -eq "Departure") { "$($dep.gate)" } else { "$($arr.gate)" }
        baggageBelt      = "$($arr.baggageBelt)"
        codesharedWith   = if ($Flight.codeshared) { "$($Flight.codeshared.number)" } else { "" }
        diverted         = $diverted
        divertedTo       = $divertedTo
    }
}
