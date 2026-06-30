#Requires -Version 5.1
<#
.SYNOPSIS
    Pulls one live flight, merges it against the full AeroDataBox schema,
    and writes a two-section rules file you can edit and hand back.

.DESCRIPTION
    Section 1 - ACTIVE   : fields currently captured, in spreadsheet column order.
    Section 2 - COMPUTED : fields derived by the script (not raw from the API).
    Section 3 - UNUSED   : every other schema field the API can return.

    Edit the rules file:
      - Reorder / remove ACTIVE lines to change column order.
      - Promote an UNUSED line into ACTIVE (remove the leading #) to add it.
      - Computed fields can also be promoted to ACTIVE.
    Then hand the file back and the main script will be updated to match.
#>

$API_KEY      = $env:RAPIDAPI_KEY
if (-not $API_KEY) {
    Write-Host "ERROR: RAPIDAPI_KEY environment variable is not set." -ForegroundColor Red
    Write-Host "       Run: `$env:RAPIDAPI_KEY = 'your-rapidapi-key-here'" -ForegroundColor Yellow
    exit 1
}
$API_HOST     = "aerodatabox.p.rapidapi.com"
$API_BASE_URL = "https://aerodatabox.p.rapidapi.com"
$TEST_AIRPORT = "GSP"
$OUTPUT_DIR   = ".\Output"

# -----------------------------------------------------------------
#  Full AeroDataBox schema  (all known paths, including those that
#  may be null in any given sample)
# -----------------------------------------------------------------
$FULL_SCHEMA = @(
    "number"
    "status"
    "codeshared.number"
    "codeshared.airline.name"
    "codeshared.airline.iata"
    "codeshared.airline.icao"
    "airline.name"
    "airline.iata"
    "airline.icao"
    "aircraft.reg"
    "aircraft.modeS"
    "aircraft.model"
    "aircraft.image.url"
    "departure.airport.iata"
    "departure.airport.icao"
    "departure.airport.name"
    "departure.airport.shortName"
    "departure.airport.municipalityName"
    "departure.airport.countryCode"
    "departure.airport.location.lat"
    "departure.airport.location.lon"
    "departure.scheduledTime.local"
    "departure.scheduledTime.utc"
    "departure.revisedTime.local"
    "departure.revisedTime.utc"
    "departure.runwayTime.local"
    "departure.runwayTime.utc"
    "departure.terminal"
    "departure.gate"
    "departure.checkInDesk"
    "departure.baggageBelt"
    "departure.delay"
    "departure.quality[0]"
    "arrival.airport.iata"
    "arrival.airport.icao"
    "arrival.airport.name"
    "arrival.airport.shortName"
    "arrival.airport.municipalityName"
    "arrival.airport.countryCode"
    "arrival.airport.location.lat"
    "arrival.airport.location.lon"
    "arrival.scheduledTime.local"
    "arrival.scheduledTime.utc"
    "arrival.revisedTime.local"
    "arrival.revisedTime.utc"
    "arrival.runwayTime.local"
    "arrival.runwayTime.utc"
    "arrival.terminal"
    "arrival.gate"
    "arrival.checkInDesk"
    "arrival.baggageBelt"
    "arrival.delay"
    "arrival.quality[0]"
)

# -----------------------------------------------------------------
#  Computed fields (derived by the script, not raw API values)
#  These are always available regardless of what the API returns.
# -----------------------------------------------------------------
$COMPUTED_FIELDS = [ordered]@{
    "EffectiveTimeLocal" = "Departure: departure.revisedTime.local ?? departure.scheduledTime.local  |  Arrival: arrival.revisedTime.local ?? arrival.scheduledTime.local"
    "EffectiveTimeUtc"   = "Departure: departure.revisedTime.utc ?? departure.scheduledTime.utc      |  Arrival: arrival.revisedTime.utc ?? arrival.scheduledTime.utc"
    "MinutesUntil"       = "[computed]  (EffectiveTimeUtc - Now) in whole minutes"
    "MinutesDelayed"     = "Departure: departure.delay  |  Arrival: arrival.delay  (minutes, 0 = on time)"
    "LocalAirport"       = "Departure: departure.airport.icao  |  Arrival: arrival.airport.icao    (always the home/queried airport)"
    "OtherAirport"       = "Departure: arrival.airport.icao    |  Arrival: departure.airport.icao  (always the far-end airport)"
}

# -----------------------------------------------------------------
#  Current active mapping: OutputColumn = json.path  (in order)
# -----------------------------------------------------------------
$CURRENT_MAPPING = [ordered]@{
    "FlightNumber"      = "number"
    "Airline"           = "airline.name"
    "AirlineIATA"       = "airline.iata"
    "AircraftType"      = "aircraft.model"
    "AircraftReg"       = "aircraft.reg"
    "DepAirportIATA"    = "departure.airport.iata"
    "DepAirportName"    = "departure.airport.name"
    "DepScheduledLocal" = "departure.scheduledTime.local"
    "DepScheduledUtc"   = "departure.scheduledTime.utc"
    "DepRevisedLocal"   = "departure.revisedTime.local"
    "DepRevisedUtc"     = "departure.revisedTime.utc"
    "DepTerminal"       = "departure.terminal"
    "DepGate"           = "departure.gate"
    "ArrAirportIATA"    = "arrival.airport.iata"
    "ArrAirportName"    = "arrival.airport.name"
    "ArrScheduledLocal" = "arrival.scheduledTime.local"
    "ArrScheduledUtc"   = "arrival.scheduledTime.utc"
    "ArrRevisedLocal"   = "arrival.revisedTime.local"
    "ArrRevisedUtc"     = "arrival.revisedTime.utc"
    "ArrTerminal"       = "arrival.terminal"
    "ArrGate"           = "arrival.gate"
    "ArrBaggageBelt"    = "arrival.baggageBelt"
    "Status"            = "status"
    "CodesharedWith"    = "codeshared.number"
}

# -----------------------------------------------------------------
#  Flatten live JSON to dotted paths + values
# -----------------------------------------------------------------
function Get-FlatFields {
    param($Obj, [string]$Prefix = "")
    $results = [System.Collections.Generic.List[PSObject]]::new()
    if ($null -eq $Obj) { return ,$results }

    $props = $null
    if ($Obj -is [System.Management.Automation.PSCustomObject]) {
        $props = @($Obj.PSObject.Properties | Where-Object MemberType -eq "NoteProperty")
    } elseif ($Obj -is [hashtable]) {
        $props = @($Obj.GetEnumerator() | ForEach-Object { [PSCustomObject]@{ Name=$_.Key; Value=$_.Value } })
    }

    if ($props) {
        foreach ($p in $props) {
            $path = if ($Prefix) { "$Prefix.$($p.Name)" } else { $p.Name }
            $val  = $p.Value
            if ($null -eq $val) {
                $results.Add([PSCustomObject]@{ Path=$path; Value="(null)" })
            } elseif ($val -is [System.Collections.IEnumerable] -and $val -isnot [string]) {
                $i = 0
                foreach ($item in $val) {
                    if ($i -gt 0) { break }
                    $sub = Get-FlatFields -Obj $item -Prefix "${path}[0]"
                    foreach ($s in $sub) { $results.Add($s) }
                    $i++
                }
                if ($i -eq 0) { $results.Add([PSCustomObject]@{ Path="${path}[]"; Value="(empty array)" }) }
            } elseif ($val -is [System.Management.Automation.PSCustomObject] -or $val -is [hashtable]) {
                $sub = Get-FlatFields -Obj $val -Prefix $path
                foreach ($s in $sub) { $results.Add($s) }
            } else {
                $results.Add([PSCustomObject]@{ Path=$path; Value=$val })
            }
        }
    } else {
        $results.Add([PSCustomObject]@{ Path=$Prefix; Value=$Obj })
    }
    return ,$results
}

# -----------------------------------------------------------------
#  API call
# -----------------------------------------------------------------
Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  AeroDataBox Field Inspector  --  $TEST_AIRPORT" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""

$now     = [datetime]::UtcNow
$fromStr = $now.ToString("yyyy-MM-ddTHH:mm").Replace(":", "%3A")
$toStr   = $now.AddHours(6).ToString("yyyy-MM-ddTHH:mm").Replace(":", "%3A")
$url     = "$API_BASE_URL/flights/airports/iata/$TEST_AIRPORT/$fromStr/$toStr" +
           "?withLeg=true&direction=Both&withCancelled=true&withCodeshared=true" +
           "&withCargo=false&withPrivate=false&withLocation=false"

Write-Host "[*] Calling API ..." -ForegroundColor DarkGray
Write-Host "    $url" -ForegroundColor DarkGray

try {
    $response = Invoke-RestMethod -Uri $url -Method GET -Headers @{
        "x-rapidapi-key"  = $API_KEY
        "x-rapidapi-host" = $API_HOST
    } -ErrorAction Stop
} catch {
    Write-Host "ERROR: $_" -ForegroundColor Red; exit 1
}

$depCount = if ($response.departures) { @($response.departures).Count } else { 0 }
$arrCount = if ($response.arrivals)   { @($response.arrivals).Count   } else { 0 }
Write-Host "[+] $depCount departures, $arrCount arrivals" -ForegroundColor Green
Write-Host ""

if ($depCount -gt 0) {
    $sample = $response.departures[0]; $sampleDir = "Departure"
} elseif ($arrCount -gt 0) {
    $sample = $response.arrivals[0];   $sampleDir = "Arrival"
} else {
    Write-Host "No flights returned." -ForegroundColor Yellow; exit 0
}

# -----------------------------------------------------------------
#  Raw JSON
# -----------------------------------------------------------------
$rawJson = $sample | ConvertTo-Json -Depth 10
Write-Host "================================================================" -ForegroundColor Yellow
Write-Host "  RAW JSON  ($sampleDir  --  $($sample.number))" -ForegroundColor Yellow
Write-Host "================================================================" -ForegroundColor Yellow
Write-Host $rawJson
Write-Host ""

# -----------------------------------------------------------------
#  Build merged field list:
#    Start from FULL_SCHEMA (so null fields still appear),
#    then add any live fields not in schema (API may have added new ones).
# -----------------------------------------------------------------
$liveFields = Get-FlatFields -Obj $sample
$liveDict   = @{}
foreach ($f in $liveFields) { $liveDict[$f.Path] = $f.Value }

# Union: schema fields first, then any live fields not in schema
$allPaths = [System.Collections.Generic.List[string]]::new()
foreach ($s in $FULL_SCHEMA) { $allPaths.Add($s) }
foreach ($f in $liveFields) {
    if (-not $allPaths.Contains($f.Path)) { $allPaths.Add($f.Path) }
}

# -----------------------------------------------------------------
#  Classify each path
# -----------------------------------------------------------------
$activeMapped = [System.Collections.Generic.List[PSObject]]::new()
$unusedPaths  = [System.Collections.Generic.List[PSObject]]::new()

# Build reverse lookup: json.path -> output column name + order
$pathToCol = @{}
$order = 1
foreach ($col in $CURRENT_MAPPING.Keys) {
    $pathToCol[$CURRENT_MAPPING[$col]] = @{ Column=$col; Order=$order }
    $order++
}

foreach ($path in $allPaths) {
    $sampleVal = if ($liveDict.ContainsKey($path)) { $liveDict[$path] } else { "(schema - not in this sample)" }
    $inSchema  = $FULL_SCHEMA -contains $path
    $source    = if ($inSchema) { "schema" } else { "live-only" }

    if ($pathToCol.ContainsKey($path)) {
        $info = $pathToCol[$path]
        $activeMapped.Add([PSCustomObject]@{
            Order        = $info.Order
            OutputColumn = $info.Column
            JsonPath     = $path
            SampleValue  = $sampleVal
            Source       = $source
        })
    } else {
        $unusedPaths.Add([PSCustomObject]@{
            JsonPath    = $path
            SampleValue = $sampleVal
            Source      = $source
        })
    }
}

$activeSorted = @($activeMapped | Sort-Object Order)

# -----------------------------------------------------------------
#  Console display
# -----------------------------------------------------------------
Write-Host "================================================================" -ForegroundColor Green
Write-Host "  ACTIVE FIELDS  ($($activeSorted.Count) mapped)" -ForegroundColor Green
Write-Host "================================================================" -ForegroundColor Green
Write-Host ("{0,-4} {1,-24} {2,-45} {3}" -f "#","OutputColumn","JsonPath","SampleValue") -ForegroundColor White
Write-Host ("{0,-4} {1,-24} {2,-45} {3}" -f "--","------------","--------","----------") -ForegroundColor DarkGray
foreach ($f in $activeSorted) {
    Write-Host ("{0,-4} {1,-24} {2,-45} {3}" -f $f.Order, $f.OutputColumn, $f.JsonPath, $f.SampleValue) -ForegroundColor Green
}

Write-Host ""
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "  COMPUTED FIELDS  ($($COMPUTED_FIELDS.Count) derived by script)" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan
foreach ($key in $COMPUTED_FIELDS.Keys) {
    Write-Host ("  {0,-22} = {1}" -f $key, $COMPUTED_FIELDS[$key]) -ForegroundColor Cyan
}

Write-Host ""
Write-Host "================================================================" -ForegroundColor DarkYellow
Write-Host "  UNUSED FIELDS  ($($unusedPaths.Count) available, not captured)" -ForegroundColor DarkYellow
Write-Host "================================================================" -ForegroundColor DarkYellow
foreach ($f in $unusedPaths) {
    $tag = if ($f.Source -eq "live-only") { " [NEW]" } else { "" }
    Write-Host ("  {0,-45} {1}{2}" -f $f.JsonPath, $f.SampleValue, $tag) -ForegroundColor DarkYellow
}
Write-Host ""

# -----------------------------------------------------------------
#  Write rules file
# -----------------------------------------------------------------
New-Item -ItemType Directory -Path $OUTPUT_DIR -Force | Out-Null
$stamp     = Get-Date -Format "yyyyMMdd_HHmmss"
$rulesFile = Join-Path $OUTPUT_DIR "FieldMappingRules_$stamp.txt"
$jsonFile  = Join-Path $OUTPUT_DIR "SampleFlight_$stamp.json"

$W = 24   # column width for alignment

$out = [System.Collections.Generic.List[string]]::new()
$out.Add("# ================================================================")
$out.Add("# AeroDataBox Field Mapping Rules")
$out.Add("# Generated  : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') UTC")
$out.Add("# Airport    : $TEST_AIRPORT   |   Direction: $sampleDir")
$out.Add("# Flight     : $($sample.number)   |   Status: $($sample.status)")
$out.Add("#")
$out.Add("# HOW TO USE:")
$out.Add("#   ACTIVE   -- fields captured; reorder lines to change column order.")
$out.Add("#   COMPUTED -- derived fields; move into ACTIVE to include them.")
$out.Add("#   UNUSED   -- API fields not captured; remove leading # to activate.")
$out.Add("#")
$out.Add("#   Format:  OutputColumnHeader  = json.path.or.[computed]")
$out.Add("#   The OutputColumnHeader becomes the Excel column heading.")
$out.Add("# ================================================================")
$out.Add("")
$out.Add("# ----------------------------------------------------------------")
$out.Add("# ACTIVE  (captured fields in spreadsheet column order)")
$out.Add("# ----------------------------------------------------------------")
foreach ($f in $activeSorted) {
    $col = $f.OutputColumn.PadRight($W)
    $out.Add("$col= $($f.JsonPath)")
}
$out.Add("")
$out.Add("# ----------------------------------------------------------------")
$out.Add("# COMPUTED  (derived by script -- move to ACTIVE section to use)")
$out.Add("# ----------------------------------------------------------------")
foreach ($key in $COMPUTED_FIELDS.Keys) {
    $col = $key.PadRight($W)
    $out.Add("# $col= [computed]  $($COMPUTED_FIELDS[$key])")
}
$out.Add("")
$out.Add("# ----------------------------------------------------------------")
$out.Add("# UNUSED  (in full AeroDataBox schema but not currently captured)")
$out.Add("# Remove the leading #, choose an OutputColumnHeader, move to ACTIVE")
$out.Add("# ----------------------------------------------------------------")
foreach ($f in $unusedPaths) {
    $tag     = if ($f.Source -eq "live-only") { "  [appeared in live sample - may be new field]" } else { "" }
    $valNote = if ($f.SampleValue -ne "(schema - not in this sample)") { "  sample: $($f.SampleValue)" } else { "  (null in this sample)" }
    $col     = "?ColumnName".PadRight($W)
    $out.Add("# $col= $($f.JsonPath)$valNote$tag")
}

$out | Set-Content -Path $rulesFile -Encoding UTF8
$rawJson | Set-Content -Path $jsonFile -Encoding UTF8

Write-Host "================================================" -ForegroundColor Green
Write-Host "  Files written to $OUTPUT_DIR :" -ForegroundColor Green
Write-Host "    Rules : $rulesFile" -ForegroundColor White
Write-Host "    JSON  : $jsonFile" -ForegroundColor White
Write-Host "================================================" -ForegroundColor Green
Write-Host ""
