#Requires -Version 5.1
<#
.SYNOPSIS
    Collects flight data from the AeroDataBox API and exports to Excel workbooks.

.DESCRIPTION
    Queries the AeroDataBox API (via RapidAPI) for departure and arrival flight
    information for one or more airports within a specified future time window,
    then exports the results to formatted Excel (.xlsx) workbooks.

.PARAMETER Hours
    Number of hours from now to collect data (default: 24).

.PARAMETER Airports
    Array of IATA airport codes (default: GMU, GSP, GYH). Additional airports
    can be specified here or entered interactively at the prompt.

.PARAMETER OutputPath
    Directory where Excel files will be saved (default: .\Output).

.EXAMPLE
    .\Get-FlightData.ps1
    .\Get-FlightData.ps1 -Hours 48 -Airports GMU,GSP,GYH,CLT
#>

[CmdletBinding()]
param(
    [ValidateRange(1, 168)]
    [int]$Hours = 0,

    [string[]]$Airports = @(),

    [string]$OutputPath = ".\Output",

    [switch]$DiagMode   # prints detailed counts at every pipeline stage
)
Set-StrictMode -Off   # prevent PropertyNotFoundStrict from profile settings
$script:DiagMode = $DiagMode.IsPresent

. $PSScriptRoot\Modules\FlightDashboard-Shared.ps1
. $PSScriptRoot\Modules\FlightServer-Api.ps1
. $PSScriptRoot\Modules\FlightServer-Data.ps1

# -----------------------------------------------------------------
#  Configuration  -- plain script-scope variables (no hashtable)
#  This avoids the issue where $script:Config.Property is empty
#  inside nested function calls.
# -----------------------------------------------------------------
$script:API_KEY          = $env:RAPIDAPI_KEY
if (-not $script:API_KEY) {
    Write-Host "ERROR: RAPIDAPI_KEY environment variable is not set." -ForegroundColor Red
    Write-Host "       Run: `$env:RAPIDAPI_KEY = 'your-rapidapi-key-here'" -ForegroundColor Yellow
    exit 1
}
$script:API_HOST         = "aerodatabox.p.rapidapi.com"
$script:API_BASE_URL     = "https://aerodatabox.p.rapidapi.com"
$script:DEFAULT_AIRPORTS = @("GMU", "GSP", "GYH")
$script:DEFAULT_HOURS    = 12
$script:MAX_HOURS        = 168
$script:LogFile          = $null   # set in Main once dirs exist
$script:ApiThrottle         = [hashtable]::Synchronized(@{ LastCall = [datetime]::MinValue })
$script:QuotaExhausted      = [hashtable]::Synchronized(@{ Value = $false; Message = '' })
$script:ApiStats            = [hashtable]::Synchronized(@{ AirportCalls=0; FbnCalls=0; DailyDate=[datetime]::Now.ToString("yyyy-MM-dd"); DailyAirport=0; DailyFbn=0; UnitsLimit=$null; UnitsRemaining=$null; UnitsReset=$null; LastCallCost=$null; LastHeaderTime=$null })
$script:FlightByNumberCache = [hashtable]::Synchronized(@{})

# -----------------------------------------------------------------
#  Logging
# -----------------------------------------------------------------
function Write-Diag {
    param([string]$Stage, [string]$Detail)
    if (-not $script:DiagMode) { return }
    Write-Host "    [DIAG] $Stage : $Detail" -ForegroundColor Magenta
    Write-Log "DIAG $Stage : $Detail"
}

function Write-Log {
    param([string]$Message, [ValidateSet('INFO','WARN','ERROR')]$Level = 'INFO')
    $ts   = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts] [$Level] $Message"
    if ($script:LogFile) {
        Add-Content -Path $script:LogFile -Value $line -ErrorAction SilentlyContinue
    }
    switch ($Level) {
        'WARN'  { Write-Host $line -ForegroundColor Yellow }
        'ERROR' { Write-Host $line -ForegroundColor Red    }
        default { Write-Verbose $line                      }
    }
}

# -----------------------------------------------------------------
#  Prerequisites check
# -----------------------------------------------------------------
function Test-Prerequisites {
    Write-Host "`n[*] Checking prerequisites..." -ForegroundColor Cyan

    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Host "    ImportExcel module not found. Installing..." -ForegroundColor Yellow
        try {
            Install-Module -Name ImportExcel -Scope CurrentUser -Force -ErrorAction Stop
            Write-Host "    ImportExcel installed successfully." -ForegroundColor Green
        }
        catch {
            Write-Host "    ERROR: Could not install ImportExcel. Run manually:" -ForegroundColor Red
            Write-Host "    Install-Module -Name ImportExcel -Scope CurrentUser -Force" -ForegroundColor White
            exit 1
        }
    }
    else {
        Write-Host "    [OK] ImportExcel module found." -ForegroundColor Green
    }

    Import-Module ImportExcel -ErrorAction Stop
    Write-Log "Prerequisites verified."
}

# -----------------------------------------------------------------
#  Interactive prompts
# -----------------------------------------------------------------
function Get-TimeSpanFromUser {
    param([int]$CurrentHours)

    if ($CurrentHours -gt 0) { return $CurrentHours }

    Write-Host ""
    Write-Host "================================================" -ForegroundColor DarkCyan
    Write-Host "  AeroDataBox Flight Data Collector"             -ForegroundColor Cyan
    Write-Host "================================================" -ForegroundColor DarkCyan
    Write-Host ""

    do {
        $raw = Read-Host "  Enter hours to look ahead (1-$($script:MAX_HOURS)) [default: $($script:DEFAULT_HOURS)]"
        if ([string]::IsNullOrWhiteSpace($raw)) { return $script:DEFAULT_HOURS }

        $parsed = 0
        if ([int]::TryParse($raw.Trim(), [ref]$parsed) -and $parsed -ge 1 -and $parsed -le $script:MAX_HOURS) {
            return $parsed
        }
        Write-Host "  Invalid. Enter a number between 1 and $($script:MAX_HOURS)." -ForegroundColor Red
    } while ($true)
}

function Get-AirportsFromUser {
    param([string[]]$CurrentAirports)

    $defaults = $script:DEFAULT_AIRPORTS
    $selected = if (@($CurrentAirports).Count -gt 0) { $CurrentAirports } else { $defaults }

    Write-Host ""
    Write-Host "  Default airports : $($defaults -join ', ')"  -ForegroundColor DarkGray
    Write-Host "  Currently selected: $($selected -join ', ')" -ForegroundColor White

    $extra = Read-Host "  Add more airports? Enter IATA codes (comma-separated) or press Enter to continue"

    if (-not [string]::IsNullOrWhiteSpace($extra)) {
        $added = $extra.ToUpper() -split '[,\s]+' |
                 Where-Object { $_ -match '^[A-Z]{3}$' } |
                 Sort-Object -Unique
        if (@($added).Count -gt 0) {
            $selected = ($selected + $added | Sort-Object -Unique)
            Write-Host "  Final airport list: $($selected -join ', ')" -ForegroundColor Green
        }
        else {
            Write-Host "  No valid IATA codes detected. Using existing list." -ForegroundColor Yellow
        }
    }

    return $selected
}

# -----------------------------------------------------------------
#  Data flattening
# -----------------------------------------------------------------
function ConvertTo-FlatFlight {
    param(
        [PSObject]$Flight,
        [string]$HomeAirport,
        [string]$Direction
    )

    $dep = $Flight.departure
    $arr = $Flight.arrival
    $al  = $Flight.airline

    # Guard: if the expected sub-object is missing, try the other direction.
    # Some GA flights from the ICAO endpoint have dep/arr sub-objects swapped or missing.
    if ($Direction -eq "Departure" -and $null -eq $dep -and $null -ne $arr) {
        Write-Diag "direction-swap" "$HomeAirport : dep sub-obj null, swapping to Arrival perspective"
        $dep = $arr; $Direction = "Arrival"
    }
    elseif ($Direction -eq "Arrival" -and $null -eq $arr -and $null -ne $dep) {
        Write-Diag "direction-swap" "$HomeAirport : arr sub-obj null, swapping to Departure perspective"
        $arr = $dep; $Direction = "Departure"
    }

    # AeroDataBox never populates the integer .delay field; compute from revised vs scheduled UTC.
    $minDelayed = 0
    try {
        $schRaw = if ($Direction -eq "Departure") { "$($dep.scheduledTime.utc)" } else { "$($arr.scheduledTime.utc)" }
        $revRaw = if ($Direction -eq "Departure") { "$($dep.revisedTime.utc)"   } else { "$($arr.revisedTime.utc)"   }
        if (-not [string]::IsNullOrWhiteSpace($schRaw) -and -not [string]::IsNullOrWhiteSpace($revRaw)) {
            $schDt = [datetime]::Parse($schRaw.Substring(0, [Math]::Min(16, $schRaw.Length)))
            $revDt = [datetime]::Parse($revRaw.Substring(0, [Math]::Min(16, $revRaw.Length)))
            $diff  = [int][Math]::Round(($revDt - $schDt).TotalMinutes)
            if ($diff -gt 0) { $minDelayed = $diff }
        }
    } catch {}

    [PSCustomObject]@{
        HomeAirport       = $HomeAirport
        Direction         = $Direction
        FlightNumber      = $Flight.number
        Airline           = if ($al)  { $al.name }          else { "" }
        AirlineIATA       = if ($al)  { $al.iata }          else { "" }
        AircraftType      = $Flight.aircraft.model
        AircraftReg       = $Flight.aircraft.reg
        DepAirportICAO    = $dep.airport.icao
        DepAirportIATA    = $dep.airport.iata
        DepAirportName    = $dep.airport.name
        DepScheduledLocal = $dep.scheduledTime.local
        DepScheduledUtc   = $dep.scheduledTime.utc
        DepRevisedLocal   = $dep.revisedTime.local
        DepRevisedUtc     = $dep.revisedTime.utc
        DepTerminal       = $dep.terminal
        DepGate           = $dep.gate
        ArrAirportICAO    = $arr.airport.icao
        ArrAirportIATA    = $arr.airport.iata
        ArrAirportName    = $arr.airport.name
        ArrScheduledLocal = $arr.scheduledTime.local
        ArrScheduledUtc   = $arr.scheduledTime.utc
        ArrRevisedLocal   = $arr.revisedTime.local
        ArrRevisedUtc     = $arr.revisedTime.utc
        ArrTerminal       = $arr.terminal
        ArrGate           = $arr.gate
        ArrBaggageBelt    = $arr.baggageBelt
        Status            = $Flight.status
        CodesharedWith    = if ($Flight.codeshared) { $Flight.codeshared.number } else { "" }
        LocalAirport      = if ($Direction -eq "Arrival")   { $arr.airport.icao } else { $dep.airport.icao }
        OtherAirportName  = if ($Direction -eq "Departure") { $arr.airport.name } else { $dep.airport.name }
        OtherAirport      = if ($Direction -eq "Departure") { $arr.airport.icao } else { $dep.airport.icao }
        EffectiveTimeLocal = if ($Direction -eq "Departure") {
                                if (-not [string]::IsNullOrWhiteSpace($dep.revisedTime.local))  { $dep.revisedTime.local }  else { $dep.scheduledTime.local }
                            } else {
                                if (-not [string]::IsNullOrWhiteSpace($arr.revisedTime.local))  { $arr.revisedTime.local }  else { $arr.scheduledTime.local }
                            }
        EffectiveTimeUtc  = if ($Direction -eq "Departure") {
                                if (-not [string]::IsNullOrWhiteSpace($dep.revisedTime.utc))    { $dep.revisedTime.utc }    else { $dep.scheduledTime.utc }
                            } else {
                                if (-not [string]::IsNullOrWhiteSpace($arr.revisedTime.utc))    { $arr.revisedTime.utc }    else { $arr.scheduledTime.utc }
                            }
        MinutesDelayed    = $minDelayed
    }
}

function ConvertTo-FlatRows {
    param(
        [PSObject]$ApiResponse,
        [string]$HomeAirport
    )

    $rows = [System.Collections.Generic.List[System.Management.Automation.PSObject]]::new()

    # No future-flight filter here -- AeroDataBox's .utc fields contain local time (mislabeled),
    # so comparing them against real UTC now incorrectly discards valid upcoming flights.
    # The API already enforces the window start we pass, so all returned flights are future flights.
    $depList = Get-ResponseArray $ApiResponse "departures"
    $arrList = Get-ResponseArray $ApiResponse "arrivals"
    Write-Diag "ConvertTo-FlatRows input" "$HomeAirport : $(@($depList).Count) dep, $(@($arrList).Count) arr passed in"

    foreach ($dep in $depList) {
        if ($script:DiagMode) {
            Write-Host "    [DIAG] RAW DEP: $(($dep | ConvertTo-Json -Depth 4 -Compress))" -ForegroundColor DarkMagenta
        }
        $flat = ConvertTo-FlatFlight -Flight $dep -HomeAirport $HomeAirport -Direction "Departure"
        if ([string]::IsNullOrWhiteSpace($flat.EffectiveTimeLocal) -and [string]::IsNullOrWhiteSpace($flat.FlightNumber) -and [string]::IsNullOrWhiteSpace($flat.OtherAirport)) {
            Write-Diag "SKIP-DEP" "$HomeAirport : blank flight dropped (no time/number/airport)"
            continue
        }
        $rows.Add($flat)
    }

    foreach ($arr in $arrList) {
        if ($script:DiagMode) {
            Write-Host "    [DIAG] RAW ARR: $(($arr | ConvertTo-Json -Depth 4 -Compress))" -ForegroundColor DarkMagenta
        }
        $flat = ConvertTo-FlatFlight -Flight $arr -HomeAirport $HomeAirport -Direction "Arrival"
        if ([string]::IsNullOrWhiteSpace($flat.EffectiveTimeLocal) -and [string]::IsNullOrWhiteSpace($flat.FlightNumber) -and [string]::IsNullOrWhiteSpace($flat.OtherAirport)) {
            Write-Diag "SKIP-ARR" "$HomeAirport : blank flight dropped (no time/number/airport)"
            continue
        }
        $rows.Add($flat)
    }

    Write-Diag "ConvertTo-FlatRows output" "$HomeAirport : $(@($rows).Count) total rows created (after skipping blanks)"

    return $rows
}

# -----------------------------------------------------------------
#  Excel export
# -----------------------------------------------------------------
#  Cell address helpers
# -----------------------------------------------------------------
function addr  { param([int]$R,[int]$C) [OfficeOpenXml.ExcelCellBase]::GetAddress($R,$C) }
function raddr { param([int]$R1,[int]$C1,[int]$R2,[int]$C2) [OfficeOpenXml.ExcelCellBase]::GetAddress($R1,$C1,$R2,$C2) }

# -----------------------------------------------------------------
#  Urgency helpers
# -----------------------------------------------------------------
function Get-UrgencyStyle {
    param([datetime]$FlightTime)
    $mins = ($FlightTime - [datetime]::UtcNow).TotalMinutes
    if ($mins -lt 0)  { return $null }
    if ($mins -le 15) { return @{ Color = "FF0000"; Bold = $true  } }
    if ($mins -le 30) { return @{ Color = "FF0000"; Bold = $false } }
    if ($mins -le 60) { return @{ Color = "C85A00"; Bold = $false } }
    return $null
}

function ConvertTo-EffectiveTime {
    # AeroDataBox .utc fields contain real UTC values ("2026-05-22 17:07Z").
    # Strip to 16 chars to remove the Z; parse as Unspecified so the raw value
    # matches [datetime]::UtcNow for correct MinutesUntil arithmetic.
    param([string]$TimeStr)
    if ([string]::IsNullOrWhiteSpace($TimeStr)) { return $null }
    $clean = $TimeStr.Substring(0, [Math]::Min(16, $TimeStr.Length)).TrimEnd('Z')
    try { return [datetime]::Parse($clean, $null, [System.Globalization.DateTimeStyles]::None) } catch {}
    try { return [datetime]$clean } catch {}
    return $null
}

# -----------------------------------------------------------------
#  Sheet writing helpers
# -----------------------------------------------------------------
function Write-SectionHeader {
    param($ws, [int]$Row, [int]$Cols, [string]$Title)
    $a = raddr $Row 1 $Row $Cols
    $ws.Cells[$a].Merge = $true
    $ws.Cells[$a].Value = $Title
    Set-ExcelRange -Worksheet $ws -Range $a -Bold -FontSize 11 `
        -FontColor White -BackgroundColor ([System.Drawing.Color]::FromArgb(31,73,125))
}

function Write-TableHeaders {
    param($ws, [int]$Row, [string[]]$Headers)
    for ($c = 0; $c -lt @($Headers).Count; $c++) {
        $a = addr $Row ($c + 1)
        $ws.Cells[$a].Value = $Headers[$c]
        Set-ExcelRange -Worksheet $ws -Range $a -Bold `
            -BackgroundColor ([System.Drawing.Color]::FromArgb(189,215,238))
        $ws.Cells[$a].Style.Border.Bottom.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
    }
}

function Write-NoFlightsRow {
    param($ws, [int]$Row, [int]$Cols, [string]$Message)
    $a = raddr $Row 1 $Row $Cols
    $ws.Cells[$a].Merge = $true
    $ws.Cells[$a].Value = $Message
    Set-ExcelRange -Worksheet $ws -Range $a -Italic -FontColor ([System.Drawing.Color]::Gray)
    $ws.Cells[$a].Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center
}

function Set-RowUrgency {
    param($ws, [int]$Row, [int]$Cols, [hashtable]$Style)
    if ($null -eq $Style) { return }
    $a   = raddr $Row 1 $Row $Cols
    $hex = $Style.Color
    $rgb = [System.Drawing.Color]::FromArgb(
               [Convert]::ToInt32($hex.Substring(0,2),16),
               [Convert]::ToInt32($hex.Substring(2,2),16),
               [Convert]::ToInt32($hex.Substring(4,2),16))
    Set-ExcelRange -Worksheet $ws -Range $a -FontColor $rgb
    if ($Style.Bold) { Set-ExcelRange -Worksheet $ws -Range $a -Bold }
}

function Write-FlightRow {
    # Writes one data row and applies urgency colouring.
    # Column order matches the user-defined rules file:
    #   1 EffectiveTimeLocal  2 OtherAirport  3 FlightNumber  4 Airline
    #   5 AircraftType        6 Status        7 MinutesUntil  8 MinutesDelayed
    param($ws, [int]$Row, [int]$Cols, $Flight)

    $effUtc  = ConvertTo-EffectiveTime $Flight.EffectiveTimeUtc
    $minUntil = if ($effUtc) { [int][Math]::Round(($effUtc - [datetime]::UtcNow).TotalMinutes) } else { "" }

    # Derive display time from UTC value so timezone conversion is always correct
    $timeDisplay = if ($effUtc) { $effUtc.ToString("h:mm tt") } else { $Flight.EffectiveTimeLocal }
    $ws.Cells[(addr $Row 1)].Value = $timeDisplay
    $ws.Cells[(addr $Row 2)].Value = $Flight.OtherAirport
    $ws.Cells[(addr $Row 3)].Value = $Flight.OtherAirportName
    $ws.Cells[(addr $Row 4)].Value = $Flight.FlightNumber
    $ws.Cells[(addr $Row 5)].Value = $Flight.Airline
    $ws.Cells[(addr $Row 6)].Value = $Flight.AircraftType
    $ws.Cells[(addr $Row 7)].Value = $Flight.Status
    $ws.Cells[(addr $Row 8)].Value = $minUntil
    $ws.Cells[(addr $Row 9)].Value = $Flight.MinutesDelayed

    if ($effUtc) {
        Set-RowUrgency -ws $ws -Row $Row -Cols $Cols -Style (Get-UrgencyStyle -FlightTime $effUtc)
    }
}

# -----------------------------------------------------------------
#  Excel export
# -----------------------------------------------------------------
function Export-ToExcel {
    param(
        [System.Collections.Generic.List[System.Management.Automation.PSObject]]$AllFlights,
        [string[]]$AirportList,
        [datetime]$FromTime,
        [datetime]$ToTime,
        [string]$OutPath
    )

    $stamp      = Get-Date -Format "yyyyMMdd_HHmmss"
    $xlFile     = Join-Path $OutPath "FlightData_$stamp.xlsx"
    $nowLocal       = [datetime]::Now
    $fromLocal      = $FromTime.ToLocalTime()
    $toLocal        = $ToTime.ToLocalTime()
    $runHeader      = "Run: $($nowLocal.ToString('MMM dd, yyyy  h:mm tt'))   |   Window: $($fromLocal.ToString('MMM dd  h:mm tt')) -> $($toLocal.ToString('MMM dd  h:mm tt'))   |   Airports: $($AirportList -join ', ')"

    Write-Host "`n[*] Exporting to Excel: $xlFile" -ForegroundColor Cyan

    # Column definitions (same set for both departures and arrivals)
    $flightHeaders = @("Effective Time","Other Airport","Other Airport Name","Flight #","Airline","Aircraft Type","Status","Min Until","Min Delayed")
    $sumHeaders    = @("Airport","Direction","Effective Time","Other Airport","Other Airport Name","Flight #","Airline","Aircraft Type","Status","Min Until","Min Delayed")
    $flightCols    = $flightHeaders.Count   # 9
    $sumCols       = $sumHeaders.Count      # 11

    # Delete FlightData*.xlsx files older than 6 hours
    $cutoffTime = [datetime]::UtcNow.AddHours(-6)
    Get-ChildItem -Path $OutPath -Filter "FlightData*.xlsx" -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTimeUtc -lt $cutoffTime } |
        ForEach-Object {
            Remove-Item $_.FullName -Force -ErrorAction SilentlyContinue
            Write-Host "    Removed old file: $($_.Name)" -ForegroundColor DarkGray
            Write-Log "Auto-deleted old output: $($_.Name)"
        }

    # Delete log files older than 7 days
    $logDir     = Join-Path (Split-Path $OutPath -Parent) "Logs"
    $logCutoff  = [datetime]::UtcNow.AddDays(-7)
    Get-ChildItem -Path $logDir -Filter "FlightData*.log" -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTimeUtc -lt $logCutoff } |
        ForEach-Object {
            Remove-Item $_.FullName -Force -ErrorAction SilentlyContinue
            Write-Log "Auto-deleted old log: $($_.Name)"
        }

    if (Test-Path $xlFile) { Remove-Item $xlFile -Force }
    $xl = Open-ExcelPackage -Path $xlFile -Create
    $blank = $xl.Workbook.Worksheets | Where-Object { $_.Name -eq "Sheet1" }
    if ($blank) { $xl.Workbook.Worksheets.Delete("Sheet1") }

    # ================================================================
    #  Per-airport sheets  (Departures + Arrivals, same 8 columns)
    # ================================================================
    foreach ($ap in $AirportList) {
        $apFlights = @($AllFlights | Where-Object { $_.HomeAirport -eq $ap })
        $deps      = @($apFlights  | Where-Object Direction -eq "Departure" | Sort-Object EffectiveTimeUtc)
        $arrs      = @($apFlights  | Where-Object Direction -eq "Arrival"   | Sort-Object EffectiveTimeUtc)

        $ws  = $xl.Workbook.Worksheets.Add($ap)
        $row = 1

        # -- Airport sheet header block (matches Summary style) --
        $apHdr = raddr $row 1 $row $flightCols
        $ws.Cells[$apHdr].Merge = $true
        $ws.Cells[$apHdr].Value = "Flight Data  --  $ap"
        Set-ExcelRange -Worksheet $ws -Range $apHdr -Bold -FontSize 13 `
            -FontColor White -BackgroundColor ([System.Drawing.Color]::FromArgb(31,73,125))
        $row++

        $apSub = raddr $row 1 $row $flightCols
        $ws.Cells[$apSub].Merge = $true
        $ws.Cells[$apSub].Value = $runHeader
        Set-ExcelRange -Worksheet $ws -Range $apSub -Italic -FontSize 9
        $row++

        $apKey = raddr $row 1 $row $flightCols
        $ws.Cells[$apKey].Merge = $true
        $ws.Cells[$apKey].Value = "Color key:   Orange = within 60 min     Red = within 30 min     Red + Bold = within 15 min"
        Set-ExcelRange -Worksheet $ws -Range $apKey -FontSize 9 -FontColor ([System.Drawing.Color]::DimGray)
        $row += 2

        # -- Departures --
        Write-SectionHeader -ws $ws -Row $row -Cols $flightCols -Title "DEPARTURES  --  $ap"
        $row++
        Write-TableHeaders  -ws $ws -Row $row -Headers $flightHeaders
        $row++

        if (@($deps).Count -eq 0) {
            Write-NoFlightsRow -ws $ws -Row $row -Cols $flightCols `
                -Message "No departures scheduled in the selected time window."
            $row++
        } else {
            foreach ($f in $deps) {
                Write-FlightRow -ws $ws -Row $row -Cols $flightCols -Flight $f
                $row++
            }
        }

        $row += 2   # gap between tables

        # -- Arrivals --
        Write-SectionHeader -ws $ws -Row $row -Cols $flightCols -Title "ARRIVALS  --  $ap"
        $row++
        Write-TableHeaders  -ws $ws -Row $row -Headers $flightHeaders
        $row++

        if (@($arrs).Count -eq 0) {
            Write-NoFlightsRow -ws $ws -Row $row -Cols $flightCols `
                -Message "No arrivals scheduled in the selected time window."
            $row++
        } else {
            foreach ($f in $arrs) {
                Write-FlightRow -ws $ws -Row $row -Cols $flightCols -Flight $f
                $row++
            }
        }

        if ($ws.Dimension) { $ws.Cells[$ws.Dimension.Address].AutoFitColumns(10, 45) }
        Write-Host "    $ap : $(@($deps).Count) departures, $(@($arrs).Count) arrivals -> tab '$ap'" -ForegroundColor Green
    }

    # ================================================================
    #  Summary sheet  (flights within 60 minutes, all airports)
    # ================================================================
    # cutoff handled per-item below using local time
    $urgentList = [System.Collections.Generic.List[PSObject]]::new()

    foreach ($f in $AllFlights) {
        $t = ConvertTo-EffectiveTime $f.EffectiveTimeUtc
        $nowUtc60 = [datetime]::UtcNow
        $cut60    = $nowUtc60.AddMinutes(60)
        if ($t -and $t -ge $nowUtc60 -and $t -le $cut60) {
            $urgentList.Add([PSCustomObject]@{
                Flight       = $f
                EffectiveUtc = $t
                MinutesAway  = [int][Math]::Round(($t - [datetime]::UtcNow).TotalMinutes)
            })
        }
    }
    $urgentSorted = @($urgentList | Sort-Object EffectiveUtc)

    $ws  = $xl.Workbook.Worksheets.Add("Summary")
    $row = 1

    # Report header
    $hdrRange = raddr $row 1 $row $sumCols
    $ws.Cells[$hdrRange].Merge = $true
    $ws.Cells[$hdrRange].Value = "Flight Data Report  --  $($nowLocal.ToString('MMM dd, yyyy  h:mm tt'))"
    Set-ExcelRange -Worksheet $ws -Range $hdrRange -Bold -FontSize 13 `
        -FontColor White -BackgroundColor ([System.Drawing.Color]::FromArgb(31,73,125))
    $row++

    $subRange = raddr $row 1 $row $sumCols
    $ws.Cells[$subRange].Merge = $true
    $ws.Cells[$subRange].Value = $runHeader
    Set-ExcelRange -Worksheet $ws -Range $subRange -Italic
    $row++

    $keyRange = raddr $row 1 $row $sumCols
    $ws.Cells[$keyRange].Merge = $true
    $ws.Cells[$keyRange].Value = "Color key:   Orange = within 60 min     Red = within 30 min     Red + Bold = within 15 min"
    Set-ExcelRange -Worksheet $ws -Range $keyRange -FontSize 9 -FontColor ([System.Drawing.Color]::DimGray)
    $row += 2

    Write-SectionHeader -ws $ws -Row $row -Cols $sumCols -Title "FLIGHTS WITHIN THE NEXT 60 MINUTES  --  All Airports"
    $row++
    Write-TableHeaders  -ws $ws -Row $row -Headers $sumHeaders
    $row++

    if (@($urgentSorted).Count -eq 0) {
        Write-NoFlightsRow -ws $ws -Row $row -Cols $sumCols `
            -Message "No flights scheduled within the next 60 minutes across all monitored airports."
    } else {
        foreach ($item in $urgentSorted) {
            $f = $item.Flight
            $ws.Cells[(addr $row 1)].Value = $f.HomeAirport
            $ws.Cells[(addr $row 2)].Value = $f.Direction
            $sumEffUtc      = ConvertTo-EffectiveTime $f.EffectiveTimeUtc
            $sumTimeDisplay = if ($sumEffUtc) { $sumEffUtc.ToString("h:mm tt") } else { $f.EffectiveTimeLocal }
            $ws.Cells[(addr $row 3)].Value = $sumTimeDisplay
            $ws.Cells[(addr $row 4)].Value = $f.OtherAirport
            $ws.Cells[(addr $row 5)].Value = $f.OtherAirportName
            $ws.Cells[(addr $row 6)].Value = $f.FlightNumber
            $ws.Cells[(addr $row 7)].Value = $f.Airline
            $ws.Cells[(addr $row 8)].Value = $f.AircraftType
            $ws.Cells[(addr $row 9)].Value = $f.Status
            $ws.Cells[(addr $row 10)].Value = $item.MinutesAway
            $ws.Cells[(addr $row 11)].Value = $f.MinutesDelayed
            Set-RowUrgency -ws $ws -Row $row -Cols $sumCols -Style (Get-UrgencyStyle -FlightTime $item.EffectiveUtc)
            $row++
        }
    }

    if ($ws.Dimension) { $ws.Cells[$ws.Dimension.Address].AutoFitColumns(10, 50) }
    $xl.Workbook.Worksheets.MoveToStart("Summary")
    $xl.Save()
    $xl.Dispose()

    Write-Host "    Summary: $(@($urgentSorted).Count) flights within 60 min" -ForegroundColor Green
    Write-Log "Excel workbook saved: $xlFile"

    # Auto-open the workbook
    Write-Host "    Opening workbook ..." -ForegroundColor DarkGray
    try { Invoke-Item $xlFile } catch { Write-Log "Could not auto-open file: $_" -Level WARN }

    return $xlFile
}

# -----------------------------------------------------------------
#  Main
# -----------------------------------------------------------------
function Main {

    # Ensure output / log directories exist
    $logDir = Join-Path (Split-Path $OutputPath -Parent) "Logs"
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
    New-Item -ItemType Directory -Path $logDir     -Force | Out-Null

    $script:LogFile = Join-Path $logDir "FlightData_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"

    Test-Prerequisites

    # -- Prompts --
    $lookAheadHours = Get-TimeSpanFromUser -CurrentHours $Hours
    $airportList    = Get-AirportsFromUser -CurrentAirports $Airports

    $nowUtc  = [datetime]::UtcNow
    $fromUtc = $nowUtc
    $toUtc   = $nowUtc.AddHours($lookAheadHours)

    Write-Host ""
    Write-Host "  Time window : $($fromUtc.ToLocalTime().ToString('MMM dd  h:mm tt')) -> $($toUtc.ToLocalTime().ToString('MMM dd  h:mm tt'))  ($lookAheadHours hrs)" -ForegroundColor White
    Write-Host "  Airports    : $($airportList -join ', ')" -ForegroundColor White
    Write-Host ""

    Write-Log "Starting. Window=${lookAheadHours}h, Airports=$($airportList -join ',')"

    # -- Collect --
    $allFlights = [System.Collections.Generic.List[System.Management.Automation.PSObject]]::new()

    foreach ($ap in $airportList) {
        Write-Host "[>] $ap" -ForegroundColor Cyan
        $response = Get-AirportFlights -IataCode $ap -FromUtc $fromUtc -ToUtc $toUtc

        if ($null -eq $response) {
            Write-Host "    WARNING: No response for $ap" -ForegroundColor Yellow
            Write-Log "No response for $ap" -Level WARN
            continue
        }

        $rows = ConvertTo-FlatRows -ApiResponse $response -HomeAirport $ap

        $rowCount = if ($rows) { @($rows).Count } else { 0 }
        $depCount = if ($rows) { @($rows | Where-Object Direction -eq "Departure").Count } else { 0 }
        $arrCount = if ($rows) { @($rows | Where-Object Direction -eq "Arrival").Count   } else { 0 }
        Write-Host "    Found $rowCount flights ($depCount dep / $arrCount arr)." -ForegroundColor White
        Write-Log "$ap : $rowCount flights retrieved ($depCount dep, $arrCount arr)."
        Write-Diag "Main collect" "$ap : $rowCount rows added to allFlights (dep=$depCount arr=$arrCount)"
        if ($rows) {
            foreach ($r in @($rows)) { $allFlights.Add($r) }
        }
    }

    # -- Export --
    if (@($allFlights).Count -eq 0) {
        Write-Host "`n  No future flights found in the selected window." -ForegroundColor Yellow
        Write-Log "No flights found -- no Excel file generated." -Level WARN
        return
    }

    $outFile = Export-ToExcel `
        -AllFlights  $allFlights `
        -AirportList $airportList `
        -FromTime    $fromUtc `
        -ToTime      $toUtc `
        -OutPath     $OutputPath

    Write-Host ""
    Write-Host "================================================" -ForegroundColor DarkCyan
    Write-Host "  Done!  $(@($allFlights).Count) flights across $(@($airportList).Count) airports." -ForegroundColor Green
    Write-Host "  File  : $outFile"                                -ForegroundColor Green
    Write-Host "  Log   : $($script:LogFile)"                      -ForegroundColor DarkGray
    Write-Host "================================================" -ForegroundColor DarkCyan
    Write-Host ""
}

# -----------------------------------------------------------------
Main
