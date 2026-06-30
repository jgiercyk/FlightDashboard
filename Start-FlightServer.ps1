#Requires -Version 5.1
<#
.SYNOPSIS
    Local web dashboard for real-time flight data.

.DESCRIPTION
    Starts an HTTP listener on localhost and serves a flight dashboard.
    The page shows departure and arrival tables per airport with urgency
    colour-coding, auto-refresh (configurable), and a manual Refresh button.

.PARAMETER Port
    TCP port to listen on (default: 8080).

.PARAMETER DefaultAirports
    Airport IATA codes pre-checked in the UI (default: GMU, GSP, GYH).

.PARAMETER DefaultHours
    Default look-ahead window shown in the UI (default: 12).

.EXAMPLE
    .\Start-FlightServer.ps1
    .\Start-FlightServer.ps1 -Port 9090 -DefaultHours 6
#>

[CmdletBinding()]
param(
    [int]$Port = 8080,
    [string[]]$DefaultAirports = @("GMU", "GSP", "GYH"),
    [int]$DefaultHours = 3
)

. $PSScriptRoot\Modules\FlightDashboard-Shared.ps1
. $PSScriptRoot\Modules\FlightServer-Api.ps1
. $PSScriptRoot\Modules\FlightServer-Data.ps1
. $PSScriptRoot\Modules\FlightServer-Fetch.ps1

Set-StrictMode -Off

# Promote params to script scope; config.json may override at startup
$CONFIG_FILE            = Join-Path $PSScriptRoot "config.json"
$script:DefaultAirports  = @($DefaultAirports)
$script:DefaultHours     = $DefaultHours
$script:TimeDisplay      = "local"   # "local" = airport local time  |  "utc" = UTC/Zulu
$script:FbnEnrichEnabled = $true     # false = skip FBN enrichment to conserve API units

if (Test-Path $CONFIG_FILE) {
    try {
        $saved = Get-Content $CONFIG_FILE -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($saved.defaultAirports -and @($saved.defaultAirports).Count -gt 0) {
            $script:DefaultAirports = @($saved.defaultAirports)
        }
        if ($saved.defaultHours) { $script:DefaultHours = [int]$saved.defaultHours }
        if ($saved.timeDisplay -in @("local","airport","utc")) { $script:TimeDisplay = $saved.timeDisplay }
        if ($null -ne $saved.fbnEnrich) { $script:FbnEnrichEnabled = [bool]$saved.fbnEnrich }
        Write-Host "  Config loaded: $($script:DefaultAirports -join ', ')  /  $($script:DefaultHours)h  /  time=$($script:TimeDisplay)  /  fbn=$($script:FbnEnrichEnabled)" -ForegroundColor DarkGray
    } catch {
        Write-Host "  WARNING: Could not read config.json -- using defaults." -ForegroundColor Yellow
    }
}

# -----------------------------------------------------------------
#  Configuration
# -----------------------------------------------------------------
$script:API_KEY  = $env:RAPIDAPI_KEY
if (-not $script:API_KEY) {
    Write-Host "ERROR: RAPIDAPI_KEY environment variable is not set." -ForegroundColor Red
    Write-Host "       Run: `$env:RAPIDAPI_KEY = 'your-rapidapi-key-here'" -ForegroundColor Yellow
    exit 1
}
$script:API_HOST     = "aerodatabox.p.rapidapi.com"
$script:API_BASE_URL = "https://aerodatabox.p.rapidapi.com"
# Shared rate-limit gate — used by both the main thread and the enrichment runspace.
# Monitor.Enter/Exit makes the check-and-stamp atomic so they can't both fire within
# the same 2 500 ms window.
$script:ApiThrottle         = [hashtable]::Synchronized(@{ LastCall = [datetime]::MinValue })
$script:FlightByNumberCache = [hashtable]::Synchronized(@{})  # thread-safe; shared with enrichment runspace
$script:QuotaExhausted      = [hashtable]::Synchronized(@{ Value = $false; Message = '' })  # set on HTTP 429 quota response
# Per-session and per-day API call counters -- thread-safe; shared with enrichment runspace.
# DailyDate resets at local midnight; AirportCalls/FbnCalls are cumulative for the server session.
$script:ApiStats = [hashtable]::Synchronized(@{
    AirportCalls = 0; FbnCalls = 0
    DailyDate    = [datetime]::Now.ToString("yyyy-MM-dd")
    DailyAirport = 0; DailyFbn = 0
    # Live quota data captured from RapidAPI response headers on every successful call
    UnitsLimit     = $null   # X-RateLimit-API-Units-Limit
    UnitsRemaining = $null   # X-RateLimit-API-Units-Remaining
    UnitsReset     = $null   # X-RateLimit-API-Units-Reset  (seconds until monthly reset)
    LastCallCost   = $null   # x-magicapi-billing  (units charged for the most recent call)
    LastHeaderTime = $null   # [datetime] when quota headers were last updated
})

# 5-minute server-side cache for airport schedule data; eliminates redundant API calls
# on rapid manual refreshes.  Key = requestId ("GMU,GSP_3"); value = {data; expires}
$script:ScheduleCache = @{}

# Background FBN enrichment state
$script:RawDataCache = $null   # set by /api/flights, read by /api/enrich
$script:EnrichState  = [hashtable]::Synchronized(@{ Status = 'idle'; RequestId = '' })
$script:EnrichPS     = $null
$script:EnrichHandle = $null
$script:EnrichRS     = $null

function Build-Html {
    $airportsJson    = '["' + ($script:DefaultAirports -join '","') + '"]'
    $upNextMinutes   = 60       # Up Next window; server Hours must be >= this
    $graceMinutes         = 30   # grace period for confirmed-Departed flights
    $graceMinutesInferred = 240  # grace period for ~Departed (inferred) — plane likely still at airport
    $html = $HTML_TEMPLATE.Replace("PLACEHOLDER_AIRPORTS",         $airportsJson)
    $html = $html.Replace("PLACEHOLDER_HOURS",            "$($script:DefaultHours)")
    $html = $html.Replace("PLACEHOLDER_TIMEDISPLAY",      $script:TimeDisplay)
    $html = $html.Replace("PLACEHOLDER_UPNEXT_MINUTES",   "$upNextMinutes")
    $html = $html.Replace("PLACEHOLDER_GRACE_MINUTES_INFERRED", "$graceMinutesInferred")
    $html = $html.Replace("PLACEHOLDER_GRACE_MINUTES",          "$graceMinutes")
    return $html
}

# -----------------------------------------------------------------
#  HTML dashboard
#  PLACEHOLDER_AIRPORTS and PLACEHOLDER_HOURS are replaced at startup.
# -----------------------------------------------------------------
$HTML_TEMPLATE = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Flight Dashboard</title>
<link rel="icon" type="image/svg+xml" href="/favicon.svg">
<style>
:root {
  --bg:       #0d1117;
  --panel:    #161b22;
  --border:   #30363d;
  --text:     #c9d1d9;
  --muted:    #8b949e;
  --accent:   #58a6ff;
  --dep-hdr:  #1a3a2a;
  --arr-hdr:  #1a2a3a;
  --red:      #f85149;
  --orange:   #d29922;
  --green:    #3fb950;
  --hdr-bg:   #21262d;
  --row-hover:#1c2128;
}
* { box-sizing: border-box; margin: 0; padding: 0; }
body { background: var(--bg); color: var(--text); font-family: 'Segoe UI', system-ui, sans-serif; font-size: 14px; }

/* ---- Top bar ---- */
.topbar {
  background: var(--panel);
  border-bottom: 1px solid var(--border);
  padding: 10px 20px;
  display: flex;
  align-items: center;
  gap: 14px;
  flex-wrap: wrap;
  position: sticky;
  top: 0;
  z-index: 100;
}
.topbar-title { font-size: 17px; font-weight: 700; color: var(--accent); white-space: nowrap; }
.topbar-title small { color: var(--muted); font-weight: 400; font-size: 12px; margin-left: 6px; }

.airport-group { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
.airport-group > label { font-size: 12px; color: var(--muted); }
.ap-check { display: flex; align-items: center; gap: 4px; cursor: pointer; }
.ap-check input { accent-color: var(--accent); cursor: pointer; }
.ap-check span { font-size: 13px; font-weight: 600; letter-spacing: .5px; }

#extraAirports {
  background: var(--bg); border: 1px solid var(--border); color: var(--text);
  border-radius: 6px; padding: 4px 8px; font-size: 12px; width: 130px;
}
#extraAirports:focus { outline: none; border-color: var(--accent); }
#extraAirports::placeholder { color: var(--muted); }

select {
  background: var(--bg); border: 1px solid var(--border); color: var(--text);
  border-radius: 6px; padding: 4px 8px; font-size: 13px; cursor: pointer;
}
select:focus { outline: none; border-color: var(--accent); }

.divider { width: 1px; height: 24px; background: var(--border); flex-shrink: 0; }

.auto-group { display: flex; align-items: center; gap: 6px; font-size: 12px; color: var(--muted); }
.auto-group input[type=checkbox] { accent-color: var(--green); cursor: pointer; }
.auto-group label { cursor: pointer; }

#refreshBtn {
  background: var(--accent); color: #0d1117; border: none;
  border-radius: 6px; padding: 6px 14px; font-size: 13px; font-weight: 600;
  cursor: pointer; white-space: nowrap;
}

/* ---- Dual clock ---- */
.clock-group {
  display: flex; flex-direction: column; align-items: flex-end; gap: 1px;
  margin-left: auto; flex-shrink: 0;
}
.clock-row { display: flex; align-items: baseline; gap: 5px; }
.clock-lbl { font-size: 9px; font-weight: 700; text-transform: uppercase; letter-spacing: .8px; color: var(--muted); width: 28px; text-align: right; }
.clock-val { font-family: 'Cascadia Mono', Consolas, monospace; font-size: 13px; font-variant-numeric: tabular-nums; }
.clock-utc-val   { color: var(--accent); }
.clock-local-val { color: var(--text); }
#refreshBtn:hover:not(:disabled) { opacity: .85; }
#refreshBtn:disabled { opacity: .5; cursor: default; }

/* ---- Status bar ---- */
.statusbar {
  background: var(--panel); border-bottom: 1px solid var(--border);
  padding: 5px 20px; display: flex; align-items: center; gap: 10px;
  font-size: 12px; color: var(--muted);
}
.dot { display: inline-block; width: 7px; height: 7px; border-radius: 50%; background: var(--muted); }
.dot.live { background: var(--green); box-shadow: 0 0 5px var(--green); animation: pulse 2s infinite; }
@keyframes pulse { 0%,100%{opacity:1} 50%{opacity:.4} }
#statusText { flex: 1; }

/* ---- API stats link (topbar) ---- */
#apiStatsBtn {
  background: none; border: 1px solid var(--border); color: var(--muted);
  border-radius: 6px; padding: 5px 12px; font-size: 12px; cursor: pointer; white-space: nowrap;
  transition: border-color .15s, color .15s;
}
#apiStatsBtn:hover              { border-color: var(--accent); color: var(--accent); }
#apiStatsBtn.quota-warn         { border-color: var(--orange); color: var(--orange); }
#apiStatsBtn.quota-dead         { border-color: var(--red);    color: var(--red); }

/* ---- API stats modal ---- */
#statsModal .modal-box { max-width: 420px; }
.stats-grid {
  display: grid; grid-template-columns: 1fr auto;
  gap: 6px 16px; font-size: 13px; margin: 12px 0;
}
.stats-grid .sg-label { color: var(--muted); }
.stats-grid .sg-value { text-align: right; font-variant-numeric: tabular-nums; font-family: 'Cascadia Mono', Consolas, monospace; }
.stats-bar-wrap { margin: 14px 0 4px; }
.stats-bar-bg   { height: 8px; background: var(--border); border-radius: 4px; overflow: hidden; }
.stats-bar-fill { height: 100%; border-radius: 4px; background: var(--green); transition: width .4s, background .4s; }
.stats-bar-fill.warn { background: var(--orange); }
.stats-bar-fill.dead { background: var(--red); }
.stats-divider  { border: none; border-top: 1px solid var(--border); margin: 14px 0; }

/* ---- Error banner ---- */
#errorBanner {
  display: none; background: #3a1a1a; border-bottom: 1px solid var(--red);
  color: var(--red); padding: 8px 20px; font-size: 13px;
}
#errorBanner.show { display: block; }

/* ---- Tabs ---- */
.tabs {
  display: flex; gap: 4px; padding: 10px 20px 0;
  border-bottom: 1px solid var(--border); background: var(--bg);
}
.tab-btn {
  background: none; border: 1px solid transparent; border-bottom: none;
  color: var(--muted); padding: 6px 14px; border-radius: 6px 6px 0 0;
  cursor: pointer; font-size: 13px; font-weight: 500; position: relative; bottom: -1px;
}
.tab-btn:hover { color: var(--text); background: var(--panel); }
.tab-btn.active { color: var(--text); background: var(--bg); border-color: var(--border); border-bottom-color: var(--bg); }
.badge {
  display: inline-block; background: var(--hdr-bg); border-radius: 10px;
  padding: 1px 6px; font-size: 11px; margin-left: 4px; color: var(--muted);
}
.tab-btn.active .badge { background: var(--accent); color: #0d1117; }

/* ---- Content ---- */
.content { padding: 20px; }
.tab-panel { display: none; }
.tab-panel.active { display: block; }

/* ---- Section headers ---- */
.sec-hdr {
  display: flex; align-items: center; gap: 8px; padding: 9px 14px;
  border-radius: 6px 6px 0 0; font-size: 11px; font-weight: 700;
  letter-spacing: 1px; text-transform: uppercase; color: #fff; margin-top: 16px;
}
.sec-hdr:first-of-type { margin-top: 0; }
.sec-hdr.dep { background: var(--dep-hdr); border: 1px solid #2a5a3a; border-bottom: none; }
.sec-hdr.arr { background: var(--arr-hdr); border: 1px solid #2a3a5a; border-bottom: none; }
.sec-hdr.urg { background: #2a1a0a; border: 1px solid #5a3a1a; border-bottom: none; }
.sec-hdr .cnt { opacity: .7; font-weight: 400; }
.sec-hdr.collapsible { cursor: pointer; user-select: none; }
.sec-hdr.collapsible::before { content: '[-] '; font-family: monospace; font-weight: normal; opacity: .8; }
.sec-hdr.collapsible.collapsed::before { content: '[+] '; }

/* ---- Tables ---- */
.ft {
  width: 100%; border-collapse: collapse;
  border: 1px solid var(--border); border-radius: 0 0 6px 6px;
  overflow: hidden; margin-bottom: 0;
}
.ft thead th {
  background: var(--hdr-bg); color: var(--muted); font-size: 11px;
  font-weight: 600; letter-spacing: .4px; text-transform: uppercase;
  padding: 7px 12px; text-align: left; border-bottom: 1px solid var(--border);
  white-space: nowrap;
}
.ft tbody td {
  padding: 7px 12px; border-bottom: 1px solid var(--border);
  font-family: 'Cascadia Mono', 'Consolas', monospace; font-size: 13px;
  white-space: nowrap; vertical-align: middle;
}
.ft tbody tr:last-child td { border-bottom: none; }
.ft tbody tr:hover { background: var(--row-hover); }

.no-data td {
  text-align: center; color: var(--muted); font-style: italic;
  font-family: 'Segoe UI', sans-serif; padding: 18px;
}

/* ---- Urgency (row-level; status badge cell excluded via .status-cell) ---- */
tr.u15 td:not(.status-cell) { color: var(--red) !important; font-weight: 700 !important; }
tr.u30 td:not(.status-cell) { color: var(--red) !important; }
tr.u60 td:not(.status-cell) { color: var(--orange) !important; }
tr.grace-ext td:not(.status-cell) { color: var(--orange) !important; opacity: 1; }
tr.past td                   { color: var(--muted) !important; opacity: .55; }
tr.lingering td              { color: #fff !important; opacity: 1; }
tr.diverted-row              { background: rgba(227,121,28,.07) !important; }
tr.completed td              { color: var(--muted) !important; opacity: .55; }
tr.cancelled-row td:not(.status-cell) { color: var(--muted) !important; opacity: .6; }

/* ---- Checkbox / dismiss / lingering controls ---- */
.check-cell { width: 28px; text-align: center; }
.check-cell input[type=checkbox] { cursor: pointer; accent-color: var(--accent); width: 14px; height: 14px; }
.dismiss-btn { background: none; border: 1px solid var(--border); border-radius: 4px; color: var(--muted); cursor: pointer; font-size: 11px; line-height: 1.4; padding: 1px 6px; }
.dismiss-btn:hover { color: var(--red); border-color: var(--red); }
.sec-hdr.lingering { background: #1a1a2a; border: 1px solid #3a3a5a; border-bottom: none; }

/* ---- Muted (terminal / gate columns) ---- */
.muted { color: var(--muted); }

/* ---- Legend bar ---- */
.legend-bar {
  background: var(--panel); border-bottom: 1px solid var(--border);
  padding: 5px 20px; display: flex; align-items: center; gap: 18px; font-size: 12px;
}
.leg-label { color: var(--muted); font-weight: 700; text-transform: uppercase; letter-spacing: .5px; font-size: 11px; }
.leg-60 { color: var(--orange); }
.leg-30 { color: var(--red); }
.leg-15 { color: var(--red); font-weight: 700; }

/* ---- Status badges ---- */
.sb {
  display: inline-block; padding: 2px 8px; border-radius: 10px;
  font-size: 11px; font-weight: 600; font-family: 'Segoe UI', sans-serif;
  white-space: nowrap;
}
.sb-EnRoute      { background:#1f4a1f; color:#3fb950; }
.sb-Boarding     { background:#1a3a5a; color:#58a6ff; }
.sb-Departed     { background:#2a2a1a; color:#e3b341; }
.sb-Arrived      { background:#1f2a1f; color:#7ee787; }
.sb-Delayed      { background:#3a1a1a; color:#f85149; }
.sb-Cancelled    { background:#3a1a1a; color:#f85149; }
.sb-Diverted     { background:#3a2200; color:#e3791c; }
.sb-RTG          { background:#3a1a3a; color:#d29ef0; }
.sb-Scheduled    { background:#1f1f2a; color:var(--muted); }
.sb-Unknown      { background:var(--hdr-bg); color:var(--muted); }
.sb-GateClosed   { background:#3a2a1a; color:#e3b341; }
.sb-Departing    { background:#2a2a1a; color:#e3b341; }
.sb-Landing      { background:#1a3a5a; color:#58a6ff; }
.sb-inferred     { opacity:.6; font-style:italic; }

/* ---- Airport chip ---- */
.ap-chip {
  display: inline-block; background: var(--hdr-bg); border: 1px solid var(--border);
  border-radius: 4px; padding: 1px 7px; font-size: 12px; font-weight: 700;
  letter-spacing: .5px; color: var(--accent);
}

/* ---- Misc ---- */
.delay-pos { color: var(--red); font-weight: 600; }
.ap-divider { margin-top: 28px; padding-top: 18px; border-top: 1px solid var(--border); font-size: 15px; font-weight: 700; color: var(--accent); margin-bottom: 8px; }

/* ---- Up Next filters ---- */
.upnext-filters {
  display: flex; align-items: center; gap: 20px; flex-wrap: wrap;
  padding: 0 0 14px 0; font-size: 13px;
}
.filter-group { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
.filter-label { color: var(--muted); font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: .5px; white-space: nowrap; }
.upnext-filters label { display: flex; align-items: center; gap: 4px; cursor: pointer; }
.upnext-filters input[type=radio]     { accent-color: var(--accent); cursor: pointer; }
.upnext-filters input[type=checkbox]  { accent-color: var(--accent); cursor: pointer; }

/* ---- Per-tab search ---- */
.tab-search-bar {
  display: flex; align-items: center; gap: 10px; padding: 0 0 12px 0;
}
.tab-search-input {
  background: var(--hdr-bg); border: 1px solid var(--border); border-radius: 6px;
  color: var(--text); font-size: 13px; padding: 5px 10px; width: 240px; outline: none;
  transition: border-color .15s;
}
.tab-search-input:focus { border-color: var(--accent); }
.tab-search-input::placeholder { color: var(--muted); }
.tab-search-clear {
  background: none; border: none; color: var(--muted); cursor: pointer; font-size: 16px;
  line-height: 1; padding: 0 4px; display: none;
}
.tab-search-clear.show { display: inline; }
.tab-search-clear:hover { color: var(--text); }

/* ---- Loading spinner ---- */
#loadOverlay {
  display: none; position: fixed; inset: 0;
  background: rgba(13,17,23,.65); z-index: 200;
  align-items: center; justify-content: center; flex-direction: column; gap: 14px;
}
#loadOverlay.show { display: flex; }
.spinner { width: 36px; height: 36px; border: 3px solid var(--border); border-top-color: var(--accent); border-radius: 50%; animation: spin .8s linear infinite; }
@keyframes spin { to { transform: rotate(360deg); } }
.load-msg { font-size: 13px; color: var(--text); }

/* ---- Enriching indicator ---- */
#enrichDot { display:inline-block; width:7px; height:7px; border-radius:50%; background:var(--accent);
             margin-left:6px; animation:pulse 1.2s infinite; vertical-align:middle; }
#enrichDot.hidden { display:none; }

/* ---- Clickable flight number ---- */
.flight-num-link { color: var(--accent); cursor: pointer; }
.flight-num-link:hover { text-decoration: underline; }

/* ---- Flight lookup ---- */
#flightLookupForm { display: flex; align-items: center; gap: 6px; border-left: 1px solid var(--border); padding-left: 14px; margin-left: 4px; }
#flightLookupForm .lookup-label { font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: .6px; color: var(--muted); white-space: nowrap; }
#flightLookupInputWrap { display: flex; align-items: center; background: var(--hdr-bg); border: 1px solid var(--accent); border-radius: 6px; padding: 0 8px; gap: 5px; transition: box-shadow .15s; }
#flightLookupInputWrap:focus-within { box-shadow: 0 0 0 2px #58a6ff44; }
#flightLookupInputWrap .lookup-icon { color: var(--accent); font-size: 14px; user-select: none; }
#flightLookupInput { background: transparent; border: none; color: var(--text); font-size: 13px; padding: 6px 0; width: 130px; outline: none; text-transform: uppercase; letter-spacing: .5px; }
#flightLookupInput::placeholder { color: var(--muted); letter-spacing: 0; text-transform: none; }
#flightLookupBtn { background: var(--accent); color: #0d1117; border: none; border-radius: 6px; padding: 6px 14px; font-size: 13px; font-weight: 600; cursor: pointer; white-space: nowrap; }
#flightLookupBtn:hover { opacity: .85; }

/* ---- Flight detail modal ---- */
.fm-box { background: var(--panel); border: 1px solid var(--border); border-radius: 10px; padding: 24px 28px; width: min(580px, 94vw); max-height: 82vh; overflow-y: auto; position: relative; box-shadow: 0 8px 32px #000a; }
.fm-close { position: absolute; top: 12px; right: 16px; background: none; border: none; color: var(--muted); cursor: pointer; font-size: 22px; line-height: 1; }
.fm-close:hover { color: var(--text); }
.fm-title { font-size: 22px; font-weight: 700; color: var(--text); margin-bottom: 2px; }
.fm-airline { font-size: 13px; color: var(--muted); margin-bottom: 6px; }
.fm-status-row { margin-bottom: 16px; }
.fm-leg { border: 1px solid var(--border); border-radius: 8px; padding: 14px 16px; margin-bottom: 12px; background: var(--hdr-bg); }
.fm-leg:last-child { margin-bottom: 0; }
.fm-route { display: flex; align-items: center; gap: 12px; margin-bottom: 12px; flex-wrap: wrap; }
.fm-ap-code { font-size: 18px; font-weight: 700; color: var(--accent); }
.fm-ap-name { font-size: 11px; color: var(--muted); max-width: 160px; }
.fm-arrow { color: var(--muted); font-size: 18px; }
.fm-row { display: flex; justify-content: space-between; align-items: center; padding: 5px 0; border-bottom: 1px solid #21262d; font-size: 13px; }
.fm-row:last-child { border-bottom: none; }
.fm-lbl { color: var(--muted); font-size: 11px; font-weight: 600; text-transform: uppercase; letter-spacing: .4px; }
.fm-val { color: var(--text); }
.fm-note { color: var(--muted); font-size: 11px; margin-left: 6px; }
.fm-loading { text-align: center; color: var(--muted); padding: 32px 0; font-size: 14px; }
.fm-error   { color: var(--red); text-align: center; padding: 20px 0; }

.fm-hints   { margin-top: 4px; border-top: 1px solid var(--border); padding-top: 14px; }
.fm-hints-label { font-size: 11px; color: var(--muted); text-transform: uppercase; letter-spacing: .4px; margin-bottom: 10px; }
.fm-hint-row { display: flex; align-items: center; gap: 10px; margin-bottom: 7px; }
.fm-hint-btn { background: var(--panel); border: 1px solid var(--border); color: var(--accent); border-radius: 4px; padding: 3px 10px; font-size: 13px; font-family: inherit; font-weight: 600; cursor: pointer; letter-spacing: .5px; }
.fm-hint-btn:hover { border-color: var(--accent); background: rgba(88,166,255,.08); }
.fm-hint-reason { font-size: 11px; color: var(--muted); }

/* ---- Settings button ---- */
#settingsBtn {
  background: var(--panel); border: 1px solid var(--border); color: var(--muted);
  border-radius: 6px; padding: 6px 12px; font-size: 13px; cursor: pointer; white-space: nowrap;
}
#settingsBtn:hover { border-color: var(--accent); color: var(--text); }
#resetBtn {
  background: none; border: 1px solid var(--border); color: var(--muted);
  border-radius: 6px; padding: 5px 12px; font-size: 12px; cursor: pointer; white-space: nowrap;
}
#resetBtn:hover { border-color: var(--orange); color: var(--orange); }

/* ---- Modal overlay ---- */
.modal-overlay {
  display: none; position: fixed; inset: 0; background: rgba(0,0,0,.65);
  z-index: 300; align-items: center; justify-content: center;
}
.modal-overlay.show { display: flex; }
.modal-box {
  background: var(--panel); border: 1px solid var(--border);
  border-radius: 10px; padding: 24px; min-width: 340px; max-width: 460px;
  box-shadow: 0 8px 32px #000a;
}
.modal-title { font-size: 16px; font-weight: 700; color: var(--text); margin-bottom: 18px; }
.modal-section { margin-bottom: 16px; }
.modal-label { font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: .5px; color: var(--muted); margin-bottom: 8px; }
.chip-row { display: flex; flex-wrap: wrap; gap: 8px; min-height: 34px; align-items: center; }
.ap-chip-rm {
  display: inline-flex; align-items: center; gap: 5px;
  background: var(--hdr-bg); border: 1px solid var(--border);
  border-radius: 20px; padding: 3px 8px 3px 12px; font-size: 13px; font-weight: 700;
  letter-spacing: .5px; color: var(--accent);
}
.ap-chip-rm button {
  background: none; border: none; color: var(--muted); cursor: pointer;
  font-size: 15px; padding: 0; line-height: 1;
}
.ap-chip-rm button:hover { color: var(--red); }
.modal-add-row { display: flex; gap: 8px; margin-top: 6px; }
.modal-add-row input {
  flex: 1; background: var(--bg); border: 1px solid var(--border); color: var(--text);
  border-radius: 6px; padding: 6px 10px; font-size: 13px; text-transform: uppercase;
  font-family: 'Cascadia Mono', Consolas, monospace; letter-spacing: 1px;
}
.modal-add-row input:focus { outline: none; border-color: var(--accent); }
.btn-add {
  background: none; border: 1px solid var(--border); color: var(--accent);
  border-radius: 6px; padding: 6px 12px; font-size: 13px; cursor: pointer; white-space: nowrap;
}
.btn-add:hover { border-color: var(--accent); background: var(--hdr-bg); }
.modal-footer {
  display: flex; gap: 10px; justify-content: flex-end;
  margin-top: 22px; padding-top: 16px; border-top: 1px solid var(--border);
}
.btn-primary {
  background: var(--accent); color: #0d1117; border: none;
  border-radius: 6px; padding: 7px 18px; font-size: 13px; font-weight: 600; cursor: pointer;
}
.btn-primary:hover { opacity: .85; }
.btn-secondary {
  background: none; border: 1px solid var(--border); color: var(--muted);
  border-radius: 6px; padding: 7px 16px; font-size: 13px; cursor: pointer;
}
.btn-secondary:hover { border-color: var(--text); color: var(--text); }
</style>
</head>
<body>

<div id="loadOverlay"><div class="spinner"></div><div class="load-msg" id="loadMsg">Fetching flight schedule...</div></div>
<div id="errorBanner"></div>

<!-- Top bar -->
<div class="topbar">
  <div class="topbar-title">Flight Dashboard <small>AeroDataBox</small></div>

  <div class="airport-group">
    <label>Airports:</label>
    <div id="apChecks"></div>
    <input type="text" id="extraAirports" placeholder="CLT, ORD …" title="Extra IATA codes (comma-separated)">
  </div>

  <div class="divider"></div>

  <select id="hoursSelect" title="Look-ahead window">
    <option value="3">3 h</option>
    <option value="6">6 h</option>
    <option value="12">12 h</option>
    <option value="24">24 h</option>
    <option value="48">48 h</option>
    <option value="72">72 h</option>
  </select>

  <div class="divider"></div>

  <div class="auto-group">
    <input type="checkbox" id="autoOn">
    <label for="autoOn">Auto every</label>
    <select id="autoInterval">
      <option value="60">1 min</option>
      <option value="120">2 min</option>
      <option value="300">5 min</option>
      <option value="600">10 min</option>
      <option value="1800" selected>30 min</option>
    </select>
  </div>

  <div class="clock-group">
    <div class="clock-row"><span class="clock-lbl">UTC</span><span class="clock-val clock-utc-val" id="clock-utc">--:--:--</span></div>
    <div class="clock-row"><span class="clock-lbl" id="clock-tz-lbl">LCL</span><span class="clock-val clock-local-val" id="clock-local">--:--:--</span></div>
  </div>
  <div id="flightLookupForm">
    <span class="lookup-label">Flight Lookup</span>
    <div id="flightLookupInputWrap">
      <span class="lookup-icon">&#9992;</span>
      <input id="flightLookupInput" type="text" placeholder="e.g. AA5801" maxlength="8"
             onkeydown="if(event.key==='Enter')lookupFlight()" />
    </div>
    <button id="flightLookupBtn" onclick="lookupFlight()">Look up</button>
  </div>
  <button id="apiStatsBtn" onclick="openStatsModal()" title="API unit quota">API Stats</button>
  <button id="resetBtn" onclick="resetToDefaults()" title="Clear extra airports and reset to defaults">Reset</button>
  <button id="settingsBtn" onclick="openSettings()">Settings</button>
  <button id="refreshBtn" onclick="doRefresh()">Refresh</button>
</div>

<!-- Status bar -->
<div class="statusbar">
  <span class="dot" id="dot"></span>
  <span id="statusText">Initializing...</span>
  <span id="enrichDot" class="hidden" title="Enriching flight details..."></span>
  <span id="countdown" style="margin-left:auto"></span>
</div>

<!-- Legend bar -->
<div class="legend-bar">
  <span class="leg-label">Color key:</span>
  <span class="leg-60">Within 60 min</span>
  <span class="leg-30">Within 30 min</span>
  <span class="leg-15">Within 15 min (bold)</span>
</div>

<!-- Tabs -->
<div class="tabs" id="tabBar"></div>
<div class="content" id="tabContent"></div>

<script>
// ---- Config injected by server ----
const CFG = { airports: PLACEHOLDER_AIRPORTS, hours: PLACEHOLDER_HOURS, timeDisplay: 'PLACEHOLDER_TIMEDISPLAY', upNextMinutes: PLACEHOLDER_UPNEXT_MINUTES, graceMinutes: PLACEHOLDER_GRACE_MINUTES, graceMinutesInferred: PLACEHOLDER_GRACE_MINUTES_INFERRED };

// ---- State ----
let fetching = false, autoTimer = null, cdownTimer = null, nextAt = null, lastData = null;
let _fetchGen = 0;

// Persist dismissed/completed across data refreshes and page reloads.
// Keys are namespaced by the LOCAL calendar date so UTC midnight rollover
// never causes yesterday's completions to bleed into today's session.
const _today = (() => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0'); })();
function _loadSet(name) {
  try { return new Set(JSON.parse(localStorage.getItem('fd_' + name + '_' + _today) || '[]')); } catch { return new Set(); }
}
function _saveSet(name, s) {
  try {
    localStorage.setItem('fd_' + name + '_' + _today, JSON.stringify([...s]));
    for (const k of Object.keys(localStorage)) {
      if (k.startsWith('fd_') && !k.endsWith(_today)) localStorage.removeItem(k);
    }
  } catch {}
}
const completed  = _loadSet('completed');
let hideCompleted = false;
// Include the UTC-date portion of sortKey so recurring daily flights (same number,
// same airport, different day) get distinct keys and don't inherit prior state.
function completeKey(f) { return (f.flightNumber||'') + '|' + (f.homeAirport||'') + '|' + (f.direction||'') + '|' + (f.sortKey||'').substring(0,10); }

// ---- Boot ----
document.addEventListener('DOMContentLoaded', () => {
  buildChecks();
  document.getElementById('hoursSelect').value = String(CFG.hours);
  ['autoOn','autoInterval'].forEach(id => document.getElementById(id).addEventListener('change', armAuto));
  fetch('/api/stats').then(r => r.json()).then(updateApiStats).catch(() => {});
  doRefresh();
});

function buildChecks() {
  const c = document.getElementById('apChecks');
  CFG.airports.forEach(ap => {
    const lbl = document.createElement('label');
    lbl.className = 'ap-check';
    lbl.innerHTML = `<input type="checkbox" value="${ap}" checked><span>${ap}</span>`;
    c.appendChild(lbl);
  });
}

function selectedAirports() {
  const checked = [...document.querySelectorAll('#apChecks input:checked')].map(x => x.value);
  const extra   = document.getElementById('extraAirports').value
    .split(',').map(s => s.trim().toUpperCase().replace(/[^A-Z]/g, '')).filter(s => /^[A-Z]{3}$/.test(s));
  return [...new Set([...checked, ...extra])];
}

// ---- Fetch ----
let enrichTimer = null;

function setEnriching(on) {
  document.getElementById('enrichDot').classList.toggle('hidden', !on);
  if (!on) { const b = document.getElementById('enhanceBtn'); if (b) { b.disabled = false; b.textContent = 'Update Status'; } }
}

function fetchEnrich() {
  if (enrichTimer) { clearTimeout(enrichTimer); enrichTimer = null; }
  const myGen = _fetchGen;
  const attempt = () => {
    if (_fetchGen !== myGen) return;
    fetch('/api/enrich')
      .then(r => r.json())
      .then(d => {
        if (_fetchGen !== myGen) return;
        if (d.pending) { enrichTimer = setTimeout(attempt, 3000); return; }
        if (d.error || !d.departures) { setEnriching(false); return; }
        lastData = d;
        render(d);
        setEnriching(false);
        setStatus('live', `Updated ${new Date().toLocaleTimeString()} - ${d.totalFlights} flights - ${d.hours}h window`);
      })
      .catch(() => { if (_fetchGen === myGen) enrichTimer = setTimeout(attempt, 5000); });
  };
  enrichTimer = setTimeout(attempt, 2000);
}

function doTargetedEnrich() {
  if (!lastData) return;
  const dirInput = document.querySelector('input[name="upnext-dir"]:checked');
  const dirVal   = dirInput ? dirInput.value : 'Both';
  const apInputs = [...document.querySelectorAll('.upnext-ap-filter')];
  const selAps   = apInputs.length ? apInputs.filter(x => x.checked).map(x => x.value) : null;
  const si       = document.querySelector('#tab-upnext .tab-search-input');
  const q        = (si ? si.value : '').toLowerCase().trim();

  let all = [...(lastData.departures||[]), ...(lastData.arrivals||[])];
  if (dirVal === 'Departure') all = all.filter(f => f.direction === 'Departure');
  else if (dirVal === 'Arrival') all = all.filter(f => f.direction === 'Arrival');
  if (selAps) all = all.filter(f => selAps.includes(f.homeAirport));
  if (q) all = all.filter(f =>
    [f.flightNumber, f.airline, f.otherAirport, f.otherAirportName, f.homeAirport]
      .join(' ').toLowerCase().includes(q));

  const upcoming = all.filter(f => { const m = liveMins(f); return m !== null && m >= 0 && m <= CFG.upNextMinutes; });
  const numbers  = [...new Set(upcoming.filter(f => f.flightNumber && !completed.has(completeKey(f))).map(f => f.flightNumber))];

  const btn = document.getElementById('enhanceBtn');
  if (!numbers.length) {
    if (btn) { const orig = btn.textContent; btn.textContent = 'Nothing to update'; setTimeout(() => { btn.textContent = orig; }, 2000); }
    return;
  }
  if (btn) { btn.disabled = true; btn.textContent = `Enhancing ${numbers.length}…`; }

  fetch('/api/enrich-targeted', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ numbers }) })
    .then(r => r.json())
    .then(d => {
      if (d.error) throw new Error(d.error);
      setEnriching(true);
      fetchEnrich();
    })
    .catch(e => {
      showErr('Update Status error: ' + e.message);
      if (btn) { btn.disabled = false; btn.textContent = 'Update Status'; }
    });
}

function resetToDefaults() {
  document.getElementById('extraAirports').value = '';
  [...document.querySelectorAll('#apChecks input')].forEach(cb => { cb.checked = true; });
  document.getElementById('hoursSelect').value = CFG.hours;
  doRefresh();
}

async function doRefresh() {
  if (fetching) return;
  ++_fetchGen;
  if (enrichTimer) { clearTimeout(enrichTimer); enrichTimer = null; }
  fetching = true;
  const airports = selectedAirports();
  if (!airports.length) { showErr('Select at least one airport.'); fetching = false; return; }

  const hours = parseInt(document.getElementById('hoursSelect').value);
  document.getElementById('loadMsg').textContent = 'Fetching flight schedule…';
  setLoading(true);
  setEnriching(false);
  clearErr();
  document.getElementById('refreshBtn').disabled = true;

  try {
    const r = await fetch(`/api/flights?airports=${airports.join(',')}&hours=${hours}`);
    if (!r.ok) throw new Error(`HTTP ${r.status}: ${r.statusText}`);
    const data = await r.json();
    if (data.error) throw new Error(data.error);
    lastData = data;
    render(data);
    fetch('/api/stats').then(r => r.json()).then(updateApiStats).catch(() => {});
    if (data.enriched === false) {
      setStatus('live', `Updated ${new Date().toLocaleTimeString()} - ${data.totalFlights} flights - ${hours}h window`);
      setEnriching(true);
      fetchEnrich();
    } else {
      setStatus('live', `Updated ${new Date().toLocaleTimeString()} - ${data.totalFlights} flights - ${hours}h window`);
    }
    clearErr();
  } catch(e) {
    showErr('Fetch failed: ' + e.message);
    setStatus('', 'Fetch failed');
  } finally {
    setLoading(false);
    document.getElementById('refreshBtn').disabled = false;
    fetching = false;
    armAuto();
  }
}

// ---- Render ----
function render(data) {
  const deps = data.departures || [], arrs = data.arrivals || [];
  // Use server-reported airports (includes ones with 0 flights) merged with any in flight data
  const flightAps = [...deps, ...arrs].map(f => f.homeAirport);
  const airports  = [...new Set([...(data.airports || []), ...flightAps])].sort();

  const bar = document.getElementById('tabBar');
  const content = document.getElementById('tabContent');
  bar.innerHTML = '';
  content.innerHTML = '';

  const urgentCount = [...deps,...arrs].filter(f=>{ const m=liveMins(f); return m!==null&&m>=0&&m<=CFG.upNextMinutes; }).length;
  const tabs = [{ id:'all', label:'Up Next', count: urgentCount },
                ...airports.map(ap => ({ id:ap, label:ap, count: deps.filter(f=>f.homeAirport===ap).length + arrs.filter(f=>f.homeAirport===ap).length }))];

  tabs.forEach((t, i) => {
    const btn = document.createElement('button');
    btn.className = 'tab-btn' + (i===0?' active':'');
    btn.dataset.tab = t.id;
    btn.innerHTML = `${t.label}<span class="badge">${t.count}</span>`;
    btn.onclick = () => switchTab(t.id);
    bar.appendChild(btn);

    const panel = document.createElement('div');
    panel.className = 'tab-panel' + (i===0?' active':'');
    panel.id = 'tab-' + t.id;
    content.appendChild(panel);

    if (t.id === 'all') renderAll(panel, data, airports);
    else renderApTables(panel, data, t.id);
  });
}

function switchTab(id) {
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('active', b.dataset.tab===id));
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.toggle('active', p.id==='tab-'+id));
}

// "Up Next" tab: filter bar + urgent table
function renderAll(panel, data, airports) {
  // Filter bar
  const fb = document.createElement('div');
  fb.className = 'upnext-filters';

  // Direction radio group
  const dg = document.createElement('div');
  dg.className = 'filter-group';
  dg.innerHTML = '<span class="filter-label">Show:</span>';
  [['Both','Both'], ['Departure','Departures'], ['Arrival','Arrivals']].forEach(([val, lbl], i) => {
    const label = document.createElement('label');
    label.innerHTML = `<input type="radio" name="upnext-dir" value="${val}"${i===0?' checked':''}> ${lbl}`;
    dg.appendChild(label);
  });
  fb.appendChild(dg);

  // Airport checkboxes (only shown when more than one airport in data)
  if (airports.length > 1) {
    const ag = document.createElement('div');
    ag.className = 'filter-group';
    ag.innerHTML = '<span class="filter-label">Airport:</span>';
    airports.forEach(ap => {
      const label = document.createElement('label');
      label.innerHTML = `<input type="checkbox" class="upnext-ap-filter" value="${ap}" checked> ${ap}`;
      ag.appendChild(label);
    });
    fb.appendChild(ag);
  }

  // Enhance button
  const eg = document.createElement('div');
  eg.className = 'filter-group';
  const enhBtn = document.createElement('button');
  enhBtn.id = 'enhanceBtn';
  enhBtn.className = 'btn-secondary';
  enhBtn.textContent = 'Update Status';
  enhBtn.title = 'Fetch detailed flight data for unchecked upcoming flights';
  enhBtn.onclick = doTargetedEnrich;
  eg.appendChild(enhBtn);
  fb.appendChild(eg);

  // Hide/show completed toggle
  const hg = document.createElement('div');
  hg.className = 'filter-group';
  const hideBtn = document.createElement('button');
  hideBtn.id = 'hideCompletedBtn';
  hideBtn.className = 'btn-secondary';
  hideBtn.textContent = hideCompleted ? 'Show Checked' : 'Hide Checked';
  hideBtn.title = 'Toggle visibility of checked-off flights';
  hideBtn.onclick = () => {
    hideCompleted = !hideCompleted;
    hideBtn.textContent = hideCompleted ? 'Show Checked' : 'Hide Checked';
    hideBtn.style.borderColor = hideCompleted ? 'var(--accent)' : '';
    hideBtn.style.color       = hideCompleted ? 'var(--accent)' : '';
    const upBody = document.getElementById('upnext-body');
    const searchInput = document.querySelector('#tab-upnext .tab-search-input');
    if (upBody) renderUpNextTable(upBody, lastData || {departures:[], arrivals:[]}, searchInput ? searchInput.value : '');
  };
  hg.appendChild(hideBtn);
  fb.appendChild(hg);

  panel.appendChild(fb);

  // Search bar
  const sb = document.createElement('div');
  sb.className = 'tab-search-bar';
  const si = document.createElement('input');
  si.type = 'text'; si.className = 'tab-search-input';
  si.placeholder = 'Search flight, airline, airport…';
  const sc = document.createElement('button');
  sc.className = 'tab-search-clear'; sc.title = 'Clear'; sc.textContent = '×';
  si.addEventListener('input', () => {
    sc.classList.toggle('show', si.value.length > 0);
    renderUpNextTable(body, lastData || data, si.value);
  });
  sc.addEventListener('click', () => { si.value = ''; sc.classList.remove('show'); renderUpNextTable(body, lastData || data, ''); });
  sb.appendChild(si); sb.appendChild(sc);
  panel.appendChild(sb);

  // Body container -- re-rendered when filters change
  const body = document.createElement('div');
  body.id = 'upnext-body';
  panel.appendChild(body);

  fb.addEventListener('change', () => renderUpNextTable(body, lastData || data, si.value));
  renderUpNextTable(body, data, '');
}

function renderUpNextTable(container, data, searchTerm) {
  container.innerHTML = '';

  const dirInput = document.querySelector('input[name="upnext-dir"]:checked');
  const dirVal   = dirInput ? dirInput.value : 'Both';
  const apInputs = [...document.querySelectorAll('.upnext-ap-filter')];
  const selAps   = apInputs.length ? apInputs.filter(x => x.checked).map(x => x.value) : null;
  const q        = (searchTerm || '').toLowerCase().trim();

  const deps = data.departures || [], arrs = data.arrivals || [];
  let all = [...deps, ...arrs];

  if (dirVal === 'Departure') all = all.filter(f => f.direction === 'Departure');
  else if (dirVal === 'Arrival') all = all.filter(f => f.direction === 'Arrival');
  if (selAps) all = all.filter(f => selAps.includes(f.homeAirport));

  const cols = ['','Airport','Dir','Sched.','Expected','To / From','Flight','Airline','Aircraft','Status','Min','Delay',''];

  // When a flight number (or any term) is searched, bypass time windows and show every match
  if (q) {
    const matched = all.filter(f =>
      [f.flightNumber, f.airline, f.otherAirport, f.otherAirportName, f.homeAirport]
        .join(' ').toLowerCase().includes(q))
      .sort((a, b) => (a.minutesUntil ?? 99999) - (b.minutesUntil ?? 99999));
    const hdr = mkHdr('Search: “' + searchTerm.trim() + '”', matched.length, 'urg', false);
    hdr.style.marginTop = '0';
    container.appendChild(hdr);
    const tbl = mkTable(cols);
    if (!matched.length) {
      addEmpty(tbl, cols.length, 'No flights match “' + searchTerm.trim() + '”.');
    } else {
      matched.forEach(f => {
        const tr = tbl.querySelector('tbody').insertRow();
        const uc = urgCls(f);
        tr.className = [uc, f.diverted ? 'diverted-row' : ''].filter(Boolean).join(' ');
        addCheckbox(tr, f);
        addFlightCells(tr, f);
        addCell(tr, null);
      });
    }
    container.appendChild(tbl);
    return;
  }

  const upcoming  = all.filter(f => { const m = liveMins(f); return m !== null && m >= 0 && m <= CFG.upNextMinutes; })
                       .filter(f => !hideCompleted || !completed.has(completeKey(f)))
                       .sort((a,b) => liveMins(a) - liveMins(b));

  const lingering = all.filter(f => {
                         const expMins = liveMins(f);
                         const schMins = expMins !== null ? expMins - (f.minutesDelayed || 0) : null;
                         // Delayed: scheduled past but expected still future — spotter waiting for it
                         if (schMins !== null && schMins < 0 && expMins !== null && expMins > 0) return true;
                         // Grace period: keep departed flights visible for spotter to check off
                         // ~Departed (inferred) gets 4h — plane is probably still at the airport
                         // Confirmed Departed gets 30 min
                         if (f.direction === 'Departure' && expMins !== null && expMins < 0) {
                           const depGrace = (bestStatus(f) === '~Departed' && f.minutesDelayed > 0) ? CFG.graceMinutesInferred : CFG.graceMinutes;
                           if (expMins >= -depGrace) return true;
                         }
                         // Return-to-gate: airport says Departed but FBN says Unknown — flight came back
                         if (isRTG(f) && expMins !== null && expMins > -120) return true;
                         return false;
                       })
                       .filter(f => { const m = liveMins(f); return !(m !== null && m < 0 && (f.minutesDelayed || 0) > 0); })
                       .filter(f => !hideCompleted || !completed.has(completeKey(f)))
                       .sort((a,b) => liveMins(a) - liveMins(b));

  function addCheckbox(tr, f) {
    const ck  = addCell(tr, 'check-cell');
    const inp = document.createElement('input');
    inp.type    = 'checkbox';
    inp.checked = completed.has(completeKey(f));
    if (inp.checked) tr.classList.add('completed');
    inp.onchange = () => {
      if (inp.checked) { completed.add(completeKey(f));    tr.classList.add('completed'); }
      else             { completed.delete(completeKey(f)); tr.classList.remove('completed'); }
      _saveSet('completed', completed);
    };
    ck.appendChild(inp);
  }

  function addFlightCells(tr, f) {
    addCell(tr, null).innerHTML = `<span class="ap-chip">${f.homeAirport}</span>`;
    addCell(tr, null).textContent = f.direction;
    addCell(tr, null).textContent = fmtScheduled(f);
    const ec = addCell(tr, f.minutesDelayed > 0 ? 'delay-pos' : 'muted');
    ec.textContent = f.minutesDelayed > 0 ? fmtTime(f) : '--';
    addCell(tr, null).textContent = fmtOther(f);
    const fnc = addCell(tr, f.flightNumber ? 'flight-num-link' : null);
    fnc.textContent = f.flightNumber || '--';
    if (f.flightNumber) fnc.onclick = () => lookupFlight(f.flightNumber, f.sortKey);
    addCell(tr, null).textContent = f.airline || '--';
    addCell(tr, null).textContent = f.aircraftType || '--';
    addCell(tr, 'status-cell').innerHTML = isRTG(f) ? '<span class="sb sb-RTG">Ret. to Gate</span>' : mkBadge(bestStatus(f));
    addCell(tr, 'min-until').textContent = liveMins(f) ?? '--';
    const dc = addCell(tr, f.minutesDelayed > 0 ? 'delay-pos' : null);
    dc.textContent = f.minutesDelayed > 0 ? '+' + f.minutesDelayed : '--';
  }

  // ---- Up Next section ----
  const hdr = mkHdr('Up Next  (next ' + CFG.upNextMinutes + ' min)', upcoming.length, 'urg', false);
  hdr.style.marginTop = '0';
  container.appendChild(hdr);
  const tbl = mkTable(cols);
  if (!upcoming.length) {
    addEmpty(tbl, cols.length, 'No flights in the next 60 minutes match the selected filters.');
  } else {
    upcoming.forEach(f => {
      const tr = tbl.querySelector('tbody').insertRow();
      const uc = urgCls(f);
      tr.className = [uc, f.diverted ? 'diverted-row' : ''].filter(Boolean).join(' ');
      addCheckbox(tr, f);
      addFlightCells(tr, f);
      addCell(tr, null);
    });
  }
  container.appendChild(tbl);

  // ---- Just Passed section ----
  if (lingering.length > 0) {
    const lHdr = mkHdr('Just Passed', lingering.length, 'lingering', false);
    container.appendChild(lHdr);
    const ltbl = mkTable(cols);
    lingering.forEach(f => {
      const tr = ltbl.querySelector('tbody').insertRow();
      const uc = urgCls(f);
      const rowCls = uc === 'grace-ext' ? 'grace-ext' : 'lingering';
      tr.className = [rowCls, f.diverted ? 'diverted-row' : ''].filter(Boolean).join(' ');
      addCheckbox(tr, f);
      addFlightCells(tr, f);
      addCell(tr, null);
    });
    container.appendChild(ltbl);
  }
}

function renderApTables(panel, data, ap) {
  const timeHdr = CFG.timeDisplay === 'utc' ? 'Time (UTC)' : CFG.timeDisplay === 'airport' ? 'Ap. Time' : 'My Time';
  const cols    = [timeHdr,'To / From','Flight','Airline','Aircraft','Status','Term','Gate','Min','Delay'];
  const arrCols = [timeHdr,'To / From','Flight','Airline','Aircraft','Status','Term','Gate','Baggage','Min','Delay'];
  const deps = (data.departures||[]).filter(f=>f.homeAirport===ap);
  const arrs = (data.arrivals||[]).filter(f=>f.homeAirport===ap);

  // Search bar
  const sb = document.createElement('div');
  sb.className = 'tab-search-bar';
  const si = document.createElement('input');
  si.type = 'text'; si.className = 'tab-search-input';
  si.placeholder = 'Search flight, airline, airport…';
  const sc = document.createElement('button');
  sc.className = 'tab-search-clear'; sc.title = 'Clear'; sc.textContent = '×';
  sb.appendChild(si); sb.appendChild(sc);
  panel.appendChild(sb);

  panel.appendChild(mkHdr('Departures', deps.length, 'dep', true));
  const depTbl = mkTable(cols);
  if (!deps.length) addEmpty(depTbl, cols.length, 'No departures in this window.');
  else deps.forEach(f => addFlightRow(depTbl.querySelector('tbody'), f));
  panel.appendChild(depTbl);

  panel.appendChild(mkHdr('Arrivals', arrs.length, 'arr', true));
  const arrTbl = mkTable(arrCols);
  if (!arrs.length) addEmpty(arrTbl, arrCols.length, 'No arrivals in this window.');
  else arrs.forEach(f => addFlightRow(arrTbl.querySelector('tbody'), f, true));
  panel.appendChild(arrTbl);

  // Wire up live row filtering for this tab
  const allTbls = [depTbl, arrTbl];
  function applySearch() {
    const q = si.value.toLowerCase().trim();
    sc.classList.toggle('show', q.length > 0);
    allTbls.forEach(tbl => {
      tbl.querySelectorAll('tbody tr').forEach(tr => {
        if (tr.classList.contains('no-data')) return;
        tr.style.display = !q || tr.textContent.toLowerCase().includes(q) ? '' : 'none';
      });
    });
  }
  si.addEventListener('input', applySearch);
  sc.addEventListener('click', () => { si.value = ''; applySearch(); });
}

function addFlightRow(tbody, f, isArr) {
  const tr = tbody.insertRow();
  const uc = urgCls(f);
  tr.className = [uc, f.diverted ? 'diverted-row' : ''].filter(Boolean).join(' ');
  addCell(tr, null).textContent = fmtTime(f);
  addCell(tr, null).textContent = fmtOther(f);
  const fnc = addCell(tr, f.flightNumber ? 'flight-num-link' : null);
  fnc.textContent = f.flightNumber || '--';
  if (f.flightNumber) fnc.onclick = () => lookupFlight(f.flightNumber, f.sortKey);
  addCell(tr, null).textContent = f.airline || '--';
  addCell(tr, null).textContent = f.aircraftType || '--';
  addCell(tr, 'status-cell').innerHTML = mkBadge(bestStatus(f));
  addCell(tr, 'muted').textContent = f.terminal || '--';
  addCell(tr, 'muted').textContent = f.gate || '--';
  if (isArr) addCell(tr, 'muted').textContent = f.baggageBelt || '--';
  addCell(tr, 'min-until').textContent = f.minutesUntil ?? '--';
  const dc = addCell(tr, f.minutesDelayed > 0 ? 'delay-pos' : null);
  dc.textContent = f.minutesDelayed > 0 ? '+' + f.minutesDelayed : '--';
}

// ---- Time display ----
function fmtTime(f) {
  if (!f.sortKey || f.sortKey === '9999') return f.effectiveTime || '--';
  try {
    const d = new Date(f.sortKey);
    if (CFG.timeDisplay === 'utc') {
      return d.getUTCHours().toString().padStart(2,'0') + ':' +
             d.getUTCMinutes().toString().padStart(2,'0') + 'Z';
    }
    if (CFG.timeDisplay === 'airport') {
      return f.effectiveTime || '--';
    }
    // 'local' = browser / computer local time
    return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  } catch(e) { return f.effectiveTime || '--'; }
}

// Original scheduled time: sortKey is the revised/expected time when delay > 0,
// so scheduled = sortKey − delay.
function fmtScheduled(f) {
  if (!f.minutesDelayed || f.minutesDelayed <= 0) return fmtTime(f);
  if (!f.sortKey || f.sortKey === '9999') return f.effectiveTime || '--';
  try {
    const d = new Date(new Date(f.sortKey).getTime() - f.minutesDelayed * 60000);
    if (CFG.timeDisplay === 'utc')
      return d.getUTCHours().toString().padStart(2,'0') + ':' + d.getUTCMinutes().toString().padStart(2,'0') + 'Z';
    return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  } catch(e) { return fmtTime(f); }
}

// ---- DOM helpers ----
function mkHdr(title, count, cls, collapsible) {
  const d = document.createElement('div');
  d.className = 'sec-hdr ' + cls + (collapsible ? ' collapsible' : '');
  d.innerHTML = `${title} <span class="cnt">(${count})</span>`;
  if (collapsible) {
    d.onclick = () => {
      d.classList.toggle('collapsed');
      const tbl = d.nextElementSibling;
      if (tbl) tbl.style.display = d.classList.contains('collapsed') ? 'none' : '';
    };
  }
  return d;
}

function mkTable(cols) {
  const t = document.createElement('table');
  t.className = 'ft';
  const hr = t.createTHead().insertRow();
  cols.forEach(c => { const th = document.createElement('th'); th.textContent = c; hr.appendChild(th); });
  t.createTBody();
  return t;
}

function addEmpty(tbl, cols, msg) {
  const tr = tbl.querySelector('tbody').insertRow();
  tr.className = 'no-data';
  const td = tr.insertCell(); td.colSpan = cols; td.textContent = msg;
}

function addCell(tr, cls) {
  const td = tr.insertCell();
  if (cls) td.className = cls.trim();
  return td;
}

// Compute minutes until the flight's expected time using actual current clock,
// not the stale server-computed value — so windows update without a full refresh.
function liveMins(f) {
  if (!f || !f.sortKey || f.sortKey === '9999') return f ? (f.minutesUntil ?? null) : null;
  try { return Math.round((new Date(f.sortKey) - Date.now()) / 60000); }
  catch { return f.minutesUntil ?? null; }
}

// Return-to-gate detection: airport says Departed but FBN explicitly says Unknown.
// The aircraft pushed back but never became airborne — or came back.
function isRTG(f) {
  return f.direction === 'Departure' &&
         (f.airportStatus === 'Departed' || f.status === 'Departed') &&
         f.flightStatus === 'Unknown';
}

function urgCls(f) {
  if (typeof f === 'object') {
    const s = (f.airportStatus || '').trim();
    if (s === 'Cancelled' || s === 'CanceledUncertain') return 'cancelled-row';
  }
  const min = (typeof f === 'object') ? liveMins(f) : f;
  if (min === null || min === undefined) return '';
  if (min < 0) {
    if (typeof f === 'object' && f.diverted) return '';
    if (typeof f === 'object' && isRTG(f)) return 'u15';  // returned to gate — keep highlighted
    if (typeof f === 'object') {
      const bs = bestStatus(f).replace(/^~/, '');
      if (f.direction === 'Arrival'   && bs !== 'Arrived')  return '';  // still airborne or unknown
      const extGrace = bestStatus(f) === '~Departed' && f.minutesDelayed > 0;
      const depGrace = extGrace ? CFG.graceMinutesInferred : CFG.graceMinutes;
      if (f.direction === 'Departure' && min >= -depGrace) return extGrace ? 'grace-ext' : 'u15';
      if (f.direction === 'Departure' && bs !== 'Departed' && bs !== 'EnRoute') return '';  // still on ground
    }
    return 'past';
  }
  if (min <= 15) return 'u15';
  if (min <= 30) return 'u30';
  if (min <= 60) return 'u60';
  return '';
}

// Returns the single most informative status for a flight row.
// Priority: specific airport status > specific FBN status > time-inferred estimate.
function bestStatus(f) {
  const generic = new Set(['Expected','Scheduled','Unknown','']);
  const fbn = (f.flightStatus || '').trim();
  const apt = (f.airportStatus || '').trim();
  if (apt && !generic.has(apt)) return apt;
  if (fbn && !generic.has(fbn)) return fbn;
  const base = apt || fbn || 'Scheduled';
  const min = f.minutesUntil;
  if (min === null || min === undefined) return base;
  if (f.direction === 'Arrival') {
    if (min > 0)   return base;
    if (min > -20) return '~Landing';
    return '~Arrived';
  } else {
    if (min > 5)   return base;
    if (min > -10) return '~Departing';
    return '~Departed';
  }
}

function mkBadge(status) {
  if (!status) return '<span class="sb sb-Unknown">--</span>';
  const inferred = status.startsWith('~');
  const label = inferred ? status.substring(1) : status;
  const key = label.replace(/\s+/g, '');
  const known = ['EnRoute','Boarding','Departed','Arrived','Delayed','Cancelled','Diverted','Scheduled','GateClosed','Departing','Landing'];
  const cls = (known.includes(key) ? 'sb-'+key : 'sb-Unknown') + (inferred ? ' sb-inferred' : '');
  return `<span class="sb ${cls}" title="Estimated">${label}${inferred ? '*' : ''}</span>`;
}

function fmtOther(f) {
  const name = f.otherAirportName || '';
  let base = f.otherAirport ? `${f.otherAirport}  ${name}` : name || '--';
  if (f.diverted && f.divertedTo && f.divertedTo !== f.otherAirport) base += ` → ${f.divertedTo}`;
  return base;
}

// ---- Auto-refresh ----
function armAuto() {
  if (cdownTimer) clearInterval(cdownTimer);
  if (autoTimer)  clearInterval(autoTimer);
  autoTimer = null; cdownTimer = null; nextAt = null;
  document.getElementById('countdown').textContent = '';

  if (!document.getElementById('autoOn').checked) return;

  const ms = parseInt(document.getElementById('autoInterval').value) * 1000;
  nextAt   = Date.now() + ms;
  autoTimer  = setInterval(doRefresh, ms);
  cdownTimer = setInterval(tickDown, 1000);
  tickDown();
}

function tickDown() {
  if (!nextAt) return;
  const s = Math.max(0, Math.round((nextAt - Date.now()) / 1000));
  const m = Math.floor(s / 60);
  document.getElementById('countdown').textContent = `Next in ${m}:${String(s%60).padStart(2,'0')}`;
}

// ---- UI helpers ----
function setLoading(on) { document.getElementById('loadOverlay').classList.toggle('show', on); }
function showErr(msg)   { const b = document.getElementById('errorBanner'); b.textContent = '[!] '+msg; b.classList.add('show'); }
function clearErr()     { document.getElementById('errorBanner').classList.remove('show'); }
function setStatus(state, msg) {
  document.getElementById('statusText').textContent = msg;
  document.getElementById('dot').className = 'dot' + (state==='live'?' live':'');
}

// ---- Settings modal ----
let settingsAps = [];

function openSettings() {
  fetch('/api/config')
    .then(r => r.json())
    .then(cfg => {
      settingsAps = cfg.defaultAirports.slice();
      renderSettingsChips();
      const td = cfg.timeDisplay || 'local';
      document.querySelectorAll('input[name="settings-time"]').forEach(r => { r.checked = (r.value === td); });
      document.getElementById('settingsFbnEnrich').checked = (cfg.fbnEnrich !== false);
      document.getElementById('settingsModal').classList.add('show');
      setTimeout(() => document.getElementById('settingsAddInput').focus(), 60);
    })
    .catch(e => alert('Could not load config: ' + e.message));
}

function closeSettings() {
  document.getElementById('settingsModal').classList.remove('show');
  document.getElementById('settingsAddInput').value = '';
}

function renderSettingsChips() {
  const row = document.getElementById('settingsChips');
  row.innerHTML = '';
  if (!settingsAps.length) {
    row.innerHTML = '<span style="color:var(--muted);font-size:12px;font-style:italic">No defaults set -- airports must be entered manually each session.</span>';
    return;
  }
  settingsAps.forEach((ap, i) => {
    const chip = document.createElement('span');
    chip.className = 'ap-chip-rm';
    chip.innerHTML = ap + ' <button onclick="settingsRmAp(' + i + ')" title="Remove">&times;</button>';
    row.appendChild(chip);
  });
}

function settingsAddAp() {
  const input = document.getElementById('settingsAddInput');
  const code  = input.value.trim().toUpperCase().replace(/[^A-Z]/g, '');
  if (code.length !== 3) { input.select(); return; }
  if (!settingsAps.includes(code)) { settingsAps.push(code); renderSettingsChips(); }
  input.value = '';
  input.focus();
}

function settingsRmAp(i) {
  settingsAps.splice(i, 1);
  renderSettingsChips();
}

function saveSettings() {
  const tdInput = document.querySelector('input[name="settings-time"]:checked');
  const payload = {
    defaultAirports: settingsAps,
    defaultHours: parseInt(document.getElementById('hoursSelect').value) || CFG.hours,
    timeDisplay: tdInput ? tdInput.value : 'local',
    fbnEnrich: document.getElementById('settingsFbnEnrich').checked
  };
  fetch('/api/config', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  })
  .then(r => r.json())
  .then(res => {
    if (res.error) throw new Error(res.error);
    closeSettings();
    suppressShutdown = true;
    location.reload();
  })
  .catch(e => alert('Save failed: ' + e.message));
}

// ---- Dual clock (UTC + local) ----
(function() {
  const tzAbbr = new Date().toLocaleTimeString('en-US', { timeZoneName: 'short' }).split(' ').pop();
  document.getElementById('clock-tz-lbl').textContent = tzAbbr;
  function tick() {
    const n = new Date();
    document.getElementById('clock-utc').textContent =
      n.getUTCHours().toString().padStart(2,'0') + ':' +
      n.getUTCMinutes().toString().padStart(2,'0') + ':' +
      n.getUTCSeconds().toString().padStart(2,'0') + 'Z';
    document.getElementById('clock-local').textContent =
      n.getHours().toString().padStart(2,'0') + ':' +
      n.getMinutes().toString().padStart(2,'0') + ':' +
      n.getSeconds().toString().padStart(2,'0');
  }
  tick();
  setInterval(tick, 1000);
})();

// ---- API stats modal ----
let _lastStats = null;

function updateApiStats(d) {
  if (!d) return;
  _lastStats = d;
  const btn = document.getElementById('apiStatsBtn');
  if (!btn) return;

  if (d.quotaExhausted) {
    btn.textContent = 'API Stats (!!)';
    btn.className = 'quota-dead';
    showErr('Monthly API quota exhausted -- flight data cannot be refreshed until the quota resets. Check your RapidAPI dashboard.');
    return;
  }
  const hasUnits = d.unitsLimit != null && d.unitsRemaining != null;
  if (hasUnits) {
    const pct = Math.round((d.unitsLimit - d.unitsRemaining) / d.unitsLimit * 100);
    btn.textContent = `API Stats  ${pct}%`;
    btn.className = pct >= 90 ? 'quota-warn' : '';
  } else {
    btn.textContent = 'API Stats';
    btn.className = '';
  }
}

function renderStatsModal(d) {
  const body = document.getElementById('statsModalBody');
  if (!body || !d) return;

  function row(label, value) {
    return `<div class="sg-label">${label}</div><div class="sg-value">${value}</div>`;
  }
  function fmt(n) { return n != null ? Number(n).toLocaleString() : '--'; }

  let html = '';

  // Unit quota bar
  if (d.unitsLimit != null && d.unitsRemaining != null) {
    const used = d.unitsLimit - d.unitsRemaining;
    const pct  = Math.round(used / d.unitsLimit * 100);
    const cls  = d.quotaExhausted ? 'dead' : pct >= 90 ? 'warn' : '';
    html += `<div class="stats-bar-wrap">
      <div style="font-size:12px;color:var(--muted);margin-bottom:8px">Monthly API units${d.unitsResetDate ? ' &bull; resets ' + d.unitsResetDate : ''}</div>
      <div class="stats-grid" style="margin:0 0 10px">
        ${row('Used',      `<span style="color:var(--text)">${fmt(used)}</span>`)}
        ${row('Remaining', `<span style="color:var(--green)">${fmt(d.unitsRemaining)}</span>`)}
        ${row('Quota',     fmt(d.unitsLimit))}
      </div>
      <div class="stats-bar-bg"><div class="stats-bar-fill ${cls}" style="width:${pct}%"></div></div>
      <div style="font-size:11px;color:var(--muted);margin-top:4px;text-align:right">${pct}% used</div>
    </div>`;
  } else {
    html += `<div style="color:var(--muted);font-size:12px;margin-bottom:12px">Unit quota data appears after the first airport fetch.</div>`;
  }

  html += `<hr class="stats-divider">`;

  // Call counts
  html += `<div class="stats-grid">
    ${row('Airport fetches today', fmt(d.airportToday))}
    ${row('FBN lookups today', fmt(d.fbnToday))}
    ${row('Airport fetches this session', fmt(d.airportSession))}
    ${row('FBN lookups this session', fmt(d.fbnSession))}`;
  if (d.lastCallCost != null) {
    html += row('Last call cost', `${fmt(d.lastCallCost)} unit${d.lastCallCost === 1 ? '' : 's'}`);
  }
  html += `</div>`;

  if (d.quotaExhausted) {
    const msg = d.quotaMsg || 'Monthly API quota exhausted.';
    html += `<div style="background:#3a1a1a;border:1px solid var(--red);border-radius:6px;padding:10px 14px;font-size:12px;color:var(--red);margin-top:8px">${msg}</div>`;
  }

  body.innerHTML = html;
}

function openStatsModal() {
  document.getElementById('statsModal').classList.add('show');
  if (_lastStats) renderStatsModal(_lastStats);
  fetch('/api/stats').then(r => r.json()).then(d => { updateApiStats(d); renderStatsModal(d); }).catch(() => {});
}
function closeStatsModal() {
  document.getElementById('statsModal').classList.remove('show');
}

// ---- Keep-alive heartbeat + shutdown on close ----
setInterval(() => {
  fetch('/api/ping').then(r => r.json()).then(d => {
    if (d.quotaExhausted) showErr('Monthly API quota exhausted -- flight data cannot be refreshed until the quota resets. Check your RapidAPI dashboard.');
  }).catch(() => {});
  fetch('/api/stats').then(r => r.json()).then(updateApiStats).catch(() => {});
}, 30000);
let suppressShutdown = false;
window.addEventListener('beforeunload', () => { if (!suppressShutdown) navigator.sendBeacon('/api/shutdown'); });

// ---- Flight lookup modal ----
function _legUtcMs(leg) {
  function utcOf(t) { return (t && t.utc && t.utc.length >= 16) ? t.utc : null; }
  const s = (leg.departure && (utcOf(leg.departure.revisedTime) || utcOf(leg.departure.scheduledTime))) ||
            (leg.arrival   && (utcOf(leg.arrival.revisedTime)   || utcOf(leg.arrival.scheduledTime)))   || '';
  if (!s || s.length < 16) return NaN;
  return new Date(s.substring(0, 16).replace(' ', 'T') + 'Z').getTime();
}
function pickCurrentLeg(legs, hintMs) {
  if (legs.length <= 1) return legs[0] || null;
  // If we have a hint time (the UTC time of the dashboard row that was clicked),
  // pick the leg whose time is closest to that hint. This prevents returning
  // a different day's leg when a flight number repeats across the query window.
  const ref = (hintMs && !isNaN(hintMs)) ? hintMs : Date.now();
  return legs.slice().sort((a, b) => {
    const tA = _legUtcMs(a), tB = _legUtcMs(b);
    const dA = isNaN(tA) ? Infinity : Math.abs(tA - ref);
    const dB = isNaN(tB) ? Infinity : Math.abs(tB - ref);
    return dA - dB;
  })[0];
}


function buildFlightNotFoundHints(num) {
  // Handle IATA prefixes (1-2 chars) and ICAO prefixes (3 chars, e.g. AIP for Alpine Air)
  const m = num.match(/^([A-Z]{1,3}|\d[A-Z]|[A-Z]\d)(\d{1,4})$/);
  if (!m) return '';
  const prefix = m[1], suffix = m[2];

  // ICAO designator → IATA code (schedule APIs often use ICAO; FBN needs IATA)
  const icaoToIata = {
    AIP: '5A',  // Alpine Air Express
    EGF: 'EM',  // Empire Airlines
    FDX: 'FX',  // FedEx Express
    UPS: '5X',  // UPS Airlines
    SWA: 'WN',  // Southwest
    AAL: 'AA',  // American Airlines
    DAL: 'DL',  // Delta Air Lines
    UAL: 'UA',  // United Airlines
    PSA: 'OH',  // PSA Airlines
    PDT: 'PT',  // Piedmont Airlines
    ENY: 'MQ',  // Envoy Air
    SKW: 'OO',  // SkyWest
    RPA: 'YX',  // Republic Airways
    GJS: 'G7',  // GoJet
    ASH: 'YV',  // Mesa Air
    EDV: '9E',  // Endeavor Air
    MAC: 'AT',  // Mountain Air Cargo
  };
  const iataEquiv = icaoToIata[prefix];   // set when prefix is an ICAO code
  const lookupPrefix = iataEquiv || prefix;

  // Marketing carrier → typical regional operators at small/regional US airports
  const operatedBy = {
    AA: [{code:'OH', name:'PSA Airlines (American Eagle)'},
         {code:'MQ', name:'Envoy Air (American Eagle)'},
         {code:'PT', name:'Piedmont Airlines (American Eagle)'}],
    DL: [{code:'OO', name:'SkyWest (Delta Connection)'},
         {code:'9E', name:'Endeavor Air (Delta Connection)'},
         {code:'EM', name:'Empire Airlines (Delta Connection)'}],
    UA: [{code:'OO', name:'SkyWest (United Express)'},
         {code:'YX', name:'Republic Airways (United Express)'},
         {code:'G7', name:'GoJet Airlines (United Express)'},
         {code:'YV', name:'Mesa Air (United Express)'}],
    FX: [{code:'5A', name:'Alpine Air Express (FedEx feeder operator)'},
         {code:'EM', name:'Empire Airlines (FedEx feeder operator)'},
         {code:'AT', name:'Mountain Air Cargo (FedEx feeder operator)'}],
    UX: [{code:'NC', name:'Wiggins Airways (UPS feeder)'}],
    WN: [],
  };
  // Operating carrier → marketed as
  const marketedAs = {
    OH: [{code:'AA', name:'American Airlines (marketed as AA)'}],
    MQ: [{code:'AA', name:'American Airlines (marketed as AA)'}],
    PT: [{code:'AA', name:'American Airlines (marketed as AA)'}],
    OO: [{code:'DL', name:'Delta Connection (marketed as DL)'},
         {code:'UA', name:'United Express (marketed as UA)'}],
    '9E': [{code:'DL', name:'Delta Connection (marketed as DL)'}],
    G7:  [{code:'UA', name:'United Express (marketed as UA)'}],
    YX:  [{code:'UA', name:'United Express (marketed as UA)'},
          {code:'AA', name:'American Airlines (marketed as AA)'}],
    YV:  [{code:'UA', name:'United Express (marketed as UA)'}],
    EM:  [{code:'DL', name:'Delta Connection (marketed as DL)'},
          {code:'FX', name:'FedEx Express (feeder marketed as FX)'}],
    '5A': [{code:'FX', name:'FedEx Express (Alpine Air feeder marketed as FX)'}],
    AT:  [{code:'FX', name:'FedEx Express (Mountain Air Cargo feeder marketed as FX)'}],
  };

  const seen = new Set([num]);
  const alts = [];

  function addAlt(code, reason) {
    const candidate = code + suffix;
    if (!seen.has(candidate)) { seen.add(candidate); alts.push({num: candidate, reason}); }
  }

  // If the prefix is an ICAO code, suggest the IATA equivalent first
  if (iataEquiv) addAlt(iataEquiv, `IATA code for ${prefix} — required by the flight-by-number lookup`);

  // Codeshare / operating-carrier lookups use the resolved IATA prefix
  (operatedBy[lookupPrefix] || []).forEach(p => addAlt(p.code, p.name));
  (marketedAs[lookupPrefix]  || []).forEach(p => addAlt(p.code, p.name));

  // Leading-zero variants (only meaningful for short IATA prefixes)
  if (!iataEquiv) {
    if (!suffix.startsWith('0')) addAlt(prefix, 'leading-zero variant');
    else alts.push({num: prefix + suffix.replace(/^0+/, ''), reason: 'without leading zero'});
  }

  // O ↔ 0, I ↔ 1 character confusion in the suffix
  const oSub = suffix.replace(/O/g, '0').replace(/0/g, 'O');
  if (oSub !== suffix) addAlt(lookupPrefix, 'O / 0 confusion');
  const iSub = suffix.replace(/I/g, '1').replace(/1/g, 'I');
  if (iSub !== suffix) addAlt(lookupPrefix, 'I / 1 confusion');

  if (!alts.length) return '';

  let html = '<div class="fm-hints">';
  html += '<div class="fm-hints-label">Common alternatives to try</div>';
  alts.forEach(a => {
    html += `<div class="fm-hint-row">` +
      `<button class="fm-hint-btn" onclick="lookupFlight('${a.num}')">${a.num}</button>` +
      `<span class="fm-hint-reason">${a.reason}</span>` +
      `</div>`;
  });
  html += '</div>';
  return html;
}

function lookupFlight(numOverride, sortKeyHint) {
  const inp = document.getElementById('flightLookupInput');
  const num = ((numOverride || inp.value)).replace(/\s/g, '').toUpperCase();
  if (!num) return;
  if (numOverride) inp.value = numOverride;
  const hintMs = sortKeyHint ? new Date(sortKeyHint).getTime() : NaN;
  document.getElementById('flightModal').classList.add('show');
  document.getElementById('fmContent').innerHTML = '<div class="fm-loading">Looking up ' + num + '&hellip;</div>';
  fetch('/api/flight?number=' + encodeURIComponent(num))
    .then(r => r.json())
    .then(d => {
      if (d.error) { document.getElementById('fmContent').innerHTML = '<div class="fm-error">' + d.error + '</div>'; return; }
      if (d.legs && d.legs.length > 0) {
        renderFlightDetail(num, d.legs, hintMs);
        return;
      }
      // AeroDataBox FBN returned nothing — fall back to data already on the dashboard
      const all  = [...(lastData ? lastData.departures || [] : []), ...(lastData ? lastData.arrivals || [] : [])];
      const hits = all.filter(f => (f.flightNumber || '').replace(/\s/g, '').toUpperCase() === num);
      if (hits.length > 0) {
        renderFlightFromReport(num, hits);
      } else {
        document.getElementById('fmContent').innerHTML =
          '<div class="fm-error">No data found for ' + num + '.</div>' + buildFlightNotFoundHints(num);
      }
    })
    .catch(e => { document.getElementById('fmContent').innerHTML = '<div class="fm-error">Request failed: ' + e.message + '</div>'; });
}

function closeFlightModal() {
  document.getElementById('flightModal').classList.remove('show');
}

// Renders a flight popup using data already present in the dashboard report.
// Used when the AeroDataBox flight-by-number endpoint returns no results
// (common for regional/commuter flights indexed only in airport schedules).
function renderFlightFromReport(num, flights) {
  const el = document.getElementById('fmContent');

  // Pick the flight closest to now (prefer upcoming over past)
  const now = Date.now();
  const f = flights.slice().sort((a, b) => {
    const mA = a.minutesUntil ?? Infinity, mB = b.minutesUntil ?? Infinity;
    const futA = mA >= 0, futB = mB >= 0;
    if (futA !== futB) return futA ? -1 : 1;
    return Math.abs(mA) - Math.abs(mB);
  })[0];

  function row(lbl, val, note) {
    if (!val && val !== 0) return '';
    return '<div class="fm-row"><span class="fm-lbl">' + lbl + '</span>'
         + '<span class="fm-val">' + val + (note ? '<span class="fm-note">(' + note + ')</span>' : '') + '</span></div>';
  }

  const isArr   = f.direction === 'Arrival';
  const fromAp  = isArr ? (f.otherAirport || '--') : f.homeAirport;
  const fromName = isArr ? (f.otherAirportName || '') : '';
  const toAp    = isArr ? f.homeAirport : (f.otherAirport || '--');
  const toName  = isArr ? '' : (f.otherAirportName || '');

  let html = '<div class="fm-title">' + (f.flightNumber || num) + '</div>';
  if (f.airline) html += '<div class="fm-airline">' + f.airline + '</div>';
  html += '<div class="fm-status-row">' + mkBadge(f.flightStatus || f.status) + '</div>';
  html += '<div style="font-size:11px;color:var(--muted);margin-bottom:14px">Airport report data &mdash; real-time detail not available for this flight</div>';

  html += '<div class="fm-leg">';
  html += '<div class="fm-route">'
        + '<div><div class="fm-ap-code">' + fromAp + '</div><div class="fm-ap-name">' + fromName + '</div></div>'
        + '<span class="fm-arrow">&#8594;</span>'
        + '<div><div class="fm-ap-code">' + toAp + '</div><div class="fm-ap-name">' + toName + '</div></div>'
        + '</div>';

  html += row(isArr ? 'Arrival time' : 'Departure time', f.effectiveTime || null);
  html += row('Minutes until', f.minutesUntil !== null && f.minutesUntil !== undefined ? f.minutesUntil + ' min' : null);
  if (f.flightStatus) html += '<div class="fm-row"><span class="fm-lbl">Flight status</span><span class="fm-val">' + mkBadge(f.flightStatus) + '</span></div>';
  if (f.airportStatus) html += '<div class="fm-row"><span class="fm-lbl">Airport status</span><span class="fm-val">' + mkBadge(f.airportStatus) + '</span></div>';
  if (f.aircraftType) html += row('Aircraft', f.aircraftType, f.aircraftReg || null);
  const gateInfo = [f.terminal ? 'T' + f.terminal : '', f.gate ? 'Gate ' + f.gate : ''].filter(Boolean).join('  ');
  if (gateInfo) html += row(isArr ? 'Arr terminal / gate' : 'Dep terminal / gate', gateInfo, f.baggageBelt ? 'Baggage ' + f.baggageBelt : null);
  else if (f.baggageBelt) html += row('Baggage belt', f.baggageBelt);
  if (f.minutesDelayed > 0) html += row('Delay', '+' + f.minutesDelayed + ' min');
  if (f.codesharedWith) html += row('Codeshared with', f.codesharedWith);
  html += '</div>';


  el.innerHTML = html;
}

function renderFlightDetail(num, legs, hintMs) {
  const el = document.getElementById('fmContent');
  if (!legs.length) { el.innerHTML = '<div class="fm-error">No data found for ' + num + '.</div>'; return; }

  const leg = pickCurrentLeg(legs, hintMs);
  const airline = (leg.airline && leg.airline.name) ? leg.airline.name : '';

  function fmtT(timeObj) {
    if (!timeObj) return null;
    const s = (timeObj.local || timeObj.utc || '').trim();
    if (s.length < 16) return s || null;
    try {
      const clean = s.substring(0, 16).replace(' ', 'T');
      const d = new Date(clean);
      if (!isNaN(d)) return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    } catch {}
    return s.substring(11, 16) || null;
  }

  function row(lbl, val, note) {
    if (!val && val !== 0) return '';
    return '<div class="fm-row"><span class="fm-lbl">' + lbl + '</span>'
         + '<span class="fm-val">' + val + (note ? '<span class="fm-note">(' + note + ')</span>' : '') + '</span></div>';
  }

  const dep = leg.departure || {};
  const arr = leg.arrival   || {};
  const dAp = dep.airport   || {};
  const aAp = arr.airport   || {};

  const depEff = fmtT(dep.revisedTime || dep.scheduledTime);
  const depSch = dep.revisedTime ? fmtT(dep.scheduledTime) : null;
  const arrEff = fmtT(arr.predictedTime || arr.revisedTime || arr.scheduledTime);
  const arrSch = (arr.predictedTime || arr.revisedTime) ? fmtT(arr.scheduledTime) : null;

  let html = '<div class="fm-title">' + (leg.number || num) + '</div>';
  if (airline) html += '<div class="fm-airline">' + airline + '</div>';
  html += '<div class="fm-status-row">' + mkBadge(leg.status) + '</div>';

  html += '<div class="fm-leg">';
  html += '<div class="fm-route">'
        + '<div><div class="fm-ap-code">' + (dAp.iata || '--') + '</div><div class="fm-ap-name">' + (dAp.name || '') + '</div></div>'
        + '<span class="fm-arrow">&#8594;</span>'
        + '<div><div class="fm-ap-code">' + (aAp.iata || '--') + '</div><div class="fm-ap-name">' + (aAp.name || '') + '</div></div>'
        + '</div>';

  html += row('Departure', depEff, depSch ? 'sched ' + depSch : null);
  html += row('Arrival',   arrEff, arrSch ? 'sched ' + arrSch : null);
  if (dep.delay || arr.delay) html += row('Delay', '+' + (dep.delay || arr.delay) + ' min');
  if (leg.aircraft && leg.aircraft.model) html += row('Aircraft', leg.aircraft.model, leg.aircraft.reg || null);
  const dGate = [dep.terminal ? 'T' + dep.terminal : '', dep.gate ? 'Gate ' + dep.gate : ''].filter(Boolean).join('  ');
  const aGate = [arr.terminal ? 'T' + arr.terminal : '', arr.gate ? 'Gate ' + arr.gate : ''].filter(Boolean).join('  ');
  if (dGate) html += row('Dep terminal / gate', dGate);
  if (aGate) html += row('Arr terminal / gate', aGate, arr.baggageBelt ? 'Baggage ' + arr.baggageBelt : null);
  else if (arr.baggageBelt) html += row('Baggage belt', arr.baggageBelt);
  if (leg.codeshared && leg.codeshared.number) html += row('Codeshared with', leg.codeshared.number);

  html += '</div>';


  el.innerHTML = html;
}
</script>
<!-- Settings modal -->
<div class="modal-overlay" id="settingsModal" onclick="if(event.target===this)closeSettings()">
  <div class="modal-box">
    <div class="modal-title">Default Airports</div>
    <div class="modal-section">
      <div class="modal-label">Current defaults (click x to remove)</div>
      <div class="chip-row" id="settingsChips"></div>
    </div>
    <div class="modal-section">
      <div class="modal-label">Add airport</div>
      <div class="modal-add-row">
        <input type="text" id="settingsAddInput" placeholder="IATA code  e.g. CLT" maxlength="3" onkeydown="if(event.key==='Enter')settingsAddAp()">
        <button class="btn-add" onclick="settingsAddAp()">+ Add</button>
      </div>
    </div>
    <div class="modal-section">
      <div class="modal-label">Time display</div>
      <div class="filter-group" style="margin-top:6px;flex-direction:column;align-items:flex-start;gap:6px">
        <label><input type="radio" name="settings-time" value="local"> My local time (computer clock)</label>
        <label><input type="radio" name="settings-time" value="airport"> Airport local time</label>
        <label><input type="radio" name="settings-time" value="utc"> UTC / Zulu (00:00Z)</label>
      </div>
    </div>
    <div class="modal-section">
      <div class="modal-label">API usage</div>
      <div style="margin-top:6px">
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer">
          <input type="checkbox" id="settingsFbnEnrich">
          <span>Live flight enrichment (FBN) — adds real-time status &amp; aircraft detail; uses extra API units</span>
        </label>
      </div>
    </div>
    <div class="modal-footer">
      <button class="btn-secondary" onclick="closeSettings()">Cancel</button>
      <button class="btn-primary" onclick="saveSettings()">Save &amp; Reload</button>
    </div>
  </div>
</div>

<!-- API stats modal -->
<div class="modal-overlay" id="statsModal" onclick="if(event.target===this)closeStatsModal()">
  <div class="modal-box">
    <div class="modal-header">
      <span class="modal-title">API Usage</span>
      <button class="modal-close" onclick="closeStatsModal()">&times;</button>
    </div>
    <div id="statsModalBody">
      <div style="color:var(--muted);font-size:13px">Loading...</div>
    </div>
    <div class="modal-footer">
      <button class="btn-secondary" onclick="closeStatsModal()">Close</button>
      <button class="btn-secondary" onclick="fetch('/api/stats').then(r=>r.json()).then(d=>{updateApiStats(d);renderStatsModal(d)})">Refresh</button>
    </div>
  </div>
</div>

<!-- Flight detail modal -->
<div class="modal-overlay" id="flightModal" onclick="if(event.target===this)closeFlightModal()">
  <div class="fm-box">
    <button class="fm-close" onclick="closeFlightModal()">&times;</button>
    <div id="fmContent"></div>
  </div>
</div>
</body>
</html>
'@

# -----------------------------------------------------------------
#  Build HTML (inject config)
# -----------------------------------------------------------------
Add-Type -AssemblyName System.Web
$script:HTML = Build-Html

# -----------------------------------------------------------------
#  Favicon SVG  (served at /favicon.svg -- ASCII-safe, no encoding issues)
# -----------------------------------------------------------------
$FAVICON_SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">' +
               '<circle cx="50" cy="50" r="50" fill="#58a6ff"/>' +
               '<text x="50" y="70" text-anchor="middle" font-size="60" fill="white">&#9992;</text>' +
               '</svg>'

# -----------------------------------------------------------------
#  HTTP server
# -----------------------------------------------------------------
$script:LastPing   = [datetime]::UtcNow
$script:ShouldStop = $false
$PING_TIMEOUT_SEC  = 120   # shut down if no browser activity for 2 minutes

$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")

try {
    $listener.Start()
} catch {
    Write-Host "ERROR: Could not start listener on port $Port" -ForegroundColor Red
    Write-Host "       $_" -ForegroundColor Red
    Write-Host "       Try a different port: .\Start-FlightServer.ps1 -Port 9090" -ForegroundColor Yellow
    exit 1
}

Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Flight Dashboard  --  http://localhost:$Port/" -ForegroundColor Cyan
Write-Host "  Default airports : $($script:DefaultAirports -join ', ')" -ForegroundColor DarkGray
Write-Host "  Default window   : $($script:DefaultHours) hours" -ForegroundColor DarkGray
Write-Host "  Press Ctrl+C to stop." -ForegroundColor DarkGray
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""

Start-Process "http://localhost:$Port/"

function Send-Response {
    param($Ctx, [string]$Body, [string]$Type = "text/html; charset=utf-8", [int]$Code = 200)
    try {
        $Ctx.Response.StatusCode  = $Code
        $Ctx.Response.ContentType = $Type
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Body)
        $Ctx.Response.ContentLength64 = $bytes.Length
        $Ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    } finally {
        try { $Ctx.Response.OutputStream.Close() } catch {}
    }
}

function Invoke-Request {
    param($ctx)
    $path = $ctx.Request.Url.AbsolutePath
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] $($ctx.Request.HttpMethod) $($ctx.Request.Url.PathAndQuery)" -ForegroundColor DarkGray

    if ($path -eq "/api/ping") {
        $script:LastPing = [datetime]::UtcNow
        $qv = if ($script:QuotaExhausted.Value) { 'true' } else { 'false' }
        Send-Response $ctx "{`"ok`":true,`"quotaExhausted`":$qv}" "application/json"
    }
    elseif ($path -eq "/api/stats") {
        # Convert UnitsReset (seconds) to a human date if we have it
        $resetDate = ''
        if ($script:ApiStats.UnitsReset) {
            try { $resetDate = [datetime]::UtcNow.AddSeconds($script:ApiStats.UnitsReset).ToString("yyyy-MM-dd") } catch {}
        }
        $json = [ordered]@{
            airportToday   = $script:ApiStats.DailyAirport
            fbnToday       = $script:ApiStats.DailyFbn
            airportSession = $script:ApiStats.AirportCalls
            fbnSession     = $script:ApiStats.FbnCalls
            unitsLimit     = $script:ApiStats.UnitsLimit
            unitsRemaining = $script:ApiStats.UnitsRemaining
            unitsReset     = $script:ApiStats.UnitsReset
            unitsResetDate = $resetDate
            lastCallCost   = $script:ApiStats.LastCallCost
            quotaExhausted = $script:QuotaExhausted.Value
            quotaMsg       = $script:QuotaExhausted.Message
        } | ConvertTo-Json -Compress
        Send-Response $ctx $json "application/json; charset=utf-8"
    }
    elseif ($path -eq "/api/shutdown") {
        Send-Response $ctx '{"ok":true}' "application/json"
        $script:ShouldStop = $true
        Write-Host "  Browser closed -- shutting down." -ForegroundColor Yellow
    }
    elseif ($path -eq "/api/flights") {
        try {
            $qs      = [System.Web.HttpUtility]::ParseQueryString($ctx.Request.Url.Query)
            $airports = @(($qs["airports"] -split ",") |
                          Where-Object { $_ -match '^[A-Za-z]{3}$' } |
                          ForEach-Object { $_.Trim().ToUpper() })
            $hours   = 12
            $hv      = $qs["hours"]
            if ($hv -and [int]::TryParse($hv, [ref]$hours)) {
                $hours = [Math]::Max(1, [Math]::Min(168, $hours))
            }

            if ($airports.Count -eq 0) {
                Send-Response $ctx '{"error":"No valid airport codes provided"}' "application/json; charset=utf-8" 400
                return
            }

            Write-Host "  -> $($airports -join ', ')  /  ${hours}h" -ForegroundColor Cyan
            $rawData = Get-RawFlightData -Airports $airports -Hours $hours
            $script:RawDataCache = $rawData

            # Respond immediately with unenriched data so the page renders fast
            $result = Build-FlightResponse -RawData $rawData -UseCache $false
            $json   = $result | ConvertTo-Json -Depth 6 -Compress
            Send-Response $ctx $json "application/json; charset=utf-8"

            # Kick off background FBN enrichment (non-blocking) — skipped when disabled
            if ($script:FbnEnrichEnabled -and $rawData.fbnNumSet.Count -gt 0 -and -not $script:QuotaExhausted.Value) {
                Write-Host "  [Enrich] Queuing $($rawData.fbnNumSet.Count) flight(s) for background enrichment" -ForegroundColor DarkGray
                Start-FbnRunspace -NumList $rawData.fbnNumSet -FromDate $rawData.fbnFromDate -ToDate $rawData.fbnToDate -RequestId $rawData.requestId
            } else {
                $script:EnrichState['Status']    = 'done'
                $script:EnrichState['RequestId'] = $rawData.requestId
            }

        } catch {
            $msg = $_.Exception.Message -replace '"','\"'
            Send-Response $ctx "{`"error`":`"$msg`"}" "application/json; charset=utf-8" 500
            Write-Host "  ERROR: $_" -ForegroundColor Red
        }
    }
    elseif ($path -eq "/api/enrich") {
        try {
            if ($null -eq $script:RawDataCache) {
                Send-Response $ctx '{"pending":true}' "application/json; charset=utf-8"
                return
            }

            # Promote runspace status if it finished since the last check
            if ($script:EnrichHandle -and $script:EnrichHandle.IsCompleted -and $script:EnrichState['Status'] -eq 'running') {
                try { $script:EnrichPS.EndInvoke($script:EnrichHandle) } catch {}
                $script:EnrichState['Status'] = 'done'
            }

            if ($script:EnrichState['Status'] -eq 'running') {
                Send-Response $ctx '{"pending":true}' "application/json; charset=utf-8"
                return
            }

            # If request IDs don't match, the runspace was for a different query; start one for the current raw data
            if ($script:EnrichState['RequestId'] -ne $script:RawDataCache.requestId) {
                if ($script:RawDataCache.fbnNumSet.Count -gt 0) {
                    Start-FbnRunspace -NumList $script:RawDataCache.fbnNumSet -FromDate $script:RawDataCache.fbnFromDate -ToDate $script:RawDataCache.fbnToDate -RequestId $script:RawDataCache.requestId
                } else {
                    $script:EnrichState['Status']    = 'done'
                    $script:EnrichState['RequestId'] = $script:RawDataCache.requestId
                }
                Send-Response $ctx '{"pending":true}' "application/json; charset=utf-8"
                return
            }

            $result = Build-FlightResponse -RawData $script:RawDataCache -UseCache $true
            $json   = $result | ConvertTo-Json -Depth 6 -Compress
            Send-Response $ctx $json "application/json; charset=utf-8"
            Write-Host "  [Enrich] Served enriched data ($($result.totalFlights) flights)" -ForegroundColor Green

        } catch {
            $msg = $_.Exception.Message -replace '"','\"'
            Send-Response $ctx "{`"error`":`"$msg`"}" "application/json; charset=utf-8" 500
            Write-Host "  [Enrich] ERROR: $_" -ForegroundColor Red
        }
    }
    elseif ($path -eq "/api/enrich-targeted" -and $ctx.Request.HttpMethod -eq "POST") {
        try {
            if ($null -eq $script:RawDataCache) {
                Send-Response $ctx '{"error":"No flight data loaded; refresh first"}' "application/json; charset=utf-8" 400
                return
            }
            $reader  = New-Object System.IO.StreamReader($ctx.Request.InputStream, $ctx.Request.ContentEncoding)
            $rawBody = $reader.ReadToEnd()
            $body    = $rawBody | ConvertFrom-Json
            $numbers = @($body.numbers) | ForEach-Object { ("$_" -replace '\s+','').ToUpper() } | Where-Object { $_ -match '^[A-Z0-9]{2,8}$' }
            if ($numbers.Count -eq 0) {
                Send-Response $ctx '{"error":"No valid flight numbers provided"}' "application/json; charset=utf-8" 400
                return
            }
            Start-FbnRunspace -NumList $numbers -FromDate $script:RawDataCache.fbnFromDate -ToDate $script:RawDataCache.fbnToDate -RequestId $script:RawDataCache.requestId
            $countJson = $numbers.Count
            Send-Response $ctx "{`"started`":true,`"count`":$countJson}" "application/json; charset=utf-8"
            Write-Host "  [EnrichTargeted] Started FBN for $($numbers.Count) number(s): $($numbers -join ', ')" -ForegroundColor Cyan
        } catch {
            $msg = $_.Exception.Message -replace '"','\"'
            Send-Response $ctx "{`"error`":`"$msg`"}" "application/json; charset=utf-8" 500
            Write-Host "  [EnrichTargeted] ERROR: $_" -ForegroundColor Red
        }
    }
    elseif ($path -eq "/api/flight") {
        try {
            $qs  = [System.Web.HttpUtility]::ParseQueryString($ctx.Request.Url.Query)
            $num = (("$($qs['number'])") -replace '\s+','').ToUpper()
            if ($num -notmatch '^[A-Z0-9]{2,8}$') {
                Send-Response $ctx '{"error":"Invalid flight number"}' "application/json; charset=utf-8" 400
                return
            }
            # Check enrichment cache first — avoids a duplicate API call if the
            # background runspace already populated this flight under the fetch-window key.
            if ($script:RawDataCache -and $script:RawDataCache.fbnFromDate -and $script:RawDataCache.fbnToDate) {
                $fd = $script:RawDataCache.fbnFromDate; $td = $script:RawDataCache.fbnToDate
                $cv = $script:FlightByNumberCache["${num}_${fd}_${td}"]
                if ($cv -and [datetime]::UtcNow -lt $cv.expires) {
                    Write-Host "  [Lookup] $num (enrichment cache hit)" -ForegroundColor DarkGray
                    $json = @{ legs = $cv.legs } | ConvertTo-Json -Depth 8 -Compress
                    Send-Response $ctx $json "application/json; charset=utf-8"
                    return
                }
            }
            $fromDate = [datetime]::UtcNow.AddDays(-1).ToString("yyyy-MM-dd")
            $toDate   = [datetime]::UtcNow.AddDays(1).ToString("yyyy-MM-dd")
            Write-Host "  [Lookup] $num" -ForegroundColor Cyan
            $legs = Invoke-FlightByNumber -FlightNumber $num -FromDate $fromDate -ToDate $toDate
            $json = @{ legs = $legs } | ConvertTo-Json -Depth 8 -Compress
            Send-Response $ctx $json "application/json; charset=utf-8"
        } catch {
            $msg = $_.Exception.Message -replace '"','\"'
            Send-Response $ctx "{`"error`":`"$msg`"}" "application/json; charset=utf-8" 500
        }
    }
    elseif ($path -eq "/api/config" -and $ctx.Request.HttpMethod -eq "GET") {
        $cfg = [ordered]@{ defaultAirports = @($script:DefaultAirports); defaultHours = $script:DefaultHours; timeDisplay = $script:TimeDisplay; fbnEnrich = $script:FbnEnrichEnabled }
        Send-Response $ctx ($cfg | ConvertTo-Json -Compress) "application/json; charset=utf-8"
    }
    elseif ($path -eq "/api/config" -and $ctx.Request.HttpMethod -eq "POST") {
        try {
            $reader = New-Object System.IO.StreamReader($ctx.Request.InputStream, [System.Text.Encoding]::UTF8)
            $body   = $reader.ReadToEnd()
            $cfg    = $body | ConvertFrom-Json
            $aps    = @($cfg.defaultAirports |
                        Where-Object { $_ -match '^[A-Za-z]{3}$' } |
                        ForEach-Object { $_.ToUpper() })
            $hrs    = [int]$cfg.defaultHours
            if ($hrs -lt 1 -or $hrs -gt 168) { $hrs = $script:DefaultHours }
            $td  = "$($cfg.timeDisplay)"
            if ($td -notin @("local","airport","utc")) { $td = $script:TimeDisplay }
            $fbn = if ($null -ne $cfg.fbnEnrich) { [bool]$cfg.fbnEnrich } else { $script:FbnEnrichEnabled }
            $script:DefaultAirports  = $aps
            $script:DefaultHours     = $hrs
            $script:TimeDisplay      = $td
            $script:FbnEnrichEnabled = $fbn
            # Invalidate schedule cache so next fetch uses new settings
            $script:ScheduleCache.Clear()
            [ordered]@{ defaultAirports = $aps; defaultHours = $hrs; timeDisplay = $td; fbnEnrich = $fbn } |
                ConvertTo-Json -Compress | Set-Content $CONFIG_FILE -Encoding UTF8
            $script:HTML = Build-Html
            Write-Host "  Config saved: $($aps -join ', ')  /  ${hrs}h  /  time=$td  /  fbn=$fbn" -ForegroundColor Green
            Send-Response $ctx '{"ok":true}' "application/json; charset=utf-8"
        } catch {
            $msg = $_.Exception.Message -replace '"','\"'
            Send-Response $ctx "{`"error`":`"$msg`"}" "application/json; charset=utf-8" 500
            Write-Host "  Config POST error: $_" -ForegroundColor Red
        }
    }
    elseif ($path -eq "/favicon.svg") {
        Send-Response $ctx $FAVICON_SVG "image/svg+xml"
    }
    elseif ($path -eq "/" -or $path -eq "/index.html") {
        Send-Response $ctx $script:HTML "text/html; charset=utf-8"
    }
    elseif ($path -eq "/favicon.ico") {
        Send-Response $ctx "" "image/x-icon" 204
    }
    else {
        Send-Response $ctx "Not found" "text/plain" 404
    }
}

$asyncResult = $null
try {
    while ($listener.IsListening -and -not $script:ShouldStop) {
        # Check heartbeat -- shut down if browser has been gone for too long
        if (([datetime]::UtcNow - $script:LastPing).TotalSeconds -gt $PING_TIMEOUT_SEC) {
            Write-Host "`nNo browser activity for $PING_TIMEOUT_SEC seconds -- shutting down." -ForegroundColor Yellow
            break
        }

        # Non-blocking wait: begin async accept, wait up to 10 s, then re-check heartbeat
        if ($null -eq $asyncResult) {
            $asyncResult = $listener.BeginGetContext($null, $null)
        }

        if (-not $asyncResult.AsyncWaitHandle.WaitOne(10000)) { continue }
        if (-not $listener.IsListening) { break }

        $ctx = $null
        try   { $ctx = $listener.EndGetContext($asyncResult) } catch { $asyncResult = $null; continue }
        $asyncResult = $null

        $script:LastPing = [datetime]::UtcNow   # any request = browser alive

        Invoke-Request $ctx
    }
}
finally {
    $listener.Stop()
    $listener.Close()
    Write-Host "`nFlight Dashboard stopped." -ForegroundColor DarkGray
}
