#Requires -Version 5.1
<#
.SYNOPSIS
    Makes one AeroDataBox call and dumps every response header, so we can see
    exactly what quota / rate-limit data RapidAPI returns.
#>
$key = [System.Environment]::GetEnvironmentVariable('RAPIDAPI_KEY','User')
if (-not $key) { $key = $env:RAPIDAPI_KEY }
if (-not $key) { Write-Host "ERROR: RAPIDAPI_KEY not set." -ForegroundColor Red; exit 1 }

$headers = @{ 'x-rapidapi-key' = $key; 'x-rapidapi-host' = 'aerodatabox.p.rapidapi.com' }

# A cheap single-airport call with a 1-hour window -- minimal unit cost
$from = [datetime]::UtcNow.ToString("yyyy-MM-ddTHH:mm")
$to   = [datetime]::UtcNow.AddHours(1).ToString("yyyy-MM-ddTHH:mm")
$fromEnc = $from.Replace(":", "%3A")
$toEnc   = $to.Replace(":", "%3A")
$url = "https://aerodatabox.p.rapidapi.com/flights/airports/iata/GSP/$fromEnc/$toEnc" +
       "?withLeg=false&direction=Both&withCancelled=false&withCodeshared=false" +
       "&withCargo=false&withPrivate=false&withLocation=false"

Write-Host ""
Write-Host "  Calling: $url" -ForegroundColor DarkGray
Write-Host ""

try {
    $wr = Invoke-WebRequest -Uri $url -Method GET -Headers $headers -UseBasicParsing -ErrorAction Stop

    Write-Host "  HTTP $($wr.StatusCode)  ($($wr.Content.Length) bytes)" -ForegroundColor Green
    Write-Host ""
    Write-Host "  ALL response headers:" -ForegroundColor Cyan
    $wr.Headers.Keys | Sort-Object | ForEach-Object {
        Write-Host ("  {0,-48} {1}" -f $_, $wr.Headers[$_])
    }

    Write-Host ""
    Write-Host "  Rate / quota headers only:" -ForegroundColor Yellow
    $wr.Headers.Keys | Where-Object { $_ -match 'limit|quota|rate|remain|reset|unit|credit' } | Sort-Object | ForEach-Object {
        Write-Host ("  {0,-48} {1}" -f $_, $wr.Headers[$_]) -ForegroundColor Yellow
    }

} catch {
    $sc = 0; try { $sc = [int]$_.Exception.Response.StatusCode } catch {}
    Write-Host "  HTTP $sc  $($_.Exception.Message)" -ForegroundColor Red
    try {
        $stream = $_.Exception.Response.GetResponseStream()
        $body   = (New-Object System.IO.StreamReader($stream)).ReadToEnd()
        Write-Host "  Body: $body" -ForegroundColor Yellow
    } catch {}
    Write-Host ""
    Write-Host "  Error response headers:" -ForegroundColor Yellow
    try {
        $hdrs = $_.Exception.Response.Headers
        $hdrs | ForEach-Object { Write-Host "  $_ : $($hdrs[$_])" -ForegroundColor Yellow }
    } catch {}
}
Write-Host ""
