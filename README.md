# Flight Dashboard

A local web dashboard that displays live departure and arrival data for any airport,
powered by the **AeroDataBox** API via RapidAPI.

---

## What It Does

- Shows upcoming departures and arrivals for one or more airports in a dark-mode browser dashboard
- Color-codes flights by urgency (60 min / 30 min / 15 min)
- Auto-refreshes on a schedule you choose
- Lets you save your preferred airports so they load automatically every time
- Runs entirely on your own machine -- no cloud accounts, no subscriptions beyond the API key

---

## Requirements

- Windows 10 or Windows 11
- PowerShell 5.1 (included with Windows -- no install needed)
- A modern browser (Edge, Chrome, Firefox)
- A free RapidAPI account with AeroDataBox access (see below)

---

## Step 1 -- Get a Free API Key

Flight data comes from **AeroDataBox** via **RapidAPI**. There is a free plan that
covers typical personal use.

1. Go to **https://rapidapi.com** and create a free account (or log in).
2. In the search bar, search for **AeroDataBox**.
3. Click the **AeroDataBox** API listed under the publisher *aedbx*.
4. Click **Pricing** and subscribe to the **Basic / Free** plan.
   - The free tier includes a set number of API calls per month at no cost.
   - No credit card is required for the free plan.
5. After subscribing, click any endpoint (e.g., "Flights at airport by IATA")
   and look at the code snippet panel on the right side.
   Your key appears as the value of **X-RapidAPI-Key**.
6. Copy that key -- it looks something like: `a1b2c3d4e5msh...`

> **Keep your key private.** Anyone with your key can consume your free quota.

---

## Step 2 -- Install

Right-click **Install-FlightDashboard.ps1** and choose **Run with PowerShell**,
or open a PowerShell window and run:

```
cd "path\to\FlightDashboard-Setup"
.\Install-FlightDashboard.ps1
```

No administrator rights are required.

The installer will:

1. Ask where to install (default: your AppData\Local\FlightDashboard folder)
2. Ask for your RapidAPI key and save it as a permanent environment variable
3. Copy the program files to the install location
4. Create a **Flight Dashboard** shortcut on your desktop

---

## Step 3 -- Launch

Double-click the **Flight Dashboard** icon on your desktop.

- A small console window appears briefly (minimized), then your browser opens.
- The dashboard loads with your default airports pre-selected.
- Click **Refresh** or wait for auto-refresh.

**To close:** close the browser tab or window. The background server shuts down
automatically within a few seconds.

---

## Using the Dashboard

### Top Bar Controls

  Airports checkboxes  Toggle which airports are included in the current fetch
  + GMU, CLT ...       Type extra IATA codes (comma-separated) for a one-time fetch
  Hours dropdown       Look-ahead window: 3 h / 6 h / 12 h / 24 h / 48 h / 72 h
  Auto every           Enable auto-refresh and set the interval (1 min to 30 min)
  Settings             Add or remove airports from your saved defaults
  Refresh              Manually trigger a data fetch right now


### Tabs

- **Up Next** -- All flights across selected airports within your chosen window
  (15 / 30 / 60 min), with direction and airport filters.
- **Airport tabs** (GMU, GSP, etc.) -- Per-airport view with collapsible
  Departures and Arrivals tables. Click any section header to collapse it.


### Color Key

  Orange         Flight within 60 minutes
  Red            Flight within 30 minutes
  Bold red       Flight within 15 minutes
  Gray / dimmed  Flight already departed or arrived


### Saving Your Default Airports

1. Click **Settings** in the top bar.
2. Click the **x** on any chip to remove that airport from your defaults.
3. Type a 3-letter IATA code and press **Enter** (or click **+ Add**) to add one.
4. Click **Save & Reload**.

Your defaults are written to **config.json** in the install folder and survive
program restarts.

---

## Common Airport Codes

  GSP  Greenville-Spartanburg International
  GMU  Greenville Downtown Airport
  GYH  Donaldson Field (Greer, SC)
  CLT  Charlotte Douglas International
  ATL  Hartsfield-Jackson Atlanta International
  JFK  John F. Kennedy International (New York)
  ORD  O'Hare International (Chicago)
  DFW  Dallas/Fort Worth International
  LAX  Los Angeles International
  MIA  Miami International

A full list of IATA codes is searchable at https://www.iata.org/en/publications/directories/code-search/

---

## Troubleshooting

**"RAPIDAPI_KEY environment variable is not set"**

  The key is missing from your environment. Open PowerShell and run:

    [System.Environment]::SetEnvironmentVariable("RAPIDAPI_KEY","your-key-here","User")

  Then restart the dashboard via the desktop shortcut (the shortcut picks up the
  saved variable; an open terminal window may not).

**Browser opens but shows no flights / fetch error**

  - Confirm your RapidAPI subscription is active (rapidapi.com -> My Apps).
  - Check that your free monthly quota has not been exceeded.
  - Try a major hub airport (ATL, CLT) to rule out a coverage gap for smaller fields.

**"Could not start listener on port 8080"**

  Another program is using port 8080. Launch on a different port:

    cd "%LOCALAPPDATA%\FlightDashboard"
    powershell -ExecutionPolicy Bypass -File Start-FlightServer.ps1 -Port 9090

**Times look wrong**

  AeroDataBox returns times in local airport time even though the field is labeled
  "utc". Times displayed are always the local time at the queried airport.

---

## Uninstalling

Run **Uninstall-FlightDashboard.ps1** from the install folder, or open PowerShell:

  powershell -ExecutionPolicy Bypass -File "%LOCALAPPDATA%\FlightDashboard\Uninstall-FlightDashboard.ps1"

The uninstaller removes the program folder, desktop shortcut, and registry record.
It also offers to remove the RAPIDAPI_KEY environment variable.

---

## Files Installed

  Start-FlightServer.ps1        Main dashboard -- what the shortcut launches
  Get-FlightData.ps1            Export flight data to an Excel spreadsheet
  Test-FlightApiFields.ps1      Inspect raw API response fields for an airport
  Uninstall-FlightDashboard.ps1 Removes the installation
  README.md                     This file
  config.json                   Saved airport/window preferences (created on first Settings save)
