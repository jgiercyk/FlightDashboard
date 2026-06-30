#Requires -Version 5.1
# FlightDashboard-Shared.ps1  --  Common utilities dot-sourced by every script in this project.
# Provides: $script:AIRPORT_TZ, Get-AirportTz, ConvertTo-FlatObject

$script:AIRPORT_TZ = @{
    # Eastern (UTC-5 / EDT UTC-4)
    "ATL"="Eastern Standard Time"; "GSP"="Eastern Standard Time"
    "GMU"="Eastern Standard Time"; "GYH"="Eastern Standard Time"
    "CLT"="Eastern Standard Time"; "JFK"="Eastern Standard Time"
    "LGA"="Eastern Standard Time"; "EWR"="Eastern Standard Time"
    "BOS"="Eastern Standard Time"; "DCA"="Eastern Standard Time"
    "IAD"="Eastern Standard Time"; "BWI"="Eastern Standard Time"
    "PHL"="Eastern Standard Time"; "MIA"="Eastern Standard Time"
    "FLL"="Eastern Standard Time"; "MCO"="Eastern Standard Time"
    "TPA"="Eastern Standard Time"; "PIE"="Eastern Standard Time"
    "RSW"="Eastern Standard Time"; "SRQ"="Eastern Standard Time"
    "PBI"="Eastern Standard Time"; "JAX"="Eastern Standard Time"
    "SAV"="Eastern Standard Time"; "CHS"="Eastern Standard Time"
    "ILM"="Eastern Standard Time"; "AVL"="Eastern Standard Time"
    "RDU"="Eastern Standard Time"; "GSO"="Eastern Standard Time"
    "ORF"="Eastern Standard Time"; "RIC"="Eastern Standard Time"
    "CLE"="Eastern Standard Time"; "PIT"="Eastern Standard Time"
    "BUF"="Eastern Standard Time"; "ROC"="Eastern Standard Time"
    "SYR"="Eastern Standard Time"; "ALB"="Eastern Standard Time"
    "DTW"="Eastern Standard Time"; "GRR"="Eastern Standard Time"
    "FNT"="Eastern Standard Time"; "LAN"="Eastern Standard Time"
    "CVG"="Eastern Standard Time"; "CMH"="Eastern Standard Time"
    "DAY"="Eastern Standard Time"; "TOL"="Eastern Standard Time"
    "IND"="Eastern Standard Time"; "SBN"="Eastern Standard Time"
    "TYS"="Eastern Standard Time"; "TRI"="Eastern Standard Time"
    "CHA"="Eastern Standard Time"
    "TEB"="Eastern Standard Time"
    "YYZ"="Eastern Standard Time";  "YOW"="Eastern Standard Time"
    "YUL"="Eastern Standard Time";  "YQB"="Eastern Standard Time"
    # Central (UTC-6 / CDT UTC-5)
    "ORD"="Central Standard Time";  "MDW"="Central Standard Time"
    "MKE"="Central Standard Time";  "MSP"="Central Standard Time"
    "MCI"="Central Standard Time";  "STL"="Central Standard Time"
    "DSM"="Central Standard Time";  "OMA"="Central Standard Time"
    "LNK"="Central Standard Time";  "FSD"="Central Standard Time"
    "BIS"="Central Standard Time";  "FAR"="Central Standard Time"
    "GFK"="Central Standard Time";  "RAP"="Central Standard Time"
    "DFW"="Central Standard Time";  "DAL"="Central Standard Time"
    "IAH"="Central Standard Time";  "HOU"="Central Standard Time"
    "SAT"="Central Standard Time";  "AUS"="Central Standard Time"
    "AMA"="Central Standard Time";  "LBB"="Central Standard Time"
    "MAF"="Central Standard Time";  "CRP"="Central Standard Time"
    "MSY"="Central Standard Time";  "BTR"="Central Standard Time"
    "LFT"="Central Standard Time";  "SHV"="Central Standard Time"
    "MLU"="Central Standard Time";  "JAN"="Central Standard Time"
    "GPT"="Central Standard Time";  "MOB"="Central Standard Time"
    "BHM"="Central Standard Time";  "HSV"="Central Standard Time"
    "MGM"="Central Standard Time";  "TUL"="Central Standard Time"
    "OKC"="Central Standard Time";  "XNA"="Central Standard Time"
    "LIT"="Central Standard Time";  "SGF"="Central Standard Time"
    "BNA"="Central Standard Time";  "MEM"="Central Standard Time"
    "YWG"="Central Standard Time";  "YXE"="Central Standard Time"
    # Mountain (UTC-7 / MDT UTC-6)
    "DEN"="Mountain Standard Time"; "COS"="Mountain Standard Time"
    "GJT"="Mountain Standard Time"; "DRO"="Mountain Standard Time"
    "SLC"="Mountain Standard Time"; "BOI"="Mountain Standard Time"
    "IDA"="Mountain Standard Time"; "PIH"="Mountain Standard Time"
    "TWF"="Mountain Standard Time"; "BZN"="Mountain Standard Time"
    "MSO"="Mountain Standard Time"; "GTF"="Mountain Standard Time"
    "BIL"="Mountain Standard Time"; "HLN"="Mountain Standard Time"
    "ABQ"="Mountain Standard Time"; "ELP"="Mountain Standard Time"
    "JAC"="Mountain Standard Time"; "CPR"="Mountain Standard Time"
    "RIW"="Mountain Standard Time"; "CYS"="Mountain Standard Time"
    "YYC"="Mountain Standard Time"; "YEG"="Mountain Standard Time"
    "YZF"="Mountain Standard Time"
    # Arizona: Mountain, no DST (UTC-7 year-round)
    "PHX"="US Mountain Standard Time"; "TUS"="US Mountain Standard Time"
    "FLG"="US Mountain Standard Time"; "YUM"="US Mountain Standard Time"
    "PRC"="US Mountain Standard Time"; "GCN"="US Mountain Standard Time"
    # Pacific (UTC-8 / PDT UTC-7)
    "LAX"="Pacific Standard Time"; "SFO"="Pacific Standard Time"
    "SEA"="Pacific Standard Time"; "SAN"="Pacific Standard Time"
    "LAS"="Pacific Standard Time"; "PDX"="Pacific Standard Time"
    "SJC"="Pacific Standard Time"; "OAK"="Pacific Standard Time"
    "SMF"="Pacific Standard Time"; "BUR"="Pacific Standard Time"
    "ONT"="Pacific Standard Time"; "LGB"="Pacific Standard Time"
    "SNA"="Pacific Standard Time"; "RNO"="Pacific Standard Time"
    "FAT"="Pacific Standard Time"; "GEG"="Pacific Standard Time"
    "EUG"="Pacific Standard Time"; "MFR"="Pacific Standard Time"
    "RDM"="Pacific Standard Time"; "YKM"="Pacific Standard Time"
    "PSC"="Pacific Standard Time"; "BLI"="Pacific Standard Time"
    "YVR"="Pacific Standard Time"; "YXY"="Pacific Standard Time"
    # Alaska (UTC-9 / AKDT UTC-8)
    "ANC"="Alaskan Standard Time"; "FAI"="Alaskan Standard Time"
    "JNU"="Alaskan Standard Time"; "KTN"="Alaskan Standard Time"
    "SIT"="Alaskan Standard Time"; "ADQ"="Alaskan Standard Time"
    "BET"="Alaskan Standard Time"; "OME"="Alaskan Standard Time"
    "CDV"="Alaskan Standard Time"; "OTZ"="Alaskan Standard Time"
    # Hawaii: no DST (UTC-10 year-round)
    "HNL"="Hawaiian Standard Time"; "OGG"="Hawaiian Standard Time"
    "KOA"="Hawaiian Standard Time"; "ITO"="Hawaiian Standard Time"
    "LIH"="Hawaiian Standard Time"
    # Canada Atlantic / Newfoundland
    "YHZ"="Atlantic Standard Time"; "YQM"="Atlantic Standard Time"
    "YYT"="Newfoundland Standard Time"
    # UK & Ireland
    "LHR"="GMT Standard Time"; "LGW"="GMT Standard Time"
    "LTN"="GMT Standard Time"; "STN"="GMT Standard Time"
    "BHX"="GMT Standard Time"; "MAN"="GMT Standard Time"
    "EDI"="GMT Standard Time"; "GLA"="GMT Standard Time"
    "DUB"="GMT Standard Time"; "BFS"="GMT Standard Time"
    # Western Europe CET/CEST (UTC+1/UTC+2)
    "CDG"="W. Europe Standard Time"; "ORY"="W. Europe Standard Time"
    "AMS"="W. Europe Standard Time"; "BRU"="W. Europe Standard Time"
    "FRA"="W. Europe Standard Time"; "MUC"="W. Europe Standard Time"
    "ZRH"="W. Europe Standard Time"; "VIE"="W. Europe Standard Time"
    "BCN"="W. Europe Standard Time"; "MAD"="W. Europe Standard Time"
    "FCO"="W. Europe Standard Time"; "MXP"="W. Europe Standard Time"
    "LIN"="W. Europe Standard Time"; "ARN"="W. Europe Standard Time"
    "OSL"="W. Europe Standard Time"; "CPH"="W. Europe Standard Time"
    "HEL"="FLE Standard Time"
    "LIS"="GMT Standard Time"; "OPO"="GMT Standard Time"
    # Mexico
    "MEX"="Central Standard Time (Mexico)"
    "GDL"="Central Standard Time (Mexico)"
    "MTY"="Central Standard Time (Mexico)"
    "CUN"="Eastern Standard Time"
    "TIJ"="Pacific Standard Time (Mexico)"
    "SJD"="Mountain Standard Time (Mexico)"
    # Caribbean (UTC-4 no DST)
    "SJU"="SA Western Standard Time"; "BQN"="SA Western Standard Time"
    "STT"="SA Western Standard Time"; "STX"="SA Western Standard Time"
    "MBJ"="SA Western Standard Time"; "KIN"="SA Western Standard Time"
    "NAS"="Eastern Standard Time"
}

function Get-AirportTz {
    param([string]$IataCode)
    $name = $script:AIRPORT_TZ[$IataCode.ToUpper()]
    if (-not $name) { return [TimeZoneInfo]::Utc }
    try   { return [TimeZoneInfo]::FindSystemTimeZoneById($name) }
    catch { return [TimeZoneInfo]::Utc }
}

function ConvertTo-FlatObject {
    param($Obj, [string]$Prefix = "")
    $out = [ordered]@{}
    if ($null -eq $Obj) { return $out }
    if ($Obj -is [System.Management.Automation.PSCustomObject]) {
        foreach ($p in $Obj.PSObject.Properties) {
            $key = if ($Prefix) { "$Prefix.$($p.Name)" } else { $p.Name }
            $val = $p.Value
            if ($null -eq $val) {
                $out[$key] = ""
            } elseif ($val -is [System.Management.Automation.PSCustomObject]) {
                $sub = ConvertTo-FlatObject -Obj $val -Prefix $key
                foreach ($k in $sub.Keys) { $out[$k] = $sub[$k] }
            } elseif ($val -is [System.Collections.IEnumerable] -and $val -isnot [string]) {
                $i = 0
                foreach ($item in $val) {
                    $sub = ConvertTo-FlatObject -Obj $item -Prefix "${key}[$i]"
                    foreach ($k in $sub.Keys) { $out[$k] = $sub[$k] }
                    $i++; if ($i -ge 3) { break }
                }
                if ($i -eq 0) { $out[$key] = "(empty)" }
            } else {
                $out[$key] = "$val"
            }
        }
    } else {
        $out[$Prefix] = "$Obj"
    }
    return $out
}
