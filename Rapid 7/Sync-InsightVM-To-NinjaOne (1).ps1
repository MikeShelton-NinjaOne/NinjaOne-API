<#
    Sync-InsightVM-To-NinjaOne.ps1

    WHAT THIS SCRIPT DOES
    ----------------------
    1. Connects to Rapid7 InsightVM (Insight Platform) using an API key and pulls the
       current list of vulnerabilities (CVEs) found on your assets.
    2. Throws out anything below the severity level you set below.
    3. Builds a CSV file in the format NinjaOne's Rapid7 Vulnerability Importer expects.
    4. Logs into NinjaOne and uploads that CSV into the Scan Group you specify.
    5. Writes a plain-English log entry so you can see what happened on each run.

    Every time this runs, it uploads the FULL current list of qualifying CVEs.
    NinjaOne always shows the data from the most recent upload, so you don't need
    to worry about old CVEs piling up or duplicating - each run replaces the last.

    REQUIREMENTS (one-time, before this script will work)
    --------------------------------------------------------
    This script needs PowerShell 7 or newer (not the older "PowerShell 5.1" that comes
    built into Windows). If you're not sure which you have, open a PowerShell window
    and type: $PSVersionTable.PSVersion
    If the first number is less than 7, download PowerShell 7 from Microsoft
    (search "install PowerShell 7 Windows") and run this script with that instead.

    ONE-TIME SETUP CHECKLIST (do all of this before running the script for the first time)
    -------------------------------------------------------------------------------------
    [ ] In Rapid7: create an API key.
        Log in at https://insight.rapid7.com and go to Administration.
          - Organization key (recommended): Administrator API Keys > Generate New
            Organization Key. Only platform or organization administrators can create
            one. It is not tied to a single user and covers the whole organization.
          - User key: User API Keys > Generate New User Key. It can only do what the
            user who owns it can do, so that user must be able to read asset data in
            InsightVM (for example the Asset Owner, Security Manager or Site Owner roles).
        Select your organization, give the key a name, and save. Copy the key right
        away - Rapid7 only shows it once.
        (Steps per Rapid7: https://docs.rapid7.com/insight/managing-platform-api-keys/)
        Note which region your Rapid7 account is in (us, us2, us3, eu, ca, au or ap)
        - you'll need it below.

    [ ] In NinjaOne: create an OAuth API app.
        Go to Administration > Apps > API > Client App IDs > Add.
        Choose "API Services (machine-to-machine)" as the platform.
        Under Scopes, make sure "Monitoring" and "Management" are both checked.
        Save it, then copy the Client ID and Client Secret it gives you - you'll
        only be able to see the Secret once, so copy it somewhere safe right away.

    [ ] In NinjaOne: enable the Rapid7 Vulnerability Importer app.
        Go to Administration > Apps > Installed (or "Add Apps" if you don't see it),
        find Rapid7, and click Enable.

    [ ] In NinjaOne: create the Scan Group you want this script to update.
        Inside the Rapid7 app, go to the Scan Groups tab and click Create scan group.
        Give it a name (e.g. "Rapid7 - All Servers") and finish the setup wizard.
        Note the Scan Group ID shown for it - you'll need that number below.
        (This is a one-time manual step. After that, the script can update it via API.)

    Once all of that is done, fill in the settings below and you're ready to run it.
#>


# ======================================================================================
#  YOUR SETTINGS  -  This is the ONLY part of the file you should need to change.
#  Type your values between the quotation marks, then save the file.
#  WARNING: this file will contain your secrets. Do NOT upload it to GitHub (or share
#  it) with your real API key / Client Secret typed in.
# ======================================================================================

# --- Rapid7 connection ---

# Which Rapid7 region your account is hosted in. There is NO default: the script will
# not run until you type one of the values below between the quotation marks.
# This must match your account. A wrong region can mean the key is rejected or that
# no assets come back. If you are not sure which region you are in, ask your Rapid7
# administrator.
#
#   us   = United States
#   us2  = United States 2
#   us3  = United States 3
#   eu   = Europe
#   ca   = Canada
#   au   = Australia
#   ap   = Japan / Asia-Pacific
$Rapid7Region = ""

# The Rapid7 API key you created in the one-time setup checklist above.
# There is no username or password - the API key is all Rapid7 needs.
$Rapid7ApiKey = "your-rapid7-api-key"


# --- NinjaOne connection ---

# Which NinjaOne cloud your account lives in. This must match where you log in to
# NinjaOne. Pick ONE of the lines below by removing the "#" in front of it, and put
# a "#" in front of the others.
$NinjaOneBaseURL = "app.ninjarmm.com"      # US (default)
# $NinjaOneBaseURL = "us2.ninjarmm.com"    # US2
# $NinjaOneBaseURL = "eu.ninjarmm.com"     # Europe / Middle East
# $NinjaOneBaseURL = "ca.ninjarmm.com"     # Canada
# $NinjaOneBaseURL = "oc.ninjarmm.com"     # Australia / Oceania

# The Client ID and Client Secret from the NinjaOne API app you created in the
# one-time setup checklist above.
$NinjaOneClientID     = "your-ninjaone-client-id"
$NinjaOneClientSecret = "your-ninjaone-client-secret"

# The ID number of the Scan Group you created in NinjaOne (see setup checklist above).
# This must already exist - the script updates it, it does not create it.
# Example: 1234
$NinjaOneScanGroupID = 1234


# --- What to sync ---

# Only CVEs with a CVSS severity score at or above this number will be sent to NinjaOne.
# A higher number means fewer, more serious CVEs get synced.
#   10.0 = only the most critical CVEs
#    7.0 = "high" severity and above (a common starting point)
#    0.0 = sync everything, no filtering
$MinimumCVSSSeverity = 7.0

# How NinjaOne should identify which device each CVE belongs to.
# Most people should leave this as "Hostname". If your NinjaOne Scan Group was set up
# to match devices by IP address instead, change this to "IPAddress".
#   "Hostname"   - matches devices by computer name
#   "IPAddress"  - matches devices by IP address
$DeviceIdField = "Hostname"

# Where this script should write its log file. The default writes a file called
# sync-log.txt in the same folder as this script.
$LogFilePath = ".\sync-log.txt"


# ======================================================================================
#  DO NOT EDIT BELOW THIS LINE
#  Everything past this point is the part that does the actual work. You shouldn't
#  need to change anything below here unless you're comfortable with PowerShell.
# ======================================================================================

$ErrorActionPreference = "Stop"

# A relative log path (like the default ".\sync-log.txt") is resolved against the folder
# this script is saved in, NOT the folder PowerShell happens to be sitting in
# (which can be C:\Windows\System32). A full path is used exactly as typed.
if (-not [System.IO.Path]::IsPathRooted($LogFilePath)) {
    $baseFolder = if ($PSScriptRoot) { $PSScriptRoot } else { $env:TEMP }
    $LogFilePath = Join-Path -Path $baseFolder -ChildPath $LogFilePath
}
$logFolder = Split-Path -Path $LogFilePath -Parent
if (-not (Test-Path -Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
}
$csvPath = Join-Path -Path $logFolder -ChildPath "insightvm-export.csv"

# Stop early, with a clear message, if the region is not one Rapid7 uses.
$ValidRegions = @("us", "us2", "us3", "eu", "ca", "au", "ap")
$Rapid7Region = "$Rapid7Region".Trim().ToLower()
if ([string]::IsNullOrWhiteSpace($Rapid7Region)) {
    throw "No Rapid7 region is set. Open the script, find the line starting with `$Rapid7Region in the YOUR SETTINGS section, and type your region between the quotation marks. Choose one of: $($ValidRegions -join ', ')"
}
if ($Rapid7Region -notin $ValidRegions) {
    throw "Rapid7Region '$Rapid7Region' is not valid. Choose one of: $($ValidRegions -join ', ')"
}

# Rapid7's cloud API address for your region.
$InsightVMBaseURL = "https://$Rapid7Region.api.insight.rapid7.com/vm/v4/integration"

# ---------------------------------------------------------------------------------
# Small helper: writes a timestamped line to both the screen and the log file.
# ---------------------------------------------------------------------------------
function Write-Log {
    param([string]$Message)
    $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Message
    Write-Host $line
    Add-Content -Path $LogFilePath -Value $line
}

# ---------------------------------------------------------------------------------
# Builds the API key header Rapid7's API expects.
# ---------------------------------------------------------------------------------
function Get-InsightVMHeaders {
    return @{
        "X-Api-Key"    = $Rapid7ApiKey
        "Accept"       = "application/json"
        "Content-Type" = "application/json"
    }
}

# ---------------------------------------------------------------------------------
# Runs a Rapid7 "search" request and keeps asking for the next page (using the
# cursor Rapid7 hands back) until there isn't one. Returns every record found.
# ---------------------------------------------------------------------------------
function Invoke-InsightVMSearch {
    param(
        [string]$Path,
        [string]$ExtraQuery = "",
        # Optional: reduces each record as it arrives (used to keep only the fields we
        # need from the very large vulnerability list).
        [scriptblock]$Transform = $null
    )

    $headers = Get-InsightVMHeaders
    # A List is used instead of "+=" on an array, which gets slower with every page
    # because PowerShell copies the whole array each time.
    $allRecords = [System.Collections.Generic.List[object]]::new()
    $cursor = $null
    $previousCursor = $null
    $pageSize = 500
    $pageNumber = 0

    do {
        $pageNumber++
        $url = "$InsightVMBaseURL/$Path`?size=$pageSize"
        if ($ExtraQuery) { $url += "&$ExtraQuery" }
        if ($cursor)     { $url += "&cursor=" + [uri]::EscapeDataString($cursor) }

        # If Rapid7 sends back an EMPTY page while still saying there are more pages,
        # ask for the same page again (up to 3 more times) before giving up.
        $attempt = 0
        do {
            $attempt++
            $timer = [System.Diagnostics.Stopwatch]::StartNew()
            # 120-second limit per request so a stalled call fails loudly instead of
            # hanging for hours.
            $response = Invoke-RestMethod -Uri $url -Headers $headers -Method Post -Body "{}" -TimeoutSec 120
            $timer.Stop()

            $records = @($response.data) | Where-Object { $null -ne $_ }
            $emptyButMore = (@($records).Count -eq 0) -and $response.metadata.cursor -and ($null -ne $response.metadata.totalPages) -and ($pageNumber -lt [int]$response.metadata.totalPages)
            if ($emptyButMore -and $attempt -lt 4) {
                Write-Log "  [$Path] page $pageNumber came back empty, but Rapid7 reports $($response.metadata.totalPages) pages in total. Waiting 15 seconds and asking again (retry $attempt of 3)..."
                Start-Sleep -Seconds 15
            }
        } while ($emptyButMore -and $attempt -lt 4)

        foreach ($r in $records) {
            if ($Transform) { $allRecords.Add((& $Transform $r)) } else { $allRecords.Add($r) }
        }
        $previousCursor = $cursor
        $cursor = $response.metadata.cursor

        # Log what Rapid7 actually sent back, so an empty result can be explained.
        $totalResources = $response.metadata.totalResources
        $totalPages     = $response.metadata.totalPages
        Write-Log ("  [{0}] page {1}: {2} records returned in {3:N1}s (Rapid7 reports totalResources={4}, totalPages={5}, more pages: {6})" -f $Path, $pageNumber, @($records).Count, $timer.Elapsed.TotalSeconds, $(if ($null -ne $totalResources) { $totalResources } else { "not reported" }), $(if ($null -ne $totalPages) { $totalPages } else { "not reported" }), $(if ($cursor) { "yes" } else { "no" }))

        if (@($records).Count -eq 0 -and $pageNumber -eq 1) {
            # First page empty: show the shape of the response to help diagnose why.
            $topLevelNames = ($response.PSObject.Properties.Name) -join ", "
            Write-Log "  [$Path] First page was empty. The response contained these top-level fields: $topLevelNames"
        }

        if ($cursor -and $cursor -eq $previousCursor) {
            Write-Log "  [$Path] Rapid7 returned the same cursor twice - stopping paging to avoid an endless loop."
            break
        }
    } while (@($records).Count -gt 0 -and $cursor)

    # Tell the person plainly if Rapid7 said there were more records than we received.
    if ($null -ne $totalResources -and $allRecords.Count -lt [int]$totalResources) {
        Write-Log "  [$Path] WARNING: received $($allRecords.Count) records but Rapid7 reported totalResources=$totalResources. The list may be incomplete."
    }

    return $allRecords
}

# ---------------------------------------------------------------------------------
# Pulls every asset from InsightVM. In Rapid7's cloud API, each asset already comes
# back with its vulnerability findings attached, so there is no separate
# per-asset request.
# ---------------------------------------------------------------------------------
function Get-InsightVMAssets {
    # includeSame=true asks Rapid7 to include findings that haven't changed,
    # not only new ones.
    return Invoke-InsightVMSearch -Path "assets" -ExtraQuery "includeSame=true"
}

# ---------------------------------------------------------------------------------
# Pulls the full list of vulnerability definitions (CVE number(s) and CVSS severity)
# once, and stores them in memory by vulnerability ID so each one can be looked up
# instantly for every device it appears on.
# ---------------------------------------------------------------------------------
$script:VulnDetailCache = @{}

function Initialize-InsightVMVulnerabilityDetails {
    # Rapid7 has tens of thousands of vulnerability definitions (81,631 when checked),
    # each with long reference lists. Only the four fields this script uses are kept.
    $slim = {
        param($v)
        [PSCustomObject]@{
            id            = $v.id
            cves          = $v.cves
            cvss_v3_score = $v.cvss_v3_score
            cvss_v2_score = $v.cvss_v2_score
        }
    }
    $vulns = Invoke-InsightVMSearch -Path "vulnerabilities" -Transform $slim
    foreach ($v in $vulns) {
        if ($v.id) { $script:VulnDetailCache[[string]$v.id] = $v }
    }
}

# ---------------------------------------------------------------------------------
# Logs into NinjaOne and returns a bearer token to use on the upload request.
# ---------------------------------------------------------------------------------
function Get-NinjaOneAccessToken {
    $tokenUrl = "https://$NinjaOneBaseURL/ws/oauth/token"
    $body = @{
        grant_type    = "client_credentials"
        client_id     = $NinjaOneClientID
        client_secret = $NinjaOneClientSecret
        scope         = "monitoring management"
    }

    $response = Invoke-RestMethod -Uri $tokenUrl -Method Post -Body $body -ContentType "application/x-www-form-urlencoded"
    return $response.access_token
}

# ---------------------------------------------------------------------------------
# Uploads the finished CSV file to the specified NinjaOne Scan Group.
# ---------------------------------------------------------------------------------
function Send-CsvToNinjaOne {
    param(
        [string]$AccessToken,
        [string]$CsvPath
    )

    $uploadUrl = "https://$NinjaOneBaseURL/api/v2/vulnerability/scan-groups/$NinjaOneScanGroupID/upload"
    $headers = @{ Authorization = "Bearer $AccessToken" }

    Invoke-RestMethod -Uri $uploadUrl -Headers $headers -Method Post -Form @{ csv = Get-Item -Path $CsvPath }
}

# ======================================================================================
#  MAIN - this is what actually runs when you double-click or execute the script.
# ======================================================================================

Write-Log "===== Starting InsightVM -> NinjaOne sync ====="

try {

    # --- Step 1: Pull assets and their vulnerability findings from InsightVM ---
    Write-Log "Connecting to Rapid7 (region: $Rapid7Region) and retrieving asset list..."
    try {
        Write-Log "Requesting assets from Rapid7..."
        $assets = @(Get-InsightVMAssets)
        # The vulnerability-definition pull returns every vulnerability Rapid7 can
        # assess (a very large list), so it is skipped when there are no assets.
        if ($assets.Count -gt 0) {
            Write-Log "Requesting vulnerability definitions from Rapid7 (this is a large list and can take a long time)..."
            Initialize-InsightVMVulnerabilityDetails
            Write-Log "Loaded $($script:VulnDetailCache.Count) vulnerability definitions."
        }
    }
    catch {
        Write-Log "COULD NOT CONNECT TO RAPID7. Things to check: is the Rapid7 region correct for your account, is the API key correct and still valid, and does the key's user have permission to read asset data? Details: $($_.Exception.Message)"
        throw
    }
    Write-Log "Found $($assets.Count) assets in InsightVM."
    if ($assets.Count -eq 0) {
        Write-Log "Rapid7 accepted the request but returned no assets. Rapid7's documentation says only assets the API key's user has access to are returned. Check the page lines above: if Rapid7 reports totalResources=0, that user can see no assets in the Insight Platform (or this account has no data there). If totalResources is above 0, the response shape differs from what this script expects. Nothing was uploaded to NinjaOne."
        Write-Log "===== Sync finished ====="
        return
    }

    # A List is used instead of "+=" on an array. With a very large number of findings,
    # "+=" copies the whole array on every append and becomes extremely slow.
    $rows = [System.Collections.Generic.List[object]]::new()
    $totalRawFindings = 0
    $statusCounts = @{}
    $assetsProcessed = 0

    # Counters so the log can explain where findings were dropped.
    $skippedNoDeviceId     = 0
    $assetsWithNoFindings  = 0
    $findingsNoDefinition  = 0
    $findingsBelowSeverity = 0
    $findingsNoCve         = 0
    $findingsNotActive     = 0

    foreach ($asset in $assets) {

        # Progress line so a long run doesn't look frozen.
        $assetsProcessed++
        if ($assetsProcessed % 500 -eq 0) {
            Write-Log "  Processing assets: $assetsProcessed of $($assets.Count) done, $($rows.Count) rows so far."
        }

        # Figure out which identifier to use for this device, based on your setting above.
        if ($DeviceIdField -eq "IPAddress") {
            $deviceId = $asset.ip
        }
        else {
            $deviceId = $asset.host_name
        }

        if ([string]::IsNullOrWhiteSpace($deviceId)) {
            # Skip assets that don't have the identifier you chose - there's nothing
            # useful to send NinjaOne for a device we can't identify.
            $skippedNoDeviceId++
            continue
        }

        # The asset already carries its findings. "new" and "same" are the findings
        # that are currently present; "remediated" (already fixed) is left out.
        $findings = @(@($asset.new) + @($asset.same) | Where-Object { $null -ne $_ })
        $totalRawFindings += $findings.Count
        if ($findings.Count -eq 0) { $assetsWithNoFindings++ }

        foreach ($finding in $findings) {
            # Count every status Rapid7 sends, so the log shows which values really occur.
            $status = "$($finding.status)".Trim().ToUpper()
            if ([string]::IsNullOrEmpty($status)) { $status = "(none)" }
            $statusCounts[$status] = 1 + [int]$statusCounts[$status]

            # Per Rapid7: NOT_VULNERABLE (also written "invulnerable") means the check
            # confirmed the asset is NOT vulnerable, and REMEDIATED means it is fixed.
            # Neither is an active finding, so neither is sent to NinjaOne.
            if ($status -eq "NOT_VULNERABLE" -or $status -eq "INVULNERABLE" -or $status -eq "REMEDIATED") {
                $findingsNotActive++
                continue
            }

            $detail =$script:VulnDetailCache[[string]$finding.vulnerability_id]
            if (-not $detail) { $findingsNoDefinition++; continue }

            $severity = $detail.cvss_v3_score
            if (-not $severity) { $severity = $detail.cvss_v2_score }
            if (-not $severity) { $severity = 0 }

            if ([double]$severity -lt $MinimumCVSSSeverity) {
                $findingsBelowSeverity++
                continue
            }

            # A single vulnerability entry can list more than one CVE ID. Rapid7 may
            # return them as a list or as one comma-separated piece of text, so
            # handle both.
            $cveIds = @()
            if ($detail.cves -is [string]) {
                $cveIds = $detail.cves -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ }
            }
            elseif ($detail.cves) {
                $cveIds = @($detail.cves)
            }

            if ($cveIds.Count -eq 0) {
                # Some vulnerabilities in InsightVM don't have a CVE assigned at all
                # (e.g. vendor-specific advisories) - skip those since NinjaOne's
                # importer is expecting a CVE ID.
                $findingsNoCve++
                continue
            }

            foreach ($cveId in $cveIds) {
                $rows.Add([PSCustomObject]@{
                    Vendor  = "Rapid7"
                    "Device ID" = $deviceId
                    "CVE ID"    = $cveId
                })
            }
        }
    }

    Write-Log "Pulled $totalRawFindings raw findings from InsightVM. $($rows.Count) rows remain after applying your severity filter ($MinimumCVSSSeverity+) and removing entries without a CVE ID or device identifier."
    Write-Log "Where things were dropped: $skippedNoDeviceId assets had no $DeviceIdField value; $assetsWithNoFindings assets had no current findings; $findingsNoDefinition findings had no matching vulnerability definition; $findingsBelowSeverity findings were below the severity filter; $findingsNoCve findings had no CVE ID; $findingsNotActive findings were not active (NOT_VULNERABLE or REMEDIATED)."
    $statusSummary = ($statusCounts.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ", "
    Write-Log "Finding statuses seen from Rapid7: $statusSummary"

    if ($rows.Count -eq 0) {
        Write-Log "No qualifying CVEs found - nothing to upload this run. Ending."
        Write-Log "===== Sync finished ====="
        return
    }

    # De-duplicate in case the same CVE shows up more than once for the same device
    # (this can happen if InsightVM reports the same finding under slightly different
    # scan contexts).
    $rows = @($rows | Sort-Object "Device ID", "CVE ID" -Unique)
    Write-Log "$($rows.Count) unique device/CVE rows after removing duplicates."

    # --- Step 2: Write the CSV file NinjaOne expects ---
    $rows | Export-Csv -Path $csvPath -NoTypeInformation
    Write-Log "Wrote CSV file to $csvPath."

    # --- Step 3: Log into NinjaOne ---
    Write-Log "Connecting to NinjaOne..."
    try {
        $token = Get-NinjaOneAccessToken
    }
    catch {
        Write-Log "COULD NOT LOG IN TO NINJAONE. Things to check: is the NinjaOne region/base URL correct, and are the Client ID/Client Secret correct and still valid? Details: $($_.Exception.Message)"
        throw
    }
    Write-Log "Connected to NinjaOne successfully."

    # --- Step 4: Upload the CSV to the Scan Group ---
    Write-Log "Uploading CSV to Scan Group ID $NinjaOneScanGroupID..."
    try {
        Send-CsvToNinjaOne -AccessToken $token -CsvPath $csvPath
    }
    catch {
        Write-Log "THE UPLOAD TO NINJAONE FAILED. Things to check: does Scan Group ID $NinjaOneScanGroupID exist in NinjaOne, and does the API app have both the Monitoring and Management scopes enabled? Details: $($_.Exception.Message)"
        throw
    }
    Write-Log "Upload succeeded. $($rows.Count) rows sent to NinjaOne Scan Group $NinjaOneScanGroupID."

}
catch {
    Write-Log "Sync stopped early because of an error. See the message above for what to check."
}

Write-Log "===== Sync finished ====="
