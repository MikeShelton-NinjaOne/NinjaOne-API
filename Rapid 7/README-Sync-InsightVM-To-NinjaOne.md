# Sync-InsightVM-To-NinjaOne

Pulls current vulnerability (CVE) findings from **Rapid7 InsightVM (Insight Platform, cloud)** using a **Rapid7 API key**, filters them by severity, builds a CSV in the format NinjaOne's Rapid7 Vulnerability Importer expects, and uploads it to a **NinjaOne Scan Group**.

> **Status:** This script has not been run against a live Rapid7 or NinjaOne account by its author. See [Known limitations and unverified items](#9-known-limitations-and-unverified-items) before relying on it. Anything not confirmed is called out explicitly.

---

## Table of contents

1. [What it does](#1-what-it-does)
2. [How it works, step by step](#2-how-it-works-step-by-step)
3. [Requirements](#3-requirements)
4. [One-time setup](#4-one-time-setup)
5. [Settings reference](#5-settings-reference)
6. [Running the script](#6-running-the-script)
7. [Output files and log messages](#7-output-files-and-log-messages)
8. [Troubleshooting](#8-troubleshooting)
9. [Known limitations and unverified items](#9-known-limitations-and-unverified-items)
10. [Security notes](#10-security-notes)
11. [What changed from the original script](#11-what-changed-from-the-original-script)
12. [FAQ](#12-faq)
13. [Reference links](#13-reference-links)

---

## 1. What it does

On every run the script:

1. Connects to Rapid7 using your **API key** (no username or password).
2. Retrieves every asset and the vulnerability findings attached to it.
3. Retrieves the vulnerability definitions (CVE IDs and CVSS scores).
4. Drops findings below your minimum CVSS score, and findings with no CVE ID or no usable device identifier.
5. Removes duplicate device/CVE pairs.
6. Writes `insightvm-export.csv`.
7. Logs in to NinjaOne with OAuth (client credentials) and uploads the CSV to the Scan Group you specify.
8. Writes a timestamped, plain-English entry to a log file for every stage.

Each run uploads the **full current list** of qualifying CVEs. The original script's design assumption is that NinjaOne shows the most recent upload, so runs replace each other rather than accumulate. (This behavior comes from the original script's documentation and has not been independently verified.)

---

## 2. How it works, step by step

| Step | What happens | Rapid7 / NinjaOne call |
|---|---|---|
| 1 | Pull all assets, including findings that have not changed | `POST https://{region}.api.insight.rapid7.com/vm/v4/integration/assets?size=500&includeSame=true`, following the returned cursor until no more pages |
| 2 | Pull all vulnerability definitions once and keep them in memory | `POST .../vm/v4/integration/vulnerabilities?size=500`, same cursor paging |
| 3 | For each asset, pick the device identifier (hostname or IP) | local |
| 4 | Combine the asset's `new` and `same` findings; look up each in the in-memory definitions | local |
| 5 | Keep findings at or above `$MinimumCVSSSeverity` that have at least one CVE ID | local |
| 6 | De-duplicate by Device ID + CVE ID, write CSV | local |
| 7 | Get an OAuth token | `POST https://{NinjaOneBaseURL}/ws/oauth/token` (client credentials, scope `monitoring management`) |
| 8 | Upload CSV | `POST https://{NinjaOneBaseURL}/api/v2/vulnerability/scan-groups/{id}/upload` (see [limitations](#9-known-limitations-and-unverified-items)) |

### Rapid7 authentication

Rapid7's cloud API authenticates with an API key sent in an `X-Api-Key` header. There is no username/password flow on this API. Requests go to a regional address of the form `https://{region}.api.insight.rapid7.com/vm/v4/integration/`.

### Severity logic

For each finding the script uses the vulnerability's **CVSS v3 score**; if absent, the **CVSS v2 score**; if neither exists, `0`. A finding is kept only if that number is greater than or equal to `$MinimumCVSSSeverity`.

### Which findings are included

Rapid7 returns findings on each asset in three groups: `new`, `same`, and `remediated`. The script includes **new + same** and skips **remediated**. Rapid7 support confirmed that `new` and `remediated` are only filled in when a comparison time is used; with no comparison time they are empty and `same` holds all of the asset's findings (which is why the script asks for `includeSame=true`).

Each finding also has a `status`. Per Rapid7 support: `VULNERABLE_EXPL` (confirmed), `VULNERABLE_VERS` (version-based), `VULNERABLE_POTENTIAL` and `VULNERABLE_UNCONFIRMED` are vulnerable statuses; `NOT_VULNERABLE` (also written `invulnerable`) means the asset was confirmed **not** vulnerable, and `REMEDIATED` means fixed. The script skips `NOT_VULNERABLE`/`INVULNERABLE`/`REMEDIATED` findings and keeps all four vulnerable statuses, including the less certain POTENTIAL and UNCONFIRMED ones. The log prints a count of every status seen ("Finding statuses seen from Rapid7").

---

## 3. Requirements

| Requirement | Detail |
|---|---|
| **PowerShell 7 or newer** | Required. The upload uses the `-Form` parameter, which is not available in Windows PowerShell 5.1. Check with `$PSVersionTable.PSVersion`; the first number must be 7 or higher. |
| **Rapid7 Insight Platform account** with InsightVM | API key authentication applies to the cloud (Insight Platform) API. |
| **Rapid7 API key** | User key or organization key (see setup). |
| **Rapid7 role that can read asset data** | For example Asset Owner, Security Manager or Site Owner. |
| **NinjaOne account** with the Rapid7 Vulnerability Importer app enabled | Needed to have a Scan Group to upload to. |
| **NinjaOne API app** | OAuth client credentials with the **Monitoring** and **Management** scopes. |
| **Outbound HTTPS** | To `*.api.insight.rapid7.com` and your NinjaOne host (for example `app.ninjarmm.com`). |
| **Write access** | To the folder where the script runs (log file and CSV are written there). |

---

## 4. One-time setup

Complete everything below before the first run.

### 4.1 Create the Rapid7 API key

1. Log in to the Rapid7 Insight Platform: <https://insight.rapid7.com>.
2. Go to **Administration**.
3. Choose a key type (per [Rapid7's key management page](https://docs.rapid7.com/insight/managing-platform-api-keys/)):
   - **Organization key (recommended):** **Administrator API Keys > Generate New Organization Key**. Only platform or organization administrators can create one. It is not tied to one user and covers the whole organization.
   - **User key:** **User API Keys > Generate New User Key**. It can only do what its owner can do, so that user needs a role that can read asset data in InsightVM (for example Asset Owner, Security Manager or Site Owner).
4. Select your organization, give the key a name, and save.
5. **Copy the key immediately.** Rapid7 shows it only once.
6. Note your Rapid7 **region**: `us`, `us2`, `us3`, `eu`, `ca`, `au` or `ap`.

> Rapid7's page does not say how either key type affects reading InsightVM asset data through the Cloud Integrations API. If the assets call returns no data, check the region first, then the key type.

### 4.2 Create the NinjaOne API app

1. In NinjaOne go to **Administration > Apps > API > Client App IDs > Add**.
2. Choose **API Services (machine-to-machine)** as the platform.
3. Under **Scopes**, check **Monitoring** and **Management**.
4. Save, then copy the **Client ID** and **Client Secret**. The secret is only shown once.

### 4.3 Enable the Rapid7 Vulnerability Importer in NinjaOne

1. Go to **Administration > Apps > Installed** (or **Add Apps**).
2. Find **Rapid7** and click **Enable**.

### 4.4 Create the Scan Group

1. In NinjaOne, open the Rapid7 app and go to the **Scan Groups** tab.
2. Click **Create scan group**, name it (for example `Rapid7 - All Servers`) and finish the wizard.
3. Note the **Scan Group ID**. The script updates this group; it does not create it.

### 4.5 Edit the script settings

Open `Sync-InsightVM-To-NinjaOne.ps1` and fill in the **YOUR SETTINGS** block at the top. Nothing below the **DO NOT EDIT BELOW THIS LINE** marker needs to change. See the next section.

---

## 5. Settings reference

All settings are variables near the top of the script.

### Rapid7

| Variable | Required | Description | Example |
|---|---|---|---|
| `$Rapid7Region` | Yes | Region your Rapid7 account is hosted in. Type the value between the quotation marks. There is no default; the script will not run until it is set. A wrong region can mean the key is rejected or that no assets are returned. | `"us2"` |
| `$Rapid7ApiKey` | Yes | The API key from step 4.1. | `"xxxxxxxx-xxxx-..."` |

Valid regions: `us`, `us2`, `us3`, `eu`, `ca`, `au`, `ap`.

### NinjaOne

| Variable | Required | Description | Example |
|---|---|---|---|
| `$NinjaOneBaseURL` | Yes | The NinjaOne cloud you log in to. Uncomment exactly one line. | `"app.ninjarmm.com"` |
| `$NinjaOneClientID` | Yes | Client ID from step 4.2. | `"abc123..."` |
| `$NinjaOneClientSecret` | Yes | Client Secret from step 4.2. | `"s3cr3t..."` |
| `$NinjaOneScanGroupID` | Yes | Numeric ID of the Scan Group from step 4.4. Must already exist. | `1234` |

NinjaOne base URL options in the script: `app.ninjarmm.com` (US), `us2.ninjarmm.com` (US2), `eu.ninjarmm.com` (Europe / Middle East), `ca.ninjarmm.com` (Canada), `oc.ninjarmm.com` (Australia / Oceania).

### What to sync

| Variable | Required | Description | Example |
|---|---|---|---|
| `$MinimumCVSSSeverity` | Yes | Only CVEs with a CVSS score at or above this are sent. `10.0` = critical only, `7.0` = high and above, `0.0` = everything. | `7.0` |
| `$DeviceIdField` | Yes | How NinjaOne should match devices: `"Hostname"` or `"IPAddress"`. Use whichever your Scan Group was configured to match on. | `"Hostname"` |
| `$LogFilePath` | Yes | Where the log is written. The default `.\sync-log.txt` means "next to the script" (not the folder PowerShell is currently in). A full path is used as typed. The CSV is saved in the same folder. | `".\sync-log.txt"` |

---

## 6. Running the script

### Manually

```powershell
pwsh -File .\Sync-InsightVM-To-NinjaOne.ps1
```

Use `pwsh` (PowerShell 7), **not** `powershell` (5.1).

### On a schedule (Windows Task Scheduler)

1. Create a basic task with a trigger such as daily.
2. Action: **Start a program**.
3. Program: `pwsh.exe` (use the full path if it is not on PATH, for example `C:\Program Files\PowerShell\7\pwsh.exe`).
4. Arguments: `-NoProfile -File "C:\path\to\Sync-InsightVM-To-NinjaOne.ps1"`
5. Start in: the folder containing the script (so the log and CSV land there).

Run the account the task uses with the least privilege that can write to that folder and reach the internet.

---

## 7. Output files and log messages

### Files created (in the script's working folder)

| File | Purpose |
|---|---|
| `sync-log.txt` | Timestamped log of every run. Appended to, never overwritten. |
| `insightvm-export.csv` | The CSV that is uploaded. Overwritten each run. |

### CSV format

Three columns, as in the original script:

| Column | Value |
|---|---|
| `Vendor` | Always `Rapid7` |
| `Device ID` | Hostname or IP, depending on `$DeviceIdField` |
| `CVE ID` | One CVE per row, for example `CVE-2024-12345` |

> The exact column names NinjaOne's importer requires have not been independently verified. They are carried over unchanged from the original script.

### Typical successful log

```
[2025-01-01 02:00:00] ===== Starting InsightVM -> NinjaOne sync =====
[2025-01-01 02:00:00] Connecting to Rapid7 (region: us) and retrieving asset list...
[2025-01-01 02:00:12] Found 240 assets in InsightVM.
[2025-01-01 02:00:40] Pulled 5120 raw findings from InsightVM. 860 rows remain after applying your severity filter (7+) and removing entries without a CVE ID or device identifier.
[2025-01-01 02:00:40] 842 unique device/CVE rows after removing duplicates.
[2025-01-01 02:00:40] Wrote CSV file to C:\Temp\insightvm-export.csv.
[2025-01-01 02:00:40] Connecting to NinjaOne...
[2025-01-01 02:00:41] Connected to NinjaOne successfully.
[2025-01-01 02:00:41] Uploading CSV to Scan Group ID 1234...
[2025-01-01 02:00:43] Upload succeeded. 842 rows sent to NinjaOne Scan Group 1234.
[2025-01-01 02:00:43] ===== Sync finished =====
```

(Numbers above are illustrative only.)

### Log message meanings

| Message | Meaning |
|---|---|
| `COULD NOT CONNECT TO RAPID7...` | Request to Rapid7 failed. Region, API key or key permissions are the likely cause. |
| `Found N assets in InsightVM.` | Number of assets Rapid7 returned. `0` usually means a permissions or filtering problem. |
| `Pulled X raw findings ... Y rows remain ...` | X = findings before filtering, Y = rows after severity/CVE/device filters. |
| `No qualifying CVEs found - nothing to upload this run.` | Nothing passed the filters. No upload is attempted. |
| `COULD NOT LOG IN TO NINJAONE...` | OAuth token request failed. Base URL, Client ID or Secret. |
| `THE UPLOAD TO NINJAONE FAILED...` | Upload request failed. Scan Group ID, API scopes, or the upload endpoint (see limitations). |
| `Sync stopped early because of an error.` | A step above threw an error; check the preceding `Details:` line. |

---

## 8. Troubleshooting

| Symptom | Likely cause | What to check |
|---|---|---|
| `COULD NOT CONNECT TO RAPID7` with a 401/403 | Bad or expired key, wrong region, or insufficient role | Regenerate the key; confirm `$Rapid7Region` matches your account; confirm the user has Asset Owner / Security Manager / Site Owner (or equivalent); try an organization key. |
| `COULD NOT CONNECT TO RAPID7` with a name-resolution or timeout error | Network or proxy | Confirm the machine can reach `https://{region}.api.insight.rapid7.com`. |
| `Found 0 assets` | Key's user has no asset access | Check the user's role and asset scope in Rapid7. |
| Assets found but `0 rows remain` | Severity threshold too high, field names differ from what the script expects, or all findings were classed as remediated | Lower `$MinimumCVSSSeverity` to `0.0` as a test. If still `0`, the response field names may differ (see limitations); inspect a raw response and adjust. |
| Many assets skipped | `$DeviceIdField` identifier is empty on those assets | Switch between `"Hostname"` and `"IPAddress"`; verify what Rapid7 holds for those assets. |
| `COULD NOT LOG IN TO NINJAONE` | Wrong base URL, ID or Secret | Match `$NinjaOneBaseURL` to where you log in; recreate the API app if the secret was lost. |
| `THE UPLOAD TO NINJAONE FAILED` | Scan Group ID wrong, scopes missing, or upload endpoint not valid | Confirm the Scan Group exists and the API app has **Monitoring** and **Management**. If the error indicates the endpoint is not found, see limitations. |
| `-Form` parameter error | Running under PowerShell 5.1 | Run with `pwsh` (PowerShell 7+). |

---

## 9. Known limitations and unverified items

This section is deliberately blunt. These are the points that could not be confirmed and may need adjusting after a first real run.

### Rapid7 response field names (unverified)

The script reads these fields from Rapid7's v4 responses. They could not be confirmed against a live response, and if one is named differently the affected data will silently be missing (empty), not guessed:

| Field | Used for |
|---|---|
| `host_name` | Hostname device identifier |
| `ip` | IP device identifier |
| `new`, `same` (arrays on each asset) | Current findings |
| `vulnerability_id` (on each finding) | Linking a finding to its definition |
| `id` (on each vulnerability) | Building the in-memory lookup |
| `cves` | CVE IDs (the script accepts either a list or comma-separated text) |
| `cvss_v3_score`, `cvss_v2_score` | Severity |

### "Current" findings interpretation (assumption)

The script treats `new` + `same` as present and ignores `remediated`, and skips findings whose status is NOT_VULNERABLE/invulnerable/REMEDIATED. Rapid7 support confirmed the meaning of the groups and statuses (see section 2). Still open: whether POTENTIAL and UNCONFIRMED findings should be sent to NinjaOne (they currently are), and the other unverified items below. Rapid7 support also could not confirm a multiple-CVE separator (they said a comma is likely) or a `cvss_v3_score` of 0 on a vulnerability with no v3 score; check the CSV and the log on a real run.

### NinjaOne upload endpoint and CSV columns (unverified)

The upload address `/api/v2/vulnerability/scan-groups/{id}/upload` and the CSV column names are carried over unchanged from the original script. This address was **not found in NinjaOne's public documentation**; the documented path is uploading a CSV through the console UI (Vulnerability Management > Scan Groups). If the upload step returns "not found" or similar, ask NinjaOne support for the supported API method, or upload the generated `insightvm-export.csv` manually through the console.

### Other

- **Full pull every run.** All assets and all vulnerability definitions are retrieved each time. On large environments this can take a while.
- **CVE-less vulnerabilities are skipped.** Vendor advisories without a CVE are not sent, because the importer expects CVE IDs.
- **No Rapid7 retry/backoff.** A transient Rapid7 error or rate limit stops the run; it will succeed on the next scheduled run if the cause was temporary.
- **Not tested at scale.** Behavior with very large asset counts is unknown.
- **Error handling is coarse.** The final `catch` logs that the run stopped and relies on the earlier `Details:` line for the cause.

---

## 10. Security notes

- The script file contains your **Rapid7 API key** and **NinjaOne Client Secret** in plain text. Treat the file like a password.
- **Never commit it to GitHub or any shared repository with real values.** Keep a copy with the placeholder values (`your-rapid7-api-key`, and so on) in source control, and keep the filled-in copy only on the machine that runs it.
- Restrict file permissions so only the account that runs the task can read it.
- Use an API key tied to the least-privileged Rapid7 user that can read asset data, and a NinjaOne API app limited to the Monitoring and Management scopes.
- If a key or secret is exposed, revoke it in Rapid7 / NinjaOne and generate a new one.
- The log file contains hostnames/IPs counts and error text but not credentials. It does not log the API key or secret.

---

## 11. What changed from the original script

| Area | Original | Now |
|---|---|---|
| Rapid7 product/API | InsightVM Security Console API v3 (`/api/3/...`, port 3780) | Insight Platform cloud API v4 (`/vm/v4/integration/...`) |
| Rapid7 authentication | Username + password (HTTP Basic) | API key in `X-Api-Key` header |
| Rapid7 settings | Console URL, username, password | Region, API key |
| Asset retrieval | Page-numbered `GET` | Cursor-paged `POST` search |
| Findings retrieval | One extra request per asset | Included on each asset |
| Vulnerability details | One `GET` per vulnerability ID, cached | One bulk pull, cached in memory |
| TLS | `-SkipCertificateCheck` | Removed (cloud API has a valid certificate) |
| Device identifier fields | `hostName`, `ip` | `host_name`, `ip` (unverified) |
| CVSS fields | `cvss.v3.score`, `cvss.v2.score` | `cvss_v3_score`, `cvss_v2_score` (unverified) |
| NinjaOne side | OAuth + CSV upload | **Unchanged** |
| Logging, filtering, de-duplication, CSV output | as before | **Unchanged** |

The API change was necessary: the original's endpoints and login method belong to the on-premises console API and do not exist on the cloud API that API keys apply to.

---

## 12. FAQ

**Does this need a Rapid7 username or password?**
No. Only an API key and a region.

**Can I use my on-premises InsightVM Security Console with this version?**
No. This version targets the Insight Platform cloud API. The original script targets the console API.

**Why PowerShell 7?**
The NinjaOne upload uses `Invoke-RestMethod -Form`, which requires PowerShell 7+.

**Which severity should I use?**
`7.0` (high and above) is a common starting point. Use `9.0` for critical-focused reporting or `0.0` to send everything.

**Will old CVEs pile up in NinjaOne?**
According to the original script's design, each upload replaces the previous one for that Scan Group. This has not been independently verified.

**How do I test without uploading?**
Temporarily comment out the `Send-CsvToNinjaOne` call in Step 4 of the main section and inspect `insightvm-export.csv` and the log. Re-enable it when the output looks right.

**The CSV is empty or missing devices. What now?**
Set `$MinimumCVSSSeverity = 0.0`, try the other `$DeviceIdField` value, and check [Troubleshooting](#8-troubleshooting) and [limitations](#9-known-limitations-and-unverified-items), since the most likely cause is a response field name that differs from what the script expects.

---

## 13. Reference links

- Rapid7 Insight Platform: <https://insight.rapid7.com>
- NinjaOne Public API reference: <https://app.ninjarmm.com/apidocs-beta/core-resources>
- NinjaOne OAuth setup: <https://www.ninjaone.com/docs/integrations/how-to-set-up-api-oauth-token/>
- NinjaOne Public API operations: <https://www.ninjaone.com/docs/application-programming-interface-api/public-api-operations/>
