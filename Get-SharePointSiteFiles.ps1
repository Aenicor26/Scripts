<#
.SYNOPSIS
    Lists all files in a SharePoint site with file size, last modified, and owner.

.DESCRIPTION
    Connects to a SharePoint Online site and enumerates files from document libraries.
    Outputs: File path, size, last modified date, and owner (modified by).
    Note: SharePoint does not expose "last accessed" in the standard API; "Last Modified" is shown instead.

.PARAMETER SiteUrl
    Full URL of the SharePoint site (e.g. https://tenant.sharepoint.com/sites/MySite).

.PARAMETER DocumentLibraries
    One or more library names to scan. Default is "Documents" and "Shared Documents".
    Use "*" to include all document libraries.

.PARAMETER Recurse
    Include files in subfolders. Default is $true.

.PARAMETER ExportCsv
    Path to export results to CSV.

.EXAMPLE
    .\Get-SharePointSiteFiles.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/TeamSite"
.EXAMPLE
    .\Get-SharePointSiteFiles.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/TeamSite" -ExportCsv ".\files.csv"
#>

# =============================================================================
# TENANT / LOGIN INFO — WHAT YOU NEED TO PROVIDE
# =============================================================================
#
# REPLACE #1 — SITE URL (your SharePoint site address)
#   Option A: When you run the script, pass it on the command line:
#     .\Get-SharePointSiteFiles.ps1 -SiteUrl "https://YOUR-TENANT.sharepoint.com/sites/YOUR-SITE-NAME"
#   Option B: Or set a default below and run: .\Get-SharePointSiteFiles.ps1
#     (Replace YOUR-TENANT and YOUR-SITE-NAME with your actual tenant and site.)
#
# REPLACE #2 — LOGIN (no value to paste in the script)
#   When the script runs, a browser window will open. Sign in with your Microsoft 365
#   (work or school) account that has read access to the site. Do not put passwords here.
#
# =============================================================================

# Optional: set your default site URL here so you don't have to type -SiteUrl every time.
# Replace with your real URL, e.g. "https://contoso.sharepoint.com/sites/Finance"
$DefaultSiteUrl = ""   # <-- PASTE YOUR SHAREPOINT SITE URL HERE (or leave empty and use -SiteUrl when running)

# CmdletBinding enables common parameters (-Verbose, -Debug, -ErrorAction, etc.) and makes this script behave like a cmdlet.
[CmdletBinding()]
param(
    # Pass -SiteUrl when running, or set $DefaultSiteUrl in the section above.
    [Parameter(Mandatory = $false, HelpMessage = "SharePoint site URL (or set $DefaultSiteUrl in script)")]
    [string]$SiteUrl,

    # Array of library display names to scan. Default covers the most common library names in SharePoint Online.
    [Parameter(Mandatory = $false)]
    [string[]]$DocumentLibraries = @("Documents", "Shared Documents"),

    # Reserved for future use (e.g. filtering to root-only). Currently the CAML query always gets files recursively.
    [Parameter(Mandatory = $false)]
    [switch]$Recurse = $true,

    # If provided, results are written to this CSV path on the local machine (no changes to SharePoint).
    [Parameter(Mandatory = $false)]
    [string]$ExportCsv
)

# If no -SiteUrl was passed, use the default you can set above (REPLACE #1).
if ([string]::IsNullOrWhiteSpace($SiteUrl)) { $SiteUrl = $DefaultSiteUrl }
if ([string]::IsNullOrWhiteSpace($SiteUrl)) {
    Write-Error "SharePoint site URL is required. Either run with -SiteUrl 'https://YOUR-TENANT.sharepoint.com/sites/YOUR-SITE' or set `$DefaultSiteUrl at the top of this script."
    exit 1
}

# --- Module check ---
# Get-Module -ListAvailable returns installed modules (even if not imported). We need PnP.PowerShell to talk to SharePoint.
if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Write-Error "PnP.PowerShell module is required. Install with: Install-Module -Name PnP.PowerShell -Scope CurrentUser"
    exit 1
}

# --- Helper: format file size for display ---
# Converts a size in bytes to a human-readable string (B, KB, MB, GB) so output is easier to read.
function Get-FileSizeDisplay {
    param([long]$Bytes)
    # -f is the format operator; {0:N2} means first argument, number with 2 decimal places.
    if ($Bytes -ge 1GB) { return "{0:N2} GB" -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return "{0:N2} MB" -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return "{0:N2} KB" -f ($Bytes / 1KB) }
    return "$Bytes B"
}

# --- Connect to SharePoint ---
# Uses the Site URL you passed as -SiteUrl. -Interactive = browser opens for LOGIN (enter your tenant account when prompted).
# Do not put passwords or secrets in this script.
try {
    Write-Host "Connecting to: $SiteUrl" -ForegroundColor Cyan
    Connect-PnPOnline -Url $SiteUrl -Interactive -ErrorAction Stop
} catch {
    Write-Error "Failed to connect: $_"
    exit 1
}

# --- Decide which document libraries to scan ---
# If the user passed -DocumentLibraries "*", we discover all document libraries on the site.
# Get-PnPList returns all lists; BaseTemplate 101 is the document library template. We collect their Title (display name).
# Otherwise we use the library names supplied by the user.
$allLibraries = @()
if ($DocumentLibraries -contains "*") {
    $lists = Get-PnPList -Connection (Get-PnPConnection) | Where-Object { $_.BaseTemplate -eq 101 }
    $allLibraries = $lists.Title
} else {
    $allLibraries = $DocumentLibraries
}

# List to hold one result object per file. Using .NET List for efficient Add() when there are many files.
$results = [System.Collections.Generic.List[object]]::new()

# CAML (Collaborative Application Markup Language) query used with Get-PnPListItem:
# - Scope='RecursiveAll' returns items from the library and all subfolders (not just the root).
# - FSObjType: 0 = file, 1 = folder. Filtering to 0 returns only files, not folder items.
$camlQuery = @"
<View Scope='RecursiveAll'>
  <Query>
    <Where>
      <Eq><FieldRef Name='FSObjType'/><Value Type='Integer'>0</Value></Eq>
    </Where>
  </Query>
</View>
"@

foreach ($libName in $allLibraries) {
    # Verify the library exists and we have access. Get-PnPList -Identity accepts the list title or ID.
    try {
        $list = Get-PnPList -Identity $libName -ErrorAction Stop
    } catch {
        Write-Warning "Library '$libName' not found or not accessible. Skipping."
        continue
    }

    Write-Host "Scanning library: $libName" -ForegroundColor Cyan
    # Get-PnPListItem returns list items (each file is one item). -PageSize 500 limits items per request for large libraries.
    # If the CAML query fails on this tenant (e.g. different schema), fall back to getting all items and we filter by FSObjType in the loop.
    try {
        $items = Get-PnPListItem -List $libName -PageSize 500 -Query $camlQuery
    } catch {
        $items = Get-PnPListItem -List $libName -PageSize 500
    }

    foreach ($item in $items) {
        # FieldValues is a dictionary of column internal names. FileRef = full server-relative path; FSObjType identifies file vs folder.
        $fileRef = $item.FieldValues["FileRef"]
        $fsObjType = $item.FieldValues["FSObjType"]
        if ($fsObjType -ne 0) { continue }

        # FileLeafRef = file name only. File_x0020_Size is the internal name for "File Size" (space encoded as _x0020_).
        $fileName = $item.FieldValues["FileLeafRef"]
        $sizeBytes = 0
        $sizeVal = $item.FieldValues["File_x0020_Size"]
        # TryParse safely converts to long; [ref]$sizeBytes receives the value. Out-Null discards the boolean return.
        if ($null -ne $sizeVal) { [long]::TryParse($sizeVal, [ref]$sizeBytes) | Out-Null }
        $modified = $item.FieldValues["Modified"]
        $modifiedByRaw = $item.FieldValues["Modified_x0020_By"]
        $createdByRaw = $item.FieldValues["Created_x0020_By"]

        # Owner: prefer "Modified By", fallback to "Created By". SharePoint may return a FieldUserValue (use .LookupValue) or a string like "12;#John Doe" (split on "#", take part after).
        $ownerDisplay = ""
        if ($modifiedByRaw) {
            if ($modifiedByRaw.LookupValue) { $ownerDisplay = $modifiedByRaw.LookupValue }
            elseif ($modifiedByRaw -is [string] -and $modifiedByRaw.Contains("#")) { $ownerDisplay = $modifiedByRaw.Split("#", 2)[1].Trim() }
            else { $ownerDisplay = [string]$modifiedByRaw }
        }
        if ([string]::IsNullOrWhiteSpace($ownerDisplay) -and $createdByRaw) {
            if ($createdByRaw.LookupValue) { $ownerDisplay = $createdByRaw.LookupValue }
            elseif ($createdByRaw -is [string] -and $createdByRaw.Contains("#")) { $ownerDisplay = $createdByRaw.Split("#", 2)[1].Trim() }
            else { $ownerDisplay = [string]$createdByRaw }
        }
        if ([string]::IsNullOrWhiteSpace($ownerDisplay)) { $ownerDisplay = "—" }

        # Build one result row and add it to the list. Get-FileSizeDisplay converts bytes to a readable string.
        $obj = [PSCustomObject]@{
            Library      = $libName
            Path         = $fileRef
            FileName     = $fileName
            SizeBytes    = $sizeBytes
            Size         = Get-FileSizeDisplay -Bytes $sizeBytes
            LastModified = $modified
            Owner        = $ownerDisplay
        }
        $results.Add($obj)
    }
}

# Convert the list to an array so we can use .Count and pipe to Format-Table/Export-Csv. @($results) ensures we get an array even if $results is empty.
$resultsArray = @($results)
$count = $resultsArray.Count
Write-Host "`nTotal files: $count" -ForegroundColor Green

if ($count -eq 0) {
    Write-Host "No files found."
    # Disconnect-PnPOnline closes the connection and releases resources. Get-PnPConnection returns the current connection created by Connect-PnPOnline.
    Disconnect-PnPOnline -Connection (Get-PnPConnection) -ErrorAction SilentlyContinue
    exit 0
}

# Format-Table displays the selected columns in the console. -AutoSize adjusts column widths to content.
$resultsArray | Format-Table -Property FileName, Size, LastModified, Owner -AutoSize

# If -ExportCsv was provided, write results to a CSV file on the local machine. -NoTypeInformation omits the "typename" header line; UTF8 ensures special characters are preserved.
if ($ExportCsv) {
    $resultsArray | Export-Csv -Path $ExportCsv -NoTypeInformation -Encoding UTF8
    Write-Host "Exported to: $ExportCsv" -ForegroundColor Green
}

# Clean up: disconnect from SharePoint so the session is not left open.
Disconnect-PnPOnline -Connection (Get-PnPConnection) -ErrorAction SilentlyContinue
Write-Host "Done." -ForegroundColor Green
