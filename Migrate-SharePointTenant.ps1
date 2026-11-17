<#
.SYNOPSIS
    Incremental SharePoint Online tenant-to-tenant migration (Dream Center -> Hope Center).

.DESCRIPTION
    Copies SharePoint Online sites from the Dream Center tenant into the Hope Center
    tenant, landing everything under a "DreamCenter" site family:

        https://netorg15972421.sharepoint.com                 -> https://aro365827879.sharepoint.com/sites/DreamCenter
        https://netorg15972421.sharepoint.com/sites/Finance   -> https://aro365827879.sharepoint.com/sites/DreamCenter-Finance
        https://netorg15972421.sharepoint.com/sites/HR        -> https://aro365827879.sharepoint.com/sites/DreamCenter-HR

    or, with -ConsolidateIntoOneSite, everything inside the ONE existing
    https://aro365827879.sharepoint.com/sites/DreamCenter site, where each extra
    source site becomes a set of libraries prefixed with its name:

        /sites/Finance  "Documents"  ->  /sites/DreamCenter  "Finance - Documents"  (url FinanceDocuments)

    The script is built to be run MANY times. Every pass is a delta pass:
      - new files are copied
      - files whose source Modified date or size changed are re-copied
      - unchanged files are skipped
      - with -MirrorDeletes, files the script previously copied that have since
        been deleted at the source are sent to the target recycle bin
    So you can run a full seed weeks ahead of cutover, then re-run as often as you
    like, and do a final pass after the source is made read-only.

    What is migrated:
      - Document libraries (folders, files, Created/Modified/Author/Editor)
      - Generic lists and their items/attachments (with -IncludeLists, simple field
        types only; lookups are skipped and logged)
      - Library/list settings: versioning on/off, major version limit
      - Users are re-mapped source -> target via UserMap.csv, or by swapping the
        UPN domain when no explicit mapping exists

    What is NOT migrated (use a licensed tool such as ShareGate / AvePoint or the
    Microsoft cross-tenant site move if you need these):
      - Version history (latest version only)
      - Item/folder level unique permissions and sharing links
      - Modern pages, news, navigation, site designs, Power Automate flows
      - Lookup columns, managed metadata terms (the term store is per tenant)
      - OneDrive (use the Microsoft cross-tenant OneDrive migration for that)

    Workflow:
      1. Register an Entra app in EACH tenant (one time, see NOTES).
      2. .\Migrate-SharePointTenant.ps1 -Discover ...        -> writes SiteMap.csv + UserMap.csv
      3. Review/edit SiteMap.csv (Include column, target URLs) and UserMap.csv.
      4. .\Migrate-SharePointTenant.ps1 -DryRun ...          -> shows what pass 1 would do
      5. .\Migrate-SharePointTenant.ps1 -CreateMissingSites  -> pass 1 (seed)
      6. Re-run step 5 (without -CreateMissingSites if you like) as often as needed.
      7. Cutover: set source sites read-only (Set-SPOSite -LockState ReadOnly),
         run the final pass with -MirrorDeletes, then point users at the new URLs.

.PARAMETER SourceTenant
    Source tenant short name. Dream Center is 'netorg15972421' (netorg15972421.sharepoint.com, root site "Dream Center Staff").

.PARAMETER TargetTenant
    Target tenant short name. Hope Center is 'aro365827879' (aro365827879.sharepoint.com).

.PARAMETER TargetPrefix
    Site name prefix used in the target tenant. Default 'DreamCenter'. The source
    root site maps to /sites/<TargetPrefix>, every other site maps to
    /sites/<TargetPrefix>-<SourceSiteName>.

.PARAMETER AuthMode
    Interactive  - browser sign-in with the admin account of each tenant (MFA ok).
                   Requires -SourceClientId / -TargetClientId (see NOTES).
    Certificate  - app-only with a certificate. Best for scheduled/unattended passes.
    Credentials  - username/password with -SourceCredential / -TargetCredential.
                   Only works for accounts WITHOUT MFA and an app that allows
                   public client flows. Interactive is strongly preferred.

.PARAMETER Discover
    Enumerate the source tenant and write SiteMap.csv and UserMap.csv, then exit.

.PARAMETER CreateMissingSites
    Create target sites that do not exist yet (TeamSiteWithoutMicrosoft365Group).

.PARAMETER IncludeLists
    Also migrate generic lists (custom lists, announcements, contacts, links,
    calendars, tasks). Document libraries are always migrated.

.PARAMETER MirrorDeletes
    Recycle target files/items that this script copied in an earlier pass and that
    no longer exist at the source. Only touches items present in the state file,
    never content that was created directly in the target.

.PARAMETER ConsolidateIntoOneSite
    Land every source site inside /sites/<TargetPrefix> instead of creating one
    target site per source site. Libraries from non-root source sites are created
    as "<SourceSiteName> - <Library>". The LibraryPrefix column in SiteMap.csv
    controls the prefix and can be edited after -Discover.

.PARAMETER AssociateWithHub
    Register /sites/<TargetPrefix> as a hub site and associate every other migrated
    site with it, so the DreamCenter sites share navigation in Hope Center.

.PARAMETER TargetSiteOwner
    UPN of the owner for sites created with -CreateMissingSites. Required when
    using -AuthMode Certificate; defaults to the signed-in account otherwise.

.PARAMETER IncludeSites
    Optional list of source site URLs to process (overrides the Include column).

.PARAMETER DryRun
    Log every action without copying, creating or deleting anything.

.EXAMPLE
    # One-time app registration in each tenant (prompts for the tenant admin):
    Register-PnPEntraIDAppForInteractiveLogin -ApplicationName 'SPO Migration' -Tenant netorg15972421.onmicrosoft.com -Interactive
    Register-PnPEntraIDAppForInteractiveLogin -ApplicationName 'SPO Migration' -Tenant aro365827879.onmicrosoft.com  -Interactive

    # Discover
    .\Migrate-SharePointTenant.ps1 -SourceTenant netorg15972421 -TargetTenant aro365827879 `
        -SourceClientId <guid> -TargetClientId <guid> -Discover

    # Seed pass
    .\Migrate-SharePointTenant.ps1 -SourceTenant netorg15972421 -TargetTenant aro365827879 `
        -SourceClientId <guid> -TargetClientId <guid> -CreateMissingSites -IncludeLists

    # Delta pass (run as many times as you like)
    .\Migrate-SharePointTenant.ps1 -SourceTenant netorg15972421 -TargetTenant aro365827879 `
        -SourceClientId <guid> -TargetClientId <guid> -IncludeLists

    # Everything into the ONE existing /sites/DreamCenter site in Hope Center
    .\Migrate-SharePointTenant.ps1 -SourceTenant netorg15972421 -TargetTenant aro365827879 `
        -SourceClientId <guid> -TargetClientId <guid> -ConsolidateIntoOneSite -IncludeLists

    # Final cutover pass
    .\Migrate-SharePointTenant.ps1 -SourceTenant netorg15972421 -TargetTenant aro365827879 `
        -SourceClientId <guid> -TargetClientId <guid> -IncludeLists -MirrorDeletes

.NOTES
    Requirements:
      - PowerShell 7.4+ and the PnP.PowerShell module:  Install-Module PnP.PowerShell -Scope CurrentUser
      - SharePoint Administrator (or Global Admin) in BOTH tenants.
      - An Entra app registration in each tenant. PnP.PowerShell no longer ships a
        default client id, so run Register-PnPEntraIDAppForInteractiveLogin once per
        tenant (see EXAMPLE) and pass the resulting Application (client) IDs.
        For -AuthMode Certificate, grant the app SharePoint > Sites.FullControl.All
        (application permission) and upload the certificate public key.
      - Disk space in -TempPath for the largest single file you will migrate.

    Delta detection:
      After each upload the target item's Created/Modified/Author/Editor are set to
      the source values with a SystemUpdate, so a straight Modified+size comparison
      between source and target identifies changes. A JSON state file per site
      (MigrationState\<site>.json) records what was copied so that -MirrorDeletes
      only ever removes things this script put there.

    Logs:
      Logs\Migration-<timestamp>.log       human readable log
      Logs\Report-<timestamp>.csv          one line per item: Copied / Updated / Skipped / Deleted / Failed
      Logs\Summary-<timestamp>.csv         per-library totals
#>

#Requires -Version 7.4
#Requires -Modules PnP.PowerShell

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $SourceTenant,

    [Parameter(Mandatory)]
    [string] $TargetTenant,

    [string] $TargetPrefix = 'DreamCenter',

    [ValidateSet('Interactive', 'Certificate', 'Credentials')]
    [string] $AuthMode = 'Interactive',

    [string] $SourceClientId,
    [string] $TargetClientId,

    # Certificate auth
    [string]       $SourceCertificatePath,
    [string]       $TargetCertificatePath,
    [securestring] $CertificatePassword,

    # Credential auth
    [pscredential] $SourceCredential,
    [pscredential] $TargetCredential,

    [string] $SiteMapPath = (Join-Path $PSScriptRoot 'SiteMap.csv'),
    [string] $UserMapPath = (Join-Path $PSScriptRoot 'UserMap.csv'),
    [string] $StatePath   = (Join-Path $PSScriptRoot 'MigrationState'),
    [string] $LogPath     = (Join-Path $PSScriptRoot 'Logs'),
    [string] $TempPath    = (Join-Path ([System.IO.Path]::GetTempPath()) 'SpoMigration'),

    # Default domain swap for users with no UserMap entry, e.g. 'dreamcenter.org=hopecenter.org'
    [string[]] $DomainMap = @(),

    [string[]] $ExcludeLibraries = @(
        'Site Pages', 'Style Library', 'Form Templates', 'Preservation Hold Library',
        'Teams Wiki Data', 'Site Collection Documents', 'Site Collection Images',
        'Images', 'Pages', 'Workflow History', 'Converted Forms'
    ),

    [string[]] $IncludeSites,

    [int] $MaxFileSizeMB = 250000,   # SPO hard limit is 250 GB

    # Owner for sites created with -CreateMissingSites. Defaults to the signed-in
    # account; REQUIRED for -AuthMode Certificate (app-only has no user).
    [string] $TargetSiteOwner,

    [switch] $Discover,
    [switch] $CreateMissingSites,
    [switch] $IncludeLists,
    [switch] $MirrorDeletes,
    [switch] $ConsolidateIntoOneSite,
    [switch] $AssociateWithHub,
    [switch] $DryRun
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

Import-Module PnP.PowerShell -ErrorAction Stop

# --------------------------------------------------------------------------- #
#  Globals                                                                     #
# --------------------------------------------------------------------------- #

$script:RunStamp     = Get-Date -Format 'yyyyMMdd-HHmmss'
$script:SourceRoot   = "https://$SourceTenant.sharepoint.com"
$script:TargetRoot   = "https://$TargetTenant.sharepoint.com"
$script:SourceAdmin  = "https://$SourceTenant-admin.sharepoint.com"
$script:TargetAdmin  = "https://$TargetTenant-admin.sharepoint.com"

foreach ($dir in @($LogPath, $StatePath, $TempPath)) {
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
}

$script:LogFile     = Join-Path $LogPath "Migration-$RunStamp.log"
$script:ReportFile  = Join-Path $LogPath "Report-$RunStamp.csv"
$script:SummaryFile = Join-Path $LogPath "Summary-$RunStamp.csv"

$script:UserCache   = @{}   # source login/email -> target login (or $null)
$script:UserMap     = @{}   # from UserMap.csv
$script:UnmappedUsers = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$script:Connections = @{}   # url -> PnP connection

# Library templates we treat as document libraries
$script:DocLibTemplates = @(101, 109, 115)         # DocumentLibrary, PictureLibrary, XmlForm
# Generic list templates we migrate when -IncludeLists
$script:ListTemplates   = @(100, 103, 104, 105, 106, 107, 171, 1100)
# Site templates we never migrate
$script:SkipSiteTemplates = @(
    'SPSPERS', 'SPSMSITEHOST', 'APPCATALOG', 'SRCHCEN', 'SRCHCENTERLITE', 'POINTPUBLISHINGHUB',
    'POINTPUBLISHINGTOPIC', 'POINTPUBLISHINGPERSONAL', 'REDIRECTSITE', 'EHS', 'TENANTADMIN',
    'EDISC', 'OFFILE', 'BICENTERSITE', 'BDR', 'SPSMSITE', 'PWA', 'TEAMCHANNEL'
)

# System / internal fields we never copy for list items
$script:SkipFields = @(
    'ID', 'ContentType', 'ContentTypeId', 'Modified', 'Created', 'Author', 'Editor', 'Attachments',
    '_UIVersionString', '_UIVersion', 'GUID', 'UniqueId', 'FileRef', 'FileDirRef', 'FileLeafRef',
    'FSObjType', 'WorkflowVersion', 'WorkflowInstanceID', 'owshiddenversion', 'InstanceID', 'Order',
    'ScopeId', 'MetaInfo', '_Level', '_IsCurrentVersion', 'ItemChildCount', 'FolderChildCount',
    'AppAuthor', 'AppEditor', 'ComplianceAssetId', '_ComplianceFlags', '_ComplianceTag',
    '_ComplianceTagWrittenTime', '_ComplianceTagUserId', '_CopySource', 'SMTotalSize',
    'SMLastModifiedDate', 'SMTotalFileStreamSize', 'SMTotalFileCount', '_ModerationStatus',
    '_ModerationComments', 'Edit', 'LinkTitleNoMenu', 'LinkTitle', 'LinkTitle2', 'DocIcon',
    'SelectTitle', 'SyncClientId', 'ProgId', 'PermMask', 'PrincipalCount', 'NoExecute',
    'ContentVersion', 'AccessPolicy', '_VirusStatus', '_VirusVendorID', '_VirusInfo',
    'Restricted', 'OriginatorId', 'MediaServiceAutoTags', 'MediaServiceOCR', 'MediaServiceMetadata',
    'MediaServiceFastMetadata', 'MediaServiceLocation', 'MediaServiceGenerationTime',
    'MediaServiceEventHashCode', 'MediaServiceDateTaken', 'MediaServiceAutoKeyPoints',
    'MediaServiceKeyPoints', 'MediaServiceImageTags', 'MediaServiceSearchProperties',
    'MediaLengthInSeconds', 'ParentVersionString', 'ParentLeafName', '_CommentCount',
    '_LikeCount', '_CommentFlags', '_ColorHex', '_ColorTag', '_Emoji', 'Last_x0020_Modified',
    'Created_x0020_Date', 'File_x0020_Size', 'File_x0020_Type', 'HTML_x0020_File_x0020_Type',
    '_HasCopyDestinations', '_EditMenuTableStart', '_EditMenuTableStart2', '_EditMenuTableEnd',
    'ServerUrl', 'EncodedAbsUrl', 'BaseName', 'ServerRedirected', 'A2ODMountCount', '_ExtendedDescription'
)

# --------------------------------------------------------------------------- #
#  Logging                                                                     #
# --------------------------------------------------------------------------- #

function Write-Log {
    param(
        [string] $Message,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'OK', 'DRY', 'SKIP')]
        [string] $Level = 'INFO'
    )
    $line = '{0} [{1,-5}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $script:LogFile -Value $line -Encoding UTF8
    $color = switch ($Level) {
        'WARN'  { 'Yellow' }
        'ERROR' { 'Red' }
        'OK'    { 'Green' }
        'DRY'   { 'Cyan' }
        'SKIP'  { 'DarkGray' }
        default { 'White' }
    }
    Write-Host $line -ForegroundColor $color
}

function Write-Report {
    param(
        [string] $Site, [string] $List, [string] $Item,
        [ValidateSet('Copied', 'Updated', 'Skipped', 'Deleted', 'Failed', 'Created', 'Unsupported')]
        [string] $Action,
        [string] $Detail = ''
    )
    [pscustomobject]@{
        Timestamp = Get-Date -Format 'o'
        Site      = $Site
        List      = $List
        Item      = $Item
        Action    = $Action
        Detail    = $Detail
    } | Export-Csv -Path $script:ReportFile -Append -NoTypeInformation -Encoding UTF8
}

# --------------------------------------------------------------------------- #
#  Retry helper (PnP retries 429/503 itself; this covers everything else)      #
# --------------------------------------------------------------------------- #

function Invoke-WithRetry {
    param(
        [scriptblock] $Script,
        [string]      $What,
        [int]         $Attempts = 4
    )
    # Variable names here are deliberately unusual: the scriptblock runs in a child
    # scope of this function and must not have the caller's variables shadowed.
    $__delay = 5
    for ($__attempt = 1; $__attempt -le $Attempts; $__attempt++) {
        try {
            return & $Script
        }
        catch {
            if ($__attempt -eq $Attempts) { throw }
            Write-Log "Retry $__attempt/$($Attempts - 1) for $What : $($_.Exception.Message)" 'WARN'
            Start-Sleep -Seconds $__delay
            $__delay = [Math]::Min($__delay * 2, 60)
        }
    }
}

function ConvertTo-UtcDateTime {
    <#
      Normalises a value that came from SharePoint or from the JSON state file into
      a UTC DateTime so that comparisons never drift by a time zone offset.
    #>
    param($Value)
    if ($null -eq $Value) { return [datetime]::MinValue }
    if ($Value -is [datetime]) {
        switch ($Value.Kind) {
            'Utc'   { return $Value }
            'Local' { return $Value.ToUniversalTime() }
            default { return [datetime]::SpecifyKind($Value, 'Utc') }
        }
    }
    return [datetime]::Parse([string] $Value, [cultureinfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::AdjustToUniversal -bor [System.Globalization.DateTimeStyles]::AssumeUniversal)
}

# --------------------------------------------------------------------------- #
#  Connections                                                                 #
# --------------------------------------------------------------------------- #

function Connect-Tenant {
    <#
      Returns a PnP connection for the given URL on the given side (Source|Target).
      Connections are cached per URL for the life of the run.
    #>
    param(
        [Parameter(Mandatory)] [string] $Url,
        [Parameter(Mandatory)] [ValidateSet('Source', 'Target')] [string] $Side
    )

    $key = "$Side|$Url".ToLowerInvariant()
    if ($script:Connections.ContainsKey($key)) { return $script:Connections[$key] }

    $tenant   = if ($Side -eq 'Source') { $SourceTenant } else { $TargetTenant }
    $clientId = if ($Side -eq 'Source') { $SourceClientId } else { $TargetClientId }
    $certPath = if ($Side -eq 'Source') { $SourceCertificatePath } else { $TargetCertificatePath }
    $cred     = if ($Side -eq 'Source') { $SourceCredential } else { $TargetCredential }

    if (-not $clientId) {
        throw "-${Side}ClientId is required. Run Register-PnPEntraIDAppForInteractiveLogin in the $Side tenant first (see .NOTES)."
    }

    Write-Log "Connecting ($Side, $AuthMode): $Url"

    $conn = Invoke-WithRetry -What "connect $Url" -Script {
        switch ($AuthMode) {
            'Interactive' {
                Connect-PnPOnline -Url $Url -Interactive -ClientId $clientId -ReturnConnection
            }
            'Certificate' {
                if (-not $certPath) { throw "-${Side}CertificatePath is required for Certificate auth." }
                $p = @{
                    Url              = $Url
                    ClientId         = $clientId
                    CertificatePath  = $certPath
                    Tenant           = "$tenant.onmicrosoft.com"
                    ReturnConnection = $true
                }
                if ($CertificatePassword) { $p.CertificatePassword = $CertificatePassword }
                Connect-PnPOnline @p
            }
            'Credentials' {
                if (-not $cred) { throw "-${Side}Credential is required for Credentials auth." }
                Connect-PnPOnline -Url $Url -Credentials $cred -ClientId $clientId -ReturnConnection
            }
        }
    }

    $script:Connections[$key] = $conn
    return $conn
}

function Test-SiteExists {
    param([string] $Url, [string] $Side)
    try {
        $adminUrl = if ($Side -eq 'Source') { $script:SourceAdmin } else { $script:TargetAdmin }
        $admin = Connect-Tenant -Url $adminUrl -Side $Side
        $site = Get-PnPTenantSite -Identity $Url -Connection $admin -ErrorAction Stop
        return [bool] $site
    }
    catch {
        return $false
    }
}

# --------------------------------------------------------------------------- #
#  Site map                                                                    #
# --------------------------------------------------------------------------- #

function Get-TargetUrlForSource {
    param([string] $SourceUrl)
    $u = [uri] $SourceUrl
    $path = $u.AbsolutePath.TrimEnd('/')
    if ([string]::IsNullOrEmpty($path) -or $ConsolidateIntoOneSite) {
        return "$script:TargetRoot/sites/$TargetPrefix"
    }
    # /sites/Finance -> Finance ; /teams/HR -> HR ; /Finance (root subsite) -> Finance
    $leaf = ($path -split '/')[-1]
    $leaf = ($leaf -replace '[^A-Za-z0-9_-]', '')
    return "$script:TargetRoot/sites/$TargetPrefix-$leaf"
}

function Get-LibraryPrefixForSource {
    # Empty for the source root site, otherwise the site's URL leaf (e.g. 'Finance')
    param([string] $SourceUrl)
    if (-not $ConsolidateIntoOneSite) { return '' }
    $path = ([uri] $SourceUrl).AbsolutePath.TrimEnd('/')
    if ([string]::IsNullOrEmpty($path)) { return '' }
    return (($path -split '/')[-1] -replace '[^A-Za-z0-9_ -]', '')
}

function New-SiteMap {
    Write-Log "Discovering sites in $script:SourceRoot"
    $admin = Connect-Tenant -Url $script:SourceAdmin -Side Source
    $sites = Get-PnPTenantSite -Connection $admin -IncludeOneDriveSites:$false |
        Where-Object {
            $_.Template -and
            ($script:SkipSiteTemplates -notcontains ($_.Template -split '#')[0]) -and
            $_.Url -notlike '*-my.sharepoint.com*' -and
            $_.Url -notlike '*/portals/*' -and
            $_.Url -notlike '*/search*' -and
            $_.Url -notlike '*/contentTypeHub*'
        } | Sort-Object Url

    $rows = foreach ($s in $sites) {
        [pscustomobject]@{
            Include       = 'Yes'
            SourceUrl     = $s.Url.TrimEnd('/')
            TargetUrl     = Get-TargetUrlForSource -SourceUrl $s.Url
            LibraryPrefix = Get-LibraryPrefixForSource -SourceUrl $s.Url
            SourceTitle   = $s.Title
            Template      = $s.Template
            StorageMB     = $s.StorageUsageCurrent
            LastModified  = $s.LastContentModifiedDate
        }
    }

    if (Test-Path $SiteMapPath) {
        # Preserve edits from a previous discover run
        $existing = Import-Csv $SiteMapPath
        $byUrl = @{}
        foreach ($e in $existing) { $byUrl[$e.SourceUrl.ToLowerInvariant()] = $e }
        foreach ($r in $rows) {
            $e = $byUrl[$r.SourceUrl.ToLowerInvariant()]
            if ($e) {
                $r.Include   = $e.Include
                $r.TargetUrl = $e.TargetUrl
                if ($e.PSObject.Properties['LibraryPrefix']) { $r.LibraryPrefix = $e.LibraryPrefix }
            }
        }
        Copy-Item $SiteMapPath "$SiteMapPath.$RunStamp.bak" -Force
    }

    $rows | Export-Csv -Path $SiteMapPath -NoTypeInformation -Encoding UTF8
    Write-Log "Wrote $($rows.Count) site(s) to $SiteMapPath - review the Include and TargetUrl columns." 'OK'

    # User map skeleton: everyone who has ever touched a site collection
    Write-Log 'Collecting users from source sites for UserMap.csv (this can take a while)...'
    $userRows = @{}
    foreach ($r in $rows) {
        try {
            $c = Connect-Tenant -Url $r.SourceUrl -Side Source
            $users = Get-PnPUser -Connection $c | Where-Object { $_.PrincipalType -eq 'User' -and $_.Email }
            foreach ($u in $users) {
                $k = $u.Email.ToLowerInvariant()
                if (-not $userRows.ContainsKey($k)) {
                    $userRows[$k] = [pscustomobject]@{
                        SourceUPN   = $u.Email
                        TargetUPN   = Convert-UpnDomain -Upn $u.Email
                        DisplayName = $u.Title
                    }
                }
            }
        }
        catch {
            Write-Log "Could not read users from $($r.SourceUrl): $($_.Exception.Message)" 'WARN'
        }
    }

    if (Test-Path $UserMapPath) {
        $existing = Import-Csv $UserMapPath
        foreach ($e in $existing) {
            $k = $e.SourceUPN.ToLowerInvariant()
            if ($userRows.ContainsKey($k)) { $userRows[$k].TargetUPN = $e.TargetUPN }
            else { $userRows[$k] = $e }
        }
        Copy-Item $UserMapPath "$UserMapPath.$RunStamp.bak" -Force
    }

    $userRows.Values | Sort-Object SourceUPN | Export-Csv -Path $UserMapPath -NoTypeInformation -Encoding UTF8
    Write-Log "Wrote $($userRows.Count) user(s) to $UserMapPath - fill in TargetUPN for anyone whose address differs." 'OK'
}

function Get-SiteMap {
    if (-not (Test-Path $SiteMapPath)) {
        throw "Site map not found at $SiteMapPath. Run with -Discover first."
    }
    $rows = Import-Csv $SiteMapPath
    if ($IncludeSites) {
        $rows = $rows | Where-Object { $IncludeSites -contains $_.SourceUrl }
    }
    else {
        $rows = $rows | Where-Object { $_.Include -match '^(y|yes|true|1)$' }
    }
    return @($rows)
}

# --------------------------------------------------------------------------- #
#  Users                                                                       #
# --------------------------------------------------------------------------- #

function Convert-UpnDomain {
    param([string] $Upn)
    if (-not $Upn) { return $Upn }
    foreach ($m in $DomainMap) {
        $pair = $m -split '='
        if ($pair.Count -eq 2 -and $Upn -like "*@$($pair[0])") {
            return ($Upn -replace "@$([regex]::Escape($pair[0]))$", "@$($pair[1])")
        }
    }
    # default: netorg15972421.onmicrosoft.com -> aro365827879.onmicrosoft.com
    if ($Upn -like "*@$SourceTenant.onmicrosoft.com") {
        return $Upn -replace "@$SourceTenant\.onmicrosoft\.com$", "@$TargetTenant.onmicrosoft.com"
    }
    return $Upn
}

function Import-UserMap {
    if (Test-Path $UserMapPath) {
        foreach ($r in Import-Csv $UserMapPath) {
            if ($r.SourceUPN -and $r.TargetUPN) {
                $script:UserMap[$r.SourceUPN.ToLowerInvariant()] = $r.TargetUPN
            }
        }
        Write-Log "Loaded $($script:UserMap.Count) user mapping(s) from $UserMapPath"
    }
    else {
        Write-Log "No UserMap.csv found - users will be mapped by domain swap only." 'WARN'
    }
}

function Resolve-TargetUser {
    <#
      Takes a source FieldUserValue (or $null) and returns a login/email usable as a
      user field value in the target, or $null if the user cannot be resolved.
    #>
    param($SourceUserValue, $TargetConnection)

    if (-not $SourceUserValue) { return $null }

    $email = $SourceUserValue.Email
    $login = $SourceUserValue.LookupValue
    if (-not $email -and $SourceUserValue.LookupId -gt 0) {
        # Not an email based principal (e.g. "System Account")
        return $null
    }
    if (-not $email) { return $null }

    $key = $email.ToLowerInvariant()
    if ($script:UserCache.ContainsKey($key)) { return $script:UserCache[$key] }

    $target = if ($script:UserMap.ContainsKey($key)) { $script:UserMap[$key] } else { Convert-UpnDomain -Upn $email }

    $resolved = $null
    if ($target) {
        try {
            $u = New-PnPUser -LoginName $target -Connection $TargetConnection -ErrorAction Stop
            if ($u) { $resolved = $u.LoginName }
        }
        catch {
            $resolved = $null
        }
    }

    if (-not $resolved) {
        if ($script:UnmappedUsers.Add($key)) {
            Write-Log "User '$email' ($login) could not be resolved in target (tried '$target'). Author/Editor will fall back to the migration account." 'WARN'
        }
    }
    $script:UserCache[$key] = $resolved
    return $resolved
}

# --------------------------------------------------------------------------- #
#  State                                                                       #
# --------------------------------------------------------------------------- #

function Get-StateFile {
    param([string] $SourceUrl)
    $name = (([uri] $SourceUrl).AbsolutePath.Trim('/') -replace '[\\/:*?"<>|]', '_')
    if (-not $name) { $name = 'root' }
    return Join-Path $StatePath "$name.json"
}

function Read-State {
    param([string] $SourceUrl)
    $f = Get-StateFile $SourceUrl
    $state = @{}
    if (Test-Path $f) {
        $json = Get-Content $f -Raw | ConvertFrom-Json
        foreach ($p in $json.PSObject.Properties) {
            $state[$p.Name] = @{
                SourceModified = ConvertTo-UtcDateTime $p.Value.SourceModified
                Size           = [long]   $p.Value.Size
                TargetId       = [int]    $p.Value.TargetId
                LastPass       = [string] $p.Value.LastPass
                Kind           = [string] $p.Value.Kind
            }
        }
    }
    return $state
}

function Save-State {
    param([string] $SourceUrl, [hashtable] $State)
    if ($DryRun) { return }
    $f = Get-StateFile $SourceUrl
    # Serialise dates as explicit UTC round-trip strings
    $out = @{}
    foreach ($k in $State.Keys) {
        $e = $State[$k]
        $out[$k] = @{
            SourceModified = (ConvertTo-UtcDateTime $e.SourceModified).ToString('o')
            Size           = $e.Size
            TargetId       = $e.TargetId
            LastPass       = $e.LastPass
            Kind           = $e.Kind
        }
    }
    $tmp = "$f.tmp"
    $out | ConvertTo-Json -Depth 4 -Compress | Set-Content -Path $tmp -Encoding UTF8
    Move-Item -Path $tmp -Destination $f -Force
}

# --------------------------------------------------------------------------- #
#  Sites                                                                       #
# --------------------------------------------------------------------------- #

function Ensure-TargetSite {
    param([string] $TargetUrl, [string] $Title, $SourceConnection)

    if (Test-SiteExists -Url $TargetUrl -Side Target) { return $true }

    if (-not $CreateMissingSites) {
        Write-Log "Target site $TargetUrl does not exist. Re-run with -CreateMissingSites or create it manually." 'ERROR'
        return $false
    }

    if ($DryRun) {
        Write-Log "Would create target site $TargetUrl ('$Title')" 'DRY'
        return $true
    }

    $admin = Connect-Tenant -Url $script:TargetAdmin -Side Target
    $owner = $TargetSiteOwner
    if (-not $owner) {
        $owner = (Get-PnPProperty -ClientObject (Get-PnPWeb -Connection $admin) -Property CurrentUser -Connection $admin).Email
    }
    if (-not $owner) {
        Write-Log "Cannot determine a site owner for $TargetUrl - pass -TargetSiteOwner <upn> (required with Certificate auth)." 'ERROR'
        return $false
    }

    Write-Log "Creating target site $TargetUrl ('$Title') owner $owner"
    Invoke-WithRetry -What "create site $TargetUrl" -Script {
        New-PnPSite -Type TeamSiteWithoutMicrosoft365Group -Title $Title -Url $TargetUrl -Owner $owner -Connection $admin -Wait | Out-Null
    } | Out-Null

    # Wait for the site to become addressable
    $deadline = (Get-Date).AddMinutes(10)
    do {
        Start-Sleep -Seconds 15
        $ok = Test-SiteExists -Url $TargetUrl -Side Target
    } while (-not $ok -and (Get-Date) -lt $deadline)

    if (-not $ok) { Write-Log "Site $TargetUrl was not ready after 10 minutes." 'ERROR'; return $false }
    Write-Report -Site $TargetUrl -List '' -Item $TargetUrl -Action Created -Detail 'Site'
    return $true
}

# --------------------------------------------------------------------------- #
#  Lists / libraries                                                           #
# --------------------------------------------------------------------------- #

function Get-SourceLists {
    param($Connection)
    $lists = Get-PnPList -Connection $Connection -Includes RootFolder, Fields, EnableVersioning, MajorVersionLimit, EnableMinorVersions, EnableAttachments, ForceCheckout, ItemCount
    $lists | Where-Object {
        -not $_.Hidden -and
        $_.ItemCount -ge 0 -and
        ($ExcludeLibraries -notcontains $_.Title) -and
        (
            ($script:DocLibTemplates -contains $_.BaseTemplate) -or
            ($IncludeLists -and ($script:ListTemplates -contains $_.BaseTemplate))
        )
    }
}

function Ensure-TargetList {
    <#
      Returns the target list object, creating it (with matching URL leaf, template,
      versioning and custom fields) when needed. Returns $null in DryRun when the
      list would need to be created.
    #>
    param($SourceList, $SourceConnection, $TargetConnection, [string] $TargetSiteUrl, [string] $LibraryPrefix = '')

    # Target naming: identical to source unless this site is being consolidated
    # into a shared site, in which case the library gets a "<Site> - " prefix.
    $targetTitle = $SourceList.Title
    $targetLeaf  = $SourceList.RootFolder.Name
    if ($LibraryPrefix) {
        $targetTitle = "$LibraryPrefix - $($SourceList.Title)"
        $targetLeaf  = (($LibraryPrefix -replace '[^A-Za-z0-9_-]', '') + ($SourceList.RootFolder.Name -replace '[^A-Za-z0-9_-]', ''))
    }

    $target = Get-PnPList -Identity $targetTitle -Connection $TargetConnection -Includes RootFolder, Fields, EnableVersioning, ForceCheckout -ErrorAction SilentlyContinue
    if (-not $target) {
        # Try by URL leaf (e.g. "Shared Documents" title may differ from "Documents")
        $target = Get-PnPList -Connection $TargetConnection -Includes RootFolder, Fields, EnableVersioning, ForceCheckout |
            Where-Object { $_.RootFolder.Name -eq $targetLeaf } | Select-Object -First 1
    }

    if (-not $target) {
        if ($DryRun) {
            Write-Log "Would create list '$targetTitle' (template $($SourceList.BaseTemplate)) in $TargetSiteUrl" 'DRY'
            return $null
        }
        $template = [Microsoft.SharePoint.Client.ListTemplateType] $SourceList.BaseTemplate
        Write-Log "Creating list '$targetTitle' ($template, url $targetLeaf) in $TargetSiteUrl"
        $p = @{
            Title      = $targetTitle
            Template   = $template
            Url        = $targetLeaf
            Connection = $TargetConnection
        }
        if ($SourceList.OnQuickLaunch) { $p.OnQuickLaunch = $true }
        Invoke-WithRetry -What "create list $targetTitle" -Script { New-PnPList @p } | Out-Null
        $target = Get-PnPList -Identity $targetTitle -Connection $TargetConnection -Includes RootFolder, Fields, EnableVersioning, ForceCheckout
        Write-Report -Site $TargetSiteUrl -List $SourceList.Title -Item $targetTitle -Action Created -Detail "List template $template"
    }

    if ($DryRun) { return $target }

    # Settings: versioning, no forced checkout during migration, attachments
    $set = @{ Identity = $target.Id; Connection = $TargetConnection }
    $set.EnableVersioning = [bool] $SourceList.EnableVersioning
    if ($SourceList.EnableVersioning -and $SourceList.MajorVersionLimit -gt 0) { $set.MajorVersions = $SourceList.MajorVersionLimit }
    if ($SourceList.BaseTemplate -eq 101) {
        $set.EnableMinorVersions = [bool] $SourceList.EnableMinorVersions
        $set.ForceCheckout = $false
    }
    else {
        $set.EnableAttachments = [bool] $SourceList.EnableAttachments
    }
    try { Set-PnPList @set | Out-Null } catch { Write-Log "Could not apply list settings on '$($target.Title)': $($_.Exception.Message)" 'WARN' }

    # Custom (non-system) fields missing in the target
    $targetInternal = @($target.Fields | ForEach-Object { $_.InternalName })
    foreach ($f in $SourceList.Fields) {
        if ($f.Hidden -or $f.FromBaseType -or $f.Sealed) { continue }
        if ($f.InternalName -in $targetInternal) { continue }
        if ($f.InternalName -in $script:SkipFields) { continue }
        if ($f.TypeAsString -in @('Lookup', 'LookupMulti', 'TaxonomyFieldType', 'TaxonomyFieldTypeMulti', 'Computed', 'Calculated')) {
            Write-Log "Field '$($f.InternalName)' ($($f.TypeAsString)) on '$($SourceList.Title)' is not portable across tenants - skipped." 'WARN'
            continue
        }
        try {
            # Strip attributes that are tenant specific
            $xml = $f.SchemaXml -replace '\s(SourceID|Version|ColName|RowOrdinal|WebId|List)="[^"]*"', ''
            Add-PnPFieldFromXml -List $target.Id -FieldXml $xml -Connection $TargetConnection | Out-Null
            Write-Log "Added field '$($f.InternalName)' to '$($target.Title)'" 'OK'
        }
        catch {
            Write-Log "Could not add field '$($f.InternalName)' to '$($target.Title)': $($_.Exception.Message)" 'WARN'
        }
    }

    return Get-PnPList -Identity $target.Id -Connection $TargetConnection -Includes RootFolder, Fields
}

# --------------------------------------------------------------------------- #
#  Document libraries                                                          #
# --------------------------------------------------------------------------- #

function Get-LibraryIndex {
    <#
      Returns a hashtable keyed by library-relative path (case-insensitive) with
      Modified / Size / Id / IsFolder for every item in the library.
    #>
    param($List, $Connection)

    $index = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $rootUrl = $List.RootFolder.ServerRelativeUrl
    $fields = @('ID', 'FileRef', 'FileLeafRef', 'FSObjType', 'Modified', 'Created', 'Author', 'Editor', 'File_x0020_Size', 'UniqueId', 'CheckoutUser')

    $items = Invoke-WithRetry -What "enumerate $($List.Title)" -Script {
        Get-PnPListItem -List $List.Id -PageSize 2000 -Fields $fields -Connection $Connection
    }

    foreach ($i in $items) {
        $ref = [string] $i['FileRef']
        if (-not $ref.StartsWith($rootUrl, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        $rel = $ref.Substring($rootUrl.Length).TrimStart('/')
        if (-not $rel) { continue }
        if ($rel -like 'Forms/*' -or $rel -eq 'Forms') { continue }

        $size = 0L
        if ($i['File_x0020_Size']) { [long]::TryParse([string] $i['File_x0020_Size'], [ref] $size) | Out-Null }

        $index[$rel] = @{
            Id        = $i.Id
            Item      = $i
            Rel       = $rel
            Name      = [string] $i['FileLeafRef']
            IsFolder  = ([int] $i['FSObjType'] -eq 1)
            Modified  = ConvertTo-UtcDateTime $i['Modified']
            Created   = ConvertTo-UtcDateTime $i['Created']
            Size      = $size
            Author    = $i['Author']
            Editor    = $i['Editor']
            CheckedOut = [bool] $i['CheckoutUser']
        }
    }
    return $index
}

function Test-NeedsCopy {
    param($Source, $Target, $StateEntry)
    if (-not $Target) { return $true }                              # not in target
    if ($StateEntry) {
        $sameMod  = [Math]::Abs(($StateEntry.SourceModified - $Source.Modified).TotalSeconds) -le 2
        if ($sameMod -and $StateEntry.Size -eq $Source.Size) { return $false }   # copied this version already
        return $true
    }
    # No state (first run after a state loss): trust the target's stamped metadata
    $sameMod = [Math]::Abs(($Target.Modified - $Source.Modified).TotalSeconds) -le 2
    return -not ($sameMod -and $Target.Size -eq $Source.Size)
}

function Set-TargetItemMetadata {
    param($TargetList, [int] $ItemId, $Source, $TargetConnection)

    $values = @{
        Created  = $Source.Created
        Modified = $Source.Modified
    }
    $author = Resolve-TargetUser -SourceUserValue $Source.Author -TargetConnection $TargetConnection
    $editor = Resolve-TargetUser -SourceUserValue $Source.Editor -TargetConnection $TargetConnection
    if ($author) { $values.Author = $author }
    if ($editor) { $values.Editor = $editor }

    Invoke-WithRetry -What "stamp metadata on item $ItemId" -Script {
        Set-PnPListItem -List $TargetList.Id -Identity $ItemId -Values $values -UpdateType SystemUpdate -Connection $TargetConnection | Out-Null
    }
}

function Sync-DocumentLibrary {
    param(
        $SourceList, $TargetList, $SourceConnection, $TargetConnection,
        [string] $SiteUrl, [hashtable] $State
    )

    $stats = [ordered]@{ Copied = 0; Updated = 0; Skipped = 0; Deleted = 0; Failed = 0; Folders = 0 }
    $listKey = $SourceList.Title

    Write-Log "Library '$($SourceList.Title)': indexing source..."
    $src = Get-LibraryIndex -List $SourceList -Connection $SourceConnection
    $tgt = @{}
    if ($TargetList) {
        Write-Log "Library '$($SourceList.Title)': indexing target..."
        $tgt = Get-LibraryIndex -List $TargetList -Connection $TargetConnection
    }
    Write-Log "Library '$($SourceList.Title)': $($src.Count) source item(s), $($tgt.Count) target item(s)"

    $targetRootSiteRel = $null
    if ($TargetList) {
        $webRel = (Get-PnPWeb -Connection $TargetConnection).ServerRelativeUrl.TrimEnd('/')
        $targetRootSiteRel = $TargetList.RootFolder.ServerRelativeUrl.Substring($webRel.Length).TrimStart('/')
    }

    # ---- folders first, shallow to deep ----
    $folders = $src.Values | Where-Object { $_.IsFolder } | Sort-Object { $_.Rel.Length }
    foreach ($f in $folders) {
        $stateKey = "$listKey|$($f.Rel)"
        if ($tgt.ContainsKey($f.Rel)) {
            $State[$stateKey] = @{ SourceModified = $f.Modified; Size = 0; TargetId = $tgt[$f.Rel].Id; LastPass = $RunStamp; Kind = 'Folder' }
            continue
        }
        if ($DryRun) {
            Write-Log "Would create folder $($f.Rel)" 'DRY'
            $stats.Folders++
            continue
        }
        try {
            $folder = Invoke-WithRetry -What "create folder $($f.Rel)" -Script {
                Resolve-PnPFolder -SiteRelativePath "$targetRootSiteRel/$($f.Rel)" -Connection $TargetConnection
            }
            $folderItem = Get-PnPProperty -ClientObject $folder -Property ListItemAllFields -Connection $TargetConnection
            if ($folderItem -and $folderItem.Id) {
                Set-TargetItemMetadata -TargetList $TargetList -ItemId $folderItem.Id -Source $f -TargetConnection $TargetConnection
                $State[$stateKey] = @{ SourceModified = $f.Modified; Size = 0; TargetId = $folderItem.Id; LastPass = $RunStamp; Kind = 'Folder' }
            }
            $stats.Folders++
            Write-Report -Site $SiteUrl -List $listKey -Item $f.Rel -Action Created -Detail 'Folder'
        }
        catch {
            $stats.Failed++
            Write-Log "Folder $($f.Rel) failed: $($_.Exception.Message)" 'ERROR'
            Write-Report -Site $SiteUrl -List $listKey -Item $f.Rel -Action Failed -Detail $_.Exception.Message
        }
    }

    # ---- files ----
    $files = $src.Values | Where-Object { -not $_.IsFolder } | Sort-Object Rel
    $n = 0
    foreach ($f in $files) {
        $n++
        $stateKey = "$listKey|$($f.Rel)"
        $existing = $tgt[$f.Rel]
        $stateEntry = $State[$stateKey]

        if (-not (Test-NeedsCopy -Source $f -Target $existing -StateEntry $stateEntry)) {
            $stats.Skipped++
            if ($stateEntry) { $stateEntry.LastPass = $RunStamp }
            else { $State[$stateKey] = @{ SourceModified = $f.Modified; Size = $f.Size; TargetId = $existing.Id; LastPass = $RunStamp; Kind = 'File' } }
            continue
        }

        $action = if ($existing) { 'Updated' } else { 'Copied' }

        if ($f.Size -gt ($MaxFileSizeMB * 1MB)) {
            $stats.Failed++
            Write-Log "$($f.Rel) is $([math]::Round($f.Size/1MB)) MB, over -MaxFileSizeMB - skipped." 'ERROR'
            Write-Report -Site $SiteUrl -List $listKey -Item $f.Rel -Action Failed -Detail 'Exceeds MaxFileSizeMB'
            continue
        }
        if ($f.CheckedOut) {
            Write-Log "$($f.Rel) is checked out at the source - copying last checked-in version." 'WARN'
        }

        if ($DryRun) {
            Write-Log "Would copy ($action) $($f.Rel) [$([math]::Round($f.Size/1KB)) KB]" 'DRY'
            if ($action -eq 'Updated') { $stats.Updated++ } else { $stats.Copied++ }
            continue
        }

        $tmp = Join-Path $TempPath ("{0}_{1}" -f ([guid]::NewGuid().ToString('N').Substring(0, 8)), ($f.Name -replace '[\\/:*?"<>|]', '_'))
        try {
            $folderRel = [System.IO.Path]::GetDirectoryName($f.Rel) -replace '\\', '/'
            $targetFolder = if ($folderRel) { "$targetRootSiteRel/$folderRel" } else { $targetRootSiteRel }

            # download
            Invoke-WithRetry -What "download $($f.Rel)" -Script {
                Get-PnPFile -Url $f.Item['FileRef'] -AsFile -Path (Split-Path $tmp -Parent) -Filename (Split-Path $tmp -Leaf) -Force -Connection $SourceConnection | Out-Null
            }

            # upload (Add-PnPFile does chunked upload for large files)
            $uploaded = Invoke-WithRetry -What "upload $($f.Rel)" -Script {
                Add-PnPFile -Path $tmp -Folder $targetFolder -NewFileName $f.Name -Connection $TargetConnection
            }
            $uploadedItem = Get-PnPProperty -ClientObject $uploaded -Property ListItemAllFields -Connection $TargetConnection

            # stamp Created/Modified/Author/Editor so the next pass sees it as "same"
            Set-TargetItemMetadata -TargetList $TargetList -ItemId $uploadedItem.Id -Source $f -TargetConnection $TargetConnection

            $State[$stateKey] = @{ SourceModified = $f.Modified; Size = $f.Size; TargetId = $uploadedItem.Id; LastPass = $RunStamp; Kind = 'File' }
            if ($action -eq 'Updated') { $stats.Updated++ } else { $stats.Copied++ }
            Write-Report -Site $SiteUrl -List $listKey -Item $f.Rel -Action $action -Detail "$($f.Size) bytes"
            if ($n % 25 -eq 0) { Write-Log "  [$n/$($files.Count)] $($f.Rel)" 'OK' }
        }
        catch {
            $stats.Failed++
            Write-Log "$($f.Rel) failed: $($_.Exception.Message)" 'ERROR'
            Write-Report -Site $SiteUrl -List $listKey -Item $f.Rel -Action Failed -Detail $_.Exception.Message
        }
        finally {
            if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        }

        # Save state every 100 files so a crash does not lose progress
        if ($n % 100 -eq 0) { Save-State -SourceUrl $SiteUrl -State $State }
    }

    # ---- mirror deletes: only items we put there, now gone at source ----
    if ($MirrorDeletes -and $TargetList) {
        $prefix = "$listKey|"
        $stale = @($State.Keys | Where-Object { $_.StartsWith($prefix) -and -not $src.ContainsKey($_.Substring($prefix.Length)) })
        # deepest first so files go before their folders
        foreach ($key in ($stale | Sort-Object { $_.Length } -Descending)) {
            $rel = $key.Substring($prefix.Length)
            if (-not $tgt.ContainsKey($rel)) { $State.Remove($key); continue }
            if ($DryRun) {
                Write-Log "Would recycle $rel (deleted at source)" 'DRY'
                $stats.Deleted++
                continue
            }
            try {
                Invoke-WithRetry -What "recycle $rel" -Script {
                    Move-PnPListItemToRecycleBin -List $TargetList.Id -Identity $tgt[$rel].Id -Force -Connection $TargetConnection
                }
                $State.Remove($key)
                $stats.Deleted++
                Write-Report -Site $SiteUrl -List $listKey -Item $rel -Action Deleted -Detail 'Recycled (deleted at source)'
            }
            catch {
                $stats.Failed++
                Write-Log "Recycle $rel failed: $($_.Exception.Message)" 'ERROR'
                Write-Report -Site $SiteUrl -List $listKey -Item $rel -Action Failed -Detail $_.Exception.Message
            }
        }
    }

    Save-State -SourceUrl $SiteUrl -State $State
    return $stats
}

# --------------------------------------------------------------------------- #
#  Generic lists                                                               #
# --------------------------------------------------------------------------- #

function Get-PortableFields {
    param($List)
    $List.Fields | Where-Object {
        -not $_.ReadOnlyField -and -not $_.Hidden -and
        ($_.InternalName -notin $script:SkipFields) -and
        ($_.TypeAsString -in @('Text', 'Note', 'Number', 'Currency', 'DateTime', 'Boolean', 'Choice',
                               'MultiChoice', 'URL', 'User', 'UserMulti', 'Integer'))
    }
}

function Convert-FieldValue {
    param($Field, $Value, $TargetConnection)
    if ($null -eq $Value) { return $null }
    switch ($Field.TypeAsString) {
        'User' {
            return Resolve-TargetUser -SourceUserValue $Value -TargetConnection $TargetConnection
        }
        'UserMulti' {
            $logins = @()
            foreach ($v in $Value) {
                $r = Resolve-TargetUser -SourceUserValue $v -TargetConnection $TargetConnection
                if ($r) { $logins += $r }
            }
            return $logins
        }
        'URL' {
            if ($Value.Url) { return "$($Value.Url), $($Value.Description)" }
            return $null
        }
        'DateTime' { return ([datetime] $Value).ToUniversalTime() }
        'MultiChoice' { return @($Value) }
        default { return $Value }
    }
}

function Sync-GenericList {
    param(
        $SourceList, $TargetList, $SourceConnection, $TargetConnection,
        [string] $SiteUrl, [hashtable] $State
    )

    $stats = [ordered]@{ Copied = 0; Updated = 0; Skipped = 0; Deleted = 0; Failed = 0; Folders = 0 }
    $listKey = $SourceList.Title

    $srcItems = Invoke-WithRetry -What "enumerate list $listKey" -Script {
        Get-PnPListItem -List $SourceList.Id -PageSize 2000 -Connection $SourceConnection
    }
    Write-Log "List '$listKey': $($srcItems.Count) source item(s)"

    $fields = @(Get-PortableFields -List $SourceList)
    $targetFieldNames = @()
    if ($TargetList) { $targetFieldNames = @($TargetList.Fields | ForEach-Object { $_.InternalName }) }

    $seen = [System.Collections.Generic.HashSet[string]]::new()

    foreach ($i in $srcItems) {
        if ([int] $i['FSObjType'] -eq 1) { continue }   # folders inside lists are not migrated
        $stateKey = "$listKey|#$($i.Id)"
        [void] $seen.Add($stateKey)
        $modified = ConvertTo-UtcDateTime $i['Modified']
        $created  = ConvertTo-UtcDateTime $i['Created']
        $stateEntry = $State[$stateKey]

        $targetId = 0
        if ($stateEntry) {
            $targetId = $stateEntry.TargetId
            if ([Math]::Abs(($stateEntry.SourceModified - $modified).TotalSeconds) -le 2) {
                $stats.Skipped++
                $stateEntry.LastPass = $RunStamp
                continue
            }
        }
        $action = if ($targetId -gt 0) { 'Updated' } else { 'Copied' }
        $label  = if ($i['Title']) { "#$($i.Id) '$($i['Title'])'" } else { "#$($i.Id)" }

        if ($DryRun) {
            Write-Log "Would copy ($action) list item $label" 'DRY'
            if ($action -eq 'Updated') { $stats.Updated++ } else { $stats.Copied++ }
            continue
        }

        try {
            $values = @{}
            foreach ($fld in $fields) {
                if ($fld.InternalName -notin $targetFieldNames) { continue }
                $v = Convert-FieldValue -Field $fld -Value $i[$fld.InternalName] -TargetConnection $TargetConnection
                if ($null -ne $v -and -not ($v -is [array] -and $v.Count -eq 0)) { $values[$fld.InternalName] = $v }
            }

            $author = Resolve-TargetUser -SourceUserValue $i['Author'] -TargetConnection $TargetConnection
            $editor = Resolve-TargetUser -SourceUserValue $i['Editor'] -TargetConnection $TargetConnection
            $sys = @{ Created = $created; Modified = $modified }
            if ($author) { $sys.Author = $author }
            if ($editor) { $sys.Editor = $editor }

            $targetItem = $null
            if ($targetId -gt 0) {
                $targetItem = Get-PnPListItem -List $TargetList.Id -Id $targetId -Connection $TargetConnection -ErrorAction SilentlyContinue
            }
            if ($targetItem) {
                Invoke-WithRetry -What "update item $label" -Script {
                    Set-PnPListItem -List $TargetList.Id -Identity $targetId -Values $values -UpdateType SystemUpdate -Connection $TargetConnection | Out-Null
                }
            }
            else {
                $targetItem = Invoke-WithRetry -What "add item $label" -Script {
                    Add-PnPListItem -List $TargetList.Id -Values $values -Connection $TargetConnection
                }
                $targetId = $targetItem.Id
                $action = 'Copied'
            }

            Invoke-WithRetry -What "stamp item $label" -Script {
                Set-PnPListItem -List $TargetList.Id -Identity $targetId -Values $sys -UpdateType SystemUpdate -Connection $TargetConnection | Out-Null
            }

            # attachments (added if missing by name)
            if ($SourceList.EnableAttachments -and $i['Attachments']) {
                $srcAtt = Get-PnPProperty -ClientObject $i -Property AttachmentFiles -Connection $SourceConnection
                $tgtItem = Get-PnPListItem -List $TargetList.Id -Id $targetId -Connection $TargetConnection
                $tgtAtt  = Get-PnPProperty -ClientObject $tgtItem -Property AttachmentFiles -Connection $TargetConnection
                $have = @($tgtAtt | ForEach-Object { $_.FileName })
                foreach ($a in $srcAtt) {
                    if ($a.FileName -in $have) { continue }
                    $tmp = Join-Path $TempPath ("{0}_{1}" -f ([guid]::NewGuid().ToString('N').Substring(0, 8)), $a.FileName)
                    try {
                        Get-PnPFile -Url $a.ServerRelativeUrl -AsFile -Path (Split-Path $tmp -Parent) -Filename (Split-Path $tmp -Leaf) -Force -Connection $SourceConnection | Out-Null
                        Add-PnPListItemAttachment -List $TargetList.Id -Identity $targetId -Path $tmp -NewFileName $a.FileName -Connection $TargetConnection | Out-Null
                    }
                    finally {
                        if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
                    }
                }
            }

            $State[$stateKey] = @{ SourceModified = $modified; Size = 0; TargetId = $targetId; LastPass = $RunStamp; Kind = 'ListItem' }
            if ($action -eq 'Updated') { $stats.Updated++ } else { $stats.Copied++ }
            Write-Report -Site $SiteUrl -List $listKey -Item $label -Action $action
        }
        catch {
            $stats.Failed++
            Write-Log "List item $label failed: $($_.Exception.Message)" 'ERROR'
            Write-Report -Site $SiteUrl -List $listKey -Item $label -Action Failed -Detail $_.Exception.Message
        }
    }

    if ($MirrorDeletes -and $TargetList) {
        $prefix = "$listKey|#"
        $stale = @($State.Keys | Where-Object { $_.StartsWith($prefix) -and -not $seen.Contains($_) })
        foreach ($key in $stale) {
            $tid = $State[$key].TargetId
            if ($DryRun) { Write-Log "Would recycle list item target #$tid (deleted at source)" 'DRY'; $stats.Deleted++; continue }
            try {
                Move-PnPListItemToRecycleBin -List $TargetList.Id -Identity $tid -Force -Connection $TargetConnection -ErrorAction SilentlyContinue
                $State.Remove($key)
                $stats.Deleted++
                Write-Report -Site $SiteUrl -List $listKey -Item "target #$tid" -Action Deleted -Detail 'Recycled (deleted at source)'
            }
            catch {
                $stats.Failed++
                Write-Log "Recycle target #$tid failed: $($_.Exception.Message)" 'ERROR'
            }
        }
    }

    Save-State -SourceUrl $SiteUrl -State $State
    return $stats
}

# --------------------------------------------------------------------------- #
#  Site processing                                                             #
# --------------------------------------------------------------------------- #

function Sync-Site {
    param([pscustomobject] $Map)

    $sourceUrl = $Map.SourceUrl.TrimEnd('/')
    $targetUrl = $Map.TargetUrl.TrimEnd('/')
    $libPrefix = ''
    if ($Map.PSObject.Properties['LibraryPrefix']) { $libPrefix = [string] $Map.LibraryPrefix }
    elseif ($ConsolidateIntoOneSite) { $libPrefix = Get-LibraryPrefixForSource -SourceUrl $sourceUrl }
    Write-Log ('=' * 78)
    Write-Log "SITE  $sourceUrl  ->  $targetUrl"
    Write-Log ('=' * 78)

    $srcConn = Connect-Tenant -Url $sourceUrl -Side Source
    $srcWeb  = Get-PnPWeb -Connection $srcConn

    if (-not (Ensure-TargetSite -TargetUrl $targetUrl -Title $srcWeb.Title -SourceConnection $srcConn)) {
        Write-Report -Site $sourceUrl -List '' -Item $targetUrl -Action Failed -Detail 'Target site missing'
        return
    }

    $tgtConn = $null
    if (-not ($DryRun -and -not (Test-SiteExists -Url $targetUrl -Side Target))) {
        $tgtConn = Connect-Tenant -Url $targetUrl -Side Target
    }

    $state = Read-State -SourceUrl $sourceUrl
    $lists = @(Get-SourceLists -Connection $srcConn)
    Write-Log "$($lists.Count) list(s)/library(ies) selected for migration"

    foreach ($list in $lists) {
        $targetList = $null
        if ($tgtConn) {
            try {
                $targetList = Ensure-TargetList -SourceList $list -SourceConnection $srcConn -TargetConnection $tgtConn -TargetSiteUrl $targetUrl -LibraryPrefix $libPrefix
            }
            catch {
                Write-Log "Could not prepare target list '$($list.Title)': $($_.Exception.Message)" 'ERROR'
                Write-Report -Site $sourceUrl -List $list.Title -Item $list.Title -Action Failed -Detail $_.Exception.Message
                continue
            }
        }

        $isLibrary = $script:DocLibTemplates -contains $list.BaseTemplate
        try {
            if ($isLibrary) {
                $stats = Sync-DocumentLibrary -SourceList $list -TargetList $targetList -SourceConnection $srcConn -TargetConnection $tgtConn -SiteUrl $sourceUrl -State $state
            }
            else {
                $stats = Sync-GenericList -SourceList $list -TargetList $targetList -SourceConnection $srcConn -TargetConnection $tgtConn -SiteUrl $sourceUrl -State $state
            }
        }
        catch {
            Write-Log "List '$($list.Title)' aborted: $($_.Exception.Message)" 'ERROR'
            Write-Report -Site $sourceUrl -List $list.Title -Item $list.Title -Action Failed -Detail $_.Exception.Message
            Save-State -SourceUrl $sourceUrl -State $state
            continue
        }

        [pscustomobject]@{
            Site    = $sourceUrl
            Target  = $targetUrl
            List    = $list.Title
            Kind    = if ($isLibrary) { 'Library' } else { 'List' }
            Copied  = $stats.Copied
            Updated = $stats.Updated
            Skipped = $stats.Skipped
            Deleted = $stats.Deleted
            Failed  = $stats.Failed
            Folders = $stats.Folders
        } | Export-Csv -Path $script:SummaryFile -Append -NoTypeInformation -Encoding UTF8

        $lvl = if ($stats.Failed -gt 0) { 'WARN' } else { 'OK' }
        Write-Log ("'{0}': copied {1}, updated {2}, skipped {3}, deleted {4}, failed {5}" -f $list.Title, $stats.Copied, $stats.Updated, $stats.Skipped, $stats.Deleted, $stats.Failed) $lvl
    }

    # Sub-sites (classic subsites under this site collection)
    try {
        $subs = Get-PnPSubWeb -Recurse -Connection $srcConn
        foreach ($sw in $subs) {
            Write-Log "Sub-site found: $($sw.Url) - add it to SiteMap.csv as its own row if it should be migrated (it is NOT migrated automatically)." 'WARN'
        }
    }
    catch { }
}

# --------------------------------------------------------------------------- #
#  Main                                                                        #
# --------------------------------------------------------------------------- #

Write-Log "SharePoint tenant migration  $script:SourceRoot  ->  $script:TargetRoot/sites/$TargetPrefix*"
Write-Log "Mode: $(if ($Discover) { 'DISCOVER' } elseif ($DryRun) { 'DRY RUN' } else { 'MIGRATE' })   Auth: $AuthMode   IncludeLists: $IncludeLists   MirrorDeletes: $MirrorDeletes   Consolidate: $ConsolidateIntoOneSite"
Write-Log "Log: $script:LogFile"

if ($AuthMode -eq 'Credentials') {
    Write-Log 'Credentials auth only works for accounts without MFA. Prefer -AuthMode Interactive or Certificate.' 'WARN'
}

try {
    if ($Discover) {
        New-SiteMap
        Write-Log 'Discovery complete. Edit SiteMap.csv / UserMap.csv, then run again with -DryRun.' 'OK'
        return
    }

    Import-UserMap
    $map = Get-SiteMap
    if ($map.Count -eq 0) { throw 'No sites selected. Check the Include column in SiteMap.csv or -IncludeSites.' }
    Write-Log "$($map.Count) site(s) to process"

    $started = Get-Date
    foreach ($m in $map) {
        try {
            Sync-Site -Map $m
        }
        catch {
            Write-Log "Site $($m.SourceUrl) aborted: $($_.Exception.Message)" 'ERROR'
            Write-Report -Site $m.SourceUrl -List '' -Item $m.SourceUrl -Action Failed -Detail $_.Exception.Message
        }
    }

    if ($AssociateWithHub) {
        $hubUrl = "$script:TargetRoot/sites/$TargetPrefix"
        if ($DryRun) {
            Write-Log "Would register $hubUrl as a hub and associate $($map.Count - 1) site(s) with it" 'DRY'
        }
        else {
            try {
                $admin = Connect-Tenant -Url $script:TargetAdmin -Side Target
                if (-not (Get-PnPHubSite -Identity $hubUrl -Connection $admin -ErrorAction SilentlyContinue)) {
                    Register-PnPHubSite -Site $hubUrl -Connection $admin | Out-Null
                    Write-Log "Registered hub site $hubUrl" 'OK'
                }
                foreach ($m in $map) {
                    $t = $m.TargetUrl.TrimEnd('/')
                    if ($t -ieq $hubUrl) { continue }
                    try {
                        Add-PnPHubSiteAssociation -Site $t -HubSite $hubUrl -Connection $admin
                        Write-Log "Associated $t with hub" 'OK'
                    }
                    catch { Write-Log "Hub association for $t failed: $($_.Exception.Message)" 'WARN' }
                }
            }
            catch { Write-Log "Hub registration failed: $($_.Exception.Message)" 'WARN' }
        }
    }

    Write-Log ('=' * 78)
    if (Test-Path $script:SummaryFile) {
        $sum = Import-Csv $script:SummaryFile
        $tot = [ordered]@{}
        foreach ($c in 'Copied', 'Updated', 'Skipped', 'Deleted', 'Failed') {
            $tot[$c] = ($sum | Measure-Object -Property $c -Sum).Sum
        }
        Write-Log ("PASS COMPLETE in {0:hh\:mm\:ss} - copied {1}, updated {2}, skipped {3}, deleted {4}, failed {5}" -f ((Get-Date) - $started), $tot.Copied, $tot.Updated, $tot.Skipped, $tot.Deleted, $tot.Failed) $(if ($tot.Failed -gt 0) { 'WARN' } else { 'OK' })
    }
    if ($script:UnmappedUsers.Count -gt 0) {
        Write-Log "$($script:UnmappedUsers.Count) user(s) could not be mapped - add them to UserMap.csv and re-run to fix Author/Editor:" 'WARN'
        $script:UnmappedUsers | Sort-Object | ForEach-Object { Write-Log "    $_" 'WARN' }
    }
    Write-Log "Report:  $script:ReportFile"
    Write-Log "Summary: $script:SummaryFile"
}
finally {
    foreach ($c in $script:Connections.Values) {
        try { Disconnect-PnPOnline -Connection $c -ErrorAction SilentlyContinue } catch { }
    }
}
