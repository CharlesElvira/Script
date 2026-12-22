<#
.SYNOPSIS
  Copies a local folder (with subfolders) into a SharePoint document library using
  Microsoft Graph and an Entra app registration with a client secret (app-only).
  No modules needed. Windows PowerShell 5.1.

  App registration needs Microsoft Graph APPLICATION permission
  Sites.ReadWrite.All (or Sites.Selected + write on this site), with admin consent.

.EXAMPLE
  .\Upload-ToSharePoint-Graph.ps1 -TenantId "<tenant-id>" -ClientId "<app-id>"
  # Prompts for the client secret. Re-run with -SkipExisting to resume.
  # -Threads 4 (default) uploads 4 files at once; 1 = one at a time.

.EXAMPLE
  Datto RMM component (runs as SYSTEM, no prompt possible). Create component variables:
    TenantId, ClientId, ClientSecret (type: Password), SkipExisting (true/false, optional)
  Datto exposes them as environment variables; the script reads them automatically.
  The secret is never stored in this file or in the repository.
#>
param(
    [string]$TenantId     = $env:TenantId,               # Directory (tenant) ID or aro365797529.onmicrosoft.com
    [string]$ClientId     = $env:ClientId,               # Application (client) ID
    [string]$Source       = 'E:\Office Computer',
    [string]$SiteHost     = 'aro365797529.sharepoint.com',
    [string]$SitePath     = '/sites/GBC-Administration',
    [string]$LibraryName  = 'Documents',                 # Library display name
    [string]$TargetFolder = 'Office Computer',           # Folder inside the library ('' = library root)
    [switch]$SkipExisting,                               # Skip files already uploaded with the same size
    [switch]$CheckOnly,                                  # Only list names/paths SharePoint will reject, upload nothing
    [ValidateRange(1,16)] [int]$Threads = $(if ($env:Threads) { [int]$env:Threads } else { 4 }),  # files uploaded at the same time
    [string]$LogPath      = (Join-Path $env:ProgramData ("LEK\GBC-Migration-{0:yyyyMMdd-HHmmss}.csv" -f (Get-Date)))
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
[Net.ServicePointManager]::DefaultConnectionLimit = 64     # .NET default is 2 per host, which would cap the threads
[Net.ServicePointManager]::Expect100Continue = $false

if ($env:SkipExisting -eq 'true') { $SkipExisting = $true }
$interactive = [Environment]::UserInteractive -and ($env:USERNAME -ne "$env:COMPUTERNAME$")
if (-not $TenantId) {
    if ($interactive) { $TenantId = (Read-Host "Directory (tenant) ID").Trim() }
    else { throw "TenantId not provided: add a component variable named TenantId in Datto RMM." }
}
if (-not $ClientId) {
    if ($interactive) { $ClientId = (Read-Host "Application (client) ID").Trim() }
    else { throw "ClientId not provided: add a component variable named ClientId in Datto RMM." }
}
New-Item -ItemType Directory -Path (Split-Path $LogPath) -Force | Out-Null

if ($env:ClientSecret) {
    $ClientSecret = $env:ClientSecret                     # Datto RMM component variable
} elseif ($interactive) {
    $secure = Read-Host "Client secret value" -AsSecureString
    $ClientSecret = [Runtime.InteropServices.Marshal]::PtrToStringAuto(
                      [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure))
} else {
    throw "ClientSecret not provided: add a component variable named ClientSecret (type Password) in Datto RMM."
}

# ---------------- helpers (shared with the worker threads) ----------------
$Helpers = {
function Get-AuthHeader {
    $c = $global:GbcCfg
    if (-not $global:GbcTok -or ((Get-Date) - $global:GbcTokTime).TotalMinutes -gt 45) {
        $body = @{
            client_id     = $c.ClientId
            client_secret = $c.ClientSecret
            scope         = 'https://graph.microsoft.com/.default'
            grant_type    = 'client_credentials'
        }
        try {
            $r = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$($c.TenantId)/oauth2/v2.0/token" -Body $body
        } catch {
            throw "Sign-in to tenant '$($c.TenantId)' failed: $($_.ErrorDetails.Message)"
        }
        $global:GbcTok = $r.access_token
        $global:GbcTokTime = Get-Date
    }
    @{ Authorization = "Bearer $global:GbcTok" }
}

function Get-StatusCode($err) {
    try { if ($err.Exception.Data['StatusCode']) { return [int]$err.Exception.Data['StatusCode'] } } catch {}
    try { [int]$err.Exception.Response.StatusCode } catch { 0 }
}

function Invoke-Graph {
    param(
        [string]$Method = 'GET',
        [string]$Uri,
        $Body,
        [string]$ContentType = 'application/json; charset=utf-8',
        [hashtable]$ExtraHeaders,
        [switch]$NoAuth                                    # upload session URLs must NOT get a token
    )
    $full = if ($Uri -like 'https://*') { $Uri } else { "https://graph.microsoft.com/v1.0$Uri" }
    if ($Body -is [string]) { $Body = [Text.Encoding]::UTF8.GetBytes($Body) }   # keep accents/unicode intact

    for ($try = 1; $try -le 8; $try++) {
        $h = if ($NoAuth) { @{} } else { Get-AuthHeader }
        if ($ExtraHeaders) { foreach ($k in $ExtraHeaders.Keys) { $h[$k] = $ExtraHeaders[$k] } }
        $p = @{ Method = $Method; Uri = $full; Headers = $h; UseBasicParsing = $true }
        if ($null -ne $Body) { $p.Body = $Body; $p.ContentType = $ContentType }
        try {
            return Invoke-RestMethod @p
        } catch {
            $code = Get-StatusCode $_
            if ($code -in 429, 500, 502, 503, 504 -and $try -lt 8) {
                $wait = 5 * $try
                try { $ra = $_.Exception.Response.Headers['Retry-After']; if ($ra) { $wait = [int]$ra } } catch {}
                $global:GbcThrottled++
                if ($global:GbcCfg.Verbose) { Write-Host "  Throttled/busy ($code), waiting $wait s..." -ForegroundColor DarkYellow }
                Start-Sleep -Seconds $wait
                continue
            }
            $detail = $_.ErrorDetails.Message
            if (-not $detail) {
                try { $sr = New-Object IO.StreamReader($_.Exception.Response.GetResponseStream()); $detail = $sr.ReadToEnd() } catch {}
            }
            try { $j = $detail | ConvertFrom-Json; if ($j.error.message) { $detail = "$($j.error.code): $($j.error.message)" } } catch {}
            $ex = New-Object System.Exception("Graph $Method $full -> HTTP $code. $detail", $_.Exception)
            $ex.Data['StatusCode'] = $code
            throw $ex
        }
    }
}

# Uploads one file; returns @{ Status; Error }
function Send-OneFile($job) {
    $driveId = $job.DriveId; $enc = $job.Enc
    $status = 'Uploaded'; $errMsg = ''
    try {
        if ($job.SkipExisting) {
            try {
                $existing = Invoke-Graph -Uri "/drives/$driveId/root:/${enc}"
                if ($existing.size -eq $job.Length) { $status = 'Skipped (exists)' }
            } catch { if ((Get-StatusCode $_) -ne 404) { throw } }
        }
        if ($status -eq 'Uploaded') {
            $fsi = @{ createdDateTime = $job.Created; lastModifiedDateTime = $job.Modified }
            $item = $null
            if ($job.Length -le 4MB) {
                $bytes = [IO.File]::ReadAllBytes($job.FullName)
                $item  = Invoke-Graph -Method Put -Uri "/drives/$driveId/root:/${enc}:/content" -Body $bytes -ContentType 'application/octet-stream'
            } else {
                # Start the session WITHOUT fileSystemInfo (Graph rejects it here with 400); dates are set after upload
                $sessBody = @{ item = @{ '@microsoft.graph.conflictBehavior' = 'replace' } } | ConvertTo-Json -Depth 5
                try {
                    $sess = Invoke-Graph -Method Post -Uri "/drives/$driveId/root:/${enc}:/createUploadSession" -Body $sessBody
                } catch {
                    if ((Get-StatusCode $_) -ne 400) { throw }
                    $sess = Invoke-Graph -Method Post -Uri "/drives/$driveId/root:/${enc}:/createUploadSession" -Body '{}'
                }
                $chunkSize = 320KB * 32       # 10 MB, must be a multiple of 320 KB
                $fs = [IO.File]::OpenRead($job.FullName)
                try {
                    $buffer = New-Object byte[] $chunkSize
                    $pos = 0; $len = $job.Length
                    while ($pos -lt $len) {
                        $n = $fs.Read($buffer, 0, $chunkSize)
                        if ($n -eq $chunkSize) { $data = $buffer } else { $data = New-Object byte[] $n; [Array]::Copy($buffer, $data, $n) }
                        $resp = Invoke-Graph -Method Put -Uri $sess.uploadUrl -Body $data -ContentType 'application/octet-stream' -NoAuth `
                            -ExtraHeaders @{ 'Content-Range' = "bytes $pos-$($pos + $n - 1)/$len" }
                        $pos += $n
                    }
                    if ($resp.id) { $item = $resp }
                } finally { $fs.Close() }
            }
            # Keep original dates - never fails the file
            try {
                if (-not $item.id) { $item = Invoke-Graph -Uri "/drives/$driveId/root:/${enc}" }
                Invoke-Graph -Method Patch -Uri "/drives/$driveId/items/$($item.id)" -Body (@{ fileSystemInfo = $fsi } | ConvertTo-Json) | Out-Null
            } catch {
                $status = 'Uploaded (dates not kept)'; $errMsg = $_.Exception.Message
            }
        }
    } catch {
        $status = 'Failed'; $errMsg = $_.Exception.Message
    }
    [pscustomobject]@{ Status = $status; Error = $errMsg }
}
}   # end $Helpers

. $Helpers
$global:GbcCfg = @{ TenantId = $TenantId; ClientId = $ClientId; ClientSecret = $ClientSecret; Verbose = $true }
$global:GbcThrottled = 0

# SharePoint reserves the folder name "Forms" (list forms folder) - upload such folders as "Forms_"
function Get-SafePath([string]$path, [switch]$IsFile) {
    $parts = $path -split '/'
    $last  = if ($IsFile) { $parts.Count - 2 } else { $parts.Count - 1 }
    for ($k = 0; $k -le $last; $k++) { if ($parts[$k] -eq 'forms') { $parts[$k] = $parts[$k] + '_' } }
    $parts -join '/'
}

function ConvertTo-GraphPath([string]$path) {
    (($path -split '/') | Where-Object { $_ } | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/'
}

$script:folders = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
function Confirm-Folder([string]$relPath) {
    if (-not $relPath -or $script:folders.Contains($relPath)) { return }
    $parent = if ($relPath.Contains('/')) { $relPath.Substring(0, $relPath.LastIndexOf('/')) } else { '' }
    $name   = $relPath.Substring($relPath.LastIndexOf('/') + 1)
    Confirm-Folder $parent
    $uri = if ($parent) { "/drives/$driveId/root:/$(ConvertTo-GraphPath $parent):/children" } else { "/drives/$driveId/root/children" }
    $body = @{ name = $name; folder = @{}; '@microsoft.graph.conflictBehavior' = 'fail' } | ConvertTo-Json
    try { Invoke-Graph -Method Post -Uri $uri -Body $body | Out-Null }
    catch { if ((Get-StatusCode $_) -ne 409) { throw } }   # 409 = already exists, fine
    [void]$script:folders.Add($relPath)
}

# ---------------- find site + library ----------------
Write-Host "Connecting to $SiteHost$SitePath ..." -ForegroundColor Cyan
$site   = Invoke-Graph -Uri "/sites/${SiteHost}:${SitePath}"
$drives = Invoke-Graph -Uri "/sites/$($site.id)/drives"
$drive  = $drives.value | Where-Object { $_.name -eq $LibraryName } | Select-Object -First 1
if (-not $drive) { throw "Library '$LibraryName' not found. Libraries on this site: $(($drives.value.name) -join ', ')" }
$driveId = $drive.id
Write-Host "Target: $($site.webUrl) / $LibraryName / $TargetFolder" -ForegroundColor Green

# ---------------- gather source ----------------
$srcRoot = (Resolve-Path -LiteralPath $Source).Path.TrimEnd('\')
$enumErr = $null
$files = Get-ChildItem -LiteralPath $srcRoot -Recurse -File -Force -ErrorAction SilentlyContinue -ErrorVariable enumErr |
         Where-Object { $_.Name -notin 'desktop.ini', 'Thumbs.db' -and $_.Name -notlike '~$*' }
$dirs  = Get-ChildItem -LiteralPath $srcRoot -Recurse -Directory -Force -ErrorAction SilentlyContinue |
         Sort-Object { $_.FullName.Length }
$totalBytes = ($files | Measure-Object Length -Sum).Sum
Write-Host ("{0} files, {1:N2} GB, {2} folders" -f @($files).Count, ($totalBytes / 1GB), @($dirs).Count) -ForegroundColor Cyan
if ($enumErr) { Write-Warning "$($enumErr.Count) item(s) could not be read (permissions or path too long) - see log." }

# ---------------- name check (SharePoint rules) ----------------
$reserved = '^(\.lock|CON|PRN|AUX|NUL|COM\d|LPT\d|desktop\.ini)$'
$bad = foreach ($it in @($dirs) + @($files)) {
    $rel  = $it.FullName.Substring($srcRoot.Length).TrimStart('\')
    $name = $it.Name
    $why  = @()
    if ($name -match '[\"\*:<>\?/\\\|]')            { $why += 'invalid character' }
    if ($name -match '[ \.]$')                      { $why += 'ends with space or period' }
    if ($name -match '^ ')                          { $why += 'starts with space' }
    if ($name -match $reserved -or $name -match '_vti_') { $why += 'reserved name' }
    if ($name -like '~$*' -and $it.PSIsContainer)   { $why += 'starts with ~$' }
    if ($it.PSIsContainer -and $name -eq 'forms') { $why += 'reserved folder name Forms - will upload as Forms_' }
    $full = "$SitePath/Shared Documents/$TargetFolder/$($rel -replace '\\','/')"
    if ($full.Length -gt 400)                       { $why += "path too long ($($full.Length) > 400)" }
    if ($why) { [pscustomobject]@{ Type = $(if ($it.PSIsContainer) {'Folder'} else {'File'}); Path = $rel; Problem = ($why -join '; ') } }
}
if ($CheckOnly) {
    $chk = $LogPath -replace '\.csv$', '-NameCheck.csv'
    if ($bad) {
        $bad | Format-Table -AutoSize -Wrap | Out-String -Width 220 | Write-Host
        $bad | Export-Csv -LiteralPath $chk -NoTypeInformation -Encoding UTF8
        Write-Host "$(@($bad).Count) problem name(s). List saved to $chk" -ForegroundColor Yellow
    } else { Write-Host "No problem names found." -ForegroundColor Green }
    return
}
if ($bad) { Write-Warning "$(@($bad).Count) file/folder name(s) SharePoint will reject - run with -CheckOnly to list them." }

$results = New-Object System.Collections.Generic.List[object]
foreach ($e in $enumErr) { $results.Add([pscustomobject]@{ Status = 'ReadError'; Path = $e.TargetObject; SizeMB = ''; Error = $e.Exception.Message }) }

$TargetFolder = $TargetFolder.Trim('/')
Confirm-Folder $TargetFolder          # if the top folder can't be made, stop here
$folderFails = 0
foreach ($d in $dirs) {   # create empty folders too; a bad folder is logged and skipped
    $rel = $d.FullName.Substring($srcRoot.Length).TrimStart('\') -replace '\\', '/'
    try {
        Confirm-Folder (Get-SafePath ((@($TargetFolder, $rel) | Where-Object { $_ }) -join '/'))
    } catch {
        $folderFails++
        Write-Host "  FOLDER FAILED: $rel - $($_.Exception.Message)" -ForegroundColor Red
        $results.Add([pscustomobject]@{ Status = 'FolderFailed'; Path = $rel; SizeMB = ''; Error = $_.Exception.Message })
    }
}
if ($folderFails) { Write-Warning "$folderFails folder(s) could not be created; files inside them will fail and be listed in the log." }

# ---------------- upload (parallel) ----------------
$workerScript = [scriptblock]::Create(@"
param(`$cfg, `$job)
`$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
[Net.ServicePointManager]::DefaultConnectionLimit = 64
[Net.ServicePointManager]::Expect100Continue = `$false
`$global:GbcCfg = `$cfg
$($Helpers.ToString())
Send-OneFile `$job
"@)
$cfgW = @{ TenantId = $TenantId; ClientId = $ClientId; ClientSecret = $ClientSecret; Verbose = $false }
$pool = [runspacefactory]::CreateRunspacePool(1, $Threads)
$pool.Open()
Write-Host "Uploading with $Threads thread(s)..." -ForegroundColor Cyan

$i = 0; $doneBytes = 0
$cnt = @{ Uploaded = 0; Skipped = 0; Failed = 0 }
$lastReport = Get-Date
$fileCount = @($files).Count
$running = New-Object System.Collections.Generic.List[object]

function Receive-Done([switch]$All) {
    do {
        $finished = @($running | Where-Object { $_.Handle.IsCompleted })
        foreach ($w in $finished) {
            $r = $null
            try { $r = $w.PS.EndInvoke($w.Handle) | Select-Object -Last 1 } catch { }
            if (-not $r) {
                $msg = if ($w.PS.Streams.Error.Count) { $w.PS.Streams.Error[0].ToString() } else { 'worker returned nothing' }
                $r = [pscustomobject]@{ Status = 'Failed'; Error = $msg }
            }
            $w.PS.Dispose(); [void]$running.Remove($w)
            $script:i++; $script:doneBytes += $w.Length
            $results.Add([pscustomobject]@{ Status = $r.Status; Path = $w.Rel; SizeMB = [math]::Round($w.Length / 1MB, 2); Error = $r.Error })
            if ($r.Status -like 'Uploaded*') { $cnt.Uploaded++ } elseif ($r.Status -like 'Skipped*') { $cnt.Skipped++ } else {
                $cnt.Failed++; Write-Host "  FAILED: $($w.Rel) - $($r.Error)" -ForegroundColor Red }
            if ($script:i % 100 -eq 0 -or ((Get-Date) - $script:lastReport).TotalMinutes -ge 2 -or $script:i -eq $fileCount) {
                Write-Host ("[{0:HH:mm}] {1}/{2} files, {3:N1} of {4:N1} GB - uploaded {5}, skipped {6}, failed {7}" -f (Get-Date), $script:i, $fileCount, ($script:doneBytes/1GB), ($totalBytes/1GB), $cnt.Uploaded, $cnt.Skipped, $cnt.Failed)
                $script:lastReport = Get-Date
            }
            $pct = if ($totalBytes) { [math]::Min(100, [int](100 * $script:doneBytes / $totalBytes)) } else { 100 }
            Write-Progress -Activity "Uploading to SharePoint ($Threads threads)" -Status "$($script:i) / $fileCount" -PercentComplete $pct
        }
        if ($All -and $running.Count) { Start-Sleep -Milliseconds 200 }
    } while ($All -and $running.Count)
}

foreach ($f in $files) {
    while ($running.Count -ge $Threads) { Receive-Done; if ($running.Count -ge $Threads) { Start-Sleep -Milliseconds 100 } }
    $rel    = $f.FullName.Substring($srcRoot.Length).TrimStart('\') -replace '\\', '/'
    $target = Get-SafePath ((@($TargetFolder, $rel) | Where-Object { $_ }) -join '/') -IsFile
    $job = @{
        FullName = $f.FullName; Length = $f.Length; DriveId = $driveId; Enc = (ConvertTo-GraphPath $target)
        SkipExisting = [bool]$SkipExisting
        Created  = $f.CreationTimeUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
        Modified = $f.LastWriteTimeUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
    }
    $ps = [powershell]::Create(); $ps.RunspacePool = $pool
    [void]$ps.AddScript($workerScript).AddArgument($cfgW).AddArgument($job)
    $running.Add([pscustomobject]@{ PS = $ps; Handle = $ps.BeginInvoke(); Rel = $rel; Length = $f.Length })
}
Receive-Done -All
$pool.Close(); $pool.Dispose()
Write-Progress -Activity "Uploading to SharePoint" -Completed

$results | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Encoding UTF8
$ClientSecret = $null; $cfgW = $null; $global:GbcCfg = $null
Write-Host "`nSummary:" -ForegroundColor Cyan
$results | Group-Object Status | Sort-Object Count -Descending | ForEach-Object { Write-Host ("  {0,-28} {1}" -f $_.Name, $_.Count) }
Write-Host "Log: $LogPath" -ForegroundColor Cyan
Write-Host "Re-run with -SkipExisting to retry only what failed or is missing." -ForegroundColor Cyan
