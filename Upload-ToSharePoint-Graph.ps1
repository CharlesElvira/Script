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
    [string]$LogPath      = (Join-Path $env:ProgramData ("LEK\GBC-Migration-{0:yyyyMMdd-HHmmss}.csv" -f (Get-Date)))
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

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

# ---------------- helpers ----------------
$script:token = $null
$script:tokenTime = [datetime]::MinValue

function Get-AuthHeader {
    if (-not $script:token -or ((Get-Date) - $script:tokenTime).TotalMinutes -gt 45) {
        $body = @{
            client_id     = $ClientId
            client_secret = $ClientSecret
            scope         = 'https://graph.microsoft.com/.default'
            grant_type    = 'client_credentials'
        }
        try {
            $r = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body $body
        } catch {
            throw "Sign-in to tenant '$TenantId' failed: $($_.ErrorDetails.Message)"
        }
        $script:token = $r.access_token
        $script:tokenTime = Get-Date
    }
    @{ Authorization = "Bearer $script:token" }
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

    for ($try = 1; $try -le 6; $try++) {
        $h = if ($NoAuth) { @{} } else { Get-AuthHeader }
        if ($ExtraHeaders) { foreach ($k in $ExtraHeaders.Keys) { $h[$k] = $ExtraHeaders[$k] } }
        $p = @{ Method = $Method; Uri = $full; Headers = $h; UseBasicParsing = $true }
        if ($null -ne $Body) { $p.Body = $Body; $p.ContentType = $ContentType }
        try {
            return Invoke-RestMethod @p
        } catch {
            $code = Get-StatusCode $_
            if ($code -in 429, 500, 502, 503, 504 -and $try -lt 6) {
                $wait = 5 * $try
                try { $ra = $_.Exception.Response.Headers['Retry-After']; if ($ra) { $wait = [int]$ra } } catch {}
                Write-Host "  Throttled/busy ($code), waiting $wait s..." -ForegroundColor DarkYellow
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

# ---------------- upload ----------------

$chunkSize = 320KB * 32       # 10 MB, must be a multiple of 320 KB
$i = 0; $doneBytes = 0
$cnt = @{ Uploaded = 0; Skipped = 0; Failed = 0 }
$lastReport = Get-Date
$fileCount = @($files).Count
foreach ($f in $files) {
    $i++
    $rel    = $f.FullName.Substring($srcRoot.Length).TrimStart('\') -replace '\\', '/'
    $target = Get-SafePath ((@($TargetFolder, $rel) | Where-Object { $_ }) -join '/') -IsFile
    $enc    = ConvertTo-GraphPath $target
    $pct    = if ($totalBytes) { [math]::Min(100, [int](100 * $doneBytes / $totalBytes)) } else { 100 }
    Write-Progress -Activity "Uploading to SharePoint" -Status "$i / $(@($files).Count): $rel" -PercentComplete $pct

    $status = 'Uploaded'; $errMsg = ''
    try {
        if ($SkipExisting) {
            try {
                $existing = Invoke-Graph -Uri "/drives/$driveId/root:/${enc}"
                if ($existing.size -eq $f.Length) { $status = 'Skipped (exists)' }
            } catch { if ((Get-StatusCode $_) -ne 404) { throw } }
        }

        if ($status -eq 'Uploaded') {
            $fsi = @{
                createdDateTime      = $f.CreationTimeUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
                lastModifiedDateTime = $f.LastWriteTimeUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
            }
            $item = $null
            if ($f.Length -le 4MB) {
                $bytes = [IO.File]::ReadAllBytes($f.FullName)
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
                $fs = [IO.File]::OpenRead($f.FullName)
                try {
                    $buffer = New-Object byte[] $chunkSize
                    $pos = 0; $len = $f.Length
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
        $status = 'Failed'
        $errMsg = $_.Exception.Message
        Write-Host "  FAILED: $rel - $errMsg" -ForegroundColor Red
    }
    $doneBytes += $f.Length
    $results.Add([pscustomobject]@{ Status = $status; Path = $rel; SizeMB = [math]::Round($f.Length / 1MB, 2); Error = $errMsg })
    if ($status -like 'Uploaded*') { $cnt.Uploaded++ } elseif ($status -like 'Skipped*') { $cnt.Skipped++ } else { $cnt.Failed++ }
    if ($i % 100 -eq 0 -or ((Get-Date) - $lastReport).TotalMinutes -ge 2 -or $i -eq $fileCount) {
        Write-Host ("[{0:HH:mm}] {1}/{2} files, {3:N1} of {4:N1} GB - uploaded {5}, skipped {6}, failed {7}" -f (Get-Date), $i, $fileCount, ($doneBytes/1GB), ($totalBytes/1GB), $cnt.Uploaded, $cnt.Skipped, $cnt.Failed)
        $lastReport = Get-Date
    }
}
Write-Progress -Activity "Uploading to SharePoint" -Completed

$results | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Encoding UTF8
$ClientSecret = $null
$results | Group-Object Status | Format-Table Name, Count -AutoSize
Write-Host "Log: $LogPath" -ForegroundColor Cyan
Write-Host "Re-run with -SkipExisting to retry only what failed or is missing." -ForegroundColor Cyan
