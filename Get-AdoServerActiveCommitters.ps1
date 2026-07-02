#Requires -Version 7.0
<#
.SYNOPSIS
    Counts unique ACTIVE COMMITTERS on an Azure DevOps Server (on-prem) collection,
    for GitHub Advanced Security (GHAS) per-committer budget forecasting.

.DESCRIPTION
    GHAS bills one license per *active committer* = an identity present in a PUSH made
    within the last N days (default 90), deduplicated across the whole estate, Git only,
    regardless of when the underlying commit was originally authored.

    Azure DevOps *Server* (on-prem) has NO native committer estimator (the cloud-only
    meterUsageEstimate API does not exist on-prem). This script replicates the metric
    using ONLY the documented first-party REST API (no third-party modules):

        GET {collection}/_apis/git/repositories
        GET {collection}/_apis/git/repositories/{repoId}/pushes?searchCriteria.fromDate=...

    The committer identity is taken from each push's `pushedBy` field. That field is the
    resolved Azure DevOps / Active Directory identity, and its `uniqueName` carries the
    domain alias (e.g. DOMAIN\jdoe) that is synced to Entra ID -- so the alias is
    included even though a raw git commit only stores name + email.

    Deduplication key = pushedBy.id (the identity GUID), the on-prem equivalent of the
    cloud committer report's `cuid`.

    Verified against: Azure DevOps Server 2022.0.1  (REST api-version 7.0).

.PARAMETER CollectionUrl
    Full URL to the Azure DevOps Server *collection* (what the team calls "the org").
    Examples:
        https://devops.contoso.net/main
        https://devops.contoso.net/tfs/main
    If omitted, you are prompted for it.

.PARAMETER Pat
    Personal Access Token (scope: Code = Read) as a SecureString.
    If omitted, you are prompted (input hidden on screen).

.PARAMETER Days
    Look-back window in days. Default 90 (the GHAS definition).

.PARAMETER OutputFolder
    Folder for the CSV reports. Default: a timestamped folder next to this script.

.PARAMETER ServiceAccountPattern
    Regex used to FLAG (not remove) build/service/bot identities, so a human-only
    number can also be reported. Override if their accounts follow a different pattern.

.PARAMETER IncludeCommitEmails
    Optional. Also expand every push to collect the git author/committer emails
    (slower: one extra REST call per push). OFF by default -- the committer count and
    the AD alias do NOT need it.

.PARAMETER SkipCertificateCheck
    Optional. Skip TLS validation, for on-prem servers using an internal/self-signed
    certificate.

.EXAMPLE
    .\Get-AdoServerActiveCommitters.ps1
    Prompts for the collection URL and PAT, then reports active committers for 90 days.

.EXAMPLE
    .\Get-AdoServerActiveCommitters.ps1 -CollectionUrl https://devops.contoso.net/main -Days 90
    Prompts only for the PAT.

.NOTES
    Read-only. Pure REST. Nothing leaves the network. Run on a jump box with PowerShell 7.
    Author: Microsoft CSA engagement - hand over to platform engineer to own.
#>

[CmdletBinding()]
param(
    [string]      $CollectionUrl,
    [securestring]$Pat,
    [int]         $Days = 90,
    [string]      $OutputFolder,
    [string]      $ServiceAccountPattern = '(?i)(build service|project collection|svc[-_ ]|service account|\bbot\b|\bdeploy\b|automation|pipeline|\bagent\b|jenkins|teamcity|sonar)',
    [switch]      $IncludeCommitEmails,
    [switch]      $SkipCertificateCheck
)

$ErrorActionPreference = 'Stop'
$ApiVersion = '7.0'                       # Azure DevOps Server 2022.0.1
$inv = [System.Globalization.CultureInfo]::InvariantCulture   # culture-proof dates/numbers (da-DK renders ':' as '.', '.' grouping, etc.)
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

# ----------------------------------------------------------------------------
#  Small UI helpers (keep the terminal clean and readable)
# ----------------------------------------------------------------------------
function Write-Box {
    param([string[]]$Lines, [System.ConsoleColor]$Color = 'Cyan', [int]$Pad = 3)
    $width = (($Lines | Measure-Object -Property Length -Maximum).Maximum) + ($Pad * 2)
    Write-Host ('  ┌' + ('─' * $width) + '┐') -ForegroundColor $Color
    foreach ($l in $Lines) {
        $cell = (' ' * $Pad) + $l + (' ' * ($width - $l.Length - $Pad))
        Write-Host ('  │' + $cell + '│') -ForegroundColor $Color
    }
    Write-Host ('  └' + ('─' * $width) + '┘') -ForegroundColor $Color
}
function Write-Step { param([int]$N, [int]$Total, [string]$Text)
    Write-Host ''
    Write-Host ("  [{0}/{1}] " -f $N, $Total) -ForegroundColor DarkCyan -NoNewline
    Write-Host $Text -ForegroundColor White
}
function Write-Ok   { param([string]$Text) Write-Host "        ✓ $Text" -ForegroundColor Green }
function Write-Dot  { param([string]$Text) Write-Host "        · $Text" -ForegroundColor Gray }
function Write-Warn2{ param([string]$Text) Write-Host "        ! $Text" -ForegroundColor Yellow }
function N0 { param($n) '{0:N0}' -f [int64]$n }
function N0i { param($n) ([int64]$n).ToString('N0', [System.Globalization.CultureInfo]::InvariantCulture) }
function HtmlEnc { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }
# Parse an ADO date value to UTC regardless of its CLR type or the machine culture.
function ConvertTo-Utc {
    param($Value)
    if ($Value -is [datetime])       { return $Value.ToUniversalTime() }
    if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime }
    return [datetimeoffset]::Parse([string]$Value, [System.Globalization.CultureInfo]::InvariantCulture).UtcDateTime
}

# Simple, dependency-free numbered menu. Works in every PowerShell host (no key
# capture, no cursor tricks). Returns the zero-based index (Enter = default).
function Read-Choice {
    param([string]$Title, [string[]]$Options, [int]$Default = 0, [string]$Hint)
    Write-Host ''
    Write-Host "  $Title" -ForegroundColor White
    if ($Hint) { Write-Host "  $Hint" -ForegroundColor DarkGray }
    for ($i = 0; $i -lt $Options.Count; $i++) {
        $marker = if ($i -eq $Default) { '●' } else { '○' }
        $suffix = if ($i -eq $Default) { '  (default)' } else { '' }
        Write-Host ("     {0}  {1}. {2}{3}" -f $marker, ($i + 1), $Options[$i], $suffix) -ForegroundColor Gray
    }
    while ($true) {
        $ans = (Read-Host ("  Select 1-{0} [Enter = {1}]" -f $Options.Count, ($Default + 1))).Trim()
        if ([string]::IsNullOrWhiteSpace($ans)) { return $Default }
        if ($ans -match '^\d+$' -and [int]$ans -ge 1 -and [int]$ans -le $Options.Count) { return ([int]$ans - 1) }
        Write-Warn2 'Not a valid choice, please try again.'
    }
}

# Build a detailed, secret-free description of a failure for the log file.
# Includes HTTP status, the server's response body, the URL in flight, and the
# script stack trace with line numbers -- i.e. exactly what we need to fix it.
function Get-ErrorDetail {
    param($ErrorRecord)
    $e = $ErrorRecord
    $out = [System.Collections.Generic.List[string]]::new()
    $out.Add(("Time (UTC)    : {0}" -f ([DateTime]::UtcNow.ToString('u'))))
    $out.Add(("Type          : {0}" -f $e.Exception.GetType().FullName))
    $out.Add(("Message       : {0}" -f $e.Exception.Message))
    $status = $null
    if ($e.Exception.Response) { try { $status = [int]$e.Exception.Response.StatusCode } catch { } }
    if ($status)                  { $out.Add(("HTTP status   : {0}" -f $status)) }
    if ($e.ErrorDetails.Message)  { $out.Add(("Response body : {0}" -f $e.ErrorDetails.Message)) }
    if ($script:LastUri)          { $out.Add(("Last URL      : {0}" -f $script:LastUri)) }
    if ($e.CategoryInfo)          { $out.Add(("Category      : {0}" -f $e.CategoryInfo.ToString())) }
    if ($e.FullyQualifiedErrorId) { $out.Add(("Error id      : {0}" -f $e.FullyQualifiedErrorId)) }
    if ($e.InvocationInfo.PositionMessage) {
        $out.Add('Position      :')
        foreach ($pl in ($e.InvocationInfo.PositionMessage -split "`r?`n")) { $out.Add(("  {0}" -f $pl)) }
    }
    if ($e.ScriptStackTrace) {
        $out.Add('Stack trace   :')
        foreach ($sl in ($e.ScriptStackTrace -split "`r?`n")) { $out.Add(("  {0}" -f $sl)) }
    }
    return $out
}

# ----------------------------------------------------------------------------
#  Banner
# ----------------------------------------------------------------------------
Write-Host ''
Write-Box -Color Cyan -Lines @(
    'Azure DevOps Server  ·  Active Committer Report',
    'GHAS per-committer budget baseline  (Git, pushes only)',
    "Read-only · pure REST · api-version $ApiVersion"
)

# ----------------------------------------------------------------------------
#  Gather inputs (prompt for anything not passed as a parameter)
# ----------------------------------------------------------------------------
while ([string]::IsNullOrWhiteSpace($CollectionUrl) -or $CollectionUrl -notmatch '^https?://') {
    if (-not [string]::IsNullOrWhiteSpace($CollectionUrl)) { Write-Warn2 'Please enter a full URL starting with http:// or https://' }
    Write-Host ''
    Write-Host '  Azure DevOps Server collection URL' -ForegroundColor White
    Write-Host '  e.g. https://devops.contoso.net/main   or   https://devops.contoso.net/tfs/main' -ForegroundColor DarkGray
    $CollectionUrl = (Read-Host '  URL').Trim()
}
$BaseUrl = $CollectionUrl.TrimEnd('/')

while ($null -eq $Pat -or $Pat.Length -eq 0) {
    Write-Host ''
    Write-Host '  Personal Access Token  (scope: Code = Read, input hidden)' -ForegroundColor White
    $Pat = Read-Host '  PAT' -AsSecureString
}

# Interactive options. Each menu is shown ONLY when its parameter was not passed
# on the command line, so a fully-parameterised run stays unattended.
$flagServices = $true
if (-not $PSBoundParameters.ContainsKey('Days')) {
    switch (Read-Choice -Title 'Look-back window' -Hint 'GHAS counts committers who pushed in the last 90 days.' -Default 0 -Options @(
            '90 days  (GHAS billing window)',
            '365 days (12-month trend)',
            'Custom number of days')) {
        0 { $Days = 90 }
        1 { $Days = 365 }
        2 { while ($true) { $d = (Read-Host '  Days to look back').Trim(); if ($d -match '^\d+$' -and [int]$d -ge 1) { $Days = [int]$d; break }; Write-Warn2 'Enter a whole number of days (e.g. 90).' } }
    }
}
if (-not $PSBoundParameters.ContainsKey('ServiceAccountPattern')) {
    if ((Read-Choice -Title 'Flag build / service / bot accounts?' -Hint 'They still count for GHAS, but you also get a human-only number.' -Default 0 -Options @(
            'Yes - flag them (recommended)',
            'No  - count every identity the same')) -eq 1) {
        $flagServices = $false
        $ServiceAccountPattern = '(?!x)x'   # regex that matches nothing
    }
}
if (-not $PSBoundParameters.ContainsKey('IncludeCommitEmails')) {
    if ((Read-Choice -Title 'Collect git commit emails?' -Hint 'Adds an email cross-check. Slower: one extra call per push.' -Default 0 -Options @(
            'No  - committer count + AD alias only (fast)',
            'Yes - also collect commit emails (slower)')) -eq 1) {
        $IncludeCommitEmails = $true
    }
}

if ([string]::IsNullOrWhiteSpace($OutputFolder)) {
    $stamp = Get-Date -Format 'yyyy-MM-dd_HHmm'
    $root  = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $OutputFolder = Join-Path $root "report-$stamp"
}
New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null

# ----------------------------------------------------------------------------
#  Logging: capture the whole session so a failed run can be sent for diagnosis.
#    run.log    full transcript of everything printed (no secrets: the PAT is
#               never echoed and the auth header is never written to output).
#    error.txt  written only on failure -- a focused dump of the exception.
# ----------------------------------------------------------------------------
$RunLog              = Join-Path $OutputFolder 'run.log'
$ErrorLog            = Join-Path $OutputFolder 'error.txt'
$script:LastUri      = $null
$script:Transcribing = $false
$script:ExitCode     = 0
try   { Start-Transcript -Path $RunLog -Force | Out-Null; $script:Transcribing = $true }
catch { Write-Warn2 "Could not start the transcript log: $($_.Exception.Message)" }

# Environment diagnostics (captured in run.log) -- handy when debugging remotely.
Write-Host ''
Write-Host '  Diagnostics' -ForegroundColor DarkGray
Write-Dot ("Script        : Get-AdoServerActiveCommitters.ps1  (api-version {0})" -f $ApiVersion)
Write-Dot ("PowerShell    : {0}  ({1})" -f $PSVersionTable.PSVersion, $PSVersionTable.PSEdition)
Write-Dot ("OS            : {0}" -f [System.Runtime.InteropServices.RuntimeInformation]::OSDescription)
Write-Dot ("Host          : {0}" -f $Host.Name)
Write-Dot ("Started (UTC) : {0}" -f ([DateTime]::UtcNow.ToString('u')))

# Build the Basic auth header from the SecureString, then drop the plaintext.
$patPlain = [System.Net.NetworkCredential]::new('', $Pat).Password
$authB64  = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(":$patPlain"))
$patPlain = $null
$Headers  = @{ Authorization = "Basic $authB64" }

$restCommon = @{ Headers = $Headers; Method = 'Get'; TimeoutSec = 120 }
if ($SkipCertificateCheck) { $restCommon['SkipCertificateCheck'] = $true }

if ($Days -lt 1) { $Days = 90 }
$fromDate    = [DateTime]::UtcNow.Date.AddDays(-$Days)
$fromIso     = $fromDate.ToString('yyyy-MM-ddTHH:mm:ssZ', $inv)
$fromIsoEsc  = [uri]::EscapeDataString($fromIso)

# Show the resolved configuration and let the user confirm.
Write-Host ''
Write-Host '  Configuration' -ForegroundColor White
Write-Dot ("Collection : {0}" -f $BaseUrl)
Write-Dot ("Window     : last {0} days  (pushes since {1})" -f $Days, $fromDate.ToString('yyyy-MM-dd'))
Write-Dot ("Auth       : PAT (Code: Read)")
Write-Dot ("Services   : {0}" -f ($(if ($flagServices) { 'flagged, plus a human-only number' } else { 'not flagged (all identities counted)' })))
Write-Dot ("Emails     : {0}" -f ($(if ($IncludeCommitEmails) { 'collect git commit emails (slower)' } else { 'skip (count + alias only)' })))
Write-Dot ("Output     : {0}" -f $OutputFolder)
Write-Host ''
[void](Read-Host '  Press Enter to start  (Ctrl+C to cancel)')

# ----------------------------------------------------------------------------
#  REST helper with retry/backoff on throttling and transient 5xx
# ----------------------------------------------------------------------------
# Some on-prem ADO Server versions expose these resources only as *preview* at
# api-version 7.0 and reject the plain version with HTTP 400
# (VssInvalidPreviewVersionException: "...The -preview flag must be supplied ...
# For example: 7.0-preview"). The first time we see that, flip to the "-preview"
# api-version for this and every subsequent call.
$script:UsePreview = $false
function ConvertTo-PreviewUri { param([string]$Uri) $Uri -replace '(api-version=\d+(?:\.\d+)?)(&|$)', '$1-preview$2' }

function Invoke-Ado {
    param([string]$Uri, [int]$MaxRetries = 4)
    if ($script:UsePreview) { $Uri = ConvertTo-PreviewUri $Uri }
    $script:LastUri = $Uri
    for ($attempt = 1; ; $attempt++) {
        try {
            return Invoke-RestMethod @restCommon -Uri $Uri
        }
        catch {
            $status = $null
            if ($_.Exception.Response) { $status = [int]$_.Exception.Response.StatusCode }
            $body = "$($_.ErrorDetails.Message) $($_.Exception.Message)"

            # Server insists on the -preview api-version: switch globally, then retry
            # this same call so the whole run transparently uses 7.0-preview.
            if (-not $script:UsePreview -and $status -eq 400 -and
                $body -match '(?i)under preview|VssInvalidPreviewVersion|-preview flag') {
                $previewUri = ConvertTo-PreviewUri $Uri
                if ($previewUri -ne $Uri) {
                    $script:UsePreview = $true
                    Write-Dot 'Server requires the -preview api-version; switching to 7.0-preview for all calls'
                    $Uri = $previewUri
                    $script:LastUri = $Uri
                    continue
                }
            }

            # Fail fast on clearly non-transient failures (auth, cert/TLS, DNS, refused) so a wrong
            # URL/PAT/cert surfaces immediately with a clear message instead of after retry backoff.
            $nonRetryable = ($status -in 400, 401, 403, 404, 405) -or
                            ($_.Exception.Message -match '(?i)ssl|certificate|trust|no such host|host is known|connection.*refused|actively refused')
            $transient = (-not $nonRetryable) -and (($null -eq $status) -or ($status -in 429, 500, 502, 503, 504))
            if ($attempt -le $MaxRetries -and $transient) {
                Start-Sleep -Seconds ([math]::Min(30, [math]::Pow(2, $attempt)))
                continue
            }
            throw
        }
    }
}

$totalSteps = 4

# Everything operational runs inside this try. A fatal error is handled by the
# catch below (writes error.txt + a clear message); finally closes the log. We
# deliberately never call exit, so running .\script.ps1 directly in a console
# never closes the user's terminal.
try {

# ----------------------------------------------------------------------------
#  [1/4] Connect + verify auth
# ----------------------------------------------------------------------------
Write-Step 1 $totalSteps 'Connecting and verifying access'
$conn = Invoke-Ado "$BaseUrl/_apis/connectionData?api-version=$ApiVersion"
$who  = $conn.authenticatedUser.providerDisplayName
if ([string]::IsNullOrWhiteSpace($who)) { $who = $conn.authenticatedUser.customDisplayName }
if ([string]::IsNullOrWhiteSpace($who)) { $who = 'PAT verified' }
Write-Ok ("Connected as: {0}" -f $who)

# ----------------------------------------------------------------------------
#  [2/4] Enumerate Git repositories in the collection
# ----------------------------------------------------------------------------
Write-Step 2 $totalSteps 'Enumerating Git repositories'
$allRepos = @((Invoke-Ado "$BaseUrl/_apis/git/repositories?api-version=$ApiVersion").value)
$repos    = @($allRepos | Where-Object { -not $_.isDisabled })
$projects = @($repos.project.name | Sort-Object -Unique)
Write-Ok  ("{0} Git repositories across {1} projects" -f (N0 $repos.Count), (N0 $projects.Count))
$disabledCount = $allRepos.Count - $repos.Count
if ($disabledCount -gt 0) { Write-Dot ("{0} disabled repositories skipped" -f (N0 $disabledCount)) }
Write-Dot 'TFVC is not counted (GHAS active committers are Git only)'

# ----------------------------------------------------------------------------
#  [3/4] Scan pushes in the window and aggregate committers
# ----------------------------------------------------------------------------
Write-Step 3 $totalSteps ("Scanning pushes in the last {0} days" -f $Days)

$committers   = @{}    # identityId -> aggregate record
$byRepo       = @{}    # "identityId|repoId" -> per-repo record
$authorEmails = @{}    # email -> [count, repos]  (only when -IncludeCommitEmails)
$pushesTotal  = 0
$reposScanned = 0
$reposFailed  = 0
$pageSize     = 100

function Add-Committer {
    param($Identity, $Repo, [datetime]$When)
    if ($null -eq $Identity) { return }
    $id = $Identity.id
    if ([string]::IsNullOrWhiteSpace($id)) { $id = $Identity.uniqueName }
    if ([string]::IsNullOrWhiteSpace($id)) { return }

    if (-not $committers.ContainsKey($id)) {
        $isSvc = ("$($Identity.displayName) $($Identity.uniqueName)") -match $ServiceAccountPattern
        $committers[$id] = [pscustomobject]@{
            Id          = $id
            DisplayName = $Identity.displayName
            UniqueName  = $Identity.uniqueName
            Emails      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            FirstPush   = $When
            LastPush    = $When
            PushCount   = 0
            Projects    = [System.Collections.Generic.HashSet[string]]::new()
            Repos       = [System.Collections.Generic.HashSet[string]]::new()
            IsService   = $isSvc
        }
    }
    $c = $committers[$id]
    $c.PushCount++
    if ($When -lt $c.FirstPush) { $c.FirstPush = $When }
    if ($When -gt $c.LastPush)  { $c.LastPush  = $When }
    [void]$c.Projects.Add($Repo.project.name)
    [void]$c.Repos.Add($Repo.id)

    $k = "$id|$($Repo.id)"
    if (-not $byRepo.ContainsKey($k)) {
        $byRepo[$k] = [pscustomobject]@{
            Id = $id; DisplayName = $Identity.displayName; UniqueName = $Identity.uniqueName
            Project = $Repo.project.name; Repository = $Repo.name
            PushCount = 0; LastPush = $When; IsService = $committers[$id].IsService
        }
    }
    $r = $byRepo[$k]
    $r.PushCount++
    if ($When -gt $r.LastPush) { $r.LastPush = $When }
}

$i = 0
foreach ($repo in $repos) {
    $i++
    Write-Progress -Activity 'Scanning pushes' `
        -Status ("{0}/{1}  {2}/{3}   (committers so far: {4})" -f $i, $repos.Count, $repo.project.name, $repo.name, $committers.Count) `
        -PercentComplete ([int](($i / [math]::Max(1, $repos.Count)) * 100))

    $skip = 0
    try {
        do {
            $fmt  = '{0}/_apis/git/repositories/{1}/pushes?searchCriteria.fromDate={2}&$top={3}&$skip={4}&api-version={5}'
            $uri  = $fmt -f $BaseUrl, $repo.id, $fromIsoEsc, $pageSize, $skip, $ApiVersion
            $page = @((Invoke-Ado $uri).value)
            $count = $page.Count
            $pushesTotal += $count

            foreach ($p in $page) {
                $when = ConvertTo-Utc $p.date
                if ($when -lt $fromDate) { continue }   # client-side window guard: exact last-N-days by push date, even if the server filter were lenient
                Add-Committer -Identity $p.pushedBy -Repo $repo -When $when

                if ($IncludeCommitEmails -and $p.pushId) {
                    try {
                        $detail = Invoke-Ado ("{0}/_apis/git/repositories/{1}/pushes/{2}?api-version={3}" -f $BaseUrl, $repo.id, $p.pushId, $ApiVersion)
                        foreach ($cm in @($detail.commits)) {
                            foreach ($em in @($cm.author.email, $cm.committer.email)) {
                                if ([string]::IsNullOrWhiteSpace($em)) { continue }
                                $id = $p.pushedBy.id; if ([string]::IsNullOrWhiteSpace($id)) { $id = $p.pushedBy.uniqueName }
                                if ($id -and $committers.ContainsKey($id)) { [void]$committers[$id].Emails.Add($em) }
                                if (-not $authorEmails.ContainsKey($em)) { $authorEmails[$em] = [pscustomobject]@{ Count = 0; Repos = [System.Collections.Generic.HashSet[string]]::new() } }
                                $authorEmails[$em].Count++
                                [void]$authorEmails[$em].Repos.Add($repo.name)
                            }
                        }
                    } catch { }
                }
            }
            $skip += $pageSize
        } while ($count -eq $pageSize)

        $reposScanned++
    }
    catch {
        $reposFailed++
        $st = $null; if ($_.Exception.Response) { try { $st = [int]$_.Exception.Response.StatusCode } catch { } }
        Write-Warn2 ("Skipped {0}/{1}  (HTTP {2}): {3}" -f $repo.project.name, $repo.name, $st, $_.Exception.Message)
    }
}
Write-Progress -Activity 'Scanning pushes' -Completed
Write-Ok ("{0} pushes analysed across {1} repositories" -f (N0 $pushesTotal), (N0 $reposScanned))

# ----------------------------------------------------------------------------
#  [4/4] Write the reports
# ----------------------------------------------------------------------------
Write-Step 4 $totalSteps 'Writing reports'

function Protect-Csv { param($v) if ($v -is [string] -and $v -match '^[=+\-@]') { return "'$v" } return $v }

$committerRows = $committers.Values |
    Sort-Object IsService, @{ Expression = 'PushCount'; Descending = $true } |
    ForEach-Object {
        [pscustomobject]@{
            AdAlias                = Protect-Csv ($(if ([string]::IsNullOrWhiteSpace($_.UniqueName)) { $_.DisplayName } else { $_.UniqueName }))
            DisplayName            = Protect-Csv $_.DisplayName
            IdentityId             = $_.Id
            GitEmails              = ($_.Emails -join ';')
            FirstPushUtc           = $_.FirstPush.ToString('yyyy-MM-dd HH:mm:ss', $inv)
            LastPushUtc            = $_.LastPush.ToString('yyyy-MM-dd HH:mm:ss', $inv)
            PushCount              = $_.PushCount
            ProjectCount           = $_.Projects.Count
            Projects               = (($_.Projects | Sort-Object) -join ';')
            RepoCount              = $_.Repos.Count
            IsLikelyServiceAccount = $_.IsService
        }
    }

$committersCsv = Join-Path $OutputFolder 'committers-90d.csv'
$committerRows | Export-Csv -Path $committersCsv -NoTypeInformation -Encoding utf8BOM
Write-Ok ("committers-90d.csv  ({0} identities)" -f (N0 $committerRows.Count))

$byRepoRows = $byRepo.Values |
    Sort-Object Project, Repository, @{ Expression = 'PushCount'; Descending = $true } |
    ForEach-Object {
        [pscustomobject]@{
            AdAlias                = Protect-Csv $_.UniqueName
            DisplayName            = Protect-Csv $_.DisplayName
            IdentityId             = $_.Id
            Project                = Protect-Csv $_.Project
            Repository             = Protect-Csv $_.Repository
            PushCount              = $_.PushCount
            LastPushUtc            = $_.LastPush.ToString('yyyy-MM-dd HH:mm:ss', $inv)
            IsLikelyServiceAccount = $_.IsService
        }
    }
$byRepoCsv = Join-Path $OutputFolder 'committer-by-repo-90d.csv'
$byRepoRows | Export-Csv -Path $byRepoCsv -NoTypeInformation -Encoding utf8BOM
Write-Ok 'committer-by-repo-90d.csv'

# Optional: author emails seen in pushed commits that did not map to any pusher identity
$unresolvedCsv = $null
if ($IncludeCommitEmails -and $authorEmails.Count -gt 0) {
    $known = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $committers.Values) {
        if ($c.UniqueName) { [void]$known.Add($c.UniqueName) }
        foreach ($e in $c.Emails) { [void]$known.Add($e) }
    }
    $unresolved = $authorEmails.GetEnumerator() |
        Where-Object { -not $known.Contains($_.Key) } |
        Sort-Object { $_.Value.Count } -Descending |
        ForEach-Object {
            [pscustomobject]@{
                AuthorEmail     = Protect-Csv $_.Key
                OccurrenceCount = $_.Value.Count
                Repositories    = (($_.Value.Repos | Select-Object -First 25) -join ';')
            }
        }
    if ($unresolved.Count -gt 0) {
        $unresolvedCsv = Join-Path $OutputFolder 'unresolved-authors-90d.csv'
        $unresolved | Export-Csv -Path $unresolvedCsv -NoTypeInformation -Encoding utf8BOM
        Write-Ok ("unresolved-authors-90d.csv  ({0} unmatched emails)" -f (N0 $unresolved.Count))
    }
}

# Headline numbers (shared by the HTML report and the console card below).
$total    = $committers.Count
$humans   = @($committers.Values | Where-Object { -not $_.IsService }).Count
$services = $total - $humans

# ----------------------------------------------------------------------------
#  Beautiful self-contained HTML report (big numbers + every statistic)
# ----------------------------------------------------------------------------
$genTime    = (Get-Date).ToString('yyyy-MM-dd HH:mm', $inv)
$windowFrom = $fromDate.ToString('yyyy-MM-dd', $inv)
$windowTo   = [DateTime]::UtcNow.ToString('yyyy-MM-dd', $inv)
$totalN = N0i $total; $humansN = N0i $humans; $servicesN = N0i $services
$pushesN = N0i $pushesTotal; $reposScannedN = N0i $reposScanned; $projectsN = N0i $projects.Count
$disabledN = N0i $disabledCount; $failedN = N0i $reposFailed; $collectionEnc = HtmlEnc $BaseUrl

$topCommitters = $committers.Values | Sort-Object @{ Expression = 'PushCount'; Descending = $true } | Select-Object -First 15
$rowsHtml = ($topCommitters | ForEach-Object {
    $alias = if ([string]::IsNullOrWhiteSpace($_.UniqueName)) { $_.DisplayName } else { $_.UniqueName }
    $badge = if ($_.IsService) { '<span class="badge svc">service</span>' } else { '<span class="badge human">human</span>' }
    '<tr><td class="mono">{0}</td><td>{1}</td><td class="num">{2}</td><td class="num">{3}</td><td class="num">{4}</td><td class="date">{5}</td><td>{6}</td></tr>' -f `
        (HtmlEnc $alias), (HtmlEnc $_.DisplayName), (N0i $_.PushCount), (N0i $_.Repos.Count), (N0i $_.Projects.Count), $_.LastPush.ToString('yyyy-MM-dd', $inv), $badge
}) -join "`n"
if ([string]::IsNullOrWhiteSpace($rowsHtml)) { $rowsHtml = '<tr><td colspan="7" style="text-align:center;color:#6b7280;padding:24px">No committers found in the selected window.</td></tr>' }

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Active Committers - GHAS Baseline</title>
<style>
  :root{--blue:#0078d4;--ink:#1b1f23;--muted:#6b7280;--bg:#f3f4f6;--card:#ffffff;--green:#107c10;--amber:#c77700;--line:#e5e7eb}
  *{box-sizing:border-box}
  body{margin:0;font-family:'Segoe UI',system-ui,-apple-system,Roboto,Helvetica,Arial,sans-serif;background:var(--bg);color:var(--ink);line-height:1.5}
  .wrap{max-width:1040px;margin:0 auto;padding:32px 24px 64px}
  .head{background:linear-gradient(135deg,#0078d4,#005a9e);color:#fff;border-radius:16px;padding:30px 34px;box-shadow:0 10px 30px rgba(0,0,0,.12)}
  .head h1{margin:0 0 6px;font-size:25px;font-weight:700}
  .head p{margin:0;opacity:.9;font-size:13px}
  .hero{display:grid;grid-template-columns:repeat(3,1fr);gap:18px;margin:22px 0}
  .stat{background:var(--card);border-radius:16px;padding:26px;box-shadow:0 2px 10px rgba(0,0,0,.05);border:1px solid var(--line)}
  .stat .label{font-size:12px;color:var(--muted);text-transform:uppercase;letter-spacing:.06em;font-weight:600}
  .stat .big{font-size:62px;font-weight:800;line-height:1.04;margin-top:6px;letter-spacing:-.02em}
  .stat.primary .big{color:var(--blue)}
  .stat.human .big{color:var(--green)}
  .stat.svc .big{color:var(--amber)}
  .grid{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin:6px 0 26px}
  .mini{background:var(--card);border-radius:12px;padding:16px 18px;border:1px solid var(--line)}
  .mini .v{font-size:24px;font-weight:700}
  .mini .k{font-size:12px;color:var(--muted);margin-top:2px}
  .note{background:#eef6ff;border:1px solid #cfe4fb;border-radius:12px;padding:15px 18px;font-size:14px;margin-bottom:26px}
  .card{background:var(--card);border-radius:16px;border:1px solid var(--line);overflow:hidden}
  .card h2{margin:0;padding:17px 22px;font-size:15px;border-bottom:1px solid var(--line)}
  table{width:100%;border-collapse:collapse;font-size:14px}
  th,td{text-align:left;padding:10px 22px;border-bottom:1px solid var(--line)}
  th{font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted)}
  tr:last-child td{border-bottom:none}
  td.num,td.date,th.num,th.date{text-align:right;font-variant-numeric:tabular-nums}
  .mono{font-family:'Cascadia Code',Consolas,monospace;font-size:13px}
  .badge{font-size:11px;padding:2px 9px;border-radius:999px;font-weight:600}
  .badge.human{background:#e7f6e7;color:var(--green)}
  .badge.svc{background:#fdf0db;color:var(--amber)}
  .foot{color:var(--muted);font-size:12px;margin-top:26px;text-align:center;line-height:1.7}
</style>
</head>
<body>
<div class="wrap">
  <div class="head">
    <h1>Active Committers &mdash; GHAS License Baseline</h1>
    <p>$collectionEnc &middot; generated $genTime</p>
  </div>

  <div class="hero">
    <div class="stat primary"><div class="label">Active committers</div><div class="big">$totalN</div></div>
    <div class="stat human"><div class="label">Excluding service accounts</div><div class="big">$humansN</div></div>
    <div class="stat svc"><div class="label">Flagged as service</div><div class="big">$servicesN</div></div>
  </div>

  <div class="note"><b>Forecast:</b> multiply <b>$totalN</b> (or the human-only <b>$humansN</b>) by your GHAS per-active-committer price to get the monthly licensing cost. A committer is any identity present in a push in the last <b>$Days days</b>, deduplicated across the whole collection by identity, Git only.</div>

  <div class="grid">
    <div class="mini"><div class="v">$Days</div><div class="k">Look-back days</div></div>
    <div class="mini"><div class="v">$pushesN</div><div class="k">Pushes analysed</div></div>
    <div class="mini"><div class="v">$reposScannedN</div><div class="k">Repositories scanned</div></div>
    <div class="mini"><div class="v">$projectsN</div><div class="k">Projects</div></div>
    <div class="mini"><div class="v">$windowFrom</div><div class="k">Window start (UTC)</div></div>
    <div class="mini"><div class="v">$windowTo</div><div class="k">Window end (UTC)</div></div>
    <div class="mini"><div class="v">$disabledN</div><div class="k">Disabled repos (skipped)</div></div>
    <div class="mini"><div class="v">$failedN</div><div class="k">Repos failed</div></div>
  </div>

  <div class="card">
    <h2>Top committers by push volume</h2>
    <table>
      <thead><tr><th>AD alias</th><th>Display name</th><th class="num">Pushes</th><th class="num">Repos</th><th class="num">Projects</th><th class="date">Last push</th><th>Type</th></tr></thead>
      <tbody>
$rowsHtml
      </tbody>
    </table>
  </div>

  <div class="foot">
    Method: unique identities present in pushes (Azure DevOps Server REST api-version $ApiVersion), deduplicated by identity GUID, Git only, last $Days days by push date.<br>
    Generated by Get-AdoServerActiveCommitters.ps1 &middot; read-only &middot; Microsoft
  </div>
</div>
</body>
</html>
"@
$htmlPath = Join-Path $OutputFolder 'committer-report.html'
Set-Content -Path $htmlPath -Value $html -Encoding UTF8
Write-Ok 'committer-report.html  (open this in a browser)'

# ----------------------------------------------------------------------------
#  Results
# ----------------------------------------------------------------------------
Write-Host ''
Write-Box -Color Green -Lines @(
    'ACTIVE COMMITTERS  (GHAS license baseline)',
    '',
    ('Total ................. {0}' -f (N0 $total)),
    ('Excluding services .... {0}' -f (N0 $humans)),
    ('Flagged as service .... {0}' -f (N0 $services))
)

Write-Host ''
Write-Host '  Scan summary' -ForegroundColor White
Write-Dot ("Window         : {0} -> {1}  ({2} days, by push date)" -f $fromDate.ToString('yyyy-MM-dd'), ([DateTime]::UtcNow.ToString('yyyy-MM-dd')), $Days)
Write-Dot ("Repositories   : {0} scanned  ·  {1} disabled  ·  {2} failed" -f (N0 $reposScanned), (N0 $disabledCount), (N0 $reposFailed))
Write-Dot ("Projects       : {0}" -f (N0 $projects.Count))
Write-Dot ("Pushes         : {0}" -f (N0 $pushesTotal))
Write-Host ''
Write-Host '  Reports' -ForegroundColor White
Write-Dot ("{0}   <- open this" -f $htmlPath)
Write-Dot $committersCsv
Write-Dot $byRepoCsv
if ($unresolvedCsv) { Write-Dot $unresolvedCsv }
Write-Host ''
Write-Host '  Forecast: multiply "Total" (or the human-only number) by your GHAS' -ForegroundColor DarkGray
Write-Host '  per-active-committer price to estimate the monthly licensing cost.' -ForegroundColor DarkGray
Write-Host ''

}   # ---- end of main try ----
catch {
    $script:ExitCode = 1
    $detail = Get-ErrorDetail -ErrorRecord $_
    if ($ErrorLog) { try { Set-Content -Path $ErrorLog -Value $detail -Encoding UTF8 } catch { } }
    Write-Host ''
    Write-Box -Color Red -Lines @(
        'THE RUN FAILED',
        'Please send  run.log  and  error.txt  to your Microsoft contact.'
    )
    Write-Host ''
    Write-Host '  What went wrong (also saved to the log):' -ForegroundColor Yellow
    foreach ($l in $detail) { Write-Host "    $l" -ForegroundColor DarkYellow }
    Write-Host ''
    Write-Host '  Common fixes:' -ForegroundColor Yellow
    Write-Host '    401 / 403  -> PAT expired or missing the Code (Read) scope.' -ForegroundColor DarkYellow
    Write-Host '    TLS / cert -> re-run with  -SkipCertificateCheck' -ForegroundColor DarkYellow
    Write-Host '    404 / 4xx  -> check the collection URL and that this is ADO Server 2022.' -ForegroundColor DarkYellow
}
finally {
    if ($script:Transcribing) { try { Stop-Transcript | Out-Null } catch { } }
    Write-Host ''
    if ($RunLog) { Write-Host ("  Log file   : {0}" -f $RunLog) -ForegroundColor White }
    if ($script:ExitCode -ne 0 -and $ErrorLog) { Write-Host ("  Error file : {0}" -f $ErrorLog) -ForegroundColor White }
}

# Set the process exit code for automation (pwsh -File ...) WITHOUT calling exit,
# so running .\script.ps1 interactively never closes the user's terminal.
$global:LASTEXITCODE = $script:ExitCode
