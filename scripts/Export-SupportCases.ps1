#requires -Version 7.2
<#
.SYNOPSIS
Discovers cached Azure subscriptions or exports customer-visible support cases using GET only.
.DESCRIPTION
Requires an existing Azure CLI login. Never signs in, changes subscription context, or writes to Azure.
Exports sensitive plaintext locally. Consent and an approved model-processing policy are required.
#>
[CmdletBinding()]
param(
    [ValidateSet('Discover', 'Collect')][string]$Mode = 'Discover',
    [guid[]]$SubscriptionId,
    [guid]$TenantId,
    [switch]$AllAccessible,
    [DateTimeOffset]$CreatedSince = [DateTimeOffset]::UtcNow.AddDays(-90),
    [string]$OutputRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-CaseAnalysisHome {
    if ($env:CASE_ANALYSIS_HOME) { return $env:CASE_ANALYSIS_HOME }
    $toolkit = Split-Path $PSScriptRoot -Parent
    # Plugin installs live in a managed cache; keep case data out of it.
    if ($toolkit -match '[\\/]installed-plugins[\\/]') { return Join-Path ([Environment]::GetFolderPath('UserProfile')) '.azure-case-analysis' }
    return $toolkit
}
if (-not $OutputRoot) { $OutputRoot = Join-Path (Get-CaseAnalysisHome) 'data' }

function Get-AzureCliCommand {
    $az = Get-Command az -ErrorAction SilentlyContinue
    if (-not $az) { throw 'Azure CLI is missing. Install it using the official Microsoft instructions, then sign in directly.' }
    # az.cmd routes arguments through cmd.exe, which splits URLs at '&'; call the bundled Python directly instead.
    if ($az.Source -like '*.cmd') {
        $python = Join-Path (Split-Path (Split-Path $az.Source)) 'python.exe'
        if (Test-Path -LiteralPath $python) { return @($python, '-X', 'utf8', '-IBm', 'azure.cli') }
    }
    return @($az.Source)
}

function Invoke-AzureCliJson {
    param([Parameter(Mandatory)][string[]]$Arguments)
    $cli = Get-AzureCliCommand
    $exe = $cli[0]
    $prefix = @($cli | Select-Object -Skip 1)
    for ($attempt = 0; $attempt -lt 4; $attempt++) {
        # Do not log stdout/stderr: either can contain sensitive data. Never use --debug.
        $nativePreference = Get-Variable PSNativeCommandUseErrorActionPreference -ValueOnly -ErrorAction SilentlyContinue
        $previousIoEncoding = $env:PYTHONIOENCODING
        $previousConsoleEncoding = [Console]::OutputEncoding
        try {
            $PSNativeCommandUseErrorActionPreference = $false
            # Case text can contain characters outside the Windows code page; az fails unless output is UTF-8.
            $env:PYTHONIOENCODING = 'utf-8'
            [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
            $raw = & $exe @prefix @Arguments --only-show-errors --output json 2>&1
            $exitCode = $LASTEXITCODE
        } finally {
            $PSNativeCommandUseErrorActionPreference = $nativePreference
            $env:PYTHONIOENCODING = $previousIoEncoding
            [Console]::OutputEncoding = $previousConsoleEncoding
        }
        $text = ($raw | ForEach-Object { $_.ToString() }) -join "`n"
        if ($exitCode -eq 0) {
            try { return (ConvertFrom-Json -InputObject $text -AsHashtable -Depth 100) }
            catch { throw 'Azure CLI returned invalid JSON; no raw response was logged.' }
        }
        if ($attempt -lt 3 -and $text -match '(?i)TooManyRequests|\b429\b|\b50[0234]\b|ServiceUnavailable|GatewayTimeout') {
            # Bounded backoff; the next attempt is never an unbounded polling loop.
            [System.Threading.Thread]::Sleep([int]([Math]::Pow(2, $attempt) * 1000))
            continue
        }
        if ($text -match '(?i)AuthorizationFailed|Forbidden|\b403\b') { throw 'AccessDenied: support read permission at subscription scope is required.' }
        if ($text -match '(?i)InvalidQueryParameter') { throw 'InvalidQuery: the Support API rejected the filter (createdDate must be within 540 days).' }
        if ($text -match '(?i)az login|AADSTS|Unauthorized|\b401\b|InvalidAuthenticationToken|InteractionRequired') { throw 'AuthenticationRequired: sign in to the correct tenant directly in Azure CLI; activate any required PIM role.' }
        throw 'AzureReadFailed: check Azure CLI authentication, connectivity, permissions, and throttling. Raw error suppressed.'
    }
}

function Assert-SupportReadUrl {
    param([string]$Url, [string]$Subscription)
    $uri = $null
    if (-not [uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$uri) -or
        $uri.Scheme -ne 'https' -or $uri.Host -ne 'management.azure.com' -or
        $uri.Port -ne 443 -or $uri.UserInfo -or $uri.Fragment) {
        throw 'UnsafePagination: only HTTPS Azure public ARM URLs are allowed.'
    }
    $expected = '^/subscriptions/' + [regex]::Escape($Subscription) + '/providers/Microsoft\.Support/supportTickets(?:/[^/]+(?:/communications)?)?$'
    if ($uri.AbsolutePath -notmatch $expected -or $uri.Query -notmatch '(?:\?|&)api-version=2024-04-01(?:&|$)') {
        throw 'UnsafePagination: URL escaped the approved subscription/support API scope.'
    }
}

function Get-SupportPages {
    param([string]$Url, [string]$Subscription)
    $items = [System.Collections.Generic.List[object]]::new()
    $visited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    while ($Url) {
        Assert-SupportReadUrl -Url $Url -Subscription $Subscription
        if (-not $visited.Add($Url) -or $visited.Count -gt 10000) { throw 'PaginationIncomplete: repeated URL or page safety limit reached.' }
        $page = Invoke-AzureCliJson -Arguments @('rest', '--method', 'get', '--url', $Url, '--subscription', $Subscription)
        if ($page -isnot [System.Collections.IDictionary] -or -not $page.Contains('value') -or $page.value -isnot [array]) {
            throw 'InvalidResponse: expected an Azure list response with a value array.'
        }
        foreach ($item in $page.value) { $items.Add($item) }
        $Url = if ($page.Contains('nextLink')) { [string]$page.nextLink } else { '' }
    }
    return $items.ToArray()
}

function Write-LocalJson {
    param([string]$Path, [object]$Value)
    ConvertTo-Json -InputObject $Value -Depth 100 | Set-Content -LiteralPath $Path -Encoding utf8
}

function Get-LocalCaseKey {
    param([string]$ResourceId)
    $hash = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($ResourceId.ToLowerInvariant()))
    return [Convert]::ToHexString($hash).ToLowerInvariant()
}

function Invoke-CaseCollection {
    [CmdletBinding()]
    param(
        [ValidateSet('Discover', 'Collect')][string]$Mode = 'Discover',
        [guid[]]$SubscriptionId,
        [guid]$TenantId,
        [switch]$AllAccessible,
        [DateTimeOffset]$CreatedSince = [DateTimeOffset]::UtcNow.AddDays(-90),
        [string]$OutputRoot = (Join-Path (Get-CaseAnalysisHome) 'data')
    )
    if ($AllAccessible -and $SubscriptionId) { throw 'Specify SubscriptionId OR AllAccessible, not both.' }
    if ($Mode -eq 'Collect' -and -not $SubscriptionId -and -not $AllAccessible) { throw 'Collection requires explicit SubscriptionId values or AllAccessible after scope approval.' }
    if ($Mode -eq 'Collect' -and ($CreatedSince -lt [DateTimeOffset]::UtcNow.AddDays(-540) -or $CreatedSince -gt [DateTimeOffset]::UtcNow)) {
        throw 'CreatedSince must be within the last 540 days (the Support API createdDate filter limit) and not in the future.'
    }
    $accounts = @(Invoke-AzureCliJson -Arguments @('account', 'list', '--all'))
    $accounts = @($accounts | Where-Object { $_.state -eq 'Enabled' -and (-not $TenantId -or $_.tenantId -eq $TenantId.ToString()) })
    $accounts = @($accounts | Sort-Object -Property id -Unique)
    if (-not $accounts.Count) { throw 'No enabled cached subscriptions found in scope. Sign in directly to the intended tenant with Azure CLI.' }
    if ($SubscriptionId) {
        $wanted = @($SubscriptionId | ForEach-Object { $_.ToString() })
        $missing = @($wanted | Where-Object { $_ -notin @($accounts | ForEach-Object { $_.id }) })
        if ($missing.Count) { throw "Requested subscriptions are not enabled/cached in the selected tenant scope: $($missing -join ', ')." }
        $accounts = @($accounts | Where-Object { $_.id -in $wanted })
    }
    if ($Mode -eq 'Discover') {
        return @($accounts | ForEach-Object { [pscustomobject]@{ subscriptionId = $_.id; name = $_.name; tenantId = $_.tenantId; state = $_.state } })
    }

    $runName = [DateTimeOffset]::UtcNow.ToString('yyyyMMddTHHmmssfffZ') + '-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    $runPath = Join-Path ([IO.Path]::GetFullPath($OutputRoot)) $runName
    New-Item -ItemType Directory -Path (Join-Path $runPath 'cases') -Force | Out-Null
    $manifest = [ordered]@{
        schemaVersion = 1; apiVersion = '2024-04-01'; startedAt = [DateTimeOffset]::UtcNow.ToString('o'); completedAt = $null
        createdSince = $CreatedSince.ToUniversalTime().ToString('o'); complete = $false
        limitations = @('Cached signed-in tenants only.', 'Created-date filter excludes older still-open tickets.', 'Web communications only; attachments excluded.', 'No internal notes, guaranteed RCA, or complete email/call history.', 'Sensitive plaintext local snapshot; no encryption provided by this project.')
        subscriptions = @(); ticketCount = 0; communicationCount = 0
    }
    $index = [System.Collections.Generic.List[object]]::new()
    Write-LocalJson -Path (Join-Path $runPath 'manifest.json') -Value $manifest
    foreach ($account in $accounts) {
        $sub = ([guid]$account.id).ToString()
        $entry = [ordered]@{ subscriptionId = $sub; name = $account.name; tenantId = $account.tenantId; ticketListingComplete = $false; complete = $false; ticketCount = 0; errors = @() }
        $manifest.subscriptions += $entry
        try {
            $filter = [uri]::EscapeDataString('createdDate ge ' + $CreatedSince.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ'))
            $url = "https://management.azure.com/subscriptions/$sub/providers/Microsoft.Support/supportTickets?api-version=2024-04-01&`$top=100&`$filter=$filter"
            $tickets = @(Get-SupportPages -Url $url -Subscription $sub)
            $entry.ticketListingComplete = $true
            foreach ($ticket in $tickets) {
                # Never turn an arbitrary returned name into a filesystem path or Azure URL.
                $expected = '^/subscriptions/' + [regex]::Escape($sub) + '/providers/Microsoft\.Support/supportTickets/([^/]+)$'
                if ($ticket.id -notmatch $expected) { throw 'InvalidResponse: ticket ARM resource ID is outside the requested subscription.' }
                $ticketName = [uri]::EscapeDataString($Matches[1])
                $key = Get-LocalCaseKey -ResourceId $ticket.id
                $relative = "cases/$key"
                $casePath = Join-Path $runPath $relative
                New-Item -ItemType Directory -Path $casePath -Force | Out-Null
                Write-LocalJson -Path (Join-Path $casePath 'ticket.json') -Value $ticket
                $props = $ticket.properties
                $row = [ordered]@{
                    resourceId = $ticket.id; supportTicketId = $props['supportTicketId']; subscriptionId = $sub; tenantId = $account.tenantId
                    title = $props['title']; status = $props['status']; severity = $props['severity']; service = $props['serviceDisplayName']
                    problemClassification = $props['problemClassificationDisplayName']; createdDate = $props['createdDate']; modifiedDate = $props['modifiedDate']
                    ticketFile = "$relative/ticket.json"; communicationsFile = "$relative/communications.json"; communicationsComplete = $false; communicationCount = 0
                }
                # Optional API fields are not evidence of an event when absent.
                $index.Add($row)
                $entry.ticketCount++
                $manifest.ticketCount++
                try {
                    $messages = @(Get-SupportPages -Subscription $sub -Url "https://management.azure.com/subscriptions/$sub/providers/Microsoft.Support/supportTickets/$ticketName/communications?api-version=2024-04-01&`$top=10")
                    Write-LocalJson -Path (Join-Path $casePath 'communications.json') -Value $messages
                    $row.communicationsComplete = $true
                    $row.communicationCount = $messages.Count
                    $manifest.communicationCount += $messages.Count
                } catch {
                    $entry.errors += @{ stage = 'communications'; resourceId = $ticket.id; message = $_.Exception.Message }
                    $row.communicationsFile = $null
                }
            }
            $entry.complete = ($entry.errors.Count -eq 0)
        } catch {
            $entry.errors += @{ stage = 'tickets'; message = $_.Exception.Message }
        }
        Write-LocalJson -Path (Join-Path $runPath 'index.json') -Value $index.ToArray()
        Write-LocalJson -Path (Join-Path $runPath 'manifest.json') -Value $manifest
    }
    $manifest.complete = (@($manifest.subscriptions | Where-Object { -not $_.complete }).Count -eq 0)
    $manifest.completedAt = [DateTimeOffset]::UtcNow.ToString('o')
    Write-LocalJson -Path (Join-Path $runPath 'manifest.json') -Value $manifest
    [pscustomobject]@{ runPath = $runPath; complete = $manifest.complete; ticketCount = $manifest.ticketCount; communicationCount = $manifest.communicationCount }
}

if ($MyInvocation.InvocationName -ne '.') { Invoke-CaseCollection @PSBoundParameters }