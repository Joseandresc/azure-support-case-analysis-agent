#requires -Version 7.2
[CmdletBinding()]
param()
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path $PSScriptRoot -Parent
$temporaryRoot = Join-Path $root ('.test-output/' + [guid]::NewGuid().ToString('N'))
$script:passed = 0
$script:sub = '11111111-1111-1111-1111-111111111111'
$script:otherSub = '22222222-2222-2222-2222-222222222222'
$script:tenant = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "Assertion failed: $Message" }
}
function Assert-Throws {
    param([scriptblock]$Action, [string]$Pattern)
    $caught = $null
    try { & $Action | Out-Null } catch { $caught = $_.Exception.Message }
    Assert-True ($null -ne $caught -and $caught -match $Pattern) "Expected error matching $Pattern; got $caught"
}
function Test-Case {
    param([string]$Name, [scriptblock]$Action)
    & $Action
    $script:passed++
    Write-Host "PASS $Name"
}
function Read-Json {
    param([string]$Path)
    ConvertFrom-Json -InputObject (Get-Content -LiteralPath $Path -Raw) -AsHashtable
}
function New-FixtureTicket {
    param([string]$Name)
    return @{
        id = "/subscriptions/$script:sub/providers/Microsoft.Support/supportTickets/$Name"; name = $Name
        properties = @{ supportTicketId = "human-$Name"; title = 'Synthetic case'; status = 'Closed'; serviceDisplayName = 'Synthetic service' }
    }
}

try {
    Test-Case 'All PowerShell files parse' {
        foreach ($file in Get-ChildItem -LiteralPath $root -Recurse -Filter '*.ps1') {
            $tokens = $null; $parseErrors = $null
            [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$parseErrors) | Out-Null
            Assert-True ($parseErrors.Count -eq 0) "Parse error in $($file.Name): $parseErrors"
        }
    }
    . (Join-Path $root 'scripts/Export-SupportCases.ps1')

    # Replace the CLI boundary. No live Azure CLI command is executed in this test suite.
    function Invoke-AzureCliJson {
        param([string[]]$Arguments)
        $script:calls.Add($Arguments)
        if ($Arguments[0] -eq 'account') { return $script:accounts }
        Assert-True ($Arguments[0] -eq 'rest' -and $Arguments[2] -eq 'get') 'Only GET requests allowed'
        $url = $Arguments[4]
        if ($url -match $script:otherSub) { throw 'AccessDenied: synthetic fixture denial.' }
        if ($url -match '/communications\?') {
            if ($script:scenario -eq 'messageFailure') { throw 'AccessDenied: synthetic message denial.' }
            if ($url -match 'page=2') { return @{ value = @(@{ name = 'm2'; properties = @{ body = 'Synthetic validation'; createdDate = '2026-12-01T11:00:00Z' } }) } }
            return @{ value = @(@{ name = 'm1'; properties = @{ body = 'Synthetic mitigation' } }); nextLink = "$url&page=2" }
        }
        if ($script:scenario -eq 'empty') { return @{ value = @() } }
        if ($script:scenario -eq 'unsafe') { return @{ value = @(); nextLink = 'https://untrusted.invalid/cases?api-version=2024-04-01' } }
        if ($script:scenario -eq 'cycle') { return @{ value = @(); nextLink = $url } }
        if ($url -match 'page=2') { return @{ value = @((New-FixtureTicket 'arm-name-2')) } }
        return @{ value = @((New-FixtureTicket 'arm-name-1')); nextLink = "$url&page=2" }
    }
    function Reset-Fixture {
        param([string]$Scenario = 'normal')
        $script:scenario = $Scenario
        $script:calls = [System.Collections.Generic.List[object]]::new()
        $script:accounts = @(
            @{ id = $script:sub; name = 'Synthetic One'; tenantId = $script:tenant; state = 'Enabled' },
            @{ id = $script:otherSub; name = 'Synthetic Two'; tenantId = $script:tenant; state = 'Enabled' }
        )
    }

    Test-Case 'Discovery returns metadata without reading tickets or creating exports' {
        Reset-Fixture
        $result = @(Invoke-CaseCollection -Mode Discover -OutputRoot $temporaryRoot)
        Assert-True ($result.Count -eq 2) 'Expected two subscriptions'
        Assert-True ($script:calls.Count -eq 1) 'Discovery must only list accounts'
        Assert-True (-not (Test-Path -LiteralPath $temporaryRoot)) 'Discovery must not create output'
    }
    Test-Case 'Explicit collection scope is required' {
        Reset-Fixture
        Assert-Throws { Invoke-CaseCollection -Mode Collect -OutputRoot $temporaryRoot } 'explicit'
        Assert-True ($script:calls.Count -eq 0) 'Missing consent scope must fail before CLI'
        Assert-Throws { Invoke-CaseCollection -Mode Collect -AllAccessible -SubscriptionId $script:sub } 'not both'
    }
    Test-Case 'Tenant and subscription validation fail closed' {
        Reset-Fixture
        Assert-Throws { Invoke-CaseCollection -Mode Collect -SubscriptionId '33333333-3333-3333-3333-333333333333' } 'not enabled/cached'
        Assert-Throws { Invoke-CaseCollection -Mode Discover -TenantId 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb' } 'No enabled'
    }
    Test-Case 'Unavailable and future date windows are rejected' {
        Reset-Fixture
        Assert-Throws { Invoke-CaseCollection -Mode Collect -SubscriptionId $script:sub -CreatedSince ([DateTimeOffset]::UtcNow.AddDays(-541)) } '540 days'
        Assert-Throws { Invoke-CaseCollection -Mode Collect -SubscriptionId $script:sub -CreatedSince ([DateTimeOffset]::UtcNow.AddDays(1)) } '540 days'
    }
    Test-Case 'Paginated tickets and messages are flattened and saved with optional fields absent' {
        Reset-Fixture
        $result = Invoke-CaseCollection -Mode Collect -SubscriptionId $script:sub -OutputRoot $temporaryRoot
        Assert-True ($result.complete -and $result.ticketCount -eq 2 -and $result.communicationCount -eq 4) 'Two tickets and four messages expected'
        $manifest = Read-Json (Join-Path $result.runPath 'manifest.json')
        $index = @(Read-Json (Join-Path $result.runPath 'index.json'))
        Assert-True ($manifest.complete -and $index.Count -eq 2) 'Complete manifest/index expected'
        foreach ($row in $index) {
            $messages = @(Read-Json (Join-Path $result.runPath $row.communicationsFile))
            Assert-True ($messages.Count -eq 2 -and $row.communicationsComplete) 'All communication pages saved'
            Assert-True ($row.ticketFile -match '^cases/[a-f0-9]{64}/ticket.json$') 'Hashed safe directory expected'
            Assert-True ($null -eq $row.modifiedDate) 'Missing timestamp stays null'
        }
        Assert-True (@($script:calls | Where-Object { $_ -contains '--url' -and $_[4] -match '/human-' }).Count -eq 0) 'API paths use ARM names, never human IDs'
    }
    Test-Case 'Empty collections are successful and distinct from denied collection' {
        Reset-Fixture 'empty'
        $result = Invoke-CaseCollection -Mode Collect -SubscriptionId $script:sub -OutputRoot $temporaryRoot
        Assert-True ($result.complete -and $result.ticketCount -eq 0) 'Genuine empty collection expected'
        $index = @(Read-Json (Join-Path $result.runPath 'index.json'))
        Assert-True ($index.Count -eq 0) 'Empty index must be JSON array'
    }
    Test-Case 'All-accessible opt-in records denied subscriptions as incomplete' {
        Reset-Fixture
        $result = Invoke-CaseCollection -Mode Collect -AllAccessible -OutputRoot $temporaryRoot
        $manifest = Read-Json (Join-Path $result.runPath 'manifest.json')
        Assert-True (-not $result.complete -and $manifest.subscriptions.Count -eq 2) 'Partial coverage expected'
        $denied = @($manifest.subscriptions | Where-Object { $_.subscriptionId -eq $script:otherSub })[0]
        Assert-True (-not $denied.ticketListingComplete -and $denied.errors.Count -eq 1) 'Denial must be explicit'
    }
    Test-Case 'Message failures preserve case records and flag missing evidence' {
        Reset-Fixture 'messageFailure'
        $result = Invoke-CaseCollection -Mode Collect -SubscriptionId $script:sub -OutputRoot $temporaryRoot
        $index = @(Read-Json (Join-Path $result.runPath 'index.json'))
        Assert-True (-not $result.complete -and $result.ticketCount -eq 2) 'Tickets retained despite missing messages'
        Assert-True (-not $index[0].communicationsComplete -and $null -eq $index[0].communicationsFile) 'Missing messages must not look complete'
    }
    Test-Case 'Unsafe and cycling pagination fail closed before following it' {
        foreach ($scenario in @('unsafe', 'cycle')) {
            Reset-Fixture $scenario
            $result = Invoke-CaseCollection -Mode Collect -SubscriptionId $script:sub -OutputRoot $temporaryRoot
            $manifest = Read-Json (Join-Path $result.runPath 'manifest.json')
            Assert-True (-not $result.complete) 'Unsafe pagination must fail collection'
            Assert-True ($script:calls.Count -eq 2) 'Only account discovery and first GET should be attempted'
            Assert-True ($manifest.subscriptions[0].errors.Count -eq 1) 'Pagination failure must be recorded'
        }
        foreach ($url in @(
            "http://management.azure.com/subscriptions/$script:sub/providers/Microsoft.Support/supportTickets?api-version=2024-04-01",
            "https://management.azure.com/subscriptions/$script:otherSub/providers/Microsoft.Support/supportTickets?api-version=2024-04-01",
            "https://management.azure.com/subscriptions/$script:sub/providers/Microsoft.Compute/virtualMachines?api-version=2024-04-01"
        )) { Assert-Throws { Assert-SupportReadUrl -Url $url -Subscription $script:sub } 'UnsafePagination' }
    }
    Write-Host "All $script:passed offline tests passed. No live Azure requests were made."
} finally {
    # Only remove the unique synthetic fixture directory created by this run.
    if (Test-Path -LiteralPath $temporaryRoot) { Remove-Item -LiteralPath $temporaryRoot -Recurse -Force }
}