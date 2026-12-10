#requires -Version 7.2
<#
.SYNOPSIS
Builds a PowerPoint case report from local snapshots. Works on Windows, macOS, and Linux.
.DESCRIPTION
Creates an isolated Python environment (.venv-report) on first run, installs the pinned
report dependency, then runs scripts/report/build_report.py. Reads only local snapshot files;
makes no Azure calls.
#>
[CmdletBinding()]
param(
    [string[]]$Snapshot,
    [switch]$Latest,
    [string]$InsightsPath,
    [string]$OutputPath,
    [string]$Title = 'Azure Support Case Analysis',
    [switch]$ExcludeTestLike,
    [switch]$AllowMultiTenant,
    [switch]$MetricsOnly,
    [string]$MetricsPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = if ($env:CASE_ANALYSIS_HOME) { $env:CASE_ANALYSIS_HOME }
        elseif ($PSScriptRoot -match '[\\/]installed-plugins[\\/]') { Join-Path ([Environment]::GetFolderPath('UserProfile')) '.azure-case-analysis' }
        else { Split-Path $PSScriptRoot -Parent }
$reportDir = Join-Path $PSScriptRoot 'report'
$venv = Join-Path $root '.venv-report'
$venvPython = if ($IsWindows) { Join-Path $venv 'Scripts/python.exe' } else { Join-Path $venv 'bin/python' }

function Find-Python {
    foreach ($candidate in @(@('python3'), @('python'), @('py', '-3'))) {
        $command = Get-Command $candidate[0] -ErrorAction SilentlyContinue
        if (-not $command) { continue }
        $prefix = @($candidate | Select-Object -Skip 1)
        $version = & $command.Source @prefix -c 'import sys; print("%d.%d" % sys.version_info[:2])' 2>$null
        if ($LASTEXITCODE -eq 0 -and [version]$version -ge [version]'3.9') { return @($command.Source) + $prefix }
    }
    throw 'Python 3.9+ is required. Install it from https://www.python.org/downloads/ and rerun.'
}

if (-not $Snapshot -and -not $Latest) { throw 'Specify -Snapshot <path> (repeatable) or -Latest.' }

if (-not (Test-Path -LiteralPath $venvPython)) {
    $python = @(Find-Python)
    Write-Host "Creating report environment at $venv"
    & $python[0] @($python | Select-Object -Skip 1) -m venv $venv
    if ($LASTEXITCODE -ne 0) { throw 'Failed to create the Python virtual environment.' }
}
& $venvPython -c 'import pptx' 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Host 'Installing pinned report dependency (python-pptx)...'
    & $venvPython -m pip install --disable-pip-version-check --quiet -r (Join-Path $reportDir 'requirements.txt')
    if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed. Check network/proxy access to PyPI.' }
}

$arguments = @((Join-Path $reportDir 'build_report.py'), '--title', $Title)
foreach ($path in @($Snapshot | Where-Object { $_ })) { $arguments += @('--snapshot', (Resolve-Path -LiteralPath $path).Path) }
if ($Latest) { $arguments += '--latest' }
if ($InsightsPath) { $arguments += @('--insights', (Resolve-Path -LiteralPath $InsightsPath).Path) }
if ($OutputPath) { $arguments += @('--out', $OutputPath) }
if ($ExcludeTestLike) { $arguments += '--exclude-test-like' }
if ($AllowMultiTenant) { $arguments += '--allow-multi-tenant' }
if ($MetricsOnly) { $arguments += '--metrics-only' }
if ($MetricsPath) { $arguments += @('--metrics-out', $MetricsPath) }

& $venvPython @arguments
if ($LASTEXITCODE -ne 0) { throw "Report build failed (exit $LASTEXITCODE)." }
