#Requires -Version 5.1
<#
.SYNOPSIS
Package an already-built Vega.xlam and its portable Python runtime into a user ZIP.

.DESCRIPTION
This is the PowerShell entry point for scripts/python/package_release.py.
It uses the project's .venv and never builds Vega.xlam.

.EXAMPLE
.\scripts\package-release.ps1

.EXAMPLE
.\scripts\package-release.ps1 -Force -OutputDirectory D:\release

.EXAMPLE
.\scripts\package-release.ps1 -Xlam .\addin\Vega.xlam -Force -KeepStaging
#>
[CmdletBinding()]
param(
    [string]$Xlam,
    [string]$OutputDirectory,
    [switch]$Force,
    [switch]$KeepStaging,
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$RemainingArguments
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$script:Root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..")).Path
$script:Python = Join-Path $script:Root ".venv\Scripts\python.exe"
$script:Packager = Join-Path $script:Root "scripts\python\package_release.py"

if (-not (Test-Path -LiteralPath $script:Python -PathType Leaf)) {
    Write-Host ("Python virtual environment was not found: " + $script:Python) -ForegroundColor Red
    Write-Host "Run scripts\install-dependencies.ps1 first, then retry." -ForegroundColor Red
    exit 1
}
if (-not (Test-Path -LiteralPath $script:Packager -PathType Leaf)) {
    Write-Host ("Packager script was not found: " + $script:Packager) -ForegroundColor Red
    exit 1
}

$pythonArguments = @($script:Packager)
if ($PSBoundParameters.ContainsKey("Xlam")) {
    $pythonArguments += @("--xlam", $Xlam)
}
if ($PSBoundParameters.ContainsKey("OutputDirectory")) {
    $pythonArguments += @("--output-dir", $OutputDirectory)
}
if ($Force) {
    $pythonArguments += "--force"
}
if ($KeepStaging) {
    $pythonArguments += "--keep-staging"
}
if ($null -ne $RemainingArguments -and $RemainingArguments.Count -gt 0) {
    # Also allow the underlying Python-style arguments, for example --help.
    $pythonArguments += $RemainingArguments
}

& $script:Python @pythonArguments
exit $LASTEXITCODE
