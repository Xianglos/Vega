[CmdletBinding()]
param(
    [string]$Python = "python",
    [string]$OutputDirectory = (Join-Path $PSScriptRoot "..\wheelhouse")
)

# Download wheels/packages declared in pyproject.toml without installing
# anything into any Python environment. Review the downloaded files before
# using them.
Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$pyprojectPath = (Resolve-Path (Join-Path $PSScriptRoot "..\pyproject.toml")).Path
$checkerPath = (Resolve-Path (Join-Path $PSScriptRoot "python\check_requirements.py")).Path

$ErrorActionPreference = "Continue"
$listOutput = & $Python $checkerPath --list $pyprojectPath 2>&1
$listExitCode = $LASTEXITCODE
$ErrorActionPreference = "Stop"
$listLines = @(
    @($listOutput) | ForEach-Object { [string]$_ }
)
if ($listExitCode -ne 0) {
    throw ("Could not read dependency declarations from `"$pyprojectPath`": " + ($listLines -join [Environment]::NewLine))
}
try {
    $declarations = (($listLines -join [Environment]::NewLine) | ConvertFrom-Json -ErrorAction Stop)
} catch {
    throw ("check_requirements.py returned invalid dependency declarations: " + $_.Exception.Message)
}
if (
    $null -eq $declarations -or
    $null -eq $declarations.PSObject.Properties["dependencies"] -or
    $null -eq $declarations.PSObject.Properties["buildRequires"]
) {
    throw "check_requirements.py did not return both dependency arrays declared in pyproject.toml."
}
$projectRequirements = @(
    @($declarations.dependencies) | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ }
)
$buildRequirements = @(
    @($declarations.buildRequires) | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ }
)

$destination = [System.IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $destination | Out-Null

Write-Host "Dependency source: $pyprojectPath (project.dependencies and build-system.requires)"
Write-Host "Downloading Vega dependencies to: $destination"
Write-Host "No packages will be installed by this script."

if ($projectRequirements.Count -gt 0) {
    & $Python -m pip download --prefer-binary --dest $destination @projectRequirements
    if ($LASTEXITCODE -ne 0) {
        throw "Dependency download failed with exit code $LASTEXITCODE."
    }
}

if ($buildRequirements.Count -gt 0) {
    & $Python -m pip download --prefer-binary --dest $destination @buildRequirements
    if ($LASTEXITCODE -ne 0) {
        throw "Build-tool download failed with exit code $LASTEXITCODE."
    }
}

Write-Host "Download completed. Install separately only when you are ready."
