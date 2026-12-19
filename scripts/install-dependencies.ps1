#Requires -Version 5.1
<#
.SYNOPSIS
Checks Vega's project-local dependencies, shows an installation plan, asks for
confirmation, and then installs only the missing items.

.DESCRIPTION
Python, Microsoft Excel and the MySQL server are already configured on this
machine and are intentionally NOT checked or installed by this script.

The script only checks and installs:
  1. the project virtual environment;
  2. pip inside that virtual environment;
  3. Python packages declared in pyproject.toml: project.dependencies and
     build-system.requires;
  4. the Vega package in editable mode;
  5. the official xlwings add-in file.

Nothing is downloaded, created or installed until the complete installation
plan has been printed and the user explicitly answers YES at the second
confirmation prompt.

.PARAMETER ListOnly
Print the scope and declared Python requirements, then exit without checking.

.PARAMETER CheckOnly
Check the environment and print the installation plan, but do not install,
download, create the venv or modify project files.

.PARAMETER PythonPath
Python command already configured in the user's PATH/environment. Defaults to
"python". It is used to read the dependency declarations from pyproject.toml
and, if needed, to create the project virtual environment. No Python
version/bitness/Tkinter check or Python installation is performed.

.PARAMETER VenvPath
Destination for the project virtual environment. Defaults to <project>\.venv.

.PARAMETER PipIndexUrl
Optional package index passed to pip as --index-url, for example
https://pypi.tuna.tsinghua.edu.cn/simple. Empty means pip's normal configured
index.

.PARAMETER SkipXlwingsAddin
Do not check for or install the official xlwings add-in.

.EXAMPLE
.\scripts\install-dependencies.ps1 -ListOnly

.EXAMPLE
.\scripts\install-dependencies.ps1 -CheckOnly

.EXAMPLE
.\scripts\install-dependencies.ps1
#>
[CmdletBinding()]
param(
    [switch]$ListOnly,
    [switch]$CheckOnly,
    [string]$PythonPath = "python",
    [string]$VenvPath = "",
    [string]$PipIndexUrl = "",
    [switch]$SkipXlwingsAddin
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$script:ProjectRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..")).Path
$script:RequirementChecker = Join-Path $PSScriptRoot "python\check_requirements.py"
$script:PyProject = Join-Path $script:ProjectRoot "pyproject.toml"
$script:VegaPackage = Join-Path $script:ProjectRoot "vega\__init__.py"

foreach ($requiredFile in @(
    $script:RequirementChecker,
    $script:PyProject,
    $script:VegaPackage
)) {
    if (-not (Test-Path -LiteralPath $requiredFile -PathType Leaf)) {
        throw "Required Vega project file was not found: $requiredFile"
    }
}

function Get-PyProjectDeclarations {
    param([string]$PythonExe)
    $ErrorActionPreference = "Continue"
    $listOutput = & $PythonExe $script:RequirementChecker --list $script:PyProject 2>&1
    $listExitCode = $LASTEXITCODE
    $ErrorActionPreference = "Stop"

    $lines = @(
        @($listOutput) | ForEach-Object { [string]$_ }
    )
    if ($listExitCode -ne 0) {
        throw ("Could not read dependency declarations from `"$($script:PyProject)`": " + ($lines -join [Environment]::NewLine))
    }
    try {
        $declarations = (($lines -join [Environment]::NewLine) | ConvertFrom-Json -ErrorAction Stop)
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

    return [pscustomobject]@{
        Dependencies = @(
            @($declarations.dependencies) | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ }
        )
        BuildRequires = @(
            @($declarations.buildRequires) | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ }
        )
    }
}

function Write-Section {
    param([string]$Title)
    Write-Host ""
    Write-Host ("=== " + $Title + " ===") -ForegroundColor Cyan
}

function Write-Status {
    param(
        [string]$Status,
        [string]$Name,
        [string]$Detail = ""
    )
    $colors = @{
        "OK" = "Green"
        "INSTALLED" = "Green"
        "MISSING" = "Yellow"
        "SKIP" = "DarkGray"
        "INFO" = "Gray"
    }
    $color = "Gray"
    if ($colors.ContainsKey($Status)) {
        $color = $colors[$Status]
    }
    if ($Detail) {
        Write-Host ("[{0}] {1} - {2}" -f $Status, $Name, $Detail) -ForegroundColor $color
    } else {
        Write-Host ("[{0}] {1}" -f $Status, $Name) -ForegroundColor $color
    }
}

function Resolve-VenvDirectory {
    param([string]$RequestedPath)
    if ([string]::IsNullOrWhiteSpace($RequestedPath)) {
        return (Join-Path $script:ProjectRoot ".venv")
    }
    if ([IO.Path]::IsPathRooted($RequestedPath)) {
        return [IO.Path]::GetFullPath($RequestedPath)
    }
    return [IO.Path]::GetFullPath((Join-Path (Get-Location).Path $RequestedPath))
}

function Show-RequirementOverview {
    param([pscustomobject]$Declarations)
    Write-Section "Vega dependency environment"
    Write-Host "Configured by you and NOT checked or installed by this script:"
    Write-Host "  - Windows 10/11 with PowerShell 5.1+ (host used to run this script)"
    Write-Host ("  - Python runtime from your user environment (command: " + $PythonPath + ")")
    Write-Host "  - Microsoft Excel desktop"
    Write-Host "  - MySQL database server"
    Write-Host ""
    Write-Host "Project dependencies checked and (only when missing) installed by this script:"
    Write-Host ("  1. Project virtual environment: " + $script:ResolvedVenv)
    Write-Host "  2. pip inside that virtual environment"
    Write-Host "  3. Python packages declared in pyproject.toml (project.dependencies and build-system.requires)"
    Write-Host "  4. The Vega package installed from this project in editable mode"
    if ($SkipXlwingsAddin) {
        Write-Host "  5. Official xlwings add-in file (skipped by -SkipXlwingsAddin)"
    } else {
        Write-Host "  5. Official xlwings add-in file"
    }
    Write-Host ""
    Write-Host "Declared Python requirements from pyproject.toml:"
    Write-Host "  project.dependencies:"
    foreach ($requirement in @($Declarations.Dependencies)) {
        Write-Host ("    - " + $requirement)
    }
    Write-Host "  build-system.requires:"
    foreach ($requirement in @($Declarations.BuildRequires)) {
        Write-Host ("    - " + $requirement)
    }
}

function Test-PythonPip {
    param([string]$PythonExe)
    $ErrorActionPreference = "Continue"
    & $PythonExe -m pip --version 2>$null | Out-Null
    $pipExitCode = $LASTEXITCODE
    $ErrorActionPreference = "Stop"
    return ($pipExitCode -eq 0)
}

function Get-PythonRequirementsReport {
    param([string]$PythonExe)
    $ErrorActionPreference = "Continue"
    $checkOutput = & $PythonExe $script:RequirementChecker $script:PyProject 2>&1
    $checkExitCode = $LASTEXITCODE
    $ErrorActionPreference = "Stop"

    $lines = @(
        @($checkOutput) | ForEach-Object { [string]$_ }
    )
    $missing = @(
        $lines | Where-Object { $_ -match '^\s+-\s+' } | ForEach-Object {
            ($_ -replace '^\s+-\s+', '').Trim()
        }
    )
    return [pscustomobject]@{
        ExitCode = $checkExitCode
        Ok = ($checkExitCode -eq 0)
        Missing = $missing
        Lines = $lines
    }
}

function Test-VegaEditableInstall {
    param(
        [string]$PythonExe,
        [string]$ProjectRoot
    )
    $ErrorActionPreference = "Continue"
    $vegaCode = 'import vega, pathlib; print(pathlib.Path(vega.__file__).resolve())'
    # Isolated mode (-I) keeps the current directory off sys.path, so this
    # checks the actual installation instead of a local ./vega folder.
    $vegaOutput = & $PythonExe -I -c $vegaCode 2>$null
    $vegaExitCode = $LASTEXITCODE
    $ErrorActionPreference = "Stop"
    if ($vegaExitCode -ne 0 -or $null -eq $vegaOutput) {
        return $false
    }
    $vegaFile = [string](@($vegaOutput) | Select-Object -Last 1)
    if (-not $vegaFile) {
        return $false
    }
    $resolvedVegaFile = [IO.Path]::GetFullPath($vegaFile)
    $projectVegaPrefix = [IO.Path]::GetFullPath((Join-Path $ProjectRoot "vega")) + [IO.Path]::DirectorySeparatorChar
    return $resolvedVegaFile.StartsWith($projectVegaPrefix, [StringComparison]::OrdinalIgnoreCase)
}

function Get-XlwingsAddinPath {
    $candidates = @(
        (Join-Path $env:APPDATA "Microsoft\Excel\XLSTART\xlwings.xlam"),
        (Join-Path $env:APPDATA "Microsoft\AddIns\xlwings.xlam")
    )
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }
    return $null
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

try {
    $script:ResolvedVenv = Resolve-VenvDirectory -RequestedPath $VenvPath
    $venvPython = Join-Path $script:ResolvedVenv "Scripts\python.exe"
    $declaredDependencies = Get-PyProjectDeclarations -PythonExe $PythonPath

    Show-RequirementOverview -Declarations $declaredDependencies
    if ($ListOnly) {
        exit 0
    }

    Write-Section "Checking missing project dependencies"
    $needVenv = $false
    $needPip = $false
    $needPackages = $false
    $needEditable = $false
    $needXlwingsAddin = $false
    $missingRequirements = @()

    if (Test-Path -LiteralPath $venvPython -PathType Leaf) {
        Write-Status -Status "OK" -Name "Project virtual environment" -Detail $script:ResolvedVenv

        $pipAvailable = Test-PythonPip -PythonExe $venvPython
        if ($pipAvailable) {
            Write-Status -Status "OK" -Name "pip in the project virtual environment"
            $requirementReport = Get-PythonRequirementsReport -PythonExe $venvPython
            if ($requirementReport.ExitCode -eq 2) {
                throw ("Could not check the dependencies declared in `"$($script:PyProject)`": " + ($requirementReport.Lines -join [Environment]::NewLine))
            }
            if ($requirementReport.Ok) {
                Write-Status -Status "OK" -Name "All declared Python requirements are satisfied"
            } else {
                Write-Status -Status "MISSING" -Name "Python packages declared in pyproject.toml"
                foreach ($reportLine in $requirementReport.Lines) {
                    Write-Host ("    " + $reportLine)
                }
                $needPackages = $true
                $missingRequirements = @($requirementReport.Missing)
            }
        } else {
            Write-Status -Status "MISSING" -Name "pip in the project virtual environment"
            Write-Status -Status "MISSING" -Name "Python packages (cannot be verified until pip is available)"
            $needPip = $true
            $needPackages = $true
        }

        if (Test-VegaEditableInstall -PythonExe $venvPython -ProjectRoot $script:ProjectRoot) {
            Write-Status -Status "OK" -Name "Vega package in editable mode"
        } else {
            Write-Status -Status "MISSING" -Name "Vega package in editable mode"
            $needEditable = $true
        }
    } else {
        Write-Status -Status "MISSING" -Name "Project virtual environment" -Detail $script:ResolvedVenv
        $needVenv = $true
        $needPip = $true
        $needPackages = $true
        $needEditable = $true
    }

    if ($SkipXlwingsAddin) {
        Write-Status -Status "SKIP" -Name "Official xlwings add-in file check"
    } else {
        $xlwingsAddinPath = Get-XlwingsAddinPath
        if ($null -ne $xlwingsAddinPath) {
            Write-Status -Status "OK" -Name "Official xlwings add-in file found" -Detail $xlwingsAddinPath
        } else {
            Write-Status -Status "MISSING" -Name "Official xlwings add-in file"
            $needXlwingsAddin = $true
        }
    }

    $plan = New-Object System.Collections.Generic.List[string]
    if ($needVenv) {
        [void]$plan.Add("Create the virtual environment at `"$script:ResolvedVenv`" using `"$PythonPath -m venv`".")
    }
    if ($needPip) {
        [void]$plan.Add("Ensure pip is available in the virtual environment (run ensurepip if needed).")
    }
    if ($needPackages) {
        if ($missingRequirements.Count -gt 0) {
            [void]$plan.Add(
                "Install/update these missing or unsatisfied Python packages: " +
                ($missingRequirements -join "; ")
            )
        } else {
            [void]$plan.Add("Install/verify all Python packages declared in pyproject.toml (project.dependencies and build-system.requires) in the virtual environment.")
        }
    }
    if ($needEditable) {
        [void]$plan.Add("Install the Vega package in editable mode from `"$script:ProjectRoot`".")
    }
    if ($needXlwingsAddin) {
        $xlwingsStartupDirectory = Join-Path $env:APPDATA "Microsoft\Excel\XLSTART"
        [void]$plan.Add("Copy the official xlwings add-in file to `"$xlwingsStartupDirectory\xlwings.xlam`" (and create the initial xlwings interpreter config if it does not exist).")
    }

    Write-Section "Installation plan"
    if ($plan.Count -eq 0) {
        Write-Host "No missing project dependency was found. Nothing to install." -ForegroundColor Green
        exit 0
    }

    Write-Host "The following missing project dependencies WILL be installed after your confirmation:"
    for ($planIndex = 0; $planIndex -lt $plan.Count; $planIndex++) {
        Write-Host ("  {0}. {1}" -f ($planIndex + 1), $plan[$planIndex])
    }
    Write-Host ""
    Write-Host "Not checked and not installed by this script: Python runtime, Microsoft Excel, MySQL database." -ForegroundColor DarkGray
    Write-Host "No download or installation has started yet." -ForegroundColor Yellow

    if ($CheckOnly) {
        Write-Host "CheckOnly mode: the installation plan above was NOT executed." -ForegroundColor Yellow
        exit 1
    }

    Write-Host ""
    $confirmation = Read-Host "Proceed with the installation plan above? Type YES to continue"
    if ([string]::IsNullOrWhiteSpace($confirmation) -or $confirmation.Trim().ToLowerInvariant() -notin @("y", "yes")) {
        Write-Host "Installation cancelled. No changes were made." -ForegroundColor Yellow
        exit 0
    }

    Write-Section "Executing installation plan"

    if ($needVenv) {
        Write-Host "Creating the project virtual environment..."
        $ErrorActionPreference = "Continue"
        & $PythonPath -m venv $script:ResolvedVenv
        $venvExitCode = $LASTEXITCODE
        $ErrorActionPreference = "Stop"
        if ($venvExitCode -ne 0 -or -not (Test-Path -LiteralPath $venvPython -PathType Leaf)) {
            throw "Could not create the virtual environment at $script:ResolvedVenv using '$PythonPath'. Make sure Python is available through your user environment, or pass -PythonPath with the existing python.exe."
        }
        Write-Status -Status "INSTALLED" -Name "Project virtual environment" -Detail $script:ResolvedVenv
        $needPip = -not (Test-PythonPip -PythonExe $venvPython)
    }

    if ($needPip) {
        Write-Host "Installing pip into the project virtual environment..."
        $ErrorActionPreference = "Continue"
        & $venvPython -m ensurepip --upgrade
        $ensurePipExitCode = $LASTEXITCODE
        $ErrorActionPreference = "Stop"
        if ($ensurePipExitCode -ne 0 -or -not (Test-PythonPip -PythonExe $venvPython)) {
            throw "pip is unavailable in $script:ResolvedVenv and ensurepip failed."
        }
        Write-Status -Status "INSTALLED" -Name "pip in the project virtual environment"
    }

    if ($needPackages) {
        Write-Host "Installing Python packages with pip..."
        Write-Host "pip is contacting the package index now. If only 'Looking in indexes...' is shown for a long time, the index may be unreachable or slow; press Esc/Enter in the console to leave QuickEdit selection mode, or press Ctrl+C and retry with another -PipIndexUrl."
        $declaredRequirements = @($declaredDependencies.Dependencies) + @($declaredDependencies.BuildRequires)
        $pipBaseArgs = @(
            "-m",
            "pip",
            "install",
            "--disable-pip-version-check",
            "--timeout",
            "30",
            "--retries",
            "2"
        )
        $pipInstallArgs = @($pipBaseArgs)
        if (-not [string]::IsNullOrWhiteSpace($PipIndexUrl)) {
            $pipInstallArgs += @("--index-url", $PipIndexUrl)
        }
        $pipInstallArgs += $declaredRequirements
        $ErrorActionPreference = "Continue"
        & $venvPython @pipInstallArgs
        $pipInstallExitCode = $LASTEXITCODE
        $ErrorActionPreference = "Stop"
        if ($pipInstallExitCode -ne 0 -and -not [string]::IsNullOrWhiteSpace($PipIndexUrl)) {
            Write-Host ""
            Write-Host "pip failed using the custom index. Retrying once with the default pip index..." -ForegroundColor Yellow
            $pipFallbackArgs = @($pipBaseArgs) + $declaredRequirements
            $ErrorActionPreference = "Continue"
            & $venvPython @pipFallbackArgs
            $pipInstallExitCode = $LASTEXITCODE
            $ErrorActionPreference = "Stop"
        }
        if ($pipInstallExitCode -ne 0) {
            throw "pip could not install the Python requirements (exit code $pipInstallExitCode). Check network/proxy access to the package index, then rerun this script (try -PipIndexUrl with another mirror, omit -PipIndexUrl, or press Esc/Enter if the console was in QuickEdit selection mode)."
        }
        $postRequirementsReport = Get-PythonRequirementsReport -PythonExe $venvPython
        if (-not $postRequirementsReport.Ok) {
            foreach ($reportLine in $postRequirementsReport.Lines) {
                Write-Host ("    " + $reportLine)
            }
            throw "pip finished, but the requirement check still reports missing or unsatisfied packages."
        }
        Write-Status -Status "INSTALLED" -Name "Python packages in the project virtual environment"
    }

    if ($needEditable) {
        Write-Host "Installing the Vega package in editable mode..."
        $ErrorActionPreference = "Continue"
        & $venvPython -m pip install --disable-pip-version-check --no-deps --no-build-isolation --editable $script:ProjectRoot
        $editableExitCode = $LASTEXITCODE
        $ErrorActionPreference = "Stop"
        if ($editableExitCode -ne 0) {
            throw "pip could not install the Vega package in editable mode (exit code $editableExitCode)."
        }
        if (-not (Test-VegaEditableInstall -PythonExe $venvPython -ProjectRoot $script:ProjectRoot)) {
            throw "Vega was installed, but the editable import check still points outside the project."
        }
        Write-Status -Status "INSTALLED" -Name "Vega package installed in editable mode" -Detail $script:ProjectRoot
    }

    if ($needXlwingsAddin) {
        Write-Host "Installing the official xlwings add-in file..."
        $xlwingsAddinSource = Join-Path $script:ResolvedVenv "Lib\site-packages\xlwings\addin\xlwings.xlam"
        if (-not (Test-Path -LiteralPath $xlwingsAddinSource -PathType Leaf)) {
            throw "The bundled xlwings add-in file was not found at $xlwingsAddinSource. Reinstall the xlwings package in the project virtual environment, then rerun this script."
        }
        $xlwingsStartupDirectory = Join-Path $env:APPDATA "Microsoft\Excel\XLSTART"
        $xlwingsAddinPath = Join-Path $xlwingsStartupDirectory "xlwings.xlam"
        New-Item -ItemType Directory -Force -Path $xlwingsStartupDirectory | Out-Null
        try {
            # Copy the bundled add-in directly. This does not call Excel COM,
            # so it works even when xlwings cannot attach to a running Excel
            # instance through AccessibleObjectFromWindow.
            Copy-Item -LiteralPath $xlwingsAddinSource -Destination $xlwingsAddinPath -Force -ErrorAction Stop
        } catch {
            throw "Could not copy xlwings.xlam to $xlwingsAddinPath. If Excel is running, close all Excel windows and rerun this script. Original error: $($_.Exception.Message)"
        }
        Write-Status -Status "INSTALLED" -Name "Official xlwings add-in file" -Detail $xlwingsAddinPath

        $xlwingsConfigDirectory = Join-Path $env:USERPROFILE ".xlwings"
        $xlwingsConfigPath = Join-Path $xlwingsConfigDirectory "xlwings.conf"
        if (-not (Test-Path -LiteralPath $xlwingsConfigPath -PathType Leaf)) {
            New-Item -ItemType Directory -Force -Path $xlwingsConfigDirectory | Out-Null
            Set-Content -LiteralPath $xlwingsConfigPath -Value ('"INTERPRETER_WIN","' + $venvPython + '"') -Encoding ASCII
            Write-Status -Status "INSTALLED" -Name "Initial xlwings interpreter configuration" -Detail $xlwingsConfigPath
        } else {
            Write-Host "Existing xlwings configuration kept at: $xlwingsConfigPath" -ForegroundColor DarkGray
            Write-Host "If the xlwings ribbon still uses another interpreter, set it to: $venvPython" -ForegroundColor Yellow
        }
    }

    Write-Section "Completed"
    Write-Host "All items in the confirmed installation plan were completed successfully." -ForegroundColor Green
    exit 0
} catch {
    Write-Host ""
    Write-Host ("[ERROR] " + $_.Exception.Message) -ForegroundColor Red
    exit 1
}
