<#
.SYNOPSIS
    Install vcpkg dependencies for RedSalamander without polluting the repo root.

.DESCRIPTION
    Runs `vcpkg install` in manifest mode using an isolated staging root per
    triplet, then merges the staged triplet into its platform-private canonical
    install root:
      .build\vcpkg_installed\<platform>\<triplet>\
    Staging roots are created under:
      .build\vcpkg_install_staging\

    The contained installer captures stdout/stderr without creating a secondary console window/default-terminal UX for background callers.

    This matches the MSBuild/CI layout (see Directory.Build.props) so builds never create
    a top-level `vcpkg_installed\` folder.

    By default, installs x64-windows. Use -Platform All for both supported triplets.

    ASan Debug links against the separate instrumented x64-windows-asan or
    arm64-windows-asan triplet. Use -Asan with the selected platform to restore it.
    The root restore.ps1 command selects that triplet for -Configuration 'ASan Debug'.

    Discovers vcpkg from the supported locations below, then requires the executable
    to belong to a Git checkout at the commit pinned by vcpkg-tool.json. This keeps
    local dependency installation on the same tool identity as CI. Before acquiring
    dependency locks or creating staging state, every manifest version floor and
    exact override is required to exist in the selected registry version database.

    vcpkg builds with the Visual Studio installation and default MSVC toolset the build
    discovers, not the newest toolset it finds. MSBuild compiles and links this product
    with the installation's default toolset (VC\Auxiliary\Build\Microsoft.VCToolsVersion
    .default.txt), and a compiled library from a newer toolset is a link hazard; a newer
    toolset beside the default can also lack a compiler for a target. Every selected
    triplet gets an overlay triplet beneath .build\vcpkg-triplets\<platform>: the
    selected vcpkg root's own triplet plus VCPKG_VISUAL_STUDIO_PATH and
    VCPKG_PLATFORM_TOOLSET_VERSION, rewritten only when its contents change and passed
    as --overlay-triplets. A missing or malformed toolset version file fails before any
    lock, staging directory or download. Changing the triplet changes vcpkg's package ABI
    hash, so the first install after a change rebuilds the packages.

.PARAMETER Platform
    Target platform (x64, ARM64, or All). Default is x64. All installs both platforms.

.PARAMETER Triplet
    Optional explicit vcpkg triplet (overrides -Platform). Use this to install
    a specific x64 or ARM64 triplet such as "x64-windows-static". Other architecture
    prefixes are rejected because they have no reviewed shared-dependency lock scope.

.PARAMETER Clean
    Deletes only the selected triplet directories beneath their platform-scoped
    canonical install and staging roots before installing. Use -Platform All to
    clean both supported triplets. Unselected/custom triplets and each unselected
    platform's install metadata are preserved.

.PARAMETER ReuseCurrent
    Reuses a triplet installed by this script when its restore inputs match.
    An explicit Clean still installs from staging.

.PARAMETER Asan
    Install the instrumented x64-windows-asan or arm64-windows-asan triplet for ASan Debug.
    This switch selects the triplet for each requested platform and cannot be combined with -Triplet.

.PARAMETER RepairInterrupted
    Repairs an interrupted installation for one canonical platform under its
    dependency lock. Requires Clean and an explicit x64 or ARM64 Platform. Clears the marker after a successful install.

.PARAMETER VcpkgExe
    Optional explicit path to vcpkg.exe (overrides automatic discovery). Use this if vcpkg
    is installed in a non-standard location or to use a specific vcpkg version.

.PARAMETER VcpkgRoot
    Optional explicit vcpkg ports/version registry root. The directory must contain the
    ports and versions directories of a valid vcpkg checkout. This is passed through the
    command-line --vcpkg-root option so it overrides the executable checkout without
    weakening the independent vcpkg-tool.json executable identity check.

.PARAMETER Help
    Show this help message and exit. Alias: -h

.EXAMPLE
    .\vcpkg-install.ps1
    Installs x64-windows.

.EXAMPLE
    .\vcpkg-install.ps1 -Platform All
    Installs x64-windows and arm64-windows.

.EXAMPLE
    .\vcpkg-install.ps1 -Triplet x64-windows -Clean
    Cleans and reinstalls only the selected x64-windows triplet.

.EXAMPLE
    .\vcpkg-install.ps1 -VcpkgExe C:\tools\vcpkg\vcpkg.exe
    Uses the specified vcpkg.exe and installs x64-windows.

.EXAMPLE
    .\vcpkg-install.ps1 -Platform ARM64 -VcpkgExe C:\tools\vcpkg\vcpkg.exe -VcpkgRoot C:\ports\vcpkg
    Uses an independently pinned executable and ports/version registry checkout.

.EXAMPLE
    .\vcpkg-install.ps1 -Help
    Shows this help message.

.NOTES
    Prerequisites: the pinned vcpkg Git checkout and repository build helpers. Side
    effects: acquires shared-dependency locks in stable x64/ARM64 order, downloads or
    builds packages in staging, and merges only selected triplets into
    .build\vcpkg_installed\<platform>. It never races MSBuild for the same platform
    root and never shares mutable vcpkg metadata between x64 and ARM64.
    Primary consumers are local dependency setup and build reproducibility checks.

    Help can be invoked using standard PowerShell conventions:
      .\vcpkg-install.ps1 -Help
      .\vcpkg-install.ps1 -h
      .\vcpkg-install.ps1 -?
      Get-Help .\vcpkg-install.ps1 -Full
      Get-Help .\vcpkg-install.ps1 -Examples
#>

[CmdletBinding()]
param(
    [Parameter(HelpMessage = "Target platform (x64, ARM64, or All). Default is x64.")]
    [string]$Platform = "x64",

    [Parameter(HelpMessage = "Optional explicit x64 or ARM64 vcpkg triplet (overrides -Platform)")]
    [string]$Triplet = $null,

    [Parameter(HelpMessage = "Delete only selected triplet directories before installing")]
    [switch]$Clean,

    [switch]$ReuseCurrent,

    [switch]$RepairInterrupted,

    [Parameter(HelpMessage = "Optional explicit path to vcpkg.exe")]
    [string]$VcpkgExe = $null,

    [Parameter(HelpMessage = "Optional explicit vcpkg ports/version registry root")]
    [string]$VcpkgRoot = $null,

    [Parameter(HelpMessage = "Show help and exit")]
    [Alias("h")]
    [switch]$Help,

    [switch]$Asan
)

$ErrorActionPreference = "Stop"

if ($Help) {
    Get-Help $PSCommandPath -Full
    return
}

if ($Asan -and $Triplet) {
    throw 'Use -Asan or -Triplet to select a vcpkg triplet.'
}

if ($RepairInterrupted -and (-not $Clean -or -not $PSBoundParameters.ContainsKey('Platform') -or $Platform -notin @('x64', 'ARM64') -or $Triplet)) {
    throw 'An interrupted dependency repair requires Clean and one explicit platform (x64 or ARM64) without a Triplet override.'
}

Import-Module (Join-Path $PSScriptRoot "Tools\Modules\Build\VcpkgInstallSafety.psm1") -Force -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot "Tools\Modules\Build\VcpkgToolIdentity.psm1") -Force -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot "Tools\Modules\Build\ArtifactOperationLock.psm1") -Force -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot "Tools\Modules\Build\ProcessStreaming.psm1") -ErrorAction Stop

$validPlatforms = @('x64', 'ARM64', 'All')
if ($Platform -notin $validPlatforms) {
    Write-Host "Error: Invalid -Platform '$Platform'. Must be one of: $($validPlatforms -join ', ')" -ForegroundColor Red
    Write-Host "Use -Help for usage information." -ForegroundColor Yellow
    exit 1
}

$repoRoot = $PSScriptRoot
$manifestRoot = $repoRoot
$installBaseRoot = Resolve-RSVcpkgSafeChildPath -Root $repoRoot -Child ".build\vcpkg_installed" -Description "vcpkg install base root"
$stagingRoot = Resolve-RSVcpkgSafeChildPath -Root $repoRoot -Child ".build\vcpkg_install_staging" -Description "vcpkg staging root"

if (-not (Test-Path (Join-Path $manifestRoot "vcpkg.json"))) {
    throw "vcpkg.json not found at: $manifestRoot"
}

$vcpkgRootPath = $null
if (-not [string]::IsNullOrWhiteSpace($VcpkgRoot)) {
    if (-not (Test-Path -LiteralPath $VcpkgRoot -PathType Container)) {
        throw "Explicit vcpkg root not found: $VcpkgRoot"
    }
    $vcpkgRootPath = (Resolve-Path -LiteralPath $VcpkgRoot).Path
    foreach ($requiredDirectory in @('ports', 'versions')) {
        $requiredPath = Join-Path $vcpkgRootPath $requiredDirectory
        if (-not (Test-Path -LiteralPath $requiredPath -PathType Container)) {
            throw "Explicit vcpkg root is missing required directory '$requiredDirectory': $vcpkgRootPath"
        }
    }
}

$tripletsToInstall = if ($Triplet) {
    @($Triplet)
} else {
    $platforms = if ($Platform -eq 'All') { @('x64', 'ARM64') } else { @($Platform) }
    foreach ($targetPlatform in $platforms) {
        Get-RSVcpkgTargetTriplet -Platform $targetPlatform -Asan:$Asan
    }
}

$tripletsToInstall = @($tripletsToInstall | ForEach-Object { Assert-RSVcpkgTripletLeafName -Triplet $_ })

function Get-RSVcpkgCoordinationPlatform {
    param(
        [Parameter(Mandatory = $true)]
        [string]$TripletName
    )

    if ($TripletName -match '^(?i)arm64(?:-|$)') {
        return 'ARM64'
    }
    if ($TripletName -match '^(?i)x64(?:-|$)') {
        return 'x64'
    }

    throw "Triplet '$TripletName' has no reviewed RedSalamander platform lock mapping. Use an x64-* or arm64-* triplet."
}

$coordinationPlatforms = @($tripletsToInstall |
        ForEach-Object { Get-RSVcpkgCoordinationPlatform -TripletName $_ } |
        Sort-Object { if ($_ -eq 'x64') { 0 } else { 1 } } -Unique)

function Resolve-VcpkgExePath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RepoRoot,

        [Parameter(Mandatory = $false)]
        [string]$ExplicitVcpkgExe
    )

    if ($ExplicitVcpkgExe) {
        $candidate = $ExplicitVcpkgExe
        if (-not (Test-Path $candidate -PathType Leaf)) {
            throw "VcpkgExe not found: $candidate"
        }
        Write-Verbose "vcpkg discovered at: $candidate (source: explicit -VcpkgExe parameter)"
        return (Resolve-Path $candidate).Path
    }

    $repoLocal = Join-Path $RepoRoot "vcpkg\vcpkg.exe"
    if (Test-Path $repoLocal -PathType Leaf) {
        Write-Verbose "vcpkg discovered at: $repoLocal (source: repo-local)"
        return (Resolve-Path $repoLocal).Path
    }

    if ($env:VCPKG_ROOT) {
        $root = $env:VCPKG_ROOT
        $fromRoot = Join-Path $root "vcpkg.exe"
        if (Test-Path $fromRoot -PathType Leaf) {
            Write-Verbose "vcpkg discovered at: $fromRoot (source: VCPKG_ROOT environment variable)"
            return (Resolve-Path $fromRoot).Path
        }
    }

    $cmd = Get-Command "vcpkg.exe" -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source) {
        Write-Verbose "vcpkg discovered at: $($cmd.Source) (source: PATH)"
        return $cmd.Source
    }

    $vswherePath = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswherePath -PathType Leaf) {
        try {
            $vsPath = & $vswherePath -latest -prerelease -products * -requires Microsoft.VisualStudio.Component.Vcpkg -property installationPath 2>$null
            if ($vsPath) {
                $vsVcpkg = Join-Path $vsPath "VC\vcpkg\vcpkg.exe"
                if (Test-Path $vsVcpkg -PathType Leaf) {
                    Write-Verbose "vcpkg discovered at: $vsVcpkg (source: Visual Studio bundled)"
                    return (Resolve-Path $vsVcpkg).Path
                }
            }
        } catch {
        }
    }

    $chocoPath1 = "C:\tools\vcpkg\vcpkg.exe"
    if (Test-Path $chocoPath1 -PathType Leaf) {
        Write-Verbose "vcpkg discovered at: $chocoPath1 (source: Chocolatey)"
        return (Resolve-Path $chocoPath1).Path
    }

    if ($env:ChocolateyInstall) {
        $chocoPath2 = Join-Path $env:ChocolateyInstall "lib\vcpkg\tools\vcpkg.exe"
        if (Test-Path $chocoPath2 -PathType Leaf) {
            Write-Verbose "vcpkg discovered at: $chocoPath2 (source: Chocolatey)"
            return (Resolve-Path $chocoPath2).Path
        }
    }

    $scoopPath1 = Join-Path $env:USERPROFILE "scoop\apps\vcpkg\current\vcpkg.exe"
    if (Test-Path $scoopPath1 -PathType Leaf) {
        Write-Verbose "vcpkg discovered at: $scoopPath1 (source: Scoop)"
        return (Resolve-Path $scoopPath1).Path
    }

    if ($env:SCOOP) {
        $scoopPath2 = Join-Path $env:SCOOP "apps\vcpkg\current\vcpkg.exe"
        if (Test-Path $scoopPath2 -PathType Leaf) {
            Write-Verbose "vcpkg discovered at: $scoopPath2 (source: Scoop)"
            return (Resolve-Path $scoopPath2).Path
        }
    }

    $commonRoots = @(
        "C:\vcpkg\vcpkg.exe",
        "C:\dev\vcpkg\vcpkg.exe",
        (Join-Path $env:USERPROFILE "vcpkg\vcpkg.exe"),
        (Join-Path $env:USERPROFILE "source\vcpkg\vcpkg.exe")
    )

    foreach ($commonPath in $commonRoots) {
        if (Test-Path $commonPath -PathType Leaf) {
            Write-Verbose "vcpkg discovered at: $commonPath (source: common installation directory)"
            return (Resolve-Path $commonPath).Path
        }
    }

    throw "vcpkg.exe not found. Install vcpkg and add it to PATH, or set VCPKG_ROOT, or pass -VcpkgExe. Auto-discovery checks: repo-local, VCPKG_ROOT, PATH, Visual Studio bundled, Chocolatey, Scoop, and common installation directories."
}

$vcpkgExePath = Resolve-VcpkgExePath -RepoRoot $repoRoot -ExplicitVcpkgExe $VcpkgExe
$vcpkgToolPin = Get-RSVcpkgToolPin -RepoRoot $repoRoot
$vcpkgExePath = Assert-RSVcpkgToolIdentity -VcpkgExe $vcpkgExePath -ExpectedCommit $vcpkgToolPin.Commit
$vcpkgRegistryRoot = if ($null -ne $vcpkgRootPath) { $vcpkgRootPath } else { Split-Path -Parent $vcpkgExePath }
Assert-RSVcpkgManifestVersionConstraintsAvailable `
    -ManifestPath (Join-Path $manifestRoot 'vcpkg.json') `
    -RegistryRoot $vcpkgRegistryRoot

# vcpkg picks the newest MSVC toolset of the installation it prefers; the build compiles with the installation's default
# toolset. Resolve both here, before any lock, staging directory or download, so a broken installation fails at once and
# every triplet below is pinned to what the build uses.
$visualStudioInstallation = Get-RSVcpkgVisualStudioInstallation
$msvcToolset = Get-RSVcpkgDefaultToolset -Installation $visualStudioInstallation
[xml]$msvcPolicy = Get-Content -Raw -LiteralPath (Join-Path $repoRoot 'Directory.Build.props')
$requiredTools = $msvcPolicy.SelectSingleNode('/Project/PropertyGroup/RequiredMsvcToolsVersion').InnerText
if ($msvcToolset.MajorMinor -cne $requiredTools) { throw "RedSalamander requires default MSVC $requiredTools.x; selected $($msvcToolset.Version)." }
$tripletOverlayRoot = Resolve-RSVcpkgSafeChildPath -Root $repoRoot -Child ".build\vcpkg-triplets" -Description "vcpkg triplet overlay root"

Write-Host "vcpkg exe:     $vcpkgExePath" -ForegroundColor Cyan
Write-Host "vcpkg commit:  $($vcpkgToolPin.Commit)" -ForegroundColor Cyan
Write-Host "vcpkg root:    $vcpkgRegistryRoot" -ForegroundColor Cyan
Write-Host "Visual Studio: $visualStudioInstallation" -ForegroundColor Cyan
Write-Host "MSVC toolset:  $($msvcToolset.Version), the default the build compiles with; vcpkg is pinned to $($msvcToolset.MajorMinor)" -ForegroundColor Cyan
Write-Host "manifest root: $manifestRoot" -ForegroundColor Cyan
Write-Host "install base:  $installBaseRoot" -ForegroundColor Cyan
Write-Host "staging root:  $stagingRoot" -ForegroundColor Cyan
Write-Host "triplets:      $($tripletsToInstall -join ', ')" -ForegroundColor Cyan

$sharedDependencyLocks = [System.Collections.Generic.List[object]]::new()
try {
    foreach ($coordinationPlatform in $coordinationPlatforms) {
        $sharedDependencyScope = @{
            kind = 'dependency-install'
            target = ($tripletsToInstall -join ',')
            configuration = 'dependency-install'
            platform = $coordinationPlatform
            coordination = 'shared-dependency'
        }
        $sharedDependencyLock = Enter-RSArtifactOperationLock `
            -RepoRoot $repoRoot `
            -Operation "vcpkg install shared dependency phase $coordinationPlatform" `
            -Scope $sharedDependencyScope
        [void]$sharedDependencyLocks.Add($sharedDependencyLock)
        if ($sharedDependencyLock.WasAbandoned) {
            [void](Set-RSArtifactOperationContaminated `
                    -RepoRoot $repoRoot `
                    -Reason "The previous dependency writer exited while mutating platform $coordinationPlatform vcpkg files." `
                    -AbandonedOwner $sharedDependencyLock.AbandonedOwner `
                    -Scope $sharedDependencyScope)
        }
        if (-not $RepairInterrupted -and (Test-RSArtifactOperationContaminated -RepoRoot $repoRoot -Scope $sharedDependencyScope)) {
            $markerPath = Get-RSArtifactContaminationMarkerPath `
                -RepoRoot $repoRoot `
                -Scope $sharedDependencyScope
            throw "Shared vcpkg dependencies may be incomplete for platform $coordinationPlatform. Repeat the pinned install with -Platform $coordinationPlatform -Clean -RepairInterrupted. Marker: $markerPath"
        }
        Assert-RSNoResidualArtifactToolProcesses `
            -RepoRoot $repoRoot `
            -Scope $sharedDependencyScope
    }

    if ($RepairInterrupted) {
        # The platform marker covers both triplets. Repair any ASan tree that a writer could
        # have partially published, even when the caller uses the ordinary repair command.
        $normalTriplet = Get-RSVcpkgTargetTriplet -Platform $Platform
        $asanTriplet = Get-RSVcpkgTargetTriplet -Platform $Platform -Asan
        $asanInstall = Join-Path $installBaseRoot "$($Platform.ToLowerInvariant())/$asanTriplet"
        $asanStage = Join-Path $stagingRoot $asanTriplet
        $tripletsToInstall = @($normalTriplet)
        if ($Asan -or (Test-Path -LiteralPath $asanInstall) -or (Test-Path -LiteralPath $asanStage)) {
            $tripletsToInstall += $asanTriplet
        }
    }

    New-Item -ItemType Directory -Path $installBaseRoot -Force | Out-Null
    New-Item -ItemType Directory -Path $stagingRoot -Force | Out-Null

foreach ($triplet in $tripletsToInstall) {
    Write-Host ""
    Write-Host "=== Installing $triplet ===" -ForegroundColor Cyan
    $platformScopeName = (Get-RSVcpkgCoordinationPlatform -TripletName $triplet).ToLowerInvariant()
    $platformInstallRoot = Resolve-RSVcpkgSafeChildPath -Root $installBaseRoot -Child $platformScopeName -Description "platform vcpkg install root"
    $tripletStagingRoot = Resolve-RSVcpkgSafeChildPath -Root $stagingRoot -Child $triplet -Description "triplet staging root"
    $destinationTripletPath = Resolve-RSVcpkgSafeChildPath -Root $platformInstallRoot -Child $triplet -Description "destination triplet path"
    New-Item -ItemType Directory -Path $platformInstallRoot -Force | Out-Null

    # Resolve the same compiler-pinned overlay for both the reuse check and vcpkg.
    $tripletOverlayDirectory = Resolve-RSVcpkgSafeChildPath -Root $tripletOverlayRoot -Child $platformScopeName -Description "triplet overlay directory"
    $tripletSource = if ($triplet -in @('x64-windows-asan', 'arm64-windows-asan')) {
        Join-Path $repoRoot "Build/vcpkg-triplets/$triplet.cmake"
    } else {
        Resolve-RSVcpkgStockTripletPath -RegistryRoot $vcpkgRegistryRoot -Triplet $triplet
    }
    $tripletOverlay = Update-RSVcpkgOverlayTriplet `
        -ProjectRoot $repoRoot `
        -StockTripletPath $tripletSource `
        -Toolset $msvcToolset `
        -OutputDirectory $tripletOverlayDirectory
    Write-Host "Overlay triplet $($tripletOverlay.Path) $(if ($tripletOverlay.Changed) { 'written' } else { 'unchanged' })" -ForegroundColor Cyan

    $installInputs = @(
        $PSCommandPath
        (Join-Path $repoRoot 'vcpkg.json')
        (Join-Path $repoRoot 'vcpkg-configuration.json')
        (Join-Path $repoRoot 'vcpkg-tool.json')
        (Join-Path $repoRoot 'Tools/Modules/Build/VcpkgInstallSafety.psm1')
        (Join-Path $repoRoot 'Tools/Modules/Build/VcpkgToolIdentity.psm1')
        (Join-Path $repoRoot 'Tools/Modules/Build/MSBuildInvocation.psm1')
        (Join-Path $repoRoot 'Tools/Modules/Build/ArtifactOperationLock.psm1')
        (Join-Path $repoRoot 'Tools/Modules/Build/ProcessStreaming.psm1')
        (Join-Path $repoRoot 'Tools/Modules/Build/SanitizedEnvironment.psm1')
        (Join-Path $repoRoot '.ci/project.json')
        $tripletOverlay.Path
        $tripletOverlay.Companions
        $vcpkgExePath
    )
    if ($triplet -like 'arm64-*') {
        $installInputs += @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Build/vcpkg-ports') -File -Recurse |
            Sort-Object FullName | Select-Object -ExpandProperty FullName)
    }
    $restoreIdentity = [ordered]@{
        triplet = $triplet
        registry = $vcpkgRegistryRoot
        compiler = $msvcToolset.Version
        hostTriplet = $env:VCPKG_DEFAULT_HOST_TRIPLET
        featureFlags = $env:VCPKG_FEATURE_FLAGS
        inputs = @(foreach ($inputPath in $installInputs) {
            if (Test-Path -LiteralPath $inputPath -PathType Leaf) {
                [ordered]@{ path = $inputPath; sha256 = (Get-FileHash -LiteralPath $inputPath -Algorithm SHA256).Hash }
            }
        })
    } | ConvertTo-Json -Depth 5 -Compress
    $identityPath = Resolve-RSVcpkgSafeChildPath -Root $platformInstallRoot -Child ".$triplet.restore.json" -Description 'vcpkg restore identity'
    $expectedHeader = Join-Path $destinationTripletPath 'include/wil/com.h'
    if ($ReuseCurrent -and -not $Clean -and -not $env:VCPKG_OVERLAY_TRIPLETS -and -not $env:VCPKG_OVERLAY_PORTS -and
        (Test-Path -LiteralPath $identityPath -PathType Leaf) -and
        (Test-Path -LiteralPath $expectedHeader -PathType Leaf) -and
        (Test-Path -LiteralPath (Join-Path $destinationTripletPath 'lib') -PathType Container) -and
        (Test-Path -LiteralPath (Join-Path $destinationTripletPath 'debug/lib') -PathType Container) -and
        ([IO.File]::ReadAllText($identityPath) -ceq $restoreIdentity)) {
        Write-Host "Restored $triplet inputs match: $destinationTripletPath" -ForegroundColor Green
        continue
    }
    $vcpkgArguments = @(Get-RSVcpkgInstallArguments -ProjectRoot $repoRoot -Triplet $triplet `
        -InstallRoot $tripletStagingRoot -OverlayTriplets $tripletOverlay.Directory -RegistryRoot $vcpkgRootPath)
    if (Test-Path -LiteralPath $identityPath -PathType Leaf) {
        [IO.File]::Delete($identityPath)
    }

    if ($Clean -and (Test-Path -LiteralPath $destinationTripletPath)) {
        Write-Host "Cleaning selected install: $destinationTripletPath" -ForegroundColor Yellow
        Remove-Item -LiteralPath $destinationTripletPath -Recurse -Force
    }
    if (Test-Path -LiteralPath $tripletStagingRoot) {
        Remove-Item -LiteralPath $tripletStagingRoot -Recurse -Force
    }
    New-Item -ItemType Directory -Path $tripletStagingRoot -Force | Out-Null

    $vcpkgExitCode = Invoke-RSStreamingProcess `
        -FilePath $vcpkgExePath `
        -Arguments $vcpkgArguments `
        -DelegateArtifactOperation `
        -WorkingDirectory $repoRoot

    if ($vcpkgExitCode -ne 0) {
        throw "vcpkg install failed for triplet $triplet with exit code $vcpkgExitCode"
    }

    $stagedTripletPath = Resolve-RSVcpkgSafeChildPath -Root $tripletStagingRoot -Child $triplet -Description "staged triplet output"
    if (-not (Test-Path -LiteralPath $stagedTripletPath -PathType Container)) {
        throw "vcpkg install for $triplet did not produce expected staged directory: $stagedTripletPath"
    }

    if (Test-Path -LiteralPath $destinationTripletPath) {
        Write-Host "Merging $triplet into existing installation: $destinationTripletPath" -ForegroundColor Cyan
        Merge-RSVcpkgTripletSafe -SourcePath $stagedTripletPath -DestinationPath $destinationTripletPath -TripletName $triplet
    } else {
        Write-Host "Installing $triplet (new installation): $destinationTripletPath" -ForegroundColor Cyan
        New-Item -ItemType Directory -Path $destinationTripletPath -Force | Out-Null
        Copy-Item -Path (Join-Path $stagedTripletPath '*') -Destination $destinationTripletPath -Recurse -Force
        Write-Host "Installed $triplet into: $destinationTripletPath" -ForegroundColor Green
    }
    if ((Test-Path -LiteralPath $expectedHeader -PathType Leaf) -and -not $env:VCPKG_OVERLAY_TRIPLETS -and -not $env:VCPKG_OVERLAY_PORTS) {
        $stagedIdentity = Resolve-RSVcpkgSafeChildPath -Root $platformInstallRoot -Child (".$triplet.restore-" + [guid]::NewGuid().ToString('N') + '.tmp')
        try {
            [IO.File]::WriteAllText($stagedIdentity,$restoreIdentity,[Text.UTF8Encoding]::new($false))
            [void](Publish-RSGuardedRepositoryFile -RepoRoot $repoRoot -GuardedRelativeRoot ".build/vcpkg_installed/$platformScopeName" `
                -StagedPath $stagedIdentity -DestinationPath $identityPath)
        } finally {
            if (Test-Path -LiteralPath $stagedIdentity -PathType Leaf) { [IO.File]::Delete($stagedIdentity) }
        }
    }
}

foreach ($triplet in $tripletsToInstall) {
    $platformScopeName = (Get-RSVcpkgCoordinationPlatform -TripletName $triplet).ToLowerInvariant()
    $platformInstallRoot = Resolve-RSVcpkgSafeChildPath -Root $installBaseRoot -Child $platformScopeName -Description "platform vcpkg install root"
    $expectedHeader = Join-Path $platformInstallRoot "$triplet\\include\\wil\\com.h"
    if (Test-Path $expectedHeader) {
        Write-Host "OK: Found WIL headers for $triplet at: $expectedHeader" -ForegroundColor Green
    } else {
        if ($RepairInterrupted) { throw "The repaired installation is missing the expected WIL header: $expectedHeader" }
        Write-Host "Warning: Expected WIL header for $triplet not found at: $expectedHeader" -ForegroundColor Yellow
        Write-Host "Install root contents:" -ForegroundColor Yellow
        Get-ChildItem -Path $platformInstallRoot -ErrorAction SilentlyContinue | Select-Object -First 20 Name
    }
}
if ($RepairInterrupted) {
    Clear-RSArtifactOperationContaminated -RepoRoot $repoRoot -Scope $sharedDependencyScope
}
}
finally {
    for ($index = $sharedDependencyLocks.Count - 1; $index -ge 0; $index--) {
        Exit-RSArtifactOperationLock -Lock $sharedDependencyLocks[$index]
    }
}
