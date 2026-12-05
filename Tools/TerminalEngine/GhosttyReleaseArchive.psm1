Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'TerminalEngineArchive.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot '..\Modules\Build\ArtifactOperationLock.psm1') -ErrorAction Stop

function Get-RSGhosttyReleaseMemberInventory {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LiteralPath)

    $root = Get-Item -LiteralPath $LiteralPath -Force
    if (-not $root.PSIsContainer -or ($root.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw 'Ghostty release inventory requires a real directory.'
    }

    $paths = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $lines = [Collections.Generic.List[string]]::new()
    $fileCount = 0
    foreach ($item in (Get-ChildItem -LiteralPath $root.FullName -Force -Recurse)) {
        $path = [IO.Path]::GetRelativePath($root.FullName, $item.FullName).Replace('\', '/')
        if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
            ($path -split '/') -contains '.git' -or
            $path -match '[\x00-\x1f]' -or -not $paths.Add($path)) {
            throw "Ghostty release inventory contains an unsafe path: $path"
        }

        if ($item.PSIsContainer) {
            $lines.Add("D`t$path")
            continue
        }

        $hash = (Get-FileHash -LiteralPath $item.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
        $size = $item.Length.ToString([Globalization.CultureInfo]::InvariantCulture)
        $lines.Add("F`t$path`t$size`t$hash")
        ++$fileCount
    }

    $lines.Sort([StringComparer]::Ordinal)
    $canonical = ($lines -join "`n") + "`n"
    $sha256 = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($canonical))
    return [pscustomobject]@{
        Sha256 = [Convert]::ToHexString($sha256).ToLowerInvariant()
        FileCount = $fileCount
        Lines = $lines.ToArray()
    }
}

function Assert-RSGhosttyReleaseMemberInventory {
    param(
        [Parameter(Mandatory)][string]$LiteralPath,
        [Parameter(Mandatory)][string]$ExpectedSha256
    )

    $inventory = Get-RSGhosttyReleaseMemberInventory -LiteralPath $LiteralPath
    if ($inventory.Sha256 -cne $ExpectedSha256) {
        throw "Ghostty release member inventory mismatch: $LiteralPath ($($inventory.Sha256))"
    }
}

function Assert-RSGhosttyReleaseArchivePlan {
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][object]$Archive,
        [Parameter(Mandatory)][string]$RequiredMember
    )

    # Reject substituted bytes before invoking the archive reader.
    $item = Get-Item -LiteralPath $Path -Force
    if ($item.PSIsContainer -or $item.Length -le 0 -or $item.Length -gt 512MB) {
        throw 'Ghostty release archive violates its file type or byte bound.'
    }
    $actual = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($actual -cne [string]$Archive.sha256) {
        throw "Ghostty release archive SHA-256 mismatch: $Path ($actual)"
    }

    $plan = Assert-RSTerminalEngineArchiveLayout `
        -LiteralPath $Path -ExpectedSha256 $actual -InternalRoot $Archive.internalRoot `
        -RequiredFileRelativePath $RequiredMember -Label 'Ghostty release archive'
    $rootEntries = @($plan.Entries | Where-Object {
        $_.Path -ceq [string]$Archive.internalRoot -and $_.Type -ceq 'directory'
    })
    if ($rootEntries.Count -ne 1 -or @($plan.Entries | Where-Object {
        ($_.Path -split '/') -contains '.git' -or $_.Path -match '[\x00-\x1f]'
    }).Count -ne 0) {
        throw "Ghostty release archive contains an invalid root or Git metadata: $Path"
    }
    return $plan
}

function Expand-RSGhosttyReleaseArchiveInputs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][object]$Release,
        [Parameter(Mandatory)][string]$SourceArchivePath,
        [Parameter(Mandatory)][string]$DependencyArchivePath,
        [Parameter(Mandatory)][string]$DestinationRoot
    )

    $version = [string]$Release.version
    if ($version -cnotmatch '^(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)$' -or
        [string]$Release.tag -cne "vt-$version" -or
        [string]$Release.source.internalRoot -cne "libghostty-vt-$version" -or
        [string]$Release.dependencyBundle.internalRoot -cne "libghostty-vt-$version-deps") {
        throw 'Ghostty archive inputs require one exact independent VT release.'
    }

    $packages = @($Release.packages)
    $packageNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($package in $packages) {
        if ([string]$package.packageName -cnotmatch '^[A-Za-z0-9_-][A-Za-z0-9_.-]{0,127}$' -or
            $package.packageName.EndsWith('.') -or -not $packageNames.Add($package.packageName) -or
            @($package.licenses).Count -eq 0) {
            throw 'Ghostty release has an invalid or duplicate dependency package.'
        }
        foreach ($license in $package.licenses) {
            if ([string]$license.path -cnotmatch '^([A-Za-z0-9_-][A-Za-z0-9_.-]*/)*[A-Za-z0-9_-][A-Za-z0-9_.-]*$') {
                throw 'Ghostty release has an invalid dependency license path.'
            }
        }
    }
    if ($packages.Count -eq 0) {
        throw 'Ghostty release has no locked dependency packages.'
    }

    $sourceArchive = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $SourceArchivePath
    $bundleArchive = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $DependencyArchivePath
    $destination = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $DestinationRoot
    if ((Test-Path -LiteralPath $destination) -or
        $destination.Equals((Join-Path ([IO.Path]::GetFullPath($RepoRoot)) '.build'), [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Ghostty release archive staging requires a new owned directory below .build.'
    }

    $sourcePlan = Assert-RSGhosttyReleaseArchivePlan -Path $sourceArchive -Archive $Release.source -RequiredMember 'LIB_VERSION'
    $bundlePlan = Assert-RSGhosttyReleaseArchivePlan -Path $bundleArchive -Archive $Release.dependencyBundle `
        -RequiredMember "$($packages[0].packageName)/$($packages[0].licenses[0].path)"
    [void](Expand-RSTerminalEngineArchive -LiteralPath $sourceArchive -ArchiveKind tar `
        -DestinationRoot (Join-Path $destination 'source') -PreflightPlan $sourcePlan)
    [void](Expand-RSTerminalEngineArchive -LiteralPath $bundleArchive -ArchiveKind tar `
        -DestinationRoot (Join-Path $destination 'dependencies') -PreflightPlan $bundlePlan)

    $sourceRoot = Join-Path (Join-Path $destination 'source') $Release.source.internalRoot
    $packageRoot = Join-Path (Join-Path $destination 'dependencies') $Release.dependencyBundle.internalRoot
    Assert-RSGhosttyReleaseMemberInventory -LiteralPath $sourceRoot -ExpectedSha256 $Release.source.inventorySha256
    Assert-RSGhosttyReleaseMemberInventory -LiteralPath $packageRoot -ExpectedSha256 $Release.dependencyBundle.inventorySha256

    $versionPath = Join-Path $sourceRoot 'LIB_VERSION'
    $versionFile = [IO.File]::ReadAllText($versionPath, [Text.UTF8Encoding]::new($false, $true))
    if ($versionFile -cne $version) {
        throw "Ghostty LIB_VERSION does not contain the exact locked release $version."
    }

    $actualPackages = @(Get-ChildItem -LiteralPath $packageRoot -Force)
    if ($actualPackages.Count -ne $packages.Count -or @($actualPackages | Where-Object {
        -not $_.PSIsContainer -or $_.Name -cnotin $packages.packageName
    }).Count -ne 0) {
        throw 'Ghostty dependency bundle does not match the reviewed package closure.'
    }

    foreach ($package in $packages) {
        $path = Join-Path $packageRoot $package.packageName
        Assert-RSGhosttyReleaseMemberInventory -LiteralPath $path -ExpectedSha256 $package.inventorySha256
        foreach ($license in $package.licenses) {
            $licensePath = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' `
                -Path (Join-Path $path $license.path)
            $actual = (Get-FileHash -LiteralPath $licensePath -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($actual -cne [string]$license.sha256) {
                throw "Ghostty dependency license hash mismatch: $($package.packageName)/$($license.path)"
            }
        }
    }

    return [pscustomobject]@{
        Version = $version
        SourceRoot = $sourceRoot
        PackageRoot = $packageRoot
    }
}


function Confirm-RSGhosttyReleaseArchiveSignatures {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][object]$Release,
        [Parameter(Mandatory)][string]$DownloadRoot,
        [Parameter(Mandatory)][string]$RepeatDownloadRoot,
        [Parameter(Mandatory)][string]$MinisignPath
    )

    Import-Module (Join-Path $PSScriptRoot '..\Modules\Build\ProcessStreaming.psm1') -Scope Local -ErrorAction Stop
    $verifier = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $MinisignPath
    # Minisign 0.12 Windows binaries from the ZIP verified with the Minisign project's signing key.
    $knownVerifiers = @(
        '5535be9e4e123831ebe6ef324aafe9dde507015c176191f9e20c3ad60567f9e1',
        'f39e065e649d5ed7075675accfe0ada234175d63479df650654ec4365d7c4513'
    )
    if ((Get-FileHash -LiteralPath $verifier -Algorithm SHA256).Hash.ToLowerInvariant() -cnotin $knownVerifiers) {
        throw 'Ghostty release verification requires the reviewed Minisign 0.12 executable.'
    }

    $download = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $DownloadRoot
    $repeat = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $RepeatDownloadRoot
    if ([string]::Equals($download, $repeat, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Ghostty release verification requires separate downloads.'
    }
    $version = [string]$Release.version
    if ($version -cnotmatch '^(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)$' -or
        [string]$Release.tag -cne "vt-$version") {
        throw 'Ghostty archive signatures require one exact independent VT release.'
    }
    $sourceName = "libghostty-vt-$version.tar.gz"
    $bundleName = "libghostty-vt-$version-deps.tar.gz"
    $key = 'RWQlAjJC23149WL2sEpT/l0QKy7hMIFhYdQOFy0Z7z7PbneUgvlsnYcV'
    $hashes = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
    foreach ($name in @('SHA256SUMS', $sourceName, $bundleName)) {
        $path = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path (Join-Path $download $name)
        $repeatPath = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path (Join-Path $repeat $name)
        $signature = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path "$path.minisig"
        $maximumBytes = if ($name -ceq 'SHA256SUMS') { 64KB } else { 512MB }
        foreach ($inputPath in @($path, $repeatPath, $signature)) {
            $inputFile = Get-Item -LiteralPath $inputPath -Force
            $bound = if ($inputPath -ceq $signature) { 4KB } else { $maximumBytes }
            if ($inputFile.PSIsContainer -or $inputFile.Length -le 0 -or $inputFile.Length -gt $bound) {
                throw "Ghostty release signature input violates its byte bound: $inputPath"
            }
        }
        $sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
        $repeatSha256 = (Get-FileHash -LiteralPath $repeatPath -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($sha256 -cne $repeatSha256) {
            throw "Ghostty release repeat download mismatch: $name"
        }

        $lines = [Collections.Generic.List[string]]::new()
        $capture = { param($Line, $IsError) if (-not $IsError) { $lines.Add($Line) } }.GetNewClosure()
        $exitCode = Invoke-RSStreamingProcess -FilePath $verifier -WorkingDirectory $download `
            -Arguments @('-V', '-H', '-Q', '-P', $key, '-m', $path, '-x', $signature) `
            -TimeoutMilliseconds 60000 -OutputLineCallback $capture
        if ($exitCode -ne 0 -or $lines.Count -ne 1 -or
            $lines[0] -cnotmatch ('^timestamp:[0-9]+\tfile:' + [regex]::Escape($name) + '\thashed$')) {
            throw "Ghostty release signature or signed filename verification failed: $name"
        }
        $hashes.Add($name, $sha256)
    }

    $entries = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
    foreach ($line in [IO.File]::ReadLines((Join-Path $download 'SHA256SUMS'), [Text.UTF8Encoding]::new($false, $true))) {
        if ($line -cnotmatch '^([0-9a-f]{64})  ([A-Za-z0-9._-]+)$' -or -not $entries.TryAdd($Matches[2], $Matches[1])) {
            throw 'Ghostty signed checksum manifest contains an invalid or duplicate entry.'
        }
    }

    $expected = @{
        $sourceName = [string]$Release.source.sha256
        $bundleName = [string]$Release.dependencyBundle.sha256
    }
    foreach ($name in $expected.Keys) {
        if (-not $entries.ContainsKey($name) -or $entries[$name] -cne $hashes[$name] -or $hashes[$name] -cne $expected[$name]) {
            throw "Ghostty signed checksum manifest or release record disagrees with archive $name."
        }
    }

    return [pscustomobject]@{
        ChecksumsSha256 = $hashes['SHA256SUMS']
        SourceArchive = Join-Path $download $sourceName
        DependencyArchive = Join-Path $download $bundleName
    }
}


function Set-RSGhosttyReleaseArchiveOverlay {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][object]$Release,
        [Parameter(Mandatory)][string]$SourceRoot
    )

    Import-Module (Join-Path $PSScriptRoot '..\Modules\Build\ProcessStreaming.psm1') -Scope Local -ErrorAction Stop
    Import-Module (Join-Path $PSScriptRoot 'TerminalEngineTextIdentity.psm1') -Scope Local -ErrorAction Stop
    $source = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $SourceRoot
    Assert-RSGhosttyReleaseMemberInventory -LiteralPath $source -ExpectedSha256 $Release.source.inventorySha256

    $patch = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot 'Tools\TerminalEngine\Patches' -Path $Release.overlay.path
    $patchIdentity = Get-RSTerminalLfTextIdentity -LiteralPath $patch
    if ($patchIdentity.Sha256 -cne [string]$Release.overlay.normalizedTextSha256) {
        throw 'Ghostty release overlay SHA-256 differs from the reviewed patch.'
    }

    $sourceParent = Split-Path -Parent $source
    $normalizedPatch = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' `
        -Path (Join-Path $sourceParent 'verified-overlay.lf.patch')
    $stream = [IO.File]::Open($normalizedPatch, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
        $stream.Write($patchIdentity.Utf8Bytes)
    }
    finally {
        $stream.Dispose()
    }

    $git = @(Get-Command git.exe -CommandType Application -ErrorAction Stop)[0].Source
    $isolatedGit = @{
        GIT_CEILING_DIRECTORIES = $sourceParent
        GIT_COMMON_DIR = $null
        GIT_CONFIG = $null
        GIT_CONFIG_COUNT = $null
        GIT_CONFIG_GLOBAL = 'NUL'
        GIT_CONFIG_NOSYSTEM = '1'
        GIT_CONFIG_PARAMETERS = $null
        GIT_DIR = $null
        GIT_INDEX_FILE = $null
        GIT_WORK_TREE = $null
    }
    $baseArguments = @('-c', 'core.longpaths=true', 'apply', '--no-index')
    foreach ($arguments in @(
        ($baseArguments + @('--check', $normalizedPatch)),
        ($baseArguments + $normalizedPatch)
    )) {
        $exitCode = Invoke-RSStreamingProcess -FilePath $git -WorkingDirectory $source -Arguments $arguments `
            -AdditionalEnvironment $isolatedGit -TimeoutMilliseconds 60000
        if ($exitCode -ne 0) {
            throw 'The verified Ghostty release overlay could not be applied to the pristine archive.'
        }
    }

    Assert-RSGhosttyReleaseMemberInventory -LiteralPath $source -ExpectedSha256 $Release.overlay.inventorySha256
}


function Get-RSGhosttyReleaseGitLines {
    param([string]$GitDirectory, [string[]]$Arguments)

    $git = @(Get-Command git.exe -CommandType Application -ErrorAction Stop)[0].Source
    $lines = [Collections.Generic.List[string]]::new()
    $capture = { param($Line, $IsError) if (-not $IsError) { $lines.Add($Line) } }.GetNewClosure()
    $exitCode = Invoke-RSStreamingProcess -FilePath $git -WorkingDirectory $GitDirectory `
        -Arguments (@("--git-dir=$GitDirectory") + $Arguments) -OutputLineCallback $capture `
        -StandardOutputEncoding ([Text.UTF8Encoding]::new($false, $true)) -TimeoutMilliseconds 60000
    if ($exitCode -ne 0) {
        throw 'The verified Ghostty release Git objects must be present in the supplied bare repository.'
    }
    return $lines.ToArray()
}

function Confirm-RSGhosttyReleaseGitMembers {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][object]$Release,
        [Parameter(Mandatory)][string]$UpstreamGitPath,
        [Parameter(Mandatory)][string]$SourceRoot
    )

    Import-Module (Join-Path $PSScriptRoot '..\Modules\Build\ProcessStreaming.psm1') -Scope Local -ErrorAction Stop
    $git = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $UpstreamGitPath
    $source = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $SourceRoot
    Assert-RSGhosttyReleaseMemberInventory -LiteralPath $source -ExpectedSha256 $Release.source.inventorySha256

    $tag = "refs/tags/$($Release.tag)"
    $identities = @(Get-RSGhosttyReleaseGitLines -GitDirectory $git -Arguments @(
        'rev-parse', "$tag^{tag}", "$tag^{commit}", "$tag^{tree}"
    ))
    if ($identities.Count -ne 3 -or $identities[0] -cne [string]$Release.upstreamTagObject -or
        $identities[1] -cne [string]$Release.upstreamCommit -or $identities[2] -cne [string]$Release.upstreamTree) {
        throw 'The Ghostty release tag, commit, or tree differs from the verified release record.'
    }

    $treeText = @(Get-RSGhosttyReleaseGitLines -GitDirectory $git -Arguments @(
        'ls-tree', '-r', '-z', $identities[2]
    )) -join "`n"
    $blobs = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
    foreach ($entry in $treeText.Split([char]0, [StringSplitOptions]::RemoveEmptyEntries)) {
        if ($entry -cnotmatch '^(?<mode>[0-7]{6}) (?:blob|commit) (?<oid>[0-9a-f]{40})\t(?<path>.+)$' -or
            -not $blobs.TryAdd($Matches.path, $Matches.oid)) {
            throw 'The Ghostty release Git tree contains an invalid or duplicate entry.'
        }
    }

    $matched = 0
    $buffer = [byte[]]::new(65536)
    foreach ($file in (Get-ChildItem -LiteralPath $source -File -Recurse -Force)) {
        $path = [IO.Path]::GetRelativePath($source, $file.FullName).Replace('\', '/')
        if ($path -ceq 'LIB_VERSION' -and -not $blobs.ContainsKey($path)) {
            continue
        }

        $expectedBlob = ''
        if (-not $blobs.Remove($path, [ref]$expectedBlob)) {
            throw "Ghostty release member has no matching Git path: $path"
        }
        $stream = [IO.File]::OpenRead($file.FullName)
        $hash = [Security.Cryptography.IncrementalHash]::CreateHash([Security.Cryptography.HashAlgorithmName]::SHA1)
        try {
            $length = $stream.Length.ToString([Globalization.CultureInfo]::InvariantCulture)
            $hash.AppendData([Text.Encoding]::ASCII.GetBytes("blob $length`0"))
            while (($read = $stream.Read($buffer, 0, $buffer.Length)) -ne 0) {
                $hash.AppendData($buffer, 0, $read)
            }
            $blob = [Convert]::ToHexString($hash.GetHashAndReset()).ToLowerInvariant()
            if ($blob -cne $expectedBlob) {
                throw "Ghostty release member differs from the reviewed Git blob: $path"
            }
        }
        finally {
            $hash.Dispose()
            $stream.Dispose()
        }
        ++$matched
    }

    $omittedPaths = [string[]]@($blobs.Keys)
    [Array]::Sort($omittedPaths, [StringComparer]::Ordinal)
    $omittedList = [Text.Encoding]::UTF8.GetBytes(($omittedPaths -join "`n") + "`n")
    $omittedSha256 = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($omittedList)).ToLowerInvariant()
    if ($matched -ne $Release.gitPruning.matchedFiles -or
        $omittedPaths.Count -ne $Release.gitPruning.omittedPaths -or
        $omittedSha256 -cne [string]$Release.gitPruning.omittedPathsSha256) {
        throw 'The Ghostty release archive Git pruning differs from the reviewed member projection.'
    }
}

Export-ModuleMember -Function @(
    'Confirm-RSGhosttyReleaseArchiveSignatures',
    'Confirm-RSGhosttyReleaseGitMembers',
    'Expand-RSGhosttyReleaseArchiveInputs',
    'Get-RSGhosttyReleaseMemberInventory', 'Set-RSGhosttyReleaseArchiveOverlay')
