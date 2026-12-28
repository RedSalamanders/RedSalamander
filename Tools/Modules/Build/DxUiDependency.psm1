Import-Module (Join-Path $PSScriptRoot 'DxUiPaths.psm1') -Scope Local -ErrorAction Stop
# Product policy around the canonical library's restore identity and imports.
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'ArtifactOperationLock.psm1') -Scope Local
Import-Module (Join-Path $PSScriptRoot 'MSBuildInvocation.psm1') -Scope Local
Import-Module (Join-Path $PSScriptRoot 'ProcessStreaming.psm1') -Scope Local

# The restore leaves out what the library keeps for its own development: retained measurements, specifications and the
# generated gallery sheets are most of its tracked files and none of its consumer interface. Omitted paths carry the
# skip-worktree bit, so `git status` stays clean and the clean-source check below still holds.
$script:RSDxUiSparseCheckoutPatterns = @('/*', '!/Measurements/', '!/docs/gallery/', '!/Specs/')
# What the restore and the build read from the checkout. A sparse checkout that lacks one of them has failed.
$script:RSDxUiRequiredSourcePaths = @('capabilities.json', 'vcpkg-install.ps1', 'vcpkg-tool.json', 'Tools/ConsumerBuild.psm1',
    'Build/DxUi.Consumer.props', 'Build/DxUi.Consumer.targets', 'src/DxUi.vcxproj', 'include')

function Get-RSDxUiPin {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$RepoRoot)
    $path = Join-Path $RepoRoot 'Dependencies/DxUi.lock.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $null }
    $pin = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
    # The revision the lock records is the one this product has adopted. Restore compares it with what the pinned source
    # reports (its capabilities.json, through the identity), so a pin that moves across a revision fails there.
    if ($pin.repository -cne 'https://github.com/RedSalamanders/DxUi' -or $pin.commit -cnotmatch '^[0-9a-f]{40}$' -or
        -not ($pin.apiRevision -is [int] -or $pin.apiRevision -is [long]) -or $pin.apiRevision -lt 1 -or
        @($pin.targets).Count -ne 1 -or $pin.targets[0] -cne 'DxUi') {
        throw 'DxUi.lock.json must name the canonical repository, exact commit, a positive integer API revision and single DxUi target.'
    }
    return $pin
}

function Get-RSDxUiRecordedApiRevision {
    # The API revision an identity records: a dictionary key in a fresh identity, a property in its JSON file. $null when absent.
    param([Parameter(Mandatory)][AllowNull()]$Identity)
    if ($null -eq $Identity) { return $null }
    if ($Identity -is [System.Collections.IDictionary]) { return $Identity['apiRevision'] }
    $property = $Identity.PSObject.Properties['apiRevision']
    if ($null -eq $property) { return $null }
    return $property.Value
}

function Assert-RSDxUiApiRevision {
    # A revision change is a consumer-facing change (the library's rule: a consumer built against the previous revision could
    # stop compiling, linking or behaving as before). The lock records the revision this product adopted; the pinned source
    # states the one it implements. They differ when a pin moved without the adaptation the revision's change note lists.
    param([Parameter(Mandatory)]$Pin, [Parameter(Mandatory)][AllowNull()]$Recorded, [Parameter(Mandatory)][string]$Context)
    if ($null -eq $Recorded -or $Recorded -ne $Pin.apiRevision) {
        $reported = if ($null -eq $Recorded) { 'no API revision' } else { "API revision $Recorded" }
        throw ("$Context reports $reported, but Dependencies/DxUi.lock.json records API revision $($Pin.apiRevision). " +
            'Read CHANGELOG.md and any pending Changes/ notes in the pinned DxUi library, adapt the product to them, then set apiRevision in the lock.')
    }
}

function Invoke-RSDxUiReadOnlyCapture {
    # Compatibility projection for existing DxUi source/metadata callers and tests.
    param(
        [Parameter(Mandatory)][string]$WorkingDirectory,
        [Parameter(Mandatory)][string]$FilePath,
        [Parameter(Mandatory)][string[]]$Arguments,
        [System.Text.Encoding]$StandardOutputEncoding
    )
    return Invoke-RSCapturedProcess -WorkingDirectory $WorkingDirectory -FilePath $FilePath -Arguments $Arguments -StandardOutputEncoding $StandardOutputEncoding
}

function Invoke-RSDxUiSourceGitCapture {
    param(
        [Parameter(Mandatory)][string]$WorkingDirectory,
        [Parameter(Mandatory)][string[]]$Arguments
    )
    $gitApplication = Get-Command git -CommandType Application -ErrorAction Stop | Select-Object -First 1
    $gitPath = [IO.Path]::GetFullPath([string]$gitApplication.Source)
    return Invoke-RSDxUiReadOnlyCapture -WorkingDirectory $WorkingDirectory -FilePath $gitPath -Arguments $Arguments -StandardOutputEncoding ([Text.UTF8Encoding]::new($false))
}

function Get-RSDxUiSourceIdentity {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$RepoRoot, [switch]$AllowMissing)
    $pin = Get-RSDxUiPin -RepoRoot $RepoRoot
    if ($null -eq $pin) { return $null }
    $source = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build/dependencies/DxUi' `
        -Path (Join-Path $RepoRoot ".build/dependencies/DxUi/source/$($pin.commit.Substring(0,16))")
    if (-not (Test-Path -LiteralPath $source)) {
        if ($AllowMissing) { return $null }
        throw 'The pinned DxUi source is missing. Run Tools/Restore-DxUi.ps1 for this profile.'
    }
    $headResult = Invoke-RSDxUiSourceGitCapture -WorkingDirectory $RepoRoot -Arguments @('-C', $source, 'rev-parse', 'HEAD')
    $head = ($headResult.StdOut -join "`n").Trim()
    if ($headResult.ExitCode -ne 0 -or $head -cne $pin.commit) { throw 'The restored DxUi checkout does not match the product pin.' }
    $statusResult = Invoke-RSDxUiSourceGitCapture -WorkingDirectory $RepoRoot `
        -Arguments @('-C', $source, '--no-optional-locks', 'status', '--porcelain', '--untracked-files=normal')
    if ($statusResult.ExitCode -ne 0 -or $statusResult.StdOut) { throw 'The restored DxUi source is dirty; build and test receipt reuse is forbidden.' }
    $treeResult = Invoke-RSDxUiSourceGitCapture -WorkingDirectory $RepoRoot -Arguments @('-C', $source, 'rev-parse', 'HEAD:include')
    $tree = ($treeResult.StdOut -join "`n").Trim()
    if ($treeResult.ExitCode -ne 0) { throw 'Cannot identify the pinned DxUi public headers.' }
    return [pscustomobject]@{ Pin=$pin; Source=$source; PublicHeadersGitTree=$tree; DisableStlAnnotations=$true }
}

function Get-RSDxUiOutputKey {
    param([Parameter(Mandatory)][string]$Fingerprint)
    # The directory is only a lookup key: the platform/profile identities and module sidecars keep the full
    # fingerprint. A 64-bit prefix stays collision-free and shortens the deep vcpkg build-tree paths.
    if ($Fingerprint -cnotmatch '^[0-9a-f]{64}$') { throw 'The DxUi build fingerprint must be a lowercase SHA-256 digest.' }
    return $Fingerprint.Substring(0,16)
}

function Assert-RSDxUiProducerPolicy {
    param([string]$RepoRoot, [string]$DxUiRoot, $BuildIdentity)
    $policy = Get-DxUiNativePolicyFields -RepoRoot $RepoRoot -DxUiRoot $DxUiRoot
    $recorded = $BuildIdentity.Identity.PSObject.Properties['producerNativeBuildPolicySha256']
    if ($null -eq $recorded -or $recorded.Value -cne $policy.producerNativeBuildPolicySha256) {
        throw 'Source DxUi provenance does not attest the current pinned producer policy.'
    }
}

function Invoke-RSDxUiRestoreProcess {
    param([string]$RepoRoot, [string]$FilePath, [string[]]$Arguments)
    $logs = Join-Path $RepoRoot '.build/logs'
    [void](New-Item -ItemType Directory -Path $logs -Force)
    $log = Join-Path $logs ('dxui-restore-' + [guid]::NewGuid().ToString('N') + '.log')
    $code = Invoke-RSStreamingProcess -FilePath $FilePath -Arguments $Arguments -WorkingDirectory $RepoRoot -LogPath $log `
        -OutputLineCallback { param($Line, $IsError) Write-Host $Line }
    if ($code -ne 0) { throw "DxUi restore failed ($code). See $log" }
}

function Install-RSDxUiPinnedSource {
    <# Stages and verifies the exact sparse checkout before publishing the canonical source directory. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][string]$Repository,
        [Parameter(Mandatory)][ValidatePattern('^[0-9a-f]{40}$')][string]$Commit,
        [Parameter(Mandatory)][string]$Source
    )
    $guard = '.build/dependencies/DxUi'
    $Source = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $guard -Path $Source
    $key = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($Source.ToUpperInvariant())))
    $mutex = [Threading.Mutex]::new($false, "Global\RedSalamander.DxUiSource.$key")
    $locked = $false
    try {
        try { $locked = $mutex.WaitOne([TimeSpan]::FromMinutes(15)) }
        catch [Threading.AbandonedMutexException] { $locked = $true }
        if (-not $locked) { throw "Timed out waiting for the pinned DxUi source at '$Source'." }
        if (Test-Path -LiteralPath $Source) { return }
        $parent = Split-Path -Parent $Source
        [void](Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $guard -Path $parent -CreateDirectory)
        $stage = Join-Path $parent ('~' + [guid]::NewGuid().ToString('N').Substring(0,12))
        [void](Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $guard -Path $stage)
        # New-Item without -Force claims a previously absent path before Git may write to it.
        [void](New-Item -ItemType Directory -Path $stage -ErrorAction Stop)
        try {
            # A consumer root can be deep enough that library paths, and Git's own template hooks, pass MAX_PATH. Two settings
            # serve two moments: the process-level -c covers `git init`, which copies the hooks before the new repository's
            # configuration exists, and clone's own -c stores the setting in that configuration for every later git command on
            # this checkout (the clean-source check). No user or global Git configuration changes.
            Invoke-RSDxUiRestoreProcess $RepoRoot 'git.exe' @('-c', 'core.longpaths=true', 'clone', '-c', 'core.longpaths=true', '--no-checkout', $Repository, $stage)
            Invoke-RSDxUiRestoreProcess $RepoRoot 'git.exe' (@('-C', $stage, 'sparse-checkout', 'set', '--no-cone') + $script:RSDxUiSparseCheckoutPatterns)
            Invoke-RSDxUiRestoreProcess $RepoRoot 'git.exe' @('-C', $stage, '-c', 'core.longpaths=true', 'checkout', '--detach', $Commit)
            $head = Invoke-RSDxUiSourceGitCapture -WorkingDirectory $RepoRoot -Arguments @('-C', $stage, 'rev-parse', 'HEAD')
            if ($head.ExitCode -ne 0 -or ($head.StdOut -join '').Trim() -cne $Commit) { throw 'The staged DxUi checkout does not match the product pin.' }
            # git checkout can name files it could not write and still exit 0; the status shows each as a deletion.
            $statusResult = Invoke-RSDxUiSourceGitCapture -WorkingDirectory $RepoRoot `
                -Arguments @('-C', $stage, '--no-optional-locks', 'status', '--porcelain', '--untracked-files=normal')
            $dirty = @($statusResult.StdOut)
            if ($statusResult.ExitCode -ne 0 -or $dirty.Count -gt 0) {
                throw "The DxUi checkout is incomplete: $($dirty.Count) path(s) were not written, such as '$($dirty | Select-Object -First 1)'."
            }
            foreach ($required in $script:RSDxUiRequiredSourcePaths) {
                if (-not (Test-Path -LiteralPath (Join-Path $stage $required))) {
                    throw "The sparse DxUi checkout lacks '$required'; its patterns must keep everything the restore and the build read."
                }
            }
            for ($attempt = 1; ; $attempt++) {
                [void](Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $guard -Path $stage)
                [void](Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $guard -Path $Source)
                try {
                    [IO.Directory]::Move($stage, $Source)
                    $stage = $null
                    break
                }
                catch [IO.IOException] {
                    if ($attempt -ge 10 -or ($_.Exception.GetBaseException().HResult -band 0xffff) -notin @(32, 33)) { throw }
                    Start-Sleep -Milliseconds 100
                }
            }
        }
        finally {
            if ($stage) {
                try {
                    $guarded = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $guard -Path $stage
                    if (Test-Path -LiteralPath $guarded) { Remove-Item -LiteralPath $guarded -Recurse -Force -ErrorAction Stop }
                }
                catch { Write-Warning "Could not remove the DxUi staging directory '$stage'. $($_.Exception.Message)" }
            }
        }
    }
    finally {
        if ($locked) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
}

function Get-RSDxUiConsumerCompilerHost {
    param([string]$RepoRoot, [string]$MSBuildPath, [string]$Platform, [string]$Configuration)
    # Restore cannot depend on BuildEvidence, which imports this module. Use its same first-party probe project.
    $capture = Invoke-RSDxUiReadOnlyCapture -WorkingDirectory $RepoRoot -FilePath $MSBuildPath `
        -Arguments @((Join-Path $RepoRoot 'RedSalamander/RedSalamander.vcxproj'), '/nologo',
            "/p:Configuration=$Configuration", "/p:Platform=$Platform", '-getProperty:PreferredToolArchitecture')
    if ($capture.ExitCode -ne 0) { throw ('Cannot evaluate the consumer compiler host before DxUi restore: ' + ((@($capture.StdOut) + @($capture.StdErr)) -join "`n")) }
    $compilerHost = ($capture.StdOut -join "`n").Trim()
    if ($compilerHost -notin @('x86','x64','arm64')) { throw "Unsupported consumer compiler host: $compilerHost" }
    return $compilerHost
}

function Get-RSDxUiUpdateNoticePresentation {
    [CmdletBinding()]
    param([AllowNull()][string]$Notice)

    if ([string]::IsNullOrWhiteSpace($Notice)) { return $null }

    # The pinned DxUi helper owns the read-only update decision. This consumer adapter
    # owns only the interactive severity presentation and product upgrade commands.
    $foregroundColor = if ($Notice -like 'DxUi main * has no successful completed validation;*') {
        [ConsoleColor]::Red
    } elseif ($Notice -like 'DxUi update available:*') {
        [ConsoleColor]::Yellow
    } else {
        [ConsoleColor]::DarkYellow
    }
    $displayNotice = if ($Notice -like 'DxUi update available:*') {
        $summary = $Notice -replace ' \. Update .* on a branch and run the product regressions\.$', ''
        "$summary.`nTo upgrade and run local validation: .\Tools\Update-DxUi.ps1`nTo upgrade only after equivalent product validation passed elsewhere: .\Tools\Update-DxUi.ps1 -UpdateOnly"
    }
    else {
        $Notice
    }
    return [pscustomobject]@{ Notice = $displayNotice; ForegroundColor = $foregroundColor }
}

function Restore-RSDxUiDependency {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][string]$MSBuildPath,
        [Parameter(Mandatory)][ValidateSet('x64','ARM64')][string]$Platform,
        [Parameter(Mandatory)][ValidateSet('Debug','Release','ASan Debug')][string]$Configuration,
        [switch]$CheckUpdates,
        [switch]$Rebuild,
        [string]$ProjectName,
        $SdkInput=$null
    )
    $ErrorActionPreference = 'Stop'
    $pin = Get-RSDxUiPin -RepoRoot $RepoRoot
    if ($null -eq $pin) { throw 'The product DxUi lock is missing.' }
    $scope = @{configuration=$Configuration;platform=$Platform;coordination='shared-dependency'}
    $lease = Enter-RSArtifactOperationLock -RepoRoot $RepoRoot -Operation 'Restore pinned DxUi' -Scope $scope
    try {
        if ($lease.WasAbandoned) {
            [void](Set-RSArtifactOperationContaminated -RepoRoot $RepoRoot -Scope $scope -AbandonedOwner $lease.AbandonedOwner `
                -Reason 'The previous DxUi restore owner exited while writing shared dependency inputs.')
        }
        $contamination = Read-RSArtifactOperationContamination -RepoRoot $RepoRoot -Scope $scope
        if ($null -ne $contamination -and -not (Test-RSArtifactOperationRepairAllowed -Contamination $contamination `
            -Rebuild:$Rebuild -ProjectName $ProjectName -Configuration $Configuration -Platform $Platform)) {
            throw "The shared dependency scope requires a full-solution build.ps1 -Rebuild for platform $Platform before restoring DxUi."
        }
        # The root build keeps the marker until its complete rebuild and receipt publication succeed.
        Assert-RSNoResidualArtifactToolProcesses -RepoRoot $RepoRoot -Scope $scope
        $dependency = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build/dependencies/DxUi' `
            -Path (Join-Path $RepoRoot '.build/dependencies/DxUi') -CreateDirectory
        $source = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build/dependencies/DxUi' `
            -Path (Get-DxUiSourcePath -DependencyRoot $dependency -Commit $pin.commit)
        if (-not (Test-Path -LiteralPath $source)) {
            Install-RSDxUiPinnedSource -RepoRoot $RepoRoot -Repository "$($pin.repository).git" -Commit $pin.commit -Source $source
        }
        if ($null -ne $SdkInput) {
            $sourceIdentity = Get-RSDxUiSourceIdentity -RepoRoot $RepoRoot
            # Keep the exact source's metadata/consumer validators; SDK mode avoids
            # its dependency restore and compilation, not source/API pin validation.
            if ($Configuration -cne 'Release' -or $SdkInput.Closed -or $SdkInput.Evidence.recipe -cne 'PinnedQualifiedReleaseSdkV2' -or
                $SdkInput.Descriptor.Value.sourceCommit -cne $pin.commit -or $SdkInput.Descriptor.Value.apiRevision -ne $pin.apiRevision -or
                $SdkInput.Evidence.publicHeadersGitTree -cne $sourceIdentity.PublicHeadersGitTree) {throw 'SDK reader does not match the unchanged pinned Release source/header identity.'}
            return
        }
        $disableStlAnnotations = $Configuration -ne 'ASan Debug'
        $profileSuffix = if ($disableStlAnnotations) { '' } else { '.asan' }
        Import-Module (Join-Path $source 'Tools/ConsumerBuild.psm1') -Scope Local
        $compilerHost = Get-RSDxUiConsumerCompilerHost -RepoRoot $RepoRoot -MSBuildPath $MSBuildPath -Platform $Platform -Configuration $Configuration
        $previousHost = $env:PreferredToolArchitecture
        try {
            # The pinned helper accepts the standard MSBuild environment property. Limit it to identity evaluation.
            $env:PreferredToolArchitecture = $compilerHost
            $identity = Get-DxUiConsumerBuildIdentity -DxUiRoot $source -MSBuildPath $MSBuildPath -Platform $Platform -DisableStlAnnotations:$disableStlAnnotations
        } finally { $env:PreferredToolArchitecture = $previousHost }
        # A changed compiler policy owns a separate writable archive output, even when the API/source pin stays unchanged.
        [xml]$msvcPolicy = Get-Content -Raw -LiteralPath (Join-Path $RepoRoot 'Directory.Build.props')
        $requiredTools = $msvcPolicy.SelectSingleNode('/Project/PropertyGroup/RequiredMsvcToolsVersion').InnerText
        if (-not ([string]$identity.Identity.vcToolsVersion).StartsWith($requiredTools + '.', [StringComparison]::Ordinal)) {
            throw "This product requires MSVC $requiredTools.x; selected $($identity.Identity.vcToolsVersion)."
        }
        $policyIdentity = [ordered]@{}
        if ($identity.Identity -is [Collections.IDictionary]) {
            foreach ($entry in $identity.Identity.GetEnumerator()) { $policyIdentity[$entry.Key] = $entry.Value }
        } else {
            foreach ($entry in $identity.Identity.PSObject.Properties) { $policyIdentity[$entry.Name] = $entry.Value }
        }
        $policyIdentity['releaseOptimizationPolicy'] = 'Gy-REF-GL-LTCG-full-v1'
        foreach ($field in (Get-DxUiNativePolicyFields -RepoRoot $RepoRoot -DxUiRoot $source).GetEnumerator()) {
            $policyIdentity[$field.Key] = $field.Value
        }
        $policyHasher = [Security.Cryptography.SHA256]::Create()
        try { $policyFingerprint = ([BitConverter]::ToString($policyHasher.ComputeHash([Text.Encoding]::UTF8.GetBytes(($policyIdentity | ConvertTo-Json -Depth 8 -Compress))))).Replace('-','').ToLowerInvariant() }
        finally { $policyHasher.Dispose() }
        $identity = [pscustomobject]@{ Fingerprint=$policyFingerprint; Identity=$policyIdentity }
        # Before the library's own dependency restore: a pin that crossed an API revision is adopted deliberately.
        Assert-RSDxUiApiRevision -Pin $pin -Recorded (Get-RSDxUiRecordedApiRevision $identity.Identity) -Context 'The pinned DxUi source'
        $output = Initialize-DxUiOutputRoot -DependencyRoot $dependency -BuildIdentity $identity
        $pwshExe = (Get-Process -Id $PID).Path
        if ([string]::IsNullOrWhiteSpace($pwshExe) -or -not (Test-Path -LiteralPath $pwshExe -PathType Leaf)) { $pwshExe = 'pwsh.exe' }
        # The pinned installer clones vcpkg with --filter=blob:none unless its output root already holds a clean checkout
        # at the commit its vcpkg-tool.json names. vcpkg cannot read that partial clone: it extracts versioned ports with
        # Git in an environment holding only GIT_INDEX_FILE, which resolves no host ("Could not resolve host"). Prepare
        # the complete checkout first. The compatibility helper calls Git directly, so it runs in the
        # same contained, logged child process as the pinned installer rather than in this module.
        $quote = { param([string]$Value) "'" + $Value.Replace("'", "''") + "'" }
        $checkout = 'Import-Module -Name {0} -ErrorAction Stop; Initialize-VcpkgToolCheckout -ToolIdentityPath {1} -ToolRoot {2}' -f `
            (& $quote (Join-Path $PSScriptRoot 'VcpkgToolCheckout.psm1')), (& $quote (Join-Path $source 'vcpkg-tool.json')),
            (& $quote (Join-Path $output 'vcpkg-tool'))
        Invoke-RSDxUiRestoreProcess $RepoRoot $pwshExe @('-NoProfile','-ExecutionPolicy','Bypass','-Command',$checkout)
        Invoke-RSDxUiRestoreProcess $RepoRoot $pwshExe @('-NoProfile','-ExecutionPolicy','Bypass','-File',
            (Join-Path $source 'vcpkg-install.ps1'),'-Platform',$Platform,'-OutputRoot',$output)
        $values = [ordered]@{
            DxUiRoot=$source; DxUiConsumerOutputRoot=$output; DxUiConsumerLockFile=(Join-Path $RepoRoot 'Dependencies/DxUi.lock.json');
            DxUiDisableStlAnnotations=$disableStlAnnotations.ToString().ToLowerInvariant(); DxUiConsumerToolset=$identity.Identity.toolset;
            DxUiConsumerVCToolsVersion=$identity.Identity.vcToolsVersion; DxUiConsumerSdkVersion=$identity.Identity.windowsSdkVersion;
            DxUiConsumerPreferredToolArchitecture=$identity.Identity.preferredToolArchitecture
        }
        $properties = foreach ($name in $values.Keys) { '<' + $name + '>' + [Security.SecurityElement]::Escape($values[$name]) + '</' + $name + '>' }
        $props = '<Project><PropertyGroup>' + ($properties -join '') + '</PropertyGroup></Project>'
        foreach ($record in @(@{path="DxUi.resolved.$Platform$profileSuffix.props";text=$props},
            @{path="DxUi.identity.$Platform$profileSuffix.json";text=($identity | ConvertTo-Json -Depth 9)})) {
            $path = Join-Path $dependency $record.path
            if (-not (Test-Path -LiteralPath $path) -or [IO.File]::ReadAllText($path) -cne $record.text) {
                [IO.File]::WriteAllText($path,$record.text,[Text.UTF8Encoding]::new($false))
            }
        }
        if ($CheckUpdates) {
            Import-Module (Join-Path $source 'Tools/ConsumerUpdate.psm1') -Scope Local
            # Consume the pinned helper's information record and re-render only its display.
            # This preserves the pin's network/authentication and update-selection behavior.
            foreach ($record in @(Show-DxUiUpdateNotice -LockFile $values.DxUiConsumerLockFile 6>&1)) {
                $notice = if ($record -is [Management.Automation.InformationRecord]) { [string]$record.MessageData } else { [string]$record }
                $presentation = Get-RSDxUiUpdateNoticePresentation -Notice $notice
                if ($presentation) {
                    Write-Host $presentation.Notice -ForegroundColor $presentation.ForegroundColor
                }
            }
        }
        Write-Host "DxUi restored at $($pin.commit) for $Platform; output identity $($identity.Fingerprint)."
    } finally { Exit-RSArtifactOperationLock -Lock $lease }
}

function Write-RSDxUiModuleProvenance {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][string]$ArtifactManifestDir,
        [Parameter(Mandatory)][ValidateSet('x64','ARM64')][string]$Platform,
        [Parameter(Mandatory)][ValidateSet('Debug','Release','ASan Debug')][string]$Configuration,
        $SdkInput=$null
    )
    $source = Get-RSDxUiSourceIdentity -RepoRoot $RepoRoot
    if ($null -eq $source) { return }
    $dependency = Join-Path $RepoRoot '.build/dependencies/DxUi'
    if ($null -ne $SdkInput) {
        if ($SdkInput.Closed -or $Configuration -cne 'Release' -or $SdkInput.Evidence.recipe -cne 'PinnedQualifiedReleaseSdkV2') {throw 'SDK provenance requires its active qualified Release reader.'}
        $identity = @{Fingerprint=$SdkInput.Evidence.inputKey;Identity=$SdkInput.Evidence.identity}
        $archive = Join-Path $SdkInput.SdkRoot "lib/$Platform/Release/DxUi.lib"
    } else {
        $disableStlAnnotations = $Configuration -ne 'ASan Debug'
        $profileSuffix = if ($disableStlAnnotations) { '' } else { '.asan' }
        $identity = Get-Content -LiteralPath (Join-Path $dependency "DxUi.identity.$Platform$profileSuffix.json") -Raw | ConvertFrom-Json
        if ($identity.Identity.commit -cne $source.Pin.commit -or $identity.Identity.platform -cne $Platform -or
            $identity.Identity.disableStlAnnotations -isnot [bool] -or $identity.Identity.disableStlAnnotations -ne $disableStlAnnotations) {
            throw 'The resolved DxUi build identity is stale or uses incompatible STL annotations.'
        }
        Assert-RSDxUiApiRevision -Pin $source.Pin -Recorded (Get-RSDxUiRecordedApiRevision $identity.Identity) -Context 'The resolved DxUi build identity'
        Assert-RSDxUiProducerPolicy -RepoRoot $RepoRoot -DxUiRoot $source.Source -BuildIdentity $identity
        $archive = Join-Path $dependency "$(Get-RSDxUiOutputKey -Fingerprint $identity.Fingerprint)/$Platform/$Configuration/DxUi.lib"
    }
    foreach ($manifest in Get-ChildItem -LiteralPath $ArtifactManifestDir -Filter '*.manifest' -File) {
        $lines = Get-Content -LiteralPath $manifest.FullName
        $linkLine = @($lines | Where-Object { $_.StartsWith('dxui_link_tlog=') })
        if ($linkLine.Count -eq 0) { continue }
        $targetLine = @($lines | Where-Object { $_.StartsWith('target=') })
        if ($linkLine.Count -ne 1 -or $targetLine.Count -ne 1) { throw 'Ambiguous DxUi build artifact manifest.' }
        $target = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot ".build/$Platform/$Configuration" -Path $targetLine[0].Substring(7)
        $tlog = $linkLine[0].Substring(15)
        $link = [IO.File]::ReadAllText($tlog)
        if ($link.IndexOf($archive.Replace('/','\'),[StringComparison]::OrdinalIgnoreCase) -lt 0) { throw "The module did not link the current pinned DxUi archive: $target" }
        if ($link -match '(?i)Common[\\/]DxUi[\\/]' -or $link -match '(?i)[" ]DxUi\.lib[" ]') {
            throw "The module contains a legacy or ambiguous DxUi linker input: $target"
        }
        $record = [ordered]@{
            repository=$source.Pin.repository; commit=$source.Pin.commit; apiRevision=$source.Pin.apiRevision;
            platform=$Platform; configuration=$Configuration; publicHeadersGitTree=$source.PublicHeadersGitTree;
            buildIdentity=$identity; archiveSha256=(Get-FileHash -LiteralPath $archive).Hash;
            module=[IO.Path]::GetFileName($target); moduleSha256=(Get-FileHash -LiteralPath $target).Hash;
            linkCommandSha256=(Get-FileHash -LiteralPath $tlog).Hash
        }
        $record.dependencyRecipe = if ($null -ne $SdkInput) {$SdkInput.Evidence} else {@{recipe='PinnedSource'}}
        $path = $target + '.DxUi.json'
        $json = $record | ConvertTo-Json -Depth 7
        if (-not (Test-Path -LiteralPath $path) -or [IO.File]::ReadAllText($path) -cne $json) { [IO.File]::WriteAllText($path,$json,[Text.UTF8Encoding]::new($false)) }
    }
}

function Write-RSDxUiSdkBuildRecord {
    # Application-specific binding to RedSalamander's governed build receipt. SDK
    # authentication and compiler/ABI checks stay owned by the pinned shared engine.
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$RepoRoot,[Parameter(Mandatory)][string]$BuildOutputDir,
        [Parameter(Mandatory)]$SdkInput,[Parameter(Mandatory)][string]$MSBuildPath,[Parameter(Mandatory)][string]$Platform)
    if ($SdkInput.Closed -or $SdkInput.Evidence.recipe -cne 'PinnedQualifiedReleaseSdkV2') {throw 'An active qualified SDK reader is required for the build record.'}
    $path=Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot ".build/$Platform/Release" -Path (Join-Path $BuildOutputDir 'DxUi.sdk-input.json')
    $record=[ordered]@{schemaVersion=1;role='PinnedQualifiedSdkBuildInput';platform=$Platform;configuration='Release';
        sourceCommit=$SdkInput.Descriptor.Value.sourceCommit;apiRevision=$SdkInput.Descriptor.Value.apiRevision;
        inputKey=$SdkInput.Evidence.inputKey;manifestSha256=$SdkInput.Evidence.manifestSha256;
        descriptorPath=$SdkInput.Descriptor.Path;descriptorSha256=$SdkInput.Descriptor.Hash.ToLowerInvariant();sdkRoot=$SdkInput.SdkRoot;
        msbuildPath=[IO.Path]::GetFullPath($MSBuildPath);msbuildSha256=(Get-FileHash -LiteralPath $MSBuildPath).Hash.ToLowerInvariant();
        archiveSha256=$SdkInput.Evidence.archiveSha256;librarySha256=(Get-FileHash -LiteralPath (Join-Path $SdkInput.SdkRoot "lib/$Platform/Release/DxUi.lib")).Hash.ToLowerInvariant();
        toolchainReference=$SdkInput.Evidence.toolchainReference}
    $json=$record|ConvertTo-Json -Depth 8
    if(-not(Test-Json -Json $json -SchemaFile (Join-Path $RepoRoot 'Specs/Build/Build_DxUiSdkInput.schema.json'))){throw 'Invalid qualified SDK build input record.'}
    [IO.File]::WriteAllText($path,$json,[Text.UTF8Encoding]::new($false))
    return $path
}

function Open-RSDxUiSdkArtifactInput {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$RepoRoot,[Parameter(Mandatory)]$Receipt)
    $recipes=@($Receipt.build_arguments | Where-Object {$_ -clike 'dxui-recipe=*'})
    if($recipes.Count -eq 0){
        $sdkArguments=@($Receipt.build_arguments|Where-Object {$_ -clike 'dxui-sdk-*'})
        $sdkRecords=@($Receipt.outputs|Where-Object {[IO.Path]::GetFileName(([string]$_.relative_path).Replace('/','\')) -ieq 'DxUi.sdk-input.json'})
        $profileRecord=$null
        if($Receipt.platform -cin @('x64','ARM64') -and $Receipt.configuration -cin @('Debug','Release','ASan Debug')){
            $profileRecord=Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot ".build/$($Receipt.platform)/$($Receipt.configuration)" -Path (Join-Path $RepoRoot ".build/$($Receipt.platform)/$($Receipt.configuration)/DxUi.sdk-input.json")
        }
        if($sdkArguments.Count -or $sdkRecords.Count -or ($profileRecord -and (Test-Path -LiteralPath $profileRecord))){throw 'SDK input metadata cannot downgrade to an unspecified Source recipe.'}
        return $null
    }
    if($recipes.Count -ne 1 -or $recipes[0] -cne 'dxui-recipe=PinnedQualifiedReleaseSdkV2' -or $Receipt.configuration -cne 'Release' -or $Receipt.platform -cnotin @('x64','ARM64')){throw 'Unknown or unsupported DxUi artifact recipe.'}
    $prefix=".build/$($Receipt.platform)/Release/"
    $relative=$prefix+'DxUi.sdk-input.json'
    $expected=@($Receipt.outputs|Where-Object {$_.relative_path -ceq $relative})
    $toolExpected=@($Receipt.outputs|Where-Object {$_.relative_path -ceq ($prefix+'toolchain-identity.json')})
    if($expected.Count -ne 1 -or $toolExpected.Count -ne 1){throw 'SDK artifacts require their receipt-bound input and toolchain records.'}
    $path=Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $prefix.TrimEnd('/') -Path (Join-Path $RepoRoot $relative)
    $toolPath=Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot $prefix.TrimEnd('/') -Path (Join-Path $RepoRoot ($prefix+'toolchain-identity.json'))
    if((Get-FileHash -LiteralPath $path).Hash -ine $expected[0].sha256 -or (Get-FileHash -LiteralPath $toolPath).Hash -ine $toolExpected[0].sha256){throw 'SDK artifact binding or toolchain record changed after compilation.'}
    $json=[IO.File]::ReadAllText($path)
    if(-not(Test-Json -Json $json -SchemaFile (Join-Path $RepoRoot 'Specs/Build/Build_DxUiSdkInput.schema.json'))){throw 'SDK build input record violates its strict schema.'}
    $record=$json|ConvertFrom-Json
    $pin=Get-RSDxUiPin $RepoRoot
    if($record.platform -cne $Receipt.platform -or $record.sourceCommit -cne $pin.commit -or $record.apiRevision -ne $pin.apiRevision){throw 'SDK build record differs from the product pin or native profile.'}
    foreach($argument in @("dxui-sdk-input-key=$($record.inputKey)","dxui-sdk-manifest=$($record.manifestSha256)","dxui-sdk-descriptor-sha256=$($record.descriptorSha256)")){
        if(@($Receipt.build_arguments|Where-Object {$_ -ceq $argument}).Count -ne 1){throw 'SDK build arguments and independently bound record disagree.'}
    }
    $descriptor=Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $record.descriptorPath
    if((Get-FileHash -LiteralPath $descriptor).Hash -ine $record.descriptorSha256){throw 'The independent SDK descriptor changed after compilation.'}
    if([IO.Path]::GetFileName($record.msbuildPath) -ine 'MSBuild.exe'){throw 'The SDK record cannot select another executable.'}
    # This SDK policy is deliberately narrower than general build discovery: use
    # the registered selected VS instance's native MSBuild (or CI workflow-selected
    # MSBUILD_EXE_PATH on GitHub Actions), never a record-supplied executable.
    $selected = Get-RSWorkflowSelectedMSBuild
    $msbuild = if ($null -ne $selected) { $selected.Path } else { $null }
    if (-not $msbuild) {
        Import-Module (Join-Path $PSScriptRoot 'VcpkgInstallSafety.psm1') -Scope Local
        $installation = Get-RSVcpkgVisualStudioInstallation
        $msbuild = Find-RSHostOrderedMSBuildInInstallation -InstallationPath $installation
    }
    if (-not $msbuild -or -not (Test-Path -LiteralPath $msbuild -PathType Leaf)) {
        throw 'Cannot locate a native MSBuild executable in the selected Visual Studio installation.'
    }
    $tool=Get-Content -LiteralPath $toolPath -Raw|ConvertFrom-Json
    if(-not [string]::Equals([IO.Path]::GetFullPath($msbuild),[IO.Path]::GetFullPath($record.msbuildPath),[StringComparison]::OrdinalIgnoreCase) -or
        (Get-FileHash -LiteralPath $msbuild).Hash -ine $record.msbuildSha256 -or $tool.msbuild.sha256 -ine $record.msbuildSha256){throw 'The SDK artifact requires its unchanged independently selected native MSBuild.'}
    $module=Import-Module (Join-Path $RepoRoot '.ci-engine/Tools/Modules/Ci.SdkConsumer.psm1') -PassThru
    $reader=$null
    try {
        $reader=& $module {param($r,$d,$p,$m) Open-CiApplicationSdkInput -ProjectRoot $r -Descriptor $d -Platform $p -Configuration Release -MSBuildPath $m} $RepoRoot $descriptor $Receipt.platform $msbuild
        if($null -eq $reader -or $reader.Evidence.recipe -cne 'PinnedQualifiedReleaseSdkV2' -or $reader.Evidence.inputKey -cne $record.inputKey -or
            $reader.Evidence.manifestSha256 -cne $record.manifestSha256 -or $reader.Evidence.archiveSha256 -cne $record.archiveSha256 -or
            $reader.Evidence.toolchainReference -cne $record.toolchainReference -or
            -not [string]::Equals([IO.Path]::GetFullPath($reader.SdkRoot),[IO.Path]::GetFullPath($record.sdkRoot),[StringComparison]::OrdinalIgnoreCase) -or
            (Get-FileHash -LiteralPath (Join-Path $reader.SdkRoot "lib/$($Receipt.platform)/Release/DxUi.lib")).Hash -ine $record.librarySha256){throw 'The reopened SDK no longer matches the exact compiled artifact recipe.'}
        return [pscustomobject]@{Module=$module;Reader=$reader}
    } catch {
        $primary=$_
        if($null -ne $reader -and -not $reader.Closed){try{& $module {param($r) Close-CiPinnedSdkInput $r} $reader}catch{Write-Warning ('SDK close also failed: '+$_.Exception.Message)}}
        throw $primary
    }
}

function Close-RSDxUiSdkArtifactInput {
    [CmdletBinding()]
    param([AllowNull()]$Context)
    if($null -ne $Context -and -not $Context.Reader.Closed){& $Context.Module {param($r) Close-CiPinnedSdkInput $r} $Context.Reader}
}

function Copy-RSDxUiSourcePackageNotices {
    param([string]$RepoRoot, [string]$PackageRoot, $BuildRecord)
    $source = Get-RSDxUiSourceIdentity -RepoRoot $RepoRoot
    $identity = $BuildRecord.buildIdentity
    Assert-RSDxUiProducerPolicy -RepoRoot $RepoRoot -DxUiRoot $source.Source -BuildIdentity $identity
    if ($BuildRecord.platform -cnotin @('x64','ARM64')) { throw 'Source DxUi provenance does not identify a supported package platform.' }
    # A later restore can change resolved props for the platform. Read the
    # archive output this package's modules actually linked.
    $outputKey = Get-RSDxUiOutputKey -Fingerprint $identity.Fingerprint
    $output = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build/dependencies/DxUi' `
        -Path (Join-Path $RepoRoot ".build/dependencies/DxUi/$outputKey")
    Assert-DxUiOutputIdentity -OutputRoot $output -BuildIdentity $identity
    $triplet = $BuildRecord.platform.ToLowerInvariant() + '-windows'
    $installed = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build/dependencies/DxUi' `
        -Path (Join-Path $output "vcpkg_installed/$($BuildRecord.platform)/$triplet")
    $destination = Join-Path $PackageRoot 'Dependencies/DxUiSource'

    # Use the same offline notice projection, exact component set and restored WIL
    # copyright as the pinned producer's SDK package.
    Import-Module (Join-Path $source.Source 'Tools/SdkNotices.psm1') -Scope Local -ErrorAction Stop
    Copy-DxUiSdkNotices -Root $source.Source -InstalledRoot $installed -Stage $destination -SourceCommit $source.Pin.commit
    foreach ($notice in (Assert-DxUiSdkNotices -Root $source.Source -InstalledRoot $installed -Stage $destination -SourceCommit $source.Pin.commit)) {
        [pscustomobject]@{ path = 'Dependencies/DxUiSource/' + $notice.path; sha256 = $notice.sha256 }
    }
}

function Copy-RSDxUiPackageProvenance {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$RepoRoot, [Parameter(Mandatory)][string]$BuildOutputDir,
        [Parameter(Mandatory)][string]$PackageRoot)
    $pin = Get-RSDxUiPin -RepoRoot $RepoRoot
    if ($null -eq $pin) { return }
    # The packaging caller owns its guarded staging directory and the artifact lease.
    # Enumerate attested source sidecars, then copy only those whose module is shipped.
    $sdkContext=$null
    $sdkPackageFailure=$null
    $sdkModules=0
    $sourceBuildRecord=$null
    try {
    if(Test-Path -LiteralPath (Join-Path $BuildOutputDir 'DxUi.sdk-input.json')){
        Import-Module (Join-Path $PSScriptRoot 'BuildEvidence.psm1') -Scope Local
        $receipt=Read-RSBuildReceipt -BuildOutputDir $BuildOutputDir -SchemaPath (Join-Path $RepoRoot 'Specs/Build/BuildReceipt.schema.json')
        $source=Get-RSBuildSourceSnapshot -RepoRoot $RepoRoot
        if($null -eq $receipt -or $receipt.source_snapshot_id -cne $source.SnapshotId -or $receipt.git_head -cne $source.GitHead){throw 'SDK package requires its current receipt-bound source.'}
        $null=Get-RSVerifiedBuildReceiptArtifacts -Receipt $receipt -RepoRoot $RepoRoot -BuildOutputDir $BuildOutputDir
        $sdkContext=Open-RSDxUiSdkArtifactInput -RepoRoot $RepoRoot -Receipt $receipt
        if($null -eq $sdkContext){throw 'An SDK input record cannot be packaged as a Source recipe.'}
    }
    foreach ($sidecar in Get-ChildItem -LiteralPath $BuildOutputDir -Recurse -File -Filter '*.DxUi.json') {
        $rootPath = [IO.Path]::GetFullPath($BuildOutputDir).TrimEnd('\','/')
        $relative = $sidecar.FullName.Substring($rootPath.Length + 1)
        $moduleRelative = $relative.Substring(0,$relative.Length - '.DxUi.json'.Length)
        $modulePath = Join-Path $PackageRoot $moduleRelative
        if (-not (Test-Path -LiteralPath $modulePath -PathType Leaf)) { continue }
        $record = Get-Content -LiteralPath $sidecar.FullName -Raw | ConvertFrom-Json
        $recipeProperty=$record.PSObject.Properties['dependencyRecipe']
        $recipe=if($null -eq $recipeProperty){'PinnedSource'}else{[string]$recipeProperty.Value.recipe}
        if($recipe -cnotin @('PinnedSource','PinnedQualifiedReleaseSdkV2')){throw 'The shipped module uses an unknown dependency recipe.'}
        if($recipe -ceq 'PinnedQualifiedReleaseSdkV2'){
            if($null -eq $sdkContext -or $record.dependencyRecipe.inputKey -cne $sdkContext.Reader.Evidence.inputKey -or
                $record.dependencyRecipe.manifestSha256 -cne $sdkContext.Reader.Evidence.manifestSha256 -or
                $record.dependencyRecipe.archiveSha256 -cne $sdkContext.Reader.Evidence.archiveSha256){throw 'The shipped SDK module differs from the reopened original input.'}
            $sdkModules++
        }elseif($null -ne $sdkContext){throw 'A qualified SDK package contains mixed dependency recipes.'}
        if ($record.commit -cne $pin.commit -or $record.repository -cne $pin.repository -or
            $record.module -cne [IO.Path]::GetFileName($moduleRelative) -or
            $record.moduleSha256 -ine (Get-FileHash -LiteralPath $modulePath -Algorithm SHA256).Hash) {
            throw "Shipped DxUi module does not match the exact pinned build provenance: $moduleRelative"
        }
        if ($recipe -ceq 'PinnedSource') {
            if ($null -ne $sourceBuildRecord -and ($record.buildIdentity.Fingerprint -cne $sourceBuildRecord.buildIdentity.Fingerprint -or
                $record.platform -cne $sourceBuildRecord.platform)) { throw 'A source package contains mixed DxUi build identities.' }
            $sourceBuildRecord = $record
        }
        Copy-Item -LiteralPath $sidecar.FullName -Destination (Join-Path $PackageRoot $relative) -Force
    }
    if($null -ne $sdkContext){
        if($sdkModules -eq 0){throw 'An SDK package has no shipped SDK-linked module provenance.'}
        $licenses=Join-Path $sdkContext.Reader.SdkRoot 'licenses'
        if(-not(Test-Path -LiteralPath $licenses -PathType Container)){throw 'The qualified SDK license closure is missing.'}
        $destination=Join-Path $PackageRoot 'Dependencies/DxUiSdk'
        [void][IO.Directory]::CreateDirectory($destination)
        Copy-Item -LiteralPath $licenses -Destination $destination -Recurse
    }else{
        if ($null -eq $sourceBuildRecord) { throw 'A source package has no shipped DxUi-linked module provenance.' }
        Copy-RSDxUiSourcePackageNotices -RepoRoot $RepoRoot -PackageRoot $PackageRoot -BuildRecord $sourceBuildRecord
    }
    }catch{$sdkPackageFailure=$_;throw}
    finally{
        try{Close-RSDxUiSdkArtifactInput $sdkContext}
        catch{if($null -eq $sdkPackageFailure){throw}else{Write-Warning ('SDK package close also failed: '+$_.Exception.Message)}}
    }
}

Export-ModuleMember -Function Get-RSDxUiPin, Get-RSDxUiSourceIdentity, Restore-RSDxUiDependency, Write-RSDxUiModuleProvenance, Copy-RSDxUiPackageProvenance, Write-RSDxUiSdkBuildRecord, Open-RSDxUiSdkArtifactInput, Close-RSDxUiSdkArtifactInput
