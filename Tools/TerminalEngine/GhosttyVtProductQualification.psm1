Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Invoke-RSTerminalVtCorpusProcess {
    param([string]$BuildOutput, [string]$Scratch, [string]$Lane, [hashtable]$Environment)

    $runId = [DateTime]::UtcNow.ToString('yyyyMMdd_HHmmss') + '_' + $Lane
    $Environment.RS_VT_RUN_ID = $runId
    $evidence = Join-Path $Scratch $runId
    $stdout = Join-Path $Scratch "$Lane.stdout.log"
    $stderr = Join-Path $Scratch "$Lane.stderr.log"
    $exitCode = Invoke-RSStreamingProcess -FilePath (Join-Path $BuildOutput 'PluginContractTests.exe') `
        -WorkingDirectory $BuildOutput -Arguments @('--terminal-vt-upgrade-corpus', $evidence) `
        -AdditionalEnvironment $Environment -LogPath $stdout -ErrorLogPath $stderr -TimeoutMilliseconds 180000
    [pscustomobject]@{ RunId = $runId; ExitCode = $exitCode; Evidence = $evidence; Stdout = $stdout; Stderr = $stderr }
}

function Get-RSTerminalVtProductBuild {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][ValidateSet('x64', 'ARM64')][string]$Platform
    )

    Import-Module (Join-Path $PSScriptRoot '../Modules/Build/BuildEvidence.psm1') -Scope Local
    $root = [IO.Path]::GetFullPath($RepoRoot)
    $out = Join-Path $root ".build/$Platform/Release"
    $receipt = Read-RSBuildReceipt -BuildOutputDir $out -SchemaPath (Join-Path $root 'Specs/Build/BuildReceipt.schema.json')
    $snapshot = Get-RSBuildSourceSnapshot -RepoRoot $root
    $projects = @('Plugins/Terminal/Terminal.vcxproj', 'Tests/PluginContractTests/PluginContractTests.vcxproj')
    $required = @('PluginContractTests.exe', 'Plugins/Terminal.dll', 'Plugins/TerminalRuntime/ghostty-vt.dll',
        'Plugins/TerminalRuntime/terminal-runtime-identity.json') | ForEach-Object { ".build/$Platform/Release/$_" }
    if ($null -eq $receipt -or -not $receipt.tests_enabled -or
        -not (Test-RSBuildReceiptForArtifactUse -Receipt $receipt -SourceSnapshot $snapshot -RepoRoot $root `
            -Platform $Platform -Configuration Release -RequiredRelativePath $required -RequiredProjectSelection $projects)) {
        throw 'The VT corpus requires the exact source-bound test-enabled Release Terminal and PluginContractTests build.'
    }

    $branch = (git -C $root rev-parse --abbrev-ref HEAD).Trim()
    if ($LASTEXITCODE -ne 0) { throw 'Unable to identify the corpus checkout branch.' }
    [pscustomobject]@{ BuildOutput = $out; Receipt = $receipt; Branch = $branch }
}

function Invoke-RSTerminalVtProductCorpus {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][string]$ArchiveRepoRoot,
        [Parameter(Mandatory)][ValidateSet('x64', 'ARM64')][string]$Platform,
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9][a-z0-9-]{0,40}$')][string]$Lane,
        [Parameter(Mandatory)][string]$TestRoot,
        [pscustomobject]$RetainedBuild
    )

    Import-Module (Join-Path $PSScriptRoot '../Modules/Build/ArtifactOperationLock.psm1') -Scope Local
    Import-Module (Join-Path $PSScriptRoot '../Modules/Build/ProcessStreaming.psm1') -Scope Local
    Import-Module (Join-Path $PSScriptRoot '../Modules/Testing/TestSandbox.psm1') -Scope Local
    Import-Module (Join-Path $PSScriptRoot '../TerminalEvidence.psm1') -Scope Local

    $root = [IO.Path]::GetFullPath($RepoRoot)
    if ($RetainedBuild) {
        Import-Module (Join-Path $PSScriptRoot '../Modules/Build/BuildEvidence.psm1') -Scope Local
        $out = Resolve-RSGuardedRepositoryPath -RepoRoot $root -GuardedRelativeRoot '.build' -Path $RetainedBuild.BuildOutput
        $receipt = Read-RSBuildReceipt -BuildOutputDir $out -SchemaPath (Join-Path $root 'Specs/Build/BuildReceipt.schema.json')
        if ($null -eq $receipt -or $receipt.receipt_id -cne $RetainedBuild.Receipt.receipt_id -or
            $receipt.platform -cne $Platform -or $receipt.configuration -cne 'Release' -or
            -not $receipt.tests_enabled -or $receipt.exit_code -ne 0) {
            throw "$Lane requires the previously verified Release receipt."
        }
        $prefix = ".build/$Platform/Release/"
        $retainedPrefix = $out.TrimEnd([IO.Path]::DirectorySeparatorChar) + [IO.Path]::DirectorySeparatorChar
        foreach ($artifact in $receipt.outputs) {
            $relative = [string]$artifact.relative_path
            if (-not $relative.StartsWith($prefix, [StringComparison]::Ordinal)) {
                throw "$Lane has a receipt output outside the verified Release profile: $relative"
            }
            $path = Resolve-RSGuardedRepositoryPath -RepoRoot $root -GuardedRelativeRoot '.build' -Path (Join-Path $out $relative.Substring($prefix.Length))
            if (-not $path.StartsWith($retainedPrefix, [StringComparison]::OrdinalIgnoreCase) -or
                -not (Test-Path -LiteralPath $path -PathType Leaf) -or
                (Get-Item -LiteralPath $path).Length -ne $artifact.size_bytes -or
                (Get-FileHash -LiteralPath $path).Hash.ToLowerInvariant() -cne $artifact.sha256) {
                throw "$Lane cannot run because a retained Release artifact changed: $relative"
            }
        }
        $branch = $RetainedBuild.Branch
    }
    else {
        $build = Get-RSTerminalVtProductBuild -RepoRoot $root -Platform $Platform
        $out = $build.BuildOutput
        $receipt = $build.Receipt
        $branch = $build.Branch
    }

    $identityPath = Join-Path $out 'Plugins/TerminalRuntime/terminal-runtime-identity.json'
    $runtime = Get-Content -LiteralPath $identityPath -Raw | ConvertFrom-Json
    $toolchain = Get-Content -LiteralPath (Join-Path $out 'toolchain-identity.json') -Raw | ConvertFrom-Json
    $os = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $vcpkg = (git -C (Join-Path $root '.build/vcpkg-registry') rev-parse HEAD).Trim()
    if ($LASTEXITCODE -ne 0) { throw 'Unable to identify the corpus vcpkg registry pin.' }
    $context = New-RSTestRunContext -RepoRoot $root -TestRootOverride $TestRoot
    $environment = @{
        REDSALAMANDER_TEST_ROOT = $context.TestRoot
        REDSALAMANDER_TEST_RUN_ID = $context.RunId
        RS_VT_REPOSITORY_COMMIT = [string]$receipt.git_head
        RS_VT_BRANCH = $branch
        RS_VT_MACHINE_HASH = Get-RSTestMachineHash
        RS_VT_BUILD_RECEIPT = [string]$receipt.receipt_id
        RS_VT_RUNTIME_IDENTITY = (Get-FileHash -LiteralPath $identityPath).Hash.ToLowerInvariant()
        RS_VT_WINDOWS_BUILD = "10.0.$($os.CurrentBuildNumber).$($os.UBR)"
        RS_VT_CPU = (Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1).Name.Trim()
        RS_VT_COMPILER = [string]$toolchain.compiler.file_version
        RS_VT_SDK = [string]$toolchain.windows_sdk_version
        RS_VT_ZIG = [string]$runtime.zigVersion
        RS_VT_VCPKG = $vcpkg
    }
    $scratch = New-RSTestSandboxScratchDirectory -RepoRoot $root -Harness 'terminal-vt' -Case $Lane -RunId $context.RunId
    $run = Invoke-RSTerminalVtCorpusProcess -BuildOutput $out -Scratch $scratch -Lane $Lane -Environment $environment
    if ($run.ExitCode -ne 0) { throw "$Lane VT corpus failed ($($run.ExitCode)). Evidence retained in $scratch." }

    $relative = "Measurements/TestRuns/$($environment.RS_VT_MACHINE_HASH)/Terminal/$($run.RunId)"
    $archive = Resolve-RSGuardedRepositoryPath -RepoRoot $ArchiveRepoRoot -GuardedRelativeRoot 'Measurements/TestRuns' -Path $relative
    if (Test-Path -LiteralPath $archive) { throw "VT corpus archive already exists: $archive" }
    [void][IO.Directory]::CreateDirectory((Join-Path $archive 'perf'))
    foreach ($path in @('results.json', 'trace.txt', 'perf/perf_metrics.jsonl')) {
        [IO.File]::Copy((Join-Path $run.Evidence $path), (Join-Path $archive $path))
    }
    [pscustomobject]@{ Archive = $relative; BuildOutput = $out; Receipt = $receipt; Scratch = $scratch; Environment = $environment }
}

function Invoke-RSTerminalVtProductRollback {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RepoRoot,
        [Parameter(Mandatory)][pscustomobject]$Original,
        [Parameter(Mandatory)][pscustomobject]$Candidate,
        [Parameter(Mandatory)][string]$OutputRoot
    )

    Import-Module (Join-Path $PSScriptRoot '../Modules/Build/ArtifactOperationLock.psm1') -Scope Local
    Import-Module (Join-Path $PSScriptRoot '../Modules/Build/ProcessStreaming.psm1') -Scope Local
    $root = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $OutputRoot
    if (Test-Path -LiteralPath $root) { throw "VT rollback requires a fresh stage: $root" }
    [void][IO.Directory]::CreateDirectory($root)
    $originalRelease = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $Original.BuildOutput
    $candidateRelease = Resolve-RSGuardedRepositoryPath -RepoRoot $RepoRoot -GuardedRelativeRoot '.build' -Path $Candidate.BuildOutput
    $runtimePath = 'Plugins/TerminalRuntime/ghostty-vt.dll'

    $installed = Join-Path $root 'restored'
    $mixed = Join-Path $root 'mixed'
    Copy-Item -LiteralPath $originalRelease -Destination $mixed -Recurse
    $mixedRuntime = Join-Path $mixed $runtimePath
    [IO.File]::Copy((Join-Path $candidateRelease $runtimePath), $mixedRuntime, $true)
    $environment = $Original.Environment.Clone()
    $negative = Invoke-RSTerminalVtCorpusProcess -BuildOutput $mixed -Scratch $Original.Scratch -Lane 'i59-wrong-runtime' -Environment $environment
    if ($negative.ExitCode -ne 1 -or (Test-Path -LiteralPath (Join-Path $negative.Evidence 'results.json')) -or
        (Get-Content -LiteralPath $negative.Stdout -Raw) -notmatch 'resolves the test-enabled VT upgrade corpus export' -or
        (Get-Content -LiteralPath $negative.Stderr -Raw) -notmatch 'VT upgrade corpus behavior and 200-sample measurement pass') {
        throw 'The mixed incumbent Terminal and candidate runtime did not fail as expected.'
    }

    Copy-Item -LiteralPath $originalRelease -Destination $installed -Recurse
    $records = @(Get-ChildItem -LiteralPath $installed -File -Recurse)
    $originalFiles = @(Get-ChildItem -LiteralPath $originalRelease -File -Recurse)
    if ($originalFiles.Count -ne $records.Count) { throw 'Restored Release file closure changed.' }
    foreach ($record in $records) {
        $path = [IO.Path]::GetRelativePath($installed, $record.FullName)
        $originalPath = Join-Path $originalRelease $path
        if ((Get-FileHash -LiteralPath $originalPath).Hash -cne (Get-FileHash -LiteralPath $record.FullName).Hash) {
            throw "Restored Release artifact changed: $path"
        }
    }

    $restored = Invoke-RSTerminalVtCorpusProcess -BuildOutput $installed -Scratch $Original.Scratch -Lane 'i59-restored-incumbent' -Environment $environment
    if ($restored.ExitCode -ne 0) { throw 'Restored incumbent failed the original hidden VT corpus.' }
    $originalResults = Get-Content -LiteralPath (Join-Path (Join-Path $RepoRoot $Original.Archive) 'results.json') -Raw | ConvertFrom-Json
    $restoredResults = Get-Content -LiteralPath (Join-Path $restored.Evidence 'results.json') -Raw | ConvertFrom-Json
    if ($restoredResults.buildReceiptId -cne $originalResults.buildReceiptId -or
        $restoredResults.runtimeIdentitySha256 -cne $originalResults.runtimeIdentitySha256 -or
        $restoredResults.behavior.ptyOutputSha256 -cne $originalResults.behavior.ptyOutputSha256 -or
        $restoredResults.behavior.snapshotSha256 -cne $originalResults.behavior.snapshotSha256) {
        throw 'The restored incumbent receipt, runtime identity or original controls changed.'
    }

    [ordered]@{
        platform = $Original.Receipt.platform
        mixedPairExit = $negative.ExitCode
        restoredPairExit = $restored.ExitCode
        restoredFileCount = $records.Count
        originalReceipt = $restoredResults.buildReceiptId
        originalRuntimeIdentity = $restoredResults.runtimeIdentitySha256
        candidateRuntimeSha256 = (Get-FileHash -LiteralPath $mixedRuntime).Hash.ToLowerInvariant()
        ptyOutputSha256 = $restoredResults.behavior.ptyOutputSha256
        snapshotSha256 = $restoredResults.behavior.snapshotSha256
    } | ConvertTo-Json | Tee-Object -FilePath (Join-Path $root 'rollback.json')
}

Export-ModuleMember -Function Get-RSTerminalVtProductBuild, Invoke-RSTerminalVtProductCorpus, Invoke-RSTerminalVtProductRollback
