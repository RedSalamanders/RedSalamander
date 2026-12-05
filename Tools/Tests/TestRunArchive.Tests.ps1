Import-Module (Join-Path $PSScriptRoot 'TestSupport.psm1') -Force -ErrorAction Stop
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$testRunPlanModule = Join-Path $repoRoot 'Tools\Modules\Testing\TestRunPlan.psm1'
$archiveModule = Join-Path $repoRoot 'Tools\Modules\Testing\TestRunArchive.psm1'
$archiveValidator = Join-Path $repoRoot 'Tools\Test-TestRunArchive.ps1'
Import-Module $testRunPlanModule -Force -ErrorAction Stop
Import-Module $archiveModule -Force -ErrorAction Stop
Import-Module (Join-Path $repoRoot 'Tools\Modules\Testing\ValidationFingerprint.psm1') -Force -ErrorAction Stop

function New-RSArchiveContractRoot {
    return (New-RSTestSandboxScratchDirectory `
            -RepoRoot $repoRoot `
            -Harness 'tools-pester' `
            -Case ("test-run-archive-" + [guid]::NewGuid().ToString('N')))
}

function New-RSArchiveMigrationFixture {
    $root = New-RSArchiveContractRoot
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'init'; '--quiet'; '--initial-branch=main')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'core.longpaths'; 'true')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.email'; 'archive-contract@example.invalid')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.name'; 'Archive Contract')
    $legacy = 'Specs/TestRuns/7d3a1247382a/FileOps/2026-07-01_120000/legacy.raw'
    $new = 'Specs/TestRuns/7d3a1247382a/FileOps/2026-07-20_120000/new.raw'
    foreach ($path in @($legacy, $new)) {
        New-Item -ItemType Directory -Path (Split-Path -Parent (Join-Path $root $path)) -Force | Out-Null
    }
    [IO.File]::WriteAllBytes((Join-Path $root $legacy), [byte[]]::new(2049))
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; $legacy)
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'commit'; '--quiet'; '-m'; 'immutable pre-contract fixture')
    if ($LASTEXITCODE -ne 0) { throw 'Failed to create the legacy archive baseline fixture.' }
    $baseline = (Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'rev-parse'; 'HEAD')).Trim()
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'update-ref'; 'refs/remotes/origin/main'; $baseline)
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'switch'; '--quiet'; '-c'; 'ej/archive-contract')
    [IO.File]::WriteAllBytes((Join-Path $root $new), [byte[]]::new(2049))
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; $new)
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'commit'; '--quiet'; '-m'; 'new governed invalid fixture')
    if ($LASTEXITCODE -ne 0) { throw 'Failed to create the post-contract archive fixture.' }
    return [pscustomobject]@{ Root = $root; Baseline = $baseline; Legacy = $legacy; New = $new }
}

function New-RSGrandfatheredRelocationFixture {
    $root = New-RSArchiveContractRoot
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'init'; '--quiet'; '--initial-branch=main')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'core.longpaths'; 'true')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.email'; 'archive-relocation@example.invalid')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.name'; 'Archive Relocation')
    $old = 'Specs/TestRuns/4cb089111a23/Continuation/2026-07-03_100049_folderview_warpdrive_current_baton/CONTINUATION.md'
    $new = 'Specs/TestRuns/4cb089111a23/Continuation/c1/CONTINUATION.md'
    $oldFull = Join-Path $root ($old -replace '/', '\')
    New-Item -ItemType Directory -Path (Split-Path -Parent $oldFull) -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $root '.gitattributes'), "*.md text`n", [Text.UTF8Encoding]::new($false))
    [IO.File]::WriteAllBytes($oldFull, [Text.Encoding]::UTF8.GetBytes("retained historical bytes`n"))
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; '.gitattributes')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; $old)
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'commit'; '--quiet'; '-m'; 'immutable archive baseline')
    if ($LASTEXITCODE -ne 0) { throw 'Failed to create the grandfathered relocation baseline fixture.' }
    $baseline = (Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'rev-parse'; 'HEAD')).Trim()
    $treeLine = Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'ls-tree'; '-r'; $baseline; '--'; $old)
    if ($LASTEXITCODE -ne 0 -or $treeLine -notmatch '^(?<mode>[0-7]{6}) blob (?<blob>[0-9a-f]+)\t') {
        throw 'Failed to read the fixture''s immutable archive identity.'
    }
    $mode = $matches['mode']
    $blob = $matches['blob']
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'update-ref'; 'refs/remotes/origin/main'; $baseline)
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'switch'; '--quiet'; '-c'; 'ej/archive-relocation')
    $oldDirectory = Split-Path -Parent $oldFull
    $newDirectory = Join-Path $root 'Specs\TestRuns\4cb089111a23\Continuation\c1'
    if (Test-Path -LiteralPath $newDirectory) { throw 'Fixture relocation destination unexpectedly exists.' }
    Move-Item -LiteralPath $oldDirectory -Destination $newDirectory
    $newFull = Join-Path $root ($new -replace '/', '\')
    [IO.File]::WriteAllBytes($newFull, [Text.Encoding]::UTF8.GetBytes("retained historical bytes`r`n"))
    $blobSha256 = Get-RSValidationGitBlobContentSha256 -RepoRoot $root -BlobId $blob
    $manifest = [ordered]@{
        schema = 'red-salamander.immutable-path-relocations.v1'
        source_commit = $baseline
        protected_done_baseline_commit = $baseline
        test_run_archive_baseline_commit = $baseline
        entries = @([ordered]@{
                old_path = $old; new_path = $new; mode = $mode; blob = $blob
                blob_content_sha256 = $blobSha256; class = 'test-run-grandfathered'; baseline_commit = $baseline
            })
    }
    $manifestPath = Join-Path $root 'Specs\Testing\ProtectedPathRelocations.json'
    New-Item -ItemType Directory -Path (Split-Path -Parent $manifestPath) -Force | Out-Null
    [IO.File]::WriteAllText($manifestPath, ($manifest | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--all')
    Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'commit'; '--quiet'; '-m'; 'relocate exact grandfathered archive')
    if ($LASTEXITCODE -ne 0) { throw 'Failed to commit the relocated archive fixture.' }
    return [pscustomobject]@{ Root = $root; Baseline = $baseline; Old = $old; New = $new; NewFull = $newFull; Manifest = $manifestPath }
}

function Get-RSArchiveMigrationFixtureInventory {
    param([string]$Root, [string]$Baseline)
    return @(& (Get-Module TestRunArchive) {
        param($FixtureRoot, $FixtureBaseline)
        $previous = $script:RSTestRunArchiveImportedBaselineCommit
        try {
            $script:RSTestRunArchiveImportedBaselineCommit = $FixtureBaseline
            Get-RSTestRunArchiveInventoryPaths -RepoRoot $FixtureRoot
        } finally { $script:RSTestRunArchiveImportedBaselineCommit = $previous }
    } $Root $Baseline)
}

function Write-RSMetricFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Root,

        [Parameter(Mandatory = $true)]
        [string]$Profile,

        [Parameter(Mandatory = $true)]
        [string]$MachineHash
    )

    $relative = "Specs\TestRuns\$Profile\Commands\2026-07-11_120000\perf\perf_metrics.jsonl"
    $path = Join-Path $Root $relative
    New-Item -ItemType Directory -Path (Split-Path -Parent $path) -Force | Out-Null
    ([pscustomobject]@{ metric = 'FileOps.Test'; machineHash = $MachineHash; value = 1; unit = 'count' } | ConvertTo-Json -Compress) |
        Set-Content -LiteralPath $path -Encoding UTF8
    return $relative
}

function New-RSTerminalVtArchiveFixture {
    param([string]$CandidateArchiveRoot = 'Specs/TestRuns')

    $root = New-RSArchiveContractRoot
    $schemaDestination = Join-Path $root 'Specs\Terminal\TerminalVtUpgradeEvidence.schema.json'
    New-Item -ItemType Directory -Path (Split-Path -Parent $schemaDestination) -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $repoRoot 'Specs\Terminal\TerminalVtUpgradeEvidence.schema.json') `
        -Destination $schemaDestination

    # Synthetic evidence keeps contract tests executable in fresh/shallow clones;
    # historical local benchmark archives are never prerequisites for unit tests.
    $baselineRelative = 'Specs/TestRuns/0123456789ab/Terminal/20261028_120000_baseline'
    $candidateRelative = "$CandidateArchiveRoot/0123456789ab/Terminal/20261028_120001_candidate"
    foreach ($relative in @($baselineRelative, $candidateRelative)) {
        $destination = Join-Path $root $relative
        New-Item -ItemType Directory -Path (Join-Path $destination 'perf') -Force | Out-Null
        $isBaseline = $relative -eq $baselineRelative
        $runId = Split-Path $relative -Leaf
        $results = [ordered]@{
            schema = 'red-salamander.terminal-vt-upgrade-evidence.v1'
            runId = $runId; createdUtc = '2026-10-28T12:00:00Z'
            repositoryCommit = 'a' * 40; repositoryBranch = 'ej/synthetic-vt-fixture'
            machineHash = '0123456789ab'; configuration = 'Release'
            buildReceiptId = $(if ($isBaseline) { 'b' * 64 } else { 'c' * 64 })
            runtimeIdentitySha256 = $(if ($isBaseline) { 'd' * 64 } else { 'e' * 64 })
            environment = [ordered]@{
                windowsBuild='26100'; cpu='Synthetic CPU'; architecture='AMD64'
                compiler='MSVC synthetic'; windowsSdk='10.0.26100.0'
                zig='0.16.0'; vcpkgCommit='f' * 40
            }
            corpus = [ordered]@{
                formatId='red-salamander-terminal-vt-upgrade-corpus'; version=1
                sha256='1' * 64; inputByteCount=1234
            }
            behavior = [ordered]@{
                ptyOutputSha256='2' * 64; snapshotSha256='3' * 64
                withoutExpectedDeltas = @{ ptyOutputSha256='2' * 64; snapshotSha256='3' * 64 }
                expectedDeltas = @(@{ id='dcs-high-byte-preservation'; disposition='candidate-only-if-reviewed' })
            }
            measurements = [ordered]@{ sampleCount=200; percentileRule='nearest-rank' }
            kitty = @{ placementCount=1 }; memory = @{ peakPrivateBytes=1024 }
            assertionCount=1; outcome='pass'
        }
        $rows = [Collections.Generic.List[string]]::new()
        foreach ($entry in @(
                @{ name='vtWrite'; metric='vt_write_us'; offset=$(if($isBaseline){100}else{50}) },
                @{ name='snapshot'; metric='snapshot_us'; offset=$(if($isBaseline){2000}else{1980}) },
                @{ name='hostedRender'; metric='hosted_render_us'; offset=$(if($isBaseline){7194}else{7000}) })) {
            $samples = @(1..200 | ForEach-Object { [long]($entry.offset + $_) })
            $results.measurements[$entry.name] = @{
                unit='us'; p50=$entry.offset + 100; p95=$entry.offset + 190
                candidateMaximumP95=[long][Math]::Ceiling([decimal]($entry.offset + 190) * [decimal]'1.10')
                samples=$samples
            }
            foreach ($sample in $samples) {
                $rows.Add((@{
                            metric="terminal.vt_upgrade.$($entry.metric)"; value=$sample; unit='us'
                            machineHash=$results.machineHash; runId=$runId; build='Release'
                            commit=$results.repositoryCommit; scenario='terminal-vt-upgrade-corpus-v1'
                        } | ConvertTo-Json -Compress))
            }
        }
        $results | ConvertTo-Json -Depth 15 | Set-Content (Join-Path $destination 'results.json') -Encoding UTF8
        [IO.File]::WriteAllLines((Join-Path $destination 'perf/perf_metrics.jsonl'), $rows)
        'Synthetic Terminal VT archive fixture' | Set-Content (Join-Path $destination 'trace.txt') -Encoding UTF8
    }

    return [pscustomobject]@{
        Root = $root
        Baseline = $baselineRelative
        Candidate = $candidateRelative
    }
}

function New-RSTerminalVtRetainedBuildFixture {
    param([string]$Root, [string]$Run, [string]$Name, [string]$Commit)

    Import-Module (Join-Path $repoRoot 'Tools\Modules\Build\BuildEvidence.psm1') -Scope Local -ErrorAction Stop
    $schema = Join-Path $Root 'Specs\Build\BuildReceipt.schema.json'
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $schema))
    Copy-Item -LiteralPath (Join-Path $repoRoot 'Specs\Build\BuildReceipt.schema.json') -Destination $schema -Force
    $output = Join-Path $Root '.build\x64\Release'
    $relative = @('PluginContractTests.exe', 'Plugins/Terminal.dll', 'Plugins/TerminalRuntime/ghostty-vt.dll',
        'Plugins/TerminalRuntime/terminal-runtime-identity.json')
    $artifacts = foreach ($path in $relative) {
        $file = Join-Path $output $path
        [void][IO.Directory]::CreateDirectory((Split-Path -Parent $file))
        [IO.File]::WriteAllText($file, "Synthetic $Name $path")
        New-RSBuildArtifactRecord -RepoRoot $Root -LiteralPath $file
    }
    $identity = [pscustomobject]@{
        RepoIdentity = '8' * 64
        ToolchainIdentityDigest = '9' * 64
        VcpkgIdentityDigest = 'a' * 64
        GhosttyRuntimeIdentity = 'b' * 64
        ProjectGraphDigest = 'c' * 64
        RuntimeDependencyDigest = 'd' * 64
    }
    $source = [pscustomobject]@{ SnapshotId = 'c' * 64; GitHead = $Commit }
    $receipt = New-RSBuildReceipt -SourceSnapshot $source -Identity $identity -Platform x64 -Configuration Release `
        -Target 'selected-projects' -ProjectSelection @('Plugins/Terminal/Terminal.vcxproj', 'Tests/PluginContractTests/PluginContractTests.vcxproj') `
        -TestsEnabled $true -OfficialRelease $false -StartedUtc ([DateTime]::UtcNow) -EndedUtc ([DateTime]::UtcNow) `
        -Duration ([TimeSpan]::FromSeconds(1)) -Outputs $artifacts
    $receipt = Publish-RSBuildReceipt -BuildOutputDir $output -Receipt $receipt -SchemaPath $schema
    $runPath = Join-Path (Join-Path $Root $Run) 'results.json'
    $results = Get-Content -LiteralPath $runPath -Raw | ConvertFrom-Json
    $results.repositoryCommit = $Commit
    $results.repositoryBranch = "ej/synthetic-vt-$Name"
    $results.buildReceiptId = $receipt.receipt_id
    $results.runtimeIdentitySha256 = ($artifacts | Where-Object relative_path -like '*/terminal-runtime-identity.json').sha256
    $results | ConvertTo-Json -Depth 15 | Set-Content -LiteralPath $runPath -Encoding utf8
    $retained = Join-Path $Root ".build\$Name"
    Copy-Item -LiteralPath $output -Destination $retained -Recurse
    return $retained
}


function Invoke-RSArchiveValidatorProcess {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Root,

        [string]$RunPath,

        [switch]$Inventory,

        [long]$MaxFileBytes = 1KB,

        [long]$MaxRunBytes = 2KB
    )

    $stdoutPath = Join-Path $Root 'validator.stdout.txt'
    $stderrPath = Join-Path $Root 'validator.stderr.txt'
    $arguments = [System.Collections.Generic.List[string]]::new()
    $arguments.Add('-NoProfile')
    $arguments.Add('-ExecutionPolicy')
    $arguments.Add('Bypass')
    $arguments.Add('-File')
    $arguments.Add($archiveValidator)
    $arguments.Add('-RepoRoot')
    $arguments.Add($Root)
    if ($Inventory) {
        $arguments.Add('-Inventory')
    } else {
        $arguments.Add('-RunPath')
        $arguments.Add($RunPath)
    }
    $arguments.Add('-MaxFileBytes')
    $arguments.Add([string]$MaxFileBytes)
    $arguments.Add('-MaxRunBytes')
    $arguments.Add([string]$MaxRunBytes)

    $process = Start-Process `
        -FilePath (Get-Process -Id $PID).Path `
        -WindowStyle Hidden `
        -ArgumentList $arguments `
        -Wait `
        -PassThru `
        -RedirectStandardOutput $stdoutPath `
        -RedirectStandardError $stderrPath

    return [pscustomobject]@{
        ExitCode = $process.ExitCode
        Output = ((Get-Content -LiteralPath $stdoutPath -Raw -ErrorAction SilentlyContinue) +
            (Get-Content -LiteralPath $stderrPath -Raw -ErrorAction SilentlyContinue))
    }
}

Describe 'Curated archive layout' {
    It 'governs new staged evidence alongside retained legacy archives' {
        $root = New-RSArchiveContractRoot
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'init'; '--quiet')
        if ($LASTEXITCODE -ne 0) { throw 'Could not initialize the archive fixture.' }

        $run = '7d3a1247382a/FileOps/2026-11-26_120000'
        $legacy = "Specs/TestRuns/$run/trace.txt"
        $current = "Measurements/TestRuns/$run/trace.txt"
        $other = 'Measurements/Toolchain/trace.txt'
        foreach ($path in @($legacy, $current, $other)) {
            $file = Join-Path $root $path
            New-Item -ItemType Directory -Path (Split-Path -Parent $file) -Force | Out-Null
            $size = if ($path -eq $legacy) { 512 } else { 1025 }
            [IO.File]::WriteAllBytes($file, [byte[]]::new($size))
        }
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; $legacy; $current; $other)
        if ($LASTEXITCODE -ne 0) { throw 'Could not stage the two archive roots.' }

        $expected = "$current|$legacy"
        ((Get-RSChangedTestRunArchivePaths -RepoRoot $root) -join '|') | Should Be $expected
        ((Get-RSTestRunArchiveInventoryPaths -RepoRoot $root) -join '|') | Should Be $expected
        $preStage = @(Get-RSTestRunArchivePathsForRuns -RepoRoot $root -RunPath @("Measurements/TestRuns/$run", "Specs/TestRuns/$run"))
        (($preStage | ForEach-Object { $_ -replace '\\', '/' }) -join '|') | Should Be $expected
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $root -Paths $preStage -MaxFileBytes 1KB -MaxRunBytes 1536)
        $violations.Count | Should Be 1
        $violations[0].Kind | Should Be 'FileSize'
        ($violations[0].Path -replace '\\', '/') | Should Be $current
        $included = & (Get-Module ValidationFingerprint) { param($path) Test-RSValidationWorkspacePathIncluded -Path $path } $current
        $included | Should Be $false
    }

    It 'compares a current Terminal VT candidate with its legacy baseline' {
        $fixture = New-RSTerminalVtArchiveFixture -CandidateArchiveRoot 'Measurements/TestRuns'
        $paths = @(Get-RSTestRunArchivePathsForRuns -RepoRoot $fixture.Root -RunPath @($fixture.Baseline, $fixture.Candidate))
        $paths.Count | Should Be 6
        @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths).Count | Should Be 0
        $comparison = Compare-RSTerminalVtUpgradeEvidence -RepoRoot $fixture.Root -BaselineRunPath $fixture.Baseline -CandidateRunPath $fixture.Candidate
        $comparison.Outcome | Should Be 'pass'
        @($comparison.Measurements).Count | Should Be 3
    }

    It 'discovers both archive roots and honors an explicit root' {
        $fixture = New-RSTerminalVtArchiveFixture -CandidateArchiveRoot 'Measurements/TestRuns'
        foreach ($run in @($fixture.Baseline, $fixture.Candidate)) {
            @('git_branch: archive-fixture', 'git_commit: aaaaaaaaaaaa') |
                Set-Content -LiteralPath (Join-Path (Join-Path $fixture.Root $run) 'env.txt') -Encoding utf8
        }
        $command = Join-Path $repoRoot 'Tools/Show-PerfRuns.ps1'
        Push-Location -LiteralPath $fixture.Root
        try {
            $report = & pwsh -NoProfile -File $command | Out-String
            $LASTEXITCODE | Should Be 0
            $report | Should Match '20261028_120000_baseline'
            $report | Should Match '20261028_120001_candidate'

            $legacy = & pwsh -NoProfile -File $command -RunsRoot 'Specs/TestRuns' | Out-String
            $LASTEXITCODE | Should Be 0
            $legacy | Should Match '20261028_120000_baseline'
            $legacy | Should Not Match '20261028_120001_candidate'
        } finally {
            Pop-Location
        }
    }
}

Describe 'TestRuns archive contract' {
    # Specs/TestRuns is gitignored evidence: the archives these contracts inspect exist only on the
    # machines that produced them. The inventory is governed from the archive contract commit, which a
    # squashed or shallow clone without either immutable ancestor does not carry. Inventory omits only
    # the exact, revalidated 1,394-path continuation relocation. Skip the inventory cases there instead
    # of failing every clone (Testing_SelfTests.md).
    $fileOpsSummaryArchivePresent = Test-Path -LiteralPath (Join-Path $repoRoot 'Specs\TestRuns\7d3a1247382a\FileOps\2026-07-20_205550') -PathType Container
    $archiveContractCommit = & (Get-Module TestRunArchive) { $script:RSTestRunArchiveContractCommit }
    Invoke-RSTestFixtureGit -Arguments @('-C'; $repoRoot; 'merge-base'; '--is-ancestor'; $archiveContractCommit; 'HEAD') *> $null
    $archiveContractInHistory = ($LASTEXITCODE -eq 0)
    $importedBaseline = & (Get-Module TestRunArchive) { $script:RSTestRunArchiveImportedBaselineCommit }
    Invoke-RSTestFixtureGit -Arguments @('-C'; $repoRoot; 'merge-base'; '--is-ancestor'; $importedBaseline; 'HEAD') *> $null
    $importedBaselineInHistory = ($LASTEXITCODE -eq 0)
    $hasInventoryBaseline = $archiveContractInHistory -or $importedBaselineInHistory
    $checkedInInventoryPresent = $hasInventoryBaseline -and @(Get-RSTestRunArchiveInventoryPaths -RepoRoot $repoRoot).Count -gt 0
    if (-not $fileOpsSummaryArchivePresent) {
        Write-Host 'Skipping the FileOps summary archive contract: Specs\TestRuns\7d3a1247382a\FileOps\2026-07-20_205550 is not present (gitignored archive).'
    }
    if (-not $hasInventoryBaseline) {
        Write-Host 'Skipping the real archive inventory contract: neither immutable baseline is in this clone; explicit Inventory still validates all files.'
    } elseif (-not $checkedInInventoryPresent) {
        Write-Host 'Skipping the archive inventory contract: no Specs\TestRuns archive is present (gitignored archive).'
    }

    It 'accepts a bounded artifact under its embedded machine profile' {
        $root = New-RSArchiveContractRoot
        $relative = Write-RSMetricFile -Root $root -Profile '7d3a1247382a' -MachineHash '7d3a1247382a'

        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $root -Paths @($relative) -MaxFileBytes 1KB -MaxRunBytes 2KB)
        $violations.Count | Should Be 0
    }

    It 'rejects a commit hash used as the machine profile' {
        $root = New-RSArchiveContractRoot
        $relative = Write-RSMetricFile -Root $root -Profile '00013ba62' -MachineHash '7d3a1247382a'

        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $root -Paths @($relative) -MaxFileBytes 1KB -MaxRunBytes 2KB)
        @($violations | Where-Object Kind -eq 'MachineProfile').Count | Should Be 1
    }

    It 'rejects an oversized individual artifact' {
        $root = New-RSArchiveContractRoot
        $relative = 'Specs\TestRuns\7d3a1247382a\Commands\2026-07-11_120000\trace.txt'
        $path = Join-Path $root $relative
        New-Item -ItemType Directory -Path (Split-Path -Parent $path) -Force | Out-Null
        [IO.File]::WriteAllBytes($path, [byte[]]::new(2049))

        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $root -Paths @($relative) -MaxFileBytes 2KB -MaxRunBytes 4KB)
        @($violations | Where-Object Kind -eq 'FileSize').Count | Should Be 1
    }

    It 'rejects an oversized aggregate run including unchanged sibling files' {
        $root = New-RSArchiveContractRoot
        $paths = @(
            'Specs\TestRuns\7d3a1247382a\Commands\2026-07-11_120000\results.json',
            'Specs\TestRuns\7d3a1247382a\Commands\2026-07-11_120000\trace.txt'
        )
        foreach ($relative in $paths) {
            $path = Join-Path $root $relative
            New-Item -ItemType Directory -Path (Split-Path -Parent $path) -Force | Out-Null
            [IO.File]::WriteAllBytes($path, [byte[]]::new(1536))
        }

        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $root -Paths @($paths[0]) -MaxFileBytes 2KB -MaxRunBytes 2KB)
        @($violations | Where-Object Kind -eq 'RunSize').Count | Should Be 1
    }

    It 'sizes a real worktree run from tracked files and excludes ignored raw artifacts' {
        $root = New-RSArchiveContractRoot
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'init'; '--quiet')
        if ($LASTEXITCODE -ne 0) {
            throw 'Failed to initialize the synthetic archive worktree.'
        }
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'core.longpaths'; 'true')
        if ($LASTEXITCODE -ne 0) {
            throw 'Failed to enable long-path support for the synthetic archive worktree.'
        }

        '.raw' | Set-Content -LiteralPath (Join-Path $root '.gitignore') -Encoding UTF8
        $relative = 'Specs\TestRuns\7d3a1247382a\Continuation\2026-08-03_contract\README.md'
        $trackedPath = Join-Path $root $relative
        $ignoredPath = Join-Path (Split-Path -Parent $trackedPath) 'trace.raw'
        New-Item -ItemType Directory -Path (Split-Path -Parent $trackedPath) -Force | Out-Null
        [IO.File]::WriteAllBytes($trackedPath, [byte[]]::new(512))
        [IO.File]::WriteAllBytes($ignoredPath, [byte[]]::new(4096))
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; '.gitignore'; ($relative -replace '\\', '/'))
        if ($LASTEXITCODE -ne 0) {
            throw 'Failed to stage the synthetic checked-in archive artifact.'
        }

        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $root -Paths @($relative) -MaxFileBytes 1KB -MaxRunBytes 1KB)
        $violations.Count | Should Be 0
    }

    It 'accepts an empty path set' {
        $root = New-RSArchiveContractRoot
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $root -Paths @())
        $violations.Count | Should Be 0
    }

    It 'validates every Terminal VT JSONL row and requires its schema-owned artifacts' {
        $fixture = New-RSTerminalVtArchiveFixture
        $candidateRoot = Join-Path $fixture.Root $fixture.Candidate
        Add-Content -LiteralPath (Join-Path $candidateRoot 'perf\perf_metrics.jsonl') -Value '{not-json'
        Remove-Item -LiteralPath (Join-Path $candidateRoot 'trace.txt') -Force

        $paths = @(Get-RSTestRunArchivePathsForRuns -RepoRoot $fixture.Root -RunPath @($fixture.Candidate))
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths)
        @($violations | Where-Object Kind -eq 'PerfJson').Count | Should BeGreaterThan 0
        @($violations | Where-Object Kind -eq 'RequiredArtifact').Count | Should Be 1
    }

    It 'rejects Terminal VT results that do not satisfy the area schema' {
        $fixture = New-RSTerminalVtArchiveFixture
        $resultsPath = Join-Path (Join-Path $fixture.Root $fixture.Candidate) 'results.json'
        $results = Get-Content -LiteralPath $resultsPath -Raw | ConvertFrom-Json
        $results.schema = 'red-salamander.terminal-vt-upgrade-evidence.invalid'
        $results | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $resultsPath -Encoding UTF8

        $paths = @(Get-RSTestRunArchivePathsForRuns -RepoRoot $fixture.Root -RunPath @($fixture.Candidate))
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths)
        @($violations | Where-Object Kind -in @('EvidenceSchema', 'EvidenceJson')).Count | Should BeGreaterThan 0
    }

    It 'recomputes a Terminal VT pair and rejects a candidate beyond baseline x1.10' {
        $fixture = New-RSTerminalVtArchiveFixture
        $passing = Compare-RSTerminalVtUpgradeEvidence `
            -RepoRoot $fixture.Root `
            -BaselineRunPath $fixture.Baseline `
            -CandidateRunPath $fixture.Candidate
        $passing.Outcome | Should Be 'pass'
        @($passing.Measurements).Count | Should Be 3

        $resultsPath = Join-Path (Join-Path $fixture.Root $fixture.Candidate) 'results.json'
        $results = Get-Content -LiteralPath $resultsPath -Raw | ConvertFrom-Json
        $results.measurements.hostedRender.samples = @(9000) * 200
        $results.measurements.hostedRender.p50 = 9000
        $results.measurements.hostedRender.p95 = 9000
        $results.measurements.hostedRender.candidateMaximumP95 = 9900
        $results | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $resultsPath -Encoding UTF8

        $failing = Compare-RSTerminalVtUpgradeEvidence `
            -RepoRoot $fixture.Root `
            -BaselineRunPath $fixture.Baseline `
            -CandidateRunPath $fixture.Candidate
        $failing.Outcome | Should Be 'fail'
        ($failing.Violations.Message -join "`n") | Should Match 'candidate p95 9000 exceeds baseline ceiling 8123'
    }

    It 'binds each cross-source comparison side to its retained build and preserves the original p95 gate' {
        $fixture = New-RSTerminalVtArchiveFixture
        $baseline = New-RSTerminalVtRetainedBuildFixture -Root $fixture.Root -Run $fixture.Baseline -Name 'frozen' -Commit ('a' * 40)
        $candidate = New-RSTerminalVtRetainedBuildFixture -Root $fixture.Root -Run $fixture.Candidate -Name 'candidate' -Commit ('b' * 40)
        $pair = @{ RepoRoot = $fixture.Root; BaselineRunPath = $fixture.Baseline; CandidateRunPath = $fixture.Candidate }

        $withoutReceipts = Compare-RSTerminalVtUpgradeEvidence @pair
        $withoutReceipts.Outcome | Should Be 'fail'
        ($withoutReceipts.Violations.Message -join ' ') | Should Match "Pair identity 'repositoryCommit'"

        $bound = Compare-RSTerminalVtUpgradeEvidence @pair -BaselineBuildOutputPath $baseline -CandidateBuildOutputPath $candidate
        $bound.Outcome | Should Be 'pass'
        ($bound.Measurements | Where-Object Name -eq 'hostedRender').CandidateMaximumP95 | Should Be 8123

        $resultsPath = Join-Path (Join-Path $fixture.Root $fixture.Candidate) 'results.json'
        $results = Get-Content -LiteralPath $resultsPath -Raw | ConvertFrom-Json
        $results.measurements.hostedRender.samples = @(9000) * 200
        $results.measurements.hostedRender.p50 = 9000
        $results.measurements.hostedRender.p95 = 9000
        $results.measurements.hostedRender.candidateMaximumP95 = 9900
        $results | ConvertTo-Json -Depth 15 | Set-Content -LiteralPath $resultsPath -Encoding utf8

        [IO.File]::AppendAllText((Join-Path $candidate 'Plugins/TerminalRuntime/ghostty-vt.dll'), 'modified')
        $rejected = Compare-RSTerminalVtUpgradeEvidence @pair -BaselineBuildOutputPath $baseline -CandidateBuildOutputPath $candidate
        $rejected.Outcome | Should Be 'fail'
        $reasons = $rejected.Violations.Message -join ' '
        $reasons | Should Match 'artifact does not match the retained build receipt'
        $reasons | Should Match 'candidate p95 9000 exceeds baseline ceiling 8123'
    }


    It 'accepts only the exact reviewed Zig transition and otherwise requires equal versions' {
        $fixture = New-RSTerminalVtArchiveFixture
        $paths = @(Get-RSTestRunArchivePathsForRuns -RepoRoot $fixture.Root -RunPath @($fixture.Baseline, $fixture.Candidate))
        @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths).Count | Should Be 0
        $resultsPath = Join-Path (Join-Path $fixture.Root $fixture.Candidate) 'results.json'
        $results = Get-Content $resultsPath -Raw | ConvertFrom-Json
        $results.environment.zig = '0.17.0'
        $results | ConvertTo-Json -Depth 15 | Set-Content $resultsPath -Encoding UTF8
        $arguments = @{ RepoRoot=$fixture.Root; BaselineRunPath=$fixture.Baseline; CandidateRunPath=$fixture.Candidate }
        $strict = Compare-RSTerminalVtUpgradeEvidence @arguments
        $strict.Outcome | Should Be 'fail'
        ($strict.Violations.Message -join " ") | Should Match "Environment identity 'zig'"
        $reviewed = Compare-RSTerminalVtUpgradeEvidence @arguments -ZigToolchainTransition @('0.16.0','0.17.0')
        $reviewed.Outcome | Should Be 'pass'
        ($reviewed.ZigToolchainTransition -join ',') | Should Be '0.16.0,0.17.0'
        $mismatch = Compare-RSTerminalVtUpgradeEvidence @arguments -ZigToolchainTransition @('0.16.0','0.18.0')
        $mismatch.Outcome | Should Be 'fail'
        ($mismatch.Violations.Message -join " ") | Should Match 'exact reviewed'
        { Compare-RSTerminalVtUpgradeEvidence @arguments -ZigToolchainTransition @('0.17.0') } | Should Throw 'exactly two'
        { Compare-RSTerminalVtUpgradeEvidence @arguments -ZigToolchainTransition @('0.17.0','0.17.0') } | Should Throw 'distinct'
    }

    It 'retains environment, behavior, and p95 rejection during a reviewed Zig transition' {
        $fixture = New-RSTerminalVtArchiveFixture
        $resultsPath = Join-Path (Join-Path $fixture.Root $fixture.Candidate) 'results.json'
        $results = Get-Content $resultsPath -Raw | ConvertFrom-Json
        $results.environment.zig = '0.17.0'
        $results.environment.cpu = 'Different synthetic CPU'
        $results.behavior.withoutExpectedDeltas.snapshotSha256 = '9' * 64
        $results.measurements.hostedRender.samples = @(9000) * 200
        $results.measurements.hostedRender.p50 = 9000
        $results.measurements.hostedRender.p95 = 9000
        $results.measurements.hostedRender.candidateMaximumP95 = 9900
        $results | ConvertTo-Json -Depth 15 | Set-Content $resultsPath -Encoding UTF8
        $comparison = Compare-RSTerminalVtUpgradeEvidence -RepoRoot $fixture.Root -BaselineRunPath $fixture.Baseline `
            -CandidateRunPath $fixture.Candidate -ZigToolchainTransition @('0.16.0','0.17.0')
        $comparison.Outcome | Should Be 'fail'
        $messages = $comparison.Violations.Message -join " "
        $messages | Should Match "Environment identity 'cpu'"
        $messages | Should Match 'Control behavior digests differ'
        $messages | Should Match 'candidate p95 9000 exceeds baseline ceiling 8123'
    }

    It 'finds an unchanged historical violation only in whole-inventory mode' {
        $root = New-RSArchiveContractRoot
        Invoke-RSTestFixtureGit -Arguments @('-c'; 'core.longpaths=true'; '-C'; $root; 'init'; '--quiet')
        if ($LASTEXITCODE -ne 0) {
            throw 'Failed to initialize the historical archive fixture.'
        }
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'core.longpaths'; 'true')
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.email'; 'archive-contract@example.invalid')
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.name'; 'Archive Contract')
        $relative = 'Specs\TestRuns\7d3a1247382a\FileOps\2026-07-20_205550\perf\perf_metrics.jsonl'
        $path = Join-Path $root $relative
        New-Item -ItemType Directory -Path (Split-Path -Parent $path) -Force | Out-Null
        [IO.File]::WriteAllBytes($path, [byte[]]::new(2049))
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; ($relative -replace '\\', '/'))
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'commit'; '--quiet'; '-m'; 'historical oversized archive fixture')
        if ($LASTEXITCODE -ne 0) {
            throw 'Failed to commit the historical archive fixture.'
        }

        @(Get-RSChangedTestRunArchivePaths -RepoRoot $root).Count | Should Be 0
        $result = Invoke-RSArchiveValidatorProcess -Root $root -Inventory -MaxFileBytes 2KB -MaxRunBytes 4KB
        $result.ExitCode | Should Be 1
        $result.Output | Should Match 'FileSize:.*perf_metrics\.jsonl:.*maximum is 2048 bytes'
        $result.Output | Should Not Match 'archive contract passed'
    }

    It 'retains the imported pre-contract boundary while rejecting new committed archives' {
        $fixture = New-RSArchiveMigrationFixture
        $paths = @(Get-RSArchiveMigrationFixtureInventory -Root $fixture.Root -Baseline $fixture.Baseline)
        $paths.Count | Should Be 1
        $paths[0] | Should Be $fixture.New
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths -MaxFileBytes 2KB -MaxRunBytes 4KB)
        @($violations | Where-Object Kind -eq 'FileSize').Count | Should Be 1
        $violations.Path | Should Match 'new\.raw'
        $explicit = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths @($fixture.Legacy) -MaxFileBytes 2KB -MaxRunBytes 4KB)
        @($explicit | Where-Object Kind -eq 'FileSize').Count | Should Be 1
    }

    It 'rejects committed and uncommitted edits to imported legacy evidence' {
        $fixture = New-RSArchiveMigrationFixture
        [IO.File]::WriteAllBytes((Join-Path $fixture.Root $fixture.Legacy), [byte[]]::new(2050))
        $dirty = @(Get-RSArchiveMigrationFixtureInventory -Root $fixture.Root -Baseline $fixture.Baseline)
        $dirty.Count | Should Be 2
        Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'add'; '--'; $fixture.Legacy)
        $staged = @(Get-RSArchiveMigrationFixtureInventory -Root $fixture.Root -Baseline $fixture.Baseline)
        $staged.Count | Should Be 2
        Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'commit'; '--quiet'; '-m'; 'edited legacy fixture')
        if ($LASTEXITCODE -ne 0) { throw 'Failed to commit the edited legacy fixture.' }
        $committed = @(Get-RSArchiveMigrationFixtureInventory -Root $fixture.Root -Baseline $fixture.Baseline)
        $committed.Count | Should Be 2
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $committed -MaxFileBytes 2KB -MaxRunBytes 4KB)
        @($violations | Where-Object Kind -eq 'FileSize').Count | Should Be 2
    }

    It 'validates staged and committed moves of grandfathered blobs at their new paths' {
        $fixture = New-RSArchiveMigrationFixture
        Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'config'; 'diff.renames'; 'true')
        $moved = 'Specs/TestRuns/7d3a1247382a/FileOps/2026-07-21_120000/moved.raw'
        New-Item -ItemType Directory -Path (Split-Path -Parent (Join-Path $fixture.Root $moved)) -Force | Out-Null
        Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'mv'; '--'; $fixture.Legacy; $moved)
        if ($LASTEXITCODE -ne 0) { throw 'Failed to stage the legacy evidence move.' }
        foreach ($phase in @('staged', 'committed')) {
            if ($phase -eq 'committed') {
                Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'commit'; '--quiet'; '-m'; 'moved legacy evidence fixture')
                if ($LASTEXITCODE -ne 0) { throw 'Failed to commit the legacy evidence move.' }
            }
            $paths = @(Get-RSArchiveMigrationFixtureInventory -Root $fixture.Root -Baseline $fixture.Baseline)
            $paths.Count | Should Be 2
            ($paths -contains $moved) | Should Be $true
            $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths -MaxFileBytes 2KB -MaxRunBytes 4KB)
            @($violations | Where-Object Kind -eq 'FileSize').Count | Should Be 2
            $changed = @(Get-RSChangedTestRunArchivePaths -RepoRoot $fixture.Root)
            $changed.Count | Should Be 2
            ($changed -contains $moved) | Should Be $true
        }
    }

    It 'omits only exact immutable continuation relocations from changed and inventory caps' {
        $fixture = New-RSGrandfatheredRelocationFixture
        $state = & (Get-Module TestRunArchive) {
            param($root, $commit)
            Get-RSTestRunArchiveGrandfatheredRelocationState `
                -RepoRoot $root -ExpectedSourceCommit $commit -ExpectedBaselineCommit $commit `
                -ExpectedPathCount 1 -ExpectedCurrentPathCount 0
        } $fixture.Root $fixture.Baseline
        $state.IsValid | Should Be $true
        @($state.Paths).Count | Should Be 1
        @($state.Paths)[0] | Should Be $fixture.New

        $automatedPaths = & (Get-Module TestRunArchive) {
            param($root, $commit)
            $previousSource = $script:RSTestRunArchiveRelocationSourceCommit
            $previousBaseline = $script:RSTestRunArchiveRelocationBaselineCommit
            $previousCount = $script:RSTestRunArchiveRelocationPathCount
            $previousCurrentCount = $script:RSTestRunArchiveCurrentRelocationPathCount
            try {
                $script:RSTestRunArchiveRelocationSourceCommit = $commit
                $script:RSTestRunArchiveRelocationBaselineCommit = $commit
                $script:RSTestRunArchiveRelocationPathCount = 1
                $script:RSTestRunArchiveCurrentRelocationPathCount = 0
                return [pscustomobject]@{
                    Changed = @(Get-RSChangedTestRunArchivePaths -RepoRoot $root)
                    Inventory = @(Get-RSTestRunArchiveInventoryPaths -RepoRoot $root)
                }
            } finally {
                $script:RSTestRunArchiveRelocationSourceCommit = $previousSource
                $script:RSTestRunArchiveRelocationBaselineCommit = $previousBaseline
                $script:RSTestRunArchiveRelocationPathCount = $previousCount
                $script:RSTestRunArchiveCurrentRelocationPathCount = $previousCurrentCount
            }
        } $fixture.Root $fixture.Baseline
        @($automatedPaths.Changed).Count | Should Be 0
        @($automatedPaths.Inventory).Count | Should Be 0
        $explicit = @(Get-RSTestRunArchivePathsForRuns -RepoRoot $fixture.Root -RunPath @(
                Join-Path $fixture.Root 'Specs\TestRuns\4cb089111a23\Continuation\c1'))
        $explicit.Count | Should Be 1
        ($explicit[0] -replace '\\', '/') | Should Be $fixture.New
        @((Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $explicit -MaxFileBytes 1).Kind |
            Where-Object { $_ -eq 'FileSize' }).Count | Should Be 1
    }

    It 'uses only an ancestral published snapshot when the implicit legacy baseline is missing' {
        $fixture = New-RSGrandfatheredRelocationFixture
        $missing = '1111111111111111111111111111111111111111'
        $manifest = Get-Content -LiteralPath $fixture.Manifest -Raw | ConvertFrom-Json
        $manifest.test_run_archive_baseline_commit = $missing
        $manifest.entries[0].baseline_commit = $missing
        [IO.File]::WriteAllText($fixture.Manifest, ($manifest | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
        $head = (Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'rev-parse'; 'HEAD')).Trim()
        $tree = (Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'rev-parse'; "$($fixture.Baseline)^{tree}")).Trim()
        $unrelated = (Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'commit-tree'; $tree; '-m'; 'unrelated identical snapshot')).Trim()
        if ($LASTEXITCODE -ne 0) { throw 'Failed to create unrelated snapshot fixture.' }
        $results = & (Get-Module TestRunArchive) {
            param($root, $source, $missingCommit, $headCommit, $unrelatedCommit)
            $oldBaseline = $script:RSTestRunArchiveRelocationBaselineCommit
            $oldImported = $script:RSTestRunArchiveImportedBaselineCommit
            try {
                $script:RSTestRunArchiveRelocationBaselineCommit = $missingCommit
                $script:RSTestRunArchiveImportedBaselineCommit = $source
                $positive = Get-RSTestRunArchiveGrandfatheredRelocationState -RepoRoot $root -ExpectedSourceCommit $source -ExpectedPathCount 1 -ExpectedCurrentPathCount 0
                $explicit = Get-RSTestRunArchiveGrandfatheredRelocationState -RepoRoot $root -ExpectedSourceCommit $source -ExpectedBaselineCommit $missingCommit -ExpectedPathCount 1 -ExpectedCurrentPathCount 0
                $script:RSTestRunArchiveImportedBaselineCommit = '2222222222222222222222222222222222222222'
                $absent = Get-RSTestRunArchiveGrandfatheredRelocationState -RepoRoot $root -ExpectedSourceCommit $source -ExpectedPathCount 1 -ExpectedCurrentPathCount 0
                $script:RSTestRunArchiveImportedBaselineCommit = $headCommit
                $wrongTree = Get-RSTestRunArchiveGrandfatheredRelocationState -RepoRoot $root -ExpectedSourceCommit $source -ExpectedPathCount 1 -ExpectedCurrentPathCount 0
                $script:RSTestRunArchiveImportedBaselineCommit = $unrelatedCommit
                $unrelated = Get-RSTestRunArchiveGrandfatheredRelocationState -RepoRoot $root -ExpectedSourceCommit $source -ExpectedPathCount 1 -ExpectedCurrentPathCount 0
                [pscustomobject]@{ Positive=$positive; Explicit=$explicit; Absent=$absent; WrongTree=$wrongTree; Unrelated=$unrelated }
            } finally {
                $script:RSTestRunArchiveRelocationBaselineCommit = $oldBaseline
                $script:RSTestRunArchiveImportedBaselineCommit = $oldImported
            }
        } $fixture.Root $fixture.Baseline $missing $head $unrelated
        $results.Positive.IsValid | Should Be $true
        @($results.Positive.Paths).Count | Should Be 1
        foreach ($failure in @($results.Explicit, $results.Absent, $results.WrongTree, $results.Unrelated)) {
            $failure.IsValid | Should Be $false
            @($failure.Paths).Count | Should Be 0
        }
    }

    It 'rejects changed bytes, duplicate old copies, mode drift, and unreviewed relocation siblings' {
        foreach ($mutation in @('bytes', 'duplicate', 'mode', 'sibling')) {
            $fixture = New-RSGrandfatheredRelocationFixture
            if ($mutation -eq 'bytes') {
                [IO.File]::WriteAllText($fixture.NewFull, 'changed historical bytes')
            } elseif ($mutation -eq 'duplicate') {
                $oldFull = Join-Path $fixture.Root ($fixture.Old -replace '/', '\')
                New-Item -ItemType Directory -Path (Split-Path -Parent $oldFull) -Force | Out-Null
                [IO.File]::WriteAllText($oldFull, 'duplicate old copy')
            } elseif ($mutation -eq 'mode') {
                $manifest = Get-Content -LiteralPath $fixture.Manifest -Raw | ConvertFrom-Json
                $manifest.entries[0].mode = '100755'
                [IO.File]::WriteAllText($fixture.Manifest, ($manifest | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
            } else {
                $sibling = Join-Path $fixture.Root 'Specs\TestRuns\4cb089111a23\Continuation\c1\unreviewed.txt'
                [IO.File]::WriteAllText($sibling, 'unreviewed sibling')
            }
            $state = & (Get-Module TestRunArchive) {
                param($root, $commit)
                Get-RSTestRunArchiveGrandfatheredRelocationState `
                    -RepoRoot $root -ExpectedSourceCommit $commit -ExpectedBaselineCommit $commit `
                    -ExpectedPathCount 1 -ExpectedCurrentPathCount 0
            } $fixture.Root $fixture.Baseline
            $state.IsValid | Should Be $false
            @($state.Paths).Count | Should Be 0
            @($state.Errors).Count | Should BeGreaterThan 0
        }
    }

    It 'batches worktree and index identity reads while retaining byte, stage, and mode rejection' {
        $root = New-RSArchiveContractRoot
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'init'; '--quiet'; '--initial-branch=main')
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'core.autocrlf'; 'false')
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.email'; 'archive-batch@example.invalid')
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'config'; 'user.name'; 'Archive Batch')
        [IO.File]::WriteAllText((Join-Path $root '.gitattributes'), "*.txt text`n*.raw -text`n", [Text.UTF8Encoding]::new($false))
        $textPath = 'Specs/TestRuns/batch-fixture/text.txt'
        $rawPath = 'Specs/TestRuns/batch-fixture/raw.raw'
        foreach ($path in @($textPath, $rawPath)) {
            New-Item -ItemType Directory -Path (Split-Path -Parent (Join-Path $root $path)) -Force | Out-Null
        }
        [IO.File]::WriteAllBytes((Join-Path $root $textPath), [Text.Encoding]::UTF8.GetBytes("normalized text`r`n"))
        [IO.File]::WriteAllBytes((Join-Path $root $rawPath), [Text.Encoding]::UTF8.GetBytes("raw bytes`r`n"))
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; '.gitattributes'; $textPath; $rawPath)
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'commit'; '--quiet'; '-m'; 'create batched identity fixture')
        if ($LASTEXITCODE -ne 0) { throw 'Failed to commit the batched archive identity fixture.' }
        $textTree = (Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'ls-tree'; 'HEAD'; '--'; $textPath)).Trim()
        $rawTree = (Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'ls-tree'; 'HEAD'; '--'; $rawPath)).Trim()
        $textBlob = [regex]::Match($textTree, '^[0-7]{6} blob (?<oid>[0-9a-f]{40,64})\t').Groups['oid'].Value
        $rawBlob = [regex]::Match($rawTree, '^[0-7]{6} blob (?<oid>[0-9a-f]{40,64})\t').Groups['oid'].Value
        $snapshot = & (Get-Module TestRunArchive) {
            param($FixtureRoot, $Paths)
            [pscustomobject]@{
                Worktree = Get-RSTestRunArchiveWorktreeBlobMap -RepoRoot $FixtureRoot -Path $Paths
                Index = Get-RSTestRunArchiveIndexStageMap -RepoRoot $FixtureRoot -Path $Paths
            }
        } $root @($textPath, $rawPath)
        $snapshot.Worktree[$textPath] | Should Be $textBlob
        $snapshot.Worktree[$rawPath] | Should Be $rawBlob
        $snapshot.Index[$textPath].Count | Should Be 1
        $snapshot.Index[$textPath][0].Stage | Should Be 0
        $snapshot.Index[$textPath][0].Mode | Should Be '100644'
        $snapshot.Index[$textPath][0].Blob | Should Be $textBlob

        [IO.File]::WriteAllBytes((Join-Path $root $textPath), [Text.Encoding]::UTF8.GetBytes("changed text`r`n"))
        $changed = & (Get-Module TestRunArchive) {
            param($FixtureRoot, $Path)
            Get-RSTestRunArchiveWorktreeBlobMap -RepoRoot $FixtureRoot -Path @($Path)
        } $root $textPath
        ($changed[$textPath] -cne $textBlob) | Should Be $true
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'add'; '--'; $textPath)
        $changedIndex = & (Get-Module TestRunArchive) {
            param($FixtureRoot, $Path)
            Get-RSTestRunArchiveIndexStageMap -RepoRoot $FixtureRoot -Path @($Path)
        } $root $textPath
        ($changedIndex[$textPath][0].Blob -cne $textBlob) | Should Be $true
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'update-index'; '--chmod=+x'; '--'; $rawPath)
        $modeDrift = & (Get-Module TestRunArchive) {
            param($FixtureRoot, $Path)
            Get-RSTestRunArchiveIndexStageMap -RepoRoot $FixtureRoot -Path @($Path)
        } $root $rawPath
        $modeDrift[$rawPath][0].Mode | Should Be '100755'
        Invoke-RSTestFixtureGit -Arguments @('-C'; $root; 'update-index'; '--force-remove'; '--'; $rawPath)
        $missingIndex = & (Get-Module TestRunArchive) {
            param($FixtureRoot, $Path)
            Get-RSTestRunArchiveIndexStageMap -RepoRoot $FixtureRoot -Path @($Path)
        } $root $rawPath
        $missingIndex.ContainsKey($rawPath) | Should Be $false
    }

    It 'keeps the exact stock-Windows relocation map within path limits and current archive caps' {
        $manifest = Get-Content -LiteralPath (Join-Path $repoRoot 'Specs\Testing\ProtectedPathRelocations.json') -Raw | ConvertFrom-Json
        @($manifest.entries).Count | Should Be 3002
        @($manifest.entries | Where-Object class -eq 'protected-done').Count | Should Be 596
        @($manifest.entries | Where-Object class -eq 'test-run-grandfathered').Count | Should Be 1394
        $currentEntries = @($manifest.entries | Where-Object class -eq 'test-run-current-contract')
        $currentEntries.Count | Should Be 1012
        (($manifest.entries | Measure-Object { $_.new_path.Length } -Maximum).Maximum) | Should BeLessThan 201

        $state = & (Get-Module TestRunArchive) {
            param($Root)
            Get-RSTestRunArchiveGrandfatheredRelocationState -RepoRoot $Root
        } $repoRoot
        $state.IsValid | Should Be $true
        @($state.Paths).Count | Should Be 1394

        $inventory = @(Get-RSTestRunArchiveInventoryPaths -RepoRoot $repoRoot)
        foreach ($entry in $currentEntries) {
            ($inventory -contains $entry.new_path) | Should Be $true
            (@($state.Paths) -contains $entry.new_path) | Should Be $false
        }
        $sizeViolations = @(Get-RSTestRunArchiveViolations -RepoRoot $repoRoot -Paths @($currentEntries | ForEach-Object new_path) |
            Where-Object { $_.Kind -eq 'FileSize' -or $_.Kind -eq 'RunSize' })
        $sizeViolations.Count | Should Be 0

        $tracked = @(Invoke-RSTestFixtureGit -Arguments @('-C'; $repoRoot; 'ls-files'))
        if ($LASTEXITCODE -ne 0) { throw 'Failed to inspect the effective tracked path set.' }
        (($tracked | Measure-Object Length -Maximum).Maximum) | Should BeLessThan 201
    }

    It 'fails closed when an imported baseline object is present but is not an ancestor' {
        $fixture = New-RSArchiveMigrationFixture
        $tree = (Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'rev-parse'; 'HEAD^{tree}')).Trim()
        $unrelated = (Invoke-RSTestFixtureGit -Arguments @('-C'; $fixture.Root; 'commit-tree'; $tree; '-m'; 'unrelated parentless fixture')).Trim()
        if ($LASTEXITCODE -ne 0) { throw 'Failed to create the unrelated baseline object.' }
        $paths = @(Get-RSArchiveMigrationFixtureInventory -Root $fixture.Root -Baseline $unrelated)
        $paths.Count | Should Be 2
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths -MaxFileBytes 2KB -MaxRunBytes 4KB)
        @($violations | Where-Object Kind -eq 'FileSize').Count | Should Be 2
    }

    It 'checks committed branch evidence against origin main in a history-free import' {
        $fixture = New-RSArchiveMigrationFixture
        $paths = @(Get-RSChangedTestRunArchivePaths -RepoRoot $fixture.Root)
        $paths.Count | Should Be 1
        $paths[0] | Should Be $fixture.New
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $fixture.Root -Paths $paths -MaxFileBytes 2KB -MaxRunBytes 4KB)
        @($violations | Where-Object Kind -eq 'FileSize').Count | Should Be 1
    }

    It 'rejects a newly produced oversized run before staging and never prints a green closeout' {
        $root = New-RSArchiveContractRoot
        $relativeRun = 'Specs\TestRuns\7d3a1247382a\FileOps\2026-08-09_120000'
        $run = Join-Path $root $relativeRun
        New-Item -ItemType Directory -Path $run -Force | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $run 'new.raw'), [byte[]]::new(2049))

        $result = Invoke-RSArchiveValidatorProcess -Root $root -RunPath $run -MaxFileBytes 2KB -MaxRunBytes 4KB
        $result.ExitCode | Should Be 1
        $result.Output | Should Match 'FileSize:.*new\.raw:.*maximum is 2048 bytes'
        $result.Output | Should Not Match 'archive contract passed'
    }

    It 'retains a digest-bound compact summary and the behavioral results supporting the archived claim' -Skip:(-not $fileOpsSummaryArchivePresent) {
        $relativeRun = 'Specs\TestRuns\7d3a1247382a\FileOps\2026-07-20_205550'
        $run = Join-Path $repoRoot $relativeRun
        $summaryPath = Join-Path $run 'perf\perf_metrics_summary.json'
        $readmePath = Join-Path $run 'README.md'
        $rawPath = Join-Path $run 'perf\perf_metrics.jsonl'

        (Test-Path -LiteralPath $rawPath) | Should Be $false
        (Test-Path -LiteralPath $summaryPath -PathType Leaf) | Should Be $true
        (Test-Path -LiteralPath $readmePath -PathType Leaf) | Should Be $true
        $summary = Get-Content -LiteralPath $summaryPath -Raw | ConvertFrom-Json
        $summary.compaction.originalSourceBytes | Should Be 7009000
        $summary.compaction.originalRunBytes | Should Be 7067986
        $summary.compaction.originalSourceSha256 | Should Be '6ce75a44c2d7cae22d1e5ab15fefb6aec334585e54856ce7ad33217bbcee446f'
        $summary.compaction.originalRowCount | Should Be 17190
        $summary.behavioralResult.passed | Should Be 47
        $summary.behavioralResult.failed | Should Be 0
        @($summary.representativeMetrics).Count | Should Be 6

        $readme = Get-Content -LiteralPath $readmePath -Raw
        $readme | Should Match '47 passed / 0 failed / 0 skipped'
        $readme | Should Match 'Microsoft Drive'
        ($readme -replace '\*', '') | Should Match 'does not\s+claim live Microsoft Graph coverage'

        $paths = @(Get-RSTestRunArchivePathsForRuns -RepoRoot $repoRoot -RunPath @($relativeRun))
        @(Get-RSTestRunArchiveViolations -RepoRoot $repoRoot -Paths $paths).Count | Should Be 0
    }

    It 'keeps the current changed archive set within the contract' {
        $paths = @(Get-RSChangedTestRunArchivePaths -RepoRoot $repoRoot)
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $repoRoot -Paths $paths)
        if ($violations.Count -ne 0) {
            throw (($violations | ForEach-Object { "$($_.Kind): $($_.Path): $($_.Message)" }) -join [Environment]::NewLine)
        }
    }

    It 'keeps the complete checked-in archive inventory within the contract' -Skip:(-not $checkedInInventoryPresent) {
        $paths = @(Get-RSTestRunArchiveInventoryPaths -RepoRoot $repoRoot)
        $paths.Count | Should BeGreaterThan 0
        $violations = @(Get-RSTestRunArchiveViolations -RepoRoot $repoRoot -Paths $paths)
        if ($violations.Count -ne 0) {
            throw (($violations | ForEach-Object { "$($_.Kind): $($_.Path): $($_.Message)" }) -join [Environment]::NewLine)
        }
    }
}

function Write-RSArchiveStagingFailureDiagnosticForTest {
    param([string]$Fixture, $Staged)
    if ($Staged.ExitCode -eq 0) { return }
    # Exact fixture failure only: no new child, input payload, global config or
    # environment dump. Diagnostic failure must not replace the original assertion.
    try {
        [void](Assert-RSTestSandboxContainedPath -TestRoot $env:REDSALAMANDER_TEST_ROOT -Path $Fixture -RequireDescendant)
        $stderr = [string]$Staged.ErrorText
        $tailLimit = 2048
        $local = [ordered]@{}
        $localError = $null
        try {
            $section = ''
            foreach ($line in [IO.File]::ReadAllLines((Join-Path $Fixture '.git/config'))) {
                if ($line -match '^\s*\[(?<section>[^]]+)\]\s*$') { $section = $Matches.section; continue }
                if ($section -ieq 'core' -and $line -match '^\s*(?<name>autocrlf|longpaths|safecrlf|eol|ignorecase|symlinks|filemode)\s*=\s*(?<value>.*?)\s*$') {
                    $local[$Matches.name.ToLowerInvariant()] = $Matches.value
                }
            }
        } catch [System.Exception] { $localError = $_.Exception.GetType().FullName }
        $flags = [ordered]@{}
        foreach ($name in @('GIT_CONFIG_COUNT','GIT_CONFIG_NOSYSTEM','GIT_OPTIONAL_LOCKS','GIT_FLUSH','GIT_TERMINAL_PROMPT')) {
            $value = [Environment]::GetEnvironmentVariable($name, 'Process')
            $flags[$name] = if ($null -eq $value -or $value -match '^(?:[0-9]{1,9}|true|false)$') { $value } else { '<unexpected non-scalar>' }
        }
        $gitProbe = [ordered]@{provenance='Get-Command Application probe; not the failed process image identity'}
        try {
            $git = @(Get-Command git.exe -CommandType Application -ErrorAction Stop)[0].Source
            $gitProbe.path = $git
            $gitProbe.sha256 = (Get-FileHash -LiteralPath $git -Algorithm SHA256).Hash.ToLowerInvariant()
        } catch [System.Exception] { $gitProbe.error_type = $_.Exception.GetType().FullName }
        $record = [ordered]@{
            schema = 'red-salamander.archive-fixture-staging-failure.v1'
            exit_code = [int]$Staged.ExitCode
            argv = @('-C',$Fixture,'add','--all')
            stdin_bound = $false
            fixture = $Fixture
            fixture_length = $Fixture.Length
            stderr_length = $stderr.Length
            stderr_tail = $stderr.Substring([Math]::Max(0, $stderr.Length - $tailLimit))
            local_core_config = $local
            local_config_error_type = $localError
            git_flags = $flags
            git_application_probe = $gitProbe
        }
        [IO.File]::WriteAllText((Join-Path $Fixture 'staging-failure.json'), ($record | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
        Write-Host "Archive fixture staging failed: exit $($Staged.ExitCode); stderr $($stderr.Length) characters; bounded diagnostic retained in staging-failure.json."
        Write-Host $record.stderr_tail
    } catch [System.Exception] {
        Write-Host "Archive fixture staging diagnostic unavailable: $($_.Exception.GetType().FullName). Original exit assertion remains required."
    }
}

Describe 'Engine-free archive metadata transport' {
    It 'drains large stderr and preserves ordered UTF8 stdin hashing and archive errors' {
        $fixture=New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'ps' -Case ('ar-'+[guid]::NewGuid().ToString('N'))
        $copy=Join-Path $fixture 'ArchiveBootstrap.psm1'
        Copy-Item -LiteralPath (Join-Path $repoRoot 'Tools/Modules/Testing/TestRunArchive.psm1') -Destination $copy
        Copy-Item -LiteralPath (Join-Path $repoRoot 'Tools/Modules/Testing/GitMetadataCapture.psm1') -Destination (Join-Path $fixture 'GitMetadataCapture.psm1')
        $module=Import-Module $copy -PassThru -Scope Local -Prefix ArchiveBootstrap
        $savedConsoleEncoding=[Console]::OutputEncoding
        try {
            (Test-Path (Join-Path $fixture '.ci-engine'))|Should Be $false
            $init=& $module {param($root)Invoke-RSTestRunArchiveGitCapture -Root $root -Arguments @('init','--quiet')} $fixture
            $init.ExitCode|Should Be 0
            $config=& $module {param($root)Invoke-RSTestRunArchiveGitCapture -Root $root -Arguments @('config','core.autocrlf','true')} $fixture
            $config.ExitCode|Should Be 0
            $paths=@(0..799|ForEach-Object {('fixture-{0:0000}-' -f $_)+('x'*90)+'.txt'})
            $paths[0]='fixture-é雪.txt'
            # This case qualifies transport pipes and hashing, not Git long-path support.
            # Bound only fixture housing; keep every generated relative filename and payload.
            $maximumNativePathLength=($paths|ForEach-Object {[IO.Path]::GetFullPath((Join-Path $fixture $_)).Length}|Measure-Object -Maximum).Maximum
            ($maximumNativePathLength -lt 260)|Should Be $true
            foreach($path in $paths){[IO.File]::WriteAllText((Join-Path $fixture $path),('payload'+[char]10),[Text.UTF8Encoding]::new($false))}
            $staged=& $module {param($root)Invoke-RSTestRunArchiveGitCapture -Root $root -Arguments @('add','--all')} $fixture
            if ($staged.ExitCode -ne 0) { Write-RSArchiveStagingFailureDiagnosticForTest -Fixture $fixture -Staged $staged }
            $staged.ExitCode|Should Be 0
            ($staged.ErrorText.Length -gt 65536)|Should Be $true
            foreach($encoding in @([Text.Encoding]::GetEncoding(437),[Text.UTF8Encoding]::new($false))) {
                [Console]::OutputEncoding=$encoding
                $listed=& $module {param($root)Invoke-RSTestRunArchiveGitCapture -Root $root -Arguments @('-c','core.quotepath=false','ls-files','--cached')} $fixture
                ($listed.Output -ccontains $paths[0])|Should Be $true
                [Console]::OutputEncoding.CodePage|Should Be $encoding.CodePage
            }
            $hashes=& $module {param($root,$paths)Invoke-RSTestRunArchiveGitCapture -Root $root -Arguments @('hash-object','--stdin-paths') -InputLines $paths} $fixture $paths
            $hashes.ExitCode|Should Be 0
            $hashes.Output.Count|Should Be $paths.Count
            $map=& $module {param($root,$paths)Get-RSTestRunArchiveWorktreeBlobMap -RepoRoot $root -Path $paths} $fixture $paths
            $map.Count|Should Be $paths.Count
            for($i=0;$i -lt $paths.Count;$i++){ $map[$paths[$i]]|Should Be $hashes.Output[$i] }
            $failure=& $module {param($root)Invoke-RSTestRunArchiveGitCapture -Root $root -Arguments @('rev-parse','--verify','missing-object')} $fixture
            ($failure.ExitCode -ne 0)|Should Be $true
            $failure.Output.Count|Should Be 0
            ($failure.ErrorText.Length -gt 0)|Should Be $true
            $failed=$false
            try {& $module {param($root)Get-RSTestRunArchiveWorktreeBlobMap -RepoRoot $root -Path @('missing-file')} $fixture}
            catch {$failed=$_.Exception.Message -ceq 'Git worktree hash batch failed or returned an incomplete result.'}
            $failed|Should Be $true
        } finally {[Console]::OutputEncoding=$savedConsoleEncoding;Remove-Module $module}
    }
    It 'keeps the legal newline-path fallback literal and out of the stdin path protocol' {
        $fixture=New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('archive-newline-'+[guid]::NewGuid().ToString('N'))
        $copy=Join-Path $fixture 'ArchiveNewline.psm1'
        Copy-Item -LiteralPath (Join-Path $repoRoot 'Tools/Modules/Testing/TestRunArchive.psm1') -Destination $copy
        Copy-Item -LiteralPath (Join-Path $repoRoot 'Tools/Modules/Testing/GitMetadataCapture.psm1') -Destination (Join-Path $fixture 'GitMetadataCapture.psm1')
        $module=Import-Module $copy -PassThru -Scope Local -Prefix ArchiveNewline
        try {
            $audit=& $module {
                param($root)
                $original=(Get-Command Invoke-RSTestRunArchiveGitCapture).ScriptBlock
                $script:archiveNewlineCall=$null
                function script:Invoke-RSTestRunArchiveGitCapture {
                    param($Root,$Arguments,$InputLines)
                    if($PSBoundParameters.ContainsKey('InputLines')){throw 'Newline path entered stdin protocol.'}
                    $script:archiveNewlineCall=@($Arguments)
                    $global:LASTEXITCODE=0
                    return [pscustomobject]@{ExitCode=0;Output=@('a'*40);ErrorText=''}
                }
                try {
                    $path='line'+[char]10+'name.txt'
                    $map=Get-RSTestRunArchiveWorktreeBlobMap -RepoRoot $root -Path @($path)
                    return [pscustomobject]@{Arguments=$script:archiveNewlineCall;Path=$path;Hash=$map[$path]}
                } finally {Set-Item Function:script:Invoke-RSTestRunArchiveGitCapture -Value $original}
            } $fixture
            $audit.Arguments.Count|Should Be 4
            $audit.Arguments[0]|Should Be 'hash-object'
            $audit.Arguments[1]|Should Be ('--path='+$audit.Path)
            $audit.Arguments[2]|Should Be '--'
            $audit.Arguments[3]|Should Be $audit.Path
            $audit.Hash|Should Be ('a'*40)
        } finally {Remove-Module $module}
    }
    It 'retains only bounded staging failure facts and leaves successful staging untouched' {
        $fixture=New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('archive-diagnostic-'+[guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory((Join-Path $fixture '.git'))
        [IO.File]::WriteAllText((Join-Path $fixture '.git/config'), "[core]`nautocrlf = true`nlongpaths = false`n[http]`nextraHeader = private-config-not-recorded`n", [Text.UTF8Encoding]::new($false))
        $file=Join-Path $fixture 'staging-failure.json'
        Write-RSArchiveStagingFailureDiagnosticForTest -Fixture $fixture -Staged ([pscustomobject]@{ExitCode=0;Output=@('private-output-not-recorded');ErrorText=''})
        (Test-Path -LiteralPath $file)|Should Be $false
        $saved=[Environment]::GetEnvironmentVariable('GIT_OPTIONAL_LOCKS','Process')
        try {
            $env:GIT_OPTIONAL_LOCKS='0'
            $stderr=('x'*70000)+'bounded-final-error'
            Write-RSArchiveStagingFailureDiagnosticForTest -Fixture $fixture -Staged ([pscustomobject]@{ExitCode=128;Output=@('private-output-not-recorded');ErrorText=$stderr})
            $text=[IO.File]::ReadAllText($file)
            $proof=$text|ConvertFrom-Json
            $proof.exit_code|Should Be 128
            ($proof.argv -join '|')|Should Be ('-C|'+$fixture+'|add|--all')
            $proof.stdin_bound|Should Be $false
            $proof.stderr_length|Should Be $stderr.Length
            $proof.stderr_tail.Length|Should Be 2048
            $proof.stderr_tail.EndsWith('bounded-final-error')|Should Be $true
            $proof.local_core_config.autocrlf|Should Be 'true'
            $proof.local_core_config.longpaths|Should Be 'false'
            $proof.git_flags.GIT_OPTIONAL_LOCKS|Should Be '0'
            @($proof.git_flags.PSObject.Properties).Count|Should Be 5
            $proof.git_application_probe.sha256|Should Match '^[0-9a-f]{64}$'
            $text|Should Not Match 'private-config-not-recorded|private-output-not-recorded'
        } finally {[Environment]::SetEnvironmentVariable('GIT_OPTIONAL_LOCKS',$saved,'Process')}
    }
    It 'retains the primary staging failure when local metadata is unavailable and omits opaque Git values' {
        $fixture=New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('archive-diagnostic-missing-'+[guid]::NewGuid().ToString('N'))
        $saved=[Environment]::GetEnvironmentVariable('GIT_CONFIG_COUNT','Process')
        try {
            $env:GIT_CONFIG_COUNT='private-opaque-not-recorded'
            Write-RSArchiveStagingFailureDiagnosticForTest -Fixture $fixture -Staged ([pscustomobject]@{ExitCode=128;ErrorText='primary-error'})
            $text=[IO.File]::ReadAllText((Join-Path $fixture 'staging-failure.json'))
            $proof=$text|ConvertFrom-Json
            $proof.exit_code|Should Be 128
            $proof.stderr_length|Should Be 13
            $proof.stderr_tail|Should Be 'primary-error'
            $proof.local_config_error_type|Should Not BeNullOrEmpty
            $proof.git_flags.GIT_CONFIG_COUNT|Should Be '<unexpected non-scalar>'
            $text|Should Not Match 'private-opaque-not-recorded'
        } finally {[Environment]::SetEnvironmentVariable('GIT_CONFIG_COUNT',$saved,'Process')}
    }
}
