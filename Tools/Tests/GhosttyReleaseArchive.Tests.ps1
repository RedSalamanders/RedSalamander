Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Import-Module (Join-Path $repoRoot 'Tools\TerminalEngine\GhosttyReleaseArchive.psm1') -Force

function New-RSGhosttyReleaseArchiveFixture {
    param([string]$Root, [string]$VersionFile = '1.0.2', [switch]$GitMetadata, [switch]$MissingVersionFile)

    $build = Join-Path $Root '.build'
    $sourceName = 'libghostty-vt-1.0.2'
    $bundleName = 'libghostty-vt-1.0.2-deps'
    $sourceRoot = Join-Path $build $sourceName
    $packageRoot = Join-Path (Join-Path $build $bundleName) 'aropkg'
    [void][IO.Directory]::CreateDirectory($sourceRoot)
    [void][IO.Directory]::CreateDirectory($packageRoot)
    if (-not $MissingVersionFile) {
        [IO.File]::WriteAllText((Join-Path $sourceRoot 'LIB_VERSION'), $VersionFile)
    }
    [IO.File]::WriteAllText((Join-Path $sourceRoot 'build.zig'), 'fixture')
    [IO.File]::WriteAllText((Join-Path $packageRoot 'LICENSE'), 'fixture license')
    if ($GitMetadata) {
        [void][IO.Directory]::CreateDirectory((Join-Path $sourceRoot '.git'))
    }
    foreach ($name in @($sourceName, $bundleName)) {
        & tar.exe -czf (Join-Path $build "$name.tar.gz") -C $build $name
        if ($LASTEXITCODE -ne 0) { throw "Cannot create archive fixture: $name" }
    }
    $source = Join-Path $build "$sourceName.tar.gz"
    $bundle = Join-Path $build "$bundleName.tar.gz"
    return @{
        RepoRoot = $Root
        SourceArchivePath = $source
        DependencyArchivePath = $bundle
        DestinationRoot = Join-Path $build 'expanded'
        Release = @{
            version = '1.0.2'
            tag = 'vt-1.0.2'
            source = @{
                internalRoot = $sourceName
                sha256 = (Get-FileHash -LiteralPath $source).Hash.ToLowerInvariant()
                inventorySha256 = '6679fe143ebc5a549e37fcd7dfd977d3a6930daa6fd2b47fd99c34170911917a'
            }
            dependencyBundle = @{
                internalRoot = $bundleName
                sha256 = (Get-FileHash -LiteralPath $bundle).Hash.ToLowerInvariant()
                inventorySha256 = '4da273cbbdf42b2ed8f9b15378e36278405689ab8b12d45e3e85099d0dea92d3'
            }
            packages = @(@{
                packageName = 'aropkg'
                inventorySha256 = '16f5843e5399f285e1d792e33cd4d6f7fa555f628010ab87e16bb21d4b338530'
                licenses = @(@{
                    path = 'LICENSE'
                    sha256 = '20e2adbd8bf0da66031f56b084da95de2088fb6fa41a05a8174c6f6a027563fc'
                })
            })
        }
    }
}

Describe 'Ghostty independent release archive staging' {
    It 'materializes the exact offline package and applies the exact reviewed overlay' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'archive-ok')
        $staged = Expand-RSGhosttyReleaseArchiveInputs @fixture
        $staged.Version | Should Be '1.0.2'
        [IO.File]::ReadAllText((Join-Path $staged.PackageRoot 'aropkg\LICENSE')) | Should Be 'fixture license'
        [IO.File]::ReadAllText((Join-Path $staged.SourceRoot 'build.zig')) | Should Be 'fixture'

        $relativePatch = 'Tools/TerminalEngine/Patches/fixture.patch'
        $patch = Join-Path $fixture.RepoRoot $relativePatch
        [void][IO.Directory]::CreateDirectory((Split-Path -Parent $patch))
        $patchLines = @(
            'diff --git a/build.zig b/build.zig',
            '--- a/build.zig',
            '+++ b/build.zig',
            '@@ -1 +1 @@',
            '-fixture',
            '\ No newline at end of file',
            '+patched',
            '\ No newline at end of file'
        )
        [IO.File]::WriteAllText($patch, ($patchLines -join "`n") + "`n")
        $fixture.Release.overlay = @{
            path = $relativePatch
            normalizedTextSha256 = (Get-FileHash -LiteralPath $patch).Hash.ToLowerInvariant()
            inventorySha256 = '65133290ff75372b4a3ee8a01a074c81fde809b25afbde2123ed1f8a84fe05b1'
        }

        Set-RSGhosttyReleaseArchiveOverlay -RepoRoot $fixture.RepoRoot -Release $fixture.Release -SourceRoot $staged.SourceRoot
        [IO.File]::ReadAllText((Join-Path $staged.SourceRoot 'build.zig')) | Should Be 'patched'
        { Set-RSGhosttyReleaseArchiveOverlay -RepoRoot $fixture.RepoRoot -Release $fixture.Release -SourceRoot $staged.SourceRoot } |
            Should Throw 'Ghostty release member inventory mismatch'
    }

    It 'binds each retained member and the pruned path set to the exact Git tag object' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'git-reference')
        $gitWorkTree = Join-Path $fixture.RepoRoot '.build\git-fixture'
        [void][IO.Directory]::CreateDirectory($gitWorkTree)
        & git -C $gitWorkTree init --quiet
        if ($LASTEXITCODE -ne 0) { throw 'Cannot initialize the Git release fixture.' }
        [IO.File]::WriteAllText((Join-Path $gitWorkTree 'build.zig'), 'fixture')
        [IO.File]::WriteAllText((Join-Path $gitWorkTree 'pruned.txt'), 'packaging omission')
        & git -C $gitWorkTree add -- build.zig pruned.txt
        if ($LASTEXITCODE -ne 0) { throw 'Cannot stage the Git release fixture.' }
        & git -C $gitWorkTree -c user.email=release@example.invalid -c user.name=ReleaseFixture -c commit.gpgsign=false commit --quiet -m fixture
        if ($LASTEXITCODE -ne 0) { throw 'Cannot commit the Git release fixture.' }
        & git -C $gitWorkTree -c user.email=release@example.invalid -c user.name=ReleaseFixture -c tag.gpgsign=false tag -a vt-1.0.2 -m fixture
        if ($LASTEXITCODE -ne 0) { throw 'Cannot tag the Git release fixture.' }
        $ids = @(& git -C $gitWorkTree rev-parse 'refs/tags/vt-1.0.2^{tag}' 'HEAD^{commit}' 'HEAD^{tree}')
        if ($LASTEXITCODE -ne 0 -or $ids.Count -ne 3) { throw 'Cannot read the Git release fixture identities.' }
        $fixture.Release.upstreamTagObject = $ids[0]
        $fixture.Release.upstreamCommit = $ids[1]
        $fixture.Release.upstreamTree = $ids[2]
        $names = [Text.Encoding]::UTF8.GetBytes("pruned.txt`n")
        $fixture.Release.gitPruning = @{
            matchedFiles = 1
            omittedPaths = 1
            omittedPathsSha256 = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($names)).ToLowerInvariant()
        }

        $staged = Expand-RSGhosttyReleaseArchiveInputs @fixture
        $compare = @{
            RepoRoot = $fixture.RepoRoot
            Release = $fixture.Release
            UpstreamGitPath = Join-Path $gitWorkTree '.git'
            SourceRoot = $staged.SourceRoot
        }
        Confirm-RSGhosttyReleaseGitMembers @compare
        $fixture.Release.gitPruning.omittedPathsSha256 = 'f' * 64
        { Confirm-RSGhosttyReleaseGitMembers @compare } | Should Throw 'Git pruning differs'
        $fixture.Release.upstreamTagObject = 'f' * 40
        { Confirm-RSGhosttyReleaseGitMembers @compare } | Should Throw 'tag, commit, or tree differs'
    }


    It 'rejects a Ghostty application tag' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'app-tag')
        $fixture.Release.tag = 'v1.0.2'
        { Expand-RSGhosttyReleaseArchiveInputs @fixture } | Should Throw 'one exact independent VT release'
        (Test-Path -LiteralPath $fixture.DestinationRoot) | Should Be $false
    }

    It 'rejects a different release dependency transport' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'mixed-release')
        $fixture.DependencyArchivePath = $fixture.SourceArchivePath
        { Expand-RSGhosttyReleaseArchiveInputs @fixture } | Should Throw 'Ghostty release archive SHA-256 mismatch'
        (Test-Path -LiteralPath $fixture.DestinationRoot) | Should Be $false
    }

    It 'rejects <VersionFile> as LIB_VERSION even if the inventory matches' -TestCases @(
        @{ VersionFile = '1.0.2-dev'; InventorySha256 = '7c3e150c3b77cb1cba2325292f093a9c1722d1eba1adc011bcc52ee96f0092e8' },
        @{ VersionFile = '1.4.1-dev'; InventorySha256 = 'b67a7fddc2af74b131555f949ce11ad2c90468769c7dc50019ea258a0c8694f4' }
    ) {
        param($VersionFile, $InventorySha256)
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive "$VersionFile-version") -VersionFile $VersionFile
        $fixture.Release.source.inventorySha256 = $InventorySha256
        { Expand-RSGhosttyReleaseArchiveInputs @fixture } | Should Throw 'Ghostty LIB_VERSION does not contain the exact locked release'
    }

    It 'requires the release LIB_VERSION before extracting the archive' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'missing-version') -MissingVersionFile
        { Expand-RSGhosttyReleaseArchiveInputs @fixture } | Should Throw "must contain exactly one regular 'libghostty-vt-1.0.2/LIB_VERSION' entry"
        (Test-Path -LiteralPath $fixture.DestinationRoot) | Should Be $false
    }

    It 'rejects nested Git metadata before extraction' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'git-metadata') -GitMetadata
        { Expand-RSGhosttyReleaseArchiveInputs @fixture } | Should Throw 'invalid root or Git metadata'
        (Test-Path -LiteralPath $fixture.DestinationRoot) | Should Be $false
    }

    It 'rejects an incorrect package member or license identity' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'bogus-license')
        $fixture.Release.packages[0].licenses[0].sha256 = '0' * 64
        { Expand-RSGhosttyReleaseArchiveInputs @fixture } | Should Throw 'Ghostty dependency license hash mismatch'
    }

    It 'rejects an interrupted staging root even if it is empty' {
        $fixture = New-RSGhosttyReleaseArchiveFixture -Root (Join-Path $TestDrive 'stale-stage')
        [void][IO.Directory]::CreateDirectory($fixture.DestinationRoot)
        { Expand-RSGhosttyReleaseArchiveInputs @fixture } | Should Throw 'requires a new owned directory'
    }
}
