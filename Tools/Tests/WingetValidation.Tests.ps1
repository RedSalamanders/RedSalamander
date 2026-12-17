Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$testRunPlanModule = Join-Path $repoRoot 'Tools\Modules\Testing\TestRunPlan.psm1'
$helperScript = Join-Path $repoRoot 'Installer\winget\WingetValidation.ps1'
Import-Module $testRunPlanModule -Force -ErrorAction Stop

Describe 'Winget validation helper' {
    BeforeAll {
        . $helperScript
    }

    function New-RSTemporaryWingetManifestRoot {
        return (New-RSTestSandboxScratchDirectory `
                -RepoRoot $repoRoot `
                -Harness 'tools-pester' `
                -Case "winget-validation-$([Guid]::NewGuid().ToString('N'))")
    }

    function New-RSFakeWingetCommand {
        param(
            [Parameter(Mandatory = $true)]
            [string]$Root,

            [Parameter(Mandatory = $true)]
            [string]$VersionText,

            [Parameter(Mandatory = $true)]
            [string[]]$ValidationOutput,

            [Parameter(Mandatory = $true)]
            [int]$ValidationExitCode
        )

        $scriptPath = Join-Path $Root 'winget.cmd'
        $outputCommands = @($ValidationOutput | ForEach-Object { "echo $_" }) -join "`r`n"
        Set-Content -Path $scriptPath -Encoding ASCII -Value @"
@echo off
if "%1"=="--version" (
  echo $VersionText
  exit /b 0
)
if "%1"=="validate" (
  $outputCommands
  exit /b $ValidationExitCode
)
exit /b 99
"@
        return $scriptPath
    }

    It 'allows only the known winget 1.11 schema-header warning for 1.12 manifests' {
        $output = @(
            'Manifest validation succeeded with warnings.'
            'Manifest Warning: The schema header URL does not match the expected pattern. Value: # yaml-language-server: $schema=https://aka.ms/winget-manifest.installer.1.12.0.schema.json Line: 1, Column: 25 File: RedSalamanders.RedSalamander.installer.yaml'
            'Manifest Warning: The schema header URL does not match the expected pattern. Value: # yaml-language-server: $schema=https://aka.ms/winget-manifest.defaultLocale.1.12.0.schema.json Line: 1, Column: 25 File: RedSalamanders.RedSalamander.locale.en-US.yaml'
            'Manifest Warning: The schema header URL does not match the expected pattern. Value: # yaml-language-server: $schema=https://aka.ms/winget-manifest.version.1.12.0.schema.json Line: 1, Column: 25 File: RedSalamanders.RedSalamander.yaml'
        )

        Test-RSLegacyWingetSchemaHeaderWarning -WingetVersion 'v1.11.510' -OutputLines $output | Should Be $true
    }

    It 'rejects unrelated warnings' {
        $output = @(
            'Manifest validation succeeded with warnings.'
            'Manifest Warning: Field usage requires verified publishers. [Icons]'
        )

        Test-RSLegacyWingetSchemaHeaderWarning -WingetVersion 'v1.11.510' -OutputLines $output | Should Be $false
    }

    It 'does not suppress warnings from current winget validators' {
        $output = @(
            'Manifest validation succeeded with warnings.'
            'Manifest Warning: The schema header URL does not match the expected pattern. Value: # yaml-language-server: $schema=https://aka.ms/winget-manifest.installer.1.12.0.schema.json'
        )

        Test-RSLegacyWingetSchemaHeaderWarning -WingetVersion 'v1.28.240' -OutputLines $output | Should Be $false
    }

    It 'fails clearly when the winget executable is unavailable' {
        $tempRoot = New-RSTemporaryWingetManifestRoot
        try {
            $missingWinget = Join-Path $tempRoot 'missing-winget.exe'

            { Invoke-RSWingetManifestValidation -ManifestPath $tempRoot -WingetCommand $missingWinget } |
                Should Throw "winget executable not found: $missingWinget"
        } finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'propagates real validation failures with the winget exit code' {
        $tempRoot = New-RSTemporaryWingetManifestRoot
        try {
            $fakeWinget = New-RSFakeWingetCommand `
                -Root $tempRoot `
                -VersionText 'v1.12.0' `
                -ValidationOutput @('Manifest validation failed.', 'Manifest Error: PackageVersion is required.') `
                -ValidationExitCode 23

            { Invoke-RSWingetManifestValidation -ManifestPath $tempRoot -WingetCommand $fakeWinget } |
                Should Throw 'winget validate failed with exit code 23.'
        } finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'does not suppress unrelated validation failures from legacy winget validators' {
        $tempRoot = New-RSTemporaryWingetManifestRoot
        try {
            $fakeWinget = New-RSFakeWingetCommand `
                -Root $tempRoot `
                -VersionText 'v1.11.510' `
                -ValidationOutput @('Manifest validation failed.', 'Manifest Error: InstallerSha256 is invalid.') `
                -ValidationExitCode 7

            { Invoke-RSWingetManifestValidation -ManifestPath $tempRoot -WingetCommand $fakeWinget } |
                Should Throw 'winget validate failed with exit code 7.'
        } finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

Describe 'Winget shared publication route' {
    BeforeAll {
        $engine = Join-Path $repoRoot '.ci-engine'
        $workflow = Get-Content (Join-Path $engine '.github/workflows/publish.yml') -Raw
        $publicationModule = Get-Content (Join-Path $engine 'Tools/Modules/Ci.WingetPublication.psm1') -Raw
        $transport = Get-Content (Join-Path $engine 'Tools/Modules/Ci.Winget.psm1') -Raw
        $installEntry = Get-Content (Join-Path $engine 'Tools/Invoke-WingetInstall.ps1') -Raw
        $install = Get-Content (Join-Path $engine 'Tools/Modules/Ci.WingetInstall.psm1') -Raw
    }
    It 'requires explicit main publication and both native install receipts before submission' {
        $caller = Get-Content (Join-Path $repoRoot '.github/workflows/publish.yml') -Raw
        $caller | Should Match 'workflow_dispatch:'
        $caller | Should Match "github.ref == 'refs/heads/main'"
        $caller | Should Match 'default: Prepare'
        $caller | Should Not Match '(?m)^  (push|release|schedule):'
        $workflow | Should Match 'needs: \[prepare, install\]'
        $workflow | Should Match 'platform: x64'
        $workflow | Should Match 'platform: ARM64'
        $submit = Get-Content (Join-Path $engine 'Tools/Submit-Winget.ps1') -Raw
        $submit | Should Match 'foreach\(\$platform in @\(''x64'',''ARM64''\)\)'
        $submit | Should Match 'Test-CiWingetInstallReceipt.*-Receipt \$receipt.*-Plan \$plan.*-Platform \$platform.*-RunId \$env:GITHUB_RUN_ID.*-ManifestDigest \$identity.PublicationId'
        $install | Should Match '\$Receipt.manifestDigest -cne \$ManifestDigest'
        $install | Should Match '\$Receipt.runId -cne \$RunId'
    }
    It 'enables local manifests, validates before install and cleans only an owned absent identity' {
        $enable = $install.IndexOf("@('settings','--enable','LocalManifestFiles')")
        $validate = $install.IndexOf("@('validate','--manifest'")
        $start = $install.IndexOf("@('install','--manifest'")
        ($enable -ge 0 -and $validate -gt $enable -and $start -gt $validate) | Should Be $true
        $installEntry | Should Match 'Invoke-CiOwnedWingetInstall'
        $install | Should Match 'must be absent before this owned operation'
        $install | Should Match 'if\(\$owned\)'
        $install | Should Match '''uninstall'',''--manifest''.*\$Manifest.*''--version'',\$Plan.batch.version'
        $install | Should Match 'Owned portable registration remained after uninstall'
        $install | Should Match 'Owned portable alias remained after uninstall'
        $install | Should Not Match 'build.ps1'
    }
    It 'keeps publication credentials out of native project execution and CLI arguments' {
        $workflow | Should Match 'WINGET_TOKEN:'
        $transport | Should Match 'Bearer.*\$env:WINGET_TOKEN'
        $transport | Should Not Match '--token|Write-Host.*\$env:WINGET_TOKEN'
        $transport | Should Match 'winget API route is outside its reviewed boundary'
        $transport | Should Match 'winget API route names a foreign fork'
        $transport | Should Match 'GetNewClosure'
        $workflow | Should Match 'persist-credentials: false'
    }
    It 'retains the proven exact-version idempotency implementation and bounded redacted diagnostics' {
        $original = Get-Content (Join-Path $repoRoot 'Tools/Modules/Packaging/WingetPrPublication.psm1') -Raw
        $shared = $publicationModule -replace '(?m)^# (Derived from|Original MIT notice:)[^\r\n]*\r?\n',''
        ($shared.Replace(([char]13).ToString(),'').Trim()) | Should Be ($original.Replace(([char]13).ToString(),'').Trim())
        foreach($guard in @('GetUpstreamManifest','GetManifestContentHash','Test-RSWingetPullRequestCandidate','BranchPattern','ManifestHashes','RS-WINGET-PUBLICATION:','Get-RSWingetSubmitDiagnostics')) {
            $publicationModule | Should Match ([regex]::Escape($guard))
        }
        $transport | Should Match 'default_branch_only=\$true'
        $transport | Should Match "method POST|Method POST"
    }
    It 'passes the resolved local date and leaves hosted rendering bound to the qualification' {
        $generator = Get-Content (Join-Path $repoRoot 'Installer/winget/generate-manifest.ps1') -Raw
        $generator | Should Match 'function Resolve-WingetReleaseDate'
        $generator | Should Match 'New-CiWingetManifest -Plan \$plan -Directory \$StageDir -ReleaseDate \$ReleaseDate'
        $generator | Should Not Match '\$ReleaseDate = Get-Date -Format'
        $source = Get-Content (Join-Path $engine 'Tools/Modules/Ci.Publication.psm1') -Raw
        $hosted = Get-Content -LiteralPath (Join-Path $engine 'Tools/Invoke-Publication.ps1') -Raw
        $hosted | Should Match 'New-CiWingetManifest \$plan'
        $hosted | Should Not Match '(?m)^.*New-CiWingetManifest.*-ReleaseDate'
        $source | Should Not Match 'Get-Date -Format'
        $source | Should Match 'NestedInstallerFiles:'
        $source | Should Match 'PortableCommandAlias:'
    }
}

Describe 'Generated WinGet package manifest' {
    BeforeAll {
        $binding = Join-Path $repoRoot '.ci-engine/Tools/Modules/Ci.EngineBinding.psm1'
        Import-Module $binding -ErrorAction Stop
        $publication = Resolve-CiPinnedEngineModule -ProjectRoot $repoRoot -Name 'Publication.psm1'
        Import-Module $publication -ErrorAction Stop
        $project = Get-Content -LiteralPath (Join-Path $repoRoot '.ci/project.json') -Raw | ConvertFrom-Json -AsHashtable
        $version = '7.0.184'
        $assets = @(foreach ($platform in 'x64', 'ARM64') {
            $leaf = "RedSalamander-$version-$platform-Portable.zip"
            $path = Join-Path $TestDrive $leaf
            $zip = [IO.Compression.ZipFile]::Open($path, [IO.Compression.ZipArchiveMode]::Create)
            try {
                foreach ($executable in 'RedLauncher.exe', 'red.exe') {
                    $stream = $zip.CreateEntry($executable).Open()
                    try { $stream.WriteByte([byte]$platform.Length) } finally { $stream.Dispose() }
                }
            } finally { $zip.Dispose() }
            @{ platform = $platform; file = $leaf; path = $path; sha256 = (Get-FileHash -LiteralPath $path).Hash }
        })
        $plan = @{ project = $project; batch = @{ version = $version }; tag = "v$version"; assets = $assets }
        $manifest = New-CiWingetManifest -Plan $plan -Directory (Join-Path $TestDrive 'manifests') -ReleaseDate '2026-11-27'
        $installerTemplate = Get-Content -LiteralPath (Join-Path $manifest 'RedSalamanders.RedSalamander.installer.yaml') -Raw
        $localeManifest = Get-Content -LiteralPath (Join-Path $manifest 'RedSalamanders.RedSalamander.locale.en-US.yaml') -Raw
        $directoryBuildPropsPath = Join-Path $repoRoot 'Directory.Build.props'
        $directoryBuildProps = Get-Content -Path $directoryBuildPropsPath -Raw
        $zipScriptPath = Join-Path $repoRoot 'Installer\zip\build-zip.ps1'
        $zipScript = Get-Content -Path $zipScriptPath -Raw
        $minimumOsHeaderPath = Join-Path $repoRoot 'Common\MinimumOsVersion.h'
        $minimumOsHeader = Get-Content -Path $minimumOsHeaderPath -Raw
        $minimumOsSourcePath = Join-Path $repoRoot 'Common\MinimumOsVersion.cpp'
        $minimumOsSource = Get-Content -Path $minimumOsSourcePath -Raw
    }

    It 'declares the dependency-free launcher aliases as portable alias targets on the Windows 11 build 22000.2600 floor' {
        $installerTemplate | Should Match '(?m)^MinimumOSVersion:\s+10\.0\.22000\.2600\r?$'
        $installerTemplate | Should Not Match '10\.0\.26100\.0'
        $installerTemplate | Should Not Match '10\.0\.19041\.0'
        $directoryBuildProps | Should Match '<WindowsTargetPlatformVersion>10\.0\.26100\.0</WindowsTargetPlatformVersion>'
        $directoryBuildProps | Should Match 'NTDDI_VERSION=NTDDI_WIN11_GE'
        $minimumOsHeader | Should Match 'kMinimumWindowsBuildNumber\s*=\s*22000'
        $minimumOsHeader | Should Match 'kMinimumWindowsBuildRevision\s*=\s*2600'
        $minimumOsSource | Should Match 'TryGetWindowsBuildRevision'
        $minimumOsSource | Should Match 'CurrentVersion'
        $zipScript | Should Match 'Windows 11 build 22000\.2600'
        [regex]::Matches($installerTemplate, '(?m)^NestedInstallerFiles:\r?$').Count | Should Be 1
        $installerTemplate | Should Match "(?m)^NestedInstallerFiles:\r?\n- RelativeFilePath: 'RedLauncher\.exe'\r?\n  PortableCommandAlias: 'RedSalamander'\r?\n- RelativeFilePath: 'red\.exe'\r?\n  PortableCommandAlias: 'red'\r?$"
        $installerTemplate | Should Match "(?m)^Commands:\r?\n- 'RedSalamander'\r?\n- 'red'\r?$"
    }

    It 'marks the launcher executables as launch files in installation metadata' {
        [regex]::Matches($installerTemplate, '(?m)^InstallationMetadata:\r?$').Count | Should Be 1
        $installerTemplate | Should Match "(?m)^InstallationMetadata:\r?\n  Files:\r?\n  - RelativeFilePath: 'RedLauncher\.exe'\r?\n    FileType: launch\r?\n    DisplayName: 'RedSalamander'\r?\n  - RelativeFilePath: 'red\.exe'\r?\n    FileType: launch\r?\n    DisplayName: 'red'\r?$"
        $installerEntries = [regex]::Match($installerTemplate, '(?ms)^Installers:\r?\n(?<entries>.*?)^ManifestType: installer\r?$')
        $installerEntries.Success | Should Be $true
        $entries = $installerEntries.Groups['entries'].Value
        [regex]::Matches($entries, '(?m)^- Architecture: (?:x64|arm64)\r?$').Count | Should Be 2
        $entries | Should Not Match '(?m)^\s+(NestedInstallerFiles|InstallationMetadata|PortableCommandAlias|FileType):'
    }

    It 'binds the architecture hashes and configured release metadata' {
        $installerTemplate | Should Match '(?m)^ReleaseDate: 2026-11-27\r?$'
        foreach ($asset in $assets) {
            $architecture = $asset.platform.ToLowerInvariant()
            $sha = $asset.sha256
            $installerTemplate | Should Match "(?m)^- Architecture: $architecture\r?\n  InstallerUrl: [^\r\n]+\r?\n  InstallerSha256: $sha\r?$"
        }
        $localeManifest | Should Match '"red-salamander"'
        $localeManifest | Should Match '/blob/main/LICENSE\.txt'
        $localeManifest | Should Match '/blob/main/docs/README\.md'
        $localeManifest | Should Match 'ReleaseNotesUrl: https://github.com/RedSalamanders/RedSalamander/releases/tag/v7\.0\.184'
    }

    It 'copies RedLauncher.exe and its red.exe alias into the portable ZIP root' {
        $zipScript | Should Match 'Copy-Item \(Join-Path \$BuildOutputDir "RedLauncher\.exe"\) \$TempDir'
        $zipScript | Should Match 'Copy-Item \(Join-Path \$BuildOutputDir "red\.exe"\) \$TempDir'
        $zipScript | Should Not Match 'RedLauncherConsole\.exe'
    }

    It 'preserves plugin, language, and theme directories in the portable ZIP' {
        $zipScript | Should Match '\$LangSource = Join-Path \$BuildOutputDir "Lang"'
        $zipScript | Should Match 'RedSalamanderMonitor-\*'
        $zipScript | Should Match '\$PluginsSource = Join-Path \$BuildOutputDir "Plugins"'
        $zipScript | Should Match 'Copy-Item \$PluginsSource -Destination \$PluginsDest -Recurse -Force'
        $zipScript | Should Match 'Copy-Item -Destination \$LangDest -Force'
        $zipScript | Should Match '\$ThemesSource = Join-Path \$BuildOutputDir "Themes"'
        $zipScript | Should Match 'Copy-Item \$ThemesSource -Destination \(Join-Path \$TempDir "Themes"\) -Recurse -Force'
    }
}

Describe 'RedLauncher project' {
    BeforeAll {
        $launcherProjectPath = Join-Path $repoRoot 'RedLauncher\RedLauncher.vcxproj'
        $consoleLauncherProjectPath = Join-Path $repoRoot 'RedLauncher\RedLauncherConsole.vcxproj'
        $launcherManifestPath = Join-Path $repoRoot 'RedLauncher\res\exe.manifest'
        $launcherSourcePath = Join-Path $repoRoot 'RedLauncher\Main.cpp'
        $redSalamanderSourcePath = Join-Path $repoRoot 'RedSalamander\RedSalamander.cpp'
        $configureSourcePath = Join-Path $repoRoot 'RedConfigure\Main.cpp'
        $searchServiceSourcePath = Join-Path $repoRoot 'RedSalamanderSearchService\Main.cpp'
        $solutionPath = Join-Path $repoRoot 'RedSalamander.sln'
        $solution = Get-Content -Path $solutionPath -Raw
        $buildScriptPath = Join-Path $repoRoot 'build.ps1'
        $buildScript = Get-Content -Path $buildScriptPath -Raw
    }

    It 'is a first-party static-CRT detached console executable project for the WinGet alias' {
        Test-Path $launcherProjectPath | Should Be $true
        Test-Path $consoleLauncherProjectPath | Should Be $false
        Test-Path $launcherManifestPath | Should Be $true

        $launcherProject = Get-Content -Path $launcherProjectPath -Raw
        $launcherManifest = Get-Content -Path $launcherManifestPath -Raw
        $launcherProject | Should Match '<ClCompile Include="Main\.cpp" />'
        $launcherProject | Should Match '<SubSystem>Console</SubSystem>'
        $launcherProject | Should Match '<AdditionalManifestFiles>\$\(ProjectDir\)res\\exe\.manifest</AdditionalManifestFiles>'
        $launcherManifest | Should Match 'consoleAllocationPolicy'
        $launcherManifest | Should Match '>detached<'
        $launcherProject | Should Not Match 'REDLAUNCHER_GUI'
        $launcherProject | Should Not Match 'REDLAUNCHER_CONSOLE'
        $launcherProject | Should Match '<RuntimeLibrary>MultiThreaded</RuntimeLibrary>'
        $launcherProject | Should Match '<RuntimeLibrary>MultiThreadedDebug</RuntimeLibrary>'
        $launcherProject | Should Match '<Target Name="CopyRedLauncherAlias"'
        $launcherProject | Should Match 'SourceFiles="\$\(TargetPath\)"'
        $launcherProject | Should Match 'DestinationFiles="\$\(OutDir\)red\.exe"'
        $launcherProject | Should Not Match '<ProjectReference'
        $launcherProject | Should Not Match 'Common\.vcxproj'
        $solution | Should Not Match 'RedLauncherConsole'
        $buildScript | Should Not Match 'RedLauncherConsole'
    }

    It 'resolves the WinGet alias symlink before launching RedSalamander.exe' {
        Test-Path $launcherSourcePath | Should Be $true

        $launcherSource = Get-Content -Path $launcherSourcePath -Raw
        $launcherSource | Should Match 'GetFinalPathNameByHandleW'
        $launcherSource | Should Match 'RedSalamander\.exe'
        $launcherSource | Should Match 'CreateProcessW'
        $launcherSource | Should Match 'RtlGetVersion'
        $launcherSource | Should Match 'TryGetWindowsBuildRevision'
        $launcherSource | Should Match 'kMinimumWindowsBuildNumber\s*=\s*22000'
        $launcherSource | Should Match 'kMinimumWindowsBuildRevision\s*=\s*2600'
        $launcherSource | Should Match 'Windows 11 build 22000\.2600'
        (Get-Content -Path $redSalamanderSourcePath -Raw) | Should Match 'EnsureCurrentWindowsVersionSupported'
        (Get-Content -Path $configureSourcePath -Raw) | Should Match 'EnsureCurrentWindowsVersionSupported'
        (Get-Content -Path $searchServiceSourcePath -Raw) | Should Match 'EnsureCurrentWindowsVersionSupported'
    }

    It 'waits only for foreground self-test invocations' {
        Test-Path $launcherSourcePath | Should Be $true

        $launcherSource = Get-Content -Path $launcherSourcePath -Raw
        $launcherSource | Should Match 'ShouldWaitForTargetExit'
        $launcherSource | Should Match 'wmain'
        $launcherSource | Should Not Match 'wWinMain'
        $launcherSource | Should Match '--selftest'
        $launcherSource | Should Match '--compare-selftest'
        $launcherSource | Should Match '--commands-selftest'
        $launcherSource | Should Match '--fileops-selftest'
        $launcherSource | Should Match '--selftest-list-cases'
        $launcherSource | Should Not Match 'argc\s*>\s*1'
        $launcherSource | Should Not Match '--etw'
        $launcherSource | Should Not Match '--perf'
    }

}

Describe 'VC runtime ZIP helper' {
    BeforeAll {
        . (Join-Path $repoRoot 'Installer\zip\VcRuntime.ps1')
    }

    It 'selects the latest non-OneCore MSVC redist directory for the requested architecture' {
        $caseId = ([Guid]::NewGuid().ToString('N')).Substring(0, 8)
        $tempRoot = New-RSTestSandboxScratchDirectory `
            -RepoRoot $repoRoot `
            -Harness 'tools-pester' `
            -Case "vc-redist-$caseId"
        try {
            $older = Join-Path $tempRoot 'VS\VC\Redist\MSVC\14.50.10000\x64\Microsoft.VC145.CRT'
            $newer = Join-Path $tempRoot 'VS\VC\Redist\MSVC\14.51.20000\x64\Microsoft.VC145.CRT'
            $oneCore = Join-Path $tempRoot 'VS\VC\Redist\MSVC\14.99.99999\onecore\x64\Microsoft.VC145.CRT'
            New-Item -ItemType Directory -Path $older, $newer, $oneCore -Force | Out-Null

            Get-RSVcRuntimeRedistDirectory -Platform x64 -SearchRoots @($tempRoot) | Should Be $newer
        } finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'copies app-local MSVC runtime DLLs and requires the core launch dependencies' {
        $caseId = ([Guid]::NewGuid().ToString('N')).Substring(0, 8)
        $tempRoot = New-RSTestSandboxScratchDirectory `
            -RepoRoot $repoRoot `
            -Harness 'tools-pester' `
            -Case "vc-copy-$caseId"
        $dest = Join-Path $tempRoot 'package'
        try {
            $redist = Join-Path $tempRoot 'VS\VC\Redist\MSVC\14.51.20000\arm64\Microsoft.VC145.CRT'
            New-Item -ItemType Directory -Path $redist, $dest -Force | Out-Null
            foreach ($dllName in @('msvcp140.dll', 'msvcp140_atomic_wait.dll', 'vcruntime140.dll', 'vcruntime140_1.dll', 'vccorlib140.dll')) {
                Set-Content -Path (Join-Path $redist $dllName) -Value $dllName -Encoding ASCII
            }

            $copied = Copy-RSVcRuntimeDependencies -Platform ARM64 -DestinationDir $dest -SearchRoots @($tempRoot)

            ($copied -contains 'msvcp140.dll') | Should Be $true
            ($copied -contains 'msvcp140_atomic_wait.dll') | Should Be $true
            ($copied -contains 'vcruntime140.dll') | Should Be $true
            ($copied -contains 'vcruntime140_1.dll') | Should Be $true
            Test-Path (Join-Path $dest 'vccorlib140.dll') | Should Be $true
        } finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'fails clearly when a required runtime DLL is missing' {
        $caseId = ([Guid]::NewGuid().ToString('N')).Substring(0, 8)
        $tempRoot = New-RSTestSandboxScratchDirectory `
            -RepoRoot $repoRoot `
            -Harness 'tools-pester' `
            -Case "vc-missing-$caseId"
        $dest = Join-Path $tempRoot 'package'
        try {
            $redist = Join-Path $tempRoot 'VS\VC\Redist\MSVC\14.51.20000\x64\Microsoft.VC145.CRT'
            New-Item -ItemType Directory -Path $redist, $dest -Force | Out-Null
            foreach ($dllName in @('msvcp140.dll', 'vcruntime140.dll', 'vcruntime140_1.dll')) {
                Set-Content -Path (Join-Path $redist $dllName) -Value $dllName -Encoding ASCII
            }

            { Copy-RSVcRuntimeDependencies -Platform x64 -DestinationDir $dest -SearchRoots @($tempRoot) } |
                Should Throw "Required MSVC runtime DLL 'msvcp140_atomic_wait.dll'"
        } finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}
