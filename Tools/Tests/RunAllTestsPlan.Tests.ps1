Import-Module (Join-Path $PSScriptRoot 'TestSupport.psm1') -Force -ErrorAction Stop
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$helperModule = Join-Path $repoRoot 'Tools\Modules\Testing\TestRunPlan.psm1'
$testSupport = Join-Path $PSScriptRoot 'TestSupport.psm1'
Import-Module $testSupport -Force

# Extract the actual private diagnostics without executing the runner.
$launchTokens = $null; $launchErrors = $null
$launchAst = [Management.Automation.Language.Parser]::ParseFile(
    (Join-Path $repoRoot 'Tools/Run-AllTests.ps1'), [ref]$launchTokens, [ref]$launchErrors)
foreach ($diagnosticName in @('Get-RSCommandsCaseTraceState', 'Get-RSLastCommandsCaseBoundary', 'Write-RSSelfTestLaunchDiagnostic')) {
    $diagnostic = $launchAst.Find({ param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $diagnosticName
    }, $true)
    if (-not $diagnostic) { throw "Missing private diagnostic function $diagnosticName." }
    . ([scriptblock]::Create($diagnostic.Extent.Text))
}

Describe 'Commands case boundary after native exit' {
    BeforeEach {
        Import-Module $helperModule -ErrorAction Stop
        $caseTraceTestRoot = Get-RSTestSandboxRoot -RepoRoot $repoRoot
        $caseTraceFixture = New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot `
            -Harness 'tools-pester' -Case ('commands-case-boundary-' + [guid]::NewGuid().ToString('N'))
        $caseTraceDir = Join-Path $caseTraceFixture 'commands'
        [void][IO.Directory]::CreateDirectory($caseTraceDir)
        $caseTracePath = Join-Path $caseTraceDir 'trace.txt'
        $caseTraceLocation = @{
            TestRoot = $caseTraceTestRoot
            ArtifactRoot = $caseTraceFixture
        }
        $caseTraceRequest = $caseTraceLocation.Clone()
        $caseTraceRequest.BeforeVersion = (Get-RSCommandsCaseTraceState @caseTraceLocation).Version
    }

    It 'reads the last complete boundary in the bounded UTF-16 tail' {
        $trace = "Case: old_case`r`n" + ('f' * 64KB) + "`r`n" +
            "Case: current_case`r`nCase returned: current_case ok=yes failed=no skipped=no`r`n" +
            "Case: C:\private\workspace`r`nCase: incomplete"
        Set-Content -LiteralPath $caseTracePath -Value $trace -Encoding Unicode -NoNewline
        $observation = Get-RSLastCommandsCaseBoundary @caseTraceRequest
        $observation.CaseName | Should Be 'current_case'
        $observation.Boundary | Should Be 'returned'

        $clippedPrefix = "Case: clipped_prefix`r`n"
        $tail = $clippedPrefix + ('f' * ((64KB / 2) - $clippedPrefix.Length))
        Set-Content -LiteralPath $caseTracePath -Value (('x' * 64KB) + $tail) -Encoding Unicode -NoNewline
        $null -eq (Get-RSLastCommandsCaseBoundary @caseTraceRequest) | Should Be $true
    }

    It 'omits a missing or unchanged trace and refuses an artifact path outside the sandbox' {
        $null -eq (Get-RSLastCommandsCaseBoundary @caseTraceRequest) | Should Be $true
        $writeTime = [datetime]::new(2000, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)
        Set-Content -LiteralPath $caseTracePath -Value 'Case: stale_case' -Encoding Unicode
        [IO.File]::SetLastWriteTimeUtc($caseTracePath, $writeTime)
        $caseTraceRequest.BeforeVersion = (Get-RSCommandsCaseTraceState @caseTraceLocation).Version
        $null -eq (Get-RSLastCommandsCaseBoundary @caseTraceRequest) | Should Be $true

        Set-Content -LiteralPath $caseTracePath -Value 'Case: newer_case_with_same_write_time' -Encoding Unicode
        [IO.File]::SetLastWriteTimeUtc($caseTracePath, $writeTime)
        (Get-RSLastCommandsCaseBoundary @caseTraceRequest).CaseName | Should Be 'newer_case_with_same_write_time'

        $caseTraceRequest.ArtifactRoot = Split-Path -Parent $caseTraceTestRoot
        { Get-RSLastCommandsCaseBoundary @caseTraceRequest } | Should Throw 'TestSandbox path must remain below'
    }

    It 'publishes only the original negative Commands exit before desktop retirement' {
        & {
            $definition = $launchAst.Find({ param($node)
                $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-RSSelfTestProcess'
            }, $true)
            . ([scriptblock]::Create($definition.Extent.Text))
            $testRunContext = @{
                TestRoot = $caseTraceTestRoot
                RunRoot = $caseTraceFixture
                ArtifactRoot = $caseTraceFixture
            }
            $nativeCrash = -1073740771
            $observed = @{
                ExitCode = $nativeCrash
                FailRetirement = $true
                Closed = $false
                ClosedAtCaseRow = $false
                Rows = [Collections.Generic.List[string]]::new()
            }
            function Test-RSTestEntryRequiresInteractiveDesktop { param($Entry) $true }
            function Invoke-RSInteractiveDesktopOperation {
                param($RequiresInteractiveDesktop, $Operation)
                $result = & $Operation
                if ($observed.FailRetirement) { throw 'seeded desktop retirement refusal' }
                return $result
            }
            function Start-RSContainedProcess {
                param($ProcessStartInfo)
                $trace = "Case: prior_case`r`nCase returned: prior_case ok=yes failed=no skipped=no`r`nCase: latest_case"
                Set-Content -LiteralPath $caseTracePath -Value $trace -Encoding Unicode
                [IO.File]::SetLastWriteTimeUtc($caseTracePath, [datetime]::new(2000, 1, 1, 0, 0, 0, [DateTimeKind]::Utc))
                $child = [pscustomobject]@{ Id = 42; IsInContainmentJob = $true; ExitCode = $observed.ExitCode }
                $child | Add-Member -MemberType ScriptMethod -Name WaitForExit -Value { }
                return $child
            }
            function Close-RSContainedProcess { param($Process) $observed.Closed = $true }
            function Write-Host {
                param($Object)
                $line = [string]$Object
                $observed.Rows.Add($line)
                if ($line.StartsWith('[selftest-commands-crash] ')) {
                    $observed.ClosedAtCaseRow = $observed.Closed
                }
            }

            $entry = [pscustomobject]@{ Path = 'fixture.exe'; WorkingDirectory = $caseTraceFixture }
            $result = Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--commands-selftest') }
            $result.Succeeded | Should Be $false
            $result.Error.Exception.Message | Should Match 'seeded desktop retirement refusal'
            $observed.ClosedAtCaseRow | Should Be $true
            $caseRows = @($observed.Rows | Where-Object { $_.StartsWith('[selftest-commands-crash] ') })
            $caseRows.Count | Should Be 1
            $caseRow = $caseRows[0].Substring('[selftest-commands-crash] '.Length) | ConvertFrom-Json
            $closedRow = $observed.Rows[$observed.Rows.Count - 2].Substring('[selftest-launch] '.Length) | ConvertFrom-Json
            $closedRow.stage | Should Be 'closed'
            $caseRow.launch_id | Should Be $closedRow.launch_id
            $caseRow.native_exit_code | Should Be $nativeCrash
            $caseRow.case_name | Should Be 'latest_case'
            $caseRow.case_boundary | Should Be 'entered'

            $observed.FailRetirement = $false
            $observed.Rows.Clear()
            (Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--commands-selftest') -InvocationKind 'classification-case') | Should Be $nativeCrash
            (Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest')) | Should Be $nativeCrash
            $observed.ExitCode = 0
            (Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--commands-selftest')) | Should Be 0
            @($observed.Rows | Where-Object { $_.StartsWith('[selftest-commands-crash] ') }).Count | Should Be 0
        }
    }
}

Describe 'Shared scoped test entry points' {
    BeforeAll {
        $testShell = Join-Path $PSHOME 'pwsh.exe'
        $rootCommand = Join-Path $repoRoot 'test.ps1'
        $compatCommand = Join-Path $repoRoot 'Test-Changes.ps1'
    }

    It 'explains the same exact affected scopes through both public entry points' {
        $planArguments = @('-Scopes', 'CompilerFreeValidation,standalone.crash-handling', '-BaseRef', 'HEAD',
            '-Configuration', 'Release', '-Platform', 'ARM64', '-Force', '-ParallelSuites', '1', '-Explain')
        $direct = & $testShell -NoProfile -NonInteractive -File $rootCommand @planArguments
        $LASTEXITCODE | Should Be 2
        $legacy = & $testShell -NoProfile -NonInteractive -File $compatCommand -Root $repoRoot @planArguments
        $LASTEXITCODE | Should Be 2
        ($legacy -join "`n") | Should BeExactly ($direct -join "`n")
        ($direct -join "`n") | Should Match 'Affected \(ARM64 Release\); baseline: explicit scopes'
        ($direct -join "`n") | Should Match 'explicit scope => CompilerFreeValidation'
        ($direct -join "`n") | Should Match 'explicit scope => standalone\.crash-handling'
    }

    It 'refuses to mix shared scope selection with interactive execution' {
        $output = & $testShell -NoProfile -NonInteractive -File $compatCommand -Scopes CompilerFreeValidation -Interactive -Explain 2>&1
        $LASTEXITCODE | Should Be 1
        ($output -join "`n") | Should Match 'require the unattended shared runner'
    }

    It 'refuses multiple native suite lanes for the product-owned profile' {
        $output = & $testShell -NoProfile -NonInteractive -File $rootCommand -ParallelSuites 2 -Explain 2>&1
        $LASTEXITCODE | Should Be 1
        ($output -join "`n") | Should Match 'selected suites in canonical order'
    }

    It 'keeps positional legacy invocation, desktop delegation and the child exit code' {
        Copy-Item -LiteralPath $compatCommand -Destination (Join-Path $TestDrive 'Test-Changes.ps1')
        @'
param([string]$Mode, [string]$BaseRef, [string]$Configuration, [switch]$Interactive, [switch]$CanonicalProfile)
Write-Output "$Mode|$BaseRef|$Configuration|$($Interactive.IsPresent)|$($CanonicalProfile.IsPresent)"
exit 4
'@ | Set-Content -LiteralPath (Join-Path $TestDrive 'test.ps1')
        $output = & $testShell -NoProfile -NonInteractive -File (Join-Path $TestDrive 'Test-Changes.ps1') Full main Debug -Interactive
        $LASTEXITCODE | Should Be 4
        $output | Should BeExactly 'Full|main|Debug|True|True'
    }

    It 'classifies the plugin fixture guide as prose while retaining the archive input' {
        Import-Module (Join-Path $repoRoot '.ci-engine/Tools/Modules/Ci.EngineBinding.psm1') -Scope Local -ErrorAction Stop
        Import-Module (Resolve-CiPinnedEngineModule -ProjectRoot $repoRoot -Name 'Policy.psm1') -Scope Local
        Import-Module (Resolve-CiPinnedEngineModule -ProjectRoot $repoRoot -Name 'ScopedTesting.psm1') -Scope Local
        $project = Read-CiProject $repoRoot
        $fixture = 'Plugins/FileSystem7z/Tests/MultipartRar'
        $guide = "$fixture/README.md"
        $archive = "$fixture/test_read_format_rar_multivolume.part0001.rar"
        (Get-CiPathDisposition -Project $project -Path $guide).native | Should Be $false
        (Get-CiPathDisposition -Project $project -Path $archive).native | Should Be $true
        $manifest = Read-ScopedTestManifest -Root $repoRoot
        (Get-ScopedTestPlan -Manifest $manifest -ChangedPaths @($guide)).prose | Should Be $true
        (Get-ScopedTestPlan -Manifest $manifest -ChangedPaths @($archive)).prose | Should Be $false
    }
}

Describe 'Direct self-test launch facts' {
    It 'retains a real CLR fatal getter with ordinary inner context after native and listing cleanup' {
        if (-not ('RSLaunchFatalContextProbe' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.IO;
public sealed class RSLaunchFatalContextProbe {
    public Exception Failure;
    public int Id { get { return 48; } }
    public int ExitCode { get { return 17; } }
    public bool IsInContainmentJob { get { throw Failure; } }
    public StringReader StandardOutput = new StringReader("{}");
    public StringReader StandardError = new StringReader("");
    public void WaitForExit() { }
}
'@
        }
        Import-Module $helperModule -ErrorAction Stop
        & {
            foreach($name in @('Invoke-RSSelfTestProcess','Invoke-RSSelfTestCaseList')) {
                $definition=$launchAst.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
                . ([scriptblock]::Create($definition.Extent.Text))
            }
            $fixtureRoot=New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('fatal-context-'+[guid]::NewGuid().ToString('N'))
            $testRunContext = @{
                TestRoot = Get-RSTestSandboxRoot -RepoRoot $repoRoot
                RunRoot = $fixtureRoot
                ArtifactRoot = $fixtureRoot
            }
            $fatal=[OutOfMemoryException]::new('seeded fatal CLR with context',[InvalidOperationException]::new('ordinary inner context'))
            $fixture=@{Closes=0; Child=$null}
            function Test-RSTestEntryRequiresInteractiveDesktop { param($Entry) $false }
            function Invoke-RSInteractiveDesktopOperation { param($RequiresInteractiveDesktop,$Operation) & $Operation }
            function Start-RSContainedProcess {
                param($ProcessStartInfo)
                $fixture.Child=[RSLaunchFatalContextProbe]::new();$fixture.Child.Failure=$fatal
                $fixture.Child
            }
            function Close-RSContainedProcess { param($Process) ++$fixture.Closes }
            function Write-Host { param($Object) }
            $entry=[pscustomobject]@{Path='fixture.exe';WorkingDirectory=$TestDrive;Arguments=@('--commands-selftest')}
            foreach($kind in @('native','listing')) {
                $r=Invoke-RSTestBlock {
                    if($kind -eq 'native'){Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--commands-selftest')}
                    else{Invoke-RSSelfTestCaseList -Entry $entry}
                }
                $r.Succeeded | Should Be $false
                $pending=[Collections.Generic.Queue[Exception]]::new();$pending.Enqueue($r.Error.Exception)
                $found=$false
                while($pending.Count){$cause=$pending.Dequeue();if([object]::ReferenceEquals($cause,$fatal)){$found=$true};if($cause -is [AggregateException]){foreach($inner in $cause.InnerExceptions){$pending.Enqueue($inner)}}elseif($null -ne $cause.InnerException){$pending.Enqueue($cause.InnerException)}}
                $found | Should Be $true
                ([object]::ReferenceEquals($fatal.InnerException,$fixture.Child.Failure.InnerException)) | Should Be $true
            }
            $fixture.Closes | Should Be 2
        }
    }
    It 'reads real CLR getter failures strictly and propagates their fatal underlying causes' {
        if (-not ('RSLaunchDiagnosticGetterProbe' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
public sealed class RSLaunchDiagnosticGetterProbe {
    public string Mode;
    public int Id { get { return 45; } }
    public bool IsInContainmentJob {
        get {
            if (Mode == "ordinary") throw new InvalidOperationException("private ordinary CLR getter");
            if (Mode == "fatal") throw new AccessViolationException("seeded fatal CLR getter");
            if (Mode == "oom") throw new OutOfMemoryException("seeded synthetic OOM CLR getter");
            return true;
        }
    }
}
'@
        }
        & {
            $rows=[Collections.Generic.List[string]]::new()
            function Write-Host { param($Object) $rows.Add([string]$Object) }
            $child=[RSLaunchDiagnosticGetterProbe]::new()
            $child.Mode='ordinary'
            Write-RSSelfTestLaunchDiagnostic -StartInfo ([Diagnostics.ProcessStartInfo]::new()) -InvocationKind 'original' -Stage 'started' -LaunchId 'ordinary-clr' -Process $child
            $row=$rows[0].Substring('[selftest-launch] '.Length)|ConvertFrom-Json
            $row.process_id | Should Be 45
            ($null -eq $row.exact_test_job) | Should Be $true
            $row.identity_error | Should Be ([InvalidOperationException]::new().HResult)
            $rows[0] | Should Not Match 'private ordinary CLR getter'
            foreach($mode in @('fatal','oom')) {
                $child.Mode=$mode
                $r=Invoke-RSTestBlock {
                    Write-RSSelfTestLaunchDiagnostic -StartInfo ([Diagnostics.ProcessStartInfo]::new()) -InvocationKind 'original' -Stage 'started' -LaunchId 'fatal-clr' -Process $child
                }
                $r.Succeeded | Should Be $false
                $expected=if($mode -eq 'fatal'){[AccessViolationException]}else{[OutOfMemoryException]}
                $r.Error.Exception.GetBaseException().GetType() | Should Be $expected
            }
        }
    }
    It 'keeps missing and successfully null identity fields unavailable without inventing a getter error' {
        & {
            $rows=[Collections.Generic.List[string]]::new()
            function Write-Host { param($Object) $rows.Add([string]$Object) }
            foreach($child in @([pscustomobject]@{Id=46},[pscustomobject]@{Id=46;IsInContainmentJob=$null})) {
                Write-RSSelfTestLaunchDiagnostic -StartInfo ([Diagnostics.ProcessStartInfo]::new()) -InvocationKind 'original' -Stage 'started' -LaunchId 'unavailable' -Process $child
            }
            foreach($text in $rows) {
                $row=$text.Substring('[selftest-launch] '.Length)|ConvertFrom-Json
                $row.process_id | Should Be 46
                ($null -eq $row.exact_test_job) | Should Be $true
                ($null -eq $row.identity_error) | Should Be $true
            }
        }
    }
    It 'starts both actual listing drains before emitting the started diagnostic' {
        Import-Module $helperModule -ErrorAction Stop
        $listingDefinition = $launchAst.Find({ param($node)
            $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-RSSelfTestCaseList'
        }, $true)
        & {
            . ([scriptblock]::Create($listingDefinition.Extent.Text))
            $events = [Collections.Generic.List[string]]::new()
            function Invoke-RSInteractiveDesktopOperation { param($RequiresInteractiveDesktop, $Operation) & $Operation }
            function Start-RSContainedProcess {
                param($ProcessStartInfo)
                $output = [pscustomobject]@{ Name='stdout'; Reader=[IO.StringReader]::new('{"suites":[{"suite":"Commands","cases":[]}]}') }
                $errorOutput = [pscustomobject]@{ Name='stderr'; Reader=[IO.StringReader]::new('') }
                foreach ($reader in @($output,$errorOutput)) {
                    $reader | Add-Member ScriptMethod ReadToEndAsync {
                        $events.Add($this.Name+'-drain-start')
                        return $this.Reader.ReadToEndAsync()
                    }
                }
                $p=[pscustomobject]@{Id=42;ExitCode=0;IsInContainmentJob=$true;StandardOutput=$output;StandardError=$errorOutput}
                $p | Add-Member ScriptMethod WaitForExit { $events.Add('wait') }
                $p
            }
            function Close-RSContainedProcess { param($Process) $events.Add('close') }
            function Write-Host {
                param($Object)
                if ([string]$Object -match '"stage":"started"') {
                    $events.Add('started-diagnostic')
                    # This sink may block/fail: both reads must already be live.
                }
            }
            $entry=[pscustomobject]@{Path='fixture.exe';WorkingDirectory=$TestDrive;Arguments=@('--commands-selftest')}
            $listed=Invoke-RSSelfTestCaseList -Entry $entry
            $listed.suites[0].suite | Should Be 'Commands'
            ($events -join ',') | Should Be 'stdout-drain-start,stderr-drain-start,started-diagnostic,wait,close'
        }
    }
    It 'guarantees actual native close across nonfatal sink failures and fatal before-close diagnostics' {
        Import-Module $helperModule -ErrorAction Stop
        $nativeDefinition = $launchAst.Find({ param($node)
            $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-RSSelfTestProcess'
        }, $true)
        & {
            . ([scriptblock]::Create($nativeDefinition.Extent.Text))
            $fixtureRoot = New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('launch-sink-' + [guid]::NewGuid().ToString('N'))
            $testRunContext = @{ TestRoot = (Get-RSTestSandboxRoot -RepoRoot $repoRoot); RunRoot = $fixtureRoot }
            $fixture = @{ Mode = 'host'; Closes = 0; Rows = [Collections.Generic.List[string]]::new() }
            function Test-RSTestEntryRequiresInteractiveDesktop { param($Entry) $false }
            function Invoke-RSInteractiveDesktopOperation { param($RequiresInteractiveDesktop, $Operation) & $Operation }
            function Start-RSContainedProcess {
                param($ProcessStartInfo)
                $p = [pscustomobject]@{
                    Id = 42; ExitCode = 17; IsInContainmentJob = $true
                    StandardOutput = [IO.StringReader]::new('{"suites":[{"suite":"Commands","cases":[]}]}')
                    StandardError = [IO.StringReader]::new('')
                }
                if ($fixture.Mode -like 'identity-*') {
                    $p.PSObject.Properties.Remove('IsInContainmentJob')
                    $p | Add-Member ScriptProperty IsInContainmentJob {
                        if ($fixture.Mode -eq 'identity-fatal') { throw [AccessViolationException]::new('seeded fatal owned identity') }
                        if ($fixture.Mode -eq 'identity-oom') { throw [OutOfMemoryException]::new('seeded synthetic OOM owned identity') }
                        throw [InvalidOperationException]::new('private ordinary owned identity')
                    }
                }
                $p | Add-Member ScriptMethod WaitForExit { if ($fixture.Mode -eq 'primary' -or $fixture.Mode -like 'combined*') { throw 'seeded original wait failure' } }
                $p
            }
            function Close-RSContainedProcess {
                param($Process)
                ++$fixture.Closes
                if ($fixture.Mode -in @('close-failure','combined-close')) { throw 'seeded original close failure' }
            }
            function Write-Host {
                param($Object)
                $text = [string]$Object
                if ($text.StartsWith('[selftest-launch] ')) {
                    if ($fixture.Mode -in @('host','primary')) { throw [Management.Automation.Host.HostException]::new('seeded host diagnostic sink') }
                    if ($fixture.Mode -in @('fatal','combined','combined-close') -and $text -match '"stage":"before-close"') { throw [AccessViolationException]::new('seeded fatal launch sink') }
                    $fixture.Rows.Add($text)
                }
            }
            $entry = [pscustomobject]@{ Path = 'fixture.exe'; WorkingDirectory = $TestDrive }
            (Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest')) | Should Be 17
            $fixture.Closes | Should Be 1
            $fixture.Mode = 'primary'
            $r = Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded original wait failure'
            $fixture.Closes | Should Be 2
            $fixture.Mode = 'fatal'
            $r = Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded fatal launch sink'
            $fixture.Closes | Should Be 3
            ($fixture.Rows -join ' ') | Should Not Match '"stage":"closed"'
            $fixture.Rows.Clear(); $fixture.Mode = 'close-failure'
            $r = Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded original close failure'
            $fixture.Closes | Should Be 4
            ($fixture.Rows -join ' ') | Should Not Match '"stage":"closed"'
            $listingDefinition = $launchAst.Find({ param($node)
                $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-RSSelfTestCaseList'
            }, $true)
            . ([scriptblock]::Create($listingDefinition.Extent.Text))
            $fixture.Rows.Clear(); $fixture.Mode = 'fatal'
            $entry | Add-Member NoteProperty Arguments @('--commands-selftest')
            $r = Invoke-RSTestBlock { Invoke-RSSelfTestCaseList -Entry $entry }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded fatal launch sink'
            $fixture.Closes | Should Be 5
            ($fixture.Rows -join ' ') | Should Not Match '"stage":"closed"'
            $fixture.Mode='identity-ordinary'; $fixture.Rows.Clear()
            (Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest')) | Should Be 17
            $fixture.Closes | Should Be 6
            $startedRow=@($fixture.Rows|ForEach-Object{$_.Substring('[selftest-launch] '.Length)|ConvertFrom-Json}|Where-Object stage -eq 'started')[0]
            ($null -eq $startedRow.exact_test_job) | Should Be $true
            $startedRow.identity_error | Should Be ([InvalidOperationException]::new().HResult)
            $fixture.Mode='identity-fatal'; $fixture.Rows.Clear()
            $r=Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded fatal owned identity'
            $fixture.Closes | Should Be 7
            ($fixture.Rows -join ' ') | Should Not Match '"stage":"closed"'
            $fixture.Mode='identity-oom'; $fixture.Rows.Clear()
            $r=Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded synthetic OOM owned identity'
            $fixture.Closes | Should Be 8
            $fixture.Mode='combined-close'; $fixture.Rows.Clear()
            $r=Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded original wait failure'
            $r.Error.Exception.Message | Should Match 'seeded fatal launch sink'
            $r.Error.Exception.Message | Should Match 'seeded original close failure'
            $fixture.Closes | Should Be 9
            ($fixture.Rows -join ' ') | Should Not Match '"stage":"closed"'
            $fixture.Mode='combined'; $fixture.Rows.Clear()
            $r=Invoke-RSTestBlock { Invoke-RSSelfTestCaseList -Entry $entry }
            $r.Succeeded | Should Be $false
            $r.Error.Exception.Message | Should Match 'seeded original wait failure'
            $r.Error.Exception.Message | Should Match 'seeded fatal launch sink'
            $fixture.Closes | Should Be 10
            # The earlier nonzero native exit remains in its original create-only
            # record even when a later before-close diagnostic cannot be emitted.
            $exitRecords=@(Get-ChildItem -LiteralPath (Join-Path $fixtureRoot 'artifacts/native-process-exits') -Filter '*.json')
            $exitRecords.Count | Should Be 4
            @($exitRecords | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json).exit_code -eq 17 }).Count | Should Be 4
        }
    }
    It 'projects actual flags without private launch data or creator claims' {
        & {
            $rows = [Collections.Generic.List[string]]::new()
            function Write-Host { param($Object) $rows.Add([string]$Object) }
            $start = [Diagnostics.ProcessStartInfo]::new('C:\PrivateAccount\private-tool.exe')
            $start.Arguments = '--private=secret'; $start.WorkingDirectory = 'C:\PrivateAccount'
            $start.CreateNoWindow = $true; $start.WindowStyle = [Diagnostics.ProcessWindowStyle]::Hidden
            $start.RedirectStandardOutput = $true; $start.RedirectStandardError = $true
            $child = [pscustomobject]@{ Id = 42; IsInContainmentJob = $true }
            Write-RSSelfTestLaunchDiagnostic -StartInfo $start -InvocationKind 'listing' -Stage 'started' -LaunchId 'fixed-owned-launch' -Process $child -StreamsDrained 'pending'
            Write-RSSelfTestLaunchDiagnostic -StartInfo $start -InvocationKind 'listing' -Stage 'closed' -LaunchId 'fixed-owned-launch' -Process $null -StreamsDrained 'complete' -NativeExitCode 17 -CloseCompleted $true
            $row = $rows[0].Substring('[selftest-launch] '.Length) | ConvertFrom-Json
            $row.create_no_window | Should Be $true
            $row.hidden | Should Be $true
            $row.stdout_redirected | Should Be $true
            $row.stderr_redirected | Should Be $true
            $row.process_id | Should Be 42
            $row.exact_test_job | Should Be $true
            $row.creation_identity | Should Be 'unavailable'
            $row.scope | Should Match 'absence-uninformative;not-foreign-creator-proof'
            $closed = $rows[1].Substring('[selftest-launch] '.Length) | ConvertFrom-Json
            $closed.launch_id | Should Be $row.launch_id
            $closed.native_exit_code | Should Be 17
            $closed.redirected_streams_drained | Should Be 'complete'
            $closed.containment_close_completed | Should Be $true
            ($rows -join ' ') | Should Not Match 'PrivateAccount|private-tool|secret|--private'
        }
    }
    It 'retains unavailable ownership when the existing process query fails' {
        & {
            $rows = [Collections.Generic.List[string]]::new()
            function Write-Host { param($Object) $rows.Add([string]$Object) }
            $child = [pscustomobject]@{ Id = 43 }
            $child | Add-Member ScriptProperty IsInContainmentJob { throw [InvalidOperationException]::new('private query text') }
            Write-RSSelfTestLaunchDiagnostic -StartInfo ([Diagnostics.ProcessStartInfo]::new()) -InvocationKind 'original' -Stage 'started' -LaunchId 'unavailable' -Process $child
            $row = $rows[0].Substring('[selftest-launch] '.Length) | ConvertFrom-Json
            $row.process_id | Should Be 43
            ($null -eq $row.exact_test_job) | Should Be $true
            ($null -ne $row.identity_error) | Should Be $true
            $rows[0] | Should Not Match 'private query text'
        }
    }
    It 'does not swallow a synthetic fatal identity observation' {
        $child = [pscustomobject]@{ Id = 44 }
        $child | Add-Member ScriptProperty IsInContainmentJob { throw [AccessViolationException]::new('seeded fatal identity query') }
        $r = Invoke-RSTestBlock {
            Write-RSSelfTestLaunchDiagnostic -StartInfo ([Diagnostics.ProcessStartInfo]::new()) -InvocationKind 'original' -Stage 'started' -LaunchId 'fatal-identity' -Process $child
        }
        $r.Succeeded | Should Be $false
        $r.Error.Exception.Message | Should Match 'seeded fatal identity query'
    }
    It 'preserves fatal causes in a multi-error getter aggregate' {
        $child=[pscustomobject]@{Id=47}
        $child|Add-Member ScriptProperty IsInContainmentJob {
            throw [AggregateException]::new('seeded aggregate getter', [Exception[]]@(
                [InvalidOperationException]::new('seeded ordinary getter companion'),
                [OutOfMemoryException]::new('seeded synthetic OOM getter companion')))
        }
        $r=Invoke-RSTestBlock {
            Write-RSSelfTestLaunchDiagnostic -StartInfo ([Diagnostics.ProcessStartInfo]::new()) -InvocationKind 'original' -Stage 'started' -LaunchId 'aggregate-getter' -Process $child
        }
        $r.Succeeded | Should Be $false
        $r.Error.Exception.Message | Should Match 'seeded ordinary getter companion'
        $r.Error.Exception.Message | Should Match 'seeded synthetic OOM getter companion'
    }
}

Describe 'Actual affected build selection and source barrier' {
    BeforeAll {
        Import-Module $helperModule -ErrorAction Stop
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/ValidationImpact.psm1') -ErrorAction Stop
        $tokens=$null;$errors=$null
        $runnerAst=[Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot 'Tools/Run-AllTests.ps1'),[ref]$tokens,[ref]$errors)
        if($errors.Count){throw 'Cannot parse the actual affected build flow.'}
        $request=@($runnerAst.FindAll({param($node)
            $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -ceq 'Get-RSRunnerRequestedTestPlan'
        },$true))
        $statements=@($runnerAst.FindAll({param($node) $node -is [Management.Automation.Language.IfStatementAst]},$true))
        $pre=@($statements|Where-Object {
            $_ -is [Management.Automation.Language.IfStatementAst] -and $_.Extent.Text -match '^if \(\$ValidationMode -ceq' -and
            $_.Extent.Text -match 'Get-RSValidationAffectedBuildSelection'
        })
        $union=@($statements|Where-Object {
            $_ -is [Management.Automation.Language.IfStatementAst] -and $_.Extent.Text -match '^if \(\$buildArgs.ContainsKey'
        })
        $post=@($statements|Where-Object {
            $_ -is [Management.Automation.Language.IfStatementAst] -and $_.Extent.Text -match '^if \(\$useAffectedSelectedBuild\)' -and
            $_.Extent.Text -match '\$afterBuildWorkspace = Get-RSWorkspaceSnapshot'
        })
        $build=@($statements|Where-Object {
            $_ -is [Management.Automation.Language.IfStatementAst] -and $_.Extent.Text -match '^if \(-not \$SkipBuild\)' -and
            $_.Extent.Text -match '& \$buildScript @buildArgs'
        })
        if($request.Count -ne 1 -or $pre.Count -ne 1 -or $union.Count -ne 1 -or $post.Count -ne 1 -or $build.Count -ne 1){throw 'Affected build boundary is absent or ambiguous.'}
        if($pre[0].Extent.StartOffset -ge $build[0].Extent.StartOffset -or $union[0].Extent.StartOffset -ge $build[0].Extent.StartOffset){throw 'Affected selection occurs after native compilation.'}
        $initial=@($pre[0].Parent.Statements|Where-Object {
            $_ -is [Management.Automation.Language.AssignmentStatementAst] -and $_.Left.Extent.Text -in @(
                '$buildArgs','$requiredBuildSelection','$useAffectedSelectedBuild','$prebuildAffectedEntries','$prebuildWorkspaceSnapshot')
        })
        $preText=$pre[0].Extent.Text.Replace('exit (Get-RSValidationExitCode -TerminalState NOT_EVALUATED)',"throw 'compiler-free-not-evaluated'").Replace('exit (Get-RSValidationExitCode -TerminalState BLOCKED_ATTESTATION)',"throw 'compiler-free-source-changed'")
        $script:actualAffectedSetup=(@($request[0].Extent.Text)+@($initial|ForEach-Object {$_.Extent.Text})+@($preText,$union[0].Extent.Text)) -join "`n"
        $script:actualAffectedPost=$post[0].Extent.Text.Replace('exit (Get-RSValidationExitCode -TerminalState BLOCKED_ATTESTATION)',"throw 'affected-build-source-changed'")
        $checks=@($runnerAst.FindAll({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -ceq 'Invoke-RSRunnerCompilerFreeChecks'},$true))
        if($checks.Count -ne 1){throw 'Compiler-free checks are absent or ambiguous.'}
        $script:actualCompilerFreeChecks=$checks[0].Extent.Text
        foreach($name in @('Enter-RSArtifactOperationLock','Save-RSRunnerStaleRunEvidence')) {
            $calls=@($runnerAst.FindAll({param($node) $node -is [Management.Automation.Language.CommandAst] -and $node.GetCommandName() -ceq $name},$true))
            if($calls.Count -ne 1 -or $calls[0].Extent.StartOffset -le $pre[0].Extent.EndOffset){throw 'Native artifact coordination precedes the compiler-free no-work exit.'}
        }
    }

    It 'executes the actual planning statements before build and refuses a changed source before selecting tests' {
        $Suite='Full';$Configuration='Debug';$Platform='x64';$ValidationMode='Affected';$NonInteractive=$true
        $exeFullPath=Join-Path $repoRoot '.build/x64/Debug/RedSalamander.exe'
        $TimeoutMultiplier=1.0;$FailFast=$false;$CaseFilter='';$CommandsFamily='';$SelfTestRepeat=1
        $SelfTestShuffleSeed='';$PerfBudgetPath='';$RequirePerfBudgets=$false;$SelfTestFlakyProofCase='';$SelfTestOrderProofCase='';$ImpactBase='HEAD'
        $script:prebuildFixtureSnapshot=[pscustomobject]@{snapshot_id='a'*64;files=@([pscustomobject]@{path='Tests/ProductUiTests/selected.cpp';old_path=$null})}
        function Import-RSRunnerValidationModules {}
        function Get-RSWorkspaceSnapshot {param($RepoRoot,$ImpactBase) return $script:prebuildFixtureSnapshot}
        . ([scriptblock]::Create($script:actualAffectedSetup))
        $useAffectedSelectedBuild | Should Be $true
        ($buildArgs.ProjectNames -join '|') | Should Be 'ProductUiTests'
        ($requiredBuildSelection -join '|') | Should Be 'Tests/ProductUiTests/ProductUiTests.vcxproj'
        ($prebuildAffectedEntries.Id -join '|') | Should Be 'standalone.product-ui'
        $testPlan=@([pscustomobject]@{Id='standalone.product-ui'},[pscustomobject]@{Id='selftest.commands'})
        . ([scriptblock]::Create($script:actualAffectedPost))
        ($testPlan.Id -join '|') | Should Be 'standalone.product-ui'
        $testPlan=@([pscustomobject]@{Id='standalone.product-ui'},[pscustomobject]@{Id='selftest.commands'})
        $script:prebuildFixtureSnapshot=[pscustomobject]@{snapshot_id='b'*64;files=@()}
        $attempt=Invoke-RSTestBlock {. ([scriptblock]::Create($script:actualAffectedPost))}
        $attempt.Succeeded | Should Be $false
        $attempt.Error.Exception.Message | Should Match 'affected-build-source-changed'
        $testPlan.Count | Should Be 2
    }

    It 'keeps actual Fresh and Resume Full requests on the full solution before compilation' {
        $Suite='Full';$Configuration='Release';$Platform='ARM64'
        function Get-RSWorkspaceSnapshot {throw 'Fresh/Resume must not enter affected selection.'}
        foreach($ValidationMode in @('Fresh','Resume')) {
            . ([scriptblock]::Create($script:actualAffectedSetup))
            $useAffectedSelectedBuild | Should Be $false
            $buildArgs.ContainsKey('ProjectNames') | Should Be $false
            $requiredBuildSelection.Count | Should Be 0
        }
    }

    It 'runs the actual compiler-free command set and stops on an unsuccessful check' {
        $repoRoot=Join-Path $TestDrive 'compiler-free-recording'
        [void][IO.Directory]::CreateDirectory((Join-Path $repoRoot 'Tools'))
        $recording=@'
param([switch]$FailOnFindings,[string]$Format,[switch]$NoReports)
[IO.File]::AppendAllText((Join-Path $PSScriptRoot 'calls.txt'),$MyInvocation.MyCommand.Name+'|'+$FailOnFindings+'|'+$Format+'|'+$NoReports+"`n")
if(Test-Path (Join-Path $PSScriptRoot ($MyInvocation.MyCommand.Name+'.fail'))){$global:LASTEXITCODE=9}else{$global:LASTEXITCODE=0}
'@
        foreach($name in @('Test-Changelog.ps1','Get-ToolInventory.ps1','Get-SpecInventory.ps1')) {
            [IO.File]::WriteAllText((Join-Path $repoRoot ('Tools/'+$name)),$recording)
        }
        . ([scriptblock]::Create($script:actualCompilerFreeChecks))
        Invoke-RSRunnerCompilerFreeChecks
        $calls=@(Get-Content (Join-Path $repoRoot 'Tools/calls.txt'))
        ($calls -join ',') | Should Be 'Test-Changelog.ps1|False||False,Get-ToolInventory.ps1|True|Json|False,Get-SpecInventory.ps1|True||True'
        [IO.File]::WriteAllText((Join-Path $repoRoot 'Tools/Test-Changelog.ps1.fail'),'fail')
        $attempt=Invoke-RSTestBlock {Invoke-RSRunnerCompilerFreeChecks}
        $attempt.Succeeded | Should Be $false
        $attempt.Error.Exception.Message | Should Match 'Test-Changelog.ps1'
        @(Get-Content (Join-Path $repoRoot 'Tools/calls.txt')).Count | Should Be 4
    }

    It 'finishes actual prose and empty selections without a native lease/build and refuses concurrent source edits' {
        $Suite='Full';$Configuration='Debug';$Platform='x64';$ValidationMode='Affected';$NonInteractive=$true
        $exeFullPath=Join-Path $repoRoot '.build/x64/Debug/RedSalamander.exe'
        $TimeoutMultiplier=1.0;$FailFast=$false;$CaseFilter='';$CommandsFamily='';$SelfTestRepeat=1
        $SelfTestShuffleSeed='';$PerfBudgetPath='';$RequirePerfBudgets=$false;$SelfTestFlakyProofCase='';$SelfTestOrderProofCase='';$ImpactBase='HEAD'
        $artifactRoot=Join-Path $TestDrive 'compiler-free-diagnostics'
        $testRunContext=[pscustomobject]@{RunId='fixture'}
        function Import-RSRunnerValidationModules {}
        function Get-RSWorkspaceSnapshot {
            param($RepoRoot,$ImpactBase)
            ++$script:compilerFreeSnapshotCalls
            if($script:compilerFreeMutate -and $script:compilerFreeSnapshotCalls -gt 1){return [pscustomobject]@{snapshot_id='b'*64;files=@()}}
            return $script:prebuildFixtureSnapshot
        }
        function Invoke-RSRunnerCompilerFreeChecks {++$script:compilerFreeCheckCalls}
        function Write-RSAtomicCanonicalJsonFile {
            param($LiteralPath,$InputObject,$SchemaPath,$AllowedRoot)
            if($AllowedRoot -cne $artifactRoot -or -not $SchemaPath.EndsWith('.schema.json')){throw 'Diagnostic write changed its schema/owned root.'}
            $script:compilerFreeWrites+=,$LiteralPath
        }
        function Save-RSRunAllTestsEvidence {param($Context,$Disposition) $script:compilerFreeDisposition=$Disposition}
        foreach($case in @('prose','empty','changed')) {
            $script:compilerFreeSnapshotCalls=0;$script:compilerFreeCheckCalls=0;$script:compilerFreeWrites=@();$script:compilerFreeDisposition=''
            $script:compilerFreeMutate=$case -ceq 'changed'
            $files=if($case -ceq 'empty'){@()}else{@([pscustomobject]@{path='Specs/Testing/example.md';old_path=$null})}
            $script:prebuildFixtureSnapshot=[pscustomobject]@{snapshot_id='a'*64;files=@($files)}
            $runEvidenceArchiveAttempted=$false;$runEvidenceArchived=$false
            $attempt=Invoke-RSTestBlock {. ([scriptblock]::Create($script:actualAffectedSetup))}
            $attempt.Succeeded | Should Be $false
            if($case -ceq 'changed') {
                $attempt.Error.Exception.Message | Should Match 'compiler-free-source-changed'
                $script:compilerFreeWrites.Count | Should Be 0
                $script:compilerFreeDisposition | Should Be ''
            } else {
                $attempt.Error.Exception.Message | Should Match 'compiler-free-not-evaluated'
                $script:compilerFreeWrites.Count | Should Be 3
                $script:compilerFreeDisposition | Should Be 'completed'
            }
            $script:compilerFreeCheckCalls | Should Be $(if($case -ceq 'empty'){0}else{1})
        }
    }
}

Describe 'Dependency-preserving artifact re-attestation flow' {
    BeforeAll {
        $tokens=$null;$errors=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot 'Tools/Run-AllTests.ps1'),[ref]$tokens,[ref]$errors)
        if($errors.Count){throw 'Cannot parse actual re-attestation flow.'}
        $loops=@($ast.FindAll({param($n)$n -is [Management.Automation.Language.ForEachStatementAst] -and $n.Variable.VariablePath.UserPath -ceq 'artifactMutator'},$true))
        if($loops.Count -ne 1){throw 'Expected one actual artifact mutation flow.'}
        $statements=@($loops[0].Body.Statements)
        $capture=@($statements|Where-Object {$_ -is [Management.Automation.Language.AssignmentStatementAst] -and $_.Left.Extent.Text -ceq '$reattestDependencyBuildArguments'})
        $before=@($statements|Where-Object {$_ -is [Management.Automation.Language.AssignmentStatementAst] -and $_.Left.Extent.Text -ceq '$preMutationDependencyIdentity'})
        $after=@($statements|Where-Object {$_ -is [Management.Automation.Language.AssignmentStatementAst] -and $_.Left.Extent.Text -ceq '$restoredDependencyIdentity'})
        $build=@($statements|Where-Object {$_ -is [Management.Automation.Language.TryStatementAst] -and $_.Extent.Text -match '@reattestDependencyBuildArguments'})
        $guard=@($statements|Where-Object {$_ -is [Management.Automation.Language.IfStatementAst] -and $_.Extent.Text -match '^if \(\(\$restoredDependencyIdentity'})
        if($capture.Count -ne 1 -or $before.Count -ne 1 -or $after.Count -ne 1 -or $build.Count -ne 1 -or $guard.Count -ne 1){throw 'Actual dependency-preservation statements are missing or ambiguous.'}
        $captureText=$capture[0].Extent.Text;$buildText=$build[0].Extent.Text
        $guardText=$before[0].Extent.Text+"`n"+$after[0].Extent.Text+"`n"+$guard[0].Extent.Text.Replace('exit (Get-RSValidationExitCode -TerminalState BLOCKED_ATTESTATION)',"throw 'dependency changed'")
        $suspend=@($statements|Where-Object {$_.Extent.Text -match '^Suspend-RSBuildReceipt'})
        $publish=@($statements|Where-Object {$_ -is [Management.Automation.Language.AssignmentStatementAst] -and $_.Left.Extent.Text -ceq '$receipt' -and $_.Right.Extent.Text -ceq '$restoredReceipt'})
        if($suspend.Count -ne 1 -or $publish.Count -ne 1 -or $capture[0].Extent.StartOffset -ge $suspend[0].Extent.StartOffset -or $guard[0].Extent.StartOffset -ge $publish[0].Extent.StartOffset){throw 'Dependency capture/verification occurs outside its safe boundary.'}
    }
    It 'forwards the captured SDK descriptor through the actual build call and keeps Source unchanged' {
        $recordingRoot=Join-Path $TestDrive 'recording-build'
        [void][IO.Directory]::CreateDirectory($recordingRoot)
        @'
param($Configuration,$Platform,$BuildNumber,$MaxCpuCount,[string]$DxUiSdkInputDescriptor='')
[pscustomobject]@{configuration=$Configuration;platform=$Platform;number=$BuildNumber;workers=$MaxCpuCount;hasSdk=$PSBoundParameters.ContainsKey('DxUiSdkInputDescriptor');descriptor=$DxUiSdkInputDescriptor}|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $PSScriptRoot 'recorded.json')
$global:LASTEXITCODE=0
'@ | Set-Content -LiteralPath (Join-Path $recordingRoot 'build.ps1')
        foreach($platformFixture in @('x64','ARM64')){foreach($sdkFixture in @($false,$true)){
            & {
                param($Root,$Capture,$Build,$Target,$Sdk)
                $repoRoot=$Root;$Configuration='Release';$Platform=$Target;$reattestBuildNumber=533
                $preMutationReceipt=[pscustomobject]@{sdk=$Sdk}
                function Get-RSBuildReceiptDependencyBuildArguments {param($RepoRoot,$Receipt) if($Receipt.sdk){return @{DxUiSdkInputDescriptor=(Join-Path $RepoRoot '.build/original SDK descriptor.json')}};return @{}}
                $reattestEnvironmentOverrides=@{};$previousReattestEnvironment=@{}
                . ([scriptblock]::Create($Capture))
                . ([scriptblock]::Create($Build))
                $reattestExitCode | Should Be 0
                $record=Get-Content (Join-Path $Root 'recorded.json') -Raw|ConvertFrom-Json
                $record.hasSdk | Should Be $Sdk
                $record.number | Should Be 533
                $record.workers | Should Be 4
                $record.platform | Should Be $Target
                if($Sdk){$record.descriptor | Should Be (Join-Path $Root '.build/original SDK descriptor.json')}
                else{$record.descriptor | Should Be ''}
            } $recordingRoot $captureText $buildText $platformFixture $sdkFixture
        }}
    }
    It 'refuses Source downgrade, SDK substitution and changed binding before publishing the new receipt' {
        $sdk=@('dxui-recipe=PinnedQualifiedReleaseSdkV2','dxui-sdk-input-key=key','dxui-sdk-manifest=manifest','dxui-sdk-descriptor-sha256=descriptor')
        foreach($case in @(
            @{before=@();after=@();refuse=$false},@{before=$sdk;after=$sdk;refuse=$false},
            @{before=$sdk;after=@();refuse=$true},@{before=@();after=$sdk;refuse=$true},
            @{before=$sdk;after=@($sdk[0],'dxui-sdk-input-key=other',$sdk[2],$sdk[3]);refuse=$true},
            @{before=$sdk;after=@($sdk[0],$sdk[1],'dxui-sdk-manifest=other',$sdk[3]);refuse=$true},
            @{before=$sdk;after=@($sdk[0],$sdk[1],$sdk[2],'dxui-sdk-descriptor-sha256=other');refuse=$true}
        )){
            $preMutationReceipt=[pscustomobject]@{build_arguments=$case.before}
            $restoredReceipt=[pscustomobject]@{build_arguments=$case.after}
            $threw=$false
            try{. ([scriptblock]::Create($guardText))}catch{$threw=$true;$_.Exception.Message | Should Be 'dependency changed'}
            $threw | Should Be $case.refuse
        }
    }
}

Describe 'Run-AllTests standalone scheduling selections' {
    BeforeAll {
        Import-Module $helperModule -ErrorAction Stop
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools/Run-AllTests.ps1') -Raw
        $start = $runner.IndexOf('$lateResourceClasses =', [StringComparison]::Ordinal)
        $end = $runner.IndexOf('if ($earlyStandaloneConfigs.Count -gt 0)', $start, [StringComparison]::Ordinal)
        if ($start -lt 0 -or $end -le $start) { throw 'Cannot find the actual runner scheduling phase.' }
        $schedule = [scriptblock]::Create(@'
param([object[]]$Entries, [hashtable]$Durations)
Set-StrictMode -Version Latest
$standaloneConfigs = @($Entries)
$durationEstimates = $Durations
'@ + "`n" + $runner.Substring($start, $end - $start) + "`n" + @'
[pscustomobject]@{ Early = @($earlyStandaloneConfigs); Late = @($standaloneConfigs) }
'@)
    }

    It 'retains an exclusively interactive remainder under strict mode' {
        $late = [pscustomobject]@{ Id = 'viewer.interactive'; ResourceClasses = @('interactive-desktop') }
        $actual = & $schedule @($late) @{}
        $actual.Early.Count | Should Be 0
        $actual.Late.Count | Should Be 1
        [object]::ReferenceEquals($actual.Late[0], $late) | Should Be $true
    }

    It 'accepts empty and exclusively cheap selections without manufacturing work' {
        $empty = & $schedule @() @{}
        $empty.Early.Count | Should Be 0
        $empty.Late.Count | Should Be 0
        $cheap = [pscustomobject]@{ Id = 'tooling.contract'; ResourceClasses = @('artifact-read-only') }
        $actual = & $schedule @($cheap) @{}
        $actual.Early.Count | Should Be 1
        $actual.Late.Count | Should Be 0
        [object]::ReferenceEquals($actual.Early[0], $cheap) | Should Be $true
    }

    It 'orders cheap work by cost and identity while retaining late work exactly once in order' {
        $entries = @(
            [pscustomobject]@{ Id = 'late.first'; ResourceClasses = @('stateful') },
            [pscustomobject]@{ Id = 'cheap.unknown'; ResourceClasses = @('artifact-read-only') },
            [pscustomobject]@{ Id = 'cheap.b'; ResourceClasses = @('artifact-read-only') },
            [pscustomobject]@{ Id = 'late.second'; ResourceClasses = @('network') },
            [pscustomobject]@{ Id = 'cheap.a'; ResourceClasses = @('artifact-read-only') }
        )
        $actual = & $schedule $entries @{'cheap.a' = 10; 'cheap.b' = 10}
        Assert-RSSequenceEqual -Actual @($actual.Early | ForEach-Object Id) -Expected @('cheap.a', 'cheap.b', 'cheap.unknown') -Message 'Cheap work retains exact cost/identity ordering.'
        Assert-RSSequenceEqual -Actual @($actual.Late | ForEach-Object Id) -Expected @('late.first', 'late.second') -Message 'Late work retains exact input ordering.'
        $scheduled = @($actual.Early) + @($actual.Late)
        $scheduled.Count | Should Be $entries.Count
        @($scheduled | ForEach-Object Id | Sort-Object -Unique).Count | Should Be $entries.Count
        foreach ($entry in $entries) {
            @($scheduled | Where-Object { [object]::ReferenceEquals($_, $entry) }).Count | Should Be 1
        }
    }

    It 'schedules the two Full interactive viewer readers when no cheap entries are selected' {
        $arguments = @{
            RepoRoot = $repoRoot; Platform = 'x64'; Configuration = 'Debug'
            RedSalamanderExePath = Join-Path $repoRoot '.build/x64/Debug/RedSalamander.exe'
        }
        $full = @(Get-RSTestRunPlan -Suite Full @arguments)
        $readers = @($full | Where-Object Id -in @('viewer-pe.interactive', 'viewer-sqlite.interactive'))
        Assert-RSSequenceEqual -Actual @($readers | ForEach-Object Id) -Expected @('viewer-pe.interactive', 'viewer-sqlite.interactive') -Message 'The Full plan keeps both interactive viewer readers.'
        $actual = & $schedule $readers @{}
        $actual.Early.Count | Should Be 0
        Assert-RSSequenceEqual -Actual @($actual.Late | ForEach-Object Id) -Expected @('viewer-pe.interactive', 'viewer-sqlite.interactive') -Message 'Scheduling retains the real interactive viewer readers in order.'
    }
}

Describe 'Runner validation rejection diagnostics' {
    BeforeAll {
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/TestInvocation.psm1')
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/ValidationEvidence.psm1')
        $tokens=$null;$parseErrors=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot 'Tools/Run-AllTests.ps1'),[ref]$tokens,[ref]$parseErrors)
        if($parseErrors.Count){throw 'Actual runner does not parse.'}
        $function=@($ast.FindAll({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -ceq 'Publish-RSRunnerEntryEvidence'},$false))
        if($function.Count -ne 1){throw 'Expected one actual evidence publication boundary.'}
        $script:acceptanceStage=[scriptblock]::Create(@'
[CmdletBinding()]
param($Result)
$entry=[pscustomobject]@{Id='tooling.fixture'}
$validationPlan=@{entries=@([pscustomobject]@{id='tooling.fixture';kind='Pester';outcome_contract=@{static_skip_cases=@()}})}
$validationEvidenceRun=$null
'@ + "`n" + $function[0].Extent.Text + "`n" + 'Publish-RSRunnerEntryEvidence -Entry $entry -Result $Result -StartedUtc ([datetime]::UtcNow) -PostSnapshot @{}')
    }
    It 'retains the rejected contract and skipped names for dictionary and object results without losing an earlier failure' {
        foreach($asObject in @($false,$true)){
            $result=@{ExitCode=0;Passed=1;Failed=0;Skipped=1;Total=2;ResultParsed=$true;CoverageValid=$true;
                Cases=@(@{name='executed';status='passed'},@{name='missing pinned baseline';status='skipped'});
                Failures=@([pscustomobject]@{name='earlier';status='failed';reason='preserve earlier diagnostic';durationMs=0})}
            if($asObject){$result=[pscustomobject]$result}
            $warnings=@()
            $actual=& $script:acceptanceStage $result -WarningVariable warnings
            ('UNALLOWED_SKIP' -in $actual.TerminalResult.reason_codes) | Should Be $true
            $result.ExitCode | Should Be 1
            $result.Failed | Should Be 1
            $result.Failures.Count | Should Be 2
            $result.Failures[0].reason | Should Be 'preserve earlier diagnostic'
            $result.Failures[1].reason | Should Match 'UNALLOWED_SKIP.*missing pinned baseline'
            ($warnings -join ' ') | Should Match 'UNALLOWED_SKIP.*missing pinned baseline'
            @($result.Cases|Where-Object status -eq 'passed').Count | Should Be 1
        }
    }
}

Describe 'Run-AllTests inventory desktop admission' {
    It 'keeps native execution leased and lists inventory without desktop admission' {
        Import-Module $helperModule -ErrorAction Stop
        $tokens = $null
        $errors = $null
        $ast = [Management.Automation.Language.Parser]::ParseFile(
            (Join-Path $repoRoot 'Tools/Run-AllTests.ps1'), [ref]$tokens, [ref]$errors)
        @($errors).Count | Should Be 0
        & {
            foreach ($name in @('Invoke-RSSelfTestProcess', 'Invoke-RSSelfTestCaseList')) {
                $function = $ast.Find({ param($node)
                    $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
                }, $true)
                if (-not $function) { throw "Missing actual runner function: $name" }
                . ([scriptblock]::Create($function.Extent.Text))
            }
            $fixtureRoot = New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('native-inventory-' + [guid]::NewGuid().ToString('N'))
            $testRunContext = @{
                TestRoot = (Get-RSTestSandboxRoot -RepoRoot $repoRoot)
                RunRoot = $fixtureRoot
                ArtifactRoot = Join-Path $fixtureRoot 'artifacts/selftest/last_run'
            }
            $admissions = [Collections.Generic.List[bool]]::new()
            $children = [Collections.Generic.List[object]]::new()
            $closed = [Collections.Generic.List[object]]::new()
            $launchRows = [Collections.Generic.List[object]]::new()
            function Write-Host {
                param($Object)
                if ([string]$Object -like '[[]selftest-launch] *') {
                    $launchRows.Add((([string]$Object).Substring('[selftest-launch] '.Length) | ConvertFrom-Json))
                }
            }
            function Test-RSTestEntryRequiresInteractiveDesktop { param($Entry) return $Entry.RequiresInteractiveDesktop }
            function Invoke-RSInteractiveDesktopOperation {
                param([bool]$RequiresInteractiveDesktop, $Operation)
                $admissions.Add($RequiresInteractiveDesktop)
                & $Operation
            }
            function Start-RSContainedProcess {
                param($ProcessStartInfo)
                $children.Add($ProcessStartInfo)
                $process = [pscustomobject]@{
                    Id = 12345
                    ExitCode = 0
                    StandardOutput = [IO.StringReader]::new('{"suites":[{"suite":"Commands","cases":["cmd_inventory_fixture"]}]}')
                    StandardError = [IO.StringReader]::new('')
                }
                $process | Add-Member ScriptMethod WaitForExit { }
                return $process
            }
            function Close-RSContainedProcess {
                param($Process)
                $closed.Add($Process)
                $Process.StandardOutput.Dispose()
                $Process.StandardError.Dispose()
            }
            $entry = [pscustomobject]@{
                Path = 'fixture.exe'; WorkingDirectory = $TestDrive
                Arguments = @('--commands-selftest', '--selftest-case=cmd_inventory_fixture')
                RequiresInteractiveDesktop = $true
            }
            Invoke-RSSelfTestProcess -Entry $entry -Arguments $entry.Arguments | Should Be 0
            $inventory = Invoke-RSSelfTestCaseList -Entry $entry
            $inventory.suites[0].cases[0] | Should Be 'cmd_inventory_fixture'
            $children.Count | Should Be 2
            $closed.Count | Should Be 2
            ($children[0].ArgumentList -contains '--selftest-list-cases') | Should Be $false
            ($children[1].ArgumentList -contains '--selftest-list-cases') | Should Be $true
            ($children[1].ArgumentList -contains '--selftest-case=cmd_inventory_fixture') | Should Be $true
            $admissions.Count | Should Be 2
            $admissions[0] | Should Be $true
            $admissions[1] | Should Be $false
            ($launchRows | Where-Object invocation -eq 'original' | ForEach-Object stage) -join ',' | Should Be 'before-start,started,exited,before-close,closed'
            ($launchRows | Where-Object invocation -eq 'listing' | ForEach-Object stage) -join ',' | Should Be 'before-start,started,exited,before-close,closed'
            @($launchRows | Where-Object { $_.stage -eq 'started' -and $_.create_no_window }).Count | Should Be 2
            @($launchRows | Where-Object { $_.invocation -eq 'listing' -and $_.stage -eq 'exited' -and $_.redirected_streams_drained -eq 'complete' }).Count | Should Be 1
            @($launchRows | Where-Object { $_.stage -eq 'closed' -and $_.containment_close_completed }).Count | Should Be 2
            # The selected marked root's drive supplies a real default without initializing another volume.
            $oldRoot = [Environment]::GetEnvironmentVariable('REDSALAMANDER_TEST_ROOT', 'Process')
            $oldLegacy = [Environment]::GetEnvironmentVariable('REDSALAMANDER_SELFTEST_ROOT', 'Process')
            $selectedRoot = $testRunContext.TestRoot
            try {
                [Environment]::SetEnvironmentVariable('REDSALAMANDER_TEST_ROOT', $null, 'Process')
                [Environment]::SetEnvironmentVariable('REDSALAMANDER_SELFTEST_ROOT', $null, 'Process')
                $testRunContext.TestRoot = Get-RSTestSandboxRoot -RepoRoot $selectedRoot
                $testRunContext.TestRoot | Should Be $selectedRoot
                (Invoke-RSSelfTestProcess -Entry $entry -Arguments $entry.Arguments) | Should Be 0
            } finally {
                [Environment]::SetEnvironmentVariable('REDSALAMANDER_TEST_ROOT', $oldRoot, 'Process')
                [Environment]::SetEnvironmentVariable('REDSALAMANDER_SELFTEST_ROOT', $oldLegacy, 'Process')
            }
        }
    }
}

Describe 'Run-AllTests runner source contracts' {
    It 'admits all six native profiles through the real runner and deployment preflights' {
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $start = $runner.IndexOf('if ($ValidationMode -eq ''Resume'')', [StringComparison]::Ordinal)
        $end = $runner.IndexOf('# --- Helpers ---', $start, [StringComparison]::Ordinal)
        $runnerPreflight = [scriptblock]::Create(@'
param($Platform, $Configuration)
function Exit-RSInvalidRunnerInvocation { param([string]$Message) throw $Message }
$ValidationMode = 'Fresh'; $Suite = 'Full'; $ResumeFrom = ''; $ExplainPlan = $false
$ApplyLegacySandboxCleanup = $false
'@ + "`n" + $runner.Substring($start, $end - $start))
        $deployment = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Tests\RedSalamanderPluginDeployment.Tests.ps1') -Raw
        $start = $deployment.IndexOf('$script:selectedPlatform = [Environment]::GetEnvironmentVariable', [StringComparison]::Ordinal)
        $end = $deployment.IndexOf('$script:outputDir =', $start, [StringComparison]::Ordinal)
        # BeforeAll's script variables become local to this isolated invocation;
        # otherwise unrelated Pester caller variables can shadow their values.
        $deploymentPreflight = [scriptblock]::Create(
            $deployment.Substring($start, $end - $start).Replace('$script:selected', '$local:selected'))
        $previousPlatform = $env:RS_VALIDATION_PLATFORM
        $previousConfiguration = $env:RS_VALIDATION_CONFIGURATION
        $previousBuildNumber = $env:RS_VALIDATION_BUILD_NUMBER
        try {
            $env:RS_VALIDATION_BUILD_NUMBER = '533'
            foreach ($Platform in @('x64', 'ARM64')) {
                foreach ($Configuration in @('Debug', 'Release', 'ASan Debug')) {
                    $env:RS_VALIDATION_PLATFORM = $Platform
                    $env:RS_VALIDATION_CONFIGURATION = $Configuration
                    & $runnerPreflight $Platform $Configuration
                    & $deploymentPreflight
                }
            }
            $rejected = $false
            try { & $runnerPreflight ARM64 Unknown } catch { $rejected = $true }
            $rejected | Should Be $true
            $env:RS_VALIDATION_CONFIGURATION = 'Unknown'
            $rejected = $false
            try { & $deploymentPreflight } catch { $rejected = $true }
            $rejected | Should Be $true
            $env:RS_VALIDATION_CONFIGURATION = 'Debug'; $env:RS_VALIDATION_PLATFORM = 'Unknown'
            $rejected = $false
            try { & $deploymentPreflight } catch { $rejected = $true }
            $rejected | Should Be $true
            $env:RS_VALIDATION_PLATFORM = 'x64'
            $env:RS_VALIDATION_CONFIGURATION = 'Release'
            foreach ($invalidNumber in @('', '0', '65536', 'not-a-number')) {
                $env:RS_VALIDATION_BUILD_NUMBER = $invalidNumber
                $rejected = $false
                try { & $deploymentPreflight } catch { $rejected = $true }
                $rejected | Should Be $true
            }
            $env:RS_VALIDATION_BUILD_NUMBER = '533'
            & $deploymentPreflight
            $deploymentTokens = $null; $deploymentErrors = $null
            $deploymentAst = [Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $repoRoot 'Tools/Tests/RedSalamanderPluginDeployment.Tests.ps1'),
                [ref]$deploymentTokens, [ref]$deploymentErrors)
            @($deploymentErrors).Count | Should Be 0
            $afterAll = $deploymentAst.Find({ param($node)
                $node -is [Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'AfterAll'
            }, $true)
            $null -eq $afterAll | Should Be $false
            $afterAllBody = $afterAll.CommandElements[1].ScriptBlock.Extent.Text
            $afterAllBody = $afterAllBody.Substring(1, $afterAllBody.Length - 2).Replace(
                '$script:deploymentArtifactOperation', '$local:deploymentArtifactOperation')
            $cleanup = [scriptblock]::Create($afterAllBody)
            & {
                Set-StrictMode -Version Latest
                $local:deploymentArtifactOperationLock = $null
                $local:deploymentArtifactOperationScope = $null
                $env:RS_VALIDATION_BUILD_NUMBER = '0'
                $primaryMessage = ''
                try { & $deploymentPreflight } catch { $primaryMessage = $_.Exception.Message }
                finally { . $cleanup }
                $primaryMessage | Should Be 'RS_VALIDATION_BUILD_NUMBER must be the validated pre-mutation receipt build number.'
                $null -eq $local:deploymentArtifactOperationLock | Should Be $true
                $null -eq $local:deploymentArtifactOperationScope | Should Be $true

                $expectedLock = [pscustomobject]@{ id = 'fixture-lock' }
                $observation = [pscustomobject]@{ Calls = 0; Lock = $null }
                function Exit-RSArtifactOperationLock {
                    param($Lock)
                    $observation.Calls++
                    $observation.Lock = $Lock
                }
                $local:deploymentArtifactOperationLock = $expectedLock
                $local:deploymentArtifactOperationScope = [pscustomobject]@{ id = 'fixture-scope' }
                . $cleanup
                $observation.Calls | Should Be 1
                [object]::ReferenceEquals($observation.Lock, $expectedLock) | Should Be $true
                $null -eq $local:deploymentArtifactOperationLock | Should Be $true
                $null -eq $local:deploymentArtifactOperationScope | Should Be $true
            }
        } finally {
            $env:RS_VALIDATION_PLATFORM = $previousPlatform
            $env:RS_VALIDATION_CONFIGURATION = $previousConfiguration
            $env:RS_VALIDATION_BUILD_NUMBER = $previousBuildNumber
        }
    }

    It 'schedules an empty or interactive-only standalone remainder after PR deferral' {
        Import-Module $helperModule -Force
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools/Run-AllTests.ps1') -Raw
        $start = $runner.IndexOf('$lateResourceClasses =', [StringComparison]::Ordinal)
        $end = $runner.IndexOf('if ($earlyStandaloneConfigs.Count -gt 0)', $start, [StringComparison]::Ordinal)
        ($start -ge 0 -and $end -gt $start) | Should Be $true
        $scheduler = [scriptblock]::Create(
            'param($standaloneConfigs,$durationEstimates)' + "`n" +
            $runner.Substring($start, $end - $start) + "`n" +
            '[pscustomobject]@{ Early=@($earlyStandaloneConfigs | ForEach-Object Id); Late=@($standaloneConfigs | ForEach-Object Id) }')
        $plan = @(Get-RSTestRunPlan -Suite Full -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build/x64/Debug/RedSalamander.exe'))
        $late = @($plan | Where-Object { $_.Id -in @('viewer-pe.interactive', 'viewer-sqlite.interactive') })
        $early = @($plan | Where-Object { $_.Id -eq 'standalone.product-ui' })
        $late.Count | Should Be 2
        $early.Count | Should Be 1
        $scenarios = @(
            [pscustomobject]@{ Entries=@(); Early=@(); Late=@() }
            [pscustomobject]@{ Entries=$late; Early=@(); Late=@('viewer-pe.interactive','viewer-sqlite.interactive') }
            [pscustomobject]@{ Entries=@($early)+@($late); Early=@('standalone.product-ui'); Late=@('viewer-pe.interactive','viewer-sqlite.interactive') }
        )
        foreach ($scenario in $scenarios) {
            $scheduled = & $scheduler $scenario.Entries @{}
            ($scheduled.Early -join ',') | Should Be ($scenario.Early -join ',')
            ($scheduled.Late -join ',') | Should Be ($scenario.Late -join ',')
        }
    }

    It 'passes the frozen build number only during an artifact writer and restores it on failure' {
        $tokens = $null; $parseErrors = $null
        $ast = [Management.Automation.Language.Parser]::ParseFile(
            (Join-Path $repoRoot 'Tools/Run-AllTests.ps1'), [ref]$tokens, [ref]$parseErrors)
        @($parseErrors).Count | Should Be 0
        $runnerFunction = $ast.Find({ param($node)
            $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
                $node.Name -eq 'Invoke-RSRunnerStandaloneValidationEntry'
        }, $true)
        $null -eq $runnerFunction | Should Be $false
        $runnerText = [IO.File]::ReadAllText((Join-Path $repoRoot 'Tools/Run-AllTests.ps1'))
        $numberStart = $runnerText.IndexOf('$buildNumberArgument = @($preMutationReceipt.build_arguments', [StringComparison]::Ordinal)
        $numberEnd = $runnerText.IndexOf('# Fail closed before the writer', $numberStart, [StringComparison]::Ordinal)
        if ($numberStart -lt 0 -or $numberEnd -le $numberStart) { throw 'Missing actual receipt build-number validation.' }
        $numberValidation = $runnerText.Substring($numberStart, $numberEnd - $numberStart).Replace(
            'exit (Get-RSValidationExitCode -TerminalState BLOCKED_ATTESTATION)', "throw 'blocked receipt'")
        $parseReceiptNumber = [scriptblock]::Create('param($preMutationReceipt)' + [Environment]::NewLine + $numberValidation + [Environment]::NewLine + '$reattestBuildNumber')
        (& $parseReceiptNumber ([pscustomobject]@{ build_arguments = @('build-number=533') })) | Should Be 533
        foreach ($badReceipt in @(
                [pscustomobject]@{ build_arguments = @('build-number=533', 'build-number=bad') },
                [pscustomobject]@{ build_arguments = @('build-number=0') },
                [pscustomobject]@{ build_arguments = @('build-number=65536') },
                [pscustomobject]@{ build_arguments = @('build-number=bad') })) {
            $caughtMessage = ''
            try { & $parseReceiptNumber $badReceipt } catch { $caughtMessage = $_.Exception.Message }
            $caughtMessage | Should Be 'blocked receipt'
        }
        & {
            . ([scriptblock]::Create($runnerFunction.Extent.Text))
            $validationEvidenceRun = $null
            $Platform = 'x64'; $Configuration = 'Release'
            $failureClassificationEnabled = $false
            $artifactRoot = ''; $initialWorkspaceSnapshot = [pscustomobject]@{ snapshot_id = 'same' }
            $observation = [pscustomobject]@{ Calls = 0; BuildNumber = ''; CiNumber = ''; Throw = $false }
            function Write-Header { param($Message) }
            function Assert-RSRunnerArtifactReadBarrier { param($Entry) }
            function Invoke-RSTestPlanEntry {
                param($Entry, $RepoRoot, $ArtifactRoot)
                $observation.Calls++
                $observation.BuildNumber = [Environment]::GetEnvironmentVariable('RS_VALIDATION_BUILD_NUMBER', 'Process')
                $observation.CiNumber = [Environment]::GetEnvironmentVariable('GITHUB_RUN_NUMBER', 'Process')
                if ($observation.Throw) { throw 'fixture writer failure' }
                return [pscustomobject]@{ ExitCode = 0 }
            }
            function Add-RSTestResultClassification { param($Result) return $Result }
            function Import-RSRunnerValidationModules {}
            function Publish-RSRunnerWorkspaceSnapshot { param($Label) return [pscustomobject]@{ snapshot_id = 'same' } }
            function Get-RSObjectValue { param($Object, $Names, $DefaultValue) return $DefaultValue }
            $entry = [pscustomobject]@{ Id = 'fixture.writer'; Name = 'fixture'; Kind = 'Pester'; Path = ''; Arguments = @(); ArtifactWriteIds = @('profile') }
            $previousNumber = [Environment]::GetEnvironmentVariable('RS_VALIDATION_BUILD_NUMBER', 'Process')
            $previousCi = [Environment]::GetEnvironmentVariable('GITHUB_RUN_NUMBER', 'Process')
            try {
                [Environment]::SetEnvironmentVariable('RS_VALIDATION_BUILD_NUMBER', 'prior', 'Process')
                [Environment]::SetEnvironmentVariable('GITHUB_RUN_NUMBER', '64', 'Process')
                [void](Invoke-RSRunnerStandaloneValidationEntry -Entry $entry -DeferEvidence -ArtifactBuildNumber 533)
                $observation.Calls | Should Be 1
                $observation.BuildNumber | Should Be '533'
                $observation.CiNumber | Should Be '64'
                [Environment]::GetEnvironmentVariable('RS_VALIDATION_BUILD_NUMBER', 'Process') | Should Be 'prior'
                $observation.Throw = $true
                $caughtMessage = ''
                try { Invoke-RSRunnerStandaloneValidationEntry -Entry $entry -DeferEvidence -ArtifactBuildNumber 533 } catch { $caughtMessage = $_.Exception.Message }
                $caughtMessage | Should Be 'fixture writer failure'
                $observation.Calls | Should Be 2
                $observation.BuildNumber | Should Be '533'
                [Environment]::GetEnvironmentVariable('RS_VALIDATION_BUILD_NUMBER', 'Process') | Should Be 'prior'
                foreach ($invalid in @(0, 65536)) {
                    $caughtMessage = ''
                    try { Invoke-RSRunnerStandaloneValidationEntry -Entry $entry -DeferEvidence -ArtifactBuildNumber $invalid } catch { $caughtMessage = $_.Exception.Message }
                    $caughtMessage | Should Be 'An artifact writer requires the validated pre-mutation build number.'
                    $observation.Calls | Should Be 2
                    [Environment]::GetEnvironmentVariable('RS_VALIDATION_BUILD_NUMBER', 'Process') | Should Be 'prior'
                }
            } finally {
                [Environment]::SetEnvironmentVariable('RS_VALIDATION_BUILD_NUMBER', $previousNumber, 'Process')
                [Environment]::SetEnvironmentVariable('GITHUB_RUN_NUMBER', $previousCi, 'Process')
            }
        }
    }

    It 'rejects an executable outside the selected profile before acquiring its artifact lock' {
        $runnerSource = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $validationIndex = $runnerSource.IndexOf(
            'The -ExePath compatibility parameter must name the selected repository profile',
            [StringComparison]::Ordinal)
        $lockIndex = $runnerSource.IndexOf('$artifactOperationLock = $null', [StringComparison]::Ordinal)

        ($validationIndex -ge 0) | Should Be $true
        ($lockIndex -gt $validationIndex) | Should Be $true
        $runnerSource | Should Match '\$expectedExeFullPath\s*=\s*\[IO\.Path\]::GetFullPath'
        $runnerSource | Should Match '\[string\]::Equals\([\s\S]*?\[StringComparison\]::OrdinalIgnoreCase'
        $runnerSource | Should Match 'Refusing uncoordinated executable:'
    }

    It 'restores Startrail module commands after nested build and Pester scope boundaries' {
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $runner | Should Match 'function Import-RSRunnerValidationModules'
        ([regex]::Matches($runner, 'Import-RSRunnerValidationModules')).Count | Should BeGreaterThan 2
        $afterReceipt = $runner.IndexOf('if ($null -eq $receipt)', [StringComparison]::Ordinal)
        $afterEntry = $runner.IndexOf('Invoke-RSTestPlanEntry', [StringComparison]::Ordinal)
        $runner.IndexOf('Import-RSRunnerValidationModules', $afterReceipt, [StringComparison]::Ordinal) | Should BeGreaterThan $afterReceipt
        $runner.IndexOf('Import-RSRunnerValidationModules', $afterEntry, [StringComparison]::Ordinal) | Should BeGreaterThan $afterEntry
    }

    It 'binds Resume fingerprints to the validated origin terminal artifact epoch' {
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $originRead = $runner.IndexOf('$resolvedOrigin = Resolve-RSValidationRunDirectory', [StringComparison]::Ordinal)
        $stateBind = $runner.IndexOf('$resumeOriginState = $resolvedOrigin.State', [StringComparison]::Ordinal)
        $epochBind = $runner.IndexOf('$artifactEpoch = [int64]$resumeOriginState.artifact_epoch', [StringComparison]::Ordinal)
        $fingerprints = $runner.IndexOf('$entryFingerprintRecord = New-RSRunnerEntryFingerprintRecord', [StringComparison]::Ordinal)
        ($originRead -ge 0) | Should Be $true
        ($stateBind -gt $originRead) | Should Be $true
        ($epochBind -gt $stateBind) | Should Be $true
        ($fingerprints -gt $epochBind) | Should Be $true
    }

    It 'requires an exact suite match and routes every entry through a normalized terminal result' {
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $runner | Should Match 'if \(\$suiteName -eq \$sc\.Name -and \$null -ne \$suiteCasesProperty\)'
        $runner | Should Not Match 'if \(\$suiteName -eq \$sc\.Name -or \$null -ne \$suiteCasesProperty\)'
        $runner | Should Match '\$totalCount\s*=\s*\[int64\]\(Get-JsonValue \$pesterResult'
        $runner | Should Match 'New-RSValidationTerminalResult -EntryContract \$portableEntry\[0\]'
        $runner | Should Match "exit \(Get-RSValidationExitCode -TerminalState NOT_EVALUATED\)"
        $runner | Should Match '\$resultArtifactPath\s*=\s*\$null'
        $runner | Should Match '(?s)\$resultArtifactPath\s*=\s*\$jsonPath.+?-CandidateArtifact\s+@\(\$resultArtifactPath\)'
        $runner | Should Not Match '-CandidateArtifact\s+\$jsonCandidates'
        $selfTestCommon = Get-Content -LiteralPath (Join-Path $repoRoot 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp') -Raw
        $selfTestCommon | Should Match '"skip_class", CaseSkipClassName\(testCase\)'
        $selfTestCommon | Should Match 'return "declared-capability"'
        $selfTestCommon | Should Match 'return "unexpected"'
    }

    It 'suspends the selected receipt and isolates profile inputs before any artifact writer' {
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $deployment = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Tests\RedSalamanderPluginDeployment.Tests.ps1') -Raw
        $runner | Should Match '(?s)Suspend-RSBuildReceipt.+?Start-RSValidationArtifactMutation.+?Invoke-RSRunnerStandaloneValidationEntry -Entry \$artifactMutator'
        $runner | Should Match 'Complete-RSValidationArtifactMutation'
        $runner | Should Match 'function Assert-RSRunnerArtifactReadBarrier'
        $runner | Should Match "RS_VALIDATION_PLATFORM"
        $runner | Should Match "RS_VALIDATION_CONFIGURATION"
        $runner | Should Match '(?s)previousProfileEnvironment.+?finally.+?SetEnvironmentVariable'
        $deployment | Should Match "GetEnvironmentVariable\('RS_VALIDATION_PLATFORM'"
        $deployment | Should Match "GetEnvironmentVariable\('RS_VALIDATION_CONFIGURATION'"
        $deployment | Should Match '''\.build\\\{0\}\\\{1\}'' -f \$selectedPlatform, \$selectedConfiguration'
        $deployment | Should Not Match '\.build\\x64\\Debug'
        $deployment | Should Match '''-Configuration'', \$Configuration, ''-Platform'', \$Platform'
        $deployment | Should Match 'Invoke-RSTargetedBuildForDeploymentTest -Platform \$selectedPlatform -Configuration \$selectedConfiguration -BuildNumber \$selectedBuildNumber'
    }

It 'binds post-writer fingerprints to the restored receipt and matches seeded Resume construction' {
    $runnerPath=Join-Path $repoRoot 'Tools/Run-AllTests.ps1'
    $runnerText=[IO.File]::ReadAllText($runnerPath)
    $tokens=$null;$errors=$null
    $runnerAst=[Management.Automation.Language.Parser]::ParseFile($runnerPath,[ref]$tokens,[ref]$errors)
    @($errors).Count | Should Be 0
    $builders=@($runnerAst.FindAll({param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -ceq 'New-RSRunnerEntryFingerprintRecord'
    },$false))
    $mutators=@($runnerAst.FindAll({param($node)
        $node -is [Management.Automation.Language.ForEachStatementAst] -and
        $node.Variable.VariablePath.UserPath -ceq 'artifactMutator'
    },$false))
    $builders.Count | Should Be 1
    $mutators.Count | Should Be 1
    $statements=@($mutators[0].Body.Statements)
    $restore=@($statements | Where-Object {
        $_ -is [Management.Automation.Language.AssignmentStatementAst] -and
        $_.Left -is [Management.Automation.Language.VariableExpressionAst] -and
        $_.Left.VariablePath.UserPath -ceq 'receipt' -and
        $_.Right.Extent.Text -ceq '$restoredReceipt'
    })
    $publish=@($statements | Where-Object {
        $_ -is [Management.Automation.Language.AssignmentStatementAst] -and
        $_.Left -is [Management.Automation.Language.VariableExpressionAst] -and
        $_.Left.VariablePath.UserPath -ceq 'entryFingerprintRecord'
    })
    # Runner setup lives inside its outer try, not EndBlock's direct statements.
    $initialBindings=@($runnerAst.FindAll({param($node)
        $node -is [Management.Automation.Language.AssignmentStatementAst] -and
        $node.Left -is [Management.Automation.Language.VariableExpressionAst] -and
        $node.Left.VariablePath.UserPath -ceq 'buildReceiptBindingDigest'
    },$false) | Where-Object { $_.Extent.StartOffset -lt $builders[0].Extent.StartOffset })
    $restore.Count | Should Be 1
    $publish.Count | Should Be 1
    $initialBindings.Count | Should Be 1
    # The actual contiguous post-reattest transition ends at fingerprint
    # construction, before later IO/state publication. No production text edits.
    $transitionText=$runnerText.Substring($restore[0].Extent.StartOffset,
        $publish[0].Extent.EndOffset-$restore[0].Extent.StartOffset)
    foreach ($configurationFixture in @('Debug','Release')) {
        foreach ($changedReceiptFixture in @($true,$false)) {
            & {
                param($Checkout,$BuilderText,$TransitionText,$InitialBindingText,$Profile,$ChangeReceipt)
                Import-Module (Join-Path $Checkout 'Tools/Modules/Testing/ValidationFingerprint.psm1') -Scope Local -ErrorAction Stop
                . ([scriptblock]::Create($BuilderText))
                $Platform='x64';$Configuration=$Profile
                $initialWorkspaceSnapshot=[pscustomobject]@{snapshot_id=('b'*64)}
                $runnerDependencyDigests=@{'tools/run-all-tests.ps1'= ('5'*64)}
                $quarantineDigest='6'*64;$failureClassificationEnabled=$false
                $entry=[pscustomobject][ordered]@{
                    id='selftest.commands';display_name='Commands';kind='SelfTest'
                    path=('.build/x64/'+$Profile+'/RedSalamander.exe');arguments=@('--commands-selftest')
                    working_directory='.';result_contract_id='result.commands'
                    impact_tags=@('test.commands');input_sets=@('source.commands');artifact_ids=@('artifact.profile')
                    artifact_read_ids=@('artifact.profile');artifact_write_ids=@();produces_artifact_ids=@()
                    invalidates_receipt_scopes=@();cache_policy='ExactArtifact';environment_inputs=@('env.profile')
                    coverage_contract=[pscustomobject]@{suite='selftest.commands';family='Commands';exact_cases=@();repeat=1;order_identity='commands.default'}
                    outcome_contract=[pscustomobject]@{pass_required_cases=@('selected');static_skip_cases=@();capability_bound_skip_cases=@();forbidden_skip_classes=@('unclassified')}
                    order_contract='broad-same-process';resource_classes=@('artifact-read-only')
                    estimated_duration_key='duration.commands';requires_interactive_desktop=$false
                }
                $testPlan=@([pscustomobject]@{Id='selftest.commands'})
                $validationPlan=[pscustomobject]@{plan_digest=('7'*64);coverage_plan_digest=('a'*64);entries=@($entry)}
                # Fingerprint metadata fixtures follow ValidationFingerprint.Tests;
                # they are not fake build receipts offered as runtime attestation.
                $receipt=[pscustomobject][ordered]@{
                    receipt_id=('c'*64);source_snapshot_id=('b'*64);platform='x64';configuration=$Profile
                    target='Build';tests_enabled=$true;toolchain_identity_digest=('d'*64);vcpkg_identity_digest=('e'*64)
                    ghostty_runtime_identity=('f'*64);project_graph_digest=('1'*64);runtime_dependency_digest=('2'*64)
                    outputs=@([pscustomobject]@{id='artifact.app';role='executable';relative_path=('.build/x64/'+$Profile+'/RedSalamander.exe');size_bytes=1;sha256=('3'*64);runtime_closure=@()})
                }
                $restoredReceipt=$receipt
                if ($ChangeReceipt) {
                    $restoredReceipt=$receipt.PSObject.Copy()
                    $restoredReceipt.receipt_id='9'*64
                    $restoredReceipt.outputs=@([pscustomobject]@{id='artifact.app';role='executable';relative_path=('.build/x64/'+$Profile+'/RedSalamander.exe');size_bytes=2;sha256=('4'*64);runtime_closure=@()})
                }
                $artifactEpoch=0L
                . ([scriptblock]::Create($InitialBindingText))
                $initialDigest=$buildReceiptBindingDigest
                [void](New-RSRunnerEntryFingerprintRecord -ExecutionEntries $testPlan -PortablePlan $validationPlan)
                # StartMutation has already advanced the production epoch before
                # the captured transition. This metadata-only cut point follows real byte
                # verification in production; no build IO is exercised here.
                $artifactEpoch=1L
                . ([scriptblock]::Create($TransitionText))
                $postWriter=$entryFingerprintRecord
                $restoredDigest=Get-RSValidationBuildReceiptBindingDigest -BuildReceipt $restoredReceipt
                if ($ChangeReceipt) { $restoredDigest | Should Not Be $initialDigest }
                else { $restoredDigest | Should Be $initialDigest }
                $postWriter.build_receipt_id | Should Be $restoredReceipt.receipt_id
                $postWriter.artifact_epoch | Should Be 1
                $postWriter.entries.Count | Should Be 1
                # Independent normal caller omits the optional cached binding,
                # so canonical code recomputes it from the restored receipt.
                $expected=Get-RSValidationEntryFingerprint -EntryContract $entry `
                    -CoveragePlanDigest $validationPlan.coverage_plan_digest -WorkspaceSnapshot $initialWorkspaceSnapshot `
                    -BuildReceipt $restoredReceipt -InputSetDigests @{'source.commands'=$initialWorkspaceSnapshot.snapshot_id} `
                    -RunnerDependencyDigests $runnerDependencyDigests -CapabilityInputs @{'env.profile'=($Platform+'|'+$Configuration)} `
                    -QuarantineDigest $quarantineDigest -ClassificationMode disabled -ArtifactEpoch 1
                $postWriter.entries[0].component_digests.build_artifact | Should Be $expected.ComponentDigests.build_artifact
                $postWriter.entries[0].fingerprint | Should Be $expected.Fingerprint
                $testPlan[0].EntryFingerprintComponents.build_artifact | Should Be $expected.ComponentDigests.build_artifact
                # Exact Resume seeds the validated terminal epoch, then computes
                # the normal initial receipt binding. Exercise that same initial
                # statement and real production builder with unchanged metadata.
                $receipt=$restoredReceipt;$artifactEpoch=1L
                . ([scriptblock]::Create($InitialBindingText))
                $resumeConstruction=New-RSRunnerEntryFingerprintRecord -ExecutionEntries $testPlan -PortablePlan $validationPlan
                $resumeConstruction.entries[0].fingerprint | Should Be $postWriter.entries[0].fingerprint
                $resumeConstruction.entries[0].component_digests.build_artifact | Should Be $postWriter.entries[0].component_digests.build_artifact
            } $repoRoot $builders[0].Extent.Text $transitionText $initialBindings[0].Extent.Text $configurationFixture $changedReceiptFixture
        }
    }
}
}

Describe 'Direct Commands no-activation admission' {
    BeforeAll {
        Import-Module $helperModule -Force -ErrorAction Stop
    }

    It 'admits only one exact direct case without proofs or a desktop lease' {
        foreach ($caseName in @('cmd_directory_cache_invalidation_during_enumeration_is_retained', 'folderView_drop_integrity_guards',
                'cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation', 'cmd_guarded_output_and_unpack_policy_contracts',
                'cmd_pane_batchRename_admission_worker_owned_cancellable', 'cmd_pane_changeCase_task_payload_truth', 'main_menu_information_architecture')) {
            $arguments = @{
                Suite = 'Commands'
                RepoRoot = $repoRoot
                Platform = 'x64'
                Configuration = 'Debug'
                RedSalamanderExePath = Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe'
            }
            foreach ($case in @($caseName, ($caseName + '*'), ($caseName + '_'), $caseName.ToUpperInvariant(), "$caseName ", "$caseName,cmd_natural_name_sorting_contracts", '')) {
                $plan = @(Get-RSTestRunPlan @arguments -CaseFilter $case)
                $exact = $case -ceq $caseName
                $plan.Count | Should Be 1
                $plan[0].RequiresInteractiveDesktop | Should Be (-not $exact)
                ($plan[0].ResourceClasses -contains 'interactive-desktop') | Should Be (-not $exact)
                ($plan[0].EnvironmentInputs -contains 'env.interactive-desktop') | Should Be (-not $exact)
                ($plan[0].Arguments -contains '--selftest-no-activate') | Should Be $exact
            }

            foreach ($proof in @('SelfTestFlakyProofCase', 'SelfTestOrderProofCase')) {
                $arguments[$proof] = $caseName
                $entry = @(Get-RSTestRunPlan @arguments -CaseFilter $caseName)[0]
                $entry.RequiresInteractiveDesktop | Should Be $true
                ($entry.Arguments -contains '--selftest-no-activate') | Should Be $false
                [void]$arguments.Remove($proof)
            }
        }
    }
}

Describe 'Standalone viewer desktop selection' {
    It 'preserves canonical order, native commands and desktop requirements for the four exact viewer entries' {
        Import-Module $helperModule -ErrorAction Stop
        $ci = @(Get-RSTestRunPlan -Suite CI -RepoRoot $repoRoot -Platform x64 -Configuration Release `
            -RedSalamanderExePath (Join-Path $repoRoot '.build/x64/Release/RedSalamander.exe'))
        $requested = @('viewer-pe.goto-prompt','viewer-pe.find-prompt','viewer-sqlite.interactive','viewer-pe.interactive')
        $selected = @(Select-RSScopedTestRunEntries -Entries $ci -EntryId $requested -ViewerDesktop)
        Assert-RSSequenceEqual -Actual @($selected | ForEach-Object Id) -Expected @(
            'viewer-pe.interactive','viewer-sqlite.interactive','viewer-pe.find-prompt','viewer-pe.goto-prompt'
        ) -Message 'Viewer entries must execute in canonical CI order.'
        Assert-RSSequenceEqual -Actual @($selected | ForEach-Object { $_.Arguments[0] }) -Expected @(
            '--group=interactive','--group=interactive','TestViewerTextFindPromptUsesDxUiHostAndClosesCleanly',
            'TestViewerTextGotoPromptUsesDxUiHostAndClosesCleanly'
        ) -Message 'Viewer entries must retain their native case and group selections.'
        foreach ($entry in $selected) {
            $entry.RequiresInteractiveDesktop | Should Be $true
            ($entry.ResourceClasses -contains 'interactive-desktop') | Should Be $true
            ($entry.EnvironmentInputs -contains 'env.interactive-desktop') | Should Be $true
            @($entry.ArtifactWriteIds).Count | Should Be 0
        }

        foreach ($id in @('viewer-pe.noninteractive','viewer-pe.*','Viewer-pe.interactive','selftest.commands','tooling.pester-build-toolchain')) {
            $rejection = ''
            try { $null = Select-RSScopedTestRunEntries -Entries $ci -EntryId @($id) -ViewerDesktop }
            catch { $rejection = $_.Exception.Message }
            $rejection | Should Be "Unknown or ineligible viewer desktop test entry '$id'."
        }
        $duplicate = ''
        try { $null = Select-RSScopedTestRunEntries -Entries $ci -EntryId @('viewer-pe.interactive','viewer-pe.interactive') -ViewerDesktop }
        catch { $duplicate = $_.Exception.Message }
        $duplicate | Should Be "Duplicate scoped test entry 'viewer-pe.interactive'."

        $defaultRejection = ''
        try { $null = Select-RSScopedTestRunEntries -Entries $ci -EntryId @('viewer-pe.interactive') }
        catch { $defaultRejection = $_.Exception.Message }
        $defaultRejection | Should Be "Unknown or desktop-required scoped test entry 'viewer-pe.interactive'."
    }

    It 'rejects mixed selection, unverified builds and qualification references before touching the sandbox' {
        $runner = Join-Path $repoRoot 'Tools/Run-AllTests.ps1'
        $pwsh = (Get-Command pwsh -ErrorAction Stop).Source
        $common = @('-NoProfile','-File',$runner,'-ViewerDesktopEntryId','viewer-pe.interactive')
        foreach ($tailArgs in @(
            @{ Arguments = @('-Suite','CI') },
            @{ Arguments = @('-Suite','Full','-SkipBuild') },
            @{ Arguments = @('-Suite','CI','-SkipBuild','-NonInteractive') },
            @{ Arguments = @('-Suite','CI','-SkipBuild','-CaseFilter','hover') },
            @{ Arguments = @('-Suite','CI','-SkipBuild','-ValidationMode','Affected') },
            @{ Arguments = @('-Suite','CI','-SkipBuild','-ResultReferencePath','unused.json') }
        )) {
            $output = @(Invoke-RSTestFixtureNative -FilePath $pwsh -Arguments ($common + $tailArgs.Arguments))
            $LASTEXITCODE | Should Be 3
            ($output -join ' ') | Should Match 'ViewerDesktopEntryId requires Fresh CI with SkipBuild'
        }
    }
}

Describe 'Run-AllTests plan helper' {
    BeforeAll {
        Import-Module $helperModule -Force -ErrorAction Stop
    }

    It 'admits only the exact static product gallery without activation or a desktop lease' {
        foreach ($case in @('cmd_product_documentation_gallery', 'cmd_product_documentation_gallery*', 'CMD_PRODUCT_DOCUMENTATION_GALLERY',
                'cmd_product_documentation_gallery ', 'cmd_product_documentation_gallery,cmd_other', '')) {
            $plan = @(Get-RSTestRunPlan -Suite Commands -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') -CaseFilter $case)
            $exact = $case -ceq 'cmd_product_documentation_gallery'
            $plan.Count | Should Be 1
            $plan[0].RequiresInteractiveDesktop | Should Be (-not $exact)
            ($plan[0].Arguments -contains '--selftest-no-activate') | Should Be $exact
        }
        foreach ($proof in @('SelfTestFlakyProofCase', 'SelfTestOrderProofCase')) {
            $arguments = @{Suite='Commands'; RepoRoot=$repoRoot; Platform='x64'; Configuration='Debug';
                RedSalamanderExePath=(Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe'); CaseFilter='cmd_product_documentation_gallery'}
            $arguments[$proof] = 'cmd_product_documentation_gallery'
            $entry = @(Get-RSTestRunPlan @arguments)[0]
            $entry.RequiresInteractiveDesktop | Should Be $true
        }
    }

    It 'serializes FileOps foreground and UIA checks while activation stays exact opt-in' {
        foreach ($case in @('', 'FileOps_VisualGallery', 'FileOps_AdmissionBaseline', 'FileOpsFamily_SafetyRemediationContracts',
                'Phase6_', 'FileOps_VisualGalleryInteraction', 'fileops_visualgalleryinteraction', 'FileOps_VisualGalleryInteraction*',
                'FileOpsFamily_DiscoveryScope', 'DiscoveryScope_', 'DiscoveryScope_LocalDirectApi*', 'discoveryscope_localdirectapi',
                'DiscoveryScope_LocalDirectApi ', 'DiscoveryScope_LocalDirectApi,DiscoveryScope_FolderLiveProgress', 'DiscoveryScope_FolderLiveProgress*',
                'DiscoveryScope_MultipleFoldersLiveProgress*', 'discoveryscope_folderliveprogress',
                'discoveryscope_multiplefoldersliveprogress', 'DiscoveryScope_FolderLiveProgress ',
                ' DiscoveryScope_MultipleFoldersLiveProgress', 'DiscoveryScope_FolderLiveProgressUnknown',
                'DiscoveryScope_FolderLiveProgress,DiscoveryScope_MultipleFoldersLiveProgress',
                'fileops_repeatdecisioncontracts', 'FileOps_RepeatDecisionContracts*', 'FileOps_RepeatDecisionContracts ',
                'FileOps_RepeatDecisionContracts,DiscoveryScope_FolderLiveProgress',
                'FileOpsFamily_CollectedCollisions', 'FileOps_CollectedCollision', 'fileops_collectedcollisions',
                'FileOps_CollectedCollisions*', 'FileOps_CollectedCollisions ', 'FileOps_CollectedCollisions,DiscoveryScope_LocalDirectApi',
                'fileops_alertoverlayuxaccessibility', 'FileOps_AlertOverlayUxAccessibility*', 'FileOps_AlertOverlayUxAccessibility ',
                'fileops_reviewremediationcontracts', 'FileOps_ReviewRemediationContracts*', 'fileops_identityinterlockwaiting', 'FileOps_IdentityInterlockWaiting*', 'FileOps_CrossRootLocalCopy ', 'FileOps_SmallFileCopyCost*', 'FileOps_SelectionShapeLocal*', 'fileops_selectionshapesmb', 'FileOps_SelectionShapeLocal,FileOps_SelectionShapeSmb',
                'fileops_smbexactrenameprovider', 'FileOps_SmbExactRenameProvider*', 'FileOps_SmbExactRenameProvider ',
                'fileops_smbcorroboratedrenameprovider', 'FileOps_SmbCorroboratedRenameProvider*', 'FileOps_SmbCorroboratedRenameProvider ',
                'fileops_smbrecyclerefusal', 'FileOps_SmbRecycleRefusal*', 'FileOps_SmbRecycleRefusal ', 'fileops_smbmixedmove', 'FileOps_SmbMixedMove*', 'FileOps_SmbMixedMove ', 'fileops_smbbridgenestedcopy', 'FileOps_SmbBridgeNestedCopy*', 'FileOps_SmbBridgeNestedCopy ',
                'delete_nasfileidinfounsupportedbyname', 'Delete_NasFileIdInfoUnsupportedByName*', 'Delete_NasFileIdInfoUnsupportedByName ',
                'Delete_NasFileIdInfoUnsupportedByName,FileOps_SmbMixedMove',
                'c0_curlcommittedmutationresponselost', 'C0_CurlCommittedMutationResponseLost*', 'C0_CurlCommittedMutationResponseLost ',
                'fileops_providercapabilitymatrix', 'FileOps_ProviderCapabilityMatrix*', 'FileOps_ProviderCapabilityMatrix ',
                'fileops_repeatednonclipboardcopystorage', 'FileOps_RepeatedNonClipboardCopyStorage*', 'FileOps_RepeatedNonClipboardCopyStorage ',
                'phase16_remotesftpinlineRename', 'Phase16_RemoteSftpInlineRename*', 'Phase16_RemoteSftpInlineRename ', 'phase16_remoteonedrivepersonalinlineRename', 'Phase16_RemoteOneDrivePersonalInlineRename*', 'Phase16_RemoteOneDrivePersonalFileOps', 'Phase16_RemoteOneDrivePersonal',
                'r0fgraph_fakegraphreadwritecreaterenamerecycle', 'R0fGraph_FakeGraphReadWriteCreateRenameRecycle*',
                'fileops_copyonlymoveretainssourcewithoutdestinationproof', 'FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof*',
                'fileops_repeatednonclipboardmovestorage', 'FileOps_RepeatedNonClipboardMoveStorage*', 'FileOps_RepeatedNonClipboardMoveStorage ',
                'delete_identitylesspinnedtreechangedentry', 'Delete_IdentityLessPinnedTreeChangedEntry*', 'Delete_IdentityLessPinnedTreeChangedEntry ',
                'Delete_IdentityLessPinnedTreeChangedEntry,DiscoveryScope_LocalDirectApi',
                'delete_identitylesspinnedtreearchivewriter', 'Delete_IdentityLessPinnedTreeArchiveWriter*', 'Delete_IdentityLessPinnedTreeArchiveWriter ',
                'Delete_IdentityLessPinnedTreeArchiveWriter,DiscoveryScope_LocalDirectApi',
                'phase7_deleteitemsnestedrootswake', 'Phase7_DeleteItemsNestedRootsWake*', 'Phase7_DeleteItemsNestedRootsWake ',
                'Phase7_DeleteItemsNestedRootsWake,DiscoveryScope_LocalDirectApi', 'FileOpsFamily_Phase07_WatchAndParallelism',
                'FileOpsFamily_PopupIdleCadence', 'FileOps_PopupIdle', 'FileOps_PopupIdleCadence*', 'fileops_popupidlecadence',
                'FileOps_PopupIdleCadence ', 'FileOps_PopupIdleCadence,FileOps_ReviewRemediationContracts',
                'fileops_deferredexitrefusesnewwork', 'FileOps_DeferredExitRefusesNewWork*', 'FileOps_DeferredExitRefusesNewWork ',
                'fileops_clearcompletedscope', 'FileOps_ClearCompletedScope*', 'FileOps_ClearCompletedScope ', 'FileOpsFamily_ClearCompletedScope')) {
            $plan = @(Get-RSTestRunPlan -Suite FileOps -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') -CaseFilter $case)
            $interactive = $case -eq 'FileOps_VisualGalleryInteraction'
            $plan.Count | Should Be 1
            $plan[0].RequiresInteractiveDesktop | Should Be $true
            ($plan[0].ResourceClasses -contains 'interactive-desktop') | Should Be $true
            ($plan[0].EnvironmentInputs -contains 'env.interactive-desktop') | Should Be $true
            ($plan[0].Arguments -contains '--selftest-no-activate') | Should Be (-not $interactive)
        }
    }

    It 'admits only exact reviewed FileOps progress and callback witnesses without a desktop lease or activation' {
        $reviewedCases = @('DiscoveryScope_LocalDirectApi', 'DiscoveryScope_FolderLiveProgress', 'DiscoveryScope_MultipleFoldersLiveProgress', 'FileOps_RepeatDecisionContracts', 'FileOps_ChangeAttributesOutcomes', 'FileOps_CrossVolumeMoveAclCleanup', 'FileOps_CrossVolumeMoveMetadataDenied', 'FileOps_CollectedCollisions', 'FileOps_AlertOverlayUxAccessibility', 'FileOps_ReviewRemediationContracts', 'FileOps_DeferredExitRefusesNewWork', 'FileOps_ClearCompletedScope', 'FileOps_PopupIdleCadence', 'FileOps_IdentityInterlockWaiting', 'FileOps_CrossRootLocalCopy', 'FileOps_SmallFileCopyCost', 'FileOps_SelectionShapeLocal', 'FileOps_SelectionShapeSmb', 'FileOps_SmbExactRenameProvider', 'FileOps_SmbCorroboratedRenameProvider', 'FileOps_SmbRecycleRefusal', 'FileOps_SmbMixedMove', 'FileOps_SmbBridgeNestedCopy', 'Delete_NasFileIdInfoUnsupportedByName', 'C0_CurlCommittedMutationResponseLost', 'FileOps_ProviderCapabilityMatrix', 'FileOps_RepeatedNonClipboardCopyStorage', 'FileOps_RepeatedNonClipboardMoveStorage', 'FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof', 'R0fGraph_FakeGraphReadWriteCreateRenameRecycle', 'Phase16_RemoteOneDrivePersonalInlineRename', 'Phase16_RemoteSftpInlineRename', 'Delete_IdentityLessPinnedTreeChangedEntry', 'Delete_IdentityLessPinnedTreeArchiveWriter', 'Phase7_DeleteItemsNestedRootsWake')
        # Bind the two normative lists to the same exact admissions exercised below.
        foreach ($contract in @(
                @{ Path = 'Specs/Testing/Testing_RunEvidence.md'; Pattern = 'Only `-Suite FileOps` with one exact, case-sensitive filter from (?<cases>.*?) is admitted without that desktop lease\.' },
                @{ Path = 'Specs/Testing/Testing_SelfTests.md'; Pattern = 'exceptions are `-Suite FileOps` with the exact, case-sensitive\s+(?<cases>.*?) case filter and no flaky/order proof injection\.' })) {
            $text = Get-Content -LiteralPath (Join-Path $repoRoot $contract.Path) -Raw
            $list = [regex]::Match($text, $contract.Pattern, [Text.RegularExpressions.RegexOptions]::Singleline)
            $list.Success | Should Be $true
            $documentedCases = @([regex]::Matches($list.Groups['cases'].Value, '`([^`]+)`') | ForEach-Object { $_.Groups[1].Value })
            (($documentedCases -join '|') -ceq ($reviewedCases -join '|')) | Should Be $true
        }
        foreach ($case in $reviewedCases) {
            $plan = @(Get-RSTestRunPlan -Suite FileOps -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') -CaseFilter $case)
            $plan.Count | Should Be 1
            $plan[0].RequiresInteractiveDesktop | Should Be $false
            ($plan[0].ResourceClasses -contains 'interactive-desktop') | Should Be $false
            ($plan[0].EnvironmentInputs -contains 'env.interactive-desktop') | Should Be $false
            ($plan[0].Arguments -contains '--selftest-no-activate') | Should Be $true
            ($plan[0].Arguments -contains "--selftest-case=$case") | Should Be $true
        }
    }

    It 'retains the FileOps desktop lease for broad suites and proof injections using an exact owned-witness name' {
        foreach ($case in @('DiscoveryScope_LocalDirectApi', 'DiscoveryScope_FolderLiveProgress', 'DiscoveryScope_MultipleFoldersLiveProgress', 'FileOps_RepeatDecisionContracts', 'FileOps_ChangeAttributesOutcomes', 'FileOps_CrossVolumeMoveAclCleanup', 'FileOps_CrossVolumeMoveMetadataDenied', 'FileOps_CollectedCollisions', 'FileOps_AlertOverlayUxAccessibility', 'FileOps_ReviewRemediationContracts', 'FileOps_DeferredExitRefusesNewWork', 'FileOps_ClearCompletedScope', 'FileOps_PopupIdleCadence', 'FileOps_IdentityInterlockWaiting', 'FileOps_CrossRootLocalCopy', 'FileOps_SmallFileCopyCost', 'FileOps_SelectionShapeLocal', 'FileOps_SelectionShapeSmb', 'FileOps_SmbExactRenameProvider', 'FileOps_SmbCorroboratedRenameProvider', 'FileOps_SmbRecycleRefusal', 'FileOps_SmbMixedMove', 'FileOps_SmbBridgeNestedCopy', 'Delete_NasFileIdInfoUnsupportedByName', 'C0_CurlCommittedMutationResponseLost', 'FileOps_ProviderCapabilityMatrix', 'FileOps_RepeatedNonClipboardCopyStorage', 'FileOps_RepeatedNonClipboardMoveStorage', 'FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof', 'R0fGraph_FakeGraphReadWriteCreateRenameRecycle', 'Phase16_RemoteOneDrivePersonalInlineRename', 'Phase16_RemoteSftpInlineRename', 'Delete_IdentityLessPinnedTreeChangedEntry', 'Delete_IdentityLessPinnedTreeArchiveWriter', 'Phase7_DeleteItemsNestedRootsWake')) {
            foreach ($suite in @('All', 'CI', 'Full')) {
                $plan = @(Get-RSTestRunPlan -Suite $suite -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                    -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') -CaseFilter $case)
                $fileOps = @($plan | Where-Object Name -eq 'FileOperations')
                $fileOps.Count | Should Be 1
                $fileOps[0].RequiresInteractiveDesktop | Should Be $true
                ($fileOps[0].ResourceClasses -contains 'interactive-desktop') | Should Be $true
                ($fileOps[0].EnvironmentInputs -contains 'env.interactive-desktop') | Should Be $true
                ($fileOps[0].Arguments -contains '--selftest-no-activate') | Should Be $true
            }
            foreach ($proof in @('SelfTestFlakyProofCase', 'SelfTestOrderProofCase')) {
                $arguments = @{ Suite = 'FileOps'; RepoRoot = $repoRoot; Platform = 'x64'; Configuration = 'Debug'
                    RedSalamanderExePath = (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe'); CaseFilter = $case }
                $arguments[$proof] = $case
                $plan = @(Get-RSTestRunPlan @arguments)
                $plan[0].RequiresInteractiveDesktop | Should Be $true
                ($plan[0].Arguments -contains '--selftest-no-activate') | Should Be $true
            }
        }
    }

    It 'preserves exact owned-witness activation and desktop markers in quarantine repair' {
        foreach ($case in @('DiscoveryScope_LocalDirectApi', 'DiscoveryScope_FolderLiveProgress', 'DiscoveryScope_MultipleFoldersLiveProgress', 'FileOps_RepeatDecisionContracts', 'FileOps_ChangeAttributesOutcomes', 'FileOps_CrossVolumeMoveAclCleanup', 'FileOps_CrossVolumeMoveMetadataDenied', 'FileOps_CollectedCollisions', 'FileOps_AlertOverlayUxAccessibility', 'FileOps_ReviewRemediationContracts', 'FileOps_DeferredExitRefusesNewWork', 'FileOps_ClearCompletedScope', 'FileOps_PopupIdleCadence', 'FileOps_IdentityInterlockWaiting', 'FileOps_CrossRootLocalCopy', 'FileOps_SmallFileCopyCost', 'FileOps_SelectionShapeLocal', 'FileOps_SelectionShapeSmb', 'FileOps_SmbExactRenameProvider', 'FileOps_SmbCorroboratedRenameProvider', 'FileOps_SmbRecycleRefusal', 'FileOps_SmbMixedMove', 'FileOps_SmbBridgeNestedCopy', 'Delete_NasFileIdInfoUnsupportedByName', 'C0_CurlCommittedMutationResponseLost', 'FileOps_ProviderCapabilityMatrix', 'FileOps_RepeatedNonClipboardCopyStorage', 'FileOps_RepeatedNonClipboardMoveStorage', 'FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof', 'R0fGraph_FakeGraphReadWriteCreateRenameRecycle', 'Phase16_RemoteOneDrivePersonalInlineRename', 'Phase16_RemoteSftpInlineRename', 'Delete_IdentityLessPinnedTreeChangedEntry', 'Delete_IdentityLessPinnedTreeArchiveWriter', 'Phase7_DeleteItemsNestedRootsWake')) {
            foreach ($suite in @('FileOps', 'Full')) {
                $plan = @(Get-RSTestRunPlan -Suite $suite -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                    -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') -CaseFilter $case)
                $status = [pscustomobject]@{
                    IsValid = $true; HasBlockingEntries = $true
                    ActiveEntries = @([pscustomobject]@{
                        harness = 'FileOperations'; name = $case; owner = 'fileops-owner'
                        opened = '2026-10-14'; expires = '2026-10-21'
                        issue = 'Specs/Testing/Testing_SelfTests.md'
                        root_cause_hypothesis = 'Owned real-copy presentation witness failed.'
                        fix_or_replace_plan = 'Repair the copy-to-painted-progress path.'
                    })
                    InvalidEntries = @(); Errors = @()
                }
                $repair = Get-RSTestQuarantineRepairPlan -QuarantineStatus $status -TestPlan $plan `
                    -HarnessCaseMap @{ FileOperations = @($case) }
                $repair.IsValid | Should Be $true
                @($repair.Attempts).Count | Should Be 1
                $repair.Attempts[0].requires_interactive_desktop | Should Be ($suite -eq 'Full')
                ($repair.Attempts[0].resource_classes -contains 'interactive-desktop') | Should Be ($suite -eq 'Full')
                ($repair.Attempts[0].environment_inputs -contains 'env.interactive-desktop') | Should Be ($suite -eq 'Full')
                ($repair.Attempts[0].arguments -contains '--selftest-no-activate') | Should Be $true
            }
        }
    }

    It 'keeps Suite All scoped to the three in-product self-test suites' {
        $plan = Get-RSTestRunPlan `
            -Suite 'All' `
            -RepoRoot $repoRoot `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -RedSalamanderExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -TimeoutMultiplier 2.0 `
            -FailFast `
            -CaseFilter 'Smoke'

        Assert-RSSequenceEqual `
            -Actual @($plan | ForEach-Object { $_.Name }) `
            -Expected @('CompareDirectories', 'Commands', 'FileOperations') `
            -Message 'Suite All should remain the existing self-test-only local/CI contract.'

        foreach ($entry in $plan) {
            Assert-RSEqual -Actual $entry.Kind -Expected 'SelfTest' -Message "$($entry.Name) should be a self-test entry."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-fail-fast') -Expected $true -Message "$($entry.Name) should receive fail-fast."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-case=Smoke') -Expected $true -Message "$($entry.Name) should receive the case filter."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-timeout-multiplier=2') -Expected $true -Message "$($entry.Name) should receive the timeout multiplier."
        }
        $commands = $plan | Where-Object Name -eq 'Commands' | Select-Object -First 1
        Assert-RSEqual -Actual $commands.RequiresInteractiveDesktop -Expected $true -Message 'Commands requires the real foreground/focus isolation boundary.'
        foreach ($entry in @($plan | Where-Object Name -ne 'Commands')) {
            Assert-RSEqual -Actual $entry.RequiresInteractiveDesktop -Expected ($entry.Name -eq 'FileOperations') -Message "$($entry.Name) desktop serialization must stay independent of activation."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-no-activate') -Expected $true -Message "$($entry.Name) should reject focus stealing."
        }
    }

    It 'assigns unique stable IDs and schema-complete metadata to every CI and Full entry' {
        $arguments = @{
            RepoRoot = $repoRoot
            Platform = 'x64'
            Configuration = 'Debug'
            RedSalamanderExePath = (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe')
        }
        foreach ($suite in @('CI', 'Full')) {
            $entries = @(Get-RSTestRunPlan -Suite $suite @arguments)
            Assert-RSEqual -Actual @($entries.Id | Sort-Object -Unique).Count -Expected $entries.Count `
                -Message "$suite plan entry IDs must be unique."
            foreach ($entry in $entries) {
                Assert-RSEqual -Actual ([string]::IsNullOrWhiteSpace($entry.Id)) -Expected $false -Message "$($entry.Name) must have a stable ID."
                Assert-RSEqual -Actual (@($entry.ResourceClasses).Count -gt 0) -Expected $true -Message "$($entry.Id) must declare resources."
                Assert-RSEqual -Actual ([string]::IsNullOrWhiteSpace($entry.CachePolicy)) -Expected $false -Message "$($entry.Id) must declare cache policy."
            }
            $record = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite $suite -Entries $entries
            $json = $record | ConvertTo-Json -Depth 30
            Assert-RSEqual -Actual (Test-Json -Json $json -SchemaFile (Join-Path $repoRoot 'Specs\Testing\ValidationPlan.schema.json')) `
                -Expected $true -Message "$suite validation plan must satisfy its schema."
        }
    }

    It 'schedules the isolated artifact mutator first and re-fingerprints a verified epoch before artifact readers' {
        $full = @(Get-RSTestRunPlan -Suite Full -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
            -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') `
            -TimeoutMultiplier 1 -FailFast:$false -CaseFilter '' -RepeatCount 1 -ShuffleSeed '' `
            -PerfBudgetPath '' -RequirePerfBudgets:$false -SelfTestFlakyProofCase '' -SelfTestOrderProofCase '')
        $full[0].Id | Should Be 'tooling.pester-build-toolchain'
        @($full[0].ArtifactWriteIds).Count | Should BeGreaterThan 0
        @($full | Select-Object -Skip 1 | Where-Object { @($_.ArtifactWriteIds).Count -gt 0 }).Count | Should Be 0
        $full[0].CachePolicy | Should Be 'ExactArtifact'
        $runnerSource = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $runnerSource | Should Match 'Re-attesting profile after'
        $runnerSource | Should Match 'Start-RSValidationArtifactMutation'
        $runnerSource | Should Match 'Complete-RSValidationArtifactMutation'
        $runnerSource | Should Match 'New-RSRunnerEntryFingerprintRecord -ExecutionEntries \$testPlan'
        $runnerSource | Should Match 're-attested profile failed byte-for-byte receipt verification'
        $runnerSource | Should Match '(?s)preMutationReceipt\.build_arguments.+valid build number.+Suspend-RSBuildReceipt.+ArtifactBuildNumber \$reattestBuildNumber'
        $runnerSource | Should Match "(?s)RS_VALIDATION_BUILD_NUMBER.+Invoke-RSTestPlanEntry.+finally.+previousProfileEnvironment"
        $runnerSource | Should Match '(?s)Re-attesting profile after:.+Get-RSBuildEnvironmentOverrides -Suite \$Suite.+SetEnvironmentVariable\(\$key, \[string\]\$reattestEnvironmentOverrides\[\$key\], ''Process''\).+build\.ps1.+finally.+SetEnvironmentVariable\(\$key, \$previousReattestEnvironment\[\$key\], ''Process''\)'
        $runnerSource | Should Match '(?s)Re-attesting profile after:.+build\.ps1''\) -Configuration \$Configuration -Platform \$Platform.+-MaxCpuCount 4'
    }

    It 'keeps display labels out of plan identity while binding behavior coverage and policy' {
        $entries = @(Get-RSTestRunPlan -Suite Commands -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe'))
        $baseline = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Commands -Entries $entries
        $entries[0].Name = 'Commands display renamed'
        $renamed = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Commands -Entries $entries
        Assert-RSEqual -Actual $renamed.plan_digest -Expected $baseline.plan_digest -Message 'Display rename must not alter semantic plan identity.'
        $entries[0].Arguments += '--selftest-repeat=2'
        $behaviorChanged = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Commands -Entries $entries
        Assert-RSEqual -Actual ($behaviorChanged.plan_digest -ne $baseline.plan_digest) -Expected $true -Message 'Argument changes must alter plan identity.'
        $entries[0].Arguments = @($entries[0].Arguments | Where-Object { $_ -ne '--selftest-repeat=2' })
        $entries[0].CachePolicy = 'Never'
        $policyChanged = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Commands -Entries $entries
        Assert-RSEqual -Actual ($policyChanged.plan_digest -ne $baseline.plan_digest) -Expected $true -Message 'Reuse policy changes must alter plan identity.'
        $entries[0].CachePolicy = 'SessionBound'
        $entries[0].CoverageContract.family = 'changed-family'
        $coverageChanged = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Commands -Entries $entries
        Assert-RSEqual -Actual ($coverageChanged.plan_digest -ne $baseline.plan_digest) -Expected $true -Message 'Coverage changes must alter plan identity.'
    }

    It 'constructs the artifact-writer contract for each supported Full profile without a Debug sibling path' {
        foreach ($profile in @(
                @{ Platform = 'x64'; Configuration = 'Release' },
                @{ Platform = 'x64'; Configuration = 'ASan Debug' },
                @{ Platform = 'ARM64'; Configuration = 'Debug' },
                @{ Platform = 'ARM64'; Configuration = 'Release' },
                @{ Platform = 'ARM64'; Configuration = 'ASan Debug' })) {
            $exe = Join-Path $repoRoot ('.build\{0}\{1}\RedSalamander.exe' -f $profile.Platform, $profile.Configuration)
            $plan = @(Get-RSTestRunPlan -Suite Full -RepoRoot $repoRoot `
                -Platform $profile.Platform -Configuration $profile.Configuration `
                -RedSalamanderExePath $exe)
            $writer = @($plan | Where-Object Id -eq 'tooling.pester-build-toolchain')
            $writer.Count | Should Be 1
            (@($writer[0].EnvironmentInputs) -contains 'env.profile') | Should Be $true
            Assert-RSSequenceEqual -Actual @($writer[0].InvalidatesReceiptScopes) -Expected @('receipt.profile') `
                -Message 'The artifact writer must invalidate the selected profile receipt.'
            @($plan | Where-Object { $_.Path -like '*\.build\x64\Debug\*' }).Count | Should Be 0
        }
    }

    It 'separates stable coverage identity from truthful invocation mode' {
        $entries = @(Get-RSTestRunPlan -Suite Full -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe'))
        $fresh = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Full -Entries $entries -ValidationMode Fresh
        $resume = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Full -Entries $entries -ValidationMode Resume
        $fresh.validation_mode | Should Be 'Fresh'
        $resume.validation_mode | Should Be 'Resume'
        $resume.coverage_plan_digest | Should Be $fresh.coverage_plan_digest
        $resume.plan_digest | Should Not Be $fresh.plan_digest

        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $runner | Should Match '(?s)\$validationPlan\s*=\s*New-RSValidationPlan.+?-ValidationMode\s+\$ValidationMode'
        $runner | Should Not Match '(?s)\$validationPlan\s*=\s*New-RSValidationPlan.+?-ValidationMode\s+Fresh'
        $runner | Should Match '-CoveragePlanDigest \$PortablePlan\.coverage_plan_digest'
        $runner | Should Not Match '-PlanDigest \$PortablePlan\.plan_digest'
    }

    It 'maps each terminal state to its documented distinct process exit in subprocesses' {
        $expected = [ordered]@{
            PASSED = 0
            FAILED = 1
            NOT_EVALUATED = 2
            INVALID_CLI_OR_PLAN = 3
            BLOCKED_ATTESTATION = 4
            CORRUPT_EVIDENCE = 5
        }
        foreach ($pair in $expected.GetEnumerator()) {
            Invoke-RSTestFixtureNative -FilePath 'pwsh' -Arguments @('-NoLogo'; '-NoProfile'; '-Command'; "Import-Module '$helperModule' -Force; exit (Get-RSValidationExitCode -TerminalState '$($pair.Key)')")
            $LASTEXITCODE | Should Be $pair.Value
        }
    }

    It 'builds a validation plan for an empty selection instead of failing parameter binding' {
        # Pester 3 "Should Not Throw" passes even when the block throws under PowerShell 7, so capture explicitly.
        $captured = $null
        $plan = $null
        try {
            $plan = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite FileOps -Entries @() `
                -ValidationMode Fresh -CoverageScope filtered
        } catch {
            $captured = $_.Exception.Message
        }
        $captured | Should BeNullOrEmpty
        @($plan.entries).Count | Should Be 0
        $plan.coverage_scope | Should Be 'filtered'
    }

    It 'finishes NOT_EVALUATED with exit 2 when every selected entry is pending the interactive desktop' {
        $evidenceName = "pending-interactive-$([guid]::NewGuid().ToString('N')).json"
        $output = @(Invoke-RSTestFixtureNative -FilePath 'pwsh' -Arguments @('-NoLogo'; '-NoProfile'; '-File'; (Join-Path $repoRoot 'Tools\Run-AllTests.ps1'); '-Suite'; 'FileOps'; '-CaseFilter'; 'FileOps_AdmissionBaseline'; '-NonInteractive'; '-ExplainPlan'; '-ExplainPlanPath'; $evidenceName) 2>&1 | ForEach-Object { [string]$_ })
        $exitCode = $LASTEXITCODE
        $text = $output -join "`n"
        $exitCode | Should Be 2
        $text | Should Not Match 'empty array'
        $text | Should Match 'PENDING_INTERACTIVE \(1\): FileOperations'
        $text | Should Match 'Shadow validation plan:'
        $explainPath = [regex]::Match($text, '(?m)^Decision:\s*(.+?)\s*$').Groups[1].Value
        try {
            Test-Path -LiteralPath $explainPath -PathType Leaf | Should Be $true
            $decision = Get-Content -LiteralPath $explainPath -Raw | ConvertFrom-Json
            @($decision.entries).Count | Should Be 0
        } finally {
            if (-not [string]::IsNullOrWhiteSpace($explainPath) -and (Split-Path -Leaf $explainPath) -eq $evidenceName) {
                Remove-Item -LiteralPath $explainPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    It 'executes both real non-interactive selection branches with empty and nonempty desktop-pending lists' {
        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        foreach ($branch in @(
                @{ Pending = 'explainPending'; Entries = 'explainEntries'; End = '    $coverageScope = if' },
                @{ Pending = 'interactivePending'; Entries = 'testPlan'; End = '$requiredPlanArtifactPaths = @(' }
            )) {
            $pendingIndex = $runner.IndexOf("`$$($branch.Pending) = @(", [StringComparison]::Ordinal)
            $start = $runner.LastIndexOf('if ($NonInteractive) {', $pendingIndex, [StringComparison]::Ordinal)
            $end = $runner.IndexOf($branch.End, $pendingIndex, [StringComparison]::Ordinal)
            $pendingIndex | Should BeGreaterThan -1
            $start | Should BeGreaterThan -1
            $end | Should BeGreaterThan $start
            $invokeBranch = [scriptblock]::Create(
                "param(`$NonInteractive, `$$($branch.Entries))`nSet-StrictMode -Version Latest`n" +
                $runner.Substring($start, $end - $start) +
                "`n[pscustomobject]@{ RetainedCount = @(`$$($branch.Entries)).Count }")
            foreach ($selection in @(
                    @{ Case = 'FileOps_AdmissionBaseline'; Pending = 1; Retained = 0 },
                    @{ Case = 'DiscoveryScope_FolderLiveProgress'; Pending = 0; Retained = 1 },
                    @{ Case = 'DiscoveryScope_MultipleFoldersLiveProgress'; Pending = 0; Retained = 1 }
                )) {
                $plan = @(Get-RSTestRunPlan -Suite FileOps -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                    -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') -CaseFilter $selection.Case)
                $output = @(& $invokeBranch $true $plan 6>&1)
                $text = ($output | ForEach-Object { [string]$_ }) -join "`n"
                $text | Should Match "PENDING_INTERACTIVE \($($selection.Pending)\):"
                if ($selection.Pending -gt 0) { $text | Should Match 'FileOperations' }
                $output[-1].RetainedCount | Should Be $selection.Retained
            }
        }
    }

    It 'explains an exact non-interactive folder-progress selection with no desktop-pending entries' {
        $evidenceName = "no-pending-interactive-$([guid]::NewGuid().ToString('N')).json"
        $output = @(Invoke-RSTestFixtureNative -FilePath 'pwsh' -Arguments @('-NoLogo'; '-NoProfile'; '-File'; (Join-Path $repoRoot 'Tools\Run-AllTests.ps1'); '-Suite'; 'FileOps'; '-CaseFilter'; 'DiscoveryScope_FolderLiveProgress'; '-NonInteractive'; '-ExplainPlan'; '-ExplainPlanPath'; $evidenceName) 2>&1 | ForEach-Object { [string]$_ })
        $exitCode = $LASTEXITCODE
        $text = $output -join "`n"
        $exitCode | Should Be 2
        $text | Should Match 'PENDING_INTERACTIVE \(0\):'
        $text | Should Match 'Shadow validation plan:'
        $explainPath = [regex]::Match($text, '(?m)^Decision:\s*(.+?)\s*$').Groups[1].Value
        try {
            Test-Path -LiteralPath $explainPath -PathType Leaf | Should Be $true
            $decision = Get-Content -LiteralPath $explainPath -Raw | ConvertFrom-Json
            @($decision.entries).Count | Should Be 1
            $decision.entries[0].id | Should Be 'selftest.file-operations'
        } finally {
            if (-not [string]::IsNullOrWhiteSpace($explainPath) -and (Split-Path -Leaf $explainPath) -eq $evidenceName) {
                Remove-Item -LiteralPath $explainPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    It 'executes the runner verdict for legacy focused, empty, complete and failed selections' {
        $tokens = $null
        $parseErrors = $null
        $runnerAst = [Management.Automation.Language.Parser]::ParseFile(
            (Join-Path $repoRoot 'Tools/Run-AllTests.ps1'), [ref]$tokens, [ref]$parseErrors)
        @($parseErrors).Count | Should Be 0
        $assignments = @($runnerAst.FindAll({
                    param($node)
                    $node -is [Management.Automation.Language.AssignmentStatementAst] -and
                    $node.Left -is [Management.Automation.Language.VariableExpressionAst] -and
                    $node.Left.VariablePath.UserPath -eq 'terminalState'
                }, $true))
        $assignments.Count | Should Be 1
        # Execute the actual runner decision, including its no-v2 fallback, rather than
        # another implementation of the policy or only the aggregate-v2 helper.
        $decide = [scriptblock]::Create(@'
param($summaryForConsumers, $overallExitCode, $testPlan, $validationCoverageScope)
Set-StrictMode -Version Latest
'@ + "`n" + $assignments[0].Extent.Text + "`n" + '$terminalState')
        $legacy = [pscustomobject]@{ schema = 'red-salamander.run-all-tests.v1' }
        $entry = @([pscustomobject]@{ Id = 'selected.entry' })
        foreach ($scope in @('filtered', 'family', 'capability-reduced')) {
            (& $decide $legacy 0 $entry $scope) | Should Be 'NOT_EVALUATED'
            (& $decide $legacy 1 $entry $scope) | Should Be 'FAILED'
        }
        (& $decide $legacy 0 @() 'complete') | Should Be 'NOT_EVALUATED'
        (& $decide $legacy 1 @() 'complete') | Should Be 'FAILED'
        (& $decide $legacy 0 $entry 'complete') | Should Be 'PASSED'
        (& $decide $legacy 1 $entry 'complete') | Should Be 'FAILED'
        foreach ($verdict in @('PASSED', 'FAILED', 'NOT_EVALUATED')) {
            $v2 = [pscustomobject]@{ schema = 'red-salamander.run-all-tests.v2'; repository_verdict = $verdict }
            (& $decide $v2 0 $entry 'complete') | Should Be $verdict
        }
        $runnerAst.Extent.Text | Should Match 'every selected entry requires the interactive desktop'
    }

    It 'keeps governed Commands family metadata equal to the native coordinator and emits a family-process plan' {
        $families = @(Get-RSCommandsSelfTestFamilies)
        @($families.name | Sort-Object -Unique).Count | Should Be $families.Count
        $families.Count | Should Be 14
        foreach ($family in $families) {
            Test-Path -LiteralPath (Join-Path $repoRoot $family.source) -PathType Leaf | Should Be $true
        }

        $commandsSource = Get-Content -LiteralPath (Join-Path $repoRoot 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp') -Raw
        $tableMatch = [regex]::Match($commandsSource, 'kCommandsSelfTestFamilies\{(?<body>[\s\S]*?)\};')
        $tableMatch.Success | Should Be $true
        $nativeNames = @([regex]::Matches($tableMatch.Groups['body'].Value, 'L"(?<name>[a-z0-9-]+)"') | ForEach-Object { $_.Groups['name'].Value })
        Assert-RSSequenceEqual -Actual $nativeNames -Expected @($families.name) -Message 'PowerShell and native Commands families must have exact ordered equality.'
        foreach ($family in $families) {
            $commandsSource | Should Match ([regex]::Escape("runFamily(L`"$($family.name)`""))
        }

        $entry = @(Get-RSTestRunPlan -Suite Commands -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') `
                -CommandsFamily 'file-operations')
        $entry.Count | Should Be 1
        @($entry[0].Arguments) -contains '--selftest-family=file-operations' | Should Be $true
        $entry[0].CoverageContract.family | Should Be 'commands.file-operations'
        $entry[0].OrderContract | Should Be 'family-process'
        $entry[0].CachePolicy | Should Be 'Never'

        $wrongSuiteThrew = $false
        try {
            Get-RSTestRunPlan -Suite Full -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') `
                -CommandsFamily 'file-operations' | Out-Null
        } catch { $wrongSuiteThrew = $true }
        $wrongSuiteThrew | Should Be $true
        $unknownThrew = $false
        try {
            Get-RSTestRunPlan -Suite Commands -RepoRoot $repoRoot -Platform x64 -Configuration Debug `
                -RedSalamanderExePath (Join-Path $repoRoot '.build\x64\Debug\RedSalamander.exe') `
                -CommandsFamily 'unknown' | Out-Null
        } catch { $unknownThrew = $true }
        $unknownThrew | Should Be $true
    }

    It 'rejects missing and duplicate stable IDs' {
        Invoke-RSTestFixtureNative -FilePath 'pwsh' -Arguments @('-NoLogo'; '-NoProfile'; '-NonInteractive'; '-Command'; "Import-Module '$helperModule' -Force; try { New-RSTestRunPlanEntry -Name Missing -Kind Executable -Path 'C:\missing.exe' | Out-Null } catch { exit 17 }; exit 0")
        Assert-RSEqual -Actual $LASTEXITCODE -Expected 17 -Message 'Missing stable ID must fail without prompting.'
        $entry = New-RSTestRunPlanEntry -Id 'duplicate.entry' -Name Duplicate -Kind Executable `
            -Path (Join-Path $repoRoot '.build\x64\Debug\Duplicate.exe') -WorkingDirectory $repoRoot
        $duplicateThrew = $false
        try { New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Full -Entries @($entry, $entry) | Out-Null } catch { $duplicateThrew = $true }
        Assert-RSEqual -Actual $duplicateThrew -Expected $true -Message 'Duplicate stable IDs must fail.'
    }

    It 'passes repeat and shuffle controls to in-product selftests' {
        $arguments = Get-RSSelfTestArguments `
            -Flag '--commands-selftest' `
            -TimeoutMultiplier 2.0 `
            -RepeatCount 5 `
            -ShuffleSeed '0xC0FFEE' `
            -CaseFilter 'cmd_focus_'

        Assert-RSSequenceEqual `
            -Actual @($arguments) `
            -Expected @(
                '--commands-selftest',
                '--selftest-timeout-multiplier=2',
                '--selftest-case=cmd_focus_',
                '--selftest-repeat=5',
                '--selftest-shuffle=0xC0FFEE'
            ) `
            -Message 'Self-test flake detector controls should be forwarded as native self-test arguments.'
    }

    It 'passes explicit injected classifier proof hooks to in-product selftests' {
        $arguments = Get-RSSelfTestArguments `
            -Flag '--commands-selftest' `
            -TimeoutMultiplier 2.0 `
            -SelfTestFlakyProofCase 'cmd_flaky_probe' `
            -SelfTestOrderProofCase 'cmd_order_probe'

        Assert-RSEqual `
            -Actual ($arguments -contains '--selftest-flaky-proof-case=cmd_flaky_probe') `
            -Expected $true `
            -Message 'The runner should forward the explicit flaky proof hook only when requested.'
        Assert-RSEqual `
            -Actual ($arguments -contains '--selftest-order-proof-case=cmd_order_probe') `
            -Expected $true `
            -Message 'The runner should forward the explicit order-dependent proof hook only when requested.'
    }

    It 'formats fractional timeout multipliers with invariant decimal separators' {
        $arguments = Get-RSSelfTestArguments `
            -Flag '--commands-selftest' `
            -TimeoutMultiplier 0.1

        Assert-RSEqual `
            -Actual ($arguments -contains '--selftest-timeout-multiplier=0.1') `
            -Expected $true `
            -Message 'Native self-test timeout multipliers require invariant dot decimal formatting.'
    }

    It 'forwards seeded shuffle to all explicit-order self-test suites' {
        $plan = Get-RSTestRunPlan `
            -Suite 'All' `
            -RepoRoot $repoRoot `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -RedSalamanderExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -RepeatCount 5 `
            -ShuffleSeed '12345'

        foreach ($entry in $plan) {
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-repeat=5') -Expected $true -Message "$($entry.Name) should receive repeat coverage."
        }

        $commands = $plan | Where-Object { $_.Name -eq 'Commands' } | Select-Object -First 1
        $compare = $plan | Where-Object { $_.Name -eq 'CompareDirectories' } | Select-Object -First 1
        $fileOps = $plan | Where-Object { $_.Name -eq 'FileOperations' } | Select-Object -First 1

        Assert-RSEqual -Actual ($commands.Arguments -contains '--selftest-shuffle=12345') -Expected $true -Message 'Commands should receive the seeded shuffle flag.'
        Assert-RSEqual -Actual ($compare.Arguments -contains '--selftest-shuffle=12345') -Expected $true -Message 'CompareDirectories should receive the seeded shuffle flag after explicit-order migration.'
        Assert-RSEqual -Actual ($fileOps.Arguments -contains '--selftest-shuffle=12345') -Expected $true -Message 'FileOperations should receive the seeded shuffle flag after explicit-order migration.'
    }

    It 'adds standalone, CppUnitTest, Pester, and fast script tests for Suite Full' {
        $plan = Get-RSTestRunPlan `
            -Suite 'Full' `
            -RepoRoot $repoRoot `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -RedSalamanderExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe'

        Assert-RSSequenceEqual `
            -Actual @($plan | ForEach-Object { $_.Name }) `
            -Expected @(
                'ToolsPesterBuildToolchain',
                'CompareDirectories',
                'Commands',
                'FileOperations',
                'ProductUiTests',
                'ViewerPETests.Noninteractive',
                'ViewerPETests.Interactive',
                'ViewerSqliteTests.Noninteractive',
                'ViewerSqliteTests.Interactive',
                'FileSystemCurlTests',
                'LocalizationTests',
                'RedConfigureTests',
                'PluginContractTests',
                'SettingsSchemaTests',
                'CrashHandlingTests',
                'PerformanceTests2',
                'ToolsPesterTests',
                'VcpkgMergeSynthetic'
            ) `
            -Message 'Suite Full should enumerate every PR-safe local test surface.'

        $performance = $plan | Where-Object { $_.Name -eq 'PerformanceTests2' } | Select-Object -First 1
        Assert-RSEqual -Actual $performance.Kind -Expected 'CppUnitTest' -Message 'PerformanceTests2 should run through vstest.'
        Assert-RSEqual -Actual ($performance.Path -like '*\.build\x64\Debug\PerformanceTests2.dll') -Expected $true -Message 'PerformanceTests2 should target the built DLL.'
        $interactiveNames = @($plan |
                Where-Object RequiresInteractiveDesktop |
                ForEach-Object Name)
        Assert-RSSequenceEqual `
            -Actual $interactiveNames `
            -Expected @('Commands', 'FileOperations', 'ViewerPETests.Interactive', 'ViewerSqliteTests.Interactive') `
            -Message 'Full should serialize only focus-sensitive or desktop-global entries.'

        $pester = $plan | Where-Object { $_.Name -eq 'ToolsPesterTests' } | Select-Object -First 1
        Assert-RSEqual -Actual $pester.Kind -Expected 'Pester' -Message 'Tools tests should run through Pester.'
        Assert-RSEqual `
            -Actual ($pester.Path -like '*\Tools\TerminalEngine\CurrentToolingProfile.Tests.ps1') `
            -Expected $true `
            -Message 'Full should run the current tooling profile and leave the sealed Terminal cohort explicit-only.'
        Assert-RSSequenceEqual -Actual @($pester.Arguments) -Expected @('-ExcludeTag', 'RequiresBuildToolchain') `
            -Message 'Full should isolate ordinary Pester coverage from artifact-mutating build-toolchain cases.'
        $buildPester = $plan | Where-Object { $_.Name -eq 'ToolsPesterBuildToolchain' } | Select-Object -First 1
        Assert-RSSequenceEqual -Actual @($buildPester.Arguments) -Expected @('-Tag', 'RequiresBuildToolchain') `
            -Message 'Full should expose build-toolchain Pester cases as a separate artifact-mutating entry.'
        Assert-RSEqual -Actual ($buildPester.ResourceClasses -contains 'artifact-mutating') -Expected $true `
            -Message 'The build-toolchain Pester entry must declare artifact mutation.'

        $synthetic = $plan | Where-Object { $_.Name -eq 'VcpkgMergeSynthetic' } | Select-Object -First 1
        Assert-RSEqual -Actual $synthetic.Kind -Expected 'PowerShellScript' -Message 'The fast vcpkg merge test should run as a PowerShell script.'
        Assert-RSEqual -Actual ($synthetic.Path -like '*\Tests\vcpkg-merge-synthetic-test.ps1') -Expected $true -Message 'Suite Full should include only the fast vcpkg synthetic script by default.'
        Assert-RSEqual -Actual $pester.RequiresInteractiveDesktop -Expected $false -Message 'Pester must not hold the interactive desktop mutex.'
        Assert-RSEqual -Actual $synthetic.RequiresInteractiveDesktop -Expected $false -Message 'Noninteractive script tests must not hold the interactive desktop mutex.'

        $lockValidation = $plan | Where-Object { $_.Path -like '*vcpkg-merge-lock-validation.ps1' }
        Assert-RSEqual -Actual @($lockValidation).Count -Expected 0 -Message 'The intrusive vcpkg lock validation script should not run in Suite Full by default.'
    }

    It 'defines Suite PR as the ten-minute pull-request subset of Suite CI' {
        $arguments = @{
            RepoRoot = $repoRoot
            Platform = 'x64'
            Configuration = 'Debug'
            RedSalamanderExePath = 'C:\repo\.build\x64\Debug\RedSalamander.exe'
            TimeoutMultiplier = 2.0
        }
        $pr = @(Get-RSTestRunPlan -Suite 'PR' @arguments)
        $ci = @(Get-RSTestRunPlan -Suite 'CI' @arguments)

        # Hosted-runner durations (x64 Debug): every PR entry finishes in seconds except
        # PluginContractTests (~75 s) and the tooling Pester profile (~3 min); the three in-product
        # self-test suites take 26-100 minutes each and stay on the nightly Suite CI lane.
        Assert-RSSequenceEqual `
            -Actual @($pr | ForEach-Object { $_.Name }) `
            -Expected @(
                'ProductUiTests',
                'FileSystemCurlTests',
                'ViewerPETests.Noninteractive',
                'ViewerSqliteTests.Noninteractive',
                'LocalizationTests',
                'RedConfigureTests',
                'PluginContractTests',
                'SettingsSchemaTests',
                'CrashHandlingTests',
                'PerformanceTests2',
                'ToolsPesterTests',
                'VcpkgMergeSynthetic'
            ) `
            -Message 'Suite PR keeps every non-interactive standalone CI entry, in CI order.'
        Assert-RSEqual -Actual @($pr | Where-Object { $_.Kind -eq 'SelfTest' }).Count -Expected 0 -Message 'Suite PR runs no in-product self-test suite.'
        Assert-RSEqual -Actual @($pr | Where-Object { $_.RequiresInteractiveDesktop }).Count -Expected 0 -Message 'Suite PR runs no interactive-desktop entry.'
        foreach ($entry in $pr) {
            $ciEntry = @($ci | Where-Object { $_.Id -eq $entry.Id })
            Assert-RSEqual -Actual $ciEntry.Count -Expected 1 -Message "Suite PR entry '$($entry.Id)' must also be a Suite CI entry."
            Assert-RSSequenceEqual -Actual @($entry.Arguments) -Expected @($ciEntry[0].Arguments) -Message "Suite PR entry '$($entry.Id)' must run with the Suite CI arguments."
        }

        $prBuild = Get-RSBuildScriptArguments -Suite 'PR' -Configuration 'Debug' -Platform 'x64'
        Assert-RSEqual -Actual $prBuild.ContainsKey('ProjectName') -Expected $false -Message 'Suite PR builds the solution so standalone tests and CppUnitTest DLLs exist.'
        Assert-RSEqual -Actual $prBuild.ContainsKey('ProjectNames') -Expected $false -Message 'PR retains the full-solution receipt requirement.'
        Assert-RSEqual -Actual (Get-RSBuildEnvironmentOverrides -Suite 'PR')['RSBuildEnableTests'] -Expected 'true' -Message 'Suite PR requires the application test surface like Suite CI.'

        $runner = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        $runner | Should Match "\`$failureClassificationEnabled = \(\`$ClassifyFailures -or \`$Suite -eq 'CI'\)"
        $runner | Should Match "if \(\`$Suite -in @\('PR', 'CI', 'Full'\) -and\s*\r?\n\s*-not \(Test-RSBuildReceiptForArtifactUse"
        $runner | Should Match "\`$validationEvidenceRun = \`$null\s*\r?\nif \(\`$Suite -in @\('PR', 'CI', 'Full'\)\)"
        foreach ($schema in @('ValidationPlan', 'ValidationRunState', 'RunAllTestsSummary')) {
            (Get-Content -LiteralPath (Join-Path $repoRoot "Specs\Testing\$schema.schema.json") -Raw) | Should Match '"PR", "CI", "Full"'
        }
    }

    It 'keeps Suite CI selectable while hosted qualification follows the unified organization workflow' {
        $plan = Get-RSTestRunPlan `
            -Suite 'CI' `
            -RepoRoot $repoRoot `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -RedSalamanderExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -TimeoutMultiplier 2.0

        Assert-RSSequenceEqual `
            -Actual @($plan | ForEach-Object { $_.Name }) `
            -Expected @(
                'CompareDirectories',
                'Commands',
                'FileOperations',
                'ProductUiTests',
                'FileSystemCurlTests',
                'ViewerPETests.Noninteractive',
                'ViewerPETests.Interactive',
                'ViewerSqliteTests.Noninteractive',
                'ViewerSqliteTests.Interactive',
                'ViewerPETests.TestViewerTextFindPromptUsesDxUiHostAndClosesCleanly',
                'ViewerPETests.TestViewerTextGotoPromptUsesDxUiHostAndClosesCleanly',
                'LocalizationTests',
                'RedConfigureTests',
                'PluginContractTests',
                'SettingsSchemaTests',
                'CrashHandlingTests',
                'PerformanceTests2',
                'ToolsPesterTests',
                'VcpkgMergeSynthetic'
            ) `
            -Message 'Suite CI should preserve the current PR gate, run pinned product UI regressions, and include the deterministic contract/crash executables.'

        $commands = $plan | Where-Object { $_.Name -eq 'Commands' } | Select-Object -First 1
        Assert-RSEqual -Actual ($commands.Arguments -contains '--selftest-timeout-multiplier=2') -Expected $true -Message 'CI selftests should receive the timeout multiplier.'

        $productUi = $plan | Where-Object { $_.Name -eq 'ProductUiTests' } | Select-Object -First 1
        Assert-RSEqual -Actual ([IO.Path]::GetFileName($productUi.Path)) -Expected 'ProductUiTests.exe' -Message 'CI executes the surviving product-owned regressions.'
        Assert-RSEqual -Actual $productUi.RequiresInteractiveDesktop -Expected $false -Message 'Product UI utility tests use only message windows and need no activation.'
        Assert-RSEqual -Actual @($plan | Where-Object Name -like 'DxUiTests.*').Count -Expected 0 -Message 'Legacy library tests cannot establish candidate coverage.'

        $viewerFind = $plan | Where-Object { $_.Name -eq 'ViewerPETests.TestViewerTextFindPromptUsesDxUiHostAndClosesCleanly' } | Select-Object -First 1
        Assert-RSSequenceEqual `
            -Actual @($viewerFind.Arguments) `
            -Expected @('TestViewerTextFindPromptUsesDxUiHostAndClosesCleanly') `
            -Message 'CI should preserve the explicit ViewerPE find prompt case.'
        Assert-RSEqual -Actual $viewerFind.RequiresInteractiveDesktop -Expected $true -Message 'Viewer prompt cases require the interactive desktop.'

        foreach ($name in @('CompareDirectories', 'FileOperations')) {
            $entry = $plan | Where-Object Name -eq $name | Select-Object -First 1
            Assert-RSEqual -Actual $entry.RequiresInteractiveDesktop -Expected ($name -eq 'FileOperations') -Message "$name desktop serialization must stay independent of activation."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-no-activate') -Expected $true -Message "$name should reject focus stealing."
        }
        foreach ($name in @('ViewerPETests.Noninteractive', 'ViewerSqliteTests.Noninteractive')) {
            $entry = $plan | Where-Object Name -eq $name | Select-Object -First 1
            Assert-RSEqual -Actual $entry.RequiresInteractiveDesktop -Expected $false -Message "$name should run without desktop serialization."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--group=noninteractive') -Expected $true -Message "$name should select the no-activation group."
        }

        $pester = $plan | Where-Object { $_.Name -eq 'ToolsPesterTests' } | Select-Object -First 1
        Assert-RSEqual `
            -Actual ($pester.Path -like '*\Tools\TerminalEngine\CurrentToolingProfile.Tests.ps1') `
            -Expected $true `
            -Message 'CI should run the current tooling profile and leave the sealed Terminal cohort explicit-only.'
        Assert-RSSequenceEqual `
            -Actual @($pester.Arguments) `
            -Expected @('-ExcludeTag', 'RequiresBuildToolchain') `
            -Message 'CI should keep artifact-only Pester tests off the build-toolchain case.'
        Assert-RSEqual -Actual $pester.RequiresInteractiveDesktop -Expected $false -Message 'CI Pester must run outside the interactive mutex.'

        Assert-RSEqual `
            -Actual @($plan | Where-Object { $_.Name -eq 'RedSalamanderMonitorEtwLatency' }).Count `
            -Expected 0 `
            -Message 'Viewer tests belong to the independent RedMonitor project.'

        $workflow = Get-Content -Path (Join-Path $repoRoot '.github\workflows\ci.yml') -Raw
        $project = Get-Content -Path (Join-Path $repoRoot '.ci\project.json') -Raw | ConvertFrom-Json
        $engineRef = [string]$project.engine.ref
        $engineRef | Should Match '^[0-9a-f]{40}$'
        $workflow | Should Match ([regex]::Escape("RedSalamanders/.github/.github/workflows/pr.yml@$engineRef"))
        $workflow | Should Match ([regex]::Escape("RedSalamanders/.github/.github/workflows/coordinate.yml@$engineRef"))
        $workflow | Should Not Match '(?m)^\s*runs-on:\s*windows'
        $workflow | Should Not Match '(?i)build\.ps1|Run-AllTests\.ps1'
        $workflow | Should Not Match '(?m)^\s*schedule:'

        $nightly = Get-Content -Path (Join-Path $repoRoot '.github\workflows\nightly-ci.yml') -Raw
        $nightly | Should Match '(?m)^  workflow_dispatch:'
        $nightly | Should Not Match '(?m)^  schedule:'
        $nightly | Should Match ([regex]::Escape("RedSalamanders/.github/.github/workflows/qualification.yml@$engineRef"))
        $nightly | Should Match 'options: \[Full, CommandsHandoff, CommandsUiAttribution, FileOpsVolumes, ViewerSpaceCapture, R0ePaired, DesktopProbe\]'
        $nightly | Should Match '(?m)^        default: Full\s*$'
        $nightly | Should Match '(?m)^      scope: \$\{\{ inputs\.scope \}\}\s*$'
        $nightly | Should Match '(?s)platform:\s+description:[^\r\n]+\s+type: choice\s+options: \[All, x64, ARM64\]\s+default: All'
        $nightly | Should Match '(?m)^      platform: \$\{\{ inputs\.platform \}\}\s*$'
        $nightly | Should Match '(?m)^      baseline_ref:\s*$'
        $nightly | Should Match '(?m)^        required: false\s*$'
        $pin = [regex]::Escape($engineRef)
        $workflow | Should Not Match 'build-reusable\.yml|run_full_tests:|test_suite:'
        $native = Get-Content (Join-Path $repoRoot '.github/workflows/qualify.yml') -Raw
        $native | Should Match ('uses: RedSalamanders/\.github/\.github/workflows/native\.yml@' + $pin)
        $native | Should Match 'cancel-in-progress: false'
        $adapter = Get-Content (Join-Path $repoRoot 'Tools/Invoke-ProjectCi.ps1') -Raw
        $adapter | Should Match "else \{ 'CI' \}"
        $adapter | Should Match "Run 'Tools/Run-AllTests.ps1'"
        $adapter | Should Match 'Invoke-CiAssertionProbe'
        $adapter | Should Match 'Get-RSHostedPairedDispatch'
        $adapter | Should Match 'Invoke-R0ePairedValidation\.ps1'
        $adapter | Should Match 'timing-only RED baseline; qualification remains NOT_EVALUATED'
        foreach ($manual in @('nightly-ci.yml','nightly-flake.yml')) {
            $diagnostic = Get-Content (Join-Path $repoRoot ('.github/workflows/' + $manual)) -Raw
            $diagnostic | Should Match 'workflow_dispatch:'
            $diagnostic | Should Not Match '(?m)^  (schedule|push|pull_request):'
        }

    }

    It 'isolates each FileOperations child profile without changing the caller or other suites' {
        $tokens = $null
        $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile(
            (Join-Path $repoRoot 'Tools/Run-AllTests.ps1'), [ref]$tokens, [ref]$errors)
        @($errors).Count | Should Be 0
        $function = $ast.Find({ param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
            $node.Name -eq 'Invoke-RSSelfTestProcess'
        }, $true)

        & {
            . ([scriptblock]::Create($function.Extent.Text))
            $fixtureRoot = New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('native-exit-' + [guid]::NewGuid().ToString('N'))
            $testRunContext = @{ TestRoot = (Get-RSTestSandboxRoot -RepoRoot $repoRoot); RunRoot = $fixtureRoot }
            $profiles = [Collections.Generic.List[string]]::new()
            $children = [Collections.Generic.List[object]]::new()
            $closed = [Collections.Generic.List[object]]::new()
            $callerLocalData = [Environment]::GetEnvironmentVariable('LOCALAPPDATA', 'Process')
            function New-RSTestSandboxScratchDirectory {
                param($RepoRoot, $Harness, $Case)
                $Harness | Should Be 'fileops-profile' | Out-Null
                $path = Join-Path $TestDrive $Case
                $profiles.Add($path)
                return $path
            }
            function Test-RSTestEntryRequiresInteractiveDesktop { param($Entry) return $false }
            function Invoke-RSInteractiveDesktopOperation {
                param($RequiresInteractiveDesktop, $Operation)
                & $Operation
            }
            function Start-RSContainedProcess {
                param($ProcessStartInfo)
                $children.Add($ProcessStartInfo)
                $process = [pscustomobject]@{ Id = 12345; ExitCode = 17 }
                $process | Add-Member ScriptMethod WaitForExit { }
                return $process
            }
            function Close-RSContainedProcess { param($Process) $closed.Add($Process) }
            $ownedDisk = @{ Value = [pscustomobject]@{ Status = 'Skipped'; Reason = "not-elevated:`r`n  fixture reason" } }
            function Get-RSRunAllTestsOwnedVirtualDisk { return $ownedDisk.Value }

            # An ambient (possibly forged) mount hand-off never reaches any child.
            $vhdxNames = @('REDSALAMANDER_TEST_OWNED_VHDX_MOUNT', 'REDSALAMANDER_TEST_OWNED_VHDX_VOLUME', 'REDSALAMANDER_TEST_OWNED_VHDX_UNAVAILABLE')
            $callerMount = [Environment]::GetEnvironmentVariable($vhdxNames[0], 'Process')
            [Environment]::SetEnvironmentVariable($vhdxNames[0], 'D:\', 'Process')
            try {
                $entry = [pscustomobject]@{ Path = 'fixture.exe'; WorkingDirectory = $TestDrive }
                foreach ($attempt in 1..2) {
                    Invoke-RSSelfTestProcess -Entry $entry -Arguments @(
                        '--fileops-selftest', '--selftest-case=R4A19_DiscoveryProviderControls') | Should Be 17
                }
                Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') | Should Be 17
                $ownedDisk.Value = [pscustomobject]@{
                    Status = 'Mounted'; MountPath = 'C:\owned\mount'; VolumeGuidPath = '\\?\Volume{00000000-5a4d-4e2b-9c11-7e57c1ea0f00}\'
                }
                Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--fileops-selftest') | Should Be 17
            } finally {
                [Environment]::SetEnvironmentVariable($vhdxNames[0], $callerMount, 'Process')
            }
            $profiles.Count | Should Be 3
            $children.Count | Should Be 4
            $closed.Count | Should Be 4
            $profiles[0] | Should Not Be $profiles[1]
            $children[0].EnvironmentVariables['LOCALAPPDATA'] | Should Be $profiles[0]
            $children[1].EnvironmentVariables['LOCALAPPDATA'] | Should Be $profiles[1]
            $children[2].EnvironmentVariables['LOCALAPPDATA'] | Should Be $callerLocalData
            [Environment]::GetEnvironmentVariable('LOCALAPPDATA', 'Process') | Should Be $callerLocalData
            foreach ($index in 0..1) {
                $children[$index].EnvironmentVariables.ContainsKey($vhdxNames[0]) | Should Be $false
                $children[$index].EnvironmentVariables.ContainsKey($vhdxNames[1]) | Should Be $false
                $children[$index].EnvironmentVariables[$vhdxNames[2]] | Should Be 'not-elevated: fixture reason'
            }
            foreach ($name in $vhdxNames) {
                $children[2].EnvironmentVariables.ContainsKey($name) | Should Be $false
            }
            $children[3].EnvironmentVariables[$vhdxNames[0]] | Should Be 'C:\owned\mount'
            $children[3].EnvironmentVariables[$vhdxNames[1]] | Should Be '\\?\Volume{00000000-5a4d-4e2b-9c11-7e57c1ea0f00}\'
            $children[3].EnvironmentVariables.ContainsKey($vhdxNames[2]) | Should Be $false

            $records = @(Get-ChildItem -LiteralPath (Join-Path $fixtureRoot 'artifacts/native-process-exits') -Filter '*.json')
            $records.Count | Should Be 4
            @($records.Name | Sort-Object -Unique).Count | Should Be 4
            foreach ($record in $records) {
                $json = Get-Content -LiteralPath $record.FullName -Raw
                $parsed = $json | ConvertFrom-Json
                $parsed.schema | Should Be 'red-salamander.native-process-exit.v1'
                $parsed.process_id | Should Be 12345
                $parsed.exit_code | Should Be 17
                $parsed.executable | Should Be ([IO.Path]::GetFullPath('fixture.exe', $TestDrive))
                $json | Should Match '"observed_utc":"\d{4}-\d\d-\d\dT[^" ]+Z"'
            }
            # A later normalized suite failure leaves the original native exit record intact.
            $normalized = @{ ExitCode = 1 }
            $normalized.ExitCode | Should Be 1
            ((Get-Content -LiteralPath $records[0].FullName -Raw | ConvertFrom-Json).exit_code) | Should Be 17

            function Out-File { throw 'injected exit record write failure' }
            $failedWrite = Invoke-RSTestBlock { Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest') }
            $failedWrite.Succeeded | Should Be $false
            $failedWrite.Error.Exception.Message | Should Match 'injected exit record write failure'
            $closed.Count | Should Be 5
        }
    }

    It 'retains the raw native exit record when the real run archive refuses an owned link' {
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/TestSandbox.psm1') -ErrorAction Stop
        $tokens = $null; $errors = $null
        $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot 'Tools/Run-AllTests.ps1'), [ref]$tokens, [ref]$errors)
        @($errors).Count | Should Be 0
        $definition = $ast.Find({ param($node)
            $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-RSSelfTestProcess'
        }, $true)
        & {
            . ([scriptblock]::Create($definition.Extent.Text))
            $testRunContext = New-RSTestRunContext -RepoRoot $repoRoot -TestRootOverride $env:REDSALAMANDER_TEST_ROOT
            [void](New-Item -ItemType Directory -Path $testRunContext.RunRoot -ErrorAction Stop)
            function Test-RSTestEntryRequiresInteractiveDesktop { param($Entry) return $false }
            function Invoke-RSInteractiveDesktopOperation { param($RequiresInteractiveDesktop, $Operation) & $Operation }
            function Start-RSContainedProcess {
                param($ProcessStartInfo)
                $process = [pscustomobject]@{ Id = 12345; ExitCode = -1073741819 }
                $process | Add-Member ScriptMethod WaitForExit { }
                return $process
            }
            function Close-RSContainedProcess { param($Process) }
            try {
                $entry = [pscustomobject]@{ Path = 'fixture.exe'; WorkingDirectory = $TestDrive }
                (Invoke-RSSelfTestProcess -Entry $entry -Arguments @('--compare-selftest')) | Should Be -1073741819
                $record = @(Get-ChildItem -LiteralPath (Join-Path $testRunContext.RunRoot 'artifacts/native-process-exits') -Filter '*.json')
                $record.Count | Should Be 1
                $before = [IO.File]::ReadAllText($record[0].FullName)
                $target = Join-Path $testRunContext.RunRoot 'owned-target'
                [void](New-Item -ItemType Directory -Path $target -ErrorAction Stop)
                [IO.File]::WriteAllText((Join-Path $target 'canary.txt'), 'retained target')
                $link = Join-Path $testRunContext.RunRoot 'owned-link'
                [void](New-RSTestSandboxLink -Path $link -Target $target -ItemType Junction)
                $archive = Invoke-RSTestBlock { Save-RSTestSandboxRunEvidence -TestRoot $testRunContext.TestRoot -RunId $testRunContext.RunId }
                $archive.Succeeded | Should Be $false
                $archive.Error.Exception.Message | Should Match 'unsafe or mount-like reparse point'
                [IO.File]::ReadAllText($record[0].FullName) | Should Be $before
                ($before | ConvertFrom-Json).exit_code | Should Be -1073741819
                [IO.File]::ReadAllText((Join-Path $target 'canary.txt')) | Should Be 'retained target'
            } finally {
                Remove-RSTestSandboxExactRunDirectory -TestRoot $testRunContext.TestRoot -RunId $testRunContext.RunId
            }
        }
    }

    It 'keeps the detached test-owned VHDX with the run unless FileOps passed' {
        $tokens = $null
        $errors = $null
        $runnerPath = Join-Path $repoRoot 'Tools/Run-AllTests.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($runnerPath, [ref]$tokens, [ref]$errors)
        @($errors).Count | Should Be 0
        $function = $ast.Find({ param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
            $node.Name -eq 'Complete-RSRunAllTestsOwnedVirtualDisk'
        }, $true)
        ($null -ne $function) | Should Be $true

        # The runner's finally block hands this function the FileOps outcome, which a FileOps
        # suite records before its classification retries.
        $runner = [IO.File]::ReadAllText($runnerPath)
        $runner | Should Match 'Complete-RSRunAllTestsOwnedVirtualDisk -OwnedVirtualDisk \$script:rsTestOwnedVirtualDisk `\r?\n\s+-FileOpsSuitePassed \$script:rsFileOpsSuitePassed'
        $runner | Should Match "\`$script:rsFileOpsSuitePassed = \`$script:rsFileOpsSuitePassed -ne \`$false -and \`$suiteResult\.ExitCode -eq 0"
        $runner | Should Not Match 'Remove-RSTestOwnedVirtualDiskMount `\r?\n\s+-ReceiptPath \$script:'

        & {
            . ([scriptblock]::Create($function.Extent.Text))
            $calls = [Collections.Generic.List[object]]::new()
            $failNext = @{ Value = $false }
            function Remove-RSTestOwnedVirtualDiskMount {
                param($ReceiptPath, $RunRoot, [switch]$RetainImage)
                $calls.Add([pscustomobject]@{ ReceiptPath = $ReceiptPath; RunRoot = $RunRoot; RetainImage = [bool]$RetainImage })
                if ($failNext.Value) { throw 'injected teardown failure' }
            }
            $mounted = [pscustomobject]@{
                Status = 'Mounted'; ReceiptPath = 'C:\T\runs\R\artifacts\test-owned-vhdx\f7-admission-baseline.receipt.json'
                RunRoot = 'C:\T\runs\R'; VhdxPath = 'C:\T\runs\R\scratch\test-owned-vhdx\f7-admission-baseline\disk.vhdx'
            }

            Complete-RSRunAllTestsOwnedVirtualDisk -OwnedVirtualDisk $null -FileOpsSuitePassed $false
            Complete-RSRunAllTestsOwnedVirtualDisk -OwnedVirtualDisk ([pscustomobject]@{ Status = 'Skipped'; Reason = 'x' }) -FileOpsSuitePassed $false
            $calls.Count | Should Be 0

            foreach ($case in @(
                    @{ Passed = $true; Retain = $false },
                    @{ Passed = $false; Retain = $true },
                    @{ Passed = $null; Retain = $true })) {
                $calls.Clear()
                Complete-RSRunAllTestsOwnedVirtualDisk -OwnedVirtualDisk $mounted -FileOpsSuitePassed $case.Passed 6>$null
                $calls.Count | Should Be 1
                $calls[0].ReceiptPath | Should Be $mounted.ReceiptPath
                $calls[0].RunRoot | Should Be $mounted.RunRoot
                $calls[0].RetainImage | Should Be $case.Retain
            }

            # A failed teardown warns and never escapes the runner's finally block.
            $calls.Clear()
            $failNext.Value = $true
            $outcome = @{ Failure = $null; Warnings = @() }
            try {
                $outcome.Warnings = @(Complete-RSRunAllTestsOwnedVirtualDisk -OwnedVirtualDisk $mounted -FileOpsSuitePassed $true 3>&1)
            } catch {
                $outcome.Failure = $_.Exception.Message
            }
            $outcome.Failure | Should Be $null
            $calls.Count | Should Be 1
            ($outcome.Warnings -join ' ') | Should Match 'injected teardown failure'
        }
    }

    It 'keeps the session-wide desktop mutex inside marked entry execution only' {
        $runnerPath = Join-Path $repoRoot 'Tools\Run-AllTests.ps1'
        $tokens = $null
        $parseErrors = $null
        $runnerAst = [System.Management.Automation.Language.Parser]::ParseFile(
            $runnerPath,
            [ref]$tokens,
            [ref]$parseErrors)
        Assert-RSEqual -Actual @($parseErrors).Count -Expected 0 -Message 'Run-AllTests should parse before its mutex boundary is inspected.'

        $functions = @($runnerAst.FindAll({
                    param($node)
                    $node -is [System.Management.Automation.Language.FunctionDefinitionAst]
                }, $true))
        $desktopFunction = $functions |
            Where-Object Name -eq 'Invoke-RSInteractiveDesktopOperation' |
            Select-Object -First 1
        Assert-RSEqual -Actual ($null -ne $desktopFunction) -Expected $true -Message 'The runner should centralize interactive desktop ownership.'

        $runnerText = Get-Content -LiteralPath $runnerPath -Raw
        Assert-RSEqual `
            -Actual ([regex]::Matches($runnerText, [regex]::Escape('Local\RedSalamander.InteractiveTestRun.v1')).Count) `
            -Expected 1 `
            -Message 'The session mutex must have one reviewed ownership site.'
        Assert-RSEqual -Actual ($desktopFunction.Extent.Text -match '\.WaitOne\(') -Expected $true -Message 'The entry boundary should acquire the mutex.'
        Assert-RSEqual -Actual ($desktopFunction.Extent.Text -match '\.ReleaseMutex\(\)') -Expected $true -Message 'The entry boundary should release the mutex in its finally block.'
        Assert-RSEqual -Actual ($desktopFunction.Extent.Text.IndexOf('Invoke-RSWithHostedDefaultDesktop') -gt $desktopFunction.Extent.Text.IndexOf('.WaitOne(')) -Expected $true -Message 'Hosted Default entry must follow actual interactive lease acquisition.'
        Assert-RSEqual -Actual ($desktopFunction.Extent.Text.IndexOf('Invoke-RSWithHostedDefaultDesktop') -lt $desktopFunction.Extent.Text.IndexOf('.ReleaseMutex()')) -Expected $true -Message 'Hosted foreground restoration must finish before the interactive lease is released.'

        foreach ($functionName in @('Invoke-RSSelfTestProcess', 'Invoke-RSTestPlanEntry')) {
            $entryFunction = $functions | Where-Object Name -eq $functionName | Select-Object -First 1
            Assert-RSEqual `
                -Actual ($entryFunction.Extent.Text -match 'Invoke-RSInteractiveDesktopOperation') `
                -Expected $true `
                -Message "$functionName should route marked execution through the narrow desktop boundary."
        }

        $pesterCase = ($functions | Where-Object Name -eq 'Invoke-RSTestPlanEntry' | Select-Object -First 1).Extent.Text
        Assert-RSEqual `
            -Actual ($pesterCase -match "'Pester'[\s\S]*?Invoke-RSInteractiveDesktopOperation") `
            -Expected $false `
            -Message 'Pester execution must remain outside the interactive desktop boundary.'
    }

    It 'clears the hosted desktop request for noninteractive child harnesses and restores it on success and failure' {
        Import-Module $helperModule -ErrorAction Stop
        $tokens=$null; $errors=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot 'Tools/Run-AllTests.ps1'),[ref]$tokens,[ref]$errors)
        @($errors).Count | Should Be 0
        & {
            foreach($name in @('Test-RSTestEntryRequiresInteractiveDesktop','Invoke-RSTestPlanEntry')) {
                $definition=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
                . ([scriptblock]::Create($definition.Extent.Text))
            }
            $fixture=New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness 'tools-pester' -Case ('desktop-request-'+[guid]::NewGuid().ToString('N'))
            $probe=Join-Path $fixture 'probe.ps1'; $record=Join-Path $fixture 'observed.txt'
            [IO.File]::WriteAllText($probe, @'
param([string]$Record,[int]$Fail)
[IO.File]::WriteAllText($Record,[string][Environment]::GetEnvironmentVariable('REDSALAMANDER_HOSTED_TEST_DESKTOP','Process'))
if($Fail){throw 'seeded noninteractive child failure'}
$global:LASTEXITCODE=0
'@)
            $prior=[Environment]::GetEnvironmentVariable('REDSALAMANDER_HOSTED_TEST_DESKTOP','Process')
            $priorExit=Get-Variable LASTEXITCODE -Scope Global -ValueOnly -ErrorAction SilentlyContinue
            try {
                $env:REDSALAMANDER_HOSTED_TEST_DESKTOP='owned'
                foreach($failure in 0,1) {
                    $entry=[pscustomobject]@{Name='desktop-request-control';Kind='PowerShellScript';Path=$probe;WorkingDirectory=$fixture;Arguments=@($record,$failure);RequiresInteractiveDesktop=$false}
                    $result=Invoke-RSTestPlanEntry -Entry $entry -RepoRoot $repoRoot
                    $result.ExitCode | Should Be $failure
                    [IO.File]::ReadAllText($record) | Should Be ''
                    $env:REDSALAMANDER_HOSTED_TEST_DESKTOP | Should Be 'owned'
                    if($failure){$result.Failures[0].reason | Should Match 'seeded noninteractive child failure'}
                }
            } finally {
                [Environment]::SetEnvironmentVariable('REDSALAMANDER_HOSTED_TEST_DESKTOP',$prior,'Process')
                $global:LASTEXITCODE=$priorExit
            }
        }
    }

    It 'imports the contained-process API it calls directly' {
        $runnerText = Get-Content -LiteralPath (Join-Path $repoRoot 'Tools\Run-AllTests.ps1') -Raw
        Assert-RSEqual `
            -Actual ($runnerText -match "Tools\\Modules\\Build\\SanitizedEnvironment\.psm1") `
            -Expected $true `
            -Message 'Run-AllTests should import SanitizedEnvironment directly before calling Start/Close-RSContainedProcess.'
        Assert-RSEqual `
            -Actual ($runnerText -match 'Start-RSContainedProcess' -and $runnerText -match 'Close-RSContainedProcess') `
            -Expected $true `
            -Message 'The direct contained-process calls should stay source-visible.'
    }

    It 'builds Invoke-Pester parameters for Pester 3 and newer parameter sets' {
        $pester3 = [pscustomobject]@{
            Parameters = @{
                Script = $true
                PassThru = $true
                ExcludeTag = $true
            }
        }
        $pester3Parameters = New-RSPesterInvokeParameters `
            -Path 'C:\repo\Tools\Tests' `
            -Arguments @('-ExcludeTag', 'RequiresBuildToolchain') `
            -InvokePesterCommand $pester3

        Assert-RSEqual -Actual $pester3Parameters.ContainsKey('Script') -Expected $true -Message 'Pester 3 should receive -Script.'
        Assert-RSEqual -Actual $pester3Parameters.ContainsKey('Path') -Expected $false -Message 'Pester 3 should not receive unsupported -Path.'
        Assert-RSEqual -Actual $pester3Parameters['Script'] -Expected 'C:\repo\Tools\Tests' -Message 'Pester 3 script path should be preserved.'
        Assert-RSEqual -Actual $pester3Parameters['PassThru'] -Expected $true -Message 'Pester should return result objects to the runner.'
        Assert-RSEqual -Actual $pester3Parameters['ExcludeTag'][0] -Expected 'RequiresBuildToolchain' -Message 'Pester excluded tags should be explicitly bound.'

        $pesterNewer = [pscustomobject]@{
            Parameters = @{
                Path = $true
                PassThru = $true
                Tag = $true
            }
        }
        $pesterNewerParameters = New-RSPesterInvokeParameters `
            -Path 'C:\repo\Tools\Tests' `
            -Arguments @('-Tag', 'Smoke') `
            -InvokePesterCommand $pesterNewer

        Assert-RSEqual -Actual $pesterNewerParameters.ContainsKey('Path') -Expected $true -Message 'Newer Pester should receive -Path.'
        Assert-RSEqual -Actual $pesterNewerParameters.ContainsKey('Script') -Expected $false -Message 'Newer Pester should not receive legacy -Script when -Path exists.'
        Assert-RSEqual -Actual $pesterNewerParameters['Path'] -Expected 'C:\repo\Tools\Tests' -Message 'Newer Pester path should be preserved.'
        Assert-RSEqual -Actual $pesterNewerParameters['Tag'][0] -Expected 'Smoke' -Message 'Pester tags should be explicitly bound.'
    }

    It 'normalizes synthetic Pester failures with bounded messages, stacks, and case reasons' {
        $normalized = Convert-RSPesterTestResults -TestResults @(
            [pscustomobject]@{
                Name = 'assertion-with-stack'
                Result = 'Failed'
                FailureMessage = 'Expected state A but observed state B.'
                StackTrace = 'at Assertions.Tests.ps1:line 12'
            },
            [pscustomobject]@{
                Name = 'assertion-without-stack'
                Result = 'Failed'
                FailureMessage = 'Expected count 3 but was 2.'
                StackTrace = ''
            },
            [pscustomobject]@{
                Name = 'failure-without-details'
                Result = 'Failed'
                FailureMessage = $null
                StackTrace = $null
            },
            [pscustomobject]@{
                Name = 'oversized-assertion'
                Result = 'Failed'
                FailureMessage = ('BEGIN ' + ('x' * 10000) + ' END')
                StackTrace = 'at Oversized.Tests.ps1:line 44'
            },
            [pscustomobject]@{
                Name = 'environment-skip'
                Result = 'Skipped'
                Reason = 'requires unsquashed repository history'
            },
            [pscustomobject]@{
                Name = 'passing-case'
                Result = 'Passed'
            }
        )

        $normalized.Cases.Count | Should Be 6
        $normalized.Cases[0].status | Should Be 'failed'
        $normalized.Cases[0].reason | Should Match 'Expected state A but observed state B'
        $normalized.Cases[0].reason | Should Match 'Assertions.Tests.ps1:line 12'
        $normalized.Cases[1].reason | Should Match 'Expected count 3 but was 2'
        $normalized.Cases[2].reason | Should Match 'without an assertion message or stack trace'
        $normalized.Cases[3].reason.Length | Should BeLessThan 8193
        $normalized.Cases[3].reason | Should Match 'BEGIN'
        $normalized.Cases[3].reason | Should Match 'END'
        $normalized.Cases[3].reason | Should Match '\[truncated \d+ characters\]'
        $normalized.Cases[3].reason | Should Match 'Oversized.Tests.ps1:line 44'
        $normalized.Cases[4].status | Should Be 'skipped'
        $normalized.Cases[4].reason | Should Match 'requires unsquashed repository history'
        $normalized.Cases[5].status | Should Be 'passed'
        $normalized.Cases[5].reason | Should Be ''
        $normalized.FailureReason.Length | Should BeLessThan 8193
        $normalized.FailureReason | Should Match '\[assertion-with-stack\]'
        $normalized.FailureReason | Should Match '\[oversized-assertion\]'
    }

    It 'keeps valid UTF-16 surrogate pairs intact when aggregate failure details are truncated' {
        $firstName = 'boundary-head'
        $secondName = 'boundary-tail'
        $firstPrefix = "[$firstName] Failure: "
        $firstStackPrefix = "$( [Environment]::NewLine )Stack: "
        $firstMessageOffset = 1023 - $firstPrefix.Length
        $firstMessage = ('h' * $firstMessageOffset) + [char]0xD83D + [char]0xDE00 + ('h' * (6000 - $firstMessageOffset - 2))
        $firstStack = 's' * 1800
        $firstDetailLength = $firstPrefix.Length + 6000 + $firstStackPrefix.Length + 1800
        $secondPrefix = "[$secondName] Failure: "
        $secondMessageStart = $firstDetailLength + [Environment]::NewLine.Length + $secondPrefix.Length
        $aggregateLength = $firstDetailLength + [Environment]::NewLine.Length + $secondPrefix.Length + 6000 + $firstStackPrefix.Length + 1800
        $tailStart = $aggregateLength - (8192 - 1024 - 96)
        $secondMessageOffset = ($tailStart - 1) - $secondMessageStart
        $secondMessage = ('t' * $secondMessageOffset) + [char]0xD83D + [char]0xDE00 + ('t' * (6000 - $secondMessageOffset - 2))
        $secondStack = ('s' * (1800 - 9)) + 'STACK-END'

        $normalized = Convert-RSPesterTestResults -TestResults @(
            [pscustomobject]@{ Name = $firstName; Result = 'Failed'; FailureMessage = $firstMessage; StackTrace = $firstStack },
            [pscustomobject]@{ Name = $secondName; Result = 'Failed'; FailureMessage = $secondMessage; StackTrace = $secondStack }
        )

        $normalized.FailureReason.Length | Should BeLessThan 8193
        $normalized.FailureReason | Should Match '\[truncated \d+ characters\]'
        $normalized.FailureReason | Should Match '\[boundary-head\]'
        $normalized.FailureReason | Should Match 'STACK-END'
        foreach ($case in $normalized.Cases) {
            $case.reason.Length | Should BeLessThan 8193
            $case.reason.Contains(([char]0xD83D).ToString() + [char]0xDE00) | Should Be $true
            for ($index = 0; $index -lt $case.reason.Length; $index++) {
                if ([char]::IsHighSurrogate($case.reason[$index])) {
                    ($index + 1 -lt $case.reason.Length -and [char]::IsLowSurrogate($case.reason[$index + 1])) | Should Be $true
                    $index++
                } elseif ([char]::IsLowSurrogate($case.reason[$index])) {
                    ($index -gt 0 -and [char]::IsHighSurrogate($case.reason[$index - 1])) | Should Be $true
                }
            }
        }
        for ($index = 0; $index -lt $normalized.FailureReason.Length; $index++) {
            if ([char]::IsHighSurrogate($normalized.FailureReason[$index])) {
                ($index + 1 -lt $normalized.FailureReason.Length -and [char]::IsLowSurrogate($normalized.FailureReason[$index + 1])) | Should Be $true
                $index++
            } elseif ([char]::IsLowSurrogate($normalized.FailureReason[$index])) {
                ($index -gt 0 -and [char]::IsHighSurrogate($normalized.FailureReason[$index - 1])) | Should Be $true
            }
        }
    }

    It 'passes named build parameters to the build script' {
        $allBuild = Get-RSBuildScriptArguments -Suite 'All' -Configuration 'Debug' -Platform 'x64'

        Assert-RSEqual -Actual $allBuild['Configuration'] -Expected 'Debug' -Message 'Suite All should pass the requested configuration.'
        Assert-RSEqual -Actual $allBuild['Platform'] -Expected 'x64' -Message 'Suite All should pass the requested platform.'
        Assert-RSEqual -Actual ($allBuild['ProjectNames'] -join ',') -Expected 'RedSalamander' -Message 'Suite All should build only the RedSalamander project union.'
        foreach ($focusedSuite in @('Compare', 'Commands', 'FileOps')) {
            $focusedBuild = Get-RSBuildScriptArguments -Suite $focusedSuite -Configuration Debug -Platform x64
            Assert-RSEqual -Actual ($focusedBuild.ProjectNames -join ',') -Expected 'RedSalamander' -Message 'Focused suites require the complete application project graph.'
        }

        $fullBuild = Get-RSBuildScriptArguments -Suite 'Full' -Configuration 'Debug' -Platform 'x64'

        Assert-RSEqual -Actual $fullBuild['Configuration'] -Expected 'Debug' -Message 'Suite Full should pass the requested configuration.'
        Assert-RSEqual -Actual $fullBuild['Platform'] -Expected 'x64' -Message 'Suite Full should pass the requested platform.'
        Assert-RSEqual -Actual $fullBuild.ContainsKey('ProjectName') -Expected $false -Message 'Suite Full should build the solution so standalone tests and CppUnitTest DLLs exist.'
        Assert-RSEqual -Actual $fullBuild.ContainsKey('ProjectNames') -Expected $false -Message 'Full must not accept a partial project union.'
        Assert-RSEqual -Actual $fullBuild['MaxCpuCount'] -Expected 4 -Message 'Suite Full should bound complete-solution build fan-out.'

        $ciBuild = Get-RSBuildScriptArguments -Suite 'CI' -Configuration 'Debug' -Platform 'x64'

        Assert-RSEqual -Actual $ciBuild['Configuration'] -Expected 'Debug' -Message 'Suite CI should pass the requested configuration.'
        Assert-RSEqual -Actual $ciBuild['Platform'] -Expected 'x64' -Message 'Suite CI should pass the requested platform.'
        Assert-RSEqual -Actual $ciBuild.ContainsKey('ProjectName') -Expected $false -Message 'Suite CI should build the solution so standalone tests and CppUnitTest DLLs exist.'
        Assert-RSEqual -Actual $ciBuild.ContainsKey('ProjectNames') -Expected $false -Message 'CI must not accept a partial project union.'
        Assert-RSEqual -Actual $ciBuild.ContainsKey('MaxCpuCount') -Expected $false -Message 'Suite CI should retain the build host worker policy.'

        $allEnvironment = Get-RSBuildEnvironmentOverrides -Suite 'All'
        Assert-RSEqual -Actual $allEnvironment['RSBuildEnableTests'] -Expected 'true' -Message 'Suite All must build the application selftests.'

        $ciEnvironment = Get-RSBuildEnvironmentOverrides -Suite 'CI'
        Assert-RSEqual -Actual $ciEnvironment['RSBuildEnableTests'] -Expected 'true' -Message 'Suite CI requires test-enabled artifacts.'
        Assert-RSEqual -Actual $ciEnvironment.ContainsKey('RSBuildCompilerDebugInformation') -Expected $false -Message 'Suite CI should retain the normal compiler PDB policy.'

        $fullEnvironment = Get-RSBuildEnvironmentOverrides -Suite 'Full'
        Assert-RSEqual -Actual $fullEnvironment['RSBuildEnableTests'] -Expected 'true' -Message 'Suite Full should enable the application and standalone native test surfaces.'
        Assert-RSEqual -Actual $fullEnvironment['RSBuildCompilerDebugInformation'] -Expected 'Embedded' -Message 'Suite Full should avoid process-global compiler-PDB contention across worktrees.'
        foreach ($focused in @('Compare','Commands','FileOps')) {
            $environment = Get-RSBuildEnvironmentOverrides -Suite $focused
            $environment['RSBuildEnableTests'] | Should Be 'true'
            $environment.ContainsKey('RSBuildCompilerDebugInformation') | Should Be $false
        }
    }

    It 'admits only a real test-enabled application surface before selftest launch' {
        Import-Module $helperModule -ErrorAction Stop
        # Reuse the release policy's canonical PE fixture builder without executing
        # its separate Pester suite or manufacturing a second PE implementation.
        $tokens=$null;$errors=$null
        $fixtureAst=[Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'ReleaseWorkflowPolicy.Tests.ps1'),[ref]$tokens,[ref]$errors)
        $builder=$fixtureAst.Find({param($node)$node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -ceq 'New-RSFakePeBytes'},$true)
        if ($errors.Count -or $null -eq $builder) { throw 'Canonical PE fixture builder unavailable.' }
        . ([scriptblock]::Create($builder.Extent.Text))
        $image=Join-Path $TestDrive 'selftest-surface.exe'
        [IO.File]::WriteAllBytes($image,(New-RSFakePeBytes -Machine 0x8664 -TestSurfaceMarker))
        $admitted = Invoke-RSTestBlock { Assert-RSSelfTestBuildSurface -Receipt ([pscustomobject]@{tests_enabled=$true}) -ExecutablePath $image }
        $admitted.Succeeded | Should Be $true
        { Assert-RSSelfTestBuildSurface -Receipt ([pscustomobject]@{tests_enabled=$false}) -ExecutablePath $image } | Should Throw 'test-enabled build receipt'
        [IO.File]::WriteAllBytes($image,(New-RSFakePeBytes -Machine 0x8664))
        { Assert-RSSelfTestBuildSurface -Receipt ([pscustomobject]@{tests_enabled=$true}) -ExecutablePath $image } | Should Throw 'actual executable ENABLE_TESTS'
        [IO.File]::WriteAllBytes($image,[byte[]](1,2,3))
        { Assert-RSSelfTestBuildSurface -Receipt ([pscustomobject]@{tests_enabled=$true}) -ExecutablePath $image } | Should Throw 'MZ header'
        $runner=Get-Content (Join-Path $repoRoot 'Tools/Run-AllTests.ps1') -Raw
        $guardIndex=$runner.IndexOf('Assert-RSSelfTestBuildSurface -Receipt $receipt')
        $executeIndex=$runner.IndexOf('$execution = Invoke-RSRunnerStandaloneValidationEntry -Entry $entry')
        $guardIndex | Should BeGreaterThan -1
        # Every marked entry obtains its desktop lease inside the later executor.
        $executeIndex | Should BeGreaterThan $guardIndex
    }

    It 'uses the unified test sandbox root when locating runner artifacts' {
        $defaultContext = New-RSTestRunContext `
            -RepoRoot 'C:\repo' `
            -RunId '20260706T120000Z-42-abcdef' `
            -TestRootOverride '' `
            -SelfTestRootOverride '' `
            -LocalAppDataRoot 'C:\Users\eric\AppData\Local' `
            -AllowExternalInitialization
        Assert-RSEqual `
            -Actual $defaultContext.TestRoot `
            -Expected 'C:\RedSalamander.Perf' `
            -Message 'Default test sandbox should be the exact drive-owned root.'
        Assert-RSEqual `
            -Actual $defaultContext.ArtifactRoot `
            -Expected 'C:\RedSalamander.Perf\runs\20260706T120000Z-42-abcdef\artifacts\selftest\last_run' `
            -Message 'Native last_run artifacts should be bridged under the per-run sandbox.'

        foreach ($unauthorizedRoot in @(
                'C:\',
                'C:\Windows',
                'C:\Temp\RedSalamanderSandbox',
                'C:\repo\.build\TestSandbox',
                'C:\RedSalamander.Perf\child',
                'C:\RedSalamander.Perf:stream'
            )) {
            {
                Get-RSTestSandboxRoot `
                    -RepoRoot 'C:\repo' `
                    -TestRootOverride $unauthorizedRoot `
                    -SelfTestRootOverride ''
            } | Should Throw 'Unauthorized TestSandbox root'
        }

        $bridgedSandboxRoot = Get-RSTestSandboxRoot `
            -RepoRoot 'C:\repo' `
            -TestRootOverride 'C:\RedSalamander.Perf' `
            -SelfTestRootOverride 'C:\RedSalamander.Perf\runs\20260706T120000Z-42-abcdef\artifacts\selftest' `
            -LocalAppDataRoot 'C:\Users\eric\AppData\Local' `
            -AllowExternalInitialization
        Assert-RSEqual `
            -Actual $bridgedSandboxRoot `
            -Expected 'C:\RedSalamander.Perf' `
            -Message 'The runner-owned per-run legacy self-test bridge should be compatible with REDSALAMANDER_TEST_ROOT.'
    }

    It 'rejects conflicting legacy and unified test roots' {
        $threw = $false
        try {
            Get-RSTestSandboxRoot `
                -RepoRoot 'C:\repo' `
                -TestRootOverride 'C:\RedSalamander.Perf' `
                -SelfTestRootOverride 'C:\RedSalamander.Perf\other' `
                -LocalAppDataRoot 'C:\Users\eric\AppData\Local' `
                -AllowExternalInitialization | Out-Null
        } catch {
            $threw = $true
            $_.Exception.Message | Should Match 'REDSALAMANDER_TEST_ROOT'
            $_.Exception.Message | Should Match 'REDSALAMANDER_SELFTEST_ROOT'
        }

        Assert-RSEqual -Actual $threw -Expected $true -Message 'Conflicting root variables should fail fast.'
    }

    It 'creates tooling Pester scratch directories under the unified TestSandbox run root' {
        $oldTestRoot = $env:REDSALAMANDER_TEST_ROOT
        $oldRunId = $env:REDSALAMANDER_TEST_RUN_ID
        $testRoot = $env:REDSALAMANDER_TEST_ROOT
        $runId = 'pester-helper-unit-run'
        try {
            $env:REDSALAMANDER_TEST_ROOT = $testRoot
            $env:REDSALAMANDER_TEST_RUN_ID = $runId

            $scratch = New-RSTestSandboxScratchDirectory `
                -RepoRoot $repoRoot `
                -Harness 'tools-pester' `
                -Case 'helper-proof'

            $expected = Join-Path (Join-Path (Join-Path (Join-Path $testRoot 'runs') $runId) 'scratch') 'tools-pester\helper-proof'
            Assert-RSEqual `
                -Actual $scratch `
                -Expected ([System.IO.Path]::GetFullPath($expected)) `
                -Message 'Pester scratch roots should live below REDSALAMANDER_TEST_ROOT\runs\<runId>\scratch\<harness>\<case>.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath $scratch) -Expected $true -Message 'Scratch helper should create the case directory.'

            { New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness '..' -Case 'escape' } |
                Should Throw 'single filesystem path segment'
        } finally {
            if ([string]::IsNullOrWhiteSpace($oldTestRoot)) {
                Remove-Item Env:REDSALAMANDER_TEST_ROOT -ErrorAction SilentlyContinue
            } else {
                $env:REDSALAMANDER_TEST_ROOT = $oldTestRoot
            }

            if ([string]::IsNullOrWhiteSpace($oldRunId)) {
                Remove-Item Env:REDSALAMANDER_TEST_RUN_ID -ErrorAction SilentlyContinue
            } else {
                $env:REDSALAMANDER_TEST_RUN_ID = $oldRunId
            }

            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $runId
        }
    }

    It 'keeps tooling Pester in the exact selected drive-owned sandbox' {
        $expectedRoot = ConvertTo-RSFullPath -Path $env:REDSALAMANDER_TEST_ROOT
        foreach ($requestedRoot in @($expectedRoot, $expectedRoot.Replace('\', '/'))) {
            $externalRoot = Get-RSToolingPesterSandboxRoot `
                -RepoRoot $repoRoot `
                -PrimaryTestRoot $requestedRoot
            Assert-RSEqual `
                -Actual $externalRoot `
                -Expected $expectedRoot `
                -Message 'Pester and native suites must share canonical X:\RedSalamander.Perf.'
        }
    }

    It 'removes only the exact auxiliary tooling Pester run directory' {
        $testRoot = $env:REDSALAMANDER_TEST_ROOT
        $runId = 'pester-exact-removal-proof'
        $runRoot = Join-Path (Join-Path $testRoot 'runs') $runId
        $neighbor = Join-Path (Join-Path $testRoot 'runs') 'manual-neighbor'
        try {
            New-Item -ItemType Directory -Path $runRoot -Force | Out-Null
            New-Item -ItemType Directory -Path $neighbor -Force | Out-Null
            Set-Content -LiteralPath (Join-Path $runRoot 'fixture.txt') -Value 'fixture'

            Remove-RSTestSandboxExactRunDirectory `
                -TestRoot $testRoot `
                -RunId $runId

            Assert-RSEqual `
                -Actual (Test-Path -LiteralPath $runRoot) `
                -Expected $false `
                -Message 'The exact auxiliary Pester run should be removed after its disk audit.'
            Assert-RSEqual `
                -Actual (Test-Path -LiteralPath $neighbor) `
                -Expected $true `
                -Message 'Exact-run cleanup must preserve neighboring TestSandbox state.'
        } finally {
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $runId
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId 'manual-neighbor'
        }
    }

    It 'keeps the cleanup command inside one exact selected-root run' {
        $cleanupScript = Join-Path $repoRoot 'Tools\Clean-TestSandbox.ps1'
        $testRoot = $env:REDSALAMANDER_TEST_ROOT
        $suffix = [guid]::NewGuid().ToString('N')
        $runId = "cleanup-command-$PID-$suffix"
        $neighborRunId = "cleanup-neighbor-$PID-$suffix"
        $runRoot = Join-Path (Join-Path $testRoot 'runs') $runId
        $neighborRunRoot = Join-Path (Join-Path $testRoot 'runs') $neighborRunId
        try {
            New-Item -ItemType Directory -Path $runRoot -Force | Out-Null
            New-Item -ItemType Directory -Path $neighborRunRoot -Force | Out-Null
            Set-Content -LiteralPath (Join-Path $runRoot 'fixture.txt') -Value 'target'
            Set-Content -LiteralPath (Join-Path $neighborRunRoot 'fixture.txt') -Value 'neighbor'

            $dryRun = @(& $cleanupScript -RunId $runId -TestRoot $testRoot)
            Assert-RSEqual -Actual $dryRun.Count -Expected 1 -Message 'Dry run should report one exact run.'
            Assert-RSEqual -Actual $dryRun[0].Status -Expected 'Planned' -Message 'Dry run should not remove its target.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath $runRoot) -Expected $true -Message 'Dry run must preserve its target.'

            $cleanupResult = @(& $cleanupScript `
                    -Apply `
                    -Confirm:$false `
                    -RunId $runId `
                    -TestRoot $testRoot `
                    -WarningAction SilentlyContinue)

            Assert-RSEqual -Actual $cleanupResult.Count -Expected 1 -Message 'Apply should report one exact run.'
            Assert-RSEqual -Actual $cleanupResult[0].Status -Expected 'Removed' -Message 'Apply should remove its exact target.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath $runRoot) -Expected $false -Message 'Exact target should be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath $neighborRunRoot) -Expected $true -Message 'Neighboring runs must be preserved.'
        } finally {
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $runId
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $neighborRunId
        }
    }

    It 'audits TestSandbox disk state for stale runs and unexpected children' {
        $testRoot = $env:REDSALAMANDER_TEST_ROOT
        $fixtureSuffix = [guid]::NewGuid().ToString('N')
        $runId = 'audit-current-' + $fixtureSuffix
        $staleRunId = 'audit-stale-' + $fixtureSuffix
        $rogueChild = Join-Path $testRoot ('audit-rogue-' + $fixtureSuffix)
        $preExistingRunIds = @()
        $runsRoot = Join-Path $testRoot 'runs'
        if (Test-Path -LiteralPath $runsRoot) {
            $preExistingRunIds = @(Get-ChildItem -LiteralPath $runsRoot -Directory -Force | ForEach-Object Name)
        }
        try {
            New-Item -ItemType Directory -Path (Join-Path (Join-Path $testRoot 'runs') $runId) -Force | Out-Null

            $cleanAudit = Get-RSTestSandboxDiskAudit `
                -TestRoot $testRoot `
                -RunId $runId `
                -AllowedRunIds $preExistingRunIds

            Assert-RSEqual -Actual $cleanAudit.is_clean -Expected ($cleanAudit.issue_count -eq 0) -Message 'Overall cleanliness must agree with the issue count.'
            Assert-RSEqual -Actual @($cleanAudit.issues | Where-Object { $_.path -like "*$fixtureSuffix*" }).Count -Expected 0 -Message 'The current fixture run must be allowed even when unrelated root entries exist.'
            Assert-RSEqual -Actual $cleanAudit.schema -Expected 'red-salamander.test-sandbox-disk-audit.v1' -Message 'Disk audit schema should be versioned.'

            New-Item -ItemType Directory -Path (Join-Path $runsRoot $staleRunId) -Force | Out-Null
            New-Item -ItemType Directory -Path $rogueChild -Force | Out-Null

            $dirtyAudit = Get-RSTestSandboxDiskAudit `
                -TestRoot $testRoot `
                -RunId $runId `
                -AllowedRunIds $preExistingRunIds

            Assert-RSEqual -Actual $dirtyAudit.is_clean -Expected $false -Message 'Stale run and legacy roots should make the disk audit dirty.'
            foreach ($category in @(
                    'unexpected-test-run-dir',
                    'unexpected-test-root-child'
                )) {
                Assert-RSEqual `
                    -Actual (@($dirtyAudit.issues | Where-Object { $_.category -eq $category -and $_.path -like "*$fixtureSuffix*" }) | Measure-Object).Count `
                    -Expected 1 `
                    -Message "Disk audit should report $category."
            }
            Assert-RSEqual `
                -Actual (@($dirtyAudit.issues | Where-Object { $_.path -like "*$runId*" }) | Measure-Object).Count `
                -Expected 0 `
                -Message 'Current run directory should be allowed by the disk audit.'
        } finally {
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $runId
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $staleRunId
            Remove-Item -LiteralPath $rogueChild -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'sweeps stale TestSandbox run directories whose owner process is dead' {
        $testRoot = $env:REDSALAMANDER_TEST_ROOT
        $fixtureSuffix = [guid]::NewGuid().ToString('N')
        $runsRoot = Join-Path $testRoot 'runs'
        $currentRunId = '20260706T120000Z-4000-' + $fixtureSuffix
        $deadRunId = '20260706T110000Z-1234-' + $fixtureSuffix
        $liveRunId = '20260706T111000Z-5678-' + $fixtureSuffix
        $allowedRunId = '20260706T112000Z-9012-' + $fixtureSuffix
        $deadFallbackRunId = 'viewer-pe-2468-' + [Convert]::ToUInt32($fixtureSuffix.Substring(0,8),16).ToString()
        $liveFallbackRunId = 'redconfigure-1357-' + [Convert]::ToUInt32($fixtureSuffix.Substring(0,8),16).ToString()
        $reusedPidFallbackRunId = 'viewer-sqlite-5678-' + [Convert]::ToUInt32($fixtureSuffix.Substring(0,8),16).ToString()
        $manualRunId = 'manual-' + $fixtureSuffix
        $allowedRunIds = @($allowedRunId, $env:REDSALAMANDER_TEST_RUN_ID) |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
        $neighborRunId = '20260706T100000Z-2468-' + [guid]::NewGuid().ToString('N')
        try {
            New-Item -ItemType Directory -Path (Join-Path $runsRoot $neighborRunId) -Force | Out-Null
            foreach ($runId in @($currentRunId, $deadRunId, $liveRunId, $allowedRunId, $deadFallbackRunId, $liveFallbackRunId, $reusedPidFallbackRunId, $manualRunId)) {
                New-Item -ItemType Directory -Path (Join-Path $runsRoot $runId) -Force | Out-Null
            }
            Set-Content -LiteralPath (Join-Path (Join-Path $runsRoot $deadRunId) 'artifact.txt') -Value 'stale' -Encoding UTF8
            (Get-Item -LiteralPath (Join-Path $runsRoot $reusedPidFallbackRunId)).CreationTimeUtc = (Get-Date).ToUniversalTime().AddDays(-2)
            $liveProcessStartTimesUtc = @{
                1357 = (Get-Date).ToUniversalTime().AddHours(-1)
                5678 = (Get-Date).ToUniversalTime().AddDays(-1)
            }

            $targets = @(Resolve-RSTestSandboxStaleRunTargets `
                    -TestRoot $testRoot `
                    -RunId $currentRunId `
                    -AllowedRunIds $allowedRunIds `
                    -LiveProcessIds @(1357, 4000, 5678, 9012) `
                    -LiveProcessStartTimesUtc $liveProcessStartTimesUtc)

            # Other dead-owner run directories may exist under the shared root (for example the finished
            # harness processes of the run hosting this test); assert on the fixture entries only.
            $fixtureRunIds = @($currentRunId, $deadRunId, $liveRunId, $allowedRunId, $deadFallbackRunId, $liveFallbackRunId, $reusedPidFallbackRunId, $manualRunId)
            $fixtureTargets = @($targets | Where-Object { $fixtureRunIds -contains $_.RunId })
            Assert-RSEqual -Actual @($fixtureTargets).Count -Expected 3 -Message 'Dead-owner and PID-reused runner/harness-fallback sibling run dirs should be selected.'
            Assert-RSEqual -Actual @($targets | Where-Object { $_.RunId -eq $deadRunId }).Count -Expected 1 -Message 'The dead runner-owned process run should be selected for cleanup.'
            Assert-RSEqual -Actual @($targets | Where-Object { $_.RunId -eq $deadFallbackRunId }).Count -Expected 1 -Message 'The dead direct-harness fallback run should be selected for cleanup.'
            Assert-RSEqual -Actual @($targets | Where-Object { $_.RunId -eq $reusedPidFallbackRunId }).Count -Expected 1 -Message 'An older fallback run must not be protected by an unrelated process that reused its PID.'
            Assert-RSEqual -Actual ($targets | Where-Object { $_.RunId -eq $deadRunId } | Select-Object -First 1).ProcessId -Expected 1234 -Message 'The runner-id parser should expose the owning PID.'
            Assert-RSEqual -Actual ($targets | Where-Object { $_.RunId -eq $deadFallbackRunId } | Select-Object -First 1).ProcessId -Expected 2468 -Message 'The fallback-id parser should expose the owning PID.'
            Assert-RSEqual -Actual @($fixtureTargets | Where-Object { $_.Category -ne 'stale-test-run-dir' }).Count -Expected 0 -Message 'Cleanup targets should be categorized for reporting.'

            $cleanupResults = @(Remove-RSTestSandboxStaleRunDirectories `
                    -TestRoot $testRoot `
                    -CandidateRunIds $fixtureRunIds `
                    -RunId $currentRunId `
                    -AllowedRunIds $allowedRunIds `
                    -LiveProcessIds @(1357, 4000, 5678, 9012) `
                    -LiveProcessStartTimesUtc $liveProcessStartTimesUtc)

            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $neighborRunId)) -Expected $true -Message 'An unrelated run must survive a fixture process snapshot.'
            $rejected = $false
            try { Remove-RSTestSandboxStaleRunDirectories -TestRoot $testRoot -LiveProcessIds @() | Out-Null } catch { $rejected = $true }
            Assert-RSEqual -Actual $rejected -Expected $true -Message 'Synthetic liveness without an exact cleanup scope must fail closed.'
            $fixtureCleanupResults = @($cleanupResults | Where-Object { $fixtureRunIds -contains $_.RunId })
            Assert-RSEqual -Actual @($fixtureCleanupResults).Count -Expected 3 -Message 'Dead runner, dead direct-harness, and PID-reused siblings should be removed.'
            Assert-RSEqual -Actual @($fixtureCleanupResults | Where-Object { $_.Status -ne 'Removed' }).Count -Expected 0 -Message 'Successful stale run cleanup should report Removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $deadRunId)) -Expected $false -Message 'Dead-PID stale run directory should be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $deadFallbackRunId)) -Expected $false -Message 'Dead-PID direct-harness fallback run directory should be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $reusedPidFallbackRunId)) -Expected $false -Message 'PID-reused direct-harness fallback run directory should be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $currentRunId)) -Expected $true -Message 'Current run directory must never be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $liveRunId)) -Expected $true -Message 'Live-PID sibling run directory must not be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $liveFallbackRunId)) -Expected $true -Message 'Live-PID direct-harness fallback run directory must not be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $allowedRunId)) -Expected $true -Message 'Explicitly allowed sibling run directory must not be removed.'
            Assert-RSEqual -Actual (Test-Path -LiteralPath (Join-Path $runsRoot $manualRunId)) -Expected $true -Message 'Unparseable manual run directory must not be removed by the dead-PID sweeper.'
        } finally {
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $neighborRunId
            foreach ($cleanupRunId in @($currentRunId, $deadRunId, $liveRunId, $allowedRunId, $deadFallbackRunId, $liveFallbackRunId, $reusedPidFallbackRunId, $manualRunId)) {
                Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $cleanupRunId
            }
        }
    }

    It 'audits runner-owned siblings with the same live-owner policy as stale cleanup' {
        $testRoot = $env:REDSALAMANDER_TEST_ROOT
        $runsRoot = Join-Path $testRoot 'runs'
        $currentRunId = '20260706T120000Z-4000-11111111111111111111111111111111'
        $sameOwnerRunId = '20260706T115900Z-4000-22222222222222222222222222222222'
        $otherLiveRunId = '20260706T115800Z-5678-33333333333333333333333333333333'
        $deadOwnerRunId = '20260706T115700Z-1234-44444444444444444444444444444444'
        $reusedPidRunId = '20260706T115600Z-2468-55555555555555555555555555555555'
        $manualRunId = 'audit-live-policy-manual-run'
        $fixtureRunIds = @($currentRunId, $sameOwnerRunId, $otherLiveRunId, $deadOwnerRunId, $reusedPidRunId, $manualRunId)
        $allowedRunIds = @()
        if (Test-Path -LiteralPath $runsRoot) {
            $allowedRunIds = @(Get-ChildItem -LiteralPath $runsRoot -Directory -Force | ForEach-Object Name)
        }

        try {
            foreach ($fixtureRunId in $fixtureRunIds) {
                New-Item -ItemType Directory -Path (Join-Path $runsRoot $fixtureRunId) -Force | Out-Null
            }
            (Get-Item -LiteralPath (Join-Path $runsRoot $reusedPidRunId)).CreationTimeUtc =
                (Get-Date).ToUniversalTime().AddDays(-2)
            $liveProcessStartTimesUtc = @{
                4000 = (Get-Date).ToUniversalTime().AddHours(-2)
                5678 = (Get-Date).ToUniversalTime().AddHours(-1)
                2468 = (Get-Date).ToUniversalTime().AddMinutes(-30)
            }

            $audit = Get-RSTestSandboxDiskAudit `
                -TestRoot $testRoot `
                -RunId $currentRunId `
                -AllowedRunIds $allowedRunIds `
                -LiveProcessIds @(2468, 4000, 5678) `
                -LiveProcessStartTimesUtc $liveProcessStartTimesUtc

            Assert-RSEqual -Actual $audit.is_clean -Expected $false -Message 'Dead-owner, PID-reused, and manual directories should remain visible audit issues.'
            Assert-RSEqual -Actual @($audit.issues | Where-Object { $_.category -eq 'stale-test-run-dir' }).Count -Expected 2 -Message 'Dead-owner and PID-reused runner directories should be stale audit issues.'
            Assert-RSEqual -Actual @($audit.issues | Where-Object { $_.category -eq 'unexpected-test-run-dir' }).Count -Expected 1 -Message 'The unparseable manual directory should remain an unexpected audit issue.'
            Assert-RSEqual -Actual @($audit.issues | Where-Object { $_.path -like "*$sameOwnerRunId*" }).Count -Expected 0 -Message 'A prior sequential run owned by the same live parent process should be protected.'
            Assert-RSEqual -Actual @($audit.issues | Where-Object { $_.path -like "*$otherLiveRunId*" }).Count -Expected 0 -Message 'A concurrently live sibling run should be protected.'
        } finally {
            foreach ($fixtureRunId in $fixtureRunIds) {
                Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $fixtureRunId
            }
        }
    }

    It 'does not pass self-test-only options to standalone executables or scripts' {
        $plan = Get-RSTestRunPlan `
            -Suite 'Full' `
            -RepoRoot $repoRoot `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -RedSalamanderExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -TimeoutMultiplier 3.0 `
            -FailFast `
            -CaseFilter 'OneCase'

        foreach ($entry in @($plan | Where-Object { $_.Kind -ne 'SelfTest' })) {
            $argumentText = @($entry.Arguments) -join ' '
            if ($argumentText -match 'selftest') {
                throw "$($entry.Name) should not receive self-test-only arguments, but got '$argumentText'."
            }
        }
    }

    It 'builds runner-native case-list arguments from self-test entries only' {
        $arguments = Get-RSSelfTestListArguments -SelfTestArguments @(
            '--commands-selftest',
            '--selftest-fail-fast',
            '--selftest-timeout-multiplier=3',
            '--selftest-case=cmd_preferences_'
        )

        Assert-RSSequenceEqual `
            -Actual $arguments `
            -Expected @('--selftest-list-cases', '--commands-selftest', '--selftest-case=cmd_preferences_') `
            -Message 'Case-listing arguments should keep only suite selection and case filter.'
    }

    It 'threads optional perf budget gates into native self-test entries only' {
        $budgetPath = 'C:\repo\Specs\Testing\FolderViewPerfBudgets.json5'
        $plan = Get-RSTestRunPlan `
            -Suite 'Full' `
            -RepoRoot $repoRoot `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -RedSalamanderExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -PerfBudgetPath $budgetPath `
            -RequirePerfBudgets

        foreach ($entry in @($plan | Where-Object { $_.Kind -eq 'SelfTest' })) {
            Assert-RSEqual -Actual ($entry.Arguments -contains "--selftest-perf-budget=$budgetPath") -Expected $true -Message "$($entry.Name) should receive the perf budget path."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-require-perf-budgets') -Expected $true -Message "$($entry.Name) should receive the strict perf budget flag."
        }

        foreach ($entry in @($plan | Where-Object { $_.Kind -ne 'SelfTest' })) {
            Assert-RSEqual -Actual ($entry.Arguments -contains "--selftest-perf-budget=$budgetPath") -Expected $false -Message "$($entry.Name) should not receive native self-test budget arguments."
            Assert-RSEqual -Actual ($entry.Arguments -contains '--selftest-require-perf-budgets') -Expected $false -Message "$($entry.Name) should not receive native self-test budget arguments."
        }
    }

    It 'classifies pass-on-rerun standalone failures as blocking flaky results' {
        $result = @{
            Name = 'DxUiTests.Menu'
            Kind = 'Executable'
            ExitCode = 1
            Passed = 0
            Failed = 1
            Skipped = 0
            Failures = @(
                [pscustomobject]@{ name = 'DxUiTests.Menu'; status = 'failed'; reason = 'Process exited with code 1.'; durationMs = 10 }
            )
        }

        $classified = Add-RSTestResultClassification `
            -Result $result `
            -RetryResults @(
                [pscustomobject]@{ name = 'DxUiTests.Menu'; mode = 'entry'; exit_code = 0; passed = $true }
            )

        Assert-RSEqual -Actual $classified.Classification -Expected 'FLAKY' -Message 'Standalone pass-on-rerun should be classified as flaky.'
        Assert-RSEqual -Actual $classified.ExitCode -Expected 1 -Message 'Flaky classifications must remain blocking.'
        Assert-RSEqual -Actual @($classified.RetryAttempts).Count -Expected 1 -Message 'Classification should preserve retry evidence.'
        Assert-RSEqual -Actual $classified.RetryAttempts[0].mode -Expected 'entry' -Message 'Standalone retry evidence should identify entry-level reruns.'
    }

    It 'classifies fail-again failures as blocking regressions' {
        $result = @{
            Name = 'ViewerPETests'
            Kind = 'Executable'
            ExitCode = 1
            Passed = 0
            Failed = 1
            Skipped = 0
            Failures = @(
                [pscustomobject]@{ name = 'ViewerPETests'; status = 'failed'; reason = 'Process exited with code 1.'; durationMs = 10 }
            )
        }

        $classified = Add-RSTestResultClassification `
            -Result $result `
            -RetryResults @(
                [pscustomobject]@{ name = 'ViewerPETests'; mode = 'entry'; exit_code = 1; passed = $false }
            )

        Assert-RSEqual -Actual $classified.Classification -Expected 'REGRESSION' -Message 'Fail-again retry evidence should be classified as regression.'
        Assert-RSEqual -Actual $classified.ExitCode -Expected 1 -Message 'Regression classifications must remain blocking.'
    }

    It 'routes broad self-test isolated-pass evidence to blocking isolation suspect instead of flaky' {
        $result = @{
            Name = 'Commands'
            Kind = 'SelfTest'
            ExitCode = 1
            Passed = 787
            Failed = 1
            Skipped = 0
            Failures = @(
                [pscustomobject]@{ name = 'cmd_focus_sensitive_case'; status = 'failed'; reason = 'focus mismatch'; durationMs = 10 }
            )
        }

        $classified = Add-RSTestResultClassification `
            -Result $result `
            -RetryResults @(
                [pscustomobject]@{ name = 'cmd_focus_sensitive_case'; mode = 'failed-case'; exit_code = 0; passed = $true }
            )

        Assert-RSEqual -Actual $classified.Classification -Expected 'ISOLATION_SUSPECT' -Message 'Broad self-test isolated-pass evidence needs shuffle triage, not a flaky label.'
        Assert-RSEqual -Actual $classified.ExitCode -Expected 1 -Message 'Isolation suspects must remain blocking.'
    }

    It 'classifies isolated-pass self-test failures as blocking flaky only after shuffle triage passes' {
        $result = @{
            Name = 'Commands'
            Kind = 'SelfTest'
            ExitCode = 1
            Passed = 787
            Failed = 1
            Skipped = 0
            Failures = @(
                [pscustomobject]@{ name = 'cmd_focus_sensitive_case'; status = 'failed'; reason = 'focus mismatch'; durationMs = 10 }
            )
        }

        $classified = Add-RSTestResultClassification `
            -Result $result `
            -RetryResults @(
                [pscustomobject]@{ name = 'cmd_focus_sensitive_case'; mode = 'failed-case'; exit_code = 0; passed = $true },
                [pscustomobject]@{ name = 'Commands'; mode = 'shuffle-triage'; exit_code = 0; passed = $true; shuffle_seed = '123' },
                [pscustomobject]@{ name = 'Commands'; mode = 'shuffle-triage'; exit_code = 0; passed = $true; shuffle_seed = '456' },
                [pscustomobject]@{ name = 'Commands'; mode = 'shuffle-triage'; exit_code = 0; passed = $true; shuffle_seed = '789' }
            )

        Assert-RSEqual -Actual $classified.Classification -Expected 'FLAKY' -Message 'Pass-all-shuffle triage should label the suite as a blocking flaky repair item.'
        Assert-RSEqual -Actual ($classified.ClassificationReason -match 'shuffle triage passed') -Expected $true -Message 'Flaky classification should cite shuffle triage evidence.'
        Assert-RSEqual -Actual $classified.ExitCode -Expected 1 -Message 'Flaky classifications must remain blocking.'
    }

    It 'classifies failed shuffle triage as a blocking regression and preserves the seed in summaries' {
        $result = @{
            Name = 'Commands'
            Kind = 'SelfTest'
            ExitCode = 1
            Passed = 787
            Failed = 1
            Skipped = 0
            Failures = @(
                [pscustomobject]@{ name = 'cmd_focus_sensitive_case'; status = 'failed'; reason = 'focus mismatch'; durationMs = 10 }
            )
        }

        $classified = Add-RSTestResultClassification `
            -Result $result `
            -RetryResults @(
                [pscustomobject]@{ name = 'cmd_focus_sensitive_case'; mode = 'failed-case'; exit_code = 0; passed = $true },
                [pscustomobject]@{ name = 'Commands'; mode = 'shuffle-triage'; exit_code = 1; passed = $false; shuffle_seed = '456'; reason = 'Process exited with code 1.' }
            )

        Assert-RSEqual -Actual $classified.Classification -Expected 'REGRESSION' -Message 'Fail-any-shuffle triage should remain a blocking regression.'
        Assert-RSEqual -Actual ($classified.ClassificationReason -match 'shuffle triage reproduced') -Expected $true -Message 'Regression classification should cite shuffle triage reproduction.'

        $summaryRetry = Convert-RSTestRetryAttemptForRunSummary -RetryAttempt $classified.RetryAttempts[1]
        Assert-RSEqual -Actual $summaryRetry.shuffle_seed -Expected '456' -Message 'Run summaries should preserve the shuffle seed that reproduced the failure.'
    }

    It 'keeps focused self-test filters on shuffle triage instead of falling back to entry retry' {
        $entry = New-RSTestRunPlanEntry `
            -Id 'selftest.commands' `
            -Name 'Commands' `
            -Kind 'SelfTest' `
            -Path 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -Arguments @(
                '--commands-selftest',
                '--selftest-timeout-multiplier=2',
                '--selftest-case=cmd_alpha,cmd_beta',
                '--selftest-repeat=5',
                '--selftest-flaky-proof-case=cmd_beta'
            ) `
            -WorkingDirectory 'C:\repo' `
            -JsonName 'commands'

        $retryPlan = @(Get-RSSelfTestClassificationRetryPlan `
                -Entry $entry `
                -FailureNames @('cmd_beta') `
                -ShuffleTriageSeeds @('111', '222', '333'))

        Assert-RSEqual -Actual @($retryPlan).Count -Expected 4 -Message 'Focused self-test failures should still produce failed-case plus shuffle-triage retries.'
        Assert-RSEqual -Actual $retryPlan[0].mode -Expected 'failed-case' -Message 'First retry should isolate the failed case.'
        Assert-RSEqual -Actual ($retryPlan[0].arguments -contains '--selftest-case=cmd_beta') -Expected $true -Message 'Failed-case retry should run the exact failed case.'
        Assert-RSEqual -Actual ($retryPlan[0].arguments -contains '--selftest-case=cmd_alpha,cmd_beta') -Expected $false -Message 'Failed-case retry should replace the focused subset filter.'

        foreach ($triage in @($retryPlan | Select-Object -Skip 1)) {
            Assert-RSEqual -Actual $triage.mode -Expected 'shuffle-triage' -Message 'Subsequent retries should be shuffle triage.'
            Assert-RSEqual -Actual ($triage.arguments -contains '--selftest-case=cmd_alpha,cmd_beta') -Expected $true -Message 'Shuffle triage should preserve the original focused subset to keep runtime proof cheap.'
            Assert-RSEqual -Actual (@($triage.arguments | Where-Object { $_ -like '--selftest-repeat=*' }).Count) -Expected 0 -Message 'Shuffle triage should not inherit repeat expansion.'
            Assert-RSEqual -Actual ($triage.arguments -contains '--selftest-flaky-proof-case=cmd_beta') -Expected $true -Message 'Proof hooks should flow through retry invocations.'
        }
        Assert-RSSequenceEqual `
            -Actual @($retryPlan | Select-Object -Skip 1 | ForEach-Object { $_.shuffle_seed }) `
            -Expected @('111', '222', '333') `
            -Message 'Shuffle triage should preserve deterministic proof seeds.'
    }

    It 'accepts only reviewed unexpired quarantine entries and keeps them blocking' {
        $entries = @(
            [pscustomobject]@{
                harness = 'DxUiTests.Menu'
                name = 'DxUiTests.Menu'
                owner = 'ui-runtime-owner'
                opened = '2026-07-06'
                expires = '2026-07-20'
                issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#dxui-menu'
                root_cause_hypothesis = 'Foreground denial drops popup capture on hosted runners.'
                fix_or_replace_plan = 'Gate foreground-only assertions behind deterministic interactive-desktop probe.'
            }
        )

        $status = Get-RSTestQuarantineStatus -Entries $entries -Now ([datetime]'2026-07-10T00:00:00Z')

        Assert-RSEqual -Actual $status.IsValid -Expected $true -Message 'Reviewed quarantine metadata should validate before expiry.'
        Assert-RSEqual -Actual $status.HasBlockingEntries -Expected $true -Message 'Any active quarantine entry must keep the aggregate run red.'
        Assert-RSEqual -Actual @($status.ActiveEntries).Count -Expected 1 -Message 'Active quarantine entries should be reported.'
        Assert-RSEqual -Actual $status.ActiveEntries[0].owner -Expected 'ui-runtime-owner' -Message 'Active quarantine entry should preserve owner.'
    }

    It 'treats an absent default quarantine ledger as the canonical empty state' {
        $defaultQuarantinePath = Join-Path $repoRoot 'Tools\test-quarantine.jsonl'

        Assert-RSEqual `
            -Actual (Test-Path -LiteralPath $defaultQuarantinePath) `
            -Expected $false `
            -Message 'The repository must not retain an empty default quarantine placeholder.'

        $status = Read-RSTestQuarantineFile `
            -Path $defaultQuarantinePath `
            -Now ([datetime]'2026-07-10T00:00:00Z')

        Assert-RSEqual -Actual $status.IsValid -Expected $true -Message 'A missing default ledger should be valid.'
        Assert-RSEqual -Actual $status.HasBlockingEntries -Expected $false -Message 'A missing default ledger should not block the run.'
        Assert-RSEqual -Actual $status.TotalCount -Expected 0 -Message 'A missing default ledger should resolve to zero entries.'
        Assert-RSEqual -Actual @($status.Errors).Count -Expected 0 -Message 'A missing default ledger should not synthesize errors.'
    }

    It 'keeps malformed and active entries in an explicit quarantine ledger blocking' {
        $quarantinePath = Join-Path $TestDrive 'explicit-quarantine.jsonl'
        Set-Content -LiteralPath $quarantinePath -Value '{not valid json' -Encoding utf8

        $malformedStatus = Read-RSTestQuarantineFile `
            -Path $quarantinePath `
            -Now ([datetime]'2026-07-10T00:00:00Z')

        Assert-RSEqual -Actual $malformedStatus.IsValid -Expected $false -Message 'Malformed explicit ledger content must fail validation.'
        Assert-RSEqual -Actual $malformedStatus.HasBlockingEntries -Expected $true -Message 'Malformed explicit ledger content must block the run.'
        Assert-RSEqual -Actual (@($malformedStatus.Errors) -join "`n" -match 'not valid JSON') -Expected $true -Message 'Malformed ledger errors should identify invalid JSON.'

        [pscustomobject]@{
            harness = 'DxUiTests.Menu'
            name = 'DxUiTests.Menu'
            owner = 'ui-runtime-owner'
            opened = '2026-07-06'
            expires = '2026-07-20'
            issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#dxui-menu'
            root_cause_hypothesis = 'Foreground denial drops popup capture on hosted runners.'
            fix_or_replace_plan = 'Gate foreground-only assertions behind deterministic interactive-desktop probe.'
        } | ConvertTo-Json -Compress | Set-Content -LiteralPath $quarantinePath -Encoding utf8

        $activeStatus = Read-RSTestQuarantineFile `
            -Path $quarantinePath `
            -Now ([datetime]'2026-07-10T00:00:00Z')

        Assert-RSEqual -Actual $activeStatus.IsValid -Expected $true -Message 'A reviewed explicit ledger entry should validate before expiry.'
        Assert-RSEqual -Actual $activeStatus.HasBlockingEntries -Expected $true -Message 'A reviewed active explicit ledger entry must block the run.'
        Assert-RSEqual -Actual @($activeStatus.ActiveEntries).Count -Expected 1 -Message 'The explicit ledger entry should remain available to the repair lane.'
    }

    It 'rejects anonymous expired or malformed quarantine entries' {
        $entries = @(
            [pscustomobject]@{
                harness = 'Commands'
                name = 'cmd_focus_sensitive_case'
                owner = ''
                opened = '2026-07-01'
                expires = '2026-07-05'
                issue = ''
                root_cause_hypothesis = ''
                fix_or_replace_plan = ''
            }
        )

        $status = Get-RSTestQuarantineStatus -Entries $entries -Now ([datetime]'2026-07-10T00:00:00Z')

        Assert-RSEqual -Actual $status.IsValid -Expected $false -Message 'Anonymous or expired quarantine entries should fail validation.'
        Assert-RSEqual -Actual $status.HasBlockingEntries -Expected $true -Message 'Invalid quarantine entries should keep the aggregate run red.'
        Assert-RSEqual -Actual (@($status.Errors) -join "`n" -match 'owner') -Expected $true -Message 'Missing owner should be reported.'
        Assert-RSEqual -Actual (@($status.Errors) -join "`n" -match 'expired') -Expected $true -Message 'Expired entry should be reported.'
    }

    It 'builds quarantine repair attempts only for matching harness adapters' {
        $plan = @(
            (New-RSTestRunPlanEntry `
                    -Id 'selftest.commands' `
                    -Name 'Commands' `
                    -Kind 'SelfTest' `
                    -Path 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
                    -Arguments @('--commands-selftest', '--selftest-timeout-multiplier=2') `
                    -WorkingDirectory 'C:\repo' `
                    -JsonName 'commands' `
                    -RequiresInteractiveDesktop),
            (New-RSTestRunPlanEntry `
                    -Id 'dxui.menu' `
                    -Name 'DxUiTests.Menu' `
                    -Kind 'Executable' `
                    -Path 'C:\repo\.build\x64\Debug\DxUiTests.exe' `
                    -Arguments @('--suite=Menu') `
                    -WorkingDirectory 'C:\repo' `
                    -RequiresInteractiveDesktop)
        )
        $status = [pscustomobject]@{
            IsValid = $true
            HasBlockingEntries = $true
            ActiveEntries = @(
                [pscustomobject]@{
                    harness = 'Commands'
                    name = 'cmd_focus_sensitive_case'
                    owner = 'commands-owner'
                    opened = '2026-07-06'
                    expires = '2026-07-20'
                    issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#commands'
                    root_cause_hypothesis = 'Shared focus state leaks between in-suite cases.'
                    fix_or_replace_plan = 'Replace shared focus state with case fixture ownership.'
                },
                [pscustomobject]@{
                    harness = 'DxUiTests.Menu'
                    name = 'DxUiTests.Menu'
                    owner = 'dxui-owner'
                    opened = '2026-07-06'
                    expires = '2026-07-20'
                    issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#dxui'
                    root_cause_hypothesis = 'Foreground denial drops popup capture on hosted runners.'
                    fix_or_replace_plan = 'Gate foreground-only assertions behind deterministic interactive-desktop probe.'
                }
            )
            InvalidEntries = @()
            Errors = @()
        }

        $repairPlan = Get-RSTestQuarantineRepairPlan -QuarantineStatus $status -TestPlan $plan

        Assert-RSEqual -Actual $repairPlan.IsValid -Expected $true -Message 'Matching quarantine entries should produce a valid repair plan.'
        Assert-RSEqual -Actual @($repairPlan.Attempts).Count -Expected 2 -Message 'Both active entries should get repair attempts.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].harness -Expected 'Commands' -Message 'Self-test repair attempt should preserve harness.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].name -Expected 'cmd_focus_sensitive_case' -Message 'Self-test repair attempt should preserve case name.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].mode -Expected 'selftest-case' -Message 'Self-test repair attempt should run the single case.'
        Assert-RSEqual -Actual ($repairPlan.Attempts[0].arguments -contains '--commands-selftest') -Expected $true -Message 'Self-test repair attempt should preserve suite flag.'
        Assert-RSEqual -Actual ($repairPlan.Attempts[0].arguments -contains '--selftest-case=cmd_focus_sensitive_case') -Expected $true -Message 'Self-test repair attempt should add the quarantined case filter.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].requires_interactive_desktop -Expected $true -Message 'Self-test repair should preserve its desktop requirement.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].id -Expected 'selftest.commands' -Message 'Repair attempt should preserve stable entry ID.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].cache_policy -Expected 'ExactArtifact' -Message 'Repair attempt should preserve cache policy.'
        Assert-RSSequenceEqual -Actual @($repairPlan.Attempts[0].artifact_read_ids) -Expected @('artifact.redsalamander-runtime') `
            -Message 'Repair attempt should preserve artifact reads.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].coverage_contract.suite -Expected 'selftest.commands' `
            -Message 'Repair attempt should preserve coverage policy.'
        Assert-RSEqual -Actual ($repairPlan.Attempts[0].resource_classes -contains 'interactive-desktop') -Expected $true `
            -Message 'Repair attempt should preserve resource classes.'
        Assert-RSEqual -Actual $repairPlan.Attempts[0].owner -Expected 'commands-owner' -Message 'Repair attempt should preserve owner metadata.'
        Assert-RSEqual -Actual $repairPlan.Attempts[1].harness -Expected 'DxUiTests.Menu' -Message 'Standalone repair attempt should preserve harness.'
        Assert-RSEqual -Actual $repairPlan.Attempts[1].mode -Expected 'entry' -Message 'Standalone repair attempt should rerun the whole entry.'
        Assert-RSEqual -Actual ($repairPlan.Attempts[1].arguments -contains '--suite=Menu') -Expected $true -Message 'Standalone repair attempt should preserve entry arguments.'
        Assert-RSEqual -Actual $repairPlan.Attempts[1].requires_interactive_desktop -Expected $true -Message 'Standalone repair should preserve its desktop requirement.'
    }

    It 'rejects quarantine entries that do not match a runnable harness adapter' {
        $plan = @(
            (New-RSTestRunPlanEntry `
                    -Id 'selftest.commands' `
                    -Name 'Commands' `
                    -Kind 'SelfTest' `
                    -Path 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
                    -Arguments @('--commands-selftest') `
                    -WorkingDirectory 'C:\repo' `
                    -JsonName 'commands')
        )
        $status = [pscustomobject]@{
            IsValid = $true
            HasBlockingEntries = $true
            ActiveEntries = @(
                [pscustomobject]@{
                    harness = 'MissingHarness'
                    name = 'missing_case'
                    owner = 'owner'
                    opened = '2026-07-06'
                    expires = '2026-07-20'
                    issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#missing'
                    root_cause_hypothesis = 'Unknown.'
                    fix_or_replace_plan = 'Fix the quarantine entry.'
                }
            )
            InvalidEntries = @()
            Errors = @()
        }

        $repairPlan = Get-RSTestQuarantineRepairPlan -QuarantineStatus $status -TestPlan $plan

        Assert-RSEqual -Actual $repairPlan.IsValid -Expected $false -Message 'Unknown harness quarantine entries should invalidate the repair plan.'
        Assert-RSEqual -Actual @($repairPlan.Attempts).Count -Expected 0 -Message 'Unknown harness entries should not produce attempts.'
        Assert-RSEqual -Actual @($repairPlan.InvalidEntries).Count -Expected 1 -Message 'Unknown harness entries should be reported as invalid.'
        Assert-RSEqual -Actual (@($repairPlan.Errors) -join "`n" -match 'no matching case') -Expected $true -Message 'Unknown harness errors should explain the missing adapter.'
    }

    It 'rejects self-test quarantine entries whose case name is absent from the adapter case list' {
        $plan = @(
            (New-RSTestRunPlanEntry `
                    -Id 'selftest.commands' `
                    -Name 'Commands' `
                    -Kind 'SelfTest' `
                    -Path 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
                    -Arguments @('--commands-selftest') `
                    -WorkingDirectory 'C:\repo' `
                    -JsonName 'commands')
        )
        $status = [pscustomobject]@{
            IsValid = $true
            HasBlockingEntries = $true
            ActiveEntries = @(
                [pscustomobject]@{
                    harness = 'Commands'
                    name = 'missing_case'
                    owner = 'owner'
                    opened = '2026-07-06'
                    expires = '2026-07-20'
                    issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#missing'
                    root_cause_hypothesis = 'Unknown.'
                    fix_or_replace_plan = 'Fix the quarantine entry.'
                }
            )
            InvalidEntries = @()
            Errors = @()
        }

        $repairPlan = Get-RSTestQuarantineRepairPlan `
            -QuarantineStatus $status `
            -TestPlan $plan `
            -HarnessCaseMap @{ Commands = @('known_case') }

        Assert-RSEqual -Actual $repairPlan.IsValid -Expected $false -Message 'Unknown self-test case names should invalidate the repair plan.'
        Assert-RSEqual -Actual @($repairPlan.Attempts).Count -Expected 0 -Message 'Unknown self-test cases should not produce attempts.'
        Assert-RSEqual -Actual @($repairPlan.InvalidEntries).Count -Expected 1 -Message 'Unknown self-test cases should be reported as invalid.'
        Assert-RSEqual -Actual (@($repairPlan.Errors) -join "`n" -match 'missing_case') -Expected $true -Message 'Unknown self-test case errors should name the missing case.'
    }

    It 'detects self-test result coverage drift from runner-listed names' {
        $valid = Test-RSSelfTestResultCoverage `
            -ExpectedCaseNames @('alpha', 'beta') `
            -ActualCases @(
                [pscustomobject]@{ name = 'alpha'; status = 'passed' },
                [pscustomobject]@{ name = 'beta'; status = 'skipped' }
            )

        Assert-RSEqual -Actual $valid.IsValid -Expected $true -Message 'Matching expected and actual names should validate.'

        $invalid = Test-RSSelfTestResultCoverage `
            -ExpectedCaseNames @('alpha', 'beta', 'beta') `
            -ActualCases @(
                [pscustomobject]@{ name = 'alpha'; status = 'passed' },
                [pscustomobject]@{ name = 'gamma'; status = 'passed' },
                [pscustomobject]@{ name = 'gamma'; status = 'skipped' }
            )

        Assert-RSEqual -Actual $invalid.IsValid -Expected $false -Message 'Duplicate, missing, and extra names should fail validation.'
        Assert-RSSequenceEqual -Actual $invalid.DuplicateExpected -Expected @('beta') -Message 'Expected duplicates should be reported.'
        Assert-RSSequenceEqual -Actual $invalid.DuplicateActual -Expected @('gamma') -Message 'Actual duplicates should be reported.'
        Assert-RSSequenceEqual -Actual $invalid.Missing -Expected @('beta') -Message 'Missing expected names should be reported.'
        Assert-RSSequenceEqual -Actual $invalid.Extra -Expected @('gamma') -Message 'Extra actual names should be reported.'

        $repeated = Test-RSSelfTestResultCoverage `
            -ExpectedCaseNames @('alpha', 'beta') `
            -ExpectedRepeatCount 2 `
            -ActualCases @(
                [pscustomobject]@{ name = 'alpha'; status = 'passed'; repeat_index = 1 },
                [pscustomobject]@{ name = 'beta'; status = 'passed'; repeat_index = 1 },
                [pscustomobject]@{ name = 'alpha'; status = 'passed'; repeat_index = 2 },
                [pscustomobject]@{ name = 'beta'; status = 'passed'; repeat_index = 2 }
            )

        Assert-RSEqual -Actual $repeated.IsValid -Expected $true -Message 'Repeated self-test results should validate when every expected case has the requested repeat count.'
        Assert-RSSequenceEqual -Actual $repeated.DuplicateActual -Expected @() -Message 'Expected repeats should not be reported as duplicate drift.'

        $emptyFiltered = Test-RSSelfTestResultCoverage `
            -ExpectedCaseNames @() `
            -ActualCases @() `
            -RequireExpectedCases

        Assert-RSEqual -Actual $emptyFiltered.IsValid -Expected $false -Message 'Filtered runs with no runner-listed cases should not validate.'
        Assert-RSEqual -Actual $emptyFiltered.NoExpectedCases -Expected $true -Message 'Zero expected cases should be reported explicitly.'
    }

    It 'builds an aggregate runner artifact that preserves every suite summary' {
        $summary = New-RSTestRunSummary `
            -Suite 'All' `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -ExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -ArtifactRoot 'C:\RedSalamander.Perf\runs\20260706T120000Z-42-abcdef\artifacts\selftest\last_run' `
            -RunStartedUtc ([datetime]'2026-05-05T17:00:00Z') `
            -RunEndedUtc ([datetime]'2026-05-05T17:00:30Z') `
            -DurationMs 30000 `
            -ExitCode 1 `
            -TimeoutMultiplier 2.0 `
            -CaseFilter 'Phase7_' `
            -TestRoot 'C:\RedSalamander.Perf' `
            -RunId '20260706T120000Z-42-abcdef' `
            -QuarantineStatus ([pscustomobject]@{
                IsValid = $true
                HasBlockingEntries = $true
                ActiveEntries = @([pscustomobject]@{ harness = 'DxUiTests.Menu'; name = 'DxUiTests.Menu'; owner = 'ui-runtime-owner'; expires = '2026-07-20' })
                InvalidEntries = @()
                Errors = @()
            }) `
            -QuarantineRepairAttempts @(
                [pscustomobject]@{
                    harness = 'Commands'
                    name = 'cmd_beta'
                    mode = 'selftest-case'
                    owner = 'ui-runtime-owner'
                    expires = '2026-07-20'
                    exit_code = 1
                    passed = $false
                    duration_ms = 44
                    reason = 'Repair lane reproduced the quarantined failure.'
                }
            ) `
            -TestSandboxAudit ([pscustomobject]@{
                schema = 'red-salamander.test-sandbox-disk-audit.v1'
                is_clean = $false
                issue_count = 1
                test_root = 'C:\RedSalamander.Perf'
                run_id = '20260706T120000Z-42-abcdef'
                allowed_run_ids = @('20260706T120000Z-42-abcdef')
                issues = @([pscustomobject]@{
                        category = 'unexpected-test-run-dir'
                        path = 'C:\RedSalamander.Perf\runs\stale-run'
                        reason = 'Only the current runner-owned run directory should remain during post-run audit.'
                    })
            }) `
            -Results @(
                @{
                    Name = 'CompareDirectories'
                    Kind = 'SelfTest'
                    ExitCode = 0
                    WallMs = 100
                    Passed = 2
                    Failed = 0
                    Skipped = 1
                    Classification = 'PASSED'
                    RetryAttempts = @()
                    OutputLogPath = 'C:\RedSalamander.Perf\runs\20260706T120000Z-42-abcdef\artifacts\logs\CompareDirectories.output.log'
                    Cases = @(
                        [pscustomobject]@{ name = 'compare_alpha'; status = 'passed'; durationMs = 10 },
                        [pscustomobject]@{ name = 'compare_remote'; status = 'skipped'; reason = 'missing credentials'; durationMs = 0 }
                    )
                    Failures = @()
                },
                @{
                    Name = 'Commands'
                    Kind = 'SelfTest'
                    ExitCode = 1
                    WallMs = 200
                    Passed = 1
                    Failed = 1
                    Skipped = 0
                    Classification = 'FLAKY'
                    RetryAttempts = @(
                        [pscustomobject]@{ name = 'cmd_beta'; mode = 'failed-case'; exit_code = 0; passed = $true }
                    )
                    Cases = @(
                        [pscustomobject]@{ name = 'cmd_alpha'; status = 'passed'; durationMs = 20 },
                        [pscustomobject]@{ name = 'cmd_beta'; status = 'failed'; reason = 'state mismatch'; durationMs = 30 }
                    )
                    Failures = @(
                        [pscustomobject]@{ name = 'cmd_beta'; status = 'failed'; reason = 'state mismatch'; durationMs = 30 }
                    )
                }
            )

        Assert-RSEqual -Actual $summary.schema -Expected 'red-salamander.run-all-tests.v1' -Message 'Aggregate artifact schema should be versioned.'
        Assert-RSEqual -Actual $summary.test_root -Expected 'C:\RedSalamander.Perf' -Message 'Aggregate artifact should record the canonical test root.'
        Assert-RSEqual -Actual $summary.run_id -Expected '20260706T120000Z-42-abcdef' -Message 'Aggregate artifact should record the per-run sandbox id.'
        Assert-RSEqual -Actual $summary.classifications.flaky -Expected 1 -Message 'Aggregate artifact should count flaky classifications.'
        Assert-RSEqual -Actual $summary.classifications.regression -Expected 0 -Message 'Aggregate artifact should count regression classifications.'
        Assert-RSEqual -Actual $summary.quarantine.active_count -Expected 1 -Message 'Aggregate artifact should count active quarantine entries.'
        Assert-RSEqual -Actual $summary.quarantine.has_blocking_entries -Expected $true -Message 'Aggregate artifact should preserve quarantine blocking status.'
        Assert-RSEqual -Actual $summary.quarantine.repair_attempt_count -Expected 1 -Message 'Aggregate artifact should count quarantine repair attempts.'
        Assert-RSEqual -Actual $summary.quarantine.repair_attempts[0].name -Expected 'cmd_beta' -Message 'Aggregate artifact should preserve repair attempt case name.'
        Assert-RSEqual -Actual $summary.quarantine.repair_attempts[0].passed -Expected $false -Message 'Aggregate artifact should preserve repair attempt result.'
        Assert-RSEqual -Actual $summary.test_sandbox_audit.issue_count -Expected 1 -Message 'Aggregate artifact should preserve TestSandbox disk-audit issue count.'
        Assert-RSEqual -Actual $summary.test_sandbox_audit.issues[0].category -Expected 'unexpected-test-run-dir' -Message 'Aggregate artifact should preserve TestSandbox disk-audit issues.'
        Assert-RSEqual -Actual $summary.total -Expected 5 -Message 'Aggregate artifact should total all suite cases.'
        Assert-RSEqual -Actual $summary.failed -Expected 1 -Message 'Aggregate artifact should count failures.'
        Assert-RSEqual -Actual @($summary.suites).Count -Expected 2 -Message 'Aggregate artifact should preserve both suites.'
        Assert-RSEqual -Actual $summary.suites[0].output_log_path -Expected 'C:\RedSalamander.Perf\runs\20260706T120000Z-42-abcdef\artifacts\logs\CompareDirectories.output.log' -Message 'Aggregate artifact should preserve suite output logs.'
        Assert-RSEqual -Actual $summary.suites[1].classification -Expected 'FLAKY' -Message 'Aggregate artifact should preserve suite classification.'
        Assert-RSEqual -Actual @($summary.suites[1].retry_attempts).Count -Expected 1 -Message 'Aggregate artifact should preserve retry evidence.'
        Assert-RSEqual -Actual @($summary.suites[0].cases).Count -Expected 2 -Message 'Aggregate artifact should preserve Compare cases.'
        Assert-RSEqual -Actual $summary.suites[1].failures[0].reason -Expected 'state mismatch' -Message 'Aggregate artifact should preserve failure reasons.'
    }

    It 'builds per-case history JSONL and a slow-case dashboard from aggregate summaries' {
        $summary = New-RSTestRunSummary `
            -Suite 'CI' `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -ExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -ArtifactRoot 'C:\RedSalamander.Perf\runs\run-1\artifacts\selftest\last_run' `
            -RunStartedUtc ([datetime]'2026-07-06T10:00:00Z') `
            -RunEndedUtc ([datetime]'2026-07-06T10:05:00Z') `
            -DurationMs 300000 `
            -ExitCode 1 `
            -TimeoutMultiplier 2.0 `
            -TestRoot 'C:\RedSalamander.Perf' `
            -RunId 'run-1' `
            -Results @(
                [pscustomobject]@{
                    Name = 'Commands'
                    Kind = 'SelfTest'
                    ExitCode = 1
                    WallMs = 1200
                    Passed = 1
                    Failed = 1
                    Skipped = 0
                    Classification = 'REGRESSION'
                    ClassificationReason = 'Shuffle triage reproduced a failure.'
                    ShuffleSeed = '456'
                    Cases = @(
                        [pscustomobject]@{ name = 'cmd_alpha'; status = 'passed'; reason = ''; durationMs = 25; repeat_index = 1 },
                        [pscustomobject]@{ name = 'cmd_beta'; status = 'failed'; reason = 'focus mismatch'; durationMs = 400; repeat_index = 1 }
                    )
                    RetryAttempts = @(
                        [pscustomobject]@{ name = 'Commands'; mode = 'shuffle-triage'; exit_code = 1; passed = $false; duration_ms = 900; shuffle_seed = '789'; reason = 'reproduced' }
                    )
                    Failures = @(
                        [pscustomobject]@{ name = 'cmd_beta'; status = 'failed'; reason = 'focus mismatch'; durationMs = 400 }
                    )
                }
            )

        $rows = @(Convert-RSTestRunSummaryToCaseHistoryRows -Summary $summary)
        Assert-RSEqual -Actual @($rows).Count -Expected 3 -Message 'History should include case rows and retry rows.'
        Assert-RSEqual -Actual $rows[1].harness -Expected 'Commands' -Message 'History row should preserve harness.'
        Assert-RSEqual -Actual $rows[1].case -Expected 'cmd_beta' -Message 'History row should preserve case name.'
        Assert-RSEqual -Actual $rows[1].duration_ms -Expected 400 -Message 'History row should preserve case duration.'
        Assert-RSEqual -Actual $rows[1].classification -Expected 'REGRESSION' -Message 'History row should preserve suite classification.'
        Assert-RSEqual -Actual $rows[1].seed -Expected '456' -Message 'History row should preserve suite shuffle seed.'
        Assert-RSEqual -Actual $rows[1].attempt -Expected 1 -Message 'History row should preserve repeat attempt.'
        Assert-RSEqual -Actual $rows[2].source -Expected 'retry' -Message 'Retry evidence should be distinguishable from case rows.'
        Assert-RSEqual -Actual $rows[2].seed -Expected '789' -Message 'Retry history should preserve the reproducing shuffle seed.'
        Assert-RSEqual -Actual $rows[2].reason -Expected 'reproduced' -Message 'Retry history should preserve the retry reason.'

        $jsonl = Convert-RSTestCaseHistoryRowsToJsonl -Rows $rows
        ($jsonl -split "`n")[0] | ConvertFrom-Json | ForEach-Object {
            Assert-RSEqual -Actual $_.schema -Expected 'red-salamander.case-history.v1' -Message 'JSONL rows should carry a schema.'
        }

        $dashboard = Convert-RSTestCaseHistoryRowsToDashboardMarkdown -Rows $rows -Summary $summary -TopCount 2
        Assert-RSEqual -Actual ($dashboard -match 'cmd_beta') -Expected $true -Message 'Dashboard should include the slow failing case.'
        Assert-RSEqual -Actual ($dashboard -match 'REGRESSION') -Expected $true -Message 'Dashboard should include classifications.'
        Assert-RSEqual -Actual ($dashboard -match '789') -Expected $true -Message 'Dashboard should include retry shuffle seeds.'
        Assert-RSEqual -Actual ($dashboard -match 'reproduced') -Expected $true -Message 'Dashboard should include retry reasons.'
    }

    It 'formats a GitHub step summary with blocking classification and quarantine repair evidence' {
        $summary = New-RSTestRunSummary `
            -Suite 'CI' `
            -Platform 'x64' `
            -Configuration 'Debug' `
            -ExePath 'C:\repo\.build\x64\Debug\RedSalamander.exe' `
            -ArtifactRoot 'C:\RedSalamander.Perf\runs\20260706T120000Z-42-abcdef\artifacts\selftest\last_run' `
            -RunStartedUtc ([datetime]'2026-07-06T12:00:00Z') `
            -RunEndedUtc ([datetime]'2026-07-06T12:02:00Z') `
            -DurationMs 120000 `
            -ExitCode 1 `
            -TimeoutMultiplier 2.0 `
            -TestRoot 'C:\RedSalamander.Perf' `
            -RunId '20260706T120000Z-42-abcdef' `
            -QuarantineStatus ([pscustomobject]@{
                IsValid = $true
                HasBlockingEntries = $true
                ActiveEntries = @(
                    [pscustomobject]@{
                        harness = 'Commands'
                        name = 'cmd_beta'
                        owner = 'ui-runtime-owner'
                        expires = '2026-07-20'
                        issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#commands'
                    }
                )
                InvalidEntries = @()
                Errors = @()
            }) `
            -QuarantineRepairAttempts @(
                [pscustomobject]@{
                    harness = 'Commands'
                    name = 'cmd_beta'
                    mode = 'selftest-case'
                    owner = 'ui-runtime-owner'
                    expires = '2026-07-20'
                    issue = 'Specs/Plans/WIP/Operation_TestSuiteStabilization_FlakeConvergence_2026-07-04.md#commands'
                    exit_code = 1
                    passed = $false
                    duration_ms = 44
                    reason = 'Repair lane reproduced the quarantined failure.'
                }
            ) `
            -Results @(
                @{
                    Name = 'Commands'
                    Kind = 'SelfTest'
                    ExitCode = 1
                    WallMs = 200
                    Passed = 1
                    Failed = 1
                    Skipped = 0
                    Classification = 'FLAKY'
                    ClassificationReason = 'Initial attempt failed, but retry evidence passed; this remains blocking.'
                    RetryAttempts = @(
                        [pscustomobject]@{ name = 'cmd_beta'; mode = 'failed-case'; exit_code = 0; passed = $true }
                    )
                    Cases = @()
                    Failures = @(
                        [pscustomobject]@{ name = 'cmd_beta'; status = 'failed'; reason = 'state mismatch'; durationMs = 30 }
                    )
                }
            )

        $markdown = Convert-RSTestRunSummaryToGitHubStepSummary -Summary $summary

        $markdown | Should Match 'RedSalamander Test Summary'
        $markdown | Should Match 'FLAKY'
        $markdown | Should Match 'flaky=1'
        $markdown | Should Match 'ui-runtime-owner'
        $markdown | Should Match '2026-07-20'
        $markdown | Should Match 'cmd_beta'
        $markdown | Should Match 'REPAIR FAIL'
        $markdown | Should Match 'Repair lane reproduced'
    }
}

Describe 'Commands family runtime membership' -Tag RequiresBuildToolchain {
    BeforeAll {
        Import-Module $helperModule -Force -ErrorAction Stop
    }

    It 'partitions the broad native inventory into an exact non-overlapping family union' {
        $platform = $env:RS_VALIDATION_PLATFORM
        $configuration = $env:RS_VALIDATION_CONFIGURATION
        if ($platform -notin @('x64', 'ARM64') -or $configuration -notin @('Debug', 'Release', 'ASan Debug')) {
            throw 'Commands inventory requires an explicit supported validation profile.'
        }
        $exe = Join-Path $repoRoot ('.build\{0}\{1}\RedSalamander.exe' -f $platform, $configuration)
        Test-Path -LiteralPath $exe -PathType Leaf | Should Be $true
        function Get-RSNativeCommandsInventory {
            param([string[]]$Argument)
            $start = [Diagnostics.ProcessStartInfo]::new()
            $start.FileName = $exe
            $start.WorkingDirectory = $repoRoot
            $start.UseShellExecute = $false
            $start.RedirectStandardOutput = $true
            $start.RedirectStandardError = $true
            $start.CreateNoWindow = $true
            foreach ($value in $Argument) { [void]$start.ArgumentList.Add($value) }
            $process = [Diagnostics.Process]::new()
            $process.StartInfo = $start
            try {
                $null = ($process.Start() | Should Be $true)
                $stdoutTask = $process.StandardOutput.ReadToEndAsync()
                $stderrTask = $process.StandardError.ReadToEndAsync()
                $process.WaitForExit()
                $stderr = $stderrTask.GetAwaiter().GetResult()
                $null = ($process.ExitCode | Should Be 0)
                $null = ([string]::IsNullOrWhiteSpace($stderr) | Should Be $true)
                return ($stdoutTask.GetAwaiter().GetResult() | ConvertFrom-Json)
            } finally {
                $process.Dispose()
            }
        }
        $broad = Get-RSNativeCommandsInventory -Argument @('--commands-selftest', '--selftest-list-cases')
        $broadNames = @($broad.suites[0].cases | ForEach-Object { [string]$_.name })
        $familyNames = @()
        foreach ($family in @(Get-RSCommandsSelfTestFamilies)) {
            $inventory = Get-RSNativeCommandsInventory -Argument @('--commands-selftest', "--selftest-family=$($family.name)", '--selftest-list-cases')
            @($inventory.suites).Count | Should Be 1
            @($inventory.suites[0].cases).Count | Should BeGreaterThan 0
            $familyNames += @($inventory.suites[0].cases | ForEach-Object { [string]$_.name })
        }
        @($familyNames | Sort-Object -Unique).Count | Should Be $familyNames.Count
        Assert-RSSequenceEqual -Actual @($familyNames | Sort-Object) -Expected @($broadNames | Sort-Object) `
            -Message 'Commands family union must exactly equal broad native membership.'
    }

}

Describe 'Administrative sandbox cleanup live-owner protection' {
    Import-Module $helperModule -Force

    It 'refuses Apply for live runner and harness owners and returns a failed status' {
        $testRoot = Get-RSTestSandboxRoot -RepoRoot $repoRoot
        $cleanupScript = Join-Path $repoRoot 'Tools/Clean-TestSandbox.ps1'
        $runIds = @(
            ('20261019T000000Z-{0}-{1}' -f $PID, [guid]::NewGuid().ToString('N')),
            ('cleanup-live-{0}-{1}' -f $PID, [DateTime]::UtcNow.Ticks)
        )
        try {
            foreach ($runId in $runIds) {
                $runRoot = Assert-RSTestSandboxContainedPath -TestRoot $testRoot -Path (Join-Path (Join-Path $testRoot 'runs') $runId) -RequireDescendant
                [void][IO.Directory]::CreateDirectory($runRoot)
                [IO.File]::WriteAllText((Join-Path $runRoot 'evidence.txt'), 'keep live evidence')
                $result = @(& $cleanupScript -RunId $runId -TestRoot $testRoot -Apply -Confirm:$false -WarningAction SilentlyContinue)
                $result.Count | Should Be 1
                $result[0].Status | Should Be 'Failed'
                $result[0].Error | Should Match 'live owner'
                $LASTEXITCODE | Should Be 1
                [IO.File]::ReadAllText((Join-Path $runRoot 'evidence.txt')) | Should Be 'keep live evidence'
            }
        } finally {
            foreach ($runId in $runIds) { Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $runId }
        }
    }

    It 'keeps WhatIf non-destructive for an explicitly selected manual run' {
        $testRoot = Get-RSTestSandboxRoot -RepoRoot $repoRoot
        $runId = 'cleanup-whatif-' + [guid]::NewGuid().ToString('N')
        $runRoot = Assert-RSTestSandboxContainedPath -TestRoot $testRoot -Path (Join-Path (Join-Path $testRoot 'runs') $runId) -RequireDescendant
        try {
            [void][IO.Directory]::CreateDirectory($runRoot)
            [IO.File]::WriteAllText((Join-Path $runRoot 'evidence.txt'), 'keep preview evidence')
            $result = @(& (Join-Path $repoRoot 'Tools/Clean-TestSandbox.ps1') -RunId $runId -TestRoot $testRoot -Apply -WhatIf)
            $result[0].Status | Should Be 'Skipped'
            [IO.File]::ReadAllText((Join-Path $runRoot 'evidence.txt')) | Should Be 'keep preview evidence'
        } finally {
            Remove-RSTestSandboxExactRunDirectory -TestRoot $testRoot -RunId $runId
        }
    }
}

Describe 'Hosted filtered diagnostic evidence' {
    BeforeAll {
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/HostedDiagnosticEvidence.psm1') -Force
    }
    BeforeEach {
        $selection = Get-RSHostedDiagnosticSelection -Scope FileOpsVolumes
        $runId = '20261103T000000Z-1234-0123456789abcdef0123456789abcdef'
        $start = [DateTimeOffset]'2026-11-03T00:00:00Z'; $end = $start.AddMinutes(1)
        $expectedExe = 'Z:\synthetic\RedSalamander.exe'
        $summary = @{ executable=$expectedExe; run_started_utc='2026-11-03T00:00:01Z'; run_ended_utc='2026-11-03T00:00:02Z'; schema='red-salamander.run-all-tests.v1'; run_id=$runId; suite='FileOps'; case_filter=$selection.case; platform='ARM64'; configuration='Release'; exit_code=2; passed=3; failed=0; skipped=0; total=3;
            quarantine=@{ is_valid=$true; has_blocking_entries=$false; active_count=0; active_entries=@(); invalid_count=0; invalid_entries=@(); errors=@() } }
        $native = @{ suite='FileOperations'; passed=3; failed=0; skipped=0; cases=@(
            @{name='Setup';status='passed'}, @{name=$selection.case;status='passed'}, @{name='Cleanup_RestorePluginConfig';status='passed'}) }
        $invoke = { Test-RSHostedDiagnosticOutcome -ExitCode 2 -RunId $runId -Selection $selection -Summary $summary -Native $native -Platform ARM64 -Configuration Release -ReceiptVerified $true -ExpectedExePath $expectedExe -InvocationStartedUtc $start -InvocationEndedUtc $end }
    }
    It 'maps only the three reviewed exact diagnostic cases' {
        (Get-RSHostedDiagnosticSelection CommandsHandoff).case | Should Be 'cmd_pane_selection_select_next_keeps_navigation_shell_stable'
        $selection.case | Should Be 'R4A19_DiscoveryIndependentVolumes'
        (Get-RSHostedDiagnosticSelection ViewerSpaceCapture).case | Should Be 'cmd_viewer_space_explorer_analyst_exact_nested_detail'
        { Get-RSHostedDiagnosticSelection -Scope Other } | Should Throw 'does not belong to the set'
    }
    It 'binds the paired scope to an immutable manual dispatch' {
        $candidate = 'a' * 40; $baseline = 'b' * 40
        $event = @{inputs=@{scope='R0ePaired'; configuration='Release'; baseline_ref=$baseline}} | ConvertTo-Json -Compress
        $actual = Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson $event -CandidateHead $candidate
        $actual.baseline | Should Be $baseline
        $actual.candidate | Should Be $candidate
        { Get-RSHostedPairedDispatch -EventName push -EventJson $event -CandidateHead $candidate } | Should Throw 'manual dispatch'
        { Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson '{invalid' -CandidateHead $candidate } | Should Throw 'invalid JSON'
        { Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson '{}' -CandidateHead $candidate } | Should Throw 'exact scope'
        $eventBad = @{inputs=@{scope='R0ePaired'; configuration='Release'; baseline_ref='main'}} | ConvertTo-Json -Compress
        { Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson $eventBad -CandidateHead $candidate } | Should Throw 'exact scope'
        $eventBad = @{inputs=@{scope='R0ePaired'; configuration='Release'; baseline_ref=('0' * 40)}} | ConvertTo-Json -Compress
        { Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson $eventBad -CandidateHead $candidate } | Should Throw 'exact scope'
        $eventBad = @{inputs=@{scope='CommandsHandoff'; configuration='Release'; baseline_ref=$baseline}} | ConvertTo-Json -Compress
        { Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson $eventBad -CandidateHead $candidate } | Should Throw 'exact scope'
        $eventBad = @{inputs=@{scope='R0ePaired'; configuration='Debug'; baseline_ref=$baseline}} | ConvertTo-Json -Compress
        { Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson $eventBad -CandidateHead $candidate } | Should Throw 'exact scope'
        { Get-RSHostedPairedDispatch -EventName workflow_dispatch -EventJson $event -CandidateHead ('0' * 40) } | Should Throw 'candidate SHA'
    }
    It 'rejects diagnostic scope outside Qualification before loading an engine' {
        { & (Join-Path $repoRoot 'Tools/Invoke-ProjectCi.ps1') -Phase Static -EngineRoot 'missing-engine' -QualificationScope CommandsHandoff } | Should Throw 'only valid for explicit Qualification'
        { & (Join-Path $repoRoot 'Tools/Invoke-ProjectCi.ps1') -Phase Static -EngineRoot 'missing-engine' -QualificationScope R0ePaired } | Should Throw 'only valid for explicit Qualification'
        { & (Join-Path $repoRoot 'Tools/Invoke-ProjectCi.ps1') -Phase Qualification -EngineRoot 'missing-engine' -QualificationScope R0ePaired -Configuration Debug } | Should Throw 'requires Release'
    }
    It 'accepts one passing filtered case with clean companion results and quarantine' {
        (& $invoke) | Should Be $true
    }
    It 'accepts the exact Commands case without inventing FileOps setup phases' {
        $selection=Get-RSHostedDiagnosticSelection CommandsHandoff
        $summary.suite='Commands'; $summary.case_filter=$selection.case; $summary.passed=1; $summary.total=1
        $native=@{suite='Commands';passed=1;failed=0;skipped=0;cases=@(@{name=$selection.case;status='passed'})}
        (& $invoke) | Should Be $true
    }
    It 'accepts only the exact ViewerSpace Commands case for the capture scope' {
        $selection=Get-RSHostedDiagnosticSelection ViewerSpaceCapture
        $summary.suite='Commands'; $summary.case_filter=$selection.case; $summary.passed=1; $summary.total=1
        $native=@{suite='Commands';passed=1;failed=0;skipped=0;cases=@(@{name=$selection.case;status='passed'})}
        (& $invoke) | Should Be $true
        $native.cases[0].name='cmd_pane_selection_select_next_keeps_navigation_shell_stable'
        { & $invoke } | Should Throw 'exact selected native case'
    }
    It 'requires one safe runner-owned ID and rejects duplicate or traversal text' {
        (Get-RSHostedDiagnosticRunId -Output "  Run id:    $runId") | Should Be $runId
        { Get-RSHostedDiagnosticRunId -Output "Run id: ../bad" } | Should Throw 'Expected one exact runner-owned diagnostic run ID'
        { Get-RSHostedDiagnosticRunId -Output "Run id: $runId`nRun id: $runId" } | Should Throw 'Expected one exact runner-owned diagnostic run ID'
        { Read-RSHostedDiagnosticEvidence -TestRoot 'Z:\RedSalamander.Perf' -RunId '../bad' -Selection $selection } | Should Throw 'Invalid diagnostic run ID'
    }
    It 'rejects a modified selection before resolving any evidence path' {
        $selection.native='../bad'
        { Read-RSHostedDiagnosticEvidence -TestRoot 'Z:\RedSalamander.Perf' -RunId $runId -Selection $selection } | Should Throw 'Unknown hosted diagnostic selection'
    }
    It 'rejects an exit other than filtered 2 and untrusted receipt' {
        { Test-RSHostedDiagnosticOutcome -ExitCode 0 -RunId $runId -Selection $selection -Summary $summary -Native $native -Platform ARM64 -Configuration Release -ReceiptVerified $true -ExpectedExePath $expectedExe -InvocationStartedUtc $start -InvocationEndedUtc $end } | Should Throw 'Filtered runner, profile, or source receipt'
        { Test-RSHostedDiagnosticOutcome -ExitCode 2 -RunId $runId -Selection $selection -Summary $summary -Native $native -Platform ARM64 -Configuration Release -ReceiptVerified $false -ExpectedExePath $expectedExe -InvocationStartedUtc $start -InvocationEndedUtc $end } | Should Throw 'Filtered runner, profile, or source receipt'
    }
    It 'rejects wrong profile, run ID or case' {
        $summary.platform='x64'; { & $invoke } | Should Throw 'Filtered runner, profile, or source receipt'
        $summary.platform='ARM64'; $summary.run_id='other'; { & $invoke } | Should Throw 'Filtered runner, profile, or source receipt'
        $summary.run_id=$runId; $summary.case_filter='other'; { & $invoke } | Should Throw 'Filtered runner, profile, or source receipt'
    }
    It 'rejects a foreign executable and stale, malformed, or unordered invocation times' {
        $summary.executable='Z:\other\RedSalamander.exe'; { & $invoke } | Should Throw 'Diagnostic executable or invocation window'
        $summary.executable=$expectedExe; $summary.run_started_utc='2026-11-02T23:59:59Z'; { & $invoke } | Should Throw 'outside the invocation window'
        $summary.run_started_utc='not-a-time'; { & $invoke } | Should Throw 'summary time is invalid'
        $summary.run_started_utc='2026-11-03T00:00:03Z'; { & $invoke } | Should Throw 'outside the invocation window'
        $summary.run_started_utc='2026-11-03T00:00:01Z'; $summary.run_ended_utc='2026-11-03T00:01:01Z'; { & $invoke } | Should Throw 'outside the invocation window'
    }
    It 'rejects wrong native suite, missing cleanup and inconsistent counts' {
        $native.suite='Commands'; { & $invoke } | Should Throw 'Native diagnostic result is incomplete'
        $native.suite='FileOperations'; $native.cases=@(@{name='Setup';status='passed'},@{name=$selection.case;status='passed'}); $native.passed=2
        { & $invoke } | Should Throw 'Required FileOps setup or cleanup'
        $native.cases=@(@{name='Setup';status='passed'},@{name=$selection.case;status='passed'},@{name='Cleanup_RestorePluginConfig';status='passed'})
        { & $invoke } | Should Throw 'Native diagnostic cases'
    }
    It 'rejects an unrelated native case in the filtered selection' {
        $native.cases += @{name='unexpected';status='passed'}; $native.passed=4; $summary.passed=4; $summary.total=4
        { & $invoke } | Should Throw 'Unexpected native cases'
    }
    It 'rejects exit 2 with no cases, failed cases, or skipped cleanup' {
        $native.cases=@(); $native.passed=0; { & $invoke } | Should Throw 'exact selected native case'
        $native.cases=@(@{name=$selection.case;status='failed'}); $native.passed=0; $native.failed=1; { & $invoke } | Should Throw 'exact selected native case'
        $native.cases=@(@{name='Setup';status='passed'},@{name=$selection.case;status='passed'},@{name='Cleanup_RestorePluginConfig';status='skipped'}); $native.passed=2; $native.failed=0; $native.skipped=1; { & $invoke } | Should Throw 'Required FileOps setup or cleanup'
    }
    It 'rejects missing or blocking quarantine evidence' {
        $summary.quarantine=@{}; { & $invoke } | Should Throw 'quarantine state'
        $summary.quarantine=@{is_valid=$true;has_blocking_entries=$true;invalid_count=0;errors=@()}; { & $invoke } | Should Throw 'quarantine state'
    }
}

Describe 'Clean quarantine opt-in runner admission' {
    BeforeAll {
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/TestQuarantine.psm1') -Force
        $t=$null;$e=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot 'Tools/Run-AllTests.ps1'),[ref]$t,[ref]$e)
        if($e.Count){throw 'Runner parse failed'}
        $read=@($ast.FindAll({param($n) $n -is [Management.Automation.Language.AssignmentStatementAst] -and
            $n.Left.Extent.Text -ceq '$quarantineStatus' -and $n.Right.Extent.Text -ceq 'Read-RSTestQuarantineFile -Path $QuarantinePath'},$true)|Sort-Object {$_.Extent.StartOffset})[0]
        $siblings=@($read.Parent.Statements);$readIndex=[array]::IndexOf($siblings,$read)
        $guard=$siblings[$readIndex+1]
        if($guard.Extent.Text -notmatch '^if \(\$RequireCleanQuarantine\).*Assert-RSTestQuarantineClean'){throw 'Initial clean admission is not adjacent to the canonical read'}
        $script:quarantineAdmission=$read.Extent.Text+"`n"+$guard.Extent.Text
        $dispatch=@($ast.FindAll({param($n) $n -is [Management.Automation.Language.AssignmentStatementAst] -and
            $n.Left.Extent.Text -ceq '$attemptResult' -and $n.Right.Extent.Text -like 'Invoke-RSTestQuarantineRepairAttempt*'},$true))
        if($dispatch.Count -ne 1){throw 'Repair dispatch boundary is ambiguous'}
        $siblings=@($dispatch[0].Parent.Statements);$dispatchIndex=[array]::IndexOf($siblings,$dispatch[0]);$guard=$siblings[$dispatchIndex-1]
        if($guard.Extent.Text -notmatch '(?s)^if \(\$RequireCleanQuarantine\).*Assert-RSTestQuarantineClean.*-RepairPlan \$quarantineRepairPlan'){throw 'Actual repair dispatch is unguarded'}
        $script:quarantineDispatch=$guard.Extent.Text+"`n"+$dispatch[0].Extent.Text
    }
    BeforeEach {
        $fixture=New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness tools-pester -Case ('clean-quarantine-'+[guid]::NewGuid().ToString('N'))
        $QuarantinePath=Join-Path $fixture quarantine.jsonl
        $RequireCleanQuarantine=$true
        $today=[DateTime]::UtcNow.Date
        $active=@{harness='Commands';name='red_salamander_help_lists_diagnostics_options';owner='fixture';opened=$today.ToString('yyyy-MM-dd');
            expires=$today.AddDays(1).ToString('yyyy-MM-dd');issue='fixture';root_cause_hypothesis='fixture';fix_or_replace_plan='fixture'}
    }
    It 'accepts absent and empty canonical ledgers and rejects active invalid and malformed records before native admission' {
        & ([scriptblock]::Create($script:quarantineAdmission))
        ''|Set-Content -LiteralPath $QuarantinePath
        & ([scriptblock]::Create($script:quarantineAdmission))
        foreach($record in @(($active|ConvertTo-Json -Compress),'{"owner":"incomplete"}','{malformed')){
            $record|Set-Content -LiteralPath $QuarantinePath
            { & ([scriptblock]::Create($script:quarantineAdmission)) } | Should Throw 'Clean quarantine is required'
        }
        { Assert-RSTestQuarantineClean -Status @{IsValid=$true;HasBlockingEntries=$false;TotalCount=0} } | Should Throw 'Clean quarantine is required'
    }
    It 'exports and invokes clean quarantine through the actual facade in a fresh PowerShell process' {
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Build/ProcessStreaming.psm1') -ErrorAction Stop
        $emptyPath=Join-Path $fixture empty.jsonl
        ''|Set-Content -LiteralPath $emptyPath
        $active|ConvertTo-Json -Compress|Set-Content -LiteralPath (Join-Path $fixture active.jsonl)
        '{"owner":"incomplete"}'|Set-Content -LiteralPath (Join-Path $fixture invalid.jsonl)
        '{malformed'|Set-Content -LiteralPath (Join-Path $fixture malformed.jsonl)
        $probe=Join-Path $fixture facade-probe.ps1
        @'
param([string]$ModulePath,[string]$FixtureRoot)
$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
# Import only the runner's real facade: no owning-module import or inherited mocks.
$facade=Import-Module -Name $ModulePath -PassThru -ErrorAction Stop
if(-not $facade.ExportedFunctions.ContainsKey('Assert-RSTestQuarantineClean')){throw 'Facade omits clean quarantine export'}
$command=Get-Command Assert-RSTestQuarantineClean -ErrorAction Stop
if(-not $command.Parameters.ContainsKey('Status')){throw 'Facade command has no canonical Status parameter'}
$accepted=0;$refused=0
foreach($name in @('absent','empty','active','invalid','malformed')){
    $status=Read-RSTestQuarantineFile -Path (Join-Path $FixtureRoot ($name+'.jsonl'))
    if($name -in @('absent','empty')){
        Assert-RSTestQuarantineClean -Status $status
        ++$accepted
    }else{
        if(-not $status.HasBlockingEntries){throw "Canonical reader did not classify $name as blocking"}
        $rejected=$false
        try{Assert-RSTestQuarantineClean -Status $status}
        catch{
            if($_.Exception.Message -notlike 'Clean quarantine is required:*'){throw}
            $rejected=$true
        }
        if(-not $rejected){throw "Facade admitted $name quarantine"}
        ++$refused
    }
}
[IO.File]::WriteAllText((Join-Path $FixtureRoot 'facade-result.json'),
    ([ordered]@{accepted=$accepted;refused=$refused;facade=$facade.Path;command=$command.Name}|ConvertTo-Json -Compress))
'@|Set-Content -LiteralPath $probe
        $exit=Invoke-RSStreamingProcess -FilePath (Get-Process -Id $PID).Path -Arguments @(
            '-NoProfile','-NonInteractive','-File',$probe,'-ModulePath',$helperModule,'-FixtureRoot',$fixture
        ) -WorkingDirectory $repoRoot -LogPath (Join-Path $fixture child.stdout.log) -ErrorLogPath (Join-Path $fixture child.stderr.log) -TimeoutMilliseconds 30000
        $exit|Should Be 0
        $result=Get-Content -LiteralPath (Join-Path $fixture facade-result.json) -Raw|ConvertFrom-Json
        $result.accepted|Should Be 2
        $result.refused|Should Be 3
        $result.facade|Should Be $helperModule
        $result.command|Should Be 'Assert-RSTestQuarantineClean'
    }
    It 'rejects mutation after the outer preflight but before the runner reads its actual ledger' {
        Assert-RSTestQuarantineClean -Status (Read-RSTestQuarantineFile -Path $QuarantinePath)
        $active|ConvertTo-Json -Compress|Set-Content -LiteralPath $QuarantinePath
        $native=[Collections.Generic.List[string]]::new()
        $launch=[scriptblock]::Create($script:quarantineAdmission+"`n"+'$native.Add("must-not-launch")')
        { & $launch } | Should Throw 'Clean quarantine is required'
        $native.Count | Should Be 0
    }
    It 'blocks a nonempty actual repair dispatch plan and preserves default-false legacy dispatch' {
        $quarantineStatus=Read-RSTestQuarantineFile -Path $QuarantinePath
        $quarantineRepairPlan=[pscustomobject]@{IsValid=$true;HasBlockingEntries=$false;Attempts=@(@{name='seeded'});InvalidEntries=@();Errors=@()}
        $attempt=@{name='seeded'};$artifactRoot=$fixture
        $repairs=[Collections.Generic.List[string]]::new()
        function Invoke-RSTestQuarantineRepairAttempt {param($Attempt,$RepoRoot,$ArtifactRoot) $repairs.Add($Attempt.name);return @{passed=$false}}
        { & ([scriptblock]::Create($script:quarantineDispatch)) } | Should Throw 'forbids every quarantine repair dispatch'
        $repairs.Count | Should Be 0
        $RequireCleanQuarantine=$false
        & ([scriptblock]::Create($script:quarantineDispatch))
        $repairs.Count | Should Be 1
    }
}

Describe 'Hosted attribution ordinary failure proof' {
    It 'requires real archived v1 failure counts, clean teardown and no retries without weakening passing assertions' {
        # Failure observation has a narrower exact-case policy than general passing filters.
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/HostedDiagnosticEvidence.psm1') -ErrorAction Stop
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/TestSuitePlan.psm1') -ErrorAction Stop
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/TestRunPlan.Common.psm1') -ErrorAction Stop
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/ValidationFingerprint.psm1') -ErrorAction Stop
        Mock Read-RSBuildReceipt { [pscustomobject]@{
            receipt_id=('b'*64);repo_identity=('c'*64);source_snapshot_id=('a'*64)
            platform='ARM64';configuration='Debug';target='Build';tests_enabled=$true
            toolchain_identity_digest=('e'*64);vcpkg_identity_digest=('e'*64);ghostty_runtime_identity=('e'*64)
            project_graph_digest=('e'*64);runtime_dependency_digest=('e'*64);outputs=@()
        } } -ModuleName HostedDiagnosticEvidence
        Mock Get-RSBuildSourceSnapshot { [pscustomobject]@{SnapshotId=('a'*64);GitHead=('d'*40)} } -ModuleName HostedDiagnosticEvidence
        Mock Test-RSBuildReceiptForArtifactUse { $true } -ModuleName HostedDiagnosticEvidence
        Mock Assert-RSTestSandboxContainedPath { param($TestRoot,$Path,[switch]$RequireDescendant) [IO.Path]::GetFullPath($Path) } -ModuleName HostedDiagnosticEvidence
        $sandbox = Join-Path $TestDrive 'v1-proof'
        $runId = '20261113T120000Z-1234-' + ('a'*32)
        $run = Join-Path $sandbox "evidence/completed-runs/$runId"
        $last = Join-Path $run 'artifacts/selftest/last_run'
        $pre = Join-Path $run 'artifacts/selftest/previous_run'
        $records = Join-Path $sandbox "evidence/run-archive-records/$runId"
        [void][IO.Directory]::CreateDirectory($pre)
        [void][IO.Directory]::CreateDirectory((Join-Path $last 'commands'))
        [void][IO.Directory]::CreateDirectory((Join-Path $last 'perf'))
        [void][IO.Directory]::CreateDirectory((Join-Path $run 'artifacts/native-process-exits'))
        [void][IO.Directory]::CreateDirectory($records)
        $exe = [IO.Path]::GetFullPath((Join-Path $repoRoot '.build/ARM64/Debug/RedSalamander.exe'))
        $plan = New-RSValidationPlan -RepoRoot $repoRoot -RequestedSuite Commands -ValidationMode Fresh -CoverageScope filtered `
            -Entries @(Get-RSTestRunPlan -Suite Commands -RepoRoot $repoRoot -Platform ARM64 -Configuration Debug -RedSalamanderExePath $exe -CaseFilter red_salamander_help_lists_diagnostics_options -TimeoutMultiplier 2.0)
        $fixtureReceipt = & (Get-Module HostedDiagnosticEvidence) { Read-RSBuildReceipt -BuildOutputDir 'synthetic' -SchemaPath 'synthetic' }
        $row = Get-RSValidationEntryFingerprint -EntryContract $plan.entries[0] -CoveragePlanDigest $plan.coverage_plan_digest `
            -WorkspaceSnapshot @{snapshot_id=('a'*64)} -BuildReceipt $fixtureReceipt
        $fp = [ordered]@{schema='red-salamander.validation-entry-fingerprints.v1';canonicalization='rs-canonical-json-v1';
            plan_digest=$plan.plan_digest;coverage_plan_digest=$plan.coverage_plan_digest;snapshot_id=('a'*64);build_receipt_id=('b'*64);artifact_epoch=0;
            entries=@(@{id='selftest.commands';fingerprint=$row.Fingerprint;component_digest_version=$row.ComponentDigestVersion;component_digests=$row.ComponentDigests;computation_ms=0})}
        $fp.fingerprints_digest=Get-RSCanonicalJsonDigest $fp
        $fp.computation_ms=0
        $decision=[ordered]@{schema='red-salamander.validation-plan-decision.v1';canonicalization='rs-canonical-json-v1';planner_mode='shadow';
            snapshot_id=('a'*64);plan_digest=$plan.plan_digest;changed_paths=@();matched_impact_rules=@();advisory_build_action='none';
            entries=@(@{id='selftest.commands';ordinal=0;affected=$true;matched_impact_tags=@();decision='EXECUTE';reason_codes=@('FORCED');expected_fingerprint=$row.Fingerprint;origin_run_id=$null;origin_evidence_digest=$null});
            estimated_fresh_duration_ms=0;estimated_executed_duration_ms=0;estimated_avoided_duration_ms=0}
        $decision.decision_digest=Get-RSCanonicalJsonDigest $decision
        function Write-CanonicalProof($Path,$Value,$Schema) {
            Write-RSAtomicCanonicalJsonFile -LiteralPath $Path -InputObject $Value -AllowedRoot $sandbox -SchemaPath (Join-Path $repoRoot "Specs/Testing/$Schema")
        }
        Write-CanonicalProof (Join-Path $pre 'entry-fingerprints.json') $fp 'ValidationEntryFingerprints.schema.json'
        Write-CanonicalProof (Join-Path $pre 'validation-plan.json') $plan 'ValidationPlan.schema.json'
        Write-CanonicalProof (Join-Path $pre 'validation-plan-decision.json') $decision 'ValidationPlanDecision.schema.json'
        $snap=[ordered]@{schema='red-salamander.workspace-snapshot.v1';canonicalization='rs-canonical-json-v1';snapshot_id=('a'*64);repo_identity=('c'*64);git_head=('d'*40);base=('d'*40);files=@();
            acquisition_before=('a'*64);acquisition_after=('a'*64);acquisition_attempts=1;git_discovery_ms=0;content_hashing_ms=0;canonicalization_ms=0;computation_ms=0;created_utc='2026-11-13T12:00:02Z'}
        Write-CanonicalProof (Join-Path $pre 'workspace-initial.json') $snap 'WorkspaceSnapshot.schema.json'
        $snap.created_utc='2026-11-13T12:00:54.500Z'
        Write-CanonicalProof (Join-Path $last 'workspace-after-selftest.commands.json') $snap 'WorkspaceSnapshot.schema.json'
        $snap.created_utc='2026-11-13T12:00:54.800Z'
        Write-CanonicalProof (Join-Path $last 'workspace-final.json') $snap 'WorkspaceSnapshot.schema.json'
        $native=@{run_started_utc='2026-11-13T12:00:06Z';suite='Commands';timeout_scale=2.0;passed=0;failed=1;skipped=0;cases=@(@{name='red_salamander_help_lists_diagnostics_options';status='failed'})}
        $nativePath=Join-Path $last 'commands/results.json'
        $native|ConvertTo-Json -Depth 8|Set-Content -LiteralPath $nativePath
        $exitPath=Join-Path $run ('artifacts/native-process-exits/'+('f'*32)+'.json')
        @{schema='red-salamander.native-process-exit.v1';process_id=42;executable=$exe;observed_utc='2026-11-13T12:00:54Z';exit_code=1}|ConvertTo-Json|Set-Content -LiteralPath $exitPath
        $metricPath=Join-Path $last 'perf/perf_metrics.jsonl'
        '{"process":42,"timestamp":"2026-11-13T12:00:50Z"}'|Set-Content -LiteralPath $metricPath
        $summary=@{schema='red-salamander.run-all-tests.v1';run_id=$runId;suite='Commands';case_filter='red_salamander_help_lists_diagnostics_options';platform='ARM64';configuration='Debug';executable=$exe;
            run_started_utc='2026-11-13T12:00:05Z';run_ended_utc='2026-11-13T12:00:55Z';timeout_scale=2.0;exit_code=1;total=1;passed=0;failed=1;skipped=0;
            quarantine=@{is_valid=$true;has_blocking_entries=$false;active_count=0;active_entries=@();invalid_count=0;invalid_entries=@();errors=@();repair_attempt_count=0;repair_attempts=@()};
            test_sandbox_audit=@{is_clean=$false;issue_count=1};suites=@(@{suite='Commands';kind='SelfTest';classification='UNCLASSIFIED_FAILURE';exit_code=1;passed=0;failed=1;skipped=0;retry_attempts=@()})}
        $summaryPath=Join-Path $last 'run-all-tests-results.json'
        $summary|ConvertTo-Json -Depth 12|Set-Content -LiteralPath $summaryPath
        function Seal-Proof {
            $inventory=@(Get-ChildItem -LiteralPath $run -File -Recurse|Where-Object FullName -ne $summaryPath|ForEach-Object {
                @{path=[IO.Path]::GetRelativePath($run,$_.FullName);directory=$false;length=$_.Length;sha256=(Get-FileHash -LiteralPath $_.FullName).Hash}
            })
            $intent=@{schema='red-salamander.run-archive.v1';run_id=$runId;disposition='completed';source=(Join-Path $sandbox "runs/$runId");destination=$run;inventory=$inventory}
            $intentPath=Join-Path $records 'intent.json';$intent|ConvertTo-Json -Depth 12|Set-Content -LiteralPath $intentPath
            @{schema='red-salamander.run-archive-complete.v1';source=$intent.source;destination=$run;intent_sha256=(Get-FileHash $intentPath).Hash}|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $records 'complete.json')
        }

        $readFailure = {
            param([double]$ExpectedTimeout=2.0)
            & (Get-Module HostedDiagnosticEvidence) {
                param($Sandbox,$Root,$Id,$ExpectedTimeout)
                Read-RSHostedFilteredCaseRun -ExitCode 1 -Output "Run id: $Id" -TestRoot $Sandbox -RepoRoot $Root -Suite Commands -CaseFilter red_salamander_help_lists_diagnostics_options -Platform ARM64 -Configuration Debug -TimeoutMultiplier $ExpectedTimeout -InvocationStartedUtc ([DateTimeOffset]'2026-11-13T12:00:00Z') -InvocationEndedUtc ([DateTimeOffset]'2026-11-13T12:01:00Z') -AllowRecordedFailure
            } $sandbox $repoRoot $runId $ExpectedTimeout
        }
        Seal-Proof
        (& $readFailure).ChangeVerdict | Should Be 'FAILED'
        (& $readFailure).Failed | Should Be 1
        { & $readFailure 1.0 } | Should Throw 'trusted invocation'
        { & $readFailure 3.0 } | Should Throw 'trusted invocation'
        { Assert-RSHostedFilteredCaseRun -ExitCode 1 -Output "Run id: $runId" -TestRoot $sandbox -RepoRoot $repoRoot -Suite Commands -CaseFilter red_salamander_help_lists_diagnostics_options -Platform ARM64 -Configuration Debug -InvocationStartedUtc ([DateTimeOffset]'2026-11-13T12:00:00Z') -InvocationEndedUtc ([DateTimeOffset]'2026-11-13T12:01:00Z') } | Should Throw 'failed with exit code 1'
        $summary.quarantine.repair_attempt_count=1
        $summary|ConvertTo-Json -Depth 12|Set-Content -LiteralPath $summaryPath
        { & $readFailure } | Should Throw 'repair attempts'
        $summary.quarantine.repair_attempt_count=0
        $summary.suites[0].retry_attempts=@(@{mode='retry'})
        $summary|ConvertTo-Json -Depth 12|Set-Content -LiteralPath $summaryPath
        { & $readFailure } | Should Throw 'without retries'
        $summary.suites[0].retry_attempts=@()
        $summary|ConvertTo-Json -Depth 12|Set-Content -LiteralPath $summaryPath
        $exitText=[IO.File]::ReadAllText($exitPath)
        [IO.File]::WriteAllText($exitPath,$exitText.Replace('"exit_code": 1','"exit_code": 0'));Seal-Proof
        { & $readFailure } | Should Throw 'exit code'
        [IO.File]::WriteAllText($exitPath,$exitText)
        $finalPath=Join-Path $last 'workspace-final.json'
        $finalText=[IO.File]::ReadAllText($finalPath)
        Remove-Item -LiteralPath $finalPath;Seal-Proof
        { & $readFailure } | Should Throw 'does not match its inventory'
        [IO.File]::WriteAllText($finalPath,$finalText);Seal-Proof
        $native.cases[0].name='other_case'
        $native|ConvertTo-Json -Depth 8|Set-Content -LiteralPath $nativePath;Seal-Proof
        { & $readFailure } | Should Throw 'unexpected'
    }
}

Describe 'Hosted Commands UI attribution campaign' {
    BeforeEach {
        $script:attributionModule = Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/HostedDiagnosticEvidence.psm1') -Force -PassThru
        $script:attributionDirectory = New-RSTestSandboxScratchDirectory -RepoRoot $repoRoot -Harness tools-pester -Case ('attribution-' + [guid]::NewGuid().ToString('N'))
        $script:attributionState = @{calls=[Collections.Generic.List[string]]::new();identityCalls=0;changeAt=0;
            unsafeAt=0;failureAt=0;duplicate=$false;noRepairs=$true;exit=2;quarantineCalls=0;quarantineChangeAt=0;quarantineErrorAt=0;
            proofs=[Collections.Generic.List[object]]::new()}
        & $script:attributionModule {
            param($State)
            $script:attributionFake = $State
            function script:Get-RSHostedAttributionBuildIdentity {
                ++$script:attributionFake.identityCalls
                $value = if ($script:attributionFake.identityCalls -eq $script:attributionFake.changeAt) { 'changed' } else { 'stable' }
                return @{snapshot_id=$value;build_receipt_id='receipt';receipt_sha256='hash'}
            }
            function script:Get-RSHostedAttributionQuarantineIdentity {
                ++$script:attributionFake.quarantineCalls
                if($script:attributionFake.quarantineCalls -eq $script:attributionFake.quarantineErrorAt){throw 'seeded active or invalid quarantine'}
                return $(if($script:attributionFake.quarantineCalls -eq $script:attributionFake.quarantineChangeAt){'changed'}else{'absent'})
            }
            function script:Assert-RSHostedFilteredCaseRun {
                param($ExitCode,$Output,$TestRoot,$RepoRoot,$Suite,$CaseFilter,$Platform,$Configuration,$InvocationStartedUtc,$InvocationEndedUtc,$TimeoutMultiplier)
                $script:attributionFake.proofs.Add(@{kind='passing';timeout=$TimeoutMultiplier})
                if ($script:attributionFake.calls.Count -eq $script:attributionFake.unsafeAt) { throw 'unsafe normal-teardown proof' }
                return [pscustomobject]@{RunId=(Get-RSHostedDiagnosticRunId $Output);ChangeVerdict='PASSED';RepositoryVerdict='NOT_EVALUATED';
                    Passed=1;Failed=0;Skipped=0;SummarySchema='red-salamander.run-all-tests.v1';NativeCaseCount=1;
                    HasNoRepairAttempts=$script:attributionFake.noRepairs;ArchiveIntentSha256=('a'*64)}
            }
            function script:Read-RSHostedFilteredCaseRun {
                param($ExitCode,$Output,$TestRoot,$RepoRoot,$Suite,$CaseFilter,$Platform,$Configuration,$InvocationStartedUtc,$InvocationEndedUtc,$TimeoutMultiplier,[switch]$AllowRecordedFailure)
                $script:attributionFake.proofs.Add(@{kind='failure';timeout=$TimeoutMultiplier})
                if (-not $AllowRecordedFailure -or $ExitCode -ne 1) { throw 'unexpected failure-reader boundary' }
                return [pscustomobject]@{RunId=(Get-RSHostedDiagnosticRunId $Output);ChangeVerdict='FAILED';RepositoryVerdict='NOT_EVALUATED';
                    Passed=0;Failed=1;Skipped=0;ArchiveIntentSha256=('b'*64)}
            }
        } $script:attributionState
        $script:attributionRunner = {
            param($CaseFilter)
            $script:attributionState.calls.Add($CaseFilter)
            $ordinal = if ($script:attributionState.duplicate) { 1 } else { $script:attributionState.calls.Count }
            $id = '20261114T000000Z-' + $ordinal + '-' + ('a'*32)
            $exit = if ($script:attributionState.calls.Count -eq $script:attributionState.failureAt) { 1 } else { $script:attributionState.exit }
            return [pscustomobject]@{stdout="Run id: $id";stderr="independent stderr $ordinal";exitCode=$exit}
        }
        $script:invokeAttribution = {
            $arguments=@{RepoRoot=$repoRoot;TestRoot=$env:REDSALAMANDER_TEST_ROOT;Platform='ARM64';Configuration='Release';
                TimeoutMultiplier=2.0;EvidenceRunId=$env:REDSALAMANDER_TEST_RUN_ID;EvidenceDirectory=$script:attributionDirectory;RunCase=$script:attributionRunner}
            & $script:attributionModule {param($Arguments) Invoke-RSHostedCommandsUiAttributionCore @Arguments} $arguments
        }
    }
    AfterEach {
        # Restore the real proof functions for subsequent describes; no desktop or native child ran.
        Import-Module (Join-Path $repoRoot 'Tools/Modules/Testing/HostedDiagnosticEvidence.psm1') -Force
    }
    It 'runs the observer prerequisite then three ordered UI observations with independent proof and streams' {
        $index = & $script:invokeAttribution
        ($script:attributionState.calls -join ',') | Should Be 'red_salamander_help_lists_diagnostics_options,cmd_preferences_dialog_keyboard_reset_live_dx_interaction,cmd_pane_fileops_popup_throughput_disclosure,cmd_app_menuBar_persistent_view_to_plugins_hover_switches_popup'
        $script:attributionState.identityCalls | Should Be 9
        @($index.entries|Where-Object status -ne passed).Count | Should Be 0
        @($index.entries.run_id|Select-Object -Unique).Count | Should Be 4
        $index.repository_verdict | Should Be 'NOT_EVALUATED'
        $script:attributionState.proofs.Count | Should Be 4
        @($script:attributionState.proofs|Where-Object {$_.kind -ne 'passing' -or $_.timeout -ne 2.0}).Count | Should Be 0
        foreach ($ordinal in 1..4) {
            $caseRoot = Join-Path $script:attributionDirectory "case-$ordinal"
            (Get-Content -LiteralPath (Join-Path $caseRoot 'runner.stderr.log') -Raw) | Should Be "independent stderr $ordinal"
            Test-Path -LiteralPath (Join-Path $caseRoot 'coverage.json') | Should Be $true
        }
    }
    It 'retains an ordinary proven case failure and continues once without converting the job to passing' {
        $script:attributionState.failureAt=1
        { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
        $index=Get-Content (Join-Path $script:attributionDirectory 'commands-ui-attribution.json') -Raw|ConvertFrom-Json
        ($index.entries.status -join ',') | Should Be 'failed,passed,passed,passed'
        $script:attributionState.calls.Count | Should Be 4
        $index.status | Should Be 'failed'
        ($script:attributionState.proofs.kind -join ',') | Should Be 'failure,passing,passing,passing'
        @($script:attributionState.proofs|Where-Object timeout -ne 2.0).Count | Should Be 0
    }
    It 'stops after unsafe teardown proof and explicitly leaves later selections unexecuted' {
        $script:attributionState.unsafeAt=2
        { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
        $index=Get-Content (Join-Path $script:attributionDirectory 'commands-ui-attribution.json') -Raw|ConvertFrom-Json
        ($index.entries.status -join ',') | Should Be 'passed,unsafe-or-invalid,unexecuted,unexecuted'
        $script:attributionState.calls.Count | Should Be 2
    }
    It 'refuses changed receipt identity before another launch and after the current child' {
        foreach ($changeAt in @(2,3,4)) {
            $script:attributionDirectory=Join-Path $script:attributionDirectory "change-$changeAt"
            $script:attributionState.changeAt=$changeAt;$script:attributionState.identityCalls=0;$script:attributionState.calls.Clear()
            { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
            $script:attributionState.calls.Count | Should Be $(if($changeAt -eq 2){0}else{1})
        }
    }
    It 'rejects duplicate child run IDs without a replacement run' {
        $script:attributionState.duplicate=$true
        { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
        $script:attributionState.calls.Count | Should Be 2
    }
    It 'refuses active or invalid quarantine before a first or later launch without losing the prior failure' {
        foreach($errorAt in @(1,3)){
            $script:attributionDirectory=Join-Path $script:attributionDirectory "quarantine-$errorAt"
            $script:attributionState.quarantineErrorAt=$errorAt;$script:attributionState.quarantineCalls=0
            $script:attributionState.calls.Clear();$script:attributionState.failureAt=1
            { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
            $script:attributionState.calls.Count | Should Be $(if($errorAt -eq 1){0}else{1})
            $index=Get-Content (Join-Path $script:attributionDirectory 'commands-ui-attribution.json') -Raw|ConvertFrom-Json
            if($errorAt -eq 3){($index.entries.status -join ',') | Should Be 'failed,unsafe-or-invalid,unexecuted,unexecuted'}
        }
    }
    It 'stops before another selection when the clean canonical quarantine identity changed' {
        $script:attributionState.quarantineChangeAt=3
        { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
        $script:attributionState.calls.Count | Should Be 1
        $index=Get-Content (Join-Path $script:attributionDirectory 'commands-ui-attribution.json') -Raw|ConvertFrom-Json
        ($index.entries.status -join ',') | Should Be 'passed,unsafe-or-invalid,unexecuted,unexecuted'
    }
    It 'rejects repair evidence and prevents a repeated campaign from overwriting its index' {
        $script:attributionState.noRepairs=$false
        { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
        $script:attributionState.calls.Count | Should Be 1
        { & $script:invokeAttribution } | Should Throw 'already exists'
        $script:attributionState.calls.Count | Should Be 1
    }
    It 'rejects an unexpected child exit without retrying it' {
        $script:attributionState.exit=0
        { & $script:invokeAttribution } | Should Throw 'failed or left unexecuted'
        $script:attributionState.calls.Count | Should Be 1
    }
    It 'resolves the index through real canonical archival rather than a stale live scratch path' {
        & $script:attributionModule {
            function script:Invoke-RSHostedCommandsUiAttributionCore {
                param($RepoRoot,$TestRoot,$Platform,$Configuration,$TimeoutMultiplier,$EvidenceRunId,$EvidenceDirectory,$RunCase)
                $index=[pscustomobject]@{status='passed';repository_verdict='NOT_EVALUATED';evidence_run_id=$EvidenceRunId;
                    timeout=$TimeoutMultiplier;evidence_member='scratch/UnifiedCI/CommandsUiAttribution/commands-ui-attribution.json'}
                $index|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $EvidenceDirectory 'commands-ui-attribution.json') -Encoding utf8
                return $index
            }
        }
        $index=Invoke-RSHostedCommandsUiAttribution -RepoRoot $repoRoot -TestRoot $env:REDSALAMANDER_TEST_ROOT `
            -Platform ARM64 -Configuration Release -TimeoutMultiplier 2.0 -RunCase {throw 'The archival fixture must not launch a child'}
        $index.timeout | Should Be 2.0
        $live=Join-Path $env:REDSALAMANDER_TEST_ROOT "runs/$($index.evidence_run_id)"
        $final=Join-Path $env:REDSALAMANDER_TEST_ROOT "evidence/completed-runs/$($index.evidence_run_id)"
        Test-Path -LiteralPath $live | Should Be $false
        Test-Path -LiteralPath (Join-Path $final $index.evidence_member) | Should Be $true
        (Get-Content -LiteralPath (Join-Path $final $index.evidence_member) -Raw|ConvertFrom-Json).evidence_run_id | Should Be $index.evidence_run_id
        Test-Path -LiteralPath (Join-Path $env:REDSALAMANDER_TEST_ROOT "evidence/run-archive-records/$($index.evidence_run_id)/complete.json") | Should Be $true
    }
}
