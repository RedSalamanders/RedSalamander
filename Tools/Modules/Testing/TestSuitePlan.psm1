Set-StrictMode -Version Latest

Import-Module (Join-Path $PSScriptRoot 'TestRunPlan.Common.psm1') -Force -Scope Local
Import-Module (Join-Path $PSScriptRoot 'TestInvocation.psm1') -Force -Scope Local

function Get-RSCommandsSelfTestFamilies {
    [CmdletBinding()]
    param()

    return @(
        [pscustomobject][ordered]@{ name = 'settings'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp' }
        [pscustomobject][ordered]@{ name = 'theme-overlay'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.ThemeOverlay.cpp' }
        [pscustomobject][ordered]@{ name = 'batch-rename'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.BatchRename.cpp' }
        [pscustomobject][ordered]@{ name = 'plugin-config'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.PluginConfig.cpp' }
        [pscustomobject][ordered]@{ name = 'connections'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.Connections.cpp' }
        [pscustomobject][ordered]@{ name = 'preferences'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.Preferences.cpp' }
        [pscustomobject][ordered]@{ name = 'search'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.Search.cpp' }
        [pscustomobject][ordered]@{ name = 'shell-commands'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.ShellCommands.cpp' }
        [pscustomobject][ordered]@{ name = 'shortcuts'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.Shortcuts.cpp' }
        [pscustomobject][ordered]@{ name = 'compare-options'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.CompareOptions.cpp' }
        [pscustomobject][ordered]@{ name = 'file-operations'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.FileOps.cpp' }
        [pscustomobject][ordered]@{ name = 'navigation'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.Navigation.cpp' }
        [pscustomobject][ordered]@{ name = 'dialogs'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.Dialogs.cpp' }
        [pscustomobject][ordered]@{ name = 'view-commands'; source = 'RedSalamander/SelfTest/Commands/Commands.Tests.ViewCommands.cpp' }
    )
}

function Get-RSDxUiTestSuites {
    [CmdletBinding()]
    param()

    return @(
        [pscustomobject][ordered]@{ Name = 'Grid'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Theme'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Control'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Menu'; AllowsActivation = $true; RequiresInteractiveDesktop = $true }
        [pscustomobject][ordered]@{ Name = 'NewControls'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'TextField'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'NativeTextInput'; AllowsActivation = $true; RequiresInteractiveDesktop = $true }
        [pscustomobject][ordered]@{ Name = 'ComboBox'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'WindowHost'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Tree'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'MultilineText'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'ReadOnly'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Tooltip'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Rendering'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Animation'; AllowsActivation = $false; RequiresInteractiveDesktop = $false }
        [pscustomobject][ordered]@{ Name = 'Accessibility'; AllowsActivation = $false; RequiresInteractiveDesktop = $true }
    )
}

function Get-RSViewerTestGroups {
    [CmdletBinding()]
    param()

    return @(
        [pscustomobject][ordered]@{ Id = 'viewer-pe.noninteractive'; Name = 'ViewerPETests.Noninteractive'; Executable = 'ViewerPETests.exe'; Group = 'noninteractive'; Interactive = $false }
        [pscustomobject][ordered]@{ Id = 'viewer-pe.interactive'; Name = 'ViewerPETests.Interactive'; Executable = 'ViewerPETests.exe'; Group = 'interactive'; Interactive = $true }
        [pscustomobject][ordered]@{ Id = 'viewer-sqlite.noninteractive'; Name = 'ViewerSqliteTests.Noninteractive'; Executable = 'ViewerSqliteTests.exe'; Group = 'noninteractive'; Interactive = $false }
        [pscustomobject][ordered]@{ Id = 'viewer-sqlite.interactive'; Name = 'ViewerSqliteTests.Interactive'; Executable = 'ViewerSqliteTests.exe'; Group = 'interactive'; Interactive = $true }
    )
}

function Get-RSTestRunPlan {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('All', 'Compare', 'Commands', 'FileOps', 'PR', 'CI', 'Full')]
        [string]$Suite,

        [Parameter(Mandatory = $true)]
        [string]$RepoRoot,

        [Parameter(Mandatory = $true)]
        [ValidateSet('x64', 'ARM64')]
        [string]$Platform,

        [Parameter(Mandatory = $true)]
        [string]$Configuration,

        [Parameter(Mandatory = $true)]
        [string]$RedSalamanderExePath,

        [double]$TimeoutMultiplier = 1.0,

        [switch]$FailFast,

        [string]$CaseFilter = '',

        [string]$CommandsFamily = '',

        [uint32]$RepeatCount = 1,

        [string]$ShuffleSeed = '',

        [string]$PerfBudgetPath = '',

        [switch]$RequirePerfBudgets,

        [string]$SelfTestFlakyProofCase = '',

        [string]$SelfTestOrderProofCase = ''
    )

    if (-not [string]::IsNullOrWhiteSpace($CommandsFamily)) {
        $knownFamilies = @(Get-RSCommandsSelfTestFamilies | ForEach-Object { $_.name })
        if ($Suite -ne 'Commands' -or $CommandsFamily -notin $knownFamilies) {
            throw "-CommandsFamily requires -Suite Commands and one of: $($knownFamilies -join ', ')."
        }
    }

    $buildOutputDir = Join-Path $RepoRoot (".build\{0}\{1}" -f $Platform, $Configuration)
    $plan = @()

    $selfTests = @()
    switch ($Suite) {
        'All' {
            $selfTests += @{ Id = 'selftest.compare-directories'; Name = 'CompareDirectories'; Flag = '--compare-selftest'; JsonName = 'compare' }
            $selfTests += @{ Id = 'selftest.commands'; Name = 'Commands'; Flag = '--commands-selftest'; JsonName = 'commands' }
            $selfTests += @{ Id = 'selftest.file-operations'; Name = 'FileOperations'; Flag = '--fileops-selftest'; JsonName = 'fileops' }
        }
        { $_ -in @('CI', 'Full') } {
            $selfTests += @{ Id = 'selftest.compare-directories'; Name = 'CompareDirectories'; Flag = '--compare-selftest'; JsonName = 'compare' }
            $selfTests += @{ Id = 'selftest.commands'; Name = 'Commands'; Flag = '--commands-selftest'; JsonName = 'commands' }
            $selfTests += @{ Id = 'selftest.file-operations'; Name = 'FileOperations'; Flag = '--fileops-selftest'; JsonName = 'fileops' }
        }
        'Compare' {
            $selfTests += @{ Id = 'selftest.compare-directories'; Name = 'CompareDirectories'; Flag = '--compare-selftest'; JsonName = 'compare' }
        }
        'Commands' {
            $selfTests += @{ Id = 'selftest.commands'; Name = 'Commands'; Flag = '--commands-selftest'; JsonName = 'commands' }
        }
        'FileOps' {
            $selfTests += @{ Id = 'selftest.file-operations'; Name = 'FileOperations'; Flag = '--fileops-selftest'; JsonName = 'fileops' }
        }
    }

    foreach ($selfTest in $selfTests) {
        # Broad FileOps selections share foreground and UIA assertions even when
        # activation is blocked. Only reviewed exact FileOps-only callback,
        # storage, progress and private-presentation witnesses omit this lease;
        # they retain no-activation and owned-window preservation assertions.
        # Keep this admission case-sensitive and closed to proof injections.
        $ownedFolderProgressCase = $Suite -eq 'FileOps' -and
            ($CaseFilter -ceq 'DiscoveryScope_LocalDirectApi' -or
             $CaseFilter -ceq 'DiscoveryScope_FolderLiveProgress' -or
             $CaseFilter -ceq 'DiscoveryScope_MultipleFoldersLiveProgress' -or
             $CaseFilter -ceq 'FileOps_ProviderCapabilityMatrix' -or
             $CaseFilter -ceq 'FileOps_RepeatedNonClipboardCopyStorage' -or
             $CaseFilter -ceq 'FileOps_RepeatedNonClipboardMoveStorage' -or
             $CaseFilter -ceq 'FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof' -or
             $CaseFilter -ceq 'R0fGraph_FakeGraphReadWriteCreateRenameRecycle' -or
             $CaseFilter -ceq 'Phase16_RemoteOneDrivePersonalInlineRename' -or
             $CaseFilter -ceq 'Phase16_RemoteSftpInlineRename' -or
             $CaseFilter -ceq 'FileOps_RepeatDecisionContracts' -or
             $CaseFilter -ceq 'FileOps_ChangeAttributesOutcomes' -or
             $CaseFilter -ceq 'FileOps_CrossVolumeMoveAclCleanup' -or
             $CaseFilter -ceq 'FileOps_CrossVolumeMoveMetadataDenied' -or
             $CaseFilter -ceq 'FileOps_CollectedCollisions' -or
             $CaseFilter -ceq 'FileOps_AlertOverlayUxAccessibility' -or
             $CaseFilter -ceq 'FileOps_ReviewRemediationContracts' -or
             $CaseFilter -ceq 'FileOps_DeferredExitRefusesNewWork' -or
             $CaseFilter -ceq 'FileOps_ClearCompletedScope' -or
             $CaseFilter -ceq 'FileOps_PopupIdleCadence' -or
             $CaseFilter -ceq 'FileOps_IdentityInterlockWaiting' -or
             $CaseFilter -ceq 'FileOps_CrossRootLocalCopy' -or
             $CaseFilter -ceq 'FileOps_SmallFileCopyCost' -or
             $CaseFilter -ceq 'FileOps_SelectionShapeLocal' -or
             $CaseFilter -ceq 'FileOps_SelectionShapeSmb' -or
             $CaseFilter -ceq 'FileOps_SmbExactRenameProvider' -or
             $CaseFilter -ceq 'FileOps_SmbCorroboratedRenameProvider' -or
             $CaseFilter -ceq 'FileOps_SmbRecycleRefusal' -or
             $CaseFilter -ceq 'FileOps_SmbMixedMove' -or
             $CaseFilter -ceq 'FileOps_SmbBridgeNestedCopy' -or
             $CaseFilter -ceq 'Delete_NasFileIdInfoUnsupportedByName' -or
             $CaseFilter -ceq 'C0_CurlCommittedMutationResponseLost' -or
             $CaseFilter -ceq 'Delete_IdentityLessPinnedTreeChangedEntry' -or
             $CaseFilter -ceq 'Delete_IdentityLessPinnedTreeArchiveWriter' -or
             $CaseFilter -ceq 'Phase7_DeleteItemsNestedRootsWake') -and
            [string]::IsNullOrEmpty($SelfTestFlakyProofCase) -and
            [string]::IsNullOrEmpty($SelfTestOrderProofCase)
        $ownedProductGallery = $Suite -eq 'Commands' -and $CaseFilter -ceq 'cmd_product_documentation_gallery' -and
            [string]::IsNullOrEmpty($SelfTestFlakyProofCase) -and [string]::IsNullOrEmpty($SelfTestOrderProofCase)
        $ownedDirectCommandsCase = $Suite -eq 'Commands' -and
            ($CaseFilter -ceq 'cmd_directory_cache_invalidation_during_enumeration_is_retained' -or
             $CaseFilter -ceq 'folderView_drop_integrity_guards' -or
             $CaseFilter -ceq 'cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation' -or
             $CaseFilter -ceq 'cmd_guarded_output_and_unpack_policy_contracts' -or
             $CaseFilter -ceq 'cmd_pane_batchRename_admission_worker_owned_cancellable' -or
             $CaseFilter -ceq 'cmd_pane_changeCase_task_payload_truth' -or
             $CaseFilter -ceq 'main_menu_information_architecture') -and
            [string]::IsNullOrEmpty($SelfTestFlakyProofCase) -and [string]::IsNullOrEmpty($SelfTestOrderProofCase)
        $ownedCommandsNoActivation = $ownedProductGallery -or $ownedDirectCommandsCase
        $allowsActivation = ($selfTest.Name -eq 'Commands' -and -not $ownedCommandsNoActivation) -or
            ($selfTest.Name -eq 'FileOperations' -and $CaseFilter -eq 'FileOps_VisualGalleryInteraction')
        $requiresInteractiveDesktop = ($selfTest.Name -eq 'Commands' -and -not $ownedCommandsNoActivation) -or
            ($selfTest.Name -eq 'FileOperations' -and -not $ownedFolderProgressCase)
        $plan += New-RSTestRunPlanEntry `
            -Id $selfTest.Id `
            -Name $selfTest.Name `
            -Kind 'SelfTest' `
            -BuildProjectNames @('RedSalamander') `
            -Path $RedSalamanderExePath `
            -Arguments (Get-RSSelfTestArguments -Flag $selfTest.Flag -TimeoutMultiplier $TimeoutMultiplier -FailFast:$FailFast -CaseFilter $CaseFilter -CommandsFamily $CommandsFamily -RepeatCount $RepeatCount -ShuffleSeed $ShuffleSeed -PerfBudgetPath $PerfBudgetPath -RequirePerfBudgets:$RequirePerfBudgets -NoActivate:(-not $allowsActivation) -SelfTestFlakyProofCase $SelfTestFlakyProofCase -SelfTestOrderProofCase $SelfTestOrderProofCase) `
            -WorkingDirectory $RepoRoot `
            -JsonName $selfTest.JsonName `
            -RequiresInteractiveDesktop:$requiresInteractiveDesktop
    }

    if ($Suite -in @('PR', 'CI')) {
        $plan += New-RSTestRunPlanEntry `
            -Id 'standalone.product-ui' `
            -Name 'ProductUiTests' `
            -Kind 'Executable' `
            -Path (Join-Path $buildOutputDir 'ProductUiTests.exe') `
            -BuildProjectNames @('ProductUiTests') `
            -WorkingDirectory $buildOutputDir

        $plan += New-RSTestRunPlanEntry `
            -Id 'standalone.filesystem-curl' `
            -Name 'FileSystemCurlTests' `
            -Kind 'Executable' `
            -Path (Join-Path $buildOutputDir 'FileSystemCurlTests.exe') `
            -BuildProjectNames @('FileSystemCurlTests') `
            -WorkingDirectory $buildOutputDir

        foreach ($viewerGroup in @(Get-RSViewerTestGroups)) {
            $plan += New-RSTestRunPlanEntry `
                -Id $viewerGroup.Id `
                -Name $viewerGroup.Name `
                -Kind 'Executable' `
                -Path (Join-Path $buildOutputDir $viewerGroup.Executable) `
                -BuildProjectNames @([IO.Path]::GetFileNameWithoutExtension($viewerGroup.Executable)) `
                -Arguments @("--group=$($viewerGroup.Group)") `
                -WorkingDirectory $buildOutputDir `
                -RequiresInteractiveDesktop:$viewerGroup.Interactive
        }

        foreach ($viewerCase in @(
                'TestViewerTextFindPromptUsesDxUiHostAndClosesCleanly',
                'TestViewerTextGotoPromptUsesDxUiHostAndClosesCleanly'
            )) {
            $viewerCaseId = if ($viewerCase -like '*FindPrompt*') { 'viewer-pe.find-prompt' } else { 'viewer-pe.goto-prompt' }
            $plan += New-RSTestRunPlanEntry `
                -Id $viewerCaseId `
                -Name "ViewerPETests.$viewerCase" `
                -Kind 'Executable' `
                -Path (Join-Path $buildOutputDir 'ViewerPETests.exe') `
                -BuildProjectNames @('ViewerPETests') `
                -Arguments @($viewerCase) `
                -WorkingDirectory $buildOutputDir `
                -RequiresInteractiveDesktop
        }

        $ciExecutableIds = [ordered]@{
            LocalizationTests = 'standalone.localization'
            RedConfigureTests = 'standalone.red-configure'
            PluginContractTests = 'standalone.plugin-contract'
            SettingsSchemaTests = 'standalone.settings-schema'
            CrashHandlingTests = 'standalone.crash-handling'
        }
        foreach ($exeName in $ciExecutableIds.Keys) {
            $plan += New-RSTestRunPlanEntry `
                -Id $ciExecutableIds[$exeName] `
                -BuildProjectNames @($exeName) `
                -Name $exeName `
                -Kind 'Executable' `
                -Path (Join-Path $buildOutputDir "$exeName.exe") `
                -WorkingDirectory $buildOutputDir
        }

        $plan += New-RSTestRunPlanEntry `
            -Id 'perf.performance-tests2' `
            -Name 'PerformanceTests2' `
            -Kind 'CppUnitTest' `
            -Path (Join-Path $buildOutputDir 'PerformanceTests2.dll') `
            -BuildProjectNames @('PerformanceTests2') `
            -WorkingDirectory $buildOutputDir

        $plan += New-RSTestRunPlanEntry `
            -Id 'tooling.pester' `
            -Name 'ToolsPesterTests' `
            -Kind 'Pester' `
            -Path (Join-Path $RepoRoot 'Tools\TerminalEngine\CurrentToolingProfile.Tests.ps1') `
            -Arguments @('-ExcludeTag', 'RequiresBuildToolchain') `
            -WorkingDirectory $RepoRoot

        $plan += New-RSTestRunPlanEntry `
            -Id 'tooling.vcpkg-merge-synthetic' `
            -Name 'VcpkgMergeSynthetic' `
            -Kind 'PowerShellScript' `
            -Path (Join-Path $RepoRoot 'Tests\vcpkg-merge-synthetic-test.ps1') `
            -WorkingDirectory $RepoRoot
    }

    # Suite PR is the pull-request gate: the CI standalone executables and tooling contracts
    # without the three in-product self-test suites (26-100 minutes each on hosted runners)
    # and without interactive-desktop entries, so it finishes in well under fifteen minutes.
    # Suite CI remains the explicit extended native-runner selection. Hosted main qualification is
    # routed by the shared organization workflow; Suite Full is the broader local closeout gate.
    # Both retain the separate local product/performance obligations; viewer suites belong to RedMonitor.
    if ($Suite -eq 'PR') {
        $plan = @($plan | Where-Object { $_.Kind -ne 'SelfTest' -and -not $_.RequiresInteractiveDesktop })
    }

    if ($Suite -eq 'Full') {
        # The artifact-mutating deployment proof is the first canonical Full entry.
        # Run-AllTests re-attests a byte-verified full receipt, opens a new artifact
        # epoch, and re-fingerprints every reader before it is launched.
        $plan = @((New-RSTestRunPlanEntry `
                -Id 'tooling.pester-build-toolchain' `
                -Name 'ToolsPesterBuildToolchain' `
                -Kind 'Pester' `
                -Path (Join-Path $RepoRoot 'Tools\TerminalEngine\CurrentToolingProfile.Tests.ps1') `
                -Arguments @('-Tag', 'RequiresBuildToolchain') `
                -WorkingDirectory $RepoRoot)) + @($plan)

        $plan += New-RSTestRunPlanEntry `
            -Id 'standalone.product-ui' `
            -Name 'ProductUiTests' `
            -Kind 'Executable' `
            -Path (Join-Path $buildOutputDir 'ProductUiTests.exe') `
            -BuildProjectNames @('ProductUiTests') `
            -WorkingDirectory $buildOutputDir

        foreach ($viewerGroup in @(Get-RSViewerTestGroups)) {
            $plan += New-RSTestRunPlanEntry `
                -Id $viewerGroup.Id `
                -Name $viewerGroup.Name `
                -Kind 'Executable' `
                -Path (Join-Path $buildOutputDir $viewerGroup.Executable) `
                -BuildProjectNames @([IO.Path]::GetFileNameWithoutExtension($viewerGroup.Executable)) `
                -Arguments @("--group=$($viewerGroup.Group)") `
                -WorkingDirectory $buildOutputDir `
                -RequiresInteractiveDesktop:$viewerGroup.Interactive
        }

        $fullExecutableIds = [ordered]@{
            FileSystemCurlTests = 'standalone.filesystem-curl'
            LocalizationTests = 'standalone.localization'
            RedConfigureTests = 'standalone.red-configure'
            PluginContractTests = 'standalone.plugin-contract'
            SettingsSchemaTests = 'standalone.settings-schema'
            CrashHandlingTests = 'standalone.crash-handling'
        }
        foreach ($exeName in $fullExecutableIds.Keys) {
            $plan += New-RSTestRunPlanEntry `
                -Id $fullExecutableIds[$exeName] `
                -BuildProjectNames @($exeName) `
                -Name $exeName `
                -Kind 'Executable' `
                -Path (Join-Path $buildOutputDir "$exeName.exe") `
                -WorkingDirectory $buildOutputDir
        }


        $plan += New-RSTestRunPlanEntry `
            -Id 'perf.performance-tests2' `
            -Name 'PerformanceTests2' `
            -Kind 'CppUnitTest' `
            -Path (Join-Path $buildOutputDir 'PerformanceTests2.dll') `
            -BuildProjectNames @('PerformanceTests2') `
            -WorkingDirectory $buildOutputDir

        $plan += New-RSTestRunPlanEntry `
            -Id 'tooling.pester' `
            -Name 'ToolsPesterTests' `
            -Kind 'Pester' `
            -Path (Join-Path $RepoRoot 'Tools\TerminalEngine\CurrentToolingProfile.Tests.ps1') `
            -Arguments @('-ExcludeTag', 'RequiresBuildToolchain') `
            -WorkingDirectory $RepoRoot

        $plan += New-RSTestRunPlanEntry `
            -Id 'tooling.vcpkg-merge-synthetic' `
            -Name 'VcpkgMergeSynthetic' `
            -Kind 'PowerShellScript' `
            -Path (Join-Path $RepoRoot 'Tests\vcpkg-merge-synthetic-test.ps1') `
            -WorkingDirectory $RepoRoot
    }

    [void](Assert-RSTestRunPlanEntries -Entries $plan)
    return $plan
}

function Select-RSScopedTestRunEntries {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object[]]$Entries,
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string[]]$EntryId,
        [switch]$ViewerDesktop
    )

    $entryError = 'Unknown or desktop-required scoped test entry'
    if ($ViewerDesktop) {
        $entryError = 'Unknown or ineligible viewer desktop test entry'
        $viewerIds = @('viewer-pe.interactive', 'viewer-sqlite.interactive', 'viewer-pe.find-prompt', 'viewer-pe.goto-prompt')
        $eligible = @($Entries | Where-Object {
            $_.Id -cin $viewerIds -and $_.Kind -ceq 'Executable' -and $_.RequiresInteractiveDesktop
        })
    } else {
        $eligible = @($Entries | Where-Object { -not $_.RequiresInteractiveDesktop })
    }
    $selected = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($id in $EntryId) {
        $entry = @($eligible | Where-Object Id -CEQ $id)
        if ($entry.Count -ne 1) {
            throw "$entryError '$id'."
        }
        if (-not $selected.Add($id)) { throw "Duplicate scoped test entry '$id'." }
    }
    # Preserve the selected plan's execution order, including artifact writers before their readers.
    $eligible | Where-Object { $selected.Contains([string]$_.Id) }
}

Export-ModuleMember -Function @(
    'Select-RSScopedTestRunEntries',
    'Get-RSCommandsSelfTestFamilies',
    'Get-RSDxUiTestSuites',
    'Get-RSViewerTestGroups',
    'Get-RSTestRunPlan'
)
