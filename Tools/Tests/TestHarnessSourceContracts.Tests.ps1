Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Import-Module (Join-Path $PSScriptRoot 'TestSupport.psm1') -Force

Describe 'Authorized ReFS sandbox' {
    It 'keeps ReFS index coverage inside the runner sandbox and skips a different filesystem' {
        $source = Get-RSText -Path 'RedSalamander/SelfTest/CompareDirectories/CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'
        $runner = Get-RSText -Path 'RedSalamander/SelfTest/CompareDirectories/CompareDirectoriesEngine.Tests.Runner.cpp'
        $start = $source.IndexOf('constexpr std::wstring_view kRefsCaseName')
        $next = $source.IndexOf('L"local_index_core_journal_replay_rename_delete_create"', $start)
        $start | Should BeGreaterThan -1
        $next | Should BeGreaterThan $start
        $case = $source.Substring($start, $next - $start)
        $case | Should Match 'SelfTest::AcquireTestSandbox\(SelfTest::SelfTestSuite::CompareDirectories,\s*L"index_core_refs_probe_and_query"\)'
        $case | Should Match 'state\.Require\(sandbox\.IsValid\(\)'
        $case | Should Match 'caseRoot\s*=\s*sandbox\.root'
        $case | Should Match 'support\.fileSystemKind != LocalSearchIndexCore::FileSystemKind::Refs'
        $case | Should Match 'state\.Skip\(L"Selected authorized test sandbox is not on ReFS\."\)'
        $case | Should Not Match 'FindFirstFixedVolumeByFileSystem|refsVolumeRoot|refsSuiteRoot|RedSalamanderSelfTest'
        $runner | Should Not Match 'FindFirstFixedVolumeByFileSystem'
        $case.IndexOf('state.Skip(') | Should BeLessThan $case.IndexOf('L"alpha.txt"')
    }
}

Describe 'Product documentation capture fixtures' {
    It 'keeps the MTP fake backend behind the test-enabled build gate' {
        $fakeBackend = Get-RSText -Path 'Plugins/FileSystemMtp/FileSystemMtp.Tests.FakeBackend.cpp'
        $fakeBackend.TrimStart() | Should Match '^#if defined\(ENABLE_TESTS\)'
        $fakeBackend.TrimEnd() | Should Match '#else\s+static_assert\(true,[^;]+\);\s+#endif\s*$'
    }

    It 'keeps Terminal transcripts shell-free and provider scenes confined to owned fakes' {
        $terminal = Get-RSText -Path 'Plugins/Terminal/Terminal.cpp'
        $factory = Get-RSText -Path 'Plugins/Terminal/Factory.cpp'
        $terminal | Should Match '(?s)#if defined\(ENABLE_TESTS\)\s+if \(_documentationSession\).*?terminalVtWrite.*?return S_OK;\s*\}\s*#endif\s+const TerminalLocationKind'
        $factory | Should Match 'thread_local bool g_documentationSessionArmed = false'
        $factory | Should Match 'std::exchange\(g_documentationSessionArmed, false\)'
        $source = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.ViewCommands.cpp'
        foreach ($value in @('RedSalamanderCurlStartFakeFtpForSelfTest','RedSalamanderGoogleDriveStartFakeDriveForSelfTest','RedSalamanderMicrosoftDriveStartFakeGraphForSelfTest',
                'RedSalamanderS3StartFakeS3ForSelfTest','RedSalamanderMtpCreateForSelfTest','DebugSetSharedDirectoriesProviderResultForTest',
                'DebugClearSharedDirectoriesProviderForTest','DebugOpenTerminalPaneForTests','isDocumentation(fixtureProbe.get())')) {
            $source.Contains($value) | Should Be $true
        }
        $source | Should Match 'stopEndpoint\s*=\s*wil::scope_exit'
        $source | Should Match 'providerWorkspace\.Destroy\(\)'
        $source | Should Match 'NavigationLocation::FormatHistoryPath\(scene.shortId'
        $source | Should Match 'Compiled Terminal Find instructions must preserve'
        $factory | Should Match 'RedSalamanderTerminalDocumentationFindHintIsUnicodeForSelfTest'
        $source | Should Match 'Only the owned provider workspace may be visible at capture'
        $source | Should Match 'SetPluginConfigurationForFileOpsPrompt\(catalogEntry->informations.get\(\), ownedConfiguration\)'
        $source | Should Match 'SetPluginConfigurationForFileOpsPrompt\(catalogEntry->informations.get\(\), priorConfiguration\)'
        $source | Should Match 'documentationLibrary'
        $source | Should Match 'Read-only MTP warm-up may check sandbox journal absence once'
        $source | Should Match 'Warm read-only MTP capture must reuse sandbox journal absence'
        foreach ($name in @('LOCALAPPDATA','TEMP','TMP')) {
            $source | Should Match ('\.emplace\(L"'+$name+'", path\)')
        }
        $source | Should Match 'DocumentationModalCapture'
        $source | Should Match 'PostMessageW\(prompt,\s*WM_CLOSE'
        $modal = [regex]::Match($source, '(?s)struct DocumentationModalCapture.*?modal\(L"change-case"').Value
        $modal | Should Not Match 'std::jthread|worker\.join|SendMessageW'
        $terminalHostSource = Get-RSText -Path 'RedSalamander/FolderWindow.FileSystem.Navigation.cpp'
        $terminalHostSource | Should Match 'documentationSource && TerminalHostSupport::DebugDocumentationSessionIsArmed\(\)'
        $terminalHostSource | Should Match 'return E_ACCESSDENIED'
        $playback = Get-RSText -Path 'Tests/ViewerPETests/ViewerPE.Tests.Runner.cpp'
        $case = [regex]::Match($playback, '(?s)bool TestViewerVlcDocumentationPlayback\(\) noexcept.*?\r?\n\}')
        $case.Success | Should Be $true
        $case.Value | Should Match 'AcquireViewerPETestSandbox'
        $case.Value | Should Match 'FindInstalledVlcForLoaderTest'
        $case.Value | Should Match 'snapshot\.lengthMs\s*>=\s*11000'
        $case.Value | Should Match 'snapshot\.timeMs\s*>\s*100'
        $case.Value | Should Match 'Paused decoder time stays stable'
        $case.Value | Should Match 'SaveWindowScreenshot'
        $case.Value | Should Match 'wholeFrame\s*=\s*true'
        $case.Value | Should Match 'SendMessageW\(videoWindow, WM_KEYDOWN, VK_SPACE'
        $case.Value | Should Match 'Client-coordinate probes refuse a different UI thread'
        $case.Value | Should Match 'Whole-frame probes reject an absent video color'
        $case.Value | Should Match 'capturePlaybackFrame'
        $case.Value | Should Match 'CoInitializeEx\(nullptr, COINIT_MULTITHREADED\)'
        $case.Value | Should Match 'captureThread\.join\(\)'
        $case.Value | Should Match '"videoOutput":"wingdi"'
        $captureHelper = Get-RSText -Path 'Tests/TestSupport/TestSupport.Tests.WindowScreenshot.cpp'
        $captureHelper | Should Match 'needsClientCoordinates && windowThread != GetCurrentThreadId\(\)'
        $case.Value | Should Not Match '\b(?:SendInput|SetCursorPos|SetForegroundWindow|RequestForegroundWindow|AttachThreadInput)\s*\('
    }

    It 'uses private synthetic state and the canonical nonactivating capture helpers' {
        $commands = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.ViewCommands.cpp'
        $fixture = [regex]::Match($commands, '(?s)bool TestProductDocumentationGallery\(.*?\r?\n\}')
        $fixture.Success | Should Be $true
        $fixture.Value | Should Match 'ScopedWindowActivationBlocker::IsActiveForCurrentThread'
        $fixture.Value | Should Match 'ScopedNonActivatingDesktopObserver'
        $fixture.Value | Should Match 'Common::Settings::Settings settings\{\}'
        $fixture.Value | Should Match 'DebugSeedFindFilesDocumentationScenario'
        $fixture.Value | Should Match 'DebugCancelPreferencesDialog'
        $fixture.Value | Should Match 'SetMtpPluginPickerFakeBackendForConnectionSelfTest'
        $fixture.Value | Should Match 'mtpDevicePickerItemCount == 1u'
        $fixture.Value | Should Match 'categoryTreeSelectedVisibleIndex > 0u'
        $app = Get-RSText -Path 'RedSalamander/RedSalamander.cpp'
        $app | Should Match 'selectedCaptureCase == L"cmd_product_documentation_gallery"'
        $app | Should Match '! getArgValue\(L"--selftest-flaky-proof-case="'
        $app | Should Match '! getArgValue\(L"--selftest-order-proof-case="'
        $runner = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Runner.cpp'
        $runner | Should Match 'options.caseFilter == L"cmd_product_documentation_gallery"'
        $runner | Should Match 'else if \(! options.listCasesOnly\)'
        $runner | Should Match 'PrepareMainWindowForIsolatedUiCase'

        $fixture.Value | Should Not Match '\b(?:SendInput|SetCursorPos|SetForegroundWindow|RequestForegroundWindow|AttachThreadInput|DebugStartFindFilesWindowSearch)\s*\('
        $viewer = Get-RSText -Path 'Tests/ViewerPETests/ViewerPE.Tests.Runner.cpp'
        $viewer | Should Match '\{L"TestViewerDocumentationGallery", 120000ms, TestDesktopInteraction::Noninteractive\}'
        $gallery = [regex]::Match($viewer, '(?s)bool TestViewerDocumentationGallery\(\) noexcept\s*\{.*?\r?\n\}')
        $gallery.Success | Should Be $true
        $gallery.Value | Should Match 'MapVirtualPath'
        $gallery.Value | Should Match 'AcquireViewerPETestSandbox'
        $gallery.Value | Should Match 'SaveWindowScreenshot'
        $gallery.Value | Should Match 'viewer\.reset\(\);[\s\S]{0,200}Check\(PumpUntil'
        $gallery.Value | Should Match 'manifest\.flush\(\)'
        $gallery.Value | Should Match 'RedSalamanderPluginShutdown'
        $gallery.Value | Should Match 'libraries\[scenario\.dll\]'
        $gallery.Value | Should Not Match '\b(?:SendInput|SetCursorPos|SetForegroundWindow|RequestForegroundWindow|AttachThreadInput)\s*\('
    }

    It 'admits the directory-cache cancellation Commands case without warning or window isolation only by exact selection' {
        $navigation = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Navigation.cpp'
        $cacheCase = [regex]::Match($navigation, '(?s)bool TestDirectoryCacheInvalidationDuringEnumerationIsRetained\(.*?\r?\n\}')
        $cacheCase.Success | Should Be $true
        foreach ($witness in @('AcquireBatchRenameCommandsSandboxRoot', 'DirectoryInfoCache', 'SetEnsureLoadedPrewaitHookForSelfTest',
                'WakeWaitersForSelfTest', 'SetReadDirectoryInfoBlockingPipe', 'CreatePipe', 'request_stop', 'ERROR_OPERATION_ABORTED')) {
            $cacheCase.Value | Should Match ([regex]::Escape($witness))
        }
        $cacheCase.Value | Should Not Match '\b(?:SendInput|SetCursorPos|SetForegroundWindow|RequestForegroundWindow|AttachThreadInput|TryActivateOwnedWindow|PrepareMainWindowForIsolatedUiCase|DirectedSelfTestInputWarning|UIAutomation)\s*(?:\(|\b)'

        $navigation | Should Match 'SelfTest::RunCase\(options,\s*suite,\s*L"cmd_directory_cache_invalidation_during_enumeration_is_retained"'
        $settingsCommands = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp'
        $archiveCase = [regex]::Match($settingsCommands, '(?ms)^\[\[nodiscard\]\] bool TestArchiveCommandsPackUnpackZipRoundTripAndValidation\(.*?(?=^\[\[nodiscard\]\]|\z)')
        $archiveCase.Success | Should Be $true
        $archiveCase.Value | Should Match '\bDebugDispatchShortcutCommand\('
        $archiveCase.Value | Should Match '\bHostSetTestPromptResultOverride\(HOST_PROMPT_RESULT_OK\)'
        $archiveCase.Value | Should Not Match '\b(?:SendInput|SetCursorPos|SetForegroundWindow|RequestForegroundWindow|AttachThreadInput|TryActivateOwnedWindow|PrepareMainWindowForIsolatedUiCase|DirectedSelfTestInputWarning|UIAutomation)\s*(?:\(|\b)'
        $app = Get-RSText -Path 'RedSalamander/RedSalamander.cpp'
        $startupAdmission = [regex]::Match($app, '(?s)const bool selectedNoActivationCommandsCase\s*=.*?;')
        $startupAdmission.Success | Should Be $true
        $startupAdmission.Value | Should Match 'hasArg\(L"--commands-selftest"\)'
        $startupAdmission.Value | Should Match 'selectedCaptureCase == L"cmd_product_documentation_gallery"'
        $startupAdmission.Value | Should Match 'CommandsSelfTest::CanRunWithoutActivation\(selectedCaptureCase\)'
        $menuCase = [regex]::Match($settingsCommands, '(?ms)\[\[nodiscard\]\] bool TestMainMenuInformationArchitecture\(.*?^}')
        $menuCase.Success | Should Be $true
        $menuCase.Value | Should Match 'SendMessageW\(mainWindow,\s*WM_INITMENUPOPUP'
        $menuCase.Value | Should Not Match '\b(?:SendInput|SetCursorPos|SetFocus|SetForegroundWindow|RequestForegroundWindow|AttachThreadInput|TryActivateOwnedWindow|PrepareMainWindowForIsolatedUiCase|DirectedSelfTestInputWarning|UIAutomation)\s*(?:\(|\b)'
        foreach ($flag in @('--selftest', '--compare-selftest', '--fileops-selftest')) {
            $startupAdmission.Value | Should Match ([regex]::Escape('! hasArg(L"' + $flag + '")'))
        }
        foreach ($proof in @('--selftest-flaky-proof-case=', '--selftest-order-proof-case=', '--selftest-crash-case=')) {
            $startupAdmission.Value | Should Match ([regex]::Escape('! getArgValue(L"' + $proof + '"'))
        }
        $startupAdmission.Value | Should Not Match '_wcsicmp|starts_with|SelfTestCaseNameEquals'
        $runner = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Runner.cpp'
        $eligibility = [regex]::Match($runner, '(?ms)^bool CommandsSelfTest::CanRunWithoutActivation\(.*?^\}')
        $eligibility.Success | Should Be $true
        foreach ($name in @('cmd_directory_cache_invalidation_during_enumeration_is_retained', 'folderView_drop_integrity_guards',
                'cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation', 'cmd_guarded_output_and_unpack_policy_contracts',
                'cmd_pane_batchRename_admission_worker_owned_cancellable', 'cmd_pane_changeCase_task_payload_truth', 'main_menu_information_architecture')) {
            $eligibility.Value | Should Match ([regex]::Escape('name == L"' + $name + '"'))
        }
        $eligibility.Value | Should Match 'name == kSettingsSaveQueueCase && GetSettingsSaveChildMode\(\) != SettingsSaveChildMode::None'
        $eligibility.Value | Should Not Match '_wcsicmp|starts_with|SelfTestCaseNameEquals'
        $runner | Should Match 'const bool noActivationDirectCase\s*=\s*CanRunWithoutActivation\(options\.caseFilter\)\s*&&\s*options\.flakyProofCaseName\.empty\(\)\s*&&\s*options\.orderProofCaseName\.empty\(\)'
        $bypass = [regex]::Match($runner, '(?s)if \(! options\.listCasesOnly && noActivationDirectCase &&\s*RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread\(\)\)\s*\{\s*runRegisteredCases\(options\);\s*\}')
        $bypass.Success | Should Be $true
        $warningIndex = $runner.IndexOf('const DirectedSelfTestInputWarning inputWarning', [StringComparison]::Ordinal)
        $prepareIndex = $runner.IndexOf('PrepareMainWindowForIsolatedUiCase(mainWindow, isolationState, isolationContext)', [StringComparison]::Ordinal)
        $bypass.Index | Should BeLessThan $warningIndex
        $bypass.Index | Should BeLessThan $prepareIndex
        $interactiveIndex = $runner.IndexOf('else if (! options.listCasesOnly)', $bypass.Index, [StringComparison]::Ordinal)
        $interactiveIndex | Should BeGreaterThan $bypass.Index
        $shellCommands = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.ShellCommands.cpp'
        $dropCase = [regex]::Match($shellCommands, '(?ms)^\[\[nodiscard\]\] bool TestFolderViewDropIntegrityGuards\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $dropCase.Success | Should Be $true
        $dropCase.Value | Should Match 'DebugPerformFileDropForSelfTest'
        $dropCase.Value | Should Match 'MK_CONTROL'
        $dropCase.Value | Should Not Match '\b(?:SendInput|SetCursorPos|SetForegroundWindow|RequestForegroundWindow|AttachThreadInput|TryActivateOwnedWindow|DoDragDrop)\s*\('
        $interactiveIndex | Should BeLessThan $warningIndex
        $interactiveIndex | Should BeLessThan $prepareIndex
    }

    It 'keeps the exact worker-admission and archive-interlock witnesses independent of desktop input' {
        $batchSource = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.BatchRename.cpp'
        $batchCase = [regex]::Match($batchSource, '(?ms)^\[\[nodiscard\]\] bool TestBatchRenameAdmissionIsWorkerOwnedAndCancellable\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $batchCase.Success | Should Be $true
        $batchCase.Value | Should Match 'DebugStartBatchRenameWindowExecution\(\)'
        $batchCase.Value | Should Match 'PostMessageW\(closeWindow, WM_CLOSE'
        $identityLessSource = Get-RSText -Path 'RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.IdentityLess.cpp'
        $archiveCase = [regex]::Match($identityLessSource, '(?ms)^\[\[nodiscard\]\] bool RunDeleteIdentityLessPinnedTreeArchiveWriterChecks\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $archiveCase.Success | Should Be $true
        $archiveCase.Value | Should Match 'ScopedWindowActivationBlocker::IsActiveForCurrentThread\(\)'
        $archiveCase.Value | Should Match 'DebugSetNextArchiveCommandOptionsForTest'
        $archiveCase.Value | Should Match 'FinishQueuedByNameDelete'
        foreach ($body in @($batchCase.Value, $archiveCase.Value)) {
            $body | Should Not Match '\b(?:SendInput|SetCursorPos|SetFocus|GetFocus|SetForegroundWindow|GetForegroundWindow|RequestForegroundWindow|AttachThreadInput|TryActivateOwnedWindow|PrepareMainWindowForIsolatedUiCase|DirectedSelfTestInputWarning|UIAutomation)\s*(?:\(|\b)'
        }
    }

    It 'keeps Search documentation seeding UI-thread-only and refuses an active search' {
        $source = Get-RSText -Path 'RedSalamander/FindFilesWindow.cpp'
        $seed = [regex]::Match($source, '(?s)bool FindFilesWindow::DebugSeedDocumentationScenario\(bool emptyResults\) noexcept\s*\{.*?\r?\n\}')
        $seed.Success | Should Be $true
        $seed.Value | Should Match 'IsSearchActive\(\)'
        $seed.Value | Should Match 'GetWindowThreadProcessId.*GetCurrentThreadId'
        $seed.Value | Should Match 'C:.*Demo.*Workspace'
        $seed.Value | Should Match 'RebuildResultsList\(\)'
        $seed.Value | Should Not Match '\b(?:StartSearch|CreateFileW|ReadFile|SearchAsync)\s*\('
    }

    It 'repaints programmatic Preferences tree selection before capturing its page' {
        $source = Get-RSText -Path 'RedSalamander/Preferences.Dialog.cpp'
        foreach ($method in @('DebugSelectCategory', 'DebugSelectPluginsTreeChild')) {
            $body = [regex]::Match($source, ('(?s)bool PreferencesDialog::' + $method + '\(.*?\r?\n\}'))
            $body.Success | Should Be $true
            $body.Value | Should Match '_categoryTreeHost\.Invalidate\(\)'
        }
    }
}

Describe 'Popup cadence diagnostic source contracts' {
    It 'keeps the bounded observer default-off test-only and free of emission or allocation inside capture' {
        $header=Get-RSText 'RedSalamander/FolderWindow.FileOperations.Popup.h'
        $source=Get-RSText 'RedSalamander/FolderWindow.FileOperations.Popup.cpp'
        $header|Should Match '(?s)#ifdef ENABLE_TESTS(?:(?!#endif).)*DebugStartCadenceCaptureForSelfTest'
        $header|Should Match 'kCadenceObservationCapacity\s*=\s*1024u'
        $header|Should Match 'std::array<PopupCadenceDebugObservation, kCadenceObservationCapacity>'
        $header|Should Match '_debugCadenceEnabled\s*=\s*false;'
        $capture=[regex]::Match($source,'(?ms)^void FileOperationsPopupInternal::FileOperationsPopupState::DebugRecordCadenceObservation\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $capture.Success|Should Be $true
        $capture.Value|Should Match '(?s)if \(! _debugCadenceEnabled\)\s*return;.*if \(_debugCadenceCount == _debugCadenceObservations->size\(\)\).*\+\+_debugCadenceLost;\s*return;'
        $capture.Value|Should Match '_controlsHost\.DebugGetInvalidateCount\(\)'
        $capture.Value|Should Match '_controlsHost\.DebugHasActiveAnimationSubscription\(\)'
        $capture.Value|Should Match 'row\.publishedPaused\s*=\s*_debugCadencePublishedPaused'
        $capture.Value|Should Match 'row\.publishedStateKnown\s*=\s*_debugCadencePublishedStateKnown'
        $capture.Value|Should Match '(?s)_debugCadenceRendering.*return;\s*row\.graphQueried = true;.*graph->IsVisible\(\).*graph->GetDebugState\(\)'
        $capture.Value|Should Not Match '\b(?:new|make_unique|malloc|realloc|format|Emit|AppendLog|WriteFile|SetTimer|InvalidateRect|SendMessageW|PostMessageW)\b'
        $destroy=[regex]::Match($source,'(?ms)^LRESULT FileOperationsPopupInternal::FileOperationsPopupState::OnNcDestroy\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $destroy.Success|Should Be $true
        $destroy.Value.IndexOf('_debugCadenceEnabled = false;')|Should BeLessThan $destroy.Value.IndexOf('_controlsHost.Detach()')
    }
    It 'uses the actual retained rate reducer and preserves the original case activation and sampling boundaries' {
        $source=Get-RSText 'RedSalamander/FolderWindow.FileOperations.Popup.cpp'
        $reducer=[regex]::Match($source,'(?ms)^bool FileOperationsPopupInternal::FileOperationsPopupState::DebugPauseRetainedVisualRateForSelfTest\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $reducer.Success|Should Be $true
        $reducer.Value|Should Match 'task->paused \|\| history->second\.displayedBytesPerSec <= 0\.0'
        $reducer.Value|Should Match 'rate\.paused\s*=\s*true;'
        $reducer.Value|Should Match 'rate\.progressStateGeneration\s*=\s*history->second\.lastStateGeneration\s*\+\s*1u;'
        $reducer.Value|Should Match 'AdvanceRateHistory\(\s*history->second,\s*rate,\s*GetTickCount64\(\),\s*totals\s*\)'
        $reducer.Value|Should Not Match 'DebugSetVisualScenario|_rates\.clear|_controlsHost\.Detach|SetTimer'
        $runner=Get-RSText 'RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.Runner.cpp'
        $case=[regex]::Match($runner,'(?ms)^\[\[nodiscard\]\] bool RunFileOpsPopupIdleCadenceChecks\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $case.Success|Should Be $true
        $case.Value|Should Match 'ScopedWindowActivationBlocker blocker'
        $case.Value|Should Match 'SW_SHOWNOACTIVATE'
        $case.Value|Should Match '(?s)pumpFor\(600ms\).*DebugCadenceObservationsForSelfTest\(\)\.empty\(\).*DebugStartCadenceCaptureForSelfTest\(taskId\)'
        $case.Value|Should Match '(?s)runningGraph == 0u.*DebugPauseRetainedVisualRateForSelfTest\(taskId\).*pumpFor\(2200ms\).*DebugStopCadenceCaptureForSelfTest\(\)'
        $case.Value|Should Match 'row\.graphIdentity == runningGraph && row\.graph\.targetCurrentValue == 0\.0 && row\.graph\.sampleCount == runningSamples'
        $case.Value|Should Match 'DebugCadenceLostForSelfTest\(\) != 0u'
        $case.Value|Should Match 'stopCadenceCapture\.release\(\)'
        $case.Value|Should Match 'FileOps\.PopupCadence\.ObserverRows'
        $case.Value|Should Match 'sampleTransition excludes the separate marker transition'
        $case.Value|Should Match 'graphGeneration=\{\} graphQueried=\{\}'
        $case.Value|Should Not Match 'graphIdentity=\{[^}]*\}|address=\{[^}]*\}'
    }
}

Describe 'Commands attribution and UI prerequisite source contracts' {
    It 'keeps process enrichment query-only with held identity, canonical digests and no raw identity text' {
        $source=Get-RSText 'RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp'
        $read=[regex]::Match($source,'(?ms)^\[\[nodiscard\]\] CommandsProcessFacts ReadCommandsProcessFacts\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $capture=[regex]::Match($source,'(?ms)^\[\[nodiscard\]\] CommandsProcessObservation CaptureCommandsProcessObservation\([^\r\n]+\)\s*\{.*?^\}')
        $observe=[regex]::Match($source,'(?ms)^\[\[nodiscard\]\] CommandsProcessObservation ObserveCommandsProcess\([^\r\n]+\)\s*\{.*?^\}')
        $describe=[regex]::Match($source,'(?ms)^\[\[nodiscard\]\] std::wstring DescribeCommandsProcessObservation\([^\r\n]+\)\s*\{.*?^\}')
        foreach($body in @($read,$capture,$observe,$describe)){$body.Success|Should Be $true}
        $capture.Value|Should Match 'wil::unique_handle child\(OpenProcess\(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, window\.process\)\)'
        $capture.Value|Should Match '(?s)wil::unique_handle parent;.*parent\.reset\(OpenProcess\(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, processId\)\).*return ObserveCommandsProcess\(window,'
        $observe.Value|Should Match '(?s)readProcess\(window\.process, true\).*readProcess\(result\.process\.parentProcess, false\).*readWindow\(window\.window, result\.finalProcess, result\.relationError\)'
        $observe.Value|Should Match 'result\.parent\.creationTime <= result\.process\.creationTime'
        $observe.Value|Should Match 'result\.finalThread == window\.thread && result\.finalProcess == window\.process'
        $read.Value|Should Match 'GetProcessTimes\(process,'
        $read.Value|Should Match '(?s)if \(! extended\)\s*return result;.*QueryFullProcessImageNameW'
        $read.Value|Should Match '(?s)ComputeContentDigest\(Common::Crypto::ContentDigestAlgorithm::Sha256,\s*std::as_bytes\(std::span<const wchar_t>\(path\.data\(\), path\.size\(\)\)\)'
        $read.Value|Should Match 'IsProcessInJob\(process, nullptr, &inJob\)'
        $read.Value|Should Match 'result\.parentStatus = query\(process, 0u,'
        $describe.Value|Should Match 'pathDigestAlgorithm=SHA256-UTF16LE'
        $describe.Value|Should Match 'exactTestJob=unavailable'
        $describe.Value|Should Match 'parent compatibility is not creator/ownership proof'
        $describe.Value|Should Match 'CommandsProcessImageKind\(p\.imageKind\)'
        $describe.Value|Should Not Match '\b(?:QueryFullProcessImageNameW|GetWindowTextW|GetCommandLineW)\s*\(|\b(?:leaf|imagePath|commandLine)\b'
        $callPattern='(?<![\w:])(?<name>(?:::)?(?:[A-Za-z_]\w*::)*[A-Za-z_]\w*)\s*\('
        $captureCalls=@('CaptureCommandsProcessObservation','if','child','OpenProcess','GetLastError','ReadCommandsProcessFacts','get','reset','ObserveCommandsProcess','SetLastError','GetWindowThreadProcessId')
        @([regex]::Matches($capture.Value,$callPattern)|ForEach-Object{$_.Groups['name'].Value}|Where-Object{$_ -cnotin $captureCalls}).Count|Should Be 0
        $formatCalls=@('DescribeCommandsProcessObservation','if','Common::Crypto::AppendHexToken','std::format','CommandsProcessImageKind')
        @([regex]::Matches($describe.Value,$callPattern)|ForEach-Object{$_.Groups['name'].Value}|Where-Object{$_ -cnotin $formatCalls}).Count|Should Be 0
        ($read.Value+$capture.Value+$observe.Value+$describe.Value)|Should Not Match '\b(?:TerminateProcess|SendInput|SetForegroundWindow|RequestForegroundWindow|SetFocus|SetActiveWindow|PostMessageW|SendMessageW|CreateToolhelp32Snapshot)\s*\('
        $registration=[regex]::Match($source,'(?s)L"red_salamander_help_lists_diagnostics_options".*?\}\);')
        $registration.Value|Should Match '(?s)if \(! TestCommandsProcessObservationControls\(state\)\)\s*return false;\s*return TestRedSalamanderHelpListsDiagnosticsOptions\(state\);'
    }
    It 'keeps the managed observer failure-only except minimal original entry identity and releases held handles after relation checks' {
        $source=Get-RSText 'Tools/Modules/Testing/HostedTestDesktop.psm1'
        $source|Should Match '(?s)DescribeWindowIdentity\(IntPtr window\).*?DescribeWindowIdentityCore\(window, true\)'
        $source|Should Match '(?s)DescribeEntryWindowIdentity\(IntPtr window\).*?DescribeWindowIdentityCore\(window, false\)'
        $source|Should Match 'CaptureIdentityForDiagnostics\(original, HostedDesktopNative\.DescribeEntryWindowIdentity\)'
        $body=[regex]::Match($source,'(?ms)^        private static string DescribeWindowIdentityCore\(.*?^        \}')
        $body.Success|Should Be $true
        $body.Value|Should Match 'OpenProcess\(0x1000, false, pid\)'
        $body.Value|Should Match '(?s)SafeProcessHandle childLease = null, parentLease = null;.*ObserveProcessForWindow\(window, thread, process, extended, read, ReadWindowProcessIdentity\).*finally.*parentLease\.Dispose\(\).*childLease\.Dispose\(\)'
        $source|Should Match '(?s)ProcessImageDigest\(string path\).*?Buffer\.BlockCopy\(path\.ToCharArray\(\), 0, bytes, 0, bytes\.Length\).*?System\.Security\.Cryptography\.SHA256\.Create\(\)'
        $source|Should Match 'exactTestJob=unavailable'
        $body.Value|Should Not Match 'Process\.GetProcesses|MainWindowTitle|GetWindowText|CommandLine|SetForegroundWindow|SendInput|\.Kill\('
    }
    It 'borrows the stock capture lease without reopening its PID and rejects changed creation before parent enrichment' {
        $source=Get-RSText 'Tools/Modules/Testing/HostedTestDesktop.psm1'
        $held=[regex]::Match($source,'(?ms)^        internal static string ObserveHeldProcessForWindow\(.*?^        \}')
        $held.Success|Should Be $true
        $valid={param($text)
            $text -cmatch '(?s)lease\.DangerousAddRef\(ref borrowed\).*return readHeld\(lease, pid, full\).*ObserveCapturedProcessForWindow\(window, thread, process, capturedCreation.*finally.*lease\.DangerousRelease\(\)' -and
            $text -cnotmatch '\bOpenProcess\s*\(|GetForegroundWindow\s*\('
        }
        (& $valid $held.Value)|Should Be $true
        (& $valid ($held.Value.Replace('return readHeld(lease, pid, full)','return readHeld(null, pid, full)')))|Should Be $false
        (& $valid ($held.Value.Replace('lease.DangerousRelease()','OpenProcess(0x1000, false, process)')))|Should Be $false
        $core=[regex]::Match($source,'(?ms)^        internal static string ObserveCapturedProcessForWindow\(.*?^        \}')
        $core.Value|Should Match '(?s)child\.CreationTime == capturedCreation;.*if \(capturedCreation != 0\) instance = instance && creationMatch;.*if \(extended && instance && child\.ParentAvailable'
        $bridge=[regex]::Match($source,'(?ms)^        public string DescribeCapturedProcess\(.*?^        \}')
        $bridge.Value|Should Match 'observe\(window,Thread,Process,process,CreationKnown && CreationFileTime100ns > 0 \? CreationFileTime100ns : -1,true\)'
        $bridge.Value|Should Not Match 'GetForegroundWindow|OpenProcess|Title|Image|ApplicationId|RequestClose|PostMessage|SetForeground|SendInput'
        $bridge.Value|Should Match 'unavailable="\+error.GetType\(\).Name'
    }
    It 'keeps stock baseline snapshots minimal and enriches only the captured Unknown refusal with unchanged authority' {
        $source=Get-RSText 'Tools/Modules/Testing/HostedTestDesktop.psm1'
        $capture=[regex]::Match($source,'(?ms)^        public static HostedStockSurface Capture\(bool allowUnavailableIdentity\).*?^        \}')
        $capture.Value|Should Match '(?s)GetProcessTimes\(p,out created.*GetWindowThreadProcessId\(h,out currentPid\).*GetProcessId\(p\)!=pid.*GetForegroundWindow\(\)!=h'
        $first=[regex]::Match($source,'(?ms)^            if\(\$null -eq \$firstObservation\).*?^            \}')
        $first.Value|Should Match 'creation_file_time_100ns=\$surface.CreationFileTime100ns'
        $first.Value|Should Not Match '\b(?:title|image|application_id|process_diagnostic)='
        $unknown=[regex]::Match($source,'(?ms)^            if\(\$surface.Kind -cnotin.*?^            \}')
        $unknown.Value|Should Match '\$surface.Kind -cnotin @\(''Empty'',''Shell'',''RunnerConsole'',''Account'',''Search'',''WslStartup'',''HiddenWsl''\)'
        $unknown.Value|Should Match '(?s)CreateDelegate\(.*?\$extendedCount\+\+.*DescribeCapturedProcess\(\$observer\).*throw ''An unapproved foreground surface prevents hosted preparation\.'''
        $unknown.Value|Should Not Match 'RequestClose|Start-Sleep|SetForeground|SendInput|GetForegroundWindow|Process\.GetProcesses|Get-CimInstance'
        $source|Should Match 'absence is not background-process absence or creator proof'
        $source|Should Match '\$timer=\[Diagnostics.Stopwatch\]::StartNew\(\)'
        $source|Should Match 'Start-Sleep -Milliseconds 100'
    }
    It 'fails the exact path-detail positive prerequisite before Enter while preserving text and focus assertions' {
        $source=Get-RSText 'RedSalamander/SelfTest/Commands/Commands.Tests.FileOps.cpp'
        $body=[regex]::Match($source,'(?ms)^\[\[nodiscard\]\] bool TestFileOperationsPopupThroughputDisclosure\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $body.Success|Should Be $true
        $body.Value|Should Match 'detailForeground = CaptureCommandsWindowObservation\(GetForegroundWindow\(\)\)'
        $body.Value|Should Match 'detailFocus\s*= CaptureCommandsWindowObservation\(GetFocus\(\)\)'
        $gate=[regex]::Match($body.Value,'(?s)if \(! state\.Require\(DebugCanRestoreFileOperationsPathDetailTextFocus\(popup\.get\(\), detailFocus\.window, detailForeground\.window\),.*?DescribeCommandsWindowObservation\(detailForeground\).*?DescribeCommandsWindowObservation\(detailFocus\)\)\)\)\s*return false;')
        $gate.Success|Should Be $true
        $enter=$body.Value.IndexOf('SendMessageW(popup.get(), WM_KEYDOWN, VK_RETURN, 0)', $gate.Index)
        $enter|Should BeGreaterThan ($gate.Index+$gate.Length)
        $body.Value|Should Match 'Enter must place hosted focus on the path-detail text'
        $body.Value|Should Match 'read.only'
        $body.Value|Should Match 'multiline|multi.line'
        $body.Value|Should Match 'Unicode'
        $gate.Value|Should Not Match 'TryActivateOwnedWindow|RequestForegroundWindow|SetForegroundWindow|state\.Skip|sleep_for'
    }
    It 'guards the pinned bounded menu metadata variant and requires readiness before queuing the first hover' {
        $source=Get-RSText 'RedSalamander/SelfTest/Commands/Commands.Tests.ViewCommands.cpp'
        $body=[regex]::Match($source,'(?ms)^\[\[nodiscard\]\] bool TestMainMenuPersistentViewToPluginsHoverSwitchesPopup\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $body.Success|Should Be $true
        $body.Value|Should Match 'std::array<wchar_t, 1024u> text'
        $body.Value|Should Match 'std::array<MenuMetadataRecord, 64u> records'
        $body.Value|Should Match 'static thread_local MenuMetadataCapture\* currentMenuMetadata'
        $body.Value|Should Match '(?s)std::make_unique<MenuMetadataCapture>\(\).*wil::scope_exit.*DxUi::Diagnostics::sink = previousDiagnosticSink;.*currentMenuMetadata\s*= previousDiagnosticTarget;'
        $callback=[regex]::Match($body.Value,'(?s)DxUi::Diagnostics::sink\s*= \[\]\(std::wstring_view, std::wstring_view message\) noexcept\s*\{.*?\r?\n    \};')
        $callback.Success|Should Be $true
        $allowed=@('menu.show-begin','menu.show-end','menu.popup-create-begin','menu.popup-create-end','menu.loop-dismiss-activation',
            'menu.loop-nonpopup-pointer','menu.pointer','DxUi::MenuTrace Popup root-switch-probe','DxUi::MenuTrace Popup root-switch-accepted',
            'DxUi::MenuTrace Popup root-switch-rejected','DxUi::MenuTrace Popup root-switch-stale-after-keyboard','DxUi::MenuTrace Popup root-switch-menu-bar-hover-accepted')
        $events=@([regex]::Matches($callback.Value,'L"([^"]+)"')|ForEach-Object{$_.Groups[1].Value})
        ($events -join '|')|Should Be ($allowed -join '|')
        $callback.Value|Should Not Match '\b(?:new|malloc|realloc|format|AppendSuiteTrace|SendMessageW|PostMessageW|SendInput|SetForegroundWindow)\b|std::(?:w?fstream|w?cout)|WriteFile'
        $callPattern='(?<![\w:])(?<name>(?:::)?(?:[A-Za-z_]\w*::)*[A-Za-z_]\w*)\s*\('
        $allowedCallbackCalls=@('if','std::ranges::any_of','starts_with','size','std::min','GetTickCount64','std::copy_n','begin')
        $unreviewedCallbackCalls={param($Text) @([regex]::Matches($Text,$callPattern)|ForEach-Object{$_.Groups['name'].Value}|Where-Object{$_ -cnotin $allowedCallbackCalls}).Count}
        (& $unreviewedCallbackCalls $callback.Value)|Should Be 0
        (& $unreviewedCallbackCalls ($callback.Value.Replace('auto* const capture = currentMenuMetadata;','::UnreviewedObserver(); auto* const capture = currentMenuMetadata;')))|Should Be 1
        $callback.Value|Should Match 'capture->dropped'
        $callback.Value|Should Match 'capture->truncated'
        $body.Value|Should Match 'return owned && readable && ! popupState\.itemTexts\.empty\(\) && selected == static_cast<int>\(viewMapping->visualIndex\)'
        $readiness='(?s)const bool hoverReady = traceMenuState\(L"before-first-hover", initialPopup\);\s*firstHoverReady\.store\(hoverReady, std::memory_order_release\);\s*if \(! hoverReady\)\s*return;'
        $move='PostMessageW\(menuBarWindow, WM_MOUSEMOVE, 0, MAKELPARAM\(livePluginsClientPoint\.x, livePluginsClientPoint\.y\)\)'
        $leave='PostMessageW\(menuBarWindow, WM_MOUSELEAVE, 0, 0\)'
        $hasGuardedQueue={
            param($Text)
            $gate=[regex]::Match($Text,$readiness)
            if (! $gate.Success) { return $false }
            # Earlier View-open mouseleave is separate; bind only the Plugins hover branches after readiness.
            $hoverBranches=$Text.Substring($gate.Index+$gate.Length)
            $moves=@([regex]::Matches($hoverBranches,$move));$leaves=@([regex]::Matches($hoverBranches,$leave))
            return $moves.Count -eq 1 -and $leaves.Count -eq 1
        }
        (& $hasGuardedQueue $body.Value)|Should Be $true
        $withoutReadiness=[regex]::Replace($body.Value,'if \(! hoverReady\)\s*return;','')
        (& $hasGuardedQueue $withoutReadiness)|Should Be $false
        (& $hasGuardedQueue ($body.Value.Replace('PostMessageW(menuBarWindow, WM_MOUSEMOVE','PostMessageW(initialPopup, WM_MOUSEMOVE')))|Should Be $false
        (& $hasGuardedQueue ($body.Value.Replace('PostMessageW(menuBarWindow, WM_MOUSELEAVE','PostMessageW(initialPopup, WM_MOUSELEAVE')))|Should Be $false
        (& $hasGuardedQueue ($body.Value.Replace('MAKELPARAM(livePluginsClientPoint.x, livePluginsClientPoint.y)','MAKELPARAM(viewClientPoint.x, viewClientPoint.y)')))|Should Be $false
        $body.Value|Should Match 'replacementPopupClosed'
        $body.Value|Should Match 'hoverViaMouseLeaveRefresh'
    }
}

Describe 'Commands boundary observation and clipboard source contracts' {
    It 'keeps the narrow window observation metadata-only with explicit unavailable identity' {
        $source = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp'
        $capture = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\] CommandsWindowObservation CaptureCommandsWindowObservation\(HWND window\) noexcept\s*\{.*?^\}')
        $describe = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\] std::wstring DescribeCommandsWindowObservation\([^\r\n]+\)\s*\{.*?^\}')
        $capture.Success | Should Be $true
        $describe.Success | Should Be $true
        $capture.Value | Should Match 'result\.window\s*=\s*window;'
        $capture.Value | Should Match 'GetWindowThreadProcessId\(window,\s*&result\.process\)'
        $capture.Value | Should Match 'GetClassNameW\(window,\s*result\.className\.data\(\)'
        $capture.Value | Should Match 'GetSystemTimePreciseAsFileTime\(&utc\)'
        $capture.Value | Should Match 'result\.monotonicMs\s*=\s*GetTickCount64\(\)'
        $capture.Value | Should Match '(?s)if \(! result\.valid\).*?result\.identityError\s*=\s*ERROR_INVALID_WINDOW_HANDLE;.*?result\.classError\s*=\s*ERROR_INVALID_WINDOW_HANDLE;.*?return result;'
        $describe.Value | Should Match 'identityAvailable=\{\}.*classAvailable=\{\}.*classError=\{\}'
        $describe.Value | Should Match 'value\.thread != 0u'
        $describe.Value | Should Match 'value\.classAvailable \? value\.className\.data\(\) : L"<unavailable>"'
        $describe.Value | Should Match 'utcFileTime100ns=\{\},monotonicMs=\{\}'

        # This is the reviewed Commands-local variant: allow only synchronous metadata reads,
        # diagnostic last-error bookkeeping and control syntax, not the broader desktop sampler.
        $allowedCalls = @('CaptureCommandsWindowObservation', 'if', 'GetSystemTimePreciseAsFileTime', 'GetTickCount64',
            'IsWindow', 'SetLastError', 'GetWindowThreadProcessId', 'GetClassNameW', 'GetLastError', 'data', 'size')
        $callPattern = '(?<![\w:])(?<name>(?:::)?(?:[A-Za-z_]\w*::)*[A-Za-z_]\w*)\s*\('
        # Supported lexical call forms only; this guard does not parse arbitrary C++ syntax.
        foreach ($counterfactual in @(
            @{ Source='SomeHelper()'; Name='SomeHelper' },
            @{ Source='SomeNamespace::SomeHelper()'; Name='SomeNamespace::SomeHelper' },
            @{ Source='::SomeHelper()'; Name='::SomeHelper' },
            @{ Source='::SomeNamespace::SomeHelper()'; Name='::SomeNamespace::SomeHelper' },
            @{ Source='object.SomeHelper()'; Name='SomeHelper' },
            @{ Source='object->SomeHelper()'; Name='SomeHelper' }
        )) {
            $unreviewedCalls = @([regex]::Matches($counterfactual.Source, $callPattern) | ForEach-Object { $_.Groups['name'].Value })
            $unreviewedCalls.Count | Should Be 1
            $unreviewedCalls[0] | Should Be $counterfactual.Name
            @($unreviewedCalls | Where-Object { $_ -cnotin $allowedCalls }).Count | Should Be 1
        }
        $calls = @([regex]::Matches($capture.Value, $callPattern) | ForEach-Object { $_.Groups['name'].Value })
        @($calls | Where-Object { $_ -cnotin $allowedCalls }).Count | Should Be 0
        $describeCalls = @([regex]::Matches($describe.Value, $callPattern) | ForEach-Object { $_.Groups['name'].Value })
        @($describeCalls | Where-Object { $_ -cnotin @('DescribeCommandsWindowObservation', 'std::format', 'data') }).Count | Should Be 0
        $adapter = $capture.Value + $describe.Value
        $adapter | Should Not Match '\b(?:GetCursorPos|GetPhysicalCursorPos|GetLastInputInfo|GetKeyboardState|GetKeyState|GetAsyncKeyState|GetRawInputData|SetCursorPos|SetPhysicalCursorPos|SendInput|mouse_event|keybd_event|ClipCursor|SetForegroundWindow|RequestForegroundWindow|SetActiveWindow|SetFocus|AttachThreadInput|SetWinEventHook|CaptureDesktopState|GetWindowText[AW]?|GetWindowTextLength[AW]?|SendMessage[AW]?|PostMessage[AW]?)\s*\('
    }

    It 'compares and reports the same captured foreground HWND at settling refusal' {
        $source = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp'
        $start = $source.IndexOf('[[nodiscard]] bool PrepareMainWindowForIsolatedUiCase')
        $next = $source.IndexOf('void FocusFolderViewPane', $start)
        $start | Should BeGreaterThan -1
        $next | Should BeGreaterThan $start
        $helper = $source.Substring($start, $next - $start)
        $helper | Should Match 'foregroundBeforeObservation\s*=\s*CaptureCommandsWindowObservation\(GetForegroundWindow\(\)\)'
        $helper | Should Match 'foregroundAfterObservation\s*=\s*CaptureCommandsWindowObservation\(GetForegroundWindow\(\)\)'
        $helper | Should Match 'settledForeground\s*=\s*CaptureCommandsWindowObservation\(GetForegroundWindow\(\)\)'
        $helper | Should Match 'expectedSettledForeground\s*=\s*CaptureCommandsWindowObservation\(inputWindow\)'
        $helper | Should Match 'const bool foregroundOwned\s*=\s*settledForeground\.window == inputWindow;'
        $helper | Should Match '(?s)state\.Require\(foregroundOwned,.*?stage=settled-validation; current.*?DescribeCommandsWindowObservation\(settledForeground\).*?DescribeCommandsWindowObservation\(expectedSettledForeground\)'
        $helper | Should Match 'stage=before-admission.*stage=after-admission'
        $helper | Should Not Match 'state\.Require\(GetForegroundWindow\(\)\s*=='
        ([regex]::Matches($helper, 'WaitForFolderViewPaneFocus\(')).Count | Should Be 2
        $helper | Should Match 'settleAttempt < 3u'
    }

    It 'requires clear and quiet setup before one copy attempt and stops dependent checks' {
        $source = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.BatchRename.cpp'
        $case = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\] bool TestBatchRenameWindowPreviewContextMenuCopiesRows\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $case.Success | Should Be $true
        $action = [regex]::Match($case.Value, '(?s)const auto expectCopy\s*=.*?\r?\n    \};')
        $action.Success | Should Be $true
        $clear = $action.Value.IndexOf('ClearClipboardContents(batchWindow, &clearedAndQuiet, &setup)')
        $prerequisite = [regex]::Match($action.Value, '(?s)if \(! state\.Require\(clearedAndQuiet,.*?\r?\n\s+return false;')
        $prerequisite.Success | Should Be $true
        $clear | Should BeGreaterThan -1
        $prerequisite.Index | Should BeGreaterThan $clear
        $copy = $action.Value.IndexOf('DebugCopyBatchRenameWindowPreview(kind, rowIndex)')
        $copy | Should BeGreaterThan ($prerequisite.Index + $prerequisite.Length)
        ([regex]::Matches($action.Value, '\bDebugCopyBatchRenameWindowPreview\s*\(')).Count | Should Be 1
        $action.Value | Should Not Match '\b(?:for|while|do)\s*(?:\(|\{)|\bgoto\b|\bexpectCopy\s*\('
        $failedCopy = [regex]::Match($action.Value, '(?s)if \(! state\.Require\(commandSucceeded,.*?\r?\n\s+return false;')
        $failedCopy.Success | Should Be $true
        $failedCopy.Index | Should BeGreaterThan $copy
        $action.Value.IndexOf('ReadClipboardUnicodeText(batchWindow, &readProbe)') | Should BeGreaterThan ($failedCopy.Index + $failedCopy.Length)
        $case.Value | Should Match '(?s)if \(! expectCopy\(BatchRenameDebugPreviewCopyKind::OriginalName,.*?\|\|\s*! expectCopy\(BatchRenameDebugPreviewCopyKind::NewName,.*?\|\|\s*! expectCopy\(BatchRenameDebugPreviewCopyKind::SourcePath,.*?\r?\n\s+return false;'
        $case.Value | Should Match '(?s)if \(! expectCopy\(BatchRenameDebugPreviewCopyKind::PreviewRows,.*?\r?\n\s+return false;'

        $settings = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp'
        $clearHelper = [regex]::Match($settings, '(?ms)^void ClearClipboardContents\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $clearHelper.Success | Should Be $true
        $clearHelper.Value | Should Match 'bool\* outClearedAndQuiet = nullptr, ClipboardSetupProbe\* outProbe = nullptr'
        $clearHelper.Value | Should Match '(?s)recordSetup\(L"OpenClipboard", openError, false, false\).*?recordSetup\(L"EmptyClipboard", clearError, false, false\).*?recordSetup\(L"quiet-point", ERROR_SUCCESS, true, false\).*?recordSetup\(L"cleared-and-quiet", ERROR_SUCCESS, true, true\)'
    }

    It 'keeps clipboard diagnostics content-free and identifies the readback source' {
        $source = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.BatchRename.cpp'
        $case = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\] bool TestBatchRenameWindowPreviewContextMenuCopiesRows\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $case.Success | Should Be $true
        $action = [regex]::Match($case.Value, '(?s)const auto expectCopy\s*=.*?\r?\n    \};')
        $action.Success | Should Be $true
        $action.Value | Should Match 'CaptureCommandsClipboardObservation\(\)'
        $action.Value | Should Match 'DescribeCommandsClipboardObservation\(beforeCopy\)'
        $action.Value | Should Match 'DescribeCommandsClipboardObservation\(afterCopy\)'
        $action.Value | Should Match 'readProbe\.readSystemClipboard'
        $action.Value | Should Match 'readProbe\.usedFallback'
        $action.Value | Should Match 'state\.Require\(copied == expected,'
        $action.Value | Should Match 'contents omitted'
        $action.Value | Should Not Match '\bGetLastError\s*\('
        $settings = Get-RSText -Path 'RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp'
        $clipboardCapture = [regex]::Match($settings, '(?ms)^\[\[nodiscard\]\] CommandsClipboardObservation CaptureCommandsClipboardObservation\(\) noexcept\s*\{.*?^\}')
        $clipboardDescribe = [regex]::Match($settings, '(?ms)^\[\[nodiscard\]\] std::wstring DescribeCommandsClipboardObservation\([^\r\n]+\)\s*\{.*?^\}')
        $clipboardCapture.Success | Should Be $true
        $clipboardDescribe.Success | Should Be $true
        $callPattern = '(?<![\w:])(?<name>(?:::)?(?:[A-Za-z_]\w*::)*[A-Za-z_]\w*)\s*\('
        $captureCalls = @([regex]::Matches($clipboardCapture.Value, $callPattern) | ForEach-Object { $_.Groups['name'].Value })
        @($captureCalls | Where-Object { $_ -cnotin @('CaptureCommandsClipboardObservation', 'GetClipboardSequenceNumber',
            'CaptureCommandsWindowObservation', 'GetClipboardOwner', 'GetOpenClipboardWindow') }).Count | Should Be 0
        $describeCalls = @([regex]::Matches($clipboardDescribe.Value, $callPattern) | ForEach-Object { $_.Groups['name'].Value })
        @($describeCalls | Where-Object { $_ -cnotin @('DescribeCommandsClipboardObservation', 'std::format', 'DescribeCommandsWindowObservation') }).Count | Should Be 0
        # Permit content only for its declaration, equality Boolean and character counts. A new
        # logging/formatting argument containing either value must fail this source-only contract.
        $body = $action.Value.Substring($action.Value.IndexOf('{') + 1)
        $withoutSafeUses = $body -replace 'const\s+std::wstring\s+copied\s*=', '' -replace 'copied\s*==\s*expected', '' -replace '\b(?:copied|expected)\.size\(\)', ''
        $withoutSafeUses | Should Not Match '\b(?:copied|expected)\b'
    }
}

Describe 'Hosted ViewerSpace live hover source contracts' {
    It 'keeps the registered hover case first in ordinary and seeded hosted ARM64 Commands' {
        $runner = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'
        $cases = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $runner | Should Match 'kViewerSpaceHoverCacheCase\s*=\s*L"cmd_viewer_space_hover_does_not_rebuild_static_cache"'
        $cases | Should Match 'RunCase\(options, suite, kViewerSpaceHoverCacheCase'
        $order = [regex]::Match($runner, '(?s)executionOrder\s*=\s*SelfTest::BuildSelfTestCaseExecutionOrder\(options, declaredCases\);\s*#if ([^\r\n]*)\r?\n(.*?)#endif')
        $order.Success | Should Be $true
        $order.Groups[1].Value | Should Match 'defined\(_M_ARM64\)\s*&&\s*!\s*defined\(_M_ARM64EC\)'
        $gate = $order.Groups[2].Value
        foreach ($condition in @(
            'options\.caseFilter\.empty\(\)',
            'options\.commandsFamily\.empty\(\)',
            'options\.repeatCount == 1u',
            '"REDSALAMANDER_HOSTED_TEST_DESKTOP"\) == L"default"',
            '"RS_HOSTED_ARM64_STOCK_PREPARATION"\) == L"1"',
            '"RUNNER_ENVIRONMENT"\) == L"github-hosted"'
        )) {
            $gate | Should Match $condition
        }
        $gate | Should Not Match 'shuffleSeed'
        $gate | Should Match 'execution\.name == kViewerSpaceHoverCacheCase'
        $gate | Should Match 'rotate\(executionOrder\.begin\(\), hover, std::next\(hover\)\)'
    }

    It 'requires actual ownership before moving the pointer and accepting a tooltip sample' {
        $cases = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $fixture = [regex]::Match($cases, '(?s)bool TestViewerSpaceHoverDoesNotRebuildStaticCache\(.*?(?=\r?\n\[\[nodiscard\]\])')
        $fixture.Success | Should Be $true
        $fixture.Value | Should Match 'GetForegroundWindow\(\) == probe\.hwnd\s*&&\s*isViewerPointerWindow\(WindowFromPoint\(screen\)\)\s*&&\s*SetCursorPos'
        $fixture.Value | Should Match 'isViewerPointerWindow\(actualPointerWindow\)'
        $fixture.Value | Should Match 'actualClient\.x == target\.client\.x\s*&&\s*actualClient\.y == target\.client\.y'
        $fixture.Value | Should Match 'state\.Require\(\s*tooltipPainted\s*&&\s*viewerHasForeground\s*&&\s*pointerHitsViewer\s*&&\s*pointerAtTarget'
        $fixture.Value | Should Match 'inputSamples\.size\(\) == 200u'
    }
}

Describe 'ViewerSpace nonactivating desktop observations' {
    It 'keeps UIA observations and synthetic desktop interference free of physical input writes' {
        $sources = @(
            Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.DesktopObservation.h'
            Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Scope.Tests.ViewerSpaceAnalysisHost.cpp'
        )
        $runner = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $fixture = [regex]::Match($runner, '(?s)bool TestViewerSpaceAnalysisAllowsAmbientDesktopChanges\(\) noexcept\s*\{.*?\r?\n\}')
        $fixture.Success | Should Be $true
        $sources += $fixture.Value
        $lifecycle = [regex]::Match($runner, '(?s)bool TestViewerSpaceLifecycleCaptures\(\) noexcept\s*\{.*?\r?\n\}')
        $lifecycle.Success | Should Be $true
        $sources += $lifecycle.Value
        $lifecycle.Value | Should Not Match 'GetForegroundWindow\(\)\s*==\s*foregroundBefore'
        $lifecycle.Value | Should Match 'guarded-process-owned-events'

        $writePattern = '\b(?:SetCursorPos|SetPhysicalCursorPos|SendInput|mouse_event|keybd_event|ClipCursor|SetForegroundWindow|RequestForegroundWindow|SetActiveWindow|SetFocus|BringWindowToTop|SwitchToThisWindow|AttachThreadInput)\s*\('
        foreach ($source in $sources) {
            $source | Should Not Match $writePattern
            $source | Should Not Match 'NotifyWinEvent\s*\(\s*EVENT_SYSTEM_FOREGROUND'
        }
        $plugin = (Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Plugins\ViewerSpace') -File |
            Where-Object Extension -in '.cpp', '.h' | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw }) -join "`n"
        $plugin | Should Not Match '\b(?:SetCursorPos|SetPhysicalCursorPos|SendInput|mouse_event|keybd_event|ClipCursor)\s*\('
    }

    It 'requires process-filtered foreground evidence and a bounded private event drain' {
        $observer = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.DesktopObservation.h'
        $observer | Should Match 'SetWinEventHook\(\s*EVENT_SYSTEM_FOREGROUND,\s*EVENT_OBJECT_NAMECHANGE,\s*nullptr,\s*OnWinEvent,\s*GetCurrentProcessId\(\),\s*0,\s*WINEVENT_OUTOFCONTEXT\)'
        $observer | Should Match 'ScopedWindowActivationBlocker::IsActiveForCurrentThread\(\)'
        $observer | Should Match 'HWND_MESSAGE'
        $observer | Should Match 'NotifyWinEvent\(EVENT_OBJECT_NAMECHANGE, _sentinel.get\(\), OBJID_WINDOW, CHILDID_SELF\)'
        $observer | Should Match 'observer->_events.Record\(event\)'
        $observer | Should Match 'options\.timeout\s*=\s*std::chrono::milliseconds\(250\)'
        $observer | Should Match 'if \(! drained.conditionMet\)'
        $observer | Should Match 'UnhookWinEvent'
    }

    It 'keeps ambient and negative-control cases in the noninteractive viewer inventory' {
        $runner = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        foreach ($name in @('TestViewerSpaceDesktopObservationContracts', 'TestViewerSpaceAnalysisAllowsAmbientDesktopChanges')) {
            $runner | Should Match ('\{L"' + $name + '", kViewerHarnessDefaultTimeout, TestDesktopInteraction::Noninteractive\}')
        }
        $analysis = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Scope.Tests.ViewerSpaceAnalysisHost.cpp'
        $analysis | Should Not Match 'GetForegroundWindow\(\)\s*==\s*foregroundBefore|cursorAfter\.x\s*!=\s*cursorBefore\.x'
        $analysis | Should Match 'desktop.Finish\(\)'
        $analysis | Should Match 'transient owned activation remains a failure'
    }
}

Describe 'IMAP UIDVALIDITY and single-message delete source contracts' {
    BeforeAll {
        $imapSource = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.Imap.cpp'
        $helpersHeader = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.ImapHelpers.h'
        $helpersSource = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.ImapHelpers.cpp'
    }

    It 'never issues mailbox-wide EXPUNGE and requires UIDPLUS before the mark-expunge-rollback state machine' {
        $imapSource | Should Not Match '(?s)CurlPerformImapCustomRequest\([^;]{0,500},\s*"EXPUNGE"\s*,'
        $imapSource | Should Match 'ImapFetchCapabilities\(conn, capabilities\)'
        $imapSource | Should Match 'ExecuteImapSingleMessageDelete\(capabilities\.uidPlus'
        $imapSource | Should Match 'ImapDeleteCommand::UidExpunge'
        $imapSource | Should Match 'ImapDeleteCommand::RemoveDeletedFlag'
        $helpersSource | Should Match 'if \(! uidPlusAvailable\)[\s\S]{0,120}ERROR_NOT_SUPPORTED'
        $helpersSource | Should Match 'rollbackHr\s*=\s*executor\(context, ImapDeleteCommand::RemoveDeletedFlag'
    }

    It 'carries UIDVALIDITY in listed identity and revalidates it before message fetch or delete' {
        $helpersHeader | Should Match 'struct ImapMessageIdentity[\s\S]*?uidValidity[\s\S]*?uid'
        $imapSource | Should Match 'BuildImapMessageLeafName\(meta\.subject, meta\.from, uidValidity, uid\)'
        $imapSource | Should Match 'TryParseImapMessageIdentityFromLeafName\(leaf, identity\)'
        ([regex]::Matches($imapSource, 'ImapValidateMessageUidValidity\(conn, mailboxPath, delimiter, identity\.uidValidity\)')).Count | Should BeGreaterThan 2
        $helpersSource | Should Match 'ERROR_REVISION_MISMATCH'

        $listing = [regex]::Match(
            $imapSource,
            '(?s)HRESULT\s+ImapReadDirectoryEntries\(.*?(?=HRESULT\s+ReadDirectoryEntries\()').Value
        $listing.Length | Should BeGreaterThan 0
        ([regex]::Matches($listing, 'ImapFetchMailboxStatus\(')).Count | Should Be 1
        $listing.IndexOf('ImapFetchMailboxStatus(') | Should BeLessThan $listing.IndexOf('ImapListMessageUids(')
    }
}

Describe 'Microsoft Drive credential-boundary source contracts' {
    BeforeAll {
        $source = Get-RSText -Path 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.cpp'
    }

    It 'validates Graph and preauthenticated upload targets before credential-bound dispatch' {
        $source | Should Match 'struct ValidatedGraphApiUrl'
        $source | Should Match 'struct ValidatedPreauthenticatedUploadUrl'
        $source | Should Match 'ValidateGraphApiUrl\(rawUrl, graphUrl\)'
        $source | Should Match 'ValidatePreauthenticatedUploadUrl\(\s*rawUploadUrl,\s*mode,\s*uploadUrlOut\s*\)'
        # Streaming and staged sessions both validate into the typed URL before dispatch.
        ([regex]::Matches($source, 'ParseUploadUrl\(\s*sessionResponse\.body,\s*_fileSystem->Mode\(\),\s*_uploadUrl\s*\)')).Count | Should Be 2
        $source | Should Match 'SendPreauthenticatedUploadRequest'
        $source | Should Match 'WINHTTP_DISABLE_REDIRECTS'
        $source | Should Match 'Common::Paging::WideContinuationGuard pager'
        $source | Should Match 'pager\.BeginContinuation\(nextUrl'
        $source | Should Match 'foreign Graph continuation should fail before a second request'
        $source | Should Match 'repeated Graph continuation should fail before a third request'
    }

    It 'keeps bearer values and opaque query values out of diagnostics and serialized header blocks' {
        $source | Should Match 'DescribeHttpRequestTarget'
        $source | Should Match 'SecureClear\(authorizationHeader\)'
        $source | Should Match 'WinHttpAddRequestHeaders'
        $source | Should Not Match 'headerBlock\.append\(L"Authorization:'
        $source | Should Not Match 'headers=''\{\}'''
        $source | Should Not Match 'url=''\{\}'''
        $source | Should Match 'captured diagnostics must not contain the bearer sentinel'
        $source | Should Match 'captured diagnostics must not contain Graph or upload-session query sentinels'
    }
}

Describe 'Preferences settings-backed page source contracts' {
    BeforeAll {
        $dialogSource = Get-RSText -Path 'RedSalamander\Preferences.Dialog.cpp'
        $mouseSource = Get-RSText -Path 'RedSalamander\Preferences.Mouse.cpp'
        $mouseTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'
        $preferencesSpec = Get-RSText -Path 'Specs\UI\UI_PreferencesDialog.md'
        $preferencesSkill = Get-RSText -Path '.agents\skills\build-preferences-pages\SKILL.md'
    }

    It 'keeps Mouse in both manual Preferences projections and verifies live Apply persistence' {
        ([regex]::Matches($dialogSource, 'GetMouseSettingsOrDefault\(state\.baselineSettings\)')).Count | Should BeGreaterThan 1
        ([regex]::Matches($dialogSource, 'GetMouseSettingsOrDefault\(state\.workingSettings\)')).Count | Should BeGreaterThan 1
        $dialogSource | Should Match 'merged\.mouse\s*=\s*state\.workingSettings\.mouse'
        $mouseSource | Should Match 'SetAccessibleName\(focusTitle\)'
        $mouseSource | Should Match 'SetAccessibleName\(terminalTitle\)'
        $mouseTests | Should Match 'shellApplyButtonEnabled'
        $mouseTests | Should Match 'TryLoadSettingsNoRecovery\(L"RedSalamander", persisted\)'
    }

    It 'documents every required draft-to-disk integration layer in the spec and project skill' {
        $preferencesSpec | Should Match 'Every newly surfaced settings section MUST be added to both projections'
        $preferencesSpec | Should Match 'mutates the real visible control'
        $preferencesSkill | Should Match 'IsDirty\(\.\.\.\)'
        $preferencesSkill | Should Match 'SaveSettingsFromDialog\(\.\.\.\)'
        $preferencesSkill | Should Match 'fresh `TryLoadSettingsNoRecovery\(\.\.\.\)`'
    }
}

function Get-RSTestSourceContractFiles {
    $extensions = @('.cpp', '.h', '.hpp', '.ps1')
    $roots = @(
        'RedSalamander\SelfTest',
        'Tests',
        'Tools\Tests'
    )

    foreach ($root in $roots) {
        Get-ChildItem -LiteralPath (Join-Path $repoRoot $root) -Recurse -File |
            Where-Object { $extensions -contains $_.Extension } |
            Where-Object { -not $_.FullName.EndsWith('Tools\Tests\TestHarnessSourceContracts.Tests.ps1', [StringComparison]::OrdinalIgnoreCase) }
    }
}

function Get-RSRelativeTestSourcePath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Root,

        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $getRelativePath = [System.IO.Path].GetMethod('GetRelativePath', [type[]]@([string], [string]))
    if ($null -ne $getRelativePath) {
        return [System.IO.Path]::GetRelativePath($Root, $Path)
    }

    $rootFull = [System.IO.Path]::GetFullPath($Root).TrimEnd('\') + '\'
    $pathFull = [System.IO.Path]::GetFullPath($Path)
    $rootUri = [Uri]::new($rootFull)
    $pathUri = [Uri]::new($pathFull)
    return [Uri]::UnescapeDataString($rootUri.MakeRelativeUri($pathUri).ToString()).Replace('/', '\')
}

Describe 'Test harness source contracts' {
    It 'documents and enforces bounded self-test timeout multipliers' {
        $source = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'

        $source | Should Match 'kSelfTestTimeoutMultiplierMin'
        $source | Should Match 'kSelfTestTimeoutMultiplierMin\s*=\s*0\.1'
        $source | Should Match 'kSelfTestTimeoutMultiplierMax'
        $source | Should Match 'kSelfTestTimeoutMultiplierMax\s*=\s*100\.0'
        $source | Should Match 'std::isfinite'
        $source | Should Match 'std::clamp\(parsed,\s*kSelfTestTimeoutMultiplierMin,\s*kSelfTestTimeoutMultiplierMax\)'
        $source | Should Match 'Clamped --selftest-timeout-multiplier'
        $source | Should Match 'Invalid --selftest-timeout-multiplier'
    }

    It 'keeps scaled self-test timeouts finite and nonzero for nonzero bases' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'

        $source | Should Match 'std::isfinite\(scaled\)'
        $source | Should Match 'baseMs\s*>\s*0u'
        $source | Should Match 'return 1u;'
    }

    It 'waits for runner-native self-test processes by direct process handle' {
        $source = Get-RSText -Path 'Tools\Run-AllTests.ps1'

        $source | Should Match 'function Invoke-RSSelfTestProcess'
        $source | Should Match '\[System\.Diagnostics\.ProcessStartInfo\]::new\(\)'
        $source | Should Match '\$startInfo\.UseShellExecute = \$false'
        $source | Should Match '\$process\.WaitForExit\(\)'
        $source | Should Not Match 'Start-Process -FilePath \$sc\.Path'
    }

    It 'keeps foreground admission diagnostics in the Commands failure summary' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $failure = [regex]::Match($source, '(?s)if \(! activated \|\| foregroundAfter != inputWindow\).*?state\.Require\(false,.*?\);')
        $failure.Success | Should Be $true
        foreach ($field in @('stage', 'win32Error', 'heldKey', 'sentInputCount', 'foregroundRequestAccepted',
                'activationGuardEvaluated', 'activationGuardPassed', 'foregroundRequestAttempted',
                'activationTargetThread', 'activationTargetProcess', 'activationWarningValid',
                'activationWarningVisible', 'activationWarningThread', 'activationWarningProcess')) {
            $failure.Value | Should Match ([regex]::Escape('admission.' + $field))
        }
        $source | Should Match 'TryActivateOwnedWindow\(inputWindow, false, &admission\)'
        $warning = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.DirectedSelfTestInputWarning.h'
        $warning | Should Match '(?s)foregroundRequestAttempted\s*=\s*true;\s*foregroundRequestAccepted\s*=\s*Common::RequestForegroundWindow\(target\)'
        $warning | Should Match '(?s)directActivated\s*=\s*request\.Activate\(\);\s*observed\.directAttempt\s*=\s*request\.attempt'
        $warning | Should Match '(?s)if \(! request\.handled\)\s*return false;\s*observed\.hotkeyAttempt\s*=\s*request\.attempt'
        $warning | Should Match '(?s)blockerActiveBeforeRequest\s*=\s*ScopedWindowActivationBlocker::IsActiveForCurrentThread\(\);\s*foregroundRequestAttempted\s*=\s*true;\s*foregroundRequestAccepted\s*=\s*Common::RequestForegroundWindow\(target\)'
        $warning | Should Match '(?s)bool Activate\(\) noexcept\s*\{\s*attempt\s*=\s*\{\};\s*activationGuardPassed\s*=\s*false;'
        $failure.Value | Should Match 'traceAttempt\(L"direct", admission\.directAttempt\)'
        $failure.Value | Should Match 'traceAttempt\(L"hotkey", admission\.hotkeyAttempt\)'
        foreach ($field in @('lastInputKnown', 'lastInputTick', 'requestTick', 'threadId', 'guiKnown', 'guiError', 'desktopKnown', 'desktopError',
                'hwndActive', 'hwndFocus', 'hwndMenuOwner', 'hwndMoveSize')) {
            $failure.Value | Should Match ([regex]::Escape($field))
        }
    }

    It 'keeps repeated shuffle qualification manual and separate from the PR gate' {
        $nightly = Get-RSText -Path '.github\workflows\nightly-flake.yml'
        $ci = Get-RSText -Path '.github\workflows\ci.yml'

        $nightly | Should Not Match '(?m)^  (schedule|push|pull_request):'
        $nightly | Should Match 'workflow_dispatch:'
        $nightly | Should Match '(?m)^"on":\r?\n\s+workflow_dispatch:\s*$'
        $nightly | Should Not Match '(?m)^\s+(?:schedule|pull_request|push):'
        $nightly | Should Match 'REDSALAMANDER_TEST_ROOT'
        $nightly | Should Match 'Run-AllTests\.ps1\s+-Suite\s+All'
        $nightly | Should Match '-SelfTestRepeat\s+5'
        $nightly | Should Match '-SelfTestShuffleSeed\s+\$seed'
        $nightly | Should Match '-ClassifyFailures'
        $nightly | Should Match 'selftest-artifacts-nightly-shuffle'
        $ci | Should Not Match '-SelfTestRepeat\s+5'
        $ci | Should Not Match 'selftest-artifacts-nightly-shuffle'
    }

    It 'separates ViewerPE read-only desktop observation from restoration write authority' {
        $source = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $observation = [regex]::Match($source,
            '(?ms)^\[\[nodiscard\]\] constexpr bool IsViewerHarnessDesktopAlreadyRestored\b.*?^\}')

        $observation.Success | Should Be $true
        $observation.Value | Should Match 'IsViewerHarnessDesktopIdentityStable'
        $observation.Value | Should Not Match 'SetForegroundWindow|SetFocus|AttachThreadInput'
        $source | Should Match 'GetWindowThreadProcessId\(previousGui\.hwndFocus,\s*&previousFocusPid\)'
        $source | Should Match 'savedIdentityValid\s*=\s*savedObservationIdentityValid\s*&&\s*ViewerHarnessFocusSharesForegroundThread\(capturedIdentity\)'
        $source | Should Match 'savedIdentityValid\s*&&\s*inputUnchanged\s*&&\s*permittedForeground'
        $source | Should Not Match 'AttachThreadInput\s*\('
        $source | Should Match '\{L"TestViewerHarnessDesktopObservationDoesNotGrantRestoration", kViewerHarnessDefaultTimeout, TestDesktopInteraction::Noninteractive\}'
    }

    It 'gives ViewerPETests nested shell churn its own timeout budget' {
        $source = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'

        $source | Should Match 'kViewerHarnessDefaultTimeout\s*=\s*120000ms'
        $source | Should Match 'kViewerShellComboLongRunTimeout\s*=\s*600000ms'
        $source | Should Match 'kViewerShellComboLongRunTimeout\s*>\s*kViewerHarnessDefaultTimeout'
        $source | Should Match 'TestViewerShellComboHostsLongRunOpenCloseStayStable",\s*kViewerShellComboLongRunTimeout'
    }

    It 'keeps ViewerVLC dependency loading isolated from the process DLL directory' {
        $source = Get-RSText -Path 'Plugins\ViewerVLC\ViewerVLC.cpp'

        $source | Should Not Match 'SetDllDirectoryW|GetDllDirectoryW|AddDllDirectory|RemoveDllDirectory'
        $source | Should Not Match 'SearchPathW'
        $source | Should Not Match 'GetEnvironmentVariableW'
        $source | Should Match 'FOLDERID_ProgramFiles'
        $source | Should Match 'FOLDERID_ProgramFilesX86'
        $source | Should Match 'kVlcModuleLoadFlags\s*=\s*LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR\s*\|\s*LOAD_LIBRARY_SEARCH_DEFAULT_DIRS'
        ([regex]::Matches($source, 'LoadLibraryExW\(dllPath\.c_str\(\),\s*nullptr,\s*kVlcModuleLoadFlags\)')).Count | Should Be 1
    }

    It 'keeps ViewerVLC probing, loader fallback, drawable teardown, and option boundaries safe' {
        $source = Get-RSText -Path 'Plugins\ViewerVLC\ViewerVLC.cpp'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $commands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $startPlayback = [regex]::Match($source, 'bool\s+ViewerVLC::StartPlayback\([\s\S]*?\n\}')
        $submitFailure = [regex]::Match($source, 'if\s*\(queued\s*==\s*0\)[\s\S]{0,1800}?\n\s*\}')

        $startPlayback.Success | Should Be $true
        $startPlayback.Value | Should Not Match 'AutoDetectVlcInstallDir|IsVlcInstallDir|SearchPathW|LoadLibraryExW|LoadVlcState|filesystem::exists|filesystem::is_regular_file'
        $submitFailure.Success | Should Be $true
        $submitFailure.Value | Should Not Match 'LoadLibraryExW|LoadVlcState|libvlc_new'
        $source | Should Match 'work->config\s*=\s*_config'
        $source | Should Match 'BuildVlcLoadSpec\(work->config'
        $source | Should Match 'IDS_VIEWERVLC_DETAILS_ASYNC_SUBMIT_FAILED'
        $source | Should Match 'result->windowIdentity\s*==\s*_windowIdentity'
        ([regex]::Matches($source, 'result->moduleKeepAlive\s*=\s*AcquireModuleReferenceFromAddress')).Count | Should Be 2
        $source | Should Match 'CreateThreadpoolWork\(&ViewerVLC::VlcCleanupDispatcherCallback'
        $source | Should Match 'SubmitThreadpoolWork\(_cleanupDispatcherWork\.get\(\)\)'
        $source | Should Match 'SendMessageTimeoutW\(hwnd[\s\S]{0,300}kViewerVlcAsyncFallbackReady'
        $source | Should Match 'key\.size\(\)\s*>\s*3u\s*&&\s*EqualsAsciiIgnoreCase\(key\.substr\(0u,\s*3u\),\s*"no-"\)[\s\S]{0,160}key\.remove_prefix\(3u\)'
        $source | Should Match '"logfile"[\s\S]{0,100}"file-logging"[\s\S]{0,100}"pidfile"'
        $source | Should Not Match '~VlcAsyncLoadResult\(\)[\s\S]{0,300}libvlc_media_player_stop'
        $source | Should Match 'RecordAsyncFallbackCompletion'
        $source | Should Match 'kViewerVlcAsyncFallbackReady'
        $source | Should Match 'load-post-fallback-terminal'
        $source | Should Match 'cleanup-post-fallback-terminal'
        $source | Should Not Match 'libvlc_media_player_set_hwnd\([^\r\n]*nullptr'
        $source | Should Match 'ShowWindow\(_hVideo\.get\(\),\s*SW_HIDE\)'
        $source | Should Match 'work->state\s*=\s*std::move\(state\)'
        $source | Should Match '_pendingCloseCleanupCount\s*!=\s*0'
        $source | Should Match '_destroyingAfterCleanup\s*=\s*true[\s\S]{0,200}_hWnd\.reset\(\)'
        $source | Should Match 'IsValidVlcModuleToken'
        $source | Should Match 'IsDangerousVlcExtraOption'
        $tests | Should Match 'loader-submit failure never runs loader work synchronously'
        $tests | Should Match 'retains parent and video HWND identities'
        $tests | Should Match 'assigns a new identity to every reopened window'
        $tests | Should Match 'load-completion post failure reaches the identity-bound terminal UI fallback'
        $tests | Should Match 'close-completion post failure drained through the identity-bound UI fallback'
        $tests | Should Match 'pre-created dispatcher drains cleanup after an injected allocation failure'
        $tests | Should Match 'pre-created dispatcher drains cleanup after an injected submit failure'
        $tests | Should Match 'forced parent destruction does not wait for delayed cleanup'
        $tests | Should Match 'unloads after the HWND-independent dispatcher completes stop/release'
        $commands | Should Match 'retirementDeadline\s*=\s*std::chrono::steady_clock::now\(\)\s*\+\s*SelfTest::Scale\(30''000ms\)'
        $commands | Should Match 'retirementVlcSnapshot\.cleanupCompletions'
        $commands | Should Match 'retirementVlcSnapshot\.deferredCleanupCount'
    }

    It 'bounds multi-plugin metadata before host indexing and reference-counts shared localization owners' {
        $factoryHeader = Get-RSText -Path 'Common\PlugInterfaces\Factory.h'
        $factoryImpl = Get-RSText -Path 'Common\PlugInterfaces\FactoryImpl.h'
        $viewerManager = Get-RSText -Path 'RedSalamander\ViewerPluginManager.cpp'
        $fileSystemManager = Get-RSText -Path 'RedSalamander\FileSystemPluginManager.cpp'
        $localization = Get-RSText -Path 'Common\Common\LocalizationManager.cpp'
        $pluginTests = Get-RSText -Path 'Tests\PluginContractTests\PluginContract.Tests.Runner.cpp'
        $localizationTests = Get-RSText -Path 'Tests\LocalizationTests\Localization.Tests.Runner.cpp'

        $factoryHeader | Should Match 'kMaxEnumeratedPluginsPerModule\s*=\s*256u'
        $factoryHeader | Should Match 'return\s+metaData\s*!=\s*nullptr\s*&&\s*IsValidEnumeratedPluginCount\(count\)'
        $factoryImpl | Should Match 'entries\.size\(\)\s*>\s*kMaxEnumeratedPluginsPerModule'
        $factoryImpl | Should Match 'reinterpret_cast<std::uintptr_t>\(currentMetaData\)\s*!=\s*expectedAddress'

        foreach ($manager in @($viewerManager, $fileSystemManager)) {
            $manager | Should Match 'std::filesystem::directory_iterator\s+item\(optionalDir,\s*ec\)'
            $manager | Should Match 'while\s*\(!\s*ec\s*&&\s*item\s*!=\s*end\)'
            $manager | Should Match 'item\.increment\(ec\)'
            $manager | Should Not Match 'for\s*\([^\r\n]*std::filesystem::directory_iterator\(optionalDir,\s*ec\)'
            $manager | Should Match 'IsValidEnumeratedPluginRange\(metaData,\s*count\)'
        }

        $fileSystemManager | Should Match 'if\s*\(!\s*IsValidEnumeratedPluginRange\(metaData,\s*count\)\)[\s\S]{0,700}result\.entries\.reserve\(count\)'
        $viewerManager | Should Match 'if\s*\(!\s*IsValidEnumeratedPluginRange\(metaData,\s*count\)\)[\s\S]{0,900}for\s*\(unsigned int i\s*=\s*0;\s*i\s*<\s*count;\s*\+\+i\)'

        $localization | Should Match 'size_t\s+registrationCount\s*=\s*1u'
        $localization | Should Match 'existing->second\.registrationCount\s*==\s*\(std::numeric_limits<size_t>::max\)\(\)'
        $localization | Should Match '\+\+existing->second\.registrationCount'
        $localization | Should Match 'existing->second\.registrationCount\s*>\s*1u[\s\S]{0,120}--existing->second\.registrationCount'
        $localization | Should Match 'OrdinalString::EqualsNoCase\(existing->second\.moduleName,\s*ownerName\)'

        $pluginTests | Should Match 'IsValidEnumeratedPluginCount\(kMaxEnumeratedPluginsPerModule\)'
        $pluginTests | Should Match 'factory enumeration rejects a producer count above the ABI maximum'
        $pluginTests | Should Match 'factory enumeration rejects non-contiguous producer metadata'
        $localizationTests | Should Match 'TestNestedResourceOwnerRegistrationKeepsSatelliteUntilLastRelease'
        $localizationTests | Should Match 'first unregister keeps the shared module resource owner registered'
    }

    It 'keeps viewer threadpool module pins alive through the callback return boundary' {
        $callbackFiles = @(
            @{ Path = 'Plugins\ViewerPE\ViewerPE.cpp'; ExpectedCallbacks = 1 },
            @{ Path = 'Plugins\ViewerWeb\ViewerWeb.cpp'; ExpectedCallbacks = 2 },
            @{ Path = 'Plugins\ViewerImgRaw\ViewerImgRaw.Decode.cpp'; ExpectedCallbacks = 2 },
            @{ Path = 'Plugins\ViewerImgRaw\ViewerImgRaw.Export.cpp'; ExpectedCallbacks = 1 },
            @{ Path = 'Plugins\ViewerText\ViewerText.cpp'; ExpectedCallbacks = 1 },
            @{ Path = 'Plugins\ViewerText\ViewerText.Text.cpp'; ExpectedCallbacks = 1 },
            @{ Path = 'Plugins\ViewerVLC\ViewerVLC.cpp'; ExpectedCallbacks = 2 },
            @{ Path = 'Plugins\ViewerSqlite\ViewerSqlite.cpp'; ExpectedCallbacks = 1 },
            @{ Path = '.agents\skills\plugin-callbacks\SKILL.md'; ExpectedCallbacks = 1 }
        )

        foreach ($callbackFile in $callbackFiles) {
            $source = Get-RSText -Path $callbackFile.Path
            $submitCount = ([regex]::Matches($source, 'TrySubmitThreadpoolCallback\s*\(')).Count
            $returnTransferCount = ([regex]::Matches(
                    $source,
                    'TransferModulePinToCallbackReturn\s*\(\s*instance\s*,\s*[A-Za-z_][A-Za-z0-9_]*->moduleKeepAlive\s*\)')).Count

            $submitCount | Should Be $callbackFile.ExpectedCallbacks
            $returnTransferCount | Should Be $callbackFile.ExpectedCallbacks
        }

        $helpersSource = Get-RSText -Path 'Common\Helpers.h'
        $helpersSource | Should Match 'TransferModulePinToCallbackReturn[\s\S]{0,400}FreeLibraryWhenCallbackReturns\(instance,\s*modulePin\.release\(\)\)'

        $vlcSource = Get-RSText -Path 'Plugins\ViewerVLC\ViewerVLC.cpp'
        $vlcSource | Should Match 'VlcCleanupDispatcherCallback[\s\S]{0,800}TransferModulePinToCallbackReturn\(instance,\s*callbackPin\)'
    }

    It 'rejects viewer async work without module pins and impossible provider read counts' {
        $web = Get-RSText -Path 'Plugins\ViewerWeb\ViewerWeb.cpp'
        $imgRawDecode = Get-RSText -Path 'Plugins\ViewerImgRaw\ViewerImgRaw.Decode.cpp'
        $pe = Get-RSText -Path 'Plugins\ViewerPE\ViewerPE.cpp'

        ([regex]::Matches($web, 'AcquireModuleReferenceFromAddress\(&kViewerWebModuleAnchor\)')).Count | Should Be 2
        $web | Should Match 'ctx->moduleKeepAlive\s*=\s*AcquireModuleReferenceFromAddress\(&kViewerWebModuleAnchor\);\s*if\s*\(!\s*ctx->moduleKeepAlive\)'
        $web | Should Match 'work->moduleKeepAlive\s*=\s*AcquireModuleReferenceFromAddress\(&kViewerWebModuleAnchor\);\s*if\s*\(!\s*work->moduleKeepAlive\)'

        ([regex]::Matches($imgRawDecode, 'AcquireModuleReferenceFromAddress\(&kViewerImgRawModuleAnchor\)')).Count | Should Be 2
        ([regex]::Matches($imgRawDecode, 'if\s*\(!\s*ctx->moduleKeepAlive\)')).Count | Should Be 2
        $imgRawDecode | Should Match 'Failed to pin the plugin module for async open'
        $imgRawDecode | Should Match 'failAsyncSubmission\(\)'
        $pe | Should Match 'if\s*\(read\s*>\s*want\)\s*\{[\s\S]{0,240}ERROR_INVALID_DATA'
    }

    It 'keeps ViewerImgRaw main decode scheduling bounded, exact, terminal, and ordered' {
        $source = Get-RSText -Path 'Plugins\ViewerImgRaw\ViewerImgRaw.Decode.cpp'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'

        $source | Should Match 'struct\s+ViewerImgRaw::AsyncOpenSchedulerState[\s\S]{0,900}std::unique_ptr<AsyncOpenRequest>\s+pending'
        $source | Should Match 'bool\s+workerActive\s*=\s*false'
        $source | Should Match 'uint64_t\s+replacedPendingCount\s*=\s*0u'
        $source | Should Match 'viewer\.imgraw\.open\.queue\.replaced_count'
        $source | Should Match 'scheduler->pending\s*=\s*std::move\(request\)'
        $source | Should Match 'reader->Seek\(0,\s*FILE_BEGIN,\s*&pos\)'
        $source | Should Match 'FAILED\(seekHr\)\s*\|\|\s*pos\s*!=\s*0u'
        $source | Should Match 'if\s*\(got\s*==\s*0\)[\s\S]{0,220}ERROR_HANDLE_EOF'
        $source | Should Match 'trailingRead\s*!=\s*0u'
        $source | Should Match 'terminalFallbackPending\.store\(true,\s*std::memory_order_release\)'
        $source | Should Match 'PollAsyncOpenTerminalFallback'
        $source | Should Match '_debugLastPreviewApplyOrdinal\s*=\s*applyOrdinal'
        $source | Should Match '_debugLastFinalApplyOrdinal\s*=\s*applyOrdinal'

        ([regex]::Matches($tests, 'TestViewerImgRawLatestWinsExactReaderAndCloseSafety')).Count | Should Be 4
        ([regex]::Matches($tests, 'TestViewerImgRawEmbeddedThumbnailTerminalSequencing')).Count | Should Be 4
        $tests | Should Match 'lastPreviewApplyOrdinal\s*<\s*resource\.lastFinalApplyOrdinal'
        $tests | Should Match 'blockedViewer->SetCallback\(nullptr,\s*nullptr\)'
        $tests | Should Match 'callback-return module pin unloads only after blocked work returns'
    }

    It 'keeps ViewerWeb security setup fail-closed and teardown outside DllMain' {
        $source = Get-RSText -Path 'Plugins\ViewerWeb\ViewerWeb.cpp'
        $header = Get-RSText -Path 'Plugins\ViewerWeb\ViewerWeb.h'
        $dllMain = Get-RSText -Path 'Plugins\ViewerWeb\dllmain.cpp'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'

        $header | Should Match '\[\[nodiscard\]\]\s+HRESULT\s+ConfigureWebViewSettings\(\)\s+noexcept'
        $source | Should Match 'HRESULT\s+ViewerWeb::ConfigureWebViewSettings\(\)\s+noexcept'
        $source | Should Match 'HRESULT\s+hr\s*=\s*settings->put_IsScriptEnabled'
        $source | Should Match 'hr\s*=\s*settings->put_IsWebMessageEnabled'
        $source | Should Match 'hr\s*=\s*settings->put_AreDevToolsEnabled'
        $source | Should Not Match 'static_cast<void>\(settings->put_(IsScriptEnabled|IsWebMessageEnabled|AreDevToolsEnabled)'

        $source | Should Match 'securityHr\s*=\s*_webView->add_NavigationStarting'
        $source | Should Match 'securityHr\s*=\s*_webView->add_FrameNavigationStarting'
        $source | Should Match 'securityHr\s*=\s*_webView->add_NewWindowRequested'
        $source | Should Match 'securityHr\s*=\s*_webView->add_WebResourceRequested'
        $source | Should Match 'securityHr\s*=\s*[\r\n\s]*_webView->AddWebResourceRequestedFilter'
        $source | Should Match 'if\s*\(FAILED\(securityHr\)\)\s*\{\s*return failSecuritySetup\(securityHr\)'
        $source | Should Match 'failInternalRequest[\s\S]{0,500}DiscardWebView2\(\)'
        $source | Should Match 'FAILED\(installResponseHr\)\s*\?\s*failInternalRequest\(installResponseHr\)'
        $source | Should Match 'const HRESULT cancelHr\s*=\s*args->put_Cancel\(TRUE\)'
        $source | Should Match 'const HRESULT handledHr\s*=\s*args->put_Handled\(TRUE\)'
        $source | Should Match 'if\s*\(FAILED\(cancelHr\)\)[\s\S]{0,700}DiscardWebView2\(\)'
        $source | Should Match 'if\s*\(FAILED\(handledHr\)\)[\s\S]{0,700}DiscardWebView2\(\)'

        ([regex]::Matches($source, 'reader->Read\(')).Count | Should Be 2
        ([regex]::Matches($source, 'ViewerWebSecurity::IsProviderReadCountValid\(')).Count | Should Be 2
        ([regex]::Matches($source, '(?:const HRESULT readHr|const HRESULT copyHr)\s*=\s*ReadProviderExactly\(')).Count | Should Be 4
        $source | Should Match 'g_activeAsyncWorkerCount\.fetch_add\(1u,\s*std::memory_order_acq_rel\)'
        $source | Should Match 'g_activeAsyncWorkerCount\.fetch_sub\(1u,\s*std::memory_order_acq_rel\)'
        $source | Should Match 'g_liveComCallbackCount\.fetch_add\(1u,\s*std::memory_order_relaxed\)'
        $source | Should Match 'g_comCallbackReleaseEpoch\.fetch_add\(1u,\s*std::memory_order_release\)[\s\S]{0,160}g_liveComCallbackCount\.fetch_sub'
        $source | Should Match 'callbackOwnerThread\s*!=\s*0u\s*&&\s*callbackOwnerThread\s*!=\s*GetCurrentThreadId\(\)'
        $source | Should Match 'if\s*\(releaseEpoch\s*!=\s*observedEpoch\)[\s\S]{0,220}return false'
        $dllMain | Should Not Match 'reason\s*==\s*DLL_PROCESS_DETACH'
        $dllMain | Should Not Match 'ResetSharedEnvironment\s*\('
        $tests | Should Match 'ViewerWeb provider Read failure reaches a terminal UI state'
        $tests | Should Match 'ViewerWeb locked destination preserves every pre-existing byte'
        $tests | Should Match 'ViewerWeb callback release epoch requires a later quiescent unload observation'
        $tests | Should Match 'ViewerWeb Save As worker keeps its DLL mapped after the caller releases the module handle'
        $tests | Should Match 'ViewerWeb module unloads only after the blocked Save As callback returns'
    }

    It 'keeps ViewerPE reader commitments exact and current terminal delivery recoverable' {
        $source = Get-RSText -Path 'Plugins\ViewerPE\ViewerPE.cpp'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'

        $source | Should Match 'reader->Seek\(0,\s*FILE_BEGIN,\s*&position\)'
        $source | Should Match 'FAILED\(hr\)\s*\|\|\s*position\s*!=\s*0u'
        $source | Should Match 'if\s*\(read\s*==\s*0\)[\s\S]{0,220}ERROR_HANDLE_EOF'
        $source | Should Match 'if\s*\(offset\s*!=\s*bytes\.size\(\)\)'
        $source | Should Match 'trailingRead\s*>\s*1u\s*\|\|\s*trailingRead\s*!=\s*0u'
        $source | Should Match 'terminalFallbackRequestId\.store\(requestId,\s*std::memory_order_release\)'
        $source | Should Match 'SetTimer\(hwnd,\s*kAsyncParseFallbackTimerId'
        $source | Should Match 'PollAsyncParseTerminalFallback'
        $tests | Should Match 'ViewerPeDebugAsyncFault::ResultAllocation'
        $tests | Should Match 'ViewerPeDebugAsyncFault::PayloadPost'
        $tests | Should Match 'rejects premature EOF before the committed GetSize byte count'
        $tests | Should Match 'rejects bytes beyond the committed GetSize byte count'
        $tests | Should Match 'rejects Read counts larger than the requested buffer'
    }

    It 'keeps ViewerSpace close non-waiting with an honest runtime unload and shutdown gate' {
        $source = Get-RSText -Path 'Plugins\ViewerSpace\ViewerSpace.cpp'
        $header = Get-RSText -Path 'Plugins\ViewerSpace\ViewerSpace.h'
        $factory = Get-RSText -Path 'Plugins\ViewerSpace\Factory.cpp'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'

        $header | Should Match 'void\s+AbandonScanWorkers\(\)\s+noexcept'
        $source | Should Not Match 'CancelScanAndWait|ReapFinishedScanWorkers\(bool\s+wait\)'
        $source | Should Match 'worker\.done[\s\S]{0,180}worker\.thread\.join\(\)[\s\S]{0,180}g_scanWorkerUnloadGates\.fetch_sub'
        $source | Should Match 'worker\.thread\.detach\(\)[\s\S]{0,300}abandonedWorkers'
        $source | Should Match 'reaper->workers\.emplace_back\(std::move\(worker\)\)'
        $source | Should Match 'reaper->modulePin\s*=\s*AcquireModuleReferenceFromAddress'
        $source | Should Match '!\s*reaper->modulePin\s*\|\|\s*!\s*SubmitOwnedThreadpoolCallbackWithInstance\(reaper\)'
        $source | Should Match 'TransferModulePinToCallbackReturn\(instance,\s*modulePin\)'
        $source | Should Match 'g_scanWorkerUnloadGates\.fetch_add\(1u'
        $source | Should Match 'CanUnloadViewerSpaceModuleNow[\s\S]{0,180}g_scanWorkerUnloadGates\.load'
        $factory | Should Match 'RedSalamanderPluginCanUnloadNow[\s\S]{0,180}CanUnloadViewerSpaceModuleNow'
        $source | Should Match 'g_scanSchedulerShutdown\s*=\s*true'
        $source | Should Match '_shutdownRequested\.store\(true,\s*std::memory_order_release\)'
        ([regex]::Matches($source, 'update\.generation\s*!=\s*_scanGeneration\.load')).Count | Should BeGreaterThan 1
        $tests | Should Match 'TestViewerSpaceBlockedProviderCloseAndPostUpdateRace'
        $tests | Should Match 'kViewerSpaceDebugPauseNextPostUpdate'
        $tests | Should Match 'runtime unload gate rejects refresh while a retiring worker exists'
        $tests | Should Match 'background join releases its unload gate after the provider returns'
    }

    It 'publishes authoritative ViewerSpace totals before root completion becomes visible' {
        $source = Get-RSText -Path 'Plugins\ViewerSpace\ViewerSpace.cpp'
        $model = Get-RSText -Path 'Plugins\ViewerSpace\ViewerSpace.Model.cpp'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $spec = Get-RSText -Path 'Specs\Plugins\Plugins_ViewerSpace.md'

        $source | Should Match 'if\s*\(completedRoot\)[\s\S]{0,900}finalProgress\.kind\s*=\s*PendingUpdate::Kind::Progress[\s\S]{0,900}finalProgress\.bytes\s*=\s*scannedBytes\.load[\s\S]{0,900}finalProgress\.scannedFolders\s*=\s*scannedFolders\.load[\s\S]{0,900}finalProgress\.scannedFiles\s*=\s*scannedFiles\.load[\s\S]{0,900}PostUpdate\(std::move\(finalProgress\)\)[\s\S]{0,300}postDirectoryCompletion'
        $source | Should Match 'case\s+PendingUpdate::Kind::UpdateSize:[\s\S]{0,700}RaiseNodeObservedBytes\(node->id,\s*update\.bytes\)'
        $model | Should Match 'next\s*=\s*std::max\(node->totalBytes,\s*std::max\(reportedBytes,\s*derived\)\)'
        $model | Should Match 'node->totalBytes\s*=\s*next'
        $model | Should Match 'parent->observedChildBytes\s*=\s*ViewerSpaceScan::SaturatingAdd\(parent->observedChildBytes,\s*delta\)'
        $tests | Should Match 'stableTerminalSnapshot'
        $tests | Should Match 'bytes=\{\}, folders=\{\}, files=\{\}'
        $spec | Should Match 'Same-generation directory-size publication is monotonic'
        $spec | Should Match 'authoritative final progress record'
    }

    It 'captures viewer payload fields before moving the payload into PostMessagePayload' {
        $viewerSources = Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Plugins') -Recurse -File -Filter 'Viewer*.cpp'
        $unsafeSiblingArgumentPattern = [regex]::new(
            'PostMessagePayload\([^;]{0,500}(?<payload>[A-Za-z_][A-Za-z0-9_]*)->[A-Za-z_][A-Za-z0-9_]*[^;]{0,500}std::move\(\k<payload>\)',
            [System.Text.RegularExpressions.RegexOptions]::Singleline)

        foreach ($viewerSource in $viewerSources) {
            $source = Get-Content -LiteralPath $viewerSource.FullName -Raw
            $unsafeSiblingArgumentPattern.IsMatch($source) | Should Be $false
        }
    }

    It 'keeps ViewerText Save As source-first and transactionally committed' {
        $source = Get-RSText -Path 'Plugins\ViewerText\ViewerText.cpp'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $saveMatch = [regex]::Match($source, 'HRESULT\s+ViewerText::SaveAsToPath[\s\S]*?\n\}\r?\n\r?\nvoid\s+ViewerText::CommandSaveAs')

        $saveMatch.Success | Should Be $true
        $body = $saveMatch.Value
        $body | Should Not Match 'CREATE_ALWAYS'
        $body | Should Match '_isLoading[\s\S]{0,120}ERROR_BUSY'
        $body | Should Match '_textStreamActive[\s\S]{0,160}ERROR_NOT_SUPPORTED'
        $body | Should Match 'LocalFileTransaction::Create\(normalizedDestination'
        $body | Should Match 'sourceReader->GetSize\(&expectedSourceBytes\)'
        $body | Should Match 'copiedSourceBytes\s*!=\s*expectedSourceBytes[\s\S]{0,120}ERROR_HANDLE_EOF'
        $body | Should Match 'transaction\.CommitGuarded\(acceptedVersion,\s*retainedBackup\)'
        $body | Should Not Match 'MOVEFILE_REPLACE_EXISTING'
        $readerOpenIndex = $body.IndexOf('CreateFileReader(_currentPath.c_str(), sourceReader.put())')
        $readerSeekIndex = $body.IndexOf('ViewerTextSafety::SeekExact(sourceReader.get(), 0u)')
        $tempCreateIndex = $body.IndexOf('LocalFileTransaction::Create(normalizedDestination')
        $readerOpenIndex | Should BeGreaterThan -1
        $readerSeekIndex | Should BeGreaterThan -1
        $tempCreateIndex | Should BeGreaterThan -1
        $readerOpenIndex | Should BeLessThan $tempCreateIndex
        $readerSeekIndex | Should BeLessThan $tempCreateIndex

        $tests | Should Match 'TestViewerTextSaveAsPreservesDataOnFailures'
        $tests | Should Match 'ViewerTextDebugSaveFault::SourceOpen'
        $tests | Should Match 'ViewerTextDebugSaveFault::SourceRead'
        $tests | Should Match 'ViewerTextDebugSaveFault::Encode'
        $tests | Should Match 'ViewerTextDebugSaveFault::Write'
        $tests | Should Match 'ViewerTextDebugSaveFault::Flush'
        $tests | Should Match 'ViewerTextDebugSaveFault::Commit'
    }

    It 'keeps ViewerText async decode and clipboard work terminal and bounded' {
        $openSource = Get-RSText -Path 'Plugins\ViewerText\ViewerText.cpp'
        $textSource = Get-RSText -Path 'Plugins\ViewerText\ViewerText.Text.cpp'
        $hexSource = Get-RSText -Path 'Plugins\ViewerText\ViewerText.Hex.cpp'
        $helpers = Get-RSText -Path 'Plugins\ViewerText\ViewerText.SafetyHelpers.h'
        $header = Get-RSText -Path 'Plugins\ViewerText\ViewerText.h'
        $tests = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'

        $openSource | Should Match 'auto postTerminal = wil::scope_exit'
        $openSource | Should Match 'PostMessagePayload\(hwnd,\s*kAsyncOpenCompleteMessage,\s*static_cast<WPARAM>\(requestId\)'
        $openSource | Should Match 'SendMessageTimeoutW\(hwnd,[\s\S]{0,120}kAsyncOpenFailureMessage'
        $openSource | Should Match 'OnAsyncOpenFailure\(requestId,\s*E_OUTOFMEMORY\)'
        $openSource | Should Match 'OnAsyncOpenFailure\(requestId,\s*HRESULT_FROM_WIN32\(ERROR_NOT_ENOUGH_MEMORY\)\)'
        $openSource | Should Not Match 'falling back to HEX view|allowHexFallback'
        $openSource | Should Not Match 'MultiByteToWideChar failed[^\r\n]+result->hr'
        $textSource | Should Match 'const uint64_t terminalRequestId = result->requestId;[\s\S]{0,420}PostMessagePayload\(work->hwnd,\s*WndMsg::kViewerTextAsyncStreamComplete,\s*static_cast<WPARAM>\(terminalRequestId\),\s*std::move\(result\)\)'
        $textSource | Should Not Match 'PostMessagePayload\([^;]{0,300}result->requestId[^;]{0,300}std::move\(result\)'

        $helpers | Should Match 'kShiftJisCodePage\s*=\s*932u'
        $helpers | Should Match 'kGbkCodePage\s*=\s*936u'
        $helpers | Should Match 'kBig5CodePage\s*=\s*950u'
        $helpers | Should Match 'IncompleteDbcsTailSize'
        $openSource | Should Match 'IncompleteDbcsTailSize\(bytes\.data\(\),\s*bytes\.size\(\),\s*displayCodePage\)'
        $textSource | Should Match 'IncompleteDbcsTailSize\(bytes\.data\(\),\s*bytes\.size\(\),\s*displayCodePage\)'

        $hexSource | Should Match 'DecodeUtf8Scalar'
        $hexSource | Should Match '0xD800u \+ \(value >> 10u\)'
        $hexSource | Should Match '0xDC00u \+ \(value & 0x3FFu\)'
        $hexSource | Should Match 'ComputeHexClipboardPlan\(_fileSize,\s*startLine,\s*endLine\)'
        $planIndex = $hexSource.IndexOf('ComputeHexClipboardPlan(_fileSize, startLine, endLine)')
        $csvIndex = $hexSource.IndexOf('std::wstring csv;', $planIndex)
        $planIndex | Should BeGreaterThan -1
        $csvIndex | Should BeGreaterThan $planIndex
        $hexSource | Should Match 'viewer\.hex\.clipboard_accepted_bytes'
        $hexSource | Should Match 'viewer\.hex\.clipboard_rejected_bytes'
        $hexSource | Should Match 'viewer\.hex\.clipboard_format_us'
        $hexSource | Should Not Match 'catch\s*\(\s*const\s+std::bad_alloc'

        ($openSource + $textSource + $hexSource + $header) | Should Not Match 'StreamOutCallback|_msftEditModule|DetectEncodingAndSize'
        $tests | Should Match 'TestViewerTextDecodeAndClipboardSafetyHelpers'
        $tests | Should Match 'TestViewerTextAsyncOpenAndUtf8HexTerminalContracts'
        $tests | Should Match 'ViewerTextDebugAsyncOpenFault::PayloadPost'
        $tests | Should Match 'ViewerTextDebugAsyncOpenFault::Submit'
        $tests | Should Match 'IsSystemClipboardAvailableForViewerTest\(\)'
        $tests | Should Match '\[SKIP\] ViewerText real clipboard integration: Windows denied OpenClipboard'
    }

    It 'requires git identity before accepting self-test archive repo roots' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'

        $source | Should Match 'kRepoGitDirName'
        $source | Should Match 'IsRepoRootCandidate'
        $source | Should Match 'candidate\s*/\s*kRepoGitDirName'
    }

    It 'keeps self-test archive parent walking bounded by a named limit' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'

        $source | Should Match 'kRepoRootParentWalkLimit'
        $source | Should Match 'i\s*<\s*kRepoRootParentWalkLimit'
    }

    It 'scopes the self-test run mutex to the isolated self-test root' {
        $source = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'

        $source | Should Match 'kSelfTestRunMutexPrefix'
        $source | Should Match 'BuildSelfTestRunMutexName'
        $source | Should Match 'SelfTest::SelfTestRoot\(\)\.native\(\)'
        $source | Should Match 'HashSelfTestRootForMutex'
        $source | Should Not Match 'constexpr\s+wchar_t\s+kSelfTestRunMutexName\[\]'
    }

    It 'lets native selftests consume the unified test root and run id directly' {
        $common = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $runner = Get-RSText -Path 'Tools\Run-AllTests.ps1'

        $common | Should Match 'REDSALAMANDER_TEST_ROOT'
        $common | Should Match 'REDSALAMANDER_TEST_RUN_ID'
        $common | Should Match 'GetUnifiedSelfTestRootFromEnvironment'
        $common | Should Match 'kRunsDirName'
        $common | Should Match 'kArtifactsDirName'
        $common | Should Match 'kSelfTestArtifactDirName'
        $common.IndexOf('GetUnifiedSelfTestRootFromEnvironment') | Should BeLessThan $common.IndexOf('GetSelfTestRootOverrideFromEnvironment')

        $runner | Should Match '\$env:REDSALAMANDER_TEST_ROOT\s*=\s*\$testRunContext\.TestRoot'
        $runner | Should Match '\$env:REDSALAMANDER_TEST_RUN_ID\s*=\s*\$testRunContext\.RunId'
        $runner | Should Match '-SelfTestRootOverride\s+''''\s*'
        $runner | Should Match '\[Environment\]::SetEnvironmentVariable\(''REDSALAMANDER_SELFTEST_ROOT'',\s*\$null,\s*''Process''\)'
        $runner | Should Not Match '\$env:REDSALAMANDER_SELFTEST_ROOT\s*=\s*\$testRunContext\.LegacySelfTestRoot'
    }

    It 'exposes native TestSandbox scratch acquisition separate from last_run artifacts' {
        $common = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $header = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'

        $header | Should Match 'struct\s+TestSandbox'
        $header | Should Match 'AcquireTestSandbox'
        $common | Should Match 'kScratchDirName\{L"scratch"\}'
        $common | Should Match 'GetUnifiedTestRunScratchRootFromEnvironment'
        $common | Should Match 'SelfTestRoot\(\)\s*/\s*kLastRunDirName'
        $common | Should Match 'AcquireTestSandbox'
        $common | Should Match 'std::filesystem::create_directories\(sandboxRoot'
        $common | Should Match 'CreateTestSandboxAtScratchRoot'
        $common | Should Match 'AppendSelfTestTrace\(std::format'
    }

    It 'removes native self-test sandboxes without traversing directory reparse points' {
        $common = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $header = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $fileOps = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'

        $header | Should Match 'Removes a self-test tree without traversing directory reparse points'
        $common | Should Match 'RemovePathTreeNoFollow'
        $common | Should Match 'FILE_ATTRIBUTE_REPARSE_POINT'
        $common | Should Match 'isReparse[\s\S]{0,600}RemoveDirectoryW'
        $common | Should Match 'FILE_ATTRIBUTE_READONLY[\s\S]{0,400}SetFileAttributesW'
        $fileOps | Should Match 'PerformCleanup[\s\S]{0,9000}SelfTest::RemoveAll\(state\.tempRoot\)'
        $fileOps | Should Match 'RecreateEmptyDirectory[\s\S]{0,600}SelfTest::RemoveAll\(path\)'
    }

    It 'fails unattended File Operations measurements on the owned task decision and preserves undrained fixtures' {
        $throughput = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Throughput.cpp'
        $phases = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases10_13.cpp'
        $copy = [regex]::Match($throughput, '(?ms)^\[\[nodiscard\]\] std::optional<ThroughputSample> RunThroughputCopy\(.*?^\}').Value
        $copy | Should Match 'auto\* task = operations->FindTask\(taskId\);\s*if \(! task\)\s*return state\.completedTasks\.contains\(taskId\);'
        $copy | Should Match 'unexpectedPrompt = TryGetConflictPromptCopy\(task\);\s*return unexpectedPrompt\.has_value\(\);'
        $copy | Should Match '(?s)if \(unexpectedPrompt\.has_value\(\)\)\s*\{.+?unexpectedPrompt->status\)\);[\r\n\s]*return std::nullopt;'
        $copy | Should Match 'if \(! operations->HasActiveOperations\(\)\)\s*static_cast<void>\(SelfTest::RemoveAll\(destinationParent\)\);'
        $copy | Should Match 'kThroughputCopyTimeout'
        $copy | Should Match 'ThroughputCopyComplete\(copiedCorpus, corpus\)'
        $throughput | Should Match 'quiet = CancelOutstandingSelfTestOperations\(_operations\);\s*if \(! quiet\)\s*\{\s*_state\.retainTempRootOnFailure = true;'
        $beeline = [regex]::Match($phases, '(?ms)^case SelfTestState::Step::Beeline_LoopbackShareMoveIsRename:.*?^\}').Value
        $beeline | Should Match 'TryGetConflictPromptCopy\(state\.fileOps->FindTask\(state\.taskA\.value\(\)\)\)'
        $beeline | Should Match 'Beeline loopback share Move task \{\} requested an unexpected decision'
        $beeline | Should Match 'DebugGetPreparedTransferStrategyForSelfTest\(state\.taskA\.value\(\)\) != FileOperations::OperationStrategy::Native'
    }

    It 'keeps nested settings-save child artifacts shallow and removes them before audit' {
        $settingsTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $childLauncher = [regex]::Match(
            $settingsTests,
            '(?s)\[\[nodiscard\]\]\s+bool\s+RequireSettingsSaveChild\(.*?\n\}').Value

        $childLauncher.Length | Should BeGreaterThan 0
        $childLauncher | Should Match 'childSelfTestRoot\s*=\s*hadPreviousTestRootValue'
        $childLauncher | Should Match 'childSelfTestRoot\s*/\s*L"runs"\s*/\s*childTestRunId'
        $childLauncher | Should Match 'SelfTest::RemoveAll\(childRunRoot\)'
        $childLauncher | Should Not Match 'AcquireTestSandbox'
        $childLauncher | Should Match '(?<!\S)--commands-selftest --selftest-no-activate'
        $settingsTests | Should Match 'childMode != SettingsSaveChildMode::None\)\s*\{\s*if \(! state\.Require\(RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread\(\)'
    }

    It 'keeps failed settings-save child evidence in its own attempt archive before rotation' {
        $common = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $launcher = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $copy = [regex]::Match($common, '(?ms)^void CopySettingsSaveChildDiagnostics\(.*?^\}').Value
        $copy | Should Match 'IsExistingTestSandboxPathReparseFree\(commandsRoot, ec\)'
        $copy | Should Match 'IsExistingTestSandboxPathReparseFree\(runRoot, ec\)'
        $copy | Should Match 'std::filesystem::directory_iterator'
        $copy | Should Match 'FILE_ATTRIBUTE_REPARSE_POINT'
        $copy | Should Match 'bytes > limit->second \|\| ! IsFreshRunArtifact\(source\)'
        $copy | Should Match 'CopyFileW\(source\.c_str\(\), \(runRoot / name\)\.c_str\(\), TRUE\)'
        $copy | Should Not Match 'recursive_directory_iterator'
        $common | Should Match 'if \(exitCode != 0\)\s*\{\s*CopySettingsSaveChildDiagnostics\(lastRunRoot / kCommandsDirName, runRoot, archiveNotes\)'
        $launcher | Should Match 'Settings-save child mode=\{\} pid=\{\} exited with code 0x\{:08X\}'
        $launcher | Should Match 'SelfTest::kSettingsSaveChildArtifactPrefix'
    }

    It 'distinguishes missing directory-cache providers from failed provider calls in test evidence' {
        $cache = Get-RSText -Path 'RedSalamander\DirectoryInfoCache.cpp'
        $cache | Should Match 'perf\.SetHr\(hr\);\s*#ifdef ENABLE_TESTS\s*if \(FAILED\(hr\)\)\s*\{[^\}]*perf\.SetValue1\(fileSystem \? 1u : 0u\);\s*\}\s*#endif'
    }

    It 'routes FileOperations cross-volume scratch through the sanctioned alternate TestSandbox root' {
        $common = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $header = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $fileOps = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'

        $header | Should Match 'AcquireTestSandboxOnVolume'
        $common | Should Match 'kTestSandboxDirectoryName'
        $common | Should Match 'REDSALAMANDER_TEST_ALLOW_ALTERNATE_VOLUME'
        $common | Should Not Match 'InitializeAlternateVolumeTestSandboxRoot'
        $alternate = [regex]::Match($common, '(?s)GetUnifiedTestRunScratchRootForVolume\(.*?(?=\[\[nodiscard\]\] std::filesystem::path GetSelfTestRootOverrideFromEnvironment)').Value
        $alternate | Should Match 'HasValidTestSandboxMarker\(alternateBase\)'
        $alternate | Should Not Match 'create_directory|create_directories|CreateDirectory|CreateFile|WriteFile'
        $common | Should Match 'AcquireTestSandboxOnVolume'
        $common | Should Match 'alternateBase\s*/\s*std::wstring\(kRunsDirName\)\s*/\s*runId'
        $common | Should Match 'std::wstring\(kScratchDirName\)'

        $fileOps | Should Match 'AcquireTestSandboxOnVolume\(SelfTest::SelfTestSuite::FileOperations,\s*L"real_cross_volume_move"'
        $fileOps | Should Match 'alternate-volume-test-root-not-authorized'
        $fileOps | Should Match 'REDSALAMANDER_TEST_ALTERNATE_ROOT'
        $fileOps | Should Match 'configured-alternate-test-root-unauthorized'
        $fileOps | Should Match 'TestSandboxPathEquals\(configuredRoot,\s*authorizedRoot\.value\(\)\)'
        $fileOps | Should Match 'alternateVolumeSandbox'
        $fileOps | Should Match 'PruneEmptyAlternateVolumeSandboxParents'
        $prune = [regex]::Match($fileOps, '(?s)void PruneEmptyAlternateVolumeSandboxParents\(const std::filesystem::path& sandboxRoot\) noexcept\s*\{.*?(?=\[\[nodiscard\]\] std::optional<std::filesystem::path> TryCreateAlternateWritableVolumeSelfTestRoot)').Value
        $prune | Should Not BeNullOrEmpty
        $prune | Should Match 'IsExistingTestSandboxPathReparseFree'
        $prune | Should Not Match 'kTestSandboxMarkerFileName|pruneIfEmpty\(testRoot\)|remove\(testRoot'
        $fileOps | Should Not Match 'RedSalamanderCrossVolumeSelfTest_'
    }

    It 'authorizes test roots centrally and fails closed before native mutation' {
        $policy = Get-RSText -Path 'Common\Common.Tests.SandboxPath.h'
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'
        $selfTest = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $settings = Get-RSText -Path 'Common\Common\SettingsStore.cpp'
        $sandbox = Get-RSText -Path 'Tools\Modules\Testing\TestSandbox.psm1'

        $policy | Should Match 'kTestSandboxMarkerFileName'
        $policy | Should Match 'IsAuthorizedTestSandboxPath'
        $policy | Should Match 'IsExistingTestSandboxPathReparseFree'
        $policy | Should Match 'GetDedicatedExternalTestSandboxBase'
        $support | Should Match 'IsAuthorizedTestSandboxPath'
        $support | Should Match 'IsSameOrDescendantTestSandboxPath'
        $selfTest | Should Match 'IsAuthorizedTestSandboxPath'
        $settings | Should Match 'Invalid or unauthorized[\s\S]{0,180}fail closed'
        $sandbox | Should Match 'Unauthorized TestSandbox root'
        $sandbox | Should Match 'Refusing to mutate unowned'
    }

    It 'routes RedConfigureTests scratch through the unified TestSandbox root' {
        $source = Get-RSText -Path 'Tests\RedConfigureTests\RedConfigure.Tests.Runner.cpp'
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'

        $source | Should Match 'AcquireRedConfigureTestSandbox'
        $source | Should Match 'kRedConfigureHarnessSegment\{L"redconfigure"\}'
        $source | Should Match 'TestSupport::AcquireTestDirectory'
        $source | Should Match '\.cleanExisting\s*=\s*false'
        $support | Should Match 'REDSALAMANDER_TEST_ROOT'
        $support | Should Match 'REDSALAMANDER_TEST_RUN_ID'
        $support | Should Match 'kRunsDirectoryName'
        $support | Should Match 'kScratchDirectoryName'
        $source | Should Not Match 'std::filesystem::temp_directory_path'
    }

    It 'routes ViewerSqliteTests scratch through the unified TestSandbox root' {
        $source = Get-RSText -Path 'Tests\ViewerSqliteTests\ViewerSqlite.Tests.Runner.cpp'
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'

        $source | Should Match 'AcquireViewerSqliteTestSandbox'
        $source | Should Match 'kViewerSqliteHarnessSegment\{L"viewer-sqlite"\}'
        $source | Should Match 'TestSupport::AcquireTestDirectory'
        $source | Should Match '\.cleanExisting\s*=\s*false'
        $support | Should Match 'REDSALAMANDER_TEST_ROOT'
        $support | Should Match 'REDSALAMANDER_TEST_RUN_ID'
        $support | Should Match 'kRunsDirectoryName'
        $support | Should Match 'kScratchDirectoryName'
        $source | Should Not Match 'std::filesystem::temp_directory_path'
    }

    It 'routes CrashHandlingTests scratch through the unified TestSandbox root' {
        $source = Get-RSText -Path 'Tests\CrashHandlingTests\CrashHandling.Tests.Runner.cpp'
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'

        $source | Should Match 'AcquireCrashHandlingTestSandbox'
        $source | Should Match 'kCrashHandlingHarnessSegment\{L"crash-handling"\}'
        $source | Should Match 'TestSupport::AcquireTestDirectory'
        $source | Should Match '\.cleanExisting\s*=\s*false'
        $support | Should Match 'REDSALAMANDER_TEST_ROOT'
        $support | Should Match 'REDSALAMANDER_TEST_RUN_ID'
        $support | Should Match 'kRunsDirectoryName'
        $support | Should Match 'kScratchDirectoryName'
        $source | Should Not Match 'std::filesystem::temp_directory_path'
    }

    It 'routes Commands plugin-config scratch through native TestSandbox roots' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.PluginConfig.cpp'

        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"viewer_text_hex_byte_color_perf"\)'
        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"viewer_text_diff_perf"\)'
        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"viewer_imgraw_close_roundtrip"\)'
        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"viewer_web_close_roundtrip"\)'
        $source | Should Not Match 'std::filesystem::temp_directory_path'
    }

    It 'recovers plugin-config debug tab traversal from logical focus position before first-control fallback' {
        $source = Get-RSText -Path 'RedSalamander\ManagePluginsDialog.cpp'

        $source | Should Match 'lastDebugFocusedHostIndex'
        $source | Should Match 'TryResolvePluginConfigDebugFocusHostByIndex'
        $source | Should Match 'TryRecoverPluginConfigDebugFocusedHost'
        $source | Should Match 'MovePluginConfigDialogTabFocusFromHost[\s\S]*RememberPluginConfigDebugFocusedHost\(\*state,\s*hosts\[nextIndex\]\.host,\s*nextIndex\)'
        $source | Should Match 'FillPluginConfigFocusSnapshot[\s\S]*TryFillPluginConfigFocusSnapshotFromDebugHost'
        $source | Should Match 'case PluginConfigDebugCommand::AdvanceTab:[\s\S]*TryRecoverPluginConfigDebugFocusedHost'
    }

    It 'keeps plugin-config tab traversal retries from sending an extra tab after a successful advance' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.PluginConfig.cpp'

        $source | Should Match 'waitForExpectedSnapshot'
        $source | Should Match 'const bool advanced = DebugAdvancePluginConfigurationDialogTab\(reverse\)'
        $source | Should Not Match 'if \(! reached\)\s*\{\s*PumpPendingMessages\(\);\s*reached = advanceAndWait\(\);'
    }

    It 'waits for preview fallback text and source-pane focus together' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $source | Should Match 'WaitForPreviewPaneTextAndFocus'
        $source | Should Match 'WaitForPreviewPaneTextAndFocus\(\s*L"Name: mystery\.no-preview-props"'
        $source | Should Match 'WaitForPreviewPaneTextAndFocus\(\s*L"Name: folder-no-preview-props"'
        $source | Should Match 'g_folderWindow\.GetFocusedFolderViewHwnd\(\) == expectedFocus'
    }

    It 'separates configured preview publication from external desktop deactivation' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $source | Should Match 'requireSourcePaneFocusAfterPreview'
        $source | Should Match 'if \(! focusWindow && foregroundWindow != rootWindow\)'
        $source | Should Match 'WaitForFolderViewPaneFocus\(FolderWindow::Pane::Left, expectedFocus'
        $source | Should Match 'Configured preview should keep keyboard focus in the source pane after'
        $source | Should Not Match 'if \(focusWindow != expectedFocus\)[\s\S]{0,240}WaitForFolderViewPaneFocus'
    }

    It 'makes quick-search tests own pane sort and extension visibility' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'
        $viewSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $source | Should Match 'const FolderView::SortBy leftSortByBefore\s*=\s*g_folderWindow\.GetSortBy\(FolderWindow::Pane::Left\)'
        $source | Should Match 'const FolderView::SortDirection leftSortDirectionBefore\s*=\s*g_folderWindow\.GetSortDirection\(FolderWindow::Pane::Left\)'
        $source | Should Match 'g_folderWindow\.SetSort\(FolderWindow::Pane::Left,\s*FolderView::SortBy::Name,\s*FolderView::SortDirection::Ascending\)'
        $source | Should Match 'g_folderWindow\.SetFileExtensionsVisible\(FolderWindow::Pane::Left,\s*true\)'
        $source | Should Match 'g_folderWindow\.SetFileExtensionsVisible\(FolderWindow::Pane::Left,\s*false\)'
        $viewSource | Should Match '\[\[nodiscard\]\]\s+bool\s+ClearSyntheticTextInputModifiersForFolderViewPerf\(\)\s+noexcept'
        $viewSource | Should Match 'SetKeyboardState\(keyboardState\.data\(\)\)\s*==\s*FALSE'
        $viewSource | Should Match 'GetKeyState\(VK_CONTROL\)[\s\S]*GetKeyState\(VK_MENU\)'
        $viewSource | Should Match 'state\.Require\(SendFolderViewQuickSearchCharForPerf\(folderView,\s*ch\)'

        $hugeStart = $viewSource.IndexOf('[[nodiscard]] bool TestFolderViewPerfHugeFolderScale')
        $hugeNext = $viewSource.IndexOf('[[nodiscard]] bool TestFolderViewPerfColdFirstVisit', $hugeStart)
        $hugeStart | Should BeGreaterThan -1
        $hugeNext | Should BeGreaterThan $hugeStart
        $hugeBlock = $viewSource.Substring($hugeStart, $hugeNext - $hugeStart)
        $hugeBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"huge FolderView scale Quick Search perf"\)'
        $hugeBlock | Should Match 'focusedFolderView=0x\{:X\}, win32Focus=0x\{:X\}, foreground=0x\{:X\}'
    }

    It 'keeps quick-search navigation expectations tied to visible match order' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'
        $dispatcherSource = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPaneQuickSearchIntegratedNavigation')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPaneQuickSearchUsesVisualNamesWhenExtensionsHidden', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'quickSearchMatchDisplayOrder'
        $testBlock | Should Match 'navigationSettleTimeout\s*=\s*SelfTest::Scale\(10000ms\)'
        $testBlock | Should Match 'WaitForPanePath\(FolderWindow::Pane::Left,\s*root,\s*navigationSettleTimeout\)'
        $testBlock | Should Match 'WaitForPaneItems\([\s\S]{0,360}navigationSettleTimeout\)'
        $testBlock | Should Match 'findNextQuickSearchMatchName'
        $testBlock | Should Match 'expectedAfterFirstDown'
        $testBlock | Should Match 'expectedAfterSecondDown'
        $testBlock | Should Match 'focusRestored\s*=\s*activated\s*&&\s*waitForLeftFolderViewFocusPassive\(SelfTest::Scale\(500ms\)\)'
        $testBlock | Should Match 'stillEmpty\s*=\s*focusRestored\s*&&\s*waitForQuickSearchSnapshot'
        $testBlock | Should Match 'activateQuickSearchThroughCommand\(L"Quick Search no-match reactivation",\s*snapshot\)'
        $testBlock | Should Match 'activateQuickSearchThroughCommand\(L"Quick Search shortcut-routed Space reactivation",\s*snapshot\)'
        $testBlock | Should Match 'const bool quickSearchStableBeforeShortcut\s*=\s*waitForQuickSearchSnapshot'
        $testBlock | Should Match 'DebugDispatchShortcutCommand\(mainWindow,\s*L"cmd/pane/selectCalculateDirectorySizeNext"\)'
        $testBlock | Should Not Match 'ensureLeftFolderViewFocus\(L"shortcut-routed Space dispatch precondition"\)'

        $dispatcherStart = $dispatcherSource.IndexOf('bool DebugDispatchShortcutCommand')
        $dispatcherEnd = $dispatcherSource.IndexOf('RedSalamander::Ui::ThemeCycleOverlayDebugSnapshot DebugGetThemeCycleOverlaySnapshot', $dispatcherStart)
        $dispatcherStart | Should BeGreaterThan -1
        $dispatcherEnd | Should BeGreaterThan $dispatcherStart
        $dispatcherBlock = $dispatcherSource.Substring($dispatcherStart, $dispatcherEnd - $dispatcherStart)
        $dispatcherBlock | Should Match 'commandId == L"cmd/pane/selectCalculateDirectorySizeNext"'
        $dispatcherBlock | Should Match '!\s*GetFolderWindow\(\)\.GetFocusedFolderViewHwnd\(\)'
        $dispatcherBlock | Should Match 'SendKeyToFolderView\(GetFolderWindow\(\)\.GetActivePane\(\),\s*VK_SPACE\)'
        $activationHelperStart = $testBlock.IndexOf('const auto activateQuickSearchThroughCommand')
        $matchOrderStart = $testBlock.IndexOf('const auto quickSearchMatchDisplayOrder', $activationHelperStart)
        $activationHelperStart | Should BeGreaterThan -1
        $matchOrderStart | Should BeGreaterThan $activationHelperStart
        $activationHelperBlock = $testBlock.Substring($activationHelperStart, $matchOrderStart - $activationHelperStart)
        $activationHelperBlock | Should Match 'SendMessageW\(mainWindow,\s*WM_COMMAND,\s*MAKEWPARAM\(IDM_PANE_QUICK_SEARCH,\s*0\),\s*0\)'
        $activationHelperBlock | Should Not Match 'g_folderWindow\.CommandQuickSearch'

        $noMatchStart = $testBlock.IndexOf('activateQuickSearchThroughCommand(L"Quick Search no-match reactivation", snapshot)')
        $noMatchEnd = $testBlock.IndexOf('SendMessageW(folderView, WM_KEYDOWN, VK_ESCAPE, 0)', $noMatchStart)
        $noMatchStart | Should BeGreaterThan -1
        $noMatchEnd | Should BeGreaterThan $noMatchStart
        $noMatchBlock = $testBlock.Substring($noMatchStart, $noMatchEnd - $noMatchStart)
        $noMatchBlock | Should Not Match 'g_folderWindow\.CommandQuickSearch'
        $testBlock | Should Match 'Quick Search should select one of the starts-with matches'
        $testBlock | Should Not Match 'snapshot\.focusedDisplayName == L"alpha\.txt"[\s\S]*Quick Search should select the first starts-with match'
        $testBlock | Should Not Match 'snapshot\.focusedDisplayName == L"alpine\.log"[\s\S]*Quick Search Down should move to the next match'
        $testBlock | Should Not Match 'snapshot\.focusedDisplayName == L"beta-alpha\.txt"[\s\S]*Quick Search Down should include contained matches'
    }

    It 'keeps Hot Paths browse page-settle failures diagnostic-rich' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.HotPathsAndKeyboard.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogHotPathsBrowseLiveDxInteraction')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogHotPathsTabTraversalLiveDxInteraction', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'const bool pageReady = waitForSnapshot'
        $testBlock | Should Match 'Preferences Hot Paths page did not settle to the active DX surface before browse interaction validation; \{\}'
        $testBlock | Should Match 'DescribeHotPathsSnapshot\(snapshot\)'
    }

    It 'uses condition-based focus waiting for Viewers roundtrip category navigation' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ChromeAndPlugins.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersRoundTripRestoresDxUiSurface')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersThemeCycleKeepsSurfaceLegible', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'const auto focusCategoryTreeHost'
        $testBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(1000ms\)\)'
        $testBlock | Should Match 'nativeFocus=0x\{:X\}, categoryHost=0x\{:X\}, activePage=0x\{:X\}'
        $testBlock | Should Match 'focusCategoryTreeHost\(std::format\(L"before \{\}",\s*context\)\)'
        $testBlock | Should Not Match 'SetFocus\(categoryTreeHost\)\s*==\s*categoryTreeHost'
    }

    It 'retries Preferences focus acquisition during condition-based waits' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.cpp'

        $helperStart = $source.IndexOf('[[nodiscard]] bool FocusWindowAndWait')
        $nextBlock = $source.IndexOf('struct ScopedSettingsArtifactBackup', $helperStart)
        $helperStart | Should BeGreaterThan -1
        $nextBlock | Should BeGreaterThan $helperStart

        $helperBlock = $source.Substring($helperStart, $nextBlock - $helperStart)
        $helperBlock | Should Match 'const auto targetHasFocus'
        $helperBlock | Should Match 'IsChild\(hwnd,\s*focused\)'
        $helperBlock | Should Match 'AttachThreadInput\(foregroundThreadId,\s*currentThreadId,\s*TRUE\)'
        $helperBlock | Should Match 'AttachThreadInput\(foregroundThreadId,\s*currentThreadId,\s*FALSE\)'
        $helperBlock | Should Match 'ShowWindow\(root,\s*SW_SHOWNORMAL\)'
        $helperBlock | Should Match 'BringWindowToTop\(root\)'
        $helperBlock | Should Match 'SetForegroundWindow\(root\)'
        $helperBlock | Should Match 'SetWindowPos\(root,\s*HWND_TOPMOST'
        $helperBlock | Should Match 'SetWindowPos\(root,\s*HWND_NOTOPMOST'
        $helperBlock | Should Match 'const auto tryFocus'
        $helperBlock | Should Match 'SetFocus\(hwnd\)'
        $helperBlock | Should Match 'while \([^\r\n]*deadline\)[\s\S]*static_cast<void>\(tryFocus\(\)\);'
    }

    It 'keeps embedded Terminal pointer-follow lifecycle proof capability-aware and fail-closed' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Navigation.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestEmbeddedTerminalPluginLifecycle(HWND mainWindow')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestEmbeddedTerminalShellExitClosesOnlyItsTab', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'GetAncestor\(mainWindow,\s*GA_ROOT\)'
        $testBlock | Should Match 'foregroundBeforeFollow\s*=\s*GetForegroundWindow\(\)'
        $testBlock | Should Match 'pointerFocusHandled\s*=\s*g_folderWindow\.HandlePanePointerFocus\(reusedChild\)'
        $testBlock | Should Match 'pointerFocusHandled\s*==\s*foregroundOwned'
        $testBlock | Should Match 'if \(foregroundOwned\)[\s\S]+?GetFocus\(\) == reusedChild'
        $testBlock | Should Match 'else[\s\S]+?GetFocus\(\) == sourceFolderView'
        $testBlock | Should Match 'must fail closed without foreground ownership and preserve source focus'
    }

    It 'waits for Plugins sort-search header rects before reorder-resize interactions' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ChromeAndPlugins.cpp'

        $plainTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogPluginsReorderedResizedColumnsSurviveSearchRoundTrip')
        $plainNextTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogPluginsReorderedResizedCopyFollowsVisibleColumnsAfterSearchRoundTrip', $plainTestStart)
        $plainTestStart | Should BeGreaterThan -1
        $plainNextTestStart | Should BeGreaterThan $plainTestStart

        $plainTestBlock = $source.Substring($plainTestStart, $plainNextTestStart - $plainTestStart)
        $plainTestBlock | Should Match 'const auto waitForInitialMainHeaderRects'
        $plainTestBlock | Should Match 'DebugGetPreferencesPluginsMainListHeaderClientRect\(0u,\s*currentNameHeaderRect\)'
        $plainTestBlock | Should Match 'DebugGetPreferencesPluginsMainListHeaderClientRect\(1u,\s*currentTypeHeaderRect\)'
        $plainTestBlock | Should Match 'value\.pluginsMainListVisibleColumnCount >= 2u'
        $plainTestBlock | Should Match 'currentNameHeaderRect\.left < currentTypeHeaderRect\.left'
        $plainTestBlock | Should Match 'Name/Type header rects before combined reordered-resized/search validation'
        $plainTestBlock | Should Not Match 'Failed to capture the visible Preferences Plugins Name header rect before combined reordered-resized/search validation'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogPluginsReorderedResizedColumnsSurviveSortCyclesAndSearchRoundTrip')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogPluginsReorderedResizedCopyFollowsVisibleColumnsAfterSortCyclesAndSearchRoundTrip', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(1000ms\)\)'
        $testBlock | Should Match 'const auto waitForInitialMainHeaderRects'
        $testBlock | Should Match 'DebugGetPreferencesPluginsMainListHeaderClientRect\(0u,\s*currentNameHeaderRect\)'
        $testBlock | Should Match 'DebugGetPreferencesPluginsMainListHeaderClientRect\(1u,\s*currentTypeHeaderRect\)'
        $testBlock | Should Match 'value\.pluginsMainListVisibleColumnCount >= 2u'
        $testBlock | Should Match 'currentNameHeaderRect\.left < currentTypeHeaderRect\.left'
        $testBlock | Should Match 'Name/Type header rects before reordered-resized-sort/search validation'
        $testBlock | Should Not Match 'state\.Require\(DebugGetPreferencesPluginsMainListHeaderClientRect\(0u,\s*nameHeaderRect\)'
    }

    It 'waits for Viewers sort-search header rects before reorder-resize interactions' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ViewersAndKeyboardLists.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersReorderedResizedColumnsSurviveSortCyclesAndSearchRoundTrip')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersReorderedResizedCopyFollowsVisibleColumnsAfterSortCyclesAndSearchRoundTrip', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'const auto waitForInitialMainHeaderRects'
        $testBlock | Should Match 'DebugGetPreferencesViewersListHeaderClientRect\(kViewersAssociationMatchColumn,\s*currentExtensionHeaderRect\)'
        $testBlock | Should Match 'DebugGetPreferencesViewersListHeaderClientRect\(kViewersAssociationPrimaryActionColumn,\s*currentViewerHeaderRect\)'
        $testBlock | Should Match 'value\.viewersListVisibleColumnCount >= 2u'
        $testBlock | Should Match 'currentExtensionHeaderRect\.left < currentViewerHeaderRect\.left'
        $testBlock | Should Match 'Match/F3 View header rects before'
        $testBlock | Should Not Match 'state\.Require\(DebugGetPreferencesViewersListHeaderClientRect\(kViewersAssociationMatchColumn,\s*extensionHeaderRect\)'

        $plainTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersReorderedResizedCopyFollowsVisibleColumnsAfterSearchRoundTrip')
        $plainNextTestStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogKeyboardPageExposesLiveGridSelection', $plainTestStart)
        $plainTestStart | Should BeGreaterThan -1
        $plainNextTestStart | Should BeGreaterThan $plainTestStart

        $plainTestBlock = $source.Substring($plainTestStart, $plainNextTestStart - $plainTestStart)
        $plainTestBlock | Should Match 'const auto hasViewersPageSurfaceState'
        $plainTestBlock | Should Match 'DebugSelectPreferencesCategory\(kPrefCategoryViewers\)'
        $plainTestBlock | Should Match 'DebugSetPreferencesViewersSearchText\(L""\)'
        $plainTestBlock | Should Match 'value\.visibleCurrentPageChildWindowCount >= 1u'
        $plainTestBlock | Should Match 'category=\{\}[\s\S]{0,160}search=''\{\}''[\s\S]{0,80}rows=\{\}'
    }

    It 'keeps broad Preferences focus paths on the shared focus helper' {
        $themes = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ThemesGeneralPanes.cpp'
        $compare = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'

        @(
            'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ChromeAndPlugins.cpp',
            'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp',
            'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.HotPathsAndKeyboard.cpp',
            'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.PluginsThemesAdvanced.cpp',
            'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ThemesGeneralPanes.cpp',
            'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ViewersAndKeyboardLists.cpp'
        ) | ForEach-Object {
            $focusSource = Get-RSText -Path $_
            $focusSource | Should Match 'FocusWindowAndWait\('
            $focusSource | Should Not Match 'SetFocus\((?<target>\w+)\)\s*==\s*\k<target>'
        }

        $themesStart = $themes.IndexOf('[[nodiscard]] bool TestPreferencesDialogThemesSearchRoundTripPreservesRetainedState')
        $themesNext = $themes.IndexOf('[[nodiscard]] bool TestPreferencesDialogThemesSelectionSurvivesLegacyComboClear', $themesStart)
        $themesBlock = $themes.Substring($themesStart, $themesNext - $themesStart)
        $themesBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(1000ms\)\)'
        $themesBlock | Should Not Match 'SetFocus\(categoryTreeHost\) == categoryTreeHost'

        $compareStart = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogCompareDirectoriesPageUsesDxUiStatics')
        $compareNext = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogCompareDirectoriesLiveDxInteraction', $compareStart)
        $compareBlock = $compare.Substring($compareStart, $compareNext - $compareStart)
        $compareBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(1000ms\)\)'
        $compareBlock | Should Not Match 'SetFocus\(categoryTreeHost\) == categoryTreeHost'

        $compareRoundTripStart = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogCompareDirectoriesRoundTripRestoresDxUiSurface')
        $compareRoundTripNext = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogCompareDirectoriesThemeCycleKeepsSurfaceLegible', $compareRoundTripStart)
        $compareRoundTripBlock = $compare.Substring($compareRoundTripStart, $compareRoundTripNext - $compareRoundTripStart)
        $compareRoundTripBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(1000ms\)\)'
        $compareRoundTripBlock | Should Match 'isStablePage'
        $compareRoundTripBlock | Should Match 'pageHostUsesDxUiHost'
        $compareRoundTripBlock | Should Match 'pageTitle == expectedTitle'
        $compareRoundTripBlock | Should Match 'pageDescription == expectedDescription'
        $compareRoundTripBlock | Should Match 'describeSnapshot\(snapshot\)'
        $compareRoundTripBlock | Should Match 'DebugFocusPreferencesCategoryTree\(\)'
        $compareRoundTripBlock | Should Not Match 'Phase 8: removed field'
        $compareRoundTripBlock | Should Not Match 'SetFocus\(categoryTreeHost\) == categoryTreeHost'

        $churnStart = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategorySwitchesDoNotChurnTreeHost')
        $churnNext = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogScrollHostPreservesRetainedPageState', $churnStart)
        $churnStart | Should BeGreaterThan -1
        $churnNext | Should BeGreaterThan $churnStart
        $churnBlock = $compare.Substring($churnStart, $churnNext - $churnStart)
        $churnBlock | Should Match 'const auto focusCategoryTreeHost'
        $churnBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(std::chrono::milliseconds\{1000\}\)\)'
        $churnBlock | Should Match 'DebugFocusPreferencesCategoryTree\(\)'
        $churnBlock | Should Match 'categoryTreeDxHostFocusControlActive'

        $tabStart = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogEditorsAndMouseTabSkipNoteSurface')
        $tabNext = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersEditorsFileActionSettingsApply', $tabStart)
        $tabBlock = $compare.Substring($tabStart, $tabNext - $tabStart)
        $tabBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(1000ms\)\)'
        $tabBlock | Should Match 'FocusWindowAndWait\(target,\s*SelfTest::Scale\(1000ms\)\)'
        $tabBlock | Should Match 'SelfTest::Scale\(5000ms\)'
        $tabBlock | Should Match 'expectedCategoryTreeFocused=\{\}'
        $tabBlock | Should Match 'expectedCategory=\{\}'
        $tabBlock | Should Match 'createdPaneWindowCount=\{\}'
        $tabBlock | Should Match 'visiblePaneWindowCount=\{\}'
        $tabBlock | Should Not Match 'SetFocus\(categoryTreeHost\) == categoryTreeHost'

        $reverseStart = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategoryTreeReverseKeyboardNavigation')
        $reverseNext = $compare.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategoryTreePageNavigation', $reverseStart)
        $reverseBlock = $compare.Substring($reverseStart, $reverseNext - $reverseStart)
        $reverseBlock | Should Match 'FocusWindowAndWait\(categoryTreeHost,\s*SelfTest::Scale\(1000ms\)\)'
        $reverseBlock | Should Match 'DebugSelectPreferencesCategory\(kPrefCategoryPlugins\)'
        $reverseBlock | Should Match 'waitForPluginsCollapsed'
        $reverseBlock | Should Match 'snapshot\.pluginsExpanded'
        $reverseBlock | Should Match 'DebugSendPreferencesCategoryTreeKey\(VK_LEFT\)'
        $reverseBlock | Should Match 'DebugSelectPreferencesCategory\(kPrefCategoryGeneral\)'
        $reverseBlock | Should Match 'DebugFocusPreferencesCategoryTree\(\)'
        $reverseBlock | Should Match 'categoryTreeDxHostFocusControlActive'
        $reverseBlock | Should Match 'categoryTreeHasSelectedItem'
        $reverseBlock | Should Match 'categoryTreeDxHostRenderCount != 0u'
        $reverseBlock | Should Match 'restoreCategoryTreePrecondition'
        $reverseBlock | Should Match 'allowCategoryReselect'
        $reverseBlock | Should Match 'WaitForPreferencesCategoryTreeRenderCountToSettle\(settledSnapshot\)'
        $reverseBlock | Should Match 'waitForCategoryTreeReadyForKey'
        $reverseBlock | Should Match 'kRequiredStableSamples = 3u'
        $reverseBlock | Should Match 'SelfTest::Scale\(3000ms\)'
        $reverseBlock | Should Match 'stableSamples = 0u'
        $reverseBlock | Should Match 'initial reverse-navigation reset", true\)'
        $reverseBlock | Should Match 'pre-key", context\), false\)'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*kPrefCategoryGeneral\b'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*kPrefCategoryAdvanced\b'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*kPrefCategoryCompareDirectories\b'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*kPrefCategoryHotPaths\b'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*[^\r\n]+VK_HOME\b'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*[^\r\n]+VK_END\b'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*[^\r\n]+VK_UP\b'
        $reverseBlock | Should Match 'sendCategoryTreeKey\(\s*[^\r\n]+VK_DOWN\b'
        $reverseBlock | Should Match 'DebugSendPreferencesCategoryTreeKey\(virtualKey\)'
        $reverseBlock | Should Match 'pre-key'
        $reverseBlock | Should Not Match 'SendMessageW\(categoryTreeHost,\s*WM_KEYDOWN'
        $reverseBlock | Should Not Match 'SetFocus\(categoryTreeHost\) == categoryTreeHost'

        $prefsHeader = Get-RSText -Path 'RedSalamander\Preferences.h'
        $prefsHeader | Should Match 'DebugFocusPreferencesCategoryTree\(\)'
        $prefsHeader | Should Match 'DebugSendPreferencesCategoryTreeKey\(UINT virtualKey\)'
        $prefsHeader | Should Match 'categoryTreeDxHostFocusControlActive'

        $prefsDialog = Get-RSText -Path 'RedSalamander\Preferences.Dialog.cpp'
        $mainWindowSource = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $navigationSource = Get-RSText -Path 'RedSalamander\NavigationView.cpp'
        $folderInteractionSource = Get-RSText -Path 'RedSalamander\FolderWindow.Interaction.cpp'
        $categoryHostStart = $prefsDialog.IndexOf('LRESULT CALLBACK PreferencesDxCategoryHostWndProc')
        $categoryHostNext = $prefsDialog.IndexOf('LRESULT CALLBACK PreferencesDxShellHostWndProc', $categoryHostStart)
        $categoryHostStart | Should BeGreaterThan -1
        $categoryHostNext | Should BeGreaterThan $categoryHostStart

        $categoryHostBlock = $prefsDialog.Substring($categoryHostStart, $categoryHostNext - $categoryHostStart)
        $categoryHostBlock | Should Match 'msg == WM_LBUTTONDOWN[\s\S]*SetFocus\(hwnd\)[\s\S]*_categoryTreeHost\.HandleMessage'

        $restoreStart = $mainWindowSource.IndexOf('case WndMsg::kPaneRestoreFolderFocus:')
        $restoreNext = $mainWindowSource.IndexOf('case WM_TIMER:', $restoreStart)
        $restoreStart | Should BeGreaterThan -1
        $restoreNext | Should BeGreaterThan $restoreStart
        $restoreBlock = $mainWindowSource.Substring($restoreStart, $restoreNext - $restoreStart)
        $restoreBlock | Should Match 'IsWindowEnabled\(hWnd\) == FALSE'
        $restoreBlock | Should Match 'GetActiveWindow\(\)[\s\S]*activeWindow != hWnd'
        $restoreBlock | Should Match 'GetForegroundWindow\(\)[\s\S]*foregroundWindow != hWnd'

        $navigationRestoreStart = $navigationSource.IndexOf('case WndMsg::kNavigationViewRestoreFolderFocus:')
        $navigationRestoreNext = $navigationSource.IndexOf('return DefWindowProcW', $navigationRestoreStart)
        $navigationRestoreStart | Should BeGreaterThan -1
        $navigationRestoreNext | Should BeGreaterThan $navigationRestoreStart
        $navigationRestoreBlock = $navigationSource.Substring($navigationRestoreStart, $navigationRestoreNext - $navigationRestoreStart)
        $navigationRestoreBlock | Should Match 'GetActiveWindow\(\)[\s\S]*activeWindow != root'
        $navigationRestoreBlock | Should Match 'GetForegroundWindow\(\)[\s\S]*foregroundWindow != root'
        $navigationRestoreBlock | Should Not Match 'SetActiveWindow\(root\)'

        $folderRestoreStart = $folderInteractionSource.IndexOf('bool FolderWindow::TryRestoreActivePaneFolderViewFocus')
        $folderRestoreNext = $folderInteractionSource.IndexOf('FolderWindow::Pane FolderWindow::GetPaneFromChild', $folderRestoreStart)
        $folderRestoreStart | Should BeGreaterThan -1
        $folderRestoreNext | Should BeGreaterThan $folderRestoreStart
        $folderRestoreBlock = $folderInteractionSource.Substring($folderRestoreStart, $folderRestoreNext - $folderRestoreStart)
        $folderRestoreBlock | Should Match 'GetActiveWindow\(\)[\s\S]*activeWindow != root'
        $folderRestoreBlock | Should Match 'GetForegroundWindow\(\)[\s\S]*foregroundWindow != root'

        $focusStart = $prefsDialog.IndexOf('bool PreferencesDialog::DebugFocusCategoryTree')
        $focusNext = $prefsDialog.IndexOf('bool PreferencesDialog::DebugSendCategoryTreeKey', $focusStart)
        $focusStart | Should BeGreaterThan -1
        $focusNext | Should BeGreaterThan $focusStart

        $focusBlock = $prefsDialog.Substring($focusStart, $focusNext - $focusStart)
        $focusBlock | Should Match '_categoryTreeHost\.ResetInteractionState\(\)'
        $focusBlock | Should Match '_categoryTreeHost\.SetFocusControl\(hostState\._categoryTreeControl\)'

        $keyStart = $prefsDialog.IndexOf('bool PreferencesDialog::DebugSendCategoryTreeKey')
        $keyNext = $prefsDialog.IndexOf('namespace', $keyStart)
        $keyStart | Should BeGreaterThan -1
        $keyNext | Should BeGreaterThan $keyStart

        $keyBlock = $prefsDialog.Substring($keyStart, $keyNext - $keyStart)
        $keyBlock | Should Match 'DebugFocusCategoryTree\(\)'
        $keyBlock | Should Match 'MapVirtualKeyW\(virtualKey,\s*MAPVK_VK_TO_VSC_EX\)'
        $keyBlock | Should Match 'scanCode\s*&\s*0xFF00u[\s\S]*1ull\s*<<\s*24u'
        $keyBlock | Should Match 'SendMessageW\(state->categoryTreeWindow,\s*WM_KEYDOWN,\s*virtualKey,\s*keyDownLParam\)'
        $keyBlock | Should Match 'SendMessageW\(state->categoryTreeWindow,\s*WM_KEYUP,\s*virtualKey,\s*keyUpLParam\)'
        $keyBlock | Should Not Match '_categoryTreeControl->OnKeyDown'
    }

    It 'defers change-case folder focus restoration until modal teardown unwinds' {
        $promptSource = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.cpp'
        $navigationTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Navigation.cpp'

        $promptStart = $promptSource.IndexOf('class FolderViewChangeCasePromptWindow final')
        $promptNext = $promptSource.IndexOf('std::optional<ChangeCase::Options> PromptForChangeCase', $promptStart)
        $promptStart | Should BeGreaterThan -1
        $promptNext | Should BeGreaterThan $promptStart

        $promptBlock = $promptSource.Substring($promptStart, $promptNext - $promptStart)
        $promptBlock | Should Match 'SetFocus\(restoreFocus\)'
        $promptBlock | Should Match 'PostMessageW\(_ownerWindow,\s*WndMsg::kPaneRestoreFolderFocus,\s*0,\s*0\)'

        $testStart = $navigationTests.IndexOf('[[nodiscard]] bool TestChangeCasePromptKeepsNavigationShellStable')
        $testNext = $navigationTests.IndexOf('[[nodiscard]] bool TestSortModesKeepNavigationShellStable', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $navigationTests.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'g_folderWindow\.GetFocusedFolderViewHwnd\(\)'
        $testBlock | Should Match 'win32Focus=0x\{:X\}, active=0x\{:X\}, foreground=0x\{:X\}'
    }

    It 'retries transient selected-path lease observations to a diagnostic quiet point' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $caseStart = $source.IndexOf('[[nodiscard]] bool TestFileActionSelectedPathsFileLifecycle')
        $caseNext = $source.IndexOf('[[nodiscard]] bool TestSettingsStoreShortcutDefaultsRoundTrip', $caseStart)
        $caseStart | Should BeGreaterThan -1
        $caseNext | Should BeGreaterThan $caseStart

        $caseBlock = $source.Substring($caseStart, $caseNext - $caseStart)
        $caseBlock | Should Match 'struct RemovalWaitResult final'
        $caseBlock | Should Match 'while \(std::chrono::steady_clock::now\(\) < deadline\)'
        $caseBlock | Should Match 'waitResult\.finalError\.clear\(\)[\s\S]{0,180}std::filesystem::exists\(path,\s*waitResult\.finalError\)'
        $caseBlock | Should Match 'if \(! waitResult\.finalError && ! waitResult\.stillExists\)'
        $caseBlock | Should Match "fault=\{\}, path='\{\}', stillExists=\{\}, finalError=\{\}, observations=\{\}"
    }

    It 'keeps broad Commands app navigation shell focus checks condition-based' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $driveStart = $source.IndexOf('[[nodiscard]] bool TestAppOpenDriveMenusKeepsNavigationShellStable')
        $driveNext = $source.IndexOf('[[nodiscard]] bool TestPaneRefresh', $driveStart)
        $driveStart | Should BeGreaterThan -1
        $driveNext | Should BeGreaterThan $driveStart

        $driveBlock = $source.Substring($driveStart, $driveNext - $driveStart)
        $driveBlock | Should Match 'waitForTargetPaneFocus'
        $driveBlock | Should Match 'std::chrono::steady_clock::now\(\) \+ SelfTest::Scale\(3000ms\)'
        $driveBlock | Should Match 'DescribeWindowHandleForSelfTest\(GetFocus\(\)\)'
        $driveBlock | Should Not Match 'state\.Require\(GetFocus\(\) == folderView \|\| GetFocus\(\) == navigationView'

        $swapStart = $source.IndexOf('[[nodiscard]] bool TestSwapPanesKeepsNavigationShellStable')
        $swapNext = $source.IndexOf('[[nodiscard]] bool TestToggleUiChromeKeepsNavigationShellStable', $swapStart)
        $swapStart | Should BeGreaterThan -1
        $swapNext | Should BeGreaterThan $swapStart

        $swapBlock = $source.Substring($swapStart, $swapNext - $swapStart)
        $swapBlock | Should Match 'expectedFocusedFolderView\s*=\s*g_folderWindow\.GetFolderViewHwnd\(FolderWindow::Pane::Left\)'
        $swapBlock | Should Match 'focusedFolderView=0x\{:X\}'
        $swapBlock | Should Match 'DescribeWindowHandleForSelfTest\(GetFocus\(\)\)'
        $swapBlock | Should Match 'paneRestoreAttempted\s*=\s*true'
        $swapBlock | Should Match 'WaitForAtomicAtLeast\(leftRestoreEnumCount'
        $swapBlock | Should Match 'WaitForAtomicAtLeast\(rightRestoreEnumCount'
        $swapBlock | Should Match 'FocusFolderViewPane\(activePaneBefore\)'
        $swapBlock | Should Not Match 'g_folderWindow\.GetFocusedFolderViewHwnd\(\) == leftFolderView'

        $historyStart = $source.IndexOf('[[nodiscard]] bool TestPaneNavigationViewHistoryDropdownKeyboardNavigation')
        $historyNext = $source.IndexOf('[[nodiscard]] bool TestPaneNavigationViewHistoryDropdownEscapeReturnsFocusToFolderView', $historyStart)
        $historyStart | Should BeGreaterThan -1
        $historyNext | Should BeGreaterThan $historyStart

        $historyBlock = $source.Substring($historyStart, $historyNext - $historyStart)
        $historyBlock | Should Match 'popupStateDeadline\s*=\s*std::chrono::steady_clock::now\(\)\s*\+\s*SelfTest::Scale\(3000ms\)'
        $historyBlock | Should Match 'while\s*\(std::chrono::steady_clock::now\(\)\s*<\s*popupStateDeadline\)'
        $historyBlock | Should Match 'const bool stateReadable\s*=\s*DxUi::DebugGetContextMenuPopupState\(popup,\s*popupState\)'
        $historyBlock | Should Match 'PostMessageW\(popup,\s*WM_KEYDOWN,\s*VK_HOME,\s*0\)'
        $historyBlock | Should Match 'if\s*\(stateReadable\s*&&\s*popupState\.keyboardIndex\.has_value\(\)\s*&&\s*popupState\.keyboardIndex\.value\(\)\s*==\s*0u\)\s*\{\s*popupResult\.popupStateCaptured\s*=\s*true;\s*break;'
        $historyBlock | Should Not Match 'if\s*\(!\s*(?:RedSalamander::)?DxUi::DebugGetContextMenuPopupState\(popup,\s*popupState\)'
    }

    It 'makes the app Shortcuts navigation-shell fixture own its settings and window isolation' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $testStart = $source.IndexOf('[[nodiscard]] bool TestAppShowShortcutsKeepsNavigationShellStable')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestSwapPanesCommand', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"App Shortcuts navigation-shell validation"\)'
        $testBlock | Should Match 'shortcutsBefore\s*=\s*g_settings\.shortcuts'
        $testBlock | Should Match 'g_settings\.shortcuts\s*=\s*ShortcutDefaults::CreateDefaultShortcuts\(\)'
        $testBlock | Should Match 'g_settings\.shortcuts\s*=\s*shortcutsBefore;[\s\S]*DebugReloadShortcutsFromSettings\(\)'
    }

    It 'isolates the Preferences Keyboard reset live interaction fixture' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.HotPathsAndKeyboard.cpp'
        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogKeyboardResetLiveDxInteraction')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogKeyboardExportLiveDxInteraction', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"Preferences Keyboard reset live interaction validation"\)'
        $testBlock | Should Match 'InvokeVisibleDxAction\(getShellHost\(\),\s*UIA_ButtonControlTypeId,\s*cancelButtonText\)'
        $testBlock | Should Match 'WaitForWindowClosed\(prefs,\s*SelfTest::Scale\(3000ms\)\)'
    }

    It 'isolates the pane-filter DxUi surface fixture before global prompt discovery' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Dialogs.cpp'
        $testStart = $source.IndexOf('[[nodiscard]] bool TestPaneFilterPromptUsesDxUiSurface')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPaneFilterPromptLiveDxInteraction', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"pane-filter DxUi surface validation"\)'
        $testBlock | Should Match 'DebugSetFolderViewPaneFilterPromptHelpExpanded\(true\)'
        $testBlock | Should Match 'DebugGetFolderViewPaneFilterPromptSnapshot\(cycle\.expandedHelpSnapshot\)'
    }

    It 'isolates both Compare navigation-shell fixtures before asserting restored focus' {
        $navigation = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Navigation.cpp'
        $viewCommands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $navigationStart = $navigation.IndexOf('[[nodiscard]] bool TestCompareDirectoriesKeepsNavigationShellStable')
        $navigationNext = $navigation.IndexOf('[[nodiscard]] bool TestSwitchPaneFocusKeepsNavigationShellStable', $navigationStart)
        $viewStart = $viewCommands.IndexOf('[[nodiscard]] bool TestAppCompareKeepsNavigationShellStable')
        $viewNext = $viewCommands.IndexOf('[[nodiscard]] bool TestSwapPanesKeepsNavigationShellStable', $viewStart)
        $navigationStart | Should BeGreaterThan -1
        $navigationNext | Should BeGreaterThan $navigationStart
        $viewStart | Should BeGreaterThan -1
        $viewNext | Should BeGreaterThan $viewStart

        $navigationBlock = $navigation.Substring($navigationStart, $navigationNext - $navigationStart)
        $viewBlock = $viewCommands.Substring($viewStart, $viewNext - $viewStart)
        $navigationBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"Compare Directories navigation-shell validation"\)'
        $navigationBlock | Should Match 'WaitForFolderViewPaneFocus\(FolderWindow::Pane::Left,\s*folderView,\s*SelfTest::Scale\(3000ms\)\)'
        $viewBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"App Compare Directories navigation-shell validation"\)'
        $viewBlock | Should Match 'WaitForFolderViewPaneFocus\(FolderWindow::Pane::Left,\s*folderView,\s*SelfTest::Scale\(3000ms\)\)'
        $viewBlock | Should Match 'foreground=0x\{:X\}'
    }

    It 'isolates mouse-opened menu keyboard ordering and preserves split post diagnostics' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $testStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuMouseOpenedPopupProcessesKeyboardBeforeMouseMove')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestMainMenuTopLevelMappingMatchesRawMenu', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"mouse-opened main-menu keyboard ordering validation"\)'
        $testBlock | Should Match 'keyTargetValid'
        $testBlock | Should Match 'keyDownMessageSent'
        $testBlock | Should Match 'keyUpMessageSent'
        $testBlock | Should Match 'keyboardAppliedBeforeMouseMove'
        $testBlock | Should Match 'targetValid=\{\}, keyDownSent=\{\}, keyUpSent=\{\}'
        $testBlock | Should Not Match 'PostMessageW\(keyTarget,\s*WM_KEYDOWN,\s*VK_DOWN,\s*0\)\s*!=\s*FALSE\s*&&\s*PostMessageW'
    }

    It 'reacquires the submenu placement cascade target after root-menu initialization' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $testStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuSubmenuPlacementMatchesSpec')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestAppPreferencesKeepsNavigationShellStable', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"main-menu submenu placement validation"\)'
        $testBlock | Should Match 'RaiseWindowForDirectedSelfTestInput'
        $testBlock | Should Match 'SkipIfExternalProcessOwnsForeground\(state,\s*mainWindow,\s*L"Main-menu submenu placement validation"\)'
        $testBlock | Should Match 'initializedChildIndex\s*=\s*FindFirstCascadeMenuItemIndex\(popupMenu\)'
        $testBlock | Should Match 'childIndexAfterOpen'
        $testBlock | Should Match 'rootPopupValidAfterNavigation'
        $testBlock | Should Match 'navigationKeyDownPosted'
        $testBlock | Should Match 'navigationKeyUpPosted'
    }

    It 'reports locked-desktop clipboard and foreground dependencies as explicit Commands skips' {
        $settings = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $shell = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ShellCommands.cpp'
        $view = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $settings | Should Match 'SkipIfCommandsSelfTestClipboardUnavailable'
        $settings | Should Match 'OS clipboard unavailable for Commands selftest'
        $settings | Should Match 'SkipIfExternalProcessOwnsForeground'
        $settings | Should Match 'foregroundProcessId == GetCurrentProcessId\(\)'
        $shell | Should Match 'SkipIfCommandsSelfTestClipboardUnavailable\(state\) \|\| TestPaneClipboardCutSetsMoveDropEffect'
        $shell | Should Match 'SkipIfCommandsSelfTestClipboardUnavailable\(state\) \|\| TestPaneClipboardPasteShortcutCreatesLinks'
        $view | Should Match 'SkipIfCommandsSelfTestClipboardUnavailable\(state\) \|\| TestSelectionSaveRestoreCommands'
        $view | Should Match 'SkipIfExternalProcessOwnsForeground\(state,\s*mainWindow,\s*L"Navigation-view full-path popup focus restoration"\)'
    }

    It 'keeps Preferences category-tree UIA selection pinned to category-id selection' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ChromeAndPlugins.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategoryTreeExposesLiveUiaSelection')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogShellUsesDxUiChrome', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'DebugSelectPreferencesCategory\(kPrefCategoryGeneral\)'
        $testBlock | Should Match 'DebugSelectPreferencesCategory\(kPrefCategoryViewers\)'
        $testBlock | Should Match 'SelfTest::Scale\(3000ms\)'
        $testBlock | Should Match 'CollectUiaSelectionPatternState\(categoryTreeHost\)'
        $testBlock | Should Match 'selectionMatches\(\)'
        $testBlock | Should Match 'expected=\{\} actual=\{\} title='
        $testBlock | Should Not Match 'clickViewers'
        $testBlock | Should Not Match 'WM_LBUTTONDOWN'
    }

    It 'keeps Preferences debug category selection independent from transient snapshot capture' {
        $source = Get-RSText -Path 'RedSalamander\Preferences.Dialog.cpp'

        $selectorStart = $source.IndexOf('bool PreferencesDialog::DebugSelectCategory')
        $selectorNext = $source.IndexOf('bool PreferencesDialog::DebugSelectPluginsTreeChild', $selectorStart)
        $selectorStart | Should BeGreaterThan -1
        $selectorNext | Should BeGreaterThan $selectorStart

        $selectorBlock = $source.Substring($selectorStart, $selectorNext - $selectorStart)
        $selectorBlock | Should Match 'state->categoryTreeUsesDxUi'
        $selectorBlock | Should Match 'EncodeCategoryNodeId\(category\)'
        $selectorBlock | Should Match 'RequestSelectVisibleItem\(visibleIndex\)'
        $selectorBlock | Should Match '! snapshot\.pluginItemSelected'
        $selectorBlock | Should Match 'SelectCategory\(dlg, \*state, category\);[\s\S]*state->currentCategory == category'
        $selectorBlock | Should Not Match 'return DebugGetSnapshot\(snapshot\) && snapshot\.currentCategory == category;'
    }

    It 'keeps broad-process Preferences navigation on a stable category surface and retires stale UIA providers' {
        $preferencesFamily = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.cpp'
        $panes = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ThemesGeneralPanes.cpp'
        $hotPaths = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.HotPathsAndKeyboard.cpp'
        $fileOpsCompare = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'
        $settings = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $preferencesFamily | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface'
        $preferencesFamily | Should Match 'kRequiredStableSamples\s*=\s*3u'
        $preferencesFamily | Should Match 'DebugSelectPreferencesCategory\(category\)'
        $preferencesFamily | Should Match 'snapshot\.currentCategory != category'

        $panes | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\(\s*kPrefCategoryPanes'
        $hotPaths | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\(\s*kPrefCategoryHotPaths'
        $fileOpsCompare | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\(\s*kPrefCategoryFileOperations'
        $fileOpsCompare | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\(\s*kPrefCategoryCompareDirectories'

        $settings | Should Match 'CloseNonMainTopLevelWindowsForSelfTest[\s\S]{0,900}ReleaseThreadUiAutomationForSelfTest\(\)'
        $hotPaths | Should Match 'WaitForWindowClosed\(prefs,[\s\S]{0,500}ReleaseThreadUiAutomationForSelfTest\(\)'
    }

    It 'keeps Preferences category churn settled, attributable, and bounded under uncontended focus' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'
        $preferencesHeader = Get-RSText -Path 'RedSalamander\Preferences.h'
        $preferencesDialog = Get-RSText -Path 'RedSalamander\Preferences.Dialog.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategorySwitchesDoNotChurnTreeHost')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogScrollHostPreservesRetainedPageState', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'WaitForPreferencesCategoryTreeRenderCountToSettle\(before\)'
        $testBlock | Should Match 'WaitForPreferencesCategoryTreeRenderCountToSettle\(after\)'
        $testBlock | Should Match 'kMaxExpectedCategoryTreeInvalidateDelta = 32u'
        $testBlock | Should Match 'treeInvalidateDelta\s*=\s*after\.categoryTreeDxHostInvalidateCount\s*-\s*before\.categoryTreeDxHostInvalidateCount'
        $testBlock | Should Match 'treeRenderDelta <= treeInvalidateDelta \+ 1u'
        $testBlock | Should Match 'treeRenderDelta > 0u && treeInvalidateDelta <= kMaxExpectedCategoryTreeInvalidateDelta'
        $testBlock | Should Match 'after\.categoryTreeFocused'
        $testBlock | Should Match 'after\.categoryTreeHasSelectedItem'
        $testBlock | Should Match 'after\.visibleCurrentPageChildWindowCount == 1u'
        $testBlock | Should Match 'after\.currentPageRenderedDxHostCount == 1u'
        $testBlock | Should Match 'without runaway invalidation'
        $testBlock | Should Match 'renderDelta=\{\}, invalidateDelta=\{\}'
        $preferencesHeader | Should Match 'uint64_t\s+categoryTreeDxHostInvalidateCount\s*=\s*0u'
        $preferencesDialog | Should Match 'out\.categoryTreeDxHostInvalidateCount\s*=\s*hostState\._categoryTreeHost\.DebugGetInvalidateCount\(\)'
        $testBlock | Should Match 'PostMessageW\(mainWindow, WndMsg::kPaneRestoreFolderFocus, 0, 0\)'
        $testBlock | Should Match 'stale main-window focus restore must not steal focus from Preferences'
        $testBlock | Should Match 'after\.foregroundWindow != before\.foregroundWindow'
        $testBlock | Should Match 'requires a stable foreground window'
        $source | Should Match 'page-navigation focus assertions require a stable foreground window'
    }

    It 'isolates Compare Directories wrap traversal and keeps failures diagnostic-rich' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogCompareDirectoriesTabTraversalLiveDxInteraction')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogCompareDirectoriesRoundTripRestoresDxUiSurface', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'DebugFocusPreferencesCompareDirectoriesTarget\(PreferencesCompareDirectoriesDebugFocusTarget::IgnoreDirectoriesEdit\)'
        $testBlock | Should Match 'isolated forward-wrap traversal'
        $testBlock | Should Match 'actual focus target=\{\}'
        $testBlock | Should Match 'nativeFocus=0x\{:X\}'
    }

    It 'carries selected FolderView rename identity across bounded refresh interleavings' {
        $header = Get-RSText -Path 'RedSalamander\FolderView.h'
        $source = Get-RSText -Path 'RedSalamander\FolderView.Enumeration.cpp'

        $header | Should Match 'PendingRefreshSelectionRename[\s\S]*std::chrono::steady_clock::time_point\s+expiresAt'
        $source | Should Match 'rename\.toDisplayName\.assign\(impact->renamedToDisplayName\)'
        $source | Should Match 'const\s+auto\s+now\s*=\s*std::chrono::steady_clock::now\(\);[\s\S]{0,120}const\s+auto\s+expiresAt\s*=\s*now\s*\+\s*std::chrono::seconds\{30\}'
        $source | Should Match 'rename\.expiresAt\s*=\s*expiresAt'
        $source | Should Match '!\s*refreshSelectionRenameTargetsObserved\[renameIndex\][\s\S]*rename\.fromWasSelected[\s\S]*std::chrono::steady_clock::now\(\)\s*<\s*rename\.expiresAt'
        $source | Should Match '_pendingRefreshSelectionRenames\.push_back\(std::move\(rename\)\)'
        $source | Should Not Match 'unresolvedRefreshesRemaining|kRefreshBudget'
    }

    It 'routes Commands long-path and high-cardinality fixtures through native TestSandbox roots' {
        $search = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'
        $dialogs = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Dialogs.cpp'
        $viewCommands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $search | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"search_index_stream"\)'
        $dialogs | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"pane_rename_long_selection"\)'
        $dialogs | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"item_properties_scroll"\)'
        $viewCommands | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"folder_sort_toggle_stress"\)'
        $viewCommands | Should Match 'WaitForFolderViewSortAndWarmRender\([\s\S]*SelfTest::Scale\(5000ms\)\)'
        $viewCommands | Should Match 'Sort-toggle stress did not reach sort-ready warm rendering'
        $viewCommands | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"viewer_space_synthetic_bucket_metrics"\)'
    }

    It 'keeps sort product-paint observation free of synthetic warm-up and invalidation' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $start = $source.IndexOf('[[nodiscard]] bool WaitForFolderViewSortProductPaint(')
        $end = $source.IndexOf('[[nodiscard]] bool ClearSyntheticTextInputModifiersForFolderViewPerf()', $start)
        $start | Should BeGreaterThan -1
        $end | Should BeGreaterThan $start
        $observer = $source.Substring($start, $end - $start)
        $observer | Should Not Match 'InvalidateRect\(|DebugWarmPaneRendering\(|OnDeferredInit\(|Render\('
        $observer | Should Match 'successfulPresentCount'
        $source | Should Match 'folderView_perf_sort_toggle_legacy_warm_control'
        $source | Should Match 'product_paint_v2'
        $benchmarkStart = $source.IndexOf('[[nodiscard]] bool TestFolderViewPerfSortToggleStress(')
        $benchmarkEnd = $source.IndexOf('[[nodiscard]] bool TestFolderViewSortProductPaintContracts(', $benchmarkStart)
        $benchmarkStart | Should BeGreaterThan -1
        $benchmarkEnd | Should BeGreaterThan $benchmarkStart
        $benchmark = $source.Substring($benchmarkStart, $benchmarkEnd - $benchmarkStart)
        $benchmark | Should Not Match 'ClearJsonlOutput\(|ConfigureJsonlOutput\('
        $benchmark | Should Match 'folder\.sort_jsonl_write_us'
    }

    It 'keeps pre-timer JSONL observations free of writer synchronization' {
        $source = Get-RSText -Path 'Common/Common/PerfJsonl.cpp'
        $start = $source.IndexOf('COMMON_API JsonlDebugSnapshot GetJsonlDebugSnapshotForSelfTest()')
        $end = $source.IndexOf('COMMON_API void ConfigureJsonlOutput(', $start)
        $start | Should BeGreaterThan -1
        $end | Should BeGreaterThan $start
        $snapshot = $source.Substring($start, $end - $start)
        $snapshot | Should Not Match 'scoped_lock|unique_lock|lock_guard|WaitFor|Sleep\('
        $source | Should Match 'is_always_lock_free'
    }

    It 'routes ShellCommands shortcut save temp files through native TestSandbox roots' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ShellCommands.cpp'

        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands,\s*L"shell_shortcut_save_temp"\)'
        $source | Should Not Match 'GetTempPathW'
        $source | Should Not Match 'GetTempFileNameW'
    }

    It 'routes PerformanceTests2 scratch through the unified TestSandbox root' {
        $header = Get-RSText -Path 'Tests\PerformanceTests2\Performance.Tests.pch.h'
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'
        $sources = @(
            'Tests\PerformanceTests2\Performance.Tests.FolderIconEnumerationPerfTest.cpp',
            'Tests\PerformanceTests2\Performance.Tests.FolderIconEnumerationDuplicatePathPerfTest.cpp',
            'Tests\PerformanceTests2\Performance.Tests.FolderViewRefreshDuplicatePathPerfTest.cpp'
        ) | ForEach-Object { Get-RSText -Path $_ }
        $combined = $sources -join "`n"

        $header | Should Match 'AcquirePerformanceTestSandbox'
        $header | Should Match 'kPerformanceTests2HarnessSegment\{L"performance-tests2"\}'
        $header | Should Match 'TestSupport::AcquireTestDirectory'
        $header | Should Match '\.emptyLeafFallback\s*=\s*L"default"'
        $support | Should Match 'REDSALAMANDER_TEST_ROOT'
        $support | Should Match 'REDSALAMANDER_TEST_RUN_ID'
        $support | Should Match 'kRunsDirectoryName'
        $support | Should Match 'kScratchDirectoryName'
        $combined | Should Match 'AcquirePerformanceTestSandbox\(L"folder_icon_enumeration_perf"'
        $combined | Should Match 'AcquirePerformanceTestSandbox\(L"folder_icon_enumeration_duplicate_path_perf"'
        $combined | Should Match 'AcquirePerformanceTestSandbox\(L"folder_view_refresh_duplicate_path_perf_shared"'
        $combined | Should Not Match 'std::filesystem::temp_directory_path'
    }

    It 'routes BatchRename window fixture roots through native TestSandbox roots' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.BatchRename.cpp'

        $source | Should Match 'AcquireBatchRenameCommandsSandboxRoot'
        $source | Should Match 'SelfTest::AcquireTestSandbox\(SelfTest::SelfTestSuite::Commands'
        $source | Should Match 'batch_rename_window_open'
        $source | Should Match 'batch_rename_rules_preview'
        $source | Should Match 'batch_rename_duplicate_source_identity'
        $source | Should Not Match 'L"C:\\\\BatchRename[A-Za-z]*SelfTest"'
        $source | Should Not Match 'const\s+std::filesystem::path\s+root\s*=\s*L"C:\\\\BatchRename'
    }

    It 'routes ViewerPETests fixture files through the unified TestSandbox root' {
        $source = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'

        $source | Should Match 'AcquireViewerPETestSandbox'
        $source | Should Match 'kViewerPEHarnessSegment\{L"viewer-pe"\}'
        $source | Should Match 'TestSupport::AcquireTestDirectory'
        $support | Should Match 'REDSALAMANDER_TEST_ROOT'
        $support | Should Match 'REDSALAMANDER_TEST_RUN_ID'
        $support | Should Match 'kRunsDirectoryName'
        $support | Should Match 'kScratchDirectoryName'
        $source | Should Not Match 'buildDir\s*/\s*L"Viewer(Web|ImgRaw|ImgRawPng|Text|Space|VLC)Tests"'
    }

    It 'keeps shared TestSupport sandbox and environment policies explicit' {
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'

        $support | Should Match 'class ScopedEnvironmentVariable final'
        $support | Should Match 'ReadEnvironmentValue'
        $support | Should Match 'text\.size\(\) > 160u'
        $support | Should Match 'std::wstring_view emptyLeafFallback = L"case"'
        $support | Should Match 'bool includeLeafSegment\s*=\s*true'
        $support | Should Match 'bool cleanExisting\s*=\s*true'
        $support | Should Match 'if \(options\.cleanExisting\)[\s\S]*std::filesystem::remove_all'
    }

    It 'keeps viewer message pumping and typed snapshot polling on bounded shared support' {
        $support = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.Runner.h'
        $viewerPe = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $viewerSqlite = Get-RSText -Path 'Tests\ViewerSqliteTests\ViewerSqlite.Tests.Runner.cpp'
        $windowHost = Get-RSText -Path 'Tests\ProductUiTests\ProductUi.Tests.Runner.cpp'

        $support | Should Match 'size_t PumpPendingMessages\(size_t maxMessageCount = 1024u\)'
        $support | Should Match 'MessagePumpWaitResult PumpMessagesUntil'
        $support | Should Match 'timeoutDiagnostic\.append\(L" timed out after "\)'
        $support | Should Match 'bool WaitForSnapshot'
        $viewerPe | Should Match 'TestSupport::PumpMessagesUntil'
        $viewerPe | Should Match 'TestSupport::WaitForSnapshot<WndMsg::ViewerTextDebugSnapshot>'
        $viewerSqlite | Should Match 'TestSupport::PumpMessagesUntil'
        $viewerSqlite | Should Match 'TestSupport::WaitForSnapshot<WndMsg::ViewerSqliteDebugSnapshot>'
        $viewerPe | Should Not Match 'while \(std::chrono::steady_clock::now\(\) < deadline\)'
        $viewerSqlite | Should Not Match 'while \(std::chrono::steady_clock::now\(\) < deadline\)'
        $windowHost | Should Match 'TestSharedTestSupportPumpsMessagesAndBoundsSnapshotPolling'
        $windowHost | Should Match 'WM_APP \+ 73u'
        $windowHost | Should Match 'budget 25 ms'
    }

    It 'routes MTP fake journal LOCALAPPDATA state through native TestSandbox roots' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.Mtp.cpp'

        $source | Should Match 'AcquireMtpJournalLocalAppDataSandbox'
        $source | Should Match 'SelfTest::AcquireTestSandbox\(SelfTest::SelfTestSuite::CompareDirectories'
        $source | Should Match 'SetEnvironmentVariableW\(L"LOCALAPPDATA",\s*localAppData\.c_str\(\)\)'
        $source | Should Match 'L"mtp_journal_temp_retry"'
        $source | Should Match 'L"mtp_journal_no_temp_puid"'
        $source | Should Match 'L"mtp_overwrite_safety_matrix"'
        $registrations = [regex]::Matches($source, 'SelfTest::RunCase\(\s*options,\s*suite,\s*L"(?<name>[^"]+)"').Count
        $wrapped = [regex]::Matches($source, 'WithMtpJournalSandbox\(\s*L"(?<name>[^"]+)"').Count
        $registrations | Should BeGreaterThan 0
        $wrapped | Should Be $registrations
        $source | Should Match '\+\+nextMtpJournalAttempt'
        $source | Should Match 'wil::scope_exit\([\s\S]*?RestoreMtpJournalLocalAppDataSandbox\(previousLocalAppData\)'
        $source | Should Not Match 'GetEnvironmentVariableW\(L"LOCALAPPDATA"'
        $source | Should Not Match 'getLocalAppDataPath'
    }

    It 'routes Compare dummy filesystem scratch through native TestSandbox roots' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.CoreDiffs.cpp'

        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::CompareDirectories,\s*L"dummy_content"\)'
        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::CompareDirectories,\s*L"normalized_name_collision_preserves_same_side_entries"\)'
        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::CompareDirectories,\s*L"deep_tree"\)'
        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::CompareDirectories,\s*L"invalidate"\)'
        $source | Should Not Match 'CompareSelfTest_'
        $source | Should Not Match 'std::filesystem::path\(L"[A-Z]:\\\\\"\)\s*/\s*\(L"CompareSelfTest_"'
    }

    It 'routes Tools Pester scratch through the unified TestSandbox root' {
        $testSandbox = Get-RSText -Path 'Tools\Modules\Testing\TestSandbox.psm1'
        $runAllTests = Get-RSText -Path 'Tools\Run-AllTests.ps1'
        $specInformationArchitecture = Get-RSText -Path 'Tools\Tests\SpecInformationArchitecture.Tests.ps1'
        $scripts = @(
            'Tools\Tests\WingetValidation.Tests.ps1',
            'Tools\Tests\VcpkgInstallSafety.Tests.ps1',
            'Tools\Tests\ShowPerfRuns.Tests.ps1'
        ) | ForEach-Object { Get-RSText -Path $_ }
        $combined = $scripts -join "`n"

        $testSandbox | Should Match 'function\s+New-RSTestSandboxScratchDirectory'
        $testSandbox | Should Match '\$scratchRoot\s*=\s*Join-Path\s+\$runRoot\s+''scratch'''
        $testSandbox | Should Match 'function\s+Assert-RSTestSandboxContainedPath'
        $testSandbox | Should Not Match 'RSWingetValidationTest_\*|RSVcRuntimeTest_\*|rs-vcpkg-install-root-test\*|rs-vcpkg-single-file-merge-\*|rs-show-perfruns-tests-\*'

        $combined | Should Match 'New-RSTestSandboxScratchDirectory'
        $combined | Should Match "Harness 'tools-pester'"
        $combined | Should Not Match '\[System\.IO\.Path\]::GetTempPath\(\)'

        $specInformationArchitecture | Should Match 'New-RSTestSandboxScratchDirectory'
        $specInformationArchitecture | Should Match 'Invoke-RSTestFixtureGit\s+-Arguments\s+@\(''-C'';\s*\$root;\s*''config'';\s*''core\.longpaths'';\s*''true''\)'
        $specInformationArchitecture | Should Match 'Failed to stage the specification information architecture fixture repository'
        $specInformationArchitecture | Should Match 'Failed to commit the specification information architecture fixture repository'

        $testSandbox | Should Match 'function\s+Get-RSToolingPesterSandboxRoot'
        $testSandbox | Should Match 'function\s+Remove-RSTestSandboxExactRunDirectory'
        $runAllTests | Should Match 'Get-RSToolingPesterSandboxRoot'
        $runAllTests | Should Match 'Pester must use the selected X:\\RedSalamander\.Perf root'
        $runAllTests | Should Not Match 'repo-local trust-boundary override'
    }

    It 'keeps standalone vcpkg merge fixtures inside a unique marked TestSandbox run' {
        $source = Get-RSText -Path 'Tests\vcpkg-merge-synthetic-test.ps1'

        $source | Should Match 'New-RSTestRunContext\s+-RepoRoot\s+\$repoRoot\s+-RunId\s+\$runId'
        $source | Should Match 'New-RSTestSandboxScratchDirectory'
        $source | Should Match "-Harness 'vcpkg-merge-synthetic'"
        $source | Should Match 'Assert-RSTestSandboxContainedPath'
        $source | Should Match 'Remove-RSTestSandboxExactRunDirectory'
        $source | Should Not Match '\.build[\\/]merge-synthetic-test|Remove-Item[^\r\n]*\$testRoot'
        $source | Should Match 'SkipCleanup retains only that exact run'
    }

    It 'preserves bounded Pester assertion and stack details in failed case reasons' {
        $runner = Get-RSText -Path 'Tools\Run-AllTests.ps1'

        $runner | Should Match 'Convert-RSPesterTestResults\s+-TestResults\s+\$pesterTestResults'
    }

    It 'gives retained Preferences page-state activation a broad-order settle budget' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogScrollHostPreservesRetainedPageState')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogRapidSwitchesKeepPageSpecificUiaSubtrees', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $waitStart = $testBlock.IndexOf('const auto waitForCategorySnapshot')
        $waitEnd = $testBlock.IndexOf('const int categoryDpi', $waitStart)
        $waitStart | Should BeGreaterThan -1
        $waitEnd | Should BeGreaterThan $waitStart
        $waitBlock = $testBlock.Substring($waitStart, $waitEnd - $waitStart)
        $waitBlock | Should Match 'SelfTest::Scale\(5000ms\)'
        $waitBlock | Should Match 'snapshot\.currentCategory\s*==\s*expectedCategory[\s\S]{0,180}snapshot\.pageTitle\s*==\s*expectedTitle'
        $waitBlock | Should Match 'snapshot\.pageScrollY\s*==\s*expectedPageScrollY\.value\(\)'

        $routeStart = $testBlock.IndexOf('const auto routeWheelToPageHost')
        $routeEnd = $testBlock.IndexOf('for (size_t iteration = 0;', $routeStart)
        $routeStart | Should BeGreaterThan -1
        $routeEnd | Should BeGreaterThan $routeStart
        $routeBlock = $testBlock.Substring($routeStart, $routeEnd - $routeStart)
        $routeBlock | Should Match 'SelfTest::Scale\(std::chrono::milliseconds\{1000\}\)'
        $routeBlock | Should Match 'raisePreferencesForHitTesting\(\)'
        $routeBlock | Should Match 'state\.Skip\(std::format\(L"Preferences repeated wheel routing requires foreground ownership'
        $routeBlock | Should Match 'windowAtWheelPoint\s*==\s*pageHost\s*\|\|\s*IsChild\(pageHost,\s*windowAtWheelPoint\)'
        $routeBlock | Should Match 'WaitForPreferencesCategoryTreeRenderCountToSettle\(wheelBaselineSnapshot\)'
        $routeBlock | Should Match 'outTreeRenderCountBeforeWheel\s*=\s*wheelBaselineSnapshot\.categoryTreeDxHostRenderCount'
    }

    It 'unwinds retained Plugins children before parent-grid UIA validation' {
        $plugins = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ChromeAndPlugins.cpp'
        $lists = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ViewersAndKeyboardLists.cpp'

        $mainStart = $plugins.IndexOf('[[nodiscard]] bool TestPreferencesDialogPluginsPageExposesLiveGridSelection')
        $mainEnd = $plugins.IndexOf('[[nodiscard]] bool TestPreferencesDialogPluginsMainListHeaderDragReordersColumnsWithoutSort', $mainStart)
        $mainStart | Should BeGreaterThan -1
        $mainEnd | Should BeGreaterThan $mainStart
        $mainBlock = $plugins.Substring($mainStart, $mainEnd - $mainStart)
        $mainBlock | Should Match 'snapshot\.pluginItemSelected\s*\|\|\s*snapshot\.pluginsDetailsActive'
        $mainBlock | Should Match 'SendMessageW\(categoryTreeHost,\s*WM_KEYDOWN,\s*VK_LEFT'
        $mainBlock | Should Match 'value\.pluginsPaneVisible\s*&&\s*value\.pluginsMainListRowCount\s*>\s*0u'

        $customStart = $lists.IndexOf('[[nodiscard]] bool TestPreferencesDialogPluginsCustomPathsPageExposesLiveGridSelection')
        $customEnd = $lists.IndexOf('} // namespace', $customStart)
        $customStart | Should BeGreaterThan -1
        $customEnd | Should BeGreaterThan $customStart
        $customBlock = $lists.Substring($customStart, $customEnd - $customStart)
        $customBlock | Should Match 'snapshot\.pluginItemSelected\s*\|\|\s*snapshot\.pluginsDetailsActive'
        $customBlock | Should Match 'SendMessageW\(categoryTreeHost,\s*WM_KEYDOWN,\s*VK_LEFT'
        $customBlock | Should Match 'const HWND activePage\s*=\s*DebugGetPreferencesActivePageHandle\(\)'
        $customBlock | Should Match 'WaitForAnyVisibleGridSelectionState\(\s*activePage'
        $customBlock | Should Match 'pluginsSelectedCustomPathText\s*==\s*customPathAText'
        $customBlock | Should Match 'pluginsSelectedCustomPathText\s*==\s*customPathBText'
    }

    It 'uses deterministic retryable category-tree boundary routes in broad-order Preferences coverage' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'

        $reverseStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategoryTreeReverseKeyboardNavigation')
        $reverseEnd = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategoryTreePageNavigation', $reverseStart)
        $reverseStart | Should BeGreaterThan -1
        $reverseEnd | Should BeGreaterThan $reverseStart
        $reverseBlock = $source.Substring($reverseStart, $reverseEnd - $reverseStart)
        $reverseBlock | Should Match 'bool returnedHome\s*=\s*waitForCategoryTreeReadyForKey'
        $reverseBlock | Should Match '! returnedHome\s*&&\s*DebugFocusPreferencesCategoryTree\(\)\s*&&\s*DebugSendPreferencesCategoryTreeKey\(VK_HOME\)'

        $boundaryStart = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategoryTreeBoundaryNavigationFromScrolledState')
        $boundaryEnd = $source.IndexOf('[[nodiscard]] bool TestPreferencesDialogThemesHeaderResizeChangesVisibleWidth', $boundaryStart)
        $boundaryStart | Should BeGreaterThan -1
        $boundaryEnd | Should BeGreaterThan $boundaryStart
        $boundaryBlock = $source.Substring($boundaryStart, $boundaryEnd - $boundaryStart)
        $boundaryBlock | Should Match 'const auto sendBoundaryKey'
        $boundaryBlock | Should Match 'DebugSendPreferencesCategoryTreeKey\(virtualKey\)'
        $boundaryBlock | Should Match 'SelfTest::Scale\(std::chrono::milliseconds\{3000\}\)'
        $boundaryBlock | Should Not Match 'SendMessageW\(categoryTreeHost,\s*WM_KEY(?:DOWN|UP),\s*VK_(?:END|HOME)'
    }

    It 'quiesces asynchronous UI state before broad-order preview, overlay, Preferences, and Find fixtures' {
        $settings = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $themeOverlay = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ThemeOverlay.cpp'
        $themes = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ThemesGeneralPanes.cpp'
        $keyboard = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.HotPathsAndKeyboard.cpp'
        $editorsMouse = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.PluginsThemesAdvanced.cpp'
        $search = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'
        $findWindow = Get-RSText -Path 'RedSalamander\FindFilesWindow.cpp'

        $closePreview = [regex]::Match($settings, 'bool\s+CloseActivePreviewPaneForSelfTest[\s\S]{0,1600}?\n\}')
        $closePreview.Success | Should Be $true
        $closePreview.Value | Should Match '! preview\.active\s*&&\s*preview\.previewDirectChildCount\s*==\s*0u'

        $isolationStart = $settings.IndexOf('[[nodiscard]] bool PrepareMainWindowForIsolatedUiCase')
        $isolationEnd = $settings.IndexOf('void FocusFolderViewPane', $isolationStart)
        $isolationBlock = $settings.Substring($isolationStart, $isolationEnd - $isolationStart)
        $leftTerminalClose = $isolationBlock.IndexOf('DebugCloseTerminalPane(FolderWindow::Pane::Left)')
        $rightTerminalClose = $isolationBlock.IndexOf('DebugCloseTerminalPane(FolderWindow::Pane::Right)')
        $previewClose = $isolationBlock.IndexOf('CloseActivePreviewPaneForSelfTest')
        $leftTerminalClose | Should BeGreaterThan -1
        $rightTerminalClose | Should BeGreaterThan $leftTerminalClose
        $previewClose | Should BeGreaterThan $rightTerminalClose
        @($isolationBlock | Select-String -Pattern 'WaitForFolderViewPaneFocus\(' -AllMatches).Matches.Count | Should Be 2
        $isolationBlock | Should Match 'for\s*\(size_t settleAttempt = 0u; settleAttempt < 3u; \+\+settleAttempt\)[\s\S]{0,240}?sleep_for\(std::chrono::milliseconds\{20\}\);[\s\S]{0,120}?PumpPendingMessages\(\);'
        $isolationBlock | Should Match 'ClearPaneNavigationTransientStateForSelfTest\(FolderWindow::Pane::Left\)[\s\S]{0,500}?Main folder view focus was not stable after input settling'
        $settings | Should Match 'void\s+ClearPaneIncrementalSearchForSelfTest[\s\S]{0,600}?DebugExitIncrementalSearch\(pane\)'
        $settings | Should Match 'ClearPaneIncrementalSearchForSelfTest[\s\S]{0,500}?for\s*\(size_t attempt = 0u; attempt < 2u; \+\+attempt\)[\s\S]{0,180}?PumpPendingMessages\(\);[\s\S]{0,100}?DebugExitIncrementalSearch\(pane\)'
        $settings | Should Match 'bool\s+SelectPublishedFindResult[\s\S]{0,1200}?WaitForFindSnapshot\(containsPath[\s\S]{0,500}?DebugSelectFindFilesWindowResult\(fullPath\)[\s\S]{0,700}?selectedResultCount == 1u'
        $folderViewHeader = Get-RSText -Path 'RedSalamander\FolderView.h'
        $folderViewInteraction = Get-RSText -Path 'RedSalamander\FolderView.Interaction.cpp'
        $folderWindowHeader = Get-RSText -Path 'RedSalamander\FolderWindow.h'
        $folderWindowCommands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'
        $folderViewHeader | Should Match 'void\s+DebugExitIncrementalSearch\(\)\s+noexcept;'
        $folderViewInteraction | Should Match 'void\s+FolderView::DebugExitIncrementalSearch\(\)\s+noexcept\s*\{\s*ExitIncrementalSearch\(\);\s*\}'
        $folderWindowHeader | Should Match 'void\s+DebugExitIncrementalSearch\(Pane pane\)\s+noexcept;'
        $folderWindowCommands | Should Match 'void\s+FolderWindow::DebugExitIncrementalSearch\(Pane pane\)\s+noexcept[\s\S]{0,220}?DebugExitIncrementalSearch\(\)'

        $fileOps = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.FileOps.cpp'
        $fileOps | Should Match 'autoCollapseDeadline[\s\S]{0,900}?taskAutoCollapsedOnCompletion[\s\S]{0,240}?completedAutoCollapsedCount >= 1u'

        $perfStart = $themeOverlay.IndexOf('[[nodiscard]] bool TestThemeCycleOverlayPerfBaseline')
        $perfEnd = $themeOverlay.IndexOf('void RunThemeCycleOverlayCommandsSelfTestCases', $perfStart)
        $perfStart | Should BeGreaterThan -1
        $perfEnd | Should BeGreaterThan $perfStart
        $perfBlock = $themeOverlay.Substring($perfStart, $perfEnd - $perfStart)
        $perfBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"theme-cycle overlay performance validation"\)'
        $perfBlock | Should Match 'DebugGetThemeCycleOverlayWindowHandle\(\)'
        $perfBlock | Should Not Match 'FindWindowW\(L"RedSalamander\.ThemeCycleOverlayWindow"'
        $perfBlock | Should Match 'DestroyWindow\(retainedOverlay\)'
        $perfBurst = [regex]::Match($perfBlock, 'for\s*\(uint64_t iteration = 0u; iteration < kIterationCount; \+\+iteration\)[\s\S]{0,900}?\n\s*\}')
        $perfBurst.Success | Should Be $true
        $perfBurst.Value | Should Not Match 'PumpPendingMessages\(\)'
        $themeOverlay | Should Match 'SetThemeWithoutOverlay[\s\S]{0,420}DebugHideThemeCycleOverlay\(\);\s*PumpPendingMessages\(\);'

        foreach ($fixture in @(
                @{ Source = $themes; Start = 'TestPreferencesDialogThemesSearchRoundTripPreservesRetainedState'; Context = 'Preferences Themes retained-search round-trip validation' },
                @{ Source = $keyboard; Start = 'TestPreferencesDialogKeyboardLiveSearchDxInteraction'; Context = 'Preferences Keyboard live-search interaction validation' },
                @{ Source = $editorsMouse; Start = 'TestPreferencesDialogEditorsAndMouseRoundTripRestoreDxUiNotes'; Context = 'Preferences Editors/Mouse note-surface round-trip validation' },
                @{ Source = $search; Start = 'TestFindDialogRecursiveLocalSearchAndIndexAvailability'; Context = 'recursive local Find and indexed-backend availability validation' },
                @{ Source = $search; Start = 'TestFindDialogResultShortcutsUseShellClipboardAndFileActions'; Context = 'Find result shortcut clipboard and file-action validation' })) {
            $start = $fixture.Source.IndexOf($fixture.Start)
            $start | Should BeGreaterThan -1
            $block = $fixture.Source.Substring($start, [Math]::Min(1800, $fixture.Source.Length - $start))
            $block | Should Match ([regex]::Escape("PrepareMainWindowForIsolatedUiCase(mainWindow, state, L`"$($fixture.Context)`")"))
        }

        foreach ($fixtureName in @(
                'TestFindDialogHeaderClickSortsResults',
                'TestFindDialogRestoresResizedGridLayout')) {
            $start = $search.IndexOf($fixtureName)
            $start | Should BeGreaterThan -1
            $block = $search.Substring($start, [Math]::Min(7000, $search.Length - $start))
            $block | Should Match 'SelectPublishedFindResult\(selectedPath,\s*SelfTest::Scale\(3000ms\),\s*&snapshot\)'
        }

        $footerStart = $themes.IndexOf('[[nodiscard]] bool TestPreferencesDialogShellFooterAccessKeysRouteExpectedActions')
        $footerEnd = $themes.IndexOf('[[nodiscard]] bool TestPreferencesDialogPanesRoundTripRestoresDxUiSurface', $footerStart)
        $footerStart | Should BeGreaterThan -1
        $footerEnd | Should BeGreaterThan $footerStart
        $footerBlock = $themes.Substring($footerStart, $footerEnd - $footerStart)
        $footerBlock | Should Match 'DebugSelectPreferencesCategory\(kPrefCategoryGeneral\)[\s\S]{0,500}?waiting for settled General snapshot'

        $keyboardStart = $keyboard.IndexOf('[[nodiscard]] bool TestPreferencesDialogKeyboardLiveSearchDxInteraction')
        $keyboardEnd = $keyboard.IndexOf('[[nodiscard]] bool TestPreferencesDialogKeyboardResetLiveDxInteraction', $keyboardStart)
        $keyboardBlock = $keyboard.Substring($keyboardStart, $keyboardEnd - $keyboardStart)
        $keyboardBlock | Should Match 'CollectVisibleDescendantValuePatternStateByNameWithMessagePump\(\s*activePage,\s*UIA_EditControlTypeId,\s*expectedName'
        $keyboardBlock | Should Match 'FocusWindowAndWait\(targetCategoryTreeHost[\s\S]{0,420}?PumpPendingMessages\(\);\s*state\.Require\(DebugSelectPreferencesCategory\(kPrefCategoryKeyboard\)'

        $compareOptions = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.CompareOptions.cpp'
        $compareOptions | Should Match 'bool\s+FocusCompareDirectoriesOptionsTargetAndWait[\s\S]{0,1500}?DebugFocusCompareDirectoriesOptionsTargetForWindow'
        $enterEscapeStart = $compareOptions.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsEnterAndEscapeRouteDefaultCancel')
        $enterEscapeEnd = $compareOptions.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsAccessKeysFocusExpectedControls', $enterEscapeStart)
        $enterEscapeBlock = $compareOptions.Substring($enterEscapeStart, $enterEscapeEnd - $enterEscapeStart)
        $enterEscapeBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"Compare Directories options Enter/Escape routing validation"\)'
        $enterEscapeBlock | Should Match 'FocusCompareDirectoriesOptionsTargetAndWait\(\s*compare,\s*CompareDirectoriesOptionsDebugFocusTarget::CompareSubdirectoriesToggle'
        $themeCycleStart = $compareOptions.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsThemeCycleKeepsSurfaceLegible')
        $themeCycleEnd = $compareOptions.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsPointerClickTogglesLiveDxInteraction', $themeCycleStart)
        $themeCycleBlock = $compareOptions.Substring($themeCycleStart, $themeCycleEnd - $themeCycleStart)
        $themeCycleBlock | Should Match 'FocusCompareDirectoriesOptionsTargetAndWait\(\s*compare,\s*CompareDirectoriesOptionsDebugFocusTarget::IgnoreFilesEdit'

        $viewCommands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $viewCommands | Should Match 'TestFolderViewPerfRelayoutChurnWhileScrolled[\s\S]{0,700}?PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"FolderView relayout churn performance validation"\)'
        $viewCommands | Should Match 'TestFolderViewPerfRefreshPreservation[\s\S]{0,700}?PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"FolderView refresh-preservation performance validation"\)'
        $hugeScaleStart = $viewCommands.IndexOf('[[nodiscard]] bool TestFolderViewPerfHugeFolderScale')
        $hugeScaleEnd = $viewCommands.IndexOf('[[nodiscard]] bool CreateFolderViewColdFirstVisitFixture', $hugeScaleStart)
        $hugeScaleStart | Should BeGreaterThan -1
        $hugeScaleEnd | Should BeGreaterThan $hugeScaleStart
        $hugeScaleBlock = $viewCommands.Substring($hugeScaleStart, $hugeScaleEnd - $hugeScaleStart)
        $hugeScaleBlock | Should Match 'ClearPaneIncrementalSearchForSelfTest\(FolderWindow::Pane::Left\)'

        $submenuStart = $viewCommands.IndexOf('[[nodiscard]] bool TestMainMenuSubmenuPlacementMatchesSpec')
        $submenuEnd = $viewCommands.IndexOf('[[nodiscard]] bool TestAppPreferencesKeepsNavigationShellStable', $submenuStart)
        $submenuBlock = $viewCommands.Substring($submenuStart, $submenuEnd - $submenuStart)
        $submenuBlock | Should Match '! submenuObserved\.load\(std::memory_order_acquire\)[\s\S]{0,180}?SkipIfExternalProcessOwnsForeground\(state,\s*mainWindow,\s*L"Main-menu submenu placement keyboard routing"\)'

        $editorsStart = $editorsMouse.IndexOf('[[nodiscard]] bool TestPreferencesDialogEditorsAndMouseRoundTripRestoreDxUiNotes')
        # This is the final fixture in its translation unit, so its contract block
        # extends to end-of-file rather than to a following test declaration.
        $editorsEnd = $editorsMouse.Length
        $editorsBlock = $editorsMouse.Substring($editorsStart, $editorsEnd - $editorsStart)
        $editorsBlock | Should Match 'DebugSelectPreferencesCategory\(category\)'
        $editorsBlock | Should Match 'DebugSelectPreferencesCategory\(kPrefCategoryGeneral\)'
        $editorsBlock | Should Not Match 'SendMessageW\(categoryTreeHost,\s*WM_KEY(?:DOWN|UP),\s*VK_(?:HOME|DOWN)'

        $findWindow | Should Match 'bool\s+DebugWaitForFindFilesWindowIdle\(uint32_t timeoutMs\)[\s\S]{0,280}return\s+g_findFilesWindow\s*&&\s*findWindow\s*&&\s*IsWindow\(findWindow\)\s*!=\s*FALSE'
    }

    It 'keeps gated test sources inside TestSandbox instead of raw temp or profile roots' {
        $forbiddenPatterns = [ordered]@{
            'std::filesystem::temp_directory_path' = 'std::filesystem::temp_directory_path\s*\('
            'GetTempPath' = '\bGetTempPath(?:W|A)?\s*\('
            'GetTempFileName' = '\bGetTempFileName(?:W|A)?\s*\('
            'PowerShell GetTempPath' = '\[System\.IO\.Path\]::GetTempPath\(\)'
            'LOCALAPPDATA getenv' = 'GetEnvironmentVariableW\s*\(\s*L"LOCALAPPDATA"'
            'C getenv temp/profile' = 'std::getenv\s*\(\s*"(?:LOCALAPPDATA|TEMP|TMP)"'
            'legacy Compare drive root' = 'CompareSelfTest_'
            'legacy cross-volume drive root' = 'RedSalamanderCrossVolumeSelfTest_'
            'legacy BatchRename drive root' = '[A-Z]:\\+BatchRename[A-Za-z]*SelfTest'
            'legacy DxUiGallery artifact root' = 'Specs\\TestRuns\\DxUiGallery'
            'legacy local_scratch artifact root' = 'Specs\\TestRuns\\local_scratch'
        }

        $syntheticViolation = @'
std::filesystem::temp_directory_path();
GetTempPathW(0, nullptr);
GetTempFileNameW(nullptr, nullptr, 0, nullptr);
[System.IO.Path]::GetTempPath()
GetEnvironmentVariableW(L"LOCALAPPDATA", nullptr, 0);
std::getenv("TEMP");
Y:\CompareSelfTest_dummy
C:\RedSalamanderCrossVolumeSelfTest_123
C:\\BatchRenameWindowSelfTest
Specs\TestRuns\DxUiGallery
Specs\TestRuns\local_scratch
'@
        foreach ($entry in $forbiddenPatterns.GetEnumerator()) {
            $syntheticViolation | Should Match $entry.Value
        }

        $findings = foreach ($file in Get-RSTestSourceContractFiles) {
            $text = Get-Content -LiteralPath $file.FullName -Raw
            $relative = Get-RSRelativeTestSourcePath -Root $repoRoot -Path $file.FullName
            foreach ($entry in $forbiddenPatterns.GetEnumerator()) {
                if ($relative -ieq 'Tools\Tests\RunAllTestsPlan.Tests.ps1' -and $entry.Key -like 'legacy *') {
                    continue
                }

                if ($text -match $entry.Value) {
                    "$relative contains forbidden test root acquisition pattern: $($entry.Key)"
                }
            }
        }

        ($findings -join "`n") | Should Be ''
    }

    It 'routes SettingsStore app files through the unified TestSandbox root during test runs' {
        $source = Get-RSText -Path 'Common\Common\SettingsStore.cpp'

        $source | Should Match 'REDSALAMANDER_TEST_ROOT'
        $source | Should Match 'REDSALAMANDER_TEST_RUN_ID'
        $source | Should Match 'settings-store'
        $source | Should Match 'runs'
        $source | Should Match 'scratch'
        $source | Should Match 'GetUnifiedTestSettingsDirectoryPathFromEnvironment'
        $source | Should Match 'GetSettingsDirectoryPath\(\)[\s\S]*GetUnifiedTestSettingsDirectoryPathFromEnvironment\(\)'
    }

    It 'keeps SettingsStore TestSandbox path overrides behind ENABLE_TESTS' {
        $source = Get-RSText -Path 'Common\Common\SettingsStore.cpp'

        $source | Should Match '#ifdef ENABLE_TESTS[\s\S]*GetUnifiedTestSettingsDirectoryPathFromEnvironment'
        $source | Should Match 'GetSettingsDirectoryPath\(\)[\s\S]*#ifdef ENABLE_TESTS[\s\S]*GetUnifiedTestSettingsDirectoryPathFromEnvironment\(\)[\s\S]*#endif'
    }

    It 'moves Compare foreground service capture files into TestSandbox instead of process temp' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'

        $source | Should Match 'AcquireTestSandbox\(SelfTest::SelfTestSuite::CompareDirectories,\s*L"foreground_search_service_stdout"'
        $source | Should Match 'foreground_search_service_stdout'
        $source | Should Not Match 'GetTempPathW'
        $source | Should Not Match 'GetTempFileNameW'
    }

    It 'wraps foreground search service selftest processes in a kill-on-close JobObject' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'

        $source | Should Match 'CreateKillOnCloseJob'
        $source | Should Match 'JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE'
        $source | Should Match 'SetInformationJobObject'
        $source | Should Match 'AssignProcessToJobObject'
        $source | Should Match 'CREATE_SUSPENDED\s*\|\s*CREATE_NO_WINDOW'
        $source | Should Match 'ResumeThread'
        $source | Should Match 'wil::unique_handle\s+_job'
        $source | Should Match '_job\.reset\(\)'
        $source | Should Match 'Foreground search service JobObject'

        $readyStart = $source.IndexOf('[[nodiscard]] bool WaitUntilReady')
        $readyNext = $source.IndexOf('[[nodiscard]] bool DrainCapturedOutput', $readyStart)
        $readyStart | Should BeGreaterThan -1
        $readyNext | Should BeGreaterThan $readyStart

        $readyBlock = $source.Substring($readyStart, $readyNext - $readyStart)
        $readyBlock | Should Match 'WaitForPipeReady\(outError\)'
        $readyBlock | Should Match 'SearchServiceBroker::GetStatus\(status\)'
        $readyBlock | Should Match 'EqualsIgnoreCase\(status\.pipeName,\s*_pipeName\)'
        $readyBlock | Should Match 'expectedPipe=''\{\}'' lastPipe=''\{\}'''
        $readyBlock | Should Match 'TryCaptureExitedOutputForFailure\(\)'
        $source | Should Match 'SearchServiceBroker::RequestShutdown\(_pipeName,\s*timeoutMs\)'
        $source | Should Match 'ShutdownAndWaitForExitAndCapture'
        $source | Should Not Match '--max-requests='
    }

    It 'keeps broad-order foreground Search service failures process-diagnostic' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'

        $coldStart = $source.IndexOf('L"search_service_sqlite_cold_start_stale_root_refreshes_before_query"')
        $coldEnd = $source.IndexOf('L"search_service_sqlite_external_rotation_refreshes_without_retry"', $coldStart)
        $coldStart | Should BeGreaterThan -1
        $coldEnd | Should BeGreaterThan $coldStart
        $coldBlock = $source.Substring($coldStart, $coldEnd - $coldStart)
        $coldBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $coldBlock | Should Match 'service\.TryCaptureExitedOutputForFailure\(\)'

        $duplicateStart = $source.IndexOf('L"search_service_foreground_rejects_second_instance"')
        $duplicateEnd = $source.IndexOf('L"search_service_foreground_logs_request_status"', $duplicateStart)
        $duplicateStart | Should BeGreaterThan -1
        $duplicateEnd | Should BeGreaterThan $duplicateStart
        $duplicateBlock = $source.Substring($duplicateStart, $duplicateEnd - $duplicateStart)
        $duplicateBlock | Should Match 'PrepareSearchCaseRoot\(root,\s*L"search_service_foreground_rejects_second_instance",\s*caseRoot\)'
        $duplicateBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*storageRootArgument\)'
        $duplicateBlock | Should Match 'std::format\(L"--storage-root=\{\}",\s*caseRoot\.wstring\(\)\)'
        $duplicateBlock | Should Match 'primaryExitSummary\s*=\s*service\.TryCaptureExitedOutputForFailure\(\)'

        $rejectionStart = $source.IndexOf('L"local_search_service_root_rejection_does_not_arm_transport_cooldown"')
        $rejectionEnd = $source.IndexOf('L"search_service_transient_parent_failure_is_cached_and_warns_batch_and_completion"', $rejectionStart)
        $rejectionStart | Should BeGreaterThan -1
        $rejectionEnd | Should BeGreaterThan $rejectionStart
        $rejectionBlock = $source.Substring($rejectionStart, $rejectionEnd - $rejectionStart)
        $rejectionBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArguments\)'
        $rejectionBlock | Should Match 'rejectedServiceExitSummary\s*=\s*service\.TryCaptureExitedOutputForFailure\(\)'
    }

    It 'keeps foreground Search service stdout tests independent from hidden readiness requests' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'

        $idleStart = $source.IndexOf('L"search_service_sqlite_idle_maintenance_queue_and_completion"')
        $idleNext = $source.IndexOf('L"search_service_sqlite_delete_burst_maintenance_preserves_query_parity"', $idleStart)
        $idleStart | Should BeGreaterThan -1
        $idleNext | Should BeGreaterThan $idleStart
        $idleBlock = $source.Substring($idleStart, $idleNext - $idleStart)
        $idleBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $idleBlock | Should Match 'SearchServiceBroker::GetStatus\(queuedStatus\)'
        $idleBlock | Should Match 'SearchServiceBroker::GetStatus\(completedStatus\)'
        $idleBlock | Should Match 'service\.ShutdownAndWaitForExitAndCapture'

        $invalidStart = $source.IndexOf('L"search_service_sqlite_invalid_store_falls_back_live_scan"')
        $invalidNext = $source.IndexOf('L"search_service_sqlite_query_failure_falls_back_live_scan"', $invalidStart)
        $invalidStart | Should BeGreaterThan -1
        $invalidNext | Should BeGreaterThan $invalidStart
        $invalidBlock = $source.Substring($invalidStart, $invalidNext - $invalidStart)
        $invalidBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $invalidBlock | Should Match 'SearchServiceBroker::GetStatus\(status\)'
        $invalidBlock | Should Match 'SearchServiceBroker::Query\(request'
        $invalidBlock | Should Match 'service\.ShutdownAndWaitForExitAndCapture'

        $pendingStart = $source.IndexOf('L"search_service_sqlite_status_reports_pending_legacy_import"')
        $pendingNext = $source.IndexOf('L"search_service_binary_uses_console_subsystem"', $pendingStart)
        $pendingStart | Should BeGreaterThan -1
        $pendingNext | Should BeGreaterThan $pendingStart
        $pendingBlock = $source.Substring($pendingStart, $pendingNext - $pendingStart)
        $pendingBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $pendingBlock | Should Match 'SearchServiceBroker::GetStatus\(status\)'
        $pendingBlock | Should Match 'service\.ShutdownAndWaitForExitAndCapture'

        $warmStart = $source.IndexOf('L"search_service_sqlite_startup_warms_overridden_roots"')
        $warmNext = $source.IndexOf('L"search_service_sqlite_startup_warmup_failure_status_roundtrip"', $warmStart)
        $warmStart | Should BeGreaterThan -1
        $warmNext | Should BeGreaterThan $warmStart
        $warmBlock = $source.Substring($warmStart, $warmNext - $warmStart)
        $warmBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $warmBlock | Should Match 'SearchServiceBroker::GetStatus\(status\)'
        $warmBlock | Should Match 'SearchServiceBroker::Query\(request'
        $warmBlock | Should Match 'SearchServiceBroker::GetStatus\(afterQueryStatus\)'
        $warmBlock | Should Match 'service\.ShutdownAndWaitForExitAndCapture'

        $logStart = $source.IndexOf('L"search_service_foreground_logs_request_status"')
        $logNext = $source.IndexOf('L"search_service_query_reports_live_progress"', $logStart)
        $logStart | Should BeGreaterThan -1
        $logNext | Should BeGreaterThan $logStart
        $logBlock = $source.Substring($logStart, $logNext - $logStart)
        $logBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $logBlock | Should Match 'SearchServiceBroker::Query\(request'
        $logBlock | Should Match 'SearchServiceBroker::GetStatus\(status\)'
        $logBlock | Should Match 'service\.ShutdownAndWaitForExitAndCapture'
    }

    It 'keeps Compare live compact requests bound to an explicit pipe with captured-output diagnostics' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'

        $testStart = $source.IndexOf('L"search_service_compact_request_roundtrip"')
        $testNext = $source.IndexOf('L"search_service_sqlite_status_reports_maintenance_history"', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'kExplicitCompactLargeEntryCount\s*=\s*2048u'
        $testBlock | Should Match 'kExplicitCompactRetainedEntryCount\s*=\s*1800u'
        $testBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $testBlock | Should Match 'WaitForSearchServiceStatus\(state,\s*preCompactStatus,\s*pipeName,\s*L"live compact request preflight service"\)'
        $testBlock | Should Match '! preCompactStatus\.maintenanceQueued'
        $testBlock | Should Match '! preCompactStatus\.maintenanceRunning'
        $testBlock | Should Match 'requestCompactArguments\{L"--request-compact",\s*std::format\(L"--pipe-name=\{\}",\s*pipeName\)\}'
        $testBlock | Should Match 'RunProcessAndCaptureOutput\([\s\S]*servicePath\.wstring\(\),\s*requestCompactArguments'
        $testBlock | Should Match 'requestCompactOutput\(result\.output\.begin\(\),\s*result\.output\.end\(\)\)'
        $testBlock | Should Match 'Expected --request-compact exit code 0, got \{\}\. output=''\{\}'''
        $testBlock | Should Match 'service\.ShutdownAndWaitForExitAndCapture'
        $testBlock | Should Match 'serviceOutput\.contains\("Maintenance running"\)'
        $testBlock | Should Match 'serviceOutput\.contains\("Maintenance completed"\)'
        $testBlock | Should Not Match 'RunProcessAndCaptureOutput\(servicePath\.wstring\(\),\s*L"--request-compact"'
    }

    It 'keeps the shared child-process runner contained, concurrently drained, and parity-tested' {
        $header = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.ChildProcess.h'
        $compare = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'
        $cases = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'
        $probe = Get-RSText -Path 'RedSalamanderSearchService\Main.cpp'

        $header | Should Match 'JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE'
        $header | Should Match 'PROC_THREAD_ATTRIBUTE_HANDLE_LIST'
        $header | Should Match 'CREATE_SUSPENDED \| CREATE_NO_WINDOW \| EXTENDED_STARTUPINFO_PRESENT'
        $header | Should Match 'AssignProcessToJobObject[\s\S]*ResumeThread'
        $header | Should Match 'std::jthread stdoutDrain'
        $header | Should Match 'std::jthread stderrDrain'
        $header | Should Match 'maxStdoutBytes'
        $header | Should Match 'maxStderrBytes'
        $header | Should Match 'QuoteWindowsCommandLineArgument'
        $compare | Should Match 'TestSupport::RunChildProcess'
        $compare | Should Not Match 'WaitForSingleObject\(process\.get\(\),\s*timeoutMs\)[\s\S]*ReadFile\(readPipe\.get\(\)'
        $cases | Should Match 'L"test_support_child_process_runner_contract"'
        $cases | Should Match 'ChildProcessStatus::TimedOut'
        $cases | Should Match 'ChildProcessStatus::Cancelled'
        $cases | Should Match 'HANDLE_CLOSED'
        $cases | Should Match '--test-support-child-probe=console-state'
        $cases | Should Match 'consoleState\.stdoutBytes == "N"'
        $probe | Should Match 'GetConsoleWindow\(\) == nullptr'
        $probe | Should Match '--test-support-child-probe=delayed-marker'
        $probe | Should Match '#ifdef ENABLE_TESTS[\s\S]*TryRunTestSupportChildProbe'
    }

    It 'keeps the legacy breadcrumb peer fixture suspended and self-contained' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FileOperations.Scope.Tests.ReviewRemediation.cpp'
        $breadcrumb = Get-RSText -Path 'RedSalamander\FileOperationMoveBreadcrumb.cpp'
        $start = $source.IndexOf('[[nodiscard]] bool StartSuspendedLegacyBreadcrumbPeerForSelfTest')
        $next = $source.IndexOf('[[nodiscard]] bool RunFileOpsLegacyBreadcrumbPolicyChecks', $start)
        $caseNext = $source.IndexOf('[[nodiscard]] bool RunFileOpsInterruptedMoveWriterChecks', $next)
        $start | Should BeGreaterThan -1
        $next | Should BeGreaterThan $start
        $caseNext | Should BeGreaterThan $next

        $fixture = $source.Substring($start, $next - $start)
        $fixture | Should Match 'CREATE_SUSPENDED\s*\|\s*CREATE_NO_WINDOW'
        $fixture | Should Match 'JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE'
        $fixture | Should Match 'AssignProcessToJobObject'
        $fixture | Should Not Match 'ResumeThread'
        $fixture | Should Not Match 'ShowWindow|SetForegroundWindow|SetFocus|SendInput'
        $caseBlock = $source.Substring($next, $caseNext - $next)
        $caseBlock | Should Match 'peerJob\.reset\(\)[\s\S]*WaitForSingleObject\(peerProcess\.get\(\)'

        $probeStart = $breadcrumb.IndexOf('[[nodiscard]] LegacyPeerState ObserveLegacyPeerProcess')
        $probeNext = $breadcrumb.IndexOf('[[nodiscard]] HRESULT MakeRecordPath', $probeStart)
        $probeStart | Should BeGreaterThan -1
        $probeNext | Should BeGreaterThan $probeStart
        $probe = $breadcrumb.Substring($probeStart, $probeNext - $probeStart)
        $probe | Should Match 'CreateToolhelp32Snapshot\(TH32CS_SNAPPROCESS'
        $probe | Should Match 'Process32FirstW[\s\S]*Process32NextW'
        $probe | Should Match 'GetCurrentProcessId\(\)[\s\S]*RedSalamander\.exe'
        $probe | Should Not Match 'GetProcessTimes|createdFileTime'
        $probe | Should Match 'LegacyPeerState::Uncertain'
    }

    It 'assigns interrupted-notice IDs inside the same mutex section as publication' {
        $source = Get-RSText -Path 'RedSalamander/FolderWindow.FileOperations.State.Runtime.cpp'
        $body = [regex]::Match($source, '(?s)void FolderWindow::FileOperationState::LoadInterruptedMoveBreadcrumbs\(\) noexcept\s*\{.*?\r?\n\}')
        $body.Success | Should Be $true
        @([regex]::Matches($body.Value, 'summary\.taskId\s*=\s*_nextTaskId\+\+')).Count | Should Be 1
        $body.Value | Should Match 'std::scoped_lock lock\(_mutex\);\s*summary\.taskId\s*=\s*_nextTaskId\+\+;\s*_completedTasks\.push_back\(std::move\(summary\)\)'
        $fixture = Get-RSText -Path 'RedSalamander/SelfTest/FileOperations/FileOperations.Scope.Tests.ReviewRemediation.cpp'
        $fixture | Should Match 'queueAllocator\.join\(\)[\s\S]*concurrent notice and queue-key allocation produced duplicate'
    }

    It 'keeps local index snapshot reload timing advisory instead of a correctness ceiling' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'

        $source | Should Match 'compare\.selftest\.local_index\.snapshot_reload_us'
        $source | Should Match 'Debug::Perf::Emit'
        $source | Should Not Match 'warmElapsedMs\s*<\s*1000u'
        $source | Should Not Match 'Warm indexed query took too long'
    }

    It 'keeps SQLite traversal-seed currentness-unproven state from being downgraded by metadata probes' {
        $source = Get-RSText -Path 'Common\LocalSearchIndexCore.cpp'

        $source | Should Match 'ResolveSqliteVolumeStateForMetadataCompleteness'
        $source | Should Match 'desiredState == SqliteIndexStore::kVolumeStateCurrentnessUnproven'
        $source | Should Match 'BuildSqliteReplaceRequest[\s\S]*ResolveSqliteVolumeStateForMetadataCompleteness\(desiredState,\s*outMetadataComplete\)'
        $source | Should Match 'BuildSqliteApplyJournalDeltaRequest[\s\S]*ResolveSqliteVolumeStateForMetadataCompleteness\(outRequest\.state,\s*metadataComplete\)'
        $source | Should Match 'BuildSqliteApplyJournalDeltaRequest[\s\S]*ResolveSqliteVolumeStateForMetadataCompleteness\(outRequest\.state,\s*seedMetadataComplete\)'
        $source | Should Match 'SqliteVolumeStore[\s\S]*ResolveSqliteVolumeStateForMetadataCompleteness\(state\.state,\s*metadataComplete\)'
    }

    It 'keeps foreground Search service status probes behind a condition-based status wait' {
        $harness = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'

        $harness | Should Match 'WaitForSearchServiceStatus'
        $harness | Should Match 'SearchServiceBroker::GetStatus\(candidate\)'
        $harness | Should Match 'SUCCEEDED\(lastHr\)\s*&&\s*\(expectedPipeName\.empty\(\)\s*\|\|\s*EqualsIgnoreCase\(candidate\.pipeName,\s*expectedPipeName\)\)'
        $harness | Should Match "expectedPipe='\{\}'"
        $harness | Should Match 'SelfTest::ScaleTimeout\(timeoutMs\)'
        $harness | Should Match 'kForegroundSearchServiceReadinessTimeoutMs\s*=\s*30''000u'
        $harness | Should Match 'WaitForSearchServiceStatusWithProcessDiagnostics'
        $harness | Should Match 'TryCaptureExitedOutputForFailure'
        $harness | Should Match 'Foreground search service exited before SearchServiceBroker::GetStatus'

        $maintenanceStart = $source.IndexOf('L"search_service_sqlite_status_reports_maintenance_history"')
        $maintenanceNext = $source.IndexOf('L"search_service_sqlite_idle_maintenance_queue_and_completion"', $maintenanceStart)
        $maintenanceStart | Should BeGreaterThan -1
        $maintenanceNext | Should BeGreaterThan $maintenanceStart

        $maintenanceBlock = $source.Substring($maintenanceStart, $maintenanceNext - $maintenanceStart)
        $maintenanceBlock | Should Match 'WaitForSearchServiceStatus\(state,\s*status,\s*pipeName,\s*L"maintenance-history SQLite service"\)'
        $maintenanceBlock | Should Not Match 'hr\s*=\s*SearchServiceBroker::GetStatus\(status\);\s*state\.Require\(SUCCEEDED\(hr\)'

        $rootDiscoveryStart = $source.IndexOf('L"search_service_discovers_fixed_local_roots_on_start"')
        $rootDiscoveryNext = $source.IndexOf('L"search_service_sqlite_startup_warms_overridden_roots"', $rootDiscoveryStart)
        $rootDiscoveryStart | Should BeGreaterThan -1
        $rootDiscoveryNext | Should BeGreaterThan $rootDiscoveryStart

        $rootDiscoveryBlock = $source.Substring($rootDiscoveryStart, $rootDiscoveryNext - $rootDiscoveryStart)
        $rootDiscoveryBlock | Should Match 'WaitForSearchServiceStatus\(state,\s*status,\s*pipeName,\s*L"root-discovery service"\)'
        $rootDiscoveryBlock | Should Not Match 'hr\s*=\s*SearchServiceBroker::GetStatus\(status\);\s*state\.Require\(SUCCEEDED\(hr\)'

        $defaultStoreStart = $source.IndexOf('L"search_service_sqlite_default_store_uses_build_specific_programdata_root"')
        $seededDefaultStoreStart = $source.IndexOf('L"search_service_sqlite_seeded_default_store_reuses_build_specific_programdata_root"', $defaultStoreStart)
        $defaultStoreStart | Should BeGreaterThan -1
        $seededDefaultStoreStart | Should BeGreaterThan $defaultStoreStart
        $rootDiscoveryStart | Should BeGreaterThan $seededDefaultStoreStart

        $defaultStoreBlock = $source.Substring($defaultStoreStart, $seededDefaultStoreStart - $defaultStoreStart)
        $defaultStoreBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*L"--store-backend=sqlite"\)'
        $defaultStoreBlock | Should Match 'WaitForSearchServiceStatusWithProcessDiagnostics\(state,\s*status,\s*pipeName,\s*L"default-store SQLite service",\s*service\)'
        $defaultStoreBlock | Should Not Match 'SearchServiceBroker::GetStatus\(status\)'

        $seededDefaultStoreBlock = $source.Substring($seededDefaultStoreStart, $rootDiscoveryStart - $seededDefaultStoreStart)
        $seededDefaultStoreBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*L"--store-backend=sqlite"\)'
        $seededDefaultStoreBlock | Should Match 'WaitForSearchServiceStatusWithProcessDiagnostics\(state,\s*status,\s*pipeName,\s*L"seeded default-store SQLite service",\s*service\)'
        $seededDefaultStoreBlock | Should Not Match 'statusDeadline'
        $seededDefaultStoreBlock | Should Not Match 'SearchServiceBroker::GetStatus\(status\)'

        $latencyStart = $source.IndexOf('L"local_search_service_indexed_name_latency_and_parity"')
        $latencyNext = $source.IndexOf('L"local_search_service_matches_host_fallback"', $latencyStart)
        $latencyStart | Should BeGreaterThan -1
        $latencyNext | Should BeGreaterThan $latencyStart

        $latencyBlock = $source.Substring($latencyStart, $latencyNext - $latencyStart)
        $latencyBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $latencyBlock | Should Match 'WaitForSearchServiceStatusWithProcessDiagnostics\(state,\s*readyStatus,\s*pipeName,\s*L"indexed name latency service",\s*service\)'
        $latencyBlock.IndexOf('WaitForSearchServiceStatusWithProcessDiagnostics') | Should BeLessThan $latencyBlock.IndexOf('SearchServiceBroker::Query(brokerRequest')
        $latencyBlock | Should Match 'Warmup broker query failed\. hr=0x\{:08X\}\{\}'

        $deviceRootStart = $source.IndexOf('L"search_service_rejects_device_root_and_continues"')
        $deviceRootNext = $source.IndexOf('L"search_service_slow_partial_client_does_not_block_next_client"', $deviceRootStart)
        $deviceRootStart | Should BeGreaterThan -1
        $deviceRootNext | Should BeGreaterThan $deviceRootStart

        $deviceRootBlock = $source.Substring($deviceRootStart, $deviceRootNext - $deviceRootStart)
        $deviceRootBlock | Should Match 'WaitForSearchServiceStatus\(state,\s*status,\s*pipeName,\s*L"device-root rejection recovery service"\)'
        $deviceRootBlock | Should Not Match 'const HRESULT statusHr = SearchServiceBroker::GetStatus\(status\)'

        $slowPartialStart = $source.IndexOf('L"search_service_slow_partial_client_does_not_block_next_client"')
        $slowPartialNext = $source.IndexOf('L"search_service_sqlite_legacy_auto_vacuum_queues_idle_maintenance"', $slowPartialStart)
        $slowPartialStart | Should BeGreaterThan -1
        $slowPartialNext | Should BeGreaterThan $slowPartialStart

        $slowPartialBlock = $source.Substring($slowPartialStart, $slowPartialNext - $slowPartialStart)
        $slowPartialBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $slowPartialBlock | Should Match 'WaitForSearchServiceStatusWithProcessDiagnostics\(state,\s*status,\s*pipeName,\s*L"slow partial client recovery service",\s*service\)'
        $slowPartialBlock | Should Not Match 'const HRESULT statusHr = SearchServiceBroker::GetStatus\(status\)'

        $legacyAutoVacuumStart = $slowPartialNext
        $legacyAutoVacuumNext = $source.IndexOf('L"sqlite_index_store_upgrade_paths"', $legacyAutoVacuumStart)
        $legacyAutoVacuumNext | Should BeGreaterThan $legacyAutoVacuumStart

        $legacyAutoVacuumBlock = $source.Substring($legacyAutoVacuumStart, $legacyAutoVacuumNext - $legacyAutoVacuumStart)
        $legacyAutoVacuumBlock | Should Match 'WaitForSearchServiceStatus\(state,\s*queuedStatus,\s*pipeName,\s*L"legacy auto_vacuum queued maintenance service"\)'
        $legacyAutoVacuumBlock | Should Match 'SelfTest::ScaleTimeout\(30''000\)'
        $legacyAutoVacuumBlock | Should Match '! completedStatus\.maintenanceQueued\s*&&\s*! completedStatus\.maintenanceRunning'
        $legacyAutoVacuumBlock | Should Not Match 'HRESULT hr = SearchServiceBroker::GetStatus\(queuedStatus\)'

        $testStart = $source.IndexOf('L"search_service_status_and_query_roundtrip"')
        $testNext = $source.IndexOf('L"local_search_service_single_request_uses_query"', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'WaitForSearchServiceStatus\(state,\s*status,\s*pipeName,\s*L"status roundtrip service"\)'
        $testBlock | Should Not Match 'hr\s*=\s*SearchServiceBroker::GetStatus\(status\);\s*state\.Require\(SUCCEEDED\(hr\)'

        $multiClientStart = $source.IndexOf('L"search_service_multi_client_and_rebuild_control"')
        $multiClientNext = $source.IndexOf('L"search_service_rebuild_deleted_root_purges_index"', $multiClientStart)
        $multiClientStart | Should BeGreaterThan -1
        $multiClientNext | Should BeGreaterThan $multiClientStart

        $multiClientBlock = $source.Substring($multiClientStart, $multiClientNext - $multiClientStart)
        $multiClientBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion'
        $multiClientBlock | Should Match 'WaitForSearchServiceStatus\(state,\s*initialStatus,\s*pipeName,\s*L"multi-client rebuild service"\)'
        $multiClientBlock | Should Match 'std::jthread clientA'

        $deletedRootStart = $multiClientNext
        $deletedRootNext = $source.IndexOf('L"search_text_helpers_decoding_and_binary"', $deletedRootStart)
        $deletedRootNext | Should BeGreaterThan $deletedRootStart

        $deletedRootBlock = $source.Substring($deletedRootStart, $deletedRootNext - $deletedRootStart)
        $deletedRootBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*true,\s*serviceError,\s*true,\s*extraArgs\)'
        $deletedRootBlock | Should Match 'WaitForSearchServiceStatusWithProcessDiagnostics\(state,\s*readyStatus,\s*pipeName,\s*L"deleted-root rebuild service",\s*service\)'
        $deletedRootBlock.IndexOf('WaitForSearchServiceStatusWithProcessDiagnostics') | Should BeLessThan $deletedRootBlock.IndexOf('SearchServiceBroker::Query(request')
    }

    It 'lets delete-burst maintenance tests accept an already completed first idle window' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp'

        $testStart = $source.IndexOf('L"search_service_sqlite_delete_burst_maintenance_preserves_query_parity"')
        $testNext = $source.IndexOf('L"search_service_sqlite_bootstrap_status_roundtrip"', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'formatMaintenanceStatus'
        $testBlock | Should Match 'service\.Start\(pipeName,\s*0u,\s*SearchServiceBroker::kProtocolVersion,\s*false,\s*serviceError,\s*true,\s*extraArgs\)'
        $testBlock | Should Match 'SelfTest::ScaleTimeout\(kForegroundSearchServiceReadinessTimeoutMs\)'
        $testBlock | Should Match 'service\.TryCaptureExitedOutputForFailure\(\)'
        $testBlock | Should Match 'status\.maintenanceQueued\s*&&\s*status\.persistentStoreFreelistPageCount\s*>=\s*beforeInfo\.freelistPageCount'
        $testBlock | Should Match 'status\.persistentStoreFreelistPageCount\s*<\s*beforeInfo\.freelistPageCount'
        $testBlock | Should Match 'firstWindowAlreadyObserved\s*=\s*initialStatus\.persistentStoreFreelistPageCount\s*<\s*beforeInfo\.freelistPageCount'
        $testBlock | Should Match 'afterFirstWindow\s*=\s*initialStatus'
        $testBlock | Should Match 'afterFirstWindow\.persistentStoreFreelistPageCount\s*<\s*beforeInfo\.freelistPageCount'
        $testBlock | Should Match 'afterFirstWindow\.persistentStoreBytes\s*<\s*beforeInfo\.databaseBytes'
        $testBlock | Should Not Match 'afterFirstWindow\.persistentStoreBytes\s*<\s*initialStatus\.persistentStoreBytes'
    }

    It 'drains Batch Rename central test tasks before provider teardown' {
        $batchRename = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.BatchRename.cpp'

        $shutdownMatch = [regex]::Match($batchRename, 'void\s+ShutdownBatchRenameCentralTestTasks\(\)\s+noexcept[\s\S]*?\n\}')
        $shutdownMatch.Success | Should Be $true
        $shutdown = $shutdownMatch.Value
        $shutdown | Should Match 'cancelRequested\.store\(true'
        $shutdown | Should Match 'g_batchRenameCentralTestTasks\.clear\(\)'
        $shutdown | Should Match 'worker\.join\(\)'

        $runMatch = [regex]::Match($batchRename, 'void\s+RunBatchRenameCommandsSelfTestCases\([\s\S]*?\n\}')
        $runMatch.Success | Should Be $true
        $runMatch.Value | Should Match 'scope_exit\(\[\]\(\)\s+noexcept\s*\{\s*ShutdownBatchRenameCentralTestTasks\(\)'
    }

    It 'scales named raw self-test waits through the timeout multiplier' {
        $search = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'
        $batchRename = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.BatchRename.cpp'
        $fileOps = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'
        $fileOpsPhase05 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases05_06.cpp'

        $waitForFlagMatch = [regex]::Match($search, '\[\[nodiscard\]\]\s+bool\s+WaitForFlag\([\s\S]*?\n\}')
        $waitForFlagMatch.Success | Should Be $true
        $waitForFlag = $waitForFlagMatch.Value
        $waitForFlag | Should Match 'SelfTest::ScaleTimeout\(timeoutMs\)'
        $waitForFlag | Should Not Match 'GetTickCount64\(\)\s*\+\s*timeoutMs'
        $search | Should Match 'WaitForFlag\(callback\.firstCallbackEntered,\s*5000u\)'

        $batchRename | Should Match 'WaitForSingleObject\(_renameItemsGate,\s*static_cast<DWORD>\(SelfTest::ScaleTimeout\(30''000u\)\)\)'
        $batchRename | Should Not Match 'WaitForSingleObject\(_renameItemsGate,\s*30000u\)'

        $fileOps | Should Match 'constexpr\s+DWORD\s+kRetryDelayMs\s*=\s*50u'
        $fileOps | Should Match 'GetTickCount64\(\)\s*\+\s*SelfTest::ScaleTimeout\(6''000u\)'
        $fileOps | Should Match 'while\s*\(::GetTickCount64\(\)\s*<\s*deadline\)'
        $fileOps | Should Not Match 'kMaxAttempts\s*=\s*120'
        $fileOps | Should Match 'TickPhase5\(SelfTestState& state\)'
        $fileOps | Should Match 'TickPhase6\(SelfTestState& state\)'
        $fileOps | Should Match 'TickPhase7\(SelfTestState& state\)'
        $fileOps | Should Match 'TickPhase8\(SelfTestState& state\)'
        $fileOps | Should Match 'TickPhase9\(SelfTestState& state\)'
        $fileOps | Should Match 'placing every included phase in this one switch made Tick reserve roughly 780 KiB'

        $popupSmokeStart = $fileOpsPhase05.IndexOf('case SelfTestState::Step::Phase6_PopupSmokeResizeAndPause:')
        $popupSmokeNext = $fileOpsPhase05.IndexOf('case SelfTestState::Step::Phase6_DeleteBytesMeaningful:', $popupSmokeStart)
        $popupSmokeStart | Should BeGreaterThan -1
        $popupSmokeNext | Should BeGreaterThan $popupSmokeStart
        $popupSmokeBlock = $fileOpsPhase05.Substring($popupSmokeStart, $popupSmokeNext - $popupSmokeStart)
        $popupSmokeBlock | Should Match 'kSourceFileCount\s*=\s*16u'
        $popupSmokeBlock | Should Match 'std::vector<std::filesystem::path>\s+sources'
        $popupSmokeBlock | Should Match 'observed resumed progress items='

        $queuedCancelStart = $fileOpsPhase05.IndexOf('case SelfTestState::Step::Phase5_CancelQueuedTask:')
        $queuedCancelNext = $fileOpsPhase05.IndexOf('case SelfTestState::Step::Phase5_SwitchParallelToWaitDuringDiscovery:', $queuedCancelStart)
        $queuedCancelStart | Should BeGreaterThan -1
        $queuedCancelNext | Should BeGreaterThan $queuedCancelStart

        $queuedCancelBlock = $fileOpsPhase05.Substring($queuedCancelStart, $queuedCancelNext - $queuedCancelStart)
        $queuedCancelBlock | Should Match 'Phase5_CancelQueuedTask timed out\. stepState=\{\} A: \{\} B: \{\} C: \{\}'
        $queuedCancelBlock | Should Match 'kQueueHoldSpeedLimitBytesPerSecond\s*=\s*8ull\s*\*\s*1024ull'
        $queuedCancelBlock | Should Match 'taskA->SetDesiredSpeedLimit\(kQueueHoldSpeedLimitBytesPerSecond\)'
        $queuedCancelBlock | Should Match 'taskA->SkipDiscovery\(\)'
        $queuedCancelBlock | Should Match 'Active queue holder completed before the queued task could be created'
        $queuedCancelBlock | Should Match '! taskA->HasEnteredOperation\(\)'
        $queuedCancelBlock | Should Match 'Failed to start the queued dummy copy task for queued-cancel test'
        $queuedCancelBlock | Should Match 'Queued task entered operation before queued cancellation'
        $queuedCancelBlock | Should Match 'if\s*\(taskB->IsWaitingInQueue\(\)\)'
        $queuedCancelBlock | Should Match 'queuedLayout\.taskCancelVisible\s*\|\|\s*!\s*queuedLayout\.taskCancelHitTargetActive'
        $queuedCancelBlock | Should Match 'FindFileOpsTaskAction\(popup,\s*FileOperationsPopupInternal::PopupHitTest::Kind::TaskCancel,\s*state\.taskB\.value\(\),\s*state\.queuedCancelAction\)'
        $queuedCancelBlock | Should Match 'InvokeFileOpsTaskActionWithoutActivation\(\*state\.queuedCancelAction\)'
        $queuedCancelBlock | Should Match 'InvokeFileOpsTaskActionWithoutActivation\(\*state\.queuedCancelAction,\s*true\)'
        $queuedCancelBlock | Should Match 'taskA\s*=\s*state\.fileOps->FindTask\(state\.taskA\.value\(\)\);\s*taskB\s*=\s*state\.fileOps->FindTask\(state\.taskB\.value\(\)\)'
        $queuedCancelBlock | Should Match '! isCancelHr\(queuedCompletionIt->second\.hr\)\s*\|\|\s*queuedCompletionIt->second\.started\s*\|\|\s*queuedCompletionIt->second\.progressCompletedBytes\s*!=\s*0u'
        $queuedCancelBlock | Should Match 'Active queue holder expected cancel hr'
        $queuedCancelBlock | Should Not Match 'Fail\(L"Phase5_CancelQueuedTask timed out\."\)'

        $activeEnteredIndex = $queuedCancelBlock.IndexOf('if (! taskA->HasEnteredOperation())')
        $queuedStartIndex = $queuedCancelBlock.IndexOf('state.taskB = StartFileOperationAndGetId')
        $queuedObservedIndex = $queuedCancelBlock.IndexOf('if (taskB->IsWaitingInQueue())')
        $cancelVisibleIndex = $queuedCancelBlock.IndexOf('queuedLayout.taskCancelVisible', $queuedObservedIndex)
        $queuedActionIndex = $queuedCancelBlock.IndexOf('FindFileOpsTaskAction(', $cancelVisibleIndex)
        $queuedCancelIndex = $queuedCancelBlock.IndexOf('InvokeFileOpsTaskActionWithoutActivation(*state.queuedCancelAction)', $queuedActionIndex)
        $reacquiredIndex = $queuedCancelBlock.IndexOf('taskA = state.fileOps->FindTask(state.taskA.value())', $queuedCancelIndex)
        $activeEnteredIndex | Should BeGreaterThan -1
        $queuedStartIndex | Should BeGreaterThan $activeEnteredIndex
        $queuedObservedIndex | Should BeGreaterThan $queuedStartIndex
        $cancelVisibleIndex | Should BeGreaterThan $queuedObservedIndex
        $queuedActionIndex | Should BeGreaterThan $cancelVisibleIndex
        $queuedCancelIndex | Should BeGreaterThan $queuedActionIndex
        $reacquiredIndex | Should BeGreaterThan $queuedCancelIndex
    }

    It 'keeps FileOperations tick-spanning transfer fixtures under their runtime and cleanup owners' {
        $runner = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'
        $phase05 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases05_06.cpp'
        $state = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $private = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Private.h'

        # The asynchronous fixture spans ticks, so its retained original value must
        # be restored only after workers drain, including the failure cleanup path.
        $runner | Should Match 'void\s+SetSelfTestSharedTransferLimit\([\s\S]*?owner\.ApplyFileOperationSettings\(\)'
        $runner | Should Match 'BeginSelfTestSharedTransferLimit\([\s\S]*?GetSharedParallelTransferLimit\(\)'
        $runner | Should Match 'RestoreSelfTestSharedTransferLimit\([\s\S]*?sharedTransferLimitOriginal\.reset\(\)[\s\S]*?SetSelfTestSharedTransferLimit\(original\)'
        $runner | Should Match 'g_fileOpsProgressIoGateForSelfTest\.Release\(\)[\s\S]*?CancelOutstandingSelfTestOperations\(state\.fileOps\)[\s\S]*?RestoreSelfTestSharedTransferLimit\(state\)'

        # Accepted writer work reaches the gate before presentation throttling.
        # Queue coverage requires a partial owned stage; popup coverage opts in
        # explicitly, while cancellation and bounded cleanup retain their owner.
        $state | Should Match 'const auto maybeReportProgress[\s\S]*?#ifdef ENABLE_TESTS[\s\S]*?if \(fileCompletedBytes > 0u &&[\s\S]*?txn\.useIdentityOwnedStage && fileCompletedBytes < fileTotalBytes[\s\S]*?g_fileOpsProgressIoGateForSelfTest\.Pause\(task\._taskId'
        $checkpointIndex = $state.IndexOf('g_fileOpsProgressIoGateForSelfTest.Pause(task._taskId')
        $throttleIndex = $state.IndexOf('(nowTick - lastProgressTick) < ProgressIntervalMs()', $checkpointIndex)
        $checkpointIndex | Should BeGreaterThan -1
        $throttleIndex | Should BeGreaterThan $checkpointIndex
        $private | Should Match 'struct SelfTestProgressIoGate[\s\S]*?std::chrono::seconds\(30\)[\s\S]*?cancelled\(\)'
        $phase05 | Should Match 'ioGate\.HasEntered\(state\.taskA\.value\(\)\)[\s\S]{0,150}ioGate\.HasEntered\(state\.taskB\.value\(\)\)'
    }

    It 'keeps FileOperations popup fixtures inside the current self-test process' {
        $fileOps = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'
        $phase05 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases05_06.cpp'
        $phase14 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases14_16.cpp'

        $fileOps | Should Match '\[\[nodiscard\]\]\s+HWND\s+FindCurrentProcessPopupWindow\(\)\s+noexcept'
        $fileOps | Should Match 'FindWindowExW\(nullptr,\s*candidate,\s*kPopupClassName\.data\(\),\s*nullptr\)'
        $fileOps | Should Match 'GetWindowThreadProcessId\(candidate,\s*&processId\)'
        $fileOps | Should Match 'processId\s*==\s*GetCurrentProcessId\(\)'
        $phase05 | Should Match 'FindCurrentProcessPopupWindow\(\)'
        # Destructive Phase14 owns a private real host instead of discovering the
        # shared process popup. Keep the exact owner-to-popup provenance chain.
        $phase14 | Should Match 'state\.phase14Owner\s*=\s*std::make_unique<FolderWindow>\(\)'
        $phase14 | Should Match 'state\.phase14Owner->Create\(state\.phase14Container\.get\(\),\s*0,\s*0,\s*640,\s*480\)'
        $phase14 | Should Match '(?s)state\.phase14Owner->Create\(state\.phase14Container\.get\(\),.*?state\.phase14FileOps\s*=\s*state\.phase14Owner->DebugGetFileOperationState\(\);.*?const\s+HWND\s+popup\s*=\s*state\.phase14FileOps\s*\?\s*state\.phase14FileOps->GetPopupHwndForSelfTest\(\)\s*:\s*nullptr;'
        $phase05 | Should Not Match 'FindWindowW\(kPopupClassName'
        $phase14 | Should Not Match 'FindWindowW\(kPopupClassName'
    }

    It 'keeps Commands UIA action helpers deterministic under DxUi dispatch timeouts' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $search = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'

        $threadContextStart = $source.IndexOf('struct UiaThreadContext final')
        $lifetimeHelperStart = $source.IndexOf('struct UiaOperationLifetime final', $threadContextStart)
        $runHelperStart = $source.IndexOf('[[nodiscard]] bool RunUiaActionWithMessagePump', $lifetimeHelperStart)
        $rawSetterStart = $source.IndexOf('[[nodiscard]] bool SetWindowHostRawProviderValueByNameWithMessagePump', $runHelperStart)
        $visibleSetterStart = $source.IndexOf('[[nodiscard]] bool SetVisibleDescendantValueByNameWithMessagePump', $rawSetterStart)
        $threadContextStart | Should BeGreaterThan -1
        $lifetimeHelperStart | Should BeGreaterThan $threadContextStart
        $runHelperStart | Should BeGreaterThan -1
        $rawSetterStart | Should BeGreaterThan $runHelperStart
        $visibleSetterStart | Should BeGreaterThan $rawSetterStart

        $threadLifetimeBlock = $source.Substring($threadContextStart, $runHelperStart - $threadContextStart)
        $runHelperBlock = $source.Substring($runHelperStart, $rawSetterStart - $runHelperStart)
        $rawSetterBlock = $source.Substring($rawSetterStart, $visibleSetterStart - $rawSetterStart)

        $threadLifetimeBlock | Should Match 'IUIAutomation2'
        $threadLifetimeBlock | Should Match 'CLSID_CUIAutomation8'
        $threadLifetimeBlock | Should Match 'connectionHr\s*=\s*timeoutAutomation->put_ConnectionTimeout\(timeoutMs\)'
        $threadLifetimeBlock | Should Match 'transactionHr\s*=\s*timeoutAutomation->put_TransactionTimeout\(timeoutMs\)'
        $threadLifetimeBlock | Should Match 'return\s+SUCCEEDED\(connectionHr\)\s*&&\s*SUCCEEDED\(transactionHr\)'
        $threadLifetimeBlock | Should Match 'CoEnableCallCancellation\(nullptr\)'
        $threadLifetimeBlock | Should Match 'CoCancelCall\(workerThreadId,\s*0u\)'
        $threadLifetimeBlock | Should Match 'struct\s+UiaDeadlineBudget\s+final'
        $threadLifetimeBlock | Should Match 'operationDeadline\s*=\s*started\s*\+\s*deadlineBudget\.operation'
        $threadLifetimeBlock | Should Match 'overallDeadline\s*=\s*started\s*\+\s*deadlineBudget\.total'
        $threadLifetimeBlock | Should Match 'if\s*\(! GetThreadUiAutomationContext\(\)\.ConfigureTimeouts\(deadlineBudget\.clientTimeoutMs\)\)'
        $threadLifetimeBlock | Should Match 'if\s*\(! lifetime\.done\.load[\s\S]*std::terminate\(\)'
        $threadLifetimeBlock | Should Match 'worker\.join\(\)'
        $threadLifetimeBlock | Should Not Match 'worker\.detach\('

        $runHelperBlock | Should Match 'kUiaActionDispatchTimeoutBudgetMs'
        $runHelperBlock | Should Match 'WaitForBoundedUiaWorker'
        $runHelperBlock | Should Match 'kBlockedOperationBudgetMs\s*=\s*4000u'
        $runHelperBlock | Should Match 'deadlineBudget\s*=\s*MakeUiaDeadlineBudget\(kBlockedOperationBudgetMs\)'
        $runHelperBlock | Should Match 'cancellationDelay\s*=\s*cancellationReserve\s*/\s*2'
        $runHelperBlock | Should Match '\[probe,\s*cancellationDelay\]\(const\s+std::stop_token\s+stopToken\)'
        $runHelperBlock | Should Match 'while\s*\(\s*!\s*stopToken\.stop_requested\(\)\s*\)'
        $runHelperBlock | Should Match 'cancellationObserved\.store\(true,\s*std::memory_order_release\)'
        $runHelperBlock | Should Match 'sleep_for\(cancellationDelay\)'
        $runHelperBlock | Should Match 'return\s+true;'
        $runHelperBlock | Should Match 'elapsed\s*<\s*deadlineBudget\.total'
        $runHelperBlock | Should Not Match 'worker\.detach\('
        $source | Should Match 'settings_uia_blocked_operation_deadline_is_bounded'

        $rawSetterBlock | Should Match 'GetWindowThreadProcessId\(hwnd,\s*nullptr\)\s*==\s*GetCurrentThreadId\(\)'
        $rawSetterBlock | Should Match 'SetWindowHostRawProviderValueByName\(hwnd'
        $rawSetterBlock.IndexOf('SetWindowHostRawProviderValueByName(hwnd') | Should BeLessThan $rawSetterBlock.IndexOf('RunUiaActionWithMessagePump')

        $restoredActionStart = $search.IndexOf('[[nodiscard]] bool TestFindDialogRestoredCombinedViewStateActionButtonsActivateSelection')
        $themeCycleStart = $search.IndexOf('[[nodiscard]] bool TestFindDialogThemeCycleKeepsGridLegible', $restoredActionStart)
        $restoredActionStart | Should BeGreaterThan -1
        $themeCycleStart | Should BeGreaterThan $restoredActionStart

        $restoredActionBlock = $search.Substring($restoredActionStart, $themeCycleStart - $restoredActionStart)
        $restoredActionBlock | Should Match 'InvokeVisibleDescendantByNameWithMessagePump\(\s*findWindow,\s*UIA_ButtonControlTypeId,\s*openButtonText,\s*L"restored combined Find Open action button'
        $restoredActionBlock | Should Match 'InvokeVisibleDescendantByNameWithMessagePump\(\s*findWindow,\s*UIA_ButtonControlTypeId,\s*parentButtonText,\s*L"restored combined Find Go to folder action button'
        $restoredActionBlock | Should Not Match 'InvokeVisibleDescendantByName\(\s*findWindow,\s*UIA_ButtonControlTypeId,\s*(openButtonText|parentButtonText)\)'
    }

    It 'suppresses the deliberately parked live cursor during persistent View-to-Plugins menu hover selftests' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuPersistentViewToPluginsHoverSwitchesPopup')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuPersistentViewToFilesHoverHighlightFollowsPointer', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'return\s+std::pair<POINT,\s*int>\{viewScreenPoint,\s*static_cast<int>\(viewMapping->visualIndex\)\}'
        $testBlock | Should Not Match 'ResolveMenuBarHoverSuppressionPoint\(mainWindow,\s*viewScreenPoint,\s*viewMapping->visualIndex,\s*pluginsMapping->visualIndex\)'

        $cursorParkIndex = $testBlock.IndexOf('SetCursorPos(viewScreenPoint.x, viewScreenPoint.y)')
        $suppressionIndex = $testBlock.IndexOf('return std::pair<POINT, int>{viewScreenPoint, static_cast<int>(viewMapping->visualIndex)}')
        $cursorParkIndex | Should BeGreaterThan -1
        $suppressionIndex | Should BeGreaterThan -1
        $cursorParkIndex | Should BeLessThan $suppressionIndex
        $testBlock | Should Match 'DirectedSelfTestInputWarning[^\r\n]*inputWarning'
        $testBlock | Should Match 'restoreCursorOnExit\s*=\s*wil::scope_exit'
    }

    It 'routes persistent View-to-Files menu hover through the menu bar root-switch path' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuPersistentViewToFilesHoverHighlightFollowsPointer')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuMouseOpenKeepsPopupSelectionClear', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'ResolveMenuBarHoverSuppressionPoint\(mainWindow,\s*viewScreenPoint,\s*viewMapping->visualIndex,\s*filesMapping->visualIndex\)'
        $testBlock | Should Match 'DebugHitTestMainMenuBarScreenPoint\(mainWindow,\s*filesScreenPoint'
        $testBlock | Should Match 'settledOnFiles\s*=\s*replacementPopup\s*&&\s*selectedIndexAfterHover\.load'
        $testBlock | Should Not Match 'PostMessageW\(initialPopup,\s*WM_MOUSEMOVE'
        $testBlock | Should Not Match 'PostMessageW\(currentPopup,\s*WM_MOUSEMOVE'
        $testBlock | Should Match 'const bool filesHighlightMatched\s*=\s*WaitForMainMenuBarSelectedIndex'
        $testBlock | Should Match 'DirectedSelfTestInputWarning[^\r\n]*inputWarning'
        $testBlock | Should Match 'restoreCursorOnExit\s*=\s*wil::scope_exit'
    }

    It 'centralizes the Commands real-input warning and guards every cursor-warp family' {
        $commands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'
        $view = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $search = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'
        $preferences = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'

        (Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.DirectedSelfTestInputWarning.h') | Should Match 'class\s+DirectedSelfTestInputWarning'
        $commands | Should Match 'using RedSalamander::TestSupport::DirectedSelfTestInputWarning'
        $view | Should Not Match 'class\s+DirectedSelfTestInputWarning'
        $search | Should Not Match 'class\s+SearchDirectedSelfTestInputWarning'
        ($view + $search + $preferences) | Should Not Match '\bSendInput\s*\('

        $preferencesStart = $preferences.IndexOf('[[nodiscard]] bool TestPreferencesDialogCategorySwitchesDoNotChurnTreeHost')
        $preferencesNext = $preferences.IndexOf('[[nodiscard]] bool TestPreferencesDialogScrollHostPreservesRetainedPageState', $preferencesStart)
        $preferencesStart | Should BeGreaterThan -1
        $preferencesNext | Should BeGreaterThan $preferencesStart
        $preferencesBlock = $preferences.Substring($preferencesStart, $preferencesNext - $preferencesStart)
        $preferencesBlock | Should Match 'DirectedSelfTestInputWarning\s+inputWarning'
        $preferencesBlock | Should Match 'restoreCursor\s*=\s*wil::scope_exit'

        $splitStart = $search.IndexOf('[[nodiscard]] bool ProbeFindSplitMenuStationaryHover')
        $splitNext = $search.IndexOf('[[nodiscard]] bool PostSelfTestOutsideClickToPopup', $splitStart)
        $splitStart | Should BeGreaterThan -1
        $splitNext | Should BeGreaterThan $splitStart
        $splitBlock = $search.Substring($splitStart, $splitNext - $splitStart)
        $splitBlock | Should Match 'DirectedSelfTestInputWarning\s+inputWarning'
        $splitBlock | Should Match 'restoreCursor\s*=\s*wil::scope_exit'

        $historyStart = $search.IndexOf('[[nodiscard]] bool ProbeFindDestinationHistoryMenu')
        $historyNext = $search.IndexOf('[[nodiscard]] bool ProbeFindDestinationHistoryMenuFromActiveEditMode', $historyStart)
        $historyStart | Should BeGreaterThan -1
        $historyNext | Should BeGreaterThan $historyStart
        $historyBlock = $search.Substring($historyStart, $historyNext - $historyStart)
        $historyBlock | Should Match 'DirectedSelfTestInputWarning\s+inputWarning'
        $historyBlock | Should Match 'restoreCursor\s*=\s*wil::scope_exit'
    }

    It 'reuses one native warning across foreground suites and preserves it through Commands isolation' {
        $warning = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.DirectedSelfTestInputWarning.h'
        $warning | Should Match 'WS_EX_NOACTIVATE[\s\S]*WS_EX_LAYERED[\s\S]*WS_EX_TRANSPARENT'
        $warning | Should Match 'SW_SHOWNOACTIVATE'
        $warning | Should Match 'GetTickCount64\(\) \+ 3000u'
        $warning | Should Match 'compare_exchange_strong'
        $warning | Should Match 'GetMonitorInfoW'
        $warning | Should Match 'GetDpiForWindow'
        foreach ($path in @('RedSalamander\RedSalamander.cpp', 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp',
                           'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp',
                           'Tests\ViewerSqliteTests\ViewerSqlite.Tests.Runner.cpp')) {
            $source = Get-RSText -Path $path
            $source | Should Match 'TestSupport/TestSupport.Tests.DirectedSelfTestInputWarning.h'
            $source | Should Match 'inputWarning.IsVisible\(\)'
            $source | Should Not Match 'class\s+DirectedSelfTestInputWarning'
        }
        $settings = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $settings | Should Match 'pid != ctx->processId \|\| DirectedSelfTestInputWarning::IsWarningWindow\(hwnd\)'
        (Test-Path (Join-Path $repoRoot 'Tools\Modules\Testing\TestDesktopNotice.psm1')) | Should Be $false
    }

    It 'opens the temporary menu-bar hover-switch popup through keyboard activation' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuHoverSwitchesTopLevelPopup')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuPersistentDirectHoverSwitchesTopLevelPopup', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'openInputSent'
        $testBlock | Should Match 'stalePointerSeedDelivered'
        $testBlock | Should Match 'SetFocus\(menuBarWindow\)'
        $testBlock | Should Match 'PostMessageW\(menuBarWindow,\s*WM_KEYDOWN,\s*VK_DOWN'
        $testBlock | Should Match 'stale pointer seed delivered'
        $testBlock | Should Match 'keyboard-open stale-pointer guard'
        $testBlock | Should Match 'Temporary menu-bar keyboard open did not open the initial DxUI popup'
        $testBlock | Should Not Match 'PostMessageW\(menuBarWindow,\s*WM_LBUTTONDOWN'
        $testBlock | Should Not Match 'Menu-bar click did not select the expected first top-level menu'
    }

    It 'parks real cursor away from DxUi popup initial hover in menu selftests' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $source | Should Match '\[\[nodiscard\]\]\s+bool\s+TryChooseMainWindowNeutralCursorPoint'

        $mouseStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuMouseOpenKeepsPopupSelectionClear')
        $mouseNext = $source.IndexOf('[[nodiscard]] bool TestMainMenuMouseOpenedPopupProcessesKeyboardBeforeMouseMove', $mouseStart)
        $mouseStart | Should BeGreaterThan -1
        $mouseNext | Should BeGreaterThan $mouseStart

        $mouseBlock = $source.Substring($mouseStart, $mouseNext - $mouseStart)
        $mouseBlock | Should Match 'TryChooseMainWindowNeutralCursorPoint\(mainWindow,\s*neutralCursorPoint\)'
        $mouseBlock | Should Match 'SetCursorPos\(neutralCursorPoint\.x,\s*neutralCursorPoint\.y\)'
        $mouseBlock | Should Match 'DirectedSelfTestInputWarning[^\r\n]*inputWarning'
        $mouseBlock | Should Match 'restoreCursor\s*=\s*wil::scope_exit'
        $mouseBlock | Should Match 'DebugSetMainMenuBarHoverSuppressionCursorOverride\(clickScreenPoint\)'
        $mouseBlock | Should Not Match 'SetCursorPos\(clickScreenPoint\.x,\s*clickScreenPoint\.y\)'

        $submenuStart = $source.IndexOf('[[nodiscard]] bool TestMainMenuSubmenuPlacementMatchesSpec')
        $submenuNext = $source.IndexOf('[[nodiscard]] bool TestAppPreferencesKeepsNavigationShellStable', $submenuStart)
        $submenuStart | Should BeGreaterThan -1
        $submenuNext | Should BeGreaterThan $submenuStart

        $submenuBlock = $source.Substring($submenuStart, $submenuNext - $submenuStart)
        $submenuBlock | Should Match 'TryChooseMainWindowNeutralCursorPoint\(mainWindow,\s*neutralCursorPoint\)'
        $submenuBlock | Should Match 'SetCursorPos\(neutralCursorPoint\.x,\s*neutralCursorPoint\.y\)'
        $submenuBlock | Should Match 'DirectedSelfTestInputWarning[^\r\n]*inputWarning'
        $submenuBlock | Should Match 'restoreCursor\s*=\s*wil::scope_exit'
        $submenuBlock | Should Match 'DebugSetMainMenuBarHoverSuppressionCursorOverride\(neutralCursorPoint\)'
    }

    It 'restores broad command-probe UI state and isolates modeless ownership fixtures' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestDispatchAllCommandsSmoke')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestModelessWindowOwnership', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'baselineZoomedPane\s*=\s*g_folderWindow\.GetZoomedPane\(\)'
        $testBlock | Should Match 'baselineZoomRestoreSplitRatio\s*=\s*g_folderWindow\.GetZoomRestoreSplitRatio\(\)'
        $testBlock | Should Match 'baselineSplitRatio\s*=\s*g_folderWindow\.GetSplitRatio\(\)'
        $testBlock | Should Match 'g_folderWindow\.SetZoomState\(baselineZoomedPane,\s*baselineZoomRestoreSplitRatio\)'
        $testBlock | Should Match 'if\s*\(\s*!\s*baselineZoomedPane\.has_value\(\)\s*&&\s*!\s*baselineZoomRestoreSplitRatio\.has_value\(\)\s*\)[\s\S]{0,180}g_folderWindow\.SetSplitRatio\(baselineSplitRatio\)'
        $testBlock | Should Match 'baselineFunctionBarVisible\s*=\s*g_folderWindow\.GetFunctionBarVisible\(\)'
        $testBlock | Should Match 'baselinePreviewOk\s*=\s*g_folderWindow\.DebugGetPreviewPaneSnapshot\(baselinePreview\)'
        $testBlock | Should Match 'g_folderWindow\.TogglePreviewPane\(currentPreview\.sourcePane\)'
        $testBlock | Should Match 'g_folderWindow\.SetFunctionBarVisible\(baselineFunctionBarVisible\)'
        $testBlock | Should Match 'g_folderWindow\.GetFunctionBarVisible\(\)\s*==\s*baselineFunctionBarVisible'
        $testBlock | Should Match 'baselineSettings\s*=\s*g_settings'
        $testBlock | Should Match 'fixtureSettings\s*=\s*g_settings'
        $testBlock | Should Match 'leftPaneLiveState\s*=\s*capturePaneLiveState\(FolderWindow::Pane::Left\)'
        $testBlock | Should Match 'rightPaneLiveState\s*=\s*capturePaneLiveState\(FolderWindow::Pane::Right\)'
        $testBlock | Should Match 'g_folderWindow\.SetSort\(pane,\s*liveState\.sortBy,\s*liveState\.sortDirection\)'
        $testBlock | Should Match 'g_folderWindow\.SetDisplayMode\(pane,\s*liveState\.displayMode\)'
        $testBlock | Should Match 'L"cmd/app/rereadAssociations"'
        $testBlock | Should Match 'L"cmd/pane/disconnect"'
        $testBlock | Should Match 'g_settings\s*=\s*fixtureSettings'
        $testBlock | Should Match 'SetFileSystemPluginForPane\(pane,\s*L"builtin/file-system"\)'
        $testBlock | Should Match 'folderView->IsCurrentFolderEnumerated\(\)'
        $testBlock | Should Match 'enumeration did not settle'
        $testBlock | Should Match 'restorePaneFixture\(FolderWindow::Pane::Left,\s*left,\s*L"left",\s*leftPaneLiveState\)'
        $testBlock | Should Match 'restorePaneFixture\(FolderWindow::Pane::Right,\s*right,\s*L"right",\s*rightPaneLiveState\)'

        $modelessStart = $nextTestStart
        $modelessNext = $source.IndexOf('[[nodiscard]] bool TestFullScreenToggle', $modelessStart)
        $modelessNext | Should BeGreaterThan $modelessStart

        $modelessBlock = $source.Substring($modelessStart, $modelessNext - $modelessStart)
        $modelessBlock | Should Match 'shortcutsBefore\s*=\s*g_settings\.shortcuts'
        $modelessBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"modeless window ownership validation"\)'
        $modelessBlock | Should Match 'g_settings\.shortcuts\s*=\s*ShortcutDefaults::CreateDefaultShortcuts\(\)'
        $modelessBlock | Should Match 'g_settings\.shortcuts\s*=\s*shortcutsBefore'
        $modelessBlock | Should Match 'DebugReloadShortcutsFromSettings\(\)'
    }

    It 'keeps Shortcuts live UIA search interaction message-pumped under broad order' {
        $shortcutsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Shortcuts.cpp'
        $settingsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $testStart = $shortcutsSource.IndexOf('[[nodiscard]] bool TestShortcutsWindowLiveDxSearchInteraction')
        $testNext = $shortcutsSource.IndexOf('[[nodiscard]] bool TestShortcutsWindowLongRunScrollingStaysBounded', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $shortcutsSource.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'CollectVisibleDescendantValuePatternStateWithMessagePump'
        $testBlock | Should Match 'CollectVisibleDescendantSelectionPatternStateWithMessagePump'
        $testBlock | Should Match 'SetVisibleDescendantValueWithMessagePump'
        $testBlock | Should Match 'Shortcuts \{\} search SetValue'
        $testBlock | Should Match 'Shortcuts reopened live search clear SetValue'
        $testBlock | Should Not Match 'SetVisibleDescendantValue\(shortcuts,\s*UIA_EditControlTypeId'
        $testBlock | Should Not Match 'CollectVisibleDescendantValuePatternState\(shortcuts,\s*UIA_EditControlTypeId'
        $testBlock | Should Not Match 'CollectVisibleDescendantSelectionPatternState\(shortcuts,\s*UIA_DataGridControlTypeId'

        $settingsSource | Should Match 'CollectVisibleDescendantSelectionPatternStateWithMessagePump'
        $settingsSource | Should Match 'SetVisibleDescendantValueWithMessagePump'
        $settingsSource | Should Match 'WaitForBoundedUiaWorker\(worker,\s*sharedState->lifetime,\s*3000u,\s*L"SelectionPattern read"'
        $settingsSource | Should Match 'UIA helper: \{\} timed out during ''\{\}''\.'
    }

    It 'keeps Compare Options close-reopen churn globally settled before live UIA reuse' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.CompareOptions.cpp'

        $source | Should Match 'WaitForNoCompareDirectoriesWindowForOptionsSelfTest'
        $source | Should Match 'CloseCompareDirectoriesWindowsForOptionsSelfTest'
        $source | Should Match 'SendMessageW\(existing,\s*WM_CLOSE'
        $source | Should Match 'WaitForNamedCompareOptionsEditValueState'
        $source | Should Match 'CollectWindowHostRawProviderValuePatternStates\(hwnd,\s*UIA_EditControlTypeId\)'

        $longRunStart = $source.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsLongRunOpenCloseStaysStable')
        $liveStart = $source.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsLiveDxBodyInteraction', $longRunStart)
        $nextLive = $source.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsPointerClickTogglesLiveDxInteraction', $liveStart)
        $longRunStart | Should BeGreaterThan -1
        $liveStart | Should BeGreaterThan $longRunStart
        $nextLive | Should BeGreaterThan $liveStart

        $longRunBlock = $source.Substring($longRunStart, $liveStart - $longRunStart)
        $liveBlock = $source.Substring($liveStart, $nextLive - $liveStart)

        $longRunBlock | Should Match 'closeCompareWindow\(L"long-run open/close setup"\)'
        $longRunBlock | Should Match 'closeCompareWindow\(std::format\(L"long-run open/close cycle \{\} setup"'
        $longRunBlock | Should Match 'closeCompareWindow\(std::format\(L"long-run open/close cycle \{\} cleanup"'
        $longRunBlock | Should Match 'WaitForNoCompareDirectoriesWindowForOptionsSelfTest\(SelfTest::Scale\(1000ms\)\)'
        $longRunBlock | Should Not Match 'PostMessageW\(compare,\s*WM_CLOSE'

        $liveBlock | Should Match 'closeCompareWindow\(L"live DX body interaction setup"\)'
        $liveBlock | Should Match 'WaitForNoCompareDirectoriesWindowForOptionsSelfTest\(SelfTest::Scale\(1000ms\)\)'
        $liveBlock | Should Match 'Compare Directories window did not settle closed after live UIA InvokePattern Cancel action'

        $themeStart = $source.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsThemeCycleKeepsSurfaceLegible')
        $themeNext = $source.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsPointerClickTogglesLiveDxInteraction', $themeStart)
        $themeStart | Should BeGreaterThan -1
        $themeNext | Should BeGreaterThan $themeStart
        $themeBlock = $source.Substring($themeStart, $themeNext - $themeStart)
        $themeBlock | Should Match 'WaitForNamedCompareOptionsEditValueState\(compare,\s*ignoreFilesEditName'
        $themeBlock | Should Not Match 'CollectVisibleDescendantValuePatternStateWithMessagePump\(compare,\s*UIA_EditControlTypeId'
    }

    It 'keeps File Operations speed-limit prompt churn ValuePattern checks condition-based' {
        $fileOpsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.FileOps.cpp'
        $settingsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $testStart = $fileOpsSource.IndexOf('[[nodiscard]] bool TestFileOperationsSpeedLimitPromptLongRunOpenCloseStaysStable')
        $testNext = $fileOpsSource.IndexOf('[[nodiscard]] bool TestFileOperationsSpeedLimitPromptKeepsNavigationShellStable', $testStart)
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $testBlock = $fileOpsSource.Substring($testStart, $testNext - $testStart)
        $testBlock | Should Match 'WaitForVisibleDescendantValuePatternState'
        $testBlock | Should Match 'File Operations speed-limit churn cycle \{\} initial ValuePattern read'
        $testBlock | Should Match 'Custom speed-limit prompt ValuePattern should settle to'
        $testBlock | Should Match 'GetFileOperationsSpeedLimitPromptHandle\(\) == nullptr[\s\S]{0,500}ReleaseThreadUiAutomationForSelfTest\(\)'
        $testBlock | Should Not Match 'const auto valueState\s*=\s*CollectVisibleDescendantValuePatternState\(prompt,\s*UIA_EditControlTypeId\)'

        $settingsSource | Should Match 'WaitForVisibleDescendantValuePatternState'
        $settingsSource | Should Match 'CollectVisibleDescendantValuePatternStateWithMessagePump'
    }

    It 'keeps dialog prompt model and UIA checks condition-based under broad order' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Dialogs.cpp'

        $changeStart = $source.IndexOf('[[nodiscard]] bool TestPaneChangeCasePromptLiveDxInteraction')
        $changeNext = $source.IndexOf('[[nodiscard]] bool TestPaneChangeCasePromptLongRunOpenCloseStaysStable', $changeStart)
        $createStart = $source.IndexOf('[[nodiscard]] bool TestCreateDirectoryPromptLongRunOpenCloseStaysStable')
        $createNext = $source.IndexOf('[[nodiscard]] bool TestPaneItemPropertiesUsesDxUiSurface', $createStart)
        $filterStart = $source.IndexOf('[[nodiscard]] bool TestPaneFilterPromptUsesDxUiSurface')
        $filterNext = $source.IndexOf('[[nodiscard]] bool TestPaneFilterPromptLiveDxInteraction', $filterStart)
        $changeStart | Should BeGreaterThan -1
        $changeNext | Should BeGreaterThan $changeStart
        $createStart | Should BeGreaterThan -1
        $createNext | Should BeGreaterThan $createStart
        $filterStart | Should BeGreaterThan -1
        $filterNext | Should BeGreaterThan $filterStart

        $changeBlock = $source.Substring($changeStart, $changeNext - $changeStart)
        $createBlock = $source.Substring($createStart, $createNext - $createStart)
        $filterBlock = $source.Substring($filterStart, $filterNext - $filterStart)

        $changeBlock | Should Match 'snapshotDeadline'
        $changeBlock | Should Match 'editedSnapshot\.includeSubdirsChecked\s*==\s*\(expectedState\s*==\s*ToggleState_On\)'
        $changeBlock | Should Match 'PumpPendingMessages\(\)'

        $createBlock | Should Match 'WaitForVisibleDescendantValuePatternState'
        $source | Should Match 'WaitForCreateDirectoryPromptSelectedTextSnapshot'
        $createBlock | Should Match 'WaitForCreateDirectoryPromptSelectedTextSnapshot\('
        $createBlock | Should Match 'Create-directory prompt cycle \{\} initial ValuePattern read'
        $createBlock | Should Match 'Create-directory prompt ValuePattern should settle to'
        $createBlock | Should Not Match 'cycleResult\.valueState\s*=\s*CollectVisibleDescendantValuePatternState\(prompt,\s*UIA_EditControlTypeId\)'

        $filterBlock | Should Match 'selectionMasksBefore\s*=\s*g_settings\.selectionMasks'
        $filterBlock | Should Match 'g_settings\.selectionMasks\s*=\s*selectionMasksBefore'
        $filterBlock | Should Match 'selectionMasks\.filterHistory\s*=\s*\{L"\*\.txt",\s*L"\*\.log"\}'
    }

    It 'keeps Item Properties UIA interaction off the owning window thread and joins bounded workers' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Dialogs.cpp'

        $helperStart = $source.IndexOf('template <typename Task> [[nodiscard]] auto RunDialogUiaTaskWithMessagePump')
        $helperNext = $source.IndexOf('template <typename WorkerFunc> void RunRenamePromptModalCycle', $helperStart)
        $streamsStart = $source.IndexOf('[[nodiscard]] bool TestPaneItemPropertiesStreamsCanRemove')
        $streamsNext = $source.IndexOf('[[nodiscard]] bool TestPaneItemPropertiesLiveDxInteraction', $streamsStart)
        $testStart = $source.IndexOf('[[nodiscard]] bool TestPaneItemPropertiesLiveDxInteraction')
        $testNext = $source.IndexOf('[[nodiscard]] bool TestPaneItemPropertiesLongRunOpenCloseStaysStable', $testStart)
        $helperStart | Should BeGreaterThan -1
        $helperNext | Should BeGreaterThan $helperStart
        $streamsStart | Should BeGreaterThan -1
        $streamsNext | Should BeGreaterThan $streamsStart
        $testStart | Should BeGreaterThan -1
        $testNext | Should BeGreaterThan $testStart

        $helperBlock = $source.Substring($helperStart, $helperNext - $helperStart)
        $streamsBlock = $source.Substring($streamsStart, $streamsNext - $streamsStart)
        $testBlock = $source.Substring($testStart, $testNext - $testStart)

        $helperBlock | Should Match 'ExecuteBoundedUiaWorker'
        $helperBlock | Should Match 'WaitForBoundedUiaWorker'
        $helperBlock | Should Not Match '\.detach\(\)'
        $streamsBlock | Should Match 'RunDialogUiaTaskWithMessagePump\('
        $streamsBlock | Should Not Match 'state\.Require\(InvokeVisibleDescendantByName\(properties'
        ($testBlock | Select-String -Pattern 'RunDialogUiaTaskWithMessagePump\(' -AllMatches).Matches.Count | Should BeGreaterThan 2
        $testBlock | Should Not Match 'const auto uiaPatternStats\s*=\s*CollectVisibleUiaDescendantPatternStats\(properties\)'
        $testBlock | Should Not Match 'state\.Require\(FindMatchingVisibleDescendantElement\(properties'
        $testBlock | Should Not Match 'state\.Require\(InvokeVisibleDescendantByName\(properties'
    }

    It 'keeps broad-order Commands fixtures pinned to the state each case owns' {
        $viewCommands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $preferences = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ViewersAndKeyboardLists.cpp'
        $shellCommands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ShellCommands.cpp'

        $viewersStart = $preferences.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersLongRunListScrollingStaysBounded')
        $viewersNext = $preferences.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersEditorsAdaptiveListHeightUsesWindowHeight', $viewersStart)
        $viewersBlock = $preferences.Substring($viewersStart, $viewersNext - $viewersStart)
        $viewersBlock | Should Match 'DebugSelectPreferencesViewersListRow\(0u\)'

        $navigationStart = $viewCommands.IndexOf('[[nodiscard]] bool TestPaneNavigationViewClickInUnfocusedPaneFocusesTargetPane')
        $navigationNext = $viewCommands.IndexOf('[[nodiscard]] bool TestPaneNavigationViewFullPathPopupEditRoute', $navigationStart)
        $navigationBlock = $viewCommands.Substring($navigationStart, $navigationNext - $navigationStart)
        $navigationBlock | Should Match 'SetSplitRatio\(0\.5f\)'
        $navigationBlock | Should Match 'SetSplitRatio\(splitRatioBefore\)'
        $navigationBlock | Should Match 'DebugResetPaneVisibilityState\(FolderWindow::Pane::Right\)'

        $selectionSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Navigation.cpp'
        $selectNextStart = $selectionSource.IndexOf('[[nodiscard]] bool TestSelectionSelectNextKeepsNavigationShellStable')
        $selectNextEnd = $selectionSource.IndexOf('[[nodiscard]] bool TestSelectionSelectCalculateDirectorySizeNextKeepsNavigationShellStable', $selectNextStart)
        $selectNextStart | Should BeGreaterThan -1
        $selectNextEnd | Should BeGreaterThan $selectNextStart
        $selectNextBlock = $selectionSource.Substring($selectNextStart, $selectNextEnd - $selectNextStart)
        $selectNextBlock | Should Match 'WaitForFolderViewPaneFocus\('
        $selectNextBlock | Should Match 'waitForRefreshCountQuiet'
        $selectNextBlock | Should Match 'waitForStableBaseline'
        $selectNextBlock | Should Match 'stableSamples\s*>=\s*10u'
        $selectNextBlock | Should Match 'GetFocusedFolderViewHwnd\(\)\s*==\s*folderView'

        $hugeStart = $viewCommands.IndexOf('[[nodiscard]] bool TestFolderViewPerfHugeFolderScale')
        $hugeNext = $viewCommands.IndexOf('[[nodiscard]] bool CreateFolderViewColdFirstVisitFixture', $hugeStart)
        $hugeBlock = $viewCommands.Substring($hugeStart, $hugeNext - $hugeStart)
        $hugeBlock | Should Match 'ClearPaneIncrementalSearchForSelfTest\(FolderWindow::Pane::Left\)'
        $hugeBlock | Should Match 'WaitForFolderViewQuickSearchSnapshot\(FolderWindow::Pane::Left'

        $shortcutStart = $shellCommands.IndexOf('[[nodiscard]] bool TestPaneClipboardPasteShortcutConcurrentInvocationsCreateDistinctLinks')
        $shortcutNext = $shellCommands.IndexOf('[[nodiscard]] bool TestPaneClipboardPasteShortcutReturnsBeforeWorkerComplete', $shortcutStart)
        $shortcutBlock = $shellCommands.Substring($shortcutStart, $shortcutNext - $shortcutStart)
        $shortcutBlock | Should Match 'leftFolderView->PasteShortcutFromClipboard\(\)'
        $shortcutBlock | Should Not Match 'SendMessageW\(mainWindow,\s*WM_COMMAND,\s*MAKEWPARAM\(IDM_PANE_CLIPBOARD_PASTE_SHORTCUT'
        $shortcutBlock | Should Match 'L"shortcut_concurrent_"\s*\+\s*NewGuidText\(\)'
    }

    It 'keeps Find destination/action button probes pinned to deterministic input state' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'

        $historyStart = $source.IndexOf('[[nodiscard]] bool ProbeFindDestinationHistoryMenu')
        $historyNext = $source.IndexOf('[[nodiscard]] bool ProbeFindDestinationHistoryMenuFromActiveEditMode', $historyStart)
        $historyStart | Should BeGreaterThan -1
        $historyNext | Should BeGreaterThan $historyStart

        $historyBlock = $source.Substring($historyStart, $historyNext - $historyStart)
        $historyBlock | Should Match 'std::atomic<bool>\s+cursorMovedToItem\{false\}'
        $historyBlock | Should Match 'SetCursorPos\(itemCenter\.x,\s*itemCenter\.y\)'
        $historyBlock | Should Match 'PostMessageW\(popup,\s*WM_MOUSEMOVE,\s*0,\s*deliveredMove\)'
        $historyBlock | Should Match 'Find destination history menu did not repaint hover highlight for the item under the delivered pointer'
        $historyBlock | Should Match 'hoverFailureDetails'

        $splitStart = $source.IndexOf('[[nodiscard]] bool ProbeFindSplitMenuStationaryHover')
        $splitNext = $source.IndexOf('// Light-dismisses an owned DxUi context-menu popup', $splitStart)
        $splitStart | Should BeGreaterThan -1
        $splitNext | Should BeGreaterThan $splitStart

        $splitBlock = $source.Substring($splitStart, $splitNext - $splitStart)
        $splitBlock | Should Match 'WaitForNoVisibleOwnedDxUiContextMenusForSearchTest\(ownerWindow,\s*SelfTest::Scale\(1500ms\)\)'
        $splitBlock | Should Match 'std::atomic<bool>\s+cursorMovedToItem\{false\}'
        $splitBlock | Should Match 'PostMessageW\(popup,\s*WM_MOUSEMOVE,\s*0,\s*deliveredMove\)'
        $splitBlock | Should Match 'Find split action menu did not repaint hover highlight for the delivered stationary pointer'
        $splitBlock | Should Match 'hoverFailureDetails'

        $shortcutsStart = $source.IndexOf('[[nodiscard]] bool TestFindDialogResultShortcutsUseShellClipboardAndFileActions')
        $shortcutsNext = $source.IndexOf('[[nodiscard]] bool TestFindDialogLargeLocalSearchUsesIncrementalUpdates', $shortcutsStart)
        $shortcutsStart | Should BeGreaterThan -1
        $shortcutsNext | Should BeGreaterThan $shortcutsStart

        $shortcutsBlock = $source.Substring($shortcutsStart, $shortcutsNext - $shortcutsStart)
        $shortcutsBlock | Should Match 'findSnapshotContainsPath'
        $shortcutsBlock | Should Match 'selectFindShortcutResult'
        $shortcutsBlock | Should Match 'Find shortcut result ''\{\}'' was not available before \{\}'
        $shortcutsBlock | Should Match 'Find shortcut result ''\{\}'' did not become the stable single selection before \{\}'
        $shortcutsBlock | Should Not Match 'DebugSelectFindFilesWindowResult\(file\.native\(\)\)'
        $shortcutsBlock | Should Not Match 'DebugSelectFindFilesWindowResult\(explicitCopyFile\.native\(\)\)'
        $shortcutsBlock | Should Not Match 'DebugSelectFindFilesWindowResult\(copyFile\.native\(\)\)'
        $shortcutsBlock | Should Not Match 'DebugSelectFindFilesWindowResult\(moveFile\.native\(\)\)'
        $shortcutsBlock | Should Not Match 'DebugSelectFindFilesWindowResult\(deleteFile\.native\(\)\)'
        $shortcutsBlock | Should Not Match 'DebugSelectFindFilesWindowResult\(permanentFile\.native\(\)\)'

        $actionStart = $source.IndexOf('[[nodiscard]] bool TestFindDialogActionButtonsActivateExpectedCommands')
        $actionNext = $source.IndexOf('[[nodiscard]] bool TestFindDialogRestoresPersistedGridLayout', $actionStart)
        $actionStart | Should BeGreaterThan -1
        $actionNext | Should BeGreaterThan $actionStart

        $actionBlock = $source.Substring($actionStart, $actionNext - $actionStart)
        $actionBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow, state, L"Find action-button command activation validation"\)'
        $openTrace = $actionBlock.IndexOf('Trace(L"action-buttons: invoking Open button")')
        $parentTrace = $actionBlock.IndexOf('Trace(L"action-buttons: invoking Go to folder button")')
        $openActivePane = $actionBlock.IndexOf('g_folderWindow.SetActivePane(FolderWindow::Pane::Left)', $actionBlock.IndexOf('Selecting the directory result did not enable Open/Parent'))
        $parentActivePane = $actionBlock.IndexOf('g_folderWindow.SetActivePane(FolderWindow::Pane::Left)', $openTrace + 1)
        $openActivePane | Should BeGreaterThan -1
        $parentActivePane | Should BeGreaterThan -1
        $openActivePane | Should BeLessThan $openTrace
        $parentActivePane | Should BeLessThan $parentTrace
        $actionBlock | Should Match 'Open button delivered click did not navigate the focused pane into the selected directory; focusedPane='
        $actionBlock | Should Match 'Parent button delivered click did not return the focused pane to the selected directory parent; focusedPane='
    }

    It 'keeps Find header-drag reorder failures diagnostic-rich' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestFindDialogHeaderDragReordersColumnsWithoutSort')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestFindDialogCopyFollowsReorderedColumns', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'const bool reordered = WaitForFindSnapshot'
        $testBlock | Should Match 'value\.usesDxUiHost'
        $testBlock | Should Match 'Find header drag should reorder visible columns without losing selection or bounded visible work\. \{\}'
        $testBlock | Should Match 'DescribeFindSnapshotBrief\(snapshot\)'
        $testBlock | Should Not Match 'state\.Require\(WaitForFindSnapshot\([\s\S]{0,900}Find header drag should reorder visible columns without losing selection or bounded visible work\."\);'
    }

    It 'keeps Find reordered-sort restore checks diagnostic-rich under broad order' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestFindDialogRestoresReorderedSortedGridLayout')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestFindDialogRestoresCombinedViewState', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'Common::Settings::SearchDialogSettings\s+search\{\}'
        $testBlock | Should Match 'search\.includeFiles\s*=\s*true'
        $testBlock | Should Match 'search\.includeDirectories\s*=\s*false'
        $testBlock | Should Match 'search\.preferIndex\s*=\s*false'
        $testBlock | Should Match 'ApplyFindVisibleHeaderReorderViaDebug\(snapshot,\s*SelfTest::Scale\(3000ms\)\)'
        $testBlock | Should Match 'DebugSetFindFilesWindowResultSort\(0u,\s*true\)'
        $testBlock | Should Match 'SelfTest::Scale\(5000ms\)'
        $testBlock | Should Match 'Find logical Name sort did not stay correct after visible header reorder\. \{\}'
        $testBlock | Should Match 'DescribeFindSnapshotBrief\(snapshot\)'
    }

    It 'stabilizes shared-process Preferences close-reopen and category transitions before UIA assertions' {
        $themesAdvanced = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.PluginsThemesAdvanced.cpp'
        $lists = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.ViewersAndKeyboardLists.cpp'
        $keyboard = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.HotPathsAndKeyboard.cpp'
        $tree = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.FileOpsCompareAndTree.cpp'
        $search = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Search.cpp'
        $selfTestSpec = Get-RSText -Path 'Specs\Testing\Testing_SelfTests.md'
        $dxUiSpec = Get-RSText -Path 'Specs\UI\UI_DxUiWinUIDesign.md'

        $liveStart = $themesAdvanced.IndexOf('[[nodiscard]] bool TestPreferencesDialogThemesLiveSearchDxInteraction')
        $liveEnd = $themesAdvanced.IndexOf('[[nodiscard]] bool TestPreferencesDialogThemesResetLiveDxInteraction', $liveStart)
        $liveBlock = $themesAdvanced.Substring($liveStart, $liveEnd - $liveStart)
        $liveBlock | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\('
        $liveBlock | Should Match 'constexpr size_t kMaxMutationAttempts = 3u'
        $liveBlock | Should Match 'FocusWindowAndWait\(focusedWindow,\s*SelfTest::Scale\(1000ms\)\)'
        $liveBlock | Should Match 'waitForEditValue\(editName,\s*value\)'
        $liveBlock | Should Match 'prefs = nullptr;\s*ReleaseThreadUiAutomationForSelfTest\(\);\s*PumpPendingMessages\(\);'

        $viewersStart = $lists.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersLongRunListScrollingStaysBounded')
        $viewersEnd = $lists.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersEditorsAdaptiveListHeightUsesWindowHeight', $viewersStart)
        $viewersBlock = $lists.Substring($viewersStart, $viewersEnd - $viewersStart)
        $viewersBlock | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\('
        $viewersBlock | Should Match 'DebugSelectPreferencesViewersListRow\(0u\)[\s\S]{0,500}?WaitForPreferencesCategoryTreeRenderCountToSettle\(snapshot\)'

        $themeCycleStart = $lists.IndexOf('[[nodiscard]] bool TestPreferencesDialogThemesThemeCycleKeepsSurfaceLegible')
        $themeCycleEnd = $lists.IndexOf('[[nodiscard]] bool TestPreferencesDialogViewersPageExposesLiveGridSelection', $themeCycleStart)
        $themeCycleBlock = $lists.Substring($themeCycleStart, $themeCycleEnd - $themeCycleStart)
        $themeCycleBlock | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\('

        $keyboardStart = $keyboard.IndexOf('[[nodiscard]] bool TestPreferencesDialogKeyboardTabTraversalLiveDxInteraction')
        $keyboardEnd = $keyboard.IndexOf('[[nodiscard]] bool ', $keyboardStart + 32)
        $keyboardBlock = $keyboard.Substring($keyboardStart, $keyboardEnd - $keyboardStart)
        $keyboardBlock | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\('
        $keyboardBlock | Should Not Match 'if\s*\(waitForSnapshot\([\s\S]{0,400}?return true;'

        $rapidStart = $tree.IndexOf('[[nodiscard]] bool TestPreferencesDialogRapidSwitchesKeepPageSpecificUiaSubtrees')
        $rapidEnd = $tree.Length
        $rapidBlock = $tree.Substring($rapidStart, $rapidEnd - $rapidStart)
        $rapidBlock | Should Match 'SelectPreferencesCategoryAndWaitForStableSurface\(\s*expectedCategory'

        $findStart = $search.IndexOf('[[nodiscard]] bool TestFindDialogRestoresPersistedSortOrder')
        $findEnd = $search.IndexOf('[[nodiscard]] bool TestFindDialogRestoresReorderedSortedGridLayout', $findStart)
        $findBlock = $search.Substring($findStart, $findEnd - $findStart)
        $findBlock | Should Match 'return WaitForWindowClosed\(findWindow,\s*SelfTest::Scale\(3000ms\)\)'
        $findBlock | Should Match 'state.Require\(closeFindWindow\(\),\s*L"Existing Find window did not close before persisted-sort validation\."\)'
        $findBlock | Should Match 'DescribeFindSnapshotBrief\(reopened\)'

        $selfTestSpec | Should Match 'release thread-held UI Automation client/cache objects'
        $selfTestSpec | Should Match 'repeated stable snapshots of the requested category'
        $selfTestSpec | Should Match 'A transport-level success without observed state is not a pass'
        $selfTestSpec | Should Match 'Reproduce the failure with its predecessor cluster in one process'
        $dxUiSpec | Should Match 'retains exactly one root provider after the first successful `WM_GETOBJECT`'
        $dxUiSpec | Should Match 'calling `UiaDisconnectProvider\(\.\.\.\)`'
    }

    It 'keeps Compare Directories lower-card scroll focus failures diagnostic-rich' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.CompareOptions.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsScrollToLowerCardsStaysStable')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestCompareDirectoriesOptionsEnterAndEscapeRouteDefaultCancel', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'scrollableResizeCandidates'
        $testBlock | Should Match 'resizeAttempts'
        $testBlock | Should Match 'bodyScrollMax > 0'
        $testBlock | Should Match 'dipsToPixels\(760\),\s*dipsToPixels\(480\)'
        $testBlock | Should Match 'Compare Directories options lower toggle did not stay in view after focus moved into the scrolled body'
        $testBlock | Should Match 'DescribeCompareOptionsThemeSnapshot\(snapshot\)'
        $testBlock | Should Match 'scrolledOffset'
        $testBlock | Should Match 'focusTarget'
        $testBlock | Should Match 'bodyScroll'
        $testBlock | Should Not Match 'reducedHeightPx'
    }

    It 'keeps Connection Manager long-run open-close settled and diagnostic-rich' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Connections.cpp'

        $testStart = $source.IndexOf('[[nodiscard]] bool TestConnectionManagerWindowLongRunOpenCloseStaysStable')
        $nextTestStart = $source.IndexOf('[[nodiscard]] bool TestConnectionManagerWindowThemeCycleKeepsFormAndSelectionLegible', $testStart)
        $testStart | Should BeGreaterThan -1
        $nextTestStart | Should BeGreaterThan $testStart

        $testBlock = $source.Substring($testStart, $nextTestStart - $testStart)
        $testBlock | Should Match 'closeExistingWindow\(std::format\(L"cycle \{\} open", cycle\)\)'
        $testBlock | Should Match 'OpenConnectionManagerForSelfTest\(mainWindow,\s*state,\s*std::format\(L"long-run cycle \{\}",\s*cycle\)\)'
        $testBlock | Should Match 'Connection Manager window did not open during cycle \{\}\. currentHandle=0x\{:X\}'
        $testBlock | Should Match 'DescribeConnectionManagerSnapshot\(diagnostic\)'
        $testBlock | Should Match 'Connection Manager singleton still has a live window after cycle \{\} close\.'
        $testBlock | Should Not Match 'DebugDispatchShortcutCommand\(mainWindow,\s*L"cmd/pane/connections"\)'
        $testBlock | Should Not Match 'SendMessageW\(mainWindow,\s*WM_COMMAND,\s*MAKEWPARAM\(IDM_PANE_CONNECTION_MANAGER,\s*0\),\s*0\)'
    }

    It 'keeps exact-run TestSandbox cleanup root-confined, dry-run gated, and ShouldProcess protected' {
        $source = Get-RSText -Path 'Tools\Clean-TestSandbox.ps1'

        $source | Should Match 'SupportsShouldProcess'
        $source | Should Match '\[switch\]\$Apply'
        $source | Should Match '\[string\]\$RunId'
        $source | Should Match 'Assert-RSTestSandboxContainedPath'
        $source | Should Match 'Remove-RSTestSandboxExactRunDirectory'
        $source | Should Match 'if\s*\(-not\s+\$Apply\)'
        $source | Should Match '\$PSCmdlet\.ShouldProcess'
        $source | Should Match 'catch\s*\{'
        $source | Should Match 'Write-Warning'
        $source | Should Match "Status.*'Failed'"
        $source | Should Not Match 'LOCALAPPDATA|GetTempPath|DriveRoots|legacy test scratch'
    }

    It 'rejects retired outside-root cleanup in the unified runner' {
        $runner = Get-RSText -Path 'Tools\Run-AllTests.ps1'

        $runner | Should Match '\[switch\]\$ApplyLegacySandboxCleanup'
        $runner | Should Match '\[switch\]\$SkipLegacySandboxCleanup'
        $runner | Should Match 'if\s*\(\$ApplyLegacySandboxCleanup\)'
        $runner | Should Match 'is retired: normal test execution never mutates paths outside'
        $runner | Should Not Match '&\s+\$cleanupScript'
    }

    It 'bypasses fatal error modal dialogs while self-tests are running' {
        $source = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $bodyMatch = [regex]::Match($source, 'void\s+ShowFatalErrorDialog\([\s\S]*?\n\}')
        $bodyMatch.Success | Should Be $true

        $body = $bodyMatch.Value
        $body | Should Match 'IsRunningAnySelfTest\(\)'
        $body | Should Match 'SelfTest::AppendSelfTestTrace'
        $body | Should Match 'return;'
        $body.IndexOf('IsRunningAnySelfTest()') | Should BeLessThan $body.IndexOf('dialog.ShowModal()')
    }

    It 'keeps Commands Preferences chunks namespace-self-contained' {
        $coordinator = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Preferences.cpp'
        $coordinator.TrimEnd() | Should Not Match 'namespace\s*\{\s*$'

        $chunkNames = @(
            'Commands.Tests.Preferences.ChromeAndPlugins.cpp',
            'Commands.Tests.Preferences.FileOpsCompareAndTree.cpp',
            'Commands.Tests.Preferences.HotPathsAndKeyboard.cpp',
            'Commands.Tests.Preferences.PluginsThemesAdvanced.cpp',
            'Commands.Tests.Preferences.ThemesGeneralPanes.cpp',
            'Commands.Tests.Preferences.ViewersAndKeyboardLists.cpp',
            'Commands.Tests.Preferences.Dispatch.cpp'
        )

        foreach ($chunkName in $chunkNames) {
            $chunk = Get-RSText -Path "RedSalamander\SelfTest\Commands\$chunkName"
            $chunk | Should Match '^namespace\s*\{'
            $chunk.TrimEnd() | Should Match '\}\s*//\s*namespace'
        }
    }

    It 'keeps IconCache association LRU perf emission outside the association cache lock helper' {
        $source = Get-RSText -Path 'RedSalamander\IconCache.cpp'
        $bodyMatch = [regex]::Match($source, 'EvictAssociationQueryBatch\(\)[\s\S]*?\n\}')
        $bodyMatch.Success | Should Be $true
        $bodyMatch.Value | Should Not Match 'PerfEmit'
        $source | Should Match 'EmitAssociationLruEvictScanMetric'
    }

    It 'bounds DirectoryInfoCache eviction when protected entries exceed the cache budget' {
        $source = Get-RSText -Path 'RedSalamander\DirectoryInfoCache.cpp'
        $bodyMatch = [regex]::Match($source, 'void\s+DirectoryInfoCache::MaybeEvictLocked\([\s\S]*?\n\}')
        $bodyMatch.Success | Should Be $true
        $bodyMatch.Value | Should Match 'scanLimit\s*=\s*_lru\.size\(\)'
        $bodyMatch.Value | Should Match 'scanned\s*<\s*scanLimit'
        $bodyMatch.Value | Should Match '\+\+scanned'
        $bodyMatch.Value | Should Match 'only pinned/borrowed/loading entries cannot spin'
    }

    It 'keeps FolderView thumbnail WIC factory ownership local to the processing thread' {
        $header = Get-RSText -Path 'RedSalamander\FolderView.h'
        $source = Get-RSText -Path 'RedSalamander\FolderView.Icons.cpp'

        $header | Should Not Match '_thumbnailWicFactory'
        $source | Should Match 'EnsureThumbnailWicFactory\(\s*wil::com_ptr<IWICImagingFactory>&'
        $source | Should Match 'thumbnailWicFactory'
    }

    It 'keeps IMAP summary repair budget exhaustion local to the current repair pass' {
        $source = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.Imap.cpp'
        $bodyMatch = [regex]::Match($source, 'auto\s+repairMissingSummaries\s*=\s*\[[\s\S]*?return\s+repairResult;\s*\n\s*\};')
        $bodyMatch.Success | Should Be $true

        $bodyMatch.Value | Should Not Match 'kRepairBudgetExceededHr'
        $bodyMatch.Value | Should Not Match 'tryConsumeRepairFetch[\s\S]*?noexcept'
        $bodyMatch.Value | Should Match 'break;'
    }

    It 'clears FolderView incremental-search layout effects over the visual label text' {
        # Highlights are matched and applied against GetVisualDisplayName (see
        # the sibling contract below), so clearing must use the same text the
        # label layout and highlight ranges were built from.
        $source = Get-RSText -Path 'RedSalamander\FolderView.Interaction.cpp'
        $bodyMatch = [regex]::Match($source, 'void\s+FolderView::ClearIncrementalSearchLayoutEffects\(\)\s+noexcept[\s\S]*?\n\}')
        $bodyMatch.Success | Should Be $true
        $bodyMatch.Value | Should Match 'GetVisualDisplayName\(item\)'
        $bodyMatch.Value | Should Not Match 'item\.displayName'
    }

    It 'matches FolderView incremental-search highlights against visual display names' {
        $source = Get-RSText -Path 'RedSalamander\FolderView.Interaction.cpp'
        $bodyMatch = [regex]::Match($source, 'void\s+FolderView::UpdateIncrementalSearchHighlightForFocusedItem\(\)[\s\S]*?\n\}')
        $bodyMatch.Success | Should Be $true

        $bodyMatch.Value | Should Match 'GetVisualDisplayName\(item\)'
        $bodyMatch.Value | Should Not Match 'FindIncrementalSearchMatchOffset\(item\.displayName\)'
    }

    It 'cleans stale FolderView incremental-search drawing effects when search is inactive' {
        $header = Get-RSText -Path 'RedSalamander\FolderView.h'
        $rendering = Get-RSText -Path 'RedSalamander\FolderView.Rendering.cpp'
        $interaction = Get-RSText -Path 'RedSalamander\FolderView.Interaction.cpp'

        $header | Should Match '_incrementalSearchLayoutEffectsDirty'
        $rendering | Should Match '_incrementalSearchLayoutEffectsDirty'
        $rendering | Should Match 'ClearIncrementalSearchLayoutEffects\(\)'
        $interaction | Should Match '_incrementalSearchLayoutEffectsDirty\s*=\s*true'
        $interaction | Should Match '_incrementalSearchLayoutEffectsDirty\s*=\s*false'
    }

    It 'exposes runner-native self-test case listing without executing case bodies' {
        $main = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $common = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $commandsHeader = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.h'
        $commandsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'
        $compareHeader = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.h'
        $compareSource = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'

        $main | Should Match '--selftest-list-cases'
        $main | Should Match 'BuildSelfTestCaseListJson'
        $main | Should Match 'SelfTest::GetSelfTestOptions\(\)\s*=\s*g_selfTestOptions;'
        $main | Should Match 'FileOperationsSelfTest::BuildExpectedCaseNames'
        $common | Should Match 'listCasesOnly'
        $commandsHeader | Should Match 'ListCases'
        $commandsSource | Should Match 'listCasesOnly'
        $compareHeader | Should Match 'ListCases'
        $compareSource | Should Match 'kCompareCaseNames'
    }

    It 'exposes native self-test repeat and seeded shuffle execution controls' {
        $main = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $commonHeader = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $commonSource = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $commandsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'

        $main | Should Match '--selftest-repeat=N'
        $main | Should Match '--selftest-shuffle=SEED'
        $main | Should Match 'getArgValue\(L"--selftest-repeat=",\s*repeatArg\)'
        $main | Should Match 'getArgValue\(L"--selftest-shuffle=",\s*shuffleArg\)'
        $main | Should Match 'ParseSelfTestRepeatCount'
        $main | Should Match 'ParseSelfTestShuffleSeed'
        $main | Should Match '--selftest-shuffle is currently supported for --commands-selftest, --compare-selftest, and --fileops-selftest'

        $commonHeader | Should Match 'repeatCount'
        $commonHeader | Should Match 'shuffleSeed'
        $commonHeader | Should Match 'BuildSelfTestCaseExecutionOrder'
        $commonHeader | Should Match 'ShouldUseExplicitCaseExecutionOrder'
        $commonHeader | Should Match 'RunCaseAttempt'

        $commonSource | Should Match '#include <random>'
        $commonSource | Should Match 'std::shuffle'
        $commonSource | Should Match 'std::mt19937_64'
        $commonSource | Should Match 'repeatIndex'
        $commonSource | Should Match 'shuffleSeed'

        $commandsSource | Should Match 'BuildSelfTestCaseExecutionOrder'
    }

    It 'reinitializes Commands UIA cache after explicit-order case listing' {
        $settingsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $contextStart = $settingsSource.IndexOf('struct UiaThreadContext final')
        $contextNext = $settingsSource.IndexOf('[[nodiscard]] UiaThreadContext& GetThreadUiAutomationContext', $contextStart)
        $contextStart | Should BeGreaterThan -1
        $contextNext | Should BeGreaterThan $contextStart

        $contextBlock = $settingsSource.Substring($contextStart, $contextNext - $contextStart)
        $contextBlock | Should Match 'void EnsureInitialized\(\) noexcept'
        $contextBlock | Should Match 'if \(automation\)'
        $contextBlock | Should Match 'automation\s*=\s*std::move\(createdAutomation\)'

        $getterStart = $settingsSource.IndexOf('IUIAutomation* GetThreadUiAutomation()')
        $getterNext = $settingsSource.IndexOf('void ReleaseThreadUiAutomationForSelfTest', $getterStart)
        $getterStart | Should BeGreaterThan -1
        $getterNext | Should BeGreaterThan $getterStart

        $getterBlock = $settingsSource.Substring($getterStart, $getterNext - $getterStart)
        $getterBlock | Should Match 'context\.EnsureInitialized\(\)'
    }

    It 'isolates every Commands case before fixture dispatch' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'
        $source | Should Match 'if \(! options\.listCasesOnly\)'
        $loopStart = $source.IndexOf('for (const SelfTest::SelfTestCaseExecution& execution : executionOrder)')
        $loopNext = $source.IndexOf('else', $loopStart)
        $loopStart | Should BeGreaterThan -1
        $loopNext | Should BeGreaterThan $loopStart

        $loopBlock = $source.Substring($loopStart, $loopNext - $loopStart)
        $prepareIndex = $loopBlock.IndexOf('PrepareMainWindowForIsolatedUiCase(mainWindow, isolationState, isolationContext)')
        $dispatchIndex = $loopBlock.LastIndexOf('runRegisteredCases(caseOptions)')
        $prepareIndex | Should BeGreaterThan -1
        $dispatchIndex | Should BeGreaterThan $prepareIndex
        $loopBlock | Should Match 'SelfTest::RunCase\(caseOptions,\s*suite,\s*execution\.name'
        $loopBlock | Should Match 'state\.Require\(false,\s*failure\)'
    }

    It 'resets pane content and transient UI state between Commands explicit-order cases' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $helperStart = $source.IndexOf('[[nodiscard]] bool PrepareMainWindowForIsolatedUiCase')
        $helperNext = $source.IndexOf('void FocusFolderViewPane', $helperStart)
        $helperStart | Should BeGreaterThan -1
        $helperNext | Should BeGreaterThan $helperStart

        $helperBlock = $source.Substring($helperStart, $helperNext - $helperStart)
        $helperBlock | Should Match 'CloseActivePreviewPaneForSelfTest'
        $helperBlock | Should Match 'EnsureUiNotInMenuMode'
        $helperBlock | Should Match 'DebugSetMainMenuBarHoverSuppressionCursorOverride\(std::nullopt\)'
        $helperBlock | Should Match 'DebugHideThemeCycleOverlay\(\)'
        $helperBlock | Should Match 'DebugCloseTerminalPane\(FolderWindow::Pane::Left\)'
        $helperBlock | Should Match 'DebugCloseTerminalPane\(FolderWindow::Pane::Right\)'
        $helperBlock | Should Match 'SetZoomState\(std::nullopt,\s*std::nullopt\)'
        $helperBlock | Should Match 'SetSplitRatio\(0\.5f\)'
        $helperBlock | Should Match 'DebugResetPaneVisibilityState\(FolderWindow::Pane::Left\)'
        $helperBlock | Should Match 'DebugResetPaneVisibilityState\(FolderWindow::Pane::Right\)'
        $helperBlock | Should Match 'ClearPaneNavigationTransientStateForSelfTest\(FolderWindow::Pane::Left\)'
        $helperBlock | Should Match 'ClearPaneNavigationTransientStateForSelfTest\(FolderWindow::Pane::Right\)'
        $helperBlock | Should Match 'ClearPaneIncrementalSearchForSelfTest\(FolderWindow::Pane::Left\)'
        $helperBlock | Should Match 'ClearPaneIncrementalSearchForSelfTest\(FolderWindow::Pane::Right\)'
        ([regex]::Matches($helperBlock, 'WaitForFolderViewPaneFocus\(')).Count | Should Be 2
        $helperBlock | Should Match 'settleAttempt < 3u'
    }

    It 'rehydrates runtime plugins after the MTP deferred-unload probe' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Connections.cpp'
        $caseStart = $source.IndexOf('[[nodiscard]] bool TestConnectionManagerWindowMtpPickerPopulatesProfile')
        $caseNext = $source.IndexOf('[[nodiscard]] bool TestConnectionManagerWindowCloudProfilesPersistOAuth2', $caseStart)
        $caseStart | Should BeGreaterThan -1
        $caseNext | Should BeGreaterThan $caseStart

        $caseBlock = $source.Substring($caseStart, $caseNext - $caseStart)
        ([regex]::Matches($caseBlock, 'FileSystemPluginManager::GetInstance\(\)\.Refresh\(g_settings\)')).Count | Should Be 2
        $caseBlock | Should Match 'restoredS3->loadable'
        $caseBlock | Should Match '! restoredS3->unloadDeferred'
    }

    It 'keeps CompareDirectories seeded shuffle native through explicit case order' {
        $main = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'

        $main | Should Match 'RunCompareDirectoriesSelfTestPlan'
        $main | Should Match 'CompareDirectoriesSelfTest::ListCases'
        $main | Should Match 'BuildSelfTestCaseExecutionOrder'
        $main | Should Match 'CompareSelfTest: explicit execution order'
        $main | Should Match 'caseOptions\.caseFilter\s*=\s*execution\.name'
        $main | Should Match 'caseOptions\.repeatCount\s*=\s*1u'
        $main | Should Match 'caseOptions\.repeatIndex\s*=\s*execution\.repeatIndex'
        $main | Should Match 'caseOptions\.writeJsonSummary\s*=\s*false'
        $main | Should Match 'RunCompareDirectoriesSelfTestPlan\(g_selfTestOptions,\s*&compareResult\)'
    }

    It 'keeps FileOperations repeat coverage native instead of runner-only' {
        $main = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'

        $main | Should Match 'g_fileOpsSelfTestRunRepeatIndexes'
        $main | Should Match 'g_fileOpsSelfTestExpectedCases'
        $main | Should Match 'SelfTest::SelfTestCaseExecution'
        $main | Should Match 'BuildFileOpsRepeatedRunPlan'
        $main | Should Match 'BuildFileOpsExecutionPlan'
        $main | Should Match 'FileOpsSelfTest: explicit execution order'
        $main | Should Match 'IsFileOpsStructuralCaseName'
        $main | Should Match 'orderOptions\.caseFilter\.clear\(\)'
        $main | Should Match 'BuildFileOpsRepeatedExpectedCases'
        $main | Should Match 'MakeFileOpsRunOptions\(runFilter,\s*repeatIndex\)'
        $main | Should Match 'item\.repeatIndex\s*=\s*repeatIndex'
        $main | Should Match 'existing\.name == item\.name && existing\.repeatIndex == item\.repeatIndex'
        $main | Should Match 'skipped\.repeatIndex\s*=\s*expectedCase\.repeatIndex'
    }

    It 'keeps FolderView overlay perf sample sufficiency advisory' {
        $viewCommands = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'
        $perfSpec = Get-RSText -Path 'Specs\Testing\Testing_PerformanceValidation.md'

        $caseStart = $viewCommands.IndexOf('[[nodiscard]] bool TestFolderViewPerfOverlayInvalidationStress')
        $caseEnd = $viewCommands.IndexOf('[[nodiscard]] bool TestFolderViewPerfScrollRenderStress')
        $caseStart | Should Not Be -1
        $caseEnd | Should BeGreaterThan $caseStart
        $caseBlock = $viewCommands.Substring($caseStart, $caseEnd - $caseStart)

        $caseBlock | Should Not Match 'Scale\s*\(\s*4200ms\s*\)'
        $caseBlock | Should Not Match 'state\.Require\s*\(\s*overlaySamplesEnoughForP95'
        $caseBlock | Should Match 'AppendFolderViewMetricQualityJson\s*\(\s*json\s*,\s*overlayTotalFrameCount,\s*overlayPresentFrameCount'
        $caseBlock | Should Match 'folderView_perf_overlay_invalidation_stress_metrics\.json'
        $caseBlock | Should Match 'overlayFrameCollectionPassCount'

        $perfSpec | Should Match 'folderView_perf_overlay_invalidation_stress'
        $perfSpec | Should Match 'samplesEnoughForP95.*advisory'
    }

    It 'uses shared self-test result emission for ad hoc and state-machine cases' {
        $commonHeader = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $commonSource = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $compareSource = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'
        $fileOpsSource = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'

        $commonHeader | Should Match 'AppendCaseResult'
        $commonSource | Should Match 'void\s+AppendCaseResult'
        $compareSource | Should Match 'SelfTest::AppendCaseResult'
        $fileOpsSource | Should Match 'SelfTest::AppendCaseResult'
    }

    It 'preserves partial self-test results when a case or suite crashes' {
        $commonHeader = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $commonSource = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $main = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $runner = Get-RSText -Path 'Tools\Run-AllTests.ps1'

        $commonHeader | Should Match 'BeginInFlightSelfTestCase'
        $commonHeader | Should Match 'EndInFlightSelfTestCase'
        $commonHeader | Should Match 'MarkInFlightSelfTestCaseCrashed'
        $commonHeader | Should Match 'Status\s*\{[\s\S]{0,120}crashed'
        $commonHeader | Should Match 'crashCaseName'
        $commonHeader | Should Match 'TriggerSelfTestCaseCrashInjection'

        $runCaseMatch = [regex]::Match($commonHeader, 'template\s*<typename\s+Func>\s*void\s+RunCase[\s\S]*?\n\}')
        $runCaseMatch.Success | Should Be $true
        $runCaseBody = $runCaseMatch.Value
        $runCaseBody | Should Match 'BeginInFlightSelfTestCase\s*\(\s*suite\.suite,\s*name\s*\)'
        $runCaseBody | Should Match 'SelfTestCaseNameEquals\s*\(\s*options\.crashCaseName,\s*name\s*\)'
        $runCaseBody | Should Match 'TriggerSelfTestCaseCrashInjection\s*\(\s*suite\.suite,\s*name\s*\)'
        $runCaseBody | Should Match 'EndInFlightSelfTestCase\s*\(\s*suite\.suite,\s*name\s*\)'

        $appendCaseMatch = [regex]::Match($commonSource, 'void\s+AppendCaseResult\s*\(\s*SelfTestSuiteResult&\s+suite,\s*SelfTestCaseResult\s+result\s*\)[\s\S]*?\n\}')
        $appendCaseMatch.Success | Should Be $true
        $appendCaseMatch.Value | Should Match 'FlushSuiteJsonAfterCase\s*\(\s*suite\s*\)'
        $commonSource | Should Match 'void\s+TriggerSelfTestCaseCrashInjection'
        $commonSource | Should Match 'EXCEPTION_ACCESS_VIOLATION'
        $commonSource | Should Match 'void\s+MarkInFlightSelfTestCaseCrashed'
        $commonSource | Should Match 'Status::crashed'

        $crashHelperStart = $main.IndexOf('void RecordSelfTestUnhandledExceptionCrash')
        $crashHelperEnd = $main.IndexOf('void TraceSelfTestExitCode', $crashHelperStart)
        $crashHelperStart | Should Not Be -1
        $crashHelperEnd | Should BeGreaterThan $crashHelperStart
        $crashHelperBody = $main.Substring($crashHelperStart, $crashHelperEnd - $crashHelperStart)
        $crashHelperBody | Should Match 'MarkInFlightSelfTestCaseCrashed\s*\(\s*g_selfTestRunResult'
        $crashHelperBody | Should Match 'WriteRunJson\s*\(\s*g_selfTestRunResult'

        $sehMatch = [regex]::Match($main, '__except\s*\(CrashHandler::WriteDumpForException\(GetExceptionInformation\(\)\)\)[\s\S]*?return\s+-1;')
        $sehMatch.Success | Should Be $true
        $sehBody = $sehMatch.Value
        $sehBody | Should Match 'RecordSelfTestUnhandledExceptionCrash\s*\(\s*exceptionCode,\s*exceptionName\s*\)'
        $sehBody.IndexOf('RecordSelfTestUnhandledExceptionCrash') | Should BeLessThan $sehBody.IndexOf('return -1;')

        $main | Should Match '--selftest-crash-case=NAME'
        $main | Should Match 'getArgValue\(L"--selftest-crash-case=",\s*crashCaseArg\)'
        $main | Should Match 'g_selfTestOptions\.crashCaseName\s*=\s*std::move\(crashCaseArg\)'
        $runner | Should Match "'crashed'\s*\{\s*return\s*'Red'"
        $runner | Should Match "-in\s+@\('failed',\s*'crashed'\)"
    }

    It 'keeps injected classifier proof hooks explicit and debug-only' {
        $main = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $commonHeader = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $commandsSource = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'

        $main | Should Match '--selftest-flaky-proof-case=NAME'
        $main | Should Match '--selftest-order-proof-case=NAME'
        $main | Should Match 'getArgValue\(L"--selftest-flaky-proof-case=",\s*flakyProofCaseArg\)'
        $main | Should Match 'getArgValue\(L"--selftest-order-proof-case=",\s*orderProofCaseArg\)'
        $main | Should Match 'g_selfTestOptions\.flakyProofCaseName\s*=\s*std::move\(flakyProofCaseArg\)'
        $main | Should Match 'g_selfTestOptions\.orderProofCaseName\s*=\s*std::move\(orderProofCaseArg\)'

        $commonHeader | Should Match 'flakyProofCaseName'
        $commonHeader | Should Match 'orderProofCaseName'
        $commonHeader | Should Match 'TryInjectSelfTestClassifierProofFailure'
        $commonHeader | Should Match 'injected flaky classifier proof failure'
        $commonHeader | Should Match 'injected order-dependent classifier proof failure'
        $commonHeader | Should Match 'classifierProofSuiteContext'
        $commonHeader | Should Match 'classifierProofShuffleContext'
        $commonHeader | Should Match 'const bool isolatedCaseRerun\s*=\s*! options\.classifierProofSuiteContext'
        $commonHeader | Should Match '! options\.classifierProofShuffleContext'

        $commandsSource | Should Match 'caseOptions\.classifierProofSuiteContext\s*=\s*true'
        $commandsSource | Should Match 'caseOptions\.classifierProofShuffleContext\s*=\s*options\.shuffleSeed\.has_value\(\)'
        $main | Should Match 'caseOptions\.classifierProofSuiteContext\s*=\s*true'
        $main | Should Match 'caseOptions\.classifierProofShuffleContext\s*=\s*options\.shuffleSeed\.has_value\(\)'
        $main | Should Match 'options\.classifierProofSuiteContext\s*=\s*SelfTest::ShouldUseExplicitCaseExecutionOrder\(g_selfTestOptions\)'
        $main | Should Match 'options\.classifierProofShuffleContext\s*=\s*g_selfTestOptions\.shuffleSeed\.has_value\(\)'
    }

    It 'keeps CompareDirectories runner-listed case names unique' {
        $compareSource = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'
        $arrayMatch = [regex]::Match($compareSource, 'kCompareCaseNames[\s\S]*?=\s*\{(?<body>[\s\S]*?)\};')
        $arrayMatch.Success | Should Be $true

        $names = @([regex]::Matches($arrayMatch.Groups['body'].Value, 'L"(?<name>[^"]+)"') | ForEach-Object { $_.Groups['name'].Value })
        $duplicates = @($names | Group-Object | Where-Object { $_.Count -gt 1 } | Select-Object -ExpandProperty Name)

        @($duplicates).Count | Should Be 0
    }

    It 'keeps CompareDirectories literal RunCase names listed for runner coverage' {
        $compareSource = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'
        $arrayMatch = [regex]::Match($compareSource, 'kCompareCaseNames[\s\S]*?=\s*\{(?<body>[\s\S]*?)\};')
        $arrayMatch.Success | Should Be $true

        $listedNames = @([regex]::Matches($arrayMatch.Groups['body'].Value, 'L"(?<name>[^"]+)"') | ForEach-Object { $_.Groups['name'].Value })
        $listedSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($name in $listedNames) {
            [void]$listedSet.Add($name)
        }

        $compareDir = Join-Path $repoRoot 'RedSalamander\SelfTest\CompareDirectories'
        $literalRunCaseNames = @(
            Get-ChildItem -LiteralPath $compareDir -Filter '*.cpp' |
                ForEach-Object {
                    $source = Get-Content -LiteralPath $_.FullName -Raw
                    [regex]::Matches($source, 'SelfTest::RunCase\(\s*options,\s*suite,\s*L"(?<name>[^"]+)"') |
                        ForEach-Object { $_.Groups['name'].Value }
                } |
                Sort-Object -Unique
        )

        $missing = @($literalRunCaseNames | Where-Object { -not $listedSet.Contains($_) })
        @($missing).Count | Should Be 0
    }

    It 'opens the file-operations custom speed-limit prompt asynchronously for self-tests' {
        $popupSource = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.Popup.cpp'

        $popupSource | Should Match 'kFileOperationsPopupDeferredSpeedLimitPromptMessage'
        $popupSource | Should Match 'Let self-test callers advance their state before the modal prompt loop starts'
        $popupSource | Should Match 'PostMessageW\(hwnd,\s*kFileOperationsPopupDeferredSpeedLimitPromptMessage'
        $popupSource | Should Not Match 'payload->kind\s*==\s*PopupHitTest::Kind::TaskSpeedLimit\s*&&\s*payload->data\s*==\s*1u\)[\s\S]{0,160}ShowCustomSpeedLimitPromptForTask'
    }

    It 'keeps FileOperations self-test case prefixes runnable' {
        $fileOpsSource = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'

        $fileOpsSource | Should Match 'FindPhasesByPrefix'
        $fileOpsSource | Should Match 'StartsWithIgnoreCase\(StepToString\(step\),\s*prefix\)'
        $fileOpsSource | Should Match 'for\s*\(const SelfTestState::Step step : prefixMatches\)'
        $fileOpsSource | Should Match 'for\s*\(const SelfTestState::Step step : prefixMatches\)[\s\S]{0,180}selection\.reportedPhases\.push_back\(step\)[\s\S]{0,120}selection\.activePhases\.push_back\(step\)'
        $fileOpsSource | Should Not Match 'DeferredFileOpsPhaseReason'
        $fileOpsSource | Should Match 'ResolveRunSelection\(filter\)\.recognized'
    }

    It 'keeps FileOperations discovery perf counters race-free under worker concurrency' {
        $header = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperationsInternal.h'
        $source = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'

        $header | Should Match 'std::atomic<uint64_t>\s+discoveryOpenUs'
        $header | Should Match 'std::atomic<uint64_t>\s+discoveryCallbackCount'
        $header | Should Match 'std::atomic<uint64_t>\s+discoveryCallbackUs'
        $header | Should Match 'std::atomic<uint64_t>\s+discoveryLockWaitUs'

        $source | Should Match '_perf\.discoveryOpenUs\.store'
        $source | Should Match '_perf\.discoveryCallbackCount\.fetch_add'
        $source | Should Match '_perf\.discoveryCallbackUs\.fetch_add'
        $source | Should Match '_perf\.discoveryLockWaitUs\.fetch_add'

        $source | Should Not Match '\+\+_perf\.discoveryCallbackCount'
        $source | Should Not Match '_perf\.discoveryCallbackCount\+\+'
        $source | Should Not Match '_perf\.discoveryOpenUs\s*\+='
        $source | Should Not Match '_perf\.discoveryCallbackUs\s*\+='
        $source | Should Not Match '_perf\.discoveryLockWaitUs\s*\+='
    }

    It 'closes the discovery scope of every Local mutation entry point exactly once' {
        $source = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'

        # One governed provider call is one discovery scope. A single-root entry point reports and
        # closes its own root; a bulk entry point aggregates its roots and closes the call once.
        # Each Copy or Delete adapter delegates to the same owner for its operation.
        # Check both the forwarding arguments and the single closing scope.
        $closureByEntryPoint = @{
            'CopyItems'   = 'ReportCallDiscoveryClosed'
            'MoveItems'   = 'ReportCallDiscoveryClosed'
            'DeleteItems' = 'ReportDeleteDiscoveryClosed'
        }

        $deleteImpl = [regex]::Match($source, 'HRESULT\s+FileSystem::DeleteItemImpl\([\s\S]*?\n\}\r?\n')
        $deleteImpl.Success | Should Be $true
        $deleteImpl.Value | Should Match 'context\.deleteDiscovery\s*=\s*&discovery'
        $deleteImpl.Value | Should Match 'scope_exit\([\s\S]*?ReportDeleteDiscoveryClosed\(context,\s*discovery\)'
        [regex]::Matches($deleteImpl.Value, 'ReportDeleteDiscoveryClosed\(').Count | Should Be 1
        $deleteRoutes = @{
            'DeleteItem' = 'flags,\s*options,\s*callback,\s*cookie,\s*nullptr'
            'RecycleIfSourceUnchanged' = 'FILESYSTEM_FLAG_USE_RECYCLE_BIN,\s*options,\s*callback,\s*cookie,\s*&expectation'
        }
        foreach ($entryPoint in $deleteRoutes.Keys) {
            $adapter = [regex]::Match($source, 'HRESULT STDMETHODCALLTYPE\s+FileSystem::' + $entryPoint + '\([\s\S]*?\n\}\r?\n')
            $adapter.Success | Should Be $true
            $adapter.Value | Should Match ('return\s+DeleteItemImpl\(path,\s*' + $deleteRoutes[$entryPoint] + '\);')
            [regex]::Matches($adapter.Value, 'DeleteItemImpl\(').Count | Should Be 1
            $adapter.Value | Should Not Match 'ReportDeleteDiscoveryClosed|ReportTopLevelDiscovery|scope_exit'
        }

        $consentCopy = [regex]::Match($source, 'HRESULT STDMETHODCALLTYPE\s+FileSystem::CopyItemWithMetadataConsent\([\s\S]*?\n\}\r?\n')
        $consentCopy.Success | Should Be $true
        $consentCopy.Value | Should Match 'return\s+CopyItemImpl\(sourcePath,\s*destinationPath,\s*flags,\s*options,\s*callback,\s*cookie,\s*budget,\s*consent\);'
        $legacyCopy = [regex]::Match($source, 'HRESULT STDMETHODCALLTYPE\s+FileSystem::CopyItem\([\s\S]*?\n\}\r?\n')
        $budgetCopy = [regex]::Match($source, 'HRESULT STDMETHODCALLTYPE\s+FileSystem::CopyItemWithTaskBudget\([\s\S]*?\n\}\r?\n')
        $copyImpl = [regex]::Match($source, 'HRESULT\s+FileSystem::CopyItemImpl\([\s\S]*?\n\}\r?\n')
        foreach ($body in @($legacyCopy, $budgetCopy, $copyImpl)) { $body.Success | Should Be $true }
        $legacyRoute = 'return\s+CopyItemImpl\(sourcePath,\s*destinationPath,\s*flags,\s*options,\s*callback,\s*cookie,\s*nullptr\);'
        $budgetRoute = 'return\s+CopyItemImpl\(sourcePath,\s*destinationPath,\s*flags,\s*options,\s*callback,\s*cookie,\s*budget\);'
        $legacyCopy.Value | Should Match $legacyRoute
        $budgetCopy.Value | Should Match $budgetRoute
        ($legacyCopy.Value -replace 'CopyItemImpl\(', 'OtherImpl(') | Should Not Match $legacyRoute
        ($budgetCopy.Value -replace ',\s*budget\);', ', nullptr);') | Should Not Match $budgetRoute
        foreach ($body in @($legacyCopy.Value, $budgetCopy.Value, $consentCopy.Value)) {
            [regex]::Matches($body, 'CopyItemImpl\(').Count | Should Be 1
            $body | Should Not Match 'ReportRawDiscoveryProgress|ReportTopLevelDiscovery|scope_exit'
        }
        $copyImpl.Value | Should Match 'SingleDiscoveryState\s+discovery'
        $copyImpl.Value | Should Match 'context\.singleDiscovery\s*=\s*&discovery'
        $copyImpl.Value | Should Match 'scope_exit\([\s\S]*?ReportRawDiscoveryProgress\(context,\s*0u,\s*0u,\s*0u,\s*0u,\s*true\)'
        $copyImpl.Value | Should Match 'ReportTopLevelDiscovery'
        $copyImpl.Value | Should Match 'recursiveDiscoveryOwner[\s\S]*?discovery\.closeAttempted[\s\S]*?break'
        # Native workers must settle their deferred children before the folder's only mutation receipt.
        [regex]::Matches($copyImpl.Value, 'FinishDeferredCopyFiles\s*\(').Count | Should Be 1
        $copyImpl.Value | Should Match 'FinishDeferredCopyFiles\s*\([\s\S]*?SnapshotTrackedItemMutation\s*\([\s\S]*?ReportItemCompleted\s*\('
        $copyImpl.Value | Should Match 'anyDeferred\.load\([^)]*\)\s*\|\|\s*SUCCEEDED\(itemHr\)\)\s*\{?\s*break'
        # Both Move entry points share one discovery owner. Only the guarded entry point requires a source binding.
        $moveRoutes = @{ 'MoveItem' = 'nullptr'; 'MoveItemWithExpectedSource' = 'expectedSource' }
        foreach ($entryPoint in $moveRoutes.Keys) {
            $pattern = 'HRESULT STDMETHODCALLTYPE\s+FileSystem::' + $entryPoint + '\([\s\S]*?\n\}\r?\n'
            $adapter = [regex]::Match($source, $pattern)
            $adapter.Success | Should Be $true
            $adapter.Value | Should Match ('return\s+MoveItemImpl\(sourcePath,\s*destinationPath,\s*flags,\s*options,\s*callback,\s*cookie,\s*' + $moveRoutes[$entryPoint] + '\);')
            [regex]::Matches($adapter.Value, 'MoveItemImpl\(').Count | Should Be 1
            $adapter.Value | Should Not Match 'ReportRawDiscoveryProgress|ReportTopLevelDiscovery|scope_exit'
            if ($entryPoint -eq 'MoveItemWithExpectedSource') {
                $adapter.Value | Should Match 'if\s*\(!\s*expectedSource\)\s*\{?\s*return E_POINTER;'
            }
        }
        $moveBody = [regex]::Match($source, 'HRESULT\s+FileSystem::MoveItemImpl\([\s\S]*?\n\}\r?\n')
        $moveBody.Success | Should Be $true
        $moveBody.Value | Should Match 'context\.expectedMoveSource\s*=\s*expectedSource'
        $moveBody.Value | Should Match 'ReportTopLevelDiscovery'
        $moveBody.Value | Should Match 'SingleDiscoveryState\s+discovery'
        $moveBody.Value | Should Match 'context\.singleDiscovery\s*=\s*&discovery'
        $moveBody.Value | Should Match 'scope_exit\([\s\S]*?ReportRawDiscoveryProgress\(context,\s*0u,\s*0u,\s*0u,\s*0u,\s*true\)'

        foreach ($entryPoint in $closureByEntryPoint.Keys) {
            # The return type and the qualified name are sometimes split across lines.
            $pattern = 'HRESULT STDMETHODCALLTYPE\s+FileSystem::' + $entryPoint + '\([\s\S]*?\n\}\r?\n'
            $match = [regex]::Match($source, $pattern)
            $match.Success | Should Be $true
            $match.Value | Should Match $closureByEntryPoint[$entryPoint]
        }

        # The aggregate exists so several roots cannot each declare the call's totals final, and its
        # report is emitted under the same lock that advances it: computing a total under the lock
        # and emitting it afterwards lets concurrent roots deliver totals out of order.
        $source | Should Match 'struct\s+CallDiscoveryAggregator\s+final'
        $source | Should Match 'struct\s+RootDiscoveryTranslation\s+final'
        $aggregateMatch = [regex]::Match($source, 'CallDiscoveryAggregator&\s+aggregate\s*=\s*\*translation->aggregator;[\s\S]*?\n\}\r?\n')
        $aggregateMatch.Success | Should Be $true
        $aggregateMatch.Value | Should Match 'std::scoped_lock\s+lock\(aggregate\.mutex\)[\s\S]*ReportRawDiscoveryProgress'

        # Two deliberate silences, recorded so neither is mistaken for the defect above.
        $source | Should Match 'The recursive copy walker owns the root and descendant cumulative totals'
    }

    It 'gives every provider mutation entry point on a direct route one discovery scope' {
        # One governed provider call is one discovery scope (Plugins_VirtualFileSystem.md). A provider
        # that mutates on a route the host calls directly, and never reports discovery, leaves the
        # caller's card indeterminate for the whole transfer while the host hides the silence: it
        # clamps a regressing cumulative value to a zero delta and counts late discovery without
        # rejecting it. So the contract is enforced here, at the source: every mutation entry point
        # carries the governed call's one scope, or delegates to a helper that does, and every
        # provider reports through the shared Common::FileOperations::DiscoveryScope rather than a
        # hand-rolled FileSystemReportDiscoveryProgress. The Local provider keeps its own aggregator
        # by design and is guarded by the test above.
        $providerDirectories = Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Plugins') -Directory |
            Where-Object { $_.Name -like 'FileSystem*' } |
            ForEach-Object { $_.Name }

        # Every mutation entry point of these providers is ERROR_NOT_SUPPORTED and the profile
        # advertises neither Copy, Move nor Delete, so there is no governed call to describe.
        $exempt = @('FileSystem7z')

        # Per entry point: what its body must contain, either the scope itself or the call into the
        # helper that carries it. A helper named here is checked for the scope in turn.
        $scope = 'Common::FileOperations::DiscoveryScope\s+discovery'
        $providers = @(
            @{
                Directory = 'FileSystem'
                Guarded   = 'closes the discovery scope of every Local mutation entry point exactly once'
            }
            @{
                Directory   = 'FileSystemCurl'
                Source      = 'Plugins\FileSystemCurl\FileSystemCurl.CopyMove.cpp'
                Class       = 'FileSystemCurl'
                EntryPoints = @{
                    'CopyItem'    = 'FileOperationProgress\s+progress\{\}'
                    'MoveItem'    = 'FileOperationProgress\s+progress\{\}'
                    'DeleteItem'  = 'FileOperationProgress\s+progress\{\}'
                    'CopyItems'   = 'FileOperationProgress\s+progress\{\}'
                    'MoveItems'   = 'FileOperationProgress\s+progress\{\}'
                    'DeleteItems' = 'FileOperationProgress\s+progress\{\}'
                }
                Helpers     = @{
                    # The progress object is one per governed call, so the scope lives on it.
                    'Plugins\FileSystemCurl\FileSystemCurl.Internal.h' = 'std::optional<Common::FileOperations::DiscoveryScope>\s+discovery'
                }
            }
            @{
                Directory   = 'FileSystemDummy'
                Source      = 'Plugins\FileSystemDummy\FileSystemDummy.cpp'
                Class       = 'FileSystemDummy'
                EntryPoints = @{
                    'CopyItem'    = 'InitializeOperationContext\('
                    'MoveItem'    = 'InitializeOperationContext\('
                    'DeleteItem'  = 'InitializeOperationContext\('
                    'CopyItems'   = 'InitializeOperationContext\('
                    'MoveItems'   = 'InitializeOperationContext\('
                    'DeleteItems' = 'InitializeOperationContext\('
                }
                Helpers     = @{
                    'Plugins\FileSystemDummy\FileSystemDummy.cpp' = 'context\.discovery\.emplace\(context\.options\)'
                }
            }
            @{
                Directory   = 'FileSystemS3'
                Source      = 'Plugins\FileSystemS3\FileSystemS3.Directory.cpp'
                Class       = 'FileSystemS3'
                EntryPoints = @{
                    'CopyItem'    = $scope
                    'MoveItem'    = $scope
                    'DeleteItem'  = 'DeleteItemWithPinnedIdentity\('
                    'CopyItems'   = $scope
                    'MoveItems'   = $scope
                    'DeleteItems' = $scope
                }
                Helpers     = @{
                    'Plugins\FileSystemS3\FileSystemS3.Directory.cpp' = 'HRESULT\s+FileSystemS3::DeleteItemWithPinnedIdentity\([\s\S]*?' + $scope
                }
            }
            @{
                Directory   = 'FileSystemGoogleDrive'
                Source      = 'Plugins\FileSystemGoogleDrive\FileSystemGoogleDrive.cpp'
                Class       = 'FileSystemGoogleDrive'
                EntryPoints = @{
                    'CopyItem'    = $scope
                    'MoveItem'    = $scope
                    'DeleteItem'  = $scope
                    'CopyItems'   = $scope
                    'MoveItems'   = $scope
                    'DeleteItems' = $scope
                }
                Helpers     = @{}
            }
            @{
                Directory   = 'FileSystemMicrosoftDrive'
                Source      = 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.cpp'
                Class       = 'FileSystemMicrosoftDrive'
                EntryPoints = @{
                    # No same-provider Copy: the profile never advertises it and the entry points refuse.
                    'CopyItem'    = 'return HRESULT_FROM_WIN32\(ERROR_NOT_SUPPORTED\);'
                    'MoveItem'    = $scope
                    'DeleteItem'  = $scope
                    'MoveItems'   = $scope
                    'DeleteItems' = $scope
                }
                Helpers     = @{}
            }
            @{
                Directory   = 'FileSystemMtp'
                Source      = 'Plugins\FileSystemMtp\FileSystemMtp.Core.cpp'
                Class       = 'FileSystemMtp'
                EntryPoints = @{
                    'CopyItem'    = $scope
                    'MoveItem'    = $scope
                    'DeleteItem'  = $scope
                    'CopyItems'   = 'CopyOrMoveItems\('
                    'MoveItems'   = 'CopyOrMoveItems\('
                    'DeleteItems' = $scope
                }
                Helpers     = @{
                    'Plugins\FileSystemMtp\FileSystemMtp.Core.cpp' = 'HRESULT\s+FileSystemMtp::CopyOrMoveItems\([\s\S]*?' + $scope
                }
            }
        )

        # A provider directory that is neither described nor exempt is the gap this guard exists for.
        $described = @($providers | ForEach-Object { $_.Directory }) + $exempt
        foreach ($directory in $providerDirectories) {
            ($described -contains $directory) | Should Be $true
        }

        foreach ($provider in $providers) {
            if ($provider.ContainsKey('Guarded')) {
                continue
            }
            $source = Get-RSText -Path $provider.Source
            foreach ($entryPoint in $provider.EntryPoints.Keys) {
                # The return type and the qualified name are sometimes split across lines.
                $pattern = 'HRESULT STDMETHODCALLTYPE\s+' + $provider.Class + '::' + $entryPoint + '\([\s\S]*?\n\}\r?\n'
                $match = [regex]::Match($source, $pattern)
                $match.Success | Should Be $true
                $match.Value | Should Match $provider.EntryPoints[$entryPoint]
            }
            foreach ($helperPath in $provider.Helpers.Keys) {
                (Get-RSText -Path $helperPath) | Should Match $provider.Helpers[$helperPath]
            }
        }

        # Reuse is mandatory: no provider assembles a discovery report by hand.
        foreach ($provider in $providers) {
            if ($provider.ContainsKey('Guarded')) {
                continue
            }
            $providerSources = Get-ChildItem -LiteralPath (Join-Path $repoRoot (Join-Path 'Plugins' $provider.Directory)) -File |
                Where-Object { $_.Extension -in @('.cpp', '.h') -and $_.Name -notmatch 'SelfTest' }
            foreach ($file in $providerSources) {
                $text = Get-RSText -Path (Join-Path 'Plugins' (Join-Path $provider.Directory $file.Name))
                $text | Should Not Match '->FileSystemReportDiscoveryProgress\('
            }
        }
        (Get-RSText -Path 'Common\FileSystemDiscoveryScope.h') | Should Match '_control->FileSystemReportDiscoveryProgress\('
    }

    It 'keeps FileSystem dynamic scheduler cleanup explicit and recursive-copy queueing unbounded' {
        $source = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'

        $source | Should Not Match 'maxQueuedItems'
        $source | Should Not Match 'queue\.items\.size\(\)\s*<'
        $source | Should Not Match 'queue\.cv\.wait\(lock'

        $schedulerMatch = [regex]::Match($source, 'class\s+SharedFileOpsJobScheduler\s+final[\s\S]*?\n\};\s*\n\s*SharedFileOpsJobScheduler&')
        $schedulerMatch.Success | Should Be $true
        $scheduler = $schedulerMatch.Value

        $hasSchedulableMatch = [regex]::Match($scheduler, '\[\[nodiscard\]\]\s+bool\s+hasSchedulableWorkLocked\(\)\s+noexcept\s*\{(?<body>[\s\S]*?)\n\s*\}')
        $hasSchedulableMatch.Success | Should Be $true
        $hasSchedulableMatch.Groups['body'].Value | Should Not Match 'cleanupJobsLocked'

        $scheduler | Should Match 'while\s*\(!\s*job->done\.load[\s\S]*?cleanupJobsLocked\(\);[\s\S]*?_cv\.wait\(lock\);[\s\S]*?cleanupJobsLocked\(\);'
    }

    It 'keeps admitted CopyOnly MOVE on the bridge with source cleanup disabled' {
        $source = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'

        $source | Should Match 'copyOnlyMove\s*=\s*_operation\s*==\s*FILESYSTEM_MOVE[\s\S]{0,220}OperationStrategy::CopyOnly'
        $source | Should Match 'managedMove\s*=\s*_operation\s*==\s*FILESYSTEM_MOVE[\s\S]{0,220}OperationStrategy::Managed'
        # Match the constructor statement, not a formatting-dependent character window. The
        # qualified source and destination tuples precede the single cleanup-permission argument.
        $bridgeCall = [regex]::Match($source, 'CrossFileSystemBridge\s+bridge\((?<arguments>[^;]+)\);')
        $bridgeCall.Success | Should Be $true
        $bridgeCall.Groups['arguments'].Value | Should Match 'reparsePointPolicy,\s*transferPlan->sourceEndpoint,\s*transferPlan->destinationEndpoint,\s*managedMove,\s*transferPlan->options\.verifyAfterCopy,'
        $source | Should Match 'sourceEndpoint\(sourceEndpointIn\),\s*destinationEndpoint\(destinationEndpointIn\),\s*sourceCleanupPermitted\(sourceCleanupPermittedIn\)'
        $source | Should Match 'const\s+bool\s+sameRoot\s*=\s*FileOperations::QualifiedEndpointsReferToSameRoot\(sourceEndpoint,\s*destinationEndpoint\);'
        $source | Should Match 'if\s*\(\s*!\s*sameRoot\s*\)\s*\{\s*const\s+bool\s+distinct\s*=\s*ProbeDistinctNativeConflictVolumes\('
        $source | Should Match 'sourceCleanupPermitted\(sourceCleanupPermittedIn\)'
        # I35 R5.6: the message is one constant shared by the disclosed note and the undisclosed Warning.
        $source | Should Match 'kCopyOnlyMessage\s*=\s*L"Copied; source kept[\s\S]{0,900}L"move\.copyOnly\.sourceKept",\s*kCopyOnlyMessage'
        $source | Should Not Match 'ShouldDeleteMoveSourceAfterBridgeCopy'
    }

    It 'keeps Copy issue handling from converting PermanentDelete into a Recycle opt-out' {
        $provider = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'
        $popup = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.Popup.cpp'
        $state = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'

        $provider | Should Not Match 'context\.useRecycleBin\s*=\s*false'
        $provider | Should Match 'case\s+FileSystemIssueAction::PermanentDelete:\s*\r?\n\s*case\s+FileSystemIssueAction::Cancel:'
        $state | Should Match 'bucket\s*==\s*ConflictBucket::RecycleFailed[\s\S]{0,360}policy\.Add\(ConflictAction::Cancel\)[\s\S]{0,220}policy\.Add\(ConflictAction::PermanentDelete\)'
        $state | Should Match 'defaultAction\s*=\s*ConflictAction::Cancel[\s\S]{0,120}escapeAction\s*=\s*ConflictAction::Cancel'
        $popup | Should Match 'SetDefaultButton\(defaultButton\)'
        $popup | Should Match 'SetCancelButton\(escapeButton\)'
        $popup | Should Match 'const bool recycleEscalation\s*=[\s\S]{0,250}ConflictBucket::RecycleFailed[\s\S]{0,250}ConflictAction::Cancel'
        $popup | Should Match 'if\s*\(recycleEscalation\s*&&\s*defaultButton\s*!=\s*nullptr\)[\s\S]{0,500}SetFocusControl\(defaultButton,\s*false\)'
    }

    It 'keeps FileOperations conflict routing in one arbiter and one engine policy builder' {
        $header = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperationsInternal.h'
        $source = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $popup = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.Popup.cpp'

        $header | Should Match 'struct\s+ConflictArbiter'
        $header | Should Match 'ConflictArbiter\s+_conflictArbiter'
        $header | Should Match 'primaryActions'
        $header | Should Match 'overflowActions'
        $header | Should Match 'defaultAction'
        $header | Should Match 'escapeAction'
        $header | Should Match 'buttonsPublishable'

        ([regex]::Matches($source, '\[\[nodiscard\]\]\s+ConflictActionPolicy\s+BuildConflictActionPolicy')).Count | Should Be 1
        $source | Should Match 'SetConflictPromptLocked\([\s\S]{0,1200}const\s+ConflictActionPolicy&\s+actionPolicy'
        $begin = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\]\s+ConflictPromptBeginResult\s+BeginConflictPrompt\((?<body>.*?)^\}')
        $begin.Success | Should Be $true
        $beginBody = $begin.Groups['body'].Value
        # Contextual rules use current comparison facts through the shared action policy.
        # Scoped answers still require an eligible cache entry and a currently offered action.
        $beginBody | Should Match 'itemComparison\s*=\s*FileOperations::CompareConflictItems\(\s*sourceMetadata\.sizeKnown,\s*sourceMetadata\.sizeBytes,\s*sourceMetadata\.lastWriteTime,\s*destinationMetadata\.sizeKnown,\s*destinationMetadata\.sizeBytes,\s*destinationMetadata\.lastWriteTime\)'
        $beginBody | Should Match 'const\s+auto\s+buildActionPolicy\s*=\s*\[&\]\(bool\s+contextualRulesEligible\)\s+noexcept\s*\{\s*return\s+BuildConflictActionPolicy\([^;]+\bitemComparison,\s*contextualRulesEligible,'
        $beginBody | Should Match 'const\s+ConflictActionPolicy\s+actionPolicy\s*=\s*buildActionPolicy\(decisionScope\.applyToAllEligible\);'
        # A name saved earlier by this task bypasses both contextual grants and the ordinary cache.
        $beginBody | Should Match 'MatchPublishedDestination\(task,\s*promptDestinationPath\)'
        $beginBody | Should Match 'if\s*\(protectEarlierOutput\)\s*\{\s*allowRetry\s*=\s*false;\s*allowDiscardSource\s*=\s*false;\s*promptOptions\.allowDestructiveReplacement\s*=\s*false;\s*decisionScope\.applyToAllEligible\s*=\s*false;'
        # A cap spill can settle only a cached regular-file Skip. A changed comparison
        # or incompatible rule blocks ordinary cache fallback until the conflict is replayed.
        $beginBody | Should Match 'if\s*\(!\s*ignoreCachedDecision\s*&&\s*!\s*protectEarlierOutput\s*&&\s*\(!\s*promptOptions\.cachedSkipOnly\s*\|\|\s*bucket\s*==\s*ConflictBucket::RegularFileExists\)\)\s*\{\s*const\s+auto\s+match\s*=\s*LoadConflictPolicyGrantLocked\(task\._conflictArbiter,\s*bucket,\s*decisionScope,\s*actionPolicy,\s*itemComparison\);'
        # A collected Local Move may recognize an original pinned before any delivery.
        # The exception is for that exact matching-name rule after bounded index overflow.
        $source | Should Match 'collectMove\s*&&\s*occupied\s*&&\s*occupied->providerPath\s*==\s*target\s*&&\s*proof->destination.identity\)[^}]+observedTarget\s*=\s*\*proof->destination.identity;[^}]+proof->admittedMoveDestination\s*=\s*original\.boundObject\s*&&\s*!\s*original\.identity\.objectId\.empty\(\)\s*&&\s*!\s*original\.identity\.pathProfileId\.empty\(\)\s*&&\s*original\.identity\.pathProfileId\s*==\s*observedTarget\.pathProfileId\s*&&\s*original\.identity\.objectId\s*==\s*observedTarget\.objectId;'
        $source | Should Match '\.originalMoveDestination\s*=\s*collision\.admittedMoveDestination\s*&&\s*!\s*changed,'
        $beginBody | Should Match 'originalNamePair\s*=\s*promptOptions\.originalMoveDestination\s*&&\s*!\s*ignoreCachedDecision\s*&&\s*allowDiscardSource\s*&&\s*offeredSourceRemoval\s*&&\s*offeredSourceRemoval->matchingNames\s*&&\s*!\s*aliasRisk\s*&&\s*prior\s*==\s*FileOperations::PriorTaskOutput::Uncertain\s*&&\s*task\._liveOutputIndexOverflowed\.load\(std::memory_order_acquire\)\s*&&\s*selectedAdmission->interlock\s*&&\s*!\s*selectedAdmission->interlock->sharedDestinationNames;'
        $beginBody | Should Match 'repeatNameRule\s*=\s*originalNamePair\s*&&\s*match\.rule\s*==\s*ConflictAction::DiscardSourceMatchingNames;'
        $beginBody | Should Match 'policyGrant\s*=\s*mayRepeatDestructiveCollision\s*\|\|\s*repeatNameRule\s*\|\|\s*!\s*IsDestructiveCollisionChoice\(match\.rule\)\s*\?\s*match\.rule\s*:\s*ConflictAction::None;\s*const\s+bool\s+matchingPolicy\s*=\s*!\s*match\.requiresDecision\s*&&\s*policyGrant\s*!=\s*ConflictAction::None;'
        $beginBody | Should Match 'if\s*\(matchingPolicy\s*&&\s*\(!\s*promptOptions\.cachedSkipOnly\s*\|\|\s*ConflictPolicyItemAction\(policyGrant\)\s*==\s*ConflictAction::Skip\)\)'
        $beginBody | Should Match 'if\s*\(const\s+auto\*\s+cachedDecision\s*=\s*match\.requiresDecision\s*\|\|\s*matchingPolicy\s*\?\s*nullptr\s*:\s*LoadEligibleConflictDecisionFromCacheLocked\(\s*task,\s*perItemCookie,\s*decisionScope,\s*promptDestinationPath\);\s*cachedDecision\s*!=\s*nullptr\s*&&\s*IsCachedActionOffered\(actionPolicy,\s*bucket,\s*cachedDecision->action\)\s*&&\s*\(!\s*promptOptions\.cachedSkipOnly\s*\|\|\s*cachedDecision->action\s*==\s*ConflictAction::Skip\)\s*&&\s*\(mayRepeatDestructiveCollision\s*\|\|\s*!\s*IsDestructiveCollisionChoice\(cachedDecision->action\)\)\)'
        $beginBody | Should Match 'if\s*\(promptOptions\.cachedSkipOnly\)\s*\{\s*lock\.unlock\(\);\s*ClearConflictPrompt\(task\);\s*return\s*\{ConflictAction::None,\s*false,\s*false,\s*bucket,\s*decisionScope\};\s*\}\s*(?://[^\r\n]+\s*)?SetConflictPromptLocked\('
        $grant = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\]\s+MatchedConflictRule\s+LoadConflictPolicyGrantLocked\((?<body>.*?)^\}')
        $grant.Success | Should Be $true
        $grant.Groups['body'].Value | Should Match 'if\s*\(arbiter\.PolicyGeneration\(CollisionPolicy::DiscardSameComparison\)\s*!=\s*0u\s*&&\s*\(!\s*offered\.Contains\(ConflictAction::DiscardSourceSameComparison\)\s*\|\|\s*comparison\s*!=\s*arbiter\.discardSourceComparison\)\)\s*\{\s*(?://[^\r\n]+\s*)?match\.requiresDecision\s*=\s*true;\s*return\s+match;'
        $grant.Groups['body'].Value | Should Match 'if\s*\(generation\s*!=\s*0u\s*&&\s*offered\.Contains\(rule\.action\)\)\s*match\.Add\(rule\.action,\s*generation\);'
        $scopedDecision = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\]\s+const\s+Task::CachedConflictDecision\*\s+LoadEligibleConflictDecisionFromCacheLocked\((?<body>.*?)^\}')
        $scopedDecision.Success | Should Be $true
        $scopedDecision.Groups['body'].Value | Should Match 'if\s*\(!\s*entry\.has_value\(\)\s*\|\|\s*!\s*ConflictCacheEntryMatchesScope\(entry\.value\(\),\s*scope\)\)\s*\{\s*continue;\s*\}\s*if\s*\(IsCachedConflictDecisionEligible\(task,\s*perItemCookie,\s*scope,\s*conflictDestinationPath,\s*entry->action\)\)\s*\{\s*return\s*&entry\.value\(\);'
        $offered = [regex]::Match($source, '(?s)bool\s+IsCachedActionOffered\([^{};]*\)\s+noexcept\s*\{(?<body>[^{}]*)\}')
        $offered.Success | Should Be $true
        $offered.Groups['body'].Value | Should Match 'return\s+policy\.Contains\(action\)\s*\|\|\s*\(bucket\s*==\s*ConflictBucket::DiskFull\s*&&\s*action\s*==\s*ConflictAction::Skip\s*&&\s*policy\.skipAllEligible\s*&&\s*policy\.Contains\(ConflictAction::SkipAll\)\);'
        $beginBody | Should Match 'SetConflictPromptLocked\([^;]+\bsingleRegularFile\s*\?\s*buildActionPolicy\(false\)\s*:\s*actionPolicy,'
        $popup | Should Match 'CopyPublishedConflictPolicy'
        $popup | Should Match 'task\.conflict\.primaryActions'
        $popup | Should Match 'task\.conflict\.overflowActionCount'
        $popup | Should Not Match 'ConflictActionLayout'
        $popup | Should Not Match 'BuildConflictActionPolicy'
        $popup | Should Not Match 'BuildConflictActionLayout'
        $source | Should Not Match 'clearCachedDecision'
        $source | Should Not Match 'const\s+auto\s+setConflictPromptLocked'
        $source | Should Not Match 'const\s+auto\s+waitForConflictDecision'
        $source | Should Not Match 'const\s+auto\s+getCachedDecision'
        $source | Should Not Match 'const\s+auto\s+setCachedDecision'
    }

    It 'keeps same-host overlap choices bounded, relation-scoped, and safely defaulted' {
        $header = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperationsInternal.h'
        $state = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $queue = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Queue.cpp'
        # The conflict action labels shared by the popup and Issues live with the model.
        $actionLabels = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Diagnostics.cpp'
        $selfTest = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases05_06.cpp'

        $header | Should Match 'kMaxSameHostOverlapRelations\s*=\s*64u'
        $header | Should Match 'struct\s+MutationInterlockRelations[\s\S]{0,220}predecessorKeys[\s\S]{0,220}concurrentKeys'
        $header | Should Match 'struct\s+MutationInterlockAdmission[\s\S]{0,180}key\s*=\s*0u[\s\S]{0,180}shared_ptr<const\s+MutationInterlockScopes>\s+scopes'
        $header | Should Match 'RunConcurrently'
        $header | Should Match 'kMaxLivePublishedScopes\s*=\s*256u'
        $liveScope = [regex]::Match($header, '(?ms)^    struct LivePublishedScope final\s*\{.*?^    \};')
        $liveScope.Success | Should Be $true
        $liveScope.Value | Should Match 'std::weak_ptr<const\s+MutationInterlockScopes>\s+scopes'
        $liveScope.Value | Should Match 'size_t\s+scopeIndex[\s\S]{0,80}std::wstring\s+providerPath'
        $liveScope.Value | Should Match 'owner\.key\s*!=\s*admissionKey[\s\S]{0,100}scopeIndex\s*>=\s*owner\.scopes->size\(\)'
        $liveScope.Value | Should Match 'scopes\.owner_before\(owner\.scopes\)\s*\|\|\s*owner\.scopes\.owner_before\(scopes\)'
        $queue | Should Match 'entry\.Resolve\(\*admission\)'
        $queue | Should Match 'published\.Resolve\(\*publisher->admission\)'
        $queue | Should Match 'entry\.scopes\.expired\(\)'
        $header | Should Match '_liveOutputIndexOverflowed'
        $queue | Should Match 'prepared\s*&&\s*other\.admission->key\s*>\s*admission->key\s*&&\s*!\s*newerPeerNameable\(other\)'
        $queue | Should Match 'HasPublishedOverlapPredecessor[\s\S]{0,850}relations\.predecessorKeys[\s\S]{0,420}published\.admission->key\s*==\s*key'
        $queue | Should Match 'candidate\.relations\.Allows\(published\.admission->key\)'
        $queue | Should Match 'HasConcurrentPublisherConsent[\s\S]{0,330}candidate\.relations\.Allows\(publisher\.admission->key\)'
        $queue | Should Match 'ExactMutationPathsOverlap'
        $queue | Should Match '_livePublishedIndexOverflow[\s\S]{0,900}_activeMutationInterlocks'
        $waiter = [regex]::Match($queue, '(?ms)^bool FolderWindow::FileOperationState::WaitForLiveOutputPublisher\([^\r\n]+\) noexcept\s*\{.*?^\}')
        $waiter.Success | Should Be $true
        $waiter.Value | Should Match 'std::ranges::any_of\(\s*_activeMutationInterlocks,\s*\[&\]\(const ActiveMutationInterlock& active\) noexcept\s*\{\s*return active\.taskId\s*==\s*publisherTaskId;\s*\}\s*\)'
        $state | Should Match 'case\s+ConflictBucket::SameHostOverlap:[\s\S]{0,260}defaultAction\s*=\s*ConflictAction::Proceed'
        $state | Should Match 'case\s+ConflictBucket::SameHostLiveOutput:[\s\S]{0,340}defaultAction\s*=\s*ConflictAction::QueueUntilOtherTaskFinishes'
        $state | Should Match 'policy\.Add\(ConflictAction::RunConcurrently\)'
        $state | Should Match 'policy\.Add\(ConflictAction::QueueUntilOtherTaskFinishes\)'
        $state | Should Match 'GuardLiveOutputBeforeInvalidation'
        $state | Should Match 'relations\.concurrentKeys\s*=\s*advice\.admissionKeys'
        $state | Should Match 'relations\.predecessorKeys\s*=\s*advice\.admissionKeys'
        $queue | Should Match 'PublishMutationInterlockDecision[\s\S]{0,1600}for\s*\(auto&\s+registration\s*:\s*_preparedMutationInterlocks\)[\s\S]{0,160}registration\.admission\s*=\s*sealed'
        $queue | Should Match 'for\s*\(auto&\s+registration\s*:\s*_activeMutationInterlocks\)[\s\S]{0,160}registration\.admission\s*=\s*sealed[\s\S]{0,120}task\._selectedAdmission\.store'
        $actionLabels | Should Match 'ConflictAction::RunConcurrently:\s*return\s+LoadStringResource\(nullptr,\s*IDS_FILEOPS_CONSENT_BTN_RUN_CONCURRENT\)'
        $actionLabels | Should Match 'ConflictAction::QueueUntilOtherTaskFinishes:\s*return\s+LoadStringResource\(nullptr,\s*IDS_FILEOPS_CONSENT_BTN_QUEUE_UNTIL_FINISHED\)'
        $selfTest | Should Match 'R4A02_RunConcurrentSameDestinationStaysSafe'
        $selfTest | Should Match 'R4A02_LiveOutputGuardChoices'
        $selfTest | Should Match 'DebugForceLiveOutputIndexOverflowForSelfTest'
        $selfTest | Should Match 'Task::ConflictAction::RunConcurrently'
        $selfTest | Should Match 'state\.r4a02SerializedAdmissionObserved'
        $header | Should Match '!\s*serializedTransfers'
        $queue | Should Match 'candidate\.isTransfer\s*&&\s*published\.admission->isTransfer'
        $queue | Should Match 'DebugForceLiveOutputIndexOverflowForSelfTest[\s\S]{0,900}FileOps\.LiveOutput\.IndexOverflow'
    }

    It 'keeps cached Keep Both selected-root and descendant grants separate with native witnesses' {
        $header = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperationsInternal.h'
        $source = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $phase9 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases07_09.cpp'
        $brokerTests = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.ConflictBroker.cpp'
        $runner = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'

        $eligible = [regex]::Match($source, '(?s)bool\s+IsCachedConflictDecisionEligible\([^;]*?\)\s+noexcept\s*\{(?<body>.*?)(?=\r?\n\[\[nodiscard\]\]\s+bool\s+IsKeepBothActionEligible\()')
        $eligible.Success | Should Be $true
        $eligible.Groups['body'].Value | Should Match 'if\s*\(!\s*scope\.applyToAllEligible\)\s*\{\s*return false;'
        $eligible.Groups['body'].Value | Should Match 'if\s*\(action\s*!=\s*ConflictAction::KeepBoth\)\s*\{\s*return true;'
        $eligible.Groups['body'].Value | Should Match 'task\._executionMode\s*==\s*FolderWindow::FileOperationState::ExecutionMode::PerItem\s*&&'
        $eligible.Groups['body'].Value | Should Match 'perItemCookie\s*!=\s*nullptr\s*&&\s*scope\.keepBothContext\s*!=\s*FileOperations::ConflictRepeatContext::None\s*&&\s*!\s*conflictDestinationPath\.empty\(\)'
        $header | Should Match 'enum class ConflictRepeatContext[^{}]*\{\s*None,\s*SelectedRoot,\s*Descendant,'
        $header | Should Match 'ConflictRepeatContext\s+keepBothContext\s*=\s*ConflictRepeatContext::None'
        $source | Should Match 'decisionScope\.keepBothContext\s*=\s*!\s*perItemCookie->operationDestinationPath\.empty\(\)\s*&&\s*NavigationLocation::EqualsNoCase\(promptDestinationPath,\s*perItemCookie->operationDestinationPath\)\s*\?\s*FileOperations::ConflictRepeatContext::SelectedRoot\s*:\s*FileOperations::ConflictRepeatContext::Descendant;'
        $scopeMatch = [regex]::Match($source, '(?s)bool\s+ConflictCacheEntryMatchesScope\([^{};]*\)\s+noexcept\s*\{(?<body>[^{}]*)\}')
        $scopeMatch.Success | Should Be $true
        $scopeMatch.Groups['body'].Value | Should Match 'return\s+ConflictScopesHaveSameRepeatKey\(entry\.scope,\s*scope,\s*entry\.action\)\s*&&\s*\(entry\.action\s*!=\s*ConflictAction::KeepBoth\s*\|\|\s*entry\.scope\.keepBothContext\s*==\s*scope\.keepBothContext\);'
        $lookup = [regex]::Match($source, '(?ms)^\[\[nodiscard\]\]\s+const\s+Task::CachedConflictDecision\*\s+LoadEligibleConflictDecisionFromCacheLocked\([^;]*?\)\s+noexcept\s*\{(?<body>.*?)^\}')
        $lookup.Success | Should Be $true
        $lookup.Groups['body'].Value | Should Match 'if\s*\(!\s*entry\.has_value\(\)\s*\|\|\s*!\s*ConflictCacheEntryMatchesScope\(entry\.value\(\),\s*scope\)\)\s*\{\s*continue;\s*\}'
        $lookup.Groups['body'].Value | Should Match 'if\s*\(IsCachedConflictDecisionEligible\(task,\s*perItemCookie,\s*scope,\s*conflictDestinationPath,\s*entry->action\)\)\s*\{\s*return\s*&entry\.value\(\);'
        $source | Should Not Match '(?<!Eligible)LoadConflictDecisionFromCache'
        # Definition, the prompt lookup, and the Q2 Recycle-grant probe that skips the folder size walk.
        ([regex]::Matches($source, 'LoadEligibleConflictDecisionFromCacheLocked\(')).Count | Should Be 3
        $source | Should Match 'HasCachedRecycleEscalationGrant[\s\S]{0,900}LoadEligibleConflictDecisionFromCacheLocked\(task,\s*perItemCookie,\s*scope'
        ([regex]::Matches($source, 'LoadEligibleConflictDecisionFromCache\(')).Count | Should Be 0
        $header | Should Not Match 'keepBothConflictDestinationPath'

        $phase9 | Should Match 'Phase9_ConflictPrompt_KeepBothNestedCacheEligibility'
        $phase9 | Should Match 'FILESYSTEM_COPY,\s*1u[\s\S]{0,260}FILESYSTEM_COPY,\s*2u[\s\S]{0,260}FILESYSTEM_MOVE,\s*1u[\s\S]{0,260}FILESYSTEM_MOVE,\s*2u'
        $phase9 | Should Match 'PromptHasAction\(prompt\.value\(\),\s*Task::ConflictAction::KeepBoth\)[\s\S]{0,180}Task::ConflictAction::Skip'
        $phase9 | Should Match 'retriedTreeAttributes\s*!=\s*INVALID_FILE_ATTRIBUTES'
        # Source guards preserve both runtime witnesses: a selected-root grant cannot cross
        # into a descendant, while matching descendants in different parents reuse one choice.
        $nested = [regex]::Match($brokerTests, '(?ms)bool\s+RunFileOpsKeepBothNestedRepeatChecks\([^;]*?\)\s+noexcept\s*\{(?<body>.*?)^\}')
        $nested.Success | Should Be $true
        $nested.Groups['body'].Value | Should Match 'ConflictRepeatContext::Descendant'
        $nested.Groups['body'].Value | Should Match 'ToggleConflictApplyToAllChecked\(prompt->generation\);\s*if\s*\(!\s*task->SubmitConflictDecision\(prompt->generation,\s*Task::ConflictAction::KeepBoth,\s*std::nullopt\)\)'
        $nested.Groups['body'].Value | Should Match 'prompts\s*!=\s*1u'
        $nested.Groups['body'].Value | Should Match "constexpr size_t fileCount\s*=\s*1'000u;"
        $nested.Groups['body'].Value | Should Match 'cachedApplications\s*\+=\s*entry\.acceptedDecision->appliedCount'
        $nested.Groups['body'].Value | Should Match 'cachedApplications\s*!=\s*2u'
        $nested.Groups['body'].Value | Should Match 'FilesEqualBytes\(source\s*/\s*ordinaryFile,\s*destination\s*/\s*L"tree"\s*/\s*ordinaryFile\)'
        $nested.Groups['body'].Value | Should Match 'FilesEqualBytes\(source\s*/\s*parents\[index\][^;]*leaf \(2\)\.bin'
        $nested.Groups['body'].Value | Should Match 'FilesEqualBytes\(root\s*/\s*std::format\(L"original-\{\}\.bin",\s*index\),\s*destination'
        $runner | Should Match 'RunFileOpsKeepBothNestedRepeatChecks\(state\)'
    }

    It 'keeps Riptide low-risk hardening invariants wired' {
        $fileOps = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'
        $runtime = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Runtime.cpp'
        $bridge = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $queue = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Queue.cpp'
        $storage = Get-RSText -Path 'Plugins\FileSystem\FileSystem.cpp'
        $popup = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.Popup.cpp'
        $microsoftDrive = Get-RSText -Path 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.cpp'
        $s3 = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.Directory.cpp'
        $findFiles = Get-RSText -Path 'RedSalamander\FindFilesWindow.cpp'
        $folderWindowHeader = Get-RSText -Path 'RedSalamander\FolderWindow.h'
        $folderWindow = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.cpp'

        $fileOps | Should Not Match 'IsDirectoryEmpty'
        $bridge | Should Match 'PrepareMutationInterlockScopes\(\)'
        $bridge | Should Match 'FILESYSTEM_BIND_NO_FOLLOW\s*\|\s*FILESYSTEM_BIND_READ_METADATA'
        $bridge | Should Match 'TryGetFileSystemParentPath\(endpoint\.pathIdentity\.value\(\)'
        $queue | Should Match 'SameInterlockIdentity\(needle\.root->retained\.authority\.identity,\s*current->retained\.authority\.identity\)'
        $queue | Should Match 'MutationScopesOverlap\(leftScope,\s*rightScope\)'
        $runtime | Should Match 'waitForOthers\s*=\s*!\s*inlineRename\s*&&\s*options\.executionMode\s*==\s*FileOperations::ExecutionMode::Queue'
        $bridge | Should Match 'replacementFlags\s*=\s*static_cast<uint32_t>\(FILESYSTEM_FLAG_ALLOW_OVERWRITE\)\s*\|\s*static_cast<uint32_t>\(FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY\)'
        $bridge | Should Match 'creationBits\s*=\s*static_cast<uint32_t>\(taskFlags\)\s*&\s*~replacementFlags;\s*uint32_t\s+effectiveBits\s*=\s*creationBits;\s*if\s*\(overwriteGranted\s*\|\|\s*replaceReadOnlyGranted\)'
        $bridge | Should Match 'route\.fallbackSiblingFlags\s*=\s*static_cast<FileSystemFlags>\(creationBits\)'
        $bridge | Should Match 'useAtomicFinalWriter\s*=\s*writerRoute\.useAtomicFinalWriter[\s\S]{0,1900}const\s+FileSystemFlags\s+writerFlags\s*=\s*useAtomicFinalWriter\s*\?\s*writerRoute\.effectiveFinalFlags\s*:\s*writerRoute\.fallbackSiblingFlags'
        $bridge | Should Not Match 'fallbackSiblingFlags\s*=\s*static_cast<FileSystemFlags>\([\s\S]{0,220}\|\s*static_cast<uint32_t>\(FILESYSTEM_FLAG_ALLOW_OVERWRITE\)'
        $storage | Should Match 'else\s+if\s*\(\s*busTypeKnown\s*&&\s*busType\s*==\s*BusTypeNvme\s*\)'
        $popup | Should Match 'if\s*\(\s*weightCount\s*<\s*weights\.size\(\)\s*\)\s*\{[\s\S]{0,160}\+\+weightCount;'
        $popup | Should Not Match '\}\s*\+\+weightCount;\s*\}'

        $microsoftDrive | Should Match 'using\s+CancelProbe\s*=\s*std::function<HRESULT\(\)>'
        $microsoftDrive | Should Match 'MergeMoveFolderIntoExisting[\s\S]{0,800}const\s+CancelProbe&\s+checkCancel'
        $microsoftDrive | Should Match 'MoveOrRenameItem[\s\S]{0,800}const\s+CancelProbe&\s+checkCancel'
        $microsoftDrive | Should Match 'const\s+CancelProbe\s+checkCancel'
        $microsoftDrive | Should Match 'MoveOrRenameItem[\s\S]{0,900}checkCancel'

        $s3 | Should Match 'kMaxS3PerObjectConflictRetries'
        $s3 | Should Match 'unsigned\s+int\s+retryCount\s*=\s*0'
        $s3 | Should Match 'case\s+FileSystemIssueAction::Retry:[\s\S]{0,520}checkCancel[\s\S]{0,520}retryCount'

        $findFiles | Should Match 'uint64_t\s+taskId\s*=\s*0'
        $findFiles | Should Match 'uint64_t\s+createdTickMs\s*=\s*0'
        $findFiles | Should Match 'ReapExpiredPendingResultRemovals'
        $findFiles | Should Match 'PendingResultRemoval\{\.taskId\s*='
        $folderWindowHeader | Should Match 'std::weak_ptr<void>\s+lifetimeGuard'
        $folderWindowHeader | Should Match 'bool\s+hasLifetimeGuard\s*=\s*false'
        $folderWindow | Should Match 'hasLifetimeGuard\s*&&\s*subscription\.lifetimeGuard\.expired\(\)'
    }

    It 'keeps Floodgate data-safety invariants wired' {
        $bridge = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $bridgeQueue = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Queue.cpp'
        $fileSystemContract = Get-RSText -Path 'Common\PlugInterfaces\FileSystem.h'
        $sevenZip = Get-RSText -Path 'Plugins\FileSystem7z\FileSystem7z.cpp'
        $fileOpsSelfTest = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'
        $fairstreamSelfTest = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Fairstream.cpp'
        $s3 = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.Directory.cpp'
        $s3Factory = Get-RSText -Path 'Plugins\FileSystemS3\Factory.cpp'
        $s3Io = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.IO.cpp'
        $s3Api = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.S3.cpp'
        $pluginContractTests = Get-RSText -Path 'Tests\PluginContractTests\PluginContract.Tests.Runner.cpp'
        $dummy = Get-RSText -Path 'Plugins\FileSystemDummy\FileSystemDummy.cpp'
        $curl = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.CopyMove.cpp'
        $curlWriter = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.DirectoryOps.cpp'
        $microsoftDrive = Get-RSText -Path 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.cpp'
        $directoryOps = Get-RSText -Path 'Plugins\FileSystem\FileSystem.DirectoryOps.cpp'
        $watch = Get-RSText -Path 'Plugins\FileSystem\FileSystem.Watch.cpp'
        $fileOpsDiagnostics = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Diagnostics.cpp'
        $issuesPane = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.IssuesPane.cpp'
        $issuesProjection = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.IssuesProjection.cpp'
        $localIndex = Get-RSText -Path 'Common\LocalSearchIndexCore.cpp'
        $folderView = Get-RSText -Path 'RedSalamander\FolderView.cpp'
        $folderViewEnumeration = Get-RSText -Path 'RedSalamander\FolderView.Enumeration.cpp'
        $fileOpsQueue = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Queue.cpp'
        $fileOpsRuntime = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Runtime.cpp'
        $fileOpsInternal = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperationsInternal.h'
        $folderViewInteraction = Get-RSText -Path 'RedSalamander\FolderView.Interaction.cpp'
        $navigationCommands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Navigation.cpp'
        $mainWindow = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'

        $s3 | Should Match 'FindAncestorObjectConflict'
        $s3 | Should Match 'plannedDestinationKeys'
        $s3 | Should Match 'planned sibling'
        $s3 | Should Match 'plannedDestinationKeys\.contains\(destinationStates\[i\]\.ancestorKey\)'
        $s3 | Should Match 'destinationStates\[i\]\.ancestorConflict\s*&&\s*!\s*destinationStates\[i\]\.ancestorKey\.empty\(\)\s*&&[\s\S]{0,160}plannedDestinationKeys\.contains\(destinationStates\[i\]\.ancestorKey\)[\s\S]{0,120}objectSkipped\s*=\s*true'
        $s3 | Should Match 'destinationStates\[i\]\.ancestorConflict[\s\S]{0,220}plannedDestinationKeys\.contains\(destinationStates\[i\]\.ancestorKey\)'
        $s3 | Should Match 'const\s+HRESULT\s+result\s*=\s*hadSkipped\s*\?\s*HRESULT_FROM_WIN32\(ERROR_PARTIAL_COPY\)\s*:\s*S_OK[\s\S]{0,2800}return\s+result'
        $s3 | Should Match 'RunDebugPlannedDestinationAncestorCollisionSelfTest'
        $s3 | Should Match 'src/a/b'
        $s3 | Should Match 'bool\s+requiresFailClosedDestinationPreflight\s*=\s*!\s*allowOverwrite\s*&&\s*!\s*reportIssue'
        $s3 | Should Match 'if\s*\(requiresFailClosedDestinationPreflight\)[\s\S]{0,700}RefreshDestinationState[\s\S]{0,700}ERROR_ALREADY_EXISTS'
        $s3 | Should Match 'while\s*\(true\)[\s\S]{0,260}RefreshDestinationState'
        $s3 | Should Match 'RunDirectoryTransferProbeContractSelfTest'
        $s3 | Should Match 'candidate\.metrics\.refreshCount\s*==\s*kObjectCount\s*&&\s*candidate\.metrics\.probeCount\s*==\s*kObjectCount\s*\*\s*2u'
        $s3 | Should Match 'metrics\.refreshCount\s*==\s*2u\s*&&\s*metrics\.probeCount\s*==\s*4u[\s\S]{0,180}interactive Retry'
        $s3 | Should Match 'kExpectedRefreshes\s*=\s*3u;\s*constexpr uint64_t kExpectedProbes\s*=\s*3u\s*\+\s*4u\s*\+\s*4u\s*\+\s*2u;'
        $s3 | Should Match 'metrics\.refreshCount\s*==\s*kExpectedRefreshes\s*&&\s*metrics\.probeCount\s*==\s*kExpectedProbes'
        $s3 | Should Match 'CheckCurrentKeyDeleteWitness\(fs, destination\.bucketCtx, destination\.bucket, blocker\)[\s\S]{0,180}\+\+destinationProbeMetrics\.probeCount'
        $s3 | Should Match 'FileOps\.S3\.DirectoryTransfer\.DestinationProbeCount'
        $s3 | Should Match 'FileOps\.S3\.DirectoryTransfer\.DestinationProbeUs'
        $s3 | Should Match 'FileOps\.S3\.DirectoryTransfer\.DestinationRefreshCount'
        $s3 | Should Match 'FileOps\.S3\.DirectoryTransfer\.PublicationRequestCount'
        $s3 | Should Match 'FileOps\.S3\.DirectoryTransfer\.PublicationUs'
        $s3 | Should Match 'FileOps\.S3\.DirectoryTransfer\.RelayFallbackCount'
        $s3 | Should Match 'FileOps\.S3\.DirectoryTransfer\.PublicationConflictCount'
        foreach ($move in @('false', 'true')) {
            foreach ($flags in @('FILESYSTEM_FLAG_NONE', 'FILESYSTEM_FLAG_ALLOW_OVERWRITE')) {
                $s3 | Should Match ([regex]::Escape("std::pair{$move, $flags}"))
            }
        }
        $s3 | Should Match 'a destination first observed absent should preserve a racing object and the source'
        $s3 | Should Match 'const bool destinationMustNotExist\s*=\s*!\s*observedDestination\.exists'
        $s3 | Should Match 'ReplacementRace::SameEtagBeforeWitness, ReplacementRace::DifferentEtagAfterWitness'
        $s3 | Should Match 'Move must keep the successor, source and recovery backup'
        ([regex]::Matches($s3Api, 'req\.SetIfMatch\(ToAwsString\(replacement->etag\)\)')).Count | Should Be 3
        ([regex]::Matches($s3Api, 'replacement->revalidate\(\)')).Count | Should Be 3
        $s3 | Should Match 'explicitly rejects conditional relay publication'
        $s3 | Should Match 'late conditional conflict should re-enter the normal decision path and honor Skip'
        $s3 | Should Match 'late conditional conflict should ask about the racing object and honor Overwrite, including with overwrite pre-authorized'
        $s3 | Should Match 'Publication\.Candidate'
        $s3 | Should Match 'conditional publication candidate; fixed 3-ms publication latency'
        $s3Factory | Should Match 'RedSalamanderS3DirectoryTransferProbeSelfTests'
        $pluginContractTests | Should Match 'RedSalamanderS3DirectoryTransferProbeSelfTests'
        ([regex]::Matches($s3Api, 'req\.SetIfNoneMatch\("\*"\)')).Count | Should Be 4
        # All four conditional publishers must distinguish a lost reply from a real conflict.
        ([regex]::Matches($s3Api, 'HresultFromConditionalWriteError\(err, destinationMustNotExist\)')).Count | Should Be 4
        $s3Api | Should Match 'HresultFromConditionalWriteError\([\s\S]{0,950}ERROR_IO_INCOMPLETE[\s\S]{0,120}HresultFromS3ConditionalPublicationError\(error, destinationMustNotExist\)'
        ([regex]::Matches($s3Api, 'if \(conditional\)\s+return publish\(GetS3PublicationClient\(')).Count | Should Be 3
        $s3Api | Should Match 'GetS3Client\(fs, session\.ctx, conditional \? S3RequestRetries::Disabled'
        $wire = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.Tests.FakeS3.cpp'
        $wire | Should Match 'CheckS3LostCreateOnlyPublication\(endpoint,'
        $s3Io | Should Match 'debugTransport->put\([\s\S]{0,220}!\s*_allowOverwrite\)'
        $s3Io | Should Match 'debugTransport->complete\([\s\S]{0,180}!\s*_allowOverwrite\)'
        $s3Io | Should Match 'small-object no-overwrite publication should reject a destination injected after preflight'
        $s3Io | Should Match 'multipart no-overwrite completion should reject a destination injected after preflight'
        $s3Io | Should Match 'HttpResponseCode::PRECONDITION_FAILED'
        $s3Io | Should Match 'HttpResponseCode::CONFLICT'

        $bridge | Should Match 'hrReaderSize\s*=\s*reader->GetSize\(&fileTotalBytes\)'
        $fileSystemContract | Should Match 'GetPosition MUST report the writer-local persisted position without publishing the destination'
        $bridge | Should Match 'writer->GetPosition\(&writerPositionBytes\)[\s\S]{0,1600}bridge\.integrity\.writerPositionMismatch'
        $bridge | Should Match 'const\s+bool\s+isMove\s*=\s*task\._operation\s*==\s*FILESYSTEM_MOVE[\s\S]{0,260}bridge\.integrity\.sourceSizeUnknown'
        $fileSystemContract | Should Match 'IFileWriterCommitSizeProof[\s\S]{0,900}GetCommittedSize'
        $fileSystemContract | Should Match 'MUST answer from writer-local state without[\s\S]{0,80}network or filesystem I/O'
        $bridge | Should Match 'wil::com_ptr<IFileWriterCommitSizeProof>\s+commitSizeProof'
        $bridge | Should Match 'const\s+bool\s+isMove\s*=\s*managedCleanupRecord\.Pending\(\)[\s\S]{0,300}bool\s+queryCommitSizeProof\s*=\s*isMove'
        $bridge | Should Match '#ifdef ENABLE_TESTS[\s\S]{0,220}REDSALAMANDER_FILEOPS_BRIDGE_DISABLE_COMMIT_SIZE_PROOF[\s\S]{0,260}if\s*\(queryCommitSizeProof\)'
        $bridge | Should Match 'GetCommittedSize\(&committedSizeBytes\)[\s\S]{0,500}bridgeCommitSizeProofCount'
        $bridge | Should Match 'if\s*\(isMove\s*&&\s*hasKnownFileTotalBytes\s*&&\s*!\s*committedSizeProven\)[\s\S]{0,220}bridgeCommitSizeProofFallbackCount'
        $bridge | Should Match 'if\s*\(hasKnownFileTotalBytes\s*&&\s*\(!\s*isMove\s*\|\|\s*!\s*committedSizeProven\)\)'
        $bridge | Should Match 'publishedAuthority->GetSnapshot\(&publishedSnapshot\)'
        $bridge | Should Match 'publishedAuthority->OpenReader\(&options,\s*destinationReader\.put\(\)\)'
        $bridge | Should Match 'else\s*\{\s*hrDestinationSize\s*=\s*VerifyPublishedDestinationSize\(destinationPath,\s*destinationSizeBytes,\s*destinationReader\);'
        $bridge | Should Match 'VerifyPublishedDestinationSize[\s\S]{0,500}kMaxAttempts\s*=\s*3u[\s\S]{0,2400}ShouldRetryPublishedDestinationVerification\(hr\)'
        $bridge | Should Match 'MaybePauseBeforePublishedDestinationRetryBackoffForSelfTest\(\)[\s\S]{0,180}SleepResponsive\(25u\s*\*\s*\(attempt\s*\+\s*1u\)\)[\s\S]{0,220}ERROR_CANCELLED'
        $bridge | Should Match 'bridge\.integrity\.destinationSizeMismatch'
        $proofBridge = [regex]::Match($bridge, 'bool committedSizeProven\s*=\s*false[\s\S]{0,2600}commitSizeProof\.reset\(\)').Value
        $proofBridge | Should Not BeNullOrEmpty
        $proofBridge | Should Not Match 'pluginId|shortId|GetMetaData'
        $dummy | Should Match 'class DummyFileWriter final\s*:\s*public IFileWriter,\s*public IFileWriterCommitSizeProof'
        $s3Io | Should Match 'class MultipartS3FileWriter final\s*:\s*public IFileWriter,\s*public IFileWriterExpectedSize,\s*public IFileWriterCommitSizeProof'
        $microsoftDrive | Should Match 'class MicrosoftDriveFileWriter final\s*:\s*public IFileWriter,\s*public IFileWriterExpectedSize,\s*public IFileWriterCommitSizeProof'
        $bridgeQueue | Should Match 'SetFileOpsBridgeFailNextSourceGetSizeForSelfTest'
        $bridgeQueue | Should Match 'SetFileOpsBridgeFailNextDestinationGetSizeForSelfTest'
        $bridge | Should Match 'SelfTestBridgeIoRole::Destination[\s\S]{0,180}g_fileOpsBridgeFailNextDestinationGetSizeCount'
        $bridge | Should Match 'DecorateBridgeIoForSelfTest\(destinationFileSystemIo,\s*SelfTestBridgeIoRole::Destination\)'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsMoveGetSizeFailurePreservesSource[\s\S]{0,1800}SetFileOpsBridgeFailNextSourceGetSizeForSelfTest\(1\)'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsMoveGetSizeFailurePreservesSource'
        $fairstreamSelfTest | Should Match 'ERROR_PARTIAL_COPY'
        $fairstreamSelfTest | Should Match 'sourceText\s*!=\s*kSourceContents'
        $fileOpsSelfTest | Should Match 'Floodgate_CrossFsMoveGetSizeFailurePreservesSource'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsMoveDestinationGetSizeFailurePreservesSource[\s\S]{0,4200}SetFileOpsBridgeFailNextDestinationGetSizeForSelfTest\(1\)'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsMoveDestinationGetSizeFailurePreservesSource[\s\S]{0,8500}destinationText\s*!=\s*kSourceContents'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsCopyOnlyUsesCopyVerification[\s\S]{0,9000}bridgeImmediateDestinationSizeProbeCount\s*==\s*kFileCount'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsCopyOnlyUsesCopyVerification[\s\S]{0,9000}bridgeCommitSizeProofCount\s*==\s*0u[\s\S]{0,180}bridgeCommitSizeProofFallbackCount\s*==\s*0u'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsCopyOnlyUsesCopyVerification[\s\S]{0,9000}CopyOnly MOVE removed the local source tree'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsMoveGetSizeFailuresParallelPreserveSourceTree[\s\S]{0,4200}copyMoveMaxConcurrency"\s*:\s*4'
        $fairstreamSelfTest | Should Match 'Floodgate_CrossFsMoveGetSizeFailuresParallelPreserveSourceTree[\s\S]{0,6500}SetFileOpsBridgeFailNextSourceGetSizeForSelfTest\(1\)[\s\S]{0,160}SetFileOpsBridgeFailNextDestinationGetSizeForSelfTest\(1\)'
        $fairstreamSelfTest | Should Match 'sourcePresentCount\s*!=\s*8u\s*\|\|\s*destinationPresentCount\s*!=\s*7u\s*\|\|\s*sourceOnlyCount\s*!=\s*1u\s*\|\|\s*bothPresentCount\s*!=\s*7u'
        # The full per-family suite only runs cases that are MEMBERS of a kFileOpsFamily* array; a case present
        # only in the enum/name-map/kFileOpsPhaseOrder is reported but silently skipped. Assert the data-safety
        # cases are actually inside the Fairstream family literal (between its '{{' and closing '}}').
        $fileOpsSelfTest | Should Match 'kFileOpsFamilyFairstream\{\{(?:(?!\}\})[\s\S])*?Floodgate_CrossFsMoveGetSizeFailurePreservesSource'
        $fileOpsSelfTest | Should Match 'kFileOpsFamilyFairstream\{\{(?:(?!\}\})[\s\S])*?Floodgate_CrossFsMoveDestinationGetSizeFailurePreservesSource'
        $fileOpsSelfTest | Should Match 'kFileOpsFamilyFairstream\{\{(?:(?!\}\})[\s\S])*?Floodgate_CrossFsCopyOnlyUsesCopyVerification'
        $fileOpsSelfTest | Should Match 'kFileOpsFamilyFairstream\{\{(?:(?!\}\})[\s\S])*?Floodgate_CrossFsMoveGetSizeFailuresParallelPreserveSourceTree'

        # FIR-4: these are the complete reviewed bridge call-site exception allowlist. Each name may occur only
        # at its definition and its single temporal/operation-boundary call site; all I/O-contract failures use
        # the role-aware decorator above.
        ([regex]::Matches($bridge, 'ConsumeBridgeFailNextFileCopyForSelfTest')).Count | Should Be 2
        ([regex]::Matches($bridge, 'MaybeInjectDestinationFileRaceForSelfTest')).Count | Should Be 3
        $bridge | Should Match 'MaybeInjectDestinationFileRaceForSelfTest\(destinationIo,\s*destinationPath,\s*L"REDSALAMANDER_FILEOPS_BRIDGE_CREATE_DIRECTORY_RACE_PATH"\)'
        $bridge | Should Match 'MaybeInjectDestinationFileRaceForSelfTest\(\s*\*fileSystemIo\.get\(\),\s*destinationItemText,\s*L"REDSALAMANDER_FILEOPS_NATIVE_MOVE_FILE_COLLISION_PATH"\)'
        $bridge | Should Not Match 'MaybeMutateBridgeDestinationBeforeMoveCleanupForSelfTest'

        $curl | Should Match 'CurlUploadFromFile\(destinationConn,\s*stagedRemotePath'
        $curl | Should Match 'VerifyStagedUploadExactSize'
        $curl | Should Match 'CurlProbeRemoteFileSize\(destinationConn,\s*stagedRemotePath,\s*stagedProbeSize,\s*stagedProbeSizeKnown\)'
        $curl | Should Match 'stagedProbeSize\s*==\s*expectedSizeBytes\s*\?\s*S_OK\s*:\s*HRESULT_FROM_WIN32\(ERROR_PARTIAL_COPY\)'
        $curl | Should Match 'GetEntryInfo\(destinationConn,\s*stagedRemotePath,\s*stagedInfo\)'
        $curl | Should Match '!\s*stagedInfo\.sizeKnown\s*\|\|\s*stagedInfo\.sizeBytes\s*!=\s*expectedSizeBytes'
        $curl | Should Match 'PublishCurlWriterTransaction[\s\S]{0,2200}GenerateRemoteSiblingPath\(conn,\s*destinationPath,\s*L"writer"[\s\S]{0,1600}VerifyStagedUploadExactSize[\s\S]{0,900}PromoteStagedFileToDestination'
        $curlWriter | Should Match 'PublishCurlWriterTransaction\([\s\S]{0,300}publicationAccumulator\.Merge\(attemptResult\)[\s\S]{0,160}return\s+attemptResult\.OperationResult\(\)'
        # R0f-Curl: only IMAP has no writer; a no-overwrite writer probes its destination and reports
        # ERROR_FILE_EXISTS (the host raises its overwrite conflict) instead of failing closed.
        $curlWriter | Should Match '_protocol\s*==\s*FileSystemCurlProtocol::Imap\)\s*\{\s*return\s+HRESULT_FROM_WIN32\(ERROR_NOT_SUPPORTED\)'
        $curl | Should Match 'PrepareOverwriteTargetForRename\([\s\S]{0,700}if\s*\(!\s*allowOverwrite\)[\s\S]{0,600}return\s+HRESULT_FROM_WIN32\(ERROR_FILE_EXISTS\)'
        $curlWriter | Should Match 'Common::Files::CreateDeleteOnCloseTemporaryFile\([\s\S]{0,500}new\s*\(std::nothrow\)\s*TempFileWriter'
        $curlWriter | Should Not Match 'new\s*\(std::nothrow\)\s*CurlStreamingWriter'
        $curlWriter | Should Not Match 'class\s+CurlStreamingWriter'
        $curlHeader = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.h'
        $curlHeader | Should Not Match 'kCapabilitiesJsonFtp'

        $sevenZip | Should Match 'NormalizeArchiveEntryKey[\s\S]{0,900}key\.size\(\)\s*>=\s*2u\s*&&\s*key\[1\]\s*==\s*L.:.[\s\S]{0,160}return\s+\{\}'
        $sevenZip | Should Match 'component\.empty\(\)\s*\|\|\s*component\s*==\s*L"\."\s*\|\|\s*component\s*==\s*L"\.\."'
        $sevenZip | Should Match 'component\.find\(L'':''\)\s*!=\s*std::wstring_view::npos'
        $sevenZip | Should Match 'ensureDir[\s\S]{0,420}if\s*\(\s*!\s*existing->second\.isDirectory\s*\)[\s\S]{0,220}return\s+S_FALSE[\s\S]{0,120}return\s+S_OK'
        $sevenZip | Should Not Match 'outEntries\[raw\.key\]\s*='
        $sevenZip | Should Match 'if\s*\(\s*outEntries\.contains\(raw\.key\)\s*\)[\s\S]{0,180}first indexed entry wins[\s\S]{0,80}continue'

        $s3Io | Should Match 'ValidateS3RangeResponseLength'
        $s3Io | Should Match 'responseBytes\s*!=\s*expectedBytes\s*\|\|\s*bodyBytesRead\s*!=\s*expectedBytes[\s\S]{0,120}ERROR_PARTIAL_COPY'
        $s3Io | Should Match 'RunDebugRangeReadContractSelfTest[\s\S]{0,1200}ERROR_PARTIAL_COPY'
        $s3 | Should Match 'RunDebugRangeReadContractSelfTest\(\*passed,\s*\*failed\)'

        $directoryOps | Should Match 'auto\s+markPartial[\s\S]{0,180}ERROR_PARTIAL_COPY'
        $directoryOps | Should Match '!\s*rootDirectory\s*&&\s*IsNonFatalDirectorySizeChildError\(lastError\)[\s\S]{0,120}markPartial\(\)'
        $watch | Should Match 'else\s*\{\s*EnqueueOverflowLocked\(\);\s*\}[\s\S]{0,180}// Re-arm read immediately before dispatching callbacks'
        $watch | Should Match 'Failed to re-issue directory watch[\s\S]{0,180}EnqueueOverflowLocked\(\)'
        $issuesExport = [regex]::Match($fileOpsDiagnostics, '(?s)bool FolderWindow::FileOperationState::ExportTaskIssuesReport\([^\r\n]*\) noexcept\s*\{.*?\r?\n\}')
        $issuesExport.Success | Should Be $true
        $issuesExport.Value | Should Match 'LocalFileTransaction::Create\(reportPath,\s*Common::Files::ExistingTargetPolicy::FailIfExists,\s*true,\s*transaction\)'
        $issuesExport.Value | Should Match 'const HRESULT writeHr = transaction\.Write\(data, byteCount\);\s*if \(SUCCEEDED\(writeHr\)\)\s*\{\s*expectedBytes \+='
        $issuesExport.Value | Should Match 'if \(FAILED\(writeBytes\(&bom, sizeof\(bom\)\)\)\)\s*\{\s*return false;'
        $issuesExport.Value | Should Match 'if \(FAILED\(writeBytes\(header\.data\(\), headerBytes\)\)\)\s*\{\s*return false;'
        $issuesExport.Value | Should Match 'if \(FAILED\(writeBytes\(line\.data\(\), bytesToWrite\)\)\)\s*\{\s*return false;'
        $issuesExport.Value | Should Match 'if \(FAILED\(transaction\.Commit\(expectedBytes\)\)\)\s*\{\s*return false;'
        $commitIndex = $issuesExport.Value.IndexOf('transaction.Commit(expectedBytes)', [StringComparison]::Ordinal)
        $publishedIndex = $issuesExport.Value.IndexOf('*reportPathOut = reportPath', [StringComparison]::Ordinal)
        $commitIndex | Should BeLessThan $publishedIndex
        $issuesPane | Should Match 'CollectIssuesSnapshotIfChanged'
        $issuesPane | Should Match '_projection\.Update\('
        $issuesProjection | Should Match 'std::format\(L"prompt\|\{\}\|\{\}",\s*issue\.taskId,\s*generation\)'
        $issuesProjection | Should Match 'value->size\(\),\s*\*value'
        $issuesProjection | Should Match 'const\s+auto\s+facts\s*=\s*FolderWindow::FileOperationState::QualifyIssueFacts\(issue\)'
        $issuesProjection | Should Match 'if\s*\(!\s*facts\.ProjectsRow\(\)\)\s*continue;'
        $issuesProjection | Should Match 'if\s*\(facts\.acceptedDecision\)\s*accepted\s*=\s*\*facts\.acceptedDecision'
        $fileOpsDiagnostics | Should Match 'choice\.taskId\s*==\s*issue\.taskId\s*&&\s*choice\.taskId\s*!=\s*0u\s*&&\s*choice\.promptGeneration\s*!=\s*0u\s*&&\s*choice\.action\s*!=\s*FileOperations::ConflictAction::None'
        $issuesProjection | Should Match 'retained\.ambiguousDecision\s*=\s*true'
        $issuesProjection | Should Match 'issue\.operation'
        $issuesProjection | Should Match 'issue\.storageType'
        $issuesProjection | Should Match 'issue\.destinationStorageType'
        $localIndex | Should Not Match 'IsRedSalamanderStagedTempName|HasGeneratedBridgeTempSuffix|HasGeneratedCopyTempSuffix'

        $microsoftDrive | Should Match 'incompleteDueToInvalidChildNameOut'
        $microsoftDrive | Should Match 'struct\s+MergeFrame\s+final[\s\S]{0,420}std::vector<MergeFrame>\s+frames'
        $microsoftDrive | Should Match 'sourceEnumerationIncomplete[\s\S]{0,180}if\s*\(sourceEnumerationIncomplete\)[\s\S]{0,100}anySkipped\s*=\s*true'
        $microsoftDrive | Should Match 'while\s*\(\s*!\s*frames\.empty\(\)\s*\)[\s\S]{0,220}MergeFrame&\s+frame\s*=\s*frames\.back\(\)'
        $microsoftDrive | Should Not Match 'kMicrosoftDriveMergeMaxDepth'
        $microsoftDrive | Should Match 'RunDebugEmptyNameChildBlocksSourceDeleteSelfTest'
        $microsoftDrive | Should Match 'RunDebugDeepMergeIterativeSelfTest'
        $microsoftDrive | Should Match 'RunDebugMoveRejectsInvalidOptionsSizeSelfTest'
        $microsoftDrive | Should Match '!\s*FileSystemOptionsHaveValidHeader\(options\)[\s\S]{0,180}options->moveMode\s*!=\s*FILESYSTEM_MOVE_NATIVE_ONLY\)'

        $folderView | Should Match 'const\s+bool\s+folderChanged[\s\S]{0,420}if\s*\(\s*folderChanged\s*\)[\s\S]{0,120}ExitIncrementalSearch\(\)'
        $folderViewEnumeration | Should Match 'const\s+bool\s+isRefresh\s*=\s*!\s*targetLocationKey\.empty\(\)\s*&&\s*targetLocationKey\s*==\s*_displayedLocationKey'
        $folderViewEnumeration | Should Match 'if\s*\(\s*!\s*isRefresh\s*\)\s*\{\s*ExitIncrementalSearch\(\);\s*\}'
        $folderViewEnumeration | Should Match 'folder\.removal_focus\.begin_us'
        $folderViewEnumeration | Should Match 'provenRemovedIdentities\.push_back\(source\.displayName\)'
        $folderViewEnumeration | Should Match 'return\s+newestProvenRemovedIdentities'
        $folderViewEnumeration | Should Match 'excludedIdentities\s*=\s*std::move\(provenRemoved\.value\(\)\)[\s\S]{0,160}hostRemovalRepair\s*=\s*true'
        $folderViewEnumeration | Should Not Match 'source\.orderedIndex|pending->focusedOrderedIndex'
        $folderViewEnumeration | Should Not Match 'packedDisplayNames\.append\(item\.displayName\)'
        $folderViewEnumeration | Should Not Match 'orderedDisplayNames\.emplace_back\(item\.displayName\)'
        $orphanDrain = [regex]::Match(
            $fileOpsQueue,
            '(?s)void\s+FolderWindow::FileOperationState::DrainOrphanedCompletion\(.*?\).*?\n\}').Value
        $orphanDrain.Length | Should BeGreaterThan 0
        $orphanDrain | Should Not Match 'ApplyFileOperationCompletion|RemoveTask'
        $orphanDrain | Should Match 'context\.worker\.join\(\)'
        $fileOpsQueue | Should Match 'context->worker\s*=\s*std::move\(task\._thread\)'
        $fileOpsQueue | Should Match 'TrySubmitThreadpoolCallback\(&FileOperationState::OrphanedCompletionDrainCallback,\s*context\.get\(\)'
        $fileOpsQueue | Should Match 'task\._thread\s*=\s*std::move\(context->worker\)'
        $fileOpsQueue | Should Match '_debugLastRestoredCompletionWorkerTaskId\.store\(task\._taskId'
        $fileOpsInternal | Should Not Match '_retiredCompletionWorkers'
        $fileOpsInternal | Should Match 'std::condition_variable\s+_orphanedCompletionDrainCv'
        ($fileOpsQueue + $fileOpsRuntime + $fileOpsInternal) | Should Not Match '_orphanedCompletionDrainsIdle|ResetEvent\(\)|SetEvent\(\)'
        $fileOpsRuntime | Should Match '_orphanedCompletionDrainCv\.wait\(lock,\s*\[this\]\(\)\s+noexcept\s*\{\s*return\s+_orphanedCompletionDrainsOutstanding\s*==\s*0u;\s*\}\)'
        $fileOpsHost = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.cpp'
        $fileOpsHost | Should Match 'request\.operation\s*==\s*FILESYSTEM_DELETE\s*\|\|\s*request\.operation\s*==\s*FILESYSTEM_MOVE'
        $fileOpsHost | Should Match 'CommandMoveToOtherPane[\s\S]{0,2800}BeginRemovalFocusTracking'
        $folderViewInteraction | Should Match 'focusStayedInView[\s\S]{0,220}newFocus\s*==\s*_hWnd\.get\(\)[\s\S]{0,160}IsChild\(_hWnd\.get\(\),\s*newFocus\)'
        $folderViewInteraction | Should Match 'newFocus\s*!=\s*nullptr\s*&&\s*!\s*focusStayedInView[\s\S]{0,120}ExitIncrementalSearch\(\)'
        $navigationCommands | Should Match 'void\s+FolderWindow::CommandQuickSearch[\s\S]*?PostMessageW\(_hWnd\.get\(\),\s*WndMsg::kPaneRestoreFolderFocus'
        $folderViewInteraction | Should Not Match 'QuickSearch OnKillFocus|QuickSearch Exit|DescribeQuickSearchFocusTarget'
        $navigationCommands | Should Not Match 'CommandQuickSearch:'
        $mainWindow | Should Not Match 'WM_COMMAND QuickSearch'
    }

    It 'keeps Microsoft Drive merge destination-metadata reuse and Release proof wired' {
        $commonHelpers = Get-RSText -Path 'Common\Helpers.h'
        $microsoftDrive = Get-RSText -Path 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.cpp'
        $microsoftDriveProject = Get-RSText -Path 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.vcxproj'

        $commonHelpers | Should Match '#if defined\(ENABLE_TESTS\)\s*namespace Common::DebugSelfTest'
        $microsoftDriveProject | Should Match 'ProjectReference Include="\.\.\\\.\.\\Common\\Common\\Common\.vcxproj"'
        $microsoftDrive | Should Not Match '#if defined\(_DEBUG\)'
        $microsoftDrive | Should Match 'enum class MoveDestinationLookupState\s*\{\s*Missing,\s*Present'
        $microsoftDrive | Should Match 'useDestinationHint\s*=\s*destinationHint\s*!=\s*nullptr[\s\S]{0,420}existingDestination\s*=\s*destinationHint->item'
        $microsoftDrive | Should Match 'FileSystemIssueAction::Retry:[\s\S]{0,900}destinationHint\.state\s*=\s*MoveDestinationLookupState::Present'
        $microsoftDrive | Should Match 'if\s*\(\s*!\s*IsNotFoundStatus\(retryHr\)[\s\S]{0,220}destinationHint\s*=\s*\{\}'
        $microsoftDrive | Should Match 'PrepareOverwriteBackup\([\s\S]{0,700}MoveMetadataMetrics\*\s+moveMetrics'
        $microsoftDrive | Should Match 'GetItemMetadata\(fs,\s*context,\s*backupPath,\s*false,\s*existingBackup,\s*moveMetrics\)'
        $microsoftDrive | Should Match 'kLegacyMetadataGets\s*=\s*3u\s*\+\s*\(kChildCount\s*\*\s*5u\)'
        $microsoftDrive | Should Match 'kCandidateMetadataGets\s*=\s*3u\s*\+\s*\(kChildCount\s*\*\s*4u\)'
        $microsoftDrive | Should Match 'RunDebugMergeDestinationHintOverwriteSelfTest'
        $microsoftDrive | Should Match 'RunDebugMergeDestinationHintRetryToMissingSelfTest'
        $microsoftDrive | Should Match 'RunDebugNestedMergeDestinationHintSelfTest'
        $microsoftDrive | Should Match 'RunDebugMergeLateDestinationFailsClosedSelfTest'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.Merge\.MetadataGetCount'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.Merge\.MetadataGetUs'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.Merge\.ChildCount'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.Merge\.Baseline'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.Merge\.Candidate'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.Merge\.Improvement'
        $microsoftDrive | Should Match '\$select=id,name,parentReference,eTag,size'
        $microsoftDrive | Should Match 'HttpHeader\{L"If-Match",\s*std::wstring\(expectedEtag\)\}'
        $microsoftDrive | Should Match 'currentDestination\.id\s*==\s*existingDestination\.id[\s\S]{0,360}currentDestination\.eTag\s*==\s*existingDestination\.eTag'
        $microsoftDrive | Should Match 'ERROR_REVISION_MISMATCH[\s\S]{0,220}overwriteValidationConflictCount[\s\S]{0,180}ERROR_ALREADY_EXISTS'
        $microsoftDrive | Should Match 'RunDebugMovedAwayOverwriteFailsClosedSelfTest'
        $microsoftDrive | Should Match 'RunDebugSamePathOverwriteRacesFailClosedSelfTest'
        $microsoftDrive | Should Match 'RunDebugPublicOverwriteEntryPointMatrixSelfTest'
        $microsoftDrive | Should Match 'RunDebugParallelPublicOverwriteEntryPointsFailClosedSelfTest'
        $microsoftDrive | Should Match 'RunDebugOverwriteMutationValidationPerfSelfTest'
        $microsoftDrive | Should Match 'kBaselineMetadataGets\s*=\s*3u\s*\+\s*\(kChildCount\s*\*\s*5u\)'
        $microsoftDrive | Should Match 'kCandidateMetadataGets\s*=\s*3u\s*\+\s*\(kChildCount\s*\*\s*6u\)'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.OverwriteValidation\.MetadataGetCount'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.OverwriteValidation\.MetadataGetUs'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.OverwriteValidation\.ConflictCount'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.OverwriteValidation\.Baseline'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.OverwriteValidation\.Candidate'
        $microsoftDrive | Should Match 'FileOps\.MicrosoftDrive\.OverwriteValidation\.Overhead'
    }

    It 'keeps Delta reverify file-system safety fixes wired' {
        $bridge = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $phase12 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases10_13.cpp'
        $pathOps = Get-RSText -Path 'Plugins\FileSystem\FileSystem.Path.cpp'
        $search = Get-RSText -Path 'Plugins\FileSystem\FileSystem.Search.cpp'
        $fileOps = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'
        $localIndex = Get-RSText -Path 'Common\LocalSearchIndexCore.cpp'
        $mtpCompareCases = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Cases.Mtp.cpp'

        $pathOps | Should Match 'const\s+DWORD\s+replaceFlags\s*=\s*options\.ignoreReplaceMergeErrors\s*\?\s*REPLACEFILE_IGNORE_MERGE_ERRORS\s*:\s*0u'
        $pathOps | Should Match 'Debug::Warning\(L"FileSystem: promoted ''\{\}'' but failed to set final attributes'

        $search | Should Match 'queued\.status\s*=\s*result\.status'
        $search | Should Match 'if\s*\(\s*SUCCEEDED\(queued\.status\)\s*\)\s*\{\s*result\.status\s*=\s*S_OK;'

        $bridge | Should Match 'struct\s+ManagedSourceCleanupRecord\s+final[\s\S]{0,240}FileOperations::BoundObjectAuthority\s+authority'
        $managedCleanup = [regex]::Match($bridge, '(?ms)^    \[\[nodiscard\]\]\s+HRESULT\s+FinalizeManagedSourceCleanup\([^;]*?\)\s+noexcept\s*\{(?<body>.*?)^    \}')
        $managedCleanup.Success | Should Be $true
        $managedCleanup.Groups['body'].Value | Should Match 'cleanupRecord\.authority\.boundObject->DeleteIfUnchanged[\s\S]*?ClassifyManagedCleanupMutation[\s\S]*?\.removalOnly\s*=\s*true[\s\S]*?if\s*\(action\s*==\s*ConflictAction::Retry\s*&&\s*allowRetry\)\s*\{\s*\+\+cleanupRecord\.retryCount;\s*continue;\s*\}'
        $bridge | Should Not Match 'RetryTransientCleanupProbe|DeleteCopiedSourcePathNoRecursive|ReaderMatchesHash|ReadersHaveEqualContent|sourceRead\s*!=\s*destinationRead'
        $filePublication = [regex]::Match($bridge, '(?ms)^    \[\[nodiscard\]\]\s+HRESULT\s+PublishOwnedStage\([^;]*?\)\s+noexcept\s*\{(?<body>.*?)^    \}')
        $filePublication.Success | Should Be $true
        $filePublication.Groups['body'].Value | Should Match 'return\s+PublishOwnedStageAs\(\s*&ownedStage,\s*\{[^}]*?\.expectedDestination\s*=\s*expectedDestination,\s*\.expectedOccupant\s*=\s*expectedOccupant,[^}]*\},\s*publishedAuthority,\s*promoted,\s*ownedStageCleanupAllowed,\s*retryKeepBothName\);'
        $ownedPublication = [regex]::Match($bridge, '(?ms)^    \[\[nodiscard\]\]\s+HRESULT\s+PublishOwnedStageAs\([^;]*?\)\s+noexcept\s*\{(?<body>.*?)^    \}')
        $ownedPublication.Success | Should Be $true
        $publicationBody = $ownedPublication.Groups['body'].Value
        $publicationBody | Should Match 'if\s*\(publicationResult\.outcomeKnown\s*==\s*FALSE\)\s*\{[\s\S]{0,440}RecordOwnedStageDisposition\(OwnedStageDisposition::Unknown\);\s*destinationPublicationUnknown\.store\(true,\s*std::memory_order_release\);\s*ownedStageCleanupAllowed\s*=\s*false;[\s\S]{0,1200}return\s+HRESULT_FROM_WIN32\(ERROR_IO_INCOMPLETE\);\s*\}\s*if\s*\(publicationResult\.mutationCommitted\s*!=\s*FALSE\)\s*\{[\s\S]{0,200}promoted\s*=\s*true;\s*ownedStageCleanupAllowed\s*=\s*false;'
        # I63 B2: Replace at a destination the location cannot identify goes through the provider's expected-occupant contract.
        $publicationBody | Should Match 'expectedOccupantRoute[\s\S]{0,600}expectedOccupantPublication->PublishOverExpectedOccupant\(ownedStage'
        $bridge | Should Match 'replaceRefused\s*=\s*hr\s*==\s*HRESULT_FROM_WIN32\(ERROR_REVISION_MISMATCH\)\s*&&\s*txn\.expectedOccupant\.has_value\(\)'
        $bridge | Should Match 'HRESULT\s+PumpAndPublishFile\([\s\S]{0,6000}PumpAndPublishFileOnce\('
        $bridge | Should Match 'if\s*\(txn\.useIdentityOwnedStage\)[\s\S]{0,1600}PublishOwnedStage\('
        $bridge | Should Match 'else\s*\{\s*txn\.promoted\s*=\s*true;'
        $bridge | Should Not Match 'DrainDeferredLinks|QueueDeferredLink|ClassifyLinkDependency|SparseLinkComponentMappingRecord|HasPendingLinkDependencyForSource'
        $bridge | Should Match 'PrepareManagedSourceAuthority\([\s\S]{0,12000}FinalizeManagedSourceCleanup\('
        $bridge | Should Not Match 'CopyFileWithBuffer|bridge\.CopyPath\('
        $bridge | Should Match 'class\s+PerItemExecutionPolicy[\s\S]{0,240}virtual\s+HRESULT\s+Process\(size_t\s+index\)\s+noexcept\s*=\s*0'
        $bridge | Should Match 'class\s+QualifiedItemPolicy\s+final\s*:\s*public\s+PerItemExecutionPolicy'
        # The serial result also covers previously collected Skips settled by an answer at the cap.
        $bridge | Should Match 'HRESULT\s+itemHr\s*=\s*itemPolicy\.Process\(index\);\s*if\s*\(SUCCEEDED\(itemHr\)\s*&&\s*previousPending\s*!=\s*0u\s*&&\s*previousPending\s*==\s*deferredSelectedFiles\.size\(\)\)\s*itemHr\s*=\s*settleCapSkips\(\);\s*if\s*\(FAILED\(itemHr\)\)\s*\{\s*firstFailure\.store\(itemHr,'
        $bridge | Should Match 'if\s*\(answer\.action\s*!=\s*ConflictAction::Skip\)\s*continue;\s*const\s+HRESULT\s+status\s*=\s*itemPolicy\.Process\(pending\.index,\s*&pending\.proof,\s*&answer\);\s*if\s*\(FAILED\(status\)\)\s*return\s+status;\s*pending\.proof\.settled\s*=\s*true;'
        $bridge | Should Match 'if\s*\(settledSkip\s*&&\s*\(!\s*selectedReplay\s*\|\|\s*settledSkip->action\s*!=\s*ConflictAction::Skip\s*\|\|\s*!\s*settledSkip->fromCache\)\)\s*return\s+E_UNEXPECTED;'
        $bridge | Should Match 'StartJob\(Task\*\s+task,[\s\S]{0,260}PerItemExecutionPolicy&\s+itemPolicy,[\s\S]{0,80}std::atomic<HRESULT>&\s+firstFailure'
        $bridge | Should Match 'Non-owning stack references\.[\s\S]{0,120}WaitJob and Shutdown join every callback'
        $bridge | Should Not Match 'std::function<HRESULT\(size_t\)>|const\s+auto\s+processIndex\s*='
        ([regex]::Matches($bridge, 'CrossFileSystemBridge\s+bridge\(')).Count | Should Be 1
        $bridgeCall = [regex]::Match($bridge, 'CrossFileSystemBridge\s+bridge\((?<arguments>[^;]+)\);')
        $bridgeCall.Success | Should Be $true
        $bridgeCall.Groups['arguments'].Value | Should Match 'reparsePointPolicy,\s*transferPlan->sourceEndpoint,\s*transferPlan->destinationEndpoint,\s*managedMove,\s*transferPlan->options\.verifyAfterCopy,'
        $bridge | Should Not Match 'moveBridge->cookie\s*=\s*static_cast<void\*>\(&cookie\);'
        $bridge | Should Match 'hasManagedMovePlans\s*=\s*_operation\s*==\s*FILESYSTEM_MOVE[\s\S]{0,420}OperationStrategy::Managed'
        $bridge | Should Match 'useCrossFileSystemBridge\s*=\s*\(selectedAdmission->destination->fileSystem\s*!=\s*nullptr\s*\|\|\s*hasManagedMovePlans\s*\|\|\s*hasVerificationPlans\s*\|\|\s*\(selectedAdmission->interlock\s*&&\s*selectedAdmission->interlock->parallelNewFiles\)\)\s*&&'
        $bridge | Should Match 'bridgeDestinationFileSystem\s*=\s*selectedAdmission->destination->fileSystem\s*\?\s*selectedAdmission->destination->fileSystem\.get\(\)\s*:\s*_fileSystem\.get\(\)'
        $bridge | Should Not Match 'strategy\.nativeBridgeRejected'
        $bridge | Should Not Match 'bridge\.move\.cleanup\.cancelled'

        $phase12 | Should Match 'bridgeFollowRootReparse'
        $phase12 | Should Match 'reparsePointPolicy":"followTargets'
        $phase12 | Should Match 'Legacy FollowTargets migration expected intentional-Skip S_FALSE'
        $phase12 | Should Match 'Legacy FollowTargets migration did not retain the skipped source link'
        $phase12 | Should Match 'Legacy FollowTargets migration touched the skipped junction target file'

        $fileOps | Should Match 'MakeStageSiblingPath\(sourceExtended,\s*kBackupExtension,\s*tempPath\)'
        $fileOps | Should Not Match 'L"\.rs_case_tmp_"'
        $fileOps | Should Match 'const\s+DWORD\s+exclusiveTempFlags\s*=\s*renameFlags\s*&\s*~MOVEFILE_REPLACE_EXISTING'
        $fileOps | Should Match 'MoveFileExW\(sourceExtended\.c_str\(\),\s*tempPath\.c_str\(\),\s*exclusiveTempFlags\)'
        $fileOps | Should Not Match 'MoveFileExW\(sourceExtended\.c_str\(\),\s*tempPath\.c_str\(\),\s*renameFlags\)'
        $fileOps | Should Match 'MoveFileExW\(tempPath\.c_str\(\),\s*sourceExtended\.c_str\(\),\s*revertFlags\)'
        $fileOps | Should Match 'if\s*\(\s*!\s*context\.parallel\s*\)[\s\S]{0,180}context\.completedBytes\s*=\s*progress\.itemBaseBytes'
        $fileOps | Should Match 'NormalizeReparseCopyFailure[\s\S]{0,280}!\s*allowOverwrite\s*&&\s*failure\s*==\s*HRESULT_FROM_WIN32\(ERROR_INVALID_PARAMETER\)[\s\S]{0,160}ERROR_NOT_SUPPORTED'
        $fileOps | Should Match 'NormalizeReparseCopyFailure\(invalidParameter,\s*false\)\s*==\s*HRESULT_FROM_WIN32\(ERROR_NOT_SUPPORTED\)'

        $mtpCompareCases | Should Match 'operationDelayMs"\s*:\s*2000[\s\S]{0,600}ERROR_PROC_NOT_FOUND[\s\S]{0,220}static_cast<void>\(state\.Skip[\s\S]{0,180}return\s+false;'
        ([regex]::Matches($mtpCompareCases,
                          'if\s*\(\s*!\s*createDelayedInstance\([\s\S]{0,180}return\s+!\s*state\.skipped\.empty\(\);')).Count | Should Be 2

        # File Operations artifacts are ordinary Search/index rows. Proven/Possible classification
        # is a separate registry projection and must never be reintroduced as a name-based filter.
        $localIndex | Should Not Match 'HasGeneratedBridgeTempSuffix|HasGeneratedCopyTempSuffix|IsGeneratedGuidWithBraces|IsRedSalamanderStagedTempName|HasGeneratedTempTail'
    }

    It 'keeps possible file-operation artifact projections visible and recovery-free in FolderView Compare and Find' {
        $enumeration = Get-RSText -Path 'RedSalamander\FolderView.Enumeration.cpp'
        $rendering = Get-RSText -Path 'RedSalamander\FolderView.Rendering.cpp'
        $find = Get-RSText -Path 'RedSalamander\FindFilesWindow.cpp'
        $registry = Get-RSText -Path 'RedSalamander\FileOperationArtifactRegistry.cpp'
        $fileOperations = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.cpp'
        $runtime = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Runtime.cpp'
        $state = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $hostServices = Get-RSText -Path 'RedSalamander\HostServices.cpp'
        $resources = Get-RSText -Path 'RedSalamander\RedSalamander.rc'
        $folderViewHeader = Get-RSText -Path 'RedSalamander\FolderView.h'
        $folderViewSelection = Get-RSText -Path 'RedSalamander\FolderView.Selection.cpp'
        $folderViewInteraction = Get-RSText -Path 'RedSalamander\FolderView.Interaction.cpp'
        $folderViewMenus = Get-RSText -Path 'RedSalamander\FolderView.Menus.cpp'
        $statusBar = Get-RSText -Path 'RedSalamander\FolderWindow.StatusBar.cpp'
        $folderWindow = Get-RSText -Path 'RedSalamander\FolderWindow.cpp'
        $fileSystemCommands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'
        $fileSystemHandlers = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.cpp'
        $viewers = Get-RSText -Path 'RedSalamander\FolderWindow.Viewers.cpp'
        $itemProperties = Get-RSText -Path 'RedSalamander\FolderWindow.ItemProperties.cpp'
        $fileActionLauncher = Get-RSText -Path 'RedSalamander\FileActionLauncher.cpp'
        $fileOpsSelfTest = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases10_13.cpp'

        $enumeration | Should Match 'HasPossibleArtifactName\(item\.displayName\)[\s\S]{0,900}ProjectProviderChildObject'
        $enumeration | Should Match '_pendingEnumerationFileSystem\s*=\s*_fileSystem'
        $rendering | Should Match 'artifactProjection[\s\S]{0,120}Classification::Ordinary[\s\S]{0,900}FillEllipse'
        $find | Should Match 'ProjectProviderObject\(\s*_request\.context\.fileSystem\.get\(\)[\s\S]{0,700}record\.artifactProjection'
        $find | Should Not Match '_artifactRegistry|Registry::LoadDefault'
        $registry | Should Match 'ClassificationResult ClassifyCandidate\(const Candidate& candidate\) noexcept'
        $registry | Should Not Match 'class Registry|LoadDefault|records_read'
        $find | Should Match 'IDS_FILEOPS_ARTIFACT_POSSIBLE_BADGE'
        $find | Should Not Match 'IDS_FILEOPS_ARTIFACT_PROVEN_BADGE'
        $fileOperations | Should Match 'CaptureProviderObjectCandidate[\s\S]{0,5500}FILESYSTEM_BIND_NO_FOLLOW\s*\|\s*FILESYSTEM_BIND_READ_METADATA'
        $runtime | Should Match 'AppendArtifactTouchCandidate\([\s\S]{0,1600}FILESYSTEM_BIND_NO_FOLLOW\s*\|\s*FILESYSTEM_BIND_READ_METADATA'
        $runtime | Should Match 'HRESULT CollectArtifactTouchCandidates\([\s\S]{0,3000}AppendArtifactTouchCandidate\('
        $runtime | Should Match 'defaultResult\s*=\s*blocked\s*\?\s*blockedClose\s*:\s*HOST_PROMPT_RESULT_CANCEL'
        $runtime | Should Match 'presentation\s*=\s*blocked\s*\?\s*HOST_PROMPT_PRESENTATION_ARTIFACT_BLOCKED\s*:\s*HOST_PROMPT_PRESENTATION_ARTIFACT_TOUCH'
        $runtime | Should Match 'const std::wstring openText\s*=[\s\S]{0,220}identityProbe\.openStatus[\s\S]{0,900}refused to touch a possible leftover[\s\S]{0,200}openHr=[\s\S]{0,40}identityHr='
        $runtime | Should Match 'Debug::Perf::Emit\(L"fileops\.artifact\.touch\.blocked"'
        $runtime | Should Match 'AcceptTouchGuard\(request,\s*receipt\)'
        $state | Should Match 'StoreInitialArtifactTouchReceipt[\s\S]{0,600}selected->artifactTouchReceipt\s*=\s*receipt\s*\?\s*std::make_shared<const\s+FileOperationArtifacts::TouchGuardReceipt>'
        $runtime | Should Match 'PrepareBatchRenameArtifactGuard[\s\S]{0,900}StoreInitialArtifactTouchReceipt\(std::move\(prepared\)\)'
        $runtime | Should Match 'RevalidateArtifactTouchGuard[\s\S]{0,650}admission\.artifactTouchReceipt[\s\S]{0,850}RevalidateTouchGuard\(\*admission\.artifactTouchReceipt'
        $runtime | Should Match 'RevalidateArtifactTouchGuard[\s\S]{0,1800}RevalidateTouchGuard'
        $runtime | Should Match 'ConfirmExternalArtifactTouch[\s\S]{0,7000}ConfirmArtifactTouch[\s\S]{0,4000}RevalidateTouchGuard'
        $state | Should Match 'RevalidateArtifactTouchGuard\(\*selectedAdmission\)[\s\S]{0,500}_observedSkipAction\.store'
        $hostServices | Should Match 'HOST_PROMPT_PRESENTATION_ARTIFACT_TOUCH[\s\S]{0,240}IDS_FILEOPS_CONSENT_BTN_CONTINUE'
        $folderViewHeader | Should Not Match 'ExternalOpenGuardCallback|SetExternalOpenGuardCallback'
        $folderViewSelection | Should Not Match '_externalOpenGuardCallback'
        $folderViewInteraction | Should Not Match '_externalOpenGuardCallback'
        $folderViewMenus | Should Match 'AppendArtifactContextMenu[\s\S]{0,1800}IDS_FILEOPS_ARTIFACT_ACTION_INSPECT[\s\S]{0,500}IDS_FILEOPS_ARTIFACT_ACTION_REVEAL'
        $folderViewMenus | Should Not Match 'recoveryCallbackAvailable|CmdArtifactResume|CmdArtifactRollBack'
        $folderViewInteraction | Should Match 'CmdArtifactInspect[\s\S]{0,180}RequestViewFocusedItem\(ViewFileRole::Primary,\s*false,\s*\{\},\s*true\)'
        $folderViewInteraction | Should Not Match 'CmdArtifactResume|CmdArtifactRollBack|_artifactRecoveryRequestCallback'
        $viewers | Should Match 'request\.forceInternal[\s\S]{0,160}pluginIdStorage\.assign\(kFallbackViewerId\)'
        $statusBar | Should Match 'GetFocusedArtifactProjection[\s\S]{0,500}IDS_FILEOPS_ARTIFACT_POSSIBLE_BADGE'
        $statusBar | Should Not Match 'IDS_FILEOPS_ARTIFACT_PROVEN_BADGE'
        $fileOperations | Should Not Match 'StartArtifactRecovery|OpenDefaultProvenRecovery|ExecuteRecovery|MutateArtifactRecoveryPath'
        $folderWindow | Should Not Match 'CancelArtifactRecovery'
        $fileActionLauncher | Should Match 'GetExternalActionPathReferences[\s\S]{0,180}ActionPathReferences'
        $viewers | Should Not Match 'CollectExternalActionTouchedPaths|ConfirmExternalArtifactTouch'
        $find | Should Not Match 'ConfirmExternalArtifactTouchForProvider'
        $folderWindow | Should Match 'ShowShellContextMenuForPath[\s\S]{0,3500}InvokeCommand'
        $folderWindow | Should Not Match 'CommandOpenSecurity[\s\S]{0,1800}ConfirmExternalArtifactTouch'
        $runtime | Should Match 'typedPlan\.intent\s*==\s*FileOperations::TransferIntent::Move[\s\S]{0,900}AppendArtifactTouchCandidate\([\s\S]{0,160}typedPlan\.sourceEndpoint'
        $itemProperties | Should Match 'HasPossibleArtifactName\(workItem->itemPath\.filename\(\)\.native\(\)\)[\s\S]{0,900}CaptureProviderObjectCandidate'
        $itemProperties | Should Match 'AppendItemPropertiesArtifactExplanation\(_doc,\s*_artifactExplanation\)'
        $itemProperties | Should Match 'const HRESULT guardHr\s*=\s*_mutationGuard\(\)'
        $fileSystemCommands | Should Match 'CommandChangeAttributes[\s\S]{0,6000}state\.changeAttributesThread\s*=\s*std::jthread[\s\S]{0,3800}!\s*recursive\)\s*workItems\s*=\s*paths;[\s\S]{0,1700}PrepareDirectMutationArtifactGuard\(workItems,[\s\S]{0,1800}RevalidateDirectMutationArtifactGuard[\s\S]{0,800}ApplyChangeAttributesToPath'
        $fileSystemCommands | Should Match 'CollectRecursiveChangeAttributesPaths[\s\S]{0,1800}PrepareDirectMutationArtifactGuard[\s\S]{0,1800}RevalidateDirectMutationArtifactGuard[\s\S]{0,600}ApplyChangeAttributesToPath'
        $fileSystemCommands | Should Match 'CommandChangeCase[\s\S]{0,12000}ChangeCase::BuildRenameOperations[\s\S]{0,1200}PostMessagePayload\(ownerHwnd,\s*WndMsg::kChangeCaseCompleted'
        $fileSystemHandlers | Should Match 'OnChangeCaseCompleted[\s\S]{0,1800}AdmitScheduledRename\([\s\S]{0,300}RenameOrigin::ChangeCase'
        $fileOperations | Should Match 'RevalidateProviderTouchGuard[\s\S]{0,2600}CaptureProviderObjectCandidate[\s\S]{0,500}RevalidateTouchGuard'
        $fileOpsSelfTest | Should Match 'Phase10_ArtifactTouchGuard[\s\S]{0,4200}HOST_PROMPT_PRESENTATION_ARTIFACT_TOUCH'
        $resources | Should Match 'IDS_FILEOPS_ARTIFACT_POSSIBLE_BADGE\s+"Possibly incomplete file \(left by an interrupted copy or move\)"'
        # I35 S0 red-team R-5: a backup or rename-hop leftover may hold the only complete copy, so it is never called incomplete.
        $resources | Should Match 'IDS_FILEOPS_ARTIFACT_POSSIBLE_ORIGINAL_BADGE\s+"Possibly an original kept by an interrupted copy or move"'
        $registry | Should Match 'bool HasPossibleOriginalArtifactName\(const std::wstring_view leaf\) noexcept[\s\S]{0,120}\.rs-bak'
        # Owner decision (I63 D-17): only the names the current build writes are recognized.
        $registry | Should Not Match 'rs_tmp_|rs_bak_|rs_ren_|rs_copy_tmp_|rs_case_tmp_|~rs-write-'
        $registry | Should Match 'projection\.mayHoldOriginal\s*=\s*HasPossibleOriginalArtifactName'
        $find | Should Match 'artifactProjection->mayHoldOriginal\s*\?\s*IDS_FILEOPS_ARTIFACT_POSSIBLE_ORIGINAL_BADGE'
        $statusBar | Should Match 'projection->mayHoldOriginal\s*\?\s*IDS_FILEOPS_ARTIFACT_POSSIBLE_ORIGINAL_BADGE'
        $itemProperties | Should Match 'explanation\.mayHoldOriginal[\s\S]{0,80}IDS_FILEOPS_ARTIFACT_POSSIBLE_ORIGINAL_BADGE'
        # The File Explorer hint is for an item the location cannot identify, not for one that could not be opened (R7.1).
        $runtime | Should Match 'if \(identityUnsupportedWin32Item\)[\s\S]{0,160}IDS_FILEOPS_ARTIFACT_BLOCKED_NEXT_OPEN_LOCATION'
        $runtime | Should Not Match 'if \(openLocationPath\.has_value\(\)\)[\s\S]{0,160}IDS_FILEOPS_ARTIFACT_BLOCKED_NEXT_OPEN_LOCATION'
        # R-1: closing a blocked prompt is a refusal the prompt already explained; no caller shows a second alert.
        $runtime | Should Match 'HRESULT FolderWindow::FileOperationState::ConfirmExternalArtifactTouch[\s\S]{0,4000}!\s*request\.allItemsRevalidatable\s*&&\s*confirmHr\s*==\s*HRESULT_FROM_WIN32\(ERROR_NOT_SUPPORTED\)[\s\S]{0,300}return FolderWindow::kFileOperationRefusedAlreadyReported'
        $changeAttributes = [regex]::Match($fileSystemCommands, '(?ms)^void FolderWindow::CommandChangeAttributes\([^;]*?\)\s*\{(?<body>.*?)^\}')
        $changeAttributes.Success | Should Be $true
        $changeAttributesBody = $changeAttributes.Groups['body'].Value
        $changeAttributesBody | Should Match 'hr\s*=\s*PrepareDirectMutationArtifactGuard\(workItems,\s*&artifactGuard\);\s*if\s*\(hr\s*!=\s*S_OK\)\s*\{[\s\S]{0,300}operationHr\s*=\s*hr\s*==\s*S_FALSE\s*\|\|\s*hr\s*==\s*FolderWindow::kFileOperationRefusedAlreadyReported\s*\?\s*HRESULT_FROM_WIN32\(ERROR_CANCELLED\)\s*:\s*hr;\s*if\s*\(operationHr\s*!=\s*HRESULT_FROM_WIN32\(ERROR_CANCELLED\)\s*&&\s*operationHr\s*!=\s*E_ABORT\)\s*\{\s*RecordChangeAttributesFailure\(report,\s*operationHr\);'
        $changeAttributesBody | Should Match 'completed->hr\s*=\s*operationHr;\s*completed->report\s*=\s*std::move\(report\);'
        $attributesCompleted = [regex]::Match($fileSystemCommands, '(?ms)^LRESULT FolderWindow::OnChangeAttributesCompleted\([^;]*?\)\s+noexcept\s*\{(?<body>.*?)^\}')
        $attributesCompleted.Success | Should Be $true
        $attributesCompleted.Groups['body'].Value | Should Match 'else\s+if\s*\(payload->report\.failures\s*!=\s*0u\s*\|\|\s*SUCCEEDED\(payload->hr\)\)\s*ShowChangeAttributesReportOverlay\(\*this,\s*payload->pane,\s*payload->report\);'
        $fileSystemCommands | Should Match 'FormatStringResource\(nullptr,\s*IDS_FMT_FILEOPS_ARTIFACT_TOUCH_FAILED'
        $fileSystemCommands | Should Not Match 'FormatStringResource\(nullptr,\s*IDS_FMT_FILEOPS_ARTIFACT_TOUCH_BLOCKED'
        $folderViewMenus | Should Match 'AppendArtifactContextMenu[\s\S]{0,2200}capabilities\.openLocation[\s\S]{0,200}IDS_FILEOPS_ARTIFACT_ACTION_OPEN_LOCATION'
        $folderViewInteraction | Should Match 'CmdArtifactOpenLocation[\s\S]{0,400}OpenLocationInFileExplorer'
        # R-6: the shell call runs on its own STA thread-pool callback, never on the prompt's (possibly MTA) thread.
        $fileOperations | Should Match 'OpenLocationInFileExplorerCallback[\s\S]{0,600}COINIT_APARTMENTTHREADED[\s\S]{0,1800}SHOpenFolderAndSelectItems'
        $fileOperations | Should Match 'TrySubmitThreadpoolCallback\(OpenLocationInFileExplorerCallback'
        $resources | Should Not Match 'IDS_FILEOPS_ARTIFACT_PROVEN_BADGE'
        # The provider staging marker `.redsalamander-rollback-` (I35 R7.6) is a name shape the classifier
        # recognizes, not a recovery action: only that literal is removed before the case-insensitive check.
        ($registry -replace [regex]::Escape('.redsalamander-rollback-'), '') | Should Not Match 'Classification::Proven|RecoveryAction|Resume|RollBack'
        $resources | Should Match 'IDS_FMT_FILEOPS_ARTIFACT_TOUCH_WARNING\s+"[^"]*\{0:L\}'
        $resources | Should Not Match 'IDS_FMT_FILEOPS_ARTIFACT_TOUCH_WARNING\s+"[^"]*\{1:L\}'
    }

    It 'keeps Change Case discovery fail-closed and task updates token-owned' {
        $commands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'
        $handler = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.cpp'
        $privateHeader = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Private.h'
        $changeCase = Get-RSText -Path 'RedSalamander\ChangeCase.cpp'
        $tests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Dialogs.cpp'

        $commandStart = $commands.IndexOf('void FolderWindow::CommandChangeCase(Pane pane)')
        $commandStart | Should BeGreaterThan -1
        $commandBlock = $commands.Substring($commandStart)

        $commandBlock | Should Match 'std::shared_ptr<ChangeCaseTaskReceipt>\s+receipt'
        $commandBlock | Should Match 'PostMessagePayload\(hwnd,\s*WndMsg::kChangeCaseTaskUpdate'
        $commandBlock | Should Not Match 'payload\.release\(\)|SendMessageTimeoutW'
        $handler | Should Match 'OnChangeCaseTaskUpdate[\s\S]{0,220}TakeMessagePayload<ChangeCaseTaskPayload>'
        $privateHeader | Should Match 'ResolveChangeCaseTaskUpdate[\s\S]{0,900}compare_exchange_strong'
        $changeCase | Should Match 'ClassifyDirectoryReadResult[\s\S]{0,300}FAILED\(readHr\)[\s\S]{0,80}return\s+readHr;[\s\S]{0,120}hasInformation\s*\?\s*S_OK\s*:\s*E_UNEXPECTED'
        $changeCase | Should Not Match 'readDisposition\s*==\s*S_FALSE'
        $changeCase | Should Match 'pending\.push_back\(PendingDirectory\{\.path\s*=\s*child,\s*\.provenDirectory\s*=\s*true\}\)'
        $tests | Should Match 'cmd_pane_changeCase_unreadable_descendant_truth'
        $tests | Should Match 'cmd_pane_changeCase_partial_cancel_truth'
        $tests | Should Match 'cmd_pane_changeCase_task_payload_truth'
    }

    It 'shares only safe File Operations durable-state file mechanics' {
        $helper = Get-RSText -Path 'RedSalamander\FileOperationDurableStore.h'
        $breadcrumb = Get-RSText -Path 'RedSalamander\FileOperationMoveBreadcrumb.cpp'
        $registry = Get-RSText -Path 'RedSalamander\FileOperationArtifactRegistry.cpp'
        $project = Get-RSText -Path 'RedSalamander\RedSalamander.vcxproj'
        $selftest = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.BatchRename.cpp'

        $helper | Should Match 'LocalFileTransaction::Create'
        $helper | Should Match 'FILE_FLAG_OPEN_REPARSE_POINT'
        $helper | Should Match 'GetFileInformationByHandleEx\([\s\S]{0,120}FileIdBothDirectoryInfo'
        $helper | Should Match 'ValidateCurrentRootIdentity'
        $helper | Should Match 'SetFileInformationByHandle\([\s\S]{0,100}FileDispositionInfo'
        $helper | Should Match 'struct\s+RejectedDirectChild'
        $helper | Should Match 'rejectedChildren->push_back\(RejectedDirectChild'
        $helper | Should Not Match 'yyjson|RecoveryAction|DurablePhase|Classification::Proven|Classification::Possible|Resume|RollBack'

        (Test-Path -LiteralPath (Join-Path $repoRoot 'RedSalamander\BatchRenameRecoveryJournal.h')) | Should Be $false
        (Test-Path -LiteralPath (Join-Path $repoRoot 'RedSalamander\BatchRenameRecoveryJournal.cpp')) | Should Be $false
        $project | Should Not Match 'BatchRenameRecoveryJournal'
        $breadcrumb | Should Match 'FileOperationDurableStore::EnumerateDirectRegularFiles\([\s\S]{0,100}kMaximumStoreEntries'
        # Match the complete publication call; formatter indentation must not exhaust a character-distance budget.
        $breadcrumb | Should Match ('FileOperationDurableStore::PersistDirectChild\(\s*ResolveRoot\(\),\s*_path,\s*json,\s*' +
            'kMaximumRecordBytes,\s*failIfExists\s*\?\s*Common::Files::ExistingTargetPolicy::FailIfExists\s*' +
            ':\s*Common::Files::ExistingTargetPolicy::Replace\s*\)')
        $breadcrumb | Should Match 'FileOperationDurableStore::RemoveDirectRegularFile\(ResolveRoot\(\),\s*path\)'
        $registry | Should Match 'bool HasPossibleArtifactName\(const std::wstring_view leaf\) noexcept'
        $registry | Should Not Match 'FileOperationDurableStore|kMaximumRegistryEntries|yyjson|LoadDefault|records_read|class Registry'

        $selftest | Should Match 'cmd_fileops_durable_store_safe_mechanics'
        $selftest | Should Match 'FailNextLocalFileTransactionPublish'
        $selftest | Should Match 'Concurrent readers must observe only complete records'
        $selftest | Should Match 'invalidUtf8'
        $selftest | Should Match 'ERROR_FILE_TOO_LARGE'
        $selftest | Should Match 'outside its configured root'
        $selftest | Should Match 'deterministic directory junction'
        $selftest | Should Match 'Replace publication must replace the reparse directory entry without following or mutating its target'
        $selftest | Should Match 'Failed atomic phase publication must restore memory and disk to the last durable phase'
        $selftest | Should Match 'Malformed, directory, and reparse breadcrumbs must be rejected independently'
        $selftest | Should Match 'cmd_pane_batchRename_no_journal_or_recovery_surface'
        $selftest | Should Match 'Batch Rename retirement must remove the recovery-journal implementation'
    }

    It 'keeps R1c exact compensation independent from primary cancel and exposes committed cleanup debt' {
        $fileSystemContract = Get-RSText -Path 'Common\PlugInterfaces\FileSystem.h'
        $localInternal = Get-RSText -Path 'Plugins\FileSystem\FileSystem.Internal.h'
        $localCore = Get-RSText -Path 'Plugins\FileSystem\FileSystem.cpp'
        $localFileOps = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'
        $s3 = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.Directory.cpp'
        $microsoftDrive = Get-RSText -Path 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.cpp'
        $hostState = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $diagnostics = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Diagnostics.cpp'
        $resources = Get-RSText -Path 'RedSalamander\RedSalamander.rc'
        $selftest = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases05_06.cpp'

        $fileSystemContract | Should Match 'FILESYSTEM_OWNED_STAGE_CLEANUP_TIMEOUT_MS\s*=\s*2''000u'
        $fileSystemContract | Should Match 'MakeOwnedStageCleanupOptions[\s\S]{0,900}operationControl\s*=\s*nullptr[\s\S]{0,220}operationControlCookie\s*=\s*nullptr[\s\S]{0,500}deadlineTickCount64'
        $localInternal | Should Not Match 'MakeOwnedStageCleanupOptions|OwnedStageCleanupTimeout'
        ([regex]::Matches($localFileOps, 'AbortOwnedObject\(&cleanupOptions')).Count | Should BeGreaterThan 2
        $localCore | Should Match 'MakeOwnedStageCleanupOptions[\s\S]{0,300}AbortOwnedObject\(&cleanupOptions'
        $hostAbort = [regex]::Match($hostState, '(?s)bool AbortOwnedStage\(.*?\n    \}').Value
        # The test-only fault can retain a real file for inspection. Check the production branch on its own.
        $productionAbort = $hostAbort -replace '(?s)#ifdef ENABLE_TESTS(?:(?!#endif).)*#endif', ''
        $productionAbort | Should Match 'MakeOwnedStageCleanupOptions\(&options\)[\s\S]{0,160}ownedStage\.AbortOwnedObject\(&cleanupOptions, &abortResult\)'
        $hostState | Should Match '(?s)if \(\(replaceRefused \|\| retrySourceOpen\) &&\s*\(ownedStageCleanupIndeterminate\.load\([^;]+?\|\| destinationPublicationUnknown\.load\([^;]+?\{\s*finalStatus = RecordWalkFailure\(HRESULT_FROM_WIN32\(ERROR_IO_INCOMPLETE\)\);\s*return finalStatus;\s*\}\s*if \(retrySourceOpen\)'

        $commitFields = [regex]::Match($s3, 'struct S3TransferCommitResult\s*\{([^}]+)\}').Groups[1].Value
        foreach ($field in @('primaryMutationCommitted', 'sourceRemovalIndeterminate', 'publicationIndeterminate', 'rollbackStatus', 'cleanupStatus')) {
            $commitFields | Should Match ("\b{0}\b" -f $field)
        }
        $s3 | Should Match 'DeleteOwnedS3Revision\([^{}]+\{\s*const HRESULT hr = CheckOwnedS3Revision\([^;]+;\s*if \(FAILED\(hr\)\)\s*return hr;\s*return DeleteS3Object'
        $s3 | Should Match 'CheckOwnedS3Revision\(fs, source, object\.sourceKey, object\.sizeBytes, restoredRevision, journal\.sourceRevisionMetrics, true\)'
        $removeSource = [regex]::Match($s3, 'const auto removeSource = \[&\]\(const PublishedDestination& delivery\)[\s\S]*?\r?\n        };').Value
        $removeSource | Should Match 'CheckOwnedS3Revision\(fs, destination, delivery\.destinationKey,[^;]*delivery\.revision, &deliveryWitness, true\);[\s\S]*?return failCopy\(HRESULT_FROM_WIN32\(ERROR_IO_INCOMPLETE\), false\);[\s\S]*?CheckCurrentKeyDeleteWitness\(fs, source\.bucketCtx,[\s\S]*?DeleteS3Object\(fs, source\.bucketCtx'
        $s3 | Should Match 'BuildTransferMutationResult[\s\S]{0,900}FileSystemOwnedStageDisposition::Retained'
        ([regex]::Matches($s3, 'BuildTransferMutationResult\(commitResult,')).Count | Should BeGreaterThan 3
        $s3 | Should Match 'FileSystemItemCompleted\([\s\S]{0,300}mutationResult'
        $microsoftDrive | Should Match 'MoveCommitResult[\s\S]{0,260}primaryMutationCommitted[\s\S]{0,120}cleanupStatus'
        $microsoftDrive | Should Match 'BuildMoveMutationResult[\s\S]{0,900}FileSystemOwnedStageDisposition::Retained'
        ([regex]::Matches($microsoftDrive, 'BuildMoveMutationResult\(commitResult,')).Count | Should BeGreaterThan 1
        $microsoftDrive | Should Match 'FileSystemItemCompleted\([\s\S]{0,300}mutationResult'

        $hostState | Should Match 'OwnedStageDispositionIsIndeterminate[\s\S]{0,260}OwnedStageDisposition::Unknown[\s\S]{0,160}OwnedStageDisposition::RetainedIncomplete'
        $hostState | Should Not Match 'OwnedStageDispositionIsIndeterminate[\s\S]{0,180}OwnedStageDisposition::Retained\s*\|\|'
        $hostState | Should Match 'item\.cleanup\.retained[\s\S]{0,320}IDS_FILEOPS_CLEANUP_ITEM_RETAINED'
        $diagnostics | Should Match 'retainedOwnedStageCount\s*>\s*0u[\s\S]{0,260}IDS_FILEOPS_RESULT_COMPLETED_CLEANUP_RETAINED'
        $resources | Should Match 'IDS_FILEOPS_CLEANUP_ITEM_RETAINED\s+"Cleanup item retained'
        $resources | Should Match 'IDS_FILEOPS_RESULT_COMPLETED_CLEANUP_RETAINED\s+"Completed; cleanup item retained\."'
        $selftest | Should Match 'FileOps\.CleanupDebt\.ReduceUs[\s\S]{0,1800}indeterminateCount\s*==\s*0u'
    }

    It 'keeps File Operations scheduler failure policy local and the worker start gate cancelable' {
        $state = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.cpp'
        $runtime = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.State.Runtime.cpp'
        $fairstream = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Fairstream.cpp'

        $state | Should Match 'enum class FailurePolicy[\s\S]{0,160}RecordOnly[\s\S]{0,80}CancelTask'
        $state | Should Match 'withinFolderBudget,[\s\S]{0,260}FailurePolicy::RecordOnly'
        $state | Should Match '_sourcePaths\.size\(\),[\s\S]{0,260}FailurePolicy::CancelTask'
        $threadMainStart = $state.IndexOf('void FolderWindow::FileOperationState::Task::ThreadMain(std::stop_token stopToken) noexcept')
        $threadMainEnd = $state.IndexOf('void FolderWindow::FileOperationState::Task::RequestCancel() noexcept', $threadMainStart)
        $threadMainStart | Should BeGreaterThan -1
        $threadMainEnd | Should BeGreaterThan $threadMainStart
        $threadMainBlock = $state.Substring($threadMainStart, $threadMainEnd - $threadMainStart)
        $threadMainBlock | Should Match 'std::stop_callback\s+stopWake\(\s*stopToken,\s*\[this\]\(\)\s*noexcept\s*\{[\s\S]{0,1000}WakeWorkerForCancellation\(\);'
        $threadMainBlock | Should Match '_workerReleased\.wait\(false,\s*std::memory_order_acquire\)'
        $threadMainBlock | Should Not Match '_workerReleased\.store\(true'
        $requestCancelStart = $state.IndexOf('void FolderWindow::FileOperationState::Task::RequestCancel() noexcept')
        $requestCancelEnd = $state.IndexOf('void FolderWindow::FileOperationState::Task::SetPaused(', $requestCancelStart)
        $requestCancelStart | Should BeGreaterThan -1
        $requestCancelEnd | Should BeGreaterThan $requestCancelStart
        $requestCancelBlock = $state.Substring($requestCancelStart, $requestCancelEnd - $requestCancelStart)
        $requestCancelBlock | Should Match '_cancelled\.store\(true,\s*std::memory_order_release\);[\s\S]{0,850}WakeWorkerForCancellation\(\);'
        $requestCancelBlock | Should Not Match '_workerReleased\.store\(true'
        $cancelWake = [regex]::Match($runtime, '(?ms)^void FolderWindow::FileOperationState::Task::WakeWorkerForCancellation\(\) noexcept\s*\{(?<body>.*?)^\}')
        $cancelWake.Success | Should Be $true
        $cancelWake.Groups['body'].Value | Should Match 'if\s*\(_clipboardMoveAdmission\)\s*\{\s*CompleteClipboardMoveAdmission\(HRESULT_FROM_WIN32\(ERROR_CANCELLED\),\s*false\);\s*return;\s*\}\s*_workerReleased\.store\(true,\s*std::memory_order_release\);\s*_workerReleased\.notify_all\(\);'
        $cutComplete = [regex]::Match($runtime, '(?ms)^void FolderWindow::FileOperationState::Task::CompleteClipboardMoveAdmission\([^)]*\) noexcept\s*\{(?<body>.*?)^\}')
        $cutComplete.Success | Should Be $true
        $cutCompleteBody = $cutComplete.Groups['body'].Value
        # Cancellation may abandon Waiting, but Consuming belongs to the clipboard caller.
        # Both release paths publish their result before waking the worker.
        $cutCompleteBody | Should Match 'expected\s*=\s*barrierInvoked\s*\?\s*ClipboardMovePhase::Consuming\s*:\s*ClipboardMovePhase::Waiting;\s*const\s+ClipboardMovePhase\s+terminal\s*=\s*barrierInvoked\s*\?\s*ClipboardMovePhase::Settled\s*:\s*ClipboardMovePhase::Abandoned;'
        $cutCompleteBody | Should Match 'if\s*\(!\s*_clipboardMovePhase\.compare_exchange_strong\(expected,\s*terminal,\s*std::memory_order_acq_rel\)\)\s*\{\s*return;\s*\}\s*_clipboardMoveConsumptionStatus\.store\(status,\s*std::memory_order_release\);\s*_clipboardMoveConsumed\.store\(consumed,\s*std::memory_order_release\);[\s\S]{0,1000}_workerReleased\.store\(true,\s*std::memory_order_release\);\s*_workerReleased\.notify_all\(\);'
        $runtime | Should Match 'expected\s*=\s*Task::ClipboardMovePhase::Waiting;\s*if\s*\(!\s*task->_clipboardMovePhase\.compare_exchange_strong\(expected,\s*Task::ClipboardMovePhase::Consuming,\s*std::memory_order_acq_rel\)\)\s*return;\s*const\s+HRESULT\s+barrierHr\s*=\s*barrier\(\);[\s\S]{0,600}CompleteClipboardMoveAdmission\(HRESULT_FROM_WIN32\(ERROR_CANCELLED\),\s*barrierHr\s*==\s*S_OK,\s*true\);'
        $fairstream | Should Match 'RunFileOpsPerItemSchedulerFailurePolicySelfTestForSelfTest'
        $fairstream | Should Match 'RunFileOpsWorkerStartGateCancellationSelfTestForSelfTest'
    }

    It 'keeps Curl reader and full-buffer writer waits stop-aware' {
        $curl = Get-RSText -Path 'Plugins\FileSystemCurl\FileSystemCurl.DirectoryOps.cpp'

        $curl | Should Match '_cvReadable\.wait\(lock,\s*\[&\]\(\)\s*noexcept[\s\S]{0,260}_stopping\.load'
        $curl | Should Match '_cvWritable\.wait\(lock,[\s\S]{0,260}_stopping\.load[\s\S]{0,260}_bufferedBytes\s*<\s*_bufferCapacity'
        $curl | Should Match 'reader stopping should wake a consumer blocked in Read and return Cancelled'
        $curl | Should Match 'reader stopping should wake a Curl writer blocked on a full ring buffer'
    }

    It 'isolates the destructive missing-directory hot-reload fixture from the shared settings run' {
        $driver = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'
        $settings = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $driver | Should Match '#include\s+"TestSupport/TestSupport\.Tests\.Runner\.h"'
        $testStart = $settings.IndexOf('[[nodiscard]] bool TestSettingsHotReloadCreatesMissingDirectory')
        $testEnd = $settings.IndexOf('[[nodiscard]] bool TestPaneViewOptionsPreviewRejectsInvalidEmbeddedChildSetOnReuse', $testStart)
        $testStart | Should BeGreaterThan -1
        $testEnd | Should BeGreaterThan $testStart
        $testBlock = $settings.Substring($testStart, $testEnd - $testStart)

        $testBlock | Should Match 'ScopedEnvironmentVariable\s+isolatedRootEnvironment[\s\S]{0,260}kTestRootEnvironmentVariable'
        $testBlock | Should Match 'ScopedEnvironmentVariable\s+isolatedRunEnvironment[\s\S]{0,260}kTestRunIdEnvironmentVariable'
        $testBlock | Should Match 'isolatedRunRoot\s*=\s*isolatedRoot\s*/\s*L"runs"\s*/\s*isolatedRunId'
        $testBlock | Should Match 'cleanupIsolatedRun[\s\S]{0,220}SettingsHotReload::Stop\(\)[\s\S]{0,220}SelfTest::RemoveAll\(isolatedRunRoot\)'
        $testBlock | Should Match 'restoreMainWatcher[\s\S]{0,220}RestoreMainSettingsHotReload\(mainWindow,\s*state\)[\s\S]{0,900}ScopedEnvironmentVariable\s+isolatedRootEnvironment'
    }

    It 'keeps HostServices synchronous marshaling, result-capacity, and connection-secret lifecycle contracts wired' {
        $hostServices = Get-RSText -Path 'RedSalamander\HostServices.cpp'
        $connectionManager = Get-RSText -Path 'RedSalamander\ConnectionManagerWindow.cpp'
        $connectionTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Connections.cpp'

        $hostServices | Should Match 'resultCapacity\s*=\s*result->sizeBytes[\s\S]{0,180}resultCapacity\s*<\s*sizeof\(HostConnectionManagerResult\)[\s\S]{0,180}result->sizeBytes\s*=\s*sizeof\(HostConnectionManagerResult\)'
        $synchronousRoutes = @(
            @{ Message = 'kHostShowPrompt'; Payload = 'PendingPrompt'; Invocation = 'ShowPromptOnUiThread'; Output = 'result' },
            @{ Message = 'kHostShowConnectionManager'; Payload = 'PendingConnectionManager'; Invocation = 'ShowConnectionManagerOnUiThread'; Output = 'result' },
            @{ Message = 'kHostGetConnectionJsonUtf8'; Payload = 'PendingConnectionJson'; Invocation = 'BuildConnectionJsonUtf8'; Output = 'jsonOut' },
            @{ Message = 'kHostGetConnectionSecret'; Payload = 'PendingConnectionSecret'; Invocation = 'GetConnectionSecretOnUiThread'; Output = 'secretOut' },
            @{ Message = 'kHostSetConnectionSecret'; Payload = 'PendingSetConnectionSecret'; Invocation = 'SetConnectionSecretOnUiThread'; Output = '' },
            @{ Message = 'kHostDeleteConnectionSecret'; Payload = 'PendingDeleteConnectionSecret'; Invocation = 'DeleteConnectionSecretOnUiThread'; Output = '' },
            @{ Message = 'kHostPromptConnectionSecret'; Payload = 'PendingConnectionSecret'; Invocation = 'PromptForConnectionSecretOnUiThread'; Output = 'secretOut' },
            @{ Message = 'kHostClearCachedConnectionSecret'; Payload = 'PendingClearConnectionSecretCache'; Invocation = 'ClearCachedConnectionSecretOnUiThread'; Output = '' },
            @{ Message = 'kHostUpgradeFtpAnonymousToPassword'; Payload = 'PendingUpgradeFtpAnonymousToPassword'; Invocation = 'UpgradeFtpAnonymousToPasswordOnUiThread'; Output = '' },
            @{ Message = 'kHostOpenViewer'; Payload = 'PendingOpenViewer'; Invocation = 'OpenViewerWithPlugin'; Output = '' }
        )
        ([regex]::Matches($hostServices, 'SendSynchronousHostPayload\(hostWindow,\s*WndMsg::kHost')).Count | Should Be $synchronousRoutes.Count
        foreach ($route in $synchronousRoutes) {
            $hostServices | Should Match ('SendSynchronousHostPayload\(hostWindow,\s*WndMsg::{0}' -f $route.Message)
            $routePattern = '(?ms)^\s*if\s*\(message\s*==\s*WndMsg::{0}\s*\)\s*\{{.*?(?=^\s*if\s*\(message\s*==\s*WndMsg::|\z)' -f $route.Message
            $routeBlock = [regex]::Match($hostServices, $routePattern).Value
            $routeBlock.Length | Should BeGreaterThan 0
            $routeBlock | Should Match ('TakeMessagePayload<{0}>\(hwnd,\s*message,\s*lParam\)' -f $route.Payload)
            $routeBlock | Should Match $route.Invocation
            $routeBlock | Should Match 'data->dispatchResult'
            $routeBlock | Should Match '\*data->dispatchResult\s*='
            if ($route.Output) {
                $routeBlock | Should Match ('!\s*data->{0}' -f $route.Output)
            }
        }
        $hostServices | Should Not Match 'new\s+SynchronousHostPayloadRegistry'
        $hostServices | Should Match 'GetAncestor\(hostWindow,\s*GA_ROOT\)'
        $connectionManager | Should Match 'g_modalFacadeInstance'
        $connectionTests | Should Match 'host_services_worker_marshaling_and_connection_manager_abi'
        $connectionTests | Should Match 'Rejected HostConnectionManagerResult bytes changed across the ABI boundary'
        $connectionTests | Should Match 'Stale synchronous payload token was not rejected safely'
        $hostWorkerStart = $connectionTests.IndexOf('[[nodiscard]] bool TestHostServicesWorkerMarshalingAndConnectionManagerAbi')
        $hostWorkerEnd = $connectionTests.IndexOf('[[nodiscard]] std::wstring ToUpperInvariantForSelfTest', $hostWorkerStart)
        $hostWorkerStart | Should BeGreaterThan -1
        $hostWorkerEnd | Should BeGreaterThan $hostWorkerStart
        $hostWorkerBlock = $connectionTests.Substring($hostWorkerStart, $hostWorkerEnd - $hostWorkerStart)
        $hostWorkerBlock | Should Match 'PrepareMainWindowForIsolatedUiCase\(mainWindow,\s*state,\s*L"host-services worker-thread marshaling proof"\)'
        $hostWorkerBlock | Should Match 'PostMessageW\(run\.overlay,\s*WM_KEYDOWN,\s*closeKey'
        $hostWorkerBlock | Should Match 'PostMessageW\(run\.overlay,\s*WM_KEYUP,\s*closeKey'
        $hostWorkerBlock | Should Not Match 'SendMessageW\(run\.overlay'
        ($hostWorkerBlock | Select-String -Pattern 'std::jthread\s+automation' -AllMatches).Matches.Count | Should Be 2
        $hostWorkerBlock | Should Match 'cancelOutstandingUi\(\);[\s\S]{0,260}?recoveryDeadline[\s\S]{0,700}?did not stop during \{\} after cancellation recovery'
        ($hostWorkerBlock | Select-String -Pattern 'recoverySent\s*=\s*true' -AllMatches).Matches.Count | Should Be 2
        $hostWorkerBlock | Should Match 'PostMessageW\(window,\s*WM_COMMAND,\s*MAKEWPARAM\(IDCANCEL,\s*0\),\s*0\)[\s\S]{0,1300}?Connection Manager required cancellation recovery'
        $hostWorkerBlock | Should Match 'waitForWorker\(run\.completed,\s*operation,[\s\S]{0,500}?IDCANCEL[\s\S]{0,180}?caller\.join\(\)'

        $hostServices | Should Match 'HRESULT STDMETHODCALLTYPE GetConnectionJsonUtf8[\s\S]{0,700}if\s*\(\s*!\s*hostWindow\s*\)[\s\S]{0,120}ERROR_INVALID_WINDOW_HANDLE'
        $hostServices | Should Match 'HRESULT STDMETHODCALLTYPE GetConnectionSecret[\s\S]{0,760}if\s*\(\s*!\s*hostWindow\s*\)[\s\S]{0,120}ERROR_INVALID_WINDOW_HANDLE'
        $hostServices | Should Match 'HRESULT STDMETHODCALLTYPE SetConnectionSecret[\s\S]{0,620}if\s*\(\s*!\s*hostWindow\s*\)[\s\S]{0,120}ERROR_INVALID_WINDOW_HANDLE'
        $hostServices | Should Match 'HRESULT STDMETHODCALLTYPE DeleteConnectionSecret[\s\S]{0,520}if\s*\(\s*!\s*hostWindow\s*\)[\s\S]{0,120}ERROR_INVALID_WINDOW_HANDLE'
        $hostServices | Should Match 'HRESULT STDMETHODCALLTYPE ClearCachedConnectionSecret[\s\S]{0,520}if\s*\(\s*!\s*hostWindow\s*\)[\s\S]{0,120}ERROR_INVALID_WINDOW_HANDLE'

        $hostServices | Should Match 'HRESULT HostServices::SetConnectionSecretOnUiThread[\s\S]{0,220}EnsureHostUiThreadReady\(\)'
        $hostServices | Should Match 'SessionSecretEntry&\s+entry\s*=\s*\(\*sessionMap\)\[profile->id\][\s\S]{0,2400}SaveGenericCredential\(targetName,\s*profile->userName,\s*secretView\)'
        $hostServices | Should Match 'entry\.present\s*=\s*false[\s\S]{0,1800}DeleteGenericCredential\(targetName\)[\s\S]{0,360}if\s*\(\s*FAILED\(deleteHr\)'
        $hostServices | Should Match 'SetQuickConnectSecret\(secretKind,\s*secretView\)[\s\S]{0,460}SessionSecretEntry&\s+entry\s*=\s*\(\*sessionMap\)\[profile->id\]'
    }

    It 'keeps bounded registry strings and canonical WSL discovery wired through Common' {
        $registryHeader = Get-RSText -Path 'Common\RegistryUtils.h'
        $registry = Get-RSText -Path 'Common\RegistryUtils.cpp'
        $catalog = Get-RSText -Path 'Common\WslDistributionCatalog.cpp'
        $hostCatalog = Get-RSText -Path 'RedSalamander\WSLDistro.cpp'
        $pluginMenu = Get-RSText -Path 'Plugins\FileSystem\FileSystem.Menu.cpp'
        $shellCommands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'
        $contracts = Get-RSText -Path 'Tests\PluginContractTests\PluginContract.Tests.Runner.cpp'

        $registryHeader | Should Match 'kDefaultMaxStringBytes'
        $registryHeader | Should Match 'kDefaultMaxReadAttempts'
        $registryHeader | Should Match 'bounded policy adapter, not a replacement for wil::reg'
        $registry | Should Match 'queriedByteCount\s*%\s*sizeof\(wchar_t\)'
        $registry | Should Match 'readStatus\s*==\s*ERROR_MORE_DATA[\s\S]{0,80}continue'
        $registry | Should Match 'readByteCount\s*!=\s*queriedByteCount[\s\S]{0,80}continue'
        $catalog | Should Match 'kMaximumDistributionSubkeys'
        $catalog | Should Match 'wsl\.catalog\.enumerate_us'
        $catalog | Should Match 'wil::reg::open_unique_key_nothrow'
        $catalog | Should Match 'wil::reg::get_value_dword_nothrow'
        $catalog | Should Match 'Registry::ReadBoundedStringValue\(distributionKey\.get\(\),\s*L"DistributionName"\)'
        $catalog | Should Match 'Registry::ReadBoundedStringValue\(distributionKey\.get\(\),\s*L"BasePath"\)'
        $hostCatalog | Should Match 'Common::Wsl::EnumerateDistributions\(\)'
        $pluginMenu | Should Match 'Common::Wsl::EnumerateDistributions\(\)'
        $pluginMenu | Should Not Match 'RegQueryValueExW'
        $shellCommands | Should Match 'Common::Registry::ReadBoundedStringValue'
        $shellCommands | Should Not Match 'std::optional<std::wstring>\s+ReadRegistryStringValue'
        $contracts | Should Match 'TestRegistryAndWslCatalogContracts'
        $contracts | Should Match '--registry-wsl-catalog'
        $contracts | Should Match 'bounded registry reader retries a value that grows between reads'
        $contracts | Should Match 'canonical WSL catalog excludes utility and malformed subkeys'
    }

    It 'keeps RedConfigure rectangular paste bound to visible row and culture identities' {
        $sessionHeader = Get-RSText -Path 'RedConfigure\RedConfigureSession.h'
        $session = Get-RSText -Path 'RedConfigure\RedConfigureSession.cpp'
        $workflow = Get-RSText -Path 'RedConfigure\RedConfigureWorkflow.cpp'
        $root = Get-RSText -Path 'RedConfigure\RedConfigureRoot.cpp'
        $tests = Get-RSText -Path 'Tests\RedConfigureTests\RedConfigure.Tests.Runner.cpp'

        $sessionHeader | Should Match 'ApplyClipboardMatrix\(std::span<const LocalizationReviewRowIdentity>\s+destinationRows'
        $sessionHeader | Should Not Match 'ApplyClipboardMatrix\(size_t\s+startRow'
        $workflow | Should Match 'BuildLocalizationClipboardPasteTarget'
        $workflow | Should Match 'target\.destinationRows\.push_back\(\{\.ownerName\s*=\s*sourceRow\.ownerName,\s*\.id\s*=\s*sourceRow\.id\}\)'
        $root | Should Match 'orderedCultures\s*=\s*_languageColumns\.GetOrderedCultures\(\)'
        $root | Should Match 'BuildLocalizationClipboardPasteTarget\([\s\S]{0,240}_localizationReviewViewRows[\s\S]{0,160}orderedCultures'
        $session | Should Match 'std::vector<PreparedCell>\s+preparedCells[\s\S]{0,2600}validation\.status\s*!=\s*Localization::PlaceholderStatus::Ok[\s\S]{0,500}RecordUndoSnapshot\(\)'
        $tests | Should Match 'TestLocalizationClipboardPasteUsesVisibleIdentitiesAtomically'
        $tests | Should Match 'stored culture order fr-FR, de-DE, ja-JP'
        $tests | Should Match 'non-contiguous filtered/sorted visible row identity order'
        $tests | Should Match 'One invalid placeholder should reject the complete rectangle'
        $tests | Should Match 'rectangle crossing a hidden culture should fail without partial application'
        $tests | Should Match 'const\s+RedConfigure::LocalizationReviewRowIdentity\s+appHelloIdentity\s*\{[\s\S]{0,180}\.ownerName\s*=\s*appHello->ownerName,[\s\S]{0,100}\.id\s*=\s*appHello->id'
        $tests | Should Match 'clipboardRows\s*=\s*\{[\s\S]{0,120}appHelloIdentity'
        $tests | Should Not Match 'clipboardRows\s*=\s*\{[\s\S]{0,160}appHello->'
    }

    It 'keeps Riptide test-credibility gaps closed' {
        $fairstream = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Fairstream.cpp'
        $popup = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.Popup.cpp'
        $popupHeader = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.Popup.h'
        $selfTest = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'

        $fairstream | Should Match 'shouldOverwriteConflict'
        $fairstream | Should Match 'Task::ConflictAction::Overwrite'
        $fairstream | Should Match 'Task::ConflictAction::Skip'
        $fairstream | Should Match 'kSourceBytes'
        $fairstream | Should Match 'kDestinationBytes'
        $fairstream | Should Not Match 'after four skips'

        $popupHeader | Should Match 'DebugBuildFileOperationsGraphFairnessHistorySnapshot'
        $popup | Should Match 'DebugBuildFileOperationsGraphFairnessHistorySnapshot'
        $popup | Should Match 'PopulateGraphHueDebugSummary'
        $fairstream | Should Match 'shape=4-equal-streams-deterministic-history'
        $fairstream | Should Not Match 'ShowWindow\(popup,\s*SW_SHOWNOACTIVATE\)'
        $fairstream | Should Not Match 'shape=4-equal-streams-live-history'

        $selfTest | Should Match 'TryReadPerfMetricSamples'
        $selfTest | Should Match 'fairstreamSaturationDispatchMetricBaseline'
        $selfTest | Should Match 'fairstreamSaturationMaxDistinctInFlightTrees'
        $fairstream | Should Match 'FileOps\.CopyRecursiveParallel\.WorkItemDispatches'
        $fairstream | Should Match 'fairstreamSaturationDispatchMetricBaseline'
        $fairstream | Should Match 'fairstreamSaturationMaxDistinctInFlightTrees'
        $fairstream | Should Match 'Fairstream_SaturationConcurrentCopiesMakeProgress[\s\S]*copyMoveMaxConcurrency":4'
        $fairstream | Should Match 'distinct source trees'
        $fairstream | Should Match 'robust dispatch'
    }

    It 'keeps focus-independent GUI coverage behind the shared no-activation guard' {
        $guard = Get-RSText -Path 'Common\Common.Tests.WindowActivationGuard.h'
        $app = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $viewerPe = Get-RSText -Path 'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp'
        $viewerSqlite = Get-RSText -Path 'Tests\ViewerSqliteTests\ViewerSqlite.Tests.Runner.cpp'

        $guard | Should Match 'SetWindowsHookExW\(WH_CBT'
        $guard | Should Match 'HCBT_CREATEWND[\s\S]{0,500}WS_EX_NOACTIVATE'
        $guard | Should Match 'HCBT_ACTIVATE[\s\S]{0,250}return 1;'
        $guard | Should Match 'HCBT_SETFOCUS[\s\S]{0,250}return 1;'

        $app | Should Match 'selectedSafeSuite\s*=\s*hasArg\(L"--compare-selftest"\)\s*\|\|\s*hasArg\(L"--fileops-selftest"\)'
        $app | Should Match 'selectedFocusSuite\s*=\s*hasArg\(L"--selftest"\)\s*\|\|\s*\(hasArg\(L"--commands-selftest"\)\s*&&\s*! selectedNoActivationCommandsCase\)'
        $app | Should Match 'selectedSafeSuite\s*&&\s*!\s*selectedFocusSuite[\s\S]{0,250}selfTestActivationBlocker\.Start\(\)'


        $viewerPe | Should Match 'enum class TestDesktopInteraction[\s\S]{0,200}Noninteractive[\s\S]{0,100}RequiresActivation'
        $viewerPe | Should Match 'desktopInteraction\s*==\s*TestDesktopInteraction::Noninteractive[\s\S]{0,150}--no-activate'
        $viewerSqlite | Should Match 'if \(shouldRun\(kTabTraversalTestName,[\s\S]{0,250}activationBlocker\.Stop\(\)'
    }

    It 'routes application foreground requests through the cooperative no-activation policy' {
        $productionSources = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'RedSalamander') -Recurse -File -Filter *.cpp |
                Where-Object { $_.FullName -notmatch '\\SelfTest\\|\.Tests\.' })
        $directRequests = @($productionSources | Select-String -Pattern '\bSetForegroundWindow\s*\(')
        $directRequests | Should BeNullOrEmpty
        $cooperativeRequests = @($productionSources | Select-String -Pattern 'Common::RequestForegroundWindow\s*\(')
        $cooperativeRequests.Count | Should BeGreaterThan 0
    }

    It 'keeps new native focus calls inside reviewed focus-sensitive test adapters' {
        $reviewedFocusFiles = @(
            'Tests\ProductUiTests\ProductUi.Tests.Runner.cpp',
            'Tests\PerformanceTests2\Performance.Tests.FolderViewInternal.Access.h',
            # TryActivateOwnedWindow: the shared foreground-queue activation adapter
            # documented in Specs/Core/Core_SharedHelpers.md.
            'Tests\TestSupport\TestSupport.Tests.DirectedSelfTestInputWarning.h',
            'Tests\ViewerPETests\ViewerPE.Tests.Runner.cpp',
            'Tests\ViewerSqliteTests\ViewerSqlite.Tests.Runner.cpp'
        )
        $focusPattern = '\b(?:SetForegroundWindow|RequestForegroundWindow|SetActiveWindow|SetFocus|BringWindowToTop|SwitchToThisWindow)\s*\('
        $unexpected = @(Get-ChildItem -Path (Join-Path $repoRoot 'Tests') -Recurse -File -Include *.cpp,*.h |
                Select-String -Pattern $focusPattern |
                Where-Object {
                    $relative = [IO.Path]::GetRelativePath($repoRoot, $_.Path)
                    $relative -notin $reviewedFocusFiles
                } |
                ForEach-Object { "$( [IO.Path]::GetRelativePath($repoRoot, $_.Path) ):$($_.LineNumber)" })
        $unexpected | Should BeNullOrEmpty

        foreach ($safeRoot in @('RedSalamander\SelfTest\CompareDirectories', 'RedSalamander\SelfTest\FileOperations')) {
            $safeSource = (Get-ChildItem -Path (Join-Path $repoRoot $safeRoot) -Recurse -File -Include *.cpp,*.h |
                    ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw }) -join "`n"
            $safeSource | Should Not Match $focusPattern
        }
    }

    It 'stops File Operations interaction immediately when foreground activation fails' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.FileOps.cpp'
        $activations = [regex]::Matches($source, 'state\.Require\(DirectedSelfTestInputWarning::TryActivateOwnedWindow[\s\S]*?;')
        $activations.Count | Should BeGreaterThan 0
        foreach ($activation in $activations) {
            $after = $source.Substring($activation.Index + $activation.Length)
            $prefixStart = [Math]::Max(0, $activation.Index - 24)
            $prefix = $source.Substring($prefixStart, $activation.Index - $prefixStart)
            $guardedAfter = $after -match '^\s*if\s*\(\s*!\s*state\.failure\.empty\(\)\s*\)\s*return(?:\s+false)?;'
            $guardedInline = $prefix -match 'if\s*\(\s*!\s*$' -and $activation.Value -match '\)\s*return(?:\s+false)?;\s*$'
            ($guardedAfter -or $guardedInline) | Should Be $true
        }
    }

    It 'keeps MainMenuBarHost HWND teardown inside the DxUi host lifetime' {
        $source = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $classMatch = [regex]::Match($source, 'class\s+MainMenuBarHost\s+final[\s\S]*?\n\};')
        $classMatch.Success | Should Be $true
        $body = $classMatch.Value

        $body | Should Match '~MainMenuBarHost\(\)\s+noexcept[\s\S]{0,80}Destroy\(\);'
        $body | Should Match 'void\s+OnNcDestroy\(HWND\s+hwnd\)\s+noexcept[\s\S]*?_hwnd\.release\(\)'
        $body | Should Match 'SetWindowLongPtrW\(hwnd,\s*GWLP_USERDATA,\s*0\)'

        $hostIndex = $body.IndexOf('DxUi::WindowHost _host;')
        $hwndIndex = $body.IndexOf('wil::unique_hwnd _hwnd;')
        ($hostIndex -ge 0) | Should Be $true
        ($hwndIndex -ge 0) | Should Be $true
        ($hostIndex -lt $hwndIndex) | Should Be $true
    }

    It 'serializes build and test artifacts and contains every shared process launch tree' {
        $artifactLock = Get-RSText -Path 'Tools\Modules\Build\ArtifactOperationLock.psm1'
        $build = Get-RSText -Path 'build.ps1'
        $runner = Get-RSText -Path 'Tools\Run-AllTests.ps1'
        $environment = Get-RSText -Path 'Tools\Modules\Build\SanitizedEnvironment.psm1'
        $streaming = Get-RSText -Path 'Tools\Modules\Build\ProcessStreaming.psm1'
        $sanitizedMsbuild = Get-RSText -Path 'Tools\Invoke-SanitizedMsbuild.ps1'
        $deploymentTest = Get-RSText -Path 'Tools\Tests\RedSalamanderPluginDeployment.Tests.ps1'
        $vcpkgInstall = Get-RSText -Path 'vcpkg-install.ps1'

        $artifactLock | Should Match 'artifact-operation\.lock'
        $artifactLock | Should Match '\[System\.IO\.FileShare\]::None'
        $artifactLock | Should Match 'red-salamander\.artifact-operation-lock\.v1'
        $artifactLock | Should Match 'artifact-operation-owner\.json'
        $artifactLock | Should Match '\[System\.IO\.File\]::Replace\(\$temporaryPath, \$metadataPath, \$backupPath\)'
        $artifactLock | Should Match 'owner_pid = \$PID'
        $artifactLock | Should Match 'owner_process_start_utc_ticks = \$OwnerProcessStartUtcTicks'
        $artifactLock | Should Match 'operation = \$Operation'
        $artifactLock | Should Match 'started_utc = \$StartedUtc'
        $artifactLock | Should Match 'REDSALAMANDER_ARTIFACT_OPERATION_TOKEN'
        $artifactLock | Should Match 'OwnerManagedThreadId -eq \$managedThreadId'
        $artifactLock | Should Match 'REDSALAMANDER_ARTIFACT_DELEGATION_READY_EVENT'
        $artifactLock | Should Match 'Get-RSImmediateParentProcessId -ProcessId \$PID'
        $artifactLock | Should Match 'IsCurrentProcessInJob\(\)'
        $artifactLock | Should Match 'ActiveDelegations\.Count -gt 0'
        $artifactLock | Should Match 'artifact-operation-contaminated\.json'
        $artifactLock | Should Match "Name='MSBuild\.exe' OR Name='cl\.exe' OR Name='link\.exe' OR Name='vcpkg\.exe'"
        $artifactLock | Should Match "'profile\|platform=\{0\}\|configuration=\{1\}'"
        $artifactLock | Should Match "'shared-dependency\|platform=\{0\}'"
        $artifactLock | Should Match "'\.build\\vcpkg_installed\\\{0\}' -f \x24platformSlug"
        $artifactLock | Should Match "'\.build\\vcpkg_install_staging\\\{0\}' -f \x24triplet"
        $artifactLock | Should Match "'packaging'"
        $artifactLock | Should Match 'owner_process_path = '
        $artifactLock | Should Match 'AllowRepositoryScope'

        $buildLockIndex = $build.IndexOf('Enter-RSArtifactOperationLock')
        $buildProcessPreflightIndex = $build.IndexOf('Assert-BuildOutputProcessNotRunning -ProcessName')
        $buildLockIndex | Should BeGreaterThan -1
        $buildProcessPreflightIndex | Should BeGreaterThan $buildLockIndex
        $build | Should Match 'Assert-BuildOutputProcessNotRunning[\s\S]*?It was not terminated because it is not proven to belong to this operation'
        $build | Should Not Match 'function Assert-BuildOutputProcessNotRunning[\s\S]*?Stop-Process'
        $build | Should Match 'coordination''\] = ''shared-dependency'''
        $build | Should Match 'coordination''\] = ''packaging'''
        $build | Should Match 'Assert-RSNoResidualArtifactToolProcesses[\s\S]*?-Scope \$sharedDependencyScope'
        $build | Should Match 'finally\s*\{\s*Exit-RSArtifactOperationLock -Lock \$artifactOperationLock'

        $runnerLockIndex = $runner.IndexOf('Enter-RSArtifactOperationLock')
        $runnerContextIndex = $runner.IndexOf('$testRunContext = New-RSTestRunContext')
        $runnerBuildIndex = $runner.IndexOf('& $buildScript @buildArgs')
        # Sandbox planning is independent of profile artifacts. The native writer
        # still requires admission before it can run or mutate those artifacts.
        $runnerLockIndex | Should BeGreaterThan -1
        $runnerContextIndex | Should BeGreaterThan -1
        $runnerLockIndex | Should BeGreaterThan $runnerContextIndex
        $runnerBuildIndex | Should BeGreaterThan $runnerLockIndex
        $runner | Should Match 'Assert-RSNoResidualArtifactToolProcesses[\s\S]*?-Scope \$artifactOperationScope'
        $runner | Should Match 'SetThreadExecutionState\(\$executionState\)'
        $runner | Should Match 'ES_CONTINUOUS \| ES_SYSTEM_REQUIRED \| ES_DISPLAY_REQUIRED'
        $runner | Should Match "ToUInt32\('80000003', 16\)"
        $runner | Should Match 'Local\\RedSalamander\.InteractiveTestRun\.v1'
        $runner | Should Match 'WaitOne\(\[TimeSpan\]::FromHours\(3\)\)'
        $runner | Should Match 'catch \[System\.Threading\.AbandonedMutexException\]'
        $runner | Should Match 'ReleaseMutex\(\)'
        $runner | Should Match 'function Invoke-RSInteractiveDesktopOperation[\s\S]*?WaitOne\([\s\S]*?& \$Operation[\s\S]*?finally[\s\S]*?ReleaseMutex\(\)'
        ([regex]::Matches($runner, 'Local\\RedSalamander\.InteractiveTestRun\.v1')).Count | Should Be 1

        $environment | Should Match 'JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE|JobObjectLimitKillOnJobClose'
        $environment | Should Match 'ProcThreadAttributeJobList'
        $environment | Should Match 'ProcThreadAttributeHandleList'
        $environment | Should Match 'UpdateAttribute\(attributeList,\s*ProcThreadAttributeJobList'
        ([regex]::Matches($environment, 'new FileStream\((?:parentInput|parentOutput|parentError),\s*FileAccess\.(?:Write|Read),\s*4096,\s*false\)')).Count | Should Be 3
        $jobAttributeIndex = $environment.IndexOf('UpdateAttribute(attributeList, ProcThreadAttributeJobList')
        $createProcessIndex = $environment.IndexOf('if (!CreateProcessW(')
        $jobAttributeIndex | Should BeGreaterThan -1
        $createProcessIndex | Should BeGreaterThan $jobAttributeIndex
        $environment | Should Match 'IsProcessInJob'
        $environment | Should Match 'function Start-RSContainedProcess'
        $environment | Should Match '\[RedSalamander\.Tooling\.ContainedProcess\]::Start\(\$ProcessStartInfo,\s*\$commandLine\)'
        $environment | Should Match 'Start-RSContainedProcess -ProcessStartInfo \$psi -DelegateArtifactOperation'
        $environment | Should Not Match '\.Start\(\)[\s\S]{0,240}AssignProcessToJobObject'
        $streaming | Should Match '\$process = Start-RSContainedProcess[\s\S]{0,120}-ProcessStartInfo \$psi'
        $streaming | Should Match '-DelegateArtifactOperation:\$DelegateArtifactOperation'
        $streaming | Should Match '\$OutputDrainTimeoutMilliseconds'
        $streaming | Should Match 'Close-RSContainedProcess -Process \$process'
        $runner | Should Match 'function Invoke-RSSelfTestCaseList[\s\S]*?Start-RSContainedProcess -ProcessStartInfo \$startInfo'
        $runner | Should Match 'function Invoke-RSSelfTestProcess[\s\S]*?Start-RSContainedProcess -ProcessStartInfo \$startInfo'
        $sanitizedMsbuild | Should Match '(?s)\$exitCode = Invoke-RSStreamingProcess\s+`\s*-FilePath \$resolvedMsbuildPath\s+`\s*-Arguments \$MSBuildArguments\s+`\s*-DelegateArtifactOperation\s+`\s*-WorkingDirectory \$repoRoot'
        $sanitizedMsbuild | Should Match 'Modules\\Build\\ProcessStreaming\.psm1'
        $sanitizedMsbuild | Should Match 'Import-Module \$processStreamingModule -ErrorAction Stop'
        $sanitizedMsbuild | Should Not Match '\$exitCode = Invoke-RSProcess\b'
        $sanitizedMsbuild | Should Match 'Enter-RSArtifactOperationLock[\s\S]*?finally\s*\{\s*Exit-RSArtifactOperationLock'
        $sanitizedMsbuild | Should Match 'coordination''\] = ''shared-dependency'''
        $sanitizedMsbuild | Should Match 'Get-RSMSBuildPropertyValue[\s\S]*?-Name ''Configuration'''
        $sanitizedMsbuild | Should Match 'Get-RSMSBuildPropertyValue[\s\S]*?-Name ''Platform'''
        $vcpkgInstall | Should Match '(?s)\$vcpkgExitCode = Invoke-RSStreamingProcess\s+`\s*-FilePath \$vcpkgExePath\s+`\s*-Arguments \$vcpkgArguments\s+`\s*-DelegateArtifactOperation\s+`\s*-WorkingDirectory \$repoRoot'
        $vcpkgInstall | Should Match 'Import-Module \(Join-Path \$PSScriptRoot "Tools\\Modules\\Build\\ProcessStreaming\.psm1"\) -ErrorAction Stop'
        $vcpkgInstall | Should Not Match '\$vcpkgExitCode = Invoke-RSProcess\b'
        $vcpkgInstall | Should Match "coordination = 'shared-dependency'"
        $vcpkgInstall | Should Match 'Resolve-RSVcpkgSafeChildPath -Root \$installBaseRoot -Child \$platformScopeName'
        $vcpkgInstall | Should Match 'Assert-RSNoResidualArtifactToolProcesses[\s\S]*?-Scope \$sharedDependencyScope'
        $deploymentTest | Should Match 'Invoke-RSStreamingProcess[\s\S]*?-DelegateArtifactOperation'
        $deploymentTest | Should Match '-TimeoutMilliseconds \(60 \* 60 \* 1000\)'
        $deploymentTest | Should Match '-OutputDrainTimeoutMilliseconds 5000'
        $deploymentTest | Should Not Match 'ReadToEndAsync|\.Result'
        $deploymentTest | Should Match 'Enter-RSArtifactOperationLock[\s\S]*?AfterAll[\s\S]*?Exit-RSArtifactOperationLock'
    }

    It 'keeps all DxUi source Git queries on the captured no-window boundary without write delegation' {
        $source = Get-RSText 'Tools/Modules/Build/DxUiDependency.psm1'
        # AST command names plus narrow helper-shape checks protect this reviewed
        # module. This is not a general proof of arbitrary dynamic invocation.
        $valid = { param($body)
            $tokens = $null; $errors = $null
            $ast = [Management.Automation.Language.Parser]::ParseInput($body, [ref]$tokens, [ref]$errors)
            $commands = @($ast.FindAll({ param($node) $node -is [Management.Automation.Language.CommandAst] }, $true))
            $bareGit = @($commands | Where-Object { $_.GetCommandName() -imatch '(^|[\\/])git(?:\.exe)?$' })
            $captures = @($commands | Where-Object { $_.GetCommandName() -ceq 'Invoke-RSDxUiSourceGitCapture' })
            $helper = @($ast.FindAll({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -ceq 'Invoke-RSDxUiSourceGitCapture' }, $true))
            if ($errors.Count -ne 0 -or $bareGit.Count -ne 0 -or $captures.Count -ne 4 -or $helper.Count -ne 1) { return $false }
            $captureText = $helper[0].Body.Extent.Text
            $backend = @($ast.FindAll({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -ceq 'Invoke-RSDxUiReadOnlyCapture' }, $true))
            if ($backend.Count -ne 1) { return $false }
            $backendText = $backend[0].Body.Extent.Text
            return $captureText -match 'Get-Command git -CommandType Application -ErrorAction Stop \| Select-Object -First 1' -and
                $captureText -match 'Invoke-RSDxUiReadOnlyCapture -WorkingDirectory \$WorkingDirectory -FilePath \$gitPath -Arguments \$Arguments' -and
                $backendText -match 'Invoke-RSCapturedProcess -WorkingDirectory \$WorkingDirectory -FilePath \$FilePath -Arguments \$Arguments' -and
                $backendText -notmatch 'DelegateArtifactOperation|Write-Host|2>&1' -and
                ([regex]::Matches($body, "'--no-optional-locks', 'status', '--porcelain', '--untracked-files=normal'").Count -eq 2)
        }
        (& $valid $source) | Should Be $true
        $unsafe = $source.Replace("Invoke-RSDxUiSourceGitCapture -WorkingDirectory `$RepoRoot -Arguments @('-C', `$source, 'rev-parse', 'HEAD')", "& git -C `$source rev-parse HEAD")
        ($unsafe -cne $source) | Should Be $true
        (& $valid $unsafe) | Should Be $false
        (& $valid ($source.Replace('Invoke-RSCapturedProcess -WorkingDirectory', 'Invoke-RSCapturedProcess -DelegateArtifactOperation -WorkingDirectory'))) | Should Be $false
        (& $valid ($source.Replace("'--no-optional-locks', 'status'", "'status'"))) | Should Be $false
    }

    It 'keeps the background console probe read-only and preflights windowless captured flags before launch' {
        $source=Get-RSText 'Tools/Tests/ProcessStreaming.Tests.ps1'
        $type=[regex]::Match($source,'(?ms)^public static class BackgroundBuildConsoleObservation\s*\{.*?^\}')
        $type.Success|Should Be $true
        $valid={param($body)
            $calls=@([regex]::Matches($body,'\b(?<name>[A-Za-z_]\w*)\s*\(')|ForEach-Object{$_.Groups['name'].Value})
            @($calls|Where-Object{$_ -cnotin @('DllImport','GetConsoleWindow','GetConsoleProcessList','GetStdHandle','GetFileType')}).Count -eq 0 -and
            ([regex]::Matches($body,'DllImport\("kernel32\.dll"').Count -eq 4) -and
            ([regex]::Matches($body,'public static extern').Count -eq 4)
        }
        (& $valid $type.Value)|Should Be $true
        (& $valid ($type.Value.Replace('GetFileType','AllocConsole')))|Should Be $false
        (& $valid ($type.Value.Replace('GetFileType','SetForegroundWindow')))|Should Be $false
        $preflight=[regex]::Match($source,'(?s)if \(\$ProcessStartInfo.UseShellExecute -or -not \$ProcessStartInfo.CreateNoWindow -or\s*-not \$ProcessStartInfo.RedirectStandardOutput -or -not \$ProcessStartInfo.RedirectStandardError\)\s*\{\s*throw ''Refusing unsafe console-policy fixture launch\.'';?\s*\}')
        $preflight.Success|Should Be $true
        $launch=$source.IndexOf('$owned = & $starter -ProcessStartInfo $ProcessStartInfo -DelegateArtifactOperation:$DelegateArtifactOperation',[StringComparison]::Ordinal)
        $launch|Should BeGreaterThan ($preflight.Index+$preflight.Length)
        $source|Should Match '\$canonical.ExportedFunctions\[''Start-RSContainedProcess''\]'
        $source|Should Match 'console_window \| Should Be 0'
        $source|Should Not Match 'console_process_count \| Should Be 0'
    }

    It 'keeps IronLedger FolderView data-integrity guards wired' {
        $dragDrop = Get-RSText -Path 'RedSalamander\FolderView.DragDrop.cpp'
        $fileOps = Get-RSText -Path 'RedSalamander\FolderView.FileOps.cpp'
        $interaction = Get-RSText -Path 'RedSalamander\FolderView.Interaction.cpp'
        $menus = Get-RSText -Path 'RedSalamander\FolderView.Menus.cpp'
        $enumeration = Get-RSText -Path 'RedSalamander\FolderView.Enumeration.cpp'
        $rendering = Get-RSText -Path 'RedSalamander\FolderView.Rendering.cpp'
        $folderWindowFileOps = Get-RSText -Path 'RedSalamander\FolderWindow.FileOperations.cpp'

        $dragDrop | Should Match 'ScreenToClient\(_owner\.GetHWND\(\),\s*&clientPoint\)'
        $dragDrop | Should Match '!\s*IsCurrentFolderEnumerated\(\)[\s\S]{0,120}DRAGDROP_S_CANCEL'
        $dragDrop | Should Match 'HitTest\(clientPoint\)[\s\S]{0,240}GetItemFullPath'
        $dragDrop | Should Match 'header->pathCount\s*>\s*kMaxDropPathCount'
        $dragDrop | Should Match 'GlobalSize\(medium\.hGlobal\)[\s\S]{0,700}dropFiles->pFiles\s*>\s*bytesAvailable'
        $dragDrop | Should Match 'DragQueryFileW\(drop,\s*0xFFFFFFFFu'
        $dragDrop | Should Match 'IsSameOrDescendantPath\(normalizedSource\.native\(\),\s*normalizedDestination\.native\(\)\)'
        $dragDrop | Should Match 'effect\s*==\s*DROPEFFECT_MOVE\s*&&\s*!\s*internalDrop[\s\S]{0,360}reportedEffect\s*=\s*DROPEFFECT_COPY'
        $dragDrop | Should Match '\*performedEffect\s*=\s*reportedEffect'

        $fileOps | Should Match 'totalChars\s*>\s*\(\(std::numeric_limits<size_t>::max\)\(\)\s*-\s*sizeof\(DROPFILES\)\)\s*/\s*sizeof\(wchar_t\)'
        $fileOps | Should Match 'fileCount\s*>\s*kMaxClipboardDropPaths'
        $fileOps | Should Match '!\s*IsCurrentFolderEnumerated\(\)'
        $fileOps | Should Match 'ConsumeMoveClipboardForAdmission'
        $fileOps | Should Match 'request\.moveClipboardSequence\s*=\s*clipboardSequenceNumber'
        $fileOps | Should Not Match 'request\.completionCallback[\s\S]{0,420}InvalidateMoveClipboardAfterVerifiedCompletion'

        $interaction | Should Match '!\s*_items\[hitIndex\]\.selected[\s\S]{0,100}SelectSingle\(hitIndex\)'
        $leftButtonDown = [regex]::Match(
            $interaction,
            '(?s)void\s+FolderView::OnLButtonDown\(.*?(?=\r?\nvoid\s+FolderView::)').Value
        $leftButtonDown.Length | Should BeGreaterThan 0
        $leftButtonDown | Should Not Match 'void\s+FolderView::OnMButtonDown'
        # I63 slice A: the pane state is read before the press takes the focus, and a press in the pane
        # that was not active keeps its selection (no SelectSingle, no ClearSelection).
        $focusCapture = [regex]::Match($leftButtonDown,
            'const\s+bool\s+activating\s*=\s*!\s*_paneFocused;\s*SetFocus\(_hWnd\.get\(\)\);\s*DisarmPotentialDrag\(\);')
        $blockingOverlayReturn = [regex]::Match($leftButtonDown, 'if\s*\(hasOverlay\s*&&\s*overlay\.blocksInput\)\s*return;')
        $itemHit = [regex]::Match($leftButtonDown, 'const\s+auto\s+hit\s*=\s*HitTest\(pt\);')
        $focusCapture.Success | Should Be $true
        $blockingOverlayReturn.Success | Should Be $true
        $itemHit.Success | Should Be $true
        # BUG06 keeps the reviewed overlay close/cancel path ahead of item input.
        # Focus state is captured first; a blocking overlay must return before hit testing.
        ($focusCapture.Index + $focusCapture.Length) | Should BeLessThan $blockingOverlayReturn.Index
        ($blockingOverlayReturn.Index + $blockingOverlayReturn.Length) | Should BeLessThan $itemHit.Index
        # The index is read once through value(); the optional is not dereferenced with '*'.
        $leftButtonDown | Should Match 'if\s*\(hit\.has_value\(\)\)\s*\{\s*const\s+size_t\s+hitIndex\s*=\s*hit\.value\(\);'
        $leftButtonDown | Should Not Match '\*hit\b'
        $leftButtonDown | Should Match 'if\s*\(\s*!\s*activating\s*&&\s*!\s*_items\[hitIndex\]\.selected\s*\)\s*\{\s*SelectSingle\(hitIndex\);'
        $leftButtonDown | Should Match 'else\s+if\s*\(\s*!\s*activating\s*\)\s*\{\s*ClearSelection\(\);\s*_anchorIndex\s*=\s*_focusedIndex\s*<\s*_items\.size\(\)\s*\?\s*_focusedIndex\s*:\s*static_cast<size_t>\(-1\);\s*\}'
        $leftButtonDown | Should Not Match '_focusedIndex\s*=\s*static_cast<size_t>\(-1\)'
        $menus | Should Match 'selectionTargetSnapshot\s*=\s*allowItemTarget\s*\?\s*GetSelectedOrFocusedDisplayNames\(\)\s*:\s*std::vector<std::wstring>\{\}'
        $menus | Should Match 'currentTargetSnapshot\s*=\s*allowItemTarget\s*&&\s*_focusedIndex\s*<\s*_items\.size\(\)'
        $menus | Should Match 'itemTargetCommand\s*=\s*IsItemTargetContextCommand\(commandId\)'
        $menus | Should Match 'allowItemTarget\s*&&\s*\(IsSelectionAwareContextCommand\(commandId\)\s*\?\s*selectionSnapshotStillMatches\(\)\s*:\s*currentSnapshotStillMatches\(\)\)'
        $menus | Should Match 'setEnabled\(CmdOpen,\s*allowItemTarget\s*&&\s*hasFocus\)'

        $enumeration | Should Match 'kEnumerationReserveCeiling[\s\S]{0,520}clampedCount'
        $enumeration | Should Match 'FolderView::CurrentResolutionResult\s+FolderView::ResolveCurrentAfterSort'
        $enumeration | Should Match 'return\s*\{\s*\.index\s*=\s*0u,\s*\.reason\s*=\s*CurrentResolutionReason::FirstItem\s*\}'
        $enumeration | Should Match 'OnCommandMessage\(pending\.commandId\)'
        $rendering | Should Match '_hoveredIndex\s*<\s*_items\.size\(\)[\s\S]{0,100}_items\[_hoveredIndex\]'

        $folderWindowFileOps | Should Match '!\s*request\.sourceContextSpecified[\s\S]{0,900}FindPluginById\(L"builtin/file-system"\)'
        $folderWindowFileOps | Should Match '_fileOperationRequestCompletionCallbacks\.insert_or_assign'
        $folderWindowFileOps | Should Match '!\s*dest\.folderView\.IsCurrentFolderEnumerated\(\)[\s\S]{0,220}destinationUnsettled'
        $folderWindowFileOps | Should Match 'destinationUnsettled\s*\?\s*IDS_MSG_PANE_OP_DESTINATION_LOADING'
    }

    It 'keeps Observatory Track 5 pack-and-delete output safety wired' {
        $commands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'
        $paths = Get-RSText -Path 'Common\PathUtils.h'

        $paths | Should Match 'NormalizedWindowsPathEqualsNoCase'
        $paths | Should Match 'IsSameOrDescendantNormalizedWindowsPath'
        $commands | Should Match 'ValidateArchiveOutputOutsideSelectedSources\(selectedPaths,\s*archivePath\.value\(\)\)'
        $commands | Should Match 'sourceIsDirectory[\s\S]{0,220}IsSameOrDescendantNormalizedWindowsPath'
        $commands | Should Match 'IDS_MSG_ARCHIVE_OUTPUT_INSIDE_SOURCE'
        $packCompletion = [regex]::Match($commands, '(?ms)^    \]\(const FileOperationCompletedEvent& event\)\s*\{\s*const auto& request = pack->request;.*?(?=^    \}\);)')
        $packCompletion.Success | Should Be $true
        $completion = $packCompletion.Value -replace '\s+', ' '
        # A failed publication must return before either cache invalidation or source cleanup.
        $refusal = [regex]::Match($completion, 'if \(! completed\.published\) \{.{0,700}ShowArchiveOverlay\([^;]+\); return; \}')
        $refusal.Success | Should Be $true
        $refresh = $completion.IndexOf('cache.NotifyPathCreated(cacheContext, completed.archivePath);', [StringComparison]::Ordinal)
        $cleanup = $completion.IndexOf('if (request.deleteAfter)', [StringComparison]::Ordinal)
        ($refresh -ge ($refusal.Index + $refusal.Length) -and $cleanup -gt $refresh) | Should Be $true
        $completion | Should Match 'const bool treeCleanup = exactCleanup && exactCleanup->containsDirectory;'
        $fileCleanupProof = 'const bool fileCleanupAvailable = exactCleanup && publishedArchive && ' +
            'cleanupState\.fileSystem\.get\(\) == exactCleanup->fileSystem\.get\(\) && ' +
            'cleanupState\.pluginId == exactCleanup->pluginId && cleanupState\.instanceContext == exactCleanup->instanceContext;'
        $completion | Should Match $fileCleanupProof
        $fileCleanupAdmission = 'if \(event\.hr != S_OK \|\| completed\.hr != S_OK \|\| \(! treeCleanup && ! fileCleanupAvailable\)\) ' +
            '\{[^{}]*return; \} if \(! treeCleanup\) \{ FolderView::FileOperationRequest deleteRequest'
        $completion | Should Match $fileCleanupAdmission
        $completion | Should Match 'deleteRequest\.operation = FILESYSTEM_DELETE; deleteRequest\.origin = FolderView::FileOperationRequest::Origin::PackCleanup.{0,670}cleanup\.publishedArchive = std::make_shared<const wil::unique_hfile>\(std::move\(publishedArchive\)\);.{0,120}StartFileOperationFromFolderView\(pane, std::move\(deleteRequest\), &cleanup\)'

        $packWorker = [regex]::Match($commands, '(?ms)^HRESULT FolderWindow::FileOperationState::Task::ExecutePackArchive\(.*?(?=^void FolderWindow::CommandPack\()')
        $packWorker.Success | Should Be $true
        $worker = $packWorker.Value -replace '\s+', ' '
        $worker | Should Match 'CreateStoredZipArchive\(inventory\.entries, plan\.targetPath, request\.acceptedVersion, fileCleanup, checkpoint, retainedPublication\)'
        $worker | Should Match 'CreateSevenZipArchive\(inventory\.entries, plan\.targetPath, request\.acceptedVersion, packer, fileCleanup, checkpoint, retainedPublication\)'
        $worker | Should Match 'if \(result\.published && treeApproved\) \{[^{}]*result\.cleanupHr = _archiveTask->publishedArchive \? BindPackTree\(inventory, \*roots, checkpoint, &approvedTree, strict\) : E_UNEXPECTED;'
        $worker | Should Match 'if \(result\.cleanupHr == S_OK\) result\.cleanupHr = DeletePackTree\(strict, checkpoint, removed\);'
        $commands | Should Not Match 'DeletePackedSources\('
    }

    It 'keeps Observatory Track 5 local outputs transactional' {
        $transaction = Get-RSText -Path 'Common\LocalFileTransaction.h'
        $commands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'

        $transaction | Should Match 'CreateUniqueSiblingFile\(extendedTarget\.native\(\)'
        $transaction | Should Match 'Common::HandleIo::WriteAll'
        $transaction | Should Match 'FlushFileBuffers\(_file\.get\(\)\)'
        $transaction | Should Match 'FILE_RENAME_FLAG_POSIX_SEMANTICS\s*\|[\s\S]{0,100}FILE_RENAME_FLAG_REPLACE_IF_EXISTS'
        $transaction | Should Match 'RenameOwnedFile\(FileRenameInfoEx'
        $transaction | Should Match 'RenameOwnedFile\(FileRenameInfo,'
        $transaction | Should Match 'SetFileRenameInfoByHandle\(_file\.get\(\),\s*informationClass'
        $transaction | Should Match 'SetFileInformationByHandle\(file,\s*informationClass'
        $transaction | Should Not Match 'MoveFileExW|DeleteFileW'
        $transaction | Should Match '~LocalFileTransaction\(\)\s+noexcept[\s\S]{0,80}Abort\(\);'
        $transaction | Should Match 'FileDispositionInfoEx'
        $transaction | Should Match 'FileDispositionInfo,'
        $transaction | Should Match '#ifdef ENABLE_TESTS\s+namespace Testing\s*\{[\s\S]*?FailNextLocalFileTransactionWrite'
        $transaction | Should Match 'FailNextLocalFileTransactionFlush'
        $transaction | Should Match 'FailNextLocalFileTransactionPublish'

        $commands | Should Match 'WriteMakeFileListUtf8File[\s\S]{0,1300}LocalFileTransaction::Create'
        $commands | Should Match 'CommitGuardedUserFile\(transaction,\s*acceptedVersion,\s*static_cast<uint64_t>\(bytes\.size\(\)\),\s*nullptr,\s*outRetainedBackup\)'
        $transaction | Should Match 'CommitGuarded[\s\S]{0,750}_policy\s*=\s*ExistingTargetPolicy::FailIfExists'
        $commands | Should Not Match 'WriteMakeFileListUtf8File[\s\S]{0,900}CREATE_ALWAYS'
    }

    It 'keeps Observatory Track 5 Make File List responsive, cancellable, and explicit about its destination' {
        $commands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'
        $folderWindow = Get-RSText -Path 'RedSalamander\FolderWindow.h'
        $messages = Get-RSText -Path 'Common\WindowMessages.h'
        $selftest = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'

        $commands | Should Match 'PromptForMakeFileListOutputFile[\s\S]{0,4200}ShowGuardedSaveDialog'
        $commands | Should Match 'FOS_OVERWRITEPROMPT\s*\|\s*FOS_PATHMUSTEXIST'
        $commands | Should Match 'state\.makeFileListThread\s*=\s*std::jthread'
        $commands | Should Match 'CollectMakeFileListEntries[\s\S]{0,600}const std::stop_token& stopToken'
        $commands | Should Match 'RenderMakeFileListOutput[\s\S]{0,420}const std::stop_token& stopToken'
        $commands | Should Match 'WriteMakeFileListUtf8File[\s\S]{0,1900}stopToken\.stop_requested\(\)[\s\S]{0,280}CommitGuardedUserFile\(transaction, acceptedVersion'
        $commands | Should Match 'state\.makeFileListThread\.request_stop\(\)'
        $commands | Should Match 'PostMessagePayload\(ownerHwnd,\s*WndMsg::kMakeFileListCompleted'
        $commands | Should Match 'OnMakeFileListCompleted[\s\S]{0,900}Common::Clipboard::TrySetUnicodeText'
        $folderWindow | Should Match 'std::jthread makeFileListThread'
        $messages | Should Match 'kMakeFileListTaskUpdate[\s\S]{0,120}kMakeFileListCompleted'

        $selftest | Should Match 'bulkFileCount\s*=\s*1024u'
        $selftest | Should Match 'DebugSetMakeFileListWorkerDelay\(500u\)'
        $selftest | Should Match 'Cancelled Make File List must not publish an output file'
        $selftest | Should Match 'Make File List command should return promptly'
    }

    It 'keeps Observatory Track 5 archive extraction conflicts explicit and transactional' {
        $commands = Get-RSText -Path 'RedSalamander\FolderWindow.FileSystem.Commands.cpp'
        $settingsSelftest = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $dialogSelftest = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Dialogs.cpp'

        $commands | Should Match 'enum class ArchiveExistingTargetPolicy[\s\S]{0,160}Skip,[\s\S]{0,80}Replace'
        $commands | Should Match 'BuildArchiveConflictPolicyComboItems[\s\S]{0,260}IDS_ARCHIVE_UNPACK_CONFLICT_SKIP[\s\S]{0,180}IDS_ARCHIVE_UNPACK_CONFLICT_REPLACE'
        $commands | Should Match '_conflictPolicyCombo->SetSelectedIndex\(0u\)'
        $commands | Should Match 'ClassifyArchiveTarget[\s\S]{0,900}ArchiveTargetDecision::Skip'
        $commands | Should Match 'ExtractStoredZipFileEntry[\s\S]{0,1200}CreateLocalArchiveOutput\(targetPath, conflictPolicy, transaction, acceptedVersion\)'
        $commands | Should Match 'SevenZipExtractFileOutStream[\s\S]{0,1600}CreateLocalArchiveOutput\(targetPath, conflictPolicy, transaction, acceptedVersion\)'
        $commands | Should Match 'CommitGuardedUserFile\(transaction,\s*acceptedVersion,\s*entry\.uncompressedSize,\s*retainedPublication,\s*outRetainedBackup\)'
        $commands | Should Match 'CommitGuardedUserFile\(_transaction,\s*_acceptedVersion,\s*_bytesWritten,\s*retainedPublication,\s*outRetainedBackup\)'
        $commands | Should Match ([regex]::Escape('outputProof->Record(targetPath, publishedFile)'))
        $commands | Should Match ([regex]::Escape('_outputProof->Record(_activeEntry->targetPath, publishedFile)'))
        $commands | Should Match 'skippedConflictCount'

        $settingsSelftest | Should Match 'Unpack skip-existing policy should preserve existing destination file'
        $settingsSelftest | Should Match 'Unpack replace-existing policy should publish the archive content'
        $dialogSelftest | Should Match 'default to skipping existing files'
        $dialogSelftest | Should Match 'DebugSetArchiveUnpackPromptReplaceExisting\(true\)'
    }



    It 'keeps Observatory Track 7 settings commits conflict-aware and recoverable' {
        $header = Get-RSText -Path 'Common\SettingsStore.h'
        $store = Get-RSText -Path 'Common\Common\SettingsStore.cpp'
        $transaction = Get-RSText -Path 'Common\LocalFileTransaction.h'
        $hotReload = Get-RSText -Path 'RedSalamander\SettingsHotReload.cpp'
        $preferences = Get-RSText -Path 'RedSalamander\Preferences.Dialog.cpp'
        $tests = Get-RSText -Path 'Tests\SettingsSchemaTests\SettingsSchema.Tests.Runner.cpp'

        $header | Should Match 'SettingsPersistenceState[\s\S]{0,700}std::optional<SettingsFileStamp> expectedFileStamp'
        $header | Should Match 'SaveSettings\(std::wstring_view appId,\s*Settings& settings\)'
        $store | Should Match 'LocalFileTransaction::Create\(path[\s\S]{0,1200}SettingsCommitLock::Acquire'
        $store | Should Match 'currentStamp\s*!=\s*\*save\.expected[\s\S]{0,160}ERROR_REVISION_MISMATCH'
        $store | Should Match 'recordWrite\.Commit\(sizeof\(save\.record\), nullptr, std::addressof\(save\.file\)\)'
        $store | Should Match 'RestoreBoundFileIfFree\(backup\.get\(\), target\)'
        $store | Should Match 'CommitGuarded\(acceptedVersion, retainedBackup, bytes\.size\(\), nullptr, options\)'
        $store | Should Match 'settings\.persistence\.expectedFileStamp\s*=\s*committedStamp'
        $store | Should Not Match 'tmpPath\s*\+=\s*L"\.tmp"'
        $transaction | Should Match 'Commit\(std::optional<uint64_t> expectedSize\s*=\s*std::nullopt,\s*BY_HANDLE_FILE_INFORMATION\* committedFileInformation'

        $store | Should Match 'value\s*>\s*\(std::numeric_limits<uint32_t>::max\)\(\)'
        $store | Should Match 'TryUtf8FromUtf16Strict[\s\S]{0,240}ERROR_NO_UNICODE_TRANSLATION'
        $store | Should Match 'sourcePreserved[\s\S]{0,1000}SettingsSavePermission::ExplicitReplacementRequired'
        $store | Should Match 'FormatBackupCandidatePath'
        $store | Should Match 'LocalFileTransaction::RenameBoundFileIfFree\(renameFile\.get\(\),\s*candidate\)'

        $hotReload | Should Match 'struct StampLineage[\s\S]{0,300}std::vector<std::optional<Common::Settings::SettingsFileStamp>>\s+sources[\s\S]{0,120}committed'
        $hotReload | Should Match 'expected\s*==\s*lineage->second\.committed\s*\|\|\s*ContainsSourceStamp\(lineage->second,\s*expected\)'
        $hotReload | Should Match 'RememberSourceStamp\(lineage->second,\s*committedStamp\)'
        $preferences | Should Match 'SettingsHotReload::SaveSettingsAndSchema\(state\.appId,\s*merged\)'
        $preferences | Should Match 'merged\.monitor\.reset\(\)'
        $preferences | Should Not Match 'kPreferencesMonitorAppId|RedSalamanderMonitor|workingMonitorSettings'

        $tests | Should Match '--settings-store-cas-child'
        $tests | Should Match '--settings-store-interrupted-save-child'
        $tests | Should Match 'ERROR_REVISION_MISMATCH'
        $tests | Should Match 'ERROR_NO_UNICODE_TRANSLATION'
        $tests | Should Match 'values above UINT32_MAX are rejected instead of truncated'
        $tests | Should Match 'failed backup leaves defaults save-blocked'
    }

    It 'keeps Observatory Track 8 connection identity and authorization boundaries wired' {
        $settingsHeader = Get-RSText -Path 'Common\SettingsStore.h'
        $settingsStore = Get-RSText -Path 'Common\Common\SettingsStore.cpp'
        $secretsHeader = Get-RSText -Path 'RedSalamander\ConnectionSecrets.h'
        $secrets = Get-RSText -Path 'RedSalamander\ConnectionSecrets.cpp'
        $manager = Get-RSText -Path 'RedSalamander\ConnectionManagerWindow.cpp'
        $hostServices = Get-RSText -Path 'RedSalamander\HostServices.cpp'
        $app = Get-RSText -Path 'RedSalamander\RedSalamander.cpp'
        $settingsTests = Get-RSText -Path 'Tests\SettingsSchemaTests\SettingsSchema.Tests.Runner.cpp'
        $connectionTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Connections.cpp'

        $settingsHeader | Should Match 'CreateConnectionProfileId'
        $settingsHeader | Should Match 'NormalizeConnectionProfileId'
        $settingsHeader | Should Match 'ConnectionProfileIdMigration'
        $settingsStore | Should Match 'normalizedIdCounts\[canonicalId\]\s*==\s*1u'
        $settingsStore | Should Match 'profile\.savePassword\s*=\s*false'
        $settingsStore | Should Match 'ValidateConnectionProfileIds\(settings\.connections\.value\(\)\)'
        $manager | Should Match 'ValidateConnectionProfileIds\(connSettings\)'
        $secrets | Should Match 'NormalizeConnectionProfileId\(connectionId,\s*canonicalId\)'

        $secretsHeader | Should Match 'enum class SecretAccessPurpose[\s\S]{0,120}Interactive[\s\S]{0,80}Background'
        $secrets | Should Match 'SecretAccessAuthorizationKey[\s\S]{0,260}SecretKind kind[\s\S]{0,120}SecretAccessPurpose purpose'
        $manager | Should Match 'SecretAccessPurpose::Interactive'
        $manager | Should Not Match 'HasSecretAccessAuthorization'
        $hostServices | Should Match 'SecretAccessPurpose::Background'
        $hostServices | Should Match 'ClearAllSecretAccessAuthorizations\(\)'
        $app | Should Match 'WTSRegisterSessionNotification'
        $app | Should Match 'WM_WTSSESSION_CHANGE'
        $app | Should Match 'HostClearConnectionSessionState\(\)'

        $settingsTests | Should Match 'strict reload rejects case-colliding IDs'
        $settingsTests | Should Match 'ambiguous saved-secret references are cleared instead of copied or aliased'
        $connectionTests | Should Match 'connection_secret_authorization_scopes'
        $connectionTests | Should Match 'unsigned tick wrap'
        $connectionTests | Should Match 'background continuation grant'
    }

    It 'keeps Observatory Track 9 DxUi identity, reentrancy, and text-input guards wired' {
        $navigationPopup = Get-RSText -Path 'RedSalamander\NavigationView.FullPathPopup.cpp'
        $commandTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'






        $navigationPopup | Should Match 'GetWindow\(activatingWindow,\s*GW_OWNER\)\s*==\s*popupHwnd'
        $commandTests | Should Match 'cmd_pane_navigationView_full_path_popup_owned_window_activation'
    }

    It 'keeps Observatory Track 10 cloud paging, upload acknowledgement, commit, and identity guards wired' {
        $pager = Get-RSText -Path 'Common\PaginationGuard.h'
        $microsoft = Get-RSText -Path 'Plugins\FileSystemMicrosoftDrive\FileSystemMicrosoftDrive.cpp'
        $google = Get-RSText -Path 'Plugins\FileSystemGoogleDrive\FileSystemGoogleDrive.cpp'
        $googleHeader = Get-RSText -Path 'Plugins\FileSystemGoogleDrive\FileSystemGoogleDrive.h'
        $s3Directory = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.Directory.cpp'
        $s3DirectoryOps = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.DirectoryOps.cpp'
        $s3 = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.S3.cpp'
        $s3Table = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.S3Table.cpp'
        $themeTests = Get-RSText -Path 'Tests\ProductUiTests\ProductUi.Tests.Runner.cpp'
        $pluginTests = Get-RSText -Path 'Tests\PluginContractTests\PluginContract.Tests.Runner.cpp'

        $pager | Should Match 'class ContinuationGuard final'
        $pager | Should Match 'maxPages'
        $pager | Should Match 'maxItems'
        $pager | Should Match 'maxBytes'
        $pager | Should Match 'deadlineTickMs'
        $pager | Should Match 'cancellationProbe'
        $pager | Should Match '_seenTokens\.emplace'
        $themeTests | Should Match 'TestCloudPaginationGuardBoundsProgressAndCancellation'

        # Both routes dispatch through the same offset and final-response checks.
        $microsoft | Should Match ([regex]::Escape('SendUploadFragment(_uploadBuffer, _uploadedBytes, _expectedSize, nextOffset)'))
        $microsoft | Should Match ([regex]::Escape('SendUploadFragment(std::span<const std::byte>(buffer.data(), read), offset, fileSize, nextOffset)'))
        $microsoft | Should Match ([regex]::Escape('ParseNextExpectedUploadOffset(response.body, totalBytes, nextOffset)'))
        $microsoft | Should Match ([regex]::Escape('nextOffset <= startOffset || nextOffset > endOffset + 1u || nextOffset >= totalBytes'))
        $microsoft | Should Match ([regex]::Escape('SendPreauthenticatedUploadRequest(_uploadSettings, L"PUT", _uploadUrl, headers, bytes.data(), bytes.size(), ! isFinal, response)'))
        $microsoft | Should Match 'Graph item DELETE is recursive and this provider has no atomic'
        $microsoft | Should Match 'MoveCommitResult'
        $microsoft | Should Match 'move committed but overwrite-backup cleanup remains pending'
        $microsoft | Should Match 'RunDebugMergeNeverRecursivelyDeletesSourceFolderSelfTest'
        $microsoft | Should Match 'RunDebugCommittedMoveCleanupFailureIsWarningSelfTest'

        $google | Should Match 'CURLOPT_TIMEOUT_MS'
        $google | Should Match 'kMaxJsonResponseBytes'
        $google | Should Match 'kMaxAuthorizedRetries'
        $google | Should Match '_tokenRefreshesInFlight\.contains'
        $google | Should Match 'MakeExposedItemName'
        $google | Should Match 'same \[id:AbC\] \[id:literal\]'
        $googleHeader | Should Match 'std::condition_variable _tokenCv'
        $pluginTests | Should Match 'RedSalamanderGoogleDriveDebugSelfTests'

        $s3Directory | Should Match 'Common::Paging::Utf8ContinuationGuard pager'
        $s3DirectoryOps | Should Match 'Common::Paging::Utf8ContinuationGuard pager'
        $s3 | Should Match 'Common::Paging::Utf8ContinuationGuard pager'
        ([regex]::Matches($s3Table, 'Common::Paging::Utf8ContinuationGuard pager')).Count | Should Be 2
        $s3Directory | Should Match 'RunDebugPaginationGuardSelfTest'
    }

    It 'keeps Observatory Track 11 S3 transfer, cleanup, and unload contracts wired' {
        $shared = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.Shared.cpp'
        $factory = Get-RSText -Path 'Plugins\FileSystemS3\Factory.cpp'
        $directory = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.Directory.cpp'
        $directoryOps = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.DirectoryOps.cpp'
        $io = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.IO.cpp'
        $s3 = Get-RSText -Path 'Plugins\FileSystemS3\FileSystemS3.S3.cpp'
        $pluginTests = Get-RSText -Path 'Tests\PluginContractTests\PluginContract.Tests.Runner.cpp'

        $shared | Should Match 'State::Initializing'
        $shared | Should Match '_refCount\s*=\s*1u'
        $shared | Should Match 'RunDebugAwsSdkLifetimeContractSelfTest'
        $factory | Should Match 'SchedulePendingMultipartAbortCleanup'
        $factory | Should Match 'CanUnloadPendingMultipartAbortCleanup[\s\S]{0,180}AwsSdkLifetime::CanUnloadNow'
        $s3 | Should Match 'ValidateS3UploadReadResult\(sizeBytes,\s*body->GetConsumedBytes\(\)'
        $io | Should Match 'class PendingMultipartAbortQueue final'
        $io | Should Match 'TransferModulePinToCallbackReturn'
        $io | Should Match 'failed destructor abort should be retried asynchronously'
        $directoryOps | Should Match 'RunDebugDirectorySizeCallbackContractSelfTest'
        $directory | Should Match 'RunDebugRecursiveDeleteConvergenceSelfTest'
        $directory | Should Match 'RunDebugCommittedCleanupDebtSelfTest'
        $pluginTests | Should Match 'TestS3RuntimeUnloadContract'
    }

    It 'keeps Observatory Track 12 plugin configuration, secret, runtime, and cancellation contracts wired' {
        $jsonHelpers = Get-RSText -Path 'Common\YyjsonHelpers.h'
        $curlRuntime = Get-RSText -Path 'Common\CurlProcessRuntime.h'
        $fileSystemContract = Get-RSText -Path 'Common\PlugInterfaces\FileSystem.h'
        $directoryCache = Get-RSText -Path 'RedSalamander\DirectoryInfoCache.cpp'
        $sevenZipHeader = Get-RSText -Path 'Plugins\FileSystem7z\FileSystem7z.h'
        $sevenZip = Get-RSText -Path 'Plugins\FileSystem7z\FileSystem7z.cpp'
        $curlFactory = Get-RSText -Path 'Plugins\FileSystemCurl\Factory.cpp'
        $googleFactory = Get-RSText -Path 'Plugins\FileSystemGoogleDrive\Factory.cpp'
        $pluginTests = Get-RSText -Path 'Tests\PluginContractTests\PluginContract.Tests.Runner.cpp'
        $terminalConfig = Get-RSText -Path 'Plugins\Terminal\Terminal.cpp'
        $terminalVt = Get-RSText -Path 'Plugins\Terminal\TerminalVt.cpp'
        $prefsPluginConfig = Get-RSText -Path 'RedSalamander\Preferences.Plugin.Configuration.cpp'
        $viewerManager = Get-RSText -Path 'RedSalamander\ViewerPluginManager.cpp'
        $fileSystemManager = Get-RSText -Path 'RedSalamander\FileSystemPluginManager.cpp'

        $jsonHelpers | Should Match 'ParseObjectDocument'
        $jsonHelpers | Should Match 'WriteObjectWithoutMembers'
        $pluginTests | Should Match 'malformed configuration preserves live state'
        $pluginTests | Should Match 'wrong-root configuration preserves live state'
        $pluginTests | Should Match 'legacy configuration secrets are imported but not persisted'

        # A JSON integer is a valid value for a fractional member: `14` and `14.0` denote the same
        # number, and the shared plugin-configuration codec serializes schema `value` fields as
        # integers. GetDoubleMember is the only accessor allowed to read a real member, because a
        # bare yyjson_get_real silently yields 0.0 for integer storage and makes a transactional
        # SetConfiguration reject every other field with it.
        $jsonHelpers | Should Match 'GetDoubleMember'
        $jsonHelpers | Should Match 'reading a real member must accept sint/uint/real uniformly'
        $terminalConfig | Should Not Match 'yyjson_get_real'
        $terminalConfig | Should Match 'Common::Json::GetDoubleMember'
        $terminalConfig | Should Match 'kTerminalConfigurationKeys'

        # Every plugin must accept the defaults its own schema declares, and the Terminal owes the
        # same transactional proofs as the file system providers.
        $pluginTests | Should Match 'SetConfiguration accepts its own schema defaults'
        $pluginTests | Should Match 'persisted configuration still matches the declared schema'
        $pluginTests | Should Match 'SetConfiguration round-trips its own GetConfiguration output'
        $pluginTests | Should Match 'MakeDefaultValue'
        $pluginTests | Should Match 'transactional configuration surface exposes IInformations'

        # A draft editor must not persist a configuration the owning plugin would reject.
        $prefsPluginConfig | Should Match 'ValidateConfiguration'
        $prefsPluginConfig | Should Match 'IDS_PREFS_PLUGINS_DETAILS_CONFIG_REJECTED'

        # A plugin that rejects its persisted configuration reverts to compiled defaults; that must
        # never be silent.
        $viewerManager | Should Match 'rejected its persisted configuration'
        $fileSystemManager | Should Match 'rejected its persisted configuration'

        # A configured terminal font that cannot render is reported to the user, not silently
        # downgraded to a family without the requested glyphs.
        $terminalVt | Should Match 'resolveFontFamily'
        $terminalVt | Should Match 'IsFontFamilyAvailable'
        $terminalVt | Should Match 'drawFontNotice'
        $terminalVt | Should Match 'IDS_TERMINAL_FONT_UNAVAILABLE'
        $terminalVt | Should Match 'IDS_TERMINAL_FONT_MISSING_GLYPHS'

        $curlRuntime | Should Match 'class ProcessLease final'
        $curlRuntime | Should Match 'final participant performs curl_global_cleanup outside loader lock'
        $curlFactory | Should Match 'RedSalamanderPluginShutdown'
        $curlFactory | Should Match 'RedSalamanderPluginCanUnloadNow'
        $googleFactory | Should Match 'RedSalamanderPluginShutdown'
        $googleFactory | Should Match 'RedSalamanderPluginCanUnloadNow'
        $pluginTests | Should Match 'TestCrossPluginCurlRuntimeUnloadContract'
        $pluginTests | Should Match 'still creates a libcurl easy handle after peer unload'

        $fileSystemContract | Should Match 'IFileSystemCancellableDirectoryEnumeration'
        $directoryCache | Should Match 'StopTokenDirectoryEnumerationCallback'
        $directoryCache | Should Match 'ReadDirectoryInfoCancellable'
        $sevenZipHeader | Should Match 'std::atomic<uint64_t> _indexGeneration'
        $sevenZip | Should Match 'RunDebugArchiveIndexCancellationSelfTest'
        $sevenZip | Should Match "kMaxIndexItems\s*=\s*1'000'000u"
        $sevenZip | Should Match 'kMaxIndexTextBytes\s*=\s*128u\s*\*\s*1024u\s*\*\s*1024u'
    }

    It 'keeps Observatory Track 13 local and Dummy provider mutations fail-before-change' {
        $local = Get-RSText -Path 'Plugins\FileSystem\FileSystem.cpp'
        $localPath = Get-RSText -Path 'Plugins\FileSystem\FileSystem.Path.cpp'
        $dummy = Get-RSText -Path 'Plugins\FileSystemDummy\FileSystemDummy.cpp'
        $pluginTests = Get-RSText -Path 'Tests\PluginContractTests\PluginContract.Tests.Runner.cpp'

        $local | Should Match 'allowReplaceReadOnly\s*&&\s*!\s*allowOverwrite[\s\S]{0,100}return E_INVALIDARG'
        $local | Should Not Match 'SetFileAttributesW\(filePath\.c_str\(\),\s*attributes\s*&\s*~FILE_ATTRIBUTE_READONLY\)'
        $localPath | Should Match 'for \(unsigned int attempt = 0u; attempt < 8u; \+\+attempt\)'
        $localPath | Should Match 'written < absolute\.size\(\)'
        $localPath | Should Match 'required\s*=\s*written'
        $localPath | Should Match 'kMaximumAbsolutePathChars'

        $dummy | Should Match 'ValidateDirectoryMerge\(sourceDirectory,\s*destinationDirectory,\s*flags\)'
        $dummy | Should Match 'ValidateDeleteNode\(target,\s*flags\)'
        $dummy | Should Match 'Lazy descendants can contain READONLY nodes'
        $pluginTests | Should Match 'local writer rejects replace-readonly without overwrite and preserves destination attributes'
        $pluginTests | Should Match 'dummy directory copy preflights a late collision without partial destination mutation'
        $pluginTests | Should Match 'dummy directory move preflights a late collision without partial source or destination mutation'
        $pluginTests | Should Match 'dummy recursive delete applies read-only policy to descendants before mutation'
    }

    It 'keeps Observatory Track 14 final-save, stale-suggestion, and bounded-menu contracts wired' {
        $settings = Get-RSText -Path 'RedSalamander\SettingsHotReload.cpp'
        $settingsTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Settings.cpp'
        $navigationHeader = Get-RSText -Path 'RedSalamander\NavigationView.h'
        $navigationEdit = Get-RSText -Path 'RedSalamander\NavigationView.Edit.cpp'
        $navigationMenus = Get-RSText -Path 'RedSalamander\NavigationView.Menus.cpp'
        $navigationTests = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.ViewCommands.cpp'

        $settings | Should Match 'enum class SettingsSaveShutdownState[\s\S]{0,220}Running[\s\S]{0,100}FinalSavePending[\s\S]{0,100}FinalSaveQueued[\s\S]{0,100}ShuttingDown'
        $settings | Should Match 'BeginProcessShutdown\(\)[\s\S]{0,180}_submissionMutex[\s\S]{0,220}FinalSavePending'
        $settings | Should Match '_shutdownState\.store\(SettingsSaveShutdownState::FinalSaveQueued[\s\S]{0,320}_finalSaveCompletion\s*=\s*completion'
        $settings | Should Not Match '_processShutdownStarted'
        $settingsTests | Should Match 'SettingsSaveChildMode::FinalSaveOrdering'
        $settingsTests | Should Match 'Process finalization should admit exactly one settings snapshot'

        $navigationHeader | Should Match 'struct EditSuggestResultsPayload[\s\S]{0,260}requestId[\s\S]{0,100}editSessionId[\s\S]{0,180}queryText'
        $navigationEdit | Should Match 'owned->requestId\s*!=\s*_editSuggestRequestId\.load[\s\S]{0,180}owned->editSessionId\s*!=\s*_editSuggestEditSessionId[\s\S]{0,120}owned->queryText\s*!=\s*_pathEdit->field->GetText'
        $navigationEdit | Should Match 'ApplyEditSuggestIndex[\s\S]{0,1200}_editSuggestRequestId\.fetch_add'
        $navigationTests | Should Match 'DebugPostCurrentNavigationEditSuggestResult'
        $navigationMenus | Should Match 'kMaxSiblingItems\s*=\s*static_cast<size_t>\(ID_SIBLING_SEARCH\s*-\s*ID_SIBLING_BASE\)'
        $navigationHeader | Should Match 'ID_SIBLING_SEARCH\s*=\s*699'

    }

    It 'keeps production translation units independently compiled' {
        $productionRoots = @(
            'Common',
            'Plugins',
            'RedConfigure',
            'RedLauncher',
            'RedSalamander',
            'RedSalamanderSearchService'
        )
        $implementationIncludePattern = '(?m)^\s*#\s*include\s*"[^"\r\n]+\.cpp"'
        $violations = @(
            foreach ($root in $productionRoots) {
                Get-ChildItem -LiteralPath (Join-Path $repoRoot $root) -Recurse -File |
                    Where-Object { $_.Extension -in @('.cpp', '.h', '.hpp') } |
                    Where-Object { $_.FullName -notmatch '[\\/]SelfTest[\\/]' } |
                    ForEach-Object {
                        $source = Get-Content -LiteralPath $_.FullName -Raw
                        if ($source -match $implementationIncludePattern) {
                            [System.IO.Path]::GetRelativePath($repoRoot, $_.FullName)
                        }
                    }
            }
        )

        $violations.Count | Should Be 0
    }
}


Describe 'Product source policies retained from the extracted DxUi test target' {
    It 'TestNavigationViewPointerRoutingHasNoSyntheticGenerationGate' {
        foreach ($name in @('NavigationView.h', 'NavigationView.cpp', 'NavigationView.Interaction.cpp', 'NavigationView.Edit.cpp', 'NavigationView.Menus.cpp')) {
            (Get-RSText -Path ('RedSalamander\' + $name)) | Should Not Match 'BumpInputGeneration|CurrentInputGeneration|_inputGeneration'
        }
        foreach ($path in @('Specs\UI\UI_NavigationView.md', 'Specs\Testing\Testing_TestCoverage.md')) {
            (Get-RSText -Path $path) | Should Not Match 'InputGeneration'
        }
    }

    It 'TestConnectionCredentialPromptDestroysWindowOnModalQuit' {
        $source = Get-RSText -Path 'RedSalamander\ConnectionCredentialPromptDialog.cpp'
        $quit = [regex]::Match($source, 'if\s*\(getMessageResult == 0\)[\s\S]*?break;')
        $quit.Success | Should Be $true
        $quit.Value | Should Match '_hWnd\.reset\(\);[\s\S]*PostQuitMessage'
    }

    It 'TestConnectionCredentialPromptTeardownDoesNotWipeThroughRawTextFieldPointers' {
        $source = Get-RSText -Path 'RedSalamander\ConnectionCredentialPromptDialog.cpp'
        $source | Should Not Match 'ControlTreeContains\(|SecureClearLiveSecretField|_(secret|user)Field->SecureClear'
        $destructor = [regex]::Match($source, 'ConnectionCredentialPromptWindow::~ConnectionCredentialPromptWindow[\s\S]*?(?=\nvoid ConnectionCredentialPromptWindow::ClearControlPointers)')
        $destructor.Success | Should Be $true
        $destructor.Value | Should Not Match '_secretField|_userField|_dxHost\.Detach'
        $teardown = [regex]::Match($source, 'if\s*\(message == WM_NCDESTROY\)[\s\S]*?return 0;')
        $teardown.Success | Should Be $true
        $teardown.Value | Should Match '_dxHost\.Detach\(\);[\s\S]*ClearControlPointers\(\);'
        $clear = [regex]::Match($source, 'void ConnectionCredentialPromptWindow::ClearControlPointers\(\)[\s\S]*?\n\}')
        $clear.Success | Should Be $true
        $clear.Value | Should Match '_secretField\s*=\s*nullptr'
        $clear.Value | Should Match '_userField\s*=\s*nullptr'
    }

    It 'TestConnectionCredentialPromptUiaPumpDoesNotDetachTimedOutWorkers' {
        $source = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Connections.cpp'
        $helper = [regex]::Match($source, 'template <typename Task> \[\[nodiscard\]\] auto RunUiaTaskWithMessagePump\(std::wstring_view label[\s\S]*?(?=template <typename Task> \[\[nodiscard\]\] auto RunUiaTaskWithMessagePump\(Task&& task)')
        $helper.Success | Should Be $true
        $helper.Value | Should Not Match 'worker\.detach\(\)'
        $helper.Value | Should Match 'worker\.request_stop\(\);[\s\S]*worker\.join\(\);'
        $defaultReturn = $helper.Value.IndexOf('return Result{}')
        if ($defaultReturn -ge 0) { $helper.Value.IndexOf('worker.join()') | Should BeLessThan $defaultReturn }
    }
}

Describe 'Test-owned volume mount source contracts' {
    It 'never mounts a volume from native code and lets F7 consume only the harness-proved test-owned VHDX' {
        # Q12: a test never mounts a volume it did not create. The only mount is the harness's
        # Add-PartitionAccessPath on the VHDX volume it created and proved.
        $mountCallers = @(Invoke-RSTestFixtureGit -Arguments @('-C'; $repoRoot; 'grep'; '-l'; '-E'; 'SetVolumeMountPoint[AW]?[[:space:]]*\('; '--'; '*.cpp'; '*.h'; '*.hpp'; '*.inl'))
        $mountCallers | Should BeNullOrEmpty
        $f7 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.AdmissionBaseline.cpp'
        $helper = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.OwnedVirtualDisk.h'
        $sandbox = Get-RSText -Path 'Tools\Modules\Testing\TestSandbox.psm1'
        $f7 | Should Not Match 'DeleteVolumeMountPoint'
        $f7 | Should Not Match 'TryGetVolumeGuidPathForPath\(alternateRoot\)'
        $f7 | Should Match 'EvaluateOwnedVirtualDiskMount\(ObserveOwnedVirtualDiskMount\('
        $f7 | Should Match 'RunOwnedVolumeRefusalControls'
        $helper | Should Match 'BusTypeFileBackedVirtual'
        $helper | Should Match 'foreign-volume-guid'

        # The ownership proof and the durable receipt precede the only mount call.
        $provision = [regex]::Match($sandbox, '(?s)function New-RSTestOwnedVirtualDiskMount \{.*?\r?\n\}').Value
        $mount = $provision.IndexOf('& $operations.AddMount')
        $mount | Should BeGreaterThan 0
        $proof = $provision.IndexOf('Assert-RSTestOwnedVirtualDiskVolume')
        $proof | Should BeGreaterThan 0
        $proof | Should BeLessThan $mount
        $receipt = $provision.IndexOf('-Stage mounting')
        $receipt | Should BeGreaterThan $proof
        $receipt | Should BeLessThan $mount
        $created = $provision.IndexOf('-Stage creating')
        $created | Should BeGreaterThan 0
        $created | Should BeLessThan $provision.IndexOf('& $operations.CreateFile')

        # The attached disk is proven to be the blank run-owned VHDX before anything formats it.
        $format = $provision.IndexOf('& $operations.Format')
        $blankProof = $provision.IndexOf('Assert-RSTestOwnedVirtualDiskBlankDisk')
        $blankProof | Should BeGreaterThan $provision.IndexOf('& $operations.Attach')
        $blankProof | Should BeLessThan $format
        $provision.IndexOf('& $operations.GetDiskFacts') | Should BeGreaterThan $blankProof
        $provision.IndexOf('& $operations.GetDiskFacts') | Should BeLessThan $format
    }

    It 'agrees on the test-owned VHDX mount layout, F7 name and environment between the harness and native code' {
        $helper = Get-RSText -Path 'Tests\TestSupport\TestSupport.Tests.OwnedVirtualDisk.h'
        $f7 = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.AdmissionBaseline.cpp'
        $runner = Get-RSText -Path 'Tools\Run-AllTests.ps1'
        $sandbox = Get-RSText -Path 'Tools\Modules\Testing\TestSandbox.psm1'

        # F7 validates the mount the runner provisions under one name.
        $f7Names = @([regex]::Matches($f7, 'GetOwnedVirtualDiskMountPath\(testRoot, runId, L"([^"]+)"\)') | ForEach-Object { $_.Groups[1].Value })
        $f7Names.Count | Should Be 1
        $f7Names[0] | Should Be 'f7-admission-baseline'
        $f7 | Should Match ([regex]::Escape("mountedRoot = mountPath / L`"$($f7Names[0])`""))
        $provider = [regex]::Match($runner, '(?s)function Get-RSRunAllTestsOwnedVirtualDisk \{.*?\r?\n\}').Value
        $runnerNames = @([regex]::Matches($provider, "-Name '([^']+)'") | ForEach-Object { $_.Groups[1].Value })
        $runnerNames.Count | Should Be 1
        $runnerNames[0] | Should Be $f7Names[0]

        # The native mount path, rebuilt from its own segments, is the harness layout's mount path.
        $directoryName = [regex]::Match($helper, 'kOwnedVirtualDiskDirectoryName\{L"([^"]+)"\}').Groups[1].Value
        $directoryName | Should Not BeNullOrEmpty
        $native = [regex]::Match($helper, '(?s)GetOwnedVirtualDiskMountPath\([^)]*\)\s*\{\s*return \(testRoot((?:\s*/\s*[^/;]+?)+)\)\s*\.lexically_normal\(\);').Groups[1].Value
        $native | Should Not BeNullOrEmpty
        $segments = @($native -split '\s*/\s*' | Where-Object { $_ -ne '' } | ForEach-Object {
                $segment = $_.Trim()
                if ($segment -match '^L"([^"]+)"$') { $Matches[1] }
                elseif ($segment -eq 'std::wstring(runId)') { '<run>' }
                elseif ($segment -eq 'std::wstring(kOwnedVirtualDiskDirectoryName)') { $directoryName }
                elseif ($segment -eq 'std::wstring(name)') { '<name>' }
                else { throw "Unrecognized native mount-path segment '$segment'." }
            })
        ($segments -join '\') | Should Be "runs\<run>\scratch\$directoryName\<name>\mount"
        $nativeMount = 'C:\T\' + (($segments -join '\').Replace('<run>', 'R').Replace('<name>', $f7Names[0]))
        $provision = [regex]::Match($sandbox, '(?s)function New-RSTestOwnedVirtualDiskMount \{.*?\r?\n\}').Value
        $provision | Should Match ([regex]::Escape("Get-RSTestOwnedVirtualDiskLayout -RunRoot (Join-Path (Join-Path `$root 'runs') `$safeRunId) -Name `$Name"))
        $sandboxPath = Join-Path $repoRoot 'Tools\Modules\Testing\TestSandbox.psm1'
        Import-Module $sandboxPath -ErrorAction Stop
        $sandboxModule = @(Get-Module | Where-Object { $_.Path -eq $sandboxPath })
        $sandboxModule.Count | Should Be 1
        $layout = & $sandboxModule[0] { param($RunRoot, $Name) Get-RSTestOwnedVirtualDiskLayout -RunRoot $RunRoot -Name $Name } 'C:\T\runs\R' $f7Names[0]
        $layout.MountPath | Should Be $nativeMount

        # Only the runner hands these exact variables to a FileOps child.
        foreach ($constant in @('kOwnedVirtualDiskMountEnvironmentVariable', 'kOwnedVirtualDiskVolumeEnvironmentVariable', 'kOwnedVirtualDiskUnavailableEnvironmentVariable')) {
            $name = [regex]::Match($helper, "$constant\{L`"([^`"]+)`"\}").Groups[1].Value
            $name | Should Match '^REDSALAMANDER_TEST_OWNED_VHDX_'
            $runner | Should Match ([regex]::Escape("EnvironmentVariables['$name'] = "))
            $f7 | Should Match "GetEnvironmentString\($constant\)"
        }
    }
}

# Q12: a test may create a link, mount, SUBST drive or share only inside a governed helper that
# first proves the link and its target (or the exposed directory) lie inside one marked
# X:\RedSalamander.Perf. Every call site in test code must sit inside one allowlisted body below.
# The script pattern also covers -ItemType:Value, the -Type alias, -I* abbreviations, the ni alias and
# splatted New-Item calls; the native pattern covers the Transacted and _EX variants.
$script:RSTestExposureNativePattern = '\b(?:SetVolumeMountPoint[AW]?|DefineDosDevice[AW]?|CreateSymbolicLink(?:Transacted)?[AW]?|CreateHardLink(?:Transacted)?[AW]?|NetShareAdd|create_(?:directory_)?symlink|create_hard_link|copy_symlink|CreateAsSymbolicLink)\s*\(|\bFSCTL_SET_REPARSE_POINT(?:_EX)?\b|\b0x000900A4\b|\b0x0009040C\b'
$script:RSTestExposureScriptPattern = '(?i)(?:\bNew-Item\b|(?<![\w$-])ni(?![\w-]))(?:[^\r\n`;|]|`\r?\n)*?(?:-(?:I\w*|Type)[\s:]+[''"]?(?:Junction|SymbolicLink|HardLink|\$\w+)|(?<![\w$])@\w+)|\bmklink\b|\bsubst(?:\.exe)?\b|\bfsutil(?:\.exe)?\s+hardlink\b|\bNew-SmbShare\b|\bnet(?:\.exe)?\s+share\b|\bAdd-PartitionAccessPath\b|\bMount-(?:DiskImage|VHD)\b|\bmountvol(?:\.exe)?\b(?![^\r\n]*\s/D\b)'
$script:RSTestExposureAllowlist = @(
    [pscustomobject]@{ Path = 'Common/Common.Tests.SandboxPath.h'; Anchor = 'inline bool CreateSandboxedSymbolicLink\('; Guard = 'RequireSandboxedLinkTarget\(link, target, ec\)'
        Why = 'Shared guarded symbolic-link creator for native test fixtures.' }
    [pscustomobject]@{ Path = 'Common/Common.Tests.SandboxPath.h'; Anchor = 'inline bool CreateSandboxedHardLink\('; Guard = 'RequireSandboxedLinkTarget\(link, existingFile, ec\)'
        Why = 'Shared guarded hard-link creator; it also refuses a relative existing path.' }
    [pscustomobject]@{ Path = 'RedSalamander/SelfTest/Commands/Commands.Tests.BatchRename.cpp'; Anchor = 'bool TryCreateBatchRenameDirectorySymlink\('; Guard = 'RequireSandboxedLinkTarget\(linkPath, targetPath'
        Why = 'Retries without the unprivileged flag and reports the Win32 error so a missing privilege can skip; a guard refusal reports ERROR_BAD_PATHNAME, which fails the case.' }
    [pscustomobject]@{ Path = 'RedSalamander/SelfTest/Commands/Commands.Tests.ShellCommands.cpp'; Anchor = 'HRESULT CreateDirectoryJunctionForCommandsSelfTest\('; Guard = 'RequireSandboxedLinkTarget\(junctionPath, targetPath'
        Why = 'Writes a mount-point reparse buffer for a deterministic junction.' }
    [pscustomobject]@{ Path = 'RedSalamander/SelfTest/CompareDirectories/CompareDirectoriesEngine.Tests.Runner.cpp'; Anchor = 'bool TryCreateDirectorySymlink\('; Guard = 'RequireSandboxedLinkTarget\(linkPath, targetPath'
        Why = 'Directory symbolic link with privilege fallback; a guard refusal sets ERROR_BAD_PATHNAME, which callers fail on.' }
    [pscustomobject]@{ Path = 'RedSalamander/SelfTest/CompareDirectories/CompareDirectoriesEngine.Tests.Runner.cpp'; Anchor = 'bool TryCreateDirectoryJunction\('; Guard = 'RequireSandboxedLinkTarget\(junctionPath, targetPath'
        Why = 'Writes a mount-point reparse buffer for a search alias junction.' }
    [pscustomobject]@{ Path = 'RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.Runner.cpp'; Anchor = 'bool TryCreateJunction\('; Guard = 'RequireSandboxedLinkTarget\(junctionPath, targetDirectoryPath'
        Why = 'FileOps junction fixtures; the guard runs before the junction path is cleared.' }
    [pscustomobject]@{ Path = 'Tests/SettingsSchemaTests/SettingsSchema.Tests.Runner.cpp'; Anchor = 'bool CreateSettingsJunctionForTest\('; Guard = 'RequireSandboxedLinkTarget\(junctionPath, targetDir'
        Why = 'Settings reparse-point refusal fixture; junction and target both remain inside the governed sandbox.' }
    [pscustomobject]@{ Path = 'RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.Runner.cpp'; Anchor = 'bool DefineSandboxedSubstDrive\('; Guard = 'RequireSandboxedExposureTarget\(directory'
        Why = 'No-broadcast SUBST drive naming one sandbox directory.' }
    [pscustomobject]@{ Path = 'RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.Runner.cpp'; Anchor = 'void RemoveSandboxedSubstDrive\('; Guard = 'DDD_REMOVE_DEFINITION \| DDD_EXACT_MATCH_ON_REMOVE'
        Why = 'Removes only the exact SUBST definition DefineSandboxedSubstDrive made.' }
    [pscustomobject]@{ Path = 'Tools/Modules/Testing/TestSandbox.psm1'; Anchor = 'function New-RSTestSandboxLink \{'; Guard = 'Assert-RSTestSandboxLinkTarget -Path'
        Why = 'The one governed PowerShell creator of test junctions, symbolic links and hard links.' }
    [pscustomobject]@{ Path = 'Tools/Modules/Testing/TestSandbox.psm1'; Anchor = '^    Attach = \{'; Guard = '-NoDriveLetter'
        Why = 'Attaches only the run-owned VHDX, with no drive letter; New-RSTestOwnedVirtualDiskMount proves ownership before mounting.' }
    [pscustomobject]@{ Path = 'Tools/Modules/Testing/TestSandbox.psm1'; Anchor = '^    AddMount = \{'; Guard = $null
        Why = 'Mounts the proved test-owned VHDX volume at its empty run-owned directory; the test-owned volume mount contract above enforces proof before mount.' }
    [pscustomobject]@{ Path = 'Tools/Tests/TestSandboxContainment.Tests.ps1'; Anchor = 'public static void SetMountPoint\('; Guard = 'string\.Equals\(substituteName, SyntheticVolume'
        Why = 'Raw mount point naming a reserved GUID that resolves to no volume, inside a marked sandbox; it exercises cleanup refusal without the mount manager.' }
    # Frozen historical terminal-engine evidence inputs. Their bytes belong to the sealed Round 3/4
    # frozen-input and collection-neutrality closures, so they are pinned here rather than edited.
    # Each junction stays under $TestDrive or a sandbox scratch directory, which Run-AllTests places in the run sandbox.
    [pscustomobject]@{ Path = 'Tools/Tests/TerminalEngineCollectionDescriptor.Tests.ps1'; Anchor = "It 'rejects a reparse parent on the generated-output path'"; Guard = $null
        Why = 'Frozen historical evidence input; junction from $TestDrive to $TestDrive.' }
    [pscustomobject]@{ Path = 'Tools/Tests/TerminalEngineEvaluator.Tests.ps1'; Anchor = "It 'rejects a reparse directory before any governance path is followed'"; Guard = $null
        Why = 'Frozen historical evidence input; junction inside a New-RSTestSandboxScratchDirectory fixture.' }
    [pscustomobject]@{ Path = 'Tools/Tests/TerminalEngineGate0Harness.Tests.ps1'; Anchor = "It 'rejects a host-header root reached through an ancestor junction'"; Guard = $null
        Why = 'Frozen historical evidence input; junction from $TestDrive to $TestDrive.' }
)

function Get-RSTestExposureSourcePaths {
    $files = @(Invoke-RSTestFixtureGit -Arguments @('-C'; $repoRoot; 'ls-files'; '--'; 'RedSalamander/SelfTest/**'; 'RedSalamander/**/*.Tests.*'; 'Tests/**'; 'Plugins/**/*.Tests.*'; 'Common/Common.Tests.*'; 'Tools/Tests/**'; 'Tools/**/*.Tests.ps1'; 'Tools/Modules/Testing/**'; 'Tools/Run-AllTests.ps1'; 'Tools/Test-Changes.ps1'; 'Tools/Clean-TestSandbox.ps1'))
    if ($LASTEXITCODE -ne 0) { throw "git ls-files failed with exit $LASTEXITCODE." }
    # This contract file spells every pattern it forbids, so it is the one exclusion.
    return @($files | Where-Object { $_ -match '\.(?:cpp|h|hpp|inl|c|cs|ps1|psm1)$' -and $_ -ne 'Tools/Tests/TestHarnessSourceContracts.Tests.ps1' } | Sort-Object -Unique)
}

function Get-RSTestExposureBodySpans {
    param([Parameter(Mandatory = $true)][string]$Text, [Parameter(Mandatory = $true)][string]$Anchor)

    $spans = @()
    foreach ($anchorMatch in [regex]::Matches($Text, $Anchor, [Text.RegularExpressions.RegexOptions]::Multiline)) {
        $lineStart = if ($anchorMatch.Index -eq 0) { 0 } else { $Text.LastIndexOf("`n", $anchorMatch.Index - 1) + 1 }
        $indent = [regex]::Match($Text.Substring($lineStart), '^[ \t]*').Value
        # The body ends at the first closing brace at the anchor line's own indentation.
        $close = [regex]::Match($Text.Substring($anchorMatch.Index), "(?m)^$([regex]::Escape($indent))\}")
        if (-not $close.Success) { throw "Allowlisted body '$Anchor' has no closing brace at its indentation." }
        $spans += [pscustomobject]@{ Start = $anchorMatch.Index; End = $anchorMatch.Index + $close.Index + $close.Length }
    }
    return $spans
}

function Get-RSTestExposureViolations {
    param([Parameter(Mandatory = $true)][hashtable]$Sources, [Parameter(Mandatory = $true)][object[]]$Allowlist)

    $violations = [Collections.Generic.List[string]]::new()
    $usedEntries = [Collections.Generic.HashSet[object]]::new()
    foreach ($path in @($Sources.Keys | Sort-Object)) {
        $text = [string]$Sources[$path]
        $patterns = @($script:RSTestExposureNativePattern)
        if ($path -match '\.psm?1$') { $patterns += $script:RSTestExposureScriptPattern }
        $sites = @(foreach ($pattern in $patterns) { [regex]::Matches($text, $pattern) })
        if ($sites.Count -eq 0) { continue }
        $bodies = @(foreach ($entry in @($Allowlist | Where-Object { $_.Path -eq $path })) {
                foreach ($span in @(Get-RSTestExposureBodySpans -Text $text -Anchor $entry.Anchor)) {
                    [pscustomobject]@{ Entry = $entry; Start = $span.Start; End = $span.End }
                }
            })
        foreach ($site in $sites) {
            $line = ([regex]::Matches($text.Substring(0, $site.Index), "`n")).Count + 1
            $owner = @($bodies | Where-Object { $site.Index -ge $_.Start -and $site.Index -lt $_.End })
            if ($owner.Count -ne 1) {
                $violations.Add("${path}:${line}: '$($site.Value.Trim())' is not inside an allowlisted sandbox-guarded helper")
                continue
            }
            [void]$usedEntries.Add($owner[0].Entry)
            $guard = $owner[0].Entry.Guard
            if ($null -ne $guard) {
                $before = [regex]::IsMatch($text.Substring($owner[0].Start, $site.Index - $owner[0].Start), $guard)
                $sameLine = [regex]::IsMatch($text.Substring($site.Index, $owner[0].End - $site.Index), "^[^\r\n]*$guard")
                if (-not $before -and -not $sameLine) {
                    $violations.Add("${path}:${line}: '$($site.Value.Trim())' is not preceded by its guard '$guard'")
                }
            }
        }
    }
    foreach ($entry in $Allowlist) {
        if ($Sources.ContainsKey($entry.Path) -and -not $usedEntries.Contains($entry)) {
            $violations.Add("$($entry.Path): allowlist entry '$($entry.Anchor)' no longer owns a call site; remove it")
        }
    }
    return [string[]]$violations
}

Describe 'Test link, mount and share exposure source contracts' {
    It 'keeps every link, mount, SUBST and share call in test code inside a sandbox-guarded allowlisted helper' {
        foreach ($entry in $script:RSTestExposureAllowlist) {
            [string]::IsNullOrWhiteSpace($entry.Why) | Should Be $false
        }
        $sources = @{}
        foreach ($path in Get-RSTestExposureSourcePaths) {
            $sources[$path] = [IO.File]::ReadAllText((Join-Path $repoRoot $path))
        }
        $sources.Count | Should BeGreaterThan 100
        $violations = @(Get-RSTestExposureViolations -Sources $sources -Allowlist $script:RSTestExposureAllowlist)
        ($violations -join [Environment]::NewLine) | Should BeNullOrEmpty
    }

    It 'flags the old F7 real-volume mount, an unguarded helper call and unallowlisted links' {
        $f7 = 'RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.AdmissionBaseline.cpp'
        $synthetic = @{
            $f7 = "    if (! SetVolumeMountPointW(mountText.c_str(), mountedVolumeGuid.c_str()))`n        return reject(L`"mount`");`n"
            'Tools/Modules/Testing/TestSandbox.psm1' = "function New-RSTestSandboxLink {`n    New-Item -ItemType Junction -Path `$Path -Target `$Target`n}`n"
            'Tools/Tests/Example.Tests.ps1' = "`$null = New-Item ```n    -ItemType SymbolicLink ```n    -Path `$link -Target `$target`n& subst.exe Q: `$root`n"
            'Plugins/Example/Example.Tests.Links.cpp' = "std::filesystem::create_directory_symlink(target, link, ec);`n"
            'Tools/Tests/Bypass.Tests.ps1' = "New-Item -ItemType:Junction -Path `$a -Target `$b`nni -Type SymbolicLink `$a -Target `$b`nNew-Item -It HardLink `$a -Value `$b`n`$null = New-Item @linkArguments`nNew-Item -ItemType Directory -Path `$a`n"
            'Tests/Example/Example.Tests.Bypass.cpp' = "CreateSymbolicLinkTransactedW(link, target, 0, tx);`nCreateHardLinkTransactedW(link, target, nullptr, tx);`nDeviceIoControl(h, FSCTL_SET_REPARSE_POINT_EX, buf, size, nullptr, 0, &bytes, nullptr);`n"
        }
        $violations = @(Get-RSTestExposureViolations -Sources $synthetic -Allowlist $script:RSTestExposureAllowlist)
        @($violations | Where-Object { $_ -like "${f7}:1: 'SetVolumeMountPointW(*" }).Count | Should Be 1
        @($violations | Where-Object { $_ -like '*TestSandbox.psm1:2:*not preceded by its guard*' }).Count | Should Be 1
        @($violations | Where-Object { $_ -like 'Tools/Tests/Example.Tests.ps1:1:*' }).Count | Should Be 1
        @($violations | Where-Object { $_ -like 'Tools/Tests/Example.Tests.ps1:4:*subst.exe*' }).Count | Should Be 1
        @($violations | Where-Object { $_ -like 'Plugins/Example/Example.Tests.Links.cpp:1:*create_directory_symlink(*' }).Count | Should Be 1
        # Colon syntax, the -Type alias, an -I* abbreviation, the ni alias and a splat are flagged; a directory is not.
        foreach ($line in 1..4) {
            @($violations | Where-Object { $_ -like "Tools/Tests/Bypass.Tests.ps1:${line}:*" }).Count | Should Be 1
        }
        @($violations | Where-Object { $_ -like 'Tools/Tests/Bypass.Tests.ps1:5:*' }).Count | Should Be 0
        foreach ($line in 1..3) {
            @($violations | Where-Object { $_ -like "Tests/Example/Example.Tests.Bypass.cpp:${line}:*" }).Count | Should Be 1
        }

        # The real pre-fix F7 source, when this clone has that history (hosted clones may be shallow).
        Invoke-RSTestFixtureGit -Arguments @('-C'; $repoRoot; 'cat-file'; '-e'; "fc222f854^:$f7") 2>$null
        if ($LASTEXITCODE -eq 0) {
            $old = (Invoke-RSTestFixtureGit -Arguments @('-C'; $repoRoot; 'show'; "fc222f854^:$f7")) -join "`n"
            $oldViolations = @(Get-RSTestExposureViolations -Sources @{ $f7 = $old } -Allowlist $script:RSTestExposureAllowlist)
            @($oldViolations | Where-Object { $_ -match 'SetVolumeMountPointW\(' }).Count | Should Be 1
        }
    }

    It 'fails, never skips, a FileOps case whose loopback share alias the sandbox guard refuses' {
        $runner = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'
        $probe = [regex]::Match($runner, '(?s)LoopbackShareStatus ProbeLoopbackShare\(.*?\r?\n\}').Value
        $probe | Should Match '(?s)if \(alias\.empty\(\)\)\s*\{\s*return LoopbackShareStatus::Refused;'
        $throughputPath = Join-Path $repoRoot 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Throughput.cpp'
        $throughput = [IO.File]::ReadAllText($throughputPath)
        # This reviewed result-returning case fails with a reason-only aggregate. Verify its
        # defaults and the runner's failure route before admitting that one structured return.
        $throughput | Should Match 'struct\s+ThroughputCaseResult\s+final\s*\{\s*bool\s+passed\s*=\s*false;\s*bool\s+skipped\s*=\s*false;'
        $runner | Should Match 'if\s*\(!\s*result\.passed\s*&&\s*!\s*result\.skipped\)\s*\{\s*Fail\([^;]*\);\s*return true;'
        $structuredCase = [regex]::Match($throughput, '(?ms)^\[\[nodiscard\]\]\s+ThroughputCaseResult\s+RunFileOpsSameProviderBridgeDestinationStorageChecks\([^{};]*\)\s+noexcept\s*\{.*?(?=^\[\[nodiscard\]\]|\z)')
        $structuredCase.Success | Should Be $true
        # Structural, not a count: every call site anywhere under the self-test tree must route a
        # Refused status to failure, so adding a case cannot silently reintroduce a skip.
        $files = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'RedSalamander\SelfTest') -Recurse -File |
                Where-Object { $_.Extension -in '.cpp', '.h' })
        $probes = 0
        foreach ($file in $files) {
            $text = [IO.File]::ReadAllText($file.FullName)
            # The old boolean probe folded a refusal into "unreachable", so callers skipped on it.
            $text | Should Not Match '\bLoopbackShareReachable\('
            foreach ($call in [regex]::Matches($text, '\bProbeLoopbackShare\(')) {
                $following = $text.Substring($call.Index, [Math]::Min(600, $text.Length - $call.Index))
                # The definition itself (`ProbeLoopbackShare(const std::filesystem::path&`) is not a call site.
                if ($following -match '^ProbeLoopbackShare\(const ') { continue }
                $probes++
                # The branch must test the result of this exact probe, regardless of the variable name.
                $lineStart = $text.LastIndexOf("`n", $call.Index) + 1
                $assignment = $text.Substring($lineStart, $call.Index - $lineStart)
                $variable = [regex]::Match($assignment, '^\s*const\s+(?:LoopbackShareStatus|auto)\s+(?<name>[a-zA-Z_]\w*)\s*=\s*(?:[^;{}]*:\s*)?$')
                $variable.Success | Should Be $true
                $name = [regex]::Escape($variable.Groups['name'].Value)
                $refusalPattern = '(?s)^ProbeLoopbackShare\([^;]*\);\s*if\s*\(' + $name +
                    '\s*==\s*LoopbackShareStatus::Refused\)\s*(?<body>(?:\{\s*)?(?:\w+\([^;{}]*\);\s*)*(?:Fail|return reject)\([^;]*\);(?:\s*return true;)?(?:\s*\})?|return\s*\{[^{}]*\};)'
                $refusal = [regex]::Match($following, $refusalPattern)
                $refusal.Success | Should Be $true
                $body = $refusal.Groups['body'].Value
                $body | Should Not Match '\b(?:skipped|passed)\s*=\s*true'
                $directFailure = $body -match '\b(?:Fail|return reject)\('
                $reviewedStructuredFailure = $file.FullName -eq $throughputPath -and
                    $call.Index -ge $structuredCase.Index -and $call.Index -lt ($structuredCase.Index + $structuredCase.Length) -and
                    $body -match '^return\s*\{\s*\.reason\s*=\s*L"[^"\r\n]+"\s*\};\s*$'
                ($directFailure -or $reviewedStructuredFailure) | Should Be $true
            }
        }
        # Guards against the scan going vacuous (for example a moved directory).
        $probes | Should BeGreaterThan 0
    }

    It 'guards every link the FileSystem object-binding debug self-test creates' {
        $source = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'
        $body = [regex]::Match($source, '(?s)void FileSystemInternal::RunDebugObjectBindingSelfTest\(.*?\r?\n\}\r?\n').Value
        $body.Length | Should BeGreaterThan 0
        $body | Should Not Match '\bCreateHardLinkW\s*\('
        $rootGuard = $body.IndexOf('RequireSandboxedExposureTarget(root, sandboxEc)')
        $rootGuard | Should BeGreaterThan 0
        $rootGuard | Should BeLessThan $body.IndexOf('CreateDirectoryW(root.c_str()')
        $body | Should Match 'CreateSandboxedHardLink\(alias, original, sandboxEc\)'
        $body | Should Match 'RequireSandboxedLinkTarget\(junction, target, sandboxEc\) &&\s+SUCCEEDED\(BuildMountPointReparseData'
        # Every reparse write in the body follows a guard issued after the previous write.
        $previous = 0
        $writes = @([regex]::Matches($body, 'WriteReparsePointData\('))
        $writes.Count | Should Be 2
        foreach ($write in $writes) {
            $body.Substring($previous, $write.Index - $previous) | Should Match 'RequireSandboxedLinkTarget\('
            $previous = $write.Index + $write.Length
        }
    }
}

Describe 'Recycle Bin hygiene source contracts' {
    BeforeAll {
        $fileOps = Get-RSText -Path 'Plugins\FileSystem\FileSystem.FileOps.cpp'
        $runnerHeader = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.h'
        $runnerSource = Get-RSText -Path 'RedSalamander\SelfTest\Common\Common.Tests.Runner.cpp'
        $fileOpsRunner = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'
    }

    It 'journals the Recycle Bin item every Local recycle progress sink sees created' {
        $sinks = @([regex]::Matches($fileOps, '(?s)HRESULT STDMETHODCALLTYPE PostDeleteItem\(\[\[maybe_unused\]\] DWORD flags, IShellItem\* item, HRESULT hrDelete, IShellItem\* newlyCreated\) noexcept override\s*\{(?<body>.*?)\r?\n    \}\r?\n'))
        $sinks.Count | Should Be 2
        foreach ($sink in $sinks) {
            $sink.Groups['body'].Value | Should Match '(?s)^\s*#if defined\(ENABLE_TESTS\)\s*JournalRecycledItemForTest\(item, newlyCreated\);\s*#endif'
        }
        $fileOps | Should Match 'GetDedicatedExternalTestSandboxBase\(std::filesystem::path\(originalPath\.get\(\)\), Common::Testing::kTestSandboxDirectoryName\)'
        $fileOps | Should Match 'extern "C" __declspec\(dllexport\) HRESULT __stdcall RedSalamanderFileSystemTestTakeRecycledItems\('
    }

    It 'purges a case''s recycled items at every case and phase boundary, whatever the outcome' {
        $attempt = [regex]::Match($runnerHeader, '(?s)void RunCaseAttempt\(.*?\r?\n\}\r?\n').Value
        $attempt.Length | Should BeGreaterThan 0
        $body = $attempt.IndexOf('std::forward<Func>(func)(state)')
        $purge = $attempt.IndexOf('PurgeRecycledTestItems()')
        $body | Should BeGreaterThan 0
        $purge | Should BeGreaterThan $body
        # The purge runs before any outcome branch can return.
        $purge | Should BeLessThan $attempt.IndexOf('if (! ok || ! state.failure.empty())')
        $attempt | Should Match 'state\.Require\(false, recycleLeak\)'

        $record = [regex]::Match($fileOpsRunner, '(?s)void RecordCurrentPhase\(SelfTestState& state,.*?\r?\n\}\r?\n').Value
        $record.Length | Should BeGreaterThan 0
        $record.IndexOf('SelfTest::PurgeRecycledTestItems(') | Should BeLessThan $record.IndexOf('state.phaseResults.push_back(')
        $record.IndexOf('SelfTest::PurgeRecycledTestItems(') | Should BeGreaterThan 0
        $record | Should Match 'item\.status = SelfTest::SelfTestCaseResult::Status::failed;'

        # A Recycle still finishing when a suite's last case returned is purged at the suite end.
        $commandsRunner = Get-RSText -Path 'RedSalamander\SelfTest\Commands\Commands.Tests.Runner.cpp'
        $compareRunner = Get-RSText -Path 'RedSalamander\SelfTest\CompareDirectories\CompareDirectoriesEngine.Tests.Runner.cpp'
        $commandsRun = [regex]::Match($commandsRunner, '(?s)bool CommandsSelfTest::Run\(HWND mainWindow,.*?\r?\n\}\r?\n').Value
        $commandsRun.Length | Should BeGreaterThan 0
        $drainAt = $commandsRun.IndexOf('fileOps->HasActiveOperations()')
        $drainAt | Should BeGreaterThan 0
        $commandsRun.IndexOf('SelfTest::PurgeRecycledTestItemsAtSuiteEnd(suite);') | Should BeGreaterThan $drainAt
        $commandsRun.IndexOf('SelfTest::PurgeRecycledTestItemsAtSuiteEnd(suite);') | Should BeLessThan $commandsRun.IndexOf('suite.durationMs')
        $compareFinal = $compareRunner.IndexOf('SelfTest::PurgeRecycledTestItemsAtSuiteEnd(suite);')
        $compareFinal | Should BeGreaterThan $compareRunner.IndexOf('#include "CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp"')
        $compareFinal | Should BeLessThan $compareRunner.IndexOf('AppendCompareSelfTestTraceLine(L"Run: finalizing");')
        $runnerSource | Should Match '(?s)void PurgeRecycledTestItemsAtSuiteEnd\(SelfTestSuiteResult& suite\) noexcept.*?SelfTestCaseResult::Status::failed'
    }

    It 'requires every recycle-bin batch phase to purge exactly the items its task recycled' {
        $phases = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Phases07_09.cpp'
        $fileOpsRunner | Should Match '(?s)std::wstring PurgeExpectedRecycledTestItems\(uint64_t expectedCount\) noexcept.*?purged != expectedCount'
        foreach ($phase in @('Phase7_RecycleBinBatchDelete', 'Phase7_RecycleBinBatchDeleteMultiBatch')) {
            $body = [regex]::Match($phases, "(?s)case SelfTestState::Step::$($phase):\r?\n\{.*?\r?\n\}\r?\n").Value
            $body.Length | Should BeGreaterThan 0
            $expected = if ($phase -eq 'Phase7_RecycleBinBatchDelete') { 2 } else { 1 }
            @([regex]::Matches($body, 'PurgeExpectedRecycledTestItems\(kBatchFileCount\)')).Count | Should Be $expected
        }
    }

    It 'deletes only a proven entry of the current user''s Recycle Bin and never enumerates the bin' {
        $purge = [regex]::Match($runnerSource, '(?s)std::wstring PurgeRecycledTestItem\(const RecycledTestItem& item\) noexcept\r?\n\{.*?\r?\n\}\r?\n').Value
        $purge.Length | Should BeGreaterThan 0
        $purge | Should Match 'HasValidTestSandboxMarker\(sandboxBase\.value\(\)\)'
        $purge | Should Match 'IsInsideCurrentSelfTestRun\(original, sandboxBase\.value\(\)\)'
        $purge | Should Match 'kRecycleBinDirectoryName'
        $purge | Should Match 'userSid'
        $purge | Should Match 'IsExistingTestSandboxPathReparseFree\(sidDirectory'
        $purge | Should Match '_wcsicmp\(recordedOriginal\.c_str\(\), item\.originalPath\.c_str\(\)\)'
        $deleteAt = $purge.IndexOf('RemovePathTreeNoFollow(recycled)')
        $deleteAt | Should BeGreaterThan $purge.IndexOf('ReadRecycleBinInfoOriginalPath(')
        $deleteAt | Should BeGreaterThan $purge.IndexOf('_wcsicmp(recordedOriginal')
        $runnerSource | Should Not Match 'SHEmptyRecycleBin'
        $purge | Should Not Match 'FindFirstFile|directory_iterator'
    }
}

Describe 'Packed plugin FileInfo consumer contracts' {
    BeforeAll {
        $folderViewEnumeration = Get-RSText -Path 'RedSalamander\FolderView.Enumeration.cpp'
        $navigationMenus = Get-RSText -Path 'RedSalamander\NavigationView.Menus.cpp'
        $leftoverCleanup = Get-RSText -Path 'RedSalamander\FolderWindow.LeftoverCleanup.cpp'
    }

    It 'routes each host FileInfo consumer through the bounded cursor and checks query results and capacity' {
        foreach ($source in @($folderViewEnumeration, $navigationMenus, $leftoverCleanup)) {
            $source | Should Match 'GetCount\(&entryCount\)'
            $source | Should Match 'GetBufferSize\(&bufferSize\)'
            $source | Should Match 'GetBuffer\(&entry\)'
            $source | Should Match 'GetAllocatedSize\(&allocatedSize\)'
            $source | Should Match 'allocatedSize\s*<\s*bufferSize'
            $source | Should Match 'Common::Plugins::PackedFileInfoCursor\s+cursor\('
            $source | Should Match 'cursor\.Next\(&current\)'
        }
        # This guards the three reviewed consumer regions at a coarse file boundary. The decoder's
        # malformed-chain behavior is exercised by PluginContractTests; this mapping check does not
        # claim to simulate a hostile provider through the UI.
        $folderViewEnumeration | Should Not Match 'reinterpret_cast<FileInfo\*>\([^\r\n]*NextEntryOffset'
        $navigationMenus | Should Not Match 'reinterpret_cast<FileInfo\*>\([^\r\n]*NextEntryOffset'
        $leftoverCleanup | Should Not Match 'reinterpret_cast<FileInfo\*>\([^\r\n]*NextEntryOffset'
    }

    It 'validates provider child components only at filesystem joins' {
        $navigationMenus | Should Match 'IsSingleChildPathComponent\(name\)[\s\S]{0,180}parentPath\s*/\s*std::wstring\(name\)'
        $scanStart = $leftoverCleanup.IndexOf('static void ScanFolderTree(', [StringComparison]::Ordinal)
        $scanEnd = $leftoverCleanup.IndexOf('void StartScan()', $scanStart, [StringComparison]::Ordinal)
        $scanStart | Should BeGreaterThan -1
        $scanEnd | Should BeGreaterThan $scanStart
        $scanBlock = $leftoverCleanup.Substring($scanStart, $scanEnd - $scanStart)
        $childGuard = $scanBlock.IndexOf('IsSingleChildPathComponent(name)', [StringComparison]::Ordinal)
        $continueAfterGuard = $scanBlock.IndexOf('continue;', $childGuard, [StringComparison]::Ordinal)
        $childJoin = $scanBlock.IndexOf('child /= std::wstring(name);', [StringComparison]::Ordinal)
        $childGuard | Should BeGreaterThan -1
        $continueAfterGuard | Should BeGreaterThan $childGuard
        $childJoin | Should BeGreaterThan $continueAfterGuard
        $folderViewEnumeration | Should Not Match 'IsSingleChildPathComponent'
    }
}

Describe 'Leftover scan worker retirement contract' {
    BeforeAll {
        $leftoverCleanup = Get-RSText -Path 'RedSalamander\FolderWindow.LeftoverCleanup.cpp'
        $identityLess = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.IdentityLess.cpp'
        $runner = Get-RSText -Path 'RedSalamander\SelfTest\FileOperations\FolderWindow.FileOperations.Tests.Runner.cpp'
    }

    It 'keeps provider work off UI state and retires a held scan through the existing reaper seam' {
        $leftoverCleanup | Should Match 'std::jthread\(\[context\s*=\s*std::move\(context\)\]'
        $leftoverCleanup | Should Not Match 'std::jthread\(\[this'
        $leftoverCleanup | Should Match 'scanWorkContext\.get\(\)\s*!=\s*context\.get\(\)'
        $leftoverCleanup | Should Match 'SubmitOwnedThreadpoolCallbackWithInstance\(reaper\)'
        $leftoverCleanup | Should Match 'TransferModulePinToCallbackReturn\(instance,\s*context->providerModulePin\)'
        $leftoverCleanup | Should Match 'TakeMessagePayload<ScanCompletionPayload>\(hwnd,\s*message,\s*lParam\)'
        $identityLess | Should Match 'RunFileOpsLeftoverScanWorkerRetirementChecks'
        $identityLess | Should Match 'retirementElapsedMs\s*>\s*200u'
        $identityLess | Should Match 'provider->ReferenceCountForSelfTest\(\)\s*!=\s*2u'
        $identityLess | Should Match 'probe\.delivered\.load\(std::memory_order_acquire\)\s*!=\s*0u'
        $runner | Should Match 'SetBlockReadDirectoryInfoForSelfTest'
    }
}

Describe 'Captured DxUi metadata process source contracts' {
    It 'keeps compiler-host and fixture metadata off bare native invocation' {
        $source = Get-RSText 'Tools/Modules/Build/DxUiDependency.psm1'
        $tests = Get-RSText 'Tools/Tests/DxUiDependency.Tests.ps1'
        $backend = [regex]::Match($source,'(?ms)^function Invoke-RSDxUiReadOnlyCapture \{.*?^\}')
        $backend.Success | Should Be $true
        $backend.Value | Should Match 'Invoke-RSCapturedProcess -WorkingDirectory \$WorkingDirectory -FilePath \$FilePath -Arguments \$Arguments'
        $backend.Value | Should Not Match 'DelegateArtifactOperation|Write-Host|2>&1'
        $hostProbe = [regex]::Match($source,'(?ms)^function Get-RSDxUiConsumerCompilerHost \{.*?^\}')
        $hostProbe.Success | Should Be $true
        $validHost = {param($body) $body -match 'Invoke-RSDxUiReadOnlyCapture' -and $body -notmatch '&\s*\$MSBuildPath'}
        (& $validHost $hostProbe.Value) | Should Be $true
        (& $validHost ($hostProbe.Value.Replace('Invoke-RSDxUiReadOnlyCapture', '& $MSBuildPath'))) | Should Be $false
        $validTests = {param($body) $body -match 'Invoke-RSDxUiTestMetadataCapture' -and $body -notmatch '&\s*\$(?:vswhere|msbuild)\b'}
        (& $validTests $tests) | Should Be $true
        (& $validTests ($tests.Replace('Invoke-RSDxUiTestMetadataCapture -FilePath $vswhere', '& $vswhere'))) | Should Be $false
        $audit = [regex]::Match($tests,'(?ms)^function Start-RSDxUiMetadataAudit \{.*?^\}')
        $audit.Success | Should Be $true
        $audit.Value | Should Match 'Refusing unsafe DxUi metadata fixture launch'
        $audit.Value.IndexOf('Refusing unsafe DxUi metadata fixture launch') | Should BeLessThan $audit.Value.IndexOf('$owned = & $starter')
        $gitFixture = [regex]::Match($tests,'(?ms)^function Invoke-RSDxUiTestGit \{.*?^\}')
        $gitFixture.Value | Should Match '\$script:dxUiMetadataAudit\.Active'
        $gitFixture.Value | Should Match 'Assert-RSTestSandboxContainedPath'
        $gitFixture.Value | Should Not Match 'Add-Content[^\r\n]*\$env:'
        $audit.Value | Should Match '\$state\.Active'
        $audit.Value | Should Match 'Assert-RSTestSandboxContainedPath'
        $audit.Value | Should Not Match 'Add-Content[^\r\n]*\$env:'
        $tests | Should Match 'clone --config core\.longpaths=true --quiet --local --no-hardlinks --no-checkout \$origin \$source'
        $tests | Should Match '-c core\.longpaths=true -C \$source checkout --quiet --detach \$head'
        $tests | Should Match '\$predictedSource\.Length -gt 240'
        $tests | Should Match '\$metadataPath\.Length \| Should BeGreaterThan 260'
    }
}

Describe 'Background Git metadata launch closure' {
    It 'keeps the reviewed engine-free Git transports no-window before process start' {
        $helpers=@(
            @('Tools/Modules/Testing/ScopedTesting.psm1','Invoke-ScopedGit'),
            @('Tools/Modules/Tooling/ToolInventory.psm1','Invoke-RSToolInventoryGitCapture'),
            @('Tools/Modules/Tooling/SpecInformationArchitecture.psm1','Get-RSGitOutput'),
            @('Tools/Modules/Testing/GitMetadataCapture.psm1','Invoke-RSTestGitMetadataCapture')
        )
        $valid={param([string]$body)
            $t=$null;$e=$null;$ast=[Management.Automation.Language.Parser]::ParseInput($body,[ref]$t,[ref]$e)
            if($e.Count){return $false}
            $starts=@($ast.FindAll({param($n)$n -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Value -ceq 'Start'},$true))
            if(!$starts.Count){return $false}
            foreach($flag in @(@('UseShellExecute','$false'),@('CreateNoWindow','$true'),@('RedirectStandardOutput','$true'),@('RedirectStandardError','$true'))){
                $assignment=@($ast.FindAll({param($n)$n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [Management.Automation.Language.MemberExpressionAst] -and $n.Left.Member.Value -ceq $flag[0] -and $n.Right.Extent.Text -ceq $flag[1]},$true))
                if($assignment.Count -ne 1 -or $assignment[0].Extent.EndOffset -gt $starts[0].Extent.StartOffset){return $false}
            }
            return $body.Contains('StandardOutput') -and $body.Contains('StandardError.ReadToEndAsync()') -and $body.Contains('ExitCode') -and $body.Contains('finally') -and $body.Contains('.Dispose()')
        }
        foreach($helper in $helpers){
            $t=$null;$e=$null;$ast=[Management.Automation.Language.Parser]::ParseInput((Get-RSText -Path $helper[0]),[ref]$t,[ref]$e)
            $functions=@($ast.FindAll({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -ceq $helper[1]},$true))
            $functions.Count|Should Be 1
            $body=$functions[0].Extent.Text
            (& $valid $body)|Should Be $true
            $unsafe=$body.Replace('.CreateNoWindow = $true','.CreateNoWindow = $false')
            ($unsafe -cne $body)|Should Be $true
            (& $valid $unsafe)|Should Be $false
        }
    }
    It 'admits only the reviewed captured caller paths and keeps vcpkg writes outside the read-only projection' {
        $paths=@('Tools/Run-AllTests.ps1','Tools/Modules/Testing/HostedTestDesktop.psm1','Tools/Modules/Build/VcpkgToolIdentity.psm1','Tools/Modules/Build/VcpkgInstallSafety.psm1',
            'Tools/Modules/Testing/ScopedTesting.psm1','Tools/Modules/Tooling/ToolInventory.psm1','Tools/Modules/Tooling/SpecInformationArchitecture.psm1','Tools/Modules/Testing/ValidationFingerprint.psm1','Tools/Modules/Testing/TestRunArchive.psm1','format.ps1','format-all.ps1','Tools/TerminalEngine/GhosttyRuntimeStatus.psm1','Tools/TerminalEngine/GhosttyCandidateReview.psm1')
        $noBare={param([string]$source)
            $t=$null;$e=$null;$ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$t,[ref]$e)
            if($e.Count){return $false}
            return @($ast.FindAll({param($n)$n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in @('git','git.exe','gh','gh.exe')},$true)).Count -eq 0
        }
        foreach($path in $paths){(& $noBare (Get-RSText -Path $path))|Should Be $true}
        $runner=Get-RSText -Path 'Tools/Run-AllTests.ps1'
        ([regex]::Matches($runner,'\$graphInputsCapture = Invoke-RSCapturedProcess')).Count|Should Be 3
        (& $noBare ($runner.Replace('Invoke-RSCapturedProcess','& git')))|Should Be $false
        $vcpkg=Get-RSText -Path 'Tools/Modules/Build/VcpkgInstallSafety.psm1'
        $t=$null;$e=$null;$ast=[Management.Automation.Language.Parser]::ParseInput($vcpkg,[ref]$t,[ref]$e)
        $bootstrap=$ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -ceq 'Invoke-RSVcpkgBootstrapGit'},$true).Extent.Text
        $bootstrap|Should Match 'Invoke-RSStreamingProcess[\s\S]*-DelegateArtifactOperation'
        $bootstrap|Should Not Match 'Invoke-RSCapturedProcess'
        $vcpkg|Should Match '\$commitProbe\.ExitCode -ne 0'
    }
    It 'limits the optional decoder override to known Git stdout without changing defaults or stderr' {
        $stream=Get-RSText -Path 'Tools/Modules/Build/ProcessStreaming.psm1'
        $stream|Should Match '\[System.Text.Encoding\]\$StandardOutputEncoding'
        $stream|Should Match 'if \(\$null -ne \$StandardOutputEncoding\) \{ \$psi.StandardOutputEncoding = \$StandardOutputEncoding \}'
        $stream|Should Not Match '\.StandardErrorEncoding\s*='
        $stream|Should Not Match '\[Console\]::OutputEncoding\s*='
        $dxui=Get-RSText -Path 'Tools/Modules/Build/DxUiDependency.psm1'
        $t=$null;$e=$null;$ast=[Management.Automation.Language.Parser]::ParseInput($dxui,[ref]$t,[ref]$e)
        $git=$ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -ceq 'Invoke-RSDxUiSourceGitCapture'},$true).Extent.Text
        $git|Should Match '-StandardOutputEncoding \(\[Text.UTF8Encoding\]::new\(\$false\)\)'
        foreach($path in @('Tools/Run-AllTests.ps1','Tools/Modules/Testing/HostedTestDesktop.psm1','Tools/Modules/Build/VcpkgToolIdentity.psm1','Tools/Modules/Build/VcpkgInstallSafety.psm1')){
            $source=Get-RSText -Path $path
            $source|Should Match '-StandardOutputEncoding \(\[Text.UTF8Encoding\]::new\(\$false\)\) -FilePath ''git'''
            $source|Should Not Match '\[Console\]::OutputEncoding\s*='
        }
    }
    It 'shares exactly one engine-free stdin transport while retaining thin parameter-preserving callers' {
        $shared=Get-RSText -Path 'Tools/Modules/Testing/GitMetadataCapture.psm1'
        $t=$null;$e=$null;$ast=[Management.Automation.Language.Parser]::ParseInput($shared,[ref]$t,[ref]$e)
        @($ast.FindAll({param($n)$n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -ceq 'Import-Module'},$true)).Count|Should Be 0
        $shared|Should Match 'Export-ModuleMember -Function Invoke-RSTestGitMetadataCapture'
        $sharedFunction=$ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -ceq 'Invoke-RSTestGitMetadataCapture'},$true)
        $prefix=@($sharedFunction.Body.ParamBlock.Parameters|Where-Object {$_.Name.VariablePath.UserPath -ceq 'PrefixArguments'})
        $prefix.Count|Should Be 1
        $prefix[0].StaticType.FullName|Should Be 'System.String[]'
        $prefix[0].DefaultValue.Extent.Text|Should Be '@()'
        $validForwarder={param([string]$text,[string]$name)
            $tokens=$null;$errors=$null;$tree=[Management.Automation.Language.Parser]::ParseInput($text,[ref]$tokens,[ref]$errors)
            if($errors.Count){return $false}
            $function=$tree.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -ceq $name},$true)
            if(!$function -or $function.Body.EndBlock.Statements.Count -ne 1){return $false}
            $baseParameters=@($sharedFunction.Body.ParamBlock.Parameters|Where-Object {$_.Name.VariablePath.UserPath -cne 'PrefixArguments'}|ForEach-Object {$_.Extent.Text})
            $wrapperParameters=@($function.Body.ParamBlock.Parameters|ForEach-Object {$_.Extent.Text})
            if($baseParameters.Count -ne 3 -or $wrapperParameters.Count -ne 3 -or ($baseParameters -join "`n") -cne ($wrapperParameters -join "`n")){return $false}
            $calls=@($function.FindAll({param($n)$n -is [Management.Automation.Language.CommandAst]},$true))
            return $calls.Count -eq 1 -and $calls[0].GetCommandName() -ceq 'Invoke-RSTestGitMetadataCapture' -and $calls[0].CommandElements.Count -eq 2 -and
                $calls[0].CommandElements[1] -is [Management.Automation.Language.VariableExpressionAst] -and $calls[0].CommandElements[1].Splatted -and
                $calls[0].CommandElements[1].VariablePath.UserPath -ceq 'PSBoundParameters'
        }
        foreach($item in @(@('Tools/Modules/Testing/ValidationFingerprint.psm1','Invoke-RSValidationGitLineCapture'),@('Tools/Modules/Testing/TestRunArchive.psm1','Invoke-RSTestRunArchiveGitCapture'))){
            $source=Get-RSText -Path $item[0]
            $source|Should Match 'Import-Module \(Join-Path \$PSScriptRoot ''GitMetadataCapture.psm1''\) -Scope Local -ErrorAction Stop'
            (& $validForwarder $source $item[1])|Should Be $true
            (& $validForwarder ($source.Replace('@PSBoundParameters','@()')) $item[1])|Should Be $false
        }
    }
    It 'keeps the scheduled fixture scope on explicit native argument vectors without a global Git shim' {
        $files=@('ScopedTesting.Tests.ps1','ToolInventory.Tests.ps1','SpecInformationArchitecture.Tests.ps1','ValidationFingerprint.Tests.ps1','TestRunArchive.Tests.ps1','ToolingGovernance.Tests.ps1','DocumentationDriftContracts.Tests.ps1','TestHarnessSourceContracts.Tests.ps1','ProcessStreaming.Tests.ps1','DxUiDependency.Tests.ps1','VcpkgInstallSafety.Tests.ps1','TestSupport.psm1','BuildEvidence.Tests.ps1','BuildReproducibility.Tests.ps1','GhosttyCandidateReview.Tests.ps1','GhosttyRuntimeStatus.Tests.ps1','ReleaseWorkflowPolicy.Tests.ps1','ResourceLocalizationContracts.Tests.ps1','ValidationImpact.Tests.ps1','VcpkgBootstrap.Tests.ps1','CiDependencyWarnings.Tests.ps1','RemoveAds.Tests.ps1','RunAllTestsPlan.Tests.ps1','SharedToolingModules.Tests.ps1','Versioning.Tests.ps1')
        foreach($file in $files){
            $t=$null;$e=$null;$ast=[Management.Automation.Language.Parser]::ParseInput((Get-RSText -Path ('Tools/Tests/'+$file)),[ref]$t,[ref]$e)
            @($ast.FindAll({param($n)$n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in @('git','git.exe','gh')},$true)).Count|Should Be 0
            foreach($call in @($ast.FindAll({param($n)$n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -ceq 'Invoke-RSTestFixtureGit'},$true))){
                $call.CommandElements.Count|Should Be 3
                $call.CommandElements[1].ParameterName|Should Be 'Arguments'
                ($call.CommandElements[2] -is [Management.Automation.Language.ArrayExpressionAst])|Should Be $true
            }
        }
        $support=Get-RSText -Path 'Tools/Tests/TestSupport.psm1'
        $support|Should Match 'function Invoke-RSTestFixtureNative'
        $support|Should Match 'Invoke-RSTestFixtureNative -FilePath ''git'' -Arguments \$Arguments'
        $support|Should Match '-StandardOutputEncoding \$StandardOutputEncoding -OutputLineCallback \$capture'
        $support|Should Match 'New-RSTestFormatterFixture'
        $support|Should Not Match 'UseShellExecute\s*=\s*\$true'
        $support|Should Match 'function Invoke-RSTestFixtureGit'
        $support|Should Match 'param\(\[string\[\]\]\$Arguments\)'
        $support|Should Match 'Invoke-RSStreamingProcess[\s\S]*-StandardOutputEncoding \(\[Text.UTF8Encoding\]::new\(\$false\)\)'
        $support|Should Not Match 'function (global:)?git\b'
        $support|Should Match '\$global:LASTEXITCODE=\[int\]\$exitCode'
    }
}
